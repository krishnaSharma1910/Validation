"""Document reader: "extract this document into this schema", with swappable engines.

    engine = get_engine(cfg)            # cfg["documents"]["engine"]: local | sarvam
    result = engine.extract(path, schema)

local   RapidOCR on each page (runs on this computer), then rebuilds the printed
        table from the text positions: finds the header row, straightens the
        photo's tilt, groups text into rows and assigns it to columns by the
        header positions.
sarvam  Sarvam Document Intelligence schema extraction (cloud). Disabled unless
        documents.sarvam.enabled is true; it refuses before any network call.

A schema (config.yaml, documents.schemas) names the document's single fields
(found by regex in the text outside the table) and its table columns (found by
their header words). Values are returned exactly as read; nothing is corrected.
"""
from __future__ import annotations

import difflib
import json
import logging
import os
import re
import statistics
import time
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
from PIL import Image


@dataclass
class Cell:
    text: str
    confidence: float | None = None  # lowest OCR score of the pieces; None if the engine gives none
    page: int | None = None
    parts: list | None = None        # the OCR pieces the text was joined from (local engine only)


@dataclass
class Extraction:
    engine: str
    pages: int
    fields: dict[str, Cell]
    rows: list[dict[str, Cell]]
    notes: list[str] = field(default_factory=list)


def get_engine(cfg: dict):
    dcfg = cfg["documents"]
    name = dcfg["engine"]
    if name == "local":
        return LocalEngine(dcfg["local"])
    if name == "sarvam":
        return SarvamEngine(dcfg["sarvam"])
    raise SystemExit(f"Unknown documents.engine: {name!r} (use local or sarvam)")


# ---------------------------------------------------------------- pages

def load_pages(path: Path, dpi: int) -> list[Image.Image]:
    """Page images. A photographed PDF page is one embedded photo: use it at its
    own resolution. Anything else is rendered at `dpi`."""
    if path.suffix.lower() != ".pdf":
        return [Image.open(path).convert("RGB")]
    import pypdfium2 as pdfium
    pages = []
    for page in pdfium.PdfDocument(str(path)):
        objs = list(page.get_objects())
        if len(objs) == 1 and objs[0].type == pdfium.raw.FPDF_PAGEOBJ_IMAGE:
            pages.append(objs[0].get_bitmap(render=False).to_pil().convert("RGB"))
        else:
            pages.append(page.render(scale=dpi / 72).to_pil().convert("RGB"))
    return pages


# ---------------------------------------------------------------- local engine

@dataclass
class _Piece:
    text: str
    score: float
    x0: float  # left, top, right, bottom after straightening
    y0: float
    x1: float
    y1: float

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2


def _sharpest_shear(along: np.ndarray, across: np.ndarray, bin_w: float, limit: float = 0.08) -> float:
    """Shear s for which `along - s * across` lines up best (sharpest histogram)."""
    best, best_score = 0.0, -1.0
    for s in np.arange(-limit, limit + 1e-9, 0.002):
        v = along - s * across
        counts = np.bincount(((v - v.min()) / bin_w).astype(int))
        score = float((counts.astype(float) ** 2).sum())
        if score > best_score:
            best, best_score = float(s), score
    return best


class LocalEngine:
    name = "local"

    def __init__(self, cfg: dict):
        from rapidocr import RapidOCR
        logging.disable(logging.INFO)  # RapidOCR logs model paths at INFO on startup
        self.ocr = RapidOCR()
        logging.disable(logging.NOTSET)
        logging.getLogger("RapidOCR").setLevel(logging.WARNING)
        self.cfg = cfg

    def _pieces(self, img: Image.Image) -> list[_Piece]:
        r = self.ocr(np.array(img))
        if r.txts is None:
            return []
        raw = [(t, float(s), np.asarray(b, float)) for t, s, b in zip(r.txts, r.scores, r.boxes)
               if float(s) >= self.cfg["min_confidence"] and t.strip()]
        if not raw:
            return []
        # A photographed page is rarely square to the camera: rows slope and
        # columns lean, and with perspective the row slope changes down the page.
        # Find the slope that lines the text up best in overlapping horizontal
        # strips, blend between strips, then do the same for the column lean.
        h = statistics.median(b[:, 1].max() - b[:, 1].min() for _, _, b in raw)
        cx = np.array([b[:, 0].mean() for _, _, b in raw])
        cy = np.array([b[:, 1].mean() for _, _, b in raw])
        strip = self.cfg["slope_strip_rows"] * h
        mids, slopes = [], []
        for top in np.arange(cy.min(), cy.max(), strip / 2):
            sel = (cy >= top) & (cy < top + strip)
            if sel.sum() >= 12:
                mids.append(cy[sel].mean())
                slopes.append(_sharpest_shear(cy[sel], cx[sel], h / 3))
        if not slopes:
            mids, slopes = [cy.mean()], [_sharpest_shear(cy, cx, h / 3)]

        def row_slope(y):
            return np.interp(y, mids, slopes)

        yfix = cy - row_slope(cy) * cx
        lx = np.array([b[:, 0].min() for _, _, b in raw])
        col_s = _sharpest_shear(lx, yfix, h / 3)
        out = []
        for t, s, b in raw:
            y = b[:, 1] - row_slope(b[:, 1].mean()) * b[:, 0]
            x = b[:, 0] - col_s * y
            out.append(_Piece(t.strip(), s, x.min(), y.min(), x.max(), y.max()))
        return out

    @staticmethod
    def _header(pieces: list[_Piece], columns: dict, height: float) -> dict[str, float] | None:
        """Left edge of each column, from the header row's words (OCR'd headers are
        often misspelt, e.g. "Contact Numher", so words are matched loosely)."""
        hits = []
        for p in pieces:
            words = p.text.lower()
            best, best_r = None, 0.0
            for col, spec in columns.items():
                for kw in spec.get("header", []):
                    r = difflib.SequenceMatcher(None, words, kw.lower()).ratio()
                    if r > best_r:
                        best, best_r = col, r
            if best and best_r >= 0.7:
                hits.append((p, best))
        # The header row is the band holding the most different columns.
        best_band = []
        for p, _ in hits:
            band = [(q, c) for q, c in hits if abs(q.yc - p.yc) < 1.5 * height]
            if len({c for _, c in band}) > len({c for _, c in best_band}):
                best_band = band
        if len({c for _, c in best_band}) < 3:
            return None
        lefts: dict[str, float] = {}
        for q, c in best_band:
            lefts[c] = min(lefts.get(c, q.x0), q.x0)
        lefts["_bottom"] = max(q.y1 for q, _ in best_band)
        return lefts

    def extract(self, path: Path, schema: dict) -> Extraction:
        pages = load_pages(path, self.cfg["render_dpi"])
        return self.rebuild([self._pieces(img) for img in pages], schema)

    def rebuild(self, page_pieces: list[list[_Piece]], schema: dict) -> Extraction:
        """The table and single fields from each page's OCR pieces (already
        straightened by _pieces). Split from extract() so callers can cache OCR."""
        columns = schema["table"]["columns"]
        multiline = {c for c, s in columns.items() if s.get("multiline")}
        min_cells = schema["table"].get("min_cells_per_row", 3)
        tol = self.cfg["column_tolerance"]
        rows: list[dict[str, Cell]] = []
        outside: list[tuple[int, _Piece]] = []  # text not in the table: searched for the single fields
        notes: list[str] = []
        lefts = None
        for pno, pieces in enumerate(page_pieces, start=1):
            if not pieces:
                notes.append(f"page {pno}: no text found")
                continue
            h = statistics.median(p.y1 - p.y0 for p in pieces)
            found = self._header(pieces, columns, h)
            if found:
                lefts = found
            elif lefts is None:
                notes.append(f"page {pno}: table header not found")
                outside += [(pno, p) for p in pieces]
                continue
            else:
                notes.append(f"page {pno}: no header row; used the previous page's column positions")
            top = found["_bottom"] if found else -1e9
            # Columns in left-to-right order; the first column (often an unlabelled
            # "#") starts at the page edge if its header wasn't read.
            order = [c for c in columns if c in lefts]
            order.sort(key=lambda c: lefts[c])
            first = next(iter(columns))
            if first not in lefts:
                order.insert(0, first)
            starts = {c: (lefts[c] if c in lefts else -1e9) for c in order}

            def column_of(p: _Piece) -> str:
                col = order[0]
                for c in order:
                    if p.x0 >= starts[c] - tol * h:
                        col = c
                return col

            body = [p for p in pieces if p.y0 > top - 0.2 * h]  # header words end at `top`
            outside += [(pno, p) for p in pieces if p.y0 <= top - 0.2 * h]

            # Rows: group the single-line columns by height, then attach the
            # multi-line ones (e.g. a scheme name wrapped over two lines) to the nearest row.
            single = sorted((p for p in body if column_of(p) not in multiline), key=lambda p: p.yc)
            groups: list[list[_Piece]] = []
            for p in single:
                if groups and p.yc - statistics.mean(q.yc for q in groups[-1]) < 0.6 * h:
                    groups[-1].append(p)
                else:
                    groups.append([p])
            centres = [statistics.mean(q.yc for q in g) for g in groups]
            for p in body:
                if column_of(p) in multiline and centres:
                    i = min(range(len(centres)), key=lambda k: abs(centres[k] - p.yc))
                    if abs(centres[i] - p.yc) < 1.5 * h:
                        groups[i].append(p)
                    else:
                        outside.append((pno, p))
            for g in groups:
                cells: dict[str, list[_Piece]] = {}
                for p in g:
                    cells.setdefault(column_of(p), []).append(p)
                if len(cells) < min_cells:  # footers, page numbers, stamps
                    outside += [(pno, p) for p in g]
                    continue
                row = {}
                for c, ps in cells.items():
                    lines: list[list[_Piece]] = []  # wrapped lines top to bottom, words left to right
                    for p in sorted(ps, key=lambda p: p.yc):
                        if lines and p.yc - lines[-1][0].yc < 0.5 * h:
                            lines[-1].append(p)
                        else:
                            lines.append([p])
                    ordered = [p for ln in lines for p in sorted(ln, key=lambda p: p.x0)]
                    row[c] = Cell(" ".join(p.text for p in ordered), min(p.score for p in ps), pno,
                                  ordered)
                rows.append(row)

        fields: dict[str, Cell] = {}
        outside.sort(key=lambda it: (it[0], it[1].yc, it[1].x0))
        for name, spec in schema.get("fields", {}).items():
            rx = re.compile(spec["pattern"], re.I)
            for pno, p in outside:
                m = rx.search(p.text)
                if m:
                    fields[name] = Cell(m.group(1).strip(), p.score, pno)
                    break
        return Extraction(self.name, len(page_pieces), fields, rows, notes)


# ---------------------------------------------------------------- sarvam engine

def _load_env_key(name: str = "SARVAM_API_KEY") -> str | None:
    if name in os.environ:
        return os.environ[name]
    env = Path(__file__).with_name(".env")
    if env.is_file():
        for line in env.read_text(encoding="utf-8").splitlines():
            key, sep, value = line.partition("=")
            if sep and key.strip() == name and not line.lstrip().startswith("#"):
                return value.strip()
    return None


class SarvamEngine:
    """Sarvam Document Intelligence (schema extraction). Sends the document to
    Sarvam's cloud, so it stays off until documents.sarvam.enabled is true."""
    name = "sarvam"

    def __init__(self, cfg: dict):
        if not cfg.get("enabled"):
            raise SystemExit("The Sarvam engine is disabled (documents.sarvam.enabled: false). "
                             "Nothing was sent. Use documents.engine: local.")
        key = _load_env_key()
        if not key:
            raise SystemExit("SARVAM_API_KEY is not set (environment or .env).")
        from sarvamai import SarvamAI
        self.client = SarvamAI(api_subscription_key=key)
        self.cfg = cfg

    @staticmethod
    def json_schema(schema: dict) -> dict:
        props = {name: {"type": "string", "description": spec["description"]}
                 for name, spec in schema.get("fields", {}).items()}
        cols = {name: {"type": "string", "description": spec["description"]}
                for name, spec in schema["table"]["columns"].items()}
        props["rows"] = {"type": "array", "description": schema["table"]["description"],
                         "items": {"type": "object", "properties": cols}}
        return {"type": "object", "properties": props}

    def extract(self, path: Path, schema: dict) -> Extraction:
        mime = {".pdf": "application/pdf", ".png": "image/png"}.get(path.suffix.lower(), "image/jpeg")
        with open(path, "rb") as f:
            job = self.client.doc_ai.extract(file=[(path.name, f, mime)],
                                             schema=json.dumps(self.json_schema(schema)),
                                             output_format="json")
        deadline = time.monotonic() + self.cfg["timeout_seconds"]
        while True:
            status = self.client.doc_ai.get_status(job_id=job.job_id).status
            if status in ("completed", "partially_completed", "failed", "rejected"):
                break
            if time.monotonic() > deadline:
                raise RuntimeError(f"Sarvam job still {status} after {self.cfg['timeout_seconds']} s")
            time.sleep(self.cfg["poll_seconds"])
        if status in ("failed", "rejected"):
            raise RuntimeError(f"Sarvam job {status}")
        result = self.client.doc_ai.get_results(job_id=job.job_id).result
        if isinstance(result, str):
            result = json.loads(result)
        def text(v):
            return Cell("" if v is None else str(v).strip())
        fields = {k: text(v) for k, v in result.items() if k != "rows"}
        rows = [{k: text(v) for k, v in r.items()} for r in result.get("rows") or []]
        notes = [] if status == "completed" else [f"Sarvam job {status}"]
        return Extraction(self.name, 0, fields, rows, notes)
