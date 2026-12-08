"""Check declaration forms against the partner workbooks.

    python check_declarations.py                 every downloaded form
    python check_declarations.py --limit 3       the first 3 downloaded forms only
    python check_declarations.py --no-cache      re-run OCR even for forms read before

Inputs (written by tools/download_declarations.py, all gitignored):
  work/declaration_files.csv   file index, file ID, local file, download status
  work/declaration_rows.csv    which Excel row (workbook, sheet, row) links to which file
  samples/declarations/        the downloaded forms

For every form: load its pages (PDF or image), turn them upright, read them with
local RapidOCR, rebuild the table (rows by vertical position, columns by header
words), classify the form as a beneficiary list or a letter, and extract the
fields. Then every Excel row linked to the form is looked for in it: tolerant name
match with the phone number as a second signal, then scheme and DOB compared.

Nothing is auto-corrected: values are shown exactly as read. Every threshold lives
in config.yaml (declaration_check). Until the accuracy has been measured
(declaration_check.measured), outcomes that would FAIL are FLAGs.

Output: one Excel report in reports/declarations/ (gitignored: it holds names,
phone numbers and DOBs). The console shows counts only.

All logic is in functions that take paths/data and return results, with no
printing, so a web front end can call them later; main() is a thin CLI.
"""
from __future__ import annotations

import argparse
import csv
import difflib
import hashlib
import json
import re
import statistics
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent
PASS, FLAG, FAIL = "PASS", "FLAG", "FAIL"
SEVERITY = {PASS: 0, FLAG: 1, FAIL: 2}
FILLS = {PASS: "C6EFCE", FLAG: "FFEB9C", FAIL: "FFC7CE"}
MATCHED = {"Found", "Similar name", "Weak match (short name)", "Found by phone only"}
OK_DOWNLOAD = {"downloaded", "skipped_existing", "from_zip"}
OCR_VERSION = 2
INDIC = re.compile(r"[ऀ-෿]")
DATE_RE = re.compile(r"\b(\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{4}-\d{1,2}-\d{1,2}|"
                     r"\d{1,2}[ -](?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[ -]\d{2,4})\b",
                     re.I)


def worst(*statuses: str) -> str:
    return max((s for s in statuses if s), key=lambda s: SEVERITY[s], default=PASS)


# ================================================================ data

@dataclass
class FormRow:
    page: int
    cells: dict                    # column -> text as read
    confidence: float | None
    number: int = 0                # 1-based position among the file's extracted rows
    original: dict = field(default_factory=dict)   # column -> text in its own script (Indian-script forms)


@dataclass
class FormFile:
    index: int
    file_id: str
    local_file: str
    download_status: str
    kind: str = "not_checked"      # list | letter | skipped | unreadable | not_downloaded | not_checked
    pages: int = 0
    rotations: list = field(default_factory=list)
    columns_found: list = field(default_factory=list)
    rows: list = field(default_factory=list)          # FormRow
    lines: list = field(default_factory=list)         # (page, text): every line, table or not
    mean_confidence: float | None = None
    letter: dict = field(default_factory=dict)        # date, declared_count, signatory, signed
    notes: list = field(default_factory=list)
    line_mode: bool = False        # no table header: each text line is a row
    script: str = "english"        # english, or the Indian script it was read in (devanagari, tamil, ...)
    skip_reason: str = ""
    orig_lines: list = field(default_factory=list)    # lines in their own script (Indian-script forms)
    read_by: str = "RapidOCR"      # RapidOCR (local) or Sarvam (cloud, declaration_check.sarvam)
    handwritten: bool | None = None                   # as reported by Sarvam


@dataclass
class ExcelRow:
    workbook: str
    file: str
    sheet: str
    row: int
    file_id: str
    name: str = ""
    scheme: str = ""
    dob: object = None
    phone: str = ""
    facilitator: str = ""


@dataclass
class RowResult:
    excel: ExcelRow
    file_index: int | None
    status: str
    result: str
    reasons: list = field(default_factory=list)
    name_score: float | None = None
    name_tokens: int = 0
    form_row: FormRow | None = None
    phone_match: str = ""           # exact | differs | not on form | not in Excel | ""
    name_only_match: bool = False
    other_file_index: int | None = None
    scheme_result: str = ""
    scheme_read: str = ""
    dob_result: str = ""
    dob_read: str = ""


# ================================================================ config

def load_config(path: Path) -> dict:
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def result_for(status: str, cfg: dict) -> str:
    r = cfg["status_result"].get(status, FLAG)
    if r == FAIL and not cfg.get("measured", False):
        return FLAG
    return r


# ================================================================ text helpers

def digits(s) -> str:
    return re.sub(r"\D", "", "" if s is None else str(s))


def norm_phone(s) -> str:
    """The 10-digit Indian mobile number in s, or '' if there isn't exactly one."""
    if isinstance(s, float) and s.is_integer():
        s = int(s)
    text = "" if s is None else str(s)
    rx = r"(?<!\d)(?:\+?91[\s-]?|0)?([6-9]\d{9})(?!\d)"
    # As written first (a serial number, a space, then the phone); only if that finds
    # nothing, join digit groups split by spaces or dashes (a phone written as 5 + 5 digits).
    found = set(re.findall(rx, text)) or set(re.findall(rx, re.sub(r"(?<=\d)[\s-](?=\d)", "",
                                                                    text)))
    return found.pop() if len(found) == 1 else ""


def norm_name(s: str, mcfg: dict) -> list[str]:
    s = re.sub(r"[^a-z ]", " ", (s or "").lower().replace(".", ". "))
    titles = set(mcfg.get("titles", []))
    abbr = {k.rstrip("."): v for k, v in (mcfg.get("abbreviations") or {}).items()}
    out = []
    for t in s.split():
        if t in titles:
            continue
        out.append(abbr.get(t, t))
    return out


def _ratio(a: str, b: str) -> float:
    return difflib.SequenceMatcher(None, a, b).ratio() if a and b else 0.0


def name_similarity(expected: list[str], candidate: list[str]) -> tuple[float, int]:
    """(score 0..1, how many expected words have a close word in the candidate).
    Score is the best of: whole string, words sorted, and the best window of the
    candidate's words the size of the expected name (text glued onto the name)."""
    if not expected or not candidate:
        return 0.0, 0
    e, c = " ".join(expected), " ".join(candidate)
    score = max(_ratio(e, c), _ratio(" ".join(sorted(expected)), " ".join(sorted(candidate))))
    n = len(expected)
    for size in {max(1, n - 1), n, n + 1}:
        if size >= len(candidate):
            continue
        for i in range(len(candidate) - size + 1):
            win = candidate[i:i + size]
            s = max(_ratio(e, " ".join(win)), _ratio(" ".join(sorted(expected)),
                                                     " ".join(sorted(win))))
            # a shorter window can only stand in for the whole name with a penalty
            score = max(score, s * min(1.0, len(" ".join(win)) / max(1, len(e))) ** 0.5
                        if size < n else s)
    tokens = sum(any(_ratio(t, w) >= 0.85 for w in candidate) for t in expected)
    return round(score, 3), tokens


def parse_date_text(text: str, formats: list[str]) -> tuple[date | None, str]:
    """(date, '') or (None, why): 'empty', 'malformed'."""
    t = re.sub(r"\s+", " ", (text or "").strip()).strip(".,")
    if not t:
        return None, "empty"
    m = DATE_RE.search(t)
    cand = m.group(1) if m else t
    for f in formats:
        try:
            return datetime.strptime(cand, f).date(), ""
        except ValueError:
            pass
    return None, "malformed"


def check_dob_value(d: date | None, why: str, min_year: int, today: date) -> str:
    """'' when plausible, else a short reason."""
    if d is None:
        return why or "malformed"
    if d > today:
        return "in the future"
    if d.year < min_year:
        return f"before {min_year}"
    return ""


def excel_dob(v, formats) -> tuple[date | None, str]:
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, "empty"
    if isinstance(v, datetime):
        return v.date(), ""
    if isinstance(v, date):
        return v, ""
    if isinstance(v, (int, float)):
        return None, "a number, not a date"
    return parse_date_text(str(v), formats)


def scheme_similarity(excel: str, form: str) -> float:
    """How well the form's scheme text agrees with the Excel scheme: the best of the
    whole-string similarity and the share of the Excel scheme's words (2+ letters)
    that have a close word on the form (adjacent form words also tried joined, so
    'e shram' meets 'eshram'). Spelling differences such as 'sharam'/'shram' agree;
    a different scheme ('caste' vs 'resident certificate') does not."""
    na = re.sub(r"[^a-z0-9 ]", " ", (excel or "").lower()).split()
    nb = re.sub(r"[^a-z0-9 ]", " ", (form or "").lower()).split()
    if not na or not nb:
        return 0.0
    ja, jb = " ".join(na), " ".join(nb)
    if ja in jb or jb in ja:
        return 1.0
    whole = max(_ratio(ja, jb), _ratio(" ".join(sorted(set(na))), " ".join(sorted(set(nb)))))
    words = [w for w in na if len(w) >= 2]
    if not words:
        return whole
    pool = nb + [a + b for a, b in zip(nb, nb[1:])]
    hit = sum(any(_ratio(w, p) >= 0.8 or (len(w) >= 4 and w in p) for p in pool)
              for w in words)
    return max(whole, hit / len(words))


# ================================================================ reading a form

class Reader:
    """Local RapidOCR with page orientation, upscaling and an OCR cache.

    Two recognition models, both offline: 'en' (RapidOCR's default, Latin script)
    for every form, and 'hi' (PP-OCRv5 Devanagari) as a second pass for forms the
    English model can't read. Hindi text is transliterated to English letters for
    matching only (translit.py); the Hindi as read is kept for the report."""

    def __init__(self, cfg: dict, cache_dir: Path | None):
        self.cfg = cfg
        self.engines: dict = {}
        self.cache_dir = cache_dir
        o = cfg["ocr"]
        # Bump OCR_VERSION when the page reading changes, so old cache entries are redone.
        self.settings_key = hashlib.sha1(json.dumps([OCR_VERSION, o], sort_keys=True)
                                         .encode()).hexdigest()[:10]

    def engine(self, lang: str = "en"):
        if lang not in self.engines:
            from doc_extract import LocalEngine
            o = self.cfg["ocr"]
            eng = LocalEngine({"min_confidence": o["min_confidence"],
                               "slope_strip_rows": o["slope_strip_rows"],
                               "column_tolerance": o["column_tolerance"],
                               "render_dpi": o["render_dpi"]})
            if lang != "en":
                import logging
                from rapidocr import RapidOCR
                from rapidocr.utils.typings import LangRec, ModelType, OCRVersion
                spec = self.cfg["indic"]["scripts"][lang]
                logging.disable(logging.INFO)
                eng.ocr = RapidOCR(params={"Rec.lang_type": LangRec(spec["model"]),
                                           "Rec.model_type": ModelType.MOBILE,
                                           "Rec.ocr_version": OCRVersion(spec["version"])})
                logging.disable(logging.NOTSET)
            self.engines[lang] = eng
        return self.engines[lang]

    # ---- OCR (cached)
    def _ocr_page(self, img, lang: str):
        from PIL import Image
        o = self.cfg["ocr"]
        eng = self.engine(lang)
        if min(img.size) < o["upscale_below_px"]:
            img = img.resize((img.width * 2, img.height * 2), Image.LANCZOS)

        ps = eng._pieces(img)
        conf = statistics.mean(p.score for p in ps) if ps else 0.0
        words = [p for p in ps if len(p.text) >= 3]
        tall = (sum((p.y1 - p.y0) > 1.5 * (p.x1 - p.x0) for p in words) / len(words)
                if words else 0.0)
        if tall <= 0.5 and conf >= o["try_rotation_below_conf"]:
            return 0, ps
        # Sideways (text runs vertically) or poorly read: score the four orientations
        # with RapidOCR's per-line flip turned off, so upside-down text scores low.
        angle = max((0, 90, 180, 270), key=lambda a: self._upright_weight(
            img.rotate(a, expand=True) if a else img, eng))   # PIL rotates anticlockwise
        if angle == 0:
            return 0, ps
        return angle, eng._pieces(img.rotate(angle, expand=True))

    @staticmethod
    def _upright_weight(img, eng) -> float:
        import numpy as np
        small = img if max(img.size) <= 1600 else img.resize(
            (img.width * 1600 // max(img.size), img.height * 1600 // max(img.size)))
        r = eng.ocr(np.array(small), use_cls=False)
        if r.txts is None:
            return 0.0
        total = 0.0
        for t, s, b in zip(r.txts, r.scores, r.boxes):
            b = np.asarray(b, float)
            w, h = np.ptp(b[:, 0]), np.ptp(b[:, 1])
            if w > h:                                   # horizontal lines only
                total += float(s) * len(t.strip())
        return total

    def pieces(self, path: Path, use_cache: bool = True, lang: str = "en"):
        """[(rotation, [pieces])] per page, from the cache when the file is unchanged.
        English results keep the original cache name and key, so existing caches stay valid."""
        from doc_extract import _Piece, load_pages
        st = path.stat()
        key = f"{st.st_size}-{int(st.st_mtime)}-{self.settings_key}"
        if lang != "en":
            key += f"-{lang}"
        suffix = ".json" if lang == "en" else f".{lang}.json"
        cache = self.cache_dir / f"{path.stem}{suffix}" if self.cache_dir else None
        if use_cache and cache and cache.is_file():
            try:
                data = json.loads(cache.read_text(encoding="utf-8"))
                if data.get("key") == key:
                    return [(p["rotation"], [_Piece(*x) for x in p["pieces"]])
                            for p in data["pages"]]
            except (ValueError, KeyError, TypeError):
                pass
        pages = []
        for img in load_pages(path, self.cfg["ocr"]["render_dpi"]):
            pages.append(self._ocr_page(img, lang))
        if cache:
            cache.parent.mkdir(parents=True, exist_ok=True)
            tmp = cache.with_suffix(".tmp")
            tmp.write_text(json.dumps({"key": key, "pages": [
                {"rotation": r, "pieces": [[p.text, p.score, p.x0, p.y0, p.x1, p.y1] for p in ps]}
                for r, ps in pages]}, ensure_ascii=False), encoding="utf-8")
            tmp.replace(cache)
        return pages

    # ---- whole form
    def read(self, ff: FormFile, path: Path, use_cache: bool = True) -> FormFile:
        cfg = self.cfg
        text_layer = pdf_text_layer(path)
        if text_layer and share(INDIC, text_layer) > cfg["language"]["max_indic_share"]:
            ff.notes.append("text layer is mostly Indian script")
            return self._try_indic(ff, path, use_cache, 0.0) or self._skip(ff)
        pages = self.pieces(path, use_cache)
        ff.pages = len(pages)
        ff.rotations = [r for r, _ in pages]
        all_pieces = [p for _, ps in pages for p in ps]
        if not all_pieces:
            ff.notes.append("English OCR: no text found on any page")
            return self._try_indic(ff, path, use_cache, 0.0) or self._skip(ff)
        ff.mean_confidence = round(statistics.mean(p.score for p in all_pieces), 3)
        text = "".join(p.text for p in all_pieces)
        letters = sum(ch.isalpha() and ch.isascii() for ch in text)
        nonspace = sum(not ch.isspace() for ch in text) or 1
        lang = cfg["language"]
        # Judge the English reading by its letters only: digits (phone numbers) read
        # well whatever the script, so they can hide a page of unread Hindi.
        words = [p for p in all_pieces if sum(c.isascii() and c.isalpha() for c in p.text) >= 2]
        word_conf = statistics.mean(p.score for p in words) if words else 0.0
        letters_pp = letters / max(1, len(pages))
        unreadable = share(INDIC, text) > lang["max_indic_share"] or (
            ff.mean_confidence < lang["min_mean_confidence"]
            and letters / nonspace < lang["min_letter_share"]) or (
            nonspace / max(1, len(pages)) < lang["min_chars_per_page"]
            and ff.mean_confidence < lang["low_text_max_confidence"])
        doubtful = unreadable or word_conf < lang["min_word_confidence"] \
            or letters_pp < lang["min_letters_per_page"]
        if doubtful:
            ff.notes.append(f"English OCR: {letters_pp:.0f} letters per page, word confidence "
                            f"{word_conf:.2f}")
            first = pages[0][1]
            en_weight = sum(p.score * len(p.text) for p in first
                            if sum(c.isascii() and c.isalpha() for c in p.text) >= 2)
            done = self._try_indic(ff, path, use_cache, en_weight)
            if done is not None:
                return done
            if unreadable:
                return self._skip(ff)
        return self._classify(ff, pages, {})

    @staticmethod
    def _skip(ff: FormFile) -> FormFile:
        ff.kind = "skipped"
        ff.skip_reason = ff.skip_reason or ("probably handwritten, or a script with no model "
                                            "(neither English nor Indian-script OCR reads it)")
        return ff

    def _probe(self, path: Path, use_cache: bool) -> dict:
        """{script: weight} from reading the first page with each Indian-script model
        (weight = OCR score x characters, counting only text in that script). Cached."""
        from doc_extract import load_pages
        from translit import script_share
        scripts = self.cfg["indic"]["scripts"]
        st = path.stat()
        key = f"{st.st_size}-{int(st.st_mtime)}-{self.settings_key}-{sorted(scripts)}"
        cache = self.cache_dir / f"{path.stem}.probe.json" if self.cache_dir else None
        if use_cache and cache and cache.is_file():
            try:
                data = json.loads(cache.read_text(encoding="utf-8"))
                if data.get("key") == key:
                    return data["weights"]
            except (ValueError, KeyError, TypeError):
                pass
        img = load_pages(path, self.cfg["ocr"]["render_dpi"])[0]
        weights = {}
        for name in scripts:
            _, ps = self._ocr_page(img, name)
            weights[name] = round(sum(p.score * len(p.text) for p in ps
                                      if script_share(p.text, name) > 0.5), 1)
        if cache:
            cache.parent.mkdir(parents=True, exist_ok=True)
            cache.write_text(json.dumps({"key": key, "weights": weights}), encoding="utf-8")
        return weights

    def _try_indic(self, ff: FormFile, path: Path, use_cache: bool,
                   en_weight: float) -> FormFile | None:
        """Second pass for a form the English model reads badly: find which Indian
        script it is in (Hindi, Tamil, Telugu, Kannada: the offline models RapidOCR
        has), and if that model reads the first page clearly better than the English
        one (`indic.beat_english` times its weight), read the form with it,
        transliterate for matching and classify it like any form. Returns None when
        no Indian script does better (the caller keeps or skips the English reading);
        a skipped FormFile when the script is found but reads too poorly."""
        if not self.cfg["indic"].get("enabled", True):
            ff.skip_reason = "not English (English-only run): left for Sarvam"
            return None
        from doc_extract import _Piece
        from translit import script_share, to_latin
        h = self.cfg["indic"]
        if not h.get("enabled", False):
            ff.skip_reason = "not read: English OCR fails and the Indian-script pass is off"
            return None
        weights = self._probe(path, use_cache)
        script = max(weights, key=weights.get) if weights else None
        ff.notes.append("first-page reading weight: english " + f"{en_weight:.0f}, " +
                        ", ".join(f"{k} {v:.0f}" for k, v in weights.items()))
        if not script or weights[script] <= max(0.0, en_weight) * h["beat_english"] \
                or weights[script] <= 0:
            return None
        pages = self.pieces(path, use_cache, script)
        all_pieces = [p for _, ps in pages for p in ps]
        text = "".join(p.text for p in all_pieces)
        nonspace = sum(not ch.isspace() for ch in text)
        share_ = script_share(text, script)
        conf = statistics.mean(p.score for p in all_pieces) if all_pieces else 0.0
        per_page = nonspace / max(1, len(pages))
        ff.notes.append(f"{script} OCR: {per_page:.0f} characters per page, {share_:.0%} "
                        f"{script} letters, mean confidence {conf:.2f}")
        if share_ < h["min_script_share"] or per_page < h["min_chars_per_page"] \
                or conf < h["min_confidence"]:
            ff.kind = "skipped"
            ff.skip_reason = (f"probably handwritten: closest script {script}, but it "
                              "doesn't read well")
            return ff
        ff.kind, ff.script = "not_checked", script
        ff.pages, ff.rotations = len(pages), [r for r, _ in pages]
        ff.mean_confidence = round(conf, 3)
        original: dict[int, str] = {}
        latin_pages = []
        for rot, ps in pages:
            out = []
            for p in ps:
                q = _Piece(to_latin(p.text), p.score, p.x0, p.y0, p.x1, p.y1)
                original[id(q)] = p.text
                out.append(q)
            latin_pages.append((rot, out))
        return self._classify(ff, latin_pages, original)

    def _classify(self, ff: FormFile, pages, original: dict) -> FormFile:
        """Rebuild the table and decide list / letter. `original` maps a transliterated
        piece to the Hindi it was read as (empty for English forms)."""
        from doc_extract import _Piece
        cfg = self.cfg
        orig_lines = []
        for pno, (_, ps) in enumerate(pages, start=1):
            ff.lines += [(pno, t) for t in group_lines(ps)]
            if original:          # same positions, so the lines line up one to one
                orig_lines += group_lines([_Piece(original.get(id(p), p.text), p.score, p.x0,
                                                  p.y0, p.x1, p.y1) for p in ps])
        ff.orig_lines = orig_lines
        columns = cfg["form_columns"]
        if original:              # Indian-script form: add its transliterated header words
            extra = cfg["indic"].get("header_words", {})
            columns = {c: {**spec, "header": list(spec.get("header", [])) + extra.get(c, [])}
                       for c, spec in columns.items()}
        schema = {"table": {"columns": columns,
                            "min_cells_per_row": cfg["min_cells_per_row"]}}
        ex = self.engine("en").rebuild([ps for _, ps in pages], schema)
        cols = Counter(c for r in ex.rows for c in r)
        ff.columns_found = sorted(cols)
        ff.notes += [n for n in ex.notes if "header" in n]
        n = 0
        for r in ex.rows:
            if not any(c in r for c in ("name", "phone")):
                continue
            n += 1
            confs = [c.confidence for c in r.values() if c.confidence is not None]
            page = next((c.page for c in r.values() if c.page), 0)
            orig = ({c: " ".join(original.get(id(p), p.text) for p in (v.parts or []))
                     for c, v in r.items()} if original else {})
            ff.rows.append(FormRow(page, {c: v.text for c, v in r.items()},
                                   round(min(confs), 3) if confs else None, n, orig))
        if ff.rows and "name" in cols:
            ff.kind = "list"
        else:
            # No table header recognised (e.g. OCR merged the header cells). A form with
            # many lines, or several phone numbers, is still a list: match line by line.
            phones = sum(bool(norm_phone(t)) for _, t in ff.lines)
            lcfg = cfg["letter"]
            if len(ff.lines) >= lcfg["max_lines"] or phones >= lcfg["max_phone_lines"]:
                ff.kind, ff.line_mode = "list", True
                ff.rows = [FormRow(pg, {"name": t, **({"phone": norm_phone(t)}
                                                      if norm_phone(t) else {})}, None, n,
                                   {"name": orig_lines[n - 1]} if orig_lines else {})
                           for n, (pg, t) in enumerate(ff.lines, start=1)]
                ff.columns_found = ["name"] + (["phone"] if phones else [])
                ff.notes.append("no table header recognised: matched line by line "
                                "(scheme and DOB can't be compared)")
            else:
                ff.kind = "letter"
        ff.letter = read_letter(ff.lines, cfg["letter"], cfg["matching"]["dob_formats"])
        return ff


# ================================================================ PaddleOCR-VL (local)

_VL_CELL = re.compile(r"<(fcel|ecel|lcel|ucel|xcel)>([^<]*)")


def parse_vl_table(text: str) -> list[list[str]]:
    """PaddleOCR-VL table answer (OTSL: <fcel>text = cell, <ecel> = empty cell,
    <lcel>/<ucel>/<xcel> = continuation of a merged cell, <nl> = end of row)
    -> rows of cell texts. Merged-cell continuations become empty cells."""
    rows = []
    for line in text.split("<nl>"):
        cells = [(t.strip() if k == "fcel" else "") for k, t in _VL_CELL.findall(line)]
        if any(cells):
            rows.append(cells)
    return rows


def vl_header(row: list[str], columns: dict) -> dict[int, str]:
    """Cell index -> column name, if this row looks like the table's header row
    (at least 2 different columns recognised, one of them name or phone)."""
    found: dict[int, str] = {}
    for i, cell in enumerate(row):
        words = re.sub(r"\s+", " ", cell.lower()).strip()
        best, best_r = None, 0.0
        for col, spec in columns.items():
            for kw in spec.get("header", []):
                r = difflib.SequenceMatcher(None, words, kw.lower()).ratio()
                if r > best_r:
                    best, best_r = col, r
        if best and best_r >= 0.7 and best not in found.values():
            found[i] = best
    cols = set(found.values())
    return found if len(cols) >= 2 and cols & {"name", "phone"} else {}


def apply_vl(ff: FormFile, data: dict, cfg: dict) -> FormFile:
    """Fill a form from cached PaddleOCR-VL answers (vl_reader.py), exactly as read."""
    columns = cfg["form_columns"]
    pages = sorted(data.get("pages", []), key=lambda p: p["page"])
    ff.rows, ff.lines, ff.line_mode = [], [], False
    ff.pages = len(pages)
    mapping: dict[int, str] = {}
    width = 0
    for pg in pages:
        p = pg["page"]
        if pg.get("prompt") != "Table Recognition:":
            ff.lines += [(p, t.strip()) for t in pg.get("text", "").splitlines() if t.strip()]
            continue
        for cells in parse_vl_table(pg.get("text", "")):
            ff.lines.append((p, " ".join(c for c in cells if c)))
            head = vl_header(cells, columns)
            if head:
                mapping, width = head, len(cells)
                continue
            if not mapping or len(cells) < max(2, width - 2):
                continue                                  # title lines, totals, stray text
            row = {mapping[i]: c for i, c in enumerate(cells) if i in mapping and c}
            if len(row) < cfg["min_cells_per_row"] or not (row.get("name") or row.get("phone")):
                continue
            ff.rows.append(FormRow(p, row, None, len(ff.rows) + 1))
    ff.columns_found = sorted({c for fr in ff.rows for c in fr.cells})
    from translit import script_share
    text = " ".join(t for _, t in ff.lines)
    shares = {s: script_share(text, s) for s in ("devanagari", "tamil", "telugu", "kannada",
                                                 "malayalam", "bengali", "gujarati")}
    best = max(shares, key=shares.get)
    ff.script = best if shares[best] >= cfg["indic"]["min_script_share"] else "english"
    ff.kind = "list" if ff.rows else "letter"
    ff.read_by, ff.skip_reason = "PaddleOCR-VL", ""
    ff.letter = read_letter(ff.lines, cfg["letter"], cfg["matching"]["dob_formats"])
    hit = sum(bool(pg.get("hit_limit")) for pg in pages)
    ff.notes.append(f"read by PaddleOCR-VL: {len(pages)} pages, {len(ff.rows)} rows"
                    + (f", {hit} page(s) cut off at the length limit" if hit else ""))
    return ff


def vl_answer(cache_dir: Path, path: Path) -> dict | None:
    """The cached PaddleOCR-VL answer for a file, if every page has been read."""
    c = cache_dir / f"{path.stem}.vl.json"
    if not c.is_file():
        return None
    data = json.loads(c.read_text(encoding="utf-8"))
    n = 1
    if path.suffix.lower() == ".pdf":
        import pypdfium2 as pdfium
        n = len(pdfium.PdfDocument(str(path)))
    return data if len({p["page"] for p in data.get("pages", [])}) >= n else None


# ================================================================ Sarvam (cloud)

_TEXT = {"type": "string"}
SARVAM_SCHEMA = {
    "type": "object",
    "properties": {
        "document_type": {**_TEXT, "enum": ["beneficiary_list", "letter", "other"],
                          "description": "beneficiary_list if the document lists people one "
                                         "per row or line; letter if it is a letter or "
                                         "certificate without such a list; other otherwise"},
        "language": {**_TEXT, "description": "Main language of the document, e.g. Telugu"},
        "handwritten": {"type": "boolean",
                        "description": "true if the names or values are handwritten"},
        "letter_date": {**_TEXT, "description": "Date of the letter exactly as written. Empty "
                                                "if none or not legible."},
        "declared_count": {"type": "integer",
                           "description": "Number of beneficiaries the document states in its "
                                          "text, if it states one"},
        "panchayat": {**_TEXT, "description": "Gram panchayat or village named on the document, "
                                              "in English letters"},
        "signed": {"type": "boolean",
                   "description": "true if a signature or an official stamp is present"},
        "rows": {"type": "array",
                 "description": "Every person listed on the document, in order. Empty if the "
                                "document lists nobody.",
                 "items": {"type": "object", "properties": {
                     "name_english": {**_TEXT, "description":
                                      "The person's name spelled in English (Latin) letters: "
                                      "transliterated, never translated. Empty if not legible; "
                                      "do not guess."},
                     "name_original": {**_TEXT, "description":
                                       "The person's name exactly as written, in its original "
                                       "script"},
                     "phone": {**_TEXT, "description": "Mobile number digits as written. Empty "
                                                       "if none or not legible."},
                     "scheme": {**_TEXT, "description": "Government scheme or service named for "
                                                        "this person, in English"},
                     "dob": {**_TEXT, "description": "Date of birth as written. Empty if none."},
                 }}},
    },
}
SARVAM_TERMINAL = ("completed", "partially_completed", "failed", "rejected")


class SarvamStop(Exception):
    """Sending must stop for this run (no credit, no key, not allowed)."""


def wants_sarvam(ff: FormFile, cfg: dict) -> bool:
    """Should this form be read by Sarvam? Only forms the local OCR can't handle:
    read in an Indian script, or skipped as unreadable / probably handwritten."""
    route = cfg["sarvam"]["route"]
    if ff.kind in ("list", "letter") and ff.script != "english":
        return "indic" in route
    return ff.kind in ("skipped", "unreadable") and "skipped" in route


class SarvamReader:
    """Reads a declaration form with Sarvam Document AI. This sends the file to
    Sarvam's cloud, so it is used only when declaration_check.sarvam.enabled and
    retention_confirmed are both true. Every answer is cached locally (gitignored),
    so a form is never sent twice. Nothing it reads is printed."""

    def __init__(self, cfg: dict, cache_dir: Path, limit: int | None = None, client=None,
                 max_pages: int | None = None):
        self.cfg, self.scfg = cfg, cfg["sarvam"]
        self.max_pages = max_pages        # page budget for this run (about Rs 1 per page)
        self.cache_dir = cache_dir
        self.limit = self.scfg["max_forms_per_run"] if limit is None else limit
        self._client = client
        self.sent = self.cached = self.failed = self.held = self.pages = 0
        self.stopped = ""             # why sending stopped for this run, if it did

    def cache_path(self, path: Path) -> Path:
        return self.cache_dir / f"{path.stem}.sarvam.json"

    def client(self):
        if self._client is None:
            if not (self.scfg.get("enabled") and self.scfg.get("retention_confirmed")):
                raise SarvamStop("Sarvam is off (declaration_check.sarvam.enabled and "
                                 "retention_confirmed must both be true)")
            from doc_extract import _load_env_key
            key = _load_env_key("SARVAM_API_KEY")
            if not key:
                raise SarvamStop("SARVAM_API_KEY is empty in .env")
            from sarvamai import SarvamAI
            self._client = SarvamAI(api_subscription_key=key)
        return self._client

    def fetch(self, path: Path) -> dict:
        """One extract job: upload, wait, fetch. Returns the plain result to cache."""
        c = self.client()
        mime = {".pdf": "application/pdf", ".png": "image/png"}.get(path.suffix.lower(),
                                                                   "image/jpeg")
        kw = {"schema": json.dumps(SARVAM_SCHEMA), "output_format": "json"}
        if self.scfg.get("model"):
            kw["model"] = self.scfg["model"]
        with open(path, "rb") as fh:
            job = c.doc_ai.extract(file=[(f"form{path.suffix.lower()}", fh, mime)], **kw)
        deadline = time.monotonic() + self.scfg["timeout_seconds"]
        while True:
            st = c.doc_ai.get_status(job_id=job.job_id)
            if st.status in SARVAM_TERMINAL:
                break
            if time.monotonic() > deadline:
                raise TimeoutError(f"job still {st.status}")
            time.sleep(self.scfg["poll_seconds"])
        usage = getattr(st, "usage", None)
        pages = (getattr(usage, "pages_succeeded", None) or getattr(usage, "pages_processed", None)
                 or 0) if usage else 0
        if st.status in ("failed", "rejected"):
            raise RuntimeError(f"job {st.status}")
        res = c.doc_ai.get_results(job_id=job.job_id, format="json")
        result = getattr(res, "result", None)
        if isinstance(result, str):
            result = json.loads(result)
        return {"status": st.status, "pages": pages, "result": result or {},
                "annotations": getattr(res, "annotations", None) or {},
                "schema_version": 1, "fetched": datetime.now().isoformat(timespec="seconds")}

    def read(self, ff: FormFile, path: Path, use_cache: bool = True) -> bool:
        """Replace the local reading of `ff` with Sarvam's. False (local reading kept,
        reason in ff.notes) when it wasn't sent or failed."""
        cp = self.cache_path(path)
        if use_cache and cp.is_file():
            data = json.loads(cp.read_text(encoding="utf-8"))
            self.cached += 1
        else:
            if self.stopped:
                self.held += 1
                ff.notes.append(f"Sarvam: not sent ({self.stopped})")
                return False
            if self.sent >= self.limit:
                self.held += 1
                ff.notes.append(f"Sarvam: not sent (limit of {self.limit} forms per run)")
                return False
            if self.max_pages is not None and self.pages + max(1, ff.pages) > self.max_pages:
                self.held += 1
                ff.notes.append(f"Sarvam: not sent (page budget of {self.max_pages} reached)")
                return False
            try:
                data = self.fetch(path)
            except SarvamStop as exc:
                self.stopped = str(exc)
                self.held += 1
                ff.notes.append(f"Sarvam: not sent ({exc})")
                return False
            except Exception as exc:              # never echo: may hold a path or a value
                self.failed += 1
                if getattr(exc, "status_code", None) == 402:
                    self.stopped = "out of Sarvam credit"
                elif getattr(exc, "status_code", None) in (401, 403):
                    self.stopped = "Sarvam refused the key"
                ff.notes.append(f"Sarvam failed ({type(exc).__name__}"
                                + (f" {exc.status_code}" if getattr(exc, "status_code", None)
                                   else "") + "): local reading kept")
                return False
            self.sent += 1
            self.pages += data.get("pages") or 0
            cp.parent.mkdir(parents=True, exist_ok=True)
            cp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        apply_sarvam(ff, data)
        return True


def _confidence(ann, *keys):
    """Confidence for one value from Sarvam's annotations (same shape as the result)."""
    for k in keys:
        if isinstance(ann, dict):
            ann = ann.get(k)
        elif isinstance(ann, list) and isinstance(k, int) and k < len(ann):
            ann = ann[k]
        else:
            return None
    c = ann.get("confidence") if isinstance(ann, dict) else None
    return round(float(c), 3) if isinstance(c, (int, float)) else None


def apply_sarvam(ff: FormFile, data: dict) -> FormFile:
    """Turn a cached Sarvam answer into the form's rows, exactly as read."""
    r = data.get("result") or {}
    ann = data.get("annotations") or {}
    page = 1 if ff.pages <= 1 else 0          # Sarvam doesn't say which page a row is on
    ff.rows, ff.lines, ff.orig_lines, ff.line_mode = [], [], [], False
    for i, row in enumerate(r.get("rows") or []):
        if not isinstance(row, dict):
            continue
        cells = {c: str(row.get(k) or "").strip() for c, k in
                 (("name", "name_english"), ("phone", "phone"), ("scheme", "scheme"),
                  ("dob", "dob"))}
        cells = {c: v for c, v in cells.items() if v}
        if not (cells.get("name") or cells.get("phone")):
            continue
        orig = str(row.get("name_original") or "").strip()
        n = len(ff.rows) + 1
        ff.rows.append(FormRow(page, cells, _confidence(ann, "rows", i, "name_english"), n,
                               {"name": orig} if orig else {}))
        ff.lines.append((page, " ".join(cells.values())))
        ff.orig_lines.append(orig)
    is_list = r.get("document_type") == "beneficiary_list" and ff.rows
    signatory = ""
    if not is_list:
        # A letter: the person or two printed on it (usually the signing official) are not
        # beneficiaries. Keep their names as text to search by name only; no rows, no phones.
        signatory = " / ".join(fr.cells.get("name", "") for fr in ff.rows if fr.cells.get("name"))
        ff.lines = [(pg, fr.cells["name"]) for fr in ff.rows for pg in [fr.page]
                    if fr.cells.get("name")]
        ff.rows = []
    ff.columns_found = sorted({c for fr in ff.rows for c in fr.cells})
    ff.kind = "list" if is_list else "letter"
    count = r.get("declared_count")
    try:
        count = int(count) if count not in (None, "") else None
    except (TypeError, ValueError):
        count = None
    ff.letter = {"date": str(r.get("letter_date") or "").strip(), "declared_count": count,
                 "signatory": signatory, "signed": bool(r.get("signed"))}
    ff.read_by, ff.skip_reason = "Sarvam", ""
    ff.handwritten = r.get("handwritten") if isinstance(r.get("handwritten"), bool) else None
    confs = [fr.confidence for fr in ff.rows if fr.confidence is not None]
    ff.mean_confidence = round(statistics.mean(confs), 3) if confs else None
    ff.notes.append(f"read by Sarvam ({data.get('status', '?')}): "
                    f"{r.get('document_type') or 'type not given'}, {len(ff.rows)} people listed"
                    + (", handwritten" if ff.handwritten else ""))
    return ff


def share(rx: re.Pattern, text: str) -> float:
    chars = [ch for ch in text if not ch.isspace()]
    return sum(bool(rx.match(ch)) for ch in chars) / len(chars) if chars else 0.0


def pdf_text_layer(path: Path) -> str:
    if path.suffix.lower() != ".pdf":
        return ""
    import pypdfium2 as pdfium
    try:
        doc = pdfium.PdfDocument(str(path))
        return "".join(doc[i].get_textpage().get_text_range() for i in range(len(doc)))
    except Exception:
        return ""


def group_lines(pieces) -> list[str]:
    """Every line of text on a page, top to bottom (pieces already straightened)."""
    if not pieces:
        return []
    h = statistics.median(p.y1 - p.y0 for p in pieces)
    lines: list[list] = []
    for p in sorted(pieces, key=lambda p: p.yc):
        if lines and p.yc - statistics.mean(q.yc for q in lines[-1]) < 0.6 * h:
            lines[-1].append(p)
        else:
            lines.append([p])
    return [" ".join(p.text for p in sorted(ln, key=lambda p: p.x0)) for ln in lines]


def read_letter(lines: list[tuple[int, str]], lcfg: dict, formats: list[str]) -> dict:
    """Date, declared count and signatory of a letter-style form, as read."""
    out = {"date": "", "declared_count": None, "signatory": "", "signed": False}
    for _, t in lines:
        m = DATE_RE.search(t)
        if m:
            out["date"] = m.group(1)
            break
    rx = re.compile(lcfg["count_pattern"], re.I)
    for _, t in lines:
        m = rx.search(t)
        if m:
            out["declared_count"] = int(m.group(1))
            break
    words = [w.lower() for w in lcfg["signature_words"]]
    for i, (_, t) in enumerate(lines):
        if any(w in t.lower() for w in words):
            out["signed"] = True
            nxt = [x for _, x in lines[i + 1:i + 3] if x.strip()]
            out["signatory"] = " / ".join(nxt)
    return out


# ================================================================ Excel rows

def _norm_header(s) -> str:
    return re.sub(r"[\s_:./\-]+", " ", str(s or "")).strip().lower()


def load_excel_rows(rows_csv: Path, base: Path, fields: dict) -> list[ExcelRow]:
    """The linked Excel rows with their name, scheme, DOB and phone, read from the
    workbooks named in rows_csv (only the rows listed there)."""
    import warnings
    import openpyxl
    links = list(csv.DictReader(open(rows_csv, newline="", encoding="utf-8")))
    by_book: dict[tuple, dict[int, list[dict]]] = defaultdict(lambda: defaultdict(list))
    for r in links:
        by_book[(r["workbook"], r["file"], r["sheet"], int(r["header_row"]))][int(r["row"])].append(r)
    out: list[ExcelRow] = []
    for (wb_name, file, sheet, header_row), rows in by_book.items():
        path = base / file                        # relative to the repo, or absolute
        if not path.is_file():
            raise SystemExit(f"Workbook for '{wb_name}' not found ({Path(file).name}); re-run "
                             "the download helper (it records the workbook paths).")
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet]
        header = next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
        col = {}
        for f, names in fields.items():
            wanted = [_norm_header(n) for n in names]
            for w in wanted:
                idx = [i for i, h in enumerate(header) if _norm_header(h) == w]
                if idx:
                    col[f] = idx[0]
                    break
        last = max(rows)
        for i, vals in enumerate(ws.iter_rows(min_row=header_row + 1, max_row=last,
                                              values_only=True), start=header_row + 1):
            if i not in rows:
                continue
            get = lambda f: vals[col[f]] if f in col and col[f] < len(vals) else None  # noqa: E731
            for link in rows[i]:
                out.append(ExcelRow(wb_name, file, sheet, i, link["file_id"],
                                    str(get("name") or "").strip(),
                                    str(get("scheme") or "").strip(), get("dob"),
                                    norm_phone(get("phone")),
                                    str(get("facilitator") or "").strip()))
        wb.close()
    return out


# ================================================================ matching

def match_rows(excel_rows: list[ExcelRow], ff: FormFile, cfg: dict,
               today: date | None = None) -> list[RowResult]:
    """Look for each Excel row linked to this form in the form's rows."""
    today = today or date.today()
    m = cfg["matching"]
    out = []
    if ff.kind not in ("list", "letter"):
        status = {"letter": "Letter only", "skipped": "Skipped (non-English or unreadable)",
                  "unreadable": "Skipped (non-English or unreadable)",
                  "not_checked": "Not checked"}.get(ff.kind)
        if ff.kind == "not_downloaded":
            status = {"dead_link": "Dead link", "no_access": "No access"}.get(
                ff.download_status, "Not downloaded")
        for x in excel_rows:
            out.append(RowResult(x, ff.index, status, result_for(status, cfg),
                                 [f"form: {ff.kind.replace('_', ' ')}"
                                  + (f" ({ff.download_status})" if ff.kind == "not_downloaded"
                                     else "")]))
        return out

    if ff.kind == "list" and not ff.line_mode:
        reassign_columns(excel_rows, ff, m)
    prepared = []
    for fr in ff.rows:
        cand = norm_name(fr.cells.get("name", ""), m)
        ph = norm_phone(fr.cells.get("phone", "")) or norm_phone(" ".join(fr.cells.values()))
        prepared.append((fr, cand, ph))
    form_has = columns_on_form(ff, m)
    line_tokens = [(pg, norm_name(t, m)) for pg, t in ff.lines]
    # Pre-filter for speed: an Excel name is fully compared only with rows / lines that
    # contain a word at least `word_prefilter` similar to one of its words, or its phone.
    cut = m["word_prefilter"]

    def word_index(token_lists):
        idx = defaultdict(set)
        for i, toks in enumerate(token_lists):
            for w in toks:
                idx[w].add(i)
        return idx, list(idx), {}

    rows_idx = word_index([cand for _, cand, _ in prepared])
    lines_idx = word_index([toks for _, toks in line_tokens])
    phone_rows = defaultdict(set)
    for i, (_, _, p) in enumerate(prepared):
        if p:
            phone_rows[p].add(i)

    def near(index, words) -> set:
        idx, vocab, cache = index
        out = set()
        for w in words:
            if w not in cache:
                cache[w] = difflib.get_close_matches(w, vocab, n=200, cutoff=cut)
            for v in cache[w]:
                out |= idx[v]
        return out

    for x in excel_rows:
        exp = norm_name(x.name, m)
        rr = RowResult(x, ff.index, "Not found", "")
        if not exp:
            rr.status = "Not checked"
            rr.reasons.append("Excel name is empty")
            rr.result = result_for(rr.status, cfg)
            out.append(rr)
            continue
        best = None                       # (key, fr, score, tokens, phone_eq)
        cands = near(rows_idx, exp) | (phone_rows.get(x.phone, set()) if x.phone else set())
        for i in sorted(cands):
            fr, cand, ph = prepared[i]
            score, tokens = name_similarity(exp, cand)
            phone_eq = bool(x.phone and ph and x.phone == ph)
            key = (phone_eq and score >= m["name_with_phone"], score, phone_eq)
            if best is None or key > best[0]:
                best = (key, fr, score, tokens, phone_eq, ph)
        if best:
            _, fr, score, tokens, phone_eq, ph = best
            rr.name_score, rr.name_tokens = score, tokens
            if score >= m["name_pass"] or (phone_eq and score >= m["name_with_phone"]):
                weak = tokens <= m["short_name_tokens"] and not phone_eq
                rr.status = "Weak match (short name)" if weak else "Found"
                rr.form_row = fr
            elif score >= m["name_similar"]:
                rr.status, rr.form_row = "Similar name", fr
            if rr.form_row is None and x.phone and phone_rows.get(x.phone):
                f, s = max(((prepared[i][0], name_similarity(exp, prepared[i][1])[0])
                            for i in phone_rows[x.phone]), key=lambda t: t[1])
                rr.status, rr.form_row, rr.name_score = "Found by phone only", f, s
            if rr.form_row is not None:
                ph = norm_phone(rr.form_row.cells.get("phone", "")) or norm_phone(
                    " ".join(rr.form_row.cells.values()))
                phone_eq = bool(x.phone and ph and x.phone == ph)
                rr.name_only_match = not phone_eq
                if not x.phone:
                    rr.phone_match = "not in Excel"
                elif not ph:
                    rr.phone_match = "not on form" if "phone" not in form_has else "could not read"
                else:
                    rr.phone_match = "exact" if phone_eq else "differs"
        if rr.form_row is None:
            for i in sorted(near(lines_idx, exp)):
                pg, toks = line_tokens[i]
                s, t = name_similarity(exp, toks)
                if s >= m["name_pass"] and t > m["short_name_tokens"]:
                    rr.status = "Found in text, not in a table row"
                    rr.name_score, rr.name_tokens = s, t
                    rr.reasons.append(f"name read on page {pg} outside the table")
                    break
        if rr.form_row is None and rr.status == "Not found" and x.phone:
            for pg, t in ff.lines:
                if x.phone in digits(t):
                    rr.status = "Found in text, not in a table row"
                    rr.reasons.append(f"phone number read on page {pg} (name not confirmed)")
                    break
        if ff.kind == "letter" and rr.status == "Not found":
            rr.status = "Letter only"
            rr.reasons.append("letter: name and phone not found in its text")
        rr.result = result_for(rr.status, cfg)
        if rr.form_row is not None:
            fr = rr.form_row
            rr.reasons.insert(0, f"{rr.status}: form row {fr.number} (page {fr.page}), name "
                                 f"similarity {rr.name_score:.2f}")
            if rr.status == "Weak match (short name)":
                rr.reasons.append("only one name word matched: weak evidence")
            if rr.phone_match == "differs":
                rr.result = worst(rr.result, FLAG)
                rr.reasons.append("phone on form differs from Excel")
            elif rr.phone_match == "exact":
                rr.reasons.append("phone matches")
            check_scheme(rr, form_has, m, cfg)
            check_dob(rr, form_has, m, today)
        elif rr.status == "Not found":
            rr.reasons.append("name not found in this form"
                              + (f" (closest similarity {rr.name_score:.2f})"
                                 if rr.name_score else ""))
        if ff.read_by == "Sarvam":
            # Cloud reading not measured yet: never PASS.
            rr.result = worst(rr.result, cfg["sarvam"]["min_result"])
            rr.reasons.append("read by Sarvam (cloud AI): check by eye")
        elif ff.script != "english":
            # Indian-script reading and transliteration are not measured yet: never PASS.
            rr.result = worst(rr.result, cfg["indic"]["min_result"])
            rr.reasons.append(f"read in {ff.script} and transliterated: check by eye")
        out.append(rr)
    return out


def reassign_columns(excel_rows: list[ExcelRow], ff: FormFile, m: dict) -> list[str]:
    """When the header row was misread, a form's 'name' or 'scheme' label can sit on
    the wrong column. Rows whose phone number matches an Excel row exactly are used
    as anchors: if, over at least `remap_min_anchors` of them, the Excel names (or
    schemes) clearly fit another column better, the two columns' labels are swapped.
    Values are untouched; only which column is read as what changes. Returns notes."""
    by_phone = defaultdict(list)
    for fr in ff.rows:
        p = norm_phone(fr.cells.get("phone", ""))
        if p:
            by_phone[p].append(fr)
    anchors = [(x, by_phone[x.phone][0]) for x in excel_rows
               if x.phone and len(by_phone.get(x.phone, [])) == 1]
    if len(anchors) < m["remap_min_anchors"]:
        return []
    notes = []
    score = {"name": lambda x, t: name_similarity(norm_name(x.name, m), norm_name(t, m))[0],
             "scheme": lambda x, t: scheme_similarity(x.scheme, t)}
    for f in ("name", "scheme"):
        cols = {c for _, fr in anchors for c in fr.cells if c not in ("phone", "sr")}
        mean = {c: statistics.mean(score[f](x, fr.cells.get(c, "")) for x, fr in anchors)
                for c in cols}
        if not mean:
            continue
        best = max(mean, key=mean.get)
        cur = mean.get(f, 0.0)
        if best != f and mean[best] >= m["remap_min_score"] and \
                mean[best] - cur >= m["remap_margin"]:
            for fr in ff.rows:
                a, b = fr.cells.get(f), fr.cells.get(best)
                fr.cells.pop(f, None)
                fr.cells.pop(best, None)
                if b is not None:
                    fr.cells[f] = b
                if a is not None:
                    fr.cells[best] = a
            notes.append(f"column labels corrected from {len(anchors)} phone-matched rows: "
                         f"'{best}' column read as {f} (header misread)")
    ff.notes += notes
    ff.columns_found = sorted({c for fr in ff.rows for c in fr.cells})
    return notes


def columns_on_form(ff: FormFile, m: dict) -> set:
    """Columns filled in at least `min_column_fill` of the form's rows. A column that is
    mostly empty (header misread, or not used) is treated as not on the form, so its
    rows aren't each flagged 'could not read'; the form itself gets one FLAG instead."""
    if not ff.rows:
        return set()
    filled = Counter(c for fr in ff.rows for c, v in fr.cells.items() if str(v).strip())
    return {c for c, n in filled.items() if n / len(ff.rows) >= m["min_column_fill"]}


def check_scheme(rr: RowResult, form_has: set, m: dict, cfg: dict) -> None:
    read = rr.form_row.cells.get("scheme", "")
    rr.scheme_read = read
    if "scheme" not in form_has:
        rr.scheme_result = ""                       # the form has no scheme column
        rr.reasons.append("scheme: not on form")
        return
    if not rr.excel.scheme:
        rr.scheme_result = FLAG
        rr.reasons.append("scheme: empty in Excel")
    elif not read.strip():
        rr.scheme_result = FLAG
        rr.reasons.append("scheme: could not read")
    else:
        s = scheme_similarity(rr.excel.scheme, read)
        rr.scheme_result = PASS if s >= m["scheme_pass"] else FLAG
        if rr.scheme_result == FLAG:
            rr.reasons.append(f"scheme differs (similarity {s:.2f})")
    rr.result = worst(rr.result, rr.scheme_result)


def check_dob(rr: RowResult, form_has: set, m: dict, today: date) -> None:
    fmts, miny = m["dob_formats"], m["dob_min_year"]
    xd, xwhy = excel_dob(rr.excel.dob, fmts)
    x_bad = check_dob_value(xd, xwhy, miny, today) if xwhy != "empty" else ""
    if x_bad:
        rr.dob_result = FLAG
        rr.reasons.append(f"Excel DOB {x_bad}")
    if "dob" not in form_has:
        rr.reasons.append("DOB: not on form")
        rr.result = worst(rr.result, rr.dob_result)
        return
    read = rr.form_row.cells.get("dob", "")
    rr.dob_read = read
    if not read.strip():
        rr.dob_result = FLAG
        rr.reasons.append("DOB: could not read")
    else:
        fd, fwhy = parse_date_text(read, fmts)
        f_bad = check_dob_value(fd, fwhy, miny, today)
        if f_bad:
            rr.dob_result = FLAG
            rr.reasons.append(f"DOB on form {f_bad}")
        elif xd is None:
            rr.dob_result = worst(rr.dob_result, FLAG)
            rr.reasons.append("DOB: Excel has none to compare")
        elif fd == xd:
            rr.dob_result = worst(rr.dob_result, PASS)
        else:
            rr.dob_result = FLAG
            rr.reasons.append("DOB differs")
    rr.result = worst(rr.result, rr.dob_result)


def cross_file(results: list[RowResult], files: dict[int, FormFile], cfg: dict) -> None:
    """Rows not found in their own form: look in every other list form, by exact
    phone (then name similarity) or by identical normalised name."""
    m = cfg["matching"]
    by_phone: dict[str, list] = defaultdict(list)
    by_name: dict[str, list] = defaultdict(list)
    for ff in files.values():
        if ff.kind != "list":
            continue
        for fr in ff.rows:
            toks = norm_name(fr.cells.get("name", ""), m)
            ph = norm_phone(fr.cells.get("phone", ""))
            if ph:
                by_phone[ph].append((ff.index, fr, toks))
            if len(toks) > m["short_name_tokens"]:
                by_name[" ".join(toks)].append((ff.index, fr, toks))
    for rr in results:
        if rr.status != "Not found":
            continue
        exp = norm_name(rr.excel.name, m)
        hit = None
        for idx, fr, toks in by_phone.get(rr.excel.phone, []) if rr.excel.phone else []:
            if idx != rr.file_index and name_similarity(exp, toks)[0] >= m["name_similar"]:
                hit = (idx, fr)
                break
        if hit is None and len(exp) > m["short_name_tokens"]:
            for idx, fr, _ in by_name.get(" ".join(exp), []):
                if idx != rr.file_index:
                    hit = (idx, fr)
                    break
        if hit:
            rr.status = "Found in a different file"
            rr.other_file_index = hit[0]
            rr.form_row = hit[1]
            rr.result = result_for(rr.status, cfg)
            rr.reasons.append(f"found in form #{hit[0]} (row {hit[1].number}) instead")


def file_findings(ff: FormFile, linked_rows: int, cfg: dict) -> list[tuple[str, str]]:
    """(result, reason) for the form as a whole."""
    out = []
    if ff.kind == "letter":
        L = ff.letter
        if not L.get("signed"):
            out.append((FLAG, "no signature block found (check by eye)"))
        if L.get("declared_count") is None:
            out.append((FLAG, "declared count could not be read"))
        elif L["declared_count"] != linked_rows:
            out.append((FLAG, f"declared count {L['declared_count']} differs from "
                              f"{linked_rows} linked Excel rows"))
        if not L.get("date"):
            out.append((FLAG, "date could not be read"))
    if ff.kind == "list" and ff.line_mode:
        out.append((FLAG, "no table header recognised: names matched line by line"))
    elif ff.kind == "list":
        if len(ff.rows) != linked_rows:
            out.append((FLAG, f"{len(ff.rows)} rows read on the form, {linked_rows} Excel rows "
                              "link to it"))
        usable = columns_on_form(ff, cfg["matching"])
        for col in ("phone", "scheme", "dob"):
            if col not in ff.columns_found:
                out.append((PASS if col != "phone" else FLAG,
                            f"no {col} column found on the form"))
            elif col not in usable:
                out.append((FLAG, f"{col} column found but empty in most rows (not compared)"))
    return out


# ================================================================ whole run

def load_files(files_csv: Path, base: Path) -> dict[int, FormFile]:
    out = {}
    with open(files_csv, newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            i = int(r["index"])
            out[i] = FormFile(i, r["file_id"], r["local_file"], r["status"])
    return out


def run_check(dcfg: dict, check_cfg: dict, base: Path, limit: int | None = None,
              use_cache: bool = True, progress=None, today: date | None = None,
              sarvam: SarvamReader | None = None, sarvam_plan: list | None = None,
              reader_kind: str = "rapidocr", sarvam_forms: set | None = None):
    """Read the forms and match the Excel rows. Returns (files, results).
    `progress(i, n, kind)` is called per form (the CLI prints it; counts only).
    Forms the local OCR can't handle go to `sarvam` if given; with `sarvam_plan`
    (a dry run) they are only collected there and nothing is sent."""
    files = load_files(base / dcfg["mapping_csv"], base)
    excel = load_excel_rows(base / dcfg["rows_csv"], base, check_cfg["excel_fields"])
    by_file: dict[str, list[ExcelRow]] = defaultdict(list)
    for x in excel:
        by_file[x.file_id].append(x)
    reader = None
    done = 0
    todo = [ff for ff in files.values()]
    for n, ff in enumerate(todo, start=1):
        path = base / ff.local_file if ff.local_file else None
        if ff.download_status not in OK_DOWNLOAD:
            ff.kind = ("not_checked" if ff.download_status in ("pending", "not_attempted")
                       else "not_downloaded")
        elif path is None or not path.is_file():
            ff.kind = "not_downloaded"
            ff.notes.append("file missing on disk")
        elif limit is not None and done >= limit:
            ff.kind = "not_checked"
        else:
            reader = reader or Reader(check_cfg, base / check_cfg["cache_dir"])
            try:
                vl = vl_answer(base / check_cfg["cache_dir"], path)                     if reader_kind == "vl" else None
                if vl is not None:
                    apply_vl(ff, vl, check_cfg)
                else:
                    reader.read(ff, path, use_cache)
                    if reader_kind == "vl":
                        ff.notes.append("PaddleOCR-VL answer not ready: RapidOCR used")
            except Exception as exc:                      # never echo: may hold a path
                ff.kind = "unreadable"
                ff.notes.append(f"could not read the file ({type(exc).__name__})")
            done += 1
            if wants_sarvam(ff, check_cfg) or (sarvam_forms and ff.index in sarvam_forms
                                               and ff.kind in ("list", "letter")):
                if sarvam_plan is not None:
                    sarvam_plan.append((ff, path))
                elif sarvam is not None:
                    sarvam.read(ff, path, use_cache)
        if progress:
            progress(n, len(todo), ff.kind + (f" ({ff.read_by})" if ff.read_by != "RapidOCR"
                                              else ""))
    results: list[RowResult] = []
    for ff in files.values():
        results += match_rows(by_file.get(ff.file_id, []), ff, check_cfg, today)
    cross_file(results, files, check_cfg)
    return files, results


# ================================================================ report

def _style(ws, widths: dict[int, int]):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if cell.value in FILLS:
                cell.fill = PatternFill("solid", fgColor=FILLS[cell.value])
    for i, w in widths.items():
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


ROW_HEADERS = ["Workbook", "Sheet", "Excel row", "Form #", "Result", "Match status",
               "Excel name", "Name on form (as read)", "Name similarity",
               "Matched by phone", "Matched by name only", "Excel phone",
               "Phone on form (as read)", "Excel scheme", "Scheme on form (as read)",
               "Scheme", "Excel DOB", "DOB on form (as read)", "DOB", "Form row", "Page",
               "Found in form #", "Reasons"]


def _as_read(fr: FormRow | None, col: str) -> str:
    """The cell as read; for an Indian-script form, the English-letter version followed
    by the text in its own script, e.g. 'ram kumar [राम कुमार]'."""
    if fr is None:
        return ""
    text = fr.cells.get(col, "")
    orig = fr.original.get(col, "")
    return f"{text} [{orig}]" if orig and orig != text else text


def _row_values(rr: RowResult) -> list:
    fr = rr.form_row
    x = rr.excel
    dob = x.dob.date() if isinstance(x.dob, datetime) else x.dob
    return [x.workbook, x.sheet, x.row, rr.file_index, rr.result, rr.status, x.name,
            _as_read(fr, "name"), rr.name_score,
            "yes" if rr.phone_match == "exact" else ("" if fr is None else "no"),
            ("yes" if rr.name_only_match else "no") if fr else "",
            x.phone, _as_read(fr, "phone"), x.scheme, _as_read(fr, "scheme") if fr else "",
            rr.scheme_result, dob, rr.dob_read, rr.dob_result,
            fr.number if fr else None, fr.page if fr else None, rr.other_file_index,
            "\n".join(rr.reasons)]


def write_report(files: dict[int, FormFile], results: list[RowResult], cfg: dict,
                 out: Path, summary: list[tuple[str, object]]) -> Path:
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Item", "Value"])
    for k, v in summary:
        ws.append([k, v])
    _style(ws, {1: 44, 2: 60})

    widths = {1: 10, 2: 14, 3: 8, 4: 7, 5: 8, 6: 22, 7: 24, 8: 24, 9: 9, 10: 9, 11: 9,
              12: 13, 13: 16, 14: 24, 15: 24, 16: 8, 17: 12, 18: 13, 19: 8, 20: 7, 21: 6,
              22: 8, 23: 60}
    order = sorted(results, key=lambda r: (r.excel.workbook, r.excel.row))
    for title, rows in (("Rows", order),
                        ("Needs human check", [r for r in order if r.result != PASS])):
        ws = wb.create_sheet(title)
        ws.append(ROW_HEADERS)
        for rr in rows:
            ws.append(_row_values(rr))
        _style(ws, widths)

    linked = Counter(r.file_index for r in results)
    found = Counter(r.file_index for r in results if r.status in MATCHED)
    ws = wb.create_sheet("Forms")
    ws.append(["Form #", "Local file", "Download status", "Form type", "Script", "Read by",
               "Handwritten", "Pages", "Rotations",
               "Columns found", "Rows read", "Excel rows linked", "Excel rows found",
               "Mean OCR confidence", "Letter date", "Declared count", "Signatory (as read)",
               "Result", "Findings / notes"])
    for ff in files.values():
        fnd = file_findings(ff, linked.get(ff.index, 0), cfg)
        L = ff.letter or {}
        ws.append([ff.index, Path(ff.local_file).name if ff.local_file else "",
                   ff.download_status, ff.kind,
                   ff.script if ff.kind not in ("not_downloaded", "not_checked") else "",
                   ff.read_by if ff.kind not in ("not_downloaded", "not_checked") else "",
                   {True: "yes", False: "no"}.get(ff.handwritten, ""),
                   ff.pages,
                   ", ".join(str(r) for r in ff.rotations if r) or "",
                   ", ".join(c for c in ff.columns_found if not c.startswith("other_")),
                   len(ff.rows), linked.get(ff.index, 0), found.get(ff.index, 0),
                   ff.mean_confidence, L.get("date", "") if ff.kind == "letter" else "",
                   L.get("declared_count") if ff.kind == "letter" else None,
                   L.get("signatory", "") if ff.kind == "letter" else "",
                   worst(*(r for r, _ in fnd)) if fnd else (PASS if ff.kind == "list" else ""),
                   "\n".join([r for _, r in fnd] + ([ff.skip_reason] if ff.skip_reason else [])
                             + ff.notes)])
    _style(ws, {1: 7, 2: 40, 3: 14, 4: 12, 5: 11, 6: 10, 7: 9, 8: 6, 9: 9, 10: 24, 11: 8,
                12: 9, 13: 9, 14: 10, 15: 12, 16: 9, 17: 30, 18: 8, 19: 60})

    ws = wb.create_sheet("Form rows (as read)")
    used = defaultdict(list)
    for rr in results:
        if rr.form_row is not None:
            used[(rr.other_file_index or rr.file_index, rr.form_row.number)].append(
                f"{rr.excel.workbook} row {rr.excel.row}")
    cols = [c for c in cfg["form_columns"]]
    ws.append(["Form #", "Form row", "Page", *cols, "Lowest OCR confidence",
               "Matched to Excel row(s)", "Script", "Read by", "As written (own script)"])
    for ff in files.values():
        for fr in ff.rows:
            ws.append([ff.index, fr.number, fr.page, *[fr.cells.get(c, "") for c in cols],
                       fr.confidence, ", ".join(used.get((ff.index, fr.number), [])),
                       ff.script, ff.read_by, " | ".join(f"{c}: {t}" for c, t in fr.original.items()
                                             if t and not c.startswith("other_"))])
    _style(ws, {1: 7, 2: 8, 3: 6, **{4 + i: 18 for i in range(len(cols))}})

    ws = wb.create_sheet("Skipped non-English")
    ws.append(["Form #", "File name", "Why", "Details"])
    for ff in files.values():
        if ff.kind in ("skipped", "unreadable"):
            ws.append([ff.index, Path(ff.local_file).name, ff.skip_reason, "; ".join(ff.notes)])
    _style(ws, {1: 7, 2: 40, 3: 50, 4: 60})

    ws = wb.create_sheet("Dead links")
    ws.append(["Form #", "Download status", "Excel rows linked", "Workbook rows"])
    for ff in files.values():
        if ff.kind == "not_downloaded":
            rows = [r for r in results if r.file_index == ff.index]
            ws.append([ff.index, ff.download_status, len(rows),
                       ", ".join(f"{r.excel.workbook} {r.excel.row}" for r in rows[:200])
                       + (" ..." if len(rows) > 200 else "")])
    _style(ws, {1: 7, 2: 16, 3: 10, 4: 80})

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def summarise(files: dict[int, FormFile], results: list[RowResult], cfg: dict,
              sarvam: SarvamReader | None = None) -> list:
    kinds = Counter(ff.kind for ff in files.values())
    st = Counter(r.status for r in results)
    res = Counter(r.result for r in results)
    out = [("Generated", datetime.now().isoformat(timespec="seconds")),
           ("Accuracy measured", "yes" if cfg.get("measured") else
            "no: every would-be FAIL is shown as FLAG"),
           ("Forms", len(files))]
    out += [(f"Forms: {k.replace('_', ' ')}", v) for k, v in sorted(kinds.items())]
    scripts = Counter(ff.script for ff in files.values() if ff.kind in ("list", "letter"))
    out += [(f"Forms read in: {k}", v) for k, v in sorted(scripts.items())]
    out += [(f"Forms read by: {k}", v) for k, v in sorted(Counter(
        ff.read_by for ff in files.values() if ff.kind in ("list", "letter")).items())]
    if sarvam is not None:
        rate = cfg["sarvam"]["rupees_per_page"]
        out += [("Sarvam: forms sent this run", sarvam.sent),
                ("Sarvam: pages billed this run (estimate Rs)",
                 f"{sarvam.pages} (about Rs {sarvam.pages * rate:.2f})"),
                ("Sarvam: forms from cache (no cost)", sarvam.cached),
                ("Sarvam: forms not sent (limit or stopped)", sarvam.held),
                ("Sarvam: forms failed (local reading kept)", sarvam.failed)]
        if sarvam.stopped:
            out += [("Sarvam: stopped because", sarvam.stopped)]
    skips = Counter(ff.skip_reason.split(":")[0].split(" (")[0] or "other"
                    for ff in files.values() if ff.kind in ("skipped", "unreadable"))
    out += [(f"Skipped: {k}", v) for k, v in sorted(skips.items())]
    out += [("Excel rows checked", len(results))]
    out += [(f"Result: {k}", res.get(k, 0)) for k in (PASS, FLAG, FAIL)]
    out += [(f"Status: {k}", v) for k, v in st.most_common()]
    out += [("Phone matched (of found rows)",
             sum(r.phone_match == "exact" for r in results if r.status in MATCHED)),
            ("Found by name only (phone missing or different)",
             sum(r.name_only_match for r in results if r.status in MATCHED))]
    return out


# ================================================================ CLI

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--config", type=Path, default=ROOT / "config.yaml")
    ap.add_argument("--limit", type=int, metavar="N", help="read at most N forms")
    ap.add_argument("--no-cache", action="store_true", help="re-run OCR on every form")
    ap.add_argument("--reader", choices=["rapidocr", "vl"], default="rapidocr",
                    help="vl: use PaddleOCR-VL answers from vl_reader.py where every page is "
                         "done (RapidOCR otherwise)")
    ap.add_argument("--sarvam-dry-run", action="store_true",
                    help="list how many forms and pages would go to Sarvam, with the cost; "
                         "sends nothing")
    ap.add_argument("--sarvam-limit", type=int, metavar="N",
                    help="send at most N forms to Sarvam this run "
                         "(default declaration_check.sarvam.max_forms_per_run)")
    ap.add_argument("--english-only", action="store_true",
                    help="read English forms only: forms that don't read as English are skipped "
                         "(left for Sarvam) instead of trying the Indian-script models")
    ap.add_argument("--no-sarvam", action="store_true",
                    help="local reading only: never send to Sarvam and ignore its cached answers")
    ap.add_argument("--sarvam-forms", type=int, nargs="+", metavar="N",
                    help="also send these form numbers to Sarvam, even if RapidOCR read them")
    ap.add_argument("--sarvam-max-pages", type=int, metavar="N",
                    help="stop sending to Sarvam once N pages are used this run")
    args = ap.parse_args(argv)
    cfg = load_config(args.config)
    base = args.config.resolve().parent
    dcfg, ccfg = cfg["declarations"], cfg["declaration_check"]
    scfg = ccfg["sarvam"]
    t0 = time.time()

    def progress(i, n, kind):
        print(f"[{i}/{n}] {kind}", flush=True)

    sarvam, plan = None, None
    if args.english_only:
        ccfg["indic"]["enabled"] = False
    if args.no_sarvam:
        pass
    elif args.sarvam_dry_run:
        plan = []
    elif scfg.get("enabled"):
        if not scfg.get("retention_confirmed"):
            print("Sarvam is enabled but declaration_check.sarvam.retention_confirmed is false: "
                  "check the Sarvam workspace's data retention setting first. Nothing was sent.")
            return 2
        sarvam = SarvamReader(ccfg, base / ccfg["cache_dir"], args.sarvam_limit,
                              max_pages=args.sarvam_max_pages)
    files, results = run_check(dcfg, ccfg, base, args.limit, not args.no_cache,
                               progress=progress, sarvam=sarvam, sarvam_plan=plan,
                               reader_kind=args.reader,
                               sarvam_forms=set(args.sarvam_forms or []))
    if plan is not None:
        cache = SarvamReader(ccfg, base / ccfg["cache_dir"], 0)
        cached = sum(cache.cache_path(p).is_file() for _, p in plan)
        pages = sum(max(1, ff.pages) for ff, p in plan if not cache.cache_path(p).is_file())
        limit = scfg["max_forms_per_run"] if args.sarvam_limit is None else args.sarvam_limit
        print(f"Sarvam dry run (nothing sent): {len(plan)} forms would go to Sarvam, "
              f"{cached} already cached, {len(plan) - cached} to send "
              f"({pages} pages, about Rs {pages * scfg['rupees_per_page']:.2f}). "
              f"Per-run limit: {limit} forms. Sarvam is "
              + ("on." if scfg.get("enabled") and scfg.get("retention_confirmed") else "off."))
        return 0
    summary = summarise(files, results, ccfg, sarvam)
    out = base / ccfg["reports_dir"] / (f"declarations_{datetime.now():%Y%m%d_%H%M%S}"
                                        + ("_vl" if args.reader == "vl" else "") + ".xlsx")
    write_report(files, results, ccfg, out, summary)
    for k, v in summary[1:]:
        print(f"{k}: {v}")
    print(f"Report: {out.relative_to(base).as_posix()}  ({time.time() - t0:.0f}s)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
