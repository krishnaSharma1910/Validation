"""Swasti / ICICI Foundation geotag photo review.

Step 1 (`map`): read the DA workbook (read-only), group learners into batches, read the four
photo links on each batch's first row (always the hyperlink target, not the shown text), and
map each link to a file in the extracted MIS_SWASTI folder by the path after "MIS_SWASTI/".

Console output is counts and batch numbers only. Per-link details (file paths) go to a CSV in
the gitignored work/ folder.

    python swasti_review.py map
    python swasti_review.py map --photos "real data/MIS_SWASTI"
"""
from __future__ import annotations

import argparse
import collections
import csv
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from urllib.parse import unquote, urlparse

import openpyxl
import yaml

ROOT = Path(__file__).resolve().parent
PHOTO_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".heic"}
SWAPPED_NOTE = "day/month swapped in sheet"


# ---------------------------------------------------------------- config

def load_cfg(path: Path) -> dict:
    with open(path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)["swasti"]
    for key in ("workbook", "photos_dir"):
        cfg[key] = ROOT / cfg[key]
    return cfg


# ---------------------------------------------------------------- dates

@dataclass
class DateReading:
    value: date
    note: str = ""          # "" or SWAPPED_NOTE


def date_readings(value) -> tuple[list[DateReading], str]:
    """All plausible training dates for a sheet value, and the kind of value it was.

    A real Excel date may have been typed DD-MM and stored as MM-DD, so both readings are kept
    (the swapped one is noted). A text date is read as DD-MM-YYYY only.
    """
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        out = [DateReading(value)]
        if value.day <= 12 and value.day != value.month:
            out.append(DateReading(date(value.year, value.day, value.month), SWAPPED_NOTE))
        return out, "excel date"
    if isinstance(value, str):
        m = re.fullmatch(r"\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})\s*", value)
        if m:
            d, mo, y = map(int, m.groups())
            try:
                return [DateReading(date(y, mo, d))], "text DD-MM-YYYY"
            except ValueError:
                return [], "text, not a valid date"
        return [], "text, other format"
    return [], "empty" if value in (None, "") else type(value).__name__


def match_date(stamp_date: date | None, readings: list[DateReading]) -> DateReading | None:
    """The reading the stamp date matches, or None."""
    if stamp_date is None:
        return None
    for r in readings:
        if r.value == stamp_date:
            return r
    return None


# ---------------------------------------------------------------- links

def link_relpath(url: str, marker: str) -> str | None:
    """Path after the marker folder (URL-decoded, no query), or None if the link has no marker."""
    parsed = urlparse(url.strip())
    for part in (parsed.path, parsed.query, url):
        text = unquote(unquote(part))
        i = text.find(marker)
        if i >= 0:
            rel = text[i + len(marker):]
            rel = re.split(r"[?#&]", rel, maxsplit=1)[0] if part is not parsed.path else rel
            return rel.strip("/")
    return None


def norm(rel: str) -> str:
    """Normalised relative path for matching: NFC, forward slashes, lowercase, trimmed segments."""
    rel = unicodedata.normalize("NFC", rel.replace("\\", "/"))
    return "/".join(re.sub(r"\s+", " ", s).strip().lower() for s in rel.split("/") if s.strip())


def is_folder_link(rel: str) -> bool:
    return Path(rel).suffix.lower() not in PHOTO_EXTS


# ---------------------------------------------------------------- workbook

@dataclass
class Link:
    side: str
    url: str | None             # hyperlink target (never printed)
    source: str                 # "hyperlink", "formula", "text url", "empty", "text, no link"
    relpath: str | None = None  # path after MIS_SWASTI/
    shown_text_differs: bool = False
    shows_url: bool = False     # the cell's visible text is itself a URL


@dataclass
class SBatch:
    number: str
    first_row: int
    rows: list[int]
    learners: int
    male: int
    female: int
    gender_other: int
    date_raw_kind: str
    dates: list[DateReading]
    pins: collections.Counter   # PIN -> learners with it
    panchayats: int             # distinct panchayat values
    states: collections.Counter = field(default_factory=collections.Counter)   # Beneficiary State -> learners
    links: dict[str, Link] = field(default_factory=dict)

    @property
    def pin(self) -> str | None:
        """Most common PIN in the batch."""
        return self.pins.most_common(1)[0][0] if self.pins else None


def _pin(value) -> str | None:
    digits = re.sub(r"\D", "", str(value).split(".")[0]) if value is not None else ""
    return digits if len(digits) == 6 else None


def _hyperlink_formula(value) -> str | None:
    if isinstance(value, str) and value.lstrip("=").upper().startswith("HYPERLINK("):
        m = re.search(r'HYPERLINK\(\s*"([^"]+)"', value, re.I)
        return m.group(1) if m else None
    return None


def read_batches(cfg: dict) -> dict[str, SBatch]:
    """Batches from the main sheet, in sheet order. Read-only; nothing is saved."""
    wb = openpyxl.load_workbook(cfg["workbook"], data_only=False)  # formulas + hyperlinks
    ws = wb[cfg["main_sheet"]]
    header = {str(c.value).strip(): c.column for c in ws[cfg["header_row"]] if c.value is not None}
    need = list(cfg["columns"].values()) + list(cfg["sides"].values())
    missing = [h for h in need if h not in header]
    if missing:
        sys.exit(f"Main sheet is missing columns: {missing}. Check 'swasti.columns' in config.")
    col = {k: header[h] for k, h in cfg["columns"].items()}
    side_col = {s: header[h] for s, h in cfg["sides"].items()}

    grouped: dict[str, list[int]] = {}
    for r in range(cfg["first_data_row"], ws.max_row + 1):
        b = ws.cell(r, col["batch"]).value
        if b is None or str(b).strip() == "":
            continue
        grouped.setdefault(str(b).strip(), []).append(r)

    batches: dict[str, SBatch] = {}
    for number, rows in grouped.items():
        first = rows[0]
        genders = collections.Counter(str(ws.cell(r, col["gender"]).value or "").strip().lower() for r in rows)
        readings, kind = date_readings(ws.cell(first, col["date"]).value)
        pins = collections.Counter(p for p in (_pin(ws.cell(r, col["pin"]).value) for r in rows) if p)
        panch = {str(ws.cell(r, col["panchayat"]).value or "").strip().lower() for r in rows} - {""}
        states = collections.Counter(v for v in (str(ws.cell(r, col["state"]).value or "").strip() for r in rows)
                                     if v) if "state" in col else collections.Counter()
        b = SBatch(number=number, first_row=first, rows=rows, learners=len(rows),
                   male=genders.get("male", 0), female=genders.get("female", 0),
                   gender_other=len(rows) - genders.get("male", 0) - genders.get("female", 0),
                   date_raw_kind=kind, dates=readings, pins=pins, panchayats=len(panch), states=states)
        for side, c in side_col.items():
            cell = ws.cell(first, c)
            text = cell.value
            target = cell.hyperlink.target if cell.hyperlink and cell.hyperlink.target else None
            formula = _hyperlink_formula(text)
            if target:
                link = Link(side, target, "hyperlink",
                            shown_text_differs=isinstance(text, str) and text.strip().startswith("http")
                            and text.strip() != target.strip())
            elif formula:
                link = Link(side, formula, "formula")
            elif isinstance(text, str) and text.strip().lower().startswith("http"):
                link = Link(side, text.strip(), "text url")
            elif text not in (None, ""):
                link = Link(side, None, "text, no link")
            else:
                link = Link(side, None, "empty")
            link.shows_url = isinstance(text, str) and text.strip().lower().startswith("http")
            if link.url:
                link.relpath = link_relpath(link.url, cfg["link_marker"])
            b.links[side] = link
        batches[number] = b
    return batches


# ---------------------------------------------------------------- photo files

class FileIndex:
    """Every photo under photos_dir, findable by its relative path or a trailing part of it."""

    def __init__(self, root: Path):
        self.root = root
        self.files: list[Path] = []
        self.by_suffix: dict[str, list[Path]] = collections.defaultdict(list)
        self.dirs: dict[str, list[Path]] = collections.defaultdict(list)
        if not root.exists():
            return
        for p in sorted(root.rglob("*")):
            if not p.is_file() or p.suffix.lower() not in PHOTO_EXTS:
                continue
            self.files.append(p)
            segs = norm(p.relative_to(root).as_posix()).split("/")
            for i in range(len(segs)):
                self.by_suffix["/".join(segs[i:])].append(p)
            for i in range(len(segs) - 1):          # every folder path (and its trailing parts)
                for j in range(i + 1):
                    self.dirs["/".join(segs[j:i + 1])].append(p)

    def find_file(self, rel: str) -> tuple[list[Path], str]:
        """Files matching a link path: exact path first, then dropping leading folders
        (keeping at least folder + file name). Returns (files, how)."""
        segs = norm(rel).split("/")
        for i in range(len(segs) - 1 if len(segs) > 1 else 1):
            hits = self.by_suffix.get("/".join(segs[i:]), [])
            if hits:
                return hits, "exact path" if i == 0 else f"path without {i} leading folder(s)"
        return [], "no file"

    def find_folder(self, rel: str) -> tuple[list[Path], str]:
        segs = norm(rel).split("/")
        for i in range(len(segs)):
            hits = self.dirs.get("/".join(segs[i:]), [])
            if hits:
                return sorted(set(hits)), "exact path" if i == 0 else f"path without {i} leading folder(s)"
        return [], "no folder"


@dataclass
class Mapped:
    batch: str
    side: str
    status: str                 # "matched", "no file", "folder", "folder, no files", "no link", "not a MIS_SWASTI link"
    files: list[Path]
    how: str = ""


def map_links(batches: dict[str, SBatch], index: FileIndex) -> list[Mapped]:
    out = []
    for b in batches.values():
        for side, link in b.links.items():
            if not link.url:
                out.append(Mapped(b.number, side, "no link", [], link.source))
            elif link.relpath is None:
                out.append(Mapped(b.number, side, "not a MIS_SWASTI link", []))
            elif is_folder_link(link.relpath):
                files, how = index.find_folder(link.relpath)
                out.append(Mapped(b.number, side, "folder" if files else "folder, no files", files, how))
            else:
                files, how = index.find_file(link.relpath)
                status = "matched" if len(files) == 1 else "no file" if not files else "matched, several files"
                out.append(Mapped(b.number, side, status, files, how))
    return out


# ---------------------------------------------------------------- step 1 report

def cmd_map(args, cfg: dict) -> None:
    batches = read_batches(cfg)
    photos_dir = Path(args.photos) if args.photos else cfg["photos_dir"]
    index = FileIndex(photos_dir)
    mapped = map_links(batches, index)

    print("== Workbook (read-only) ==")
    print(f"Batches: {len(batches)}   learner rows: {sum(b.learners for b in batches.values())}"
          f"   (male {sum(b.male for b in batches.values())}, female {sum(b.female for b in batches.values())},"
          f" other/blank {sum(b.gender_other for b in batches.values())})")
    ls = [b.learners for b in batches.values()]
    print(f"Learners per batch: min {min(ls)}, max {max(ls)}")
    kinds = collections.Counter(b.date_raw_kind for b in batches.values())
    two = sum(1 for b in batches.values() if len(b.dates) == 2)
    print(f"Training date: {dict(kinds)}; batches with two readings (day/month could be swapped): {two}")
    multi_pin = [b.number for b in batches.values() if len(b.pins) > 1]
    no_pin = [b.number for b in batches.values() if not b.pins]
    print(f"Batches with more than one PIN among learners: {len(multi_pin)}; with no valid PIN: {len(no_pin)}")
    if no_pin:
        print("  no valid PIN: " + ", ".join(no_pin))

    links = [l for b in batches.values() for l in b.links.values()]
    src = collections.Counter(l.source for l in links)
    print(f"\n== Links ({len(links)} slots = {len(batches)} batches x 4 sides) ==")
    print(f"By source: {dict(src)}")
    print(f"Cells whose shown text is a different URL from the hidden link (hidden link used): "
          f"{sum(l.shown_text_differs for l in links)}")
    print(f"Hyperlinks whose shown text is not a URL (hidden link read): "
          f"{sum(1 for l in links if l.source == 'hyperlink' and not l.shows_url)}")
    no_link_batches = [b.number for b in batches.values() if all(not l.url for l in b.links.values())]
    part_link_batches = [b.number for b in batches.values()
                         if any(not l.url for l in b.links.values()) and any(l.url for l in b.links.values())]
    print(f"Batches with no links at all: {len(no_link_batches)}" + (f" ({', '.join(no_link_batches)})" if no_link_batches else ""))
    print(f"Batches with some sides missing a link: {len(part_link_batches)}"
          + (f" ({', '.join(part_link_batches)})" if part_link_batches else ""))

    status = collections.Counter(m.status for m in mapped)
    print(f"\n== Mapping to files in the photos folder ({len(index.files)} photo files found) ==")
    print(f"By status: {dict(status)}")
    hows = collections.Counter(m.how for m in mapped if m.status.startswith("matched"))
    if hows:
        print(f"Matched how: {dict(hows)}")
    for label in ("folder", "folder, no files", "no file", "matched, several files", "not a MIS_SWASTI link"):
        items = [f"{m.batch} {m.side}" + (f" ({len(m.files)} photos)" if m.status == "folder" else "")
                 for m in mapped if m.status == label]
        if items:
            shown = items if len(items) <= 20 else items[:20] + [f"... {len(items) - 20} more in the CSV"]
            print(f"  {label}: " + "; ".join(shown))
    nofile_batches = collections.Counter(m.batch for m in mapped if m.status in ("no file", "folder, no files"))
    if nofile_batches:
        print(f"Batches with at least one link but no file: {len(nofile_batches)}"
              f" (all 4 sides: {sum(1 for n in nofile_batches.values() if n == 4)})")
    used = {p for m in mapped for p in m.files}
    print(f"Photo files not linked from any batch: {len(set(index.files) - used)}")

    out = ROOT / "work" / "swasti" / "step1_links.csv"
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["batch", "side", "link_source", "relpath", "status", "how", "files"])
        for m in mapped:
            link = batches[m.batch].links[m.side]
            w.writerow([m.batch, m.side, link.source, link.relpath or "", m.status, m.how,
                        " | ".join(p.relative_to(index.root).as_posix() for p in m.files)])
    print(f"\nPer-link details (local only): {out.relative_to(ROOT)}")


# ---------------------------------------------------------------- step 2a: analyse photos (slow, cached)

WORK = ROOT / "work" / "swasti"
STAMP_CACHE_VERSION = 1


def _stamp_to_dict(s) -> dict:
    from dataclasses import asdict
    d = asdict(s)
    d["date"] = s.date.isoformat() if s.date else None
    return d


def _stamp_from_dict(d: dict):
    from check_photos import Stamp
    d = dict(d)
    d["date"] = date.fromisoformat(d["date"]) if d["date"] else None
    d["box"] = tuple(d["box"]) if d["box"] else None
    return Stamp(**d)


def _exif_to_dict(e) -> dict:
    from dataclasses import asdict
    d = asdict(e)
    d["taken_at"] = e.taken_at.isoformat() if e.taken_at else None
    return d


def _exif_from_dict(d: dict):
    from exif_data import ExifInfo
    d = dict(d)
    d["taken_at"] = datetime.fromisoformat(d["taken_at"]) if d["taken_at"] else None
    return ExifInfo(**d)


@dataclass
class PhotoData:
    rel: str                    # path inside photos_dir
    sha: str = ""
    stamp: object = None        # check_photos.Stamp
    exif: object = None         # exif_data.ExifInfo
    hc: object = None           # headcount.HeadcountResult
    fp: object = None           # dup_index.Fingerprint
    annotated: str = ""
    angle: int = 0              # photo content was sideways: counted turned by this much
    error: str = ""


class PhotoStore:
    """Per-photo results in work/swasti/: stamp + EXIF (photo_cache.jsonl), headcount (count_cache.jsonl,
    same format as count_folder.py) and fingerprints (fp/<sha>.npz). Keyed by file hash + settings, so a
    re-run (or a resumed run) only analyses photos it hasn't seen with the same settings."""

    def __init__(self, main_cfg: dict):
        import hashlib
        import json
        from count_folder import CountCache, settings_key
        self.json = json
        WORK.mkdir(parents=True, exist_ok=True)
        (WORK / "fp").mkdir(exist_ok=True)
        self.counts = CountCache(WORK / "count_cache.jsonl", settings_key(main_cfg))
        self.key = hashlib.sha256(json.dumps({"v": STAMP_CACHE_VERSION, "ocr": main_cfg["ocr"]},
                                             sort_keys=True).encode()).hexdigest()[:16]
        self.path = WORK / "photo_cache.jsonl"
        self.entries = {}
        if self.path.is_file():
            for line in self.path.read_text(encoding="utf-8").splitlines():
                try:
                    e = json.loads(line)
                except ValueError:
                    continue
                if e.get("settings") == self.key:
                    self.entries[e["sha256"]] = e

    def get_stamp(self, sha: str):
        e = self.entries.get(sha)
        return (_stamp_from_dict(e["stamp"]), _exif_from_dict(e["exif"])) if e else None

    def put_stamp(self, sha: str, stamp, exif) -> None:
        e = {"sha256": sha, "settings": self.key, "stamp": _stamp_to_dict(stamp), "exif": _exif_to_dict(exif)}
        with self.path.open("a", encoding="utf-8") as f:
            f.write(self.json.dumps(e, default=str) + "\n")
        self.entries[sha] = e

    @staticmethod
    def fp_path(sha: str) -> Path:
        return WORK / "fp" / f"{sha}.npz"

    def get_fp(self, sha: str):
        import numpy as np
        from dup_index import Fingerprint
        p = self.fp_path(sha)
        if not p.is_file():
            return None
        z = np.load(p)
        return Fingerprint(sha, int(z["phash"]), z["points"], z["descriptors"])

    def put_fp(self, fp) -> None:
        import numpy as np
        np.savez(self.fp_path(fp.sha256), phash=np.uint64(fp.phash), points=fp.points, descriptors=fp.descriptors)


def linked_photos(batches: dict[str, SBatch], mapped: list[Mapped], root: Path) -> list[tuple[str, str, str]]:
    """(batch, side, relpath) for every photo a side links to (a folder link gives several)."""
    return [(m.batch, m.side, p.relative_to(root).as_posix()) for m in mapped for p in m.files]


def analyse(rels: list[str], root: Path, main_cfg: dict, store: PhotoStore, annotated_dir: Path,
            full: bool = True, label=lambda rel: rel) -> dict[str, PhotoData]:
    """Stamp, EXIF, headcount and fingerprint per photo (full=False: fingerprint only)."""
    import hashlib
    import time
    from check_photos import StampReader, open_photo
    from dup_index import fingerprint
    from exif_data import read_exif
    from count_folder import CountCache, cached_or_count, per_photo_checks
    from headcount import HeadcountDetector
    dc = main_cfg["checks"]["duplicates"]
    checks = per_photo_checks(main_cfg)
    reader = detector = None
    out: dict[str, PhotoData] = {}
    started, done_new = time.perf_counter(), 0
    for i, rel in enumerate(rels, 1):
        path = root / rel
        pd = out[rel] = PhotoData(rel)
        try:
            raw = path.read_bytes()
            pd.sha = hashlib.sha256(raw).hexdigest()
            img = None
            pd.fp = store.get_fp(pd.sha)
            if pd.fp is None:
                img = open_photo(path)
                pd.fp = fingerprint(raw, img, dc["features_per_photo"], dc["feature_mask_bottom"])
                store.put_fp(pd.fp)
            if not full:
                continue
            ann = annotated_dir / f"{label(rel)}.jpg"
            st_hit, c = store.get_stamp(pd.sha), store.counts.get(pd.sha)
            if st_hit and c and c.get("checks") == checks and ann.is_file():   # nothing to redo
                pd.stamp, pd.exif = st_hit
                pd.hc, _ = CountCache.restore(c)
                pd.angle, pd.annotated = c.get("angle", 0), str(ann)
                continue
            img = img or open_photo(path)
            if st_hit:
                pd.stamp, pd.exif = st_hit
            else:
                reader = reader or StampReader(main_cfg)
                pd.stamp, pd.exif = reader.read(img), read_exif(path)
                store.put_stamp(pd.sha, pd.stamp, pd.exif)
            detector = detector or HeadcountDetector(main_cfg, main_cfg["paths"]["models_dir"])
            pd.hc, exclude, shown, pd.angle, hit = cached_or_count(
                store.counts, pd.sha, img, detector, pd.stamp.box, pd.stamp.status != "not found", checks)
            if hit is not None and ann.is_file():           # checked again, same count: keep the image
                pd.annotated = str(ann)
                continue
            done_new += 1
            img = shown
            hc = pd.hc
            header = (f"{label(rel)}" + (f" (turned {pd.angle})" if pd.angle else "") +
                      f" | counted {hc.combined_count} | M {hc.gender_count('male')} "
                      f"F {hc.gender_count('female')} ? {hc.gender_count('unknown')}")
            ann.parent.mkdir(parents=True, exist_ok=True)
            detector.annotate(img, hc, exclude, header, ann)
            pd.annotated = str(ann)
        except Exception as e:  # unreadable photo: reported, never fatal
            pd.error = f"photo could not be opened ({type(e).__name__})"
        if full and (i % 10 == 0 or i == len(rels)):
            el = time.perf_counter() - started
            rate = el / done_new if done_new else 0
            print(f"  analysed {i}/{len(rels)} ({done_new} new, {el / 60:.1f} min"
                  + (f", ~{rate:.0f} s per new photo" if done_new else "") + ")", flush=True)
    return out


# ---------------------------------------------------------------- step 2b: verdicts (fast)

CATEGORIES = ["stamp", "date", "location", "headcount", "side duplicate", "side orientation", "other"]


@dataclass
class SideResult:
    batch: str
    side: str
    verdict: str                          # Match / Mismatch / Missing
    remark: str
    problems: list[tuple[str, str]] = field(default_factory=list)   # (category, text)
    photos: list[str] = field(default_factory=list)                 # relpaths checked
    chosen: str = ""                                                # relpath the verdict comes from
    count: int | None = None              # people visible minus trainers
    male: int | None = None
    female: int | None = None
    unknown: int | None = None
    learners: int = 0
    annotated: str = ""


def _fmt(d: date) -> str:
    return d.strftime("%d/%m/%Y")


def _stamp_datetime(stamp) -> datetime | None:
    from check_photos import _time_to_minutes
    if stamp is None or stamp.date is None or not stamp.time:
        return None
    m = _time_to_minutes(stamp.time)
    return None if m is None else datetime.combine(stamp.date, datetime.min.time()).replace(hour=m // 60, minute=m % 60)


INDIAN_STATES = [
    "Andhra Pradesh", "Arunachal Pradesh", "Assam", "Bihar", "Chhattisgarh", "Goa", "Gujarat", "Haryana",
    "Himachal Pradesh", "Jharkhand", "Karnataka", "Kerala", "Madhya Pradesh", "Maharashtra", "Manipur",
    "Meghalaya", "Mizoram", "Nagaland", "Odisha", "Punjab", "Rajasthan", "Sikkim", "Tamil Nadu", "Telangana",
    "Tripura", "Uttar Pradesh", "Uttarakhand", "West Bengal", "Andaman and Nicobar Islands", "Chandigarh",
    "Dadra and Nagar Haveli and Daman and Diu", "Delhi", "Jammu and Kashmir", "Ladakh", "Lakshadweep",
    "Puducherry"]


def _state_key(s: str) -> str:
    """'Tamil Nadu', 'TAMILNADU', 'Tamil-Nadu' -> 'tamilnadu'."""
    return re.sub(r"[^a-z]", "", (s or "").lower())


def stamp_state(st, sc: dict) -> tuple[str | None, str]:
    """(state, 'name' | 'pin') from the stamp: the state name in its place/address text (the last one
    named, as the address ends with 'State, India'), else from the PIN's first two digits."""
    text = _state_key(f"{st.place or ''} {st.address or ''}")
    found = [(text.rfind(_state_key(s)), s) for s in INDIAN_STATES if _state_key(s) in text]
    # a longer name wins over one inside it at the same place (e.g. 'Andhra Pradesh' vs 'Pradesh' names)
    if found:
        return max(found, key=lambda x: (x[0] + len(_state_key(x[1])), len(x[1])))[1], "name"
    if st.pin:
        s = (sc.get("state_from_pin_prefix") or {}).get(st.pin[:2])
        if s:
            return s, "pin"
    return None, ""


def photo_findings(pd: PhotoData, b: SBatch, cfg: dict, main_cfg: dict):
    """(date item, problems, notes, count) for one photo on its own (no comparison with other sides)."""
    from check_photos import WEEKDAYS, _time_to_minutes, check_plus_code, exif_gps_distance_m, exif_time_diff_minutes
    sc = cfg["checks"]
    problems: list[tuple[str, str]] = []
    notes: list[str] = []
    date_item = ""
    if pd.error:
        return "", [("other", pd.error)], notes, None
    st = pd.stamp
    status = st.status
    if status == "not found":
        problems.append(("stamp", "no geotag stamp"))
    else:
        # date
        if not b.dates:
            problems.append(("date", "no usable training date in sheet"))
        elif st.date is None:
            problems.append(("stamp", "stamp date unreadable"))
        else:
            hit = match_date(st.date, b.dates)
            if hit:
                date_item = "Date OK" + (f" ({SWAPPED_NOTE})" if hit.note else "")
            else:
                problems.append(("date", f"date mismatch: stamp {_fmt(st.date)} vs training "
                                         + " or ".join(_fmt(r.value) for r in b.dates)))
        # time of day
        t = _time_to_minutes(st.time) if st.time else None
        lo, hi = (_time_to_minutes(x) for x in sc["time_window"])
        if t is None:
            problems.append(("stamp", "stamp time unreadable"))
        elif not lo <= t <= hi:
            problems.append(("date", f"time {st.time} outside {sc['time_window'][0]}-{sc['time_window'][1]}"))
        # weekday printed vs real
        if st.date and st.weekday and st.weekday != WEEKDAYS[st.date.weekday()]:
            problems.append(("stamp", f"stamp weekday {st.weekday} is wrong for {_fmt(st.date)} (edited or misread)"))
        # plus code vs printed lat/long
        if st.plus_code and st.latitude is not None:
            pc = check_plus_code(st, None, None, main_cfg)
            if pc.status != "PASS" and "m from the printed" in pc.reason:
                dist = re.search(r"([\d,]+) m from the printed", pc.reason).group(1)
                problems.append(("stamp", f"plus code {dist} m from printed lat/long (edited or misread)"))
        # location: the state (17 Dec); the PIN is only a note
        want = {_state_key(s): s for s in b.states}
        state, via = stamp_state(st, sc)
        if not want:
            notes.append("no state in sheet")
        elif state is None:
            problems.append(("stamp", "state not readable on stamp"))
        elif _state_key(state) not in want:
            problems.append(("location", f"location mismatch: stamp state {state} vs batch state "
                                         + "/".join(b.states)))
        else:
            date_item = "; ".join(x for x in (date_item, "State OK" + (" (from the stamp PIN)" if via == "pin" else "")) if x)
        if st.pin is None:
            notes.append("stamp PIN unreadable")
        elif st.pin not in b.pins if sc.get("pin_match") == "any_learner" else st.pin != b.pin:
            notes.append(f"stamp PIN {st.pin} vs batch PIN {'/'.join(p for p, _ in b.pins.most_common())}")
        if st.latitude is None or st.longitude is None:
            notes.append("lat/long unreadable")
        # EXIF (FLAG-only by project rule: notes, never a Mismatch on its own)
        ex = pd.exif
        if ex is not None and ex.present:
            ec = main_cfg["checks"]["exif"]
            if any(k.lower() in ex.text.lower() for k in ec["editor_keywords"]):
                notes.append("EXIF names editing software")
            d = exif_time_diff_minutes(st, ex)
            if d is not None and d > ec["max_time_diff_minutes"]:
                notes.append(f"EXIF time differs from stamp by {d:,.0f} min")
            g = exif_gps_distance_m(st, ex)
            if g is not None and g > ec["max_gps_distance_m"]:
                notes.append(f"EXIF GPS {g:,.0f} m from stamp")
    # headcount
    count = max(0, pd.hc.combined_count - sc["trainers_in_photo"]) if pd.hc else None
    if count is not None:
        # Allowed gap, either way: the larger of N people and a share of the learners (15 Dec, Krishna:
        # 3 people or 10%; more people than learners is a Mismatch too, for now).
        L = b.learners
        tol = max(sc["headcount_tolerance_people"], sc["headcount_tolerance_share"] * L)
        if abs(count - L) > tol:
            if count < sc["partial_view_below"] * L:
                problems.append(("headcount", f"partial view: {count} visible vs {L} learners"))
            else:
                problems.append(("headcount", f"headcount: {count} visible vs {L} learners"))
    return date_item, problems, notes, count


def _median(xs):
    xs = sorted(xs)
    n = len(xs)
    return (xs[n // 2] if n % 2 else (xs[n // 2 - 1] + xs[n // 2]) / 2) if xs else None


def side_comparisons(chosen: dict[str, PhotoData], cfg: dict, dc: dict) -> dict[str, list[tuple[str, str]]]:
    """Problems from comparing a batch's sides with each other: same photo / same camera position,
    a side far from the others, a side taken long before or after the others."""
    import numpy as np
    from check_photos import distance_km
    from dup_index import ransac_inliers
    sc = cfg["checks"]
    out = {s: [] for s in chosen}
    sides = [s for s, pd in chosen.items() if pd.fp is not None]
    for i, a in enumerate(sides):
        for b_ in sides[i + 1:]:
            fa, fb = chosen[a].fp, chosen[b_].fp
            if fa.sha256 == fb.sha256:
                kind = "exact copy"
            elif int(np.unpackbits(np.array([fa.phash ^ fb.phash], dtype=np.uint64).view(np.uint8)).sum()) \
                    <= dc["phash_max_distance"]:
                kind = "same photo"
            else:
                inl = ransac_inliers(fa.points, fa.descriptors, fb.points, fb.descriptors)
                kind = f"same camera position ({inl} matching points)" if inl >= sc["side_same_position_inliers"] else ""
            if kind:
                out[a].append(("side duplicate", f"{kind} as {b_}"))
                out[b_].append(("side duplicate", f"{kind} as {a}"))
    # coordinates
    pts = {s: (pd.stamp.latitude, pd.stamp.longitude) for s, pd in chosen.items()
           if pd.stamp is not None and pd.stamp.latitude is not None and pd.stamp.longitude is not None}
    if len(pts) >= 2:
        for s, (la, lo) in pts.items():
            d = [distance_km(la, lo, *pts[o]) * 1000 for o in pts if o != s]
            m = _median(d)
            if m > sc["side_max_distance_m"]:
                out[s].append(("location", f"{m:,.0f} m from the other sides"))
    # time
    times = {s: _stamp_datetime(pd.stamp) for s, pd in chosen.items()}
    times = {s: t for s, t in times.items() if t}
    if len(times) >= 2:
        for s, t in times.items():
            m = _median([abs((t - times[o]).total_seconds()) / 3600 for o in times if o != s])
            if m > sc["side_max_time_gap_h"]:
                out[s].append(("date", f"taken {m:.1f} h apart from the other sides"))
    return out


def cross_batch_duplicates(items: list[tuple[str, str, PhotoData]], main_cfg: dict) -> dict[str, list[str]]:
    """relpath -> copies of it in OTHER batches of this run, and in earlier runs (saved index)."""
    from dup_index import DuplicateIndex
    dc = main_cfg["checks"]["duplicates"]
    labels = {"exact": "exact copy", "near": "same photo", "crop": "cropped/edited copy"}
    found: dict[str, list[str]] = collections.defaultdict(list)

    # 1) This run's photos against each other, in a fresh in-memory index, so the result never depends
    #    on earlier runs. (A photo already in the saved index takes nearly all lookup votes for itself,
    #    which hid every other batch on re-runs; 15 Dec.) The batch's own sides are skipped before the
    #    index picks its candidates; they are compared in side_comparisons().
    mem = DuplicateIndex(Path(":memory:"), dc)
    by_pos: dict[int, tuple[str, str]] = {}
    for batch, side, pd in items:
        if pd.fp is None:
            continue
        skip = {p for p, rec in enumerate(mem.records) if (rec.batch or "") == batch}
        for m in mem.find(pd.fp, skip=skip):
            found[pd.rel].append(f"{labels[m.kind]} of a photo in batch {m.record.batch or 'unknown'}")
            found[by_pos[m.pos][1]].append(f"{labels[m.kind]} of a photo in batch {batch}")
        by_pos[mem.add(pd.fp, pd.rel, batch, None)] = (batch, pd.rel)
    mem.close()

    # 2) The saved index (index/photo_index.sqlite): photos it hasn't seen are checked against earlier
    #    runs (other projects, earlier evidence) and then remembered.
    index = DuplicateIndex(main_cfg["paths"]["index_file"], dc)
    this_run = {pd.rel for _, _, pd in items}
    for batch, side, pd in items:
        if pd.fp is None or index.same_submission(pd.fp, pd.rel, batch) is not None:
            continue
        skip = {p for p, rec in enumerate(index.records) if rec.file_name in this_run}
        for m in index.find(pd.fp, skip=skip):
            found[pd.rel].append(f"{labels[m.kind]} of {m.record.file_name} (batch {m.record.batch or 'unknown'}, "
                                 f"checked {m.record.checked_on})")
        st = pd.stamp
        index.add(pd.fp, pd.rel, batch, _fmt(st.date) if st is not None and st.date else None)
    index.save()
    index.close()
    return found


def evaluate(batches, mapped, photos: dict[str, PhotoData], cfg, main_cfg, dups) -> list[SideResult]:
    dc = main_cfg["checks"]["duplicates"]
    by_side = {(m.batch, m.side): m for m in mapped}
    results = []
    for b in batches.values():
        chosen: dict[str, PhotoData] = {}
        per_side: dict[str, SideResult] = {}
        for side in cfg["sides"]:
            m = by_side[(b.number, side)]
            r = per_side[side] = SideResult(b.number, side, "", "", learners=b.learners)
            if m.status == "no link":
                r.verdict, r.remark = "Missing", "no photo link in sheet"
                continue
            if not m.files:
                r.verdict, r.remark = "Missing", ("linked folder has no photos" if m.status.startswith("folder")
                                                  else "no file at the linked path")
                continue
            # a folder link: take the photo with the fewest problems
            cands = []
            for p in m.files:
                rel = p.relative_to(cfg["photos_dir"]).as_posix()
                pd = photos[rel]
                cands.append((len(photo_findings(pd, b, cfg, main_cfg)[1]), rel, pd))
            cands.sort(key=lambda c: c[0])
            r.photos = [c[1] for c in cands]
            r.chosen, chosen[side] = cands[0][1], cands[0][2]
        comp = side_comparisons(chosen, cfg, dc)
        for side, pd in chosen.items():
            r = per_side[side]
            date_item, problems, notes, count = photo_findings(pd, b, cfg, main_cfg)
            problems += comp.get(side, [])
            # copies in other batches: a note to check, not a Mismatch (15 Dec, Krishna)
            notes = notes + list(dict.fromkeys(dups.get(pd.rel, [])))
            r.problems, r.count = problems, count
            if pd.hc:
                r.male, r.female, r.unknown = (pd.hc.gender_count(g) for g in ("male", "female", "unknown"))
            r.annotated = pd.annotated
            r.verdict = "Mismatch" if problems else "Match"
            items = [date_item] if date_item else []
            items += [t for _, t in problems]
            if count is not None and not any(c == "headcount" for c, _ in problems):
                items.append(f"{count} visible vs {b.learners} learners")   # like the reviewer's "~N visible"
            if pd.angle:
                items.append(f"photo content sideways, counted turned {pd.angle}°")
            if len(r.photos) > 1:
                items.append(f"folder link: {len(r.photos)} photos, verdict from the one with fewer problems")
            if notes:
                items.append("check: " + ", ".join(notes))
            r.remark = "; ".join(items)
            r.remark = r.remark[:1].upper() + r.remark[1:]
        results.extend(per_side.values())
    return results


def cmd_check(args, cfg: dict) -> None:
    import json
    from check_photos import load_config
    main_cfg = load_config(Path(args.config))
    batches = read_batches(cfg)
    if args.batches:
        batches = dict(list(batches.items())[:args.batches])
    index = FileIndex(cfg["photos_dir"])
    mapped = map_links(batches, index)
    items = linked_photos(batches, mapped, cfg["photos_dir"])
    per_side = collections.Counter((b, s) for b, s, _ in items)
    seen = collections.Counter()
    labels = {}
    for b, s, rel in items:
        seen[(b, s)] += 1
        labels[rel] = f"{b}_{s}" + (f"_{seen[(b, s)]}" if per_side[(b, s)] > 1 else "")
    store = PhotoStore(main_cfg)
    ann_dir = ROOT / "reports" / "swasti" / "annotated"
    rels = list(dict.fromkeys(rel for _, _, rel in items))
    print(f"Photos to check: {len(rels)} (from {len({(b, s) for b, s, _ in items})} sides)", flush=True)
    photos = analyse(rels, cfg["photos_dir"], main_cfg, store, ann_dir, label=labels.get)
    all_linked = {rel for _, _, rel in linked_photos(batches, map_links(read_batches(cfg), index), cfg["photos_dir"])}
    unlinked = sorted(set(p.relative_to(cfg["photos_dir"]).as_posix() for p in index.files) - all_linked)
    if args.batches:
        unlinked = []
    extra = analyse(unlinked, cfg["photos_dir"], main_cfg, store, ann_dir, full=False)

    dups = cross_batch_duplicates([(b, s, photos[rel]) for b, s, rel in items], main_cfg)
    results = evaluate(batches, mapped, photos, cfg, main_cfg, dups)

    # unlinked photos: only reported (not given verdicts); do they repeat a linked photo?
    from dup_index import DuplicateIndex
    di = DuplicateIndex(main_cfg["paths"]["index_file"], main_cfg["checks"]["duplicates"])
    unl_hits = sum(1 for rel in unlinked if extra[rel].fp is not None and di.find(extra[rel].fp))
    di.close()

    out = WORK / "step2_results.jsonl"
    with out.open("w", encoding="utf-8") as f:
        for r in results:
            f.write(json.dumps(r.__dict__, default=str) + "\n")
    summarise(results, unlinked, unl_hits, cfg)
    print(f"\nPer-side results (local only): {out.relative_to(ROOT)}; annotated images: reports/swasti/annotated/")


def problem_kind(text: str) -> str:
    """A problem's wording with the numbers and side names taken out, for counting by type
    (also keeps PINs and times out of the console)."""
    return re.sub(r" as (Front|Back|Left|Right)\b", "", re.sub(r"\d[\d,.]*(/\d+)*", "N", text))


def summarise(results: list[SideResult], unlinked: list[str], unl_hits: int, cfg: dict) -> None:
    v = collections.Counter(r.verdict for r in results)
    print(f"\n== Step 2 results: {len(results)} sides ==")
    print("Verdicts: " + ", ".join(f"{k} {v[k]}" for k in ("Match", "Mismatch", "Missing")))
    cats = collections.Counter(c for r in results for c in {c for c, _ in r.problems})
    print("Sides with a problem, by kind: " + ", ".join(f"{c} {cats[c]}" for c in CATEGORIES if cats[c]))
    kinds = collections.Counter(problem_kind(t) for r in results for _, t in r.problems)
    print("Problem types: " + "; ".join(f"{k} {n}" for k, n in kinds.most_common()))
    counted = [r for r in results if r.count is not None]
    sc = cfg["checks"]
    tol = {id(r): max(sc["headcount_tolerance_people"], sc["headcount_tolerance_share"] * r.learners) for r in counted}
    within = sum(1 for r in counted if abs(r.count - r.learners) <= tol[id(r)])
    over = sum(1 for r in counted if r.count - r.learners > tol[id(r)])
    under = sum(1 for r in counted if r.learners - r.count > tol[id(r)])
    print(f"Headcount: {within}/{len(counted)} sides within max({sc['headcount_tolerance_people']} people, "
          f"{sc['headcount_tolerance_share']:.0%}) of learners; short {under} "
          f"(of which partial view {sum(1 for r in results for _, t in r.problems if t.startswith('partial view'))}), "
          f"over {over}")
    print(f"Copies in other batches (now a 'check:' note, not a Mismatch): "
          f"{sum(1 for r in results if 'of a photo in batch' in r.remark)} sides")
    batches = collections.defaultdict(list)
    for r in results:
        batches[r.batch].append(r.verdict)
    print(f"Batches with all 4 sides Match: {sum(1 for vs in batches.values() if all(x == 'Match' for x in vs))}"
          f" of {len(batches)}")
    print(f"Unlinked photos: {len(unlinked)}, of which repeat an indexed photo: {unl_hits}")


# ---------------------------------------------------------------- step 3: write tool columns into a copy

TOOL_HEADERS = ["Tool Front", "Tool Front Remarks", "Tool Back", "Tool Back Remarks", "Tool Left",
                "Tool Left Remarks", "Tool Right", "Tool Right Remarks", "Tool Headcount (F/B/L/R)"]


def col_num(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
ROW_RE = re.compile(r'(<row r="(\d+)"[^>]*>)(.*?)(</row>)', re.S)


def _xml_text(s: str) -> str:
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _inline_cell(ref: str, text: str, style: str | None) -> str:
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{_xml_text(text)}</t></is></c>'


def sheet_part(zf, sheet_name: str) -> str:
    wb = zf.read("xl/workbook.xml").decode("utf-8")
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(r'<sheet [^>]*name="' + re.escape(sheet_name) + r'"[^>]*r:id="([^"]+)"', wb)
    rid = m.group(1)
    rel = re.search(r'<Relationship [^>]*Id="' + re.escape(rid) + r'"[^>]*/>', rels).group(0)
    target = re.search(r'Target="([^"]+)"', rel).group(1)
    return target.lstrip("/") if target.startswith("/xl/") else "xl/" + target


def insert_columns(xml: str, first_col: int, cells: dict[int, list[tuple[str, str | None]]]) -> tuple[str, int]:
    """Put `cells[row] = [(text, style), ...]` at first_col.. of each row. Existing cells in that range
    must be empty (style only); they are replaced. Returns (new xml, empty cells replaced)."""
    replaced = 0
    width = max(len(v) for v in cells.values())
    last_col = first_col + width - 1

    def fix_row(m):
        nonlocal replaced
        open_tag, r, body, close = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        new = cells.get(r)
        if not new:
            return m.group(0)
        parts = [(col_num(c.group(1)), c.group(0)) for c in CELL_RE.finditer(body)]
        if "".join(p for _, p in parts) != body.replace("\n", "").replace("\r", "") and \
                "".join(p for _, p in parts) != body:
            raise SystemExit(f"Row {r}: unexpected XML inside the row; nothing written.")
        inside = [p for c, p in parts if first_col <= c <= last_col]
        for p in inside:
            if re.search(r"<(v|f|is)\b", p):
                raise SystemExit(f"Row {r}: a cell in the tool columns already has a value; nothing written.")
        replaced += len(inside)
        before = "".join(p for c, p in parts if c < first_col)
        after = "".join(p for c, p in parts if c > last_col)
        added = "".join(_inline_cell(f"{col_letters(first_col + i)}{r}", t, s) for i, (t, s) in enumerate(new) if t)
        return open_tag + before + added + after + close

    head, sep, rest = xml.partition("<sheetData>")
    data, sep2, tail = rest.partition("</sheetData>")
    missing_rows = set(cells) - {int(x) for x in re.findall(r'<row r="(\d+)"', data)}
    if missing_rows:
        raise SystemExit(f"{len(missing_rows)} target row(s) don't exist in the sheet XML; nothing written.")
    data = ROW_RE.sub(fix_row, data)
    return head + sep + data + sep2 + tail, replaced


def headcount_text(rs: dict[str, SideResult], learners: int) -> str:
    def c(s):
        r = rs.get(s)
        return str(r.count) if r and r.count is not None else "-"
    def g(s):
        r = rs.get(s)
        return f"{r.male}/{r.female}" if r and r.male is not None else "-"
    sides = ["Front", "Back", "Left", "Right"]
    counts = [rs[s].count for s in sides if rs.get(s) and rs[s].count is not None]
    most = f"; most on one side: {max(counts)} vs {learners} learners" if counts else ""
    return (" / ".join(c(s) for s in sides) + f" vs {learners} learners (1 trainer excluded){most}; "
            "M/F indicative: " + ", ".join(g(s) for s in sides))


def load_results() -> list[SideResult]:
    import json
    path = WORK / "step2_results.jsonl"
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        d = json.loads(line)
        d["problems"] = [tuple(p) for p in d["problems"]]
        out.append(SideResult(**d))
    return out


def working_rows(cfg: dict) -> dict[str, list[tuple[int, str]]]:
    """Batch -> [(Working Sheet row, unique id)], from the saved (cached) values of the copy's formulas."""
    wb = openpyxl.load_workbook(cfg["workbook"], data_only=True, read_only=True)
    ws = wb[cfg["working_sheet"]]
    hdr = [str(v).strip() if v else "" for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    b_i, id_i = hdr.index(cfg["columns"]["batch"]), hdr.index("Unique id")
    out = collections.defaultdict(list)
    for r, row in enumerate(ws.iter_rows(min_row=cfg["first_data_row"], values_only=True), cfg["first_data_row"]):
        b = row[b_i]
        if b not in (None, "", 0, "0"):
            out[str(b).strip()].append((r, str(row[id_i] or "")))
    return out


def cmd_write(args, cfg: dict) -> None:
    import zipfile
    from datetime import datetime as _dt
    results = load_results()
    by_batch = collections.defaultdict(dict)
    for r in results:
        by_batch[r.batch][r.side] = r
    rows = working_rows(cfg)
    src = cfg["workbook"]
    out_dir = ROOT / "reports" / "swasti"
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"{src.stem}_tool_{_dt.now():%Y%m%d_%H%M}.xlsx"

    with zipfile.ZipFile(src) as zin:
        part = sheet_part(zin, cfg["working_sheet"])
        xml = zin.read(part).decode("utf-8")
        cells_now = {(m.group(1), int(m.group(2))): m.group(0) for m in CELL_RE.finditer(xml)}
        # where to start: the first column after the last one holding any value
        used = [col_num(c) for (c, _), x in cells_now.items() if re.search(r"<(v|f|is)\b", x)]
        first_col = max(used) + 1
        style = lambda ref: (re.search(r' s="(\d+)"', cells_now.get(ref, "")) or [None, None])[1]
        hdr_row = cfg["header_row"] + 1                                    # row 2 holds the sub-headers
        last_used = col_letters(first_col - 1)
        cells: dict[int, list] = {
            cfg["header_row"]: [("Tool review (swasti_review.py)", style(f"{col_letters(max(used))}{cfg['header_row']}") or style(f"AQ{cfg['header_row']}"))],
            hdr_row: [(h, style(f"{last_used}{hdr_row}")) for h in TOOL_HEADERS],
        }
        missing_batches = []
        for b, rs in by_batch.items():
            if b not in rows:
                missing_batches.append(b)
                continue
            vals = []
            for s in ["Front", "Back", "Left", "Right"]:
                r = rs.get(s)
                vals += [r.verdict if r else "", r.remark if r else ""]
            vals.append(headcount_text(rs, next(iter(rs.values())).learners))
            for row, _uid in rows[b]:
                st = style(f"{col_letters(first_col - 2)}{row}")               # the remarks column's style
                cells[row] = [(v, st) for v in vals]
        new_xml, replaced = insert_columns(xml, first_col, cells)
        with zipfile.ZipFile(out, "w") as zout:
            for info in zin.infolist():                                     # same parts, same order
                data = new_xml.encode("utf-8") if info.filename == part else zin.read(info.filename)
                zout.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
    print(f"Wrote {out.relative_to(ROOT)}: {len(TOOL_HEADERS)} columns from {last_used and col_letters(first_col)}"
          f" to {col_letters(first_col + len(TOOL_HEADERS) - 1)} on {len(cells) - 2} learner rows"
          f" ({len(by_batch) - len(missing_batches)} batches); empty formatted cells replaced: {replaced}")
    if missing_batches:
        print(f"  batches not found in {cfg['working_sheet']}: {', '.join(missing_batches)}")
    ok = verify_copy(src, out, part, first_col, len(TOOL_HEADERS), cfg, by_batch, rows)
    if not ok or args.results_file:
        write_results_file(out_dir, by_batch, rows)


def verify_copy(src: Path, out: Path, part: str, first_col: int, width: int, cfg, by_batch, rows) -> bool:
    """Everything in the original is still in the copy: every other part byte-identical; in the edited
    sheet every original cell outside the new columns identical, everything outside sheetData identical,
    row attributes identical; and the copy opens in openpyxl with every original value unchanged."""
    import zipfile
    problems = []
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        if [i.filename for i in a.infolist()] != [i.filename for i in b.infolist()]:
            problems.append("list of parts differs")
        for n in a.namelist():
            if n != part and a.read(n) != b.read(n):
                problems.append(f"part changed: {n}")
        xa, xb = a.read(part).decode("utf-8"), b.read(part).decode("utf-8")
    import xml.etree.ElementTree as ET
    try:
        ET.fromstring(xb.encode("utf-8"))
    except ET.ParseError as e:
        problems.append(f"edited sheet XML is not well-formed ({e})")
    last = first_col + width - 1
    ca ={(m.group(1), m.group(2)): m.group(0) for m in CELL_RE.finditer(xa)}
    cb = {(m.group(1), m.group(2)): m.group(0) for m in CELL_RE.finditer(xb)}
    changed = [k for k, v in ca.items() if not first_col <= col_num(k[0]) <= last and cb.get(k) != v]
    if changed:
        problems.append(f"{len(changed)} original cell(s) changed")
    lost_inside = [k for k, v in ca.items() if first_col <= col_num(k[0]) <= last and re.search(r"<(v|f|is)\b", v)]
    if lost_inside:
        problems.append(f"{len(lost_inside)} original value(s) in the new columns")
    strip = lambda x: re.sub(r"<sheetData>.*</sheetData>", "", x, flags=re.S)
    if strip(xa) != strip(xb):
        problems.append("sheet settings outside the cell data changed (formatting, merges, validation...)")
    if re.findall(r'<row [^>]*>', xa) != re.findall(r'<row [^>]*>', xb):
        problems.append("row settings changed")
    extra = [k for k in cb if k not in ca and not first_col <= col_num(k[0]) <= last]
    if extra:
        problems.append(f"{len(extra)} cell(s) added outside the new columns")
    # opens in openpyxl; every original value (all sheets) the same; new values as intended
    try:
        wa = openpyxl.load_workbook(src, data_only=False, read_only=True)
        wb2 = openpyxl.load_workbook(out, data_only=False, read_only=True)
        diffs = 0
        def val(row, i):          # array formulas are objects without ==; compare their range and text
            v = row[i] if i < len(row) else None
            return (type(v).__name__, getattr(v, "ref", None), v.text) if hasattr(v, "text") else v
        for name in wa.sheetnames:
            for ra, rb in zip(wa[name].iter_rows(values_only=True), wb2[name].iter_rows(values_only=True)):
                n = len(ra) if name != cfg["working_sheet"] else min(len(ra), first_col - 1)
                diffs += sum(1 for i in range(n) if val(ra, i) != val(rb, i))
        if diffs:
            problems.append(f"{diffs} value(s) read differently by openpyxl")
        ws = wb2[cfg["working_sheet"]]
        wrong = 0
        want = {row: by_batch[b] for b in by_batch if b in rows for row, _ in rows[b]}
        for r, row in enumerate(ws.iter_rows(min_row=1, values_only=True), 1):
            if r in want:
                got = [row[first_col - 1 + 2 * i] if first_col - 1 + 2 * i < len(row) else None for i in range(4)]
                exp = [want[r][s].verdict if s in want[r] else None for s in ["Front", "Back", "Left", "Right"]]
                wrong += got != exp
        if wrong:
            problems.append(f"{wrong} row(s) with unexpected tool verdicts")
    except Exception as e:
        problems.append(f"copy could not be read back ({type(e).__name__})")
    print("Check of the copy: " + ("nothing lost or changed — every other part byte-identical, every original cell "
                                   "identical, values read back as intended" if not problems else "PROBLEMS: " + "; ".join(problems)))
    return not problems


def write_results_file(out_dir: Path, by_batch, rows) -> None:
    from datetime import datetime as _dt
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tool results"
    ws.append(["Batch Number", "Unique id"] + TOOL_HEADERS)
    for b, rs in by_batch.items():
        vals = []
        for s in ["Front", "Back", "Left", "Right"]:
            r = rs.get(s)
            vals += [r.verdict if r else "", r.remark if r else ""]
        vals.append(headcount_text(rs, next(iter(rs.values())).learners))
        for _row, uid in rows.get(b, [(None, "")]):
            ws.append([b, uid] + vals)
    out = out_dir / f"swasti_tool_results_{_dt.now():%Y%m%d_%H%M}.xlsx"
    wb.save(out)
    print(f"Separate results file (batch number, unique id, tool columns): {out.relative_to(ROOT)}")


# ---------------------------------------------------------------- report: tool copy of the Working Sheet

TOOL_SHEET = "Working Sheet (Tool)"
CMP_SHEET = "Tool vs Reviewer"
SIDES = ["Front", "Back", "Left", "Right"]
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
WS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
WS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"


def verdict_columns(cfg: dict) -> dict[str, tuple[str, str]]:
    """Side -> (verdict column, remark column) letters of the reviewer's columns, from the row-2 headers."""
    wb = openpyxl.load_workbook(cfg["workbook"], read_only=True)
    ws = wb[cfg["working_sheet"]]
    sub = [str(v).strip() if v else "" for v in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    wb.close()
    return {s: (col_letters(sub.index(v) + 1), col_letters(sub.index(r) + 1))
            for s, (v, r) in cfg["manual_columns"].items()}


def replace_cells(xml: str, cells: dict[int, dict[str, str]]) -> tuple[str, dict]:
    """Set `cells[row][col] = text` as inline strings, keeping each cell's own style. Every target cell
    must already exist in the sheet (so its formatting is the original's). Returns (xml, {(col,row): style})."""
    styles = {}

    def fix_row(m):
        open_tag, r, body, close = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        new = cells.get(r)
        if not new:
            return m.group(0)
        parts = [(c.group(1), c.group(0)) for c in CELL_RE.finditer(body)]
        if "".join(p for _, p in parts) != body:
            raise SystemExit(f"Row {r}: unexpected XML inside the row; nothing written.")
        seen = set()
        out = []
        for col, p in parts:
            if col in new:
                st = (re.search(r'^<c [^>]*?\bs="(\d+)"', p) or [None, None])[1]
                styles[(col, r)] = st
                out.append(_inline_cell(f"{col}{r}", new[col], st) if new[col] else
                           (f'<c r="{col}{r}" s="{st}"/>' if st else f'<c r="{col}{r}"/>'))
                seen.add(col)
            else:
                out.append(p)
        if set(new) - seen:
            raise SystemExit(f"Row {r}: target cell(s) {sorted(set(new) - seen)} missing; nothing written.")
        return open_tag + "".join(out) + close

    head, sep, rest = xml.partition("<sheetData>")
    data, sep2, tail = rest.partition("</sheetData>")
    data = ROW_RE.sub(fix_row, data)
    missing = set(cells) - {r for _, r in styles}
    if missing:
        raise SystemExit(f"{len(missing)} target row(s) don't exist in the sheet XML; nothing written.")
    return head + sep + data + sep2 + tail, styles


def _new_uids(xml: str) -> str:
    import uuid
    return re.sub(r'xr:uid="\{[0-9A-Fa-f-]+\}"', lambda _: f'xr:uid="{{{str(uuid.uuid4()).upper()}}}"', xml)


def _cell(ref: str, v, style: str | None) -> str:
    s = f' s="{style}"' if style else ""
    if isinstance(v, bool) or v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        return f'<c r="{ref}"{s}><v>{v}</v></c>'
    return _inline_cell(ref, str(v), style)


def comparison_sheet(rows: list[list], styles: dict[int, str], widths: list[float], table_header: int,
                     n_cols: int) -> str:
    """A plain sheet: rows of values; styles[row] = style index for that whole row (title, header...)."""
    body = []
    for i, vals in enumerate(rows, 1):
        st = styles.get(i, styles.get(0))
        cs = "".join(_cell(f"{col_letters(j)}{i}", v, st) for j, v in enumerate(vals, 1))
        body.append(f'<row r="{i}">{cs}</row>' if cs else f'<row r="{i}"/>')
    last = len(rows)
    cols = "".join(f'<col min="{j}" max="{j}" width="{w}" customWidth="1"/>' for j, w in enumerate(widths, 1))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<worksheet xmlns="{NS_MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheetPr><tabColor rgb="FF1F4E78"/></sheetPr>'
            f'<dimension ref="A1:{col_letters(n_cols)}{last}"/>'
            f'<sheetViews><sheetView workbookViewId="0"><pane ySplit="{table_header}" topLeftCell="A{table_header + 1}" '
            'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
            '<sheetFormatPr defaultRowHeight="14.5"/>'
            f'<cols>{cols}</cols><sheetData>{"".join(body)}</sheetData>'
            f'<autoFilter ref="A{table_header}:{col_letters(n_cols)}{last}"/>'
            '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')


def comparison_rows(results, manual, cfg) -> tuple[list[list], dict[int, str], int]:
    """Rows of the Tool vs Reviewer sheet, the row -> kind map (title / head / text), and the table header row."""
    from datetime import date
    sc = cfg["checks"]
    rows, kind = [], {}
    def add(vals, k="text"):
        rows.append(vals)
        kind[len(rows)] = k
    by_key = {(r.batch, r.side): r for r in results}
    tol = (f"±{sc['headcount_tolerance_people']} people" if not sc["headcount_tolerance_share"] else
           f"within {sc['headcount_tolerance_people']} people or {sc['headcount_tolerance_share']:.0%} of learners, whichever is larger")
    add(["Tool review of the geotag photos: tool vs reviewer"], "title")
    add([f"Made {date.today():%d %b %Y} by swasti_review.py from this workbook and the photos its links point to. "
         f"The original Working Sheet is unchanged; the tool's verdicts are in '{TOOL_SHEET}', columns BA-BH."])
    add([])
    add(["Rules used", ""], "head")
    for name, text in [
        ("Verdict", "Match = no problem found. Mismatch = at least one problem (all listed in the remark). "
                    "Missing = no photo link in the sheet, or no file at the linked path."),
        ("Stamp", "No geotag stamp, or its date / time / state unreadable = Mismatch."),
        ("Date and time", f"Stamp date = training date (both readings of a day/month-ambiguous date accepted); "
                          f"time between {sc['time_window'][0]} and {sc['time_window'][1]}; weekday; plus code agrees with the printed lat/long."),
        ("Location", "State only: the state on the stamp (its address, or if unreadable the PIN's first two digits) "
                     "= the batch's Beneficiary State. PINs and place names are not used for the verdict."),
        ("Headcount", f"People counted minus {sc['trainers_in_photo']} trainer, {tol} of the learners in the sheet, "
                      f"either way (more people than learners is a Mismatch too). Under {sc['partial_view_below']:.0%} "
                      "of learners is worded 'partial view'. Counts are the tool's; it is within ±3 of exact hand "
                      "counts on 16 of 21 pilot photos, so some headcount Mismatches are counting error."),
        ("Sides", f"Two sides that are the same file, the same picture, or shot from the same spot "
                  f"({sc['side_same_position_inliers']}+ matching points) = Mismatch. A side more than "
                  f"{sc['side_max_distance_m']} m or {sc['side_max_time_gap_h']} h from the other sides = Mismatch."),
        ("Notes ('check: ...')", "A stamp PIN that differs from the learners' PINs, copies of the photo in another "
                                 "batch and EXIF findings are listed for a check, not counted as a Mismatch."),
    ]:
        add([name, text])
    add([])
    v = collections.Counter(r.verdict for r in results)
    per_batch = collections.defaultdict(list)
    for r in results:
        per_batch[r.batch].append(r.verdict)
    add([f"All {len(per_batch)} batches ({len(results)} sides)", ""], "head")
    add(["Match", v["Match"]]); add(["Mismatch", v["Mismatch"]]); add(["Missing", v["Missing"]])
    add(["Batches with all 4 sides Match", sum(all(x == "Match" for x in vs) for vs in per_batch.values())])
    cats = collections.Counter(c for r in results for c in {c for c, _ in r.problems})
    for c in CATEGORIES:
        if cats[c]:
            add([f"Sides with a {c} problem", cats[c]])
    add([])
    pairs = [(k, manual[k], by_key[k]) for k in manual if k in by_key]
    agree = sum(1 for _, (mv, _), r in pairs if mv == r.verdict)
    labels = ["Match", "Mismatch", "Missing"]
    add([f"Tool vs reviewer: {len({k[0] for k, _, _ in pairs})} reviewed batches, {len(pairs)} photos", ""], "head")
    add(["Verdicts agree", f"{agree} of {len(pairs)} ({100 * agree / len(pairs):.0f}%)"])
    add(["Reviewer (rows) / tool (columns)"] + labels, "head")
    for mv in labels:
        add([f"Reviewer {mv}"] + [sum(1 for _, (m, _), r in pairs if m == mv and r.verdict == tv) for tv in labels])
    hc = [(int(VISIBLE_RE.search(mr).group(1)), r.count) for _, (_, mr), r in pairs
          if VISIBLE_RE.search(mr) and r.count is not None]
    if hc:
        d = [t - m for m, t in hc]
        add([f"Headcount, {len(hc)} photos with a reviewer '~N visible'",
             f"tool within ±2 of the reviewer on {sum(abs(x) <= 2 for x in d)}, within ±3 on {sum(abs(x) <= 3 for x in d)}; "
             f"mean difference {sum(d) / len(d):+.1f} (+ = tool counts more)"])
    add([])
    add(["Every reviewed photo (disagreements first). Reviewer columns copied from the Working Sheet as they are."])
    header = len(rows) + 1
    add(["Batch Number", "Side", "Reviewer", "Tool", "Same verdict", "Learners", "Tool count (trainer excluded)",
         "Reviewer ~N visible", "Reviewer remark", "Tool remark"], "head")
    order = sorted(pairs, key=lambda p: (p[1][0] == p[2].verdict, p[0][0], SIDES.index(p[0][1])))
    for (b, s), (mv, mr), r in order:
        m = VISIBLE_RE.search(mr or "")
        add([b, s, mv, r.verdict, "Yes" if mv == r.verdict else "No", r.learners,
             r.count if r.count is not None else "", int(m.group(1)) if m else "", mr, r.remark])
    return rows, kind, header


def build_report(src: Path, out: Path, cfg: dict, results, manual) -> dict:
    """Copy of the workbook: every part as it is, plus TOOL_SHEET (an exact copy of the Working Sheet
    with the tool's verdicts in the reviewer's columns) after the Working Sheet, and CMP_SHEET last."""
    import zipfile
    by_batch = collections.defaultdict(dict)
    for r in results:
        by_batch[r.batch][r.side] = r
    rows = working_rows(cfg)
    vcols = verdict_columns(cfg)
    targets: dict[int, dict[str, str]] = {}
    for b, rs in by_batch.items():
        if b not in rows:
            raise SystemExit(f"batch {b} not found in the Working Sheet; nothing written.")
        vals = {}
        for s in SIDES:
            r = rs.get(s)
            vals[vcols[s][0]] = r.verdict if r else ""
            vals[vcols[s][1]] = r.remark if r else ""
        for row, _ in rows[b]:
            targets[row] = vals
    with zipfile.ZipFile(src) as zin:
        names = zin.namelist()
        part = sheet_part(zin, cfg["working_sheet"])
        wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
        rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        ct = zin.read("[Content_Types].xml").decode("utf-8")
        app = zin.read("docProps/app.xml").decode("utf-8")
        ws_xml = zin.read(part).decode("utf-8")
        styles_xml = zin.read("xl/styles.xml").decode("utf-8")

        # --- the tool sheet: same XML, not tab-selected (two selected tabs = grouped sheets), new revision ids
        tool_xml = _new_uids(ws_xml.replace(' tabSelected="1"', "", 1))
        tool_xml, kept_styles = replace_cells(tool_xml, targets)

        # --- the comparison sheet, styled with the workbook's own header / text styles
        cmp_rows, kinds, header = comparison_rows(results, manual, cfg)
        st_of = lambda ref: re.search(r'<c r="' + ref + r'"[^>]*?\bs="(\d+)"', ws_xml).group(1)
        style_map = {"title": st_of("BA1"), "head": st_of("BA2"), "text": st_of(f"BA{cfg['first_data_row']}")}
        cmp_xml = comparison_sheet(cmp_rows, {i: style_map[k] for i, k in kinds.items()},
                                   [28, 9, 11, 11, 9, 9, 12, 12, 70, 90], header, 10)

        # --- register both sheets
        n = 1
        while f"xl/worksheets/sheet{n}.xml" in names:
            n += 1
        p_tool, p_cmp = f"xl/worksheets/sheet{n}.xml", f"xl/worksheets/sheet{n + 1}.xml"
        rid_n = max(int(x) for x in re.findall(r'Id="rId(\d+)"', rels)) + 1
        rid_tool, rid_cmp = f"rId{rid_n}", f"rId{rid_n + 1}"
        sid = max(int(x) for x in re.findall(r'<sheet [^>]*sheetId="(\d+)"', wb_xml)) + 1
        sheets = re.findall(r"<sheet [^>]*/>", wb_xml)
        sheet_names = [re.search(r'name="([^"]+)"', s_).group(1) for s_ in sheets]
        if TOOL_SHEET in sheet_names or CMP_SHEET in sheet_names:
            raise SystemExit("the workbook already has a tool sheet; nothing written.")
        pos = sheet_names.index(cfg["working_sheet"])
        new_names = sheet_names[:pos + 1] + [TOOL_SHEET] + sheet_names[pos + 1:] + [CMP_SHEET]
        tool_tag = f'<sheet name="{TOOL_SHEET}" sheetId="{sid}" r:id="{rid_tool}"/>'
        cmp_tag = f'<sheet name="{CMP_SHEET}" sheetId="{sid + 1}" r:id="{rid_cmp}"/>'
        new_wb = wb_xml.replace(sheets[pos], sheets[pos] + tool_tag, 1).replace("</sheets>", cmp_tag + "</sheets>", 1)
        # sheet-local names (the filters) point at sheets by position: shift the ones after the insert
        new_wb = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + (int(m.group(1)) > pos)}"',
                        new_wb)
        ws_filter = re.search(r'<definedName name="_xlnm._FilterDatabase" localSheetId="' + str(pos) +
                              r'" hidden="1">([^<]*)</definedName>', new_wb)
        extra_names = ""
        if ws_filter:
            ref = ws_filter.group(1).replace(f"'{cfg['working_sheet']}'!", f"'{TOOL_SHEET}'!")
            extra_names += f'<definedName name="_xlnm._FilterDatabase" localSheetId="{pos + 1}" hidden="1">{ref}</definedName>'
        extra_names += (f'<definedName name="_xlnm._FilterDatabase" localSheetId="{len(new_names) - 1}" hidden="1">'
                        f"'{CMP_SHEET}'!$A${header}:$J${len(cmp_rows)}</definedName>")
        if "</definedNames>" in new_wb:
            new_wb = new_wb.replace("</definedNames>", extra_names + "</definedNames>", 1)
        else:
            new_wb = new_wb.replace("</sheets>", "</sheets><definedNames>" + extra_names + "</definedNames>", 1)
        new_rels = rels.replace("</Relationships>",
                                f'<Relationship Id="{rid_tool}" Type="{WS_TYPE}" Target="worksheets/sheet{n}.xml"/>'
                                f'<Relationship Id="{rid_cmp}" Type="{WS_TYPE}" Target="worksheets/sheet{n + 1}.xml"/>'
                                "</Relationships>", 1)
        new_ct = ct.replace("</Types>", f'<Override PartName="/{p_tool}" ContentType="{WS_CT}"/>'
                                        f'<Override PartName="/{p_cmp}" ContentType="{WS_CT}"/></Types>', 1)
        new_app = re.sub(r"(<vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>)\d+(</vt:i4>)",
                         lambda m: m.group(1) + str(len(new_names)) + m.group(2), app, count=1)
        new_app = re.sub(r'<TitlesOfParts><vt:vector size="\d+" baseType="lpstr">.*?</vt:vector></TitlesOfParts>',
                         lambda m: f'<TitlesOfParts><vt:vector size="{len(new_names)}" baseType="lpstr">'
                                   + "".join(f"<vt:lpstr>{_xml_text(x)}</vt:lpstr>" for x in new_names)
                                   + "</vt:vector></TitlesOfParts>", new_app, count=1, flags=re.S)
        changed = {"xl/workbook.xml": new_wb, "xl/_rels/workbook.xml.rels": new_rels,
                   "[Content_Types].xml": new_ct, "docProps/app.xml": new_app}
        with zipfile.ZipFile(out, "w") as zout:
            for info in zin.infolist():                               # same parts, same order, then the new two
                data = changed[info.filename].encode("utf-8") if info.filename in changed else zin.read(info.filename)
                zout.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
            zout.writestr(p_tool, tool_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)
            zout.writestr(p_cmp, cmp_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)
    return {"part": part, "p_tool": p_tool, "p_cmp": p_cmp, "targets": targets, "pos": pos,
            "new_names": new_names, "sheet_names": sheet_names, "changed": set(changed), "n_rows": len(cmp_rows),
            "styles": kept_styles}


def verify_report(src: Path, out: Path, info: dict, cfg: dict) -> list[str]:
    """Independent checks of the report file; returns the problems found (empty = all good)."""
    import zipfile
    import xml.etree.ElementTree as ET
    problems = []
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        na, nb = a.namelist(), b.namelist()
        if nb != na + [info["p_tool"], info["p_cmp"]]:
            problems.append("list of parts is not the original's plus the two new sheets")
        for n in na:
            if n not in info["changed"] and a.read(n) != b.read(n):
                problems.append(f"part changed: {n}")
        for n in list(info["changed"]) + [info["p_tool"], info["p_cmp"]]:
            try:
                ET.fromstring(b.read(n))
            except ET.ParseError as e:
                problems.append(f"{n} is not well-formed XML ({e})")
        # workbook.xml: only the two <sheet> entries and the filter names added, sheet-local names re-pointed
        wa, wbx = a.read("xl/workbook.xml").decode(), b.read("xl/workbook.xml").decode()
        cut = lambda x: re.sub(r"<sheets>.*</sheets>|<definedNames>.*</definedNames>", "", x, flags=re.S)
        if cut(wa) != cut(wbx):
            problems.append("workbook settings outside the sheet list / names changed")
        names_b = [re.search(r'name="([^"]+)"', t).group(1) for t in re.findall(r"<sheet [^>]*/>", wbx)]
        if names_b != info["new_names"]:
            problems.append("sheet order is not as planned")
        tags_a = re.findall(r"<sheet [^>]*/>", wa)
        tags_b = re.findall(r"<sheet [^>]*/>", wbx)
        if [t for t in tags_b if TOOL_SHEET not in t and CMP_SHEET not in t] != tags_a:
            problems.append("an original sheet entry changed")
        def local_names(x, order):
            return sorted((order[int(m.group(1))], m.group(2)) for m in
                          re.finditer(r'<definedName name="_xlnm._FilterDatabase" localSheetId="(\d+)" hidden="1">([^<]*)<', x))
        la, lb = local_names(wa, info["sheet_names"]), local_names(wbx, names_b)
        if [x for x in lb if x[0] not in (TOOL_SHEET, CMP_SHEET)] != la:
            problems.append("an original filter name no longer points at its own sheet")
        other_a = re.sub(r'<definedName name="_xlnm._FilterDatabase"[^>]*>[^<]*</definedName>', "", wa)
        other_b = re.sub(r'<definedName name="_xlnm._FilterDatabase"[^>]*>[^<]*</definedName>', "", wbx)
        if cut(other_a) != cut(other_b) or re.findall(r"<definedName [^>]*>[^<]*</definedName>", other_a) != \
                re.findall(r"<definedName [^>]*>[^<]*</definedName>", other_b):
            problems.append("other defined names changed")
        ra = set(re.findall(r"<Relationship [^>]*/>", a.read("xl/_rels/workbook.xml.rels").decode()))
        rb = set(re.findall(r"<Relationship [^>]*/>", b.read("xl/_rels/workbook.xml.rels").decode()))
        if not ra <= rb or len(rb - ra) != 2:
            problems.append("workbook relationships: not the original plus two")
        if "tabSelected" in b.read(info["p_tool"]).decode():
            problems.append("tool sheet is tab-selected (would group with the Working Sheet)")
        # tool sheet vs Working Sheet, XML level
        xa, xt = a.read(info["part"]).decode(), b.read(info["p_tool"]).decode()
    norm = lambda x: re.sub(r'xr:uid="\{[^}]+\}"', 'xr:uid=""', x.replace(' tabSelected="1"', "", 1))
    strip = lambda x: re.sub(r"<sheetData>.*</sheetData>", "", x, flags=re.S)
    if strip(norm(xa)) != strip(norm(xt)):
        problems.append("tool sheet: settings outside the cells differ (formatting, merges, validation, filter...)")
    if re.findall(r"<row [^>]*>", xa) != re.findall(r"<row [^>]*>", xt):
        problems.append("tool sheet: row settings differ")
    ca = {(m.group(1), int(m.group(2))): m.group(0) for m in CELL_RE.finditer(xa)}
    ct_ = {(m.group(1), int(m.group(2))): m.group(0) for m in CELL_RE.finditer(xt)}
    tgt = {(c, r) for r, cols in info["targets"].items() for c in cols}
    if set(ca) != set(ct_):
        problems.append("tool sheet: cells added or removed")
    diff = [k for k in ca if k not in tgt and ca[k] != ct_.get(k)]
    if diff:
        problems.append(f"tool sheet: {len(diff)} cell(s) outside the tool columns differ")
    style = lambda x: (re.search(r'^<c [^>]*?\bs="(\d+)"', x) or [None, None])[1]
    if any(style(ca[k]) != style(ct_[k]) for k in tgt):
        problems.append("tool sheet: a tool cell lost its original formatting")
    # read back with openpyxl: originals identical, tool sheet = Working Sheet except the tool cells
    try:
        wa = openpyxl.load_workbook(src, read_only=True)
        wb2 = openpyxl.load_workbook(out, read_only=True)
        if wb2.sheetnames != info["new_names"]:
            problems.append("openpyxl sees a different sheet list")
        val = lambda v: (type(v).__name__, getattr(v, "ref", None), v.text) if hasattr(v, "text") else v
        diffs = 0
        for name in info["sheet_names"]:
            for x, y in zip(wa[name].iter_rows(values_only=True), wb2[name].iter_rows(values_only=True)):
                diffs += sum(1 for i in range(max(len(x), len(y))) if val(x[i] if i < len(x) else None) != val(y[i] if i < len(y) else None))
        if diffs:
            problems.append(f"{diffs} original value(s) read differently")
        want = {(col_num(c), r): t for r, cols in info["targets"].items() for c, t in cols.items()}
        bad_other = bad_tool = 0
        for r, (x, y) in enumerate(zip(wa[cfg["working_sheet"]].iter_rows(values_only=True),
                                       wb2[TOOL_SHEET].iter_rows(values_only=True)), 1):
            for i in range(max(len(x), len(y))):
                vy = y[i] if i < len(y) else None
                if (i + 1, r) in want:
                    bad_tool += (vy or "") != want[(i + 1, r)]
                else:
                    bad_other += val(x[i] if i < len(x) else None) != val(vy)
        if bad_other:
            problems.append(f"tool sheet: {bad_other} value(s) outside the tool columns differ from the Working Sheet")
        if bad_tool:
            problems.append(f"tool sheet: {bad_tool} tool cell(s) not as intended")
        n_cmp = sum(1 for _ in wb2[CMP_SHEET].iter_rows())
        if n_cmp != info["n_rows"]:
            problems.append(f"{CMP_SHEET}: {n_cmp} rows read back, {info['n_rows']} written")
    except Exception as e:
        problems.append(f"report could not be read back ({type(e).__name__}: {e})")
    finally:
        for w in ("wa", "wb2"):
            if w in locals():
                locals()[w].close()
    return problems


def cmd_report(args, cfg: dict) -> None:
    from datetime import datetime as _dt
    results = load_results()
    manual = manual_reviews(cfg)
    src = cfg["workbook"]
    out_dir = ROOT / "reports" / "swasti"
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"{src.stem}_tool_report_{_dt.now():%Y%m%d_%H%M}.xlsx"
    info = build_report(src, out, cfg, results, manual)
    print(f"Wrote {out.relative_to(ROOT)}: sheets {', '.join(info['new_names'])}")
    print(f"  '{TOOL_SHEET}': tool verdicts and remarks in the reviewer's columns on {len(info['targets'])} learner rows "
          f"({len({r.batch for r in results})} batches); '{CMP_SHEET}': {info['n_rows']} rows")
    problems = verify_report(src, out, info, cfg)
    print("Check of the report: " + ("all original sheets and parts unchanged; tool sheet identical to the Working "
                                     "Sheet except the tool cells; values read back as intended" if not problems
                                     else "PROBLEMS: " + "; ".join(problems)))
    if problems:
        raise SystemExit(1)


# ---------------------------------------------------------------- step 4: accuracy on the reviewed batches

# Problem phrases in the reviewer's remarks, by cause (first match per category counts).
REVIEWER_PROBLEMS = {
    "stamp": r"no (geotag|gps|geo-tag)|without (geotag|gps)|stamp (missing|not)|(stamp|geotag)[^;.]{0,30}(unreadable|illegible|blurred|cropped)",
    "date": r"date (mismatch|differs|does not|doesn.t|not match|wrong)|\btime\b[^;]{0,30}(outside|late|early|night)",
    "location": r"location (mismatch|differs|not)|pin (mismatch|differs)|different pin|km (away|from)",
    "headcount": r"headcount[^;]{0,60}(short|only|fewer|vs)|partly out of frame|not visible",
    "side duplicate": r"same (photo|image|frame|picture|position|angle) as|duplicate|identical|repeat",
    "side orientation": r"not (a |the )?(front|back|left|right)|wrong side|orientation|same side|from behind",
}
VISIBLE_RE = re.compile(r"~\s*(\d+)\s*visible", re.I)


def reviewer_causes(remark: str) -> list[str]:
    return [c for c, p in REVIEWER_PROBLEMS.items() if re.search(p, remark or "", re.I)]


def manual_reviews(cfg: dict) -> dict[tuple[str, str], tuple[str, str]]:
    """(batch, side) -> (manual verdict, remark), from each reviewed batch's first Working Sheet row."""
    wb = openpyxl.load_workbook(cfg["workbook"], data_only=True, read_only=True)
    ws = wb[cfg["working_sheet"]]
    rows = ws.iter_rows(min_row=1, max_row=2, values_only=True)
    h1, h2 = next(rows), next(rows)
    hdr = [str(v).strip() if v else "" for v in h1]
    sub = [str(v).strip() if v else "" for v in h2]
    b_i = hdr.index(cfg["columns"]["batch"])
    cols = {s: (sub.index(v), sub.index(r)) for s, (v, r) in cfg["manual_columns"].items()}
    out = {}
    for row in ws.iter_rows(min_row=cfg["first_data_row"], values_only=True):
        b = str(row[b_i]).strip() if row[b_i] not in (None, "", 0) else ""
        if not b or any((b, s) in out for s in cols):
            continue
        if any(row[vi] for vi, _ in cols.values()):
            for s, (vi, ri) in cols.items():
                out[(b, s)] = (str(row[vi] or "").strip(), str(row[ri] or "").strip())
    return out


def cmd_accuracy(args, cfg: dict) -> None:
    from datetime import datetime as _dt
    results = {(r.batch, r.side): r for r in load_results()}
    manual = manual_reviews(cfg)
    pairs = [(k, manual[k], results[k]) for k in manual if k in results]
    labels = ["Match", "Mismatch", "Missing"]
    agree = sum(1 for _, (mv, _), r in pairs if mv == r.verdict)
    print(f"== Step 4: tool vs reviewer on {len({k[0] for k, _, _ in pairs})} reviewed batches, {len(pairs)} photos ==")
    print(f"Verdict agreement: {agree}/{len(pairs)} = {100 * agree / len(pairs):.1f}%")
    print("\nConfusion (rows = reviewer, columns = tool):")
    print(f"{'':10}" + "".join(f"{l:>10}" for l in labels))
    for mv in labels:
        print(f"{mv:10}" + "".join(f"{sum(1 for _, (m, _), r in pairs if m == mv and r.verdict == tv):>10}" for tv in labels))

    # headcount: reviewer's "~N visible" vs tool count (both exclude the trainer)
    hc = [(int(VISIBLE_RE.search(mr).group(1)), r.count, r.learners) for _, (_, mr), r in pairs
          if VISIBLE_RE.search(mr) and r.count is not None]
    if hc:
        d = [t - m for m, t, _ in hc]
        print(f"\nHeadcount, {len(hc)} photos where the reviewer wrote '~N visible':")
        print(f"  tool within ±1 of reviewer: {sum(abs(x) <= 1 for x in d)}, ±3: {sum(abs(x) <= 3 for x in d)}, "
              f"±5: {sum(abs(x) <= 5 for x in d)}; mean difference {sum(d) / len(d):+.1f} "
              f"(+ = tool counts more), mean absolute {sum(map(abs, d)) / len(d):.1f}")
        rev_partial = sum(1 for m, _, L in hc if m < cfg["checks"]["partial_view_below"] * L)
        tool_partial = sum(1 for _, t, L in hc if t < cfg["checks"]["partial_view_below"] * L)
        both = sum(1 for m, t, L in hc if m < cfg["checks"]["partial_view_below"] * L and t < cfg["checks"]["partial_view_below"] * L)
        print(f"  partial view (<{cfg['checks']['partial_view_below']:.0%} of learners): reviewer {rev_partial}, "
              f"tool {tool_partial}, both {both}")

    # disagreements and their causes
    dis = []
    for k, (mv, mr), r in pairs:
        if mv == r.verdict:
            continue
        if r.verdict == "Missing" or mv == "Missing":
            causes = ["other"]
        elif r.verdict == "Mismatch":          # tool found problems the reviewer accepted
            causes = list(dict.fromkeys(c for c, _ in r.problems))
        else:                                  # reviewer found problems the tool missed
            causes = reviewer_causes(mr) or ["other"]
        dis.append((k, mv, mr, r, causes))
    by_cause = collections.Counter(c for *_, cs in dis for c in cs)
    print(f"\nDisagreements: {len(dis)} (one photo can have several causes)")
    print("  tool Mismatch / reviewer Match: " + str(sum(1 for _, mv, _, r, _ in dis if r.verdict == 'Mismatch' and mv == 'Match')))
    print("  tool Match / reviewer Mismatch: " + str(sum(1 for _, mv, _, r, _ in dis if r.verdict == 'Match' and mv == 'Mismatch')))
    print("  involving Missing: " + str(sum(1 for _, mv, _, r, _ in dis if 'Missing' in (mv, r.verdict))))
    print("By cause: " + ", ".join(f"{c} {by_cause[c]}" for c in CATEGORIES if by_cause[c]))
    # within tool-Mismatch/reviewer-Match, which tool problem types
    tm = collections.Counter(problem_kind(t) for _, mv, _, r, _ in dis
                             if r.verdict == "Mismatch" and mv == "Match" for _, t in r.problems)
    print("  tool problems the reviewer accepted: " + "; ".join(f"{k} {n}" for k, n in tm.most_common()))
    rm = collections.Counter(c for _, mv, mr, r, _ in dis if r.verdict == "Match" and mv == "Mismatch"
                             for c in (reviewer_causes(mr) or ["other"]))
    print("  reviewer problems the tool missed: " + "; ".join(f"{k} {n}" for k, n in rm.most_common()))

    # short list for the console (labels and counts only), full text in a local file
    print("\nDisagreements (short form; full reasons in the local file):")
    for (b, s), mv, mr, r, causes in dis:
        tool_short = "; ".join(re.sub(r"(stamp PIN|batch PIN|training|stamp) [\d/ ]+", r"\1 …", t)
                               for _, t in r.problems) or r.remark
        rev = ", ".join(reviewer_causes(mr)) or ("(no reason given)" if not mr else "other")
        vis = VISIBLE_RE.search(mr or "")
        print(f"  {b} {s}: tool {r.verdict} [{tool_short[:110]}] | reviewer {mv} [{rev}"
              + (f"; ~{vis.group(1)} visible" if vis else "") + "]")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Disagreements"
    ws.append(["Batch", "Side", "Reviewer", "Reviewer remark", "Tool", "Tool remark", "Cause(s)",
               "Reviewer ~visible", "Tool count", "Learners", "Annotated image"])
    for (b, s), mv, mr, r, causes in dis:
        vis = VISIBLE_RE.search(mr or "")
        ws.append([b, s, mv, mr, r.verdict, r.remark, ", ".join(causes), int(vis.group(1)) if vis else None,
                   r.count, r.learners, r.annotated])
    ws2 = wb.create_sheet("All reviewed")
    ws2.append(["Batch", "Side", "Reviewer", "Tool", "Agree", "Reviewer remark", "Tool remark", "Reviewer ~visible",
                "Tool count", "Learners"])
    for (b, s), (mv, mr), r in pairs:
        vis = VISIBLE_RE.search(mr or "")
        ws2.append([b, s, mv, r.verdict, mv == r.verdict, mr, r.remark, int(vis.group(1)) if vis else None,
                    r.count, r.learners])
    out = ROOT / "reports" / "swasti" / f"accuracy_{_dt.now():%Y%m%d_%H%M}.xlsx"
    wb.save(out)
    print(f"\nFull list (local only): {out.relative_to(ROOT)}")


# ---------------------------------------------------------------- district ZIPs

def _safe_member(name: str) -> str | None:
    """Relative path inside the ZIP, or None if it could escape the target folder."""
    rel = name.replace("\\", "/")
    if rel.startswith("/") or re.match(r"^[A-Za-z]:", rel) or ".." in rel.split("/"):
        return None
    return rel


def cmd_zips(args, cfg: dict) -> None:
    """Test each ZIP (every member's CRC), and with --extract, unpack them into photos_dir."""
    import zipfile
    target = cfg["photos_dir"]
    ok_all = True
    for z in args.zip:
        z = Path(z)
        print(f"== {z.name} ({z.stat().st_size / 1e6:.1f} MB) ==")
        try:
            with zipfile.ZipFile(z) as zf:
                infos = [i for i in zf.infolist() if not i.is_dir()]
                photos = [i for i in infos if Path(i.filename).suffix.lower() in PHOTO_EXTS]
                unsafe = [i for i in infos if _safe_member(i.filename) is None]
                bad = zf.testzip()                     # reads every member, checks its CRC
                tops = collections.Counter(_safe_member(i.filename).split("/")[0] if _safe_member(i.filename) else "?"
                                           for i in infos)
                print(f"  files {len(infos)}, photos {len(photos)}, other files {len(infos) - len(photos)}, "
                      f"top-level folders {len(tops)}, unsafe paths {len(unsafe)}")
                print(f"  CRC test: {'all members OK' if bad is None else 'FAILED (a damaged member)'}")
                ok = bad is None and not unsafe
                ok_all &= ok
                if args.extract and ok:
                    n = 0
                    infos = photos                     # only photos are needed; PDFs/sheets stay in the ZIP
                    for i in infos:
                        dest = target / _safe_member(i.filename)
                        if dest.exists() and dest.stat().st_size == i.file_size:
                            continue
                        dest.parent.mkdir(parents=True, exist_ok=True)
                        with zf.open(i) as src, open(dest, "wb") as out:
                            while chunk := src.read(1 << 20):
                                out.write(chunk)
                        n += 1
                    print(f"  extracted {n} file(s) into {target.relative_to(ROOT)} "
                          f"({len(infos) - n} already there)")
        except zipfile.BadZipFile:
            ok_all = False
            print("  NOT a readable ZIP (central directory missing or damaged); not extracted")
    print("\nAll ZIPs OK." if ok_all else "\nAt least one ZIP failed; nothing was extracted from it.")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", default=str(ROOT / "config.yaml"))
    sub = ap.add_subparsers(dest="cmd", required=True)
    m = sub.add_parser("map", help="Step 1: read the workbook and map photo links to files")
    m.add_argument("--photos", help="extracted MIS_SWASTI folder (default: swasti.photos_dir)")
    c = sub.add_parser("check", help="Step 2: analyse every linked photo (cached) and give each side a verdict")
    c.add_argument("--batches", type=int, help="only the first N batches (trial run)")
    w = sub.add_parser("write", help="Step 3: copy the workbook and append the tool columns to Working Sheet")
    w.add_argument("--results-file", action="store_true", help="also write a separate results file")
    sub.add_parser("accuracy", help="Step 4: tool vs the reviewer on the manually reviewed batches")
    sub.add_parser("report", help="Excel report: copy of the workbook with a tool copy of the Working Sheet "
                   "and a Tool vs Reviewer sheet, verified")
    v = sub.add_parser("verdicts", help="redo step 2's verdicts from cached photo data (after changing thresholds)")
    v.add_argument("--batches", type=int, help=argparse.SUPPRESS)
    z = sub.add_parser("zips", help="test the district ZIPs (and --extract them into swasti.photos_dir)")
    z.add_argument("zip", nargs="+", help="ZIP files")
    z.add_argument("--extract", action="store_true", help="extract ZIPs that pass the test")
    args = ap.parse_args()
    cfg = load_cfg(Path(args.config))
    if args.cmd == "map":
        cmd_map(args, cfg)
    elif args.cmd == "check":
        cmd_check(args, cfg)
    elif args.cmd == "accuracy":
        cmd_accuracy(args, cfg)
    elif args.cmd == "report":
        cmd_report(args, cfg)
    elif args.cmd == "verdicts":
        cmd_check(args, cfg)                     # everything comes from the caches: fast
    elif args.cmd == "write":
        cmd_write(args, cfg)
    elif args.cmd == "zips":
        cmd_zips(args, cfg)


if __name__ == "__main__":
    main()
