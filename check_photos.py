"""Geotagged photo checker for Nasscom Foundation training evidence.

Reads the "GPS Map Camera" stamp printed on each photo, then checks it against
the batch record (date, PIN code), for signs of editing (weekday, plus code,
time of day), against every other photo (duplicates), and counts the people in
it (headcount). Everything runs locally: OCR uses RapidOCR with models bundled
in the package; headcount uses YuNet + YOLOX model files in models/.

Usage:
    python check_photos.py --make-manifest            # write a manifest template
    python check_photos.py --manifest manifest.csv    # run the checks
"""

import argparse
import csv
import logging
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import numpy as np
import openpyxl
import yaml
from openlocationcode import openlocationcode as olc
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps

from dup_index import DuplicateIndex, Fingerprint, fingerprint
from exif_data import ExifInfo, read_exif
from headcount import HeadcountDetector, HeadcountResult
from pin_directory import PinDirectory, distance_km

PASS, FLAG, FAIL, NOT_RUN = "PASS", "FLAG", "FAIL", "NOT_RUN"
SEVERITY = {PASS: 0, NOT_RUN: 0, FLAG: 1, FAIL: 2}


# ---------------------------------------------------------------- data types

@dataclass
class Check:
    status: str
    reason: str


@dataclass
class Batch:
    batch_number: str
    training_date: date | None
    pin: str | None
    panchayat: str | None
    learner_rows: int
    beneficiaries_column: float | None
    trainers: int


@dataclass
class Stamp:
    place: str = ""
    address: str = ""
    pin: str | None = None
    plus_code: str | None = None
    latitude: float | None = None
    longitude: float | None = None
    weekday: str | None = None
    date: date | None = None
    time: str | None = None
    timezone: str | None = None
    raw_text: str = ""
    ocr_source: str = ""  # "stamp crop" or "full image"
    box: tuple[int, int, int, int] | None = None  # x0, y0, x1, y1 of the stamp text, in photo pixels

    @property
    def status(self) -> str:
        """'read' (all key fields), 'unreadable' (stamp seen, fields missing) or 'not found'."""
        fields = (self.pin, self.latitude, self.longitude, self.date, self.time)
        if all(f is not None for f in fields):
            return "read"
        if any(f is not None for f in fields) or self.place or "map camera" in self.raw_text.lower():
            return "unreadable"
        return "not found"

    def missing(self, what: str) -> str:
        """Reason text for a field that couldn't be used, separating 'no stamp' from 'unreadable'."""
        if self.status == "not found":
            return "No GPS Map Camera stamp found on the photo."
        return f"Stamp found, but its {what} could not be read; check the photo."


@dataclass
class PhotoResult:
    photo_file: str
    batch_number: str
    path: Path
    stamp: Stamp = field(default_factory=Stamp)
    fingerprint: Fingerprint | None = None  # hashes + ORB features for the duplicate index
    headcount: HeadcountResult | None = None
    headcount_confidence: str = ""
    distance_km: float | None = None
    exif: ExifInfo = field(default_factory=ExifInfo)
    seconds: float | None = None
    annotated: Path | None = None
    checks: dict[str, Check] = field(default_factory=dict)
    error: str = ""

    @property
    def overall(self) -> str:
        if self.error:
            return FAIL
        return max((c.status for c in self.checks.values()), key=SEVERITY.get, default=PASS)


# ---------------------------------------------------------------- config & inputs

def load_config(path: Path) -> dict:
    with open(path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    base = path.resolve().parent
    cfg["paths"] = {k: (base / v) for k, v in cfg["paths"].items()}
    return cfg


def _to_date(value) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(str(value).strip(), fmt).date()
        except ValueError:
            pass
    return None


def _to_pin(value) -> str | None:
    if value is None:
        return None
    digits = re.sub(r"\D", "", str(value).split(".")[0])
    return digits if len(digits) == 6 else None


def load_batches(cfg: dict) -> dict[str, Batch]:
    rc = cfg["records"]
    cols = rc["columns"]
    wb = openpyxl.load_workbook(cfg["paths"]["records_file"], read_only=True, data_only=True)
    ws = wb[rc["sheet"]]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h is not None else "" for h in rows[rc["header_row"] - 1]]
    missing = [c for c in cols.values() if c not in header]
    if missing:
        sys.exit(f"Records sheet is missing columns: {missing}. Check 'records.columns' in config.")
    idx = {key: header.index(name) for key, name in cols.items()}

    grouped: dict[str, list[tuple]] = {}
    for row_no, row in enumerate(rows, start=1):
        if row_no <= rc["header_row"] or row_no in rc["skip_rows"]:
            continue
        batch = row[idx["batch"]]
        if batch is None or str(batch).strip() == "":
            continue
        grouped.setdefault(str(batch).strip(), []).append(row)

    batches = {}
    for number, rows_ in grouped.items():
        first = rows_[0]
        benef = first[idx["beneficiaries"]]
        batches[number] = Batch(
            batch_number=number,
            training_date=_to_date(first[idx["date"]]),
            pin=_to_pin(first[idx["pin"]]),
            panchayat=(str(first[idx["panchayat"]]).strip() if first[idx["panchayat"]] else None),
            learner_rows=len(rows_),
            beneficiaries_column=float(benef) if isinstance(benef, (int, float)) else None,
            trainers=len({str(r[idx["trainer"]]).strip().lower() for r in rows_ if r[idx["trainer"]]}),
        )
    return batches


def list_photos(cfg: dict) -> tuple[list[Path], list[Path]]:
    exts = {e.lower() for e in cfg["photos"]["extensions"]}
    files = sorted(p for p in cfg["paths"]["photos_dir"].iterdir() if p.is_file())
    photos = [p for p in files if p.suffix.lower() in exts]
    others = [p for p in files if p.suffix.lower() not in exts]
    return photos, others


def make_manifest(cfg: dict, out: Path) -> None:
    photos, others = list_photos(cfg)
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["photo_file", "batch_number"])
        for p in photos:
            w.writerow([p.name, ""])
    print(f"Wrote {out} with {len(photos)} photo(s). Fill in batch_number for each row.")
    if others:
        print("Skipped (not photos): " + ", ".join(p.name for p in others))


def read_manifest(path: Path) -> list[tuple[str, str]]:
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or {"photo_file", "batch_number"} - set(reader.fieldnames):
            sys.exit("Manifest must have columns: photo_file, batch_number")
        return [((r["photo_file"] or "").strip(), (r["batch_number"] or "").strip())
                for r in reader if (r["photo_file"] or "").strip()]


# ---------------------------------------------------------------- OCR & parsing

class StampReader:
    def __init__(self, cfg: dict):
        from rapidocr import RapidOCR  # imported here so --make-manifest stays fast
        logging.disable(logging.INFO)  # RapidOCR logs model paths at INFO on startup
        self.engine = RapidOCR()
        logging.disable(logging.NOTSET)
        logging.getLogger("RapidOCR").setLevel(logging.WARNING)
        self.ocr_cfg = cfg["ocr"]

    def _lines(self, img: Image.Image) -> tuple[list[str], tuple | None]:
        """OCR lines top-to-bottom, plus the bounding box around all of them."""
        result = self.engine(np.array(img))
        if result.txts is None:
            return [], None
        items = [(box[0][1], box[0][0], txt, box) for txt, score, box
                 in zip(result.txts, result.scores, result.boxes)
                 if score >= self.ocr_cfg["min_confidence"]]
        if not items:
            return [], None
        items.sort(key=lambda it: (it[0], it[1]))  # top-to-bottom, then left-to-right
        pts = np.concatenate([np.asarray(it[3]) for it in items])
        bbox = (int(pts[:, 0].min()), int(pts[:, 1].min()), int(pts[:, 0].max()), int(pts[:, 1].max()))
        return [it[2] for it in items], bbox

    def read(self, img: Image.Image) -> Stamp:
        w, h = img.size
        c = self.ocr_cfg["stamp_crop"]
        x0, y0 = int(w * c["left"]), int(h * c["top"])
        crop = img.crop((x0, y0, int(w * c["right"]), int(h * c["bottom"])))
        lines, bbox = self._lines(crop)
        stamp = parse_stamp(lines)
        stamp.ocr_source = "stamp crop"
        if bbox:
            stamp.box = (bbox[0] + x0, bbox[1] + y0, bbox[2] + x0, bbox[3] + y0)
        if self.ocr_cfg["fallback_full_image"] and (stamp.date is None or stamp.latitude is None):
            full = parse_stamp(self._lines(img)[0])
            if (full.date is not None) + (full.latitude is not None) > (stamp.date is not None) + (stamp.latitude is not None):
                full.ocr_source = "full image (stamp not found in crop)"
                return full  # no box: full-image OCR also picks up posters, so it can't locate the stamp
        return stamp


# OCR sometimes clips "Lat" to "at" or reads the decimal point as a space.
# OCR may also drop the space after "Lat" ("Lat12.345"), so require only a non-letter after it.
LAT_RE = re.compile(r"\bL?at(?![a-z])[^\d\-]*(-?\d{1,3})[.,\s](\d{3,})", re.I)
LONG_RE = re.compile(r"\bL?ong(?![a-z])[^\d\-]*(-?\d{1,3})[.,\s](\d{3,})", re.I)
COORD_LINE_RE = re.compile(r"\b(L?at|L?ong)(?![a-z])\s*-?\d", re.I)
DATE_RE = re.compile(r"\b(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})\b")
TIME_RE = re.compile(r"\b(\d{1,2}:\d{2}(?::\d{2})?)\s*(AM|PM)?", re.I)
TZ_RE = re.compile(r"GMT\s*([+\-]\s*\d{1,2}:?\d{2})", re.I)
PIN_RE = re.compile(r"(?<!\d)([1-9]\d{5})(?!\d)")
# Open Location Code alphabet; stamps print short codes such as "V3c5+7r3".
PLUS_CODE_RE = re.compile(r"(?<![A-Z0-9])([23456789CFGHJMPQRVWX]{2,8}\+[23456789CFGHJMPQRVWX]{0,3})(?![A-Z0-9])")
WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def parse_stamp(lines: list[str]) -> Stamp:
    s = Stamp(raw_text="\n".join(lines))
    # Drop the app banner ("GPS Map Camera", possibly clipped) and the map's "Google" logo.
    body = [ln for ln in lines
            if not re.search(r"map\s*camera|^\s*gps\s*(map)?\s*$|^\s*google\s*$", ln, re.I)]

    lat_idx = next((i for i, ln in enumerate(body) if COORD_LINE_RE.search(ln)), None)
    date_idx = next((i for i, ln in enumerate(body) if DATE_RE.search(ln)), None)

    if lat_idx is not None:
        line = body[lat_idx]
        if m := LAT_RE.search(line):
            s.latitude = float(f"{m.group(1)}.{m.group(2)}")
        if m := LONG_RE.search(line):
            s.longitude = float(f"{m.group(1)}.{m.group(2)}")

    if date_idx is not None:
        line = body[date_idx]
        d, mth, y = DATE_RE.search(line).groups()
        try:
            s.date = date(int(y), int(mth), int(d))
        except ValueError:
            pass
        after_date = line[DATE_RE.search(line).end():]
        if m := TIME_RE.search(after_date):
            s.time = f"{m.group(1)} {m.group(2).upper()}" if m.group(2) else m.group(1)
        if m := TZ_RE.search(line):
            s.timezone = "GMT " + m.group(1).replace(" ", "")
        s.weekday = next((wd for wd in WEEKDAYS if wd.lower() in line.lower()), None)

    # Place is the first line; address runs from there to the Lat line.
    end = lat_idx if lat_idx is not None else (date_idx if date_idx is not None else len(body))
    if body and end > 0:
        s.place = re.sub(r"[^\w\s,.\-()]+$", "", body[0]).strip()
        s.address = " ".join(body[1:end]).strip()
        pins = PIN_RE.findall(s.address) or PIN_RE.findall(" ".join(body[:end]))
        s.pin = pins[-1] if pins else None
        if m := PLUS_CODE_RE.search(" ".join(body[:end]).upper()):
            s.plus_code = m.group(1)
    return s


# ---------------------------------------------------------------- checks

def check_date(stamp: Stamp, batch: Batch | None, cfg: dict) -> Check:
    if batch is None:
        return Check(FLAG, "Cannot check date: batch not found in learner records.")
    if batch.training_date is None:
        return Check(FLAG, f"Cannot check date: batch {batch.batch_number} has no Date of Training.")
    if stamp.date is None:
        return Check(FLAG, stamp.missing("date"))
    tol = cfg["checks"]["date"]["tolerance_days"]
    diff = (stamp.date - batch.training_date).days
    stamp_s, batch_s = stamp.date.strftime("%d/%m/%Y"), batch.training_date.strftime("%d/%m/%Y")
    if abs(diff) > tol:
        when = f"{abs(diff)} day(s) {'after' if diff > 0 else 'before'}"
        return Check(FAIL, f"Photo taken {stamp_s}, {when} the training date {batch_s}.")
    return Check(PASS, f"Photo date {stamp_s} matches the training date.")


def check_weekday(stamp: Stamp, cfg: dict) -> Check:
    if stamp.date is None or stamp.weekday is None:
        return Check(FLAG, stamp.missing("weekday and date"))
    actual = WEEKDAYS[stamp.date.weekday()]
    if stamp.weekday != actual:
        return Check(cfg["checks"]["weekday"]["mismatch_status"],
                     f"Stamp says {stamp.weekday}, but {stamp.date:%d/%m/%Y} was a {actual}. "
                     f"The stamp may have been edited (or misread; check the photo).")
    return Check(PASS, f"Weekday {stamp.weekday} matches the date {stamp.date:%d/%m/%Y}.")


def plus_code_reference(stamp: Stamp, batch: Batch | None,
                        pins: PinDirectory | None) -> tuple[float, float, str] | None:
    """Point used to expand a short plus code: stamp PIN, else batch PIN, else printed lat/long."""
    for pin, label in ((stamp.pin, "stamp PIN"), (batch.pin if batch else None, "batch PIN")):
        loc = pins.lookup(pin) if pins else None
        if loc and loc.lat is not None:
            return loc.lat, loc.lon, f"{label} {pin} location"
    if stamp.latitude is not None:
        return stamp.latitude, stamp.longitude, "printed lat/long (no PIN location available)"
    return None


def check_plus_code(stamp: Stamp, batch: Batch | None, pins: PinDirectory | None, cfg: dict) -> Check:
    pc = cfg["checks"]["plus_code"]
    if stamp.plus_code is None:
        if stamp.status == "not found":
            return Check(FLAG, stamp.missing("plus code"))
        return Check(pc["missing_status"], "No plus code (e.g. V3C5+7R3) read from the stamp address.")
    if stamp.latitude is None or stamp.longitude is None:
        return Check(FLAG, stamp.missing("lat/long (needed to compare with the plus code)"))
    ref = plus_code_reference(stamp, batch, pins)
    try:
        code = stamp.plus_code
        if olc.isShort(code):
            # A short code only pins down a spot within a ~100 km area; the
            # reference point picks the area. Using the PIN's location (not the
            # printed lat/long) means an edited lat/long can't pick the area too.
            code = olc.recoverNearest(code, ref[0], ref[1])
        area = olc.decode(code)
    except ValueError:
        return Check(FLAG, f"Plus code '{stamp.plus_code}' is not valid (likely an OCR misread); check the photo.")
    dist = distance_km(area.latitudeCenter, area.longitudeCenter, stamp.latitude, stamp.longitude) * 1000
    where = (f"Plus code {stamp.plus_code} (decoded near {ref[2]}) is at "
             f"({area.latitudeCenter:.6f}, {area.longitudeCenter:.6f})")
    if dist > pc["max_distance_m"]:
        return Check(FLAG, f"{where}, {dist:,.0f} m from the printed lat/long "
                           f"(limit {pc['max_distance_m']} m). The stamp may have been edited.")
    return Check(PASS, f"{where}, {dist:,.0f} m from the printed lat/long.")


def check_distance(stamp: Stamp, batch: Batch | None, pins: PinDirectory | None, cfg: dict) -> tuple[Check, float | None]:
    """Stamp lat/long vs the nearest post office of the batch PIN. Never FAILs: the PIN data is approximate."""
    lc = cfg["checks"]["location"]
    if stamp.latitude is None or stamp.longitude is None:
        return Check(FLAG, stamp.missing("lat/long")), None
    if batch is None or batch.pin is None:
        return Check(FLAG, "No batch PIN to measure distance from."), None
    if pins is None:
        return Check(FLAG, f"PIN directory not loaded ({cfg['paths']['pin_directory'].name}); "
                           f"see README to download it."), None
    loc = pins.lookup(batch.pin)
    if loc is None:
        return Check(FLAG, f"Batch PIN {batch.pin} is not in the PIN directory."), None
    if not loc.offices:
        return Check(FLAG, f"Batch PIN {batch.pin} has {loc.offices_listed} post office(s) in the directory, "
                           f"none with usable coordinates."), None
    office, km = loc.nearest(stamp.latitude, stamp.longitude)
    detail = (f"Photo is {km:.1f} km from {office.name or 'a post office'} (nearest of "
              f"{len(loc.offices)} located office(s) for PIN {batch.pin}")
    if loc.outliers:
        detail += f"; {len(loc.outliers)} office(s) ignored as >{lc['pin_outlier_km']} km from the rest"
    detail += ")."
    if loc.spread_km > lc["pin_spread_flag_km"]:
        return Check(FLAG, f"{detail} This PIN's offices are spread over {loc.spread_km:.0f} km, "
                           f"so its location is unreliable; check manually."), km
    if km > lc["max_distance_km"]:
        return Check(FLAG, f"{detail} More than the {lc['max_distance_km']} km allowed."), km
    return Check(PASS, f"{detail} Within {lc['max_distance_km']} km."), km


def _time_to_minutes(text: str) -> int | None:
    m = re.match(r"(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?", text.strip(), re.I)
    if not m:
        return None
    h, mins, ampm = int(m.group(1)), int(m.group(2)), (m.group(3) or "").upper()
    if ampm == "PM" and h != 12:
        h += 12
    elif ampm == "AM" and h == 12:
        h = 0
    return h * 60 + mins if h < 24 and mins < 60 else None


def check_time(stamp: Stamp, cfg: dict) -> Check:
    tc = cfg["checks"]["time"]
    start, end = _time_to_minutes(tc["earliest"]), _time_to_minutes(tc["latest"])
    t = _time_to_minutes(stamp.time) if stamp.time else None
    if t is None:
        return Check(FLAG, stamp.missing("time"))
    if not start <= t <= end:
        return Check(FLAG, f"Photo taken at {stamp.time}, outside training hours "
                           f"{tc['earliest']}-{tc['latest']}.")
    return Check(PASS, f"Photo taken at {stamp.time}, within {tc['earliest']}-{tc['latest']}.")


def exif_time_diff_minutes(stamp: Stamp, exif: ExifInfo) -> float | None:
    if exif.taken_at is None or stamp.date is None or not stamp.time:
        return None
    mins = _time_to_minutes(stamp.time)
    if mins is None:
        return None
    stamped = datetime.combine(stamp.date, datetime.min.time()).replace(hour=mins // 60, minute=mins % 60)
    return abs((exif.taken_at.replace(second=0) - stamped).total_seconds()) / 60


def exif_gps_distance_m(stamp: Stamp, exif: ExifInfo) -> float | None:
    if not exif.has_gps or stamp.latitude is None or stamp.longitude is None:
        return None
    return distance_km(exif.latitude, exif.longitude, stamp.latitude, stamp.longitude) * 1000


def check_exif(stamp: Stamp, exif: ExifInfo, cfg: dict) -> Check:
    """EXIF written by the phone vs the printed stamp. Never FAILs."""
    ec = cfg["checks"]["exif"]
    if not exif.present:
        return Check(NOT_RUN, "No EXIF metadata (normal for photos forwarded via WhatsApp); nothing to cross-check.")
    issues, ok = [], []

    text = exif.text.lower()
    editors = [k for k in ec["editor_keywords"] if k.lower() in text]
    if editors:
        issues.append(f"EXIF names editing software ({', '.join(editors)}).")
    if ec["require_app_marker"] and ec["app_marker"].lower() not in text:
        issues.append(f"EXIF does not mention {ec['app_marker']}; the stamp may have been added by another app.")

    if exif.taken_at is None:
        issues.append("EXIF has no capture time.")
    elif stamp.date is None or not stamp.time:
        issues.append(stamp.missing("date/time (needed to compare with EXIF)"))
    else:
        diff = exif_time_diff_minutes(stamp, exif)
        if diff is not None and diff > ec["max_time_diff_minutes"]:
            issues.append(f"EXIF capture time differs from the stamp by {diff:,.0f} min "
                          f"(limit {ec['max_time_diff_minutes']}).")
        else:
            ok.append("time matches")

    if not exif.has_gps:
        issues.append("EXIF has no GPS position.")
    elif stamp.latitude is None:
        issues.append(stamp.missing("lat/long (needed to compare with EXIF GPS)"))
    else:
        dist = exif_gps_distance_m(stamp, exif)
        if dist > ec["max_gps_distance_m"]:
            issues.append(f"EXIF GPS is {dist:,.0f} m from the stamp's lat/long (limit {ec['max_gps_distance_m']} m).")
        else:
            ok.append(f"GPS within {dist:,.0f} m")

    if ec["check_timezone"] and exif.offset and stamp.timezone:
        if exif.offset.replace(" ", "") not in stamp.timezone.replace(" ", ""):
            issues.append(f"EXIF time zone {exif.offset} differs from the stamp's {stamp.timezone}.")

    if issues:
        return Check(FLAG, " ".join(issues))
    return Check(PASS, f"EXIF agrees with the stamp ({', '.join(ok)}).")


def check_location(stamp: Stamp, batch: Batch | None, cfg: dict) -> Check:
    if batch is None:
        return Check(FLAG, "Cannot check location: batch not found in learner records.")
    if batch.pin is None:
        return Check(FLAG, f"Cannot check location: batch {batch.batch_number} has no valid PIN code.")
    if stamp.pin is None:
        return Check(FLAG, stamp.missing("PIN code"))
    if stamp.pin != batch.pin:
        return Check(FAIL, f"Photo PIN {stamp.pin} ({stamp.place}) does not match batch PIN {batch.pin}"
                           f" ({batch.panchayat}).")
    return Check(PASS, f"Photo PIN {stamp.pin} matches batch PIN.")


def expected_headcount(batch: Batch | None, cfg: dict) -> tuple[float | None, str]:
    hc = cfg["checks"]["headcount"]
    if batch is None:
        return None, ""
    if hc["expected_from"] == "column":
        if batch.beneficiaries_column is None:
            return None, ""
        learners, what = round(batch.beneficiaries_column), "Number of Beneficiaries"
    else:
        learners, what = batch.learner_rows, "learner rows"
    if hc["add_trainers"]:
        return learners + batch.trainers, f"{learners} {what} + {batch.trainers} trainer(s)"
    return learners, f"{learners} {what}"


def allowed_difference(reference: float, cfg: dict) -> float:
    """People allowed either side of a reference count: tolerance, or tolerance_pct of it if larger."""
    hc = cfg["checks"]["headcount"]
    pct = hc.get("tolerance_pct")
    return max(hc["tolerance"], pct / 100 * reference) if pct else hc["tolerance"]


def count_agrees(count: float, low: float, high: float, cfg: dict) -> bool:
    """True if `count` is within tolerance of the range low..high (low == high for a single number)."""
    return low - allowed_difference(low, cfg) <= count <= high + allowed_difference(high, cfg)


def headcount_confidence(res: HeadcountResult, cfg: dict) -> str:
    hc = cfg["checks"]["headcount"]
    gap = abs(res.face_count - res.body_count)
    bigger = max(res.face_count, res.body_count)
    if gap <= allowed_difference(bigger, cfg):
        return "High"
    if gap <= max(allowed_difference(bigger, cfg), hc["medium_confidence_frac"] * bigger):
        return "Medium"
    return "Low"


def check_headcount(res: HeadcountResult, batch: Batch | None, cfg: dict) -> Check:
    counts = (f"Face detector: {res.face_count}, person detector: {res.body_count}, "
              f"combined: {res.combined_count}.")
    if not count_agrees(res.face_count, res.body_count, res.body_count, cfg):
        tol = allowed_difference(res.body_count, cfg)
        return Check(FLAG, f"The two methods disagree by more than ±{tol:g} ({counts}) "
                           f"Count by hand using the annotated image.")
    expected, how = expected_headcount(batch, cfg)
    if expected is None:
        return Check(FLAG, f"{counts} No expected count: batch missing from records or manifest.")
    diff = res.combined_count - expected
    if not count_agrees(res.combined_count, expected, expected, cfg):
        return Check(FLAG, f"{res.combined_count} people counted, expected {expected} ({how}), "
                           f"{abs(diff)} {'more' if diff > 0 else 'fewer'}. {counts}")
    return Check(PASS, f"{res.combined_count} people counted, expected {expected} ({how}). {counts}")


MATCH_LABELS = {"exact": "Exact copy", "near": "Near-duplicate", "crop": "Likely cropped/edited copy"}


def find_duplicates(results: list[PhotoResult], index: DuplicateIndex, cfg: dict) -> None:
    """Check each photo against the persistent index (earlier runs and earlier photos in this run)."""
    dc = cfg["checks"]["duplicates"]
    hits: dict[int, list[tuple[str, str]]] = {id(r): [] for r in results}  # (status, text)
    by_pos: dict[int, PhotoResult] = {}

    def describe(rec, m_kind, detail, this_run: bool) -> str:
        when = "earlier in this run" if this_run else f"checked on {rec.checked_on}"
        return (f"{MATCH_LABELS[m_kind]} ({detail}) of {rec.file_name} from batch {rec.batch or 'none'}, "
                f"photo date {rec.photo_date or 'unknown'}, {when}")

    for r in results:
        if r.fingerprint is None:
            continue
        photo_date = r.stamp.date.strftime("%d/%m/%Y") if r.stamp.date else (
            r.exif.taken_at.strftime("%d/%m/%Y") if r.exif.taken_at else None)
        matches, pos = index.check_and_add(r.fingerprint, r.photo_file, r.batch_number or None, photo_date)
        by_pos[pos] = r
        for m in matches:
            status = dc["exact_status"] if m.kind == "exact" else dc["near_status"]
            this_run = m.record.run_id == index.run_id
            hits[id(r)].append((status, describe(m.record, m.kind, m.detail, this_run)))
            other = by_pos.get(m.pos)
            if this_run and other is not None:  # tell the earlier photo of this run about the later one too
                rec = index.records[pos]
                hits[id(other)].append((status, describe(rec, m.kind, m.detail, True)))

    for r in results:
        if r.fingerprint is None:
            continue
        found = hits[id(r)]
        if found:
            worst = max((s for s, _ in found), key=SEVERITY.get)
            r.checks["duplicate"] = Check(worst, "; ".join(t for _, t in found) + ".")
        else:
            r.checks["duplicate"] = Check(PASS, f"No duplicates among {len(index):,} indexed photos "
                                                f"(this run and earlier runs).")


# ---------------------------------------------------------------- run

def load_pin_directory(cfg: dict) -> PinDirectory | None:
    path = cfg["paths"]["pin_directory"]
    if not path.is_file():
        print(f"PIN directory not found at {path}; distance checks will be FLAG. See README.")
        return None
    pins = PinDirectory(path, cfg["checks"]["location"]["pin_outlier_km"])
    print(f"Loaded PIN directory: {len(pins):,} PIN codes from {path.name}")
    return pins


def process(manifest: list[tuple[str, str]], batches: dict[str, Batch], cfg: dict,
            annotated_dir: Path, pins: PinDirectory | None) -> tuple[list[PhotoResult], dict]:
    reader = StampReader(cfg)
    detector = HeadcountDetector(cfg, cfg["paths"]["models_dir"])
    tol = cfg["checks"]["headcount"]["tolerance"]
    results = []
    for i, (photo_file, batch_number) in enumerate(manifest, start=1):
        r = PhotoResult(photo_file, batch_number, cfg["paths"]["photos_dir"] / photo_file)
        results.append(r)
        started = time.perf_counter()
        check_one(r, batches, cfg, reader, detector, pins, annotated_dir, tol)
        r.seconds = round(time.perf_counter() - started, 2)
        print(f"[{i}/{len(manifest)}] {photo_file}  {r.seconds:.1f}s")

    started = time.perf_counter()
    index = DuplicateIndex(cfg["paths"]["index_file"], cfg["checks"]["duplicates"])
    loaded = len(index)
    find_duplicates(results, index, cfg)
    index.save()
    index.close()
    timing = {"duplicate_seconds": round(time.perf_counter() - started, 1), "index_before": loaded,
              "index_after": len(index)}
    return results, timing


def open_photo(path: Path) -> Image.Image:
    return ImageOps.exif_transpose(Image.open(path)).convert("RGB")


def check_one(r: PhotoResult, batches: dict[str, Batch], cfg: dict, reader: "StampReader",
              detector: HeadcountDetector, pins: PinDirectory | None, annotated_dir: Path, tol: int) -> None:
    if not r.path.is_file():
        r.error = f"File not found in {cfg['paths']['photos_dir']}."
        return
    try:
        raw = r.path.read_bytes()
        img = open_photo(r.path)
    except Exception as e:  # unreadable / not an image
        r.error = f"Could not open image: {e}"
        return
    dc = cfg["checks"]["duplicates"]
    r.fingerprint = fingerprint(raw, img, dc["features_per_photo"], dc["feature_mask_bottom"])
    r.stamp = reader.read(img)

    batch = batches.get(r.batch_number) if r.batch_number else None
    if not r.batch_number:
        missing = Check(FLAG, "No batch number given in the manifest.")
        r.checks["date"] = r.checks["location"] = r.checks["distance"] = missing
    else:
        r.checks["date"] = check_date(r.stamp, batch, cfg)
        r.checks["location"] = check_location(r.stamp, batch, cfg)
        r.checks["distance"], r.distance_km = check_distance(r.stamp, batch, pins, cfg)
    r.checks["weekday"] = check_weekday(r.stamp, cfg)
    r.checks["plus_code"] = check_plus_code(r.stamp, batch, pins, cfg)
    r.checks["time"] = check_time(r.stamp, cfg)
    r.exif = read_exif(r.path)
    r.checks["exif"] = check_exif(r.stamp, r.exif, cfg)

    hc, exclude, img, angle = detector.count_photo(img, r.stamp.box, r.stamp.status != "not found")
    r.headcount = hc
    r.headcount_confidence = headcount_confidence(hc, cfg)
    r.checks["headcount"] = check_headcount(hc, batch, cfg)
    if angle:
        r.checks["headcount"].reason += f" Photo content was sideways; counted turned {angle}°."
    expected, _ = expected_headcount(batch, cfg)
    header = (f"{r.photo_file} | batch {r.batch_number or '-'} | counted {hc.combined_count}"
              f" (faces {hc.face_count}, persons {hc.body_count})"
              + (f" | M {hc.gender_count('male')} F {hc.gender_count('female')} ? {hc.gender_count('unknown')}"
                 if hc.has_gender else "") + " | expected "
              f"{expected if expected is not None else '?'} +/-{tol} | {r.checks['headcount'].status}")
    r.annotated = annotated_dir / f"{Path(r.photo_file).stem}_annotated.jpg"
    detector.annotate(img, hc, exclude, header, r.annotated)


# ---------------------------------------------------------------- report

FILLS = {PASS: "C6EFCE", FLAG: "FFEB9C", FAIL: "FFC7CE", NOT_RUN: "D9D9D9", "NO PHOTOS": "FFEB9C"}
CHECK_NAMES = ["date", "location", "distance", "weekday", "plus_code", "time", "exif", "duplicate", "headcount"]
CHECK_LABELS = {c: c.replace("_", " ").title() for c in CHECK_NAMES} | {"exif": "EXIF"}


def _style(ws, widths: dict[str, int]):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if cell.value in FILLS:
                cell.fill = PatternFill("solid", fgColor=FILLS[cell.value])
    for i, cell in enumerate(ws[1], start=1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(cell.value, 14)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions


def write_report(results: list[PhotoResult], batches: dict[str, Batch], cfg: dict, out: Path, manifest_path: Path,
                 timing: dict):
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Photos"
    head = ["Photo", "Batch", "Overall", "Stamp status", "Stamp place", "Stamp address", "Stamp PIN", "Plus code",
            "Latitude", "Longitude", "Distance to batch PIN (km)", "Stamp weekday", "Stamp date", "Stamp time",
            "Timezone", "EXIF present", "EXIF capture time", "EXIF vs stamp time (min)", "EXIF GPS present",
            "EXIF vs stamp GPS (m)", "EXIF camera", "EXIF software",
            "Headcount (combined)", "Expected headcount", "Face count", "Person count",
            "Male (estimate)", "Female (estimate)", "Gender unknown", "Headcount confidence",
            "Mean detection score", "Annotated image", "Processing time (s)"]
    for c in CHECK_NAMES:
        head += [f"{CHECK_LABELS[c]} check", f"{CHECK_LABELS[c]} reason"]
    head += ["OCR source", "OCR raw text", "SHA-256", "Perceptual hash", "Error"]
    ws.append(head)
    link_col = head.index("Annotated image") + 1
    for r in results:
        s, hc = r.stamp, r.headcount
        expected, _ = expected_headcount(batches.get(r.batch_number), cfg)
        ex = r.exif
        tdiff, gdist = exif_time_diff_minutes(s, ex), exif_gps_distance_m(s, ex)
        row = [r.photo_file, r.batch_number or "(none)", r.overall, s.status if not r.error else None,
               s.place, s.address, s.pin, s.plus_code,
               s.latitude, s.longitude, round(r.distance_km, 1) if r.distance_km is not None else None,
               s.weekday, s.date.strftime("%d/%m/%Y") if s.date else None, s.time, s.timezone,
               "yes" if ex.present else "no", ex.taken_at.strftime("%d/%m/%Y %H:%M:%S") if ex.taken_at else None,
               round(tdiff, 1) if tdiff is not None else None, "yes" if ex.has_gps else "no",
               round(gdist) if gdist is not None else None, ex.camera or None, ex.software or None,
               hc.combined_count if hc else None, expected, hc.face_count if hc else None,
               hc.body_count if hc else None,
               *([hc.gender_count(g) for g in ("male", "female", "unknown")] if hc and hc.has_gender else [None] * 3),
               r.headcount_confidence or None, hc.mean_score if hc else None,
               r.annotated.name if r.annotated else None, r.seconds]
        for c in CHECK_NAMES:
            chk = r.checks.get(c)
            row += [chk.status, chk.reason] if chk else [None, None]
        fp = r.fingerprint
        row += [s.ocr_source, s.raw_text, fp.sha256 if fp else None, f"{fp.phash:016x}" if fp else None, r.error]
        ws.append(row)
        cell = ws.cell(ws.max_row, link_col)
        if r.annotated and r.annotated.is_file():
            cell.hyperlink = str(r.annotated)
            cell.font = Font(color="0563C1", underline="single")
        elif "headcount" in r.checks:  # never leave a counted photo without saying where its image is
            cell.value = "ANNOTATED IMAGE MISSING"
            cell.font = Font(color="C00000", bold=True)
    _style(ws, {"Photo": 34, "Batch": 18, "Stamp place": 26, "Stamp address": 40, "OCR raw text": 45,
                "SHA-256": 30, "Annotated image": 34, **{f"{CHECK_LABELS[c]} reason": 50 for c in CHECK_NAMES}})

    ws = wb.create_sheet("Batch Summary")
    head = (["Batch", "Panchayat", "Batch PIN", "Date of Training", "Learners in records", "Trainers",
             "Expected headcount", "Photos submitted", "Headcounts (per photo)", "Batch status"]
            + [CHECK_LABELS[c] for c in CHECK_NAMES] + ["Notes"])
    ws.append(head)
    by_batch: dict[str, list[PhotoResult]] = {}
    for r in results:
        by_batch.setdefault(r.batch_number or "(none)", []).append(r)
    for number in sorted(set(batches) | set(by_batch)):
        b = batches.get(number)
        photos = by_batch.get(number, [])
        status = max((p.overall for p in photos), key=SEVERITY.get) if photos else "NO PHOTOS"
        # Worst result for each check across the batch's photos.
        worst = [max((p.checks[c].status for p in photos if c in p.checks), key=SEVERITY.get, default=None)
                 for c in CHECK_NAMES]
        notes = []
        if number == "(none)":
            notes.append("Photos with no batch number in the manifest.")
        elif b is None:
            notes.append("Batch not found in learner records.")
        problems = [f"{p.photo_file}: {p.checks[c].reason}" for p in photos for c in CHECK_NAMES
                    if p.checks.get(c) and p.checks[c].status in (FLAG, FAIL)]
        notes += problems + [f"{p.photo_file}: {p.error}" for p in photos if p.error]
        headcounts = ", ".join(str(p.headcount.combined_count) for p in photos if p.headcount)
        ws.append([number, b.panchayat if b else None, b.pin if b else None,
                   b.training_date.strftime("%d/%m/%Y") if b and b.training_date else None,
                   b.learner_rows if b else None, b.trainers if b else None, expected_headcount(b, cfg)[0],
                   len(photos), headcounts or None, status, *worst, "\n".join(notes)])
    _style(ws, {"Batch": 18, "Panchayat": 28, "Notes": 90})

    timed = [r.seconds for r in results if r.seconds is not None and not r.error]
    ws = wb.create_sheet("Run Info")
    ws.append(["Setting", "Value"])
    ws["A1"].font = ws["B1"].font = Font(bold=True)
    for k, v in [("Run at", datetime.now().strftime("%d/%m/%Y %H:%M")), ("Manifest", str(manifest_path)),
                 ("Records file", str(cfg["paths"]["records_file"])), ("Photos folder", str(cfg["paths"]["photos_dir"])),
                 ("PIN directory", str(cfg["paths"]["pin_directory"])
                  + ("" if cfg["paths"]["pin_directory"].is_file() else " (NOT FOUND: distance checks flagged)")),
                 ("Photos processed", len(timed)),
                 ("Total processing time (s)", round(sum(timed), 1)),
                 ("Average per photo (s)", round(sum(timed) / len(timed), 2) if timed else None),
                 ("Duplicate check (s)", f"{timing['duplicate_seconds']} (index: {timing['index_before']:,} photos "
                                         f"before this run, {timing['index_after']:,} after)"),
                 ("Duplicate index", str(cfg["paths"]["index_file"])),
                 ("OCR engine", "RapidOCR (ONNX Runtime, models bundled locally; no network calls)"),
                 ("Date tolerance (days)", cfg["checks"]["date"]["tolerance_days"]),
                 ("Max distance from batch PIN (km)", cfg["checks"]["location"]["max_distance_km"]),
                 ("pHash max distance", cfg["checks"]["duplicates"]["phash_max_distance"]),
                 ("Feature-match min inliers", cfg["checks"]["duplicates"]["feature_min_inliers"]),
                 ("Headcount tolerance", f"±{cfg['checks']['headcount']['tolerance']} people"
                  + (f" or ±{cfg['checks']['headcount']['tolerance_pct']}%, whichever is larger"
                     if cfg["checks"]["headcount"].get("tolerance_pct") else "")),
                 ("Headcount models", "Faces: YuNet (MIT). Persons: YOLOX-L (Apache-2.0). Run locally with OpenCV / ONNX Runtime."),
                 ("Plus code max distance (m)", cfg["checks"]["plus_code"]["max_distance_m"]),
                 ("Allowed photo hours", f"{cfg['checks']['time']['earliest']}-{cfg['checks']['time']['latest']}")]:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 80

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def main():
    ap = argparse.ArgumentParser(description="Check geotagged training photos against batch records.")
    ap.add_argument("--config", default=Path(__file__).with_name("config.yaml"), type=Path)
    ap.add_argument("--manifest", type=Path, help="CSV with columns photo_file, batch_number")
    ap.add_argument("--make-manifest", action="store_true", help="Write a manifest template from the photos folder")
    ap.add_argument("--photos-dir", type=Path, help="Override paths.photos_dir from config")
    ap.add_argument("--records", type=Path, help="Override paths.records_file from config")
    ap.add_argument("--pin-directory", type=Path, help="Override paths.pin_directory from config")
    ap.add_argument("--index", type=Path, help="Override paths.index_file (duplicate index) from config")
    ap.add_argument("--out", type=Path, help="Output path (.xlsx report, or .csv with --make-manifest)")
    args = ap.parse_args()

    cfg = load_config(args.config)
    if args.photos_dir:
        cfg["paths"]["photos_dir"] = args.photos_dir.resolve()
    if args.records:
        cfg["paths"]["records_file"] = args.records.resolve()
    if args.pin_directory:
        cfg["paths"]["pin_directory"] = args.pin_directory.resolve()
    if args.index:
        cfg["paths"]["index_file"] = args.index.resolve()

    if args.make_manifest:
        make_manifest(cfg, args.out or Path("manifest_template.csv"))
        return
    if not args.manifest:
        ap.error("give --manifest manifest.csv (or --make-manifest to create a template)")

    manifest = read_manifest(args.manifest)
    batches = load_batches(cfg)
    print(f"Loaded {len(batches)} batches from records; {len(manifest)} photo(s) in manifest.")
    reports_dir = cfg["paths"]["reports_dir"]
    out = args.out or Path(f"photo_check_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if out.parent == Path("."):  # bare file name: keep all reports together in reports/
        out = reports_dir / out
    started = time.perf_counter()
    results, timing = process(manifest, batches, cfg, reports_dir / "annotated" / out.stem, load_pin_directory(cfg))
    write_report(results, batches, cfg, out, args.manifest, timing)
    total = time.perf_counter() - started

    print()
    for r in results:
        print(f"  {r.overall:<5} {r.photo_file}  " + "  ".join(
            f"{c}={r.checks[c].status}" for c in CHECK_NAMES if c in r.checks) + (f"  ERROR: {r.error}" if r.error else ""))
    print(f"\nTotal time {total:.1f}s for {len(results)} photo(s), including model loading.")
    print(f"Report written to {out}")
    print(f"Annotated images in {reports_dir / 'annotated' / out.stem}")


if __name__ == "__main__":
    main()
