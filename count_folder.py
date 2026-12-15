"""Count people (and the male/female split) in every photo under a folder; write an Excel and an
HTML viewing page.

Made for a SharePoint "Photos" folder downloaded as a ZIP and unzipped locally, laid out as
<month>/<school>/<photo>. There is no records sheet here: the Excel lists each image with what the
model counted, nothing to compare against. Everything runs locally; the tool only reads files from
disk and never contacts SharePoint. OneDrive placeholders not yet downloaded are skipped, not opened.

Re-runs are cheap: every counted photo is remembered in work/folder_count_cache.jsonl (counts and
box positions only, no images), keyed by a fingerprint of the file's contents and by the settings
used. Photos already counted with the same settings are taken from there (their boxed image is
redrawn), so only new photos go through the models, and an interrupted run resumes. Changing any
headcount setting or model makes every photo count again. --recount ignores the cache.

Usage:
    python count_folder.py --folder "real data/Photos August"
    python count_folder.py --folder ... --out reports/my_counts.xlsx
    python count_folder.py --folder ... --recount
"""

import argparse
import hashlib
import html
import json
import logging
import time
from datetime import datetime
from pathlib import Path

import openpyxl

from check_photos import StampReader, _style, headcount_confidence, load_config, open_photo
from headcount import HeadcountDetector, HeadcountResult, Person

CACHE_VERSION = 1  # bump when the counting code changes in a way the settings don't show
PERSON_FIELDS = ("box", "source", "score", "face", "gender", "gender_score", "gender_reason")

COLUMNS = ["Month folder", "School folder", "Image name", "Total count", "Male (estimate)",
           "Female (estimate)", "Gender unknown", "Faces", "Persons", "Count confidence", "Note",
           "Annotated image"]
WIDTHS = {"Month folder": 18, "School folder": 26, "Image name": 30, "Note": 40, "Annotated image": 22}


def find_photos(root: Path, exts: set[str]) -> list[Path]:
    return sorted(p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in exts)


CLOUD_ONLY = 0x400000 | 0x40000 | 0x1000  # RECALL_ON_DATA_ACCESS | RECALL_ON_OPEN | OFFLINE (Windows)


def cloud_only(path: Path) -> bool:
    """True for a OneDrive placeholder whose content isn't on this computer yet. Such files are
    skipped, never opened: opening one would make OneDrive download it, and that can stall."""
    return bool(getattr(path.stat(), "st_file_attributes", 0) & CLOUD_ONLY)


def settings_key(cfg: dict) -> str:
    """Fingerprint of everything that changes a count: the headcount and OCR settings and the
    model files (name and size). A cached count is reused only when this matches."""
    hc = {k: v for k, v in cfg["checks"]["headcount"].items() if k != "orientation"}  # checked per photo
    models = Path(cfg["paths"]["models_dir"])
    files = [hc["face_model"], hc["person_model"]] + ([hc["gender"]["model"]] if hc["gender"]["enabled"] else [])
    sizes = {f: (models / f).stat().st_size if (models / f).is_file() else None for f in files}
    blob = json.dumps({"v": CACHE_VERSION, "headcount": hc, "ocr": cfg.get("ocr"), "models": sizes},
                      sort_keys=True, default=str)
    return hashlib.sha256(blob.encode()).hexdigest()[:16]


def _person_dict(p: Person) -> dict:
    return {f: getattr(p, f) for f in PERSON_FIELDS}


def _person(d: dict) -> Person:
    d = dict(d)
    d["box"] = tuple(d["box"])
    d["face"] = tuple(d["face"]) if d["face"] else None
    return Person(**d)


def _plain(o):
    """numpy numbers and arrays -> plain Python for JSON."""
    return o.tolist() if hasattr(o, "tolist") else list(o)


def _tuples(xs: list) -> list:
    return [tuple(x) for x in xs]


class CountCache:
    """Append-only JSON-lines file in work/: one line per counted photo (the last line for a photo
    wins), written straight after each photo so an interrupted run loses nothing."""

    def __init__(self, path: Path, key: str):
        self.path, self.key, self.entries = path, key, {}
        if path.is_file():
            for line in path.read_text(encoding="utf-8").splitlines():
                try:
                    e = json.loads(line)
                except ValueError:  # a half-written last line after a crash
                    continue
                if e.get("settings") == key:
                    self.entries[e["sha256"]] = e
        path.parent.mkdir(parents=True, exist_ok=True)

    def get(self, sha: str) -> dict | None:
        return self.entries.get(sha)

    def put(self, sha: str, hc: HeadcountResult, exclude: list, stamp_found: bool, angle: int = 0,
            checks: str = "") -> None:
        e = {"sha256": sha, "settings": self.key, "counted_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
             "angle": angle, "checks": checks,
             "faces": hc.faces, "bodies": hc.bodies, "ignored": hc.ignored, "exclude": exclude,
             "people": [_person_dict(p) for p in hc.people], "nested": [_person_dict(p) for p in hc.nested],
             "stamp_found": stamp_found}
        with self.path.open("a", encoding="utf-8") as f:
            f.write(json.dumps(e, default=_plain) + "\n")
        self.entries[sha] = e

    @staticmethod
    def restore(e: dict) -> tuple[HeadcountResult, list]:
        hc = HeadcountResult(_tuples(e["faces"]), _tuples(e["bodies"]), [_person(d) for d in e["people"]],
                             _tuples(e["ignored"]), [_person(d) for d in e["nested"]])
        return hc, _tuples(e["exclude"])


def per_photo_checks(cfg: dict) -> str:
    """Version of the per-photo decisions a cached count must have been made with: the stamp-area
    rule for photos without a stamp (15 Dec) and the sideways-photo settings. An entry made
    without them is re-checked (and re-counted only if the outcome changes)."""
    o = cfg["checks"]["headcount"].get("orientation") or {}
    return "nostamp-v1|" + json.dumps(o, sort_keys=True)


def cached_or_count(cache: "CountCache", sha: str, img, det: HeadcountDetector, stamp_box, stamp_seen: bool,
                    checks: str, recount: bool = False):
    """(hc, exclude, image the boxes refer to, angle, from_cache). Reuses the cached count unless the
    stamp-area rule or the orientation would now come out differently."""
    hit = None if recount else cache.get(sha)
    if hit and hit.get("checks") == checks:
        hc, exclude = CountCache.restore(hit)
        angle = hit.get("angle", 0)
        return hc, exclude, HeadcountDetector.turn(img, det.exclude_rects(img.size, stamp_box, stamp_seen), angle)[0], angle, hit
    if hit:  # counted before these checks existed: does anything change?
        hc, exclude = CountCache.restore(hit)
        want = det.exclude_rects(img.size, stamp_box, stamp_seen)
        angle = det.orientation(img)
        if angle == 0 and [tuple(r) for r in want] == [tuple(r) for r in exclude]:
            cache.put(sha, hc, exclude, hit["stamp_found"], 0, checks)       # same result; remember it was checked
            return hc, exclude, img, 0, hit
        hc, exclude, used, angle = det.count_photo(img, stamp_box, stamp_seen, angle)
    else:
        hc, exclude, used, angle = det.count_photo(img, stamp_box, stamp_seen)
    cache.put(sha, hc, exclude, stamp_box is not None, angle, checks)
    return hc, exclude, used, angle, None


def folders(photo: Path, root: Path) -> tuple[str, str]:
    """(month, school): the photo's parent is the school, the one above it (inside root) the month."""
    school = photo.parent.name
    month = photo.parent.parent.name if photo.parent != root else ""
    return month, school


def main():
    ap = argparse.ArgumentParser(description="Headcount + male/female split for every photo in a folder.")
    ap.add_argument("--folder", type=Path, required=True, help="Folder to scan (subfolders included)")
    ap.add_argument("--config", default=Path(__file__).with_name("config.yaml"), type=Path)
    ap.add_argument("--out", type=Path, help="Output .xlsx (default reports/folder_counts_<folder>_<time>.xlsx)")
    ap.add_argument("--recount", action="store_true", help="Count every photo again, ignoring the cache")
    ap.add_argument("--cache", type=Path, default=Path("work/folder_count_cache.jsonl"),
                    help="Cache file (gitignored work/ folder)")
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(message)s")

    cfg = load_config(args.config)
    root = args.folder.resolve()
    if not root.is_dir():
        raise SystemExit(f"Folder not found: {root.name}")
    photos = find_photos(root, {e.lower() for e in cfg["photos"]["extensions"]})
    if not photos:
        raise SystemExit("No photos found in that folder.")

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    out = args.out or cfg["paths"]["reports_dir"] / f"folder_counts_{root.name.replace(' ', '_')}_{stamp}.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    annotated_dir = out.parent / "annotated" / out.stem
    annotated_dir.mkdir(parents=True, exist_ok=True)

    reader, det = None, HeadcountDetector(cfg, cfg["paths"]["models_dir"])
    cache = CountCache(args.cache, settings_key(cfg))
    checks = per_photo_checks(cfg)
    from_cache = 0
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Counts"
    ws.append(COLUMNS)
    started = time.perf_counter()
    rows = []  # (row, annotated image or None) for the HTML page
    for i, path in enumerate(photos, 1):
        month, school = folders(path, root)
        row = [month, school, path.name] + [None] * 7 + ["", ""]
        rows.append((row, None))
        if cloud_only(path):
            row[10] = ("Not counted: OneDrive has not downloaded this photo yet. Right-click the folder > "
                       "'Always keep on this device', wait for the green ticks, then run again.")
            ws.append(row)
            logging.info("[%d/%d] %s: skipped, not downloaded by OneDrive yet", i, len(photos), path.name)
            continue
        try:
            sha = hashlib.sha256(path.read_bytes()).hexdigest()
            img = open_photo(path)
        except Exception as e:  # unreadable, or a placeholder OneDrive could not fetch
            row[10] = f"Could not open image ({type(e).__name__})."
            ws.append(row)
            logging.info("[%d/%d] %s: could not open", i, len(photos), path.name)
            continue
        hit = None if args.recount else cache.get(sha)
        if hit and hit.get("checks") == checks:
            hc, exclude = CountCache.restore(hit)
            stamp_found, angle = hit["stamp_found"], hit.get("angle", 0)
            img = HeadcountDetector.turn(img, [], angle)[0]
            from_cache += 1
        else:
            reader = reader or StampReader(cfg)
            st = reader.read(img)
            hc, exclude, img, angle, hit = cached_or_count(cache, sha, img, det, st.box, st.status != "not found",
                                                           checks, args.recount)
            stamp_found = st.box is not None
            from_cache += hit is not None
        row[3:10] = [hc.combined_count, hc.gender_count("male"), hc.gender_count("female"),
                     hc.gender_count("unknown"), hc.face_count, hc.body_count, headcount_confidence(hc, cfg)]
        notes = [] if stamp_found else ["No GPS stamp found (counted the whole image)."]
        if angle:
            notes.append(f"Photo content was sideways; counted turned {angle}°.")
        if hit:
            notes.append(f"From cache (counted {hit['counted_at']} with the same settings).")
        row[10] = " ".join(notes)
        ann = annotated_dir / f"{i:04d}_{path.stem}_annotated.jpg"
        det.annotate(img, hc, exclude, f"{path.name} | counted {hc.combined_count} | M {row[4]} F {row[5]} ? {row[6]}",
                     ann)
        rows[-1] = (row, ann)
        ws.append(row)
        cell = ws.cell(ws.max_row, len(COLUMNS), "open")
        cell.hyperlink = ann.relative_to(out.parent).as_posix()
        cell.style = "Hyperlink"
        logging.info("[%d/%d] %s: %d people (M %d, F %d, ? %d)%s", i, len(photos), path.name, *row[3:7],
                     " [cache]" if hit else "")
    _style(ws, WIDTHS)

    info = wb.create_sheet("About")
    secs = time.perf_counter() - started
    for line in [("Folder", root.name), ("Photos", len(photos)), ("Taken from cache", from_cache),
                 ("Run at", stamp),
                 ("Seconds", round(secs, 1)),
                 ("Note", "Counts are the model's own count of people in each image. Male/female are estimates; "
                          "'Gender unknown' means the model was not confident enough to say."),
                 ("Settings", f"tiles {cfg['checks']['headcount'].get('tiles')}, gender cut-off "
                              f"{cfg['checks']['headcount']['gender']['min_confidence']}")]:
        info.append(line)
    info.column_dimensions["B"].width = 90
    wb.save(out)
    page = write_html(rows, root.name, out, cfg)
    logging.info("Wrote %s and %s (%d photos, %d from cache, %.0f s)", out.name, page.name, len(photos),
                 from_cache, secs)


def write_html(rows: list, folder_name: str, out: Path, cfg: dict) -> Path:
    """Local viewing page next to the Excel (gitignored reports/ folder; never published)."""
    page = out.with_suffix(".html")
    counted = [r for r, a in rows if a]
    tot = {k: sum(r[k] for r in counted) for k in (3, 4, 5, 6)}
    cards = []
    for r, ann in rows:
        where = " / ".join(x for x in (r[0], r[1]) if x)
        if ann:
            src = html.escape(ann.relative_to(page.parent).as_posix())
            body = (f'<a href="{src}" target="_blank"><img loading="lazy" src="{src}" alt=""></a>'
                    f'<div class="nums"><b>{r[3]}</b> people <span class="m">M {r[4]}</span>'
                    f'<span class="f">F {r[5]}</span><span class="u">? {r[6]}</span></div>'
                    f'<div class="meta">faces {r[7]} · persons {r[8]} · confidence {r[9]}</div>')
        else:
            body = '<div class="skip">Not counted</div>'
        note = f'<div class="note">{html.escape(r[10])}</div>' if r[10] else ""
        cards.append(f'<div class="card"><div class="name">{html.escape(r[2])}</div>'
                     f'<div class="where">{html.escape(where)}</div>{body}{note}</div>')
    gcfg = cfg["checks"]["headcount"]
    page.write_text(f"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Folder Headcount</title>
<style>
:root{{--bg:#f6f7f9;--card:#fff;--ink:#1d2330;--mut:#667085;--line:#e3e6eb;--m:#2563eb;--f:#c2410c;--u:#6b7280}}
@media (prefers-color-scheme:dark){{:root{{--bg:#14161a;--card:#1d2026;--ink:#e8eaee;--mut:#9aa3b2;--line:#2c313a}}}}
body{{margin:0;background:var(--bg);color:var(--ink);font:15px/1.45 system-ui,Segoe UI,sans-serif}}
main{{max-width:1300px;margin:auto;padding:24px 16px}}
h1{{font-size:22px;margin:0 0 4px}} .sub{{color:var(--mut);margin-bottom:18px}}
.tot{{display:flex;flex-wrap:wrap;gap:12px;margin-bottom:22px}}
.tile{{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:10px 16px;min-width:110px}}
.tile b{{display:block;font-size:24px}} .tile span{{color:var(--mut);font-size:13px}}
.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:16px}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:12px}}
.card img{{width:100%;border-radius:6px;display:block;margin:8px 0}}
.name{{font-weight:600;word-break:break-all}} .where,.meta{{color:var(--mut);font-size:13px}}
.nums b{{font-size:20px}} .nums span{{margin-left:10px;font-weight:600}}
.m{{color:var(--m)}} .f{{color:var(--f)}} .u{{color:var(--u)}}
.note,.skip{{margin-top:6px;font-size:13px;color:var(--f)}}
</style></head><body><main>
<h1>Headcount: {html.escape(folder_name)}</h1>
<div class="sub">{len(rows)} photos, {len(counted)} counted. Male/female are model estimates; "?" means not
confident enough to say. Click a photo to open it full size. Settings: {gcfg.get('tiles')}×{gcfg.get('tiles')} tiles,
gender cut-off {gcfg['gender']['min_confidence']}.</div>
<div class="tot"><div class="tile"><b>{tot[3]}</b><span>people</span></div>
<div class="tile"><b class="m">{tot[4]}</b><span>male</span></div>
<div class="tile"><b class="f">{tot[5]}</b><span>female</span></div>
<div class="tile"><b class="u">{tot[6]}</b><span>unknown</span></div></div>
<div class="grid">{''.join(cards)}</div></main></body></html>""", encoding="utf-8")
    return page


if __name__ == "__main__":
    main()
