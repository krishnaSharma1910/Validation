"""Measure headcount against reference counts, and how long it takes.

Reference counts come from either
  - a CSV with columns photo_file, true_count, notes (hand counts), or
  - an Excel sheet: give --file-column and --count-column (header text, partial
    match). The count is treated as a human estimate ("Excel count"), not truth.

Photo names are relative to paths.photos_dir in config.yaml (or --photos-dir).

    python evaluate_headcount.py --ground-truth ground_truth.csv
    python evaluate_headcount.py --ground-truth "real data/Partial Data worksheet.xlsx" ^
        --file-column "Photo URL" --count-column "Total Students" --photos-dir "real data" ^
        --tiles 2 3 --review-csv work/headcount_review.csv

--tiles runs the person detector at several settings (2 = full image + 2x2 tiles,
the default; 3 = full image + 3x3 tiles, i.e. higher effective resolution) and
reports accuracy and time for each. Annotated images go to
reports/annotated/<report name>/<setting>/.
"""

import argparse
import copy
import csv
import re
import statistics
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl
import yaml
from openpyxl.styles import Font

from check_photos import StampReader, _style, count_agrees, load_config, open_photo
from headcount import HeadcountDetector

RANGE_RE = re.compile(r"^\s*(\d+)\s*(?:[-–—to]+\s*(\d+))?\s*$")


@dataclass
class Result:
    faces: int
    persons: int
    combined: int
    seconds: float
    annotated: Path


@dataclass
class Row:
    photo_file: str
    ref_count: int
    notes: str
    ocr_seconds: float | None = None
    results: dict[str, Result] = field(default_factory=dict)  # setting label -> result
    error: str = ""


# ---------------------------------------------------------------- inputs

def read_reference_csv(path: Path) -> tuple[list[Row], list[str]]:
    rows, problems = [], []
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or {"photo_file", "true_count"} - set(reader.fieldnames):
            sys.exit("Ground truth CSV must have columns: photo_file, true_count, notes")
        for n, r in enumerate(reader, start=2):
            name = (r.get("photo_file") or "").strip()
            if not name:
                continue
            try:
                rows.append(Row(name, int(str(r["true_count"]).strip()), (r.get("notes") or "").strip()))
            except ValueError:
                problems.append(f"line {n} ({name}): count '{r['true_count']}' is not a whole number")
    return rows, problems


def read_reference_excel(path: Path, file_col: str, count_col: str, sheet: str | None) -> tuple[list[Row], list[str]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    all_rows = list(ws.iter_rows(values_only=True))
    header = [str(h or "").strip().lower() for h in all_rows[0]]

    def find(text):
        hits = [i for i, h in enumerate(header) if text.lower() in h]
        if len(hits) != 1:
            sys.exit(f"Column matching '{text}': found {len(hits)} in {[h for h in header if h]}; be more specific.")
        return hits[0]

    fi, ci = find(file_col), find(count_col)
    rows, problems = [], []
    for n, r in enumerate(all_rows[1:], start=2):
        name, count = str(r[fi] or "").strip(), r[ci]
        if not name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
            if name or count is not None:
                problems.append(f"row {n}: no photo file name (section label or blank)")
            continue
        if not isinstance(count, (int, float)) or count != int(count):
            problems.append(f"row {n} ({name}): count is blank or not a whole number")
            continue
        rows.append(Row(name, int(count), f"Excel row {n}"))
    return rows, problems


# ---------------------------------------------------------------- metrics

def tolerance_label(cfg: dict) -> str:
    hc = cfg["checks"]["headcount"]
    return f"±{hc['tolerance']}" + (f" or ±{hc['tolerance_pct']}%" if hc.get("tolerance_pct") else "")


def metrics(pairs: list[tuple[int, int]], cfg: dict) -> dict:
    """pairs: (count, reference). Agreement uses the configured tolerance."""
    n = len(pairs)
    if not n:
        return {}
    errors = [c - ref for c, ref in pairs]
    return {
        "Photos": n,
        "Exact (%)": round(100 * sum(e == 0 for e in errors) / n, 1),
        f"Within {tolerance_label(cfg)} (%)": round(100 * sum(count_agrees(c, r, r, cfg) for c, r in pairs) / n, 1),
        "Average difference (people)": round(sum(abs(e) for e in errors) / n, 2),
        "Bias (+ = more than reference)": round(sum(errors) / n, 2),
        "Largest difference (people)": max(errors, key=abs),
    }


def setting_label(tiles: int) -> str:
    return "full image only" if tiles <= 1 else f"full + {tiles}x{tiles} tiles"


def setting_key(tiles: int) -> str:
    return f"tiles{tiles}"


# ---------------------------------------------------------------- review CSV

def write_review_csv(path: Path, rows: list[Row], keys: list[str], ref_name: str, cfg: dict) -> tuple[int, int]:
    """Create or update the review sheet, one row per photo.

    An existing sheet is backed up first, then only the columns produced by this
    run are updated: the first --tiles setting fills detected_count, face_count,
    person_count, difference, status and annotated_image; other settings fill
    their own suffixed columns. Every other column is left exactly as it was,
    and verified_count is never written.
    """
    primary = keys[0]
    old_rows, head = [], []
    if path.is_file():
        backup = path.with_name(f"{path.stem}.backup_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}")
        backup.write_bytes(path.read_bytes())
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            head, old_rows = list(reader.fieldnames), list(reader)
    if not head:
        head = ["photo", ref_name, "detected_count", "face_count", "person_count", "difference",
                "status", "annotated_image", "verified_count"]

    updates, agree, review = {}, 0, 0
    for r in rows:
        if not r.results:
            updates[r.photo_file] = {ref_name: r.ref_count, "status": f"ERROR: {r.error}"}
            continue
        u = {ref_name: r.ref_count}
        for k in keys:
            res, suffix = r.results[k], "" if k == primary else f"_{k}"
            u.update({f"detected_count{suffix}": res.combined, f"face_count{suffix}": res.faces,
                      f"person_count{suffix}": res.persons, f"difference{suffix}": res.combined - r.ref_count})
        needs = not count_agrees(r.results[primary].combined, r.ref_count, r.ref_count, cfg)
        review += needs
        agree += not needs
        u.update(status="NEEDS REVIEW" if needs else "ok", annotated_image=str(r.results[primary].annotated))
        updates[r.photo_file] = u

    for col in (c for u in updates.values() for c in u):  # new columns go before verified_count
        if col not in head:
            head.insert(head.index("verified_count") if "verified_count" in head else len(head), col)
    by_photo = {row["photo"]: row for row in old_rows}
    for photo, u in updates.items():
        row = by_photo.setdefault(photo, {"photo": photo, "verified_count": ""})
        row.update({k: v for k, v in u.items() if k != "verified_count"})
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, head, restval="")
        w.writeheader()
        w.writerows(by_photo.values())
    return agree, review


# ---------------------------------------------------------------- reviewer comparison

def parse_verified(text: str) -> tuple[int, int] | None:
    """'34' -> (34, 34); '33-35' -> (33, 35); blank or unreadable -> None."""
    m = RANGE_RE.match(text or "")
    if not m:
        return None
    lo, hi = int(m.group(1)), int(m.group(2) or m.group(1))
    return (min(lo, hi), max(lo, hi))


def gap_to_range(count: int, lo: int, hi: int) -> int:
    """Signed distance from the range: 0 inside it, negative below, positive above."""
    return count - lo if count < lo else count - hi if count > hi else 0


def compare_review(path: Path, cfg: dict) -> None:
    """Three comparisons per photo: model vs reviewer, Excel vs reviewer, model vs Excel.

    Writes <review>_comparison.csv next to the review sheet and prints counts only.
    """
    with open(path, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    ref = "excel_count" if "excel_count" in rows[0] else "true_count"
    out_rows, skipped = [], []
    for r in rows:
        v = parse_verified(r.get("verified_count", ""))
        try:
            model, excel = int(r["detected_count"]), int(r[ref])
        except (KeyError, ValueError):
            skipped.append(f"{r['photo']}: no detected or reference count")
            continue
        if v is None:
            skipped.append(f"{r['photo']}: verified_count blank or not a number/range "
                           f"('{r.get('verified_count', '')}')")
            continue
        lo, hi = v
        out_rows.append({
            "photo": r["photo"], "verified_count": r["verified_count"], "verified_min": lo, "verified_max": hi,
            ref: excel, "model_count": model,
            "model_vs_verified": gap_to_range(model, lo, hi), "model_agrees": count_agrees(model, lo, hi, cfg),
            "excel_vs_verified": gap_to_range(excel, lo, hi), "excel_agrees": count_agrees(excel, lo, hi, cfg),
            "model_vs_excel": model - excel, "model_excel_agree": count_agrees(model, excel, excel, cfg),
        })

    out = path.with_name(f"{path.stem}_comparison.csv")
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, list(out_rows[0]) if out_rows else ["photo"])
        w.writeheader()
        w.writerows(out_rows)

    tol = tolerance_label(cfg)
    yn = {True: "yes", False: "NO"}
    print(f"Tolerance {tol} people (a count agrees if it is within this of the verified range)\n")
    print(f"{'photo':<20} {'verified':>9} {ref[:5]:>6} {'model':>6} | {'model-ver':>9} {'excel-ver':>9} "
          f"{'model-excel':>11} | agree: model/ver excel/ver model/excel")
    for o in out_rows:
        print(f"{o['photo']:<20} {o['verified_count']:>9} {o[ref]:>6} {o['model_count']:>6} | "
              f"{o['model_vs_verified']:>+9d} {o['excel_vs_verified']:>+9d} {o['model_vs_excel']:>+11d} | "
              f"{yn[o['model_agrees']]:>8} {yn[o['excel_agrees']]:>10} {yn[o['model_excel_agree']]:>11}")
    n = len(out_rows)
    for label, gap_key, agree_key in (("a) Model vs your verified count", "model_vs_verified", "model_agrees"),
                                      ("b) Excel vs your verified count", "excel_vs_verified", "excel_agrees"),
                                      ("c) Model vs Excel (live check)", "model_vs_excel", "model_excel_agree")):
        gaps = [o[gap_key] for o in out_rows]
        if n:
            print(f"\n{label}: {sum(o[agree_key] for o in out_rows)} of {n} agree within {tol}; "
                  f"average gap {sum(abs(g) for g in gaps) / n:.1f}, bias {sum(gaps) / n:+.1f}, "
                  f"largest {max(gaps, key=abs):+d}")
    for s in skipped:
        print("Skipped " + s)
    print(f"\nComparison written to {out}")


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Evaluate headcount against reference counts.")
    ap.add_argument("--ground-truth", type=Path, default=Path("ground_truth.csv"),
                    help="CSV (photo_file,true_count,notes) or Excel file")
    ap.add_argument("--file-column", help="Excel: header text of the column holding photo file names")
    ap.add_argument("--count-column", help="Excel: header text of the column holding the people count")
    ap.add_argument("--sheet", help="Excel: sheet name (default: first sheet)")
    ap.add_argument("--config", type=Path, default=Path(__file__).with_name("config.yaml"))
    ap.add_argument("--photos-dir", type=Path, help="Override paths.photos_dir from config")
    ap.add_argument("--tiles", type=int, nargs="+", help="Person-detector tile settings to compare (default: config)")
    ap.add_argument("--review-csv", type=Path, help="Write a review sheet (keeps existing verified_count values)")
    ap.add_argument("--set", action="append", default=[], metavar="KEY=VALUE",
                    help="Override a config value for this run, e.g. checks.headcount.drop_nested_boxes=true")
    ap.add_argument("--compare-review", type=Path,
                    help="Only compare model, Excel and reviewer counts in an existing review sheet (no detection)")
    ap.add_argument("--worst", type=int, default=10, help="How many largest differences to list")
    ap.add_argument("--out", type=Path, help="Report file (a bare name is saved in reports/)")
    args = ap.parse_args()

    cfg = load_config(args.config)
    if args.photos_dir:
        cfg["paths"]["photos_dir"] = args.photos_dir.resolve()
    for item in args.set:
        key, _, value = item.partition("=")
        *parents, last = key.strip().split(".")
        node = cfg
        for p in parents:
            node = node[p]
        if last not in node:
            sys.exit(f"--set: unknown config key '{key}'")
        node[last] = yaml.safe_load(value)
        print(f"Config override: {key} = {node[last]!r}")
    if args.compare_review:
        compare_review(args.compare_review, cfg)
        return
    tiles_list = args.tiles or [cfg["checks"]["headcount"]["tiles"]]
    keys = [setting_key(t) for t in tiles_list]
    reports_dir = cfg["paths"]["reports_dir"]
    out = args.out or Path(f"headcount_eval_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if out.parent == Path("."):
        out = reports_dir / out

    if args.ground_truth.suffix.lower() in (".xlsx", ".xlsm"):
        if not (args.file_column and args.count_column):
            sys.exit("For an Excel file, give --file-column and --count-column.")
        rows, problems = read_reference_excel(args.ground_truth, args.file_column, args.count_column, args.sheet)
        ref_label, ref_name = "Excel count", "excel_count"
    else:
        rows, problems = read_reference_csv(args.ground_truth)
        ref_label, ref_name = "True count", "true_count"
    for p in problems:
        print("Skipped " + p)

    load_start = time.perf_counter()
    reader = StampReader(cfg)
    detectors = {}
    for t, k in zip(tiles_list, keys):
        c = copy.deepcopy(cfg)
        c["checks"]["headcount"]["tiles"] = t
        detectors[k] = HeadcountDetector(c, cfg["paths"]["models_dir"])
    load_seconds = time.perf_counter() - load_start

    for i, row in enumerate(rows, start=1):
        path = Path(row.photo_file)
        path = path if path.is_absolute() else cfg["paths"]["photos_dir"] / path
        if not path.is_file():
            row.error = "file not found"
            print(f"[{i}/{len(rows)}] {row.photo_file}  NOT FOUND")
            continue
        t0 = time.perf_counter()
        img = open_photo(path)
        st = reader.read(img)  # OCR only to locate the stamp, shared by all settings
        stamp_box, stamp_seen = st.box, st.status != "not found"
        row.ocr_seconds = time.perf_counter() - t0
        parts = []
        for t, k in zip(tiles_list, keys):
            det = detectors[k]
            t1 = time.perf_counter()
            hc, exclude, shown, _ = det.count_photo(img, stamp_box, stamp_seen)
            diff = hc.combined_count - row.ref_count
            annotated = reports_dir / "annotated" / out.stem / k / f"{path.stem}_annotated.jpg"
            det.annotate(shown, hc, exclude, f"{row.photo_file} | {ref_label.lower()} {row.ref_count} | counted "
                         f"{hc.combined_count} (faces {hc.face_count}, persons {hc.body_count}) | "
                         f"difference {diff:+d} | {setting_label(t)}", annotated)
            row.results[k] = Result(hc.face_count, hc.body_count, hc.combined_count,
                                    round(row.ocr_seconds + time.perf_counter() - t1, 2), annotated)
            parts.append(f"{k}: {hc.combined_count} ({diff:+d}, {row.results[k].seconds:.1f}s)")
        print(f"[{i}/{len(rows)}] {row.photo_file}  {ref_label.lower()} {row.ref_count}  " + "  ".join(parts))

    done = [r for r in rows if r.results]

    # ---------------------------------------------------------------- summaries
    summaries = {}
    for t, k in zip(tiles_list, keys):
        per_method = {name: metrics([(getattr(r.results[k], attr), r.ref_count) for r in done], cfg)
                      for name, attr in (("Combined (used by checker)", "combined"),
                                         ("Face detector only", "faces"), ("Person detector only", "persons"))}
        times = [r.results[k].seconds for r in done]
        avg = statistics.mean(times) if times else 0
        timing = [("Average per photo, incl. OCR (s)", round(avg, 2)),
                  ("Median per photo (s)", round(statistics.median(times), 2) if times else None),
                  ("Slowest photo (s)", max(times) if times else None),
                  ("Projected 1,000 photos, headcount + OCR (minutes)", round(1000 * avg / 60, 1))]
        summaries[k] = (setting_label(t), per_method, timing)

    # ---------------------------------------------------------------- report
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append([f"Compared with: {ref_label}" + (" (a human estimate, not verified truth)"
                                                if ref_name == "excel_count" else "")])
    for k, (label, per_method, timing) in summaries.items():
        ws.append([])
        ws.append([f"Setting: {label}"] + list(per_method))
        for key in (next(iter(per_method.values())) or {}):
            ws.append([key] + [m.get(key) for m in per_method.values()])
        for name, value in timing:
            ws.append([name, value])
    ws.append([])
    ws.append(["Model loading, once per run (s)", round(load_seconds, 1)])
    ws.append(["Reference file", str(args.ground_truth.resolve())])
    ws.append(["Run at", datetime.now().strftime("%d/%m/%Y %H:%M")])
    if problems or any(r.error for r in rows):
        ws.append(["Skipped", "; ".join(problems + [f"{r.photo_file}: {r.error}" for r in rows if r.error])])
    for col, width in zip("ABCD", (52, 26, 22, 22)):
        ws.column_dimensions[col].width = width

    def add_rows(sheet, items):
        head = ["Photo", ref_label]
        for k in keys:
            head += [f"Counted ({k})", f"Difference ({k})", f"Faces ({k})", f"Persons ({k})", f"Seconds ({k})",
                     f"Annotated ({k})"]
        head += ["Notes"]
        sheet.append(head)
        for r in items:
            line = [r.photo_file, r.ref_count]
            for k in keys:
                res = r.results.get(k)
                line += ([res.combined, res.combined - r.ref_count, res.faces, res.persons, res.seconds,
                          res.annotated.name] if res else [None] * 5 + [r.error])
            sheet.append(line + [r.notes])
            for j, k in enumerate(keys):
                if r.results.get(k):
                    cell = sheet.cell(sheet.max_row, 2 + 6 * j + 6)
                    cell.hyperlink = str(r.results[k].annotated)
                    cell.font = Font(color="0563C1", underline="single")
        _style(sheet, {"Photo": 30, "Notes": 30, **{f"Annotated ({k})": 34 for k in keys}})

    worst = sorted(done, key=lambda r: max(abs(res.combined - r.ref_count) for res in r.results.values()),
                   reverse=True)[:args.worst]
    add_rows(wb.create_sheet("Largest differences"), worst)
    add_rows(wb.create_sheet("All photos"), rows)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    # ---------------------------------------------------------------- console (counts only)
    print(f"\nCompared with: {ref_label}")
    for k, (label, per_method, timing) in summaries.items():
        print(f"\n== {label}")
        for name, m in per_method.items():
            if m:
                print(f"  {name}: " + ", ".join(f"{a} {b}" for a, b in m.items()))
        for name, value in timing:
            print(f"  {name}: {value}")
    print(f"\nModel loading: {load_seconds:.1f}s")
    if args.review_csv:
        agree, review = write_review_csv(args.review_csv, rows, keys, ref_name, cfg)
        print(f"Review sheet updated: {args.review_csv}  ({agree} within {tolerance_label(cfg)} at {keys[0]}, "
              f"{review} NEEDS REVIEW; verified_count untouched, backup saved next to it)")
    print(f"Report written to {out}")


if __name__ == "__main__":
    main()
