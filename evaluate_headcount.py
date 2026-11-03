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
import statistics
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from check_photos import StampReader, _style, load_config, open_photo
from headcount import HeadcountDetector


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

def metrics(errors: list[int], tol: int) -> dict:
    n = len(errors)
    if not n:
        return {}
    return {
        "Photos": n,
        "Exact (%)": round(100 * sum(e == 0 for e in errors) / n, 1),
        f"Within ±{tol} (%)": round(100 * sum(abs(e) <= tol for e in errors) / n, 1),
        "Average difference (people)": round(sum(abs(e) for e in errors) / n, 2),
        "Bias (+ = more than reference)": round(sum(errors) / n, 2),
        "Largest difference (people)": max(errors, key=abs),
    }


def setting_label(tiles: int) -> str:
    return "full image only" if tiles <= 1 else f"full + {tiles}x{tiles} tiles"


def setting_key(tiles: int) -> str:
    return f"tiles{tiles}"


# ---------------------------------------------------------------- review CSV

def write_review_csv(path: Path, rows: list[Row], keys: list[str], ref_name: str, tol: int) -> tuple[int, int]:
    """One row per photo; keeps verified_count values already filled in by a reviewer."""
    kept = {}
    if path.is_file():
        with open(path, newline="", encoding="utf-8-sig") as f:
            kept = {r["photo"]: r.get("verified_count", "") for r in csv.DictReader(f)}
    primary, others = keys[0], keys[1:]
    head = ["photo", ref_name, "detected_count", "face_count", "person_count", "difference"]
    for k in others:
        head += [f"detected_count_{k}", f"face_count_{k}", f"person_count_{k}", f"difference_{k}"]
    head += ["status", "annotated_image", "verified_count"]
    agree = review = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(head)
        for r in rows:
            if not r.results:
                w.writerow([r.photo_file, r.ref_count] + [""] * (len(head) - 4) + [f"ERROR: {r.error}", "",
                                                                                   kept.get(r.photo_file, "")])
                continue
            line, diffs = [r.photo_file, r.ref_count], []
            for k in keys:
                res = r.results[k]
                d = res.combined - r.ref_count
                diffs.append(d)
                line += [res.combined, res.faces, res.persons, d]
            needs = abs(diffs[0]) > tol  # the "difference" column: first --tiles setting
            review += needs
            agree += not needs
            line += ["NEEDS REVIEW" if needs else "ok", str(r.results[primary].annotated),
                     kept.get(r.photo_file, "")]
            w.writerow(line)
    return agree, review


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
    ap.add_argument("--worst", type=int, default=10, help="How many largest differences to list")
    ap.add_argument("--out", type=Path, help="Report file (a bare name is saved in reports/)")
    args = ap.parse_args()

    cfg = load_config(args.config)
    if args.photos_dir:
        cfg["paths"]["photos_dir"] = args.photos_dir.resolve()
    tol = cfg["checks"]["headcount"]["tolerance"]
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
        stamp_box = reader.read(img).box  # OCR only to locate the stamp, shared by all settings
        row.ocr_seconds = time.perf_counter() - t0
        parts = []
        for t, k in zip(tiles_list, keys):
            det = detectors[k]
            t1 = time.perf_counter()
            exclude = det.exclude_rects(img.size, stamp_box)
            hc = det.count(img, exclude)
            diff = hc.combined_count - row.ref_count
            annotated = reports_dir / "annotated" / out.stem / k / f"{path.stem}_annotated.jpg"
            det.annotate(img, hc, exclude, f"{row.photo_file} | {ref_label.lower()} {row.ref_count} | counted "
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
        per_method = {name: metrics([getattr(r.results[k], attr) - r.ref_count for r in done], tol)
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
        agree, review = write_review_csv(args.review_csv, rows, keys, ref_name, tol)
        print(f"Review sheet: {args.review_csv}  ({agree} within ±{tol} at {keys[0]}, {review} NEEDS REVIEW)")
    print(f"Report written to {out}")


if __name__ == "__main__":
    main()
