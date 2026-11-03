"""Measure headcount accuracy against hand counts, and how long it takes.

ground_truth.csv has columns: photo_file, true_count, notes
(photo_file is relative to paths.photos_dir in config.yaml, or an absolute path).

    python evaluate_headcount.py --ground-truth ground_truth.csv

Writes reports/headcount_eval_<date>_<time>.xlsx and annotated images (with the
true count in the header) to reports/annotated/<report name>/.
"""

import argparse
import csv
import statistics
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from check_photos import StampReader, _style, load_config, open_photo
from headcount import HeadcountDetector


@dataclass
class Row:
    photo_file: str
    true_count: int
    notes: str
    faces: int | None = None
    persons: int | None = None
    combined: int | None = None
    seconds: float | None = None
    annotated: Path | None = None
    error: str = ""


def read_ground_truth(path: Path) -> tuple[list[Row], list[str]]:
    rows, problems = [], []
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or {"photo_file", "true_count"} - set(reader.fieldnames):
            sys.exit("Ground truth must have columns: photo_file, true_count, notes")
        for n, r in enumerate(reader, start=2):
            name = (r.get("photo_file") or "").strip()
            if not name:
                continue
            try:
                count = int(str(r["true_count"]).strip())
            except ValueError:
                problems.append(f"line {n}: true_count '{r['true_count']}' is not a whole number; skipped")
                continue
            rows.append(Row(name, count, (r.get("notes") or "").strip()))
    return rows, problems


def metrics(errors: list[int], tol: int) -> dict:
    n = len(errors)
    if not n:
        return {}
    return {
        "Photos": n,
        "Exact (%)": round(100 * sum(e == 0 for e in errors) / n, 1),
        f"Within ±{tol} (%)": round(100 * sum(abs(e) <= tol for e in errors) / n, 1),
        "Average error (people)": round(sum(abs(e) for e in errors) / n, 2),
        "Bias (+ = over-counts)": round(sum(errors) / n, 2),
        "Worst error (people)": max(errors, key=abs),
    }


def main():
    ap = argparse.ArgumentParser(description="Evaluate headcount against hand-counted photos.")
    ap.add_argument("--ground-truth", type=Path, default=Path("ground_truth.csv"))
    ap.add_argument("--config", type=Path, default=Path(__file__).with_name("config.yaml"))
    ap.add_argument("--photos-dir", type=Path, help="Override paths.photos_dir from config")
    ap.add_argument("--worst", type=int, default=10, help="How many worst misses to list")
    ap.add_argument("--out", type=Path, help="Report file (a bare name is saved in reports/)")
    args = ap.parse_args()

    cfg = load_config(args.config)
    if args.photos_dir:
        cfg["paths"]["photos_dir"] = args.photos_dir.resolve()
    tol = cfg["checks"]["headcount"]["tolerance"]
    reports_dir = cfg["paths"]["reports_dir"]
    out = args.out or Path(f"headcount_eval_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if out.parent == Path("."):
        out = reports_dir / out
    annotated_dir = reports_dir / "annotated" / out.stem

    rows, problems = read_ground_truth(args.ground_truth)
    for p in problems:
        print("Skipped " + p)

    load_start = time.perf_counter()
    reader = StampReader(cfg)
    detector = HeadcountDetector(cfg, cfg["paths"]["models_dir"])
    load_seconds = time.perf_counter() - load_start

    run_start = time.perf_counter()
    for i, row in enumerate(rows, start=1):
        path = Path(row.photo_file)
        path = path if path.is_absolute() else cfg["paths"]["photos_dir"] / path
        if not path.is_file():
            row.error = f"File not found: {path}"
            print(f"[{i}/{len(rows)}] {row.photo_file}  NOT FOUND")
            continue
        t0 = time.perf_counter()
        img = open_photo(path)
        exclude = detector.exclude_rects(img.size, reader.read(img).box)  # OCR only to locate the stamp
        hc = detector.count(img, exclude)
        row.faces, row.persons, row.combined = hc.face_count, hc.body_count, hc.combined_count
        err = row.combined - row.true_count
        row.annotated = annotated_dir / f"{path.stem}_annotated.jpg"
        detector.annotate(img, hc, exclude,
                          f"{row.photo_file} | true {row.true_count} | counted {row.combined} "
                          f"(faces {row.faces}, persons {row.persons}) | error {err:+d}", row.annotated)
        row.seconds = round(time.perf_counter() - t0, 2)
        print(f"[{i}/{len(rows)}] {row.photo_file}  true {row.true_count}  counted {row.combined}  "
              f"error {err:+d}  {row.seconds:.1f}s")
    run_seconds = time.perf_counter() - run_start

    done = [r for r in rows if r.combined is not None]
    per_method = {name: metrics([getattr(r, attr) - r.true_count for r in done], tol)
                  for name, attr in (("Combined (used by checker)", "combined"),
                                     ("Face detector only", "faces"), ("Person detector only", "persons"))}
    times = [r.seconds for r in done]
    avg = statistics.mean(times) if times else 0
    timing = [("Photos timed", len(times)),
              ("Model loading, once per run (s)", round(load_seconds, 1)),
              ("Total for photos (s)", round(run_seconds, 1)),
              ("Average per photo (s)", round(avg, 2)),
              ("Median per photo (s)", round(statistics.median(times), 2) if times else None),
              ("Slowest photo (s)", max(times) if times else None),
              ("Projected 1,000 photos, headcount + OCR (minutes)", round((load_seconds + 1000 * avg) / 60, 1))]
    worst = sorted(done, key=lambda r: abs(r.combined - r.true_count), reverse=True)[:args.worst]

    # ---------------------------------------------------------------- report
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Measure"] + list(per_method))
    for key in (next(iter(per_method.values())) or {}):
        ws.append([key] + [m.get(key) for m in per_method.values()])
    ws.append([])
    ws.append(["Timing (this computer)", "Value"])
    for k, v in timing:
        ws.append([k, v])
    ws.append([])
    ws.append(["Ground truth file", str(args.ground_truth.resolve())])
    ws.append(["Run at", datetime.now().strftime("%d/%m/%Y %H:%M")])
    if problems or any(r.error for r in rows):
        ws.append(["Skipped", "; ".join(problems + [f"{r.photo_file}: {r.error}" for r in rows if r.error])])
    for col, width in zip("ABCD", (48, 26, 22, 22)):
        ws.column_dimensions[col].width = width
    for cell in ws[1]:
        cell.font = Font(bold=True)

    def add_rows(sheet, items):
        head = ["Photo", "True count", "Counted (combined)", "Error", "Face count", "Person count",
                "Seconds", "Annotated image", "Notes"]
        sheet.append(head)
        for r in items:
            sheet.append([r.photo_file, r.true_count, r.combined,
                          r.combined - r.true_count if r.combined is not None else None,
                          r.faces, r.persons, r.seconds, r.annotated.name if r.annotated else r.error, r.notes])
            if r.annotated:
                cell = sheet.cell(sheet.max_row, head.index("Annotated image") + 1)
                cell.hyperlink = str(r.annotated)
                cell.font = Font(color="0563C1", underline="single")
        _style(sheet, {"Photo": 38, "Annotated image": 40, "Notes": 50})

    add_rows(wb.create_sheet("Worst misses"), worst)
    add_rows(wb.create_sheet("All photos"), rows)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    # ---------------------------------------------------------------- console
    print()
    for name, m in per_method.items():
        if m:
            print(f"{name}: " + ", ".join(f"{k} {v}" for k, v in m.items()))
    print()
    for k, v in timing:
        print(f"  {k}: {v}")
    print("\nWorst misses:")
    for r in worst:
        print(f"  {r.combined - r.true_count:+d}  {r.photo_file} (true {r.true_count}, counted {r.combined})  {r.annotated}")
    print(f"\nReport written to {out}")


if __name__ == "__main__":
    main()
