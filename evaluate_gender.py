"""Measure the male / female split against reference counts from an Excel sheet.

    python evaluate_gender.py --excel "real data/Partial Data worksheet.xlsx" --photos-dir "real data" ^
        --file-column "Photo URL" --male-column "Male Participants" --female-column "Female Participants" ^
        --review-csv work/gender_review.csv

For each photo it runs the normal headcount (config.yaml), splits the counted people
into male / female / unknown, and compares with the sheet. The review CSV keeps
any verified_male / verified_female values a reviewer has typed in; with those
filled, the summary also scores against them; --summary-only re-scores from
the CSV without running the models. Console output: file names and counts only.
"""
import argparse
import csv
import shutil
import statistics
import sys
import time
from pathlib import Path

import openpyxl

from check_photos import StampReader, count_agrees, load_config, open_photo
from headcount import HeadcountDetector

FIELDS = ["photo", "excel_male", "excel_female", "model_male", "model_female", "model_unknown",
          "model_total", "unknown_no_face", "unknown_small_face", "unknown_low_conf", "male_diff", "female_diff", "annotated_image", "verified_male", "verified_female"]


def read_excel(path: Path, file_col: str, male_col: str, female_col: str, sheet: str | None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h or "").strip().lower() for h in rows[0]]

    def find(text):  # "Male" must not match "Female": prefer columns that start with the text
        t = text.lower()
        hits = [i for i, h in enumerate(header) if h.startswith(t)] or [i for i, h in enumerate(header) if t in h]
        if len(hits) != 1:
            sys.exit(f"Column matching '{text}': found {len(hits)}; be more specific.")
        return hits[0]

    fi, mi, wi = find(file_col), find(male_col), find(female_col)
    out = []
    for r in rows[1:]:
        name = str(r[fi] or "").strip()
        if name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and isinstance(r[mi], (int, float)) \
                and isinstance(r[wi], (int, float)):
            out.append((name, int(r[mi]), int(r[wi])))
    return out


def read_verified(path: Path) -> dict[str, tuple[str, str]]:
    if not path or not path.is_file():
        return {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        return {r["photo"]: (r.get("verified_male", ""), r.get("verified_female", "")) for r in csv.DictReader(f)}


def as_int(v: str) -> int | None:
    v = (v or "").strip()
    return int(v) if v.isdigit() else None


def summarise(label: str, pairs: list[tuple[int, int, int, int, int]], cfg: dict) -> None:
    """pairs: (ref_male, ref_female, model_male, model_female, model_unknown)."""
    if not pairs:
        return
    n = len(pairs)
    both = sum(count_agrees(mm, rm, rm, cfg) and count_agrees(mf, rf, rf, cfg) for rm, rf, mm, mf, _ in pairs)
    md = [mm - rm for rm, rf, mm, mf, _ in pairs]
    fd = [mf - rf for rm, rf, mm, mf, _ in pairs]
    shares = [(mf / (mm + mf), rf / (rm + rf)) for rm, rf, mm, mf, _ in pairs if mm + mf and rm + rf]
    share_gap = statistics.mean(abs(a - b) for a, b in shares) if shares else None
    unknown = sum(u for *_, u in pairs)
    counted = sum(mm + mf + u for _, _, mm, mf, u in pairs)
    tol = cfg["checks"]["headcount"]["tolerance"]
    print(f"\n{label} ({n} photos, tolerance ±{tol}):")
    print(f"  male AND female both within tolerance: {both}/{n}")
    print(f"  male:   within {sum(count_agrees(mm, rm, rm, cfg) for rm, rf, mm, mf, _ in pairs)}/{n} | "
          f"average gap {statistics.mean(map(abs, md)):.1f} | bias {statistics.mean(md):+.1f}")
    print(f"  female: within {sum(count_agrees(mf, rf, rf, cfg) for rm, rf, mm, mf, _ in pairs)}/{n} | "
          f"average gap {statistics.mean(map(abs, fd)):.1f} | bias {statistics.mean(fd):+.1f}")
    if share_gap is not None:
        print(f"  female share (of people with a known gender) vs reference: average gap {100 * share_gap:.1f} points")
    print(f"  unknown: {unknown} of {counted} counted people ({100 * unknown / max(1, counted):.0f}%)")


def report(out: list[dict], cfg: dict) -> None:
    if out and "unknown_no_face" in out[0]:
        print("Unknown because: " + ", ".join(f"{k.replace('unknown_', '').replace('_', ' ')} {sum(int(r[k]) for r in out)}"
                                         for k in ("unknown_no_face", "unknown_small_face", "unknown_low_conf")))
    summarise("Model vs Excel", [(r["excel_male"], r["excel_female"], r["model_male"], r["model_female"],
                                  r["model_unknown"]) for r in out], cfg)
    ver = [(as_int(r["verified_male"]), as_int(r["verified_female"]), r) for r in out]
    summarise("Model vs verified", [(vm, vf, r["model_male"], r["model_female"], r["model_unknown"])
                                    for vm, vf, r in ver if vm is not None and vf is not None], cfg)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--excel", type=Path)
    ap.add_argument("--sheet")
    ap.add_argument("--file-column")
    ap.add_argument("--male-column")
    ap.add_argument("--female-column")
    ap.add_argument("--summary-only", action="store_true", help="Re-score the review CSV; don't run the models")
    ap.add_argument("--photos-dir", type=Path)
    ap.add_argument("--review-csv", type=Path, default=Path("work/gender_review.csv"))
    ap.add_argument("--config", type=Path, default=Path(__file__).with_name("config.yaml"))
    args = ap.parse_args()

    cfg = load_config(args.config)
    if not (cfg["checks"]["headcount"].get("gender") or {}).get("enabled"):
        sys.exit("checks.headcount.gender.enabled is false in config.yaml")
    if args.summary_only:
        with open(args.review_csv, newline="", encoding="utf-8-sig") as f:
            out = [{k: (int(v) if v and k not in ("photo", "annotated_image", "verified_male", "verified_female") else v)
                    for k, v in r.items()} for r in csv.DictReader(f)]
        report(out, cfg)
        return
    if not (args.excel and args.file_column and args.male_column and args.female_column):
        sys.exit("Give --excel, --file-column, --male-column and --female-column (or --summary-only).")
    photos_dir = args.photos_dir.resolve() if args.photos_dir else cfg["paths"]["photos_dir"]
    rows = read_excel(args.excel, args.file_column, args.male_column, args.female_column, args.sheet)
    verified = read_verified(args.review_csv)
    reader = StampReader(cfg)
    det = HeadcountDetector(cfg, cfg["paths"]["models_dir"])
    ann_dir = cfg["paths"]["reports_dir"] / "annotated" / "gender_eval"

    out, t_all = [], time.perf_counter()
    for i, (name, rm, rf) in enumerate(rows, start=1):
        path = photos_dir / name
        if not path.is_file():
            print(f"[{i}/{len(rows)}] {name}  NOT FOUND")
            continue
        img = open_photo(path)
        st = reader.read(img)
        hc, exclude, img, _ = det.count_photo(img, st.box, st.status != "not found")
        mm, mf, mu = hc.gender_count("male"), hc.gender_count("female"), hc.gender_count("unknown")
        annotated = ann_dir / f"{path.stem}_annotated.jpg"
        det.annotate(img, hc, exclude, f"{name} | Excel male {rm}, female {rf} | model male {mm}, female {mf}, "
                     f"unknown {mu} (total {hc.combined_count})", annotated)
        vm, vf = verified.get(name, ("", ""))
        out.append(dict(photo=name, excel_male=rm, excel_female=rf, model_male=mm, model_female=mf,
                        model_unknown=mu, model_total=hc.combined_count,
                        unknown_no_face=sum(p.gender_reason == "no face" for p in hc.people),
                        unknown_small_face=sum(p.gender_reason == "face too small" for p in hc.people),
                        unknown_low_conf=sum(p.gender_reason == "low confidence" for p in hc.people), male_diff=mm - rm, female_diff=mf - rf,
                        annotated_image=str(annotated), verified_male=vm, verified_female=vf))
        print(f"[{i}/{len(rows)}] {name}  Excel M {rm} F {rf} | model M {mm} F {mf} ? {mu}")

    if args.review_csv.is_file():  # never lose a reviewer's entries
        shutil.copy2(args.review_csv, args.review_csv.with_suffix(".backup.csv"))
    args.review_csv.parent.mkdir(parents=True, exist_ok=True)
    with open(args.review_csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        w.writerows(out)

    report(out, cfg)
    print(f"\n{len(out)} photos in {time.perf_counter() - t_all:.0f} s | review: {args.review_csv} | "
          f"images: {ann_dir.relative_to(cfg['paths']['reports_dir'].parent)}")


if __name__ == "__main__":
    main()
