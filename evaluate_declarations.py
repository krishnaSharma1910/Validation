"""Accuracy of the declaration reader against a small hand-checked reference.

1. Make a blank sheet for the reviewer (form #, row and page only: values are left
   blank on purpose, so the reviewer types what the form says without being led
   by the OCR):

     python evaluate_declarations.py --make-template --report reports/declarations/<report>.xlsx --forms 1 3 5

   writes work/declaration_reference.csv with columns
     form, form_row, page, handwritten, name, scheme, dob, phone
   The reviewer fills name/scheme/dob/phone exactly as printed or written on the
   form, and handwritten = yes/no. Leave a value blank if the form has none;
   write ? if it is illegible to a person too (that cell is then not scored).

2. Score it:

     python evaluate_declarations.py --report reports/declarations/<report>.xlsx \
         --reference work/declaration_reference.csv

Per-field accuracy (name, scheme, DOB, phone), split by printed vs handwritten
rows. Name is scored twice: exact (after lower-casing and spacing) and "usable"
(similar enough to pass the checker's name_pass threshold). Thresholds are NOT
tuned here; the numbers are reported as they come. The console shows counts and
percentages only; per-cell detail goes to work/declaration_accuracy_detail.csv
(gitignored).
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl

import check_declarations as cd

ROOT = Path(__file__).resolve().parent
FIELDS = ("name", "scheme", "dob", "phone")


def read_form_rows(report: Path) -> dict[tuple[int, int], dict]:
    """(form #, form row) -> {page, name, scheme, dob, phone} from the report."""
    wb = openpyxl.load_workbook(report, read_only=True)
    ws = wb["Form rows (as read)"]
    rows = ws.iter_rows(values_only=True)
    header = [str(h) for h in next(rows)]
    ix = {h: i for i, h in enumerate(header)}
    out = {}
    for r in rows:
        if r[ix["Form #"]] is None:
            continue
        out[(int(r[ix["Form #"]]), int(r[ix["Form row"]]))] = {
            "page": r[ix["Page"]], **{f: str(r[ix[f]] or "") for f in FIELDS if f in ix}}
    wb.close()
    return out


def make_template(form_rows: dict, forms: list[int], out: Path) -> int:
    out.parent.mkdir(parents=True, exist_ok=True)
    n = 0
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["form", "form_row", "page", "handwritten", *FIELDS])
        for (f, r), v in sorted(form_rows.items()):
            if f in forms:
                w.writerow([f, r, v["page"], "", "", "", "", ""])
                n += 1
    return n


def same(field: str, got: str, want: str, mcfg: dict) -> bool:
    if field == "phone":
        return cd.digits(got)[-10:] == cd.digits(want)[-10:] and bool(cd.digits(want))
    if field == "dob":
        a = cd.parse_date_text(got, mcfg["dob_formats"])[0]
        b = cd.parse_date_text(want, mcfg["dob_formats"])[0]
        return a is not None and a == b
    norm = lambda s: re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", s.lower())).strip()  # noqa
    return norm(got) == norm(want)


def score(form_rows: dict, reference: Path, mcfg: dict, detail: Path):
    """{group: {field: [correct, scored]}} for group in printed / handwritten / all,
    plus the name 'usable' rate."""
    tally = defaultdict(lambda: defaultdict(lambda: [0, 0]))
    detail.parent.mkdir(parents=True, exist_ok=True)
    with open(reference, newline="", encoding="utf-8-sig") as fh, \
            open(detail, "w", newline="", encoding="utf-8-sig") as dh:
        dw = csv.writer(dh)
        dw.writerow(["form", "form_row", "handwritten", "field", "reference", "read", "correct"])
        for r in csv.DictReader(fh):
            key = (int(r["form"]), int(r["form_row"]))
            got = form_rows.get(key, {})
            hw = (r.get("handwritten") or "").strip().lower()
            group = "handwritten" if hw in ("yes", "y", "1", "true") else "printed"
            for f in FIELDS:
                want = (r.get(f) or "").strip()
                if want == "?" or (not want and not got.get(f)):
                    continue                       # illegible, or absent on both sides
                ok = same(f, got.get(f, ""), want, mcfg) if want else False
                for g in (group, "all"):
                    tally[g][f][0] += ok
                    tally[g][f][1] += 1
                if f == "name" and want:
                    s = cd.name_similarity(cd.norm_name(want, mcfg),
                                           cd.norm_name(got.get("name", ""), mcfg))[0]
                    for g in (group, "all"):
                        tally[g]["name (usable)"][0] += s >= mcfg["name_pass"]
                        tally[g]["name (usable)"][1] += 1
                dw.writerow([*key, group, f, want, got.get(f, ""), "yes" if ok else "no"])
    return tally


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--config", type=Path, default=ROOT / "config.yaml")
    ap.add_argument("--report", type=Path, required=True)
    ap.add_argument("--reference", type=Path, default=ROOT / "work/declaration_reference.csv")
    ap.add_argument("--make-template", action="store_true")
    ap.add_argument("--forms", type=int, nargs="+", help="form numbers for the template")
    args = ap.parse_args(argv)
    mcfg = cd.load_config(args.config)["declaration_check"]["matching"]
    form_rows = read_form_rows(args.report)
    if args.make_template:
        if not args.forms:
            ap.error("--make-template needs --forms")
        if args.reference.exists():
            raise SystemExit(f"{args.reference.name} exists already; not overwriting it.")
        n = make_template(form_rows, args.forms, args.reference)
        print(f"Template with {n} rows written to {args.reference.as_posix()}")
        return 0
    tally = score(form_rows, args.reference, mcfg,
                  ROOT / "work/declaration_accuracy_detail.csv")
    for group in ("printed", "handwritten", "all"):
        if group not in tally:
            continue
        parts = [f"{f} {c}/{n} ({100 * c / n:.0f}%)" for f, (c, n) in tally[group].items() if n]
        print(f"{group}: " + "; ".join(parts))
    print("Detail: work/declaration_accuracy_detail.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
