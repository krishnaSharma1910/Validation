"""Read a document into its schema and check the values (panchayat beneficiary report).

    python check_documents.py samples/Panchayat_12_Dupatiya.pdf
    python check_documents.py report.pdf --reference work/documents/reference.csv

Engine: config.yaml documents.engine (local | sarvam). Values are never corrected:
the report shows each value exactly as read, with a normalised form beside it
for information, and FLAGs anything doubtful for a person to review.

Outputs: Excel report in documents.reports_dir; extracted rows as CSV in
documents.rows_dir (both gitignored: they hold names and phone numbers).
The console shows counts only.
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
import time
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from check_photos import FILLS, FLAG, PASS, SEVERITY, load_config
from doc_extract import Cell, Extraction, get_engine

MONTHS = {m.lower(): i for i, m in enumerate(
    ["January", "February", "March", "April", "May", "June", "July", "August",
     "September", "October", "November", "December"], start=1)}


def month_number(text: str) -> int | None:
    """'June', 'Jun', 'jun.' -> 6. No guessing beyond a month name or its first three letters."""
    t = re.sub(r"[^a-z]", "", (text or "").lower())
    if len(t) < 3:
        return None
    for name, n in MONTHS.items():
        if name.startswith(t):  # full name or an abbreviation of it
            return n
    return None


@dataclass
class Finding:
    row: int | None  # 1-based position in the extracted table; None = whole document
    field: str
    check: str
    status: str
    reason: str


def normalise_phone(text: str) -> str:
    return re.sub(r"[\s\-]", "", text or "")


def parse_date(text: str, formats: list[str]) -> date | None:
    t = re.sub(r"\s+", " ", (text or "").strip())
    for f in formats:
        try:
            return datetime.strptime(t, f).date()
        except ValueError:
            pass
    return None


def report_months(text: str | None) -> tuple[int, int] | None:
    m = re.match(r"\s*([A-Za-z]+)\s+(?:to|lo|t0)\s+([A-Za-z]+)", text or "", re.I)  # "lo": common OCR misread of "to"
    if not m:
        return None
    a, b = month_number(m.group(1)), month_number(m.group(2))
    return (a, b) if a and b else None


def in_period(month: int, period: tuple[int, int]) -> bool:
    a, b = period
    return a <= month <= b if a <= b else (month >= a or month <= b)  # e.g. Dec to Feb


def check_panchayat(ex: Extraction, schema: dict, cfg: dict) -> tuple[list[Finding], dict]:
    """All checks. Returns findings plus normalised values per row (for the report only)."""
    ch = cfg["documents"]["checks"]
    out: list[Finding] = []
    norm: dict[int, dict[str, str]] = {}
    rows = ex.rows
    cols = list(schema["table"]["columns"])

    def add(row, fld, check, reason):
        out.append(Finding(row, fld, check, ch[check]["status"], reason))

    # Whole document
    for name in schema.get("fields", {}):
        if not ex.fields.get(name) or not ex.fields[name].text:
            if name != "period":  # a missing period is handled by the period check
                add(None, name, "missing_value", f"{name.replace('_', ' ')} not found")
    stated = ex.fields.get("stated_total")
    if stated and stated.text.isdigit():
        if int(stated.text) != len(rows):
            add(None, "rows", "row_count", f"{len(rows)} rows read, document states {stated.text}")
    else:
        add(None, "rows", "row_count", f"{len(rows)} rows read; stated total not readable")
    thr = ch["low_confidence"]["threshold"]
    for name, c in ex.fields.items():
        if c.confidence is not None and c.confidence < thr:
            add(None, name, "low_confidence", f"low confidence ({c.confidence:.2f}) on {name.replace('_', ' ')}")

    # Serial numbers: 1..N in order, no repeats
    serials: list[int | None] = []
    for i, r in enumerate(rows, start=1):
        t = (r.get("serial") or Cell("")).text.strip()
        serials.append(int(t) if t.isdigit() else None)
        if t and not t.isdigit():
            add(i, "serial", "serial", "serial number is not a number")
    seen = Counter(s for s in serials if s is not None)
    for i, s in enumerate(serials, start=1):
        if s is not None and seen[s] > 1:
            add(i, "serial", "serial", f"serial {s} appears {seen[s]} times")
    prev = None
    for i, s in enumerate(serials, start=1):
        if s is None:
            continue
        if prev is not None and s <= prev:
            add(i, "serial", "serial", f"serial {s} comes after {prev}")
        prev = s
    known = [s for s in serials if s is not None]
    if known:
        missing = sorted(set(range(1, max(known) + 1)) - set(known))
        if missing:
            add(None, "serial", "serial", f"{len(missing)} serial number(s) missing from 1..{max(known)}: "
                + ", ".join(map(str, missing[:20])) + (" ..." if len(missing) > 20 else ""))

    # Report period: printed in the title/footer, else from config
    period_text = ex.fields["period"].text if ex.fields.get("period") else None
    source = "printed"
    if not report_months(period_text):
        period_text, source = ch["report_period"].get("period_if_missing"), "configured"
    period = report_months(period_text)
    if not period:
        add(None, "period", "report_period", "report period not printed and not configured: period check not run")

    # Per row
    phones = Counter()
    years = Counter()
    dates: dict[int, date] = {}
    for i, r in enumerate(rows, start=1):
        norm[i] = {}
        for c in cols:
            cell = r.get(c)
            if not cell or not cell.text:
                add(i, c, "missing_value", f"{c.replace('_', ' ')} empty or not read")
            elif cell.confidence is not None and cell.confidence < thr:
                add(i, c, "low_confidence", f"low confidence ({cell.confidence:.2f}) on {c.replace('_', ' ')}")
        m = r.get("month")
        row_month = month_number(m.text) if m and m.text else None
        if m and m.text and row_month is None:
            add(i, "month", "month", "reporting month is not a month name")
        p = r.get("phone")
        if p and p.text:
            n = normalise_phone(p.text)
            norm[i]["phone"] = n
            if not re.fullmatch(ch["phone"]["pattern"], n):
                why = ("not all digits" if not n.isdigit() else
                       f"{len(n)} digits, expected 10" if len(n) != 10 else "does not start with 6-9")
                add(i, "phone", "phone", f"phone invalid: {why}")
            else:
                phones[n] += 1
        d = r.get("date")
        if d and d.text:
            parsed = parse_date(d.text, ch["date"]["formats"])
            if parsed is None:
                add(i, "date", "date", "date not a valid date in any accepted format")
            else:
                norm[i]["date"] = parsed.isoformat()
                dates[i] = parsed
                years[parsed.year] += 1
                if row_month and parsed.month != row_month:
                    add(i, "date", "date_month", f"date is in month {parsed.month}, reporting month is {row_month}")
                if period and not in_period(parsed.month, period):
                    add(i, "date", "report_period", f"date outside the {source} report period ({period_text})")

    # Dates in a year other than the report's usual year are outside its period too.
    if period and years:
        main_year = years.most_common(1)[0][0]
        for i, dt in dates.items():
            if dt.year != main_year and in_period(dt.month, period):
                add(i, "date", "report_period", f"date year {dt.year} differs from the report's {main_year}")

    limit = ch["phone_reuse"]["max_uses"]
    for i, r in enumerate(rows, start=1):
        n = norm[i].get("phone")
        if n and phones[n] > limit:
            add(i, "phone", "phone_reuse", f"phone used on {phones[n]} rows (limit {limit})")
    return out, norm


# ---------------------------------------------------------------- report

def row_status(findings: list[Finding]) -> str:
    return max((f.status for f in findings), key=lambda s: SEVERITY[s], default=PASS)


def write_rows_csv(ex: Extraction, schema: dict, norm: dict, findings: list[Finding], path: Path) -> None:
    cols = list(schema["table"]["columns"])
    by_row: dict[int, list[Finding]] = {}
    for f in findings:
        if f.row:
            by_row.setdefault(f.row, []).append(f)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["row", "page", *cols, "phone_normalised", "date_normalised", "lowest_confidence", "status", "reasons"])
        for i, r in enumerate(ex.rows, start=1):
            confs = [c.confidence for c in r.values() if c.confidence is not None]
            fs = by_row.get(i, [])
            w.writerow([i, next((c.page for c in r.values() if c.page), ""),
                        *[(r[c].text if c in r else "") for c in cols],
                        norm[i].get("phone", ""), norm[i].get("date", ""),
                        round(min(confs), 3) if confs else "", row_status(fs), "; ".join(f.reason for f in fs)])


def _style(ws, widths: dict[int, int]):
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


def write_report(doc: Path, ex: Extraction, schema: dict, norm: dict, findings: list[Finding],
                 summary: list[tuple[str, object]], out: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Item", "Value"])
    for k, v in summary:
        ws.append([k, v])
    _style(ws, {1: 34, 2: 70})

    cols = list(schema["table"]["columns"])
    by_row: dict[int, list[Finding]] = {}
    for f in findings:
        if f.row:
            by_row.setdefault(f.row, []).append(f)
    ws = wb.create_sheet("Rows")
    ws.append(["Row", "Page", *[c.replace("_", " ") for c in cols], "Phone (normalised)",
               "Date (normalised)", "Lowest OCR confidence", "Status", "Reasons"])
    for i, r in enumerate(ex.rows, start=1):
        confs = [c.confidence for c in r.values() if c.confidence is not None]
        fs = by_row.get(i, [])
        ws.append([i, next((c.page for c in r.values() if c.page), None),
                   *[(r[c].text if c in r else "") for c in cols],
                   norm[i].get("phone", ""), norm[i].get("date", ""),
                   round(min(confs), 3) if confs else None, row_status(fs),
                   "\n".join(f.reason for f in fs)])
    _style(ws, {1: 6, 2: 6, **{3 + k: 16 for k in range(len(cols))}, 3 + len(cols): 16,
                4 + len(cols): 14, 5 + len(cols): 12, 6 + len(cols): 9, 7 + len(cols): 50})

    ws = wb.create_sheet("Checks")
    ws.append(["Row", "Field", "Check", "Status", "Reason"])
    for f in sorted(findings, key=lambda f: (f.row or 0, f.check)):
        ws.append([f.row if f.row else "document", f.field, f.check, f.status, f.reason])
    _style(ws, {1: 10, 2: 16, 3: 16, 4: 9, 5: 70})
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


# ---------------------------------------------------------------- accuracy vs a reference

def _same(a: str, b: str) -> bool:
    return re.sub(r"\s+", " ", (a or "").strip()) == re.sub(r"\s+", " ", (b or "").strip())


def error_kind(got: str, want: str) -> str:
    g, w = (got or "").strip(), (want or "").strip()
    if not g:
        return "missed (empty)"
    gd, wd = re.sub(r"\D", "", g), re.sub(r"\D", "", w)
    if re.fullmatch(r"[\d\s\-/.]+", w):  # numbers, phones, dates
        if len(gd) != len(wd):
            return "digit dropped / extra"
        if gd != wd:
            return "digit misread"
        return "punctuation / spacing"
    if g.lower() == w.lower():
        return "upper/lower case"
    if w in g and len(g) > len(w):
        return "extra text (merged from another column/row)"
    return "letter misread"


def compare_reference(ex: Extraction, schema: dict, ref_path: Path, detail_out: Path) -> tuple[dict, Counter, int, int]:
    """Per-column share of cells exactly right. Rows are paired by serial number
    where it was read, the rest in order."""
    cols = list(schema["table"]["columns"])
    with open(ref_path, newline="", encoding="utf-8-sig") as f:
        ref = list(csv.DictReader(f))
    ref_by_serial = {r["serial"].strip(): r for r in ref}
    pairs: list[tuple[dict | None, dict | None]] = []
    used = set()
    leftover = []
    for r in ex.rows:
        s = (r.get("serial") or Cell("")).text.strip()
        if s in ref_by_serial and s not in used:
            used.add(s)
            pairs.append((r, ref_by_serial[s]))
        else:
            leftover.append(r)
    rest = [r for r in ref if r["serial"].strip() not in used]
    for k in range(max(len(leftover), len(rest))):
        pairs.append((leftover[k] if k < len(leftover) else None, rest[k] if k < len(rest) else None))
    right = Counter()
    kinds = Counter()
    detail = []
    for got, want in pairs:
        if want is None:
            kinds["extra row (not in reference)"] += 1
            continue
        if got is None:
            kinds["row missed entirely"] += 1
        for c in cols:
            g = got[c].text if got and c in got else ""
            if _same(g, want[c]):
                right[c] += 1
            elif got is not None:
                k = error_kind(g, want[c])
                kinds[k] += 1
                detail.append([want["serial"], c, k, g, want[c]])
    detail_out.parent.mkdir(parents=True, exist_ok=True)
    with open(detail_out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["reference_serial", "column", "error_kind", "read", "reference"])
        w.writerows(detail)
    acc = {c: right[c] / len(ref) for c in cols}
    return acc, kinds, len(ref), sum(1 for g, w in pairs if g is not None and w is not None)


# ---------------------------------------------------------------- main

def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("document", type=Path)
    ap.add_argument("--schema", default="panchayat_report")
    ap.add_argument("--config", type=Path, default=Path(__file__).with_name("config.yaml"))
    ap.add_argument("--reference", type=Path, help="CSV of correct values: per-column accuracy of the engine")
    args = ap.parse_args()

    cfg = load_config(args.config)
    base = args.config.resolve().parent
    dcfg = cfg["documents"]
    schema = dcfg["schemas"][args.schema]
    if not args.document.is_file():
        sys.exit(f"Not found: {args.document.name}")

    engine = get_engine(cfg)
    t0 = time.perf_counter()
    ex = engine.extract(args.document, schema)
    secs = time.perf_counter() - t0
    findings, norm = check_panchayat(ex, schema, cfg)

    stem = args.document.stem
    rows_csv = base / dcfg["rows_dir"] / f"{stem}_rows.csv"
    report = base / dcfg["reports_dir"] / f"{stem}.xlsx"
    write_rows_csv(ex, schema, norm, findings, rows_csv)

    stated = ex.fields.get("stated_total")
    by_check = Counter(f.check for f in findings)
    row_findings: dict[int, list[Finding]] = {}
    for f in findings:
        if f.row:
            row_findings.setdefault(f.row, []).append(f)
    statuses = Counter(row_status(row_findings.get(i, [])) for i in range(1, len(ex.rows) + 1))
    overall = row_status(findings)
    summary = [
        ("Document", args.document.name),
        ("Engine", ex.engine),
        ("Pages", ex.pages),
        ("Overall", overall),
        ("Rows read", len(ex.rows)),
        ("Stated total", stated.text if stated else "not found"),
        ("Rows PASS / FLAG / FAIL", f"{statuses[PASS]} / {statuses[FLAG]} / {statuses['FAIL']}"),
        *[(f"Findings: {k}", v) for k, v in sorted(by_check.items())],
        ("Document-level findings", "\n".join(f.reason for f in findings if f.row is None) or "none"),
        ("Engine notes", "\n".join(ex.notes) or "none"),
        ("Seconds", round(secs, 1)),
    ]
    write_report(args.document, ex, schema, norm, findings, summary, report)

    print(f"{args.document.name}: engine {ex.engine}, {ex.pages} pages, {secs:.1f} s")
    print(f"  rows read {len(ex.rows)} | stated total {stated.text if stated else 'not found'} | overall {overall}")
    print(f"  rows PASS {statuses[PASS]} | FLAG {statuses[FLAG]} | FAIL {statuses['FAIL']}")
    print("  findings by check: " + (", ".join(f"{k} {v}" for k, v in sorted(by_check.items())) or "none"))
    print(f"  fields found: {', '.join(k for k, c in ex.fields.items() if c.text) or 'none'}")
    for n in ex.notes:
        print(f"  note: {n}")
    print(f"  report: {report.relative_to(base)} | rows: {rows_csv.relative_to(base)}")

    if args.reference:
        detail = base / dcfg["rows_dir"] / f"{stem}_accuracy_detail.csv"
        acc, kinds, n_ref, n_paired = compare_reference(ex, schema, args.reference, detail)
        print(f"\nAccuracy vs reference ({n_ref} rows; {n_paired} paired):")
        for c, a in acc.items():
            print(f"  {c:<10} {100 * a:5.1f}% exactly right")
        print("  error kinds: " + (", ".join(f"{k} {v}" for k, v in kinds.most_common()) or "none"))
        print(f"  detail: {detail.relative_to(base)}")


if __name__ == "__main__":
    main()
