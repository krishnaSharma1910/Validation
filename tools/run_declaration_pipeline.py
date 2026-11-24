"""One command: download -> OCR -> extract -> match -> report for declaration forms.

    python tools/run_declaration_pipeline.py                      known workbooks, no login
    python tools/run_declaration_pipeline.py --limit 5            first 5 forms only
    python tools/run_declaration_pipeline.py --workbook "real data"   every workbook in a folder
    python tools/run_declaration_pipeline.py --login              use your Google login instead
    python tools/run_declaration_pipeline.py --clean              delete downloads + OCR cache afterwards

Steps:
  1. tools/download_declarations.py (the declaration-forms exceptions in CLAUDE.md):
     downloads the forms linked in the Declaration column (resume: files already on
     disk are skipped). Stops the whole pipeline if Google blocks downloads.
  2. check_declarations.py: OCR (cached), extraction, matching, Excel report.

The checker never downloads anything itself. The console shows counts only.
"""
from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import check_declarations as cd  # noqa: E402
import download_declarations as dd  # noqa: E402


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--config", type=Path, default=ROOT / "config.yaml")
    ap.add_argument("--workbook", type=Path, action="append", metavar="PATH",
                    help="workbook file or folder (repeatable); default: known workbooks")
    ap.add_argument("--login", action="store_true",
                    help="download with your Google login (default: no login, public files)")
    ap.add_argument("--limit", type=int, metavar="N",
                    help="download and check at most N forms (resume later)")
    ap.add_argument("--yes", action="store_true", help="continue if link counts differ")
    ap.add_argument("--no-cache", action="store_true", help="re-run OCR on every form")
    ap.add_argument("--clean", action="store_true",
                    help="after the report, delete the downloaded forms and the OCR cache")
    args = ap.parse_args(argv)

    dl = ["--config", str(args.config)]
    for w in args.workbook or []:
        dl += ["--workbook", str(w)]
    if not args.login:
        dl.append("--no-login")
    if args.limit:
        dl += ["--limit", str(args.limit)]
    if args.yes:
        dl.append("--yes")
    print("== 1/2 download")
    code = dd.run_main(dl)
    if code in (1, 3, 4):                   # count mismatch, crash, blocked
        print("Pipeline stopped after the download step.")
        return code
    print("== 2/2 check")
    ck = ["--config", str(args.config)]
    if args.limit:
        ck += ["--limit", str(args.limit)]
    if args.no_cache:
        ck.append("--no-cache")
    code = cd.main(ck)
    if args.clean and code == 0:
        cfg = cd.load_config(args.config)
        base = args.config.resolve().parent
        for d in (cfg["declarations"]["output_dir"], cfg["declaration_check"]["cache_dir"]):
            p = (base / d).resolve()
            if p.is_dir() and base.resolve() in p.parents:
                shutil.rmtree(p)
        print("Deleted the downloaded forms and the OCR cache (the report is kept).")
    return code


if __name__ == "__main__":
    sys.exit(main())
