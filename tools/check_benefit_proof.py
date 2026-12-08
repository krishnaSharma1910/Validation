"""Benefit Received Proof check (sample run).

Takes a random sample of the unique links in a partner workbook's "Benefit Received
Proof" column, downloads them by plain HTTPS from `benefit_proof.allowed_hosts` only
(no cookies, credentials or tokens; a login page or block is recorded as no_access and
left alone), reads each photo/PDF with local RapidOCR (cached), and checks every Excel
row that uses the link: mobile number first, then name, scheme and facilitator.

Console: counts only. Files go to gitignored folders (samples/, cache/, reports/).

    python tools/check_benefit_proof.py "real data/<workbook>.xlsx" --fraction 0.005
"""
from __future__ import annotations

import argparse
import hashlib
import json
import random
import re
import sys
import threading
import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import check_declarations as cd  # noqa: E402

OCR_VERSION = 1
FIELDS = {"name": ["Beneficiaries Name", "Beneficiary Name"],
          "mobile": ["Mobile Number", "Mobile No", "Phone"],
          "scheme": ["Scheme/Service Name"],
          "facilitator": ["Individual Facilitator", "Facilitator"]}
DRIVE_HOSTS = {"drive.google.com", "docs.google.com", "drive.usercontent.google.com"}
EXTS = (".jpg", ".png", ".pdf", ".webp", ".tif", ".gif", ".heic")
IMG_TYPES = {"image/jpeg": ".jpg", "image/jpg": ".jpg", "image/png": ".png",
             "application/pdf": ".pdf"}


def log(*a):
    print(*a, flush=True)


def key(url: str) -> str:
    return hashlib.sha1(url.encode()).hexdigest()[:16]


def digits10(v) -> str:
    d = re.sub(r"\D", "", str(v or ""))
    return d[-10:] if len(d) >= 10 else ""


# ---------------------------------------------------------------- workbook

def load_rows(path: Path, link_headers: list[str]):
    import openpyxl
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h or "").strip().lower() for h in next(it)]

    def col(names):
        for n in names:
            if n.lower() in head:
                return head.index(n.lower())
        return None

    lc = col(link_headers)
    if lc is None:
        sys.exit("Benefit Received Proof column not found")
    cols = {f: col(n) for f, n in FIELDS.items()}
    links: dict[str, list[dict]] = {}
    for i, r in enumerate(it, start=2):
        url = str(r[lc] or "").strip() if lc < len(r) else ""
        if not url.lower().startswith("http"):
            continue
        row = {"excel_row": i}
        for f, c in cols.items():
            row[f] = str(r[c] or "").strip() if c is not None and c < len(r) else ""
        links.setdefault(url, []).append(row)
    return links, {f: c is not None for f, c in cols.items()}


# ---------------------------------------------------------------- download

def download(url: str, dest_dir: Path, hosts: set[str], max_bytes: int) -> tuple[str, Path | None]:
    """(status, file). Plain HTTPS, no cookies; every redirect hop must be an allowed host."""
    import requests
    for ext in EXTS:
        p = dest_dir / (key(url) + ext)
        if p.exists() and p.stat().st_size:
            return "cached", p
    if (urlparse(url).hostname or "").lower() in DRIVE_HOSTS:
        return _drive_download(url, dest_dir, hosts, max_bytes)
    cur = url
    try:
        for _ in range(5):
            u = urlparse(cur)
            if u.scheme != "https" or (u.hostname or "").lower() not in hosts:
                return "host_not_allowed", None
            r = requests.get(cur, timeout=60, allow_redirects=False, stream=True,
                             headers={"User-Agent": "evidence-checker"})
            if r.is_redirect:
                cur = urljoin(cur, r.headers.get("Location", ""))
                r.close()
                continue
            if r.status_code in (401, 403):
                return "no_access", None
            if r.status_code != 200:
                return f"http_{r.status_code}", None
            ctype = r.headers.get("Content-Type", "").split(";")[0].strip().lower()
            ext = IMG_TYPES.get(ctype) or next(
                (e for e in (".jpg", ".png", ".pdf") if u.path.lower().endswith(e)), None)
            if ext is None or ctype.startswith("text/"):
                return "no_access", None          # login page or other non-file answer
            data = b""
            for chunk in r.iter_content(65536):
                data += chunk
                if len(data) > max_bytes:
                    return "too_large", None
            p = dest_dir / (key(url) + (".jpg" if ext == ".jpeg" else ext))
            p.write_bytes(data)
            return "downloaded", p
        return "too_many_redirects", None
    except Exception as e:                        # noqa: BLE001
        return "error_" + type(e).__name__, None


_DRIVE = threading.local()


def _drive_download(url: str, dest_dir: Path, hosts: set[str], max_bytes: int) -> tuple[str, Path | None]:
    """Public Google Drive file, no login: the declaration downloader's PublicClient
    (no cookies, sign-in / access pages recorded as no_access, never worked around)."""
    sys.path.insert(0, str(ROOT / "tools"))
    import download_declarations as dd
    drive_hosts = hosts & DRIVE_HOSTS
    kind, fid = dd.parse_link(url, drive_hosts)
    if kind == "folder":
        return "folder_link", None
    if kind != "file":
        return "unrecognised_link", None
    if not hasattr(_DRIVE, "client"):
        _DRIVE.client = dd.PublicClient(drive_hosts)
    tmp = dest_dir / (key(url) + ".part")
    for attempt in range(4):
        try:
            _DRIVE.client.download(fid, {"public": True, "kind": dd.link_kind(url)}, tmp, max_bytes)
            break
        except dd.TooLarge:
            tmp.unlink(missing_ok=True)
            return "too_large", None
        except dd.PublicError as e:
            tmp.unlink(missing_ok=True)
            if e.kind == "retry" and attempt < 3:
                time.sleep(2 ** attempt * 5)
                continue
            return e.kind, None
        except Exception as e:                    # noqa: BLE001
            tmp.unlink(missing_ok=True)
            if attempt < 3:
                time.sleep(2 ** attempt * 2)
                continue
            return "error_" + type(e).__name__, None
    ext = dd.sniff_ext(tmp.read_bytes()[:16]) or "bin"
    p = dest_dir / f"{key(url)}.{ext}"
    tmp.replace(p)
    time.sleep(0.3)                               # be gentle with Google
    return "downloaded", p


# ---------------------------------------------------------------- OCR

def ocr_file(reader, path: Path, cache_dir: Path) -> list[dict]:
    cp = cache_dir / f"{path.stem}.v{OCR_VERSION}.json"
    if cp.exists():
        return json.loads(cp.read_text(encoding="utf-8"))
    from PIL import Image, ImageOps
    pages = []
    if path.suffix == ".pdf":
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(path))
        for i in range(min(len(doc), 5)):
            pages.append(doc[i].render(scale=reader.cfg["ocr"]["render_dpi"] / 72).to_pil())
    else:
        pages.append(ImageOps.exif_transpose(Image.open(path)).convert("RGB"))
    out = []
    for pg, img in enumerate(pages):
        _, ps = reader._ocr_page(img.convert("RGB"), "en")
        out += [{"p": pg, "t": p.text, "s": round(p.score, 3),
                 "x0": p.x0, "y0": p.y0, "x1": p.x1, "y1": p.y1} for p in ps]
    cp.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    return out


def lines_of(pieces: list[dict], min_conf: float) -> list[str]:
    """Group pieces into text lines by vertical position (left to right within a line)."""
    ps = sorted((p for p in pieces if p["s"] >= min_conf), key=lambda p: (p["p"], (p["y0"] + p["y1"]) / 2))
    lines, cur = [], []
    for p in ps:
        if cur and (p["p"] != cur[-1]["p"] or (p["y0"] + p["y1"]) / 2 - (cur[0]["y0"] + cur[0]["y1"]) / 2
                    > 0.6 * max(1, cur[0]["y1"] - cur[0]["y0"])):
            lines.append(cur)
            cur = []
        cur.append(p)
    if cur:
        lines.append(cur)
    return [" ".join(p["t"] for p in sorted(ln, key=lambda p: p["x0"])) for ln in lines]


# ---------------------------------------------------------------- matching

def check_row(row: dict, pieces: list[dict], lines: list[str], m: dict) -> dict:
    texts = [p["t"] for p in pieces]
    digit_runs = set()
    for t in texts + lines:
        for d in re.findall(r"\d[\d\s\-]{8,}\d", t):
            d = re.sub(r"\D", "", d)
            for i in range(len(d) - 9):
                digit_runs.add(d[i:i + 10])
    mob = digits10(row["mobile"])
    if not mob:
        mob_v, mob_line = "No mobile in Excel", None
    elif mob in digit_runs:
        mob_v = "Found"
    elif any(sum(a != b for a, b in zip(mob, d)) == 1 for d in digit_runs):
        mob_v = "One digit differs"
    else:
        mob_v = "Not found"
    mob_line = next((i for i, ln in enumerate(lines) if mob and mob in re.sub(r"\D", "", ln)), None)

    exp = cd.norm_name(row["name"], m)
    best, best_txt, best_line = 0.0, "", None
    for i, ln in enumerate(lines):
        s, _ = cd.name_similarity(exp, cd.norm_name(ln, m))
        if s > best:
            best, best_txt, best_line = s, ln, i
    # on the same line as the mobile number, the name counts at the lower phone threshold
    same = mob_line is not None and mob_line == best_line
    if not exp:
        name_v = "No name in Excel"
    elif best >= m["name_pass"] or (same and best >= m["name_with_phone"]):
        name_v = "Found"
    elif best >= m["name_similar"]:
        name_v = "Similar"
    else:
        name_v = "Not found"

    sch = max((cd.scheme_similarity(row["scheme"], t) for t in lines), default=0.0) if row["scheme"] else 0.0
    sch_v = "" if not row["scheme"] else "Found" if sch >= m["scheme_pass"] else "Not found"
    fexp = cd.norm_name(row["facilitator"], m)
    fac = max((cd.name_similarity(fexp, cd.norm_name(t, m))[0] for t in lines), default=0.0) if fexp else 0.0
    fac_v = "" if not fexp else "Found" if fac >= m["name_pass"] else "Similar" if fac >= m["name_similar"] else "Not found"

    if mob_v == "Found" and name_v == "Found":
        verdict, result = "Verified", "PASS"
    elif mob_v == "Found" or name_v in ("Found", "Similar") or mob_v == "One digit differs":
        verdict, result = "Partly", "FLAG"
    else:
        verdict, result = "Not verified", "FLAG"          # FLAG while accuracy is unmeasured
    return {"mobile": mob_v, "name": name_v, "name_sim": round(best, 3), "name_read": best_txt,
            "same_line": "yes" if same else "", "scheme": sch_v, "scheme_sim": round(sch, 3),
            "facilitator": fac_v, "fac_sim": round(fac, 3), "verdict": verdict, "result": result}


# ---------------------------------------------------------------- parallel OCR

_READER = None


def _ocr_init(dcfg: dict, threads: int):
    """One Reader per OCR process, with its CPU threads capped so processes don't fight."""
    global _READER
    import logging
    from rapidocr import RapidOCR
    _READER = cd.Reader(dcfg, None)
    eng = _READER.engine("en")
    logging.disable(logging.INFO)
    eng.ocr = RapidOCR(params={"EngineConfig.onnxruntime.intra_op_num_threads": threads,
                               "EngineConfig.onnxruntime.inter_op_num_threads": 1})
    logging.disable(logging.NOTSET)


def _ocr_job(path: str, cache_dir: str) -> list[dict]:
    return ocr_file(_READER, Path(path), Path(cache_dir))


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("workbook", type=Path)
    ap.add_argument("--fraction", type=float, default=0.005, help="share of unique links to sample")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--workers", type=int, default=6, help="parallel downloads")
    ap.add_argument("--ocr-workers", type=int, default=3, help="parallel OCR processes")
    ap.add_argument("--threads", type=int, default=3, help="CPU threads per OCR process")
    ap.add_argument("--also", type=float, nargs="*", default=[],
                    help="also include earlier sample fractions (same seed), e.g. --also 0.005")
    ap.add_argument("--cached-only", action="store_true",
                    help="no downloads or OCR: report the sampled files already read")
    args = ap.parse_args()

    full = cd.load_config(ROOT / "config.yaml")
    bcfg, dcfg = full["benefit_proof"], full["declaration_check"]
    m = dcfg["matching"]
    hosts = {h.lower() for h in bcfg["allowed_hosts"]}
    dl_dir = ROOT / bcfg["download_dir"]
    cache_dir = ROOT / "cache" / "benefit_proof"
    for d in (dl_dir, cache_dir, ROOT / "reports" / "benefit_proof"):
        d.mkdir(parents=True, exist_ok=True)

    links, found = load_rows(args.workbook, bcfg["header_names"])
    n = max(1, round(len(links) * args.fraction))
    picked = set(random.Random(args.seed).sample(sorted(links), n))
    for f in args.also:                        # earlier samples (same seed) joined into one report
        picked |= set(random.Random(args.seed).sample(sorted(links), max(1, round(len(links) * f))))
    if len(picked) > n:
        log(f"joined earlier sample(s) {args.also}: +{len(picked) - n} links")
        n = len(picked)
    sample = sorted(picked, key=key)
    log(f"unique links: {len(links)}  sample: {n} ({args.fraction:.1%}, seed {args.seed})  "
        f"rows in sample: {sum(len(links[u]) for u in sample)}")
    log("Excel columns found:", ", ".join(f for f, ok in found.items() if ok))

    # Downloads (threads) feed OCR (processes) as they finish; both resume from disk.
    t0 = time.time()
    status: dict[str, tuple[str, Path | None]] = {}
    ocr: dict[str, list[dict]] = {}
    every = max(5, n // 100)
    pending = 0
    if args.cached_only:
        # No downloads, no OCR: report only the sampled files already read (resume later).
        for u in sample:
            p = next((dl_dir / (key(u) + e) for e in EXTS
                      if (dl_dir / (key(u) + e)).exists()), None)
            cp = p and cache_dir / f"{p.stem}.v{OCR_VERSION}.json"
            if cp and cp.exists():
                status[u] = ("cached", p)
                ocr[u] = json.loads(cp.read_text(encoding="utf-8"))
        pending = n - len(ocr)
        sample = [u for u in sample if u in ocr]
        log(f"already read: {len(sample)}  not read yet: {pending}")
    else:
        _run(sample, status, ocr, args, dcfg, bcfg, hosts, dl_dir, cache_dir, t0, n, every)
    _report(sample, status, ocr, links, args, dcfg, m, n, pending, t0)


def _run(sample, status, ocr, args, dcfg, bcfg, hosts, dl_dir, cache_dir, t0, n, every):
    ocr_done = 0
    with ThreadPoolExecutor(args.workers) as dl, ProcessPoolExecutor(
            args.ocr_workers, initializer=_ocr_init, initargs=(dcfg, args.threads)) as px:
        dfut = {dl.submit(download, u, dl_dir, hosts, bcfg["max_file_mb"] * 2**20): u for u in sample}
        ofut = {}
        for i, f in enumerate(as_completed(dfut), 1):
            u = dfut[f]
            status[u] = f.result()
            if status[u][1]:
                ofut[px.submit(_ocr_job, str(status[u][1]), str(cache_dir))] = u
            if i % (every * 5) == 0 or i == n:
                log(f"download {i}/{n}  {dict(Counter(s for s, _ in status.values()))}")
        for f in as_completed(ofut):
            u = ofut[f]
            ocr_done += 1
            try:
                ocr[u] = f.result()
            except Exception as e:                 # noqa: BLE001
                status[u] = ("ocr_error_" + type(e).__name__, status[u][1])
            if ocr_done % every == 0 or ocr_done == len(ofut):
                el = time.time() - t0
                rate = el / ocr_done
                log(f"OCR {ocr_done}/{len(ofut)}  {rate:.1f}s/file overall  "
                    f"~{rate * (len(ofut) - ocr_done) / 60:.0f} min left  "
                    f"errors {sum(s.startswith('ocr_error') for s, _ in status.values())}")


def _report(sample, status, ocr, links, args, dcfg, m, n, pending, t0):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rows"
    ws.append(["Excel row", "File", "Download", "Pieces read", "Mean confidence",
               "Mobile - Excel", "Mobile on proof", "Name - Excel", "Best line read",
               "Name similarity", "Name verdict", "Same line as mobile",
               "Scheme - Excel", "Scheme verdict", "Scheme similarity",
               "Facilitator - Excel", "Facilitator verdict", "Facilitator similarity",
               "Verdict", "Result"])
    fw = wb.create_sheet("Files")
    fw.append(["File", "Download", "Rows using it", "Pieces read", "Mean confidence", "Text as read"])
    cnt = {k: Counter() for k in ("verdict", "mobile", "name", "scheme", "facilitator")}
    for u in sample:
        st, p = status[u]
        ps = ocr.get(u)
        fname = p.name if p else key(u)
        conf = round(sum(x["s"] for x in ps) / len(ps), 3) if ps else ""
        lines = lines_of(ps, dcfg["ocr"]["min_confidence"]) if ps else []
        fw.append([fname, st, len(links[u]), len(ps) if ps is not None else "", conf, "\n".join(lines)[:32000]])
        for row in links[u]:
            if ps is None:
                r = {"verdict": "Can't verify (" + st + ")", "result": "FLAG"}
            else:
                r = check_row(row, ps, lines, m)
            for k in cnt:
                if k in r and r[k]:
                    cnt[k][r[k]] += 1
            ws.append([row["excel_row"], fname, st, len(ps) if ps is not None else "", conf,
                       row["mobile"], r.get("mobile"), row["name"], r.get("name_read"),
                       r.get("name_sim"), r.get("name"), r.get("same_line"),
                       row["scheme"], r.get("scheme"), r.get("scheme_sim"),
                       row["facilitator"], r.get("facilitator"), r.get("fac_sim"),
                       r["verdict"], r["result"]])
    fills = {"Verified": "C6EFCE", "Found": "C6EFCE", "Partly": "FFEB9C", "Similar": "FFEB9C",
             "One digit differs": "FFEB9C", "Not verified": "FFC7CE", "Not found": "FFC7CE"}
    for row in ws.iter_rows(min_row=2):
        for c in (row[6], row[10], row[13], row[16], row[18]):
            if c.value in fills:
                c.fill = PatternFill("solid", fgColor=fills[c.value])
    for sh in (ws, fw):
        for c in sh[1]:
            c.font = Font(bold=True)
        sh.freeze_panes = "B2"
        sh.auto_filter.ref = sh.dimensions
    s = wb.create_sheet("Summary", 0)
    s.append(["Item", "Count", "%"])
    s.append(["Unique links in workbook", len(links), ""])
    s.append(["Sampled links", n, f"{args.fraction:.1%} (seed {args.seed})"])
    if pending:
        s.append(["   read so far (in this report)", len(sample), ""])
        s.append(["   not read yet (resume later)", pending, ""])
    for k, v in Counter(st for st, _ in status.values()).most_common():
        s.append([f"   download: {k}", v, ""])
    for title, c in cnt.items():
        tot = sum(c.values())
        s.append([f"{title.capitalize()} (Excel rows)", tot, ""])
        for k, v in c.most_common():
            s.append([f"   {k}", v, f"{v / tot:.1%}" if tot else ""])
    s.append(["Note", "Local RapidOCR only. Values as read, nothing corrected. Handwriting "
              "accuracy not measured yet, so nothing is FAIL.", ""])
    s.column_dimensions["A"].width = 40
    dest = ROOT / "reports" / "benefit_proof" / f"benefit_proof_check_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(dest)

    log(f"done in {(time.time() - t0) / 60:.1f} min")
    for title, c in cnt.items():
        log(f"{title}: {dict(c.most_common())}")
    log("saved:", dest.relative_to(ROOT).as_posix())


if __name__ == "__main__":
    main()
