"""Download the declaration forms linked in the partner workbooks (one-off helper).

This is the "Exception: declaration forms" in CLAUDE.md. It is separate from the
checkers, which never download anything.

What it does:
  1. Reads the Declaration column of each workbook in config.yaml (`declarations:`)
     and collects the unique Google Drive file IDs from the cell value, the cell
     hyperlink target and any =HYPERLINK(...) formula.
  2. Signs in with YOUR OWN Google account (OAuth installed-app flow, scope
     drive.readonly only) and downloads only those files, straight into
     samples/declarations/<fileID>.<ext> (gitignored).
  3. Writes work/declaration_files.csv (gitignored): index, workbook, row_count,
     file_id, local_file, status.

Safety:
  - The console shows counts, statuses and index numbers only, never names, links,
    IDs or secrets. Full error text goes only to work/declaration_errors.log.
  - Client ID, secret and refresh token live only in .env (gitignored).
  - Only Google OAuth and Drive API hosts are contacted; links on other hosts are
    ignored. Nothing is sent to any AI service, browser agent or third party.

Usage (from the repository root, with the venv):
  python tools/download_declarations.py --dry-run        counts only, no sign-in, no network
  python tools/download_declarations.py --limit 3        try 3 files first
  python tools/download_declarations.py                  download the rest (existing files are skipped)
  python tools/download_declarations.py --from-zip a.zip b.zip --id-list work/declaration_ids.csv
                                                        offline fallback (see README)

Real downloads need: pip install -r tools/requirements-declarations.txt
"""

from __future__ import annotations

import argparse
import csv
import logging
import os
import random
import re
import subprocess
import sys
import time
import warnings
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path, PurePosixPath
from urllib.parse import parse_qs, urlparse

import yaml

ROOT = Path(__file__).resolve().parent.parent

SCOPE = "https://www.googleapis.com/auth/drive.readonly"
AUTH_URI = "https://accounts.google.com/o/oauth2/auth"
TOKEN_URI = "https://oauth2.googleapis.com/token"
# The only hosts this tool may send requests to (OAuth + Drive API).
API_HOSTS = {"accounts.google.com", "oauth2.googleapis.com", "www.googleapis.com"}

ENV_ID = "GOOGLE_OAUTH_CLIENT_ID"
ENV_SECRET = "GOOGLE_OAUTH_CLIENT_SECRET"
ENV_TOKEN = "GOOGLE_OAUTH_REFRESH_TOKEN"

ID_RE = re.compile(r"^[A-Za-z0-9_-]{20,100}$")
URL_RE = re.compile(r"https?://[^\s\"'<>]+", re.IGNORECASE)
HYPERLINK_RE = re.compile(r'HYPERLINK\(\s*"([^"]+)"', re.IGNORECASE)
FILE_PATH_RE = re.compile(
    r"^(?:/u/\d+)?/(?:file|document|spreadsheets|presentation|drawings)(?:/u/\d+)?/d/([^/?#]+)")
OPEN_PATH_RE = re.compile(r"^(?:/u/\d+)?/(?:open|uc)$")

FOLDER_MIME = "application/vnd.google-apps.folder"
# Native Google files have no binary; they are exported instead.
EXPORTS = {
    "application/vnd.google-apps.document": ("application/pdf", "pdf"),
    "application/vnd.google-apps.presentation": ("application/pdf", "pdf"),
    "application/vnd.google-apps.drawing": ("application/pdf", "pdf"),
    "application/vnd.google-apps.spreadsheet": (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "xlsx"),
}
MIME_EXT = {
    "application/pdf": "pdf",
    "image/jpeg": "jpg",
    "image/png": "png",
    "image/heic": "heic",
    "image/heif": "heif",
    "image/webp": "webp",
    "image/tiff": "tif",
    "application/msword": "doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
    "application/vnd.ms-excel": "xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "application/zip": "zip",
    "text/plain": "txt",
}
OK_STATUSES = {"downloaded", "skipped_existing", "from_zip"}
CHUNK = 4 * 1024 * 1024


class TooLarge(Exception):
    """The file is larger than declarations.max_file_mb."""


class AuthAbort(Exception):
    """Sign-in stopped working mid-run (401 / revoked token); stop the whole run."""


# --------------------------------------------------------------------------- links

def parse_link(url: str, allowed_hosts) -> tuple[str, str | None]:
    """Classify one URL: ('file', id), ('folder', None), ('other_host', None) or
    ('unrecognised', None). Only exact allowed hosts count (no look-alikes)."""
    url = url.strip().rstrip(".,;)]")
    try:
        u = urlparse(url)
        host = (u.hostname or "").lower()
    except ValueError:
        return "unrecognised", None
    if u.scheme.lower() not in ("http", "https"):
        return "unrecognised", None
    if host not in allowed_hosts:
        return "other_host", None
    path = u.path.rstrip("/")
    if "/folders/" in path + "/" and "/drive" in path:
        return "folder", None
    m = FILE_PATH_RE.match(path)
    if m:
        fid = m.group(1)
    elif OPEN_PATH_RE.match(path):
        fid = (parse_qs(u.query).get("id") or [""])[0]
    else:
        return "unrecognised", None
    return ("file", fid) if ID_RE.match(fid) else ("unrecognised", None)


@dataclass
class WorkbookStats:
    name: str
    rows_with_declaration: int = 0
    from_values: set = field(default_factory=set)
    from_hyperlinks: set = field(default_factory=set)
    from_formulas: set = field(default_factory=set)
    folder_links: int = 0
    other_host_links: int = 0
    unrecognised_links: int = 0
    rows_without_file_link: int = 0
    order: list = field(default_factory=list)       # unique IDs, first-seen order
    row_counts: dict = field(default_factory=dict)  # ID -> rows that link to it

    @property
    def unique(self) -> int:
        return len(self.order)


def collect_workbook(path: Path, name: str, sheet: str, column: str, header: str,
                     header_row: int, allowed_hosts) -> WorkbookStats:
    import openpyxl
    from openpyxl.utils import column_index_from_string

    if not path.is_file():
        raise SystemExit(f"{name}: workbook not found: {path.name}")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")          # openpyxl date warnings name cells
        wb = openpyxl.load_workbook(path)        # full mode: read-only drops hyperlinks
    if sheet not in wb.sheetnames:
        raise SystemExit(f"{name}: sheet '{sheet}' not found in {path.name}")
    ws = wb[sheet]
    col = column_index_from_string(column)
    found = ws.cell(row=header_row, column=col).value
    if not isinstance(found, str) or found.strip().lower() != header.strip().lower():
        raise SystemExit(f"{name}: column {column} row {header_row} is not '{header}'. "
                         "Check config.yaml (declarations.workbooks).")

    st = WorkbookStats(name)
    for (cell,) in ws.iter_rows(min_row=header_row + 1, min_col=col, max_col=col):
        value = cell.value
        target = cell.hyperlink.target if cell.hyperlink is not None else None
        has_value = value is not None and str(value).strip() != ""
        if not has_value and not target:
            continue
        st.rows_with_declaration += 1

        sources = []                                 # (source, url)
        if isinstance(value, str):
            if value.lstrip().startswith("="):
                sources += [("formula", u) for u in HYPERLINK_RE.findall(value)]
            else:
                sources += [("value", u) for u in URL_RE.findall(value)]
        if target:
            sources.append(("hyperlink", target))

        row_ids = []
        for source, url in sources:
            kind, fid = parse_link(url, allowed_hosts)
            if kind == "folder":
                st.folder_links += 1
            elif kind == "other_host":
                st.other_host_links += 1
            elif kind == "unrecognised":
                st.unrecognised_links += 1
            else:
                {"value": st.from_values, "hyperlink": st.from_hyperlinks,
                 "formula": st.from_formulas}[source].add(fid)
                if fid not in row_ids:
                    row_ids.append(fid)
        if not row_ids:
            st.rows_without_file_link += 1
        for fid in row_ids:
            if fid not in st.row_counts:
                st.order.append(fid)
                st.row_counts[fid] = 0
            st.row_counts[fid] += 1
    wb.close()
    return st


@dataclass
class Entry:
    index: int
    file_id: str
    workbooks: list
    row_count: int
    local_file: str = ""
    status: str = "pending"


def merge(stats: list[WorkbookStats]) -> list[Entry]:
    by_id: dict[str, Entry] = {}
    for st in stats:
        for fid in st.order:
            e = by_id.get(fid)
            if e is None:
                e = by_id[fid] = Entry(len(by_id) + 1, fid, [], 0)
            if st.name not in e.workbooks:
                e.workbooks.append(st.name)
            e.row_count += st.row_counts[fid]
    return list(by_id.values())


# --------------------------------------------------------------------------- files

def find_existing(out_dir: Path, file_id: str) -> Path | None:
    for p in sorted(out_dir.glob(f"{file_id}.*")):       # IDs are [A-Za-z0-9_-] only
        if p.is_file() and not p.name.endswith(".part") and p.stat().st_size > 0:
            return p
    return None


def pick_ext(meta: dict) -> str:
    mime = meta.get("mimeType", "")
    if mime in EXPORTS:
        return EXPORTS[mime][1]
    ext = (meta.get("fileExtension") or "").lower()
    if re.fullmatch(r"[a-z0-9]{1,8}", ext):
        return ext
    return MIME_EXT.get(mime, "bin")


def rel(p: Path) -> str:
    try:
        return p.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        return p.name


def write_csv(entries: list[Entry], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["index", "workbook", "row_count", "file_id", "local_file", "status"])
        for e in entries:
            w.writerow([e.index, "+".join(e.workbooks), e.row_count, e.file_id,
                        e.local_file, e.status])
    os.replace(tmp, path)


# --------------------------------------------------------------------------- errors

def classify(exc: BaseException) -> str:
    """'retry', 'auth', 'no_access', 'not_found', 'too_large' or 'failed'."""
    if isinstance(exc, TooLarge):
        return "too_large"
    if isinstance(exc, AuthAbort) or type(exc).__name__ == "RefreshError":
        return "auth"
    resp = getattr(exc, "resp", None)
    status = getattr(resp, "status", None)
    if status is not None:
        status = int(status)
        content = getattr(exc, "content", b"") or b""
        if isinstance(content, str):
            content = content.encode("utf-8", "replace")
        if status == 429 or status >= 500:
            return "retry"
        if status == 403 and b"ateLimitExceeded" in content:   # (user)RateLimitExceeded
            return "retry"
        return {401: "auth", 403: "no_access", 404: "not_found"}.get(status, "failed")
    if isinstance(exc, (ConnectionError, TimeoutError)):
        return "retry"
    if type(exc).__name__ == "TransportError" or type(exc).__module__.startswith("httplib2"):
        return "retry"
    import ssl
    if isinstance(exc, ssl.SSLError):
        return "retry"
    return "failed"


def with_retry(fn, attempts: int, sleep, base: float = 1.0, cap: float = 60.0):
    attempts = max(1, attempts)
    for n in range(attempts):
        try:
            return fn()
        except Exception as exc:
            if n == attempts - 1 or classify(exc) != "retry":
                raise
            sleep(min(cap, base * 2 ** n) + random.uniform(0, 0.5))


class ErrorLog:
    """Full error text goes only into a gitignored file, never to the console."""

    def __init__(self, path: Path | None):
        self.path = path

    def __call__(self, index: int, exc: BaseException, file_id: str = "") -> None:
        if self.path is None:
            return
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with open(self.path, "a", encoding="utf-8") as fh:
            fh.write(f"{datetime.now().isoformat(timespec='seconds')}\t#{index}\t{file_id}\t"
                     f"{type(exc).__name__}\t{exc}\n")


# --------------------------------------------------------------------------- Drive

def check_host(uri: str) -> None:
    host = (urlparse(uri).hostname or "").lower()
    if host not in API_HOSTS:
        raise RuntimeError("refusing request to a host that is not Google OAuth/Drive")


class DriveClient:
    """Thin wrapper over the Drive v3 API. Tests replace it with a fake."""

    def __init__(self, creds):
        from googleapiclient.discovery import build
        self.svc = build("drive", "v3", credentials=creds, cache_discovery=False)

    def metadata(self, file_id: str) -> dict:
        req = self.svc.files().get(fileId=file_id, fields="mimeType,size,fileExtension",
                                   supportsAllDrives=True)
        check_host(req.uri)
        return req.execute(num_retries=0)

    def download(self, file_id: str, meta: dict, dest: Path, max_bytes: int) -> int:
        from googleapiclient.http import MediaIoBaseDownload
        mime = meta.get("mimeType", "")
        if mime in EXPORTS:
            req = self.svc.files().export_media(fileId=file_id, mimeType=EXPORTS[mime][0])
        else:
            req = self.svc.files().get_media(fileId=file_id, supportsAllDrives=True)
        check_host(req.uri)
        with open(dest, "wb") as fh:
            dl = MediaIoBaseDownload(fh, req, chunksize=CHUNK)
            done = False
            while not done:
                _, done = dl.next_chunk(num_retries=0)
                if fh.tell() > max_bytes:
                    raise TooLarge()
        return dest.stat().st_size


@dataclass
class Settings:
    out_dir: Path
    max_bytes: int
    delay: float
    attempts: int
    log: ErrorLog


def download_one(client, e: Entry, s: Settings, sleep) -> tuple[str, str]:
    part = None
    try:
        meta = with_retry(lambda: client.metadata(e.file_id), s.attempts, sleep)
        mime = meta.get("mimeType", "")
        if mime == FOLDER_MIME:
            return "is_folder", ""
        if mime.startswith("application/vnd.google-apps.") and mime not in EXPORTS:
            return "unsupported_type", ""
        size = int(meta["size"]) if meta.get("size") not in (None, "") else None
        if size is not None and size > s.max_bytes:
            return "too_large", ""
        if size == 0:
            return "empty", ""
        final = s.out_dir / f"{e.file_id}.{pick_ext(meta)}"
        part = final.with_name(final.name + ".part")

        def attempt():
            try:
                return client.download(e.file_id, meta, part, s.max_bytes)
            except BaseException:
                part.unlink(missing_ok=True)
                raise

        got = with_retry(attempt, s.attempts, sleep)
        if got <= 0:
            part.unlink(missing_ok=True)
            return "empty", ""
        if size is not None and got != size:
            part.unlink(missing_ok=True)
            return "size_mismatch", ""
        os.replace(part, final)
        return "downloaded", rel(final)
    except Exception as exc:
        if part is not None:
            part.unlink(missing_ok=True)
        kind = classify(exc)
        if not isinstance(exc, TooLarge):
            s.log(e.index, exc, e.file_id)
        if kind == "auth":
            raise AuthAbort() from exc
        if kind in ("too_large", "no_access", "not_found"):
            return kind, ""
        return "failed", ""


def process(entries: list[Entry], client_factory, s: Settings, limit: int | None = None,
            sleep=time.sleep, out=print) -> None:
    """Download every pending entry. Signs in (client_factory) only when a file
    actually needs downloading. Updates entries in place."""
    s.out_dir.mkdir(parents=True, exist_ok=True)
    total = len(entries)
    client = None
    attempted = 0
    for e in entries:
        existing = find_existing(s.out_dir, e.file_id)
        if existing is not None:
            e.status, e.local_file = "skipped_existing", rel(existing)
            out(f"[{e.index}/{total}] skipped_existing")
            continue
        if limit is not None and attempted >= limit:
            e.status = "not_attempted"
            continue
        if client is None:
            client = client_factory()
        if attempted:
            sleep(s.delay)
        attempted += 1
        e.status, e.local_file = download_one(client, e, s, sleep)
        out(f"[{e.index}/{total}] {e.status}")


# --------------------------------------------------------------------------- zip fallback

def load_id_list(path: Path) -> dict[str, set]:
    """CSV from the folder owner: columns file_name (or name) and file_id (or id)."""
    names: dict[str, set] = {}
    with open(path, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        cols = {c.strip().lower(): c for c in (reader.fieldnames or [])}
        ncol = cols.get("file_name") or cols.get("name")
        icol = cols.get("file_id") or cols.get("id")
        if not ncol or not icol:
            raise SystemExit("ID list needs columns file_name and file_id.")
        for row in reader:
            name = PurePosixPath((row.get(ncol) or "").strip().replace("\\", "/")).name
            fid = (row.get(icol) or "").strip()
            if name and ID_RE.match(fid):
                names.setdefault(name, set()).add(fid)
    return names


def import_from_zips(entries: list[Entry], zips: list[Path], id_list: Path, out_dir: Path,
                     max_bytes: int, out=print) -> dict:
    """Offline fallback: copy files out of the owner's Drive zips into
    out_dir/<fileID>.<ext>, matching zip file names to IDs through the ID list.
    Never extracts by the names inside the zip (no path traversal)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    by_id = {e.file_id: e for e in entries}
    name_to_id: dict[str, str] = {}
    for name, ids in load_id_list(id_list).items():
        wanted = ids & by_id.keys()
        if len(wanted) == 1:
            name_to_id[name] = next(iter(wanted))
        elif len(wanted) > 1:                    # same name, several IDs: cannot tell apart
            for fid in wanted:
                by_id[fid].status = "ambiguous_name"
    counts = {"zip_entries": 0, "unmatched": 0, "duplicates": 0}
    for e in entries:
        existing = find_existing(out_dir, e.file_id)
        if existing is not None:
            e.status, e.local_file = "skipped_existing", rel(existing)

    for zpath in zips:
        with zipfile.ZipFile(zpath) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                counts["zip_entries"] += 1
                base = PurePosixPath(info.filename.replace("\\", "/")).name
                fid = name_to_id.get(base)
                if fid is None:
                    counts["unmatched"] += 1
                    continue
                e = by_id[fid]
                if e.status in OK_STATUSES or e.status == "ambiguous_name":
                    counts["duplicates"] += e.status == "from_zip"
                    continue
                if info.file_size > max_bytes:
                    e.status = "too_large"
                    continue
                if info.file_size == 0:
                    e.status = "empty"
                    continue
                ext = PurePosixPath(base).suffix.lstrip(".").lower()
                ext = ext if re.fullmatch(r"[a-z0-9]{1,8}", ext) else "bin"
                final = out_dir / f"{fid}.{ext}"
                part = final.with_name(final.name + ".part")
                written = 0
                try:
                    with zf.open(info) as src, open(part, "wb") as dst:
                        while chunk := src.read(CHUNK):
                            written += len(chunk)
                            if written > max_bytes:
                                raise TooLarge()
                            dst.write(chunk)
                except TooLarge:
                    part.unlink(missing_ok=True)
                    e.status = "too_large"
                    continue
                except BaseException:
                    part.unlink(missing_ok=True)
                    raise
                if written == 0:
                    part.unlink(missing_ok=True)
                    e.status = "empty"
                    continue
                os.replace(part, final)
                e.status, e.local_file = "from_zip", rel(final)
    for e in entries:
        if e.status == "pending":
            e.status = "missing"
    out(f"Zip entries read: {counts['zip_entries']}, matched to no listed file: "
        f"{counts['unmatched']}, repeated: {counts['duplicates']}")
    return counts


# --------------------------------------------------------------------------- .env / auth

def read_env(path: Path) -> dict[str, str]:
    env: dict[str, str] = {}
    if not path.is_file():
        return env
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        if key.startswith("export "):
            key = key[7:].strip()
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "'\"":
            value = value[1:-1]
        env[key] = value
    return env


def set_env_value(path: Path, key: str, value: str) -> None:
    lines = path.read_text(encoding="utf-8-sig").splitlines() if path.is_file() else []
    pat = re.compile(rf"^\s*(?:export\s+)?{re.escape(key)}\s*=")
    new, done = [], False
    for line in lines:
        if pat.match(line):
            if not done:
                new.append(f"{key}={value}")
                done = True
        else:
            new.append(line)
    if not done:
        new.append(f"{key}={value}")
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text("\n".join(new) + "\n", encoding="utf-8")
    os.replace(tmp, path)


def get_credentials(env_path: Path, out=print):
    env = read_env(env_path)
    cid, secret = env.get(ENV_ID, ""), env.get(ENV_SECRET, "")
    if not cid or not secret:
        raise SystemExit(f"Google credentials not configured: set {ENV_ID} and {ENV_SECRET} "
                         "in .env (see .env.example and README). Nothing was downloaded.")
    from google.auth.exceptions import RefreshError
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials

    token = env.get(ENV_TOKEN, "")
    if token:
        creds = Credentials(None, refresh_token=token, token_uri=TOKEN_URI, client_id=cid,
                            client_secret=secret, scopes=[SCOPE])
        try:
            creds.refresh(Request())
        except RefreshError:
            raise SystemExit(f"The saved Google sign-in no longer works (expired or revoked). "
                             f"Delete the {ENV_TOKEN} line from .env and run again.") from None
        return creds

    from google_auth_oauthlib.flow import InstalledAppFlow
    flow = InstalledAppFlow.from_client_config(
        {"installed": {"client_id": cid, "client_secret": secret, "auth_uri": AUTH_URI,
                       "token_uri": TOKEN_URI, "redirect_uris": ["http://localhost"]}},
        scopes=[SCOPE])
    out("Opening your browser for Google sign-in (read-only Drive access)...")
    creds = flow.run_local_server(
        host="localhost", port=0, open_browser=True,
        authorization_prompt_message="",          # the sign-in link carries the client ID
        success_message="Signed in. You can close this tab and go back to the terminal.")
    granted = set(getattr(creds, "granted_scopes", None) or creds.scopes or [])
    if granted and granted != {SCOPE}:
        raise SystemExit("Google granted a different scope than drive.readonly. Stopping; "
                         "nothing was downloaded.")
    if not creds.refresh_token:
        raise SystemExit("Google did not return a refresh token. Nothing was saved.")
    set_env_value(env_path, ENV_TOKEN, creds.refresh_token)
    out("Sign-in saved to .env (token not shown).")
    return creds


# --------------------------------------------------------------------------- main

def ensure_ignored(paths: list[str]) -> None:
    """Refuse to run if any output or secret path is not gitignored."""
    for p in paths:
        try:
            r = subprocess.run(["git", "check-ignore", "-q", p], cwd=ROOT,
                               capture_output=True)
        except FileNotFoundError:
            raise SystemExit("git not found; cannot confirm the output folders are gitignored.")
        if r.returncode != 0:
            raise SystemExit(f"Stopping: {p} is not gitignored.")


def print_counts(stats: list[WorkbookStats], entries: list[Entry], cfg: dict, out=print) -> bool:
    ok = True
    expected = {w["name"]: w.get("expected_files") for w in cfg["workbooks"]}
    for st in stats:
        extra_h = st.from_hyperlinks - st.from_values
        extra_f = st.from_formulas - st.from_values - st.from_hyperlinks
        exp = expected.get(st.name)
        verdict = "" if exp is None else (
            f" (expected {exp}: OK)" if exp == st.unique else f" (expected {exp}: DIFFERENT)")
        ok &= exp is None or exp == st.unique
        out(f"{st.name}: rows with a declaration {st.rows_with_declaration}; "
            f"files from values {len(st.from_values)}, extra only in hyperlinks {len(extra_h)}, "
            f"extra only in formulas {len(extra_f)}; unique files {st.unique}{verdict}")
        out(f"  not downloadable: folder links {st.folder_links}, other hosts "
            f"{st.other_host_links}, unrecognised links {st.unrecognised_links}; "
            f"rows with no file link {st.rows_without_file_link}")
    exp_total = cfg.get("expected_total")
    shared = sum(len(e.workbooks) > 1 for e in entries)
    verdict = "" if exp_total is None else (
        f" (expected {exp_total}: OK)" if exp_total == len(entries)
        else f" (expected {exp_total}: DIFFERENT)")
    ok &= exp_total is None or exp_total == len(entries)
    out(f"Total unique files: {len(entries)}{verdict}; in more than one workbook: {shared}")
    return ok


def print_summary(entries: list[Entry], out=print) -> None:
    by: dict[str, list[int]] = {}
    for e in entries:
        by.setdefault(e.status, []).append(e.index)
    out("Summary: " + ", ".join(f"{k} {len(v)}" for k, v in sorted(by.items())))
    for status, idx in sorted(by.items()):
        if status in OK_STATUSES or status in ("pending", "not_attempted"):
            continue
        out(f"  {status}: " + ", ".join(f"#{i}" for i in idx))
    if "not_attempted" in by:
        out(f"  not_attempted (--limit): {len(by['not_attempted'])} files; run again to continue")
    tried = [e for e in entries if e.status not in ("skipped_existing", "not_attempted")]
    if tried and all(e.status == "no_access" for e in tried):
        out("  Every file was refused. Check you signed in with the account the files are "
            "shared with, or ask for the zip fallback (README).")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--config", type=Path, default=ROOT / "config.yaml")
    ap.add_argument("--dry-run", action="store_true",
                    help="collect and count only; no sign-in, no network")
    ap.add_argument("--limit", type=int, metavar="N",
                    help="download at most N files this run (existing files don't count)")
    ap.add_argument("--from-zip", type=Path, nargs="+", metavar="ZIP",
                    help="offline fallback: the folder owner's Drive zips")
    ap.add_argument("--id-list", type=Path, metavar="CSV",
                    help="with --from-zip: owner's CSV of file_name,file_id")
    ap.add_argument("--yes", action="store_true",
                    help="continue even if counts differ from config")
    args = ap.parse_args(argv)
    if args.limit is not None and args.limit < 1:
        ap.error("--limit must be 1 or more")
    if args.from_zip and not args.id_list:
        ap.error("--from-zip needs --id-list")

    for name in ("googleapiclient", "google_auth_oauthlib", "google", "urllib3", "httplib2"):
        logging.getLogger(name).setLevel(logging.CRITICAL)   # their logs can contain URLs

    cfg = yaml.safe_load(args.config.read_text(encoding="utf-8"))["declarations"]
    base = args.config.resolve().parent
    out_dir = base / cfg["output_dir"]
    csv_path = base / cfg["mapping_csv"]
    log_path = base / cfg["error_log"]
    env_path = base / ".env"
    ensure_ignored([f"{cfg['output_dir']}/probe", cfg["mapping_csv"], cfg["error_log"], ".env"])

    allowed = {h.lower() for h in cfg["allowed_hosts"]}
    stats = [collect_workbook(base / w["file"], w["name"], w["sheet"], w["column"],
                              w.get("header", "Declaration"), int(cfg.get("header_row", 1)),
                              allowed)
             for w in cfg["workbooks"]]
    entries = merge(stats)
    counts_ok = print_counts(stats, entries, cfg)

    if args.dry_run:
        on_disk = 0
        for e in entries:
            existing = find_existing(out_dir, e.file_id) if out_dir.is_dir() else None
            if existing is not None:
                e.status, e.local_file = "skipped_existing", rel(existing)
                on_disk += 1
        write_csv(entries, csv_path)
        print(f"Already downloaded: {on_disk}; to download: {len(entries) - on_disk}")
        print(f"Dry run: no sign-in, no network requests. Mapping written to {cfg['mapping_csv']}")
        return 0

    if not counts_ok and not args.yes:
        answer = input("Counts differ from config.yaml. Continue anyway? [y/N] ").strip().lower()
        if answer != "y":
            print("Stopped; nothing was downloaded.")
            return 1

    max_bytes = int(float(cfg["max_file_mb"]) * 1024 * 1024)
    try:
        if args.from_zip:
            import_from_zips(entries, args.from_zip, args.id_list, out_dir, max_bytes)
        else:
            s = Settings(out_dir, max_bytes, float(cfg["request_delay_s"]),
                         int(cfg["max_retries"]), ErrorLog(log_path))
            process(entries, lambda: DriveClient(get_credentials(env_path)), s, args.limit)
    except AuthAbort:
        print("Stopped: Google sign-in was rejected mid-run. Delete the "
              f"{ENV_TOKEN} line from .env and run again.")
    except KeyboardInterrupt:
        print("Interrupted.")
    finally:
        write_csv(entries, csv_path)
        print_summary(entries)
        print(f"Mapping written to {cfg['mapping_csv']}")
    return 0 if all(e.status in OK_STATUSES or e.status == "not_attempted"
                    for e in entries) else 2


def run() -> int:
    try:
        return main()
    except SystemExit:
        raise
    except Exception as exc:                     # never echo the message: it may hold an ID/URL
        ErrorLog(ROOT / "work" / "declaration_errors.log")(0, exc)
        print(f"Stopped: {type(exc).__name__}. Details in work/declaration_errors.log")
        return 3


if __name__ == "__main__":
    sys.exit(run())
