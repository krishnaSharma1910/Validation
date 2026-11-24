"""Download the declaration forms linked in the partner workbooks (one-off helper).

This is the "Exception: declaration forms" (login) and "Exception: public
declaration forms, no login" in CLAUDE.md. It is separate from the checkers,
which never download anything.

What it does:
  1. Finds the Declaration column of each workbook by its header text (any sheet;
     accepted names in config.yaml `declarations.header_names`) and collects the
     unique Google Drive file IDs from the cell value, the cell hyperlink target and
     any =HYPERLINK(...) formula.
  2. Downloads only those files, straight into samples/declarations/<fileID>.<ext>
     (gitignored), either
       --no-login  plain HTTPS for files shared as "anyone with the link": no
                   cookies, credentials or tokens; files behind a sign-in or access
                   request are recorded as no_access and left alone; or
       (default)   YOUR OWN Google account (OAuth installed-app flow, scope
                   drive.readonly only).
  3. Writes work/declaration_files.csv (index, workbook, row_count, file_id,
     local_file, status) and work/declaration_rows.csv (workbook, file, sheet, row,
     file_id): which Excel rows link to which file. Both gitignored.

Safety:
  - The console shows counts, statuses and index numbers only, never names, links,
    IDs or secrets. Full error text goes only to work/declaration_errors.log.
  - Client ID, secret and refresh token live only in .env (gitignored); --no-login
    never reads .env.
  - Only the hosts in declarations.allowed_hosts (no-login) or Google OAuth and
    Drive API hosts (login) are contacted. Nothing is sent to any AI service,
    browser agent or third party.
  - If Google answers with a quota or "unusual traffic" page the run stops
    (status blocked). It is never worked around.

Usage (from the repository root, with the venv):
  python tools/download_declarations.py --dry-run                  counts only, no network
  python tools/download_declarations.py --no-login --limit 3       try 3 public files first
  python tools/download_declarations.py --no-login                 the rest (existing files are skipped)
  python tools/download_declarations.py --workbook "real data/X.xlsx" --no-login
  python tools/download_declarations.py --workbook "real data" --no-login    every .xlsx in a folder
  python tools/download_declarations.py --from-zip a.zip b.zip --id-list work/declaration_ids.csv
                                                        offline fallback (see README)

Login downloads need: pip install -r tools/requirements-declarations.txt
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
KIND_RE = re.compile(r"^(?:/u/\d+)?/(file|document|spreadsheets|presentation|drawings)/")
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


class BlockedAbort(Exception):
    """Google answered with a quota / unusual-traffic page; stop the whole run."""


class PublicError(Exception):
    """No-login download outcome other than a file. `kind` is one of retry,
    dead_link, no_access, blocked, unsupported_type, failed. The message holds a
    short reason (status code, host or page type), never a link or ID."""

    def __init__(self, kind: str, reason: str):
        super().__init__(reason)
        self.kind = kind


def link_kind(url: str) -> str:
    """'document', 'presentation', 'drawings', 'spreadsheets' or 'file'."""
    try:
        m = KIND_RE.match(urlparse(url.strip()).path)
    except ValueError:
        return "file"
    return m.group(1) if m else "file"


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
    rows: dict = field(default_factory=dict)        # ID -> Excel row numbers
    kinds: dict = field(default_factory=dict)       # ID -> file / document / ...
    file: str = ""                                  # workbook path (relative to the repo when inside it)
    sheet: str = ""
    column: str = ""
    header_row: int = 1

    @property
    def unique(self) -> int:
        return len(self.order)


def collect_workbook(path: Path, name: str, sheet: str, column: str, header,
                     header_row: int, allowed_hosts) -> WorkbookStats:
    """`header`: the expected header text, or a list of accepted ones."""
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
    accepted = [header] if isinstance(header, str) else list(header)
    if not isinstance(found, str) or _norm_header(found) not in {_norm_header(h)
                                                                 for h in accepted}:
        raise SystemExit(f"{name}: column {column} row {header_row} is not "
                         f"'{accepted[0]}'. Check config.yaml (declarations).")

    try:
        book = path.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        book = str(path.resolve())                  # outside the repo: full path (gitignored CSV)
    st = WorkbookStats(name, file=book, sheet=sheet, column=column, header_row=header_row)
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
                st.kinds.setdefault(fid, link_kind(url))
        if not row_ids:
            st.rows_without_file_link += 1
        for fid in row_ids:
            if fid not in st.row_counts:
                st.order.append(fid)
                st.row_counts[fid] = 0
                st.rows[fid] = []
            st.row_counts[fid] += 1
            st.rows[fid].append(cell.row)
    wb.close()
    return st


def _norm_header(text) -> str:
    return re.sub(r"[\s_:.\-]+", " ", str(text)).strip().lower()


def find_declaration_column(path: Path, header_names, search_rows: int = 5,
                            sheet: str | None = None) -> tuple[str, str, int]:
    """(sheet, column letter, header row) of the one cell in the first `search_rows`
    rows of any sheet (or only `sheet`, when given) whose text is one of
    `header_names` (case and spacing ignored). Stops, naming the file, if there is
    none or more than one."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    if not path.is_file():
        raise SystemExit(f"Workbook not found: {path.name}")
    wanted = {_norm_header(h) for h in header_names}
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, read_only=True)   # headers only: read-only is fine
    hits = []
    try:
        if sheet is not None and sheet not in wb.sheetnames:
            raise SystemExit(f"{path.name}: sheet '{sheet}' (set in config.yaml) not found")
        for ws in wb.worksheets:
            if sheet is not None and ws.title != sheet:
                continue
            for row in ws.iter_rows(min_row=1, max_row=search_rows):
                for cell in row:
                    v = cell.value
                    if isinstance(v, str) and _norm_header(v) in wanted:
                        hits.append((ws.title, get_column_letter(cell.column), cell.row))
    finally:
        wb.close()
    if not hits:
        raise SystemExit(f"{path.name}: no Declaration column found (accepted headers: "
                         f"{', '.join(header_names)}). Add the header used to "
                         "declarations.header_names in config.yaml, or check the file.")
    if len(hits) > 1:
        where = "; ".join(f"sheet '{s}' column {c}" for s, c, _ in hits)
        raise SystemExit(f"{path.name}: Declaration header found more than once ({where}). "
                         "Not guessing which one to use: add the workbook to "
                         "declarations.workbooks in config.yaml with its `sheet:`.")
    return hits[0]


@dataclass
class Entry:
    index: int
    file_id: str
    workbooks: list
    row_count: int
    local_file: str = ""
    status: str = "pending"
    kind: str = "file"


def merge(stats: list[WorkbookStats]) -> list[Entry]:
    by_id: dict[str, Entry] = {}
    for st in stats:
        for fid in st.order:
            e = by_id.get(fid)
            if e is None:
                e = by_id[fid] = Entry(len(by_id) + 1, fid, [], 0,
                                       kind=st.kinds.get(fid, "file"))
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


def write_rows_csv(stats: list[WorkbookStats], path: Path) -> None:
    """Which Excel rows link to which file (the checker matches through this)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["workbook", "file", "sheet", "column", "header_row", "row", "file_id"])
        for st in stats:
            for fid in st.order:
                for r in st.rows.get(fid, []):
                    w.writerow([st.name, st.file, st.sheet, st.column, st.header_row, r, fid])
    os.replace(tmp, path)


# --------------------------------------------------------------------------- errors

def classify(exc: BaseException) -> str:
    """'retry', 'auth', 'no_access', 'dead_link', 'blocked', 'unsupported_type',
    'too_large' or 'failed'."""
    if isinstance(exc, TooLarge):
        return "too_large"
    if isinstance(exc, PublicError):
        return exc.kind
    if type(exc).__module__.startswith("requests") and type(exc).__name__ in (
            "ConnectionError", "Timeout", "ReadTimeout", "ConnectTimeout",
            "ChunkedEncodingError"):
        return "retry"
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
        return {401: "auth", 403: "no_access", 404: "dead_link",
                410: "dead_link"}.get(status, "failed")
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


# --------------------------------------------------------------------------- no-login

def sniff_ext(head: bytes) -> str | None:
    """File type from its first bytes: PDFs and images only."""
    if head.startswith(b"%PDF"):
        return "pdf"
    if head.startswith(b"\xff\xd8\xff"):
        return "jpg"
    if head.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "webp"
    if head[:4] in (b"II*\x00", b"MM\x00*"):
        return "tif"
    if head[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if head[4:8] == b"ftyp" and head[8:12] in (b"heic", b"heix", b"hevc", b"mif1", b"msf1"):
        return "heic"
    return None


CONFIRM_MARKERS = (b'id="download-form"', b"uc-download-link", b"virus scan warning",
                   b"can't scan this file for viruses", b"can&#39;t scan this file for viruses")
BLOCKED_MARKERS = (b"quota exceeded", b"too many users have viewed or downloaded",
                   b"unusual traffic", b"/sorry/index", b"automated queries")
NO_ACCESS_MARKERS = (b"servicelogin", b"accounts.google.com/v3/signin", b"request access",
                     b"you need access", b"you need permission", b"ask for access")


def classify_page(body: bytes) -> str:
    """'confirm' (large-file warning), 'blocked', 'no_access' or 'unknown'."""
    low = body.lower()
    if any(m in low for m in CONFIRM_MARKERS):
        return "confirm"
    if any(m in low for m in BLOCKED_MARKERS):
        return "blocked"
    if any(m in low for m in NO_ACCESS_MARKERS):
        return "no_access"
    return "unknown"


def confirm_url(body: bytes, base: str) -> str | None:
    """The 'Download anyway' target of Google's large-file warning page: the
    download form's action plus its hidden fields, or the older confirm link."""
    from html import unescape
    from html.parser import HTMLParser
    from urllib.parse import urlencode, urljoin

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.forms, self.cur, self.link = [], None, None

        def handle_starttag(self, tag, attrs):
            a = dict(attrs)
            if tag == "form":
                self.cur = {"id": a.get("id", ""), "action": a.get("action", ""),
                            "method": (a.get("method") or "get").lower(), "fields": []}
                self.forms.append(self.cur)
            elif tag == "input" and self.cur is not None and a.get("name") \
                    and (a.get("type") or "").lower() == "hidden":
                self.cur["fields"].append((a["name"], a.get("value") or ""))
            elif tag == "a" and a.get("id") == "uc-download-link" and a.get("href"):
                self.link = a["href"]

        def handle_endtag(self, tag):
            if tag == "form":
                self.cur = None

    p = P()
    p.feed(body.decode("utf-8", "replace"))
    forms = [f for f in p.forms if f["id"] == "download-form"] or \
            [f for f in p.forms if "download" in f["action"] or f["action"].endswith("/uc")]
    if forms and forms[0]["method"] == "get" and forms[0]["action"]:
        f = forms[0]
        return urljoin(base, unescape(f["action"])) + "?" + urlencode(f["fields"])
    if p.link:
        return urljoin(base, unescape(p.link))
    return None


def plain_session():
    """A requests session that sends no cookies or credentials: cookies are
    refused, and .netrc / environment settings are ignored."""
    import requests
    from http.cookiejar import DefaultCookiePolicy
    s = requests.Session()
    s.trust_env = False                                  # no .netrc credentials, no env proxies
    s.cookies.set_policy(DefaultCookiePolicy(allowed_domains=[]))   # accept no cookies
    return s


class PublicClient:
    """No-login downloads by plain HTTPS, same interface as DriveClient.

    Redirects are followed by hand, one at a time, and only to allowed hosts. A
    redirect to the Google sign-in host is never followed (no_access). Only the
    large-file warning page is confirmed, on the same allowed hosts."""

    SIGN_IN_HOSTS = {"accounts.google.com"}
    MAX_HOPS = 8
    MAX_PAGE = 2 * 1024 * 1024

    def __init__(self, allowed_hosts, session=None, timeout: float = 60):
        self.allowed = {h.lower() for h in allowed_hosts}
        self.session = session if session is not None else plain_session()
        self.timeout = timeout

    def metadata(self, file_id: str) -> dict:
        return {"public": True}                          # no metadata without the API

    @staticmethod
    def start_url(file_id: str, kind: str) -> str:
        if kind in ("document", "presentation", "drawings"):
            return f"https://docs.google.com/{kind}/d/{file_id}/export?format=pdf"
        return f"https://drive.usercontent.google.com/download?id={file_id}&export=download"

    def _check_host(self, url: str) -> None:
        u = urlparse(url)
        host = (u.hostname or "").lower()
        if u.scheme != "https":
            raise PublicError("failed", "non-https redirect")
        if host in self.allowed:
            return
        if host in self.SIGN_IN_HOSTS:
            raise PublicError("no_access", "sign-in page")
        if host.endswith("google.com") and u.path.startswith("/sorry"):
            raise PublicError("blocked", "unusual-traffic page")
        raise PublicError("failed", f"redirect to a host not allowed ({host})")

    def _read(self, first: bytes, chunks, limit: int) -> bytes:
        buf = bytearray(first)
        for c in chunks:
            buf += c
            if len(buf) >= limit:
                break
        return bytes(buf)

    def download(self, file_id: str, meta: dict, dest: Path, max_bytes: int) -> int:
        kind = meta.get("kind", "file")
        if kind == "spreadsheets":
            raise PublicError("unsupported_type", "spreadsheet link")
        url = self.start_url(file_id, kind)
        confirmed = False
        for _ in range(self.MAX_HOPS):
            self._check_host(url)
            r = self.session.get(url, allow_redirects=False, stream=True, timeout=self.timeout,
                                 headers={"Accept": "*/*"})
            try:
                code = int(r.status_code)
                if code in (301, 302, 303, 307, 308):
                    from urllib.parse import urljoin
                    loc = r.headers.get("Location") or r.headers.get("location")
                    if not loc:
                        raise PublicError("failed", f"HTTP {code} without a location")
                    url = urljoin(url, loc)
                    continue
                if code in (404, 410):
                    raise PublicError("dead_link", f"HTTP {code}")
                if code == 429 or code >= 500:
                    raise PublicError("retry", f"HTTP {code}")
                chunks = r.iter_content(chunk_size=64 * 1024)
                first = b""
                for c in chunks:
                    if c:
                        first = c
                        break
                if code in (401, 403):
                    page = classify_page(self._read(first, chunks, self.MAX_PAGE))
                    raise PublicError("blocked" if page == "blocked" else "no_access",
                                      f"HTTP {code} ({page} page)")
                if code != 200:
                    raise PublicError("failed", f"HTTP {code}")
                ctype = (r.headers.get("Content-Type") or "").lower()
                ext = sniff_ext(first[:16])
                if ext is None and ("text/html" in ctype or first.lstrip()[:1] == b"<"):
                    body = self._read(first, chunks, self.MAX_PAGE)
                    page = classify_page(body)
                    if page == "confirm" and not confirmed:
                        nxt = confirm_url(body, url)
                        if nxt is None:
                            raise PublicError("failed", "large-file page without a download form")
                        url, confirmed = nxt, True
                        continue
                    if page in ("blocked", "no_access"):
                        raise PublicError(page, f"{page} page")
                    raise PublicError("failed", "unexpected HTML page"
                                      + (" after confirming" if confirmed else ""))
                if ext is None:
                    raise PublicError("unsupported_type", f"not a PDF or image ({ctype or 'no type'})")
                length = r.headers.get("Content-Length")
                if length and length.isdigit() and int(length) > max_bytes:
                    raise TooLarge()
                written = len(first)
                with open(dest, "wb") as fh:
                    fh.write(first)
                    for c in chunks:
                        if not c:
                            continue
                        written += len(c)
                        if written > max_bytes:
                            raise TooLarge()
                        fh.write(c)
                if written > max_bytes:
                    raise TooLarge()
                return written
            finally:
                r.close()
        raise PublicError("failed", "too many redirects")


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
        if meta.get("public"):
            meta = dict(meta, kind=e.kind)
            part = s.out_dir / f"{e.file_id}.part"

            def attempt_public():
                try:
                    return client.download(e.file_id, meta, part, s.max_bytes)
                except BaseException:
                    part.unlink(missing_ok=True)
                    raise

            got = with_retry(attempt_public, s.attempts, sleep)
            if got <= 0:
                part.unlink(missing_ok=True)
                return "empty", ""
            with open(part, "rb") as fh:
                ext = sniff_ext(fh.read(16)) or "bin"
            final = s.out_dir / f"{e.file_id}.{ext}"
            os.replace(part, final)
            return "downloaded", rel(final)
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
        if kind == "blocked":
            raise BlockedAbort() from exc
        if kind in ("too_large", "no_access", "dead_link", "unsupported_type"):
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
        try:
            e.status, e.local_file = download_one(client, e, s, sleep)
        except BlockedAbort:
            e.status = "blocked"
            out(f"[{e.index}/{total}] blocked")
            raise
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
    # The total is a self-test for the known workbooks: only checked when exactly they run.
    known = {w["name"] for w in cfg["workbooks"]}
    exp_total = cfg.get("expected_total") if {st.name for st in stats} == known else None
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


def workbook_paths(args_paths: list[Path] | None, cfg: dict, base: Path
                   ) -> list[tuple[str, Path, str | None]]:
    """(name, path, sheet or None) per workbook: --workbook files and folders, else
    the known workbooks in config.yaml. Known files keep their configured name and
    sheet."""
    known = {(base / w["file"]).resolve(): (w["name"], w.get("sheet"))
             for w in cfg["workbooks"]}
    if not args_paths:
        return [(w["name"], base / w["file"], w.get("sheet")) for w in cfg["workbooks"]]
    files: list[Path] = []
    for p in args_paths:
        p = p if p.is_absolute() else Path.cwd() / p
        if p.is_dir():
            found = sorted(x for x in p.glob("*.xlsx") if not x.name.startswith("~$"))
            if not found:
                raise SystemExit(f"No .xlsx workbooks in folder {p.name}")
            files += found
        elif p.is_file():
            files.append(p)
        else:
            raise SystemExit(f"Workbook not found: {p.name}")
    out, seen, names = [], set(), set()
    for f in files:
        r = f.resolve()
        if r in seen:
            continue
        seen.add(r)
        name, sheet = known.get(r, (f.stem, None))
        if name in names:
            raise SystemExit(f"Two workbooks would both be called '{name}'; rename one.")
        names.add(name)
        out.append((name, f, sheet))
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--config", type=Path, default=ROOT / "config.yaml")
    ap.add_argument("--workbook", type=Path, action="append", metavar="PATH",
                    help="workbook file or folder of workbooks (repeatable); "
                         "default: the known workbooks in config.yaml")
    ap.add_argument("--no-login", action="store_true",
                    help="download public ('anyone with the link') files without signing in")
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
    if args.from_zip and args.no_login:
        ap.error("--from-zip and --no-login can't be combined")

    for name in ("googleapiclient", "google_auth_oauthlib", "google", "urllib3", "httplib2"):
        logging.getLogger(name).setLevel(logging.CRITICAL)   # their logs can contain URLs

    cfg = yaml.safe_load(args.config.read_text(encoding="utf-8"))["declarations"]
    base = args.config.resolve().parent
    out_dir = base / cfg["output_dir"]
    csv_path = base / cfg["mapping_csv"]
    rows_path = base / cfg["rows_csv"]
    log_path = base / cfg["error_log"]
    env_path = base / ".env"
    ensure_ignored([f"{cfg['output_dir']}/probe", cfg["mapping_csv"], cfg["rows_csv"],
                    cfg["error_log"], ".env"])

    allowed = {h.lower() for h in cfg["allowed_hosts"]}
    header_names = cfg.get("header_names") or ["Declaration"]
    search_rows = int(cfg.get("header_search_rows", 5))
    stats = []
    for name, path, only_sheet in workbook_paths(args.workbook, cfg, base):
        sheet, column, header_row = find_declaration_column(path, header_names, search_rows,
                                                            only_sheet)
        stats.append(collect_workbook(path, name, sheet, column, header_names, header_row,
                                      allowed))
    entries = merge(stats)
    counts_ok = print_counts(stats, entries, cfg)
    write_rows_csv(stats, rows_path)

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
        print("Stopped before any network request: counts differ from config.yaml (see "
              "above). Check the workbooks, or re-run with --yes to continue anyway.")
        return 1

    max_bytes = int(float(cfg["max_file_mb"]) * 1024 * 1024)
    blocked = False
    try:
        if args.from_zip:
            import_from_zips(entries, args.from_zip, args.id_list, out_dir, max_bytes)
        else:
            s = Settings(out_dir, max_bytes, float(cfg["request_delay_s"]),
                         int(cfg["max_retries"]), ErrorLog(log_path))
            if args.no_login:
                factory = lambda: PublicClient(allowed)          # noqa: E731
            else:
                factory = lambda: DriveClient(get_credentials(env_path))   # noqa: E731
            process(entries, factory, s, args.limit)
    except AuthAbort:
        print("Stopped: Google sign-in was rejected mid-run. Delete the "
              f"{ENV_TOKEN} line from .env and run again.")
    except BlockedAbort:
        blocked = True
        print("STOPPED: Google answered with a quota or 'unusual traffic' page. Downloads "
              "from this machine are being blocked; nothing was worked around. Wait (usually "
              "24 hours) or use the login mode or the zip fallback.")
    except KeyboardInterrupt:
        print("Interrupted.")
    finally:
        write_csv(entries, csv_path)
        print_summary(entries)
        print(f"Mapping written to {cfg['mapping_csv']}")
    if blocked:
        return 4
    return 0 if all(e.status in OK_STATUSES or e.status == "not_attempted"
                    for e in entries) else 2


def run_main(argv=None) -> int:
    """main() that never echoes an unexpected error (used by the CLI and the pipeline)."""
    try:
        return main(argv)
    except SystemExit:
        raise
    except Exception as exc:                     # never echo the message: it may hold an ID/URL
        ErrorLog(ROOT / "work" / "declaration_errors.log")(0, exc)
        print(f"Stopped: {type(exc).__name__}. Details in work/declaration_errors.log")
        return 3


if __name__ == "__main__":
    sys.exit(run_main())
