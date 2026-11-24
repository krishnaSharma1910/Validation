"""Unit tests for tools/download_declarations.py.

Fully offline: Drive is replaced by a fake client and every file ID is synthetic.
Nothing touches the network, a Google account or real data.

    python -m unittest discover -s tests -p "test_*.py"
"""

import csv
import io
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))

import download_declarations as dd  # noqa: E402

ALLOWED = {"drive.google.com", "docs.google.com"}


def fid(tag: str) -> str:
    """Synthetic Drive-style ID (33 chars)."""
    return ("SYNTH" + tag + "x" * 40)[:33]


A, B, C, D, E_, F, G = (fid(t) for t in "ABCDEFG")


def file_url(i):
    return f"https://drive.google.com/file/d/{i}/view?usp=sharing"


class FakeHttpError(Exception):
    def __init__(self, status, content=b""):
        super().__init__(f"HTTP {status} for https://www.googleapis.com/drive/v3/files/...")
        self.resp = type("R", (), {"status": status})()
        self.content = content


class FakeClient:
    """metadata: id -> dict; data: id -> bytes; fail: id -> list of exceptions to raise first."""

    def __init__(self, metadata, data, fail=None, download_fail=None):
        self.meta, self.data = metadata, data
        self.fail = {k: list(v) for k, v in (fail or {}).items()}
        self.download_fail = {k: list(v) for k, v in (download_fail or {}).items()}
        self.calls = []

    def metadata(self, file_id):
        self.calls.append(("meta", file_id))
        if self.fail.get(file_id):
            raise self.fail[file_id].pop(0)
        return self.meta[file_id]

    def download(self, file_id, meta, dest, max_bytes):
        self.calls.append(("download", file_id))
        with open(dest, "wb") as fh:
            fh.write(b"partial")
            if self.download_fail.get(file_id):
                raise self.download_fail[file_id].pop(0)
            body = self.data[file_id]
            if len(body) > max_bytes:
                raise dd.TooLarge()
            fh.seek(0)
            fh.truncate()
            fh.write(body)
        return dest.stat().st_size


def entries_for(*ids):
    return [dd.Entry(i + 1, x, ["CINI"], 1) for i, x in enumerate(ids)]


class ParseLinkTests(unittest.TestCase):
    def test_file_forms(self):
        for url in [file_url(A),
                    f"https://drive.google.com/open?id={A}",
                    f"https://drive.google.com/uc?id={A}&export=download",
                    f"https://drive.google.com/u/0/file/d/{A}/view",
                    f"http://drive.google.com/file/d/{A}",
                    f"https://docs.google.com/document/d/{A}/edit"]:
            self.assertEqual(dd.parse_link(url, ALLOWED), ("file", A), url)

    def test_rejections(self):
        self.assertEqual(dd.parse_link(f"https://drive.google.com/drive/folders/{A}", ALLOWED),
                         ("folder", None))
        for url in [f"https://evil.example/file/d/{A}",
                    f"https://drive.google.com.evil.example/file/d/{A}",
                    f"https://drive.google.com@evil.example/file/d/{A}"]:
            self.assertEqual(dd.parse_link(url, ALLOWED)[0], "other_host", url)
        for url in ["https://drive.google.com/file/d/short/view",
                    f"ftp://drive.google.com/file/d/{A}",
                    "https://drive.google.com/drive/my-drive"]:
            self.assertEqual(dd.parse_link(url, ALLOWED)[0], "unrecognised", url)


class CollectTests(unittest.TestCase):
    def make_book(self, folder: Path, header="Declaration"):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"], ws["C1"] = "Name", header
        rows = [
            file_url(A),                                   # value
            ("Declaration form", file_url(B)),             # text + hyperlink only
            file_url(A) + " ",                             # repeat of A
            f'=HYPERLINK("{file_url(C)}","form")',         # formula
            f"https://drive.google.com/drive/folders/{E_}",  # folder
            f"https://evil.example/file/d/{F}",            # other host
            None,                                          # empty
            "submitted on paper",                          # text, no link
            (file_url(D), file_url(D)),                    # value + same hyperlink
        ]
        for r, item in enumerate(rows, start=2):
            cell = ws.cell(row=r, column=3)
            if isinstance(item, tuple):
                cell.value, cell.hyperlink = item
            else:
                cell.value = item
        path = folder / "book.xlsx"
        wb.save(path)
        return path

    def test_collect(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = self.make_book(Path(tmp))
            st = dd.collect_workbook(path, "T", "Data", "C", "Declaration", 1, ALLOWED)
        self.assertEqual(st.order, [A, B, C, D])
        self.assertEqual(st.from_values, {A, D})
        self.assertEqual(st.from_hyperlinks - st.from_values, {B})
        self.assertEqual(st.from_formulas, {C})
        self.assertEqual(st.row_counts[A], 2)
        self.assertEqual(st.row_counts[D], 1)
        self.assertEqual(st.rows_with_declaration, 8)
        self.assertEqual((st.folder_links, st.other_host_links), (1, 1))
        self.assertEqual(st.rows_without_file_link, 3)

    def test_header_mismatch_stops(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = self.make_book(Path(tmp), header="Something else")
            with self.assertRaises(SystemExit):
                dd.collect_workbook(path, "T", "Data", "C", "Declaration", 1, ALLOWED)

    def test_merge_across_workbooks(self):
        s1, s2 = dd.WorkbookStats("CINI"), dd.WorkbookStats("SWASTI")
        s1.order, s1.row_counts = [A, B], {A: 2, B: 1}
        s2.order, s2.row_counts = [B, C], {B: 3, C: 1}
        entries = dd.merge([s1, s2])
        self.assertEqual([(e.index, e.file_id) for e in entries], [(1, A), (2, B), (3, C)])
        self.assertEqual(entries[1].workbooks, ["CINI", "SWASTI"])
        self.assertEqual(entries[1].row_count, 4)


class ProcessTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.out_dir = Path(self.tmp.name) / "decl"
        self.log_path = Path(self.tmp.name) / "errors.log"
        self.sleeps = []
        self.s = dd.Settings(self.out_dir, 100, 0.5, 3, dd.ErrorLog(self.log_path))

    def tearDown(self):
        self.tmp.cleanup()

    def run_process(self, entries, client, limit=None):
        factory_calls = []

        def factory():
            factory_calls.append(1)
            return client

        buf = io.StringIO()
        with redirect_stdout(buf):
            dd.process(entries, factory, self.s, limit, sleep=self.sleeps.append)
            dd.print_summary(entries)
        return buf.getvalue(), factory_calls

    def test_statuses(self):
        pdf = {"mimeType": "application/pdf", "fileExtension": "pdf", "size": "5"}
        client = FakeClient(
            metadata={A: pdf,
                      B: {"mimeType": "image/jpeg", "size": "3"},            # no extension
                      C: pdf,
                      D: {"mimeType": "application/pdf", "size": "500"},    # too large
                      E_: pdf, F: pdf,
                      G: {"mimeType": dd.FOLDER_MIME}},
            data={A: b"%PDF1", B: b"jpg", C: b"x" * 5, E_: b"%PDF1", F: b"12"},
            fail={C: [FakeHttpError(503), FakeHttpError(429)],
                  E_: [FakeHttpError(404)], F: [FakeHttpError(403, b"forbidden")]})
        entries = entries_for(A, B, C, D, E_, F, G)
        out, _ = self.run_process(entries, client)
        status = {e.file_id: e.status for e in entries}
        self.assertEqual(status, {A: "downloaded", B: "downloaded", C: "downloaded",
                                  D: "too_large", E_: "dead_link", F: "no_access",
                                  G: "is_folder"})
        self.assertEqual((self.out_dir / f"{A}.pdf").read_bytes(), b"%PDF1")
        self.assertTrue((self.out_dir / f"{B}.jpg").is_file())
        self.assertEqual(list(self.out_dir.glob("*.part")), [])
        self.assertIn("too_large: #4", out)
        self.assertIn("no_access: #6", out)
        # delay between the 7 files (6) + 2 retry back-offs for C
        self.assertEqual(self.sleeps.count(0.5), 6)
        self.assertEqual(len(self.sleeps), 8)
        for x in (A, B, C, D, E_, F, G):
            self.assertNotIn(x, out)                   # IDs never reach the console
        self.assertNotIn("googleapis", out)
        self.assertIn(E_, self.log_path.read_text())   # full detail only in the log

    def test_too_large_while_streaming_and_size_checks(self):
        client = FakeClient(
            metadata={A: {"mimeType": "application/pdf"},                  # size unknown
                      B: {"mimeType": "application/pdf", "size": "9"},
                      C: {"mimeType": "application/pdf", "size": "0"},
                      D: {"mimeType": "application/pdf"}},
            data={A: b"y" * 101, B: b"short", D: b""})
        entries = entries_for(A, B, C, D)
        out, _ = self.run_process(entries, client)
        self.assertEqual([e.status for e in entries],
                         ["too_large", "size_mismatch", "empty", "empty"])
        self.assertEqual(list(self.out_dir.iterdir()), [])
        self.assertIn("too_large: #1", out)

    def test_retry_gives_up_and_part_removed(self):
        client = FakeClient(metadata={A: {"mimeType": "application/pdf", "size": "3"}},
                            data={A: b"abc"},
                            download_fail={A: [ConnectionError("reset")] * 5})
        entries = entries_for(A)
        self.run_process(entries, client)
        self.assertEqual(entries[0].status, "failed")
        self.assertEqual([c for c in client.calls if c[0] == "download"], [("download", A)] * 3)
        self.assertEqual(list(self.out_dir.iterdir()), [])

    def test_skip_existing_and_limit(self):
        self.out_dir.mkdir(parents=True)
        (self.out_dir / f"{A}.pdf").write_bytes(b"done")
        pdf = {"mimeType": "application/pdf", "size": "2"}
        client = FakeClient(metadata={B: pdf, C: pdf}, data={B: b"ok", C: b"ok"})
        entries = entries_for(A, B, C)
        out, calls = self.run_process(entries, client, limit=1)
        self.assertEqual([e.status for e in entries],
                         ["skipped_existing", "downloaded", "not_attempted"])
        self.assertEqual(len(calls), 1)
        self.assertNotIn(("meta", A), client.calls)
        self.assertIn("not_attempted (--limit): 1 files", out)

    def test_no_sign_in_when_nothing_to_do(self):
        self.out_dir.mkdir(parents=True)
        (self.out_dir / f"{A}.jpg").write_bytes(b"done")
        _, calls = self.run_process(entries_for(A), client=None)
        self.assertEqual(calls, [])

    def test_auth_error_stops_run(self):
        client = FakeClient(metadata={}, data={}, fail={A: [FakeHttpError(401)]})
        with self.assertRaises(dd.AuthAbort):
            self.run_process(entries_for(A, B), client)


class RetryClassifyTests(unittest.TestCase):
    def test_classify(self):
        self.assertEqual(dd.classify(FakeHttpError(500)), "retry")
        self.assertEqual(dd.classify(FakeHttpError(403, b'{"reason":"userRateLimitExceeded"}')),
                         "retry")
        self.assertEqual(dd.classify(FakeHttpError(403)), "no_access")
        self.assertEqual(dd.classify(FakeHttpError(404)), "dead_link")
        self.assertEqual(dd.classify(FakeHttpError(401)), "auth")
        self.assertEqual(dd.classify(TimeoutError()), "retry")
        self.assertEqual(dd.classify(ValueError()), "failed")

    def test_real_http_error_if_installed(self):
        try:
            import httplib2
            from googleapiclient.errors import HttpError
        except ImportError:
            self.skipTest("google client libraries not installed")
        self.assertEqual(dd.classify(HttpError(httplib2.Response({"status": 404}), b"")),
                         "dead_link")
        self.assertEqual(dd.classify(HttpError(httplib2.Response({"status": 503}), b"")),
                         "retry")

    def test_host_check(self):
        dd.check_host("https://www.googleapis.com/drive/v3/files/x?alt=media")
        with self.assertRaises(RuntimeError):
            dd.check_host("https://drive.google.com.evil.example/x")


class EnvTests(unittest.TestCase):
    def test_read_and_update(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / ".env"
            p.write_text("# comment\nOTHER=1\nGOOGLE_OAUTH_CLIENT_ID=\"cid\"\n"
                         "GOOGLE_OAUTH_REFRESH_TOKEN=old\n", encoding="utf-8")
            self.assertEqual(dd.read_env(p)["GOOGLE_OAUTH_CLIENT_ID"], "cid")
            dd.set_env_value(p, dd.ENV_TOKEN, "new")
            text = p.read_text(encoding="utf-8")
            self.assertIn("OTHER=1", text)
            self.assertIn("# comment", text)
            self.assertEqual(text.count(dd.ENV_TOKEN), 1)
            self.assertEqual(dd.read_env(p)[dd.ENV_TOKEN], "new")

    def test_missing_credentials_stop_without_secrets(self):
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(SystemExit) as cm:
                dd.get_credentials(Path(tmp) / ".env")
        self.assertIn("not configured", str(cm.exception))


class ZipFallbackTests(unittest.TestCase):
    def test_import(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            zpath = tmp / "owner.zip"
            with zipfile.ZipFile(zpath, "w") as zf:
                zf.writestr("Folder 1/form a.pdf", b"%PDF-a")
                zf.writestr("../../escape.JPG", b"jpgdata")       # traversal name
                zf.writestr("Folder 2/big.pdf", b"z" * 200)
                zf.writestr("Folder 2/same.pdf", b"s")
                zf.writestr("Folder 2/unlisted.pdf", b"u")
            ids = tmp / "ids.csv"
            with open(ids, "w", newline="", encoding="utf-8") as fh:
                w = csv.writer(fh)
                w.writerow(["file_name", "file_id"])
                w.writerows([["form a.pdf", A], ["escape.JPG", B], ["big.pdf", C],
                             ["same.pdf", D], ["same.pdf", E_], ["never zipped.pdf", F]])
            out_dir = tmp / "decl"
            entries = entries_for(A, B, C, D, E_, F, G)
            buf = io.StringIO()
            with redirect_stdout(buf):
                dd.import_from_zips(entries, [zpath], ids, out_dir, 100)
            status = {e.file_id: e.status for e in entries}
            self.assertEqual(status, {A: "from_zip", B: "from_zip", C: "too_large",
                                      D: "ambiguous_name", E_: "ambiguous_name",
                                      F: "missing", G: "missing"})
            self.assertEqual((out_dir / f"{A}.pdf").read_bytes(), b"%PDF-a")
            self.assertTrue((out_dir / f"{B}.jpg").is_file())
            self.assertFalse((tmp.parent / "escape.JPG").exists())
            self.assertEqual(sorted(p.name for p in out_dir.iterdir()),
                             sorted([f"{A}.pdf", f"{B}.jpg"]))
            for x in (A, B, C, D):
                self.assertNotIn(x, buf.getvalue())


class CsvTests(unittest.TestCase):
    def test_write_csv(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "work" / "map.csv"
            e = dd.Entry(1, A, ["CINI", "SWASTI"], 3, "samples/declarations/x.pdf", "downloaded")
            dd.write_csv([e], p)
            with open(p, encoding="utf-8") as fh:
                rows = list(csv.reader(fh))
        self.assertEqual(rows[0], ["index", "workbook", "row_count", "file_id", "local_file",
                                   "status"])
        self.assertEqual(rows[1], ["1", "CINI+SWASTI", "3", A, "samples/declarations/x.pdf",
                                   "downloaded"])


# --------------------------------------------------------------------------- no-login

PUB_HOSTS = {"drive.google.com", "docs.google.com", "drive.usercontent.google.com"}
PDF = b"%PDF-1.7\n" + b"0" * 50
JPG = b"\xff\xd8\xff\xe0" + b"1" * 50
SIGN_IN = "https://accounts.google.com/ServiceLogin?continue=https://drive.google.com/x"
WARNING_PAGE = (b"<!DOCTYPE html><html><head><title>Google Drive - Virus scan warning</title>"
                b"</head><body><p>Google Drive can't scan this file for viruses.</p>"
                b'<form id="download-form" action="https://drive.usercontent.google.com/download"'
                b' method="get"><input type="submit" value="Download anyway">'
                b'<input type="hidden" name="id" value="IDX"><input type="hidden" name="export"'
                b' value="download"><input type="hidden" name="confirm" value="t">'
                b'<input type="hidden" name="uuid" value="u-1"></form></body></html>')
EVIL_WARNING = WARNING_PAGE.replace(b"https://drive.usercontent.google.com/download",
                                    b"https://evil.example/download")
QUOTA_PAGE = (b"<html><body><p>Sorry, you can't view or download this file at this time.</p>"
              b"<p>Too many users have viewed or downloaded this file recently.</p></body></html>")
ACCESS_PAGE = (b"<html><head><title>Google Drive</title></head><body>You need access. "
               b"<button>Request access</button></body></html>")
OTHER_PAGE = b"<html><body><h1>Something unexpected</h1></body></html>"


class FakeResp:
    def __init__(self, status, body=b"", headers=None):
        self.status_code = status
        self.body = body
        self.headers = dict(headers or {})
        if body and "Content-Type" not in self.headers:
            self.headers["Content-Type"] = ("text/html; charset=utf-8"
                                            if body.lstrip()[:1] == b"<"
                                            else "application/octet-stream")
        self.closed = False

    def iter_content(self, chunk_size=1):
        for i in range(0, len(self.body), 7):            # small chunks
            yield self.body[i:i + 7]

    def close(self):
        self.closed = True


def redirect(to):
    return FakeResp(302, headers={"Location": to})


class FakeSession:
    """Answers by file ID (and 'confirm' for the second step); records every URL."""

    def __init__(self, script):
        self.script = {k: list(v) for k, v in script.items()}
        self.urls, self.kwargs = [], []

    def get(self, url, **kw):
        from urllib.parse import parse_qs, urlparse
        self.urls.append(url)
        self.kwargs.append(kw)
        u = urlparse(url)
        q = parse_qs(u.query)
        key = (q.get("id") or [""])[0] or url
        if "confirm" in q:
            key = key + ":confirm"
        if key not in self.script:
            key = next(k for k in self.script if k in url)
        return self.script[key].pop(0)


class PublicClientTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.out_dir = Path(self.tmp.name) / "decl"
        self.log_path = Path(self.tmp.name) / "errors.log"
        self.sleeps = []
        self.s = dd.Settings(self.out_dir, 1000, 0.5, 3, dd.ErrorLog(self.log_path))

    def tearDown(self):
        self.tmp.cleanup()

    def run_public(self, script, ids, limit=None, kinds=None):
        session = FakeSession(script)
        client = dd.PublicClient(PUB_HOSTS, session=session)
        entries = entries_for(*ids)
        for e in entries:
            e.kind = (kinds or {}).get(e.file_id, "file")
        buf = io.StringIO()
        with redirect_stdout(buf):
            try:
                dd.process(entries, lambda: client, self.s, limit, sleep=self.sleeps.append)
            finally:
                dd.print_summary(entries)
        return entries, session, buf.getvalue()

    def status(self, entries):
        return {e.file_id: e.status for e in entries}

    def test_every_status(self):
        script = {
            A: [FakeResp(200, PDF)],                                   # PDF
            B: [redirect(f"https://drive.usercontent.google.com/download?id={B}&x=1"),
                FakeResp(200, JPG)],                                   # same-host redirect
            C: [FakeResp(404)],
            D: [FakeResp(410)],
            E_: [redirect(SIGN_IN)],                                   # sign-in: not followed
            F: [FakeResp(403, ACCESS_PAGE)],
            G: [FakeResp(200, ACCESS_PAGE)],                           # request-access page
        }
        entries, session, out = self.run_public(script, [A, B, C, D, E_, F, G])
        self.assertEqual(self.status(entries),
                         {A: "downloaded", B: "downloaded", C: "dead_link", D: "dead_link",
                          E_: "no_access", F: "no_access", G: "no_access"})
        self.assertEqual((self.out_dir / f"{A}.pdf").read_bytes(), PDF)
        self.assertEqual((self.out_dir / f"{B}.jpg").read_bytes(), JPG)
        self.assertFalse(any("accounts.google.com" in u for u in session.urls))
        self.assertNotIn("not_found", out)
        for x in (A, B, C, D, E_, F, G):
            self.assertNotIn(x, out)
        self.assertEqual(list(self.out_dir.glob("*.part")), [])

    def test_no_cookies_or_credentials_sent(self):
        _, session, _ = self.run_public({A: [FakeResp(200, PDF)]}, [A])
        for kw in session.kwargs:
            self.assertFalse(kw.get("allow_redirects"))
            self.assertNotIn("cookies", kw)
            self.assertNotIn("auth", kw)
            self.assertNotIn("Cookie", kw.get("headers") or {})
            self.assertNotIn("Authorization", kw.get("headers") or {})
        real = dd.plain_session()
        self.assertFalse(real.trust_env)                         # no .netrc credentials
        self.assertEqual(tuple(real.cookies.get_policy().allowed_domains()), ())   # no cookies kept
        from http.cookiejar import Cookie
        import urllib.request
        c = Cookie(0, "NID", "abc", None, False, ".google.com", True, True, "/", True,
                   True, None, False, None, None, {})
        req = urllib.request.Request("https://drive.google.com/x")
        self.assertFalse(real.cookies.get_policy().set_ok(c, req))

    def test_large_file_warning_confirmed_on_same_host(self):
        script = {A: [FakeResp(200, WARNING_PAGE.replace(b"IDX", A.encode()))],
                  A + ":confirm": [FakeResp(200, PDF)]}
        entries, session, _ = self.run_public(script, [A])
        self.assertEqual(entries[0].status, "downloaded")
        self.assertIn("confirm=t", session.urls[1])
        self.assertTrue(session.urls[1].startswith("https://drive.usercontent.google.com/"))

    def test_warning_pointing_elsewhere_is_refused(self):
        entries, session, _ = self.run_public({A: [FakeResp(200, EVIL_WARNING)]}, [A])
        self.assertEqual(entries[0].status, "failed")
        self.assertFalse(any("evil.example" in u for u in session.urls))
        self.assertIn("not allowed", self.log_path.read_text())

    def test_retry_then_success_and_give_up(self):
        script = {A: [FakeResp(429), FakeResp(503), FakeResp(200, PDF)],
                  B: [FakeResp(500)] * 5}
        entries, session, _ = self.run_public(script, [A, B])
        self.assertEqual(self.status(entries), {A: "downloaded", B: "failed"})
        self.assertEqual(sum(B in u for u in session.urls), 3)  # max_retries attempts
        self.assertEqual(self.sleeps.count(0.5), 1)            # delay between the two files

    def test_unexpected_html_and_non_pdf(self):
        script = {A: [FakeResp(200, OTHER_PAGE)],
                  B: [FakeResp(200, b"PK\x03\x04docx-ish-zip-bytes")],
                  C: [FakeResp(200, PDF, {"Content-Length": "5000"})]}
        entries, _, _ = self.run_public(script, [A, B, C])
        self.assertEqual(self.status(entries),
                         {A: "failed", B: "unsupported_type", C: "too_large"})
        self.assertEqual(list(self.out_dir.iterdir()), [])

    def test_quota_page_stops_the_run(self):
        script = {A: [FakeResp(200, PDF)], B: [FakeResp(200, QUOTA_PAGE)],
                  C: [FakeResp(200, PDF)]}
        with self.assertRaises(dd.BlockedAbort):
            self.run_public(script, [A, B, C])
        self.assertTrue((self.out_dir / f"{A}.pdf").is_file())
        self.assertFalse((self.out_dir / f"{C}.pdf").exists())

    def test_unusual_traffic_redirect_is_blocked(self):
        script = {A: [redirect("https://www.google.com/sorry/index?continue=x")]}
        with self.assertRaises(dd.BlockedAbort):
            self.run_public(script, [A])

    def test_google_doc_exported_and_sheet_skipped(self):
        script = {f"/document/d/{A}/export": [FakeResp(200, PDF)]}
        entries, session, _ = self.run_public(script, [A, B],
                                              kinds={A: "document", B: "spreadsheets"})
        self.assertEqual(self.status(entries), {A: "downloaded", B: "unsupported_type"})
        self.assertTrue(session.urls[0].startswith("https://docs.google.com/document/"))

    def test_limit_and_resume(self):
        self.out_dir.mkdir(parents=True)
        (self.out_dir / f"{A}.pdf").write_bytes(PDF)
        script = {B: [FakeResp(200, PDF)], C: [FakeResp(200, PDF)]}
        entries, session, out = self.run_public(script, [A, B, C], limit=1)
        self.assertEqual([e.status for e in entries],
                         ["skipped_existing", "downloaded", "not_attempted"])
        self.assertEqual(len(session.urls), 1)
        self.assertIn("not_attempted (--limit): 1 files", out)
        entries, session, _ = self.run_public(script, [A, B, C])          # resume
        self.assertEqual([e.status for e in entries],
                         ["skipped_existing", "skipped_existing", "downloaded"])
        self.assertEqual(len(session.urls), 1)


class PageTests(unittest.TestCase):
    def test_classify_page(self):
        self.assertEqual(dd.classify_page(WARNING_PAGE), "confirm")
        self.assertEqual(dd.classify_page(QUOTA_PAGE), "blocked")
        self.assertEqual(dd.classify_page(ACCESS_PAGE), "no_access")
        self.assertEqual(dd.classify_page(OTHER_PAGE), "unknown")

    def test_sniff(self):
        self.assertEqual(dd.sniff_ext(PDF), "pdf")
        self.assertEqual(dd.sniff_ext(JPG), "jpg")
        self.assertEqual(dd.sniff_ext(b"\x89PNG\r\n\x1a\nxxxx"), "png")
        self.assertIsNone(dd.sniff_ext(b"<html>"))


# --------------------------------------------------------------------------- workbooks

def book(path: Path, sheets: dict):
    """sheets: name -> {(row, col): value}."""
    import openpyxl
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, cells in sheets.items():
        ws = wb.create_sheet(name)
        for (r, c), v in cells.items():
            ws.cell(row=r, column=c).value = v
    wb.save(path)
    return path


class HeaderAndWorkbookTests(unittest.TestCase):
    NAMES = ["Declaration", "Declaration Form", "Declaration Link"]

    def test_found_on_any_sheet_and_column(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = book(Path(tmp) / "a.xlsx", {"Notes": {(1, 1): "hello"},
                                            "Data": {(2, 1): "Name",
                                                     (2, 7): "  declaration  FORM "}})
            self.assertEqual(dd.find_declaration_column(p, self.NAMES), ("Data", "G", 2))

    def test_missing_or_twice_stops_naming_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = book(Path(tmp) / "nohdr.xlsx", {"Data": {(1, 1): "Declarations received?"}})
            with self.assertRaises(SystemExit) as cm:
                dd.find_declaration_column(p, self.NAMES)
            self.assertIn("nohdr.xlsx", str(cm.exception))
            p = book(Path(tmp) / "twice.xlsx", {"A": {(1, 3): "Declaration"},
                                                "B": {(1, 2): "Declaration Link"}})
            with self.assertRaises(SystemExit) as cm:
                dd.find_declaration_column(p, self.NAMES)
            self.assertIn("twice.xlsx", str(cm.exception))
            self.assertEqual(dd.find_declaration_column(p, self.NAMES, sheet="B"),
                             ("B", "B", 1))

    def test_usp_variants_collapse_and_rows_recorded(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = book(Path(tmp) / "u.xlsx", {"S": {
                (1, 2): "Declaration",
                (2, 2): f"https://drive.google.com/file/d/{A}/view?usp=sharing",
                (3, 2): f"https://drive.google.com/file/d/{A}/view?usp=drive_link",
                (4, 2): f"https://drive.google.com/open?id={A}",
                (5, 2): f"https://drive.google.com/file/d/{B}/view?usp=sharing"}})
            st = dd.collect_workbook(p, "U", "S", "B", self.NAMES, 1, ALLOWED)
            self.assertEqual(st.order, [A, B])
            self.assertEqual(st.rows[A], [2, 3, 4])
            out = Path(tmp) / "rows.csv"
            dd.write_rows_csv([st], out)
            with open(out, encoding="utf-8") as fh:
                rows = list(csv.reader(fh))
            self.assertTrue(rows[1][1].endswith("u.xlsx"))           # workbook path recorded
            self.assertEqual(rows[0], ["workbook", "file", "sheet", "column", "header_row",
                                       "row", "file_id"])
            self.assertEqual(len(rows), 5)


class MainTests(unittest.TestCase):
    """main() end to end on synthetic workbooks; never touches the network."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.base = Path(self.tmp.name)
        self._ignored, self._public = dd.ensure_ignored, dd.PublicClient
        dd.ensure_ignored = lambda paths: None
        self.constructed = []
        test = self

        class NoNetwork:
            def __init__(self, *a, **k):
                test.constructed.append(1)
                raise AssertionError("network client created")

        dd.PublicClient = NoNetwork

    def tearDown(self):
        dd.ensure_ignored, dd.PublicClient = self._ignored, self._public
        self.tmp.cleanup()

    def config(self, expected):
        import yaml
        book(self.base / "one.xlsx", {"S": {(1, 1): "Declaration", (2, 1): file_url(A),
                                            (3, 1): file_url(B)}})
        cfg = {"declarations": {
            "header_names": ["Declaration"], "header_search_rows": 5,
            "workbooks": [{"name": "ONE", "file": "one.xlsx", "expected_files": expected}],
            "expected_total": expected, "output_dir": "decl", "mapping_csv": "w/map.csv",
            "rows_csv": "w/rows.csv", "error_log": "w/err.log", "allowed_hosts": sorted(ALLOWED),
            "max_file_mb": 1, "request_delay_s": 0, "max_retries": 1}}
        path = self.base / "config.yaml"
        path.write_text(yaml.safe_dump(cfg), encoding="utf-8")
        return path

    def test_count_mismatch_stops_before_network(self):
        cfg = self.config(expected=3)
        buf = io.StringIO()
        with redirect_stdout(buf):
            code = dd.main(["--config", str(cfg), "--no-login"])
        self.assertEqual(code, 1)
        self.assertEqual(self.constructed, [])
        self.assertIn("ONE", buf.getvalue())
        self.assertIn("DIFFERENT", buf.getvalue())
        self.assertIn("before any network request", buf.getvalue())

    def test_yes_overrides_mismatch(self):
        cfg = self.config(expected=3)
        with redirect_stdout(io.StringIO()):
            with self.assertRaises(AssertionError):          # reaches the (fake) network
                dd.main(["--config", str(cfg), "--no-login", "--yes"])
        self.assertEqual(self.constructed, [1])

    def test_folder_of_workbooks_and_dry_run(self):
        cfg = self.config(expected=2)
        folder = self.base / "books"
        folder.mkdir()
        book(folder / "two.xlsx", {"X": {(3, 4): "Declaration Form"}})
        book(folder / "three.xlsx", {"Y": {(1, 2): "Declaration", (2, 2): file_url(C)}})
        import yaml
        c = yaml.safe_load(cfg.read_text(encoding="utf-8"))
        c["declarations"]["header_names"] = ["Declaration", "Declaration Form"]
        cfg.write_text(yaml.safe_dump(c), encoding="utf-8")
        buf = io.StringIO()
        with redirect_stdout(buf):
            code = dd.main(["--config", str(cfg), "--workbook", str(folder), "--dry-run"])
        self.assertEqual(code, 0)
        out = buf.getvalue()
        self.assertIn("three: rows with a declaration 1", out)
        self.assertIn("two: rows with a declaration 0", out)
        self.assertNotIn(C, out)


if __name__ == "__main__":
    unittest.main()
