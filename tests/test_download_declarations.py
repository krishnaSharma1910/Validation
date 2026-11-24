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
                                  D: "too_large", E_: "not_found", F: "no_access",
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
        self.assertEqual(dd.classify(FakeHttpError(404)), "not_found")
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
                         "not_found")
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


if __name__ == "__main__":
    unittest.main()
