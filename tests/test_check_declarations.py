"""Unit tests for check_declarations.py. Synthetic data only: invented names and
phone numbers built in code; no real form, workbook or network.

    python -m unittest tests.test_check_declarations
"""
import copy
import sys
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import check_declarations as cd  # noqa: E402

CFG = cd.load_config(ROOT / "config.yaml")["declaration_check"]
TODAY = date(2026, 11, 24)


def ph(n: int) -> str:
    """Synthetic 10-digit mobile number (not a real one)."""
    return "9" + str(n).zfill(9)


def frow(n, name, phone="", scheme="", dob="", page=1):
    cells = {"sr": str(n), "name": name}
    if phone:
        cells["phone"] = phone
    if scheme:
        cells["scheme"] = scheme
    if dob:
        cells["dob"] = dob
    return cd.FormRow(page, cells, 0.95, n)


def form(index=1, rows=(), kind="list", lines=None):
    ff = cd.FormFile(index, f"SYNTH{index}", f"samples/declarations/SYNTH{index}.pdf",
                     "downloaded", kind=kind)
    ff.rows = list(rows)
    ff.columns_found = sorted({c for r in ff.rows for c in r.cells})
    ff.lines = lines if lines is not None else [(r.page, " ".join(r.cells.values()))
                                                for r in ff.rows]
    return ff


def xrow(row, name, phone="", scheme="Pension Scheme", dob=None, file_id="SYNTH1"):
    return cd.ExcelRow("BOOK", "book.xlsx", "Data", row, file_id, name, scheme, dob,
                       cd.norm_phone(phone))


class HelperTests(unittest.TestCase):
    def test_phone(self):
        self.assertEqual(cd.norm_phone(ph(1)), ph(1))
        self.assertEqual(cd.norm_phone(f"+91 {ph(1)[:5]} {ph(1)[5:]}"), ph(1))
        self.assertEqual(cd.norm_phone(float(ph(2))), ph(2))
        self.assertEqual(cd.norm_phone("12345"), "")
        self.assertEqual(cd.norm_phone(f"2 {ph(3)} pension"), ph(3))   # serial no. not glued on
        self.assertEqual(cd.norm_phone(f"{ph(1)} / {ph(2)}"), "")       # two numbers: unclear

    def test_names(self):
        m = CFG["matching"]
        n = lambda s: cd.norm_name(s, m)                                  # noqa: E731
        self.assertEqual(n("Smt. ASHA  Kr. Testname"), ["asha", "kumar", "testname"])
        self.assertEqual(cd.name_similarity(n("Asha Testname"), n("ASHA TESTNAME"))[0], 1.0)
        self.assertEqual(cd.name_similarity(n("Asha Testname"), n("Testname Asha"))[0], 1.0)
        s, t = cd.name_similarity(n("Asha Testname"), n("Asha Testname Ravi Fakename 12"))
        self.assertGreaterEqual(s, 0.95)                                  # glued text ignored
        self.assertEqual(t, 2)
        self.assertLess(cd.name_similarity(n("Asha Testname"), n("Ravi Othername"))[0], 0.6)

    def test_scheme(self):
        s = cd.scheme_similarity
        self.assertGreaterEqual(s("e-sharam", "E-Shram Card Registration"), 0.8)   # spelling
        self.assertGreaterEqual(s("e-sharam", "eShram card"), 0.8)                # joined
        self.assertLess(s("Caste Certificate", "Resident Certificate"), 0.8)       # different
        self.assertLess(s("Income Certificate", "Ration Card"), 0.8)
        self.assertEqual(s("Pension", ""), 0.0)

    def test_dates(self):
        f = CFG["matching"]["dob_formats"]
        self.assertEqual(cd.parse_date_text("05/03/1990", f), (date(1990, 3, 5), ""))
        self.assertEqual(cd.parse_date_text("5-Mar-1990", f), (date(1990, 3, 5), ""))
        self.assertEqual(cd.parse_date_text("31/02/1990", f)[1], "malformed")
        self.assertEqual(cd.check_dob_value(date(2030, 1, 1), "", 1900, TODAY), "in the future")
        self.assertEqual(cd.check_dob_value(date(1850, 1, 1), "", 1900, TODAY), "before 1900")
        self.assertEqual(cd.excel_dob(datetime(1990, 3, 5), f), (date(1990, 3, 5), ""))
        self.assertEqual(cd.excel_dob(33000, f)[1], "a number, not a date")


class MatchTests(unittest.TestCase):
    def setUp(self):
        self.ff = form(rows=[
            frow(1, "Asha Testname", ph(1), "Pension Scheme", "05/03/1990"),
            frow(2, "Ravi Fakename", ph(2), "Ration Card", "01/01/1985"),
            frow(3, "Meena Samplekumari", ph(3), "Pension Scheme", "31/02/1990"),
            frow(4, "Gita", ph(4), "Pension Scheme", "02/02/1992"),
            frow(5, "Totally Different", ph(5), "Pension Scheme", "02/02/1992"),
        ])

    def run_match(self, rows, cfg=CFG):
        return {r.excel.row: r for r in cd.match_rows(rows, self.ff, cfg, TODAY)}

    def test_statuses(self):
        r = self.run_match([
            xrow(10, "Asha Testname", ph(1), dob=datetime(1990, 3, 5)),     # all good
            xrow(11, "Ravi Fakenam", ph(9), "Ration Card"),                 # name ok, phone differs
            xrow(12, "Meena Samplkumri", "", dob=datetime(1990, 2, 1)),     # similar, bad form DOB
            xrow(13, "Gita", ph(4)),                                        # one word + phone
            xrow(14, "Gita", ""),                                           # one word only
            xrow(15, "Kiran Nobody", ph(5)),                                # phone only
            xrow(16, "Kiran Nobody", ph(8)),                                # not found
            xrow(17, "Asha Testname", ph(1), "Housing Scheme"),             # scheme differs
        ])
        self.assertEqual((r[10].status, r[10].result), ("Found", "PASS"))
        self.assertEqual(r[10].phone_match, "exact")
        self.assertEqual(r[10].dob_result, "PASS")
        self.assertEqual(r[11].status, "Found")
        self.assertEqual((r[11].phone_match, r[11].result), ("differs", "FLAG"))
        self.assertTrue(r[11].name_only_match)
        self.assertIn(r[12].status, ("Similar name", "Found"))
        self.assertEqual(r[12].result, "FLAG")
        self.assertIn("DOB on form malformed", "\n".join(r[12].reasons))
        self.assertEqual(r[13].status, "Found")                         # phone backs it up
        self.assertEqual((r[14].status, r[14].result), ("Weak match (short name)", "FLAG"))
        self.assertEqual((r[15].status, r[15].result), ("Found by phone only", "FLAG"))
        self.assertEqual((r[16].status, r[16].result), ("Not found", "FLAG"))   # unmeasured
        self.assertEqual((r[17].scheme_result, r[17].result), ("FLAG", "FLAG"))
        self.assertEqual(r[17].scheme_read, "Pension Scheme")           # shown as read

    def test_not_found_fails_once_measured(self):
        cfg = copy.deepcopy(CFG)
        cfg["measured"] = True
        r = self.run_match([xrow(16, "Kiran Nobody", ph(8))], cfg)
        self.assertEqual(r[16].result, "FAIL")

    def test_values_never_corrected(self):
        r = self.run_match([xrow(11, "Ravi Fakenam", ph(9))])
        self.assertEqual(r[11].form_row.cells["name"], "Ravi Fakename")
        self.assertEqual(r[11].excel.name, "Ravi Fakenam")

    def test_name_outside_table(self):
        self.ff.lines.append((2, "Received from Sunita Placeholder on behalf of all"))
        r = self.run_match([xrow(20, "Sunita Placeholder")])
        self.assertEqual(r[20].status, "Found in text, not in a table row")
        self.assertEqual(r[20].result, "FLAG")

    def test_letter_dead_skipped(self):
        for kind, dl, want in (("letter", "downloaded", "Letter only"),
                               ("skipped", "downloaded", "Skipped (non-English or unreadable)"),
                               ("not_downloaded", "dead_link", "Dead link"),
                               ("not_downloaded", "no_access", "No access"),
                               ("not_checked", "not_attempted", "Not checked")):
            ff = form(kind=kind)
            ff.download_status = dl
            r = cd.match_rows([xrow(1, "Asha Testname")], ff, CFG, TODAY)[0]
            self.assertEqual(r.status, want)
            self.assertIn(r.result, ("FLAG", "FAIL"))
            self.assertNotEqual(r.result, "FAIL")                    # unmeasured: FAIL -> FLAG

    def test_misread_header_columns_reassigned(self):
        # names landed under 'scheme' and schemes under 'name' (header misread)
        people = [("Asha Testname", "Pension Scheme"), ("Ravi Fakename", "Ration Card"),
                  ("Meena Samplekumari", "Labour Card"), ("Kiran Placeholder", "Pension Scheme"),
                  ("Sunil Dummyname", "Ration Card"), ("Lata Examplename", "Labour Card")]
        ff = form(rows=[frow(i, s, ph(30 + i), n) for i, (n, s) in enumerate(people, 1)])
        res = cd.match_rows([xrow(i, n, ph(30 + i), s) for i, (n, s) in enumerate(people, 1)],
                            ff, CFG, TODAY)
        self.assertEqual([r.result for r in res], ["PASS"] * 6)
        self.assertTrue(any("column labels corrected" in n for n in ff.notes))
        self.assertEqual(res[0].form_row.cells["name"], "Asha Testname")   # text unchanged

    def test_letter_text_searched(self):
        ff = form(kind="letter", lines=[(1, "I Asha Testname declare that I received the benefit"),
                                        (1, f"Mobile {ph(77)}")])
        res = cd.match_rows([xrow(1, "Asha Testname"), xrow(2, "Kiran Nobody", ph(77)),
                             xrow(3, "Ravi Absent", ph(78))], ff, CFG, TODAY)
        self.assertEqual([r.status for r in res], ["Found in text, not in a table row"] * 2
                         + ["Letter only"])
        self.assertTrue(all(r.result == "FLAG" for r in res))

    def test_found_in_different_file(self):
        other = form(2, rows=[frow(1, "Kiran Elsewhere", ph(7), "Pension Scheme")])
        res = cd.match_rows([xrow(30, "Kiran Elsewhere", ph(7))], self.ff, CFG, TODAY)
        res += cd.match_rows([], other, CFG, TODAY)
        cd.cross_file(res, {1: self.ff, 2: other}, CFG)
        self.assertEqual(res[0].status, "Found in a different file")
        self.assertEqual(res[0].other_file_index, 2)


class LetterTests(unittest.TestCase):
    def test_read_letter_and_findings(self):
        lines = [(1, "Date: 12/08/2026"), (1, "To whom it may concern"),
                 (1, "This is to certify that 25 beneficiaries were supported."),
                 (1, "Yours faithfully"), (1, "Field Coordinator Testname")]
        L = cd.read_letter(lines, CFG["letter"], CFG["matching"]["dob_formats"])
        self.assertEqual(L["date"], "12/08/2026")
        self.assertEqual(L["declared_count"], 25)
        self.assertTrue(L["signed"])
        self.assertEqual(L["signatory"], "Field Coordinator Testname")
        ff = form(kind="letter")
        ff.letter = L
        found = cd.file_findings(ff, 30, CFG)
        self.assertTrue(any("differs from 30" in r for _, r in found))
        ff.letter = cd.read_letter([(1, "Some text")], CFG["letter"], [])
        reasons = " ".join(r for _, r in cd.file_findings(ff, 3, CFG))
        self.assertIn("no signature", reasons)
        self.assertIn("could not be read", reasons)


class ReportTests(unittest.TestCase):
    def test_report_sheets(self):
        import openpyxl
        ff = form(rows=[frow(1, "Asha Testname", ph(1), "Pension Scheme")])
        dead = form(2, kind="not_downloaded")
        dead.download_status = "dead_link"
        res = cd.match_rows([xrow(5, "Asha Testname", ph(1)),
                             xrow(6, "Nobody Here", ph(2))], ff, CFG, TODAY)
        res += cd.match_rows([xrow(7, "Asha Testname", file_id="SYNTH2")], dead, CFG, TODAY)
        files = {1: ff, 2: dead}
        with tempfile.TemporaryDirectory() as tmp:
            out = cd.write_report(files, res, CFG, Path(tmp) / "r.xlsx",
                                  cd.summarise(files, res, CFG))
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ["Summary", "Rows", "Needs human check", "Forms",
                                             "Form rows (as read)", "Skipped non-English",
                                             "Dead links"])
            self.assertEqual(wb["Rows"].max_row, 4)
            self.assertEqual(wb["Needs human check"].max_row, 3)
            self.assertEqual(wb["Dead links"].max_row, 2)
            wb.close()


class TranslitTests(unittest.TestCase):
    def test_scripts(self):
        import translit as t
        cases = {"राम कुमार शर्मा": "ram kumar sharma",     # Hindi: silent final a
                 "कमला देवी": "kamla devi",                 # silent medial a
                 "संपर्क": "sampark",                      # nasal before p
                 "लाभार्थी का नाम": "labharthi ka nam",
                 "९००": "900",
                 "முருகன்": "murugan",                    # Tamil
                 "செல்வி": "selvi",
                 "முத்து": "muttu",
                 "రాజేష్": "rajesh",                      # Telugu
                 "పథకం": "pathakam",
                 "ಲಕ್ಷ್ಮಿ": "lakshmi",                      # Kannada
                 "ലക്ഷ്മി": "lakshmi",                     # Malayalam (no OCR model yet)
                 "Mixed राम 12": "Mixed ram 12"}
        for src, want in cases.items():
            self.assertEqual(t.to_latin(src), want, src)
        self.assertEqual(t.script_of("க"), "tamil")
        self.assertGreater(t.script_share("राम 1", "devanagari"), 0.7)


class EvaluateTests(unittest.TestCase):
    def test_template_and_score(self):
        import csv
        import evaluate_declarations as ev
        ff = form(rows=[frow(1, "Asha Testname", ph(1), "Pension Scheme", "05/03/1990"),
                        frow(2, "Ravi Fakenme", ph(2), "Ration Card", "01/01/1985")])
        res = cd.match_rows([], ff, CFG, TODAY)
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            rep = cd.write_report({1: ff}, res, CFG, tmp / "r.xlsx", [])
            rows = ev.read_form_rows(rep)
            ref = tmp / "ref.csv"
            self.assertEqual(ev.make_template(rows, [1], ref), 2)
            with open(ref, newline="", encoding="utf-8-sig") as fh:
                lines = list(csv.reader(fh))
            self.assertEqual(lines[1][3:], ["", "", "", "", ""])          # values left blank
            with open(ref, "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh)
                w.writerow(lines[0])
                w.writerow([1, 1, 1, "no", "Asha Testname", "Pension Scheme", "5-3-1990", ph(1)])
                w.writerow([1, 2, 1, "yes", "Ravi Fakename", "?", "01/01/1985", ph(3)])
            t = ev.score(rows, ref, CFG["matching"], tmp / "detail.csv")
            self.assertEqual(t["printed"]["name"], [1, 1])
            self.assertEqual(t["printed"]["dob"], [1, 1])
            self.assertEqual(t["handwritten"]["name"], [0, 1])          # exact: misread
            self.assertEqual(t["handwritten"]["name (usable)"], [1, 1])  # but still matches
            self.assertEqual(t["handwritten"]["phone"], [0, 1])
            self.assertNotIn("scheme", t["handwritten"])                # ? = not scored
            self.assertEqual(t["all"]["phone"], [1, 2])


class OcrTests(unittest.TestCase):
    """Renders a synthetic printed form and reads it with the real local OCR."""

    @classmethod
    def setUpClass(cls):
        font = Path("C:/Windows/Fonts/arial.ttf")
        if not font.is_file():
            raise unittest.SkipTest("Arial font not available")
        try:
            import rapidocr  # noqa: F401
        except ImportError:
            raise unittest.SkipTest("rapidocr not installed")
        cls.font = font

    def test_synthetic_form(self):
        from PIL import Image, ImageDraw, ImageFont
        f = ImageFont.truetype(str(self.font), 34)
        img = Image.new("RGB", (1700, 900), "white")
        d = ImageDraw.Draw(img)
        xs = [60, 260, 800, 1180]
        for x, h in zip(xs, ["Sr No", "Beneficiary Name", "Contact No", "Scheme Name"]):
            d.text((x, 60), h, fill="black", font=f)
        people = [("Asha Testname", ph(11), "Pension Scheme"),
                  ("Ravi Fakename", ph(12), "Ration Card"),
                  ("Meena Samplekumari", ph(13), "Labour Card")]
        for i, (n, p, s) in enumerate(people, start=1):
            y = 60 + i * 90
            for x, t in zip(xs, [str(i), n, p, s]):
                d.text((x, y), t, fill="black", font=f)
        img = img.rotate(90, expand=True)                 # sideways scan: must be turned upright
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "SYNTHFORM.png"
            img.save(path)
            reader = cd.Reader(CFG, Path(tmp) / "cache")
            ff = reader.read(cd.FormFile(1, "SYNTHFORM", str(path), "downloaded"), path)
            self.assertEqual(ff.kind, "list")
            self.assertIn(ff.rotations[0], (90, 270))
            self.assertTrue((Path(tmp) / "cache" / "SYNTHFORM.json").is_file())
            again = reader.read(cd.FormFile(1, "SYNTHFORM", str(path), "downloaded"), path)
            self.assertEqual(len(again.rows), len(ff.rows))          # from the cache
        res = cd.match_rows([xrow(i, n, p, s) for i, (n, p, s) in enumerate(people, 1)],
                            ff, CFG, TODAY)
        self.assertEqual([r.status for r in res], ["Found"] * 3)
        self.assertTrue(all(r.phone_match == "exact" for r in res))

    def test_hindi_form(self):
        from PIL import Image, ImageDraw, ImageFont
        nirmala = Path("C:/Windows/Fonts/Nirmala.ttc")
        if not nirmala.is_file():
            self.skipTest("Nirmala font not available")
        f = ImageFont.truetype(str(nirmala), 40)
        img = Image.new("RGB", (1500, 800), "white")
        d = ImageDraw.Draw(img)
        xs = [60, 300, 800, 1150]
        for x, h in zip(xs, ["क्रमांक", "लाभार्थी का नाम", "मोबाइल नंबर", "योजना"]):
            d.text((x, 60), h, fill="black", font=f)
        # invented names (not real people), written in Hindi on the form
        people = [("राम कुमार", "Ram Kumar"), ("कमला देवी", "Kamla Devi"),
                  ("सुनीता शर्मा", "Sunita Sharma")]
        for i, (hi, _) in enumerate(people, start=1):
            for x, t in zip(xs, [str(i), hi, ph(40 + i), "पेंशन"]):
                d.text((x, 60 + i * 100), t, fill="black", font=f)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "SYNTHHINDI.png"
            img.save(path)
            ff = cd.Reader(CFG, Path(tmp) / "cache").read(
                cd.FormFile(1, "SYNTHHINDI", str(path), "downloaded"), path)
        self.assertEqual((ff.kind, ff.script), ("list", "devanagari"))
        self.assertTrue(any("राम" in fr.original.get("name", "") for fr in ff.rows))
        res = cd.match_rows([xrow(i, en, ph(40 + i), "Pension")
                             for i, (_, en) in enumerate(people, 1)], ff, CFG, TODAY)
        self.assertEqual(res[0].status, "Found")                     # ram kumar
        self.assertEqual(res[2].status, "Found")                     # sunita sharma
        self.assertEqual({r.result for r in res}, {"FLAG"})          # never PASS yet
        self.assertIn("[", cd._as_read(res[0].form_row, "name"))     # Hindi shown too

    def test_no_header_matched_line_by_line(self):
        from PIL import Image, ImageDraw, ImageFont
        f = ImageFont.truetype(str(self.font), 34)
        img = Image.new("RGB", (1400, 700), "white")
        d = ImageDraw.Draw(img)
        people = [("Asha Testname", ph(21)), ("Ravi Fakename", ph(22)),
                  ("Meena Samplekumari", ph(23)), ("Kiran Placeholder", ph(24))]
        for i, (n, p) in enumerate(people):
            d.text((80, 80 + i * 110), f"{i + 1}. {n} resident of Testvillage mob {p}",
                   fill="black", font=f)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "SYNTHLINES.png"
            img.save(path)
            ff = cd.Reader(CFG, None).read(
                cd.FormFile(1, "SYNTHLINES", str(path), "downloaded"), path, False)
        self.assertEqual((ff.kind, ff.line_mode), ("list", True))
        res = cd.match_rows([xrow(i, n, p) for i, (n, p) in enumerate(people, 1)],
                            ff, CFG, TODAY)
        self.assertEqual([r.status for r in res], ["Found"] * 4)
        self.assertTrue(all("scheme: not on form" in r.reasons for r in res))


if __name__ == "__main__":
    unittest.main()
