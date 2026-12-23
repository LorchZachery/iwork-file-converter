"""info.py and convert.py end to end, on real Pages, Numbers and Keynote files."""
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from decimal import Decimal
from unittest import mock
from xml.dom import minidom

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, "..", "skills", "iwork-file-converter", "scripts")
FIX = os.path.join(HERE, "fixtures")
sys.path.insert(0, SCRIPTS)
import convert  # noqa: E402
import iworkkit  # noqa: E402
import model  # noqa: E402
import textout  # noqa: E402
import xlsxout  # noqa: E402

PLAIN = {"IWORK_CONVERTER_BROWSER": "/nonexistent/browser", "IWORK_CONVERTER_SOFFICE": "/nonexistent/soffice"}


def fix(name):
    return os.path.join(FIX, name)


def run(script, *args, env=None):
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, script)] + list(args), capture_output=True,
                       encoding="utf-8", env={**os.environ, **PLAIN, **(env or {})}, timeout=120)
    return p.returncode, p.stdout, p.stderr


def spoil(path, name):
    """Overwrite the packed data of one file in a zip."""
    with zipfile.ZipFile(path) as z:
        info = z.getinfo(name)
    with open(path, "r+b") as fh:
        fh.seek(info.header_offset + 26)
        sizes = fh.read(4)
        fh.seek(int.from_bytes(sizes[:2], "little") + int.from_bytes(sizes[2:], "little"), 1)
        fh.write(b"\xff" * min(info.compress_size, 40))


class Info(unittest.TestCase):
    def test_summary(self):
        code, out, err = run("info.py", fix("testNumbers2013.numbers"))
        self.assertEqual(code, 0, err)
        for s in ("Sheets: 2", "| 3 | Checking - Transactions | 14 | 6 |", "comments: 1"):
            self.assertIn(s, out)

    def test_table_by_name_and_number(self):
        for which in ("transactions", "3"):
            out = run("info.py", fix("testNumbers2013.numbers"), "--table", which)[1]
            self.assertIn("| 101 | 10/1/09 | Rent | Home | -€775.00 | €3,875.00 |", out)

    def test_find(self):
        code, out, _ = run("info.py", fix("testKeynote2013.key"), fix("testNumbers2013.numbers"), "--find", "groceries")
        self.assertEqual(code, 0)
        self.assertIn("1 match", out)
        self.assertIn("Transactions", out)
        self.assertNotIn("1 matches", out)

    def test_notes_comments_and_slide(self):
        key = fix("testKeynote2013.key")
        self.assertIn("A nice note", run("info.py", key, "--notes")[1])
        self.assertIn("A nice comment", run("info.py", key, "--comments")[1])
        out = run("info.py", key, "--slide", "3")[1]
        self.assertIn("Cell eight", out)
        self.assertNotIn("A nice note", out)

    def test_exit_codes(self):
        good, bad = fix("testPages2013.pages"), fix("testPagesPassword.pages")
        self.assertEqual(run("info.py", good, bad)[0], 3)
        code, out, _ = run("info.py", bad)
        self.assertEqual(code, 1)
        self.assertIn("protected with a password", out)
        self.assertEqual(run("info.py", fix("none.pages"))[0], 1)
        self.assertEqual(run("info.py", good, "--nope")[0], 2)


class Convert(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.out = os.path.join(self.tmp.name, "out")

    def convert(self, *args, env=None):
        code, out, err = run("convert.py", *args, "-o", self.out, "--json", env=env)
        return code, (json.loads(out) if out.startswith("{") else out), err

    def path(self, *parts):
        return os.path.join(self.out, *parts)

    def read(self, *parts):
        with open(self.path(*parts), encoding="utf-8-sig") as fh:
            return fh.read()

    def office(self, *parts):
        """{part: text} of an Office file, after checking every XML part and that every link goes somewhere."""
        with zipfile.ZipFile(self.path(*parts)) as z:
            names = set(z.namelist())
            self.assertEqual(len(names), len(z.namelist()))
            got = {}
            for n in names:
                if n.endswith((".xml", ".rels", ".vml")):
                    got[n] = z.read(n).decode()
                    minidom.parseString(got[n].encode())
        for n, xml in got.items():
            if not n.endswith(".rels"):
                continue
            base = os.path.dirname(os.path.dirname(n))
            for r in minidom.parseString(xml.encode()).getElementsByTagName("Relationship"):
                if r.getAttribute("TargetMode") != "External":
                    t = r.getAttribute("Target")
                    self.assertIn(t[1:] if t[0] == "/" else os.path.normpath(os.path.join(base, t)).replace(os.sep, "/"), names)
        return got

    def test_everything(self):
        names = ("testPages2013.pages", "testPages09.pages", "eternal_sunshine.pages", "testNumbers2013.numbers",
                 "test-formats.numbers", "testKeynote2013.key", "testKeynote09.key", "testKeynote2018.key")
        code, rep, err = self.convert(*map(fix, names), "--to", "all")
        self.assertEqual(code, 0, err)
        self.assertEqual(len(rep["files"]), len(names))
        for d in os.listdir(self.out):
            if os.path.isdir(self.path(d)):
                for f in os.listdir(self.path(d)):
                    if f.endswith((".docx", ".xlsx", ".pptx")):
                        with self.subTest(file=f):
                            self.office(d, f)

    def test_pages_to_word(self):
        self.assertEqual(self.convert(fix("testPages09.pages"), "--to", "docx,txt")[0], 0)
        got = self.office("testPages09", "testPages09.docx")
        self.assertIn("What does APXL stand for", got["word/footnotes.xml"])
        self.assertIn("this should be page 2", got["word/document.xml"])
        self.assertIn("this should be page 2", self.read("testPages09", "testPages09.txt"))

    def test_numbers_to_excel_keeps_real_values(self):
        self.convert(fix("testNumbers2013.numbers"), "--to", "xlsx,csv")
        got = self.office("testNumbers2013", "testNumbers2013.xlsx")
        self.assertIn("<v>40087.0", "".join(v for k, v in got.items() if "/sheet" in k))  # 2009-10-01, a real date
        with open(self.path("testNumbers2013", "testNumbers2013 - Checking - Transactions.csv"), encoding="utf-8-sig",
                  newline="") as fh:
            rows = list(csv.reader(fh))
        self.assertEqual(rows[3], ["102", "2009-10-15", "Utilities", "Home", "-97.4", "3777.6"])

    def test_keynote_to_powerpoint(self):
        self.convert(fix("testKeynote2013.key"), "--to", "pptx")
        got = self.office("testKeynote2013", "testKeynote2013.pptx")
        self.assertEqual(len([n for n in got if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]), 3)
        self.assertTrue(any("A nice note" in v for n, v in got.items() if "notesSlide" in n))
        self.assertIn("<a:tbl>", got["ppt/slides/slide3.xml"])

    def test_pdf_without_other_programs(self):
        code, rep, _ = self.convert(fix("testPages2013.pages"), "--to", "pdf")
        self.assertEqual(code, 0)
        with open(self.path("testPages2013", "testPages2013.pdf"), "rb") as fh:
            raw = fh.read()
        text = b"".join(zlib.decompress(m) for m in re.findall(rb"stream\n(.*?)\nendstream", raw, re.S))
        self.assertIn(b"Sample pages document", text)
        self.assertIn("text only", json.dumps(rep).lower().replace("-", " "))

    def test_stored_pdf_is_used_for_old_files(self):
        self.convert(fix("testPages09.pages"), "--to", "pdf")
        with open(self.path("testPages09", "testPages09.pdf"), "rb") as fh, zipfile.ZipFile(fix("testPages09.pages")) as z:
            self.assertEqual(fh.read(), z.read("QuickLook/Preview.pdf"))

    def test_web_page_is_self_contained(self):
        self.convert(fix("eternal_sunshine.pages"), "--to", "html")
        page = self.read("eternal_sunshine", "eternal_sunshine.html")
        self.assertIn("Content-Security-Policy", page)
        self.assertNotRegex(page, r'(src|href)="(?!data:|#|https?://|mailto:)')
        self.assertNotRegex(page, r'<(img|script|link)[^>]+(src|href)="https?:')

    def test_folders_zips_packages_and_name_clashes(self):
        src = os.path.join(self.tmp.name, "in")
        package = os.path.join(src, "folder.key")  # macOS also keeps documents as folders
        with zipfile.ZipFile(fix("testKeynote2013.key")) as z:
            z.extractall(package)
        os.makedirs(os.path.join(src, "sub"))
        with zipfile.ZipFile(os.path.join(src, "more.zip"), "w") as z:
            z.write(fix("testPages2013.pages"), "a/report.pages")
            z.write(fix("testPages2013.pages"), "b/report.pages")
            z.writestr("__MACOSX/a/._report.pages", b"x")
        with open(os.path.join(src, "sub", ".Trip.pages.icloud"), "w") as fh:
            fh.write("x")
        with open(os.path.join(src, "sub", "server.key"), "w") as fh:
            fh.write("-----BEGIN PRIVATE KEY-----\n")
        code, rep, err = self.convert(src, "--to", "txt")
        self.assertEqual(code, 0, err)
        self.assertEqual(len(rep["files"]), 3)
        self.assertRegex(json.dumps(rep), r"1 file in .* is still in iCloud")
        self.assertEqual(sorted(d for d in os.listdir(self.out) if os.path.isdir(self.path(d))),
                         ["folder", "report", "report (2)"])

    def test_never_replaces_other_files(self):
        self.assertEqual(self.convert(fix("testKeynote2013.key"), "--to", "txt")[0], 0)
        self.assertEqual(self.convert(fix("testKeynote2013.key"), "--to", "txt")[0], 1)
        mine = self.path("testKeynote2013", "mine.txt")
        with open(mine, "w") as fh:
            fh.write("keep")
        self.assertEqual(self.convert(fix("testKeynote2013.key"), "--to", "txt", "--overwrite")[0], 0)
        with open(mine) as fh:
            self.assertEqual(fh.read(), "keep")

    def test_pictures_are_not_replaced_unasked(self):
        self.assertEqual(self.convert(fix("eternal_sunshine.pages"), "--to", "images")[0], 0)
        code, _out, err = self.convert(fix("eternal_sunshine.pages"), "--to", "images")
        self.assertEqual(code, 1)
        self.assertIn("--overwrite", err)
        self.assertEqual(self.convert(fix("eternal_sunshine.pages"), "--to", "txt")[0], 0)  # other formats can join

    def test_a_damaged_picture_costs_only_itself(self):
        src = os.path.join(self.tmp.name, "trip.pages")
        shutil.copyfile(fix("eternal_sunshine.pages"), src)
        doc, _err = iworkkit.load(iworkkit.Source("trip.pages", src))
        spoil(src, next(p.path for p in doc.pictures() if p.path))
        code, rep, err = self.convert(src, "--to", "docx,html,txt")
        self.assertEqual(code, 0, err)
        self.assertEqual(sorted(rep["files"][0]["written"]), ["trip.docx", "trip.html", "trip.txt"])
        self.assertRegex(rep["files"][0]["notes"], "the picture .* is damaged")
        self.office("trip", "trip.docx")

    def test_a_failed_format_leaves_no_file(self):
        def half(_doc, _pics, path, _title):
            with open(path, "wb") as fh:
                fh.write(b"PK half")
            raise ValueError("no")
        with mock.patch.object(convert.docxout, "write", half):
            row = convert.convert_one(iworkkit.Source("a.pages", fix("testPages2013.pages")), self.out, "a", ["docx", "txt"], "auto")
        self.assertEqual((row["status"], row["written"], os.listdir(self.path("a"))), ("partly", ["a.txt"], ["a.txt"]))

    def test_one_bad_file_in_a_zip_does_not_stop_the_others(self):
        src = os.path.join(self.tmp.name, "more.zip")
        with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as z:
            for n in ("bad.key", "good.key"):
                z.write(fix("testKeynote2013.key"), n)
            z.write(fix("testPages2013.pages"), "bad.pages")
        spoil(src, "bad.key")
        spoil(src, "bad.pages")
        code, rep, err = self.convert(src, "--to", "txt")
        self.assertEqual((code, err, rep["converted"], rep["failed"]), (3, "", 1, 2))

    def test_an_old_pdf_is_not_taken_for_a_new_one(self):
        old = os.path.join(self.tmp.name, "old.pdf")
        with open(old, "wb") as fh:
            fh.write(b"%PDF old")
        self.assertFalse(iworkkit.browser_pdf(sys.executable, "page.html", old))  # python is a browser that always fails

    def test_csv_cells_cannot_run_as_formulas(self):
        t = model.Table()
        t.rows, t.cols = 1, 3
        t.cells = {(0, 0): model.Cell(text='=HYPERLINK("x")'), (0, 1): model.Cell(Decimal(-5), "-5"), (0, 2): model.Cell(text="a=b")}
        path = os.path.join(self.tmp.name, "t.csv")
        textout.write_csv(t, path)
        with open(path, encoding="utf-8-sig", newline="") as fh:
            self.assertEqual(next(csv.reader(fh)), ['\'=HYPERLINK("x")', "-5", "a=b"])

    def test_sheet_names_excel_accepts(self):
        names = xlsxout.sheet_names(["A" * 30 + "'s list", "'", "Bob's"])
        self.assertEqual(names, ["A" * 30, "Sheet", "Bob's"])

    def test_exit_codes_and_report(self):
        code, rep, _ = self.convert(fix("testPages2013.pages"), fix("encrypted.numbers"), "--to", "txt")
        self.assertEqual(code, 3)
        with open(self.path("conversion-report.csv"), encoding="utf-8-sig", newline="") as fh:
            rows = list(csv.DictReader(fh))
        self.assertEqual(len(rows), 2)
        self.assertIn("password", json.dumps(rows))
        self.assertEqual(run("convert.py", fix("testPages2013.pages"), "-o", self.out, "--to", "pages")[0], 2)


if __name__ == "__main__":
    unittest.main()
