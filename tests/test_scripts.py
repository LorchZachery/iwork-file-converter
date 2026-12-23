"""info.py and convert.py end to end, on real Pages, Numbers and Keynote files."""
import csv
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from xml.dom import minidom

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, "..", "skills", "iwork-file-converter", "scripts")
FIX = os.path.join(HERE, "fixtures")
PLAIN = {"IWORK_CONVERTER_BROWSER": "/nonexistent/browser", "IWORK_CONVERTER_SOFFICE": "/nonexistent/soffice"}


def fix(name):
    return os.path.join(FIX, name)


def run(script, *args, env=None):
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, script)] + list(args), capture_output=True,
                       encoding="utf-8", env={**os.environ, **PLAIN, **(env or {})}, timeout=120)
    return p.returncode, p.stdout, p.stderr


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
