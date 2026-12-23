"""The reader: the low-level format pieces, and what real files hold."""
import datetime as dt
import io
import os
import sys
import tempfile
import unittest
import zipfile
from decimal import Decimal

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "skills", "iwork-file-converter", "scripts"))
import docread  # noqa: E402
import iwa  # noqa: E402
import tables  # noqa: E402
import textout  # noqa: E402
from iwa import IworkError  # noqa: E402
from model import Picture, Shape  # noqa: E402
from textread import TextReader, plain  # noqa: E402

FIX = os.path.join(HERE, "fixtures")


def fix(name):
    return os.path.join(FIX, name)


def load(name):
    return docread.load(fix(name))


def table(name, title):
    return dict((n, t) for n, t in textout.named_tables(load(name)))[title]


class Pieces(unittest.TestCase):
    def test_snappy(self):
        self.assertEqual(iwa.snappy(b"\x05\x10hello"), b"hello")
        self.assertEqual(iwa.snappy(b"\x0a\x04ab" + bytes([((8 - 1) << 2) | 2, 2, 0])), b"ab" * 5)  # overlapping copy
        with self.assertRaises((ValueError, IndexError)):
            iwa.snappy(b"\x05\x10he")

    def test_messages(self):
        m = iwa.Msg(b"\x08\x96\x01\x12\x02hi\x1a\x02\x08\x07\x1a\x02\x08\x09")
        self.assertEqual((m.int(1), m.str(2), m.refs(3), m.ref(9)), (150, "hi", [7, 9], None))

    def test_numbers_as_the_app_shows_them(self):
        n = lambda v, *f: tables.show_number(Decimal(v), f or None)  # noqa: E731
        self.assertEqual(n("1234.5", "currency", 2, True, "EUR", 0), "€1,234.50")
        self.assertEqual(n("-1234.5", "number", 0, True, "", 2), "(1,235)")
        self.assertEqual(n("0.256", "percent", 1, False, "", 0), "25.6%")
        self.assertEqual(n("0.1"), "0.1")

    def test_dates_and_durations(self):
        t = dt.datetime(2026, 3, 6, 15, 4, 5)
        self.assertEqual(tables.show_date(t, "EEEE, MMMM d, y 'at' h:mm a"), "Friday, March 6, 2026 at 3:04 PM")
        self.assertEqual(tables.show_date(t, "dd/MM/yy HH:mm"), "06/03/26 15:04")
        self.assertEqual(tables.when(0), dt.datetime(2001, 1, 1))
        self.assertIsNone(tables.when(1e300))

    def test_not_bold_in_an_older_style_beats_a_bold_typeface_later(self):
        look = {"bold": False}
        TextReader.over(look, {"font": "Gill Sans", "font_bold": True})
        self.assertFalse(look["font_bold"])
        look = {"bold": False}
        TextReader.over(look, {"font": "Gill Sans", "font_bold": True, "bold": True})
        self.assertTrue(look["font_bold"] and look["bold"])


class Pages(unittest.TestCase):
    def test_2013(self):
        d = load("testPages2013.pages")
        self.assertEqual((d.app, d.width, d.height), ("Pages", 595.0, 842.0))
        words = textout.text(d)
        for s in ("Sample pages document", "Cell one\tCell two\tCell three", "A second page....", "A text box with text."):
            self.assertIn(s, words)

    def test_2026_cover_and_crop(self):
        d = load("eternal_sunshine.pages")
        self.assertEqual((d.app, d.width, d.height), ("Pages", 396.0, 612.0))
        cover = d.pages[0].items[0]
        self.assertIsInstance(cover.item, Picture)
        self.assertEqual((round(cover.w), round(cover.h)), (396, 612))
        self.assertAlmostEqual(cover.item.crop[0], 0.2677, 3)
        self.assertIn("Prologue", textout.text(d))

    def test_2009_footnotes_and_headers(self):
        d = load("testPages09.pages")
        self.assertEqual(d.version, "'09 or older")
        words = textout.text(d)
        self.assertIn("[2] Footnote: What does APXL stand for?!?!?", words)
        self.assertIn("this should be page 2", words)
        self.assertTrue(any(head or foot for head, foot in d.sections))

    def test_passwords_are_refused_in_plain_words(self):
        for name in ("testPagesPassword.pages", "encrypted.numbers"):
            with self.assertRaisesRegex(IworkError, "protected with a password"):
                load(name)


class Numbers(unittest.TestCase):
    def test_values_types_and_looks(self):
        t = table("testNumbers2013.numbers", "Checking - Transactions")
        self.assertEqual((t.rows, t.cols), (14, 6))
        self.assertEqual([t.cells[2, c].text for c in range(6)], ["101", "10/1/09", "Rent", "Home", "-€775.00", "€3,875.00"])
        self.assertEqual(t.cells[2, 1].value, dt.datetime(2009, 10, 1))
        self.assertEqual(t.cells[3, 4].value, Decimal("-97.4"))
        self.assertTrue(t.cells[2, 5].formula)

    def test_menu_cells_give_the_word_not_its_number(self):
        t = table("testNumbers2013.numbers", "Checking - Transactions")
        self.assertEqual([t.cells[r, 3].text for r in range(2, 7)], ["Home", "Home", "Gas", "Food", "Food"])

    def test_chart_becomes_its_numbers(self):
        d = load("testNumbers2013.numbers")
        self.assertTrue(any(t.chart for _n, t in textout.named_tables(d)))
        self.assertTrue(any("charts are given" in w for w in d.warnings))

    def test_rich_text_in_cells(self):
        t = textout.named_tables(load("test-formats.numbers"))[0][1]
        self.assertEqual((t.header_rows, t.header_cols, t.footer_rows), (3, 2, 3))
        cell = next(c for c in t.cells.values() if "bullet-1" in c.text)
        self.assertEqual(plain(cell.blocks).split("\n")[0], "• bullet-1")
        self.assertTrue(any("(IV) double-paren-roman-4" in c.text for c in t.cells.values()))


class Keynote(unittest.TestCase):
    def test_2013_and_2009_agree(self):
        new, old = load("testKeynote2013.key"), load("testKeynote09.key")
        for d in (new, old):
            self.assertEqual((d.app, len(d.pages)), ("Keynote", 3))
            self.assertEqual(plain(d.pages[1].notes).strip(), "A nice note")
            self.assertIn("A nice comment", str(d.comments))
        cells = lambda d: [c.text for _k, c in sorted(textout.named_tables(d)[0][1].cells.items())]  # noqa: E731
        self.assertEqual(cells(new), cells(old))

    def test_missing_picture_is_reported(self):
        d = load("testKeynote2018.key")
        self.assertEqual((d.width, d.height, len(d.pages)), (1920.0, 1080.0, 2))
        self.assertTrue(any("chalk_line_hd.png" in w for w in d.warnings))
        title = next(i for i in d.pages[0].items if isinstance(i.item, Shape) and plain(i.item.blocks) == "Libreoffice 6.2")
        self.assertEqual((round(title.x), round(title.y)), (133, 350))


class Broken(unittest.TestCase):
    def refused(self, data, why):
        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "x.pages")
            with open(p, "wb") as fh:
                fh.write(data)
            with self.assertRaisesRegex(IworkError, why):
                docread.load(p)

    def test_wrong_files(self):
        self.refused(b"", "empty")
        self.refused(b"%PDF-1.4 hello", "PDF")
        self.refused(b"PK\x03\x04 nothing", "damaged")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr("hello.txt", "hi")
        self.refused(buf.getvalue(), "no Pages, Numbers or Keynote document")

    def test_entities_are_refused(self):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr("index.xml", '<!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>')
        self.refused(buf.getvalue(), "isn't an iWork document")

    def test_cut_or_scrambled_files_never_crash(self):
        for name in ("testPages2013.pages", "testNumbers2013.numbers", "testKeynote2013.key", "testKeynote09.key"):
            with zipfile.ZipFile(fix(name)) as z:
                parts = [(n, z.read(n)) for n in z.namelist() if not n.endswith("/")]
            for keep in (0.5, 0.95):
                buf = io.BytesIO()
                with zipfile.ZipFile(buf, "w") as out:
                    for n, data in parts:
                        out.writestr(n, data[:int(len(data) * keep)] if n.endswith((".iwa", ".apxl", ".xml")) else data)
                with tempfile.TemporaryDirectory() as tmp, self.subTest(name=name, keep=keep):
                    p = os.path.join(tmp, name)
                    with open(p, "wb") as fh:
                        fh.write(buf.getvalue())
                    try:
                        textout.text(docread.load(p))
                    except IworkError:
                        pass


if __name__ == "__main__":
    unittest.main()
