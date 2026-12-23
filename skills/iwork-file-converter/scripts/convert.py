#!/usr/bin/env python3
"""Convert Apple Pages, Numbers and Keynote files to Word, Excel, PowerPoint, PDF, web pages, text and CSV, without a Mac.

Each document gets its own folder in the output folder. Without --to, it gets what fits its kind:
  .pages    Word (.docx), PDF, web page (.html), text (.txt)
  .numbers  Excel (.xlsx), CSV (one per table), web page
  .key      PowerPoint (.pptx) with presenter notes, PDF, web page, text
and an images folder with every picture, movie and sound at full quality.
Optional: md (Markdown) and json. A conversion-report.csv lists every file and anything that went wrong.

PDF engines (auto picks the first that works):
  stored       the PDF Apple's own app saved inside files from iWork '09 and older
  browser      Chrome, Edge, Chromium or Brave prints this tool's web page
  libreoffice  LibreOffice prints this tool's Word, Excel or PowerPoint file
  builtin      a text-only PDF, no extra software
Set IWORK_CONVERTER_BROWSER or IWORK_CONVERTER_SOFFICE to point at a program in an unusual place.

Examples:
  python3 convert.py report.pages -o converted
  python3 convert.py ~/Documents/Old -o converted --to pdf        # a whole folder
  python3 convert.py from-icloud.zip -o converted --to all

Exit code: 0 when every file converted, 1 when none did or the input/output is wrong, 2 for a mistyped option,
3 when some did and some didn't. Markdown summary by default, JSON with --json.
"""
import argparse
import contextlib
import csv
import json
import os
import re
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import docxout  # noqa: E402
import htmlout  # noqa: E402
import iworkkit  # noqa: E402
import minipdf  # noqa: E402
import pptxout  # noqa: E402
import textout  # noqa: E402
import xlsxout  # noqa: E402
from iwa import IworkError  # noqa: E402
from pictures import Pictures  # noqa: E402

FORMATS = ["docx", "xlsx", "pptx", "pdf", "html", "csv", "txt", "md", "json", "images"]
DEFAULT = {"Pages": ["docx", "pdf", "html", "txt", "images"], "Numbers": ["xlsx", "csv", "html", "images"],
           "Keynote": ["pptx", "pdf", "html", "txt", "images"]}
ALIASES = {"word": "docx", "doc": "docx", "excel": "xlsx", "xls": "xlsx", "powerpoint": "pptx", "ppt": "pptx", "text": "txt",
           "markdown": "md", "htm": "html", "web": "html", "pictures": "images", "image": "images"}
ENGINES = ["auto", "stored", "browser", "libreoffice", "builtin"]


def parse_formats(value):
    if value.strip().lower() == "all":
        return list(FORMATS)
    out = []
    for part in value.split(","):
        f = part.strip().lower().lstrip(".")
        f = ALIASES.get(f, f)
        if f and f not in FORMATS:
            raise argparse.ArgumentTypeError("unknown format %r (choose from %s, or all)" % (part, ", ".join(FORMATS)))
        if f and f not in out:
            out.append(f)
    if not out:
        raise argparse.ArgumentTypeError("no formats given")
    return out


def stored_pdf(doc):
    """The PDF an old document carries of itself, or None. A Keynote one may hold only the first slide."""
    name = next((n for n in ("QuickLook/Preview.pdf", "preview.pdf") if n in doc.package), None)
    data = doc.package.read(name) if name else b""
    if not data.startswith(b"%PDF"):
        return None
    pages = len(re.findall(rb"/Type\s*/Page\b(?!s)", data))
    slides = sum(1 for p in doc.pages if not p.hidden)
    return data if doc.app != "Keynote" or pages >= slides else None


def make_pdf(doc, pics, title, path, engine):
    """Write the PDF with the first engine that works. Returns (engine, note)."""
    tried = []
    for eng in ENGINES[1:] if engine == "auto" else [engine]:
        if eng == "stored":
            data = stored_pdf(doc)
            if data:
                with open(path, "wb") as fh:
                    fh.write(data)
                return eng, ""
            if engine != "auto":
                tried.append("there's no complete PDF stored in this file")
        elif eng == "browser":
            browser = iworkkit.find_browser()
            if browser:
                with tempfile.TemporaryDirectory() as tmp:
                    page = os.path.join(tmp, "print.html")
                    htmlout.write(doc, pics, page, title)
                    if iworkkit.browser_pdf(browser, page, path):
                        return eng, ""
            tried.append("the browser couldn't print it" if browser else "no Chrome, Edge, Chromium or Brave found")
        elif eng == "libreoffice":
            office = iworkkit.find_libreoffice()
            if office:
                with tempfile.TemporaryDirectory() as tmp:
                    writer, kind = {"Pages": (docxout, "docx"), "Keynote": (pptxout, "pptx"), "Numbers": (xlsxout, "xlsx")}[doc.app]
                    page = os.path.join(tmp, "print." + kind)
                    if writer.write(doc, pics, page, title) is not False and iworkkit.libreoffice_pdf(office, page, path):
                        return eng, ""
            tried.append("LibreOffice couldn't print it" if office else "LibreOffice isn't installed")
        else:
            pdf = minipdf.TextPDF(page="a4" if abs(doc.width - 595) < 3 else "letter", title=title)
            for line in textout.text(doc).split("\n"):
                pdf.text(line.replace("\t", "    "), size=10)
            pdf.save(path)
            note = "PDF is text only" + (" (%s)" % "; ".join(tried) if tried else "")
            if pdf.unprintable:
                note += "; %d characters outside Western European text show as ? in it" % pdf.unprintable
            return eng, note
    return None, "no PDF: " + "; ".join(tried)


def outputs(stem, formats):
    """File names to look for before writing (csv and images depend on the document)."""
    return [stem + "." + f for f in formats if f != "images"]


def convert_one(src, outdir, stem, wanted, engine):
    row = {"file": src.label, "status": "failed", "folder": "", "app": "", "version": "", "pages": None, "tables": None, "pictures": None,
           "written": [], "pdf_engine": "", "notes": ""}
    doc, err = iworkkit.load(src)
    if err:
        row["notes"] = err
        return row
    folder = os.path.join(outdir, stem)
    os.makedirs(folder, exist_ok=True)
    pics = Pictures(doc)
    title = doc.title or os.path.splitext(os.path.basename(src.label))[0]
    formats = wanted or DEFAULT[doc.app]
    found, done, notes, failed = textout.named_tables(doc), [], [], []

    def path(name):
        done.append(name)
        return os.path.join(folder, name)

    def save(name, content):
        with open(path(name), "w", encoding="utf-8", newline="\n") as fh:
            fh.write(content)
    for fmt in formats:
        name = stem + "." + fmt
        try:
            if fmt == "docx":
                docxout.write(doc, pics, path(name), title)
            elif fmt == "pptx":
                if doc.app == "Keynote":
                    pptxout.write(doc, pics, path(name), title)
                elif wanted != FORMATS:
                    notes.append("PowerPoint is only made from Keynote files")
            elif fmt == "xlsx":
                if xlsxout.write(doc, pics, path(name), title) is False:
                    done.pop()
                    if wanted != FORMATS:
                        notes.append("no tables in it, so no Excel file")
            elif fmt == "csv":
                used = set()
                for table_name, t in found:
                    one = len(found) == 1
                    textout.write_csv(t, path(name if one else stem + " - " + iworkkit.safe_stem(table_name + ".x", used) + ".csv"))
                if not found and wanted != FORMATS:
                    notes.append("no tables in it, so no CSV")
            elif fmt == "html":
                htmlout.write(doc, pics, path(name), title)
            elif fmt == "txt":
                save(name, textout.text(doc))
            elif fmt == "md":
                save(name, textout.markdown(doc, title, pics))
            elif fmt == "json":
                save(name, json.dumps(textout.to_json(doc, src.label, pics), ensure_ascii=False, indent=1))
            elif fmt == "pdf":
                row["pdf_engine"], note = make_pdf(doc, pics, title, path(name), engine)
                if note:
                    notes.append(note)
                if not row["pdf_engine"]:
                    done.pop()
                    failed.append(fmt)
            elif pics.names:
                os.makedirs(os.path.join(folder, "images"), exist_ok=True)
                for inside, nice in pics.names.items():
                    try:
                        data = doc.package.read(inside)
                    except IworkError:
                        notes.append("the picture %s is damaged" % nice)
                        continue
                    with open(path("images/" + nice), "wb") as fh:
                        fh.write(data)
        except (ValueError, KeyError, IndexError, TypeError, AttributeError, OverflowError, MemoryError, RecursionError, IworkError) as e:
            failed.append(fmt)
            notes.append("%s failed (%s: %s)" % (fmt, type(e).__name__, e))
            if done and done[-1] == name:
                with contextlib.suppress(OSError):  # it may not have got as far as a file
                    os.remove(os.path.join(folder, done.pop()))  # half a file is worse than none
    row.update(status="partly" if failed else "ok", folder=stem, app=doc.app, version=doc.version,
               pages=len(doc.pages) if doc.app != "Pages" else None, tables=len(found), pictures=len(pics.names), written=done,
               notes="; ".join(dict.fromkeys(list(doc.warnings) + notes)))
    return row


def clashes(folder, stem, formats):
    """An earlier result that would be overwritten, or None."""
    if not os.path.isdir(folder):
        return None
    wanted = set(outputs(stem, formats or FORMATS))
    for n in sorted(os.listdir(folder)):
        if n in wanted or (n.startswith(stem + " - ") and n.endswith(".csv") and (not formats or "csv" in formats)):
            return n
        images = os.path.join(folder, n)
        if n == "images" and (not formats or "images" in formats) and os.path.isdir(images) and os.listdir(images):
            return n
    return None


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", metavar="INPUT", help=".pages, .numbers or .key files, folders, or .zip files of them")
    ap.add_argument("-o", "--out", required=True, help="output folder (created if needed)")
    ap.add_argument("--to", type=parse_formats, default=None, metavar="LIST",
                    help="comma list from %s, or all (default: what fits each kind of document)" % ",".join(FORMATS))
    ap.add_argument("--pdf-engine", choices=ENGINES, default="auto", help="how to make the PDF (default auto)")
    ap.add_argument("--no-recursive", action="store_true", help="only the top level of folders")
    ap.add_argument("--overwrite", action="store_true", help="replace files this tool made earlier with the same names")
    ap.add_argument("--json", action="store_true", help="print the report as JSON")
    a = ap.parse_args(argv)
    try:
        sources, skipped = iworkkit.collect(a.inputs, recursive=not a.no_recursive)
    except iworkkit.InputError as e:
        print("Error: %s" % e, file=sys.stderr)
        return 1
    if not sources:
        print("Error: nothing to convert: %s" % "; ".join(skipped), file=sys.stderr)
        return 1
    if os.path.exists(a.out) and not os.path.isdir(a.out):
        print("Error: %s is a file; -o needs a folder" % a.out, file=sys.stderr)
        return 1
    used = set()
    stems = [iworkkit.safe_stem(s.label, used) for s in sources]
    if not a.overwrite:
        for st in stems:
            old = clashes(os.path.join(a.out, st), st, a.to)
            if old:
                print("Error: %s already has %s; pick another -o or add --overwrite" % (a.out, os.path.join(st, old)), file=sys.stderr)
                return 1
    try:
        os.makedirs(a.out, exist_ok=True)
        rows = [convert_one(s, a.out, st, a.to, a.pdf_engine) for s, st in zip(sources, stems)]
        report = os.path.join(a.out, "conversion-report.csv")
        with open(report, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(rows[0])
            for r in rows:
                cells = [", ".join(v) if isinstance(v, list) else "" if v is None else str(v) for v in r.values()]
                w.writerow(["'" + c if c[:1] in ("=", "+", "-", "@") else c for c in cells])  # never a formula
    except OSError as e:
        print("Error: couldn't write to %s (%s)" % (a.out, e.strerror or e), file=sys.stderr)
        return 1
    good = [r for r in rows if r["status"] == "ok"]
    some = [r for r in rows if r["status"] != "failed"]
    if a.json:
        print(json.dumps({"converted": len(some), "failed": len(rows) - len(some), "output": a.out, "files": rows, "skipped": skipped},
                         ensure_ascii=False, indent=1))
    else:
        print("# Converted %d of %d Apple files\n\nOutput folder: %s\n" % (len(some), len(rows), a.out))
        for r in rows:
            if r["status"] == "failed":
                print("- **%s**: not converted, %s" % (r["file"], r["notes"]))
                continue
            print("- **%s**: %s" % (r["file"], about(r)))
            shown = [n for n in r["written"] if not n.startswith("images/")]
            more = len(r["written"]) - len(shown)
            names = shown[:12] + (["%d more" % (len(shown) - 12)] if len(shown) > 12 else []) + (["images/ (%d files)" % more] if more else [])
            print("  - in `%s/`: %s" % (r["folder"], ", ".join(names) or "nothing"))
            if r["notes"]:
                print("  - Note: %s" % r["notes"])
        for s in skipped:
            print("- Skipped: %s" % s)
        print("\nFull list: %s" % report)
    return 0 if len(good) == len(rows) else 3 if some else 1


def about(r):
    unit = {"Numbers": "sheet", "Keynote": "slide"}.get(r["app"])
    bits = ["%s document%s" % (r["app"], " (version %s)" % r["version"] if r["version"] else "")]
    for n, word in ((r["pages"], unit), (r["tables"], "table"), (r["pictures"], "picture")):
        if n and word:
            bits.append("%d %s%s" % (n, word, "" if n == 1 else "s"))
    if r["pdf_engine"]:
        bits.append("PDF by " + r["pdf_engine"])
    return ", ".join(bits)


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
