#!/usr/bin/env python3
"""See what's inside an Apple Pages, Numbers or Keynote file without a Mac, and answer questions about it.

With no option it prints a summary: which app made it, pages, sheets or slides with their titles, tables, pictures,
comments and how much text there is. Options print the content itself:
  --text                all the text, with presenter notes
  --find TEXT           every paragraph and table row that contains TEXT, and where it is
  --table NAME          one table as Markdown: part of its name or its sheet's name, or its number in the summary
  --slide N             one slide or sheet, with its presenter notes
  --notes               presenter notes of a Keynote file
  --comments            comments left in the document

Examples:
  python3 info.py report.pages
  python3 info.py budget.numbers --table "Expenses"
  python3 info.py talk.key --notes
  python3 info.py ~/Documents --find "invoice 1042"

Exit code: 0 when every file was read, 1 when none was or the input is wrong, 2 for a mistyped option, 3 when some
were and some weren't. Markdown by default, JSON with --json.
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import iworkkit  # noqa: E402
import textout  # noqa: E402
from model import Para, Placed, Shape, Table, flow, is_layout, reading_order  # noqa: E402
from pictures import Pictures  # noqa: E402
from textread import plain  # noqa: E402

UNIT = {"Numbers": "sheet", "Keynote": "slide", "Pages": "page"}


def places(doc):
    """[(where, blocks, notes)] of the document."""
    if doc.app == "Pages" and not is_layout(doc):
        return [("", flow(doc), [])]
    unit = UNIT[doc.app]
    return [("%s %d%s" % (unit, n, ' "%s"' % p.name if p.name and doc.app != "Pages" else ""), reading_order(p.items), p.notes)
            for n, p in enumerate(doc.pages, 1)]


def lines(blocks):
    """[(kind of place, text)]: paragraphs, and table rows as cells joined with |."""
    for b in blocks:
        b = b.item if isinstance(b, Placed) else b
        if isinstance(b, Para):
            text = b.text.replace("\v", " ").strip()
            if text:
                yield "", ("%s " % b.bullet[1] if b.bullet else "") + text
            for r in b.runs:
                if r.note:
                    yield "footnote", " ".join(plain(r.note).split())
        elif isinstance(b, Shape):
            yield from lines(b.blocks)
        elif isinstance(b, Table):
            rows, cols = b.used()
            for r in range(rows):
                cells = [b.cells[r, c].text.replace("\n", " ") if (r, c) in b.cells else "" for c in range(cols)]
                if any(cells):
                    yield "%srow %d" % ('table "%s" ' % b.name if b.name else "table ", r + 1), " | ".join(cells)


def first_words(page):
    """What a slide without a title starts with."""
    return next((short(x.strip()) for _k, x in lines(reading_order(page.items)) if len(x.strip()) > 2), "")


def summary(doc, label):
    words = len(textout.text(doc).split())
    pics = Pictures(doc)
    out = {"file": label, "app": doc.app, "app_version": doc.version, "words": words, "pictures": len(pics.names),
           "comments": len(doc.comments), "warnings": doc.warnings, "tables": []}
    if doc.app != "Pages":
        out[UNIT[doc.app] + "s"] = [{"number": n, "name": p.name or first_words(p), "hidden": p.hidden, "notes": bool(plain(p.notes).strip())}
                                    for n, p in enumerate(doc.pages, 1)]
    else:
        out["headings"] = [{"level": b.heading, "text": b.text.replace("\v", " ").strip()} for b in doc.body
                           if isinstance(b, Para) and b.heading and b.text.strip()]
        out["page_size_pt"] = [round(doc.width), round(doc.height)]
    for name, t in textout.named_tables(doc):
        rows, cols = t.used()
        head = [t.cells[0, c].text.replace("\n", " ") if (0, c) in t.cells else "" for c in range(cols)] if t.header_rows else []
        out["tables"].append({"name": name, "rows": rows, "columns": cols, "header": head, "chart": bool(t.chart)})
    return out


def short(s, n=70):
    s = " ".join(s.split())
    return s if len(s) <= n else s[:n - 3] + "..."


def around(s, text, n=300):
    """The part of a long line where text is."""
    s = " ".join(s.split())
    at = s.casefold().find(" ".join(text.split()).casefold())
    if len(s) <= n or at < 0:
        return short(s, n)
    start = max(0, min(at - n // 3, len(s) - n))
    return ("..." if start else "") + s[start:start + n] + ("..." if start + n < len(s) else "")


def print_summary(d, limit):
    print("## %s\n" % d["file"])
    print("- Made with: Apple %s%s" % (d["app"], " (file version %s)" % d["app_version"] if d["app_version"] else ""))
    unit = UNIT[d["app"]]
    if unit + "s" in d:
        rows = d[unit + "s"]
        hidden = sum(r["hidden"] for r in rows)
        notes = sum(r["notes"] for r in rows)
        print("- %ss: %d%s%s" % (unit.capitalize(), len(rows), " (%d hidden)" % hidden if hidden else "",
                                 ", presenter notes on %d" % notes if notes else ""))
    print("- Words: %s, tables: %d, pictures and media: %d, comments: %d" % (
        format(d["words"], ","), len(d["tables"]), d["pictures"], d["comments"]))
    for w in d["warnings"]:
        print("- Note: %s" % w)
    print()
    rows = d.get(unit + "s", [])
    if rows:
        print("| %s | Name | |\n|---:|---|---|" % unit.capitalize())
        for r in rows[:limit]:
            print("| %d | %s | %s |" % (r["number"], textout.esc(short(r["name"])),
                                        ", ".join(x for x in ("hidden" if r["hidden"] else "", "notes" if r["notes"] else "") if x)))
        more(rows, limit)
    if d.get("headings"):
        print("Headings:\n")
        for h in d["headings"][:limit]:
            level = {"title": 1, "subtitle": 2}.get(h["level"], h["level"])
            print("%s- %s" % ("  " * (level - 1), textout.esc(short(h["text"]))))
        more(d["headings"], limit)
    if d["tables"]:
        print("| # | Table | Rows | Columns | First row |\n|---:|---|---:|---:|---|")
        for n, t in enumerate(d["tables"][:limit], 1):
            print("| %d | %s%s | %d | %d | %s |" % (n, textout.esc(short(t["name"])), " (numbers behind a chart)" if t["chart"] else "",
                                                    t["rows"], t["columns"], textout.esc(short(", ".join(x for x in t["header"] if x), 90))))
        more(d["tables"], limit)


def more(rows, limit):
    print("\n...and %d more (raise --limit)\n" % (len(rows) - limit) if limit and len(rows) > limit else "")


def find(doc, text):
    text, out = text.casefold(), []
    for where, blocks, notes in places(doc):
        for kind, line in list(lines(blocks)) + [("notes", x) for _k, x in lines(notes)]:
            if text in line.casefold():
                out.append({"where": ", ".join(x for x in (where, kind) if x), "text": line})
    for h, f in doc.sections:
        for kind, side in (("header", h), ("footer", f)):
            for _k, line in lines(side):
                hit = {"where": kind, "text": line}
                if text in line.casefold() and hit not in out:
                    out.append(hit)
    return out + [{"where": "comment", "text": c} for c in doc.comments if text in c.casefold()]


def pick_tables(doc, wanted):
    named = textout.named_tables(doc)
    if wanted.isdigit() and 0 < int(wanted) <= len(named):
        return [named[int(wanted) - 1]]
    exact = [x for x in named if wanted.casefold() in (x[0].casefold(), x[1].name.casefold())]
    return exact or [x for x in named if wanted.casefold() in x[0].casefold() or wanted.casefold() in x[1].name.casefold()]


def table_md(t, limit):
    rows, cols = t.used()
    out = []
    for r in range(min(rows, limit) if limit else rows):
        out.append("| " + " | ".join(textout.esc(t.cells[r, c].text).replace("\n", "<br>") if (r, c) in t.cells else "" for c in range(cols)) + " |")
        if not r:
            out.append("|" + "---|" * cols)
    if limit and rows > limit:
        out.append("\n...and %d more rows (raise --limit, or use convert.py for all of them)" % (rows - limit))
    return "\n".join(out)


def answer(doc, label, a, limit):
    """(data for --json, text to print)."""
    if a.find:
        hits = find(doc, a.find)
        body = "\n".join("- %s%s" % ("**%s**: " % textout.esc(h["where"]) if h["where"] else "", textout.esc(around(h["text"], a.find))) for h in hits[:limit])
        if limit and len(hits) > limit:
            body += "\n\n...and %d more (raise --limit)" % (len(hits) - limit)
        return {"matches": hits}, "%d match%s\n\n%s" % (len(hits), "" if len(hits) == 1 else "es", body)
    if a.table:
        got = pick_tables(doc, a.table)
        data = [{"name": n, "rows": [[textout.raw(t.cells[r, c]) if (r, c) in t.cells else "" for c in range(t.used()[1])]
                                     for r in range(t.used()[0])]} for n, t in got]
        names = ", ".join(n for n, _t in textout.named_tables(doc)) or "none"
        return {"tables": data}, "\n\n".join("### %s\n\n%s" % (n, table_md(t, limit)) for n, t in got) or "No table matches. Tables here: %s" % names
    if a.slide:
        if doc.app == "Pages":
            return {"error": "Pages files have no slides or sheets"}, "Pages files have no slides or sheets; use --text or --find."
        if a.slide > len(doc.pages):
            return {"error": "no number %d" % a.slide}, "There are only %d %ss." % (len(doc.pages), UNIT[doc.app])
        p = doc.pages[a.slide - 1]
        md = textout.Markdown(Pictures(doc), 2)
        md.add(reading_order(p.items))
        body = "\n".join(md.lines).strip()
        notes = plain(p.notes).strip()
        return {"number": a.slide, "name": p.name, "text": "\n".join(x for _k, x in lines(reading_order(p.items))), "notes": notes}, \
            "### %s %d%s\n\n%s%s" % (UNIT[doc.app].capitalize(), a.slide, ": " + p.name if p.name else "", body, "\n\n**Presenter notes:** " + notes if notes else "")
    if a.notes:
        rows = [{"slide": n, "name": p.name, "notes": plain(p.notes).strip()} for n, p in enumerate(doc.pages, 1) if plain(p.notes).strip()]
        return {"notes": rows}, "\n\n".join("### Slide %d%s\n\n%s" % (r["slide"], ": " + r["name"] if r["name"] else "", r["notes"]) for r in rows) \
            or "No presenter notes."
    if a.comments:
        return {"comments": doc.comments}, "\n".join("- " + textout.esc(c).replace("\n", " ") for c in doc.comments) or "No comments."
    text = textout.text(doc)
    return {"text": text}, text


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="*", metavar="INPUT",
                    help=".pages, .numbers or .key files, folders, or .zip files of them (none: list the ones on this computer)")
    ap.add_argument("--text", action="store_true", help="print all the text")
    ap.add_argument("--find", metavar="TEXT", help="paragraphs and table rows that contain TEXT")
    ap.add_argument("--table", metavar="NAME", help="print one table (name or number)")
    ap.add_argument("--slide", "--sheet", type=int, metavar="N", help="print one slide or sheet")
    ap.add_argument("--notes", action="store_true", help="presenter notes")
    ap.add_argument("--comments", action="store_true", help="comments")
    ap.add_argument("--limit", type=int, default=200, metavar="N", help="most rows to print per file (default 200; 0 = all)")
    ap.add_argument("--no-recursive", action="store_true", help="only the top level of folders")
    ap.add_argument("--json", action="store_true", help="JSON instead of Markdown (never cut by --limit)")
    a = ap.parse_args(argv)
    if a.slide is not None and a.slide < 1:
        ap.error("--slide starts at 1")
    if not a.inputs:
        import find_files
        return find_files.main(["--json"] if a.json else [])
    try:
        sources, skipped = iworkkit.collect(a.inputs, recursive=not a.no_recursive)
    except iworkkit.InputError as e:
        print("Error: %s" % e, file=sys.stderr)
        return 1
    if not sources:
        print("Error: nothing to read: %s" % "; ".join(skipped), file=sys.stderr)
        return 1
    asked = a.text or a.find or a.table or a.slide or a.notes or a.comments
    limit = max(a.limit, 0) or None
    data = {"read": 0, "unreadable": [], "skipped": skipped, "files": []}
    for src in sources:
        doc, err = iworkkit.load(src)
        if err:
            data["unreadable"].append({"file": src.label, "reason": err})
            continue
        data["read"] += 1
        if asked:
            got, text = answer(doc, src.label, a, limit)
            if a.find and not got["matches"] and len(sources) > 1:
                continue
            data["files"].append(dict({"file": src.label}, **got))
            if not a.json:
                print("## %s\n\n%s\n" % (src.label, text))
        else:
            data["files"].append(summary(doc, src.label))
            if not a.json:
                print_summary(data["files"][-1], limit)
    if a.json:
        print(json.dumps(data, ensure_ascii=False, indent=1))
    else:
        print("Files read: %d, unreadable: %d" % (data["read"], len(data["unreadable"])))
        if a.find and len(sources) > 1:
            print("Files with a match: %d" % len(data["files"]))
        for x in data["unreadable"]:
            print("- **%s**: can't read it: %s" % (x["file"], x["reason"]))
        for s in skipped:
            print("- Skipped: %s" % s)
    return 0 if not data["unreadable"] else 3 if data["read"] else 1


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    try:
        sys.exit(main())
    except BrokenPipeError:  # the reader of a pipe (head, less) stopped early
        os.dup2(os.open(os.devnull, os.O_WRONLY), sys.stdout.fileno())
