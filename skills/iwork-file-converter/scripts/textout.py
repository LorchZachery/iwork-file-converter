"""Write a document as plain text, Markdown, CSV and JSON."""
import csv
import datetime as dt
import re
from decimal import Decimal

from model import Break, Para, Picture, Placed, Shape, Table, flow, is_layout, reading_order
from textread import plain

SAFE_LINK = re.compile(r"^(https?|mailto|tel|ftp):", re.I)


def tables(doc):
    """[(sheet, slide or page name, Table)] of every table with something in it."""
    out = []

    def walk(items, where):
        for b in items:
            b = b.item if isinstance(b, Placed) else b
            if isinstance(b, Table):
                if any(c.text or c.blocks for c in b.cells.values()):
                    out.append((where, b))
            elif isinstance(b, Shape):
                walk(b.blocks, where)
    walk(doc.body, "")
    for p in doc.pages:
        walk(reading_order(p.items), p.name)
    return out


def table_name(where, t, n, many):
    """A readable name for a table: its own, with the sheet's when there are several."""
    own = t.name or t.chart or "Table %d" % (n + 1)
    if not where:
        return own
    return "%s - %s" % (where, own) if many else where


def named_tables(doc):
    """[(unique name, Table)]"""
    found, used, out = tables(doc), set(), []
    per = {}
    for where, _t in found:
        per[where] = per.get(where, 0) + 1
    for n, (where, t) in enumerate(found):
        base = name = table_name(where, t, n, per[where] > 1 or doc.app != "Numbers")
        k = 2
        while name.lower() in used:
            name, k = "%s (%d)" % (base, k), k + 1
        used.add(name.lower())
        out.append((name, t))
    return out


# ---------------------------------------------------------------------------- plain text

def _notes(blocks):
    """Footnotes used in some blocks, in order."""
    out = []
    for b in blocks:
        b = b.item if isinstance(b, Placed) else b
        if isinstance(b, Para):
            out += [r.note for r in b.runs if r.note]
        elif isinstance(b, Shape):
            out += _notes(b.blocks)
    return out


class _Text:
    def __init__(self):
        self.lines, self.n = [], 0

    def add(self, blocks):
        for b in blocks:
            b = b.item if isinstance(b, Placed) else b
            if isinstance(b, Para):
                text = ""
                for r in b.runs:
                    if r.note:
                        self.n += 1
                        text += "[%d]" % self.n
                    text += r.text
                pad = "  " * b.bullet[0] + b.bullet[1] + " " if b.bullet else ""
                self.lines.append(pad + text.replace("\v", "\n"))
            elif isinstance(b, Shape):
                self.add(b.blocks)
            elif isinstance(b, Table):
                if b.name and b.name_shown:
                    self.lines.append(b.name)
                self.lines += [plain([b]), ""]


def text(doc):
    t = _Text()
    if is_layout(doc) or doc.app == "Numbers":
        for p in doc.pages:
            t.lines.append("=== %s%s ===" % (p.name, " (hidden)" if p.hidden else ""))
            items = reading_order(p.items)
            t.add(items)
            if plain(p.notes).strip():
                t.lines += ["", "[Presenter notes]", plain(p.notes)]
            t.lines.append("")
    else:
        t.add(flow(doc))
    notes = _notes(flow(doc) if not is_layout(doc) else [])
    if notes:
        t.lines += ["", "[Notes]"] + ["[%d] %s" % (i + 1, plain(n).strip()) for i, n in enumerate(notes)]
    if doc.comments:
        t.lines += ["", "[Comments]"] + ["- " + c.replace("\n", " ") for c in doc.comments]
    return re.sub(r"\n{4,}", "\n\n\n", "\n".join(t.lines)).strip() + "\n"


# ---------------------------------------------------------------------------- Markdown

def esc(s):
    return re.sub(r"([\\`*_\[\]<>|#])", r"\\\1", s)


def _md_runs(runs, notes, cell=False):
    out = []
    for r in runs:
        if r.note is not None:
            notes.append(plain(r.note).strip())
            out.append("[^%d]" % len(notes))
        s = esc(r.text)
        core = s.strip(" \t\v")
        if core:
            lead, tail = s[:len(s) - len(s.lstrip(" \t\v"))], s[len(s.rstrip(" \t\v")):]
            if r.props.get("strike"):
                core = "~~%s~~" % core
            if r.props.get("italic"):
                core = "*%s*" % core
            if r.props.get("bold"):
                core = "**%s**" % core
            link = r.props.get("link") or ""
            if SAFE_LINK.match(link):
                core = "[%s](%s)" % (core, re.sub(r"[\s()<>]", lambda m: "%%%02X" % ord(m.group()), link))
            s = lead + core + tail
        out.append(s.replace("\v", "<br>" if cell else "  \n"))
    return "".join(out).replace("****", "")


class Markdown:
    def __init__(self, pictures, up):
        self.pics, self.up, self.notes, self.lines = pictures, up, [], []

    def add(self, blocks):
        for b in blocks:
            b = b.item if isinstance(b, Placed) else b
            if isinstance(b, Para):
                line = _md_runs(b.runs, self.notes)
                for r in b.runs:
                    if r.picture:
                        self.picture(r.picture)
                if not line.strip():
                    continue
                if b.heading:
                    level = {"title": 1, "subtitle": 2}.get(b.heading, b.heading)
                    line = "#" * min(level + self.up, 6) + " " + re.sub(r"\*\*|  \n", lambda m: " " if "\n" in m.group() else "", line)
                elif b.bullet:
                    mark = "-" if b.bullet[2] == "bullet" else "1."
                    self.lines.append("    " * b.bullet[0] + mark + " " + line.strip())
                    continue
                elif self.lines and re.match(r" *(-|1\.) ", self.lines[-1]):
                    self.lines.append("")
                self.lines += [line, ""]
            elif isinstance(b, Shape):
                self.add(b.blocks)
            elif isinstance(b, Picture):
                self.picture(b)
            elif isinstance(b, Table):
                self.table(b)

    def picture(self, p):
        path = p.path or p.movie
        if path in self.pics.names:
            self.lines += ["![%s](<images/%s>)" % (esc(p.alt or p.name or "picture").replace("\n", " "), self.pics.names[path]), ""]

    def table(self, t):
        if t.name and t.name_shown:
            self.lines += ["**%s**" % esc(t.name), ""]
        rows, cols = t.used()
        for r in range(rows):
            row = []
            for c in range(cols):
                cell = t.cells.get((r, c))
                if cell and cell.blocks:
                    s = "<br>".join(_md_runs(b.runs, self.notes, True) for b in cell.blocks if isinstance(b, Para))
                else:
                    s = esc(cell.text).replace("\n", "<br>") if cell else ""
                row.append(s.replace("\v", "<br>"))
            self.lines.append("| " + " | ".join(row) + " |")
            if not r:
                self.lines.append("|" + " --- |" * cols)
        self.lines.append("")


def markdown(doc, title, pictures):
    m = Markdown(pictures, 1)
    if is_layout(doc) or doc.app == "Numbers":
        m.lines += ["# " + esc(title), ""]
        for p in doc.pages:
            m.up = 2
            m.lines += ["", "## %s%s" % (esc(p.name), " (hidden)" if p.hidden else ""), ""]
            m.add(reading_order(p.items))
            if plain(p.notes).strip():
                m.lines += ["", "> **Notes:** " + esc(plain(p.notes).strip()).replace("\n", "\n> "), ""]
    else:
        m.up = 0
        m.add(flow(doc))
    if m.notes:
        m.lines.append("")
        m.lines += ["[^%d]: %s\n" % (i + 1, esc(n).replace("\n", " ")) for i, n in enumerate(m.notes)]
    if doc.comments:
        m.lines += ["", "**Comments**", ""] + ["- " + esc(c).replace("\n", " ") for c in doc.comments]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(m.lines)).strip() + "\n"


# ---------------------------------------------------------------------------- CSV and JSON

def raw(cell):
    """The value itself, not the way it's shown: 0.25 for 25%, 2024-03-01 for "1 Mar"."""
    v = cell.value
    if v is None:
        return cell.text
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, Decimal):
        return "{:f}".format(v) if -30 < v.adjusted() < 30 else str(v)
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d") if v.time() == dt.time() else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.timedelta):
        return cell.text
    return cell.text or str(v)


def _no_formula(cell):
    """Text that starts with = + - or @ would run as a formula when the CSV is opened in a spreadsheet."""
    s = raw(cell)
    return "'" + s if s[:1] in ("=", "+", "-", "@") and not isinstance(cell.value, (Decimal, dt.timedelta)) else s


def write_csv(t, path):
    rows, cols = t.used()
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(rows):
            w.writerow([_no_formula(t.cells[r, c]) if (r, c) in t.cells else "" for c in range(cols)])


def to_json(doc, source, pictures):
    """Everything as plain data."""
    def block(b):
        at = {}
        if isinstance(b, Placed):
            at = {"at": [round(v, 1) for v in (b.x, b.y, b.w, b.h)]}
            b = b.item
        if isinstance(b, Para):
            d = {"type": "paragraph", "text": b.text.replace("\v", "\n")}
            if b.heading:
                d["heading"] = b.heading
            if b.style:
                d["style"] = b.style
            if b.bullet:
                d["list"] = {"level": b.bullet[0], "label": b.bullet[1]}
            links = [r.props["link"] for r in b.runs if r.props.get("link")]
            notes = [plain(r.note).strip() for r in b.runs if r.note]
            pics = [pictures.names.get(r.picture.path) for r in b.runs if r.picture and r.picture.path]
            d.update({k: v for k, v in (("links", links), ("notes", notes), ("pictures", pics)) if v})
        elif isinstance(b, Break):
            d = {"type": "break", "kind": b.kind}
        elif isinstance(b, Table):
            rows, cols = b.used()
            d = {"type": "table", "name": b.name, "chart": b.chart or None, "header_rows": b.header_rows, "header_columns": b.header_cols,
                 "rows": [[raw(b.cells[r, c]) if (r, c) in b.cells else "" for c in range(cols)] for r in range(rows)]}
        elif isinstance(b, Picture):
            d = {"type": b.kind, "name": b.name, "file": pictures.names.get(b.movie or b.path), "description": b.alt}
        elif isinstance(b, Shape):
            d = {"type": "text" if b.blocks else "shape", "role": b.role or None, "content": [block(x) for x in b.blocks]}
        else:
            return None
        d.update(at)
        return {k: v for k, v in d.items() if v is not None}
    out = {"source": source, "app": doc.app, "app_version": doc.version, "page_size_pt": [round(doc.width, 1), round(doc.height, 1)]}
    key = {"Numbers": "sheets", "Keynote": "slides"}.get(doc.app, "pages")
    if doc.app == "Pages" and not is_layout(doc):
        out["body"] = [block(b) for b in flow(doc)]
        out["sections"] = [{"header": plain(h), "footer": plain(f)} for h, f in doc.sections]
    else:
        out[key] = [{"name": p.name, "hidden": p.hidden, "notes": plain(p.notes).strip(),
                     "items": [block(b) for b in reading_order(p.items)]} for p in doc.pages]
    out["comments"], out["warnings"] = doc.comments, doc.warnings
    return out
