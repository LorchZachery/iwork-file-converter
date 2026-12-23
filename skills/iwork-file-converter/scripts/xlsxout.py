"""Write tables as Excel .xlsx: real numbers, dates and durations with their formats, merges, colors, comments."""
import datetime as dt
import re
from decimal import Decimal

from model import Para, Placed, Shape, reading_order
from office import DOC, Office, Rels, esc, hexed
from tables import CURRENCY
from textout import named_tables, tables
from textread import plain

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
KIND = "application/vnd.openxmlformats-officedocument.spreadsheetml."
MAX_ROWS, MAX_COLS = 1048576, 16384


def col(n):
    s = ""
    while n >= 0:
        s = chr(65 + n % 26) + s
        n = n // 26 - 1
    return s


def date_format(pattern):
    """The app's date pattern as an Excel one."""
    if not pattern:
        return ""
    out = []
    for m in re.finditer(r"'([^']*)'|(([A-Za-z])\3*)|(.)", pattern, re.S):
        lit, tok, ch, other = m.groups()
        if tok:
            n = len(tok)
            out.append({"y": "yy" if n == 2 else "yyyy", "M": "m" * min(n, 5), "L": "m" * min(n, 5), "d": "d" * min(n, 2),
                        "E": "dddd" if n == 4 else "ddd", "c": "dddd" if n == 4 else "ddd", "a": "AM/PM", "h": "h" * min(n, 2),
                        "H": "h" * min(n, 2), "K": "h", "k": "h", "m": "m" * min(n, 2), "s": "s" * min(n, 2)}.get(ch, ""))
        elif lit:
            out.append('"%s"' % lit.replace('"', ""))
        elif other:
            out.append(other if other in " /-:,." else "\\" + other)
    return "".join(out).strip()


def number_code(cell):
    """The Excel number format of a cell."""
    f, v = cell.fmt, cell.value
    if isinstance(v, dt.datetime):
        code = date_format(f[1] if f and f[0] == "date" else "")
        return code or ("yyyy-mm-dd" if v.time() == dt.time() else "yyyy-mm-dd hh:mm")
    if isinstance(v, dt.timedelta):
        return "[h]:mm:ss"
    if not isinstance(v, Decimal) or not f:
        return ""
    kind, places, group, code, neg = (tuple(f) + (None, False, "", 0))[:5]
    if kind == "custom":
        return ""
    if places is None:
        places = min(max(-v.as_tuple().exponent, 0), 10) if kind != "scientific" else 2
        if kind == "number" and not group:
            return ""
        if kind == "currency":
            places = 0 if not places else max(places, 2)
        if kind == "percent":
            places = max(places - 2, 0)
    base = ("#,##0" if group else "0") + ("." + "0" * min(places, 30) if places else "")
    if kind == "percent":
        base += "%"
    elif kind == "scientific":
        base += "E+00"
    elif kind == "currency":
        base = '"%s"' % CURRENCY.get(code, (code + " ") if code else "$") + base
    return "%s;(%s)" % (base, base) if neg in (2, 3) and kind != "scientific" else base


class _Styles:
    """Cell styles, each stored once."""

    def __init__(self):
        self.formats, self.fonts, self.fills, self.xfs = {}, {}, {}, {}
        self.of({}, "", 0)

    def of(self, look, code, lines):
        font = '<font>%s%s%s%s<sz val="%g"/>%s<name val="%s"/></font>' % (
            "<b/>" if look.get("bold") else "", "<i/>" if look.get("italic") else "", "<strike/>" if look.get("strike") else "",
            "<u/>" if look.get("underline") else "", min(max(look.get("size") or 10, 1), 400),
            '<color rgb="FF%s"/>' % hexed(look["color"]) if look.get("color") else "", esc((look.get("font") or "Helvetica Neue")[:31]))
        fill = '<fill><patternFill patternType="solid"><fgColor rgb="FF%s"/></patternFill></fill>' % hexed(look["fill"]) if look.get("fill") else ""
        n = 0 if not code else self.formats.setdefault(code, 164 + len(self.formats))
        align = ""
        if look.get("align") in ("left", "center", "right", "justify"):
            align += ' horizontal="%s"' % look["align"]
        align += ' vertical="%s"' % {"middle": "center", "bottom": "bottom"}.get(look.get("valign"), "top")
        if look.get("wrap") or lines:
            align += ' wrapText="1"'
        key = (n, self.fonts.setdefault(font, len(self.fonts)), self.fills.setdefault(fill, len(self.fills) + 2) if fill else 0, align)
        return self.xfs.setdefault(key, len(self.xfs))

    def xml(self):
        return ('<styleSheet xmlns="%s">%s<fonts count="%d">%s</fonts><fills count="%d"><fill><patternFill patternType="none"/></fill><fill>'
                '<patternFill patternType="gray125"/></fill>%s</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/>'
                '</border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                '<cellXfs count="%d">%s</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>' % (
                    MAIN, '<numFmts count="%d">%s</numFmts>' % (len(self.formats), "".join(
                        '<numFmt numFmtId="%d" formatCode="%s"/>' % (n, esc(c)) for c, n in self.formats.items())) if self.formats else "",
                    len(self.fonts), "".join(self.fonts), len(self.fills) + 2, "".join(self.fills), len(self.xfs), "".join(
                        '<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" '
                        'applyAlignment="1"><alignment%s/></xf>' % k for k in self.xfs)))


def cell_xml(ref, cell, styles):
    look = dict(cell.look)
    if cell.blocks:  # one look per cell: that of its first words
        first = next((r.props for b in cell.blocks if isinstance(b, Para) for r in b.runs if r.text.strip()), {})
        look.update({k: v for k, v in first.items() if k in ("bold", "italic", "color", "underline", "strike", "size", "font")})
    v = cell.value
    text = cell.text.replace("\v", "\n")
    s = styles.of(look, number_code(cell), "\n" in text)
    if isinstance(v, bool):
        return '<c r="%s" s="%d" t="b"><v>%d</v></c>' % (ref, s, v)
    if isinstance(v, dt.datetime) and v.year >= 1900:
        serial = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        if serial > 60:
            return '<c r="%s" s="%d"><v>%.10f</v></c>' % (ref, s, serial)
    elif isinstance(v, dt.timedelta) and v.total_seconds() >= 0:
        return '<c r="%s" s="%d"><v>%.10f</v></c>' % (ref, s, v.total_seconds() / 86400)
    elif isinstance(v, Decimal) and abs(v) < Decimal("1e308"):
        return '<c r="%s" s="%d"><v>%s</v></c>' % (ref, s, repr(float(v)) if v != v.to_integral_value() or abs(v) >= 10 ** 15 else int(v))
    if cell.error:
        return '<c r="%s" s="%d" t="e"><v>#VALUE!</v></c>' % (ref, s)
    if not text:
        return '<c r="%s" s="%d"/>' % (ref, s) if look.get("fill") else ""
    return '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, s, esc(text[:32767]))


def sheet_xml(t, styles, rels, first):
    """One table as a worksheet, and its [(cell, comment)]."""
    rows, cols = t.used()
    rows, cols = min(rows, MAX_ROWS), min(cols, MAX_COLS)
    comments, merges, by_row = [], [], {}
    for (r, c), cell in t.cells.items():
        if r < rows and c < cols:
            by_row.setdefault(r, []).append((c, cell))
            if cell.comment:
                comments.append((r, c, cell.comment))
            if cell.rows * cell.cols > 1:
                merges.append("%s%d:%s%d" % (col(c), r + 1, col(min(c + cell.cols, MAX_COLS) - 1), r + cell.rows))
    freeze_r, freeze_c = min(t.header_rows, rows - 1), min(t.header_cols, cols - 1)
    pane = ""
    if freeze_r or freeze_c:
        at = col(freeze_c) + str(freeze_r + 1)
        where = "bottomRight" if freeze_r and freeze_c else "bottomLeft" if freeze_r else "topRight"
        pane = '<pane%s%s topLeftCell="%s" activePane="%s" state="frozen"/>' % (
            ' xSplit="%d"' % freeze_c if freeze_c else "", ' ySplit="%d"' % freeze_r if freeze_r else "", at, where)
    out = ['<worksheet xmlns="%s" xmlns:r="%s"><sheetViews><sheetView%s workbookViewId="0">%s</sheetView></sheetViews>'
           '<sheetFormatPr defaultRowHeight="15"/><cols>' % (MAIN, DOC, ' tabSelected="1"' if first else "", pane)]
    for c in range(cols):
        w = t.widths[c] if c < len(t.widths) else 98.0
        out.append('<col min="%d" max="%d" width="%.2f" customWidth="1"%s/>' % (
            c + 1, c + 1, min(max(w / 5.6, 1), 255), ' hidden="1"' if c in t.hidden_cols else ""))
    out.append("</cols><sheetData>")
    for r in sorted(set(by_row) | {h for h in t.hidden_rows if h < rows}):
        out.append('<row r="%d"%s>' % (r + 1, ' hidden="1"' if r in t.hidden_rows else ""))
        out += [cell_xml(col(c) + str(r + 1), cell, styles) for c, cell in sorted(by_row.get(r, []), key=lambda x: x[0])]
        out.append("</row>")
    out.append("</sheetData>")
    if merges:
        out.append('<mergeCells count="%d">%s</mergeCells>' % (len(merges), "".join('<mergeCell ref="%s"/>' % m for m in merges)))
    links = []
    for (r, c), cell in t.cells.items():
        url = next((x.props["link"] for b in cell.blocks or [] if isinstance(b, Para) for x in b.runs if x.props.get("link")), None)
        rid = rels.link(url) if url and r < rows and c < cols and len(links) < 65000 else None
        if rid:
            links.append('<hyperlink ref="%s%d" r:id="%s"/>' % (col(c), r + 1, rid))
    if links:
        out.append("<hyperlinks>%s</hyperlinks>" % "".join(links))
    return out, comments


def sheet_names(names):
    """Names Excel accepts: 31 characters, no []:*?/\\, all different."""
    out, used = [], set()
    for n in names:
        n = re.sub(r"[\[\]:*?/\\]", " ", n).strip().strip("'") or "Sheet"
        if len(n) > 31 and " - " in n:  # keep the start of both the sheet's and the table's name
            a, b = n.split(" - ", 1)
            keep = max(28 - len(b), 10)
            n = a[:keep].rstrip() + " - " + b
        base = name = n[:31].strip()
        k = 2
        while name.lower() in used or name.lower() == "history":
            tail = " (%d)" % k
            name, k = base[:31 - len(tail)] + tail, k + 1
        used.add(name.lower())
        out.append(name)
    return out


def other_words(doc):
    """Text that sits beside the tables: [(sheet, text)]."""
    out = []

    def walk(items, where):
        for b in items:
            b = b.item if isinstance(b, Placed) else b
            if isinstance(b, Shape):
                words = plain([x for x in b.blocks if isinstance(x, Para)]).strip()
                if words:
                    out.append((where, words))
    if doc.app == "Numbers":
        for p in doc.pages:
            walk(reading_order(p.items), p.name)
    return out


def write(doc, pictures, path, title):
    """One worksheet per table. False when there is no table."""
    found = named_tables(doc)
    if not found:
        return False
    words = other_words(doc)
    names = sheet_names([n for n, _t in found] + (["Other text"] if words else []))
    z, styles, book = Office(path), _Styles(), Rels()
    hidden = {p.name for p in doc.pages if p.hidden}
    sheets = []
    for n, (_name, t) in enumerate(found):
        if t.rows > MAX_ROWS or t.cols > MAX_COLS:
            doc.warn("Excel stops at 1,048,576 rows and 16,384 columns; the CSV has everything")
        rels = Rels()
        xml, comments = sheet_xml(t, styles, rels, not n)
        if comments:
            comment_parts(z, n + 1, comments)
            rels.add("comments", "../comments%d.xml" % (n + 1))
            xml.append('<legacyDrawing r:id="%s"/>' % rels.add("vmlDrawing", "../drawings/notes%d.vml" % (n + 1)))
        xml.append("</worksheet>")
        z.part("xl/worksheets/sheet%d.xml" % (n + 1), "".join(xml), KIND + "worksheet+xml")
        if rels.items:
            z.part("xl/worksheets/_rels/sheet%d.xml.rels" % (n + 1), rels.xml())
        sheets.append(book.add("worksheet", "worksheets/sheet%d.xml" % (n + 1)))
    if words:
        n = len(found) + 1
        rows = "".join('<row r="%d">%s</row>' % (r + 1, "".join(
            '<c r="%s%d" s="0" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (c, r + 1, esc(v[:32767])) for c, v in zip("AB", line)))
            for r, line in enumerate([("Sheet", "Text")] + words))
        z.part("xl/worksheets/sheet%d.xml" % n, '<worksheet xmlns="%s"><cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" '
               'max="2" width="90" customWidth="1"/></cols><sheetData>%s</sheetData></worksheet>' % (MAIN, rows), KIND + "worksheet+xml")
        sheets.append(book.add("worksheet", "worksheets/sheet%d.xml" % n))
    z.part("xl/styles.xml", styles.xml(), KIND + "styles+xml")
    book.add("styles", "styles.xml")
    where = [w for w, _t in tables(doc)]
    shown = [k for k in range(len(sheets)) if k >= len(where) or where[k] not in hidden]
    z.part("xl/workbook.xml", '<workbook xmlns="%s" xmlns:r="%s"><bookViews><workbookView activeTab="0"/></bookViews><sheets>%s</sheets></workbook>' % (
        MAIN, DOC, "".join('<sheet name="%s" sheetId="%d"%s r:id="%s"/>' % (
            esc(names[k]), k + 1, "" if k in shown or not k or not shown else ' state="hidden"', rid) for k, rid in enumerate(sheets))),
        KIND + "sheet.main+xml")
    z.part("xl/_rels/workbook.xml.rels", book.xml())
    z.close("xl/workbook.xml", title)
    return True


def comment_parts(z, n, comments):
    """Cell comments and the little boxes Excel shows them in."""
    comments = sorted(comments)
    z.part("xl/comments%d.xml" % n, '<comments xmlns="%s"><authors><author>Comment</author></authors><commentList>%s</commentList></comments>' % (
        MAIN, "".join('<comment ref="%s%d" authorId="0"><text><r><t xml:space="preserve">%s</t></r></text></comment>' % (col(c), r + 1, esc(s))
                      for r, c, s in comments)), KIND + "comments+xml")
    z.part("xl/drawings/notes%d.vml" % n, '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="t202" coordsize="21600,21600" o:spt="202" '
           'path="m,l,21600r21600,l21600,xe"/>%s</xml>' % "".join(
               '<v:shape id="s%d" type="#t202" style="position:absolute;width:160pt;height:60pt;visibility:hidden" fillcolor="#ffffe1">'
               '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row>'
               '<x:Column>%d</x:Column></x:ClientData></v:shape>' % (k + 1, r, c) for k, (r, c, _s) in enumerate(comments)))
