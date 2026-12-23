"""Write a document as Word .docx: styles, real lists, tables, footnotes, headers, pictures and text boxes."""
import copy
import re

from model import Break, Para, Picture, Placed, Run, Shape, Table, flow, is_layout, reading_order, scaled, sides
from office import A, DOC, HEAD, Office, Rels, crop_xml, emu, esc, geometry, hexed, paint
from pictures import OFFICE, pixels

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = ('xmlns:w="%s" xmlns:r="%s" xmlns:a="%s" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' % (W, DOC, A))
KIND = "application/vnd.openxmlformats-officedocument.wordprocessingml."
JC = {"left": "left", "center": "center", "right": "right", "justify": "both"}
STYLE = {"title": "Title", "subtitle": "Subtitle"}


def twips(points):
    return int(round(min(max(points, -1500.0), 1500.0) * 20))


def rpr(p, extra=""):
    """Run properties, in the order Word insists on."""
    out = [extra]
    if p.get("font"):
        f = esc(p["font"])
        out.append('<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>' % (f, f, f, f))
    for key, tag in (("bold", "b"), ("italic", "i")):
        if p.get(key) or p.get("font_" + key):
            out.append("<w:%s/>" % tag)
    if p.get("caps"):
        out.append("<w:caps/>" if p["caps"] == "caps" else "<w:smallCaps/>")
    if p.get("strike"):
        out.append("<w:strike/>")
    if p.get("color"):
        out.append('<w:color w:val="%s"/>' % hexed(p["color"]))
    if p.get("size"):
        out.append('<w:sz w:val="%d"/>' % max(2, round(p["size"] * 2)))
    if p.get("underline"):
        out.append('<w:u w:val="single"/>')
    if p.get("back"):
        out.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % hexed(p["back"]))
    if p.get("sup"):
        out.append('<w:vertAlign w:val="%sscript"/>' % p["sup"])
    s = "".join(out)
    return "<w:rPr>%s</w:rPr>" % s if s else ""


def text_xml(text):
    """The words of a run with its tabs and line breaks."""
    out = []
    for part in re.split(r"([\t\v\n])", text):
        if part == "\t":
            out.append("<w:tab/>")
        elif part in ("\v", "\n"):
            out.append("<w:br/>")
        elif part:
            out.append('<w:t xml:space="preserve">%s</w:t>' % esc(part))
    return "".join(out)


class Lists:
    """Real Word lists. A numbered item that doesn't follow the one before it starts a new list."""

    def __init__(self):
        self.xml, self.last, self.bullets = [], {}, {}

    def number(self, bullet):
        depth, label, kind = min(bullet[0], 8), bullet[1], bullet[2]
        if kind == "bullet":
            if (depth, label) not in self.bullets:
                self.bullets[depth, label] = self._new(depth, "bullet", label, 1)
            return self.bullets[depth, label], depth
        fmt, value, shape = read_label(label, self.last.get(depth, (None, "", 0, ""))[1])
        num, was, before, looks = self.last.get(depth, (None, "", 0, ""))
        if num is None or was != fmt or looks != shape or value != before + 1:
            num = self._new(depth, fmt, shape.replace("#", "%%%d" % (depth + 1)), value)
        self.last = {k: v for k, v in self.last.items() if k < depth}
        self.last[depth] = (num, fmt, value, shape)
        return num, depth

    def _new(self, depth, fmt, text, start):
        n = len(self.xml) + 1
        levels = "".join('<w:lvl w:ilvl="%d"><w:start w:val="%d"/><w:numFmt w:val="%s"/><w:lvlText w:val="%s"/><w:lvlJc w:val="left"/>'
                         '<w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr></w:lvl>' % (
                             d, start if d == depth else 1, fmt if d == depth else "bullet", esc(text) if d == depth else "\u2022",
                             360 * (d + 1)) for d in range(9))
        self.xml.append('<w:abstractNum w:abstractNumId="%d"><w:multiLevelType w:val="hybridMultilevel"/>%s</w:abstractNum>' % (n, levels))
        return n


ROMAN = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100, "d": 500, "m": 1000}


def read_label(label, before=""):
    """("decimal", 3, "#.") from "3."; tiered labels like 1.2.3. keep their front part."""
    m = re.match(r"^(.*?)(\d+|[A-Za-z]+)([^A-Za-z\d]*)$", label)
    if not m:
        return "bullet", 1, label
    front, core, tail = m.groups()
    low = core.lower()
    if core.isdigit():
        fmt, value = "decimal", int(core)
    elif set(low) <= set(ROMAN) and (before.endswith("Roman") or (low == "i" and not before.endswith("Letter"))):
        value = sum(-ROMAN[a] if b and ROMAN[a] < ROMAN[b] else ROMAN[a] for a, b in zip(low, list(low[1:]) + [None]))
        fmt = "Roman"
    else:
        value = 0
        for ch in low:
            value = value * 26 + ord(ch) - 96
        fmt = "Letter"
    if not core.isdigit():
        fmt = ("upper" if core.isupper() else "lower") + fmt
    return fmt, value, front.replace("%", "") + "#" + tail.replace("%", "")


class Docx:
    def __init__(self, doc, pictures, path):
        self.doc, self.pics, self.zip = doc, pictures, Office(path)
        self.rels, self.lists, self.notes, self.drawn = Rels(), Lists(), [], 0
        self.sides, self.done = {}, 0
        for kind in ("styles", "numbering", "footnotes", "settings"):
            self.rels.add(kind, kind + ".xml")
        self.main = self.rels
        l, t, r, b = doc.margins
        self.wide, self.tall = max(doc.width - l - r, 72.0), max(doc.height - t - b, 72.0)
        self.body_look = common_look(doc)

    # ------------------------------------------------------------------ text
    def runs(self, para, base=None):
        out = []
        for r in para.runs:
            p = dict(base or {}, **r.props)
            for key in ("font", "size"):
                if p.get(key) == self.body_look.get(key):
                    p.pop(key, None)
            if r.note is not None:
                self.notes.append(r.note)
                out.append('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="%d"/></w:r>' % (len(self.notes) + 1))
            if r.picture:
                out.append(self.picture(r.picture))
            if r.field:
                x = '<w:r>%s<w:fldChar w:fldCharType="%s"/></w:r>'
                out.append(x % (rpr(p), "begin") + '<w:r>%s<w:instrText xml:space="preserve"> %s </w:instrText></w:r>' % (
                    rpr(p), "PAGE" if r.field == "page" else "NUMPAGES") + x % (rpr(p), "separate") + '<w:r>%s<w:t>%s</w:t></w:r>' % (
                    rpr(p), esc(r.text or "1")) + x % (rpr(p), "end"))
            elif r.text:
                x = "<w:r>%s%s</w:r>" % (rpr(p), text_xml(r.text))
                rid = self.rels.link(p.get("link"))
                out.append('<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, x) if rid else x)
        return "".join(out)

    def para(self, b, base=None, before="", tight=False):
        p, out = b.props, []
        if b.heading:
            out.append('<w:pStyle w:val="%s"/>' % STYLE.get(b.heading, "Heading%s" % b.heading))
        if p.get("new_page") and not tight:
            out.append("<w:pageBreakBefore/>")
        if b.bullet:
            num, depth = self.lists.number(b.bullet)
            out.append('<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % (depth, num))
        if p.get("fill"):
            out.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % hexed(p["fill"]))
        if p.get("tabs"):
            stops = [("center", 0.5), ("right", 1.0)] if p["tabs"] == "three" else [("right", 1.0)]
            out.append("<w:tabs>%s</w:tabs>" % "".join('<w:tab w:val="%s" w:pos="%d"/>' % (v, twips(self.wide * at)) for v, at in stops))
        mode, line = p.get("line") or (0, 1.0)
        rule = ' w:line="%d" w:lineRule="%s"' % ((round(min(max(line, 0.5), 10) * 240), "auto") if mode == 0 else (
            twips(line), "atLeast" if mode == 1 else "exact")) if (mode, line) != (0, 1.0) and mode in (0, 1, 2) and line > 0 else ""
        out.append('<w:spacing w:before="%d" w:after="%d"%s/>' % (max(0, twips(p.get("before", 0))), max(0, twips(p.get("after", 0))), rule))
        if not b.bullet and (p.get("left") or p.get("right") or p.get("first")):
            left, first = p.get("left", 0.0), p.get("first", 0.0) - p.get("left", 0.0)
            out.append('<w:ind w:left="%d" w:right="%d" w:%s="%d"/>' % (
                twips(left), twips(p.get("right", 0.0)), "firstLine" if first >= 0 else "hanging", abs(twips(first))))
        if JC.get(p.get("align")):
            out.append('<w:jc w:val="%s"/>' % JC[p["align"]])
        return "<w:p><w:pPr>%s</w:pPr>%s%s</w:p>" % ("".join(out), before, self.runs(b, base))

    def blocks(self, blocks, base=None, tight=False, width=None):
        """XML of some blocks. Word wants a paragraph after each table and at least one overall."""
        out = []
        for b in blocks:
            if isinstance(b, Placed):
                out.append(self.floating(b))
            elif isinstance(b, Para):
                out.append(self.para(b, base, tight=tight))
            elif isinstance(b, Table):
                out.append(self.table(b, width or self.wide))
                out.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>')
            elif isinstance(b, Break):
                if b.kind == "section" and not tight and len(self.doc.sections) > 1:
                    out.append("<w:p><w:pPr>%s</w:pPr></w:p>" % self.section())
                elif not tight:
                    out.append('<w:p><w:r><w:br w:type="%s"/></w:r></w:p>' % ("column" if b.kind == "column" else "page"))
            elif isinstance(b, Picture):
                out.append("<w:p>%s</w:p>" % self.picture(b))
            elif isinstance(b, Shape):
                out.append(self.blocks(b.blocks, base, tight, width))
        return "".join(out)

    # ------------------------------------------------------------------ pictures and shapes
    def frame(self, w, h, name, alt, graphic, at=None, wrap="square", behind=False, z=0):
        """A drawing in the line of text, or at a place on the page when at is given."""
        self.drawn += 1
        n = self.drawn
        props = '<wp:docPr id="%d" name="%s %d" descr="%s"/><wp:cNvGraphicFramePr/>' % (n, name, n, esc(alt or ""))
        size = '<wp:extent cx="%d" cy="%d"/>' % (max(emu(w), 1), max(emu(h), 1))
        if at is None:
            inner = '<wp:inline distT="0" distB="0" distL="0" distR="0">%s%s%s</wp:inline>' % (size, props, graphic)
        else:
            inner = ('<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="%d" behindDoc="%d" '
                     'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page">'
                     '<wp:posOffset>%d</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>%d</wp:posOffset>'
                     '</wp:positionV>%s<wp:effectExtent l="0" t="0" r="0" b="0"/>%s%s%s</wp:anchor>' % (
                         1000 * z + n, behind, emu(at[0]), emu(at[1]), size,
                         '<wp:wrapSquare wrapText="bothSides"/>' if wrap == "square" else "<wp:wrapNone/>", props, graphic))
        return "<w:drawing>%s</w:drawing>" % inner

    def picture(self, p, at=None, w=None, h=None, angle=0, **how):
        data = kind = None
        if p.path:
            data, kind, path = self.pics.shown(p.path, OFFICE)
        if not data:
            said = self.pics.names.get(p.path or p.movie)
            said = "[%s: see images/%s]" % (p.kind, said) if said else "[missing picture: %s]" % (p.name or "no name")
            x = "<w:r><w:t>%s</w:t></w:r>" % esc(said)
            return x if at is None else "<w:p>%s</w:p>" % x
        rid = self.rels.add("image", "media/" + self.zip.picture("word", path, data, kind))
        w, h = w or p.w, h or p.h
        if not w or not h:
            px = pixels(data) or (300, 200)
            w, h = px[0] * 0.75, px[1] * 0.75
        if at is None:
            k = min(1.0, self.wide / w, self.tall / h)
            w, h = w * k, h * k
        graphic = ('<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr>'
                   '<pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="%s"/>%s<a:stretch>'
                   '<a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm%s><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                   '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>' % (
                       self.drawn + 1, esc(p.name or "picture"), rid, crop_xml(p.crop), turned(angle), max(emu(w), 1), max(emu(h), 1)))
        x = "<w:r>%s</w:r>" % self.frame(w, h, "Picture", p.alt or p.name, graphic, at, **how)
        return x

    def floating(self, it, wrap="square"):
        """A paragraph that holds one item placed on the page."""
        b, at = it.item, (it.x, it.y)
        wrap = "none" if it.over else wrap
        how = {"wrap": wrap, "behind": it.back, "z": it.z}
        empty = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>%s</w:p>'
        if isinstance(b, Picture):
            if not b.path:
                return "<w:p>%s</w:p>" % self.picture(b)
            x = self.picture(b, at, it.w, it.h, it.angle, **how)
            return empty % x if x.startswith("<w:r><w:drawing") else x
        if isinstance(b, Table):
            title = "<w:p><w:r><w:rPr><w:b/></w:rPr>%s</w:r></w:p>" % text_xml(b.name) if b.name and b.name_shown and wrap == "square" else ""
            return title + self.table(b, it.w or self.wide, at if wrap != "square" else None) + "<w:p/>"
        words = any(isinstance(x, Para) and (x.text.strip() or any(r.picture for r in x.runs)) or isinstance(x, Table) for x in b.blocks)
        rid = None
        if b.fill_picture and b.fill_picture.path:
            data, kind, path = self.pics.shown(b.fill_picture.path, OFFICE)
            rid = self.rels.add("image", "media/" + self.zip.picture("word", path, data, kind)) if data else None
        if b.role == "contents" or (words and it.h > self.doc.height * 1.2):
            return self.blocks(b.blocks)
        if not words and not b.fill and not b.stroke and not rid:
            return ""
        inset = emu(b.inset)
        inner = '<wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx>' % self.inside(b.blocks, it.w) if words else ""
        graphic = ('<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>'
                   '<wps:cNvSpPr/><wps:spPr><a:xfrm%s><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>%s%s</wps:spPr>%s'
                   '<wps:bodyPr lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="%s"/></wps:wsp></a:graphicData></a:graphic>' % (
                       turned(it.angle), max(emu(it.w), 1), max(emu(it.h), 1), geometry(b.form, b.path, it.w, it.h), paint(b, rid), inner,
                       inset, inset, inset, inset, {"middle": "ctr", "bottom": "b"}.get(b.valign, "t")))
        drawing = self.frame(it.w, it.h, "Text Box" if words else "Shape", "", graphic, at, **how)
        return empty % ('<w:r><mc:AlternateContent><mc:Choice Requires="wps">%s</mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>' % drawing)

    def inside(self, blocks, width):
        x = self.blocks(blocks, tight=True, width=max(width - 8, 20))
        return x if x.endswith("</w:p>") else x + "<w:p/>"

    # ------------------------------------------------------------------ tables
    def table(self, t, width, at=None):
        rows, cols = t.used()
        cols = min(cols, 63)  # Word's limit
        if t.used()[1] > 63:
            self.doc.warn("Word tables stop at 63 columns; %s has more, so use the Excel file for all of it" % (t.name or "a table"))
        shown = [c for c in range(cols) if c not in t.hidden_cols] or [0]
        widths = [(t.widths[c] if c < len(t.widths) else 98.0) or 98.0 for c in shown]
        k = min(1.0, width / sum(widths))
        widths = [max(6.0, w * k) for w in widths]
        out = ['<w:tbl><w:tblPr>%s<w:tblW w:w="%d" w:type="dxa"/><w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar>'
               '<w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>%s</w:tblGrid>' % (
                   '<w:tblpPr w:leftFromText="0" w:rightFromText="0" w:vertAnchor="page" w:horzAnchor="page" w:tblpX="%d" w:tblpY="%d"/>'
                   % (max(1, twips(at[0])), max(1, twips(at[1]))) if at else "", twips(sum(widths)), "".join(
                       '<w:%s w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' % s for s in ("top", "left", "bottom", "right", "insideH", "insideV")),
                   "".join('<w:gridCol w:w="%d"/>' % twips(w) for w in widths))]
        spans = {}  # covered cell: (first row of its merge, columns)
        for (r, c), cell in t.cells.items():
            if cell.rows > 1:
                for rr in range(r + 1, r + cell.rows):
                    spans[rr, c] = cell
        for r in range(rows):
            if r in t.hidden_rows:
                continue
            out.append("<w:tr>%s" % ("<w:trPr><w:tblHeader/></w:trPr>" if r < t.header_rows else ""))
            i = 0
            while i < len(shown):
                c = shown[i]
                cell, above = t.cells.get((r, c)), spans.get((r, c))
                who = cell or above
                n = 1
                if who and who.cols > 1:
                    n = max(1, sum(1 for x in shown[i:] if x < c + who.cols))
                look = cell.look if cell else above.look if above else {}
                merge = '<w:vMerge/>' if above and not cell else '<w:vMerge w:val="restart"/>' if cell and cell.rows > 1 else ""
                out.append('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s%s%s%s</w:tcPr>%s</w:tc>' % (
                    twips(sum(widths[i:i + n])), '<w:gridSpan w:val="%d"/>' % n if n > 1 else "", merge,
                    '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % hexed(look["fill"]) if look.get("fill") else "",
                    '<w:vAlign w:val="%s"/>' % ("center" if look["valign"] == "middle" else "bottom")
                    if look.get("valign") in ("middle", "bottom") else "", self.cell(cell, sum(widths[i:i + n]))))
                i += n
            out.append("</w:tr>")
        out.append("</w:tbl>")
        return "".join(out)

    def cell(self, cell, width):
        if not cell or not (cell.text or cell.blocks):
            return "<w:p/>"
        if cell.blocks:
            return self.inside(cell.blocks, width)
        align = cell.look.get("align") or ("right" if cell.kind in ("number", "date", "duration") else "")
        return '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>%s</w:pPr><w:r>%s%s</w:r></w:p>' % (
            '<w:jc w:val="%s"/>' % JC[align] if align in JC else "", rpr(cell.look), text_xml(cell.text))

    # ------------------------------------------------------------------ the whole file
    def side(self, blocks, tag, name):
        """A header or footer part; the same words are stored once."""
        key = (name, repr([(r.text, r.field) for b in blocks if isinstance(b, Para) for r in b.runs]))
        if key not in self.sides:
            n = "%s%d" % (name, len(self.sides) + 1)
            outer, self.rels = self.rels, Rels()
            self.zip.part("word/%s.xml" % n, "<w:%s %s>%s</w:%s>" % (tag, NS, self.inside(blocks, self.wide), tag), KIND + name + "+xml")
            if self.rels.items:
                self.zip.part("word/_rels/%s.xml.rels" % n, self.rels.xml())
            self.rels = outer
            self.sides[key] = self.rels.add(name, n + ".xml")
        return '<w:%sReference w:type="default" r:id="%s"/>' % (name, self.sides[key])

    def section(self):
        """Page size, margins, header and footer of the section that ends here."""
        d = self.doc
        head, foot = sides(d, self.done)
        self.done += 1
        refs = "".join(self.side(b, t, n) for b, t, n in ((head, "hdr", "header"), (foot, "ftr", "footer")) if b or len(d.sections) > 1)
        left, top, right, bottom = (min(max(m, 0), 700) for m in d.margins)
        return '<w:sectPr>%s<w:pgSz w:w="%d" w:h="%d"%s/><w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" w:header="%d" ' \
            'w:footer="%d" w:gutter="0"/></w:sectPr>' % (
                refs, twips(d.width), twips(d.height), ' w:orient="landscape"' if d.width > d.height else "", twips(top), twips(right),
                twips(bottom), twips(left), twips(min(36, top / 2)), twips(min(36, bottom / 2)))

    def write(self, title):
        d = self.doc
        if d.app == "Numbers" or is_layout(d):
            body = []
            for i, p in enumerate(d.pages):
                if i:
                    body.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
                if d.app == "Numbers":
                    body.append(self.para(Para([Run(p.name)], heading=1)))
                    for it in reading_order(p.items):
                        body.append(self.floating(it) if not isinstance(it.item, Shape) else self.blocks(it.item.blocks))
                else:
                    body += [self.floating(it, "none") for it in p.items]
            body = "".join(body)
        else:
            body = self.blocks(flow(d))
        sect = self.section()
        self.zip.part("word/document.xml", "<w:document %s>%s</w:document>" % (
            NS, "<w:body>%s%s</w:body>" % (body or "<w:p/>", sect)), KIND + "document.main+xml")
        self._notes()
        self.zip.part("word/_rels/document.xml.rels", self.main.xml())
        self.zip.part("word/styles.xml", styles(d, self.body_look), KIND + "styles+xml")
        self.zip.part("word/numbering.xml", '<w:numbering xmlns:w="%s">%s%s</w:numbering>' % (W, "".join(self.lists.xml), "".join(
            '<w:num w:numId="%d"><w:abstractNumId w:val="%d"/></w:num>' % (n + 1, n + 1) for n in range(len(self.lists.xml)))),
            KIND + "numbering+xml")
        self.zip.part("word/settings.xml", '<w:settings xmlns:w="%s"><w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>'
                      '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'
                      '</w:compat></w:settings>' % W, KIND + "settings+xml")
        self.zip.close("word/document.xml", title)

    def _notes(self):
        self.rels, i, out = Rels(), 0, []
        while i < len(self.notes):  # a note can hold notes
            x = self.inside(self.notes[i], self.wide)
            mark = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>'
            x = x.replace("</w:pPr>", "</w:pPr>" + mark, 1)
            out.append('<w:footnote w:id="%d">%s</w:footnote>' % (i + 2, x))
            i += 1
        ends = '<w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote ' \
            'w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        self.zip.part("word/footnotes.xml", "<w:footnotes %s>%s%s</w:footnotes>" % (NS, ends, "".join(out)), KIND + "footnotes+xml")
        if self.rels.items:
            self.zip.part("word/_rels/footnotes.xml.rels", self.rels.xml())


def turned(angle):
    return ' rot="%d"' % (round(angle % 360 * 60000)) if angle and abs(angle % 360) > 0.01 else ""


def common_look(doc):
    """The font and size most of the text uses."""
    count = {"font": {}, "size": {}}

    def walk(blocks):
        for b in blocks:
            b = b.item if isinstance(b, Placed) else b
            if isinstance(b, Para):
                for r in b.runs:
                    for k in count:
                        if r.props.get(k):
                            count[k][r.props[k]] = count[k].get(r.props[k], 0) + len(r.text)
            elif isinstance(b, Shape):
                walk(b.blocks)
    walk(doc.body)
    if not count["size"]:
        for p in doc.pages:
            walk(p.items)
    return {k: max(v, key=v.get) if v else {"font": "Helvetica Neue", "size": 11.0}[k] for k, v in count.items()}


def styles(doc, look):
    """Heading styles that look like the document's own."""
    seen = {}
    for b in doc.body:
        if isinstance(b, Para) and b.heading and b.heading not in seen and b.runs:
            seen[b.heading] = b.runs[0].props
    f = esc(look["font"])
    out = [HEAD, '<w:styles xmlns:w="%s"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
           '<w:sz w:val="%d"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" '
           'w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' % (W, f, f, f, f, max(2, round(look["size"] * 2)))]
    for key, sid, name, size in [("title", "Title", "Title", 28), ("subtitle", "Subtitle", "Subtitle", 16)] + [
            (n, "Heading%d" % n, "heading %d" % n, max(18 - 2 * n + 2, 11)) for n in range(1, 7)]:
        level = '<w:outlineLvl w:val="%d"/>' % (key - 1) if isinstance(key, int) else ""
        out.append('<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
                   '<w:qFormat/><w:pPr><w:keepNext/>%s</w:pPr>%s</w:style>' % (sid, name, level, rpr(
                       {k: v for k, v in seen[key].items() if k != "link"} if key in seen else {"bold": key != "subtitle", "size": size})))
    return "".join(out) + "</w:styles>"


def write(doc, pictures, path, title):
    """The document may be scaled down: Word's largest page is 22 inches."""
    big = max(doc.width, doc.height)
    if big > 1584:
        doc = scaled(copy.deepcopy(doc, {id(doc.package): doc.package}), 1584 / big)
    Docx(doc, pictures, path).write(title)
