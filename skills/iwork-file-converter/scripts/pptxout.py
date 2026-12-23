"""Write a presentation as PowerPoint .pptx: editable text, shapes, pictures, tables and presenter notes, in place."""
import copy
import re

from docxout import read_label, turned
from model import Para, Picture, Placed, Run, Shape, Table, scaled
from office import A, DOC, Office, Rels, crop_xml, emu, esc, geometry, hexed, paint, shade
from pictures import OFFICE
from textread import plain

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (A, DOC, P)
KIND = "application/vnd.openxmlformats-officedocument.presentationml."
ALIGN = {"left": "l", "center": "ctr", "right": "r", "justify": "just"}
TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" ' \
    'cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
NUMBERS = {"decimal": "arabic", "lowerLetter": "alphaLc", "upperLetter": "alphaUc", "lowerRoman": "romanLc", "upperRoman": "romanUc"}
WRAPS = {"#.": "Period", "(#)": "ParenBoth", "#)": "ParenR", "#": "Plain"}


def look(p, rels, tag="a:rPr"):
    """Character properties."""
    at = ' lang="en-US"'
    if p.get("size"):
        at += ' sz="%d"' % min(max(round(p["size"] * 100), 100), 400000)
    for key, name in (("bold", "b"), ("italic", "i")):
        if p.get(key):
            at += ' %s="1"' % name
    if p.get("underline"):
        at += ' u="sng"'
    if p.get("strike"):
        at += ' strike="sngStrike"'
    if p.get("caps"):
        at += ' cap="%s"' % ("all" if p["caps"] == "caps" else "small")
    if p.get("sup"):
        at += ' baseline="%d"' % (30000 if p["sup"] == "super" else -25000)
    inner = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % hexed(p["color"]) if p.get("color") else ""
    if p.get("back"):
        inner += '<a:highlight><a:srgbClr val="%s"/></a:highlight>' % hexed(p["back"])
    if p.get("font"):
        f = esc(p["font"])
        inner += '<a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/>' % (f, f, f)
    rid = rels.link(p.get("link")) if rels else None
    if rid:
        inner += '<a:hlinkClick r:id="%s"/>' % rid
    return "<%s%s>%s</%s>" % (tag, at, inner, tag)


def paragraph(b, rels, base=None):
    p, at, inner = b.props, "", ""
    if ALIGN.get(p.get("align")):
        at += ' algn="%s"' % ALIGN[p["align"]]
    size = max([r.props.get("size") or 0 for r in b.runs] or [0]) or 18
    if b.bullet:
        depth = min(b.bullet[0], 8)
        hang = min(size * 1.1, 60)
        at += ' lvl="%d" marL="%d" indent="%d"' % (depth, emu(hang * (depth + 1)), -emu(hang))
    elif p.get("left") or p.get("first"):
        at += ' marL="%d" indent="%d"' % (max(0, emu(p.get("left", 0))), emu(p.get("first", 0) - p.get("left", 0)))
    mode, line = p.get("line") or (0, 1.0)
    if mode == 0 and 0 < line != 1.0:
        inner += '<a:lnSpc><a:spcPct val="%d"/></a:lnSpc>' % (min(max(line, 0.3), 9) * 100000)
    for key, tag in (("before", "spcBef"), ("after", "spcAft")):
        if p.get(key, 0) > 0:
            inner += '<a:%s><a:spcPts val="%d"/></a:%s>' % (tag, min(p[key], 1500) * 100, tag)
    if b.bullet:
        fmt, value, shape = read_label(b.bullet[1]) if b.bullet[2] == "number" else ("bullet", 1, b.bullet[1])
        if fmt in NUMBERS and shape in WRAPS:
            inner += '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="%s%s" startAt="%d"/>' % (NUMBERS[fmt], WRAPS[shape], min(max(value, 1), 32767))
        else:
            inner += '<a:buFont typeface="Arial"/><a:buChar char="%s"/>' % esc(b.bullet[1] or "\u2022")
    else:
        inner += "<a:buNone/>"
    out = ["<a:p><a:pPr%s>%s</a:pPr>" % (at, inner)]
    for r in b.runs:
        q = dict(base or {}, **r.props)
        if r.field:
            out.append('<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">%s<a:t>%s</a:t></a:fld>' % (look(q, rels), esc(r.text or "1")))
            continue
        for part in re.split("([\v\n])", r.text):
            if part in ("\v", "\n"):
                out.append("<a:br>%s</a:br>" % look(q, None))
            elif part:
                out.append("<a:r>%s<a:t>%s</a:t></a:r>" % (look(q, rels), esc(part)))
    if not b.runs:
        out.append(look(base or {}, None, "a:endParaRPr"))
    return "".join(out) + "</a:p>"


def paragraphs(blocks, rels, base=None):
    out = [paragraph(b, rels, base) for b in blocks if isinstance(b, Para)]
    return "".join(out) or "<a:p><a:endParaRPr/></a:p>"


class Slide:
    def __init__(self, pptx, page):
        self.x, self.rels, self.n, self.page = pptx, Rels(), 1, page
        self.titled = False

    def name(self, what, alt=""):
        self.n += 1
        return '<p:cNvPr id="%d" name="%s %d"%s/>' % (self.n, what, self.n, ' descr="%s"' % esc(alt) if alt else "")

    def place(self, it, tag="a:xfrm"):
        return '<%s%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></%s>' % (
            tag, turned(it.angle) if tag == "a:xfrm" else "", emu(it.x), emu(it.y), max(emu(it.w), 0), max(emu(it.h), 0), tag)

    def media(self, path):
        data, kind, path = self.x.pics.shown(path, OFFICE)
        return self.rels.add("image", "../media/" + self.x.zip.picture("ppt", path, data, kind)) if data else None

    def item(self, it):
        b = it.item
        if isinstance(b, Picture):
            rid = self.media(b.path) if b.path else None
            if not rid:
                said = self.x.pics.names.get(b.path or b.movie)
                words = "%s: see images/%s" % (b.kind, said) if said else "missing picture: %s" % (b.name or "no name")
                return self.item(Placed(Shape([Para([Run(words, {"size": 12.0, "color": "#777777"})])], None, "#bbbbbb", 1.0), it.x, it.y, it.w, it.h))
            return ('<p:pic><p:nvPicPr>%s<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill>'
                    '<a:blip r:embed="%s"/>%s<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>%s<a:prstGeom prst="rect"><a:avLst/>'
                    '</a:prstGeom></p:spPr></p:pic>' % (self.name("Picture", b.alt or b.name), rid, crop_xml(b.crop), self.place(it)))
        if isinstance(b, Table):
            return self.table(it, b)
        out = []
        inner = [x for x in b.blocks if isinstance(x, (Table, Picture))]
        rid = self.media(b.fill_picture.path) if b.fill_picture and b.fill_picture.path else None
        words = plain([x for x in b.blocks if isinstance(x, Para)]).strip()
        role = '<p:ph type="title"/>' if b.role == "title" and words and not self.titled else ""
        self.titled = self.titled or bool(role)
        pad = emu(b.inset)
        out.append('<p:sp><p:nvSpPr>%s<p:cNvSpPr%s/><p:nvPr>%s</p:nvPr></p:nvSpPr><p:spPr>%s%s%s</p:spPr><p:txBody><a:bodyPr wrap="square" lIns="%d" '
                   'tIns="%d" rIns="%d" bIns="%d" anchor="%s">%s</a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>' % (
                       self.name("Title" if role else "Text" if words else "Shape"), "", role, self.place(it),
                       geometry(b.form, b.path, it.w, it.h), paint(b, rid), pad, pad, pad, pad,
                       {"middle": "ctr", "bottom": "b"}.get(b.valign, "t"), "<a:spAutoFit/>" if b.grow else "<a:normAutofit/>",
                       paragraphs(b.blocks, self.rels)))
        for p in [r.picture for x in b.blocks if isinstance(x, Para) for r in x.runs if r.picture] + inner:
            w, h = (p.w or it.w, p.h or it.h) if isinstance(p, Picture) else (it.w, it.h)
            out.append(self.item(Placed(p, it.x, it.y, w, h)))
        return "".join(out)

    def table(self, it, t):
        rows, cols = t.used()
        if rows * cols > 5000:
            self.x.doc.warn("a table on %s is very long; only its first rows fit in PowerPoint, the .txt has all of it" % self.page.name)
            rows = max(1, 5000 // cols)
        cs = [c for c in range(cols) if c not in t.hidden_cols] or [0]
        rs = [r for r in range(rows) if r not in t.hidden_rows] or [0]
        widths = [(t.widths[c] if c < len(t.widths) else 98.0) or 98.0 for c in cs]
        k = it.w / sum(widths) if it.w > 10 else 1.0
        high = it.h / len(rs) if it.h > 10 else 20.0
        lines = "".join('<a:%s w="6350"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:%s>' % (s, s) for s in ("lnL", "lnR", "lnT", "lnB"))
        body = []
        for r in rs:
            body.append('<a:tr h="%d">' % emu(high))
            for c in cs:
                cell = t.cells.get((r, c))
                at = ""
                if cell and cell.cols > 1:
                    at += ' gridSpan="%d"' % max(1, sum(1 for x in cs if c <= x < c + cell.cols))
                if cell and cell.rows > 1:
                    at += ' rowSpan="%d"' % max(1, sum(1 for x in rs if r <= x < r + cell.rows))
                if (r, c) in t.covered:
                    head = next(((hr, hc) for (hr, hc), h in t.cells.items() if hr <= r < hr + h.rows and hc <= c < hc + h.cols), (r, c))
                    at += (' hMerge="1"' if head[1] < c else "") + (' vMerge="1"' if head[0] < r else "")
                own = {k2: v for k2, v in (cell.look if cell else {}).items() if k2 in ("bold", "italic", "color", "size", "font", "underline", "strike")}
                if cell and cell.blocks:
                    words = paragraphs(cell.blocks, self.rels, own)
                else:
                    align = (cell.look.get("align") or ("right" if cell.kind in ("number", "date", "duration") else "")) if cell else ""
                    words = paragraph(Para([Run(cell.text)] if cell and cell.text else [], {"align": align}), self.rels, own)
                fill = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % hexed(cell.look["fill"]) if cell and cell.look.get("fill") else "<a:noFill/>"
                body.append('<a:tc%s><a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody><a:tcPr marL="50800" marR="50800" marT="25400" marB="25400" '
                            'anchor="%s">%s%s</a:tcPr></a:tc>' % (at, words, {"middle": "ctr", "bottom": "b"}.get(cell.look.get("valign") if cell else "", "t"), lines, fill))
            body.append("</a:tr>")
        return ('<p:graphicFrame><p:nvGraphicFramePr>%s<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/>'
                '</p:nvGraphicFramePr>%s<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr%s/>'
                '<a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData></a:graphic></p:graphicFrame>' % (
                    self.name("Table"), self.place(it, "p:xfrm"), ' firstRow="1"' if t.header_rows else "",
                    "".join('<a:gridCol w="%d"/>' % emu(w * k) for w in widths), "".join(body)))

    def xml(self):
        pg = self.page
        rid = self.media(pg.background_picture.path) if pg.background_picture and pg.background_picture.path else None
        back = ""
        if rid:
            back = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>' % rid
        elif pg.gradient:
            back = "<p:bg><p:bgPr>%s<a:effectLst/></p:bgPr></p:bg>" % shade(pg.gradient)
        elif pg.background:
            back = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' % hexed(pg.background)
        items = "".join(self.item(it) for it in pg.items)
        return '<p:sld %s%s><p:cSld>%s<p:spTree>%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' % (
            NS, ' show="0"' if pg.hidden else "", back, TREE, items)


THEME = ('<a:theme xmlns:a="%s" name="Plain"><a:themeElements><a:clrScheme name="Plain"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr '
         'val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>%s<a:hlink><a:srgbClr val="0563C1"/>'
         '</a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Plain"><a:majorFont><a:latin '
         'typeface="Helvetica Neue"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Helvetica Neue"/><a:ea '
         'typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Plain"><a:fillStyleLst>%s</a:fillStyleLst><a:lnStyleLst>%s'
         '</a:lnStyleLst><a:effectStyleLst>%s</a:effectStyleLst><a:bgFillStyleLst>%s</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>' % (
             A, "".join('<a:accent%d><a:srgbClr val="%s"/></a:accent%d>' % (i + 1, c, i + 1) for i, c in enumerate(
                 ("4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"))), '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3,
             '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' * 3,
             "<a:effectStyle><a:effectLst/></a:effectStyle>" * 3, '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3))
MAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" ' \
    'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'


def _holder(n, kind, x, y, w, h, words, idx=""):
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="%s"%s/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>%s</p:sp>' % (
                n, kind, kind, idx, x, y, w, h, words))


class Pptx:
    def __init__(self, doc, pictures, path):
        self.doc, self.pics, self.zip = doc, pictures, Office(path)

    def write(self, title):
        d, z, main = self.doc, self.zip, Rels()
        w, h = emu(max(d.width, 72)), emu(max(d.height, 72))
        said = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>%s</a:t></a:r></a:p></p:txBody>'
        head = _holder(2, "title", w // 12, h // 20, w * 10 // 12, h // 6, said % "Title")
        masters = '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="%s"/></p:sldMasterIdLst>' % main.add("slideMaster", "slideMasters/slideMaster1.xml")
        z.part("ppt/slideMasters/slideMaster1.xml", '<p:sldMaster %s><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/>'
               '</p:bgPr></p:bg><p:spTree>%s%s</p:spTree></p:cSld>%s<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
               '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>' % (NS, TREE, head, MAP), KIND + "slideMaster+xml")
        rels = Rels()
        rels.add("slideLayout", "../slideLayouts/slideLayout1.xml")
        rels.add("theme", "../theme/theme1.xml")
        z.part("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels.xml())
        z.part("ppt/slideLayouts/slideLayout1.xml", '<p:sldLayout %s type="titleOnly" preserve="1"><p:cSld name="Title Only"><p:spTree>%s%s</p:spTree></p:cSld>'
               '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' % (NS, TREE, head), KIND + "slideLayout+xml")
        rels = Rels()
        rels.add("slideMaster", "../slideMasters/slideMaster1.xml")
        z.part("ppt/slideLayouts/_rels/slideLayout1.xml.rels", rels.xml())
        z.part("ppt/theme/theme1.xml", THEME, "application/vnd.openxmlformats-officedocument.theme+xml")
        noted = any(plain(p.notes).strip() for p in d.pages)
        if noted:
            masters += '<p:notesMasterIdLst><p:notesMasterId r:id="%s"/></p:notesMasterIdLst>' % main.add("notesMaster", "notesMasters/notesMaster1.xml")
            self.notes_master(w, h)
        ids = []
        for n, page in enumerate(d.pages, 1):
            s = Slide(self, page)
            s.rels.add("slideLayout", "../slideLayouts/slideLayout1.xml")
            xml = s.xml()
            if plain(page.notes).strip():
                s.rels.add("notesSlide", "../notesSlides/notesSlide%d.xml" % n)
                self.notes(n, page, w, h)
            z.part("ppt/slides/slide%d.xml" % n, xml, KIND + "slide+xml")
            z.part("ppt/slides/_rels/slide%d.xml.rels" % n, s.rels.xml())
            ids.append('<p:sldId id="%d" r:id="%s"/>' % (255 + n, main.add("slide", "slides/slide%d.xml" % n)))
        main.add("theme", "theme/theme1.xml")
        z.part("ppt/presentation.xml", '<p:presentation %s>%s%s<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (
            NS, masters, "<p:sldIdLst>%s</p:sldIdLst>" % "".join(ids) if ids else "", w, h), KIND + "presentation.main+xml")
        z.part("ppt/_rels/presentation.xml.rels", main.xml())
        z.close("ppt/presentation.xml", title)

    @staticmethod
    def _picture_of_slide(w, h):
        high = 3429000
        wide = min(high * w // h, 5943600)
        high = wide * h // w
        return ('<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr>'
                '<p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="685800"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom '
                'prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>' % ((6858000 - wide) // 2, wide, high))

    def notes_master(self, w, h):
        said = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Notes</a:t></a:r></a:p></p:txBody>'
        self.zip.part("ppt/notesMasters/notesMaster1.xml", '<p:notesMaster %s><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
                      '<a:effectLst/></p:bgPr></p:bg><p:spTree>%s%s%s</p:spTree></p:cSld>%s</p:notesMaster>' % (
                          NS, TREE, self._picture_of_slide(w, h), _holder(3, "body", 685800, 4400000, 5486400, 4100000, said, ' idx="1"'), MAP), KIND + "notesMaster+xml")
        rels = Rels()
        rels.add("theme", "../theme/theme2.xml")
        self.zip.part("ppt/notesMasters/_rels/notesMaster1.xml.rels", rels.xml())
        self.zip.part("ppt/theme/theme2.xml", THEME, "application/vnd.openxmlformats-officedocument.theme+xml")

    def notes(self, n, page, w, h):
        rels = Rels()
        rels.add("notesMaster", "../notesMasters/notesMaster1.xml")
        rels.add("slide", "../slides/slide%d.xml" % n)
        slim = [Para([Run(r.text, {k: v for k, v in r.props.items() if k in ("bold", "italic", "underline", "strike", "link")}) for r in b.runs],
                     {}, bullet=b.bullet) for b in page.notes if isinstance(b, Para)]
        body = "<p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody>" % paragraphs(slim, rels)
        self.zip.part("ppt/notesSlides/notesSlide%d.xml" % n, '<p:notes %s><p:cSld><p:spTree>%s%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/>'
                      '</p:clrMapOvr></p:notes>' % (NS, TREE, self._picture_of_slide(w, h), _holder(3, "body", 685800, 4400000, 5486400, 4100000, body, ' idx="1"')),
                      KIND + "notesSlide+xml")
        self.zip.part("ppt/notesSlides/_rels/notesSlide%d.xml.rels" % n, rels.xml())


def write(doc, pictures, path, title):
    """The document may be scaled down: PowerPoint's largest slide is 56 inches."""
    big = max(doc.width, doc.height)
    if big > 4032:
        doc = scaled(copy.deepcopy(doc, {id(doc.package): doc.package}), 4032 / big)
    Pptx(doc, pictures, path).write(title)
