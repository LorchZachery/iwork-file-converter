"""Write a document as one web page with everything in it. The same page, printed by a browser, is the PDF."""
import base64
import hashlib
import re
from html import escape

from model import Break, Para, Picture, Placed, Shape, Table, flow, is_layout, reading_order, sides
from office import SAFE_LINK
from pictures import MIME, WEB, pixels
from textread import plain

SERIF = re.compile(r"times|georgia|garamond|baskerville|palatino|didot|bodoni|cochin|hoefler|serif|iowan|charter|cambria|superclarendon|"
                   r"rockwell|new york|bookman|minion|caslon|century", re.I)
MONO = re.compile(r"mono|courier|menlo|monaco|consolas|andale", re.I)
BAD = re.compile("[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]")

CSS = """
*{box-sizing:border-box;print-color-adjust:exact;-webkit-print-color-adjust:exact}
body{margin:0;background:#e9eaec;color:#000;font:11pt "Helvetica Neue",Helvetica,Arial,sans-serif}
p,h1,h2,h3,h4,h5,h6{margin:0;font-size:inherit;font-weight:inherit;line-height:1.2;white-space:pre-wrap;tab-size:36pt;overflow-wrap:break-word}
a{color:inherit}a.l{color:#0068da}sup,sub{line-height:0;font-size:65%}
.pic{display:inline-block;background-repeat:no-repeat;background-size:100% 100%;max-width:100%}
.gone{border:1px dashed #999;color:#666;padding:4pt;font-size:9pt;overflow:hidden}
.row{display:flex;justify-content:space-between;gap:12pt}.row>*{flex:1 1 0}.row>:nth-child(2):not(:last-child){text-align:center}.row>:last-child{text-align:right}
.toc{display:flex;gap:8pt}.toc>:first-child{flex:1}
.item{display:block;position:relative}.item>.mark{position:absolute;right:100%;margin-right:.45em;white-space:nowrap}
table{border-collapse:collapse;table-layout:fixed;font-size:10pt}td,th{border:.5pt solid #bfbfbf;padding:2pt 4pt;vertical-align:top;font-weight:inherit;
text-align:left;white-space:pre-wrap;overflow-wrap:break-word;height:15pt}td.n{text-align:right}
.name{font-weight:600;margin:0 0 4pt}
.slide{position:relative;overflow:hidden;contain:size;background:#fff;margin:0 auto}
.at{position:absolute;display:flex;flex-direction:column}.at>.in{width:100%}.at>svg{position:absolute;inset:0;width:100%;height:100%;overflow:visible}
.at>.in{position:relative}.at .pic{max-width:none}
.notes{max-width:900px;margin:8px auto 0;padding:10px 14px;background:#fffbe8;border-left:3px solid #e2c044;font-size:10.5pt}
.tag{max-width:900px;margin:0 auto;padding:4px 0;color:#666;font-size:9.5pt}
.paper{position:relative;background:#fff;margin:24px auto;overflow-x:clip}
.flow{position:relative;isolation:isolate}.anchor{position:relative;height:0}
.sheet{background:#fff;margin:0 0 24px;padding:18px 24px}.sheet h1{font-size:16pt;font-weight:600;margin-bottom:12pt}.sheet>div{margin-bottom:18pt}
.wide{overflow-x:auto}nav{position:sticky;top:0;z-index:9;background:#33373d;padding:8px 16px;display:flex;gap:16px;overflow-x:auto;white-space:nowrap}
nav a{color:#fff;text-decoration:none}
.foot{border-top:.5pt solid #999;margin-top:24pt;padding-top:6pt;font-size:9pt}.foot div{display:flex;gap:6pt}
hr.cut{border:0;border-top:1px dashed #bbb;margin:18pt 0}
@media screen{.slide{zoom:var(--z,1);box-shadow:0 1px 6px #0003}.stack>section{padding:20px 0 4px}}
@media print{body{background:none}.notes,.tag,nav,.hid,hr.cut{display:none!important}.slide{break-after:page;break-inside:avoid}
section:last-child>.slide{break-after:auto}.paper{margin:0;padding:0!important;width:auto!important;min-height:0!important;overflow:visible}.brk{break-after:page}
.sheet{padding:0;margin:0}.sheet+.sheet{break-before:page}.wide{overflow:visible;zoom:var(--k,1)}thead{display:table-header-group}tr{break-inside:avoid}}
"""

# Slides are shown as wide as the window; text that needs more room here than in Apple's app (another font) is made smaller.
JS = """(function(){var s=document.querySelectorAll('.slide');function z(){var w=document.documentElement.clientWidth-32;
s.forEach(function(e){e.style.setProperty('--z',Math.min(1,w/(parseFloat(e.style.width)*4/3)))})}z();addEventListener('resize',z);
document.querySelectorAll('.fit').forEach(function(b){var i=b.firstElementChild,k=1;if(b.lastElementChild!==i)i=b.lastElementChild;
while(k>.45&&(i.offsetHeight*k>b.clientHeight+1||i.scrollWidth>i.clientWidth+2)){k-=.04;i.style.zoom=k}})})();"""


def esc(s):
    return escape(BAD.sub("", s.replace("\v", "\n")), quote=True)


def num(v):
    return ("%.2f" % v).rstrip("0").rstrip(".")


def family(name):
    name = re.sub(r"[^\w .&+-]", "", name)
    rest = 'Menlo,"Courier New",monospace' if MONO.search(name) else 'Georgia,"Times New Roman",serif' if SERIF.search(name) else \
        '"Helvetica Neue",Helvetica,Arial,sans-serif'
    return 'font-family:"%s",%s' % (name, rest)


def char_css(p):
    out = []
    if p.get("bold"):
        out.append("font-weight:700")
    if p.get("italic"):
        out.append("font-style:italic")
    lines = [n for k, n in (("underline", "underline"), ("strike", "line-through")) if p.get(k)]
    if lines:
        out.append("text-decoration:" + " ".join(lines))
    if p.get("size"):
        out.append("font-size:%spt" % num(p["size"]))
    if p.get("font"):
        out.append(family(p["font"]))
    if p.get("color"):
        out.append("color:" + p["color"])
    if p.get("back"):
        out.append("background:" + p["back"])
    if p.get("caps"):
        out.append("text-transform:uppercase" if p["caps"] == "caps" else "font-variant:small-caps")
    return ";".join(out)


def gradient_css(g):
    return "linear-gradient(%ddeg,%s)" % ((g[0] + 90) % 360, ",".join("%s %s%%" % (c, num(at * 100)) for c, at in g[1]))


class Html:
    def __init__(self, doc, pictures):
        self.doc, self.pics = doc, pictures
        self.classes, self.images, self.notes, self.clips = {}, {}, [], 0

    # ------------------------------------------------------------------ styles and pictures, each stored once
    def cls(self, css, *more):
        names = list(more)
        if css:
            names.append(self.classes.setdefault(css, "c%d" % (len(self.classes) + 1)))
        return ' class="%s"' % " ".join(names) if names else ""

    def image(self, path):
        """The class that shows a picture, or None."""
        if not path:
            return None
        if path not in self.images:
            data, kind, _p = self.pics.shown(path, WEB)
            self.images[path] = ("i%d" % (len(self.images) + 1), data, kind) if data else None
        return self.images[path] and self.images[path][0]

    def picture(self, p, w=None, h=None, fill=False):
        name = self.image(p.path)
        w, h = w or p.w, h or p.h
        if name and not (w and h):
            w, h = (v * 0.75 for v in pixels(self.images[p.path][1]) or (400, 300))
        size = "width:100%;height:100%" if fill else "width:%spt;height:%spt" % (num(w or 200), num(h or 40))
        if not name:
            said = self.pics.names.get(p.path or p.movie)
            return '<span class="pic gone" style="%s">%s</span>' % (size, esc(
                "%s: see images/%s" % (p.kind, said) if said else "missing picture: %s" % (p.name or "no name")))
        if p.crop and min(1 - p.crop[0] - p.crop[2], 1 - p.crop[1] - p.crop[3]) > 0.001:
            l, t, r, b = p.crop
            size += ";background-size:%s%% %s%%;background-position:%s%% %s%%" % (
                num(100 / (1 - l - r)), num(100 / (1 - t - b)), num(100 * l / (l + r)) if l + r > 1e-6 else "0",
                num(100 * t / (t + b)) if t + b > 1e-6 else "0")
        alt = p.alt or p.name or p.kind
        x = '<span role="img" class="pic %s" style="%s" aria-label="%s"%s></span>' % (
            name, size, esc(alt), ' title="%s"' % esc("%s: images/%s" % (p.kind, self.pics.names.get(p.movie, p.name))) if p.kind != "picture" else "")
        return self.linked(p.link, x)

    @staticmethod
    def linked(url, x):
        return '<a href="%s" rel="noopener noreferrer">%s</a>' % (esc(url), x) if url and SAFE_LINK.match(url) else x

    # ------------------------------------------------------------------ text
    def runs(self, runs):
        out = []
        for r in runs:
            x = ""
            if r.picture:
                x += self.picture(r.picture)
            if r.text:
                p = r.props
                link = p.get("link") if p.get("link") and SAFE_LINK.match(p["link"]) else ""
                x += esc(r.text)
                if p.get("sup"):
                    x = "<%s>%s</%s>" % ((p["sup"][:3],) + (x,) + (p["sup"][:3],))
                css = char_css(p)
                if link:
                    x = '<a href="%s" rel="noopener noreferrer"%s>%s</a>' % (esc(link), self.cls(css, *([] if p.get("color") else ["l"])), x)
                elif css:
                    x = "<span%s>%s</span>" % (self.cls(css), x)
            if r.note is not None:
                self.notes.append(r.note)
                x += '<sup id="r%d"><a href="#n%d">%d</a></sup>' % ((len(self.notes),) * 3)
            out.append(x)
        return "".join(out)

    def para(self, b):
        p, css = b.props, []
        tag = "h%d" % {"title": 1, "subtitle": 2}.get(b.heading, b.heading) if b.heading else "p"
        size = max([r.props.get("size") or 0 for r in b.runs] or [0]) or 11
        if p.get("align") and p["align"] != "left":
            css.append("text-align:" + p["align"])
        for key, name in (("before", "padding-top"), ("after", "padding-bottom"), ("right", "margin-right")):
            if p.get(key, 0) > 0:
                css.append("%s:%spt" % (name, num(p[key])))
        if b.bullet:
            css.append("margin-left:%spt" % num(size * 1.1 * (min(b.bullet[0], 8) + 1)))
        elif p.get("left") or p.get("first"):
            css.append("margin-left:%spt;text-indent:%spt" % (num(p.get("left", 0)), num(p.get("first", 0) - p.get("left", 0))))
        mode, line = p.get("line") or (0, 1.0)
        if mode == 0 and 0 < line != 1.0:
            css.append("line-height:%s" % num(line * 1.2))
        elif mode in (1, 2) and line > 0:
            css.append("line-height:%spt" % num(line if mode == 2 else max(line, size * 1.2)))
        if p.get("fill"):
            css.append("background:" + p["fill"])
        css.append("font-size:%spt" % num(size))
        kinds = ["brk0"] if p.get("new_page") else []
        if p.get("tabs") and "\t" in b.text:
            inner = "".join("<span>%s</span>" % self.runs(part) for part in split_tabs(b.runs))
            kinds.append("row" if p["tabs"] == "three" else "toc")
        else:
            inner = self.runs(b.runs) or "<br>"
        if b.bullet:
            look = {k: v for k, v in (b.runs[0].props if b.runs else {}).items() if k in ("color", "size", "font", "bold")}
            if b.bullet[2] == "bullet":
                look.pop("font", None)
            inner = "<span%s>%s</span>%s" % (self.cls(char_css(look), "mark"), esc(b.bullet[1]), inner)
            kinds.append("item")
        return "<%s%s>%s</%s>" % (tag, self.cls(";".join(css), *kinds), inner, tag)

    def blocks(self, blocks):
        out = []
        for b in blocks:
            if isinstance(b, Placed):
                b = b.item
            if isinstance(b, Para):
                out.append(self.para(b))
            elif isinstance(b, Table):
                out.append(self.table(b))
            elif isinstance(b, Picture):
                out.append("<p>%s</p>" % self.picture(b))
            elif isinstance(b, Shape):
                out.append(self.blocks(b.blocks))
        return "".join(out)

    # ------------------------------------------------------------------ tables
    def table(self, t, width=None, height=0):
        rows, cols = t.used()
        shown = [c for c in range(cols) if c not in t.hidden_cols] or [0]
        lines = [r for r in range(rows) if r not in t.hidden_rows]
        widths = [(t.widths[c] if c < len(t.widths) else 98.0) or 98.0 for c in shown]
        k = min(1.0, width / sum(widths)) if width else 1.0
        out = ['<table style="width:%spt%s"><colgroup>%s</colgroup>' % (
            num(sum(widths) * k), ";height:%spt" % num(height) if height > 1 else "", "".join('<col style="width:%spt">' % num(w * k) for w in widths))]
        part = ""
        for r in lines:
            now = "thead" if r < t.header_rows else "tbody"
            if now != part:
                out.append(("</%s>" % part if part else "") + "<%s>" % now)
                part = now
            out.append("<tr>")
            for c in shown:
                if (r, c) in t.covered:
                    continue
                cell = t.cells.get((r, c))
                if not cell:
                    out.append("<td></td>")
                    continue
                span = ""
                if cell.cols > 1:
                    span += ' colspan="%d"' % max(1, sum(1 for x in shown if c <= x < c + cell.cols))
                if cell.rows > 1:
                    span += ' rowspan="%d"' % max(1, sum(1 for x in range(r, min(r + cell.rows, rows)) if x not in t.hidden_rows))
                look = cell.look
                css = [char_css(look)] if look else []
                if look.get("fill"):
                    css.append("background:" + look["fill"])
                if look.get("valign") in ("middle", "bottom"):
                    css.append("vertical-align:" + look["valign"])
                if look.get("align"):
                    css.append("text-align:" + look["align"])
                number = cell.kind in ("number", "date", "duration") and not look.get("align")
                tag = "th" if r < t.header_rows or c < t.header_cols else "td"
                css = ";".join(x for x in css if x)
                if number and tag == "th":
                    css += ";text-align:right"
                out.append("<%s%s%s%s>%s</%s>" % (
                    tag, self.cls(css, *(["n"] if number and tag == "td" else [])), span,
                    ' title="%s"' % esc(cell.comment) if cell.comment else "", self.blocks(cell.blocks) if cell.blocks else esc(cell.text), tag))
            out.append("</tr>")
        return "".join(out) + ("</%s>" % part if part else "") + "</table>"

    # ------------------------------------------------------------------ things at a place on a page
    def placed(self, it, dx=0.0, dy=0.0):
        b = it.item
        x, y, w, h = it.x - dx, it.y - dy, max(it.w, 0.1), max(it.h, 0.1)
        turn = ["rotate(%sdeg)" % num(it.angle)] if it.angle else []
        if isinstance(b, Picture):
            return self.box(x, y, w, h, turn, self.picture(b, fill=True))
        if isinstance(b, Table):
            name = '<div class="name">%s</div>' % esc(b.name) if b.name and b.name_shown else ""
            return self.box(x, y, w, None, turn, '<div class="in">%s%s</div>' % (name, self.table(b, w, h)))
        words = plain(b.blocks).strip() or any(isinstance(x, Table) or (isinstance(x, Para) and any(r.picture for r in x.runs)) for x in b.blocks)
        css, back = [], ""
        picture = self.image(b.fill_picture.path) if b.fill_picture else None
        if b.form in ("path", "line"):
            back = self.drawn(b, w, h, picture)
        else:
            if picture:
                css.append("background-size:100% 100%")
            elif b.gradient:
                css.append("background:" + gradient_css(b.gradient))
            elif b.fill:
                css.append("background:" + b.fill)
            if b.stroke:
                css.append("border:%spt solid %s" % (num(b.stroke_w), b.stroke))
            if b.form in ("round", "ellipse"):
                css.append("border-radius:" + ("50%" if b.form == "ellipse" else "%spt" % num(min(w, h) * 0.17)))
        if not words and not css and not back:
            return ""
        if b.opacity < 0.995:
            css.append("opacity:" + num(b.opacity))
        if words:
            css.append("padding:%spt" % num(b.inset))
            if b.valign in ("middle", "bottom"):
                css.append("justify-content:" + ("center" if b.valign == "middle" else "flex-end"))
            back += '<div class="in">%s</div>' % self.blocks(b.blocks)
        kinds = [picture] if picture and b.form not in ("path", "line") else []
        if words and b.grow:
            y += h / 2
            shift = {"center": 0.5, "right": 1.0}.get(b.grow, 0)
            turn.insert(0, "translate(%s%%,-50%%)" % num(-100 * shift))
            if b.grow != "down":
                x, w = x + w * shift, None
            h = None
        elif words:
            kinds.append("fit")
        return self.linked(b.link, self.box(x, y, w, h, turn, back, css, kinds))

    @staticmethod
    def box(x, y, w, h, turn, inner, css=(), kinds=()):
        css = ["left:%spt;top:%spt;width:%s" % (num(x), num(y), num(w) + "pt" if w else "max-content")] + (
            ["height:%spt" % num(h)] if h else []) + (["transform:" + " ".join(turn)] if turn else []) + list(css)
        return '<div class="%s" style="%s">%s</div>' % (" ".join(["at"] + list(kinds)), escape(";".join(css), quote=True), inner)

    def drawn(self, b, w, h, picture):
        """A free shape or a line as SVG; its points run from 0 to 1 over the box."""
        self.clips += 1
        key = "g%d" % self.clips
        d = "".join("Z" if c not in "MLCQ" else c + " ".join("%s,%s" % (num(px * w), num(py * h)) for px, py in pts) for c, pts in b.path or [])
        if not d:
            d = "M0,0L%s,%s" % (num(w), num(h))
        fill, defs = "none" if b.form == "line" or not b.fill else b.fill, ""
        if b.gradient and b.form != "line":
            fill = "url(#%s)" % key
            defs = '<linearGradient id="%s" gradientTransform="rotate(%d .5 .5)">%s</linearGradient>' % (
                key, b.gradient[0], "".join('<stop offset="%s" stop-color="%s"/>' % (num(at), c) for c, at in b.gradient[1]))
        out = ""
        if picture:
            unit = "".join("Z" if c not in "MLCQ" else c + " ".join("%.5f,%.5f" % pt for pt in pts) for c, pts in b.path or [])
            defs, fill = '<clipPath id="%s" clipPathUnits="objectBoundingBox"><path d="%s"/></clipPath>' % (key, unit), "none"
            out = '<span class="pic %s" style="position:absolute;inset:0;clip-path:url(#%s)"></span>' % (picture, key)
        return '%s<svg viewBox="0 0 %s %s" preserveAspectRatio="none" aria-hidden="true">%s<path d="%s" fill="%s"%s/></svg>' % (
            out, num(w), num(h), "<defs>%s</defs>" % defs if defs else "", d, fill,
            ' stroke="%s" stroke-width="%s"' % (b.stroke, num(b.stroke_w)) if b.stroke else "")

    # ------------------------------------------------------------------ the three kinds of document
    def slides(self):
        d, out = self.doc, []
        for n, p in enumerate(d.pages, 1):
            css = "width:%spt;height:%spt" % (num(d.width), num(d.height))
            back = self.image(p.background_picture.path) if p.background_picture else None
            if p.gradient:
                css += ";background:" + gradient_css(p.gradient)
            elif p.background:
                css += ";background-color:" + p.background
            what = "" if d.app != "Keynote" else '<div class="tag">Slide %d%s%s</div>' % (n, ": " + esc(p.name) if p.name else "", " (hidden)" if p.hidden else "")
            fill = '<div class="at pic %s" style="inset:0;background-size:cover;background-position:center"></div>' % back if back else ""
            notes = '<div class="notes">%s</div>' % self.blocks(p.notes) if p.notes else ""
            out.append('<section id="p%d"%s>%s<div class="slide" style="%s">%s%s</div>%s</section>' % (
                n, ' class="hid"' if p.hidden else "", what, css, fill, "".join(self.placed(it) for it in p.items), notes))
        page = "@page{size:%spt %spt;margin:0}" % (num(d.width), num(d.height))
        return '<main class="stack">%s</main>' % "".join(out), page

    def sheets(self):
        d, out, widest = self.doc, [], 0
        for p in d.pages:
            for it in p.items:
                if isinstance(it.item, Table):
                    t = it.item
                    widest = max(widest, sum((t.widths[c] if c < len(t.widths) else 98.0) or 98.0 for c in range(t.used()[1]) if c not in t.hidden_cols))
        wide = max(792.0, widest * 0.5 + 72)  # the paper grows when a table would be less than half size
        for n, p in enumerate(d.pages, 1):
            body = []
            for it in reading_order(p.items):
                b = it.item
                if isinstance(b, Table):
                    total = sum((b.widths[c] if c < len(b.widths) else 98.0) or 98.0 for c in range(b.used()[1]) if c not in b.hidden_cols)
                    k = min(1.0, (wide - 72) / max(total, 1))
                    name = b.name if b.name_shown and b.name else ""
                    body.append('%s<div class="wide" style="--k:%.3f">%s</div>' % ('<div class="name">%s</div>' % esc(name) if name else "", k, self.table(b)))
                elif isinstance(b, Picture):
                    body.append(self.picture(b, it.w, it.h))
                elif isinstance(b, Shape):
                    body.append(self.blocks(b.blocks))
            out.append('<section class="sheet" id="p%d"><h1>%s</h1>%s</section>' % (n, esc(p.name), "".join("<div>%s</div>" % x for x in body if x)))
        nav = "<nav>%s</nav>" % "".join('<a href="#p%d">%s</a>' % (n, esc(p.name)) for n, p in enumerate(d.pages, 1)) if len(d.pages) > 1 else ""
        return nav + "".join(out), "@page{size:%spt %spt;margin:36pt}" % (num(wide), num(wide * 612 / 792))

    def pages(self):
        """A document that flows: page breaks where the author put them, the rest is up to the browser."""
        d = self.doc
        left, top, right, bottom = d.margins
        wide = max(d.width - left - right, 72.0)
        parts, section, fresh, self.floats = [], 0, True, {}  # parts: [section, is it a cover, HTML pieces]
        for page in leaves(flow(d)):
            first = page[0] if page and isinstance(page[0], Break) else None
            section += bool(first and first.kind == "section")
            cover = is_cover(page)
            if not parts or parts[-1][0] != section or cover or parts[-1][1]:
                parts.append([section, cover, []])
            elif first:
                parts[-1][2].append('<div class="brk"></div><hr class="cut">')
            now, fresh, self.floats = parts[-1][2], True, {}
            for b in page:
                if isinstance(b, Placed):
                    now.append(self.placed(b) if cover else self.floating(b, left, top, wide, fresh))
                elif isinstance(b, Break) or cover:
                    continue
                elif isinstance(b, Table):
                    now.append('%s<div class="wide">%s</div>' % ('<div class="name">%s</div>' % esc(b.name) if b.name and b.name_shown else "", self.table(b, wide)))
                    fresh = False
                else:
                    now.append(self.blocks([b]))
                    fresh = fresh and isinstance(b, Para) and not b.runs
        out, page = [], []
        size = "size:%spt %spt" % (num(d.width), num(d.height))
        for n in range(section + 1):
            head, foot = sides(d, n)
            page.append("@page s%d{%s;margin:%s;%s%s}" % (
                n, size, " ".join(num(v) + "pt" for v in (top, right, bottom, left)), self.margin(head, "top"), self.margin(foot, "bottom")))
        page.append("@page cover{%s;margin:0}" % size)
        for k, (n, cover, part) in enumerate(parts):
            if cover:
                out.append('<section style="page:cover"><div class="slide" style="width:%spt;height:%spt">%s</div></section>' % (
                    num(d.width), num(d.height), "".join(part)))
                continue
            head = sides(d, n)[0]
            band = '<div class="side" style="position:absolute;left:%spt;right:%spt;top:%spt">%s</div>' % (
                num(left), num(right), num(min(36, top / 2)), self.blocks(head)) if head and k == 0 else ""
            out.append('<section class="paper" style="page:s%d;width:%spt;min-height:%spt;padding:%s">%s<div class="flow">%s</div>@NOTES@</section>' % (
                n, num(d.width), num(d.height), " ".join(num(v) + "pt" for v in (top, right, bottom, left)), band, "".join(part)))
        end = "".join('<div id="n%d"><sup>%d</sup><span>%s</span></div>' % (k + 1, k + 1, self.blocks(note)) for k, note in self._notes())
        last = max((k for k, x in enumerate(out) if x.endswith("@NOTES@</section>")), default=None)
        for k, x in enumerate(out):
            if x.endswith("@NOTES@</section>"):
                out[k] = x[:-len("@NOTES@</section>")] + ('<div class="foot">%s</div>' % end if end and k == last else "") + "</section>"
        return "<main>%s</main>" % "".join(out), "".join(page) + "@media print{.side{display:none}.paper+.paper{break-before:page}.brk0{break-before:page}}"

    def _notes(self):
        k = 0
        while k < len(self.notes):  # a note can hold notes
            yield k, self.notes[k]
            k += 1

    def floating(self, it, left, top, wide, fresh):
        b = it.item
        if getattr(b, "role", "") == "contents":
            return self.blocks(b.blocks)
        if fresh and (it.over or it.back):  # at the top of a page its place is known
            return '<div class="anchor" style="z-index:%d">%s</div>' % (-1 if it.back else it.z, self.placed(it, left, top))
        inner = self.placed(Placed(b, 0, 0, it.w, it.h, it.angle))
        if not inner:
            return ""
        if isinstance(b, Table):
            return "<div>%s</div>" % self.table(b, wide)
        side = "right" if it.x + it.w / 2 > left + wide / 2 else "left"
        if it.w > 0.7 * wide:
            css = "margin:6pt auto"
        else:
            under = self.floats.get(side, 0.0)  # how far down this side is taken
            drop = max(0.0, it.y - top - under) if fresh else 0.0
            self.floats[side] = under + drop + it.h + 6 if fresh else 0.0
            css = "float:%s;clear:%s;margin:%spt %s 6pt %s;shape-outside:inset(%spt 0 0 0)" % (
                side, side, num(drop), "9pt" if side == "left" else "0", "9pt" if side == "right" else "0", num(max(0.0, drop - 6)))
        return '<div style="position:relative;width:%spt;height:%spt;%s">%s</div>' % (num(it.w), num(it.h), css, inner)

    @staticmethod
    def margin(blocks, side):
        """A header or footer as the text a browser prints in the page margin."""
        found = {}
        for b in blocks:
            if not isinstance(b, Para):
                continue
            parts = split_tabs(b.runs)
            places = ("left", "center", "right") if len(parts) > 1 else ({"center": "center", "right": "right"}.get(b.props.get("align"), "left"),)
            for place, runs in zip(places, parts):
                for r in runs:
                    found.setdefault(place, []).append(r)
        out = ""
        for place, runs in found.items():
            words = " ".join({"page": "counter(page)", "pages": "counter(pages)"}.get(r.field) or '"%s"' % re.sub(
                r'[\\"<>\x00-\x1f]', lambda m: "\\%x " % ord(m.group()), r.text) for r in runs if r.text or r.field)
            if words:
                look = char_css({k: v for k, v in runs[0].props.items() if k in ("size", "color", "font", "bold", "italic")})
                out += "@%s-%s{content:%s;white-space:pre;%s}" % (side, place, words, look)
        return out

    def page(self, title):
        d = self.doc
        body, paper = self.sheets() if d.app == "Numbers" else self.slides() if is_layout(d) else self.pages()
        css = [CSS, paper] + [".%s{%s}" % (n, c) for c, n in self.classes.items()]
        for got in self.images.values():
            if got:
                css.append('.%s{background-image:url("data:%s;base64,%s")}' % (got[0], MIME[got[2]], base64.b64encode(got[1]).decode()))
        style = "\n".join(css).replace("</", "<\\/")
        lock = base64.b64encode(hashlib.sha256(JS.encode()).digest()).decode()
        return ('<!DOCTYPE html>\n<html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; '
                'img-src data:; style-src \'unsafe-inline\'; script-src \'sha256-%s\'"><meta name="viewport" content="width=device-width">'
                '<title>%s</title><style>%s</style></head><body>%s<script>%s</script></body></html>\n' % (lock, esc(title), style, body, JS))


def leaves(blocks):
    """Blocks cut at page and section breaks; each piece after the first starts with its break."""
    out = [[]]
    for b in blocks:
        if isinstance(b, Break) and b.kind != "column":
            out.append([])
        out[-1].append(b)
    return out


def is_cover(page):
    """True for a page of placed things over a full-page picture, with no running text."""
    return any(isinstance(b, Placed) and b.back for b in page) and not any(
        isinstance(b, Table) or (isinstance(b, Para) and (b.text.strip() or any(r.picture for r in b.runs))) for b in page)


def split_tabs(runs):
    """Runs cut into pieces at each tab."""
    parts = [[]]
    for r in runs:
        for i, bit in enumerate(r.text.split("\t")):
            if i:
                parts.append([])
            if bit or (i == 0 and (r.picture or r.note or r.field)):
                same = type(r)(bit, r.props, r.note if i == 0 else None, r.picture if i == 0 else None, r.field if i == 0 else None)
                parts[-1].append(same)
    return parts


def write(doc, pictures, path, title):
    text = Html(doc, pictures).page(title)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text)
