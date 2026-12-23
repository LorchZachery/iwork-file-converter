"""Read iWork '09 documents (Pages 4, Numbers 2, Keynote 5 and older): one XML file instead of today's binary parts."""
import datetime as dt
import gzip
import io
import math
import re
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation

from iwa import IworkError
from model import Break, Cell, Document, Page, Para, Picture, Placed, Run, Shape, Table
from tables import show_date, show_duration, show_number, when
from textread import heading_level, numeral, plain, split_font

MAINS = {"index.apxl": "Keynote", "index.apxl.gz": "Keynote", "presentation.apxl": "Keynote", "presentation.apxl.gz": "Keynote",
         "index.xml": "", "index.xml.gz": ""}
MAX_XML = 400 * 1024 * 1024
ALIGN = {0: "left", 1: "right", 2: "center", 3: "justify", 4: ""}


def is_old(package):
    return any(n in package for n in MAINS)


def _tag(e):
    return e.tag.rsplit("}", 1)[-1] if isinstance(e.tag, str) else ""


def _get(e, name, default=""):
    """An attribute by its plain name, whatever its namespace."""
    if e is None:
        return default
    for k, v in e.attrib.items():
        if k == name or k.endswith("}" + name):
            return v
    return default


def _num(e, name, default=0.0):
    try:
        v = float(_get(e, name, default))
        return v if math.isfinite(v) and abs(v) < 1e7 else default
    except (TypeError, ValueError):
        return default


def _child(e, *names):
    """The element at the end of a chain of child names, or None."""
    for n in names:
        e = next((c for c in e if _tag(c) == n), None) if e is not None else None
    return e


def _kids(e, *names):
    """The children of the element at the end of a chain of child names."""
    e = _child(e, *names)
    return list(e) if e is not None else []


def _find(e, *names):
    return next((c for c in e.iter() if _tag(c) in names), None) if e is not None else None


def load(package, name=""):
    main = next(n for n in MAINS if n in package)
    try:
        data = package.read(main)
        if main.endswith(".gz") or data[:2] == b"\x1f\x8b":
            with gzip.GzipFile(fileobj=io.BytesIO(data)) as fh:
                data = fh.read(MAX_XML + 1)
    except (OSError, EOFError):
        raise IworkError("its main part (%s) is damaged" % main) from None
    if len(data) > MAX_XML:
        raise IworkError("its main part is too big to read")
    if b"<!DOCTYPE" in data[:2000] or b"<!ENTITY" in data[:20000]:
        raise IworkError("it isn't an iWork document")
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        raise IworkError("its main part (%s) is damaged" % main) from None
    has = {_tag(c) for c in root}
    app = "Keynote" if "slide-list" in has else "Numbers" if "workspace-array" in has else \
        "Pages" if "text-storage" in has or "slprint-info" in has else MAINS[main]
    if not app:
        raise IworkError("it has an index.xml, but it isn't a Pages, Numbers or Keynote document")
    return _Old(package, root, app).read()


class _Old:
    def __init__(self, package, root, app):
        self.p, self.root = package, root
        self.doc = Document(app, package)
        self.doc.version = "'09 or older"
        self.ids = {}
        self.idents = {}
        for e in root.iter():
            i = _get(e, "ID")
            if i:
                self.ids[i] = e
            i = _get(e, "ident")
            if i:
                self.idents.setdefault(i, e)
        self.sheets, self.home, self.sheet = {}, {}, None  # each layout has its own stylesheet that uses the same names
        for sheet in root.iter():
            if _tag(sheet) == "stylesheet":
                names = self.sheets[id(sheet)] = (sheet, {})
                for e in sheet.iter():
                    self.home[id(e)] = sheet
                    i = _get(e, "ident")
                    if i:
                        names[1].setdefault(i, e)
        self.cache = {}
        self.notes = []
        self.depth = 0

    def read(self):
        self.doc.title = _get(_child(self.root, "metadata", "title", "string"), "string")
        {"Pages": self.pages, "Numbers": self.numbers, "Keynote": self.keynote}[self.doc.app]()
        for a in self.root.iter():
            if _tag(a) in ("annotation", "sticky-note"):
                said = plain(self.storage(_find(a, "text-storage"))).strip()
                if said:
                    self.doc.comments.append(said)
        return self.doc

    # -------------------------------------------------------------------- styles
    def ref(self, e):
        """The element itself, or the one its IDREF points at."""
        i = _get(e, "IDREF")
        return self.ids.get(i) if i else e

    def named(self, ident, sheet, but=None):
        """A style by its name: in this stylesheet, then the ones it builds on, then anywhere."""
        for _ in range(20):
            if sheet is None or id(sheet) not in self.sheets:
                break
            if self.sheets[id(sheet)][1].get(ident, but) is not but:
                return self.sheets[id(sheet)][1][ident]
            sheet = self.ids.get(_get(_child(sheet, "parent-ref"), "IDREF"))
        return self.idents.get(ident)

    def up(self, style):
        ident = _get(style, "parent-ident")
        return self.named(ident, self.home.get(id(style)), style) if ident else None

    def props(self, style):
        """{property: value element} of a style, with what it inherits."""
        out, seen = {}, set()
        while style is not None and id(style) not in seen:
            seen.add(id(style))
            for p in _kids(style, "property-map"):
                if len(p) and _tag(p) not in out:
                    out[_tag(p)] = self.ref(p[0])
            style = self.up(style)
        return out

    def style(self, key):
        """(character props, paragraph props, style name, list style props, raw props) for a style name used in text."""
        slot = (key, id(self.sheet))
        if slot not in self.cache:
            e = self.ids.get(key)
            if e is None:
                e = self.named(key, self.sheet)
            raw = self.props(e)
            chars, para = {}, {}
            for name, tag in (("bold", "bold"), ("italic", "italic"), ("underline", "underline"), ("strike", "strikethru")):
                if tag in raw:
                    chars[name] = _num(raw[tag], "number") > 0
            if _get(raw.get("fontName"), "string"):
                family, bold, italic = split_font(_get(raw["fontName"], "string"))
                chars["font"] = family
                if bold:
                    chars.setdefault("bold", True)
                if italic:
                    chars.setdefault("italic", True)
            if _num(raw.get("fontSize"), "number"):
                chars["size"] = _num(raw["fontSize"], "number")
            c = _color(raw.get("fontColor"))
            if c:
                chars["color"] = c
            sup = _num(raw.get("superscript"), "number")
            if sup:
                chars["sup"] = "super" if sup == 1 else "sub"
            if "alignment" in raw:
                para["align"] = ALIGN.get(int(_num(raw["alignment"], "number")), "")
            for mine, tag in (("left", "leftIndent"), ("right", "rightIndent"), ("before", "spaceBefore"), ("after", "spaceAfter")):
                if _num(raw.get(tag), "number"):
                    para[mine] = _num(raw[tag], "number")
            if _num(raw.get("firstLineIndent"), "number"):
                para["first"] = _num(raw["firstLineIndent"], "number")
            name = _get(e, "name")
            up = e
            for _ in range(10):  # a changed copy of a named style keeps the name of what it was copied from
                if name or up is None:
                    break
                up = self.up(up)
                name = _get(up, "name")
            self.cache[slot] = chars, para, name, raw
        return self.cache[slot]

    # -------------------------------------------------------------------- text
    def storage(self, st, notes=None):
        """Paragraphs, tables, pictures and breaks of a text-storage element."""
        if st is None or self.depth > 20:
            return []
        self.depth += 1
        outer, self.sheet = self.sheet, self.ref(_child(st, "stylesheet-ref")) if _child(st, "stylesheet-ref") is not None else self.sheet
        out, attachments = [], {}
        for a in _kids(st, "attachments"):
            attachments[_get(a, "ID")] = a
        foot = []
        fn = _child(st, "footnotes", "text-storage")
        if fn is not None:
            foot = self.footnotes(fn)
        state = {"notes": iter(foot), "counters": {}, "attachments": attachments}
        body = _child(st, "text-body")
        for e in body if body is not None else ():
            self.block(e, out, state)
        self.depth -= 1
        self.sheet = outer
        return out

    def footnotes(self, st):
        """Each footnote is a stretch of paragraphs that starts with a footnote mark."""
        out = []
        body = _child(st, "text-body")
        for p in body.iter() if body is not None else ():
            if _tag(p) != "p":
                continue
            blocks = []
            self.block(p, blocks, {"notes": iter(()), "counters": {}, "attachments": {}})
            if _find(p, "footnote-mark") is not None or not out:
                out.append(blocks)
            else:
                out[-1].extend(blocks)
        for blocks in out:
            if blocks and isinstance(blocks[0], Para) and blocks[0].runs:
                blocks[0].runs[0].text = blocks[0].runs[0].text.lstrip()
        return out

    def block(self, e, out, state):
        t = _tag(e)
        if t in ("section", "layout"):
            if t == "section" and any(isinstance(b, (Para, Table)) for b in out):
                out.append(Break("section"))
            for c in e:
                self.block(c, out, state)
        elif t == "p":
            self.paragraph(e, out, state)

    def paragraph(self, e, out, state):
        chars, para, name, raw = self.style(_get(e, "style"))
        runs, after = [], []

        def add(text, props, **kw):
            text = re.sub(r"[\r\n]+[ \t]*", "", text) if text else ""
            if text or kw:
                if runs and not kw and runs[-1].props == props and not (runs[-1].note or runs[-1].picture or runs[-1].field):
                    runs[-1].text += text
                else:
                    runs.append(Run(text, dict(props), **kw))

        def walk(x, props):
            add(x.text, props)
            for c in x:
                t = _tag(c)
                if t == "span":
                    walk(c, dict(props, **self.style(_get(c, "style"))[0]))
                elif t == "link":
                    walk(c, dict(props, link=_get(c, "href")))
                elif t == "tab":
                    add("\t", props)
                elif t == "lnbr":
                    add("\v", props)
                elif t in ("pgbr", "sectbr", "colbr"):
                    after.append(Break("page" if t == "pgbr" else "section" if t == "sectbr" else "column"))
                elif t == "page-number":
                    add(_get(c, "value"), props, field="page")
                elif t == "page-count":
                    add(_get(c, "value"), props, field="pages")
                elif t == "date-time":
                    add(_get(c, "value") or _get(c, "string"), props)
                elif t == "footnote":
                    note = next(state["notes"], None)
                    if note:
                        add("", props, note=note)
                elif t in ("attachment-ref", "attachment"):
                    self.attachment(self.ref(c), add, props, after)
                elif t == "ghost-text-ref":
                    pass
                elif t not in ("br", "crbr", "footnotebr", "footnote-mark", "insertion-point", "selection-start", "selection-end",
                               "page-start", "container-hint", "bookmark-start"):
                    walk(c, props)
                add(c.tail, props)
        walk(e, chars)
        level = heading_level(name) if name else 0
        bullet = self.bullet(e, raw, state["counters"])
        if runs or not after:
            out.append(Para(runs, dict(para), level, name, bullet))
        out.extend(after)

    def bullet(self, e, raw, counters):
        """(depth, label, kind) of a list item."""
        level = int(_num(e, "list-level"))
        ls = raw.get("listStyle")
        if level < 1 or ls is None:
            return None
        props = self.props(ls)
        types = props.get("listLabelTypes")
        info = types[min(level, len(types) - 1)] if types is not None and len(types) else None
        tl = _find(info, "text-label")
        if _get(info, "type") == "none" or (info is None and "listLabelTypeInfo" not in props):
            return None
        family = {"decimal": 0, "upper-roman": 3, "lower-roman": 6, "upper-alpha": 9, "lower-alpha": 12}.get(_get(tl, "type"))
        if family is not None:
            for deeper in [k for k in counters if k > level]:
                del counters[deeper]
            counters[level] = counters.get(level, int(_num(tl, "first", 1)) - 1) + 1
            label = _get(tl, "format") or "%L."
            above = "".join("%d." % counters.get(k, 1) for k in range(1, level))
            label = label.replace("%P", above).replace("%L", numeral(counters[level], family)[:-1])
            return level - 1, label, "number"
        text = _get(tl, "format") or _get(tl, "string") or "\u2022"
        return level - 1, text if len(text) < 4 and text.isprintable() else "\u2022", "bullet"

    def attachment(self, a, add, props, after):
        for x in a if a is not None else ():
            made = self.drawable(self.ref(x))
            if made is None:
                continue
            if isinstance(made.item, Picture):
                add("", props, picture=made.item)
            elif isinstance(made.item, Shape) and made.item.blocks:
                after.extend(made.item.blocks)
            elif isinstance(made.item, Table):
                after.append(made.item)

    # -------------------------------------------------------------------- things on a page
    def drawable(self, e, master=None):
        """A Placed text box, shape, picture or table; None when there is nothing to show."""
        if e is None:
            return None
        t = _tag(e)
        geo = _child(e, "crop-geometry") if t == "media" and _child(e, "crop-geometry") is not None else _child(e, "geometry")
        size, pos = _child(geo, "size"), _child(geo, "position")
        x, y, w, h = _num(pos, "x"), _num(pos, "y"), _num(size, "w"), _num(size, "h")
        angle = -_num(geo, "angle")
        if master is not None and x == y == 0 and w == h == 100:  # "where the layout puts it"
            geo = _child(master, "geometry")
            style = _child(e, "style")
            if geo is None and style is not None and len(style):
                geo = self.props(self.ref(style[0])).get("geometry")
            size, pos = _child(geo, "size"), _child(geo, "position")
            x, y, w, h = _num(pos, "x"), _num(pos, "y"), _num(size, "w"), _num(size, "h")
            angle = -_num(geo, "angle")
        if t == "media":
            item = self.picture(e, w, h)
        elif t == "tabular-info":
            item = self.table(_child(e, "tabular-model"))
        elif t == "chart-info":
            item = self.chart(e)
        elif t in ("drawable-shape", "shape", "textbox", "title-placeholder", "body-placeholder", "line", "connection-line"):
            item = self.shape(e, w, h, t)
        elif t == "group":
            return None
        else:
            return None
        return Placed(item, x, y, w, h, angle) if item else None

    def drawables(self, box, masters=None):
        """Placed items inside a drawables or page-group element, groups flattened."""
        out = []
        for d in box if box is not None else ():
            e = self.ref(d)
            if e is None:
                continue
            if _tag(e) == "group":
                pos = _child(e, "geometry", "position")
                for it in self.drawables(e, masters):
                    it.x += _num(pos, "x")
                    it.y += _num(pos, "y")
                    out.append(it)
                continue
            it = self.drawable(e, (masters or {}).get(_tag(e)))
            if it:
                out.append(it)
        return out

    def shape(self, e, w, h, t):
        if _get(e, "name").startswith("__link"):  # a hidden box of page layout documents
            return None
        gs = self.ref(_child(e, "style")[0]) if _child(e, "style") is not None and len(_child(e, "style")) else None
        raw = self.props(gs)
        blocks = self.storage(_child(e, "text", "text-storage"))
        fill = _color(raw.get("fill"))
        st = raw.get("stroke")
        stroke = _color(_child(st, "color")) if st is not None and _tag(st) == "stroke" else None
        if st is not None and _get(_child(st, "pattern"), "type") == "empty":
            stroke = None
        if t.endswith("placeholder"):
            fill = stroke = None
        path = _get(_find(_child(e, "path"), "bezier"), "path")
        words = plain(blocks).strip()
        if not (words or fill or stroke or any(isinstance(b, (Picture, Table)) for b in blocks)):
            return None
        natural = _child(e, "geometry", "naturalSize")
        nw, nh = _num(natural, "w") or w, _num(natural, "h") or h
        form = "rect" if t != "line" else "path"
        parsed = _bezier(path, nw, nh) if path and not t.endswith("placeholder") else None
        if parsed:
            form = "path"
        textured = "fill" in raw and raw["fill"] is not None and _tag(raw["fill"]) == "textured-fill"
        fill_picture = self.picture(raw["fill"], w, h) if textured else None
        return Shape(blocks, fill, stroke, _num(st, "width", 1.0) if stroke else 0.0, form,
                     _num(raw.get("opacity"), "number", 1.0), path=parsed,
                     role={"title-placeholder": "title", "body-placeholder": "body"}.get(t, ""), fill_picture=fill_picture)

    def picture(self, e, w, h):
        movie = _find(e, "self-contained-movie", "movie-media")
        still = None
        for d in e.iter():
            if _tag(d) == "data" and _get(d, "path"):
                path = _get(d, "path")
                if re.search(r"\.(mov|mp4|m4v|m4a|mp3|aiff?|wav)$", path, re.I):
                    movie = path
                elif still is None:
                    still = d
        if still is None and not isinstance(movie, str):
            return None
        name = _get(still, "displayname") or _get(still, "path")
        path = _get(still, "path")
        if still is not None and path not in self.p:
            self.doc.warn("the picture %s isn't in the file" % (name or path))
            path = None
        crop = None
        full, cut = _child(e, "geometry"), _child(e, "crop-geometry")
        if full is not None and cut is not None:
            fw, fh = _num(_child(full, "size"), "w"), _num(_child(full, "size"), "h")
            if fw and fh:
                dx = _num(_child(cut, "position"), "x") - _num(_child(full, "position"), "x")
                dy = _num(_child(cut, "position"), "y") - _num(_child(full, "position"), "y")
                left, top = dx / fw, dy / fh
                crop = tuple(min(max(v, 0.0), 0.95) for v in (left, top, 1 - left - w / fw, 1 - top - h / fh))
                crop = crop if max(crop) > 0.005 else None
        return Picture(path, name, w, h, _get(e, "description"), "movie" if movie is not None else "picture", crop,
                       movie if isinstance(movie, str) and movie in self.p else None)

    # -------------------------------------------------------------------- tables
    def table(self, m):
        m = self.ref(m)
        grid = _child(m, "grid")
        cols, rows = int(_num(grid, "numcols")), int(_num(grid, "numrows"))
        if not 0 < cols <= 5000 or not 0 < rows <= 2_000_000:
            return None
        t = Table(_get(m, "name"), rows, cols, header_rows=int(_num(m, "num-header-rows")),
                  header_cols=int(_num(m, "num-header-columns")), footer_rows=int(_num(m, "num-footer-rows")),
                  name_shown=_get(m, "name-is-visible") == "true")
        for i, c in enumerate(x for x in _kids(grid, "columns")
                              if _tag(x) == "grid-column"):
            t.widths.append(_num(c, "width") or 98.0)
            if _num(c, "hiding-state"):
                t.hidden_cols.add(i)
        t.widths = (t.widths + [98.0] * cols)[:cols]
        for i, r in enumerate(x for x in _kids(grid, "rows")
                              if _tag(x) == "grid-row"):
            if _num(r, "hiding-state"):
                t.hidden_rows.add(i)
        source = _child(grid, "datasource")
        at, first = -1, True
        for e in source if source is not None else ():
            step = _get(e, "ct")
            at = int(step or 0) if first else at + int(step or 1)  # "ct" is rows * 256 + columns from the cell before
            first = False
            if not step and at % 256 >= cols:
                at = (at // 256 + 1) * 256
            r, c = at // 256, at % 256
            if r >= rows or c >= cols:
                continue
            if _tag(e) == "s":
                t.covered.add((r, c))
                continue
            cell = self.cell(e)
            cell.cols, cell.rows = max(int(_num(e, "col-span", 1)), 1), max(int(_num(e, "row-span", 1)), 1)
            cell.look = self.look(e)
            if cell.kind != "empty" or cell.cols * cell.rows > 1 or cell.look.get("fill"):
                t.cells[r, c] = cell
        return t

    def cell(self, e, depth=0):
        t = _tag(e)
        if t == "f":
            r = _child(e, "r")
            cell = self.cell(r[0], depth + 1) if r is not None and len(r) and depth < 3 else Cell()
            cell.formula = True
            return cell
        if t == "pm":
            pick = self.ref(_child(e, "proxied-cell-ref")) if _child(e, "proxied-cell-ref") is not None else None
            return self.cell(pick, depth + 1) if pick is not None and depth < 3 else Cell()
        if t.startswith("r") and len(t) <= 4:
            t = t[1:]
        if t in ("t", "o", "ct", "tb") or _child(e, "ct") is not None:
            ct = _child(e, "ct")
            text = _get(ct, "s") if ct is not None else _get(e, "s") if t == "ct" else ""
            rich = _find(ct, "text-storage")
            if rich is not None:
                blocks = self.storage(rich)
                return Cell(plain(blocks), plain(blocks), "text", blocks)
            return Cell(text, text, "text") if text else Cell()
        if t == "d":
            try:
                v = when(float(_get(e, "cell-date")))
            except ValueError:
                v = None
            fmt = self.format(e, "SFTCellStylePropertyDateTimeFormat", "date-format")
            pattern = _get(fmt, "fmt")
            return Cell(v, show_date(v, pattern), "date", fmt=("date", pattern)) if v else Cell()
        if t == "du":
            v = _num(e, "cell-duration", _num(e, "v"))
            return Cell(dt.timedelta(seconds=v), show_duration(v), "duration")
        if t in ("cb", "b"):
            v = (_get(e, "cell-value") or _get(e, "v") or _get(e, "cell-bool")).lower() in ("true", "1", "yes")
            return Cell(v, "TRUE" if v else "FALSE", "bool")
        if _get(e, "v"):  # numbers, sliders, steppers
            try:
                v = Decimal(repr(float(_get(e, "v"))))
                v = Decimal(int(v)) if v == v.to_integral_value() and abs(v) < 10 ** 20 else v
            except (ValueError, InvalidOperation, OverflowError):
                return Cell()
            fmt = _format(self.format(e, "SFTCellStylePropertyNumberFormat", "number-format"))
            return Cell(v, show_number(v, fmt), "number", fmt=fmt)
        if t in ("e", "error"):
            return Cell(None, "error", "error", error=True)
        return Cell()

    def format(self, e, prop, tag):
        for c in e:
            if _tag(c) in ("cf", "cf-ref"):
                f = _child(self.ref(c), tag)
                if f is not None:
                    return f
        f = self.style(_get(e, "s"))[3].get(prop) if _get(e, "s") else None
        return f if f is not None and _tag(f) == tag else None

    def look(self, e):
        raw = self.style(_get(e, "s"))[3] if _get(e, "s") else {}
        out = {}
        fill = _color(raw.get("fill"))
        if fill:
            out["fill"] = fill
        ps = raw.get("SFTCellStylePropertyParagraphStyle")
        if ps is not None:
            chars, para = self.style(_get(ps, "ID") or _get(ps, "ident"))[:2]
            out.update({k: chars[k] for k in ("bold", "italic", "color", "size", "font") if chars.get(k)})
            if para.get("align"):
                out["align"] = para["align"]
        out["wrap"] = _num(raw.get("SFTCellTextWrapProperty"), "number", 1) != 0
        return out

    def chart(self, e):
        names = [[_get(s, "string") for s in _find(e, k)] if _find(e, k) is not None else []
                 for k in ("chart-row_names", "chart-row-names", "chart-column_names", "chart-column-names")]
        rows, cols = names[0] or names[1], names[2] or names[3]
        data = _find(e, "chart-data")
        lines = []
        for r in data if data is not None else ():
            lines.append([_get(n, "number") for n in (r if _tag(r) != "number" else [r])])
        title = _get(_find(e, "chart-name"), "string")
        if not any(lines):
            self.doc.warn("the numbers behind a chart%s aren't stored in the file; only its table was kept"
                          % (" (%s)" % title if title else ""))
            return None
        t = Table(title or "Chart", len(lines) + 1, max(map(len, lines)) + 1, header_rows=1, header_cols=1, chart="Chart")
        for c, n in enumerate(cols[:t.cols - 1]):
            t.cells[0, c + 1] = Cell(n, n, "text")
        for r, line in enumerate(lines):
            if r < len(rows):
                t.cells[r + 1, 0] = Cell(rows[r], rows[r], "text")
            for c, v in enumerate(line):
                try:
                    v = Decimal(v)
                    t.cells[r + 1, c + 1] = Cell(v, show_number(v), "number")
                except InvalidOperation:
                    pass
        t.widths = [98.0] * t.cols
        return t

    # -------------------------------------------------------------------- the three apps
    def pages(self):
        d = self.doc
        info = _child(self.root, "slprint-info")
        d.width, d.height = _num(info, "page-width") or 612.0, _num(info, "page-height") or 792.0
        m = _child(info, "page-margins")
        if m is not None:
            d.margins = tuple(_num(m, k, 72.0) for k in ("left", "top", "right", "bottom"))
        both = []
        for kind in ("headers", "footers"):
            found = [self.storage(_child(h, "text-storage")) for h in _kids(self.root, kind)]
            both.append(next((b for b in found if plain(b).strip()), []))
            for b in both[-1]:
                b.props = dict(b.props, tabs="three")
        d.sections = [tuple(both)]
        st = _child(self.root, "text-storage")
        d.body = self.storage(st)
        by_page = {}
        for g in self.root.iter():
            if _tag(g) == "page-group":
                by_page.setdefault(int(_num(g, "page")), []).extend(self.drawables(g))
        for n in sorted(by_page):
            if by_page[n]:
                d.pages.append(Page("Page %d" % n, by_page[n]))
                d.pages[-1].number = n

    def numbers(self):
        box = _child(self.root, "workspace-array")
        for ws in box if box is not None else ():
            items = []
            for layer in ws.iter():
                if _tag(layer) == "drawables":
                    items += self.drawables(layer)
            self.doc.pages.append(Page(_get(ws, "workspace-name") or "Sheet %d" % (len(self.doc.pages) + 1), items))

    def keynote(self):
        size = _child(self.root, "size")
        self.doc.width, self.doc.height = _num(size, "w") or 1024.0, _num(size, "h") or 768.0
        for s in _kids(self.root, "slide-list"):
            if _tag(s) != "slide":
                continue
            master = self.ids.get(_get(_child(s, "master-ref"), "IDREF"))
            masters = {k: _child(master, k) for k in ("title-placeholder", "body-placeholder")} if master is not None else {}
            page = Page("Slide %d" % (len(self.doc.pages) + 1), depth=int(_num(s, "depth")) + 1,
                        hidden=_get(s, "hidden") == "true")
            back = self.props(self.ref(_child(s, "style-ref"))).get("fill")
            if back is None and master is not None:
                back = self.props(self.ref(_child(master, "style-ref"))).get("fill")
            page.background = _color(back)
            if back is not None and _tag(back) == "textured-fill":
                page.background_picture = self.picture(back, self.doc.width, self.doc.height)
            for src, on in ((master, False), (s, True)):
                for layer in src.iter() if src is not None else ():
                    if _tag(layer) == "drawables":
                        for it in self.drawables(layer, masters if on else None):
                            if on or (isinstance(it.item, Shape) and not it.item.role) or \
                                    (isinstance(it.item, Picture) and not self._sample(src, it.item)):
                                page.items.append(it)
            page.notes = [b for b in self.storage(_child(s, "notes", "text-storage"))]
            if not plain(page.notes).strip():
                page.notes = []
            self.doc.pages.append(page)

    def _sample(self, master, picture):
        """True for the sample picture of a layout, which slides don't show."""
        return any(_tag(m) == "media" and _get(m, "placeholder") == "true" and
                   any(_get(d, "path") == picture.path for d in m.iter() if _tag(d) == "data") for m in master.iter())


def _format(f):
    if f is None:
        return None
    s = _get(f, "format-string")
    kind = "currency" if "\u00a4" in s else "percent" if "%" in s else "scientific" if "E" in s else "number"
    places = int(_num(f, "format-decimal-places", -1))
    fixed = "." not in s or "#" not in s.split(";")[0].split(".")[1]
    return (kind, places if 0 <= places < 30 and fixed else None, _get(f, "format-show-thousands-separator") == "true",
            _get(f, "format-currency-code"), int(_num(f, "format-negative-style")))


def _color(e):
    """"#rrggbb" of a color element (or the first color of a gradient), None for no color."""
    if e is None or _tag(e) == "null":
        return None
    if _tag(e) != "color":
        e = _find(e, "color") if "gradient" in _tag(e) or "fill" in _tag(e) else None
        if e is None:
            return None
    if _num(e, "a", 1.0) <= 0.01:
        return None
    if _get(e, "w"):
        rgb = [_num(e, "w")] * 3
    elif _get(e, "c"):
        k = _num(e, "k")
        rgb = [(1 - _num(e, x)) * (1 - k) for x in "cmy"]
    elif _get(e, "r"):
        rgb = [_num(e, x) for x in "rgb"]
    else:
        return None
    return "#" + "".join("%02x" % round(255 * min(max(v, 0), 1)) for v in rgb)


def _bezier(s, w, h):
    """[(command, points)] scaled to 0..1 of the shape, or None for a plain rectangle or nonsense."""
    parts = re.findall(r"[MLCZ]|-?[\d.]+(?:[eE][-+]?\d+)?", s)
    out, i = [], 0
    try:
        while i < len(parts):
            c = parts[i]
            n = {"M": 2, "L": 2, "C": 6, "Z": 0}[c]
            v = [float(x) for x in parts[i + 1:i + 1 + n]]
            if len(v) != n:
                return None
            out.append((c, [(round(x / (w or 1), 4), round(y / (h or 1), 4)) for x, y in zip(v[::2], v[1::2])]))
            i += 1 + n
    except (KeyError, ValueError):
        return None
    while out and out[-1][0] == "M":
        out.pop()
    corners = {(round(x, 2), round(y, 2)) for _c, pts in out for x, y in pts}
    if len(out) <= 6 and corners == {(0, 0), (0, 1), (1, 0), (1, 1)} and all(c[0] != "C" for c in out):
        return None
    return out if len(out) > 1 else None
