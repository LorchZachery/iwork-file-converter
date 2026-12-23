"""Read a Pages, Numbers or Keynote document (2013 to today) into the plain objects of model.py."""
import math
import plistlib

import oldxml
from iwa import IworkError, Objects, Package
from model import Break, Document, Page, Para, Picture, Placed, Run, Shape, Table, room
from tables import comment_text, read_chart, read_table
from textread import TextReader, color

LIMIT = 200_000


def load(path=None, data=None, name=""):
    """The Document in a file, a package folder or bytes. Raises IworkError with a plain reason."""
    package = Package(path, data)
    if ".iwph" in package or any(n.endswith("/.iwph") for n in package.files):
        raise IworkError("it is protected with a password; open it in the Apple app and save a copy without one")
    if oldxml.is_old(package):
        return oldxml.load(package, name)
    if not any(n.startswith("Index/") for n in package.files):
        raise IworkError("it is a zip file, but there's no Pages, Numbers or Keynote document in it")
    return Reader(package).read()


class Reader:
    def __init__(self, package):
        self.p = package
        self.o = Objects(package)
        self.root = self.o.get(1)
        if not self.root.f:
            roots = self.o.of_type(10000) or self.o.of_type(1)
            self.root = self.o.get(roots[0]) if roots else self.root
        if not self.root.f:
            raise IworkError("it is protected with a password or damaged (its main part can't be read)"
                             if len(self.o.bad_parts) > 2 else "it is damaged (its main part can't be read)")
        app = "Pages" if self.root.type == 10000 else "Keynote" if self.root.has(2) and not self.root.has(8) else "Numbers"
        self.doc = Document(app, package)
        if self.o.bad_parts:
            self.doc.warn("%d damaged part%s of the file couldn't be read, so something may be missing" % (
                len(self.o.bad_parts), "" if len(self.o.bad_parts) == 1 else "s"))
        self.text = TextReader(self.o, self.doc, self.inline)
        self.depth = 0

    def read(self):
        self._version()
        {"Pages": self.pages, "Numbers": self.numbers, "Keynote": self.keynote}[self.doc.app]()
        self._comments()
        return self.doc

    def _version(self):
        try:
            info = plistlib.loads(self.p.read("Metadata/Properties.plist"))
            self.doc.version = str(info.get("fileFormatVersion", ""))
        except (KeyError, IworkError, ValueError, OSError, plistlib.InvalidFileException, OverflowError):
            pass

    def _comments(self):
        seen = set()
        replies = {r for i in self.o.of_type(3056) for r in self.o.get(i).refs(4)}
        for i in self.o.of_type(3056):
            if i not in replies:
                t = comment_text(self.o, i).strip()
                if t and t not in seen:
                    seen.add(t)
                    self.doc.comments.append(t)

    # ---------------------------------------------------------------- Pages
    def pages(self):
        d, r = self.doc, self.root
        w, h = r.float(30, 612.0), r.float(31, 792.0)
        d.width, d.height = max(w, 72.0), max(h, 72.0)
        d.margins = tuple(r.float(n, 72.0) for n in (32, 34, 33, 35))
        body = r.ref(4)
        on = self.o.get(r.ref(7)) if r.ref(7) else self.o.get(0)  # what the document shows: body, headers, footers
        d.body = self.text.storage(body) if on.int(1, 1) else []
        while d.body and isinstance(d.body[-1], Break):
            d.body.pop()
        self._columns(body)
        poster = self._poster(body) if on.int(1, 1) else []
        if poster:
            d.body = []
        sections = [e.ref(2) for e in self.o.get(body).msg(17).msgs(1) if e.ref(2)] or ([r.ref(5)] if r.ref(5) else [])
        for s in sections:
            sec = self.o.get(s)
            if sec.int(17) and d.sections:
                d.sections.append(d.sections[-1])
                continue
            d.sections.append(tuple(self._side(sec, field) if on.int(field + 1, 1) else [] for field in (1, 2)))
        groups = {}
        if r.ref(3):
            for g in self.o.get(r.ref(3)).msgs(1):
                for n in (2, 4, 3):
                    for e in g.msgs(n):
                        groups.setdefault(g.int(1), []).append(e.ref(1))
        for page in sorted(groups or ([0] if poster else [])):
            items = self.placed(groups.get(page, [])) + (poster if page == 0 else [])
            if items:
                d.pages.append(Page("Page %d" % (page + 1), items))
                d.pages[-1].number = page + 1

    def _columns(self, body):
        """A column break in a single column of text starts a new page."""
        most = 1
        for e in self.o.get(body).msg(12).msgs(1):
            for m in self.text.chain(e.ref(2)):
                if m.msg(11).has(7):
                    cols = m.msg(11).msg(7)
                    most = max(most, cols.msg(1).int(1), 1 + len(cols.msg(2).msgs(2)) if cols.has(2) else 1)
                    break
        if most > 1:
            self.doc.warn("its text runs in %d columns; here it is one column" % most)
        for b in self.doc.body:
            if most == 1 and isinstance(b, Break) and b.kind == "column":
                b.kind = "page"

    def _poster(self, body):
        """A one-page poster made in a word processing document: no text, only things anchored to empty lines."""
        if any(isinstance(b, (Break, Table)) or (isinstance(b, Para) and (b.text.strip() or any(r.note for r in b.runs)))
               for b in self.doc.body):
            return []
        ids = [self.o.get(e.ref(2)).ref(1) for e in self.o.get(body).msg(9).msgs(1) if self.o.type(e.ref(2)) == 2003]
        items = self.placed(ids) if len(ids) > 1 else []
        return items if all(p.x or p.y for p in items) else []

    def _side(self, sec, field):
        """The header (1) or footer (2) of a section: one line with its left, middle and right parts."""
        for n in (25, 24, 23):  # odd pages, even pages, first page
            t = self.o.get(sec.ref(n)) if sec.ref(n) else None
            if not t or t.type != 10143:
                continue
            parts = [[b for b in self.text.storage(x) if isinstance(b, Para)] for x in t.refs(field)]
            if not any(_words(p) for p in parts):
                continue
            if len(parts) != 3 or any(len(p) > 1 for p in parts):
                return [b for p in parts if _words(p) for b in p]
            runs = []
            for k, p in enumerate(parts):
                runs += [Run("\t")] if k else []
                runs += p[0].runs if p else []
            return [Para(runs, {"tabs": "three"}, 0, "Header")]
        return []

    # ---------------------------------------------------------------- Numbers
    def numbers(self):
        for s in self.root.refs(1):
            m = self.o.get(s)
            if m.type == 3:  # an iPad form: a way to fill in a table that is on another sheet
                continue
            self.doc.pages.append(Page(m.str(1), self.placed(m.refs(2)), hidden=bool(m.int(25))))
        self.doc.width, self.doc.height = 792.0, 612.0

    # ---------------------------------------------------------------- Keynote
    def keynote(self):
        show = self.o.get(self.root.ref(2))
        w, h = show.point(4)
        self.doc.width, self.doc.height = (w, h) if w > 0 and h > 0 else (1024.0, 768.0)
        tree = show.msg(3)
        nodes = [(i, None) for i in tree.refs(2)] or self._walk_nodes(tree.ref(1), 0)
        for i, level in nodes[:20000]:
            n = self.o.get(i)
            slide = self.o.get(n.ref(2)) if n.ref(2) else None
            if slide and slide.f:
                page = self.slide(slide)
                page.hidden = bool(n.int(4))
                page.depth = n.int(21, 1) if level is None else level
                self.doc.pages.append(page)
            elif n.f:
                self.doc.warn("one slide is damaged and was left out")

    def _walk_nodes(self, i, level):
        out = []
        if i and level < 12:
            if level:
                out.append((i, level))
            for c in self.o.get(i).refs(1):
                out += self._walk_nodes(c, level + 1)
        return out

    def slide(self, m):
        order = m.refs(7)
        z = [i for i in m.refs(42) if i in set(order)]
        ids = z if len(z) == len(order) else order
        title = m.ref(5)
        roles = {title: "title", m.ref(6): "body", m.ref(20): "number"}
        ids = ids + [i for i in (title, m.ref(6), m.ref(30)) if i and i not in ids]
        page = Page("")
        layout = self.o.get(m.ref(17)) if m.ref(17) else None
        if layout and layout.f:
            holders = {layout.ref(n) for n in (5, 6, 20, 30)}
            page.items += [p for p in self.placed([i for i in layout.refs(7) if i not in holders]) if not _tag(p)]
            for p in page.items:
                p.layout = True
        for i in ids:
            for p in self.placed([i]):
                p.item.role = roles.get(i) or getattr(p.item, "role", "")
                if p.item.role == "number" and not m.has(20):
                    continue
                if not (isinstance(p.item, Shape) and self.o.type(i) in (7, 12) and not _words(p.item.blocks)):
                    page.items.append(p)
        page.background, page.background_picture, page.gradient = self._background(m, layout)
        for p in page.items:
            if isinstance(p.item, Shape) and p.item.role == "title":
                page.name = " ".join(_words(p.item.blocks).split())
                break
        if m.ref(27):
            page.notes = self.text.storage(self.o.get(m.ref(27)).ref(1))
            if not _words(page.notes):
                page.notes = []
        return page

    def _background(self, slide, layout):
        for s in (slide, layout):
            for st in self.text.chain(s.ref(1)) if s and s.ref(1) else []:
                props = st.msg(11)
                if props.has(1):
                    c, pic, shade = self._fill(props.msg(1))
                    return c, pic, shade
        return None, None, None

    def _fill(self, f):
        """(color, Picture, gradient) of a fill. A gradient also gives its first color."""
        if f.has(1):
            return color(f.msg(1)), None, None
        if f.has(2):
            g = f.msg(2)
            stops = [(color(s.msg(1)) or "#ffffff", round(min(max(s.float(2, 0.0), 0.0), 1.0), 3)) for s in g.msgs(2)]
            stops.sort(key=lambda s: s[1])
            turn = g.msg(5).float(2, -math.pi / 2)
            if g.has(6):
                (x0, y0), (x1, y1) = g.msg(6).point(1), g.msg(6).point(2)
                turn = -math.atan2(y1 - y0, x1 - x0)
            angle = round(-math.degrees(turn)) % 360  # clockwise from pointing right
            return (stops[0][0] if stops else None), None, (angle, stops) if len(stops) > 1 else None
        if f.has(3):
            im = f.msg(3)
            data = im.msg(6).int(1) if im.has(6) else None
            path, name = self.o.media(data) if data else (None, "")
            return (color(im.msg(3)) if im.has(3) else None), Picture(path, name, *im.point(4)) if path else None, None
        return None, None, None

    # ---------------------------------------------------------------- things on a page
    def inline(self, i):
        """Something anchored in text."""
        if not i or self.depth > 6:
            return None
        self.depth += 1
        try:
            got = self.placed([i])
        finally:
            self.depth -= 1
        for p in got:
            if isinstance(p.item, Picture):
                p.item.w, p.item.h = p.w or p.item.w, p.h or p.item.h
            elif isinstance(p.item, Shape):
                p.item.w, p.item.h = p.w, p.h
        if len(got) == 1:
            return got[0].item
        return [p.item for p in sorted(got, key=lambda p: (round(p.y / 12), p.x))]

    def placed(self, ids, dx=0.0, dy=0.0, depth=0):
        out = []
        for i in ids:
            if len(out) > LIMIT or not i:
                break
            m = self.o.get(i)
            if not m.f:
                self.doc.warn("something on a page is damaged and was left out")
                continue
            t = m.type
            holder = {7: 1, 12: 1}.get(t)
            s = m.msg(holder) if holder else m  # a placeholder wraps a shape
            base = {2011: 2, 2240: 3, 3009: 2, 7: 2, 12: 2, 3004: 1}.get(t, 1)
            if t == 6007:
                base = 2
            d = s
            for _ in range(base):
                d = d.msg(1)
            g = d.msg(1)
            x, y = g.point(1)
            w, h = g.point(2)
            spot = dict(x=x + dx, y=y + dy, w=w, h=h, angle=round(-(g.float(4, 0.0) or 0.0), 1) % 360)
            if t == 3008:
                if depth < 10:
                    out += self.placed(m.refs(2), x + dx, y + dy, depth + 1)
                continue
            item = None
            if t in (6000, 6007):
                item = read_table(self.o, i, self.text, self.doc.warn)
                if item:
                    item.caption = self._caption(d)
            elif t == 3005:
                item, spot = self._image(m, d, spot)
            elif t == 3007:
                item = self._movie(m, d)
            elif t in (2011, 7, 12, 3009, 3004):
                item = self._shape(s, t)
            elif t in (5021, 5000):
                item = read_chart(m, self.doc.warn) if t == 5021 else self._old_chart(m)
                self.doc.warn("charts are given as the table of numbers behind them, not drawn")
            elif t == 2240:
                item = self._contents(m)
            elif t == 2014 or t is None:
                continue
            else:
                self.doc.warn("something this reader doesn't know (type %d) was left out" % t)
            if item is not None:
                if d.str(4) and not getattr(item, "link", ""):
                    item.link = d.str(4)
                if isinstance(item, Shape) and item.blocks and spot["h"] < 1:
                    # What is stored is where the middle of its text goes, and the side its lines start from when no width is set.
                    align = next((b.props.get("align") for b in item.blocks if isinstance(b, Para)), "")
                    item.grow = "down" if spot["w"] >= 1 else align if align in ("center", "right") else "left"
                    wide, spot["h"] = room(item.blocks, spot["w"], item.inset)
                    spot["x"] -= {"center": wide / 2, "right": wide}.get(item.grow, 0)
                    spot["y"] -= spot["h"] / 2
                    spot["w"] = wide
                out.append(Placed(item, **spot))
                cap = self._caption(d) if not isinstance(item, Table) else []
                if cap:
                    out.append(Placed(Shape(cap, role="caption"), spot["x"], spot["y"] + spot["h"], spot["w"], 24.0))
        return out

    def _caption(self, d):
        """The caption under a picture, table or movie, when it is shown."""
        if d.ref(11) and not d.int(13, 1 if d.has(13) else 0):
            cap = self.o.get(d.ref(11))
            shape = cap.msg(1) if cap.type == 633 else cap
            blocks = self.text.storage(shape.ref(4) or shape.ref(2))
            words = _words(blocks)
            return blocks if words and words != "Caption" else []
        return []

    def _media(self, m, *fields):
        for n in fields:
            if m.has(n):
                path, name = self.o.media(m.msg(n).int(1))
                if path:
                    return path, name
        return None, ""

    def _image(self, m, d, spot):
        path, name = self._media(m, 15, 17, 11, 13, 12)
        if not path:
            missing = self.o.media(m.msg(11).int(1))[1] if m.has(11) else ""
            self.doc.warn("a picture isn't stored in the file%s; it may still be in iCloud" % (" (%s)" % missing if missing else ""))
            name = missing or "missing picture"
        pic = Picture(path, name, spot["w"], spot["h"], d.str(8))
        for n in (103, 100):
            if m.str(n):
                pic.alt = "Equation: " + m.str(n)
        if m.ref(5) and spot["w"] > 0 and spot["h"] > 0:  # cropped: the mask is a window over the picture
            g = self.o.get(m.ref(5)).msg(1).msg(1)
            (mx, my), (mw, mh) = g.point(1), g.point(2)
            if mw > 0 and mh > 0:
                w, h = spot["w"], spot["h"]
                crop = tuple(round(max(0.0, min(0.99, v)), 4) for v in
                             (mx / w, my / h, 1 - (mx + mw) / w, 1 - (my + mh) / h))
                if any(v > 0.002 for v in crop) and crop[0] + crop[2] < 0.99 and crop[1] + crop[3] < 0.99:
                    pic.crop = crop
                    spot = dict(spot, x=spot["x"] + mx, y=spot["y"] + my, w=mw, h=mh)
                    pic.w, pic.h = mw, mh
        return pic, spot

    def _movie(self, m, d):
        poster, _n = self._media(m, 15, 16)
        path, name = self._media(m, 14, 22)
        kind = "sound" if m.int(9) else "movie"
        self.doc.warn("%ss are saved as separate files; the documents show their cover picture" % kind)
        pic = Picture(poster, name or m.str(17) or kind, alt=d.str(8) or name, kind=kind, movie=path)
        if m.str(17):
            pic.link = m.str(17)
        return pic

    def _shape(self, s, t):
        """s is a text shape (or, for a line, its shape part)."""
        text_shape = t != 3004
        sh = s.msg(1) if text_shape else s
        fill = pic = stroke = shade = None
        width, opacity, valign, inset = 0.0, 1.0, None, None
        have = set()
        for st in self.text.chain(sh.ref(2)) if sh.ref(2) else []:
            inner = st.msg(1) if st.type == 2025 else st
            p, q = inner.msg(11), st.msg(11) if st.type == 2025 else None
            if st.type == 2025 and not inner.has(11):
                p = inner.msg(11)
            if p.has(1) and "fill" not in have:
                have.add("fill")
                fill, pic, shade = self._fill(p.msg(1))
            if p.has(2) and "stroke" not in have:
                have.add("stroke")
                line = p.msg(2)
                empty = line.has(6) and line.msg(6).int(1) == 2
                if not empty and line.float(2, 0) > 0:
                    stroke, width = color(line.msg(1)), line.float(2)
            if p.has(3) and "opacity" not in have:
                have.add("opacity")
                opacity = p.float(3, 1.0)
            if q is not None and q.has(2) and valign is None:
                valign = {0: "top", 1: "middle", 2: "bottom"}.get(q.int(2), "top")
            if q is not None and q.has(6) and inset is None:
                inset = q.msg(6).float(1, 4.0)
        form, path = _form(sh.msg(3))
        blocks = []
        if text_shape:
            storage = s.ref(4) or s.ref(2)
            if not storage and s.ref(3):  # linked text boxes: the first one holds all the text
                flow = self.o.get(s.ref(3))
                boxes = flow.refs(2)
                if not boxes or boxes[0] == s.id or s.id is None:
                    storage = flow.ref(1)
            blocks = self.text.storage(storage)
        if t == 3009:
            form = "line"
        out = Shape(blocks, fill, stroke, width, form, opacity, valign or "top", path, 4.0 if inset is None else inset,
                    fill_picture=pic, gradient=shade)
        if not blocks and not fill and not pic and not stroke:
            return None
        return out

    def _contents(self, m):
        """A table of contents, with the page numbers the app last worked out."""
        blocks = []
        for i in m.refs(3):
            e = self.o.get(i)
            if e.str(4):
                blocks.append(Para([Run("%s\t%s" % (e.str(4).strip(), e.int(2)))], {"left": 18.0 * e.int(8), "first": 18.0 * e.int(8), "tabs": "right"}, 0, "Table of contents"))
        return Shape(blocks or self.text.storage(m.msg(1).ref(4)), role="contents") if blocks or m.msg(1).ref(4) else None

    def _old_chart(self, m):
        from decimal import Decimal

        from model import Cell
        from tables import CHARTS, show_number
        model = m.msg(2)
        grid = model.msg(5) if model.has(5) else self.o.get(model.ref(2))
        import struct
        rows = [[struct.unpack("<d", v)[0] for v in g.f.get(1, []) if len(v) == 8] for g in grid.msgs(4)]
        if not rows:
            return None
        names, cols = grid.strs(2), grid.strs(3)
        t = Table("", len(rows) + 1, max(map(len, rows)) + 1, header_rows=1, header_cols=1,
                  chart=(CHARTS.get(m.int(4), "") + " chart").strip().capitalize())
        for k, n in enumerate(cols):
            t.cells[0, k + 1] = Cell(n, n, "text", look={"bold": True, "area": "head"})
        for r, row in enumerate(rows, 1):
            if r <= len(names):
                t.cells[r, 0] = Cell(names[r - 1], names[r - 1], "text", look={"bold": True, "area": "side"})
            for k, v in enumerate(row, 1):
                if v == v:
                    x = Decimal(repr(round(v, 10)))
                    t.cells[r, k] = Cell(x, show_number(x), "number", look={"area": "body"})
        return t


def _form(src):
    """(form, path) of a shape: rect, round, ellipse, line or path (with path commands scaled to 0..1)."""
    if src.has(4):
        kind = src.msg(4).int(1)
        return ("round" if kind == 0 and src.msg(4).float(2, 0) > 0.5 else "rect" if kind == 0 else "path"), \
            (_polygon(src.msg(4)) if kind == 1 else None)
    b = src.msg(5) if src.has(5) else src.msg(7).msg(1) if src.has(7) else None
    if src.has(8):
        pts = []
        w, h = src.msg(8).point(2)
        for sub in src.msg(8).msgs(1):
            nodes = sub.msgs(1)
            for k, n in enumerate(nodes):
                if not k:
                    pts.append(("M", [n.point(2)]))
                else:
                    pts.append(("C", [nodes[k - 1].point(3), n.point(1), n.point(2)]))
            if sub.int(2) and nodes:
                pts.append(("C", [nodes[-1].point(3), nodes[0].point(1), nodes[0].point(2)]))
                pts.append(("Z", []))
        return "path", _scaled(pts, w, h)
    if b:
        w, h = b.point(2)
        els = b.msg(3).msgs(1)
        kinds = [e.int(1) for e in els]
        pts = []
        for e in els:
            pts.append(({1: "M", 2: "L", 3: "Q", 4: "C", 5: "Z"}.get(e.int(1), "Z"),
                        [(p.float(1, 0.0), p.float(2, 0.0)) for p in e.msgs(2)]))
        if kinds[:5] == [1, 2, 2, 2, 5] and _is_box(pts):
            return "rect", None
        if kinds.count(4) == 4 and kinds.count(2) == 0:
            return "ellipse", None
        if kinds == [1, 2]:
            return "line", _scaled(pts, w, h)
        return "path", _scaled(pts, w, h)
    if src.has(3):
        kind = src.msg(3).int(1)
        x, y = src.msg(3).point(2)
        return "path", _arrow(kind, x, y, *src.msg(3).point(3))
    return "rect", None


def _is_box(pts):
    p = [q for _c, qs in pts[:4] for q in qs]
    return len({round(x, 2) for x, _y in p}) == 2 and len({round(y, 2) for _x, y in p}) == 2


def _scaled(pts, w, h):
    """Points as fractions of the shape. Some paths are drawn at another size, so those are fitted to the shape."""
    xs, ys = [x for _c, ps in pts for x, _y in ps], [y for _c, ps in pts for _x, y in ps]
    if not xs:
        return None

    def fit(vs, size):
        lo, hi = min(vs), max(vs)
        if size > 0.01 and -0.05 * size <= lo and hi <= 1.05 * size:
            return 0.0, size
        return lo, (hi - lo) if hi - lo > 0.01 else 1.0
    (x0, w), (y0, h) = fit(xs, w), fit(ys, h)
    return [(c, [(round((x - x0) / w, 4), round((y - y0) / h, 4)) for x, y in ps]) for c, ps in pts]


def _polygon(m):
    n = max(3, min(int(m.float(2, 3.0) or 3), 60))
    return [("M" if k == 0 else "L", [(round(0.5 + 0.5 * math.sin(2 * math.pi * k / n), 4),
                                       round(0.5 - 0.5 * math.cos(2 * math.pi * k / n), 4))]) for k in range(n)] + [("Z", [])]


def _arrow(kind, x, y, w, h):
    w, h = w or 1.0, h or 1.0
    if kind == 100:  # star: x points, y inner radius
        n = max(3, min(int(x or 5), 60))
        pts = []
        for k in range(2 * n):
            r = 0.5 if k % 2 == 0 else 0.5 * max(0.05, min(y or 0.4, 1.0))
            pts.append((round(0.5 + r * math.sin(math.pi * k / n), 4), round(0.5 - r * math.cos(math.pi * k / n), 4)))
    elif kind == 200:
        a, b = min(x / w, 0.49), min(y / h, 0.49)
        pts = [(a, 0), (1 - a, 0), (1 - a, b), (1, b), (1, 1 - b), (1 - a, 1 - b), (1 - a, 1), (a, 1), (a, 1 - b), (0, 1 - b), (0, b), (a, b)]
    else:
        hx, sy = min(max(x / w, 0.05), 0.95), min(max(y, 0.0), 0.49)
        right = [(0, sy), (1 - hx if kind != 1 else hx, sy)]
        head = hx if kind == 1 else 1 - hx
        head = max(0.05, min(0.95, head))
        right = [(0, sy), (head, sy), (head, 0), (1, 0.5), (head, 1), (head, 1 - sy), (0, 1 - sy)]
        pts = right if kind == 1 else [(1 - a, b) for a, b in right]
        if kind == 10:
            q = 1 - max(head, 0.55)
            pts = [(0, 0.5), (q, 0), (q, sy), (1 - q, sy), (1 - q, 0), (1, 0.5), (1 - q, 1), (1 - q, 1 - sy), (q, 1 - sy), (q, 1)]
    return [("M" if k == 0 else "L", [p]) for k, p in enumerate(pts)] + [("Z", [])]


def _tag(p):
    """Layout items that are only prompts for the person editing."""
    return isinstance(p.item, Shape) and p.item.role == "number"


def _words(blocks):
    from textread import plain
    return plain(blocks).strip() or ("*" if any(isinstance(b, Para) and any(r.picture or r.field for r in b.runs)
                                                for b in blocks) else "")
