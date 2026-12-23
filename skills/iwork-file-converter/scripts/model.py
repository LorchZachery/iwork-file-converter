"""What a Pages, Numbers or Keynote document looks like after reading: plain Python objects the writers share."""


class Thing:
    def __init__(self, **kw):
        self.__dict__.update(kw)

    def __repr__(self):
        return "%s(%s)" % (type(self).__name__, ", ".join("%s=%r" % kv for kv in self.__dict__.items()))


class Run(Thing):
    """Text with one look. props: bold italic underline strike size font color back sup caps link.
    note: list of blocks (a footnote). picture: an inline Picture. field: "page" or "pages" (a page number)."""

    def __init__(self, text, props=None, note=None, picture=None, field=None):
        self.text, self.props, self.note, self.picture, self.field = text, props or {}, note, picture, field


class Para(Thing):
    """A paragraph. props: align left right first before after line tabs ("three": middle and right stops, "right": one at the end). heading: 1-6, 0 for normal text, "title", "subtitle".
    bullet: None or (depth, label, kind) with kind "bullet" or "number"."""

    def __init__(self, runs, props=None, heading=0, style="", bullet=None):
        self.runs, self.props, self.heading, self.style, self.bullet = runs, props or {}, heading, style, bullet

    @property
    def text(self):
        return "".join(r.text for r in self.runs)


class Break(Thing):
    """kind: page, section or column."""

    def __init__(self, kind):
        self.kind = kind


class Cell(Thing):
    """value: None, str, Decimal, bool, datetime or timedelta. text: how the app shows it. blocks: rich text."""

    def __init__(self, value=None, text="", kind="empty", blocks=None, look=None, cols=1, rows=1, error=False,
                 formula=False, fmt=None, comment=""):
        self.value, self.text, self.kind, self.blocks, self.look = value, text, kind, blocks, look or {}
        self.cols, self.rows, self.error, self.formula, self.fmt, self.comment = cols, rows, error, formula, fmt, comment


class Table(Thing):
    """cells: {(row, column): Cell}. Covered cells of a merge are left out."""

    def __init__(self, name="", rows=0, cols=0, cells=None, header_rows=0, header_cols=0, footer_rows=0, widths=None,
                 hidden_rows=(), hidden_cols=(), name_shown=True, covered=(), chart=""):
        self.name, self.rows, self.cols, self.cells = name, rows, cols, cells or {}
        self.header_rows, self.header_cols, self.footer_rows = header_rows, header_cols, footer_rows
        self.widths, self.hidden_rows, self.hidden_cols = widths or [], set(hidden_rows), set(hidden_cols)
        self.name_shown, self.covered, self.chart = name_shown, set(covered), chart

    def used(self):
        """(rows, columns) up to the last one with content, never less than one."""
        r = max((k[0] + c.rows for k, c in self.cells.items() if c.text or c.blocks), default=1)
        c = max((k[1] + c.cols for k, c in self.cells.items() if c.text or c.blocks), default=1)
        return min(max(r, 1), max(self.rows, 1)), min(max(c, 1), max(self.cols, 1))


class Picture(Thing):
    """path: where it is in the package (None when missing). kind: picture, movie or sound. w, h in points.
    crop: None or (left, top, right, bottom) as fractions cut off each side."""

    def __init__(self, path, name, w=None, h=None, alt="", kind="picture", crop=None, movie=None, link=""):
        self.path, self.name, self.w, self.h, self.alt = path, name, w, h, alt
        self.kind, self.crop, self.movie, self.link = kind, crop, movie, link


class Shape(Thing):
    """A text box, shape or line. fill and stroke are "#rrggbb" (with opacity) or None. form: rect, round, ellipse, line, path."""

    def __init__(self, blocks=None, fill=None, stroke=None, stroke_w=0.0, form="rect", opacity=1.0, valign="top",
                 path=None, inset=4.0, role="", link="", fill_picture=None, gradient=None):
        self.blocks, self.fill, self.stroke, self.stroke_w = blocks or [], fill, stroke, stroke_w
        self.form, self.opacity, self.valign, self.path, self.inset = form, opacity, valign, path, inset
        self.role, self.link, self.fill_picture = role, link, fill_picture
        self.gradient = gradient  # (degrees clockwise from pointing right, [(color, 0..1)])
        self.grow = ""  # "down": as high as its text; "left", "center", "right": also as wide, growing from there


class Placed(Thing):
    """Something at a position (points from the top left of its page, sheet or slide)."""

    def __init__(self, item, x=0.0, y=0.0, w=0.0, h=0.0, angle=0.0):
        self.item, self.x, self.y, self.w, self.h, self.angle = item, x, y, w, h, angle
        self.over = self.back = False  # over: text doesn't run around it. back: it lies behind the text
        self.z = 0  # place in the stack


class Page(Thing):
    """A Numbers sheet, a Keynote slide, or a page of a Pages page-layout document."""

    def __init__(self, name="", items=None, notes=None, hidden=False, background=None, background_picture=None, depth=1):
        self.name, self.items, self.notes, self.hidden = name, items or [], notes or [], hidden
        self.gradient = None
        self.number = 0  # the page of a Pages document that floating items sit on
        self.background, self.background_picture, self.depth = background, background_picture, depth


class Document(Thing):
    """app: Pages, Numbers or Keynote. body: blocks of a Pages document. pages: sheets, slides or floating items by page."""

    def __init__(self, app, package):
        self.app, self.package = app, package
        self.version, self.title = "", ""
        self.width, self.height = 612.0, 792.0
        self.margins = (72.0, 72.0, 72.0, 72.0)  # left, top, right, bottom
        self.body, self.pages = [], []
        self.sections = []  # (header blocks, footer blocks) of each section of a Pages document
        self.warnings, self.comments = [], []

    def warn(self, text):
        if text not in self.warnings:
            self.warnings.append(text)

    def blocks(self):
        """Every block of text, table, picture and shape in reading order."""
        for b in self.body:
            yield b
        for p in self.pages:
            for it in reading_order(p.items):
                yield it

    def pictures(self):
        """Every Picture once per package path, in reading order."""
        seen, out = set(), []

        def walk(items):
            for b in items:
                b = b.item if isinstance(b, Placed) else b
                found = []
                if isinstance(b, Picture):
                    found = [b]
                elif isinstance(b, Para):
                    found = [r.picture for r in b.runs if r.picture]
                    for r in b.runs:
                        if r.note:
                            walk(r.note)
                elif isinstance(b, Shape):
                    if b.fill_picture:
                        found = [b.fill_picture]
                    walk(b.blocks)
                elif isinstance(b, Table):
                    for c in b.cells.values():
                        walk(c.blocks or [])
                for p in found:
                    if p.path and p.path not in seen:
                        seen.add(p.path)
                        out.append(p)
        for header, footer in self.sections:
            walk(header)
            walk(footer)
        walk(self.body)
        for pg in self.pages:
            if pg.background_picture:
                walk([pg.background_picture])
            walk(reading_order(pg.items))
        return out


def reading_order(placed):
    """Titles first, then top to bottom, left to right (items within 12 points count as one row)."""
    def key(p):
        role = getattr(p.item, "role", "")
        return (0 if role == "title" else 1, round(p.y / 12), p.x)
    return sorted(placed, key=key)


def sides(doc, n):
    """(header, footer) of section n."""
    return doc.sections[min(n, len(doc.sections) - 1)] if doc.sections else ([], [])


def room(blocks, w, inset=4.0):
    """About how much space (width, height) some text needs; w is 0 when nothing limits its lines."""
    lines = []
    for b in blocks:
        if isinstance(b, Para):
            size = max([r.props.get("size") or 12.0 for r in b.runs] or [12.0])
            for text in b.text.split("\v"):
                lines.append((len(text) * size * 0.48, size * 1.2, b.props.get("before", 0) + b.props.get("after", 0)))
        elif isinstance(b, Table):
            lines += [(sum(b.widths), 20.0, 0)] * b.rows
    if w < 1:
        w = max([x[0] for x in lines] or [20.0]) + 2 * inset
    wide = max(w - 2 * inset, 10.0)
    return w, sum(high * (1 + int(long / wide)) + gap for long, high, gap in lines) + 2 * inset


def is_layout(doc):
    """True when things are placed on pages (slides, page layout) rather than flowing down the page."""
    return doc.app == "Keynote" or (doc.app == "Pages" and bool(doc.pages) and not any(
        isinstance(b, Table) or (isinstance(b, Para) and (b.text.strip() or any(r.picture for r in b.runs))) for b in doc.body))


def overlap(a, b):
    """True when two placed items cover some of the same area."""
    return min(a.x + a.w, b.x + b.w) - max(a.x, b.x) > 2 and min(a.y + a.h, b.y + b.h) - max(a.y, b.y) > 2


def flow(doc):
    """The body of a Pages document with floating items (Placed) put in at about the page they sit on."""
    left, top, right, bottom = doc.margins
    wide, tall = max(doc.width - left - right, 72.0), max(doc.height - top - bottom, 72.0)
    waiting = {}
    for p in doc.pages:
        for z, it in enumerate(p.items):  # text runs around items, except behind full-page pictures and in stacks of items
            big = it.w * it.h > 0.45 * doc.width * doc.height
            it.over = big or any(o is not it and overlap(o, it) for o in p.items)
            it.back, it.z = big, z
        waiting.setdefault(p.number or 1, []).extend(reading_order(p.items))
    page, used, out = 1, 0.0, []

    def drop(upto):
        for n in sorted(n for n in waiting if n <= upto):
            out.extend(waiting.pop(n))
    drop(1)
    for b in doc.body:
        if isinstance(b, Break) and b.kind != "column":
            page, used = page + 1, 0.0
        elif isinstance(b, Table):
            used += 20.0 * b.rows
        elif isinstance(b, Para):
            size = max([r.props.get("size") or 11.0 for r in b.runs] or [11.0])
            lines = 1 + int(len(b.text) * size * 0.5 / wide)
            pictures = sum(r.picture.h or 0 for r in b.runs if r.picture)
            used += lines * size * 1.2 + b.props.get("before", 0) + b.props.get("after", 0) + pictures
        turned = False
        while used > tall:
            page, used, turned = page + 1, used - tall, True
        if turned:
            drop(page)
        out.append(b)
        if isinstance(b, Break):
            drop(page)
    drop(10 ** 9)
    return _covers(out)


def _covers(blocks):
    """Under a full-page picture an Apple template keeps the words of its text boxes a second time, hidden; leave those out."""
    out, page = [], []
    for b in blocks + [None]:
        if b is None or (isinstance(b, Break) and b.kind != "column"):
            if any(isinstance(p, Placed) and p.back for p in page):
                boxes = " ".join(" ".join(x.text for x in p.item.blocks if isinstance(x, Para)) for p in page
                                 if isinstance(p, Placed) and isinstance(p.item, Shape))
                page = [p for p in page if not (isinstance(p, Para) and p.text.strip() and p.text.strip() in boxes
                                                and not any(r.picture or r.note for r in p.runs))]
            out += page + ([b] if b else [])
            page = []
        else:
            page.append(b)
    return out


def scaled(doc, k):
    """Make everything in the document k times its size (for apps with a largest page size)."""
    if k == 1:
        return doc
    seen = set()

    def text(blocks):
        for b in blocks:
            if id(b) in seen:
                continue
            seen.add(id(b))
            if isinstance(b, Para):
                b.props = {n: v * k if n in ("left", "right", "first", "before", "after") else v for n, v in b.props.items()}
                for r in b.runs:
                    r.props = dict(r.props, size=(r.props.get("size") or 11.0) * k)
                    if r.picture and r.picture.w:
                        r.picture.w, r.picture.h = r.picture.w * k, (r.picture.h or 0) * k
            elif isinstance(b, Shape):
                b.stroke_w, b.inset = b.stroke_w * k, b.inset * k
                text(b.blocks)
            elif isinstance(b, Table):
                b.widths = [w * k for w in b.widths]
                for c in b.cells.values():
                    c.look = dict(c.look, size=(c.look.get("size") or 11.0) * k)
                    text(c.blocks or [])
    text(doc.body)
    for h, f in doc.sections:
        text(h)
        text(f)
    for p in doc.pages:
        for it in p.items:
            it.x, it.y, it.w, it.h = it.x * k, it.y * k, it.w * k, it.h * k
            text([it.item])
    doc.width, doc.height, doc.margins = doc.width * k, doc.height * k, tuple(m * k for m in doc.margins)
    return doc
