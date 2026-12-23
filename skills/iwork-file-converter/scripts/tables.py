"""Tables of modern documents (the same format in Pages, Numbers and Keynote): cells, values, number formats, merges."""
import datetime as dt
import re
import struct
from decimal import Decimal, InvalidOperation, localcontext

from model import Cell, Table
from textread import color

EPOCH = dt.datetime(2001, 1, 1)
CURRENCY = {"USD": "$", "EUR": "\u20ac", "GBP": "\u00a3", "JPY": "\u00a5", "CNY": "CN\u00a5", "INR": "\u20b9", "KRW": "\u20a9",
            "AUD": "A$", "CAD": "CA$", "NZD": "NZ$", "BRL": "R$", "MXN": "MX$", "ILS": "\u20aa", "PHP": "\u20b1", "VND": "\u20ab"}
CHARTS = {1: "Column", 2: "Bar", 3: "Line", 4: "Area", 5: "Pie", 6: "Stacked column", 7: "Stacked bar", 8: "Stacked area",
          9: "Scatter", 10: "Mixed", 11: "Two-axis", 12: "Column", 13: "Bar", 14: "Line", 15: "Area", 16: "Pie",
          17: "Stacked column", 18: "Stacked bar", 19: "Stacked area", 20: "Column", 21: "Bar", 22: "Bubble", 23: "Scatter",
          24: "Bubble", 25: "Donut", 26: "Donut", 27: "Radar"}


def decimal128(b):
    """A 16-byte decimal number exactly as typed: 0.1 stays 0.1."""
    hi = b[15] << 7 | b[14] >> 1
    digits = int.from_bytes(b[:14], "little") | (b[14] & 1) << 112
    sign, exp = hi >> 14 & 1, (hi & 0x3FFF) - 0x1820
    if not digits:
        return Decimal(0)
    if abs(exp) > 6000:
        return None
    d = Decimal((sign, tuple(map(int, str(digits))), exp))
    if exp > 0 and exp < 40:
        d = Decimal(int(d))
    elif exp < 0:
        n = d.normalize()
        d = n if n.as_tuple().exponent <= 0 else Decimal(int(n))
    return d


def when(seconds):
    try:
        t = EPOCH + dt.timedelta(seconds=round(seconds, 3))
        return t if 1 <= t.year <= 9999 else None
    except (OverflowError, ValueError):
        return None


def read_table(o, info_id, text, warn):
    """The Table behind a table on a page, sheet or slide."""
    info = o.get(info_id)
    if info.type == 6007:
        info = info.msg(1)
    m = o.get(info.ref(2))
    rows, cols = m.int(6), m.int(7)
    if not m.f or rows > 2_000_000 or cols > 5000:
        warn("one table is damaged and was left out")
        return None
    t = Table(m.str(8), rows, cols, header_rows=m.int(9), header_cols=m.int(10), footer_rows=m.int(11),
              name_shown=bool(m.int(22)))
    store = m.msg(4)
    lists = {}

    def lookup(field):
        if field not in lists:
            lists[field] = data_list(o, store.ref(field))
        return lists[field]
    default_w = m.float(17, 98.0)
    t.widths = [default_w] * cols
    for h in headers(o, [store.ref(2)]):
        if h.int(1) < cols:
            t.widths[h.int(1)] = h.float(2, 0) or default_w
            if h.int(3):
                t.hidden_cols.add(h.int(1))
    for h in headers(o, store.msg(1).refs(2)):
        if h.int(3) and h.int(1) < rows:
            t.hidden_rows.add(h.int(1))
    looks = _Looks(o, m, t, lookup(5), text)
    tiles = store.msg(3)
    per_tile = tiles.int(2) or 256
    odd = 0
    for tile_ref in tiles.msgs(1):
        tile = o.get(tile_ref.ref(2))
        for ri in tile.msgs(5):
            r = tile_ref.int(1) * per_tile + ri.int(1)
            if r >= rows:
                continue
            new = bool(ri.bytes(6))
            buf, offs = (ri.bytes(6), ri.bytes(7)) if new else (ri.bytes(3), ri.bytes(4))
            wide = 4 if new and (ri.int(8) or tile.int(8)) else 1
            for c, off in enumerate(struct.unpack("<%dh" % (len(offs) // 2), offs[:len(offs) // 2 * 2])):
                if off < 0 or c >= cols:
                    continue
                try:
                    cell = (_cell5 if new else _cell4)(buf, off * wide, lookup, o, text)
                except (struct.error, IndexError, ValueError, InvalidOperation):
                    odd += 1
                    continue
                if cell:
                    cell.look = looks.of(r, c, cell.look)
                    t.cells[r, c] = cell
    if odd:
        warn("%d table cell%s couldn't be read" % (odd, "" if odd == 1 else "s"))
    for r, c, h, w in merges(o, m, store):
        if r < rows and c < cols:
            h, w = min(h, rows - r), min(w, cols - c)
            head = t.cells.setdefault((r, c), Cell(look=looks.of(r, c, {})))
            head.rows, head.cols = h, w
            for rr in range(r, r + h):
                for cc in range(c, c + w):
                    if (rr, cc) != (r, c):
                        t.covered.add((rr, cc))
                        t.cells.pop((rr, cc), None)
    return t


def headers(o, buckets):
    for b in buckets:
        if b:
            for h in o.get(b).msgs(2):
                yield h


def data_list(o, i):
    """{key: entry} of one of the table's shared lists (strings, styles, formats...)."""
    out = {}
    if i:
        m = o.get(i)
        parts = [m.msgs(3)] + [o.get(s).msgs(3) for s in m.refs(4)]
        for entries in parts:
            for e in entries:
                out[e.int(1)] = e
    return out


def merges(o, m, store):
    """(row, column, rows, columns) of each merged area."""
    out = []
    for f in m.msg(47).msg(2).msgs(3):
        nodes = f.msg(2).msg(1).msgs(1)
        ends = [(n.msg(27).int(1) // 2, n.msg(26).int(1) // 2) for n in nodes if n.int(1) == 36]
        if len(ends) == 2 and any(n.int(1) == 29 for n in nodes):  # 2016 to 2019: first cell, last cell, ":"
            (r0, c0), (r1, c1) = ends
            out.append((r0, c0, r1 - r0 + 1, c1 - c0 + 1))
        for node in nodes:
            tract = node.msg(40)
            cc, rr = tract.msgs(3), tract.msgs(4)
            if node.int(1) == 67 and cc and rr:
                c0, r0 = cc[0].int(1), rr[0].int(1)
                out.append((r0, c0, rr[0].int(2, r0) - r0 + 1, cc[0].int(2, c0) - c0 + 1))
    if not out and store.ref(13):  # 2013 to 2015
        for rng in o.get(store.ref(13)).msgs(1):
            at, size = rng.msg(1).bytes(1), rng.msg(2).bytes(1)
            if len(at) == 4 and len(size) == 4:
                r, c = struct.unpack("<HH", at)
                h, w = struct.unpack("<HH", size)
                out.append((r, c, h, w))
    return [x for x in out if x[2] > 0 and x[3] > 0 and x[2] * x[3] > 1]


def _cell5(buf, off, lookup, o, text):
    if buf[off] != 5:
        raise ValueError("cell version")
    kind, flags = buf[off + 1], struct.unpack_from("<I", buf, off + 8)[0]
    p = off + 12
    got = {}
    for bit, size in ((0x1, 16), (0x2, 8), (0x4, 8)):
        if flags & bit:
            got[bit] = buf[p:p + size]
            p += size
    bit = 0x8
    while bit <= 0x100000:
        if flags & bit:
            got[bit] = struct.unpack_from("<I", buf, p)[0]
            p += 4
        bit <<= 1
    cell = Cell(formula=bool(flags & 0x200))
    cell.look = {"cell": got.get(0x20), "text": got.get(0x40)}
    if 0x80000 in got:
        cell.comment = comment_text(o, _entry_ref(lookup(19), got[0x80000], 10))
    double = struct.unpack("<d", got[0x2])[0] if 0x2 in got else None

    def fmt(*bits):
        for b in bits:
            e = lookup(22).get(got.get(b)) or lookup(11).get(got.get(b)) if b in got else None
            if e:
                return e.msg(6)
        return None
    if kind in (2, 10):
        v = decimal128(got[0x1]) if 0x1 in got else Decimal(repr(double)) if double is not None else Decimal(0)
        cell.value, cell.kind = v, "number"
        cell.fmt = number_format(fmt(0x4000, 0x2000) if kind == 10 else fmt(0x2000, 0x4000))
        cell.text = show_number(v, cell.fmt)
    elif kind == 3:
        e = lookup(4).get(got.get(0x8, 0))
        cell.value = cell.text = e.str(3) if e else ""
        cell.kind = "text"
    elif kind == 5:
        cell.value = when(struct.unpack("<d", got[0x4])[0]) if 0x4 in got else None
        f = fmt(0x8000)
        cell.kind, cell.fmt = "date", ("date", f.str(14) if f else "")
        cell.text = show_date(cell.value, cell.fmt[1])
    elif kind == 6:
        cell.value, cell.kind = (double or 0) > 0, "bool"
        cell.text = "TRUE" if cell.value else "FALSE"
    elif kind == 7:
        cell.value, cell.kind = dt.timedelta(seconds=double or 0), "duration"
        cell.text = show_duration(double or 0, fmt(0x10000))
    elif kind == 8:
        cell.kind, cell.error, cell.value, cell.text = "text", True, "#ERROR!", "#ERROR!"
    elif kind == 9:
        _rich(cell, o, _entry_ref(lookup(17), got.get(0x10, 0), 9), text)
    elif not (cell.comment or got.get(0x20) or got.get(0x40)):
        return None
    return cell


def _rich(cell, o, payload, text):
    cell.blocks = text.storage(o.get(payload).ref(1)) if payload else []
    from textread import plain
    cell.kind, cell.value = "text", plain(cell.blocks)
    cell.text = cell.value


def _cell4(buf, off, lookup, o, text):
    """Cells as stored until 2015."""
    if buf[off] not in (3, 4):
        raise ValueError("cell version")
    kind, flags = buf[off + 1], struct.unpack_from("<I", buf, off + 4)[0]
    p = off + 12
    got = {}
    for bit in (0x2, 0x80, 0x400, 0x800, 0x4, 0x8, 0x100, 0x200, 0x1000, 0x10):
        if flags & bit:
            got[bit] = struct.unpack_from("<I", buf, p)[0]
            p += 4
    double = seconds = None
    if flags & 0x20:
        double = struct.unpack_from("<d", buf, p)[0]
        p += 8
    if flags & 0x40:
        seconds = struct.unpack_from("<d", buf, p)[0]
    cell = Cell(formula=bool(flags & 0x8))
    cell.look = {"cell": got.get(0x2), "text": got.get(0x80)}
    e = lookup(11).get(got.get(0x4)) if 0x4 in got else None
    f = e.msg(6) if e else None
    if kind == 9 or 0x200 in got:
        _rich(cell, o, _entry_ref(lookup(17), got.get(0x200, 0), 9), text)
    elif kind == 3 or 0x10 in got:
        e = lookup(4).get(got.get(0x10, 0))
        cell.kind, cell.value = "text", e.str(3) if e else ""
        cell.text = cell.value
    elif kind == 5 and seconds is not None:
        cell.kind, cell.value, cell.fmt = "date", when(seconds), ("date", f.str(14) if f else "")
        cell.text = show_date(cell.value, cell.fmt[1])
    elif kind == 6:
        cell.kind, cell.value = "bool", (double or 0) > 0
        cell.text = "TRUE" if cell.value else "FALSE"
    elif kind == 7:
        cell.kind, cell.value, cell.text = "duration", dt.timedelta(seconds=double or 0), show_duration(double or 0, f)
    elif kind == 8:
        cell.kind, cell.error, cell.value, cell.text = "text", True, "#ERROR!", "#ERROR!"
    elif double is not None and f and f.int(1) == 266 and _menu(cell, o, lookup(16), f, double):
        pass
    elif double is not None:
        d = Decimal("%.15g" % double)
        cell.kind, cell.fmt = "number", number_format(f)
        cell.value = d.quantize(Decimal(1)) if d == d.to_integral() and abs(d) < 10 ** 20 else d
        cell.text = show_number(cell.value, cell.fmt)
    elif not (got.get(0x2) or got.get(0x80)):
        return None
    return cell


def _menu(cell, o, lists, fmt, picked):
    """A pop-up menu cell, which until 2015 held only the number of the line picked (line 0 is "None")."""
    e = lists.get(fmt.int(39))
    items = o.get(e.ref(4)).msgs(2) if e else []
    if not 0 <= picked < len(items):
        return False
    item = items[int(picked)]
    kind = item.int(1)
    if kind == 5:
        cell.kind, cell.value = "text", item.msg(5).str(1)
        cell.text = cell.value
    elif kind == 4:
        cell.kind, cell.value = "number", Decimal("%.15g" % item.msg(4).float(1, 0))
        cell.text = show_number(cell.value)
    elif kind == 1:
        cell.kind, cell.value, cell.text = "text", "", ""
    else:
        return False
    return True


def _entry_ref(entries, key, field):
    e = entries.get(key)
    return (e.ref(field) or e.ref(4)) if e else None


def comment_text(o, i):
    m = o.get(i) if i else None
    if not m or not m.f:
        return ""
    who = o.get(m.ref(3)).str(1) if m.ref(3) else ""
    out = (who + ": " if who else "") + m.str(1)
    for r in m.refs(4):
        reply = comment_text(o, r)
        out += "\n" + reply if reply else ""
    return out


class _Looks:
    """The look of a cell: its own style over the default of its area."""

    def __init__(self, o, m, t, styles, text):
        self.o, self.t, self.text, self.styles, self.cache = o, t, text, styles, {}
        self.areas = {"head": (m.ref(19), m.ref(25)), "side": (m.ref(20), m.ref(26)), "foot": (m.ref(21), m.ref(27)),
                      "body": (m.ref(18), m.ref(24))}
        self.band, on = None, None  # the fill of every second body row
        for st in text.chain(m.ref(3)) if m.ref(3) else []:
            props = st.msg(11)
            if on is None and props.has(1):
                on = bool(props.int(1))
            if self.band is None and props.has(2):
                self.band = color(props.msg(2).msg(1))
        self.band = self.band if on else None

    def of(self, r, c, own):
        t = self.t
        area = "head" if r < t.header_rows else "foot" if r >= t.rows - t.footer_rows else "side" if c < t.header_cols else "body"
        key = (area, own.get("cell"), own.get("text"))
        if key not in self.cache:
            cell_style, text_style = self.areas[area]
            e = self.styles.get(own.get("cell"))
            cell_style = e.ref(4) if e and e.ref(4) else cell_style
            e = self.styles.get(own.get("text"))
            text_style = e.ref(4) if e and e.ref(4) else text_style
            look = {}
            if text_style:
                chars, para, _n, _h = self.text.para_style(text_style)
                look = {k: v for k, v in chars.items() if k in ("bold", "italic", "underline", "strike", "color", "size", "font") and v}
                if chars.get("font_bold"):
                    look["bold"] = True
                if chars.get("font_italic"):
                    look["italic"] = True
                if para.get("align"):
                    look["align"] = para["align"]
            for s in self.text.chain(cell_style) if cell_style else []:
                props = s.msg(11)
                if props.has(1) and "fill" not in look:
                    look["fill"] = color(props.msg(1).msg(1))
                if props.has(8) and "valign" not in look:
                    look["valign"] = {0: "top", 1: "middle", 2: "bottom"}.get(props.int(8), "top")
                if props.has(3) and "wrap" not in look:
                    look["wrap"] = bool(props.int(3))
            look["area"] = area
            self.cache[key] = look
        look = self.cache[key]
        if self.band and area == "body" and (r - t.header_rows) % 2 and (own.get("cell") is None or not look.get("fill")):
            look = dict(look, fill=self.band)
        return look


# ------------------------------------------------------------------------------------------------ number formats

def number_format(f):
    """("number"|"currency"|"percent"|"scientific"|"plain", places or None, thousands, currency code, negative style)."""
    if f is None:
        return None
    kind = f.int(1)
    places = f.int(2, 253)
    places = None if places >= 253 else places
    name = {256: "number", 257: "currency", 258: "percent", 259: "scientific"}.get(kind)
    if kind in (270, 274) and f.str(18):
        return ("custom", places, bool(f.int(5)), f.str(3), f.str(18), f.float(19, 1.0) or 1.0)
    if not name:
        return None
    return (name, places, bool(f.int(5)), f.str(3), f.int(4))


def _group(s, on):
    if not on:
        return s
    head, dot, tail = s.partition(".")
    return "{:,}".format(int(head)) + dot + tail


def show_number(v, fmt=None):
    """A number the way the app shows it (with "." for decimals and "," for thousands)."""
    if v is None:
        return ""
    kind, places, group, code, neg = (fmt or (None, None, False, "", 0))[:5]
    if kind == "custom":
        kind, neg = "number", 0
    x = abs(v) * (100 if kind == "percent" else 1)
    if kind == "scientific":
        s = "%.*E" % (2 if places is None else places, x)
    elif places is None:
        s = "{:f}".format(x if abs(x) >= 1 or not x else x.normalize())
        if len(s.replace(".", "").lstrip("0")) > 15:
            s = "{:f}".format(Decimal("%.15g" % x)) if abs(x) < 10 ** 15 else "%.15g" % x
        if kind == "currency" and "." in s and len(s.split(".")[1]) == 1:
            s += "0"
        if "E" not in s and "e" not in s:
            s = _group(s, group)
    else:
        with localcontext() as ctx:
            ctx.prec = 80
            s = _group("{:.{}f}".format(x.quantize(Decimal(1).scaleb(-places), "ROUND_HALF_UP") if x < 10 ** 40 else x, places), group)
    if kind == "currency":
        s = CURRENCY.get(code, (code + " ") if code else "$") + s
    elif kind == "percent":
        s += "%"
    if v < 0:
        s = "(%s)" % s if neg in (2, 3) else "-" + s
    return s


_ICU = re.compile(r"'([^']*)'|(y+|M+|L+|d+|E+|c+|a+|H+|h+|K+|k+|m+|s+|S+|Q+|q+|w+|W+|z+|Z+|G+|D+|F+)|(.)", re.S)


def show_date(t, pattern=""):
    if t is None:
        return ""
    if not pattern:
        return t.strftime("%Y-%m-%d") if t.time() == dt.time() else t.strftime("%Y-%m-%d %H:%M")
    out = []
    for lit, tok, other in _ICU.findall(pattern):
        if not tok:
            out.append(lit or other)
            continue
        c, n = tok[0], len(tok)
        h12 = t.hour % 12 or 12
        out.append({
            "y": "%02d" % (t.year % 100) if n == 2 else "%04d" % t.year if n >= 4 else str(t.year),
            "M": _name(t, n, "%b", "%B", t.month), "L": _name(t, n, "%b", "%B", t.month),
            "d": "%0*d" % (n, t.day), "E": t.strftime("%A" if n == 4 else "%a"), "c": t.strftime("%A" if n == 4 else "%a"),
            "a": "AM" if t.hour < 12 else "PM", "H": "%0*d" % (n, t.hour), "k": "%0*d" % (n, t.hour or 24),
            "h": "%0*d" % (n, h12), "K": "%0*d" % (n, t.hour % 12), "m": "%0*d" % (n, t.minute), "s": "%0*d" % (n, t.second),
            "S": ("%06d" % t.microsecond)[:n], "Q": "Q%d" % ((t.month + 2) // 3) if n > 2 else str((t.month + 2) // 3),
            "D": "%0*d" % (n, t.timetuple().tm_yday), "w": str(t.isocalendar()[1]), "W": str((t.day - 1) // 7 + 1),
            "F": str((t.day - 1) // 7 + 1), "G": "AD"}.get(c, ""))
    return "".join(out)


def _name(t, n, short, long, num):
    return "%0*d" % (n, num) if n < 3 else t.strftime(short) if n == 3 else t.strftime(short)[0] if n == 5 else t.strftime(long)


def show_duration(sec, f=None):
    neg, sec = "-" if sec < 0 else "", abs(sec)
    units = (("w", 604800), ("d", 86400), ("h", 3600), ("m", 60), ("s", 1), ("ms", 0.001))
    first, last = 0, 5
    if f is not None and not f.int(40, 1) and f.int(15) and f.int(16):
        codes = {1: 0, 2: 1, 4: 2, 8: 3, 16: 4, 32: 5}
        first, last = codes.get(f.int(15), 0), codes.get(f.int(16), 5)
    out, rest = [], round(sec, 3)
    for k in range(first, last + 1):
        name, size = units[k]
        n = round(rest / size) if k == last else int(rest / size + 1e-9)
        rest = round(rest - n * size, 3)
        if n or (first == last):
            out.append("%d%s" % (n, name))
    return neg + (" ".join(out) or "0" + units[min(last, 4)][0])


# ------------------------------------------------------------------------------------------------ charts

def read_chart(m, warn):
    """The numbers behind a chart, as a Table (modern charts keep a copy of their data)."""
    c = m.msg(10000)
    grid = c.msg(7)
    names, cols = grid.strs(1), grid.strs(2)
    rows = [[v for v in g.msgs(1)] for g in grid.msgs(3)]
    kind = CHARTS.get(c.int(1), "")
    if not rows:
        return None
    n = max(len(cols), max(len(r) for r in rows))
    t = Table("", len(rows) + 1, n + 1, header_rows=1, header_cols=1, chart=(kind + " chart").strip().capitalize())
    head = {"bold": True, "area": "head"}
    for k, name in enumerate(cols[:n]):
        t.cells[0, k + 1] = Cell(name, name, "text", look=head)
    for r, row in enumerate(rows, 1):
        if r <= len(names):
            t.cells[r, 0] = Cell(names[r - 1], names[r - 1], "text", look={"bold": True, "area": "side"})
        for k, v in enumerate(row, 1):
            x = v.float(1)
            if x is not None:
                d = Decimal(repr(round(x, 10)))
                d = d.quantize(Decimal(1)) if d == d.to_integral() and abs(d) < 10 ** 20 else d
                t.cells[r, k] = Cell(d, show_number(d), "number", look={"area": "body"})
            elif v.float(3) is not None:
                t.cells[r, k] = Cell(dt.timedelta(seconds=v.float(3)), show_duration(v.float(3)), "duration",
                                     look={"area": "body"})
            elif v.float(4, v.float(2)) is not None:
                w = when(v.float(4, v.float(2)))
                t.cells[r, k] = Cell(w, show_date(w), "date", look={"area": "body"}, fmt=("date", ""))
    t.widths = [98.0] * t.cols
    return t
