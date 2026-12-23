"""Text of a modern document: paragraphs, styles, lists, links, footnotes and things anchored in the text."""
import re

from iwa import EMPTY, Msg
from model import Break, Para, Picture, Run, Shape, Table

ALIGN = {0: "left", 1: "right", 2: "center", 3: "justify"}
_HEAD = re.compile(r"^\s*(?:heading|überschrift|titre|título|encabezado|intestazione|kop|rubrik|otsikko|overskrift|заголовок|标题|標題|見出し|제목)"
                   r"\s*(\d?)", re.I)
_TITLE = re.compile(r"^\s*(?:title|titel|titolo|название|タイトル)\b", re.I)
_SUB = re.compile(r"^\s*(?:subtitle|untertitel|sous-titre|subtítulo|sottotitolo|ondertitel)", re.I)
_FACE = re.compile(r"[-,]?(Regular|Roman|Book|Bold|Black|Heavy|Semibold|SemiBold|DemiBold|Demi|Medium|Light|UltraLight|Thin|"
                   r"Italic|Oblique|It|MT|PS|Condensed|ExtraBold|Extrabold|W\d)+$")


def split_font(ps):
    """A PostScript font name as (family, bold, italic): HelveticaNeue-BoldItalic is Helvetica Neue, bold, italic."""
    if not ps:
        return "", False, False
    base, _, face = ps.partition("-")
    if not face:
        m = _FACE.search(base)
        if m and m.start() > 2 and re.search("Bold|Italic|Oblique", m.group()):
            base, face = base[:m.start()], m.group()
    base = re.sub(r"(PSMT|PS|MT)$", "", base.lstrip(".")) or base
    if " " not in base:
        base = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base)
    return base, bool(re.search(r"bold|black|heavy", face, re.I)), bool(re.search(r"italic|oblique|\bit$", face, re.I))


def color(m):
    """A color message as "#rrggbb", or None when missing or invisible."""
    if not m.f:
        return None
    if m.float(6, 1.0) < 0.02:
        return None
    model = m.int(1)
    if model == 3:
        r = g = b = m.float(11, 0.0)
    elif model == 2:
        c, y, k = m.float(7, 0.0), m.float(9, 0.0), m.float(10, 0.0)
        mg = m.float(8, 0.0)
        r, g, b = (1 - c) * (1 - k), (1 - mg) * (1 - k), (1 - y) * (1 - k)
    else:
        r, g, b = m.float(3, 0.0), m.float(4, 0.0), m.float(5, 0.0)
    return "#%02x%02x%02x" % tuple(max(0, min(255, round(v * 255))) for v in (r, g, b))


def numeral(n, kind):
    """The label of item n in one of the app's numbering styles."""
    family, wrap = divmod(kind, 3) if kind < 15 else (0, 0)
    if family in (1, 2) and 0 < n < 4000:
        s = ""
        v = n
        for val, sym in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                         (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
            while v >= val:
                s += sym
                v -= val
        s = s if family == 1 else s.lower()
    elif family in (3, 4) and n > 0:
        s = ""
        v = n
        while v:
            v, r = divmod(v - 1, 26)
            s = chr(65 + r) + s
        s = s if family == 3 else s.lower()
    else:
        s = str(n)
    return ("%s.", "(%s)", "%s)")[wrap] % s


class TextReader:
    def __init__(self, objects, doc, drawable):
        """drawable(id) gives the block (or list of blocks) for something anchored in text."""
        self.o, self.doc, self.drawable = objects, doc, drawable
        self._char, self._para, self._list, self._busy = {}, {}, {}, set()

    # ---------------------------------------------------------------- styles
    def chain(self, i):
        out, seen = [], set()
        while i and i not in seen and len(out) < 40:
            seen.add(i)
            m = self.o.get(i)
            out.append(m)
            i = m.msg(1).ref(3)
        return out

    def char_props(self, m):
        """Only what this property message sets."""
        p = {}
        for n, name in ((1, "bold"), (2, "italic"), (11, "underline"), (12, "strike")):
            if m.has(n):
                p[name] = bool(m.int(n))
        if m.float(3):
            p["size"] = round(m.float(3), 2)
        if m.str(5):
            fam, b, i = split_font(m.str(5))
            p["font"] = fam
            p["font_bold"], p["font_italic"] = b, i
        if m.has(7):
            p["color"] = color(m.msg(7))
        if m.has(10):
            p["sup"] = {1: "super", 2: "sub"}.get(m.int(10))
        if m.has(13):
            p["caps"] = {1: "caps", 2: "small"}.get(m.int(13))
        if m.has(26) and not m.int(25):
            p["back"] = color(m.msg(26))
        return p

    @staticmethod
    def over(base, new):
        """Lay one level of properties over another. "Not bold" in an older level beats a bold typeface picked later,
        unless that later level says bold too: that is how Apple's own apps draw it."""
        if new.get("font_bold") and "bold" not in new and base.get("bold") is False:
            new = dict(new, font_bold=False)
        base.update(new)

    def char_style(self, i):
        if i not in self._char:
            p = {}
            for m in reversed(self.chain(i)):
                self.over(p, self.char_props(m.msg(11)))
            self._char[i] = p
        return self._char[i]

    def para_style(self, i):
        """(character props, paragraph props, style name, heading level)."""
        if i not in self._para:
            chars, para, name, ident, outline = {}, {}, "", "", 0
            ch = self.chain(i)
            for m in reversed(ch):
                self.over(chars, self.char_props(m.msg(11)))
                pp = m.msg(12)
                if pp.has(1):
                    para["align"] = ALIGN.get(pp.int(1), "")
                for n, key in ((7, "first"), (11, "left"), (19, "right"), (20, "after"), (21, "before")):
                    if pp.has(n):
                        para[key] = round(pp.float(n, 0.0), 2)
                if pp.has(13):
                    ls = pp.msg(13)
                    para["line"] = (ls.int(1), round(ls.float(2, 1.0), 2))
                if pp.has(14):
                    para["new_page"] = bool(pp.int(14))
                if pp.has(6) and not pp.int(5):
                    para["fill"] = color(pp.msg(6))
                if pp.has(27):
                    outline = pp.int(27)
            for m in ch:
                name = name or m.msg(1).str(1)
                ident = ident or m.msg(1).str(2)
            self._para[i] = chars, para, name, heading_level(name, outline)
        return self._para[i]

    def list_style(self, i):
        if i not in self._list:
            got = {}
            for m in reversed(self.chain(i)):
                for n, key in ((11, "kinds"), (15, "numbers")):
                    if m.has(n):
                        got[key] = m.ints(n)
                if m.has(16):
                    got["labels"] = m.strs(16)
                if m.has(25):
                    got["tiered"] = m.ints(25)
            self._list[i] = got
        return self._list[i]

    # ---------------------------------------------------------------- text
    def storage(self, i, depth=0):
        """The blocks of one text storage."""
        if not i or i in self._busy or depth > 8:
            return []
        self._busy.add(i)
        try:
            return self._storage(self.o.get(i), depth)
        finally:
            self._busy.discard(i)

    def _runs(self, m, field):
        return [(e.int(1), e.ref(2)) for e in m.msg(field).msgs(1)]

    def _storage(self, m, depth):
        text = "".join(m.strs(3))
        if any(ord(c) > 0xFFFF for c in text):  # positions count UTF-16 units: use a string where one unit is one place
            text = "".join(c if ord(c) <= 0xFFFF else c + "\ue000" for c in text)
            fix = True
        else:
            fix = False
        size = len(text)
        paras = _Steps(self._runs(m, 5), carry=True)
        lists = _Steps(self._runs(m, 7), carry=True)
        levels = _Steps([(e.int(1), e.int(2)) for e in m.msg(6).msgs(1)])
        starts = {e.int(1): e.int(2) for e in m.msg(14).msgs(1)}
        chars, fields = _Steps(self._runs(m, 8)), _Steps(self._runs(m, 11))
        anchors = {p: r for p, r in self._runs(m, 9) + self._runs(m, 16) if r}
        deleted = _Steps(self._runs(m, 22))
        if deleted.values_used():
            self.doc.warn("it has tracked changes: text marked as deleted is left out, inserted text is kept")
        cuts = sorted({p for s in (chars, fields, deleted) for p in s.places} | set(anchors) | {p + 1 for p in anchors})
        blocks, counters = [], {}
        pos = k = 0
        while pos < size or (pos == size == 0):
            end = text.find("\n", pos)
            end = size if end < 0 else end
            if size == 0:
                break
            style = paras.at(pos)
            base, pprops, name, heading = self.para_style(style) if style else ({}, {}, "", 0)
            runs, after = [], []
            while k < len(cuts) and cuts[k] <= pos:
                k += 1
            p, j = pos, k
            while p < end:
                q = min(end, cuts[j]) if j < len(cuts) else end
                j += 1
                if q <= p:
                    continue
                if not deleted.at(p):
                    self._piece(text[p:q], p, base, chars.at(p), fields.at(p), anchors, runs, after, fix, depth)
                p = q
            bullet = self._bullet(lists.at(pos), levels.at(pos) or 0, starts.get(pos, 0), counters, runs)
            self._emit(blocks, runs, after, pprops, heading, name, bullet)
            pos = end + 1
        while blocks and isinstance(blocks[-1], Para) and not blocks[-1].runs:
            blocks.pop()
        return blocks

    def _piece(self, s, at, base, char_id, field_id, anchors, runs, after, fix, depth):
        props = dict(base)
        if char_id:
            self.over(props, self.char_style(char_id))
        if props.pop("font_bold", False):
            props.setdefault("bold", True)
            props["bold"] = True
        if props.pop("font_italic", False):
            props["italic"] = True
        props = {k: v for k, v in props.items() if v}
        if field_id:
            f = self.o.get(field_id)
            if f.type in (2032, 2039) and f.str(2):
                props["link"] = f.str(2)
        ref = anchors.get(at)
        if ref and s[0] in "\ufffc\x0e":
            self._anchor(self.o.get(ref), props, runs, after, depth)
            s = s[1:]
        s = s.replace("\ufffc", "").replace("\x0e", "")
        if fix:
            s = s.replace("\ue000", "")
        for part in re.split("([\x04\x05\x0c])", s):
            if part and part in "\x04\x05\x0c":
                runs.append(Break({"\x04": "section", "\x05": "page"}.get(part, "column")))
            elif part:
                part = re.sub("[\x00-\x08\x0e-\x1f]", "", part.replace("\u2028", "\v").replace("\u2029", "\v"))
                if part:
                    runs.append(Run(part, props))

    def _anchor(self, a, props, runs, after, depth):
        if a.type == 2008 or (a.has(2) and self.o.type(a.ref(2)) in (2001, 2005) and a.type != 2003):  # footnote
            note = self.storage(a.ref(2), depth + 1)
            for b in note[:1]:
                if isinstance(b, Para) and b.runs and isinstance(b.runs[0], Run):
                    b.runs[0].text = b.runs[0].text.lstrip()
            runs.append(Run("", props, note=note))
        elif a.type in (2043, 22):
            sup = a.msg(1)
            runs.append(Run(a.str(3), props, field="pages" if sup.int(2) == 1 else "page"))
        elif a.type == 2003 or a.type == 2241:
            got = self.drawable((a if a.type == 2003 else a.msg(1)).ref(1))
            for b in got if isinstance(got, list) else [got] if got else []:
                if isinstance(b, Picture):
                    runs.append(Run("", props, picture=b))
                else:
                    after.append(b)

    def _bullet(self, list_id, level, start, counters, runs):
        got = self.list_style(list_id) if list_id else {}
        kinds = got.get("kinds") or [0]
        kind = kinds[min(level, len(kinds) - 1)]
        if not kind or not any(isinstance(r, Run) and (r.text.strip() or r.picture) for r in runs):
            if not kind:
                counters.clear()
            return None
        for deeper in [d for d in counters if d > level]:
            del counters[deeper]
        if kind == 3:
            counters[level] = start if start else counters.get(level, 0) + 1
            nums = got.get("numbers") or [0]
            label = numeral(counters[level], nums[min(level, len(nums) - 1)])
            tiers = got.get("tiered") or [0]
            if tiers[min(level, len(tiers) - 1)] and level:
                label = ".".join(str(counters.get(d, 1)) for d in range(level + 1)) + "."
            return level, label, "number"
        labels = got.get("labels") or ["\u2022"]
        return level, (labels[min(level, len(labels) - 1)] if kind == 2 else "\u2022") or "\u2022", "bullet"

    @staticmethod
    def _emit(blocks, runs, after, pprops, heading, name, bullet):
        part, made = [], False
        if pprops.get("new_page") and blocks and not isinstance(blocks[-1], Break):
            blocks.append(Break("page"))
        for r in runs:
            if isinstance(r, Break):
                if part:
                    blocks.append(Para(part, pprops, heading, name, bullet))
                    bullet = None
                blocks.append(r)
                part, made = [], True
            else:
                part.append(r)
        if part or not (made or after):
            blocks.append(Para(part, pprops, heading, name, bullet))
        blocks.extend(after)


class _Steps:
    """A value for each stretch of text: entry i holds from its position to the next entry."""

    def __init__(self, entries, carry=False):
        self.places, self.vals = [], []
        last = None
        for p, v in sorted(entries, key=lambda e: e[0]):
            if carry and v is None:
                v = last
            last = v
            self.places.append(p)
            self.vals.append(v)
        self.k = 0

    def values_used(self):
        return any(self.vals)

    def at(self, pos):
        k = self.k
        if k < len(self.places) and self.places[k] > pos:
            k = 0
        while k + 1 < len(self.places) and self.places[k + 1] <= pos:
            k += 1
        self.k = k
        return self.vals[k] if self.places and self.places[k] <= pos else None


def heading_level(name, outline=0):
    if name:
        if _SUB.match(name):
            return "subtitle"
        m = _HEAD.match(name)
        if m:
            return min(int(m.group(1) or 1), 6) or 1
        if _TITLE.match(name):
            return "title"
    return outline if 1 <= outline <= 5 else 0


def plain(blocks):
    """The words of some blocks, one line per paragraph."""
    out = []
    for b in blocks:
        if isinstance(b, Para):
            out.append((b.bullet[1] + " " if b.bullet else "") + b.text.replace("\v", "\n"))
        elif isinstance(b, Shape):
            out.append(plain(b.blocks))
        elif isinstance(b, Table):
            rows, cols = b.used()
            for r in range(rows):
                out.append("\t".join(b.cells[r, c].text.replace("\n", " ") if (r, c) in b.cells else "" for c in range(cols)))
    return "\n".join(out)


__all__ = ["TextReader", "color", "plain", "split_font", "numeral", "heading_level", "EMPTY", "Msg"]
