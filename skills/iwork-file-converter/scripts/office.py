"""Pieces that Word, Excel and PowerPoint files share."""
import re
import zipfile
from xml.sax.saxutils import escape

EMU = 12700  # per point
DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
TYPES = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp", "tiff": "image/tiff",
         "rels": "application/vnd.openxmlformats-package.relationships+xml", "xml": "application/xml",
         "vml": "application/vnd.openxmlformats-officedocument.vmlDrawing"}
_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
SAFE_LINK = re.compile(r"^(https?|mailto|tel|ftp):[^\s]", re.I)


def esc(s):
    return escape(_BAD.sub("", str(s)), {'"': "&quot;"})


def hexed(c, default="000000"):
    """"#aabbcc" as "AABBCC"."""
    return c.lstrip("#").upper() if c else default


def emu(points):
    return int(round(min(max(points, -50000.0), 50000.0) * EMU))


def ext(kind):
    return {"jpg": "jpeg", "tif": "tiff"}.get(kind, kind)


class Rels:
    """The relationships of one part of the file."""

    def __init__(self):
        self.items, self.seen = [], {}

    def add(self, kind, target, external=False):
        key = (kind, target)
        if key not in self.seen:
            self.seen[key] = "rId%d" % (len(self.items) + 1)
            self.items.append((self.seen[key], kind if "://" in kind else "%s/%s" % (DOC, kind), target, external))
        return self.seen[key]

    def link(self, url):
        """The id of a web link, or None when it isn't one a document should carry."""
        return self.add("hyperlink", url, True) if url and SAFE_LINK.match(url) else None

    def xml(self):
        return HEAD + '<Relationships xmlns="%srelationships">%s</Relationships>' % (PKG, "".join(
            '<Relationship Id="%s" Type="%s" Target="%s"%s/>' % (i, k, esc(t), ' TargetMode="External"' if x else "")
            for i, k, t, x in self.items))


class Office:
    """A zip of parts with their content types."""

    def __init__(self, path):
        self.z = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
        self.types, self.media = [], {}

    def part(self, name, xml, kind=None):
        self.z.writestr(name, xml if xml.startswith("<?xml") or not name.endswith("xml") else HEAD + xml)
        if kind:
            self.types.append((name, kind))

    def picture(self, folder, key, data, kind):
        """Store a picture once; its file name inside folder/media."""
        if key not in self.media:
            self.media[key] = "image%d.%s" % (len(self.media) + 1, ext(kind))
            self.z.writestr("%s/media/%s" % (folder, self.media[key]), data)
        return self.media[key]

    def close(self, main, title):
        """Write the parts every file needs. main: path of the main part."""
        self.part("docProps/core.xml", '<cp:coreProperties xmlns:cp="%smetadata/core-properties" xmlns:dc="http://purl.org/dc/'
                  'elements/1.1/"><dc:title>%s</dc:title></cp:coreProperties>' % (PKG, esc(title)),
                  "application/vnd.openxmlformats-package.core-properties+xml")
        rels = Rels()
        rels.add("officeDocument", main)
        rels.add(PKG + "relationships/metadata/core-properties", "docProps/core.xml")
        self.part("_rels/.rels", rels.xml())
        self.part("[Content_Types].xml", '<Types xmlns="%scontent-types">%s%s</Types>' % (
            PKG, "".join('<Default Extension="%s" ContentType="%s"/>' % kv for kv in TYPES.items()),
            "".join('<Override PartName="/%s" ContentType="%s"/>' % kv for kv in self.types)))
        self.z.close()


def geometry(form, path, w, h):
    """DrawingML geometry of a shape."""
    if form == "path" and path:
        w, h = max(emu(w), 1), max(emu(h), 1)
        out = []
        for c, pts in path:
            p = "".join('<a:pt x="%d" y="%d"/>' % (x * w, y * h) for x, y in pts)
            tag = {"M": "moveTo", "L": "lnTo", "C": "cubicBezTo", "Q": "quadBezTo"}.get(c)
            out.append("<a:%s>%s</a:%s>" % (tag, p, tag) if tag else "<a:close/>")
        return ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
                '<a:path w="%d" h="%d">%s</a:path></a:pathLst></a:custGeom>' % (w, h, "".join(out)))
    if form == "line" and path and len(path) == 2:
        (x0, y0), (x1, y1) = path[0][1][0], path[1][1][0]
        return '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="%d" ' \
            'h="%d"><a:moveTo><a:pt x="%d" y="%d"/></a:moveTo><a:lnTo><a:pt x="%d" y="%d"/></a:lnTo></a:path></a:pathLst>' \
            '</a:custGeom>' % ((max(emu(w), 1), max(emu(h), 1)) + tuple(int(v) for v in (
                x0 * max(emu(w), 1), y0 * max(emu(h), 1), x1 * max(emu(w), 1), y1 * max(emu(h), 1))))
    return '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>' % {"round": "roundRect", "ellipse": "ellipse", "line": "line"}.get(form, "rect")


def shade(gradient, alpha=""):
    angle, stops = gradient
    return '<a:gradFill><a:gsLst>%s</a:gsLst><a:lin ang="%d" scaled="0"/></a:gradFill>' % ("".join(
        '<a:gs pos="%d"><a:srgbClr val="%s">%s</a:srgbClr></a:gs>' % (at * 100000, hexed(c), alpha) for c, at in stops), angle * 60000)


def paint(shape, picture_id=None):
    """Fill and outline of a shape."""
    alpha = '<a:alpha val="%d"/>' % (shape.opacity * 100000) if shape.opacity < 0.995 else ""
    if picture_id:
        fill = '<a:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>' % picture_id
    elif shape.gradient and shape.form != "line":
        fill = shade(shape.gradient, alpha)
    elif shape.fill and shape.form != "line":
        fill = '<a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill>' % (hexed(shape.fill), alpha)
    else:
        fill = "<a:noFill/>"
    line = '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill></a:ln>' % (
        emu(shape.stroke_w), hexed(shape.stroke), alpha) if shape.stroke else "<a:ln><a:noFill/></a:ln>"
    return fill + line


def crop_xml(crop, tag="a:srcRect"):
    if not crop:
        return ""
    return '<%s l="%d" t="%d" r="%d" b="%d"/>' % ((tag,) + tuple(int(v * 100000) for v in crop))
