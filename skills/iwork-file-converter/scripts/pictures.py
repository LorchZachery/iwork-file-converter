"""Pictures of a document: plain file names for them, and a version that Word, Excel, PowerPoint or a browser can show."""
import os
import re
import struct

from iwa import IworkError

MIME = {"png": "image/png", "jpg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp", "webp": "image/webp",
        "svg": "image/svg+xml", "tif": "image/tiff", "pdf": "application/pdf", "heic": "image/heic"}
WEB = ("png", "jpg", "gif", "svg", "webp", "bmp")
OFFICE = ("png", "jpg", "gif", "bmp", "tif")


def kind(data):
    """File type from the first bytes: names inside documents are often wrong."""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:3] == b"\xff\xd8\xff":
        return "jpg"
    if data[:4] == b"GIF8":
        return "gif"
    if data[:2] == b"BM":
        return "bmp"
    if data[:4] in (b"II*\0", b"MM\0*"):
        return "tif"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "webp"
    if data[:5] == b"%PDF-":
        return "pdf"
    if data[4:8] == b"ftyp" and data[8:12] in (b"heic", b"heix", b"mif1", b"msf1", b"hevc"):
        return "heic"
    if b"<svg" in data[:1000]:
        return "svg"
    return ""


class Pictures:
    """names: {path in the package: file name to save it as}."""

    def __init__(self, doc):
        self.doc, self.p = doc, doc.package
        self.names, used = {}, set()
        self._shown = {}
        for pic in doc.pictures():
            for path, nice in ((pic.path, pic.name), (pic.movie, pic.name)):
                if path and path in self.p and path not in self.names:
                    self.names[path] = self._name(path, nice if path != pic.path or not pic.movie else "", used)

    def _name(self, path, nice, used):
        ext = os.path.splitext(path)[1].lower().lstrip(".")
        base = os.path.splitext(os.path.basename(nice or path))[0]
        base = re.sub(r"[^\w .()&,+-]", "_", base).strip(" .") or "picture"
        name, n = "%s.%s" % (base[:80], ext or "bin"), 2
        while name.lower() in used:
            name, n = "%s (%d).%s" % (base[:80], n, ext or "bin"), n + 1
        used.add(name.lower())
        return name

    def _read(self, path):
        """A damaged picture counts as a missing one, so it can't take the whole document with it."""
        try:
            return self.p.read(path)
        except IworkError:
            self.doc.warn("the picture %s is damaged" % self.names.get(path, os.path.basename(path)))
            return b""

    def shown(self, path, kinds):
        """(bytes, type, path) of the picture in one of these types, or its stored smaller copy, or (None, type, path)."""
        key = (path, kinds)
        if key not in self._shown:
            data = self._read(path)
            got = kind(data)
            if got not in kinds:
                stem = re.escape(re.sub(r"-\d+$", "", os.path.splitext(path)[0]))
                other = next((n for n in sorted(self.p.files) if re.match(stem + r"-small(-\d+)?\.\w+$", n)), None)
                small = self._read(other) if other else b""
                data, got, path = (small, kind(small), other) if kind(small) in kinds else (None, got, path)
            self._shown[key] = data, got, path
        return self._shown[key]


def pixels(data):
    """(width, height) of a PNG, JPEG, GIF or BMP, or None."""
    k = kind(data)
    try:
        if k == "png":
            return struct.unpack(">II", data[16:24])
        if k == "gif":
            return struct.unpack("<HH", data[6:10])
        if k == "bmp":
            w, h = struct.unpack("<ii", data[18:26])
            return abs(w), abs(h)
        if k == "jpg":
            at = 2
            while at < len(data) - 9:
                if data[at] != 0xFF:
                    at += 1
                    continue
                m = data[at + 1]
                if 0xC0 <= m <= 0xCF and m not in (0xC4, 0xC8, 0xCC):
                    h, w = struct.unpack(">HH", data[at + 5:at + 9])
                    return w, h
                at += 2 if m in (0xFF, 0x01) or 0xD0 <= m <= 0xD9 else 2 + struct.unpack(">H", data[at + 2:at + 4])[0]
    except struct.error:
        pass
    return None
