"""Open Apple Pages, Numbers and Keynote packages (2013 to today) and give access to the objects inside.

A document is a zip file or a folder. Its Index holds .iwa parts: Snappy-compressed streams of protobuf messages, each with
a number that other messages point to. Format facts come from the MIT-licensed projects named in NOTICE.md.
Standard library only; nothing is written.
"""
import io
import os
import struct
import zipfile

MAX_PART = 1 << 30


class IworkError(Exception):
    """The file can't be read; the message says why in plain words."""


# ------------------------------------------------------------------------------------------------ container

class Package:
    """The files of a document: names relative to its top folder, whatever way it was stored."""

    def __init__(self, path=None, data=None):
        self.zips, self.files = [], {}
        if path is not None and os.path.isdir(path):
            for root, _dirs, names in os.walk(path):
                for n in names:
                    full = os.path.join(root, n)
                    self.files[os.path.relpath(full, path).replace(os.sep, "/")] = ("disk", full)
        else:
            if data is None:
                with open(path, "rb") as fh:
                    data = fh.read()
            self._add_zip(data, "")
        self._strip_top_folder()
        nested = next((n for n in self.files if n == "Index.zip"), None)
        if nested:
            self._add_zip(self.read(nested), "")
            for n in [n for n in self.files if n.endswith(".iwa") and not n.startswith("Index/")]:
                self.files.setdefault("Index/" + n, self.files[n])

    def _add_zip(self, data, prefix):
        if not data:
            raise IworkError("it is empty (0 bytes); if it's in iCloud, download it first")
        if not data.startswith(b"PK"):
            raise IworkError(_not_zip(data))
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
            infos = z.infolist()
        except (zipfile.BadZipFile, ValueError, struct.error, NotImplementedError, EOFError, OSError):
            raise IworkError("it is damaged or cut short (the zip inside it can't be read)") from None
        self.zips.append(z)
        for i in infos:
            if not i.is_dir() and "__MACOSX/" not in i.filename:
                self.files[prefix + i.filename] = (z, i)

    def _strip_top_folder(self):
        def is_root(n):
            return n in ("Index.zip", "index.xml", "index.xml.gz", "index.apxl", "index.apxl.gz", ".iwph") or \
                n.startswith("Index/")
        if any(is_root(n) for n in self.files):
            return
        tops = {n.split("/", 1)[0] for n in self.files if "/" in n and is_root(n.split("/", 1)[1])}
        for top in sorted(tops)[:1]:
            self.files = {n[len(top) + 1:]: v for n, v in self.files.items() if n.startswith(top + "/")}

    def __contains__(self, name):
        return name in self.files

    def size(self, name):
        kind, ref = self.files[name]
        return os.path.getsize(ref) if kind == "disk" else ref.file_size

    def read(self, name):
        kind, ref = self.files[name]
        if self.size(name) > MAX_PART:
            raise IworkError("one part of it is over 1 GB, which this reader refuses")
        try:
            if kind == "disk":
                with open(ref, "rb") as fh:
                    return fh.read()
            return kind.read(ref)
        except RuntimeError:
            raise IworkError("it is protected with a password; open it in the Apple app and save a copy without one"
                             ) from None
        except (zipfile.BadZipFile, OSError, EOFError, NotImplementedError, ValueError) as e:
            raise IworkError("one part of it is damaged (%s)" % name) from e
        except Exception as e:  # zlib.error has no common base worth importing for
            raise IworkError("one part of it is damaged (%s)" % name) from e


def _not_zip(data):
    head = data[:512].lstrip().lower()
    if head.startswith(b"%pdf"):
        return "it is a PDF with the wrong name, so it opens in any PDF reader"
    if head.startswith((b"<!doctype", b"<html")):
        return "it is a web page, not the document (the download probably saved a sign-in or preview page)"
    if data.startswith(b"\xd0\xcf\x11\xe0"):
        return "it is an old Word, Excel or PowerPoint file with the wrong name"
    if data.startswith(b"-----BEGIN") or b"PRIVATE KEY" in data[:200]:
        return "it is a security key or certificate that happens to end in .key, not a Keynote file"
    if data.startswith(b"bplist"):
        return "it is a settings file (property list), not a document; iCloud placeholders look like this, so download the file first"
    if data[:4000].strip(b"\0") == b"":
        return "it holds only empty bytes (a failed copy or download)"
    return "it isn't a Pages, Numbers or Keynote file"


# ------------------------------------------------------------------------------------------------ Snappy

def snappy(src):
    """Decompress one raw Snappy block."""
    pos = shift = size = 0
    while True:
        b = src[pos]
        pos += 1
        size |= (b & 0x7F) << shift
        shift += 7
        if b < 0x80:
            break
        if shift > 35:
            raise ValueError("bad length")
    out = bytearray()
    end = len(src)
    while pos < end:
        tag = src[pos]
        pos += 1
        kind = tag & 3
        if kind == 0:
            n = tag >> 2
            if n >= 60:
                k = n - 59
                n = int.from_bytes(src[pos:pos + k], "little")
                pos += k
            n += 1
            if pos + n > end:
                raise ValueError("cut short")
            out += src[pos:pos + n]
            pos += n
            continue
        if kind == 1:
            n = ((tag >> 2) & 7) + 4
            off = (tag >> 5) << 8 | src[pos]
            pos += 1
        elif kind == 2:
            n = (tag >> 2) + 1
            off = src[pos] | src[pos + 1] << 8
            pos += 2
        else:
            n = (tag >> 2) + 1
            off = int.from_bytes(src[pos:pos + 4], "little")
            pos += 4
        start = len(out) - off
        if off == 0 or start < 0:
            raise ValueError("bad reference")
        if off >= n:
            out += out[start:start + n]
        else:
            out += (bytes(out[start:]) * (n // off + 1))[:n]
    if len(out) != size:
        raise ValueError("wrong length")
    return bytes(out)


def unpack_part(data):
    """The message stream of one .iwa part."""
    out, pos = [], 0
    while pos + 4 <= len(data):
        if data[pos] != 0:
            raise ValueError("unknown compression")
        n = int.from_bytes(data[pos + 1:pos + 4], "little")
        chunk = data[pos + 4:pos + 4 + n]
        try:
            out.append(snappy(chunk))
        except (ValueError, IndexError):
            if len(chunk) < n:
                raise ValueError("cut short") from None
            out.append(chunk)  # some writers store a chunk uncompressed
        pos += 4 + n
    return b"".join(out)


# ------------------------------------------------------------------------------------------------ protobuf

def _varint(b, pos):
    r = shift = 0
    while True:
        x = b[pos]
        pos += 1
        r |= (x & 0x7F) << shift
        if x < 0x80:
            return r, pos
        shift += 7
        if shift > 70:
            raise ValueError("bad number")


class Msg:
    """One protobuf message, read by field number. Missing fields give None, "" or an empty list."""
    __slots__ = ("f", "type", "id")

    def __init__(self, data, type_=None, id_=None):
        self.type, self.id = type_, id_
        f = self.f = {}
        pos, end = 0, len(data)
        while pos < end:
            key, pos = _varint(data, pos)
            wire = key & 7
            if wire == 0:
                v, pos = _varint(data, pos)
            elif wire == 2:
                n, pos = _varint(data, pos)
                if pos + n > end:
                    raise ValueError("cut short")
                v = data[pos:pos + n]
                pos += n
            elif wire == 5:
                v = data[pos:pos + 4]
                pos += 4
            elif wire == 1:
                v = data[pos:pos + 8]
                pos += 8
            else:
                raise ValueError("bad field")
            f.setdefault(key >> 3, []).append(v)

    def has(self, n):
        return n in self.f

    def int(self, n, default=0):
        v = self.f.get(n)
        return v[-1] if v and isinstance(v[-1], int) else default

    def sint(self, n, default=0):
        v = self.int(n, None)
        return default if v is None else v - (1 << 64) if v >> 63 else v

    def ints(self, n):
        """A repeated number, packed or not."""
        out = []
        for v in self.f.get(n, ()):
            if isinstance(v, int):
                out.append(v)
            else:
                pos = 0
                while pos < len(v):
                    x, pos = _varint(v, pos)
                    out.append(x)
        return out

    def float(self, n, default=None):
        v = self.f.get(n)
        if not v or isinstance(v[-1], int):
            return default
        if len(v[-1]) == 4:
            r = struct.unpack("<f", v[-1])[0]
        elif len(v[-1]) == 8:
            r = struct.unpack("<d", v[-1])[0]
        else:
            return default
        return r if r == r and abs(r) != float("inf") else default

    def bytes(self, n):
        v = self.f.get(n)
        return v[-1] if v and not isinstance(v[-1], int) else b""

    def str(self, n, default=""):
        v = self.f.get(n)
        return v[-1].decode("utf-8", "replace") if v and not isinstance(v[-1], int) else default

    def strs(self, n):
        return [v.decode("utf-8", "replace") for v in self.f.get(n, ()) if not isinstance(v, int)]

    def msg(self, n):
        """The nested message (empty when missing), so lookups can be chained."""
        return Msg(self.bytes(n))

    def msgs(self, n):
        return [Msg(v) for v in self.f.get(n, ()) if not isinstance(v, int)]

    def ref(self, n):
        """The number of the object this field points to, or None."""
        return Msg(self.bytes(n)).int(1, None) if n in self.f else None

    def refs(self, n):
        return [m.int(1) for m in self.msgs(n)]

    def point(self, n):
        m = self.msg(n)
        return m.float(1, 0.0), m.float(2, 0.0)


EMPTY = Msg(b"")


# ------------------------------------------------------------------------------------------------ objects

class Objects:
    """Every object of a modern document, by number."""

    def __init__(self, package):
        self.package = package
        self.raw, self.cache, self.bad_parts = {}, {}, []
        names = sorted(n for n in package.files if n.startswith("Index/") and n.endswith(".iwa"))
        if not names:
            raise IworkError("it has no document inside (the package is incomplete)")
        for n in names:
            try:
                self._scan(unpack_part(package.read(n)))
            except (ValueError, IndexError, IworkError):
                if "OperationStorage" not in n:  # collaboration history: other compression, no content
                    self.bad_parts.append(n)
        self.data_names = {}
        for i, (t, _raw) in list(self.raw.items()):
            if t == 11006:
                for d in self.get(i).msgs(4):
                    self.data_names[d.int(1)] = (d.str(4) or d.str(3), d.str(3) or d.str(4))

    def _scan(self, b):
        pos, end = 0, len(b)
        while pos < end:
            n, pos = _varint(b, pos)
            info = Msg(b[pos:pos + n])
            pos += n
            for k, mi in enumerate(info.msgs(2)):
                size = mi.int(3)
                if k == 0:  # later ones are patches for other app versions
                    self.raw[info.int(1)] = (mi.int(1), b[pos:pos + size])
                pos += size

    def get(self, i):
        """The object as a Msg (empty when it doesn't exist or is damaged)."""
        if i not in self.cache:
            t, raw = self.raw.get(i, (None, b""))
            try:
                self.cache[i] = Msg(raw, t, i)
            except (ValueError, IndexError):
                self.cache[i] = Msg(b"", t, i)
        return self.cache[i]

    def type(self, i):
        return self.raw.get(i, (None, b""))[0]

    def of_type(self, *types):
        return [i for i, (t, _r) in self.raw.items() if t in types]

    def media(self, data_id):
        """(package path, original file name) of a picture, movie or sound, or (None, name)."""
        stored, nice = self.data_names.get(data_id, ("", ""))
        path = "Data/" + stored
        return (path if stored and path in self.package else None), nice or stored
