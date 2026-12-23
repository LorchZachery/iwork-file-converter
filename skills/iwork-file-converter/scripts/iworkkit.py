"""Shared helpers for the scripts: finding Pages, Numbers and Keynote files in folders and zips, loading them safely,
and finding LibreOffice or a Chromium browser for PDFs."""
import io
import os
import pathlib
import shutil
import struct
import subprocess
import sys
import tempfile
import zipfile
import zlib

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import docread  # noqa: E402
from iwa import IworkError  # noqa: E402

EXTS = (".pages", ".numbers", ".key")
MAX_FILE = 4 * 1024 ** 3
ROOTS = ("Index.zip", "index.xml", "index.xml.gz", "index.apxl", "index.apxl.gz", "Index/Document.iwa", ".iwph")


class InputError(Exception):
    """Bad input; the message says why in plain words."""


class Source:
    """One document: a file, a package folder, or something inside a zip."""

    def __init__(self, label, path=None, data=None):
        self.label, self.path, self.data = label, path, data

    def load(self):
        if self.data:
            return docread.load(data=self.data(), name=self.label)
        if os.path.isfile(self.path) and os.path.getsize(self.path) > MAX_FILE:
            raise IworkError("it is over 4 GB, which this reader refuses")
        return docread.load(self.path, name=self.label)


def _is_name(name):
    return name.lower().endswith(EXTS)


def _not_a_deck(path):
    """.key is also the ending of security keys, which are none of our business."""
    if not path.lower().endswith(".key") or os.path.isdir(path):
        return False
    try:
        with open(path, "rb") as fh:
            return fh.read(2) != b"PK"
    except OSError:
        return False


def collect(inputs, recursive=True):
    """Expand paths (documents, folders, .zip files) into Sources. Returns (sources, skipped notes)."""
    out, notes = [], []
    for raw in inputs:
        path = os.path.expanduser(raw)
        if not os.path.exists(path):
            raise InputError("%s doesn't exist (check the path; wrap it in quotes if it has spaces)" % raw)
        name = os.path.basename(os.path.abspath(path))
        if os.path.isdir(path) and not _is_name(name):
            got = _folder(path, recursive, notes)
            if not got:
                notes.append("no .pages, .numbers or .key files in %s" % raw)
            out += got
        elif name.lower().endswith(".zip"):
            got = _zip(path, notes)
            if not got:
                notes.append("no Pages, Numbers or Keynote files inside %s" % raw)
            out += got
        else:
            out.append(Source(name, path))
    return out, notes


def _folder(path, recursive, notes):
    out, waiting = [], 0
    for root, dirs, files in os.walk(path):
        for d in sorted(dirs):  # older documents are folders that a Mac shows as one file
            if _is_name(d):
                out.append(Source(os.path.relpath(os.path.join(root, d), path), os.path.join(root, d)))
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and not _is_name(d)) if recursive else []
        for f in sorted(files):
            full = os.path.join(root, f)
            if f.startswith("."):
                waiting += f.lower().endswith(tuple(e + ".icloud" for e in EXTS))
            elif _is_name(f) and not _not_a_deck(full):
                out.append(Source(os.path.relpath(full, path), full))
            elif f.lower().endswith(".zip"):
                out += _zip(full, notes)
    if waiting:
        notes.append("%d file%s in %s %s still in iCloud; download first (in Finder, right-click, Download Now)" % (
            waiting, "" if waiting == 1 else "s", path, "is" if waiting == 1 else "are"))
    return sorted(out, key=lambda s: s.label.lower())


def _zip(path, notes):
    try:
        z = zipfile.ZipFile(path)
        infos = [i for i in z.infolist() if not i.is_dir() and "__MACOSX/" not in i.filename]
    except (zipfile.BadZipFile, OSError, ValueError):
        notes.append("%s is not a readable zip file" % os.path.basename(path))
        return []
    name = os.path.basename(path)
    if any(i.filename in ROOTS for i in infos):  # the document itself, renamed to .zip
        return [Source(name[:-4], path)]
    out, folders = [], {}
    for i in infos:
        parts = i.filename.split("/")
        at = next((n for n, p in enumerate(parts[:-1]) if _is_name(p)), None)
        if at is not None:
            folders.setdefault("/".join(parts[:at + 1]), []).append(i)
        elif _is_name(parts[-1]) and not parts[-1].startswith("."):
            if i.file_size > MAX_FILE:
                notes.append("%s in %s is over 4 GB; skipped" % (i.filename, name))
                continue
            if i.filename.lower().endswith(".key"):
                try:
                    with z.open(i) as fh:
                        if fh.read(2) != b"PK":
                            continue
                except (RuntimeError, zipfile.BadZipFile, NotImplementedError, OSError, EOFError, zlib.error):
                    pass  # let reading it say what's wrong
            out.append(Source("%s/%s" % (name, i.filename), data=lambda z=z, i=i: z.read(i)))
        elif parts[-1].lower().endswith(".zip"):
            notes.append("%s inside %s is a zip in a zip; unzip it and pass it again" % (i.filename, name))
    for top, members in folders.items():
        out.append(Source("%s/%s" % (name, top), data=lambda z=z, top=top, m=members: _repack(z, top, m)))
    return out


def _repack(z, top, members):
    """A package folder inside a zip as a zip of its own."""
    if sum(i.file_size for i in members) > MAX_FILE:
        raise IworkError("it is over 4 GB, which this reader refuses")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as out:
        for i in members:
            out.writestr(i.filename[len(top) + 1:], z.read(i))
    return buf.getvalue()


def load(source):
    """(Document, None) or (None, reason)."""
    try:
        return source.load(), None
    except IworkError as e:
        return None, str(e)
    except (RuntimeError, NotImplementedError) as e:  # RecursionError is a RuntimeError too
        return None, "it is too damaged to read" if isinstance(e, RecursionError) else "the zip it is in needs a password or an unusual unzipper"
    except (OSError, zipfile.BadZipFile, zlib.error, EOFError) as e:
        return None, "couldn't read it (%s)" % (getattr(e, "strerror", None) or e)
    except (MemoryError, ValueError, IndexError, KeyError, TypeError, AttributeError, OverflowError, struct.error):
        return None, "it is too damaged to read"


def safe_stem(label, used):
    base = os.path.splitext(os.path.basename(label.replace("\\", "/")))[0] or "document"
    base = clean_name(base)
    stem, n = base, 2
    while stem.lower() in used:
        stem = "%s (%d)" % (base, n)
        n += 1
    used.add(stem.lower())
    return stem


def clean_name(s, default="document"):
    s = "".join(c if c.isalnum() or c in " ._-()&,+" else "_" for c in s).strip(" .")[:120].strip(" .")
    return s or default


# ----------------------------------------------------------------------------- PDF engines

def find_libreoffice():
    env = os.environ.get("IWORK_CONVERTER_SOFFICE")
    if env:
        return env if os.path.exists(env) else shutil.which(env)
    cands = ["/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)")):
        if base:
            cands.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    for c in cands:
        if os.path.exists(c):
            return c
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    return None


def find_browser():
    env = os.environ.get("IWORK_CONVERTER_BROWSER")
    if env:
        return env if os.path.exists(env) else shutil.which(env)
    cands = [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    ]
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"), os.environ.get("LOCALAPPDATA")):
        if base:
            cands += [os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"),
                      os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe")]
    for c in cands:
        if os.path.exists(c):
            return c
    for name in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge",
                 "brave-browser", "chrome", "msedge"):
        p = shutil.which(name)
        if p:
            return p
    return None


def libreoffice_pdf(soffice, office_path, pdf_path, timeout=300):
    """Print a Word, Excel or PowerPoint file made here with LibreOffice. True on success."""
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "input" + os.path.splitext(office_path)[1])
        shutil.copyfile(office_path, src)
        prof = os.path.join(tmp, "profile")
        cmd = [soffice, "-env:UserInstallation=" + pathlib.Path(prof).as_uri(),
               "--headless", "--norestore", "--convert-to", "pdf", "--outdir", tmp, src]
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=timeout, check=False)
        except (OSError, subprocess.TimeoutExpired):
            return False
        out = os.path.join(tmp, "input.pdf")
        if os.path.exists(out) and os.path.getsize(out) > 0:
            shutil.copyfile(out, pdf_path)
            return True
    return False


def browser_pdf(browser, html_path, pdf_path):
    cmd = [browser, "--headless=new", "--disable-gpu", "--no-first-run", "--disable-extensions",
           "--disable-background-networking", "--disable-component-update", "--disable-sync",
           "--no-default-browser-check", "--no-pdf-header-footer",
           pathlib.Path(os.path.abspath(html_path)).as_uri()]
    if os.name == "posix" and hasattr(os, "geteuid") and os.geteuid() == 0:
        cmd.insert(1, "--no-sandbox")  # Chrome refuses to run as root without it (containers)
    with tempfile.TemporaryDirectory() as prof:
        cmd.insert(1, "--user-data-dir=" + prof)
        out = os.path.join(prof, "out.pdf")  # not pdf_path: an older PDF there would look like success
        cmd.insert(1, "--print-to-pdf=" + out)
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300, check=False)
        except (OSError, subprocess.TimeoutExpired):
            return False
        if os.path.exists(out) and os.path.getsize(out) > 0:
            shutil.copyfile(out, pdf_path)
            return True
    return False
