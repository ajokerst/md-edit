#!/usr/bin/env python3
r"""
MD Edit - a Word-style Markdown editor.

Type into a formatted page the way you would in Word. The file on disk stays
plain Markdown. Ribbon, keyboard shortcuts, find and replace, word count,
navigation pane, AutoSave, crash recovery, and export to Word, HTML and PDF.

    pip install pywebview markdown pygments python-docx
    python mdedit.py                 # new blank document
    python mdedit.py notes.md        # opens that file
    python mdedit.py --selftest      # headless checks, no GUI
    python mdedit.py --debug         # opens with devtools

Offline: the editor library lives in .\vendor\ next to this script
(toastui-editor-all.min.js, toastui-editor.css, toastui-editor-dark.css).
Diagrams need mermaid.min.js beside the script (or in .\vendor\). If it is
missing it is downloaded once into ~/.mdedit/vendor the first time it is needed.

License: MIT, see LICENSE.
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import json
import mimetypes
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import unquote, urlparse

APP_NAME = "MD Edit"
VERSION = "1.0.0"

DOC_EXTS = (".md", ".markdown", ".mdx", ".txt", ".mkd", ".mdown")
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".svg", ".ico", ".avif")

# The pywebview Window must never be reachable from the
# js_api object (EdgeChromium walks it and recurses forever on CLR objects).
_WINDOW = None


def _win():
    if _WINDOW is not None:
        return _WINDOW
    try:
        import webview  # type: ignore
        return webview.active_window()
    except Exception:
        return None


# --------------------------------------------------------------------------
# settings
# --------------------------------------------------------------------------

# The only local file types a link may hand to the operating system. Anything else
# (programs, scripts, shortcuts, installers) could run code just by being clicked.
SAFE_LINK_EXTS = IMAGE_EXTS + (
    ".pdf", ".csv", ".tsv", ".log", ".json", ".xml", ".yaml", ".yml", ".htm", ".html",
    ".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt", ".odt", ".ods", ".odp",
)

DEFAULT_SETTINGS = {
    "theme": "light",
    "zoom": 100,
    "recent": [],
    "autosave": False,          # write to the file itself (Word's AutoSave switch)
    "autosaveSeconds": 30,
    "layout": "page",           # page | web
    "showNav": True,
    "docxEngine": "auto",       # auto | pandoc | builtin
}


def now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def settings_dir() -> Path:
    d = Path.home() / ".mdedit"
    try:
        d.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass
    return d


def load_settings() -> dict:
    s = dict(DEFAULT_SETTINGS)
    try:
        s.update(json.loads((settings_dir() / "settings.json").read_text(encoding="utf-8")))
    except Exception:
        pass
    return s


def save_settings(data: dict) -> None:
    p = settings_dir() / "settings.json"
    tmp = p.with_name(p.name + ".tmp")
    try:
        tmp.write_text(json.dumps(data, indent=2), encoding="utf-8")
        tmp.replace(p)
    except Exception:
        try:
            tmp.unlink()
        except Exception:
            pass


def push_recent(path: str) -> list:
    s = load_settings()
    recent = [r for r in s.get("recent", []) if r != path]
    recent.insert(0, path)
    s["recent"] = recent[:15]
    save_settings(s)
    return s["recent"]


# --------------------------------------------------------------------------
# vendor files (editor library, mermaid)
# --------------------------------------------------------------------------

VENDOR_FILES = {
    "toastui-editor-all.min.js": "https://uicdn.toast.com/editor/3.2.2/toastui-editor-all.min.js",
    "toastui-editor.css": "https://uicdn.toast.com/editor/3.2.2/toastui-editor.min.css",
    "toastui-editor-dark.css": "https://uicdn.toast.com/editor/3.2.2/theme/toastui-editor-dark.min.css",
    "mermaid.min.js": "https://cdn.jsdelivr.net/npm/mermaid@11/dist/mermaid.min.js",
}


def vendor_candidates(name: str) -> list[Path]:
    here = Path(__file__).resolve().parent
    return [here / "vendor" / name, here / name, settings_dir() / "vendor" / name]


def find_vendor(name: str) -> Path | None:
    for c in vendor_candidates(name):
        try:
            if c.is_file() and c.stat().st_size > 1000:
                return c
        except Exception:
            continue
    return None


def download_vendor(name: str, timeout: int = 60) -> Path | None:
    """One-time fallback download into ~/.mdedit/vendor. Never used when bundled."""
    url = VENDOR_FILES.get(name)
    if not url:
        return None
    target = settings_dir() / "vendor" / name
    try:
        import urllib.request
        target.parent.mkdir(parents=True, exist_ok=True)
        with urllib.request.urlopen(url, timeout=timeout) as resp:
            data = resp.read()
        if len(data) < 1000:
            return None
        tmp = target.with_name(target.name + ".tmp")
        tmp.write_bytes(data)
        tmp.replace(target)
        return target
    except Exception:
        return None


def get_vendor(name: str) -> Path | None:
    return find_vendor(name) or download_vendor(name)


# --------------------------------------------------------------------------
# file io: encoding, newlines, backups, recovery
# --------------------------------------------------------------------------

def read_doc(path: Path) -> dict:
    raw = path.read_bytes()
    bom = raw.startswith(b"\xef\xbb\xbf")
    try:
        text, lossy = raw.decode("utf-8-sig"), False
    except UnicodeDecodeError:
        # Shown with replacement characters; Api.save refuses to write it back.
        text, lossy = raw.decode("utf-8-sig", errors="replace"), True
    crlf = text.count("\r\n")
    lf = text.count("\n") - crlf
    newline = "\r\n" if crlf > lf else "\n"
    return {"text": text.replace("\r\n", "\n"), "bom": bom, "newline": newline, "lossy": lossy}


def write_doc(path: Path, text: str, newline: str = "\n", bom: bool = False,
              backup: bool = True) -> None:
    """Atomic write that keeps the file's original newline style and BOM.

    The previous version on disk is copied to <name>.bak first.
    """
    text = text.replace("\r\n", "\n")
    if newline == "\r\n":
        text = text.replace("\n", "\r\n")
    data = text.encode("utf-8")
    if bom:
        data = b"\xef\xbb\xbf" + data
    path.parent.mkdir(parents=True, exist_ok=True)
    if backup and path.exists():
        try:
            shutil.copy2(path, path.with_name(path.name + ".bak"))
        except Exception:
            pass
    tmp = path.with_name(path.name + ".mdedit.tmp")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def recovery_dir() -> Path:
    d = settings_dir() / "recovery"
    d.mkdir(parents=True, exist_ok=True)
    return d


def recovery_file(doc_path: str | None) -> Path:
    key = hashlib.sha1((doc_path or "<untitled>").lower().encode("utf-8")).hexdigest()[:16]
    return recovery_dir() / f"{key}.json"


def write_recovery(doc_path: str | None, text: str) -> Path:
    p = recovery_file(doc_path)
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps({"path": doc_path, "text": text, "savedAt": now_iso()}),
                   encoding="utf-8")
    os.replace(tmp, p)
    return p


def read_recovery(doc_path: str | None) -> dict | None:
    p = recovery_file(doc_path)
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return None


def clear_recovery(doc_path: str | None) -> None:
    try:
        recovery_file(doc_path).unlink()
    except Exception:
        pass


def rel_or_copy_image(img: Path, doc_path: Path) -> str:
    """Return a Markdown-friendly relative path for an image.

    Images already inside the document's folder are referenced where they are.
    Anything else is copied into <docstem>_images/ beside the document so the
    Markdown stays portable.
    """
    doc_dir = doc_path.parent.resolve()
    img = img.resolve()
    try:
        rel = img.relative_to(doc_dir)
        return rel.as_posix()
    except ValueError:
        pass
    dest_dir = doc_dir / f"{doc_path.stem}_images"
    dest_dir.mkdir(exist_ok=True)
    dest = unique_path(dest_dir / img.name)
    shutil.copy2(img, dest)
    return dest.relative_to(doc_dir).as_posix()


def unique_path(p: Path) -> Path:
    if not p.exists():
        return p
    i = 2
    while True:
        cand = p.with_name(f"{p.stem}-{i}{p.suffix}")
        if not cand.exists():
            return cand
        i += 1


def md_url_path(rel: str) -> str:
    """Encode only what breaks a bare Markdown link destination or is cut off as a fragment."""
    for ch, code in (("%", "%25"), ("#", "%23"), (" ", "%20"), ("(", "%28"), (")", "%29")):
        rel = rel.replace(ch, code)
    return rel


# --------------------------------------------------------------------------
# markdown helpers shared by the exporters
# --------------------------------------------------------------------------

# Matches every fenced block, so that a mermaid example shown inside another fence
# is not counted. Only a mermaid fence may run to the end of the file unclosed.
MERMAID_FENCE_RE = re.compile(
    r"^(?P<indent>[ \t]{0,3})(?P<fence>(?P<bt>`{3,}(?!`))|~{3,}(?!~))"
    r"(?P<info>(?P<mm>[ \t]*mermaid\b)?(?(bt)[^`\n]*|[^\n]*))\n"
    r"(?P<body>.*?)(?:^[ \t]{0,3}(?P=fence)[ \t]*$|(?(mm)\Z|(?!)))",
    re.MULTILINE | re.DOTALL | re.IGNORECASE,
)
FRONT_MATTER_RE = re.compile(r"\A---[ \t]*\n(?:.*?\n)??---[ \t]*\n", re.DOTALL)
IMG_TAG_RE = re.compile(r"<img\b([^>]*?)>", re.IGNORECASE)
ATTR_RE = re.compile(r'([\w:-]+)\s*=\s*"([^"]*)"')
MAX_EMBED_BYTES = 15 * 1024 * 1024


def strip_front_matter(md: str) -> str:
    return FRONT_MATTER_RE.sub("", md, count=1)


def replace_mermaid(md: str, images: list) -> str:
    """Swap the i-th ```mermaid fence for the i-th rendered image (a local path)."""
    counter = [0]

    def swap(mo):
        if not mo.group("mm"):
            return mo.group(0)
        i = counter[0]
        counter[0] += 1
        if i < len(images) and images[i]:
            return f"\n![Diagram {i + 1}]({md_url_path(Path(images[i]).as_posix())})\n"
        return mo.group(0)

    return MERMAID_FENCE_RE.sub(swap, md)


def data_uri_for(path: Path) -> str | None:
    try:
        if not path.is_file() or path.stat().st_size > MAX_EMBED_BYTES:
            return None
        mime = mimetypes.guess_type(path.name)[0]
        if not mime or not mime.startswith("image/"):
            return None
        return f"data:{mime};base64," + base64.b64encode(path.read_bytes()).decode("ascii")
    except Exception:
        return None


def is_network_path(p: str) -> bool:
    return p.replace("\\", "/").startswith("//")


def resolve_local(src: str, base_dir: Path | None) -> Path | None:
    low = src.lower()
    if not src or low.startswith(("http://", "https://", "data:", "blob:")):
        return None
    if low.startswith("file:///"):
        local = unquote(src[8:])
        return None if is_network_path(local) else Path(local)
    rel = unquote(src.split("#")[0].split("?")[0])
    # A network path in a document would make Windows contact that server.
    if is_network_path(rel):
        return None
    # The page resolves relative src against /t/<token>/doc/, so strip that prefix
    # if the browser handed us an absolute form.
    m = re.search(r"/t/[A-Za-z0-9_-]+/doc/(.*)$", rel)
    if m:
        rel = m.group(1)
    p = Path(rel)
    if not p.is_absolute() and base_dir is not None:
        p = base_dir / rel
    return p


def embed_images(html: str, base_dir: Path | None) -> str:
    """Inline local images as data URIs so an exported HTML file stands alone."""
    def fix(mo):
        attrs = ATTR_RE.findall(mo.group(1))
        out = []
        for k, v in attrs:
            if k.lower() == "src":
                p = resolve_local(v, base_dir)
                uri = data_uri_for(p) if p else None
                v = uri or v
            out.append(f'{k}="{v}"')
        return "<img " + " ".join(out) + ">"
    return IMG_TAG_RE.sub(fix, html)


def save_data_url(data_url: str, target: Path) -> Path:
    m = re.match(r"data:([\w/+.-]+);base64,(.*)", data_url, re.DOTALL)
    if not m:
        raise ValueError("Not a base64 data URL")
    target.write_bytes(base64.b64decode(m.group(2)))
    return target


# --------------------------------------------------------------------------
# HTML export
# --------------------------------------------------------------------------

EXPORT_CSS = r"""
body{margin:0;background:#f4f4f4;color:#222;
  font:16px/1.6 "Segoe UI",-apple-system,Roboto,Helvetica,Arial,sans-serif}
main{max-width:820px;margin:32px auto;background:#fff;padding:56px 72px;
  box-shadow:0 1px 3px rgba(0,0,0,.08),0 8px 28px rgba(0,0,0,.06);border-radius:4px}
h1,h2,h3,h4,h5,h6{line-height:1.25;margin:1.4em 0 .5em;color:#222}
h1{font-size:2em;border-bottom:1px solid #e6e6e6;padding-bottom:.25em}
h2{font-size:1.5em;border-bottom:1px solid #eee;padding-bottom:.2em}
h3{font-size:1.25em}
a{color:#333;text-decoration:underline}
code{font-family:Consolas,"Cascadia Mono",monospace;font-size:.9em;background:#f3f3f3;
  padding:.1em .35em;border-radius:4px}
pre{background:#f7f7f7;border:1px solid #e6e6e6;border-radius:6px;padding:12px 14px;overflow:auto}
pre code{background:none;padding:0}
blockquote{margin:1em 0;padding:.2em 1em;border-left:4px solid #ccc;color:#555}
table{border-collapse:collapse;margin:1em 0}
th,td{border:1px solid #d4d4d4;padding:6px 12px}
th{background:#f3f3f3}
img{max-width:100%}
hr{border:0;border-top:1px solid #d4d4d4;margin:2em 0}
.mermaid-diagram{text-align:center;margin:1em 0}
.mermaid-diagram svg{max-width:100%;height:auto}
li.task-list-item{list-style:none}
li.task-list-item::before{content:"\2610  ";margin-left:-1.4em}
li.task-list-item.checked::before{content:"\2611  "}
@media print{body{background:#fff}main{box-shadow:none;margin:0;padding:0;max-width:none}}
"""


def build_export_html(body_html: str, title: str, base_dir: Path | None) -> str:
    body = embed_images(body_html, base_dir)
    t = (title or "Document").replace("&", "&amp;").replace("<", "&lt;")
    return ("<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"utf-8\">\n"
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n"
            f"<title>{t}</title>\n<style>{EXPORT_CSS}</style>\n</head>\n<body>\n<main>\n"
            f"{body}\n</main>\n</body>\n</html>\n")


# --------------------------------------------------------------------------
# Word (.docx) export
# --------------------------------------------------------------------------

def find_pandoc() -> str | None:
    p = shutil.which("pandoc")
    if p:
        return p
    for c in (Path(os.environ.get("LOCALAPPDATA", "")) / "Pandoc" / "pandoc.exe",
              Path(os.environ.get("ProgramFiles", "")) / "Pandoc" / "pandoc.exe"):
        try:
            if c.is_file():
                return str(c)
        except Exception:
            pass
    return None


def docx_via_pandoc(md: str, out: Path, base_dir: Path | None, pandoc: str) -> None:
    with tempfile.TemporaryDirectory() as td:
        src = Path(td) / "in.md"
        src.write_text(md, encoding="utf-8")
        cmd = [pandoc, "-f", "gfm", "-t", "docx", "-o", str(out), str(src)]
        if base_dir is not None:
            cmd += ["--resource-path", str(base_dir)]
        ref = settings_dir() / "reference.docx"
        if ref.is_file():
            cmd += ["--reference-doc", str(ref)]
        flags = 0x08000000 if os.name == "nt" else 0   # CREATE_NO_WINDOW
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=180,
                           creationflags=flags)
        if r.returncode != 0:
            raise RuntimeError((r.stderr or r.stdout or "pandoc failed").strip()[:800])


class _Node:
    __slots__ = ("tag", "attrs", "children", "parent", "text")

    def __init__(self, tag, attrs=None, parent=None, text=None):
        self.tag, self.attrs, self.parent, self.text = tag, dict(attrs or {}), parent, text
        self.children = []


class _TreeBuilder(HTMLParser):
    VOID = {"br", "hr", "img", "input", "meta", "link", "col", "source", "wbr"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.root = _Node("root")
        self.cur = self.root

    def handle_starttag(self, tag, attrs):
        n = _Node(tag, attrs, self.cur)
        self.cur.children.append(n)
        if tag not in self.VOID:
            self.cur = n

    def handle_startendtag(self, tag, attrs):
        self.cur.children.append(_Node(tag, attrs, self.cur))

    def handle_endtag(self, tag):
        n = self.cur
        while n is not None and n.tag != tag:
            n = n.parent
        if n is not None and n.parent is not None:
            self.cur = n.parent

    def handle_data(self, data):
        self.cur.children.append(_Node("#text", parent=self.cur, text=data))


def _md_to_html_for_docx(md: str) -> str:
    import markdown  # type: ignore
    return markdown.markdown(md, extensions=["extra", "sane_lists"])


def docx_builtin(md: str, out: Path, base_dir: Path | None, html: str | None = None) -> None:
    """Markdown -> HTML -> python-docx. Covers headings, inline styles, links,
    nested lists, task lists, quotes, code blocks, tables, images and rules."""
    try:
        import docx  # type: ignore
        from docx.enum.text import WD_BREAK  # type: ignore
        from docx.oxml import OxmlElement  # type: ignore
        from docx.oxml.ns import qn  # type: ignore
        from docx.shared import Inches, Pt, RGBColor  # type: ignore
    except ImportError:
        raise RuntimeError("Word export needs python-docx (pip install python-docx) "
                           "or pandoc on PATH.")
    if html is None:
        # The editor normally hands over its own GFM-correct HTML. This path is
        # only for callers without it (self-test, scripts).
        try:
            html = _md_to_html_for_docx(md)
        except ImportError:
            raise RuntimeError("Word export needs the markdown package (pip install markdown).")

    tb = _TreeBuilder()
    tb.feed(html)
    ref = settings_dir() / "reference.docx"
    document = docx.Document(str(ref)) if ref.is_file() else docx.Document()
    styles = {s.name for s in document.styles}
    if not ref.is_file():   # the stock template has blue headings; use dark grey
        for s in document.styles:
            if s.name.startswith("Heading") or s.name == "Title":
                s.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    def style_or(name, fallback=None):
        return name if name in styles else fallback

    def add_hyperlink(par, url, text, fmt):
        part = par.part
        r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/"
                                   "relationships/hyperlink", is_external=True)
        h = OxmlElement("w:hyperlink")
        h.set(qn("r:id"), r_id)
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        c = OxmlElement("w:color"); c.set(qn("w:val"), "333333"); rpr.append(c)
        u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
        if fmt.get("b"):
            rpr.append(OxmlElement("w:b"))
        if fmt.get("i"):
            rpr.append(OxmlElement("w:i"))
        r.append(rpr)
        t = OxmlElement("w:t"); t.text = text; t.set(qn("xml:space"), "preserve")
        r.append(t)
        h.append(r)
        par._p.append(h)

    def add_text(par, text, fmt):
        if not text:
            return
        # ~~strike~~ is not part of python-markdown; handle it here outside code.
        parts = [text] if fmt.get("code") else re.split(r"(~~)", text)
        strike = fmt.get("s", False)
        for part in parts:
            if part == "~~":
                strike = not strike
                continue
            if not part:
                continue
            if fmt.get("href") and not fmt.get("code"):
                add_hyperlink(par, fmt["href"], part, fmt)
                continue
            run = par.add_run(part)
            run.bold = fmt.get("b") or None
            run.italic = fmt.get("i") or None
            run.font.strike = strike or None
            if fmt.get("code"):
                run.font.name = "Consolas"
                run.font.size = Pt(9.5)
                run.font.color.rgb = RGBColor(0xB4, 0x23, 0x18)

    def add_image(par, src):
        p = resolve_local(src, base_dir)
        tmp = None
        try:
            if src.startswith("data:"):
                fd, name = tempfile.mkstemp(suffix=".png")
                os.close(fd)
                tmp = Path(name)
                save_data_url(src, tmp)
                p = tmp
            if p and p.is_file():
                par.add_run().add_picture(str(p), width=None)
                pic = document.inline_shapes[-1]
                if pic.width > Inches(6.3):
                    ratio = Inches(6.3) / pic.width
                    pic.width = int(pic.width * ratio)
                    pic.height = int(pic.height * ratio)
                return
        except Exception:
            pass
        finally:
            if tmp is not None:
                tmp.unlink(missing_ok=True)
        add_text(par, f"[image: {src}]", {"i": True})

    def inline(par, node, fmt):
        for ch in node.children:
            if ch.tag == "#text":
                txt = ch.text
                if not fmt.get("pre"):
                    txt = re.sub(r"\s+", " ", txt)
                add_text(par, txt, fmt)
                continue
            f = dict(fmt)
            t = ch.tag
            if t in ("strong", "b"):
                f["b"] = True
            elif t in ("em", "i"):
                f["i"] = True
            elif t in ("del", "s", "strike"):
                f["s"] = True
            elif t == "code":
                f["code"] = True
            elif t == "a":
                href = ch.attrs.get("href") or ""
                if href.startswith(("http://", "https://", "mailto:")):
                    f["href"] = href
            elif t == "br":
                rest = node.children[node.children.index(ch) + 1:]
                if any(not (c.tag == "#text" and not c.text.strip()) for c in rest):
                    par.add_run().add_break(WD_BREAK.LINE)   # a trailing <br> is only a placeholder
                continue
            elif t == "img":
                add_image(par, ch.attrs.get("src") or "")
                continue
            elif t == "input":   # task list checkbox
                add_text(par, "☑ " if "checked" in ch.attrs else "☐ ", {})
                continue
            inline(par, ch, f)

    def hr(par):
        ppr = par._p.get_or_add_pPr()
        bdr = OxmlElement("w:pBdr")
        b = OxmlElement("w:bottom")
        for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "A0A0A0")):
            b.set(qn(k), v)
        bdr.append(b)
        ppr.append(bdr)

    def shade(par, fill="F3F4F6"):
        ppr = par._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
        ppr.append(shd)

    def is_block(n):
        return n.tag in ("p", "ul", "ol", "pre", "blockquote", "table", "hr",
                         "h1", "h2", "h3", "h4", "h5", "h6", "div")

    def task_prefix(li):
        """Toast UI marks task items with a class; python-markdown leaves '[ ] '."""
        cls = li.attrs.get("class") or ""
        if "task-list-item" in cls:
            return "\u2611 " if "checked" in cls.split() else "\u2610 "
        first = li.children[0] if li.children else None
        if first is not None and first.tag == "p" and first.children:
            first = first.children[0]
        if first is not None and first.tag == "#text":
            m = re.match(r"\s*\[([ xX])\]\s+", first.text)
            if m:
                first.text = first.text[m.end():]
                return "☑ " if m.group(1).lower() == "x" else "☐ "
        return ""

    def list_block(node, level, ordered):
        base = "List Number" if ordered else "List Bullet"
        name = base if level == 0 else f"{base} {min(level + 1, 3)}"
        for li in node.children:
            if li.tag != "li":
                continue
            par = document.add_paragraph(style=style_or(name, style_or(base)))
            prefix = task_prefix(li)
            if prefix:
                add_text(par, prefix, {})
            fresh = True
            inline_holder = _Node("span")
            for ch in li.children:
                if ch.tag in ("ul", "ol"):
                    if inline_holder.children:
                        inline(par, inline_holder, {})
                        inline_holder = _Node("span")
                    list_block(ch, level + 1, ch.tag == "ol")
                elif ch.tag == "p":
                    if inline_holder.children:
                        inline(par, inline_holder, {})
                        inline_holder = _Node("span")
                        fresh = False
                    if not fresh:
                        par = document.add_paragraph(style=style_or("List Continue"))
                    inline(par, ch, {})
                    fresh = False
                else:
                    inline_holder.children.append(ch)
            if inline_holder.children:
                inline(par, inline_holder, {})

    def table_block(node):
        rows = []
        for sec in node.children:
            cand = [sec] if sec.tag == "tr" else [r for r in sec.children if r.tag == "tr"]
            for tr in cand:
                cells = [c for c in tr.children if c.tag in ("td", "th")]
                rows.append(cells)
        if not rows:
            return
        cols = max(len(r) for r in rows)
        t = document.add_table(rows=len(rows), cols=cols)
        if style_or("Table Grid"):
            t.style = "Table Grid"
        for ri, r in enumerate(rows):
            for ci, cell in enumerate(r):
                par = t.cell(ri, ci).paragraphs[0]
                inline(par, cell, {"b": cell.tag == "th"})
        document.add_paragraph()

    def block(node, quote=False):
        for ch in node.children:
            t = ch.tag
            if t == "#text":
                if ch.text.strip():
                    par = document.add_paragraph()
                    add_text(par, ch.text.strip(), {})
                continue
            if t in ("h1", "h2", "h3", "h4", "h5", "h6"):
                par = document.add_heading(level=int(t[1]))
                inline(par, ch, {})
            elif t == "p":
                only_img = [c for c in ch.children if not (c.tag == "#text" and not c.text.strip())]
                if all(c.tag == "br" for c in only_img):
                    continue   # empty paragraph (editor placeholder)
                par = document.add_paragraph(style=style_or("Quote") if quote else None)
                if len(only_img) == 1 and only_img[0].tag == "img":
                    par.alignment = 1
                inline(par, ch, {})
            elif t in ("ul", "ol"):
                list_block(ch, 0, t == "ol")
            elif t == "pre":
                code = ch.children[0] if ch.children and ch.children[0].tag == "code" else ch
                text = "".join(_all_text(code)).rstrip("\n")
                par = document.add_paragraph()
                shade(par)
                for i, line in enumerate(text.split("\n")):
                    if i:
                        par.add_run().add_break(WD_BREAK.LINE)
                    run = par.add_run(line)
                    run.font.name = "Consolas"
                    run.font.size = Pt(9.5)
            elif t == "blockquote":
                block(ch, quote=True)
            elif t == "table":
                table_block(ch)
            elif t == "hr":
                hr(document.add_paragraph())
            elif t == "img":
                add_image(document.add_paragraph(), ch.attrs.get("src") or "")
            elif t == "div" or is_block(ch):
                block(ch, quote)
            else:
                par = document.add_paragraph()
                inline(par, _wrap(ch), {})

    block(tb.root)
    document.save(str(out))


def _wrap(n):
    w = _Node("span")
    w.children.append(n)
    return w


def _all_text(n):
    if n.tag == "#text":
        yield n.text
        return
    if n.tag == "br":
        yield "\n"
    for c in n.children:
        yield from _all_text(c)


def export_docx(md: str, out: Path, base_dir: Path | None, diagrams: list,
                engine: str = "auto", html: str | None = None) -> str:
    """Write a .docx. `diagrams` are PNG data URLs, one per ```mermaid fence.

    Returns the engine that was used ("pandoc" or "builtin").
    """
    md = strip_front_matter(md)
    with tempfile.TemporaryDirectory() as td:
        paths = []
        for i, d in enumerate(diagrams or []):
            try:
                paths.append(str(save_data_url(d, Path(td) / f"diagram-{i + 1}.png")) if d else None)
            except Exception:
                paths.append(None)
        md2 = replace_mermaid(md, paths)
        pandoc = find_pandoc() if engine in ("auto", "pandoc") else None
        if engine == "pandoc" and not pandoc:
            raise RuntimeError("pandoc was not found on PATH.")
        if pandoc:
            docx_via_pandoc(md2, out, base_dir, pandoc)
            return "pandoc"
        docx_builtin(md2, out, base_dir, html)
        return "builtin"


# --------------------------------------------------------------------------
# UI: CSS
# --------------------------------------------------------------------------

CSS = r"""
:root{
  --bg:#efefef; --chrome:#f8f8f8; --chrome2:#ffffff; --ink:#222222; --muted:#636363;
  --line:#e4e4e4; --hover:#ececec; --accent:#45474a; --accent-ink:#ffffff; --accent-soft:#e7e7e7;
  --page:#ffffff; --page-ink:#222222; --head:#222222;
  --shadow:0 1px 2px rgba(0,0,0,.06),0 8px 24px rgba(0,0,0,.08);
  --pshadow:0 8px 24px rgba(0,0,0,.12),0 0 0 1px var(--line);
  --find:#ffe58a; --findcur:#ff9f1a; --z:1; --ease:cubic-bezier(.2,.8,.2,1);
}
[data-theme="dark"]{
  --bg:#181818; --chrome:#1d1d1d; --chrome2:#222222; --ink:#e9e9e9; --muted:#a6a6a6;
  --line:#363636; --hover:#2e2e2e; --accent:#c6c6c6; --accent-ink:#151515; --accent-soft:#383838;
  --page:#222222; --page-ink:#e9e9e9; --head:#f2f2f2;
  --shadow:0 1px 2px rgba(0,0,0,.5),0 8px 24px rgba(0,0,0,.35);
  --find:#6b5a12; --findcur:#b86b00;
}
*{box-sizing:border-box}
html,body{height:100%;margin:0;overflow:hidden}
body{font:13px/1.4 "Segoe UI Variable","Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif;
  background:var(--bg);color:var(--ink)}
button{font:inherit;color:inherit;background:none;border:0;cursor:pointer}
input,select,textarea{font:inherit;color:inherit}
:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
.grow{flex:1 1 auto}
.muted{color:var(--muted)}
.ico{width:16px;height:16px;flex:0 0 auto;stroke:currentColor;stroke-width:1.75;fill:none;
  stroke-linecap:round;stroke-linejoin:round}
#app{display:flex;flex-direction:column;height:100%}

/* ---------- title bar ---------- */
#titlebar{display:flex;align-items:center;gap:4px;height:40px;padding:0 10px;
  background:var(--chrome);border-bottom:1px solid var(--line);user-select:none;flex:0 0 auto}
.appmark{width:24px;height:24px;border-radius:6px;background:var(--accent);color:var(--accent-ink);font-weight:700;
  font-size:12px;display:grid;place-items:center;margin-right:6px;letter-spacing:-.5px}
#titlebar .qa{width:30px;height:28px;border-radius:6px;display:inline-grid;place-items:center;
  transition:background .12s var(--ease),transform .12s var(--ease)}
#titlebar .qa:hover{background:var(--hover)}
#titlebar .qa:active{transform:scale(.96)}
.tsep{width:1px;height:18px;background:var(--line);margin:0 6px}
#doctitle{font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:46vw}
#dirtydot{color:var(--accent);margin-left:3px;font-size:16px;line-height:1}
#st-saved{font-size:12px;white-space:nowrap}
.switch{display:inline-flex;align-items:center;gap:7px;font-size:12px;padding:4px 8px;border-radius:6px;
  transition:background .12s var(--ease)}
.switch:hover{background:var(--hover)}
.switch .track{position:relative;width:30px;height:18px;border-radius:999px;background:var(--line);
  transition:background .16s var(--ease)}
.switch .track::after{content:"";position:absolute;top:2px;left:2px;width:14px;height:14px;border-radius:50%;
  background:#fff;box-shadow:0 1px 2px rgba(0,0,0,.3);transition:transform .16s var(--ease)}
.switch.on .track{background:var(--accent)}
.switch.on .track::after{transform:translateX(12px);background:var(--accent-ink)}

/* ---------- ribbon ---------- */
#tabs{display:flex;align-items:flex-end;gap:2px;padding:4px 10px 0;background:var(--chrome);
  user-select:none;flex:0 0 auto}
#tabs .tab{position:relative;padding:7px 14px 8px;border-radius:8px 8px 0 0;color:var(--muted);font-weight:500;
  transition:color .16s var(--ease),background .16s var(--ease)}
#tabs .tab:hover{color:var(--ink);background:var(--hover)}
#tabs .tab::after{content:"";position:absolute;left:12px;right:12px;bottom:0;height:3px;border-radius:3px;
  background:var(--accent);transform:scaleX(0);transition:transform .16s var(--ease)}
#tabs .tab.on{color:var(--ink)}
#tabs .tab.on::after{transform:scaleX(1)}
#tabs .tab.file{color:var(--accent);font-weight:600}
#tabs .right{margin-left:auto;display:flex;gap:6px;align-items:center;padding-bottom:4px}
#ribbon{background:var(--chrome2);border-top:1px solid var(--line);border-bottom:1px solid var(--line);
  flex:0 0 auto;user-select:none;overflow-x:auto;overflow-y:hidden}
#ribbon.collapsed{display:none}
.panel{display:none;align-items:stretch;padding:6px 6px 0;height:92px}
.panel.on{display:flex;animation:fadein .14s var(--ease)}
@keyframes fadein{from{opacity:.4}}
.group{display:flex;flex-direction:column;padding:0 10px;position:relative}
.group+.group::before{content:"";position:absolute;left:0;top:6px;bottom:22px;width:1px;background:var(--line)}
.group .gbody{flex:1;display:flex;align-items:center;gap:2px}
.group .glabel{font-size:11px;color:var(--muted);text-align:center;padding:2px 0 5px;white-space:nowrap}
.col{display:flex;flex-direction:column;gap:3px}
.row{display:flex;gap:2px;align-items:center}
.vsep{width:1px;height:18px;background:var(--line);margin:0 4px}
.rb{min-width:28px;height:28px;padding:0 6px;border-radius:6px;display:inline-flex;align-items:center;
  justify-content:center;gap:6px;white-space:nowrap;color:var(--ink);
  transition:background .12s var(--ease),color .12s var(--ease),transform .12s var(--ease)}
.rb:hover{background:var(--hover)}
.rb:active{transform:scale(.96)}
.rb.on{background:var(--accent-soft);color:var(--accent)}
.rb:disabled{opacity:.4;cursor:default;background:none}
.rb.wide{justify-content:flex-start;padding:0 8px}
.rb.big{flex-direction:column;height:64px;min-width:56px;padding:6px 6px 4px;font-size:12px;gap:5px}
.rb.big .ico{width:22px;height:22px;stroke-width:1.6}
.rb .num{font-size:15px;line-height:22px;height:22px}
.styles{display:flex;gap:4px;align-items:stretch;height:58px}
.style{width:90px;border:1px solid var(--line);border-radius:8px;background:var(--page);color:var(--page-ink);
  display:flex;flex-direction:column;align-items:flex-start;justify-content:center;padding:4px 8px;overflow:hidden;
  white-space:nowrap;text-align:left;transition:border-color .12s var(--ease),box-shadow .12s var(--ease)}
.style em{font-style:normal;font-size:10px;color:var(--muted);font-weight:400;margin-top:1px}
.style:hover{border-color:var(--accent)}
.style.on{border-color:var(--accent);box-shadow:0 0 0 2px var(--accent-soft)}
.style[data-level="1"] span{font-size:16px;font-weight:600;color:var(--head)}
.style[data-level="2"] span{font-size:15px;font-weight:600;color:var(--head)}
.style[data-level="3"] span{font-size:14px;font-weight:600}
.style[data-level="4"] span,.style[data-level="5"] span{font-size:13px;font-weight:700}
.style[data-level="6"] span{font-size:12px;font-weight:700;color:var(--muted)}
select.rsel{height:30px;border:1px solid var(--line);border-radius:8px;background:var(--chrome2);padding:0 8px}

/* ---------- main ---------- */
#main{flex:1 1 auto;display:flex;min-height:0;position:relative}
#nav{width:256px;flex:0 0 auto;background:var(--chrome);border-right:1px solid var(--line);
  display:flex;flex-direction:column;min-height:0}
#nav.hidden{display:none}
#nav header{display:flex;align-items:center;padding:12px 12px 8px 14px;font-weight:600}
#nav header button{margin-left:auto;color:var(--muted);width:24px;height:24px;border-radius:6px;display:grid;place-items:center}
#nav header button:hover{background:var(--hover);color:var(--ink)}
.navsearchwrap,.inwrap{display:flex;align-items:center;gap:6px;border:1px solid var(--line);border-radius:8px;
  background:var(--chrome2);padding:0 8px;transition:border-color .12s var(--ease),box-shadow .12s var(--ease)}
.navsearchwrap{margin:0 10px 8px}
.navsearchwrap .ico,.inwrap .ico{color:var(--muted);width:14px;height:14px}
.navsearchwrap:focus-within,.inwrap:focus-within{border-color:var(--accent);box-shadow:0 0 0 3px var(--accent-soft)}
#navsearch,.inwrap input{flex:1;border:0;outline:0;background:transparent;padding:6px 0;min-width:0}
#navlist{overflow:auto;flex:1;padding:0 8px 12px}
.navitem{display:block;width:100%;text-align:left;padding:5px 8px;border-radius:6px;white-space:nowrap;
  overflow:hidden;text-overflow:ellipsis;color:var(--ink);transition:background .12s var(--ease)}
.navitem:hover{background:var(--hover)}
.navitem.on{background:var(--accent-soft);color:var(--accent)}
.navitem[data-l="1"]{font-weight:600}
.navitem[data-l="2"]{padding-left:20px}
.navitem[data-l="3"]{padding-left:32px;color:var(--muted)}
.navitem[data-l="4"],.navitem[data-l="5"],.navitem[data-l="6"]{padding-left:44px;color:var(--muted);font-size:12px}
.navitem.on[data-l]{color:var(--accent)}
.navempty{color:var(--muted);padding:8px 10px;font-size:12px}

#canvas{flex:1 1 auto;overflow:auto;position:relative;padding:28px 24px 80px}
#page{margin:0 auto;background:var(--page);color:var(--page-ink);box-shadow:var(--shadow);border-radius:2px;
  width:calc(816px * var(--z));min-height:calc(1056px * var(--z));
  padding:calc(72px * var(--z)) calc(84px * var(--z));transition:width .12s}
body.web #page{width:auto;max-width:none;min-height:100%;box-shadow:none;padding:24px 48px}
body.web #canvas{padding:0;background:var(--page)}
#reader{display:none}
body.mode-read #editor{display:none}
body.mode-read #reader{display:block}

/* ---------- Toast UI, restyled to look like a page ---------- */
#editor .toastui-editor-defaultUI{border:0;background:transparent}
#editor .toastui-editor-toolbar,#editor .toastui-editor-mode-switch,
#editor .toastui-editor-md-tab-container{display:none !important}
#editor .toastui-editor-main,#editor .toastui-editor-ww-container,#editor .toastui-editor-md-container,
#editor .toastui-editor-defaultUI .ProseMirror{background:transparent !important}
#editor .toastui-editor-ww-container .toastui-editor-contents,
#editor .toastui-editor-md-container .toastui-editor{padding:0 !important}
#editor .toastui-editor-defaultUI .ProseMirror{min-height:calc(900px * var(--z));height:auto;overflow:visible}
#editor .toastui-editor-main .toastui-editor-md-splitter{display:none}
#editor .toastui-editor-md-container .toastui-editor{width:100% !important}
#editor .toastui-editor-md-preview{display:none !important}
#editor .toastui-editor-contents,#reader{font-family:"Segoe UI",Calibri,-apple-system,Roboto,Arial,sans-serif;
  font-size:calc(15px * var(--z));line-height:1.6;color:var(--page-ink)}
#editor .toastui-editor-contents p{margin:0 0 .7em}
#editor .toastui-editor-contents h1,#editor .toastui-editor-contents h2,#reader h1,#reader h2{
  color:var(--head) !important;border-bottom:1px solid var(--line)}
[data-theme="dark"] #editor .toastui-editor-contents h1,[data-theme="dark"] #editor .toastui-editor-contents h2,
[data-theme="dark"] #reader h1,[data-theme="dark"] #reader h2,
[data-theme="dark"] #editor .toastui-editor-contents h3,[data-theme="dark"] #reader h3{color:var(--head)}
#editor .toastui-editor-contents h1,#reader h1{font-size:2em;margin:.6em 0 .4em;padding-bottom:.2em}
#editor .toastui-editor-contents h2,#reader h2{font-size:1.5em;margin:.9em 0 .4em;padding-bottom:.15em}
#editor .toastui-editor-contents h3,#reader h3{font-size:1.25em;color:var(--head)}
#editor .toastui-editor-contents h4,#reader h4{font-size:1.08em}
#editor .toastui-editor-contents h5,#editor .toastui-editor-contents h6{font-size:1em}
#editor .toastui-editor-contents pre,#reader pre{font-size:.86em}
#editor .toastui-editor-md-container .ProseMirror{font-family:Consolas,"Cascadia Mono",monospace;
  font-size:calc(14px * var(--z));line-height:1.65;color:var(--page-ink)}
#editor .toastui-editor-contents img,#reader img{max-width:100%}
#editor .toastui-editor-contents table,#reader table{border-collapse:collapse;margin:.6em 0}
#reader th,#reader td{border:1px solid var(--line);padding:5px 12px}
#reader pre{background:var(--bg);border:1px solid var(--line);border-radius:6px;padding:10px 12px;overflow:auto}
#reader code{font-family:Consolas,"Cascadia Mono",monospace;font-size:.9em}
#reader blockquote{margin:1em 0;padding:.1em 1em;border-left:4px solid var(--line);color:var(--muted)}
#editor .toastui-editor-contents a,#reader a{color:var(--accent);text-decoration:underline}
/* Toast UI's own blues and faint greys, made neutral */
#editor .toastui-editor-contents .task-list-item::before,#reader .task-list-item::before{filter:grayscale(1)}
#editor .toastui-editor-contents th,#reader th{background-color:#555}
#editor .toastui-editor-contents th p,#editor .toastui-editor-contents th,#reader th{color:#fff}
[data-theme="dark"] #editor .toastui-editor-contents th,[data-theme="dark"] #reader th{background-color:#3d3d3d}
#editor .toastui-editor-contents blockquote,#editor .toastui-editor-contents blockquote p{color:var(--muted)}
.mermaid-diagram{text-align:center;margin:1em 0}
#reader .toastui-editor-ww-code-block::after,#reader .toastui-editor-ww-code-block::before{display:none !important;content:none !important}
.mermaid-diagram svg{max-width:100%;height:auto}
.mermaid-error{border:1px dashed #d97706;border-radius:6px;padding:8px 10px;color:#b45309;font-size:12px;white-space:pre-wrap}

::highlight(mdfind){background-color:var(--find)}
::highlight(mdfindcur){background-color:var(--findcur);color:#000}

/* ---------- status bar ---------- */
#statusbar{flex:0 0 auto;display:flex;align-items:center;gap:14px;height:28px;padding:0 12px;
  background:var(--chrome);border-top:1px solid var(--line);color:var(--muted);font-size:12px;user-select:none}
#statusbar button{color:var(--muted);width:24px;height:22px;border-radius:5px;display:inline-grid;place-items:center;
  transition:background .12s var(--ease)}
#statusbar button .ico{width:14px;height:14px}
#statusbar button:hover{background:var(--hover);color:var(--ink)}
#statusbar button.on{color:var(--accent);background:var(--accent-soft)}
#statusbar .pill{padding:1px 8px;border-radius:999px;background:var(--hover);color:var(--ink)}
.ssep{width:1px;height:14px;background:var(--line)}
#zoomrange{width:110px;accent-color:var(--accent)}

/* ---------- backstage (File tab) ---------- */
#backstage{position:fixed;inset:0;z-index:50;display:none;background:var(--chrome2)}
#backstage.on{display:flex;animation:fadein .14s var(--ease)}
#bsnav{width:220px;background:var(--chrome);border-right:1px solid var(--line);display:flex;flex-direction:column;padding:10px 8px}
#bsnav button{display:flex;align-items:center;gap:10px;text-align:left;padding:9px 14px;font-size:14px;border-radius:8px;
  transition:background .12s var(--ease)}
#bsnav button:hover{background:var(--hover)}
#bsnav button.on{background:var(--accent-soft);color:var(--accent)}
#bsnav hr{border:0;border-top:1px solid var(--line);margin:8px 6px}
#bsnav .back{width:36px;height:36px;padding:0;justify-content:center;margin:0 0 10px 4px}
#bsnav .back .ico{width:20px;height:20px}
#bsbody{flex:1;overflow:auto;padding:36px 48px}
#bsbody h2{font-weight:600;font-size:26px;margin:0 0 22px;letter-spacing:-.3px}
#bsbody h3{font-size:14px;color:var(--muted);font-weight:600;margin:6px 0 10px}
.bscards{display:flex;flex-wrap:wrap;gap:14px;margin-bottom:28px}
.bscard{width:220px;border:1px solid var(--line);border-radius:12px;padding:16px;text-align:left;background:var(--chrome2);
  transition:border-color .12s var(--ease),box-shadow .12s var(--ease),transform .12s var(--ease)}
.bscard:hover{border-color:var(--accent);box-shadow:var(--shadow);transform:translateY(-1px)}
.bscard .t{font-weight:600;font-size:14px;margin-bottom:4px}
.bscard .d{color:var(--muted);font-size:12px}
.reclist button{display:flex;flex-direction:column;align-items:flex-start;width:100%;max-width:780px;
  padding:8px 12px;border-radius:8px;text-align:left;transition:background .12s var(--ease)}
.reclist button:hover{background:var(--hover)}
.reclist .p{color:var(--muted);font-size:12px}
.kv{display:grid;grid-template-columns:240px 1fr;gap:10px 16px;max-width:760px;align-items:center}
.kv label{color:var(--muted)}
.kv input[type=number]{width:90px;padding:5px 8px;border:1px solid var(--line);border-radius:8px;background:var(--bg)}

/* ---------- dialogs, popovers, find ---------- */
@keyframes pop{from{opacity:0;transform:translateY(4px) scale(.98)}}
#modalwrap{position:fixed;inset:0;background:rgba(0,0,0,.35);display:none;align-items:center;justify-content:center;z-index:80}
#modalwrap.on{display:flex}
#modal{background:var(--chrome2);border-radius:12px;box-shadow:var(--pshadow);width:460px;max-width:92vw;padding:20px 22px;
  animation:pop .14s var(--ease)}
#modal h3{margin:0 0 10px;font-size:16px;font-weight:600}
#modal .mbody{color:var(--ink);margin-bottom:16px;white-space:pre-wrap}
#modal .field{display:flex;flex-direction:column;gap:5px;margin-bottom:12px}
#modal .field label{color:var(--muted);font-size:12px}
#modal .field input,#modal .field select,#modal .field textarea{padding:7px 10px;border:1px solid var(--line);border-radius:8px;
  background:var(--bg);outline:0;transition:border-color .12s var(--ease),box-shadow .12s var(--ease)}
#modal .field input:focus,#modal .field select:focus{border-color:var(--accent);box-shadow:0 0 0 3px var(--accent-soft)}
#modal .acts{display:flex;justify-content:flex-end;gap:8px}
.btn{padding:7px 14px;border:1px solid var(--line);border-radius:8px;background:var(--chrome2);
  transition:background .12s var(--ease),transform .12s var(--ease)}
.btn:hover{background:var(--hover)}
.btn:active{transform:scale(.97)}
.btn.primary{background:var(--accent);border-color:var(--accent);color:var(--accent-ink)}
.btn.primary:hover{filter:brightness(1.08)}

#findpanel{position:absolute;top:12px;right:26px;z-index:30;display:none;background:var(--chrome2);
  border-radius:12px;box-shadow:var(--pshadow);padding:10px;width:440px}
#findpanel.on{display:block;animation:pop .14s var(--ease)}
#findpanel .r{display:flex;gap:6px;align-items:center;margin-bottom:8px}
#findpanel .inwrap{flex:1}
#findpanel .opts{display:flex;gap:14px;font-size:12px;color:var(--muted);align-items:center}
#findpanel .opts input{accent-color:var(--accent)}
#findtoggle{color:var(--accent);text-decoration:none}
#findcount{min-width:64px;text-align:right;color:var(--muted);font-size:12px}
#findpanel .mini{height:28px;min-width:28px;padding:0 8px;border-radius:6px;display:inline-grid;place-items:center;
  transition:background .12s var(--ease)}
#findpanel .mini:hover{background:var(--hover)}
#findpanel .mini .ico{width:14px;height:14px}
#replrow{display:none !important}
#findpanel.replace #replrow{display:flex !important}

.pop{position:fixed;z-index:60;display:none;background:var(--chrome2);border-radius:12px;box-shadow:var(--pshadow);padding:8px}
.pop.on{display:block;animation:pop .14s var(--ease)}
#tablegrid{display:grid;grid-template-columns:repeat(10,18px);gap:3px}
#tablegrid div{width:18px;height:18px;border:1px solid var(--line);border-radius:3px;background:var(--page);
  transition:background .06s,border-color .06s}
#tablegrid div.on{background:var(--accent-soft);border-color:var(--accent)}
#tablelabel{text-align:center;font-size:12px;color:var(--muted);margin-top:8px}
.menu button{display:block;width:100%;text-align:left;padding:7px 12px;border-radius:6px;white-space:nowrap}
.menu button:hover{background:var(--hover)}
#symbolgrid{display:grid;grid-template-columns:repeat(8,30px);gap:2px}
#symbolgrid .rb{font-size:15px}

#toast{position:fixed;left:50%;bottom:44px;transform:translateX(-50%) translateY(6px);background:#282828;color:#fff;
  padding:9px 16px;border-radius:10px;box-shadow:0 8px 24px rgba(0,0,0,.25);opacity:0;pointer-events:none;
  transition:opacity .18s var(--ease),transform .18s var(--ease);z-index:90;max-width:70vw}
#toast.on{opacity:.97;transform:translateX(-50%) translateY(0)}
#bridgewarn{display:none;background:#fff4e5;color:#7a4b00;border-bottom:1px solid #f2c27a;padding:6px 12px}
#bridgewarn.on{display:block}
@media (prefers-reduced-motion:reduce){*{transition:none !important;animation:none !important}}

/* ---------- print: only the document ---------- */
@media print{
  @page{margin:0.75in}
  html,body{height:auto;overflow:visible;background:#fff}
  #titlebar,#tabs,#ribbon,#nav,#statusbar,#backstage,#findpanel,#modalwrap,.pop,#toast,#bridgewarn{display:none !important}
  #app,#main{display:block;height:auto}
  #canvas{overflow:visible;padding:0}
  #page{box-shadow:none;width:auto !important;min-height:0;padding:0 !important;background:#fff;color:#000}
  #editor{display:none !important}
  #reader{display:block !important;color:#000;font-size:11pt}
  #reader h1,#reader h2,#reader h3{color:#222 !important}
  #reader pre,#reader table,#reader img,.mermaid-diagram{break-inside:avoid}
}
"""


# --------------------------------------------------------------------------
# icons: Lucide (https://lucide.dev), ISC License, inlined so the app stays offline
# --------------------------------------------------------------------------

ICONS = {
    "save": '<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/>',
    "undo-2": '<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11"/>',
    "redo-2": '<path d="m15 14 5-5-5-5"/><path d="M20 9H9.5A5.5 5.5 0 0 0 4 14.5A5.5 5.5 0 0 0 9.5 20H13"/>',
    "bold": '<path d="M6 12h9a4 4 0 0 1 0 8H7a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h7a4 4 0 0 1 0 8"/>',
    "italic": '<line x1="19" x2="10" y1="4" y2="4"/><line x1="14" x2="5" y1="20" y2="20"/><line x1="15" x2="9" y1="4" y2="20"/>',
    "strikethrough": '<path d="M16 4H9a3 3 0 0 0-2.83 4"/><path d="M14 12a4 4 0 0 1 0 8H6"/><line x1="4" x2="20" y1="12" y2="12"/>',
    "code": '<polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/>',
    "remove-formatting": '<path d="M4 7V4h16v3"/><path d="M5 20h6"/><path d="M13 4 8 20"/><path d="m15 15 5 5"/><path d="m20 15-5 5"/>',
    "link": '<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>',
    "list": '<path d="M3 12h.01"/><path d="M3 18h.01"/><path d="M3 6h.01"/><path d="M8 12h13"/><path d="M8 18h13"/><path d="M8 6h13"/>',
    "list-ordered": '<path d="M10 12h11"/><path d="M10 18h11"/><path d="M10 6h11"/><path d="M4 10h2"/><path d="M4 6h1v4"/><path d="M6 18H4c0-1 2-2 2-3s-1-1.5-2-1"/>',
    "list-checks": '<path d="m3 17 2 2 4-4"/><path d="m3 7 2 2 4-4"/><path d="M13 6h8"/><path d="M13 12h8"/><path d="M13 18h8"/>',
    "indent-decrease": '<path d="M21 12H11"/><path d="M21 18H11"/><path d="M21 6H11"/><path d="m7 8-4 4 4 4"/>',
    "indent-increase": '<path d="M21 12H11"/><path d="M21 18H11"/><path d="M21 6H11"/><path d="m3 8 4 4-4 4"/>',
    "text-quote": '<path d="M17 6H3"/><path d="M21 12H8"/><path d="M21 18H8"/><path d="M3 12v6"/>',
    "square-code": '<path d="M10 9.5 8 12l2 2.5"/><path d="m14 9.5 2 2.5-2 2.5"/><rect width="18" height="18" x="3" y="3" rx="2"/>',
    "separator-horizontal": '<line x1="3" x2="21" y1="12" y2="12"/><polyline points="8 8 12 4 16 8"/><polyline points="16 16 12 20 8 16"/>',
    "search": '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
    "replace": '<path d="M14 4a2 2 0 0 1 2-2"/><path d="M16 10a2 2 0 0 1-2-2"/><path d="M20 2a2 2 0 0 1 2 2"/><path d="M22 8a2 2 0 0 1-2 2"/><path d="m3 7 3 3 3-3"/><path d="M6 10V5a3 3 0 0 1 3-3h1"/><rect x="2" y="14" width="8" height="8" rx="2"/>',
    "text-select": '<path d="M5 3a2 2 0 0 0-2 2"/><path d="M19 3a2 2 0 0 1 2 2"/><path d="M21 19a2 2 0 0 1-2 2"/><path d="M5 21a2 2 0 0 1-2-2"/><path d="M9 3h1"/><path d="M9 21h1"/><path d="M14 3h1"/><path d="M14 21h1"/><path d="M3 9v1"/><path d="M21 9v1"/><path d="M3 14v1"/><path d="M21 14v1"/><line x1="7" x2="15" y1="8" y2="8"/><line x1="7" x2="17" y1="12" y2="12"/><line x1="7" x2="13" y1="16" y2="16"/>',
    "table": '<path d="M12 3v18"/><rect width="18" height="18" x="3" y="3" rx="2"/><path d="M3 9h18"/><path d="M3 15h18"/>',
    "image": '<rect width="18" height="18" x="3" y="3" rx="2" ry="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.086-3.086a2 2 0 0 0-2.828 0L6 21"/>',
    "workflow": '<rect width="8" height="8" x="3" y="3" rx="2"/><path d="M7 11v4a2 2 0 0 0 2 2h4"/><rect width="8" height="8" x="13" y="13" rx="2"/>',
    "calendar-clock": '<path d="M21 7.5V6a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h3.5"/><path d="M16 2v4"/><path d="M8 2v4"/><path d="M3 10h5"/><path d="M17.5 17.5 16 16.3V14"/><circle cx="16" cy="16" r="6"/>',
    "omega": '<path d="M3 20h4.5a.5.5 0 0 0 .5-.5v-.282a.52.52 0 0 0-.247-.437 8 8 0 1 1 8.494-.001.52.52 0 0 0-.247.438v.282a.5.5 0 0 0 .5.5H21"/>',
    "pencil-line": '<path d="M12 20h9"/><path d="M16.376 3.622a1 1 0 0 1 3.002 3.002L7.368 18.635a2 2 0 0 1-.855.506l-2.872.838a.5.5 0 0 1-.62-.62l.838-2.872a2 2 0 0 1 .506-.854z"/><path d="m15 5 3 3"/>',
    "hash": '<line x1="4" x2="20" y1="9" y2="9"/><line x1="4" x2="20" y1="15" y2="15"/><line x1="10" x2="8" y1="3" y2="21"/><line x1="16" x2="14" y1="3" y2="21"/>',
    "book-open": '<path d="M12 7v14"/><path d="M3 18a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1h5a4 4 0 0 1 4 4 4 4 0 0 1 4-4h5a1 1 0 0 1 1 1v13a1 1 0 0 1-1 1h-6a3 3 0 0 0-3 3 3 3 0 0 0-3-3z"/>',
    "file-text": '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M10 9H8"/><path d="M16 13H8"/><path d="M16 17H8"/>',
    "monitor": '<rect width="20" height="14" x="2" y="3" rx="2"/><line x1="8" x2="16" y1="21" y2="21"/><line x1="12" x2="12" y1="17" y2="21"/>',
    "list-tree": '<path d="M21 12h-8"/><path d="M21 6H8"/><path d="M21 18h-8"/><path d="M3 6v4c0 1.1.9 2 2 2h3"/><path d="M3 10v6c0 1.1.9 2 2 2h3"/>',
    "moon": '<path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/>',
    "sun": '<circle cx="12" cy="12" r="4"/><path d="M12 2v2"/><path d="M12 20v2"/><path d="m4.93 4.93 1.41 1.41"/><path d="m17.66 17.66 1.41 1.41"/><path d="M2 12h2"/><path d="M20 12h2"/><path d="m6.34 17.66-1.41 1.41"/><path d="m19.07 4.93-1.41 1.41"/>',
    "zoom-in": '<circle cx="11" cy="11" r="8"/><line x1="21" x2="16.65" y1="21" y2="16.65"/><line x1="11" x2="11" y1="8" y2="14"/><line x1="8" x2="14" y1="11" y2="11"/>',
    "zoom-out": '<circle cx="11" cy="11" r="8"/><line x1="21" x2="16.65" y1="21" y2="16.65"/><line x1="8" x2="14" y1="11" y2="11"/>',
    "chevron-up": '<path d="m18 15-6-6-6 6"/>',
    "x": '<path d="M18 6 6 18"/><path d="m6 6 12 12"/>',
    "arrow-left": '<path d="m12 19-7-7 7-7"/><path d="M19 12H5"/>',
    "file-plus": '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M9 15h6"/><path d="M12 18v-6"/>',
    "folder-open": '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>',
    "printer": '<path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><path d="M6 9V3a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v6"/><rect x="6" y="14" width="12" height="8" rx="1"/>',
    "file-output": '<path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M4 7V4a2 2 0 0 1 2-2 2 2 0 0 0-2 2"/><path d="M4.063 20.999a2 2 0 0 0 2 1L18 22a2 2 0 0 0 2-2V7l-5-5H6"/><path d="m5 11-3 3"/><path d="m5 17-3-3h10"/>',
    "settings": '<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/><circle cx="12" cy="12" r="3"/>',
    "info": '<circle cx="12" cy="12" r="10"/><path d="M12 16v-4"/><path d="M12 8h.01"/>',
}


def icon(name: str) -> str:
    return f'<svg class="ico" viewBox="0 0 24 24" aria-hidden="true">{ICONS[name]}</svg>'


def expand_icons(html: str) -> str:
    return re.sub(r"\{\{i:([\w-]+)\}\}", lambda m: icon(m.group(1)), html)


# --------------------------------------------------------------------------
# UI: HTML shell   ({{i:name}} expands to an inline Lucide icon)
# --------------------------------------------------------------------------

HTML_SHELL = r"""<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
<meta charset="utf-8">
<title>MD Edit</title>
<base href="__PREFIX__doc/">
<link rel="stylesheet" href="__PREFIX__vendor/toastui-editor.css">
<link rel="stylesheet" href="__PREFIX__vendor/toastui-editor-dark.css">
<style>__CSS__</style>
</head>
<body class="mode-ww">
<div id="app">

  <div id="titlebar">
    <div class="appmark">M&#8595;</div>
    <button class="qa" id="qa-save" title="Save (Ctrl+S)">{{i:save}}</button>
    <button class="qa" id="qa-undo" title="Undo (Ctrl+Z)">{{i:undo-2}}</button>
    <button class="qa" id="qa-redo" title="Redo (Ctrl+Y)">{{i:redo-2}}</button>
    <span class="tsep"></span>
    <button class="switch" id="autosaveswitch" role="switch" aria-checked="false"
      title="AutoSave writes your changes to the file automatically">
      <span class="track"></span><span>AutoSave</span><span id="autosavestate" class="muted">Off</span>
    </button>
    <span class="grow"></span>
    <span id="doctitle">Document1</span><span id="dirtydot"></span>
    <span class="grow"></span>
    <span class="muted" id="st-saved"></span>
  </div>

  <div id="tabs" role="tablist">
    <button class="tab file" data-tab="file">File</button>
    <button class="tab on" data-tab="home" role="tab">Home</button>
    <button class="tab" data-tab="insert" role="tab">Insert</button>
    <button class="tab" data-tab="view" role="tab">View</button>
    <div class="right">
      <button class="rb" id="ribboncollapse" title="Collapse the ribbon (Ctrl+F1)">{{i:chevron-up}}</button>
    </div>
  </div>

  <div id="ribbon">
    <!-- HOME -->
    <div class="panel on" data-panel="home">
      <div class="group"><div class="gbody">
        <button class="rb big" id="b-undo" title="Undo (Ctrl+Z)">{{i:undo-2}}<span>Undo</span></button>
        <button class="rb big" id="b-redo" title="Redo (Ctrl+Y)">{{i:redo-2}}<span>Redo</span></button>
      </div><div class="glabel">Undo</div></div>

      <div class="group"><div class="gbody"><div class="col">
        <div class="row">
          <button class="rb fmt" data-cmd="bold" title="Bold (Ctrl+B)">{{i:bold}}</button>
          <button class="rb fmt" data-cmd="italic" title="Italic (Ctrl+I)">{{i:italic}}</button>
          <button class="rb fmt" data-cmd="strike" title="Strikethrough (Ctrl+Shift+X)">{{i:strikethrough}}</button>
          <button class="rb fmt" data-cmd="code" title="Inline code (Ctrl+Shift+C)">{{i:code}}</button>
        </div>
        <div class="row">
          <button class="rb" id="b-clear" title="Clear formatting (Ctrl+Space)">{{i:remove-formatting}}<span>Clear</span></button>
          <button class="rb" id="b-link" title="Link (Ctrl+K)">{{i:link}}<span>Link</span></button>
        </div>
      </div></div><div class="glabel">Font</div></div>

      <div class="group"><div class="gbody"><div class="col">
        <div class="row">
          <button class="rb blk" data-cmd="bulletList" title="Bullets (Ctrl+Shift+L)">{{i:list}}</button>
          <button class="rb blk" data-cmd="orderedList" title="Numbering">{{i:list-ordered}}</button>
          <button class="rb blk" data-cmd="taskList" title="Checklist">{{i:list-checks}}</button>
          <span class="vsep"></span>
          <button class="rb" data-cmd="outdent" title="Decrease indent (Shift+Tab)">{{i:indent-decrease}}</button>
          <button class="rb" data-cmd="indent" title="Increase indent (Tab)">{{i:indent-increase}}</button>
        </div>
        <div class="row">
          <button class="rb blk" data-cmd="blockQuote" title="Quote (Ctrl+Shift+Q)">{{i:text-quote}}<span>Quote</span></button>
          <button class="rb blk" data-cmd="codeBlock" title="Code block (Ctrl+Alt+C)">{{i:square-code}}<span>Code</span></button>
          <button class="rb" data-cmd="hr" title="Horizontal line">{{i:separator-horizontal}}</button>
        </div>
      </div></div><div class="glabel">Paragraph</div></div>

      <div class="group"><div class="gbody"><div class="styles" id="stylegallery">
        <button class="style" data-level="0" title="Normal (Ctrl+Alt+0)"><span>Normal</span><em>Body</em></button>
        <button class="style" data-level="1" title="Heading 1 (Ctrl+Alt+1)"><span>Heading 1</span><em>H1</em></button>
        <button class="style" data-level="2" title="Heading 2 (Ctrl+Alt+2)"><span>Heading 2</span><em>H2</em></button>
        <button class="style" data-level="3" title="Heading 3 (Ctrl+Alt+3)"><span>Heading 3</span><em>H3</em></button>
        <button class="style" data-level="4" title="Heading 4 (Ctrl+Alt+4)"><span>Heading 4</span><em>H4</em></button>
        <button class="style" data-level="5" title="Heading 5 (Ctrl+Alt+5)"><span>Heading 5</span><em>H5</em></button>
        <button class="style" data-level="6" title="Heading 6 (Ctrl+Alt+6)"><span>Heading 6</span><em>H6</em></button>
      </div></div><div class="glabel">Styles</div></div>

      <div class="group"><div class="gbody"><div class="col">
        <button class="rb wide" id="b-find" title="Find (Ctrl+F)">{{i:search}}<span>Find</span></button>
        <button class="rb wide" id="b-replace" title="Replace (Ctrl+H)">{{i:replace}}<span>Replace</span></button>
      </div><div class="col">
        <button class="rb wide" id="b-selall" title="Select all (Ctrl+A)">{{i:text-select}}<span>Select all</span></button>
      </div></div><div class="glabel">Editing</div></div>
    </div>

    <!-- INSERT -->
    <div class="panel" data-panel="insert">
      <div class="group"><div class="gbody">
        <button class="rb big" id="i-table" title="Insert table">{{i:table}}<span>Table</span></button>
      </div><div class="glabel">Tables</div></div>
      <div class="group"><div class="gbody">
        <button class="rb big" id="i-image" title="Insert a picture from this PC">{{i:image}}<span>Picture</span></button>
        <button class="rb big" id="i-diagram" title="Insert a Mermaid diagram">{{i:workflow}}<span>Diagram</span></button>
      </div><div class="glabel">Illustrations</div></div>
      <div class="group"><div class="gbody">
        <button class="rb big" id="i-link" title="Insert link (Ctrl+K)">{{i:link}}<span>Link</span></button>
      </div><div class="glabel">Links</div></div>
      <div class="group"><div class="gbody">
        <button class="rb big" data-cmd="codeBlock" title="Code block">{{i:square-code}}<span>Code</span></button>
        <button class="rb big" data-cmd="blockQuote" title="Quote">{{i:text-quote}}<span>Quote</span></button>
        <button class="rb big" data-cmd="hr" title="Horizontal line">{{i:separator-horizontal}}<span>Line</span></button>
      </div><div class="glabel">Blocks</div></div>
      <div class="group"><div class="gbody">
        <button class="rb big" id="i-date" title="Insert date and time">{{i:calendar-clock}}<span>Date &amp; Time</span></button>
        <button class="rb big" id="i-symbol" title="Insert a symbol">{{i:omega}}<span>Symbol</span></button>
      </div><div class="glabel">Text</div></div>
    </div>

    <!-- VIEW -->
    <div class="panel" data-panel="view">
      <div class="group"><div class="gbody">
        <button class="rb big modebtn" data-mode="ww" title="Edit the formatted page (Ctrl+Alt+E)">{{i:pencil-line}}<span>Edit</span></button>
        <button class="rb big modebtn" data-mode="md" title="Edit the raw Markdown (Ctrl+/)">{{i:hash}}<span>Markdown</span></button>
        <button class="rb big modebtn" data-mode="read" title="Read mode with diagrams (Ctrl+Alt+R)">{{i:book-open}}<span>Read</span></button>
      </div><div class="glabel">Views</div></div>
      <div class="group"><div class="gbody">
        <button class="rb big" id="v-page" title="Print layout">{{i:file-text}}<span>Print Layout</span></button>
        <button class="rb big" id="v-web" title="Web layout, full width">{{i:monitor}}<span>Web Layout</span></button>
      </div><div class="glabel">Layout</div></div>
      <div class="group"><div class="gbody"><div class="col">
        <button class="rb wide" id="v-nav" title="Navigation pane">{{i:list-tree}}<span>Navigation pane</span></button>
        <button class="rb wide" id="v-theme" title="Dark mode">{{i:moon}}<span>Dark mode</span></button>
      </div></div><div class="glabel">Show</div></div>
      <div class="group"><div class="gbody">
        <button class="rb big" id="v-zout">{{i:zoom-out}}<span>Zoom out</span></button>
        <button class="rb big" id="v-z100"><b class="num">100</b><span>100%</span></button>
        <button class="rb big" id="v-zin">{{i:zoom-in}}<span>Zoom in</span></button>
      </div><div class="glabel">Zoom</div></div>
    </div>
  </div>

  <div id="bridgewarn"></div>

  <div id="main">
    <div id="findpanel">
      <div class="r">
        <div class="inwrap">{{i:search}}<input type="text" id="findinput" placeholder="Find in document"></div>
        <span id="findcount"></span>
        <button class="mini" id="findprev" title="Previous (Shift+Enter)">&uarr;</button>
        <button class="mini" id="findnext" title="Next (Enter)">&darr;</button>
        <button class="mini" id="findclose" title="Close (Esc)">{{i:x}}</button>
      </div>
      <div class="r" id="replrow">
        <div class="inwrap">{{i:replace}}<input type="text" id="replinput" placeholder="Replace with"></div>
        <button class="mini" id="replone">Replace</button>
        <button class="mini" id="replall">All</button>
      </div>
      <div class="opts">
        <label><input type="checkbox" id="fcase"> Match case</label>
        <label><input type="checkbox" id="fword"> Whole words</label>
        <span class="grow"></span>
        <a href="#" id="findtoggle">Replace &#9662;</a>
      </div>
    </div>
    <aside id="nav">
      <header>Navigation <button id="navclose" title="Close">{{i:x}}</button></header>
      <div class="navsearchwrap">{{i:search}}<input id="navsearch" placeholder="Filter headings"></div>
      <div id="navlist"><div class="navempty">Add headings (Home &rsaquo; Styles) and they appear here.</div></div>
    </aside>
    <div id="canvas">
      <div id="page">
        <div id="editor"></div>
        <div id="reader" class="toastui-editor-contents"></div>
      </div>
    </div>
  </div>

  <div id="statusbar">
    <span id="st-words">0 words</span>
    <span id="st-chars">0 characters</span>
    <span id="st-mode" class="pill">Edit</span>
    <span class="grow"></span>
    <button id="sb-read" title="Read mode">{{i:book-open}}</button>
    <button id="sb-page" title="Print layout">{{i:file-text}}</button>
    <button id="sb-web" title="Web layout">{{i:monitor}}</button>
    <span class="ssep"></span>
    <button id="sb-zout" title="Zoom out">{{i:zoom-out}}</button>
    <input type="range" id="zoomrange" min="50" max="200" step="10" value="100">
    <button id="sb-zin" title="Zoom in">{{i:zoom-in}}</button>
    <span id="st-zoom" style="min-width:38px">100%</span>
  </div>
</div>

<!-- File backstage -->
<div id="backstage">
  <div id="bsnav">
    <button class="back" id="bs-back" title="Back (Esc)">{{i:arrow-left}}</button>
    <button data-bs="home" class="on">Home</button>
    <button id="bs-new">{{i:file-plus}} New</button>
    <button data-bs="open">{{i:folder-open}} Open</button>
    <hr>
    <button id="bs-save">{{i:save}} Save</button>
    <button id="bs-saveas">{{i:save}} Save As</button>
    <button data-bs="export">{{i:file-output}} Export</button>
    <button id="bs-print">{{i:printer}} Print</button>
    <span class="grow"></span>
    <button data-bs="options">{{i:settings}} Options</button>
    <button data-bs="about">{{i:info}} About</button>
  </div>
  <div id="bsbody"></div>
</div>

<div id="modalwrap"><div id="modal"></div></div>

<div class="pop" id="tablepop"><div id="tablegrid"></div><div id="tablelabel">Insert table</div></div>
<div class="pop menu" id="diagrampop">
  <button data-dg="flowchart">Flowchart</button>
  <button data-dg="sequence">Sequence diagram</button>
  <button data-dg="er">Entity relationship</button>
  <button data-dg="gantt">Gantt chart</button>
  <button data-dg="pie">Pie chart</button>
</div>
<div class="pop menu" id="symbolpop" style="max-width:280px">
  <div id="symbolgrid"></div>
</div>

<div id="toast"></div>

<script src="__PREFIX__vendor/toastui-editor-all.min.js"></script>
<script>window.MDEDIT_PREFIX = "__PREFIX__";</script>
<script src="__PREFIX__app.js"></script>
</body>
</html>
"""


# --------------------------------------------------------------------------
# UI: JavaScript (served as /app.js)
# --------------------------------------------------------------------------

JS = r"""
'use strict';
const PREFIX = window.MDEDIT_PREFIX || '/';
const $ = s => document.querySelector(s);
const $$ = s => Array.from(document.querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g,
  c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

const S = {
  path: null, name: 'Document1', untitledN: 1, dirty: false, baseline: '',
  mode: 'ww', zoom: 100, theme: 'light', settings: {}, recent: [],
  loading: false, ready: false, lastSaved: null, saving: false,
  timers: {}, mermaidReady: null,
};
let editor = null;

/* ------------------------------------------------------------------ bridge */
function api(){ return window.pywebview && window.pywebview.api; }
async function call(name, ...args){
  const a = api();
  if(!a || typeof a[name] !== 'function') throw new Error('Python bridge not ready (' + name + ')');
  return await a[name](...args);
}
if(/[?&]serve\b/.test(location.search) && !window.pywebview){
  /* Browser test mode (python mdedit.py --serve): same API over HTTP. */
  window.pywebview = { api: new Proxy({}, { get: (t, name) => (...args) =>
    fetch(PREFIX + 'api/' + name, {method: 'POST', body: JSON.stringify(args)}).then(r => r.json()) }) };
}

/* ------------------------------------------------------------------ small ui helpers */
function toast(msg, ms){
  const t = $('#toast'); t.textContent = msg; t.classList.add('on');
  clearTimeout(S.timers.toast); S.timers.toast = setTimeout(() => t.classList.remove('on'), ms || 2600);
}
function debounce(key, ms, fn){ clearTimeout(S.timers[key]); S.timers[key] = setTimeout(fn, ms); }

function modal({title, body = '', fields = [], buttons}){
  buttons = buttons || [{label: 'OK', value: 'ok', primary: true}, {label: 'Cancel', value: null}];
  return new Promise(resolve => {
    const m = $('#modal');
    m.innerHTML = '<h3>' + esc(title) + '</h3>' + (body ? '<div class="mbody">' + esc(body) + '</div>' : '')
      + fields.map(f => '<div class="field"><label>' + esc(f.label) + '</label>'
        + (f.type === 'select'
            ? '<select data-name="' + f.name + '">' + f.options.map(o => '<option value="' + esc(o[0]) + '"'
                + (o[0] === f.value ? ' selected' : '') + '>' + esc(o[1]) + '</option>').join('') + '</select>'
            : '<input data-name="' + f.name + '" type="' + (f.type || 'text') + '" value="' + esc(f.value || '')
                + '" placeholder="' + esc(f.placeholder || '') + '">')
        + '</div>').join('')
      + '<div class="acts">' + buttons.map((b, i) => '<button class="btn' + (b.primary ? ' primary' : '')
        + '" data-i="' + i + '">' + esc(b.label) + '</button>').join('') + '</div>';
    const wrap = $('#modalwrap'); wrap.classList.add('on');
    const finish = v => {
      const values = {};
      m.querySelectorAll('[data-name]').forEach(el => values[el.dataset.name] = el.value);
      wrap.classList.remove('on'); m.onkeydown = null; S.modalOpen = false;
      resolve({button: v, values});
      setTimeout(focusEditor, 0);
    };
    S.modalOpen = true;
    m.querySelectorAll('.acts button').forEach(b => b.onclick = () => finish(buttons[+b.dataset.i].value));
    m.onkeydown = e => {
      if(e.key === 'Escape'){ e.preventDefault(); finish(null); }
      else if(e.key === 'Enter' && e.target.tagName !== 'TEXTAREA'){
        e.preventDefault(); const p = buttons.find(b => b.primary) || buttons[0]; finish(p.value);
      }
    };
    const first = m.querySelector('input,select') || m.querySelector('.btn.primary');
    setTimeout(() => { first && first.focus(); if(first && first.select) first.select(); }, 20);
  });
}

/* ------------------------------------------------------------------ editor */
function wwView(){ return editor && editor.wwEditor && editor.wwEditor.view; }
function mdView(){ return editor && editor.mdEditor && editor.mdEditor.view; }
function curView(){ return editor && (editor.isWysiwygMode() ? wwView() : mdView()); }
function isWW(){ return editor && editor.isWysiwygMode(); }
function focusEditor(){ if(editor && S.mode !== 'read' && !S.modalOpen && !$('#backstage').classList.contains('on')) try{ editor.focus(); }catch(e){} }

function makeSelection(doc, from, to){
  if(window.toastui.TextSelection) return window.toastui.TextSelection.create(doc, from, to == null ? from : to);
  /* Fallback for a stock CDN bundle that does not export TextSelection. */
  let C = curView().state.selection.constructor;
  while(Object.getPrototypeOf(C) && Object.getPrototypeOf(C).fromJSON) C = Object.getPrototypeOf(C);
  return C.fromJSON(doc, {type: 'text', anchor: from, head: to == null ? from : to});
}

function createEditor(text){
  const keepMode = S.mode === 'md' ? 'markdown' : 'wysiwyg';
  if(editor){ try{ editor.destroy(); }catch(e){} $('#editor').innerHTML = ''; }
  S.loading = true;
  editor = new toastui.Editor({
    el: $('#editor'),
    height: 'auto',
    minHeight: '400px',
    initialEditType: keepMode,
    initialValue: text || '',
    previewStyle: 'tab',
    hideModeSwitch: true,
    toolbarItems: [],
    usageStatistics: false,
    frontMatter: true,
    placeholder: 'Start typing...',
    theme: S.theme === 'dark' ? 'dark' : 'light',
    hooks: { addImageBlobHook: onImageBlob },
    /* Write '-' bullets and '---' rules, the common house style, instead of '*' and '***'. */
    customMarkdownRenderer: {
      bulletList(info, ctx){ const r = ctx.origin(); r.delim = '-'; return r; },
      thematicBreak(info, ctx){ const r = ctx.origin(); r.delim = '---'; return r; },
    },
    events: {
      change: onChange,
      caretChange: () => debounce('caret', 60, updateFormatState),
    },
  });
  /* initialValue can emit a late change event; settle before taking the baseline */
  return new Promise(res => setTimeout(() => {
    S.loading = false;
    S.baseline = editor.getMarkdown();
    res();
  }, 30));
}

function onChange(){
  if(S.loading) return;
  /* The first change marks the document dirty at once, so New, Open, closing or a
     view switch straight after typing cannot treat it as saved. */
  if(!S.dirty) checkDirty(); else debounce('dirty', 300, checkDirty);
  debounce('recovery', 2500, writeRecovery);
  debounce('nav', 500, buildNav);
  if(S.find && S.find.open) debounce('findrefresh', 250, () => runFind(false));
}

function checkDirty(){
  const md = editor.getMarkdown();
  setDirty(md !== S.baseline);
  updateCounts();
  if(S.dirty && S.settings.autosave && S.path){
    debounce('autosave', Math.max(3, +S.settings.autosaveSeconds || 10) * 1000, () => save({silent: true}));
  }
}

function setDirty(v){
  if(S.dirty !== v){ S.dirty = v; call('set_dirty', v).catch(() => {}); }
  $('#dirtydot').textContent = v ? ' •' : '';
  updateTitle();
  updateSavedLabel();
}
function updateTitle(){
  $('#doctitle').textContent = S.name + (S.path ? '' : '');
  document.title = (S.dirty ? '• ' : '') + S.name + ' - MD Edit';
}
function updateSavedLabel(){
  const el = $('#st-saved');
  if(S.saving){ el.textContent = 'Saving...'; return; }
  if(!S.path){ el.textContent = S.dirty ? 'Not saved yet' : ''; return; }
  if(S.dirty) el.textContent = S.settings.autosave ? 'AutoSave pending' : 'Unsaved changes';
  else el.textContent = S.lastSaved ? 'Saved ' + S.lastSaved.toLocaleTimeString([], {hour: '2-digit', minute: '2-digit'}) : 'Saved';
}

async function writeRecovery(){
  if(!S.dirty) return;
  try{ await call('write_recovery', editor.getMarkdown(), S.path); }catch(e){}
}

/* ------------------------------------------------------------------ counts & caret state */
function stripMd(md){
  return md.replace(/```[\s\S]*?```/g, m => m.replace(/```\w*/g, ''))
    .replace(/!\[([^\]]*)\]\([^)]*\)/g, '$1').replace(/\[([^\]]*)\]\([^)]*\)/g, '$1')
    .replace(/^[ \t]*(#{1,6}|>|[-*+]|\d+\.|\|)[ \t]?/gm, '').replace(/[*_~`|]/g, '')
    .replace(/^-{3,}$/gm, '');
}
function docText(){
  if(isWW()){ const d = wwView().state.doc; return d.textBetween(0, d.content.size, '\n', ' '); }
  return stripMd(editor.getMarkdown());
}
function updateCounts(){
  const text = docText();
  const words = (text.match(/\S+/g) || []).length;
  const chars = text.replace(/\n/g, '').length;
  let sel = '';
  const v = curView();
  if(v && S.mode !== 'read' && !v.state.selection.empty){
    const {from, to} = v.state.selection;
    const t = v.state.doc.textBetween(from, to, ' ', ' ');
    sel = ((t.match(/\S+/g) || []).length) + ' of ';
  }
  $('#st-words').textContent = sel + words.toLocaleString() + ' word' + (words === 1 ? '' : 's');
  $('#st-chars').textContent = chars.toLocaleString() + ' characters';
}

function marksInRange(state, from, to){
  const out = [];
  state.doc.nodesBetween(from, to, n => { if(n.isText) out.push(...n.marks); });
  return out;
}
function ancestors($pos){ const a = []; for(let d = $pos.depth; d > 0; d--) a.push($pos.node(d)); return a; }

function updateFormatState(){
  updateCounts();
  const v = curView();
  const fmt = {bold: false, italic: false, strike: false, code: false};
  let level = -1, block = {};
  if(v && isWW()){
    const st = v.state, sel = st.selection;
    const marks = sel.empty ? (st.storedMarks || sel.$from.marks()) : marksInRange(st, sel.from, sel.to);
    const names = new Set(marks.map(m => m.type.name));
    fmt.bold = names.has('strong'); fmt.italic = names.has('emph');
    fmt.strike = names.has('strike'); fmt.code = names.has('code');
    const p = sel.$from.parent;
    level = p.type.name === 'heading' ? p.attrs.level : (p.type.name === 'paragraph' ? 0 : -1);
    for(const n of ancestors(sel.$from)){
      const t = n.type.name;
      if(t === 'listItem' && n.attrs.task) block.taskList = true;
      if(t === 'bulletList' && !block.orderedList && !block.taskList) block.bulletList = true;
      if(t === 'orderedList') block.orderedList = true;
      if(t === 'blockQuote') block.blockQuote = true;
      if(t === 'codeBlock') block.codeBlock = true;
    }
    if(block.taskList) block.bulletList = false;
  } else if(v){
    const line = v.state.selection.$from.parent.textContent;
    const m = line.match(/^(#{1,6})\s/);
    level = m ? m[1].length : 0;
  }
  $$('.rb.fmt').forEach(b => b.classList.toggle('on', !!fmt[b.dataset.cmd]));
  $$('.rb.blk').forEach(b => b.classList.toggle('on', !!block[b.dataset.cmd]));
  $$('#stylegallery .style').forEach(b => b.classList.toggle('on', +b.dataset.level === level));
}

/* ------------------------------------------------------------------ commands */
function ensureEditable(){
  if(S.mode === 'read'){ setMode(S.modeBeforeRead || 'ww'); }
  return true;
}
function exec(cmd, payload){
  ensureEditable();
  try{ editor.exec(cmd, payload); }catch(e){ toast('Could not apply ' + cmd + ': ' + e.message); }
  focusEditor();
  debounce('caret', 30, updateFormatState);
}
function setStyle(level){
  ensureEditable();
  if(!isWW() && level === 0){
    const v = mdView(), st = v.state, $f = st.selection.$from;
    const m = $f.parent.textContent.match(/^#{1,6}\s+/);
    if(m){ const start = $f.start(); v.dispatch(st.tr.delete(start, start + m[0].length)); }
    focusEditor(); return;
  }
  exec('heading', {level});
}
function clearFormatting(){
  ensureEditable();
  const v = curView();
  if(!isWW()){ toast('Clear formatting works in Edit view'); return; }
  const st = v.state, {from, to, empty} = st.selection;
  let tr = st.tr;
  if(empty) tr = tr.setStoredMarks([]);
  else for(const name of ['strong', 'emph', 'strike', 'code']){
    const mt = st.schema.marks[name]; if(mt) tr = tr.removeMark(from, to, mt);
  }
  v.dispatch(tr); focusEditor(); updateFormatState();
}
function allSel(v){
  const doc = v.state.doc; let from = 1, to = doc.content.size - 1;
  if(to < from){ from = 0; to = 0; }
  return makeSelection(doc, from, to);
}
function caretTo(end){
  if(S.mode === 'read') return;
  const v = curView(), doc = v.state.doc; let pos = null;
  doc.descendants((n, p) => {
    if(n.isTextblock){ if(end) pos = p + 1 + n.content.size; else if(pos == null) pos = p + 1; return false; }
    return true;
  });
  const last = doc.lastChild;
  if(end && isWW() && last && last.type.name !== 'paragraph'){
    /* Like Word, always leave somewhere to type below a final table, code block or list. */
    const tr = v.state.tr.insert(doc.content.size, v.state.schema.nodes.paragraph.create());
    v.dispatch(tr.setSelection(makeSelection(tr.doc, tr.doc.content.size - 1)));
    $('#canvas').scrollTop = $('#canvas').scrollHeight; focusEditor(); return;
  }
  if(pos == null) return;
  v.dispatch(v.state.tr.setSelection(makeSelection(doc, pos)));
  $('#canvas').scrollTop = end ? $('#canvas').scrollHeight : 0;
  focusEditor();
}
function insertText(t){ ensureEditable(); editor.insertText(t); focusEditor(); }

function linkMarkRange(state){
  const $p = state.selection.$from, lt = state.schema.marks.link;
  if(!lt) return null;
  const parent = $p.parent, start = $p.start();
  let found = null, pos = start;
  parent.forEach(child => {
    const end = pos + child.nodeSize;
    const mk = child.marks.find(m => m.type === lt);
    if(mk && $p.pos >= pos && $p.pos <= end){
      if(!found) found = {from: pos, to: end, url: mk.attrs.linkUrl};
      else if(found.to === pos) found.to = end;
    } else if(found && found.to === pos && mk && mk.attrs.linkUrl === found.url){ found.to = end; }
    pos = end;
  });
  return found;
}
async function insertLink(){
  ensureEditable();
  let text = '', url = '', range = null;
  if(isWW()){
    const st = wwView().state;
    range = linkMarkRange(st);
    if(!st.selection.empty) text = st.doc.textBetween(st.selection.from, st.selection.to, ' ');
    else if(range) text = st.doc.textBetween(range.from, range.to, ' ');
    if(range) url = range.url;
  } else {
    text = editor.getSelectedText();
  }
  const r = await modal({title: range ? 'Edit link' : 'Insert link',
    fields: [{name: 'text', label: 'Text to display', value: text},
             {name: 'url', label: 'Address (URL or relative path)', value: url, placeholder: 'https://...'}],
    buttons: [{label: 'OK', value: 'ok', primary: true}].concat(range ? [{label: 'Remove link', value: 'remove'}] : [])
      .concat([{label: 'Cancel', value: null}])});
  if(!r.button) return;
  if(isWW()){
    const v = wwView(); let st = v.state;
    if(range && st.selection.empty) v.dispatch(st.tr.setSelection(makeSelection(st.doc, range.from, range.to)));
    st = v.state;
    if(r.button === 'remove' || !r.values.url.trim()){
      v.dispatch(st.tr.removeMark(st.selection.from, st.selection.to, st.schema.marks.link)); focusEditor(); return;
    }
    if(!st.selection.empty && r.values.text && r.values.text !== st.doc.textBetween(st.selection.from, st.selection.to, ' ')){
      const mark = st.schema.marks.link.create({linkUrl: r.values.url.trim()});
      v.dispatch(st.tr.replaceSelectionWith(st.schema.text(r.values.text, [mark]), false)); focusEditor(); return;
    }
  }
  if(!r.values.url.trim()) return;
  exec('addLink', {linkUrl: r.values.url.trim(), linkText: r.values.text || r.values.url.trim()});
}

function insertCodeBlock(lang, body){
  ensureEditable();
  if(isWW()){
    const v = wwView(), st = v.state, nt = st.schema.nodes.codeBlock;
    const node = nt.create({language: lang || null}, body ? st.schema.text(body) : null);
    v.dispatch(st.tr.replaceSelectionWith(node).scrollIntoView());
  } else {
    editor.insertText('\n```' + (lang || '') + '\n' + (body || '') + '\n```\n');
  }
  focusEditor();
}

const DIAGRAMS = {
  flowchart: 'flowchart LR\n  A[Collect] --> B[Clean]\n  B --> C{Valid?}\n  C --> D[Report]',
  sequence: 'sequenceDiagram\n  participant App\n  participant Database\n  App->>Database: run query\n  Database-->>App: rows returned',
  er: 'erDiagram\n  CUSTOMER ||--o{ ORDER : places\n  ORDER ||--|{ LINE : contains',
  gantt: 'gantt\n  title Plan\n  dateFormat YYYY-MM-DD\n  section Build\n  Design :a1, 2026-10-13, 5d\n  Build  :after a1, 10d',
  pie: 'pie title Share\n  "A" : 40\n  "B" : 35\n  "C" : 25',
};

async function insertPicture(){
  ensureEditable();
  if(!S.path){
    const r = await modal({title: 'Save first', body: 'Pictures are stored beside the document as relative links, so the document needs a location first. Save it now?',
      buttons: [{label: 'Save', value: 'save', primary: true}, {label: 'Cancel', value: null}]});
    if(r.button !== 'save' || !(await save({as: true}))) return;
  }
  const res = await call('pick_image');
  if(res.cancelled) return;
  if(!res.ok){ toast(res.error, 5000); return; }
  exec('addImage', {imageUrl: res.src, altText: res.alt || ''});
}

function onImageBlob(blob, callback){
  (async () => {
    if(!S.path){ toast('Save the document first. Pasted pictures are stored beside it.', 5000); return; }
    const data = await new Promise(r => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(blob); });
    const res = await call('save_pasted_image', data, blob.name || '');
    if(!res.ok){ toast(res.error, 5000); return; }
    callback(res.src, res.alt || 'image');
  })().catch(e => toast('Paste failed: ' + e.message, 5000));
}

/* ------------------------------------------------------------------ modes, layout, zoom, theme */
function setMode(m){
  if(m === S.mode && m !== 'read') return;
  const wasClean = !S.dirty;
  if(m === 'read'){
    if(S.mode !== 'read') S.modeBeforeRead = S.mode;
    renderReader();
  } else {
    if(m === 'md' && editor.isWysiwygMode()){
      editor.changeMode('markdown', true);
      /* Nothing edited yet: show the file as written, not the Edit view's rewrite. */
      if(wasClean && S.original != null) editor.setMarkdown(S.original, false);
    }
    if(m === 'ww' && !editor.isWysiwygMode()) editor.changeMode('wysiwyg', true);
    if(wasClean) setTimeout(() => { S.baseline = editor.getMarkdown(); setDirty(false); }, 60);
  }
  S.mode = m;
  document.body.classList.remove('mode-ww', 'mode-md', 'mode-read');
  document.body.classList.add('mode-' + m);
  $('#st-mode').textContent = {ww: 'Edit', md: 'Markdown source', read: 'Read mode'}[m];
  $$('.modebtn').forEach(b => b.classList.toggle('on', b.dataset.mode === m));
  $('#sb-read').classList.toggle('on', m === 'read');
  if(S.find && S.find.open){ if(m === 'read') closeFind(); else runFind(false); }
  setTimeout(() => { buildNav(); updateFormatState(); focusEditor(); }, 80);
}
function setLayout(l){
  document.body.classList.toggle('web', l === 'web');
  $('#v-page').classList.toggle('on', l !== 'web'); $('#v-web').classList.toggle('on', l === 'web');
  $('#sb-page').classList.toggle('on', l !== 'web'); $('#sb-web').classList.toggle('on', l === 'web');
  setSetting('layout', l);
}
function setZoom(z){
  S.zoom = Math.max(50, Math.min(200, Math.round(z / 10) * 10));
  document.documentElement.style.setProperty('--z', S.zoom / 100);
  $('#zoomrange').value = S.zoom; $('#st-zoom').textContent = S.zoom + '%';
  debounce('zoomsave', 600, () => setSetting('zoom', S.zoom));
}
function setTheme(t){
  S.theme = t;
  document.documentElement.setAttribute('data-theme', t);
  const root = $('#editor .toastui-editor-defaultUI');
  if(root) root.classList.toggle('toastui-editor-dark', t === 'dark');
  $('#v-theme').classList.toggle('on', t === 'dark');
  $('#v-theme span').textContent = t === 'dark' ? 'Light mode' : 'Dark mode';
  setSetting('theme', t);
  if(S.mode === 'read') renderReader();
}
function toggleNav(force){
  const show = force == null ? $('#nav').classList.contains('hidden') : force;
  $('#nav').classList.toggle('hidden', !show);
  $('#v-nav').classList.toggle('on', show);
  setSetting('showNav', show);
  if(show) buildNav();
}
function setSetting(k, v){ S.settings[k] = v; call('set_setting', k, v).catch(() => {}); }

/* ------------------------------------------------------------------ navigation pane */
function headingsFromView(){
  const out = [];
  if(S.mode === 'read'){
    $$('#reader h1,#reader h2,#reader h3,#reader h4,#reader h5,#reader h6').forEach((h, i) =>
      out.push({level: +h.tagName[1], text: h.textContent.trim(), el: h, i}));
    return out;
  }
  const v = curView(); if(!v) return out;
  const ww = isWW();
  v.state.doc.descendants((node, pos) => {
    if(ww && node.type.name === 'heading'){ out.push({level: node.attrs.level, text: node.textContent, pos}); return false; }
    if(!ww && node.isTextblock){
      const m = node.textContent.match(/^(#{1,6})\s+(.*)$/);
      if(m) out.push({level: m[1].length, text: m[2], pos});
      return false;
    }
    return true;
  });
  return out;
}
function buildNav(){
  if($('#nav').classList.contains('hidden')) return;
  const q = $('#navsearch').value.trim().toLowerCase();
  S.navItems = headingsFromView();
  const list = $('#navlist');
  const items = S.navItems.map((h, i) => ({h, i})).filter(x => !q || x.h.text.toLowerCase().includes(q));
  if(!items.length){ list.innerHTML = '<div class="navempty">' + (q ? 'No matching headings.' : 'Add headings (Home &rsaquo; Styles) and they appear here.') + '</div>'; return; }
  list.innerHTML = items.map(x => '<button class="navitem" data-l="' + x.h.level + '" data-i="' + x.i + '" title="'
    + esc(x.h.text) + '">' + esc(x.h.text || '(empty heading)') + '</button>').join('');
  updateNavActive();
}
function navGo(i){
  const h = S.navItems[i]; if(!h) return;
  if(h.el){ h.el.scrollIntoView({block: 'start', behavior: 'smooth'}); return; }
  const v = curView(), st = v.state;
  const pos = Math.min(h.pos + 1, st.doc.content.size);
  v.dispatch(st.tr.setSelection(makeSelection(st.doc, pos)));
  try{
    let dom = v.domAtPos(pos).node; if(dom.nodeType === 3) dom = dom.parentElement;
    const target = dom.closest('h1,h2,h3,h4,h5,h6,p,div') || dom;
    const c = $('#canvas');
    c.scrollTo({top: target.getBoundingClientRect().top - c.getBoundingClientRect().top + c.scrollTop - 24, behavior: 'smooth'});
  }catch(e){}
  focusEditor();
}
function updateNavActive(){
  if(!S.navItems || !S.navItems.length || $('#nav').classList.contains('hidden')) return;
  const c = $('#canvas'), top = c.getBoundingClientRect().top + 60;
  let active = -1;
  S.navItems.forEach((h, i) => {
    let el = h.el;
    if(!el && h.pos != null && S.mode === 'ww'){ try{ let n = wwView().nodeDOM(h.pos); el = n; }catch(e){} }
    if(el && el.getBoundingClientRect && el.getBoundingClientRect().top <= top) active = i;
  });
  $$('.navitem').forEach(b => b.classList.toggle('on', +b.dataset.i === active));
}

/* ------------------------------------------------------------------ find & replace */
S.find = {open: false, matches: [], cur: -1};
function escapeRe(s){ return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function collectMatches(v, q, matchCase, word){
  const out = []; if(!q) return out;
  let re;
  try{ re = new RegExp(word ? '(?<![\\p{L}\\p{N}_])' + escapeRe(q) + '(?![\\p{L}\\p{N}_])' : escapeRe(q), 'gu' + (matchCase ? '' : 'i')); }
  catch(e){ return out; }
  v.state.doc.descendants((node, pos) => {
    if(!node.isTextblock) return true;
    let text = ''; const map = [];
    node.forEach((child, offset) => {
      const start = pos + 1 + offset;
      if(child.isText){ for(let i = 0; i < child.text.length; i++) map.push(start + i); text += child.text; }
      else { map.push(start); text += '￼'; }
    });
    map.push(pos + 1 + node.content.size);
    re.lastIndex = 0; let m;
    while((m = re.exec(text))){
      if(!m[0].length){ re.lastIndex++; continue; }
      out.push({from: map[m.index], to: map[m.index + m[0].length - 1] + 1});
    }
    return false;
  });
  return out;
}
function openFind(replace){
  if(S.mode === 'read') setMode(S.modeBeforeRead || 'ww');
  const p = $('#findpanel'); p.classList.add('on'); p.classList.toggle('replace', !!replace);
  S.find.open = true;
  const v = curView();
  if(v && !v.state.selection.empty){
    const t = v.state.doc.textBetween(v.state.selection.from, v.state.selection.to, ' ');
    if(t.length < 200 && !t.includes('\n')) $('#findinput').value = t;
  }
  $('#findinput').focus(); $('#findinput').select();
  runFind(true);
}
function closeFind(){
  $('#findpanel').classList.remove('on'); S.find.open = false; S.find.matches = [];
  if(window.CSS && CSS.highlights){ CSS.highlights.delete('mdfind'); CSS.highlights.delete('mdfindcur'); }
  focusEditor();
}
function rangeFor(v, m){
  const a = v.domAtPos(m.from), b = v.domAtPos(m.to), r = new Range();
  r.setStart(a.node, a.offset); r.setEnd(b.node, b.offset); return r;
}
function paintFind(){
  if(!(window.CSS && CSS.highlights)) return;
  const v = curView(); const all = [], cur = [];
  S.find.matches.forEach((m, i) => { try{ (i === S.find.cur ? cur : all).push(rangeFor(v, m)); }catch(e){} });
  CSS.highlights.set('mdfind', new Highlight(...all));
  CSS.highlights.set('mdfindcur', new Highlight(...cur));
}
function runFind(jump){
  const v = curView(); if(!v) return;
  const q = $('#findinput').value;
  const prevFrom = S.find.cur >= 0 && S.find.matches[S.find.cur] ? S.find.matches[S.find.cur].from : v.state.selection.from;
  S.find.matches = collectMatches(v, q, $('#fcase').checked, $('#fword').checked);
  let idx = S.find.matches.findIndex(m => m.from >= prevFrom);
  if(idx < 0 && S.find.matches.length) idx = 0;
  S.find.cur = idx;
  updateFindCount();
  paintFind();
  if(jump && idx >= 0) revealMatch(false);
}
function updateFindCount(){
  const n = S.find.matches.length, q = $('#findinput').value;
  $('#findcount').textContent = !q ? '' : n ? (S.find.cur + 1) + ' of ' + n : 'No results';
}
function revealMatch(select){
  const v = curView(), m = S.find.matches[S.find.cur]; if(!m) return;
  if(select) v.dispatch(v.state.tr.setSelection(makeSelection(v.state.doc, m.from, m.to)));
  try{
    const r = rangeFor(v, m).getBoundingClientRect(), c = $('#canvas'), cr = c.getBoundingClientRect();
    if(r.top < cr.top + 60 || r.bottom > cr.bottom - 40) c.scrollTop += r.top - cr.top - cr.height / 3;
  }catch(e){}
  paintFind(); updateFindCount();
}
function stepFind(dir){
  if(!S.find.open){ openFind(false); return; }
  if(!S.find.matches.length){ runFind(true); return; }
  S.find.cur = (S.find.cur + dir + S.find.matches.length) % S.find.matches.length;
  revealMatch(true);
}
function replaceOne(){
  const v = curView(), m = S.find.matches[S.find.cur]; if(!m) return;
  const rep = $('#replinput').value;
  v.dispatch(v.state.tr.insertText(rep, m.from, m.to));
  const after = m.from + rep.length;
  S.find.matches = collectMatches(v, $('#findinput').value, $('#fcase').checked, $('#fword').checked);
  S.find.cur = S.find.matches.findIndex(x => x.from >= after);
  if(S.find.cur < 0 && S.find.matches.length) S.find.cur = 0;
  revealMatch(true);
}
function replaceAll(){
  const v = curView(); const ms = collectMatches(v, $('#findinput').value, $('#fcase').checked, $('#fword').checked);
  if(!ms.length){ toast('No matches'); return; }
  const rep = $('#replinput').value; let tr = v.state.tr;
  for(let i = ms.length - 1; i >= 0; i--) tr = tr.insertText(rep, ms[i].from, ms[i].to);
  v.dispatch(tr);
  toast('Replaced ' + ms.length + ' occurrence' + (ms.length === 1 ? '' : 's'));
  runFind(false);
}

/* ------------------------------------------------------------------ read mode, mermaid */
function ensureMermaid(){
  if(window.mermaid) return Promise.resolve(true);
  if(S.mermaidReady) return S.mermaidReady;
  S.mermaidReady = new Promise(res => {
    const s = document.createElement('script');
    s.src = PREFIX + 'vendor/mermaid.min.js';
    s.onload = () => res(!!window.mermaid);
    s.onerror = () => { S.mermaidReady = null; res(false); };
    document.head.appendChild(s);
  });
  return S.mermaidReady;
}
let mmdCount = 0;
async function renderMermaidIn(root, light){
  const pres = Array.from(root.querySelectorAll('pre')).filter(pre => {
    const c = pre.querySelector('code');
    const lang = ((c && (c.getAttribute('data-language') || c.className)) || pre.className || '').toLowerCase();
    return /(^|\s|-)mermaid\b/.test(lang);
  });
  if(!pres.length) return [];
  const ok = await ensureMermaid();
  if(!ok){ pres.forEach(p => p.title = 'mermaid.min.js not found next to mdedit.py'); return pres.map(() => null); }
  mermaid.initialize({startOnLoad: false, securityLevel: 'strict',
    theme: (light || S.theme !== 'dark') ? 'default' : 'dark', htmlLabels: false, flowchart: {htmlLabels: false}});
  const out = [];
  for(const pre of pres){
    const src = pre.textContent, id = 'mmd' + (++mmdCount);
    try{
      const r = await mermaid.render(id, src);
      const div = document.createElement('div'); div.className = 'mermaid-diagram'; div.innerHTML = r.svg;
      const host = pre.parentElement && pre.parentElement.classList.contains('toastui-editor-ww-code-block') ? pre.parentElement : pre;
      host.replaceWith(div); out.push(div);
    }catch(e){
      ['d' + id, id].forEach(x => { const el = document.getElementById(x); if(el) el.remove(); });
      const div = document.createElement('div'); div.className = 'mermaid-error';
      div.textContent = 'Diagram could not be rendered: ' + (e && e.message || e) + '\n\n' + src;
      (pre.parentElement && pre.parentElement.classList.contains('toastui-editor-ww-code-block') ? pre.parentElement : pre).replaceWith(div); out.push(null);
    }
  }
  return out;
}
async function renderReader(light){
  const r = $('#reader');
  r.innerHTML = editor.getHTML();
  await renderMermaidIn(r, light);
  if(S.mode === 'read') setTimeout(buildNav, 30);
}
async function renderOffscreen(){
  const box = document.createElement('div');
  box.className = 'toastui-editor-contents';
  box.style.cssText = 'position:absolute;left:-100000px;top:0;width:900px';
  box.innerHTML = editor.getHTML();
  document.body.appendChild(box);
  const diagrams = await renderMermaidIn(box, true);
  return {box, diagrams};
}
function svgToPng(div){
  return new Promise(res => {
    try{
      const svg = div && div.querySelector('svg'); if(!svg){ res(null); return; }
      const vb = svg.viewBox && svg.viewBox.baseVal;
      const bb = svg.getBoundingClientRect();
      const w = (vb && vb.width) || bb.width || 800, h = (vb && vb.height) || bb.height || 600;
      const clone = svg.cloneNode(true);
      clone.setAttribute('width', w); clone.setAttribute('height', h); clone.removeAttribute('style');
      clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      const xml = new XMLSerializer().serializeToString(clone);
      const img = new Image(), scale = 2;
      img.onload = () => {
        try{
          const c = document.createElement('canvas');
          c.width = Math.ceil(w * scale); c.height = Math.ceil(h * scale);
          const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
          g.drawImage(img, 0, 0, c.width, c.height); res(c.toDataURL('image/png'));
        }catch(e){ res(null); }
      };
      img.onerror = () => res(null);
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(xml);
    }catch(e){ res(null); }
  });
}

/* ------------------------------------------------------------------ export & print */
async function exportDocx(){
  closeBackstage();
  toast('Building Word document...', 8000);
  const {box, diagrams} = await renderOffscreen();
  const pngs = [];
  for(const d of diagrams){
    const png = await svgToPng(d); pngs.push(png);
    if(d && png){ const img = document.createElement('img'); img.src = png; img.alt = 'Diagram'; const p = document.createElement('p'); p.appendChild(img); d.replaceWith(p); }
  }
  /* raw relative src, not the browser-resolved absolute URL */
  const html = box.innerHTML; box.remove();
  const res = await call('export_docx', editor.getMarkdown(), pngs, html);
  if(res.cancelled){ toast('Export cancelled'); return; }
  if(!res.ok){ toast('Word export failed: ' + res.error, 8000); return; }
  toast('Saved ' + res.name + ' (' + res.engine + ')', 4000);
}
async function exportHtml(){
  closeBackstage();
  const {box} = await renderOffscreen();
  const html = box.innerHTML; box.remove();
  const res = await call('export_html', html, S.name.replace(/\.[^.]+$/, ''));
  if(res.cancelled){ toast('Export cancelled'); return; }
  if(!res.ok){ toast('HTML export failed: ' + res.error, 8000); return; }
  toast('Saved ' + res.name, 4000);
}
async function doPrint(pdfHint){
  closeBackstage();
  await renderReader(true);
  if(pdfHint) toast('Pick "Microsoft Print to PDF" or "Save as PDF" as the printer', 5000);
  setTimeout(() => { try{ window.print(); }catch(e){ toast('Print failed: ' + e); } }, 120);
}
window.addEventListener('afterprint', () => { if(S.mode === 'read') renderReader(); });
async function copyMarkdown(){
  const md = editor.getMarkdown();
  try{ await navigator.clipboard.writeText(md); toast('Markdown copied'); }
  catch(e){ const r = await call('copy_text', md).catch(() => ({ok: false})); toast(r.ok ? 'Markdown copied' : 'Copy failed'); }
}

/* ------------------------------------------------------------------ files */
async function confirmDiscard(){
  if(!S.dirty) return true;
  /* AutoSave must not write the file while the user is deciding. */
  clearTimeout(S.timers.dirty); clearTimeout(S.timers.autosave);
  const r = await modal({title: 'MD Edit', body: 'Do you want to save changes to ' + S.name + '?',
    buttons: [{label: 'Save', value: 'save', primary: true}, {label: "Don't Save", value: 'discard'}, {label: 'Cancel', value: null}]});
  if(r.button === 'save') return await save();
  if(r.button === 'discard'){
    clearTimeout(S.timers.recovery); clearTimeout(S.timers.autosave);
    call('clear_recovery', S.path).catch(() => {}); return true;
  }
  checkDirty();
  return false;
}
async function newDoc(){
  if(!(await confirmDiscard())) return;
  closeBackstage();
  await call('new_doc').catch(() => {});
  S.path = null; S.untitledN += 1; S.name = 'Document' + S.untitledN; S.lastSaved = null;
  S.original = null;
  await createEditor('');
  setDirty(false); afterLoad();
}
async function openDialog(){
  if(!(await confirmDiscard())) return;
  const res = await call('open_dialog');
  if(res.cancelled) return;
  await loadPayload(res);
}
async function openPath(p){
  if(!(await confirmDiscard())) return;
  await loadPayload(await call('open_path', p));
}
async function loadPayload(res){
  if(!res || !res.ok){ toast((res && res.error) || 'Could not open the file', 6000); return; }
  closeBackstage();
  S.path = res.path; S.name = res.name; S.lastSaved = null;
  S.recent = res.recent || S.recent; renderRecent();
  S.original = res.text;
  await createEditor(res.text);
  setDirty(false);
  if(res.recovery){
    const when = new Date(res.recovery.savedAt).toLocaleString();
    const r = await modal({title: 'Recovered changes',
      body: 'MD Edit found unsaved changes to ' + res.name + ' from ' + when + ' that were never saved. Restore them?',
      buttons: [{label: 'Restore', value: 'restore', primary: true}, {label: 'Discard', value: 'discard'}]});
    if(r.button === 'restore'){ await createEditor(res.recovery.text); S.baseline = '\u0000'; setDirty(true); }
    else if(r.button === 'discard') call('clear_recovery', S.path).catch(() => {});
  }
  afterLoad();
  const html = (res.text.replace(/```[\s\S]*?```/g, '').match(/<(kbd|sub|sup|u|mark|span|abbr|ins|small|font|div|details|summary)\b/i));
  if(html) toast('This file has inline HTML (<' + html[1] + '>). The Edit view drops unknown HTML tags on save; switch to Markdown view (Ctrl+/) before editing to keep them.', 9000);
  if(res.warning) toast(res.warning, 6000);
}
function afterLoad(){
  updateTitle(); updateSavedLabel(); updateCounts(); buildNav(); updateFormatState();
  if(S.mode === 'read') renderReader();
  $('#canvas').scrollTop = 0;
  focusEditor();
}
async function save(opts){
  opts = opts || {};
  if(S.saving) return false;
  const md = editor.getMarkdown();
  if(!opts.as && S.path && md === S.baseline){ if(!opts.silent) toast('No changes to save'); setDirty(false); return true; }
  S.saving = true; updateSavedLabel();
  let res;
  try{
    res = (opts.as || !S.path) ? await call('save_as', md, S.name) : await call('save', md, S.path, false);
    if(res && res.conflict){
      const r = await modal({title: 'File changed on disk',
        body: S.name + ' was changed by another program after you opened it. Overwrite it with your version?',
        buttons: [{label: 'Overwrite', value: 'yes', primary: true}, {label: 'Save As...', value: 'as'}, {label: 'Cancel', value: null}]});
      if(r.button === 'yes') res = await call('save', md, S.path, true);
      else if(r.button === 'as') res = await call('save_as', md, S.name);
      else res = {cancelled: true};
    }
  }catch(e){ res = {ok: false, error: e.message}; }
  S.saving = false;
  if(!res || res.cancelled){ updateSavedLabel(); return false; }
  if(!res.ok){ updateSavedLabel(); toast('Save failed: ' + res.error, 7000); return false; }
  S.path = res.path; S.name = res.name; S.baseline = md; S.original = md; S.lastSaved = new Date();
  S.recent = res.recent || S.recent; renderRecent();
  setDirty(editor.getMarkdown() !== md);
  if(!opts.silent) toast('Saved');
  return true;
}

/* ------------------------------------------------------------------ backstage */
function openBackstage(page){ $('#backstage').classList.add('on'); showBs(page || 'home'); }
function closeBackstage(){ $('#backstage').classList.remove('on'); setTimeout(focusEditor, 0); }
function recentHtml(){
  if(!S.recent.length) return '<div style="color:var(--muted)">No recent documents yet.</div>';
  return '<div class="reclist">' + S.recent.map(p => {
    const nm = p.split(/[\\/]/).pop();
    return '<button data-path="' + esc(p) + '"><span>' + esc(nm) + '</span><span class="p">' + esc(p) + '</span></button>';
  }).join('') + '</div>';
}
function renderRecent(){ if($('#backstage').classList.contains('on')) showBs(S.bsPage); }
function showBs(page){
  S.bsPage = page;
  $$('#bsnav [data-bs]').forEach(b => b.classList.toggle('on', b.dataset.bs === page));
  const body = $('#bsbody'); let h = '';
  if(page === 'home'){
    h = '<h2>Good ' + (new Date().getHours() < 12 ? 'morning' : new Date().getHours() < 17 ? 'afternoon' : 'evening') + '</h2>'
      + '<div class="bscards"><button class="bscard" data-act="new"><div class="t">Blank document</div><div class="d">Start a new Markdown file</div></button>'
      + '<button class="bscard" data-act="open"><div class="t">Open</div><div class="d">Browse for a .md file</div></button></div>'
      + '<h3>Recent</h3>' + recentHtml();
  } else if(page === 'open'){
    h = '<h2>Open</h2><div class="bscards"><button class="bscard" data-act="open"><div class="t">Browse</div><div class="d">Pick a file on this PC</div></button></div>'
      + '<h3>Recent</h3>' + recentHtml();
  } else if(page === 'export'){
    h = '<h2>Export</h2><div class="bscards">'
      + '<button class="bscard" data-act="docx"><div class="t">Word document (.docx)</div><div class="d">Uses pandoc if installed, otherwise python-docx. Diagrams become pictures.</div></button>'
      + '<button class="bscard" data-act="html"><div class="t">Web page (.html)</div><div class="d">Single self-contained file with pictures and diagrams embedded.</div></button>'
      + '<button class="bscard" data-act="pdf"><div class="t">PDF</div><div class="d">Opens Print. Choose Microsoft Print to PDF or Save as PDF.</div></button>'
      + '<button class="bscard" data-act="copymd"><div class="t">Copy Markdown</div><div class="d">Put the whole document on the clipboard.</div></button></div>';
  } else if(page === 'options'){
    const s = S.settings;
    h = '<h2>Options</h2><div class="kv">'
      + '<label>Theme</label><select class="rsel" data-opt="theme"><option value="light">Light</option><option value="dark">Dark</option></select>'
      + '<label>AutoSave to the file</label><select class="rsel" data-opt="autosave"><option value="false">Off</option><option value="true">On</option></select>'
      + '<label>AutoSave delay (seconds)</label><input type="number" min="3" max="600" data-opt="autosaveSeconds" value="' + esc(s.autosaveSeconds) + '">'
      + '<label>Word export engine</label><select class="rsel" data-opt="docxEngine"><option value="auto">Auto (pandoc if found)</option><option value="pandoc">Pandoc only</option><option value="builtin">Built-in (python-docx)</option></select>'
      + '<label>Default layout</label><select class="rsel" data-opt="layout"><option value="page">Print layout</option><option value="web">Web layout</option></select>'
      + '</div><p style="color:var(--muted);max-width:760px;margin-top:22px">Crash recovery is always on: unsaved work is copied to '
      + esc(S.settingsDir || '~/.mdedit') + '\\recovery every few seconds and offered back the next time the file is opened. '
      + 'A copy of the previous version is kept as <b>name.md.bak</b> on every save. To control Word styles, put a <b>reference.docx</b> in that folder.</p>';
  } else if(page === 'about'){
    h = '<h2>About MD Edit</h2><p>Version ' + esc(S.version || '') + '. Markdown on disk, Word on screen.</p>'
      + '<h3>Keyboard shortcuts</h3><div class="kv">'
      + [['Ctrl+N / Ctrl+O / Ctrl+S', 'New, Open, Save'], ['Ctrl+Shift+S or F12', 'Save As'], ['Ctrl+P', 'Print or PDF'],
         ['Ctrl+B / Ctrl+I', 'Bold, Italic'], ['Ctrl+Shift+X', 'Strikethrough'], ['Ctrl+Shift+C', 'Inline code'],
         ['Ctrl+Space', 'Clear formatting'], ['Ctrl+K', 'Link'], ['Ctrl+Alt+1..6', 'Heading 1 to 6'],
         ['Ctrl+Alt+0 or Ctrl+Shift+N', 'Normal text'], ['Ctrl+Shift+L', 'Bullets'], ['Ctrl+Shift+Q', 'Quote'],
         ['Ctrl+Alt+C', 'Code block'], ['Tab / Shift+Tab', 'Indent, outdent list'], ['Ctrl+F / Ctrl+H', 'Find, Replace'],
         ['F3 / Shift+F3', 'Next, previous match'], ['Ctrl+Z / Ctrl+Y', 'Undo, Redo'],
         ['Ctrl+/', 'Toggle Markdown source'], ['Ctrl+Alt+R', 'Read mode'], ['Ctrl+Plus / Ctrl+Minus / Ctrl+wheel', 'Zoom'],
         ['Ctrl+F1', 'Collapse ribbon'], ['Ctrl+click a link', 'Open it']]
        .map(r => '<label>' + esc(r[0]) + '</label><span>' + esc(r[1]) + '</span>').join('') + '</div>';
  }
  body.innerHTML = h;
  body.querySelectorAll('[data-path]').forEach(b => b.onclick = () => openPath(b.dataset.path));
  body.querySelectorAll('[data-act]').forEach(b => b.onclick = () => ({
    new: newDoc, open: openDialog, docx: exportDocx, html: exportHtml, pdf: () => doPrint(true),
    copymd: copyMarkdown})[b.dataset.act]());
  body.querySelectorAll('[data-opt]').forEach(el => {
    const k = el.dataset.opt; el.value = String(S.settings[k]);
    el.onchange = () => {
      let v = el.value; if(v === 'true') v = true; else if(v === 'false') v = false; else if(el.type === 'number') v = +v;
      if(k === 'theme') setTheme(v); else if(k === 'autosave') setAutosave(v); else setSetting(k, v);
    };
  });
}
async function setAutosave(on){
  if(on && !S.path){
    const r = await modal({title: 'AutoSave', body: 'AutoSave needs a file to write to. Save this document first?',
      buttons: [{label: 'Save', value: 'save', primary: true}, {label: 'Cancel', value: null}]});
    if(r.button !== 'save' || !(await save({as: true}))) on = false;
  }
  setSetting('autosave', on);
  $('#autosaveswitch').classList.toggle('on', on); $('#autosaveswitch').setAttribute('aria-checked', String(!!on));
  $('#autosavestate').textContent = on ? 'On' : 'Off';
  if(on && S.dirty) save({silent: true});
  updateSavedLabel();
}

/* ------------------------------------------------------------------ popovers */
function showPop(id, anchor){
  $$('.pop').forEach(p => p.classList.remove('on'));
  const p = $(id), r = anchor.getBoundingClientRect();
  p.style.left = Math.min(r.left, window.innerWidth - 280) + 'px'; p.style.top = (r.bottom + 4) + 'px';
  p.classList.add('on');
}
function hidePops(){ $$('.pop').forEach(p => p.classList.remove('on')); }
function buildTableGrid(){
  const g = $('#tablegrid'); let h = '';
  for(let r = 1; r <= 8; r++) for(let c = 1; c <= 10; c++) h += '<div data-r="' + r + '" data-c="' + c + '"></div>';
  g.innerHTML = h;
  g.onmouseover = e => {
    const d = e.target.closest('[data-r]'); if(!d) return;
    const R = +d.dataset.r, C = +d.dataset.c;
    g.querySelectorAll('div').forEach(x => x.classList.toggle('on', +x.dataset.r <= R && +x.dataset.c <= C));
    $('#tablelabel').textContent = C + ' × ' + R + ' table';
  };
  g.onclick = e => {
    const d = e.target.closest('[data-r]'); if(!d) return;
    hidePops(); exec('addTable', {rowCount: +d.dataset.r, columnCount: +d.dataset.c});
  };
}
const SYMBOLS = '© ® ™ ° ± × ÷ ≠ ≤ ≥ ≈ ∞ → ← ↑ ↓ ⇒ ↔ ✓ ✗ • … – § ¶ € £ ¥ µ π Σ Δ α β ½ ¼ ¾ ★ ☐ ☑'.split(' ');

/* ------------------------------------------------------------------ links */
async function followLink(href){
  if(!href) return;
  if(href.startsWith('#')){
    const id = decodeURIComponent(href.slice(1)).toLowerCase();
    const h = (S.navItems || []).findIndex(x => x.text.toLowerCase().replace(/[^\w\s-]/g, '').replace(/\s+/g, '-') === id);
    if(h >= 0) navGo(h); return;
  }
  const res = await call('open_external', href).catch(e => ({ok: false, error: e.message}));
  if(res.openDoc) openPath(res.openDoc);
  else if(!res.ok) toast(res.error || 'Could not open link');
}

/* ------------------------------------------------------------------ wiring */
function wire(){
  /* ribbon clicks must not steal the caret from the page */
  ['#ribbon', '#titlebar', '#tabs', '.pop'].forEach(sel => $$(sel).forEach(el =>
    el.addEventListener('mousedown', e => { if(e.target.closest('button,.style')) e.preventDefault(); })));

  $$('#tabs .tab').forEach(t => t.onclick = () => {
    if(t.dataset.tab === 'file'){ openBackstage('home'); return; }
    if(t.classList.contains('on') && !$('#ribbon').classList.contains('collapsed')){ $('#ribbon').classList.add('collapsed'); return; }
    $('#ribbon').classList.remove('collapsed');
    $$('#tabs .tab').forEach(x => x.classList.toggle('on', x === t));
    $$('.panel').forEach(p => p.classList.toggle('on', p.dataset.panel === t.dataset.tab));
  });
  $('#ribboncollapse').onclick = () => $('#ribbon').classList.toggle('collapsed');

  $$('[data-cmd]').forEach(b => b.onclick = () => exec(b.dataset.cmd));
  $$('#stylegallery .style').forEach(b => b.onclick = () => setStyle(+b.dataset.level));
  $('#b-undo').onclick = $('#qa-undo').onclick = () => exec('undo');
  $('#b-redo').onclick = $('#qa-redo').onclick = () => exec('redo');
  $('#qa-save').onclick = () => save();
  $('#b-clear').onclick = clearFormatting;
  $('#b-link').onclick = $('#i-link').onclick = insertLink;
  $('#b-find').onclick = () => openFind(false);
  $('#b-replace').onclick = () => openFind(true);
  $('#b-selall').onclick = () => exec('selectAll');
  $('#i-table').onclick = e => showPop('#tablepop', e.currentTarget);
  $('#i-image').onclick = insertPicture;
  $('#i-diagram').onclick = e => showPop('#diagrampop', e.currentTarget);
  $$('#diagrampop [data-dg]').forEach(b => b.onclick = () => { hidePops(); insertCodeBlock('mermaid', DIAGRAMS[b.dataset.dg]); toast('Diagram inserted. Read mode (Ctrl+Alt+R) shows it rendered.'); });
  $('#i-date').onclick = () => insertText(new Date().toLocaleString([], {year: 'numeric', month: 'long', day: 'numeric', hour: 'numeric', minute: '2-digit'}));
  $('#symbolgrid').innerHTML = SYMBOLS.map(s => '<button class="rb" data-sym="' + s + '">' + s + '</button>').join('');
  $('#i-symbol').onclick = e => showPop('#symbolpop', e.currentTarget);
  $$('#symbolgrid [data-sym]').forEach(b => b.onclick = () => { hidePops(); insertText(b.dataset.sym); });
  buildTableGrid();

  $$('.modebtn').forEach(b => b.onclick = () => setMode(b.dataset.mode));
  $('#v-page').onclick = $('#sb-page').onclick = () => setLayout('page');
  $('#v-web').onclick = $('#sb-web').onclick = () => setLayout('web');
  $('#sb-read').onclick = () => setMode(S.mode === 'read' ? (S.modeBeforeRead || 'ww') : 'read');
  $('#v-nav').onclick = () => toggleNav();
  $('#navclose').onclick = () => toggleNav(false);
  $('#navsearch').oninput = buildNav;
  $('#navlist').onclick = e => { const b = e.target.closest('.navitem'); if(b) navGo(+b.dataset.i); };
  $('#v-theme').onclick = () => setTheme(S.theme === 'dark' ? 'light' : 'dark');
  $('#v-zin').onclick = $('#sb-zin').onclick = () => setZoom(S.zoom + 10);
  $('#v-zout').onclick = $('#sb-zout').onclick = () => setZoom(S.zoom - 10);
  $('#v-z100').onclick = () => setZoom(100);
  $('#zoomrange').oninput = e => setZoom(+e.target.value);
  $('#autosaveswitch').onclick = () => setAutosave(!S.settings.autosave);
  $('#canvas').addEventListener('scroll', () => debounce('navspy', 80, updateNavActive));

  /* find panel */
  $('#findinput').oninput = () => { S.find.cur = -1; runFind(true); };
  $('#findinput').onkeydown = e => { if(e.key === 'Enter'){ e.preventDefault(); stepFind(e.shiftKey ? -1 : 1); } };
  $('#replinput').onkeydown = e => { if(e.key === 'Enter'){ e.preventDefault(); replaceOne(); } };
  $('#fcase').onchange = $('#fword').onchange = () => runFind(true);
  $('#findnext').onclick = () => stepFind(1);
  $('#findprev').onclick = () => stepFind(-1);
  $('#findclose').onclick = closeFind;
  $('#replone').onclick = replaceOne;
  $('#replall').onclick = replaceAll;
  $('#findtoggle').onclick = e => { e.preventDefault(); $('#findpanel').classList.toggle('replace'); };

  /* backstage */
  $('#bs-back').onclick = closeBackstage;
  $$('#bsnav [data-bs]').forEach(b => b.onclick = () => showBs(b.dataset.bs));
  $('#bs-new').onclick = newDoc;
  $('#bs-save').onclick = () => { closeBackstage(); save(); };
  $('#bs-saveas').onclick = () => { closeBackstage(); save({as: true}); };
  $('#bs-print').onclick = () => doPrint(false);

  /* links: Ctrl+click in the editor, plain click in read mode. Never navigate the app. */
  document.addEventListener('click', e => {
    const a = e.target.closest('a[href]');
    if(!a) { if(!e.target.closest('.pop') && !e.target.closest('#i-table,#i-diagram,#i-symbol')) hidePops(); return; }
    if(a.id === 'findtoggle') return;
    const inEditor = !!a.closest('#editor'), inReader = !!a.closest('#reader');
    if(!inEditor && !inReader) return;
    e.preventDefault();
    if(inReader || e.ctrlKey || e.metaKey) followLink(a.getAttribute('href'));
  }, true);
  $('#editor').addEventListener('mouseover', e => {
    const a = e.target.closest('a[href]'); if(a && !a.title) a.title = a.getAttribute('href') + '\nCtrl+click to follow';
  });
  document.addEventListener('dragover', e => e.preventDefault());
  document.addEventListener('drop', e => { if(!e.target.closest('#editor')) e.preventDefault(); });

  /* zoom with Ctrl+wheel */
  $('#canvas').addEventListener('wheel', e => {
    if(!e.ctrlKey) return; e.preventDefault(); setZoom(S.zoom + (e.deltaY < 0 ? 10 : -10));
  }, {passive: false});

  document.addEventListener('selectionchange', () => debounce('selcount', 120, updateCounts));
  window.addEventListener('keydown', onKey, true);
  window.addEventListener('beforeunload', () => { if(S.dirty) writeRecovery(); });
}

function onKey(e){
  if(S.modalOpen) return;
  const k = e.key, ctrl = e.ctrlKey || e.metaKey, lower = k.length === 1 ? k.toLowerCase() : k;
  const stop = () => { e.preventDefault(); e.stopPropagation(); };
  if(k === 'Escape'){
    if($('.pop.on')){ hidePops(); stop(); return; }
    if($('#backstage').classList.contains('on')){ closeBackstage(); stop(); return; }
    if(S.find.open){ closeFind(); stop(); return; }
    if(S.mode === 'read'){ setMode(S.modeBeforeRead || 'ww'); stop(); return; }
    return;
  }
  if(k === 'F12'){ stop(); save({as: true}); return; }
  if(k === 'Enter' && e.shiftKey && !ctrl && !e.altKey && isWW() && S.mode === 'ww' && e.target.closest && e.target.closest('#editor')){
    /* Shift+Enter: line break inside the paragraph, saved as a Markdown hard break */
    const v = wwView(), $f = v.state.selection.$from;
    if($f.parent.type.name === 'paragraph'){ stop(); v.dispatch(v.state.tr.insertText('\u2028\n').scrollIntoView()); return; }
  }
  if(k === 'F3'){ stop(); stepFind(e.shiftKey ? -1 : 1); return; }
  if(!ctrl) return;
  if(!e.shiftKey && !e.altKey && (k === 'Home' || k === 'End')){ stop(); caretTo(k === 'End'); return; }
  if(e.altKey && /^[0-6]$/.test(k)){ stop(); setStyle(+k); return; }
  if(e.altKey){
    if(lower === 'c'){ stop(); exec('codeBlock'); return; }
    if(lower === 'r'){ stop(); setMode(S.mode === 'read' ? (S.modeBeforeRead || 'ww') : 'read'); return; }
    if(lower === 'e'){ stop(); setMode('ww'); return; }
    return;
  }
  if(e.shiftKey){
    if(lower === 's'){ stop(); save({as: true}); return; }
    if(lower === 'x'){ stop(); exec('strike'); return; }
    if(lower === 'l'){ stop(); exec('bulletList'); return; }
    if(lower === 'n'){ stop(); setStyle(0); return; }
    if(lower === 'q'){ stop(); exec('blockQuote'); return; }
    if(lower === 'c'){ stop(); exec('code'); return; }
    if(lower === 'z'){ stop(); exec('redo'); return; }
    return;
  }
  switch(lower){
    case 's': stop(); save(); return;
    case 'o': stop(); openDialog(); return;
    case 'n': stop(); newDoc(); return;
    case 'p': stop(); doPrint(false); return;
    case 'f': stop(); openFind(false); return;
    case 'h': stop(); openFind(true); return;
    case 'k': stop(); insertLink(); return;
    case 'y': stop(); exec('redo'); return;
    case ' ': stop(); clearFormatting(); return;
    case '/': stop(); setMode(S.mode === 'md' ? 'ww' : 'md'); return;
    case '=': case '+': stop(); setZoom(S.zoom + 10); return;
    case '-': stop(); setZoom(S.zoom - 10); return;
    case '0': stop(); setZoom(100); return;
    case 'u': stop(); toast('Markdown has no underline. Use Bold or Italic.'); return;
    case 'l': case 'e': case 'r': case 'j': stop(); return;   /* Word alignment keys; Markdown has no alignment */
    case 'F1': stop(); $('#ribbon').classList.toggle('collapsed'); return;
  }
  if(k === 'F1'){ stop(); $('#ribbon').classList.toggle('collapsed'); }
}

/* ------------------------------------------------------------------ boot */
function bridgeFailed(detail){
  const w = $('#bridgewarn');
  w.innerHTML = '<b>The Python bridge has not connected.</b> Saving and opening will not work yet. '
    + 'If this persists, run <code>python mdedit.py --debug</code> and check the console.'
    + (detail ? ' Detail: ' + esc(detail) : '');
  w.classList.add('on');
}
let wired = false, started = false;
async function boot(){
  if(!wired){ wire(); wired = true; }
  if(started) return;
  if(!window.toastui || !window.toastui.Editor){
    bridgeFailed('the editor library (vendor/toastui-editor-all.min.js) did not load'); return;
  }
  if(!editor){ await createEditor(''); afterLoad(); }
  if(!api()) return;
  started = true;
  $('#bridgewarn').classList.remove('on');
  let res = {};
  try{ res = await call('startup'); }catch(e){ started = false; bridgeFailed(String(e)); return; }
  S.settings = res.settings || {}; S.recent = res.recent || []; S.version = res.version; S.settingsDir = res.settingsDir;
  document.documentElement.setAttribute('data-theme', S.settings.theme || 'light');
  setTheme(S.settings.theme || 'light');
  setZoom(S.settings.zoom || 100);
  setLayout(S.settings.layout || 'page');
  toggleNav(S.settings.showNav !== false);
  $('#autosaveswitch').classList.toggle('on', !!S.settings.autosave);
  $('#autosavestate').textContent = S.settings.autosave ? 'On' : 'Off';
  $$('.modebtn').forEach(b => b.classList.toggle('on', b.dataset.mode === S.mode));
  if(res.doc) await loadPayload(res.doc);
  else if(res.untitledRecovery){
    const r = await modal({title: 'Recovered document',
      body: 'MD Edit found an unsaved new document from ' + new Date(res.untitledRecovery.savedAt).toLocaleString() + '. Restore it?',
      buttons: [{label: 'Restore', value: 'restore', primary: true}, {label: 'Discard', value: 'discard'}]});
    if(r.button === 'restore'){ await createEditor(res.untitledRecovery.text); S.baseline = '\u0000'; setDirty(true); afterLoad(); }
    else if(r.button === 'discard') call('clear_recovery', null).catch(() => {});
  }
  if(res.error) toast('Startup warning: ' + res.error, 6000);
  S.ready = true;
}
if(document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
window.addEventListener('pywebviewready', boot);
let bootTries = 0;
const bootPoll = setInterval(() => {
  if(started){ clearInterval(bootPoll); return; }
  bootTries++;
  if(api()){ boot(); return; }
  if(bootTries === 8) bridgeFailed('still waiting for the Python bridge');
  if(bootTries >= 60) clearInterval(bootPoll);
}, 1000);
"""


def build_html(prefix: str) -> str:
    return expand_icons(HTML_SHELL).replace("__CSS__", CSS).replace("__PREFIX__", prefix)


# --------------------------------------------------------------------------
# local web server: serves the UI, the vendor libraries and the document's
# own folder (so relative image links render while editing)
# --------------------------------------------------------------------------

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer  # noqa: E402


class _Handler(BaseHTTPRequestHandler):
    server_version = "MDEdit"
    api: "Api" = None          # set by start_server
    token: str = ""
    serve_api: bool = False

    def log_message(self, *a):   # keep the console quiet
        pass

    def _send(self, code, body: bytes, ctype="text/plain; charset=utf-8", cache=False):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "max-age=3600" if cache else "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def _route(self):
        path = urlparse(self.path).path
        prefix = f"/t/{self.token}/"
        if not path.startswith(prefix):
            return None
        return unquote(path[len(prefix):])

    def do_GET(self):
        rest = self._route()
        if rest is None:
            return self._send(404, b"not found")
        try:
            if rest in ("", "index.html"):
                return self._send(200, build_html(f"/t/{self.token}/").encode("utf-8"),
                                  "text/html; charset=utf-8")
            if rest == "app.js":
                return self._send(200, JS.encode("utf-8"), "text/javascript; charset=utf-8")
            if rest.startswith("vendor/"):
                name = rest[len("vendor/"):]
                if name not in VENDOR_FILES:
                    return self._send(404, b"not found")
                p = get_vendor(name)
                if p is None:
                    return self._send(404, f"missing vendor file {name}".encode())
                ctype = "text/css; charset=utf-8" if name.endswith(".css") else "text/javascript; charset=utf-8"
                return self._send(200, p.read_bytes(), ctype, cache=True)
            if rest.startswith("doc/"):
                rel = rest[len("doc/"):]
                base = self.api.doc_dir() if self.api else Path.home()
                if is_network_path(rel):
                    return self._send(404, b"not found")
                target = (base / rel).resolve()
                if target.suffix.lower() not in IMAGE_EXTS or not target.is_file():
                    return self._send(404, b"not found")
                ctype = mimetypes.guess_type(target.name)[0] or "application/octet-stream"
                return self._send(200, target.read_bytes(), ctype)
        except Exception as e:
            return self._send(500, f"{type(e).__name__}: {e}".encode())
        return self._send(404, b"not found")

    def do_POST(self):
        rest = self._route()
        if rest is None or not self.serve_api or not rest.startswith("api/"):
            return self._send(404, b"not found")
        name = rest[4:]
        if name.startswith("_") or not hasattr(self.api, name):
            return self._send(404, b"no such method")
        try:
            n = int(self.headers.get("Content-Length") or 0)
            args = json.loads(self.rfile.read(n) or b"[]")
            out = getattr(self.api, name)(*args)
        except Exception as e:
            out = {"ok": False, "error": f"{type(e).__name__}: {e}"}
        return self._send(200, json.dumps(out).encode("utf-8"), "application/json")


def start_server(api, serve_api=False, port=0):
    token = secrets.token_urlsafe(16).replace("-", "a").replace("_", "b")
    handler = type("H", (_Handler,), {"api": api, "token": token, "serve_api": serve_api})
    srv = ThreadingHTTPServer(("127.0.0.1", port), handler)
    srv.daemon_threads = True
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}/t/{token}/"


# --------------------------------------------------------------------------
# JS-facing API
# --------------------------------------------------------------------------

def _dialog_kind(kind: str):
    import webview  # type: ignore
    fd = getattr(webview, "FileDialog", None)
    if fd is not None:
        return {"open": fd.OPEN, "save": fd.SAVE}[kind]
    return {"open": webview.OPEN_DIALOG, "save": webview.SAVE_DIALOG}[kind]


def _first(res):
    if not res:
        return None
    return res if isinstance(res, str) else res[0]


def same_path(a, b) -> bool:
    """True when both name the same file, also with a short (RUNNER~1) or differently cased Windows name."""
    return os.path.normcase(Path(a).resolve()) == os.path.normcase(Path(b).resolve())


class Api:
    def __init__(self, initial_path: str | None = None):
        # Plain data only (see the _WINDOW note at the top).
        self.path: str | None = None
        self.bom = False
        self.newline = "\n"
        self.mtime_ns: int | None = None
        self.dirty = False
        self.lossy_path: str | None = None   # a non-UTF-8 file that must not be overwritten
        self.initial_path = initial_path

    # -- helpers -----------------------------------------------------
    def doc_dir(self) -> Path:
        return Path(self.path).parent if self.path else Path.home()

    def _stat(self):
        try:
            return Path(self.path).stat().st_mtime_ns if self.path else None
        except Exception:
            return None

    def _save_dialog(self, default_name, types, directory=None):
        w = _win()
        if w is None:
            raise RuntimeError("No window available for the save dialog")
        res = w.create_file_dialog(_dialog_kind("save"), directory=str(directory or self.doc_dir()),
                                   save_filename=default_name, file_types=types)
        return _first(res)

    def _open_dialog(self, types, directory=None):
        w = _win()
        if w is None:
            raise RuntimeError("No window available for the file dialog")
        return _first(w.create_file_dialog(_dialog_kind("open"), directory=str(directory or self.doc_dir()),
                                           file_types=types))

    # -- lifecycle ---------------------------------------------------
    def ping(self):
        return {"ok": True, "app": APP_NAME, "version": VERSION}

    def startup(self):
        s = load_settings()
        out = {"ok": True, "settings": s, "recent": s.get("recent", []), "version": VERSION,
               "settingsDir": str(settings_dir()), "doc": None}
        try:
            if self.initial_path:
                out["doc"] = self.open_path(self.initial_path)
            else:
                rec = read_recovery(None)
                if rec and rec.get("text", "").strip():
                    out["untitledRecovery"] = {"text": rec["text"], "savedAt": rec.get("savedAt")}
        except Exception as e:
            out["error"] = f"{type(e).__name__}: {e}"
        return out

    def set_dirty(self, flag):
        self.dirty = bool(flag)
        return {"ok": True}

    def set_setting(self, key, value):
        if key not in DEFAULT_SETTINGS:
            return {"ok": False, "error": f"Unknown setting {key}"}
        s = load_settings()
        s[key] = value
        save_settings(s)
        return {"ok": True}

    # -- documents ---------------------------------------------------
    def new_doc(self):
        self.path, self.bom, self.newline, self.mtime_ns, self.dirty = None, False, "\n", None, False
        self.lossy_path = None
        return {"ok": True}

    def open_dialog(self):
        try:
            res = self._open_dialog(("Markdown and text (*.md;*.markdown;*.mdx;*.txt;*.mkd;*.mdown)",
                                     "All files (*.*)"))
        except Exception as e:
            return {"ok": False, "error": f"File dialog failed: {e}"}
        if not res:
            return {"cancelled": True}
        return self.open_path(res)

    def open_path(self, path):
        try:
            p = Path(path).resolve()
            if not p.is_file():
                return {"ok": False, "error": f"Not found: {path}"}
            info = read_doc(p)
        except Exception as e:
            return {"ok": False, "error": f"Could not read file: {type(e).__name__}: {e}"}
        self.path = str(p)
        self.bom, self.newline = info["bom"], info["newline"]
        self.mtime_ns = self._stat()
        self.dirty = False
        self.lossy_path = self.path if info["lossy"] else None
        out = {"ok": True, "path": self.path, "name": p.name, "text": info["text"],
               "recent": push_recent(self.path)}
        if info["lossy"]:
            out["warning"] = ("This file is not UTF-8 text, so some characters could not be read. "
                              "It will not be overwritten; use Save As to make a UTF-8 copy.")
        rec = read_recovery(self.path)
        if rec and rec.get("text") is not None and rec["text"].strip() != info["text"].strip():
            out["recovery"] = {"text": rec["text"], "savedAt": rec.get("savedAt")}
        elif rec:
            clear_recovery(self.path)
        return out

    def save(self, text, for_path=None, force=False):
        if not self.path:
            return {"ok": False, "error": "This document has not been saved yet"}
        if for_path and not same_path(for_path, self.path):
            return {"ok": False, "error": "Ignored a save for a document that is no longer open"}
        if self.lossy_path and os.path.normcase(self.path) == os.path.normcase(self.lossy_path):
            return {"ok": False, "error": "This file is not UTF-8. Saving over it would destroy "
                                          "characters; use Save As with a different name."}
        cur = self._stat()
        if not force and self.mtime_ns is not None and cur is not None and cur != self.mtime_ns:
            return {"ok": False, "conflict": True}
        try:
            write_doc(Path(self.path), text, self.newline, self.bom)
        except Exception as e:
            return {"ok": False, "error": f"{type(e).__name__}: {e}"}
        self.mtime_ns = self._stat()
        self.dirty = False
        clear_recovery(self.path)
        return {"ok": True, "path": self.path, "name": Path(self.path).name,
                "recent": push_recent(self.path)}

    def save_as(self, text, suggested=None):
        name = Path(self.path).name if self.path else f"{suggested or 'Document'}"
        if not name.lower().endswith(DOC_EXTS):
            name += ".md"
        try:
            target = self._save_dialog(name, ("Markdown (*.md)", "All files (*.*)"))
        except Exception as e:
            return {"ok": False, "error": f"Save dialog failed: {e}"}
        if not target:
            return {"cancelled": True}
        old, old_mtime = self.path, self.mtime_ns
        self.path = str(Path(target).resolve())
        if not Path(self.path).exists():
            self.mtime_ns = None
        else:
            self.mtime_ns = self._stat()      # user confirmed overwrite in the dialog
        res = self.save(text, None, force=True)
        if res.get("ok"):
            clear_recovery(old)
        else:
            # Still on the old document, so keep watching it for outside changes.
            self.path, self.mtime_ns = old, old_mtime
        return res

    # -- recovery ----------------------------------------------------
    def write_recovery(self, text, for_path=None):
        try:
            write_recovery(for_path or None, text)
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def clear_recovery(self, for_path=None):
        clear_recovery(for_path or None)
        return {"ok": True}

    # -- images ------------------------------------------------------
    def pick_image(self):
        if not self.path:
            return {"ok": False, "error": "Save the document first"}
        try:
            res = self._open_dialog(("Images (*.png;*.jpg;*.jpeg;*.gif;*.webp;*.bmp;*.svg)",
                                     "All files (*.*)"))
        except Exception as e:
            return {"ok": False, "error": f"File dialog failed: {e}"}
        if not res:
            return {"cancelled": True}
        try:
            rel = rel_or_copy_image(Path(res), Path(self.path))
            return {"ok": True, "src": md_url_path(rel), "alt": Path(res).stem}
        except Exception as e:
            return {"ok": False, "error": f"{type(e).__name__}: {e}"}

    def save_pasted_image(self, data_url, name=""):
        if not self.path:
            return {"ok": False, "error": "Save the document first"}
        try:
            m = re.match(r"data:image/([\w+.-]+);base64,", data_url or "")
            ext = {"jpeg": "jpg", "svg+xml": "svg"}.get(m.group(1), m.group(1)) if m else "png"
            doc = Path(self.path)
            folder = doc.parent / f"{doc.stem}_images"
            folder.mkdir(exist_ok=True)
            stem = re.sub(r"[^\w.-]+", "-", Path(name).stem).strip("-") if name and name != "image.png" else ""
            fname = f"{stem or 'pasted-' + datetime.now().strftime('%Y%m%d-%H%M%S')}.{ext}"
            target = unique_path(folder / fname)
            save_data_url(data_url, target)
            rel = target.relative_to(doc.parent).as_posix()
            return {"ok": True, "src": md_url_path(rel), "alt": target.stem}
        except Exception as e:
            return {"ok": False, "error": f"{type(e).__name__}: {e}"}

    # -- export ------------------------------------------------------
    def _export_target(self, ext, types):
        stem = Path(self.path).stem if self.path else "Document"
        return self._save_dialog(f"{stem}.{ext}", types)

    def export_docx(self, md, diagrams=None, html=None, target=None):
        try:
            target = target or self._export_target("docx", ("Word document (*.docx)",))
        except Exception as e:
            return {"ok": False, "error": f"Save dialog failed: {e}"}
        if not target:
            return {"cancelled": True}
        try:
            engine = export_docx(md, Path(target), self.doc_dir() if self.path else None,
                                 diagrams or [], load_settings().get("docxEngine", "auto"), html)
            return {"ok": True, "path": str(target), "name": Path(target).name, "engine": engine}
        except PermissionError:
            return {"ok": False, "error": f"{Path(target).name} is open in another program. Close it and try again."}
        except Exception as e:
            return {"ok": False, "error": f"{type(e).__name__}: {e}"}

    def export_html(self, body_html, title="", target=None):
        try:
            target = target or self._export_target("html", ("Web page (*.html)",))
        except Exception as e:
            return {"ok": False, "error": f"Save dialog failed: {e}"}
        if not target:
            return {"cancelled": True}
        try:
            html = build_export_html(body_html, title, self.doc_dir() if self.path else None)
            Path(target).write_text(html, encoding="utf-8")
            return {"ok": True, "path": str(target), "name": Path(target).name}
        except Exception as e:
            return {"ok": False, "error": f"{type(e).__name__}: {e}"}

    # -- misc --------------------------------------------------------
    def open_external(self, href):
        try:
            import webbrowser
            low = (href or "").strip().lower()
            if low.startswith(("http://", "https://", "mailto:")):
                webbrowser.open(href)
                return {"ok": True}
            if low.startswith(("javascript:", "data:", "vbscript:")):
                return {"ok": False, "error": "That link type is blocked"}
            if not self.path:
                return {"ok": False, "error": "Save the document first to follow relative links"}
            target = resolve_local(href, self.doc_dir())
            if target and target.exists():
                ext = target.suffix.lower()
                if ext in DOC_EXTS and target.is_file():
                    return {"ok": True, "openDoc": str(target.resolve())}
                if not target.is_dir() and target.resolve().suffix.lower() not in SAFE_LINK_EXTS:
                    return {"ok": False,
                            "error": f"Blocked: MD Edit does not launch {ext or 'this kind of'} files"}
                if hasattr(os, "startfile"):
                    os.startfile(str(target))  # type: ignore[attr-defined]
                else:
                    webbrowser.open(target.resolve().as_uri())
                return {"ok": True}
            return {"ok": False, "error": f"Not found: {href}"}
        except Exception as e:
            return {"ok": False, "error": f"{type(e).__name__}: {e}"}

    def copy_text(self, text):
        try:
            if os.name == "nt":
                subprocess.run(["clip"], input=text.encode("utf-16le"), check=True,
                               creationflags=0x08000000)
                return {"ok": True}
            return {"ok": False, "error": "Clipboard fallback is Windows only"}
        except Exception as e:
            return {"ok": False, "error": str(e)}


# --------------------------------------------------------------------------
# self test (headless)
# --------------------------------------------------------------------------

SAMPLE = """# Order Margin Model

Intro with **bold**, *italic*, ~~struck~~, `code` and a [link](https://example.com).

```mermaid
graph LR
  A[raw] --> B[clean]
```

## Inputs

| Source | Table |
|---|---|
| Shop | `raw.orders` |

1. First
2. Second
    - nested bullet

- [ ] open task
- [x] done task

> Orders without a settled invoice are excluded.

```sql
SELECT 1;
```

![pic](pic.png)

---
"""

PNG_1PX = ("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAA"
           "AABJRU5ErkJggg==")


def selftest() -> int:
    ok = True

    def check(label, cond, extra=""):
        nonlocal ok
        print(("  PASS  " if cond else "  FAIL  ") + label + (f"  {extra}" if extra else ""))
        if not cond:
            ok = False

    print(f"{APP_NAME} {VERSION} self-test\n")
    global settings_dir
    real_settings_dir = settings_dir
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        sd = td / "settings"
        sd.mkdir()
        settings_dir = lambda: sd  # noqa: E731  (isolate from the real ~/.mdedit)
        try:
            print("file io")
            f = td / "crlf.md"
            f.write_bytes(b"\xef\xbb\xbf# T\r\n\r\nline\r\n")
            info = read_doc(f)
            check("BOM detected", info["bom"])
            check("CRLF detected", info["newline"] == "\r\n")
            check("text normalised to LF", "\r" not in info["text"])
            write_doc(f, info["text"] + "more\n", info["newline"], info["bom"])
            raw = f.read_bytes()
            check("BOM preserved on save", raw.startswith(b"\xef\xbb\xbf"))
            check("CRLF preserved on save", b"more\r\n" in raw and raw.count(b"\r\n") == raw.count(b"\n"))
            check(".bak written", (td / "crlf.md.bak").exists())

            print("\nrecovery")
            write_recovery(str(f), "draft text")
            check("recovery written", (read_recovery(str(f)) or {}).get("text") == "draft text")
            clear_recovery(str(f))
            check("recovery cleared", read_recovery(str(f)) is None)

            print("\napi round trip")
            api = Api()
            doc = td / "spec.md"
            doc.write_text(SAMPLE, encoding="utf-8")
            (td / "pic.png").write_bytes(base64.b64decode(PNG_1PX))
            r = api.open_path(str(doc))
            check("open_path ok", r.get("ok") and r["text"] == SAMPLE)
            opened = r["path"]
            r = api.save(SAMPLE + "\nAppended.\n", str(doc))   # may be a short Windows name for the same file
            check("save ok", r.get("ok"), str(r.get("error", "")))
            time.sleep(0.05)
            doc.write_text("changed elsewhere", encoding="utf-8")
            os.utime(doc, ns=(time.time_ns(), time.time_ns() + 5_000_000_000))
            r = api.save("mine", str(doc))
            check("external change detected", r.get("conflict") is True)
            r = api.save("mine", str(doc), True)
            check("forced save ok", r.get("ok") and doc.read_text() == "mine")
            api.write_recovery("unsaved edit", opened)
            r = api.open_path(str(doc))
            check("recovery offered on open", r.get("recovery", {}).get("text") == "unsaved edit")
            doc.write_text(SAMPLE, encoding="utf-8")
            api.open_path(str(doc))

            print("\nsafety")
            latin = td / "latin.md"
            latin.write_bytes(b"caf\xe9\n")
            api2 = Api()
            r = api2.open_path(str(latin))
            check("non-UTF-8 file warns", bool(r.get("warning")))
            r = api2.save("cafe\n", str(latin.resolve()))
            check("non-UTF-8 file is not overwritten",
                  r.get("ok") is False and latin.read_bytes() == b"caf\xe9\n")
            (td / "run.bat").write_text("x", encoding="utf-8")
            check("link to a script is not launched", api.open_external("run.bat").get("ok") is False)
            check("network link blocked", api.open_external("//server/share/x.pdf").get("ok") is False)
            nested = "````markdown\n```mermaid\nA\n```\n````\n\n```mermaid\nB\n```\n"
            swapped = replace_mermaid(nested, ["d.png"])
            check("diagram picture goes to the real fence",
                  "```mermaid\nA" in swapped and "```mermaid\nB" not in swapped)

            kept = td / "kept.md"
            kept.write_text("one\n", encoding="utf-8")
            api3 = Api()
            api3.open_path(str(kept))
            api3._save_dialog = lambda *a: str(td / "no such folder" / "x.md")
            blocker = td / "no such folder"
            blocker.write_text("a file, so nothing can be saved inside it", encoding="utf-8")
            r = api3.save_as("mine\n")
            check("failed save as keeps the old document", r.get("ok") is False and api3.path == str(kept.resolve()))
            kept.write_text("changed by another program\n", encoding="utf-8")
            os.utime(kept, (1, 1))
            r = api3.save("mine\n")
            check("outside change still noticed after a failed save as",
                  bool(r.get("conflict")) and kept.read_text(encoding="utf-8").startswith("changed"))
            check("front matter removed", strip_front_matter("---\na: 1\n---\nText\n") == "Text\n")
            check("empty front matter does not swallow text",
                  strip_front_matter("---\n---\nText\n\n---\nEnd\n") == "Text\n\n---\nEnd\n")

            print("\nimages")
            odd = "Sprint #4 (100%25)_images/a b.png"
            check("odd picture names survive the link", resolve_local(md_url_path(odd), td) == td / odd)
            outside = Path(tempfile.mkdtemp())
            (outside / "x y.png").write_bytes(base64.b64decode(PNG_1PX))
            rel = rel_or_copy_image(outside / "x y.png", doc)
            check("outside image copied beside doc", rel == "spec_images/x y.png", rel)
            check("url-encoded for markdown", md_url_path(rel) == "spec_images/x%20y.png")
            shutil.rmtree(outside, ignore_errors=True)
            check("inside image referenced in place", rel_or_copy_image(td / "pic.png", doc) == "pic.png")
            r = api.save_pasted_image("data:image/png;base64," + PNG_1PX, "image.png")
            check("pasted image saved", r.get("ok") and (td / r["src"]).exists(), str(r))

            print("\nhtml export")
            out = td / "out.html"
            r = api.export_html('<h1>T</h1><p><img src="pic.png" alt="p"></p>', "T", str(out))
            html = out.read_text(encoding="utf-8")
            check("html written", r.get("ok"))
            check("image embedded as data uri", 'src="data:image/png;base64,' in html)
            check("standalone document", html.startswith("<!DOCTYPE html>") and "<style>" in html)

            print("\nmermaid swap")
            swapped = replace_mermaid(SAMPLE, [str(td / "d 1.png")])
            check("fence replaced by image", "![Diagram 1](" in swapped and "graph LR" not in swapped)
            check("other fences untouched", "SELECT 1;" in swapped)
            check("no image -> fence kept", "graph LR" in replace_mermaid(SAMPLE, [None]))

            print("\nword export")
            try:
                import docx  # type: ignore  # noqa: F401
                have_docx = True
            except ImportError:
                have_docx = False
            if have_docx:
                out = td / "builtin.docx"
                eng = export_docx(SAMPLE, out, td, ["data:image/png;base64," + PNG_1PX], "builtin")
                d = docx.Document(str(out))
                texts = [p.text for p in d.paragraphs]
                styles = [p.style.name for p in d.paragraphs]
                check("builtin engine used", eng == "builtin")
                check("heading 1 styled", "Heading 1" in styles)
                check("bullets styled", any(s.startswith("List Bullet") for s in styles))
                check("numbering styled", any(s.startswith("List Number") for s in styles))
                check("nested list level", any(s in ("List Bullet 2",) for s in styles), str(sorted(set(styles))))
                check("task boxes rendered", any("☐" in t for t in texts) and any("☑" in t for t in texts))
                check("table exported", len(d.tables) == 1 and d.tables[0].cell(1, 0).text == "Shop")
                check("code block kept", any("SELECT 1;" in t for t in texts))
                check("strikethrough run", any(r.font.strike for p in d.paragraphs for r in p.runs))
                check("images embedded", len(d.inline_shapes) >= 2, str(len(d.inline_shapes)))
                check("hyperlink present", "example.com" in "".join(
                    rel.target_ref for rel in d.part.rels.values() if rel.is_external))
                toast_html = ('<h2>T</h2><ul><li class="task-list-item checked" data-task="true"><p>done</p></li>'
                              '<li class="task-list-item" data-task="true"><p>todo</p></li></ul>'
                              '<table><thead><tr><th><p>A</p></th></tr></thead><tbody><tr><td><p>1</p></td></tr></tbody></table>'
                              '<p><br></p><div data-language="sql" class="toastui-editor-ww-code-block"><pre><code>SELECT 2;</code></pre></div>'
                              '<p><img src="pic.png" alt="p"><br></p>')
                out = td / "toast.docx"
                export_docx("ignored", out, td, [], "builtin", toast_html)
                d = docx.Document(str(out))
                texts = [p.text for p in d.paragraphs]
                check("editor html: task items on one line", "\u2611 done" in texts and "\u2610 todo" in texts, str(texts))
                check("editor html: table cell text", d.tables[0].cell(1, 0).text == "1")
                check("editor html: code block", "SELECT 2;" in texts)
                check("editor html: no empty placeholder paragraphs", "" not in texts[:3])
                check("editor html: image embedded", len(d.inline_shapes) == 1)
            else:
                print("  SKIP  python-docx not installed")
            if find_pandoc():
                out = td / "pandoc.docx"
                eng = export_docx(SAMPLE, out, td, ["data:image/png;base64," + PNG_1PX], "pandoc")
                check("pandoc export", eng == "pandoc" and out.stat().st_size > 2000)
            else:
                print("  SKIP  pandoc not on PATH")

            print("\nlocal server")
            import urllib.request
            import urllib.error
            api.open_path(str(doc))
            srv, url = start_server(api, serve_api=True)
            try:
                def get(u):
                    try:
                        with urllib.request.urlopen(u, timeout=5) as resp:
                            return resp.status, resp.read()
                    except urllib.error.HTTPError as e:
                        return e.code, b""
                st, body = get(url)
                check("index served", st == 200 and b"<base href=" in body)
                st, body = get(url + "app.js")
                check("app.js served", st == 200 and b"createEditor" in body)
                st, _ = get(url + "doc/pic.png")
                check("document image served", st == 200)
                st, _ = get(url + "doc/spec.md")
                check("non-image refused", st == 404)
                st, _ = get(url.replace(url.split("/t/")[1].split("/")[0], "wrongtoken"))
                check("wrong token refused", st == 404)
                vend = find_vendor("toastui-editor-all.min.js")
                if vend:
                    st, _ = get(url + "vendor/toastui-editor-all.min.js")
                    check("editor library served", st == 200)
                else:
                    print("  WARN  vendor/toastui-editor-all.min.js not found next to the script")
            finally:
                srv.shutdown()
        finally:
            settings_dir = real_settings_dir

    print("\n" + ("ALL CHECKS PASSED" if ok else "SOME CHECKS FAILED"))
    return 0 if ok else 1


# --------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------

def main() -> int:
    ap = argparse.ArgumentParser(description=f"{APP_NAME} {VERSION}")
    ap.add_argument("path", nargs="?", help="markdown file to open")
    ap.add_argument("--selftest", action="store_true", help="run headless checks and exit")
    ap.add_argument("--debug", action="store_true", help="open the webview devtools")
    ap.add_argument("--serve", action="store_true",
                    help="no window: serve the editor to a browser (testing; dialogs disabled)")
    ap.add_argument("--port", type=int, default=0, help="port for --serve")
    args = ap.parse_args()

    if args.selftest:
        return selftest()

    initial = None
    if args.path:
        p = Path(args.path)
        if p.exists():
            initial = str(p.resolve())
        else:
            print(f"Not found: {args.path}", file=sys.stderr)

    missing = [n for n in VENDOR_FILES if n != "mermaid.min.js" and find_vendor(n) is None]
    if missing:
        print("Editor library not found next to the script; trying a one-time download:\n  "
              + ", ".join(missing), file=sys.stderr)
        for n in missing:
            if download_vendor(n) is None:
                print(f"  could not get {n}. Put it in {Path(__file__).resolve().parent / 'vendor'}",
                      file=sys.stderr)

    api = Api(initial)

    if args.serve:
        srv, url = start_server(api, serve_api=True, port=args.port)
        print(f"Serving {APP_NAME} at {url}?serve=1   (Ctrl+C to stop)")
        try:
            while True:
                time.sleep(3600)
        except KeyboardInterrupt:
            srv.shutdown()
        return 0

    try:
        import webview  # type: ignore
    except ImportError:
        print("pywebview is not installed.\n\n    pip install pywebview markdown pygments python-docx\n",
              file=sys.stderr)
        return 1

    srv, url = start_server(api)
    global _WINDOW
    window = webview.create_window(
        APP_NAME, url=url, js_api=api, width=1440, height=940, min_size=(900, 600),
        text_select=True, confirm_close=False,
    )
    _WINDOW = window

    def on_closing():
        if not api.dirty:
            return True
        name = Path(api.path).name if api.path else "This document"
        try:
            return bool(window.create_confirmation_dialog(
                APP_NAME, f"{name} has unsaved changes.\n\nClose without saving? "
                          "A recovery copy, up to a few seconds old, is offered the next "
                  "time you open it."))
        except Exception:
            return True

    try:
        window.events.closing += on_closing
    except Exception:
        pass

    try:
        webview.start(debug=args.debug, private_mode=False)
    except TypeError:
        webview.start(debug=args.debug)
    except Exception:
        traceback.print_exc()
        return 1
    finally:
        srv.shutdown()
    return 0


if __name__ == "__main__":
    sys.exit(main())
