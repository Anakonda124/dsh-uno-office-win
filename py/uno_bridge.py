#!/usr/bin/env python3
"""uno_bridge.py — LibreOffice UNO command dispatcher for dsh-uno-office-win.

Usage: uno_bridge.py <command>   (payload JSON on stdin, result JSON on stdout)

Commands:
  status                 runtime + soffice connectivity report
  shutdown               terminate the shared headless soffice instance
  create                 create a new document from a structured spec
  read                   read document content (text/outline/cells)
  edit                   apply a list of edit operations
  convert                export/convert to another format
  review_export          copy a working doc into a review draft for human editing
  review_import          re-open a human-edited draft and validate it

Windows-ready fork of dsh-uno-office (MIT). Adds: LibreOffice discovery on
Windows, an isolated soffice user profile, and a Writer renderer with full
character/paragraph/table/list/header/footer/TOC/image formatting.
"""
import io
import json
import os
import shutil
import subprocess
import sys
import time

import uno
from com.sun.star.beans import PropertyValue

# On Windows stdout/stderr default to the ANSI code page (cp1251 and friends).
# That breaks the bridge twice: silently for Cyrillic (Node decodes the cp1251
# bytes as UTF-8 and gets U+FFFD) and fatally for characters outside the code
# page (Σ, Δ, λ, ≤, ≥, → …). stdin is already read as UTF-8, so force the same
# for the output side.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

HOME = os.path.expanduser("~")
STATE_DIR = os.path.join(HOME, ".dsh", "office-kit")
PROFILE_DIR = os.environ.get("DSH_UNO_PROFILE") or os.path.join(STATE_DIR, "uno-profile")
HOST = "127.0.0.1"
PORT = int(os.environ.get("DSH_UNO_PORT", "2002"))
CONNECT_TIMEOUT_S = 90

SOFFICE_CANDIDATES = [
    os.environ.get("DSH_UNO_SOFFICE"),
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "LibreOffice", "program", "soffice.exe"),
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/lib/libreoffice/program/soffice",
    "soffice",
]

# ---------------------------------------------------------------- helpers


def _emit(data):
    """Write one JSON document to stdout, immune to a non-UTF-8 console."""
    text = json.dumps(data, ensure_ascii=False)
    try:
        sys.stdout.write(text)
    except UnicodeEncodeError:
        sys.stdout.write(json.dumps(data, ensure_ascii=True))


def _fail(msg):
    _emit({"ok": False, "error": msg})
    sys.stdout.write("\n")
    sys.exit(0)


def _props(**kw):
    out = []
    for k, v in kw.items():
        p = PropertyValue()
        p.Name = k
        p.Value = v
        out.append(p)
    return tuple(out)


def _setp(obj, name, value):
    """Best-effort property assignment; unknown/unsupported props are ignored."""
    try:
        obj.setPropertyValue(name, value)
        return True
    except Exception:
        return False


def _getp(obj, name, default=None):
    try:
        return obj.getPropertyValue(name)
    except Exception:
        return default


def _val_cm(cm):
    """Centimetres -> 1/100 mm."""
    return int(round(float(cm) * 1000))


def _pt(value):
    """Points -> 1/100 mm."""
    return int(round(float(value) * 35.2778))


def _color(value):
    if value is None:
        return None
    if isinstance(value, int):
        return value
    text = str(value).strip().lstrip("#")
    if len(text) == 6:
        try:
            return int(text, 16)
        except ValueError:
            return None
    return None


# ---------------------------------------------------------------- soffice


def _registry_soffice():
    if os.name != "nt":
        return None
    try:
        import winreg
    except Exception:
        return None
    keys = (
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\UNO\InstallPath"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\LibreOffice\UNO\InstallPath"),
    )
    for root, key in keys:
        try:
            with winreg.OpenKey(root, key) as handle:
                path, _ = winreg.QueryValueEx(handle, "")
            exe = os.path.join(path, "soffice.exe")
            if os.path.exists(exe):
                return exe
        except OSError:
            continue
    return None


def find_soffice():
    for cand in SOFFICE_CANDIDATES:
        if not cand:
            continue
        if os.path.isabs(cand) or cand.startswith("/"):
            if os.path.exists(cand):
                return cand
        else:
            found = shutil.which(cand)
            if found:
                return found
    return _registry_soffice()


def _resolve(ctx_local):
    resolver = ctx_local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", ctx_local)
    url = "uno:socket,host=%s,port=%d;urp;StarOffice.ComponentContext" % (HOST, PORT)
    return resolver, resolver.resolve(url)


def _try_resolve():
    local = uno.getComponentContext()
    try:
        _, ctx = _resolve(local)
        return ctx
    except Exception:
        return None


def _launch_soffice(soffice):
    os.makedirs(PROFILE_DIR, exist_ok=True)
    args = [
        soffice,
        "--headless",
        "--invisible",
        "--norestore",
        "--nodefault",
        "--nologo",
        "--nofirststartwizard",
        "-env:UserInstallation=" + uno.systemPathToFileUrl(PROFILE_DIR),
        "--accept=socket,host=%s,port=%d;urp;" % (HOST, PORT),
    ]
    kwargs = {"stdout": subprocess.DEVNULL, "stderr": subprocess.DEVNULL, "stdin": subprocess.DEVNULL}
    if os.name == "nt":
        # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP: the headless server must
        # outlive this short-lived bridge process.
        kwargs["creationflags"] = 0x00000008 | 0x00000200
    else:
        kwargs["start_new_session"] = True
    subprocess.Popen(args, **kwargs)


def connect():
    """Connect to a headless soffice (isolated profile), launching one if needed."""
    ctx = _try_resolve()
    if ctx is not None:
        return ctx
    soffice = find_soffice()
    if not soffice:
        _fail("soffice executable not found; install LibreOffice or set DSH_UNO_SOFFICE")
    _launch_soffice(soffice)
    LAUNCHED.append(True)
    deadline = time.time() + CONNECT_TIMEOUT_S
    last = None
    while time.time() < deadline:
        ctx = _try_resolve()
        if ctx is not None:
            return ctx
        time.sleep(0.5)
    _fail("could not connect to headless soffice at port %d: %s "
          "(if LibreOffice is already running, close it or set DSH_UNO_PORT)" % (PORT, last))


def get_desktop(ctx):
    return ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


def path_to_url(path):
    return uno.systemPathToFileUrl(os.path.abspath(os.path.expanduser(path)))


def open_doc(ctx, path, hidden=True):
    p = os.path.expanduser(path)
    url = path_to_url(p)
    if not os.path.exists(p):
        _fail("file not found: %s" % path)
    desktop = get_desktop(ctx)
    doc = desktop.loadComponentFromURL(url, "_blank", 0, _props(Hidden=hidden))
    if doc is None:
        # A live or stale lock file (document open in another LibreOffice) makes
        # the hidden load fail instead of falling back to read-only mode.
        doc = desktop.loadComponentFromURL(url, "_blank", 0,
                                           _props(Hidden=hidden, ReadOnly=True))
    if doc is None:
        lock = os.path.join(os.path.dirname(os.path.abspath(p)),
                            ".~lock.%s#" % os.path.basename(p))
        hint = (". A lock file is present (%s): close the other LibreOffice window "
                "or delete the stale lock file" % lock) if os.path.exists(lock) else ""
        _fail("cannot open document: %s%s" % (path, hint))
    return doc


FILTERS = {
    "pdf": {"swriter": "writer_pdf_Export", "scalc": "calc_pdf_Export",
            "simpress": "impress_pdf_Export", "sdraw": "draw_pdf_Export"},
    "docx": {"swriter": "MS Word 2007 XML"},
    "xlsx": {"scalc": "Calc MS Excel 2007 XML"},
    "pptx": {"simpress": "Impress MS PowerPoint 2007 XML"},
    "odt": {"swriter": "writer8"},
    "ods": {"scalc": "calc8"},
    "odp": {"simpress": "impress8"},
    "html": {"swriter": "HTML (StarWriter)", "scalc": "HTML (StarCalc)"},
    "csv": {"scalc": "Text - txt - csv (StarCalc)"},
    "txt": {"swriter": "Text (encoded)"},
}
DOC_FACTORIES = {
    "docx": "private:factory/swriter", "odt": "private:factory/swriter",
    "xlsx": "private:factory/scalc", "ods": "private:factory/scalc",
    "pptx": "private:factory/simpress", "odp": "private:factory/simpress",
}


def doc_kind(doc):
    for s in doc.SupportedServiceNames:
        if s.startswith("com.sun.star.sheet."):
            return "scalc"
        if s.startswith("com.sun.star.presentation."):
            return "simpress"
        if s.startswith("com.sun.star.text."):
            return "swriter"
    return "unknown"


def save_as(doc, path, fmt=None):
    path = os.path.abspath(os.path.expanduser(path))
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    kind = doc_kind(doc)
    filter_name = None
    if fmt:
        filter_name = FILTERS.get(fmt, {}).get(kind)
        if not filter_name:
            _fail("no export filter for format=%s doc-kind=%s" % (fmt, kind))
    else:
        ext = os.path.splitext(path)[1].lstrip(".").lower()
        filter_name = FILTERS.get(ext, {}).get(kind)
    try:
        doc.storeToURL(path_to_url(path), _props(FilterName=filter_name) if filter_name else _props())
    except Exception as exc:
        raise RuntimeError(
            "could not save %s: %s (is the target file open in Word/LibreOffice?)" % (path, exc))
    return path


def _coerce(rows):
    """Turn numeric-looking strings into floats so setDataArray makes real numbers."""
    def conv(c):
        if isinstance(c, str):
            try:
                return float(c)
            except ValueError:
                return c
        return c
    return tuple(tuple(conv(c) for c in r) for r in rows)


# ---------------------------------------------------------------- writer core

ALIGN = {"left": 0, "right": 1, "block": 2, "justify": 2, "center": 3, "centre": 3}
PAGE_SIZES = {"A4": (21.0, 29.7), "A3": (29.7, 42.0), "A5": (14.8, 21.0),
              "Letter": (21.59, 27.94), "Legal": (21.59, 35.56)}
PARAGRAPH_BREAK = 0
BREAK_PAGE_BEFORE = 4
MD_HEADING = {"#": "Heading 1", "##": "Heading 2", "###": "Heading 3", "####": "Heading 4"}


def _end_cursor(doc):
    cur = doc.Text.createTextCursor()
    cur.gotoEnd(False)
    return cur


def _font_slant(italic):
    return uno.Enum("com.sun.star.awt.FontSlant", "ITALIC" if italic else "NONE")


def _line_spacing(value):
    spacing = uno.createUnoStruct("com.sun.star.style.LineSpacing")
    if isinstance(value, str):
        text = value.strip().lower()
        value = 2.0 if text in ("double", "2", "2.0") else 1.0
    spacing.Mode = 0  # LineSpacingMode.PROP (pyuno accepts the ordinal)
    spacing.Height = int(round(float(value) * 100))
    return spacing


def fixed_line_spacing(height_units):
    spacing = uno.createUnoStruct("com.sun.star.style.LineSpacing")
    spacing.Mode = 3  # LineSpacingMode.FIX
    spacing.Height = int(height_units)
    return spacing


def header_line_height(spec):
    """Deterministic single-line height for a header/footer paragraph."""
    if spec.get("height_cm") is not None:
        return _val_cm(spec["height_cm"])
    size = float((spec.get("font") or {}).get("size_pt") or 12)
    return _pt(size * 1.25)


def apply_font(obj, spec):
    if not spec:
        return
    if spec.get("name"):
        _setp(obj, "CharFontName", str(spec["name"]))
    if spec.get("size_pt") is not None:
        _setp(obj, "CharHeight", float(spec["size_pt"]))
    if "bold" in spec:
        _setp(obj, "CharWeight", 150.0 if spec["bold"] else 100.0)
    if "italic" in spec:
        _setp(obj, "CharPosture", _font_slant(bool(spec["italic"])))
    if "underline" in spec:
        value = spec["underline"]
        if value in (False, None, "none"):
            _setp(obj, "CharUnderline", 0)
        else:
            _setp(obj, "CharUnderline", 2 if str(value) == "double" else 1)
    if "strikeout" in spec:
        _setp(obj, "CharStrikeout", 1 if spec["strikeout"] else 0)
    if spec.get("color"):
        color = _color(spec["color"])
        if color is not None:
            _setp(obj, "CharColor", color)
    if spec.get("highlight"):
        color = _color(spec["highlight"])
        if color is not None:
            _setp(obj, "CharBackColor", color)
    if spec.get("uppercase"):
        _setp(obj, "CharCaseMap", uno.Enum("com.sun.star.style.CaseMap", "UPPERCASE"))
    if "small_caps" in spec:
        _setp(obj, "CharCaseMap", uno.Enum(
            "com.sun.star.style.CaseMap", "SMALLCAPS" if spec["small_caps"] else "NONE"))
    if spec.get("superscript"):
        _setp(obj, "CharEscapement", 33)
        _setp(obj, "CharEscapementHeight", 58)
    if spec.get("subscript"):
        _setp(obj, "CharEscapement", -33)
        _setp(obj, "CharEscapementHeight", 58)


def reset_font(obj):
    """Clear direct character formatting so one run cannot leak into the next."""
    _setp(obj, "CharWeight", 100.0)
    _setp(obj, "CharPosture", uno.Enum("com.sun.star.awt.FontSlant", "NONE"))
    _setp(obj, "CharUnderline", 0)
    _setp(obj, "CharStrikeout", 0)
    _setp(obj, "CharColor", -1)
    _setp(obj, "CharBackColor", -1)
    _setp(obj, "CharEscapement", 0)
    _setp(obj, "CharEscapementHeight", 100)
    try:
        _setp(obj, "CharCaseMap", uno.Enum("com.sun.star.style.CaseMap", "NONE"))
    except Exception:
        _setp(obj, "CharCaseMap", 0)


def apply_para(obj, spec):
    if not spec:
        return
    if "align" in spec:
        _setp(obj, "ParaAdjust", ALIGN.get(str(spec["align"]).lower(), 0))
    if "line_spacing" in spec:
        _setp(obj, "ParaLineSpacing", _line_spacing(spec["line_spacing"]))
    if spec.get("space_before_pt") is not None:
        _setp(obj, "ParaTopMargin", _pt(spec["space_before_pt"]))
    if spec.get("space_after_pt") is not None:
        _setp(obj, "ParaBottomMargin", _pt(spec["space_after_pt"]))
    if spec.get("first_line_indent_cm") is not None:
        _setp(obj, "ParaFirstLineIndent", _val_cm(spec["first_line_indent_cm"]))
    if spec.get("left_indent_cm") is not None:
        _setp(obj, "ParaLeftMargin", _val_cm(spec["left_indent_cm"]))
    if spec.get("right_indent_cm") is not None:
        _setp(obj, "ParaRightMargin", _val_cm(spec["right_indent_cm"]))
    if "keep_with_next" in spec:
        _setp(obj, "ParaKeepTogether", bool(spec["keep_with_next"]))


def page_style(doc, name=None):
    family = doc.StyleFamilies.getByName("PageStyles")
    if name and family.hasByName(name):
        return family.getByName(name)
    return family.getByName("Standard")


def apply_page(doc, spec):
    if not spec:
        return
    style = page_style(doc)
    size = spec.get("size")
    if size in PAGE_SIZES:
        width, height = PAGE_SIZES[size]
        if str(spec.get("orientation", "portrait")).lower() == "landscape":
            width, height = height, width
        _setp(style, "Width", _val_cm(width))
        _setp(style, "Height", _val_cm(height))
    margins = spec.get("margins_cm") or {}
    for key, prop in (("top", "TopMargin"), ("bottom", "BottomMargin"),
                      ("left", "LeftMargin"), ("right", "RightMargin")):
        if margins.get(key) is not None:
            _setp(style, prop, _val_cm(margins[key]))


def sync_page_margins(doc, page):
    """Translate Word-style margins into Writer's page-style model.

    Writer places the header at TopMargin and the body at
    TopMargin + HeaderHeight + HeaderBodyDistance; the Word export writes
    w:header = TopMargin and w:top = that sum. To keep the user-facing value
    (body top margin) exact we shift TopMargin to the header edge distance and
    derive HeaderBodyDistance from the measured header height.
    """
    if not page:
        return
    style = page_style(doc)
    margins = page.get("margins_cm") or {}
    if _getp(style, "HeaderIsOn", False):
        edge = _val_cm(page.get("header_cm", 1.0))
        height = int(_getp(style, "HeaderHeight", 0) or 0)
        body = _val_cm(margins.get("top", 2.0))
        _setp(style, "TopMargin", edge)
        _setp(style, "HeaderBodyDistance", max(0, body - edge - height))
    if _getp(style, "FooterIsOn", False):
        edge = _val_cm(page.get("footer_cm", 1.0))
        height = int(_getp(style, "FooterHeight", 0) or 0)
        body = _val_cm(margins.get("bottom", 2.0))
        _setp(style, "BottomMargin", edge)
        _setp(style, "FooterBodyDistance", max(0, body - edge - height))


def _fill_header_footer(doc, spec, header):
    if not spec:
        return
    style = page_style(doc)
    text_name = "HeaderText" if header else "FooterText"
    flag = "HeaderIsOn" if header else "FooterIsOn"
    has_content = bool(spec.get("text")) or bool(spec.get("page_number"))
    _setp(style, flag, has_content)
    if not has_content:
        return
    try:
        target = style.getPropertyValue(text_name)
    except Exception:
        return
    target.setString("")
    cur = target.createTextCursor()
    cur.gotoEnd(False)
    _setp(cur, "ParaAdjust", ALIGN.get(str(spec.get("align", "left")).lower(), 0))
    apply_font(cur, spec.get("font") or {})
    # Writer does not expose the laid-out header height, but the DOCX export
    # adds the real text height to the top margin. Pin a fixed line height so
    # the value we account for in sync_page_margins is exact.
    height = header_line_height(spec)
    _setp(cur, "ParaLineSpacing", fixed_line_spacing(height))
    _setp(style, "HeaderHeight" if header else "FooterHeight", height)
    if spec.get("separator_line"):
        _setp(cur, "BottomBorder", _border_line(spec))
        _setp(cur, "BottomBorderDistance", _val_cm(0.1))
    if spec.get("text"):
        target.insertString(cur, str(spec["text"]), False)
    if spec.get("page_number"):
        if spec.get("text"):
            target.insertString(cur, " ", False)
        field = doc.createInstance("com.sun.star.text.TextField.PageNumber")
        _setp(field, "NumberingType", 4)  # ARABIC
        target.insertTextContent(cur, field, False)


def ensure_style(doc, spec):
    name = spec.get("name")
    if not name:
        return
    family = doc.StyleFamilies.getByName("ParagraphStyles")
    if family.hasByName(name):
        style = family.getByName(name)
    else:
        style = doc.createInstance("com.sun.star.style.ParagraphStyle")
        family.insertByName(name, style)
    if spec.get("based_on"):
        try:
            style.ParentStyle = spec["based_on"]
        except Exception:
            pass
    if spec.get("next"):
        try:
            style.NextStyle = spec["next"]
        except Exception:
            pass
    apply_font(style, spec.get("font") or {})
    apply_para(style, spec.get("paragraph") or {})


def apply_defaults(doc, spec):
    if not spec:
        return
    family = doc.StyleFamilies.getByName("ParagraphStyles")
    for name in ("Default Paragraph Style", "Standard", "Text body"):
        if family.hasByName(name):
            apply_font(family.getByName(name), spec)


def _split_heading(line):
    for mark, style in MD_HEADING.items():
        if line.startswith(mark + " "):
            return style, line[len(mark):].strip()
    return None, line


def legacy_blocks(paragraphs):
    out = []
    for line in paragraphs:
        if isinstance(line, str):
            style, text = _split_heading(line)
            block = {"type": "paragraph", "text": text}
            if style:
                block["style"] = style
            out.append(block)
        elif isinstance(line, dict):
            block = {"type": "paragraph", "text": line.get("text", "")}
            if line.get("style"):
                block["style"] = line["style"]
            elif line.get("heading"):
                block["style"] = "Heading %s" % line["heading"]
            out.append(block)
    return out


def _insert_table(doc, block):
    rows = list(block.get("rows") or [])
    if not rows:
        return
    width = max(len(r) for r in rows)
    if width == 0:
        return
    header_rows = 1 if block.get("header") else 0
    table = doc.createInstance("com.sun.star.text.TextTable")
    table.initialize(len(rows), width)
    if header_rows:
        _setp(table, "HeaderRowCount", header_rows)
        _setp(table, "RepeatHeadline", True)
    cur = _end_cursor(doc)
    doc.Text.insertTextContent(cur, table, False)
    widths = block.get("widths_cm") or []
    if widths:
        _setp(table, "IsWidthRelative", False)
        for index, width_cm in enumerate(widths[:width]):
            try:
                table.getColumns().getByIndex(index).Width = _val_cm(width_cm)
            except Exception:
                pass
    header_bg = _color(block.get("header_bg")) if block.get("header_bg") else None
    for row_index, row in enumerate(rows):
        for col_index in range(width):
            cell = table.getCellByPosition(col_index, row_index)
            value = row[col_index] if col_index < len(row) else ""
            cell.setString("" if value is None else str(value))
            cell_cur = cell.createTextCursor()
            cell_cur.gotoStart(False)
            cell_cur.gotoEnd(True)
            reset_font(cell_cur)
            apply_font(cell_cur, block.get("font") or {})
            if "align" in block:
                _setp(cell_cur, "ParaAdjust", ALIGN.get(str(block["align"]).lower(), 0))
            if header_rows and row_index < header_rows:
                _setp(cell_cur, "CharWeight", 150.0)
                if header_bg is not None:
                    try:
                        cell.BackColor = header_bg
                    except Exception:
                        pass
    if block.get("borders", True):
        border = _border_line(block)
        for row_index in range(len(rows)):
            for col_index in range(width):
                cell = table.getCellByPosition(col_index, row_index)
                for prop in ("TopBorder", "BottomBorder", "LeftBorder", "RightBorder"):
                    _setp(cell, prop, border)
    return table


def _border_line(block):
    color = _color(block.get("border_color") or "#808080")
    line = uno.createUnoStruct("com.sun.star.table.BorderLine")
    line.Color = color if color is not None else 0x808080
    line.OuterLineWidth = max(1, _pt(block.get("border_pt", 0.5)))
    line.InnerLineWidth = 0
    line.LineDistance = 0
    return line


def _insert_image(doc, block):
    path = block.get("path")
    if not path:
        return
    if not os.path.exists(os.path.expanduser(path)):
        raise RuntimeError("image not found: %s" % path)
    provider = ctx_global.ServiceManager.createInstanceWithContext(
        "com.sun.star.graphic.GraphicProvider", ctx_global)
    graphic = provider.queryGraphic(_props(URL=path_to_url(path)))
    obj = doc.createInstance("com.sun.star.text.GraphicObject")
    try:
        obj.Graphic = graphic
    except Exception:
        _setp(obj, "GraphicURL", path_to_url(path))
    width = _val_cm(block.get("width_cm", 10))
    _setp(obj, "Width", width)
    try:
        size = graphic.Size100thMM
        if size.Width:
            _setp(obj, "Height", int(round(width * size.Height / float(size.Width))))
    except Exception:
        pass
    _setp(obj, "AnchorType", 1)  # AS_CHARACTER
    cur = _end_cursor(doc)
    doc.Text.insertTextContent(cur, obj, False)


def _insert_toc(doc, block):
    index = doc.createInstance("com.sun.star.text.ContentIndex")
    if block.get("title"):
        _setp(index, "Title", str(block["title"]))
    _setp(index, "Level", int(block.get("levels", 3)))
    _setp(index, "CreateFromOutline", True)
    cur = _end_cursor(doc)
    doc.Text.insertTextContent(cur, index, False)


def render_blocks(doc, blocks, start_new_paragraph=False):
    text = doc.Text
    first = True
    if start_new_paragraph:
        text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
    for block in blocks:
        kind = block.get("type", "paragraph")
        if kind in ("paragraph", "title", "subtitle", "heading"):
            if not first:
                text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
            first = False
            cur = _end_cursor(doc)
            if kind == "title":
                style = block.get("style") or "Title"
            elif kind == "subtitle":
                style = block.get("style") or "Subtitle"
            elif kind == "heading":
                style = block.get("style") or "Heading %d" % int(block.get("level", 1))
            else:
                style = block.get("style") or "Standard"
            _setp(cur, "ParaStyleName", style)
            _setp(cur, "NumberingStyleName", "")
            apply_para(cur, block.get("paragraph") or block)
            if block.get("page_break_before"):
                _setp(cur, "BreakType", BREAK_PAGE_BEFORE)
            base_font = block.get("font") or {}
            apply_font(cur, base_font)
            runs = block.get("runs")
            if runs:
                for run in runs:
                    reset_font(cur)
                    apply_font(cur, base_font)
                    apply_font(cur, run)
                    text.insertString(cur, str(run.get("text", "")), False)
            else:
                text.insertString(cur, str(block.get("text", "")), False)
        elif kind == "list":
            ordered = bool(block.get("ordered"))
            numbering = block.get("numbering") or ("Numbering 123" if ordered else "List 1")
            for item in block.get("items") or []:
                if not first:
                    text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
                first = False
                cur = _end_cursor(doc)
                if isinstance(item, dict):
                    level = int(item.get("level", 0) or 0)
                    item_text = item.get("text", "")
                    item_runs = item.get("runs")
                else:
                    level = 0
                    item_text = item
                    item_runs = None
                _setp(cur, "ParaStyleName", "List")
                _setp(cur, "NumberingStyleName", numbering if level == 0 else
                      ("Numbering 123" if ordered else "List %d" % min(level + 1, 5)))
                _setp(cur, "ParaLeftMargin", _val_cm(0.8 + 0.5 * level))
                if item_runs:
                    base_font = block.get("font") or {}
                    for run in item_runs:
                        reset_font(cur)
                        apply_font(cur, base_font)
                        apply_font(cur, run)
                        text.insertString(cur, str(run.get("text", "")), False)
                else:
                    text.insertString(cur, str(item_text), False)
        elif kind == "table":
            if not first:
                text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
            first = False
            _insert_table(doc, block)
            # Writer leaves a paragraph after the table: reuse it for the next block.
            first = True
        elif kind == "image":
            if not first:
                text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
            first = False
            _insert_image(doc, block)
            if block.get("caption"):
                text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
                cur = _end_cursor(doc)
                _setp(cur, "ParaStyleName", "Caption")
                _setp(cur, "NumberingStyleName", "")
                _setp(cur, "ParaAdjust", 3)
                text.insertString(cur, str(block["caption"]), False)
        elif kind == "page_break":
            cur = _end_cursor(doc)
            if not first:
                text.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                cur = _end_cursor(doc)
            _setp(cur, "BreakType", BREAK_PAGE_BEFORE)
            first = False
        elif kind == "rule":
            if not first:
                text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
            first = False
            cur = _end_cursor(doc)
            _setp(cur, "BottomBorder", _border_line(block))
            _setp(cur, "BottomBorderDistance", _val_cm(0.05))
            _setp(cur, "ParaBottomMargin", _pt(6))
        elif kind == "toc":
            if not first:
                text.insertControlCharacter(_end_cursor(doc), PARAGRAPH_BREAK, False)
            first = False
            _insert_toc(doc, block)
        else:
            raise RuntimeError("unknown block type: %s" % kind)
    return first


def fill_writer(doc, content):
    apply_page(doc, content.get("page") or {})
    apply_defaults(doc, content.get("defaults") or {})
    for style in content.get("styles") or []:
        ensure_style(doc, style)
    page_spec = content.get("page") or {}
    _fill_header_footer(doc, content.get("header"), header=True)
    _fill_header_footer(doc, content.get("footer"), header=False)
    blocks = content.get("blocks")
    if blocks is None:
        blocks = legacy_blocks(content.get("paragraphs") or [])
    render_blocks(doc, blocks)
    sync_page_margins(doc, page_spec)
    try:
        for index in doc.getDocumentIndexes():
            index.update()
    except Exception:
        pass


# ---------------------------------------------------------------- calc/impress


def fill_calc(doc, content):
    sheets = doc.Sheets
    for i, sd in enumerate(content.get("sheets", [])):
        if i == 0 and sheets.Count:
            sh = sheets.getByIndex(0)
            if sd.get("name"):
                sh.Name = sd["name"]
        elif sd.get("name") and sheets.hasByName(sd["name"]):
            sh = sheets.getByName(sd["name"])
        else:
            sheets.insertNewByName(sd.get("name") or "Sheet%d" % (i + 1), sheets.Count)
            sh = sheets.getByName(sd.get("name") or "Sheet%d" % (i + 1))
        rows = sd.get("rows", [])
        if rows:
            ncols = max(len(r) for r in rows)
            data = _coerce(rows)
            data = tuple(r + ("",) * (ncols - len(r)) for r in data)
            rng = sh.getCellRangeByPosition(0, 0, ncols - 1, len(rows) - 1)
            rng.setDataArray(data)


def fill_impress(doc, content):
    slides = doc.DrawPages
    while slides.Count < len(content.get("slides", [])):
        slides.insertNewByIndex(slides.Count)
    for i, sd in enumerate(content.get("slides", [])):
        page = slides.getByIndex(i)
        page.Layout = 1  # title, content
        page.getByIndex(0).setString(sd.get("title", ""))
        page.getByIndex(1).setString("\n".join(sd.get("bullets", [])))


# ---------------------------------------------------------------- commands


def cmd_status(payload):
    ctx = connect()
    return {"ok": True, "python": sys.executable, "uno": uno.__file__,
            "soffice": find_soffice(), "connected": True,
            "reused_existing": not LAUNCHED,
            "port": PORT, "profile": PROFILE_DIR,
            "desktop": get_desktop(ctx) is not None}


def cmd_shutdown(payload):
    ctx = _try_resolve()
    if ctx is None:
        return {"ok": True, "stopped": False,
                "note": "no running headless soffice on port %d" % PORT}
    try:
        get_desktop(ctx).terminate()
    except Exception as exc:
        return {"ok": True, "stopped": False, "note": str(exc)}
    return {"ok": True, "stopped": True, "port": PORT}


def cmd_create(payload):
    kind = payload.get("kind")
    if kind not in DOC_FACTORIES:
        _fail("kind must be one of %s" % sorted(DOC_FACTORIES))
    ctx = connect()
    doc = get_desktop(ctx).loadComponentFromURL(
        DOC_FACTORIES[kind], "_blank", 0, _props(Hidden=True))
    global ctx_global
    ctx_global = ctx
    try:
        content = payload.get("content", {})
        doc_kind_value = doc_kind(doc)
        if doc_kind_value == "swriter":
            fill_writer(doc, content)
        elif doc_kind_value == "scalc":
            fill_calc(doc, content)
        elif doc_kind_value == "simpress":
            fill_impress(doc, content)
        out = payload.get("path")
        if not out:
            _fail("path is required")
        saved = save_as(doc, out)
        return {"ok": True, "path": saved, "kind": doc_kind_value}
    finally:
        doc.close(False)


def cmd_read(payload):
    ctx = connect()
    doc = open_doc(ctx, payload.get("path"))
    detail = bool(payload.get("detail"))
    try:
        kind = doc_kind(doc)
        if kind == "swriter":
            paragraphs = []
            elements = []
            enum = doc.Text.createEnumeration()
            while enum.hasMoreElements():
                element = enum.nextElement()
                if element.supportsService("com.sun.star.text.Paragraph"):
                    info = {"type": "paragraph", "style": element.ParaStyleName,
                            "text": element.getString()}
                    if detail:
                        info["format"] = _para_format(element)
                    elements.append(info)
                    paragraphs.append({"style": info["style"], "text": info["text"]})
                elif element.supportsService("com.sun.star.text.TextTable"):
                    rows = []
                    for r in range(element.getRows().Count):
                        rows.append([element.getCellByPosition(c, r).getString()
                                     for c in range(element.getColumns().Count)])
                    elements.append({"type": "table", "name": element.Name, "rows": rows})
                else:
                    elements.append({"type": "graphic" if element.supportsService(
                        "com.sun.star.text.TextGraphicObject") else "other"})
            return {"ok": True, "kind": kind, "paragraphs": paragraphs, "elements": elements}
        if kind == "scalc":
            sheets = []
            for i in range(doc.Sheets.Count):
                sh = doc.Sheets.getByIndex(i)
                cur = sh.createCursor()
                cur.gotoEndOfUsedArea(False)
                addr = cur.RangeAddress
                rows = []
                if addr.EndColumn >= 0 and addr.EndRow >= 0:
                    rng = sh.getCellRangeByPosition(0, 0, addr.EndColumn, addr.EndRow)
                    rows = [list(r) for r in rng.getDataArray()]
                sheets.append({"name": sh.Name, "rows": rows})
            return {"ok": True, "kind": kind, "sheets": sheets}
        if kind == "simpress":
            slides = []
            for i in range(doc.DrawPages.Count):
                page = doc.DrawPages.getByIndex(i)
                texts = []
                for j in range(page.Count):
                    value = page.getByIndex(j).getString()
                    if value:
                        texts.append(value)
                slides.append({"index": i, "name": page.Name, "texts": texts})
            return {"ok": True, "kind": kind, "slides": slides}
        return {"ok": True, "kind": kind}
    finally:
        doc.close(False)


def _para_format(paragraph):
    def num(name, default=0.0):
        value = _getp(paragraph, name, default)
        try:
            return float(value)
        except (TypeError, ValueError):
            return float(default)

    return {
        "font": _getp(paragraph, "CharFontName"),
        "size_pt": num("CharHeight"),
        "bold": num("CharWeight") >= 150,
        "italic": str(_getp(paragraph, "CharPosture")),
        "color": _getp(paragraph, "CharColor"),
        "align": _getp(paragraph, "ParaAdjust"),
        "first_line_indent_cm": round(num("ParaFirstLineIndent") / 1000.0, 2),
        "left_indent_cm": round(num("ParaLeftMargin") / 1000.0, 2),
        "space_before_pt": round(num("ParaTopMargin") / 35.2778, 1),
        "space_after_pt": round(num("ParaBottomMargin") / 35.2778, 1),
    }


def _paragraphs(doc):
    out = []
    enum = doc.Text.createEnumeration()
    while enum.hasMoreElements():
        element = enum.nextElement()
        if element.supportsService("com.sun.star.text.Paragraph"):
            out.append(element)
    return out


def _writer_edit(doc, op):
    what = op.get("op")
    if what == "replace":
        search = doc.createSearchDescriptor()
        search.SearchString = op["find"]
        search.SearchCaseSensitive = op.get("case_sensitive", False)
        search.ReplaceString = op.get("replace", "")
        return {"op": "replace", "count": doc.replaceAll(search)}
    if what == "append_blocks":
        render_blocks(doc, op.get("blocks") or [], start_new_paragraph=True)
        return {"op": "append_blocks", "count": len(op.get("blocks") or [])}
    if what == "set_page":
        page = op.get("page") or {}
        apply_page(doc, page)
        sync_page_margins(doc, page)
        return {"op": "set_page", "ok": True}
    if what == "set_header":
        _fill_header_footer(doc, op.get("header") or {}, header=True)
        return {"op": "set_header", "ok": True}
    if what == "set_footer":
        _fill_header_footer(doc, op.get("footer") or {}, header=False)
        return {"op": "set_footer", "ok": True}
    if what == "set_style":
        ensure_style(doc, op.get("style") or op)
        return {"op": "set_style", "style": (op.get("style") or op).get("name")}
    if what == "update_toc":
        count = 0
        for index in doc.getDocumentIndexes():
            index.update()
            count += 1
        return {"op": "update_toc", "count": count}
    if what == "format_paragraph":
        index = int(op.get("index", 0))
        paragraphs = _paragraphs(doc)
        if index < 0 or index >= len(paragraphs):
            _fail("paragraph index %d out of range (0..%d)" % (index, len(paragraphs) - 1))
        paragraph = paragraphs[index]
        cur = doc.Text.createTextCursorByRange(paragraph.Start)
        cur.gotoEndOfParagraph(True)
        apply_font(cur, op.get("font") or {})
        apply_para(cur, op.get("paragraph") or {})
        return {"op": "format_paragraph", "index": index,
                "text": paragraph.getString()[:120]}
    _fail("unknown writer op: %s" % what)


def _calc_edit(doc, op):
    sheets = doc.Sheets
    name = op.get("sheet")
    sh = sheets.getByName(name) if name and sheets.hasByName(name) else sheets.getByIndex(0)
    what = op.get("op")
    if what in ("add_sheet", "create_pivot"):
        cell = None
    else:
        cell = sh.getCellRangeByName(op["cell"])
    if what == "set_cell":
        if op.get("formula"):
            cell.setFormula(op["formula"])
        elif op.get("value") is not None:
            value = op["value"]
            if isinstance(value, (int, float)):
                cell.setValue(value)
            else:
                cell.setString(str(value))
        return {"ok": True, "cell": "%s.%s" % (sh.Name, op["cell"])}
    if what == "set_range":
        rows = op.get("rows", [])
        if rows:
            data = _coerce(rows)
            ncols = max(len(r) for r in rows)
            data = tuple(r + ("",) * (ncols - len(r)) for r in data)
            pos = op.get("at", "A1")
            base = sh.getCellRangeByName(pos).CellAddress
            rng = sh.getCellRangeByPosition(base.Column, base.Row,
                                            base.Column + ncols - 1, base.Row + len(rows) - 1)
            rng.setDataArray(data)
        return {"ok": True, "sheet": sh.Name}
    if what == "summary":
        cell.setFormula("=%s(%s)" % (op.get("func", "SUM"), op["range"]))
        return {"ok": True, "cell": "%s.%s" % (sh.Name, op["cell"]),
                "formula": cell.getFormula(), "value": cell.getValue()}
    if what == "add_sheet":
        if not sheets.hasByName(op["name"]):
            sheets.insertNewByName(op["name"], sheets.Count)
        return {"ok": True, "sheet": op["name"]}
    if what == "create_pivot":
        tables = sh.DataPilotTables
        desc = tables.createDataPilotDescriptor()
        desc.setSourceRange(sh.getCellRangeByName(op["source"]).getRangeAddress())
        fields = desc.DataPilotFields
        for f in op.get("row_fields", []):
            fields.getByName(f).Orientation = 1
        for f in op.get("column_fields", []):
            fields.getByName(f).Orientation = 2
        for df in op.get("data_fields", []):
            field = fields.getByName(df["field"])
            field.Orientation = 4
            field.Function = {"SUM": 0, "COUNT": 2, "AVERAGE": 1,
                              "MAX": 3, "MIN": 4}.get(df.get("func", "SUM").upper(), 0)
        out_cell = sh.getCellRangeByName(op.get("target", "E1")).CellAddress
        tables.insertNewByName("Pivot_" + str(tables.Count + 1), out_cell, desc)
        return {"ok": True, "pivot": op.get("target", "E1")}
    _fail("unknown calc op: %s" % what)


def _impress_edit(doc, op):
    slides = doc.DrawPages
    what = op.get("op")
    if what == "add_slide":
        idx = op.get("index", slides.Count)
        slides.insertNewByIndex(idx)
        page = slides.getByIndex(idx)
        page.Layout = 1
        page.getByIndex(0).setString(op.get("title", ""))
        page.getByIndex(1).setString("\n".join(op.get("bullets", [])))
        return {"ok": True, "slide": idx}
    idx = op.get("slide", 0)
    page = slides.getByIndex(idx)
    if what == "set_slide_title":
        page.getByIndex(0).setString(op.get("title", ""))
        return {"ok": True, "slide": idx}
    if what == "set_slide_bullets":
        page.getByIndex(1).setString("\n".join(op.get("bullets", [])))
        return {"ok": True, "slide": idx}
    _fail("unknown impress op: %s" % what)


def cmd_edit(payload):
    ctx = connect()
    global ctx_global
    ctx_global = ctx
    doc = open_doc(ctx, payload.get("path"))
    try:
        kind = doc_kind(doc)
        results = []
        for op in payload.get("ops", []):
            if kind == "swriter":
                results.append(_writer_edit(doc, op))
            elif kind == "scalc":
                results.append(_calc_edit(doc, op))
            elif kind == "simpress":
                results.append(_impress_edit(doc, op))
            else:
                _fail("unsupported doc kind: %s" % kind)
        out = payload.get("save_as") or payload.get("path")
        if kind == "scalc":
            doc.calculateAll()
        save_as(doc, out)
        return {"ok": True, "results": results, "path": out}
    finally:
        doc.close(False)


def cmd_convert(payload):
    ctx = connect()
    doc = open_doc(ctx, payload.get("path"))
    try:
        out = payload.get("out")
        if not out:
            stem = os.path.splitext(payload["path"])[0]
            out = "%s.%s" % (stem, payload.get("format", "pdf"))
        saved = save_as(doc, out, payload.get("format"))
        return {"ok": True, "path": saved}
    finally:
        doc.close(False)


def cmd_review_export(payload):
    src = os.path.abspath(os.path.expanduser(payload["path"]))
    if not os.path.exists(src):
        _fail("file not found: %s" % src)
    review_dir = os.path.abspath(os.path.expanduser(
        payload.get("dir", "~/dsh-uno-office-reviews")))
    os.makedirs(review_dir, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(src))
    dst = os.path.join(review_dir, "%s.review%s" % (stem, ext))
    shutil.copy2(src, dst)
    return {"ok": True, "review_path": dst, "source": src,
            "hint": "Give review_path to the user for manual editing, then call review_import."}


def cmd_review_import(payload):
    review = os.path.abspath(os.path.expanduser(payload["review_path"]))
    target = os.path.abspath(os.path.expanduser(payload.get("target") or payload["review_path"]))
    if not os.path.exists(review):
        _fail("review file not found: %s" % review)
    ctx = connect()
    doc = open_doc(ctx, review)
    try:
        kind = doc_kind(doc)
    finally:
        doc.close(False)
    if review != target:
        os.makedirs(os.path.dirname(target) or ".", exist_ok=True)
        shutil.copy2(review, target)
    return {"ok": True, "kind": kind, "imported_to": target}


ctx_global = None
LAUNCHED = []

COMMANDS = {
    "status": cmd_status,
    "shutdown": cmd_shutdown,
    "create": cmd_create,
    "read": cmd_read,
    "edit": cmd_edit,
    "convert": cmd_convert,
    "review_export": cmd_review_export,
    "review_import": cmd_review_import,
}


def main():
    if len(sys.argv) < 2 or sys.argv[1] not in COMMANDS:
        _fail("usage: uno_bridge.py <%s>" % "|".join(COMMANDS))
    try:
        payload = json.load(io.TextIOWrapper(sys.stdin.buffer, encoding="utf-8")) \
            if not sys.stdin.isatty() else {}
    except json.JSONDecodeError as exc:
        _fail("bad JSON payload: %s" % exc)
    result = COMMANDS[sys.argv[1]](payload)
    _emit(result)
    sys.stdout.write("\n")


if __name__ == "__main__":
    main()
