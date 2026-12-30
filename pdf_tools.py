#!/usr/bin/env python
# coding: utf-8

import hashlib
import os
import sys
import atexit
import base64
import json
import math
import secrets
import shutil
import tempfile
import threading
import time
import webview
from webview.dom import DOMEventHandler
import fitz  # PyMuPDF


THUMB_PX    = 240   # thumbnail render width (2x the 120px display size)
PREVIEW_PX  = 1600  # preview render size of the page's longer side

# Image downsampling for "compress": (images above this DPI, target DPI, JPEG quality)
COMPRESS_LEVELS = {
    "medium": (180, 150, 75),
    "high":   (110, 96, 60),
}

# Encrypted output: anything but copying text out is allowed
ENCRYPTED_PERMS = int(
    fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ | fitz.PDF_PERM_MODIFY |
    fitz.PDF_PERM_ANNOTATE | fitz.PDF_PERM_FORM | fitz.PDF_PERM_ASSEMBLE |
    fitz.PDF_PERM_ACCESSIBILITY
)

_is_dirty   = False

# Images are converted to a temporary PDF (one page per image / TIFF frame)
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff")
OPEN_FILE_TYPES = (
    "PDF 與圖片 (*.pdf;*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff)",
    "PDF (*.pdf)",
    "圖片 (*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff)",
)


def _is_image(path):
    return path.lower().endswith(IMAGE_EXTS)


def _settings_path():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "PDF_Tools", "settings.json")


def _load_settings():
    try:
        with open(_settings_path(), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save_settings(settings):
    try:
        path = _settings_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except OSError:
        pass   # settings are a convenience; never fail an action over them


RECENT_MAX = 10


def _recent_entries():
    items = _load_settings().get("recent_files")
    if not isinstance(items, list):
        return []
    return [e for e in items if isinstance(e, dict) and isinstance(e.get("path"), str)]


def _add_recent(path):
    path = os.path.abspath(path)
    items = [e for e in _recent_entries() if e["path"] != path]
    items.insert(0, {"path": path, "time": int(time.time())})
    settings = _load_settings()
    settings["recent_files"] = items[:RECENT_MAX]
    _save_settings(settings)


def _auto_name(directory, prefix):
    directory = directory or "."
    i = 1
    while True:
        path = os.path.join(directory, f"{prefix}_{i}.pdf")
        if not os.path.exists(path):
            return path
        i += 1


def _fmt_size(n):
    for unit in ("B", "KB", "MB"):
        if n < 1024:
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} GB"


def _unique_path(path):
    """`path`, or `name (2).ext`, `name (3).ext`… if it is taken."""
    if not os.path.exists(path):
        return path
    stem, ext = os.path.splitext(path)
    i = 2
    while os.path.exists(f"{stem} ({i}){ext}"):
        i += 1
    return f"{stem} ({i}){ext}"


def _safe_prefix(name, default="page"):
    name = "".join(c for c in (name or "") if c not in '\\/:*?"<>|').strip()
    return name or default


_WIN_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)),
                 *(f"LPT{i}" for i in range(1, 10))}


def _clean_title(title, max_len=60):
    """A bookmark title made safe as a file name: no illegal / control
    characters, no trailing dots or spaces, no Windows reserved names, and
    no longer than `max_len` characters. May return an empty string."""
    name = "".join(c for c in str(title or "") if c not in '\\/:*?"<>|' and ord(c) >= 32)
    name = " ".join(name.split())[:max_len].strip(" .")
    return f"_{name}" if name.upper() in _WIN_RESERVED else name


def _bookmark_groups(entries, total, level=1):
    """Chapter ranges from bookmarks. entries: [{level, title, page}] with
    1-based page positions among the `total` pages being exported. Bookmarks of
    level <= `level` start a chapter that runs to the page before the next one;
    when several start on the same page only the first counts, and pages before
    the first bookmark (cover) join the first chapter. Returns
    [{name, first, last}] (1-based, inclusive) named "01_<title>"."""
    starts = {}
    for e in sorted((e for e in entries
                     if 1 <= e["level"] <= level and 1 <= e["page"] <= total),
                    key=lambda e: e["page"]):
        starts.setdefault(e["page"], e["title"])
    pages = sorted(starts)
    width = max(2, len(str(len(pages))))
    groups = []
    for i, first in enumerate(pages):
        last = pages[i + 1] - 1 if i + 1 < len(pages) else total
        title = _clean_title(starts[first])
        seq = str(i + 1).zfill(width)
        groups.append({"name": f"{seq}_{title}" if title else seq,
                       "first": 1 if i == 0 else first, "last": last})
    return groups


def _page_runs(pages):
    """Group pages into [src, first, last] runs of ascending consecutive indices.
    A blank page is a run of its own: [None, width, height]."""
    runs = []
    for p in pages:
        if p.get("blank"):
            runs.append([None, p["width"], p["height"]])
            continue
        src, idx = p["src"], p["orig_idx"]
        if runs and runs[-1][0] == src and runs[-1][2] == idx - 1:
            runs[-1][2] = idx
        else:
            runs.append([src, idx, idx])
    return runs


def _remap_toc(pages, open_docs):
    """Carry source bookmarks over to the pages' new positions; drop removed ones."""
    new_pos = {}
    for n, p in enumerate(pages, start=1):
        if not p.get("blank"):
            new_pos.setdefault((p["src"], p["orig_idx"]), n)
    toc, seen = [], set()
    for p in pages:
        src = p.get("src")
        if p.get("blank") or src in seen:
            continue
        seen.add(src)
        for level, title, page_no, *_ in open_docs[src].get_toc(simple=False):
            n = new_pos.get((src, page_no - 1))
            if n is None:
                continue
            # Parents may have been dropped: keep levels contiguous from 1
            level = min(level, toc[-1][0] + 1 if toc else 1)
            toc.append([level, title, n])
    return toc


def _edited_toc(pages, bookmarks):
    """Build the TOC from the user's bookmark list: [{level, title, bid}], where
    bid matches a page's "bid". Bookmarks whose page is not in `pages` are
    dropped; the rest are put in page order with contiguous levels."""
    pos = {p["bid"]: n for n, p in enumerate(pages, start=1) if p.get("bid") is not None}
    entries = [(pos[b["bid"]], b) for b in bookmarks if b.get("bid") in pos]
    entries.sort(key=lambda e: e[0])   # stable: keeps the user's order within a page
    toc = []
    for n, b in entries:
        title = str(b.get("title", "")).strip()
        if not title:
            continue
        level = max(1, int(b.get("level", 1)))
        level = min(level, toc[-1][0] + 1 if toc else 1)
        toc.append([level, title, n])
    return toc


_fonts = {}


def _font_for(text):
    """Base-14 Helvetica for plain ASCII, the built-in CJK font otherwise."""
    name = "helv" if text.isascii() else "cjk"
    if name not in _fonts:
        _fonts[name] = fitz.Font(name)
    return _fonts[name]


def _stamp_text(page, text, fontsize, pos, angle=0.0, align="center",
                color=(0, 0, 0), opacity=1.0):
    """Write text centred vertically on `pos`, both given as the page is
    displayed (after its /Rotate), turned `angle` degrees counter-clockwise."""
    font = _font_for(text)
    width = font.text_length(text, fontsize)
    pivot = fitz.Point(pos) * page.derotation_matrix
    dx = {"left": 0, "center": -width / 2, "right": -width}[align]
    rad = math.radians(angle)   # y points down, so this turns counter-clockwise
    turn = fitz.Matrix(math.cos(rad), math.sin(rad), -math.sin(rad), math.cos(rad), 0, 0)
    r = page.rotation_matrix
    upright = fitz.Matrix(r.a, r.b, r.c, r.d, 0, 0)   # undo /Rotate for the glyphs
    writer = fitz.TextWriter(page.rect)
    writer.append(fitz.Point(pivot.x + dx, pivot.y + fontsize * 0.35), text,
                  font=font, fontsize=fontsize)
    writer.write_text(page, color=color, opacity=opacity, morph=(pivot, turn * upright))


WATERMARK_SPAN = {"small": 0.35, "medium": 0.55, "large": 0.75}


def _add_watermark(page, wm):
    """wm: {text, size: small|medium|large, opacity: 0-1, diagonal: bool}"""
    text = wm["text"]
    w, h = page.rect.width, page.rect.height
    diagonal = wm.get("diagonal", True)
    angle = math.degrees(math.atan2(h, w)) if diagonal else 0.0
    span = WATERMARK_SPAN.get(wm.get("size"), 0.55) * (math.hypot(w, h) if diagonal else w)
    fontsize = span / max(_font_for(text).text_length(text, 1), 1e-6)
    _stamp_text(page, text, fontsize, (w / 2, h / 2), angle=angle,
                color=(0.5, 0.5, 0.5), opacity=float(wm.get("opacity", 0.25)))


PAGE_NUMBER_MARGIN = 28   # distance from the page edge, in points


def _add_page_number(page, text, position="bottom-center", fontsize=11):
    """position: {top|bottom}-{left|center|right}, relative to the page as displayed"""
    w, h = page.rect.width, page.rect.height
    vertical, horizontal = position.split("-")
    y = PAGE_NUMBER_MARGIN if vertical == "top" else h - PAGE_NUMBER_MARGIN
    x = {"left": PAGE_NUMBER_MARGIN, "center": w / 2, "right": w - PAGE_NUMBER_MARGIN}[horizontal]
    _stamp_text(page, text, fontsize, (x, y), align=horizontal)


def _apply_metadata(doc, options):
    """meta_mode "clear" wipes all document info (and XMP); "custom" keeps only
    the given title / author; anything else leaves the document untouched.
    Runs before saving, so encryption covers it too."""
    mode = options.get("meta_mode")
    if mode not in ("clear", "custom"):
        return
    meta = {key: "" for key in ("title", "author", "subject", "keywords", "creator",
                                "producer", "creationDate", "modDate", "trapped")}
    if mode == "custom":
        meta["title"] = str(options.get("title") or "")
        meta["author"] = str(options.get("author") or "")
    doc.set_metadata(meta)
    doc.del_xml_metadata()


def _apply_crop(page, margins):
    """Shrink the page's visible area by margins [left, top, right, bottom] in pt,
    measured on the page as currently displayed (including its own /Rotate).
    Non-destructive: only the CropBox changes, the content stays in the file."""
    left, top, right, bottom = (max(float(m), 0.0) for m in margins)
    view = page.rect
    if left + right >= view.width - 1 or top + bottom >= view.height - 1:
        return   # nothing would be left; ignore rather than produce an empty page
    box = page.cropbox   # unrotated, relative to the MediaBox
    x0, y0, x1, y1 = left, top, view.width - right, view.height - bottom
    # Map the visible rectangle from the rotated view back to unrotated page space
    if page.rotation == 90:
        u0, v0, u1, v1 = y0, box.height - x1, y1, box.height - x0
    elif page.rotation == 180:
        u0, v0, u1, v1 = box.width - x1, box.height - y1, box.width - x0, box.height - y0
    elif page.rotation == 270:
        u0, v0, u1, v1 = box.width - y1, x0, box.width - y0, x1
    else:
        u0, v0, u1, v1 = x0, y0, x1, y1
    page.set_cropbox(fitz.Rect(u0 + box.x0, v0 + box.y0, u1 + box.x0, v1 + box.y0))


def _content_bbox(page, threshold=235, scale=0.5):
    """Margins [left, top, right, bottom] in pt between the page edges and its
    non-white content, as the page is displayed (incl. /Rotate). None if blank."""
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale),
                          colorspace=fitz.csGRAY, alpha=False)
    w, h, data = pix.width, pix.height, pix.samples
    cols, rows = set(), set()
    for y in range(h):
        row = data[y * w:(y + 1) * w]
        if min(row) < threshold:
            rows.add(y)
            cols.update(x for x, v in enumerate(row) if v < threshold)
    if not rows:
        return None
    view = page.rect
    return [min(cols) / scale, min(rows) / scale,
            view.width - (max(cols) + 1) / scale, view.height - (max(rows) + 1) / scale]


STAMP_MAX_BYTES = 20 * 1024 * 1024   # refuse absurdly large stamp images


def _load_stamp_pixmap(path, opacity):
    """RGB(A) pixmap of the stamp image with its alpha channel scaled by `opacity`."""
    if os.path.getsize(path) > STAMP_MAX_BYTES:
        raise ValueError("簽名／印章圖片過大（上限 20 MB）")
    pix = fitz.Pixmap(path)
    if pix.colorspace is None or pix.colorspace.n != 3:
        pix = fitz.Pixmap(fitz.csRGB, pix)   # gray / CMYK -> RGB
    if not pix.alpha:
        pix = fitz.Pixmap(pix, 1)            # add an opaque alpha channel
    if opacity < 1:
        table = bytes(int(i * opacity) for i in range(256))
        pix.set_alpha(bytes(pix.samples_mv[pix.n - 1::pix.n]).translate(table))
    return pix


def _add_stamp(page, stamp, cache):
    """stamp: {path, x, y, width, opacity}. x / y are the stamp's centre and width
    its width, all as fractions of the page as displayed (after crop and rotation)."""
    key = (stamp["path"], float(stamp.get("opacity", 1.0)))
    if key not in cache:
        cache[key] = _load_stamp_pixmap(*key)
    pix = cache[key]
    view = page.rect
    w = min(max(float(stamp["width"]), 0.02), 1.0) * view.width
    h = w * pix.height / pix.width
    cx, cy = float(stamp["x"]) * view.width, float(stamp["y"]) * view.height
    rect = fitz.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2) * page.derotation_matrix
    page.insert_image(rect.normalize(), pixmap=pix, rotate=page.rotation, overlay=True)


TEXTBOX_MAX_CHARS = 2000


def _parse_color(value, default=(0, 0, 0)):
    """'#rrggbb' -> (r, g, b) floats in 0-1."""
    try:
        v = str(value).lstrip("#")
        return tuple(int(v[i:i + 2], 16) / 255 for i in (0, 2, 4)) if len(v) == 6 else default
    except ValueError:
        return default


def _add_textbox(page, box):
    """box: {text, x, y, size, color}. x is the left edge of the text and y the vertical
    centre of its first line, as fractions of the page as displayed (after crop and
    rotation); size is the font size as a fraction of that page's width."""
    text = str(box.get("text", ""))[:TEXTBOX_MAX_CHARS]
    view = page.rect
    fontsize = min(max(float(box["size"]), 0.005), 0.5) * view.width
    x, y = float(box["x"]) * view.width, float(box["y"]) * view.height
    color = _parse_color(box.get("color"))
    for i, line in enumerate(text.split("\n")):
        if line.strip():
            _stamp_text(page, line, fontsize, (x, y + i * fontsize * 1.25), align="left", color=color)


MARK_KINDS = ("highlight", "rect", "underline")


def _add_mark(page, mark):
    """mark: {kind, x0, y0, x1, y1, color}: a highlight (translucent fill), an outlined
    rectangle or an underline over the box, in fractions of the page as displayed
    (after crop and rotation)."""
    kind = mark.get("kind")
    if kind not in MARK_KINDS:
        return
    view = page.rect
    xs = sorted(min(max(float(mark[k]), 0.0), 1.0) for k in ("x0", "x1"))
    ys = sorted(min(max(float(mark[k]), 0.0), 1.0) for k in ("y0", "y1"))
    rect = fitz.Rect(xs[0] * view.width, ys[0] * view.height, xs[1] * view.width, ys[1] * view.height)
    if rect.width < 1 and rect.height < 1:
        return
    color = _parse_color(mark.get("color"), (1, 0.92, 0))
    m = page.derotation_matrix
    if kind == "highlight":
        page.draw_rect((rect * m).normalize(), color=None, fill=color, fill_opacity=0.35, overlay=True)
    elif kind == "rect":
        page.draw_rect((rect * m).normalize(), color=color, width=1.5, overlay=True)
    else:
        page.draw_line(fitz.Point(rect.x0, rect.y1) * m, fitz.Point(rect.x1, rect.y1) * m,
                       color=color, width=1.5, overlay=True)


FORM_TYPES = {
    fitz.PDF_WIDGET_TYPE_TEXT: "text",
    fitz.PDF_WIDGET_TYPE_CHECKBOX: "checkbox",
    fitz.PDF_WIDGET_TYPE_RADIOBUTTON: "radio",
    fitz.PDF_WIDGET_TYPE_COMBOBOX: "choice",
    fitz.PDF_WIDGET_TYPE_LISTBOX: "choice",
}


def _form_fields(page):
    """Fillable AcroForm fields on a page (text, checkbox, radio, combo / list box), with
    their boxes as fractions of the page as displayed. Signature and other types are skipped."""
    view = page.rect
    result = []
    for w in page.widgets() or []:
        kind = FORM_TYPES.get(w.field_type)
        if not kind or not w.field_name or w.field_flags & 1:   # bit 1 = read-only
            continue
        r = (w.rect * page.rotation_matrix).normalize()
        field = {"name": w.field_name, "type": kind,
                 "x0": r.x0 / view.width, "y0": r.y0 / view.height,
                 "x1": r.x1 / view.width, "y1": r.y1 / view.height}
        if kind in ("checkbox", "radio"):
            on = w.on_state()
            field["on_state"] = on if isinstance(on, str) else "Yes"
            field["value"] = w.field_value == on
        else:
            field["value"] = "" if w.field_value is None else str(w.field_value)
        if kind == "choice":
            field["choices"] = [str(c[0] if isinstance(c, (list, tuple)) else c) for c in (w.choice_values or [])]
        result.append(field)
    return result


def _fill_form(page, values):
    """values: {field name: str | bool}. Text / choice take a string; a checkbox a bool;
    a radio group the on-state string of the chosen button."""
    for w in page.widgets() or []:
        name = w.field_name
        if name not in values or w.field_type not in FORM_TYPES:
            continue
        v = values[name]
        if w.field_type == fitz.PDF_WIDGET_TYPE_CHECKBOX:
            on = w.on_state()
            w.field_value = on if v else "Off"
        elif w.field_type == fitz.PDF_WIDGET_TYPE_RADIOBUTTON:
            on = w.on_state()
            w.field_value = on if v == on else "Off"
        else:
            w.field_value = str(v)[:TEXTBOX_MAX_CHARS]
        w.update()


def _clean_keywords(keywords):
    return [k.strip() for k in (keywords or []) if isinstance(k, str) and k.strip()]


PAGE_SIZES_MM = {"A3": (297, 420), "A4": (210, 297), "A5": (148, 210),
                 "Letter": (215.9, 279.4), "Legal": (215.9, 355.6)}


def _target_size_pt(spec):
    """Portrait (width, height) in points for a page_size option, or None if invalid."""
    name = spec.get("size")
    if name == "custom":
        try:
            w, h = float(spec.get("width_mm")), float(spec.get("height_mm"))
        except (TypeError, ValueError):
            return None
    else:
        w, h = PAGE_SIZES_MM.get(name, (None, None))
    if not w or not h or not (10 <= w <= 5000 and 10 <= h <= 5000):
        return None
    w, h = sorted((w, h))   # portrait; orientation follows each source page
    return w * 72 / 25.4, h * 72 / 25.4


def _convert_colors(doc, mode):
    """Convert every embedded image to grayscale ("gray") or to pure
    black/white ("bw", Otsu-less fixed 50% threshold).  Images with a soft
    mask / stencil masks and anything that cannot be decoded keep the
    original.  Vector text is untouched."""
    done = set()
    host = doc[0] if len(doc) else None
    if host is None:
        return
    table = bytes(255 if v >= 128 else 0 for v in range(256))
    for xref in range(1, doc.xref_length()):
        try:
            if doc.xref_get_key(xref, "Subtype") != ("name", "/Image") or xref in done:
                continue
            if doc.xref_get_key(xref, "SMask")[0] != "null" or doc.xref_get_key(xref, "ImageMask")[1] == "true":
                continue
            done.add(xref)
            pix = fitz.Pixmap(doc, xref)
            if pix.alpha:
                continue
            gray = pix if pix.colorspace and pix.colorspace.n == 1 else fitz.Pixmap(fitz.csGRAY, pix)
            if mode == "bw":
                gray = fitz.Pixmap(fitz.csGRAY, gray.width, gray.height,
                                   bytes(gray.samples).translate(table), False)
            host.replace_image(xref, pixmap=gray)
        except Exception:
            continue   # keep the original image


def _resize_pages(doc, spec):
    """Return a new document whose pages are all scaled (aspect ratio kept) and
    centred onto the target size. Landscape pages get a landscape target.
    fit="contain" shows the whole page; "cover" fills the page and crops the overflow.
    Links and form fields of the old pages are not carried over."""
    size = _target_size_pt(spec)
    if size is None:
        raise ValueError("頁面尺寸設定不正確")
    cover = spec.get("fit") == "cover"
    out = fitz.open()
    try:
        for i, pg in enumerate(doc):
            w, h = pg.rect.width, pg.rect.height
            tw, th = (size[1], size[0]) if w > h else size
            scale = (max if cover else min)(tw / w, th / h)
            rw, rh = w * scale, h * scale
            x0, y0 = (tw - rw) / 2, (th - rh) / 2
            new = out.new_page(width=tw, height=th)
            new.show_pdf_page(fitz.Rect(x0, y0, x0 + rw, y0 + rh), doc, i)
        toc = doc.get_toc()
        if toc:
            out.set_toc(toc)
        return out
    except Exception:
        out.close()
        raise


def _nup_pages(doc, spec):
    """Return a new A4 document with 2 (side by side) or 4 (2x2) source pages per sheet.
    Each page is scaled (aspect ratio kept) and centred in its cell, so rotation and
    crop already applied to `doc` are kept. spec: {per_sheet 2|4, orientation
    portrait|landscape, margin (mm), border (bool)}. Links and form fields are not carried over."""
    per = spec.get("per_sheet")
    if per not in (2, 4):
        raise ValueError("每張紙頁數只能是 2 或 4")
    try:
        margin = float(spec.get("margin", 10))
    except (TypeError, ValueError):
        raise ValueError("拼版邊界設定不正確")
    if not 0 <= margin <= 50:
        raise ValueError("拼版邊界需介於 0～50 mm")
    margin = margin * 72 / 25.4
    sw, sh = _target_size_pt({"size": "A4"})
    if spec.get("orientation") == "landscape":
        sw, sh = sh, sw
    cols, rows = 2, per // 2
    cw, ch = (sw - 2 * margin) / cols, (sh - 2 * margin) / rows
    if cw <= 0 or ch <= 0:
        raise ValueError("拼版邊界過大")
    out = fitz.open()
    try:
        sheet = None
        for i, pg in enumerate(doc):
            slot = i % per
            if slot == 0:
                sheet = out.new_page(width=sw, height=sh)
            w, h = pg.rect.width, pg.rect.height
            scale = min(cw / w, ch / h)
            rw, rh = w * scale, h * scale
            cx = margin + (slot % cols) * cw + (cw - rw) / 2
            cy = margin + (slot // cols) * ch + (ch - rh) / 2
            rect = fitz.Rect(cx, cy, cx + rw, cy + rh)
            sheet.show_pdf_page(rect, doc, i)
            if spec.get("border"):
                sheet.draw_rect(rect, color=(0.5, 0.5, 0.5), width=0.5)
        return out
    except Exception:
        out.close()
        raise


def _redact_text(doc, keywords):
    """Permanently remove every occurrence of the keywords (text layer only) and
    paint a black box over it. Returns the number of hits."""
    keywords = _clean_keywords(keywords)
    hits = 0
    for page in doc:
        found = False
        for kw in keywords:
            for rect in page.search_for(kw):
                page.add_redact_annot(rect, fill=(0, 0, 0))
                hits += 1
                found = True
        if found:
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
    return hits


def _add_page_numbers(doc, spec):
    """spec: {format ('{n}', '{total}' placeholders), position, start, skip_first, size}"""
    fmt = spec.get("format") or "{n}"
    start = int(spec.get("start", 1))
    skip = 1 if spec.get("skip_first") else 0
    last = start + len(doc) - skip - 1
    for i, page in enumerate(doc):
        if i < skip:
            continue
        text = fmt.replace("{n}", str(start + i - skip)).replace("{total}", str(last))
        _add_page_number(page, text, spec.get("position", "bottom-center"),
                         float(spec.get("size", 11)))


class API:

    def __init__(self):
        self._passwords = {}   # src path -> password for encrypted source PDFs
        # pywebview runs each JS call on its own thread and MuPDF isn't
        # thread-safe, so every fitz operation goes through this lock
        self._lock = threading.RLock()
        self._batch_cancel = False
        self._batch_progress = {"done": 0, "total": 0, "name": ""}
        self._thumb_doc = None  # (path, doc) kept open between thumbnail batches
        self._settings = _load_settings()
        self._tmp_dir = None    # holds PDFs converted from images

    def _image_to_pdf(self, path):
        if not self._tmp_dir:
            self._tmp_dir = tempfile.mkdtemp(prefix="pdf_tools_")
            atexit.register(shutil.rmtree, self._tmp_dir, ignore_errors=True)
        stem = os.path.splitext(os.path.basename(path))[0]
        fd, pdf_path = tempfile.mkstemp(prefix=f"{stem}_", suffix=".pdf", dir=self._tmp_dir)
        os.close(fd)
        img = fitz.open(path)
        try:
            pdf = fitz.open("pdf", img.convert_to_pdf())   # honours EXIF orientation
        finally:
            img.close()
        try:
            pdf.save(pdf_path, garbage=4, deflate=True)
        finally:
            pdf.close()
        return pdf_path

    def _remember_dir(self, path):
        folder = os.path.dirname(path)
        if folder and self._settings.get("last_dir") != folder:
            self._settings["last_dir"] = folder
            _save_settings(self._settings)

    def _last_dir(self):
        folder = self._settings.get("last_dir", "")
        return folder if os.path.isdir(folder) else ""

    def _close_thumb_doc(self):
        if self._thumb_doc:
            self._thumb_doc[1].close()
            self._thumb_doc = None

    def _open_src(self, path):
        doc = fitz.open(path)
        if doc.needs_pass and not doc.authenticate(self._passwords.get(path, "")):
            doc.close()
            raise ValueError(f"無法解鎖加密檔案：{os.path.basename(path)}")
        return doc

    # ── Zoom ──────────────────────────────────────────────────────────────────

    def set_dirty(self, value):
        global _is_dirty
        _is_dirty = bool(value)

    def get_zoom(self):
        return self._settings.get("zoom", 100)

    def apply_zoom(self, level):
        if self._settings.get("zoom") != level:
            self._settings["zoom"] = level
            _save_settings(self._settings)
        # GTK (Linux)
        try:
            import webview.platforms.gtk as gtk_platform
            for win in gtk_platform.BrowserView.instances.values():
                win.webview.set_zoom_level(level / 100.0)
            return
        except Exception:
            pass
        # Windows Edge / fallback: CSS transform on root-wrapper
        # Scale down the wrapper then scale back up so it fills the viewport exactly
        try:
            scale = level / 100.0
            comp  = 100.0 / scale
            if scale == 1.0:
                js = ("var w=document.getElementById('root-wrapper');"
                      "w.style.transform='';"
                      "w.style.width='100vw';"
                      "w.style.height='100vh';")
            else:
                js = (f"var w=document.getElementById('root-wrapper');"
                      f"w.style.transformOrigin='0 0';"
                      f"w.style.transform='scale({scale})';"
                      f"w.style.width='{comp:.4f}vw';"
                      f"w.style.height='{comp:.4f}vh';")
            webview.windows[0].evaluate_js(js)
        except Exception:
            pass

    # ── File dialogs ──────────────────────────────────────────────────────────

    def browse_open(self):
        result = webview.windows[0].create_file_dialog(
            webview.FileDialog.OPEN,
            directory=self._last_dir(),
            allow_multiple=True,
            file_types=OPEN_FILE_TYPES,
        )
        if not result:
            return []
        self._remember_dir(result[0])
        return list(result)

    def browse_save(self, default_name="output", ext="pdf"):
        ext = "txt" if ext == "txt" else "pdf"
        label = "Text Files" if ext == "txt" else "PDF Files"
        result = webview.windows[0].create_file_dialog(
            webview.FileDialog.SAVE,
            directory=self._last_dir(),
            save_filename=f"{default_name}.{ext}",
            file_types=(f"{label} (*.{ext})",)
        )
        if not result:
            return ""
        path = result[0] if isinstance(result, (list, tuple)) else result
        self._remember_dir(path)
        return path

    def browse_folder(self):
        result = webview.windows[0].create_file_dialog(
            webview.FileDialog.FOLDER,
            directory=self._last_dir(),
        )
        if not result:
            return ""
        folder = result[0] if isinstance(result, (list, tuple)) else result
        self._remember_dir(os.path.join(folder, ""))
        return folder

    def check_output(self, path):
        """Normalise an output path and report whether it already exists."""
        path = os.path.abspath(os.path.expanduser(path.strip()))
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        if not os.path.isdir(os.path.dirname(path)):
            return {"ok": False, "msg": f"資料夾不存在：{os.path.dirname(path)}"}
        return {
            "ok": True,
            "path": path,
            "exists": os.path.exists(path),
            # WinForms' SaveFileDialog already asks before overwriting; GTK's doesn't
            "dialog_confirms_overwrite": sys.platform == "win32",
        }

    # ── Editor ────────────────────────────────────────────────────────────────

    def open_pdf_for_editor(self, path, password=""):
        """Check the file (and password) and return page sizes; thumbnails
        are fetched afterwards in batches through get_thumbnails().
        Images are converted first; `path` in the result is the PDF to use."""
        try:
            if not os.path.isfile(path):
                return {"ok": False, "msg": "檔案不存在！"}
            name = os.path.basename(path)
            opened = path
            with self._lock:
                if _is_image(path):
                    path = self._image_to_pdf(path)
                doc = fitz.open(path)
                try:
                    if doc.needs_pass:
                        password = password or self._passwords.get(path, "")
                        if not password:
                            return {"ok": False, "need_password": True, "msg": "此 PDF 需要密碼"}
                        if not doc.authenticate(password):
                            return {"ok": False, "need_password": True, "msg": "密碼錯誤，請重新輸入"}
                        self._passwords[path] = password
                    if len(doc) == 0:
                        return {"ok": False, "msg": "此 PDF 沒有任何頁面"}
                    sizes = [[pg.rect.width, pg.rect.height] for pg in doc]
                    toc = [[lvl, title, pno - 1]
                           for lvl, title, pno, *_ in doc.get_toc(simple=False)
                           if 1 <= pno <= len(doc)]
                finally:
                    doc.close()
            _add_recent(opened)
            return {"ok": True, "sizes": sizes, "path": path, "name": name, "toc": toc}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def get_recent_files(self):
        return [{"path": e["path"], "name": os.path.basename(e["path"]),
                 "exists": os.path.isfile(e["path"])} for e in _recent_entries()]

    def remove_recent(self, path):
        settings = _load_settings()
        settings["recent_files"] = [e for e in _recent_entries() if e["path"] != path]
        _save_settings(settings)

    def clear_recent(self):
        settings = _load_settings()
        settings["recent_files"] = []
        _save_settings(settings)

    def get_thumbnails(self, path, start, count):
        try:
            with self._lock:
                if not self._thumb_doc or self._thumb_doc[0] != path:
                    self._close_thumb_doc()
                    self._thumb_doc = (path, self._open_src(path))
                doc = self._thumb_doc[1]
                thumbs = []
                for i in range(start, min(start + count, len(doc))):
                    page = doc[i]
                    zoom = THUMB_PX / max(page.rect.width, 1)
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                    b64 = base64.b64encode(pix.tobytes("jpeg", jpg_quality=75)).decode()
                    thumbs.append(f"data:image/jpeg;base64,{b64}")
            return {"ok": True, "thumbs": thumbs}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def _build_doc(self, pages, options):
        """Assemble the pages (which may come from different source files)
        into a new in-memory document, with watermark / page numbers applied.
        The caller closes it."""
        open_docs = {}
        new_doc = fitz.open()
        try:
            try:
                for p in pages:
                    if not p.get("blank") and p["src"] not in open_docs:
                        open_docs[p["src"]] = self._open_src(p["src"])
                # Insert consecutive pages of the same source in one call,
                # which also keeps internal links between them
                for src, a, b in _page_runs(pages):
                    if src is None:
                        new_doc.new_page(width=a, height=b)
                    else:
                        new_doc.insert_pdf(open_docs[src], from_page=a, to_page=b)
                if options.get("bookmarks") is not None:
                    toc = _edited_toc(pages, options["bookmarks"])
                else:
                    toc = _remap_toc(pages, open_docs)   # needs the sources still open
            finally:
                for doc in open_docs.values():
                    doc.close()
            for pg, p in zip(new_doc, pages):
                if p.get("crop") and not p.get("blank"):
                    _apply_crop(pg, p["crop"])   # before rotating: margins are relative to the unrotated view
                if p["rotation"]:
                    pg.set_rotation((pg.rotation + p["rotation"]) % 360)
            for pg, p in zip(new_doc, pages):
                if p.get("fields") and not p.get("blank"):
                    _fill_form(pg, p["fields"])
            if toc:
                new_doc.set_toc(toc)
            elif options.get("bookmarks") is not None:
                new_doc.set_toc([])   # all bookmarks removed on purpose

            # Before stamp / watermark / page numbers, so those are not blacked out
            redact = options.get("redact")
            if redact and _clean_keywords(redact.get("keywords")):
                _redact_text(new_doc, redact["keywords"])

            page_size = options.get("page_size")
            if page_size:
                resized = _resize_pages(new_doc, page_size)
                new_doc.close()
                new_doc = resized

            stamp_cache = {}
            for pg, p in zip(new_doc, pages):
                if p.get("stamp"):
                    _add_stamp(pg, p["stamp"], stamp_cache)

            has_textbox = False
            for pg, p in zip(new_doc, pages):
                for box in p.get("textboxes") or []:
                    if str(box.get("text", "")).strip():
                        _add_textbox(pg, box)
                        has_textbox = True

            for pg, p in zip(new_doc, pages):
                for mark in p.get("marks") or []:
                    _add_mark(pg, mark)

            nup = options.get("nup")
            if nup:
                # After stamps / text boxes (per source page), before watermark / page numbers
                # so those stay full size on each sheet
                laid = _nup_pages(new_doc, nup)
                new_doc.close()
                new_doc = laid

            if options.get("color_mode") in ("gray", "bw"):
                _convert_colors(new_doc, options["color_mode"])

            watermark = options.get("watermark")
            if watermark and watermark.get("text"):
                for pg in new_doc:
                    _add_watermark(pg, watermark)
            page_numbers = options.get("page_numbers")
            if page_numbers:
                _add_page_numbers(new_doc, page_numbers)
            if watermark or page_numbers or has_textbox:
                new_doc.subset_fonts()   # embed only the glyphs actually used
            _apply_metadata(new_doc, options)
            return new_doc
        except Exception:
            new_doc.close()
            raise

    def _save_kwargs(self, new_doc, options):
        """Apply image compression to new_doc and return the save() arguments."""
        save_opts = dict(garbage=4, deflate=True)
        level = COMPRESS_LEVELS.get(options.get("compress"))
        if level:
            threshold, target, quality = level
            new_doc.rewrite_images(dpi_threshold=threshold, dpi_target=target, quality=quality)
            save_opts.update(use_objstms=True)
        password = options.get("password")
        if password:
            # A separate random owner password keeps the permission
            # restrictions enforceable (with owner == user they'd be moot)
            save_opts.update(encryption=fitz.PDF_ENCRYPT_AES_256,
                             user_pw=password,
                             owner_pw=secrets.token_urlsafe(24),
                             permissions=ENCRYPTED_PERMS)
        return save_opts

    def _build_and_save(self, pages, out_path, options):
        new_doc = self._build_doc(pages, options)
        try:
            new_doc.save(out_path, **self._save_kwargs(new_doc, options))
        finally:
            new_doc.close()

    def _source_size(self, pages):
        """Total bytes of the distinct source files the pages come from."""
        total = 0
        for src in {p["src"] for p in pages if not p.get("blank")}:
            try:
                total += os.path.getsize(src)
            except OSError:
                pass
        return total

    def estimate_output_size(self, pages, options=None):
        """Size the output would have (built in memory, nothing written),
        for the chosen options and for each compression level."""
        options = dict(options or {})
        try:
            if not pages:
                return {"ok": False, "msg": "沒有頁面可預估！"}
            sizes = {}
            with self._lock:
                for level in dict.fromkeys([options.get("compress") or "none", "none", "medium", "high"]):
                    opts = {**options, "compress": level}
                    doc = self._build_doc(pages, opts)
                    try:
                        sizes[level] = len(doc.tobytes(**self._save_kwargs(doc, opts)))
                    finally:
                        doc.close()
            return {"ok": True, "original": self._source_size(pages), "sizes": sizes,
                    "current": sizes[options.get("compress") or "none"]}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    BATCH_MAX_FILES = 200

    def cancel_batch(self):
        """Ask a running batch_compress() to stop after the current file."""
        self._batch_cancel = True
        return True

    def get_batch_progress(self):
        return dict(getattr(self, "_batch_progress", {"done": 0, "total": 0, "name": ""}))

    def batch_compress(self, folder, out_dir, level="medium"):
        """Compress every .pdf directly inside `folder` into `out_dir` as
        <name>_compressed.pdf (never overwriting). Encrypted / broken files and
        files that would not shrink are reported as skipped, not fatal."""
        try:
            if level not in COMPRESS_LEVELS:
                level = "medium"
            folder = os.path.abspath(os.path.expanduser(folder or ""))
            out_dir = os.path.abspath(os.path.expanduser(out_dir or ""))
            if not os.path.isdir(folder):
                return {"ok": False, "msg": f"來源資料夾不存在：{folder}"}
            if not os.path.isdir(out_dir):
                return {"ok": False, "msg": f"輸出資料夾不存在：{out_dir}"}
            if os.path.normcase(folder) == os.path.normcase(out_dir):
                return {"ok": False, "msg": "輸出資料夾不能與來源資料夾相同！"}
            names = sorted(n for n in os.listdir(folder)
                           if n.lower().endswith(".pdf") and os.path.isfile(os.path.join(folder, n)))
            if not names:
                return {"ok": False, "msg": "來源資料夾內沒有 PDF 檔案！"}
            if len(names) > self.BATCH_MAX_FILES:
                return {"ok": False, "msg": f"檔案過多（{len(names)} 個），上限 {self.BATCH_MAX_FILES} 個！"}
            self._batch_cancel = False
            results, cancelled = [], False
            for i, name in enumerate(names):
                if self._batch_cancel:
                    cancelled = True
                    break
                self._batch_progress = {"done": i, "total": len(names), "name": name}
                src = os.path.join(folder, name)
                item = {"name": name, "status": "ok", "original": os.path.getsize(src)}
                try:
                    with self._lock:
                        doc = fitz.open(src)
                        try:
                            if doc.needs_pass:
                                item.update(status="skip", reason="已加密")
                            elif doc.page_count == 0:
                                item.update(status="skip", reason="沒有頁面")
                            else:
                                data = None
                                kwargs = self._save_kwargs(doc, {"compress": level})
                                data = doc.tobytes(**kwargs)
                        finally:
                            doc.close()
                    if item["status"] == "ok":
                        if len(data) >= item["original"]:
                            item.update(status="skip", reason="無法再縮小，保留原檔")
                        else:
                            base = _safe_prefix(name[:-4], "file")
                            path = _unique_path(os.path.join(out_dir, f"{base}_compressed.pdf"))
                            with open(path, "wb") as f:
                                f.write(data)
                            item.update(size=len(data), out=os.path.basename(path))
                except Exception as e:
                    item.update(status="skip", reason=f"無法處理（{e}）")
                results.append(item)
            self._batch_progress = {"done": len(results), "total": len(names), "name": ""}
            done = [r for r in results if r["status"] == "ok"]
            saved = sum(r["original"] - r["size"] for r in done)
            msg = f"已壓縮 {len(done)} / {len(names)} 個檔案，共節省 {_fmt_size(saved)}"
            if cancelled:
                msg += "（已取消）"
            return {"ok": True, "results": results, "saved": saved, "cancelled": cancelled, "msg": msg}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def plan_bookmark_split(self, entries, total, level=1):
        """Chapter groups for splitting by bookmark (see `_bookmark_groups`)."""
        try:
            groups = _bookmark_groups(entries or [], int(total), int(level))
            if not groups:
                return {"ok": False, "msg": "找不到可用的書籤"}
            return {"ok": True, "groups": groups}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def split_pdf(self, groups, folder, options=None):
        """groups: [{name, pages}]; each is saved as <folder>/<name>.pdf, never
        overwriting an existing file."""
        try:
            if not groups:
                return {"ok": False, "msg": "沒有要輸出的檔案！"}
            if not os.path.isdir(folder):
                return {"ok": False, "msg": f"資料夾不存在：{folder}"}
            count = 0
            with self._lock:
                self._close_thumb_doc()
                for group in groups:
                    name = _safe_prefix(group.get("name"), "part")
                    path = _unique_path(os.path.join(folder, f"{name}.pdf"))
                    self._build_and_save(group["pages"], path, options or {})
                    count += 1
            return {"ok": True, "count": count, "msg": f"已分割成 {count} 個檔案：{folder}"}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def export_images(self, pages, folder, fmt="png", dpi=150, options=None, prefix="",
                      quality=90):
        """Render each page to <folder>/<prefix>_001.<fmt>… (never overwriting);
        watermark / page number options apply, the PDF-only ones don't."""
        try:
            if not pages:
                return {"ok": False, "msg": "沒有頁面可匯出！"}
            if not os.path.isdir(folder):
                return {"ok": False, "msg": f"資料夾不存在：{folder}"}
            fmt = "jpg" if fmt == "jpg" else "png"
            zoom = float(dpi) / 72
            prefix = _safe_prefix(prefix)
            count = 0
            with self._lock:
                doc = self._build_doc(pages, options or {})
                try:
                    for i, page in enumerate(doc, start=1):
                        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                        path = _unique_path(os.path.join(folder, f"{prefix}_{i:03d}.{fmt}"))
                        if fmt == "jpg":
                            pix.save(path, jpg_quality=int(quality))
                        else:
                            pix.save(path)
                        count += 1
                finally:
                    doc.close()
            return {"ok": True, "count": count, "msg": f"已匯出 {count} 張圖片到：{folder}"}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def extract_embedded_images(self, pages, folder, prefix=""):
        """Save the images embedded in the given pages as-is (original format,
        no re-rendering) to <folder>/<prefix>_p003_1.<ext>, never overwriting.
        An image used on several pages is saved once; tiny (<16 px) ones are skipped."""
        try:
            if not pages:
                return {"ok": False, "msg": "沒有頁面可擷取！"}
            if not os.path.isdir(folder):
                return {"ok": False, "msg": f"資料夾不存在：{folder}"}
            prefix = _safe_prefix(prefix, "image")
            seen, count = set(), 0
            with self._lock:
                doc = self._build_doc(pages, {})
                try:
                    for pno, page in enumerate(doc, start=1):
                        n = 0
                        for img in page.get_images(full=True):
                            xref = img[0]
                            if xref in seen:
                                continue
                            seen.add(xref)
                            info = doc.extract_image(xref)
                            if not info or min(info.get("width", 0), info.get("height", 0)) < 16:
                                continue
                            n += 1
                            ext = _safe_prefix(info.get("ext") or "png", "png")
                            path = _unique_path(os.path.join(folder, f"{prefix}_p{pno:03d}_{n}.{ext}"))
                            with open(path, "wb") as f:
                                f.write(info["image"])
                            count += 1
                finally:
                    doc.close()
            if not count:
                return {"ok": False, "msg": "這些頁面沒有可擷取的內嵌圖片"}
            return {"ok": True, "count": count, "msg": f"已擷取 {count} 張圖片到：{folder}"}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def export_text(self, pages, path):
        """Write the embedded text of the given pages to a UTF-8 .txt file,
        each page headed by a separator line carrying its number."""
        try:
            if not pages:
                return {"ok": False, "msg": "沒有頁面可匯出！"}
            if not path.lower().endswith(".txt"):
                path += ".txt"
            with self._lock:
                doc = self._build_doc(pages, {})
                try:
                    chunks = [f"===== 第 {i} 頁 =====\n{page.get_text().strip()}\n"
                              for i, page in enumerate(doc, start=1)]
                    has_text = any(page.get_text().strip() for page in doc)
                finally:
                    doc.close()
            if not has_text:
                return {"ok": False, "msg": "這份是掃描影像，無法擷取文字"}
            with open(path, "w", encoding="utf-8", newline="\n") as f:
                f.write("\n".join(chunks))
            return {"ok": True, "count": len(chunks), "msg": f"已匯出 {len(chunks)} 頁文字：{path}"}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def detect_blank_pages(self, pages, threshold=0.002):
        """Return the positions (within `pages`) of pages that look blank:
        no text, no images, and almost no dark pixels at a low-DPI render.
        `threshold` is the largest tolerated fraction of non-white pixels."""
        try:
            with self._lock:
                doc = self._build_doc(pages, {})
                try:
                    blanks = []
                    for i, page in enumerate(doc):
                        if page.get_text().strip() or page.get_images():
                            continue
                        pix = page.get_pixmap(matrix=fitz.Matrix(0.5, 0.5),
                                              colorspace=fitz.csGRAY, alpha=False)
                        samples = pix.samples
                        dark = sum(1 for v in samples if v < 235)
                        if dark <= threshold * max(len(samples), 1):
                            blanks.append(i)
                finally:
                    doc.close()
            return {"ok": True, "blank": blanks}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def analyze_size(self, pages):
        """Estimate how much each page of `pages` weighs: raw size of its embedded
        images plus its content stream. An image used by several pages is counted
        once, on the first page that uses it (later pages list it as shared)."""
        try:
            with self._lock:
                doc = self._build_doc(pages, {})
                try:
                    seen, rows = set(), []
                    for i, page in enumerate(doc):
                        img_bytes, count, shared = 0, 0, 0
                        for img in page.get_images(full=True):
                            count += 1
                            try:
                                raw = doc.xref_stream_raw(img[0]) or b""
                            except Exception:
                                continue
                            # Pages are copied one by one, so identify a shared image
                            # by its bytes (saving merges identical streams as well)
                            key = hashlib.sha1(raw).digest()
                            if key in seen:
                                shared += 1
                                continue
                            seen.add(key)
                            img_bytes += len(raw)
                        content = 0
                        for xref in page.get_contents():
                            try:
                                content += len(doc.xref_stream_raw(xref) or b"")
                            except Exception:
                                pass
                        rows.append({"index": i, "images": count, "shared": shared,
                                     "image_bytes": img_bytes, "content_bytes": content,
                                     "bytes": img_bytes + content,
                                     "size": _fmt_size(img_bytes + content)})
                finally:
                    doc.close()
            rows.sort(key=lambda r: -r["bytes"])
            return {"ok": True, "pages": rows}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def suggest_crop(self, pages, safety_mm=3.0):
        """Suggest uniform crop margins (mm, as displayed) for `pages`: the smallest
        white margin on each side over all non-blank pages, minus a safety gap."""
        try:
            with self._lock:
                doc = self._build_doc([dict(p, crop=None) for p in pages], {})
                try:
                    boxes = [b for b in (_content_bbox(pg) for pg in doc) if b]
                finally:
                    doc.close()
            if not boxes:
                return {"ok": False, "msg": "找不到內容，無法偵測邊界"}
            pt = 72 / 25.4
            margins = [max(0.0, round(min(b[i] for b in boxes) / pt - safety_mm, 1)) for i in range(4)]
            return {"ok": True, "left": margins[0], "top": margins[1],
                    "right": margins[2], "bottom": margins[3], "pages": len(boxes)}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def browse_image(self):
        """Pick a stamp image; returns {path, b64} (b64 for the preview) or None."""
        result = webview.windows[0].create_file_dialog(
            webview.FileDialog.OPEN,
            directory=self._last_dir(),
            file_types=("圖片 (*.png;*.jpg;*.jpeg;*.bmp;*.gif)",),
        )
        if not result:
            return None
        return self.load_stamp_image(result[0])

    def load_stamp_image(self, path):
        """Validates the image and returns {ok, path, b64}; remembers it for next time."""
        try:
            pix = _load_stamp_pixmap(path, 1.0)
            if max(pix.width, pix.height) > 600:
                zoom = 600 / max(pix.width, pix.height)
                pix = fitz.Pixmap(pix, int(pix.width * zoom) or 1, int(pix.height * zoom) or 1, None)
            b64 = base64.b64encode(pix.tobytes("png")).decode()
            self._remember_dir(path)
            if self._settings.get("stamp_image") != path:
                self._settings["stamp_image"] = path
                _save_settings(self._settings)
            return {"ok": True, "path": path, "b64": f"data:image/png;base64,{b64}"}
        except Exception as e:
            return {"ok": False, "msg": f"無法讀取圖片：{e}"}

    def get_last_stamp_image(self):
        path = self._settings.get("stamp_image")
        if path and os.path.isfile(path):
            res = self.load_stamp_image(path)
            return res if res.get("ok") else None
        return None

    def count_redactions(self, pages, keywords):
        """Number of matches the keywords have in the pages as they will be saved."""
        try:
            keywords = _clean_keywords(keywords)
            if not keywords:
                return {"ok": False, "msg": "請輸入要塗黑的關鍵字！"}
            with self._lock:
                doc = self._build_doc(pages, {})
            try:
                hits = sum(len(pg.search_for(kw)) for pg in doc for kw in keywords)
                has_text = any(pg.get_text().strip() for pg in doc)
            finally:
                doc.close()
            return {"ok": True, "hits": hits, "has_text": has_text}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def get_form_fields(self, path, index):
        """Fillable form fields of one source page, for the form dialog."""
        try:
            with self._lock:
                doc = self._open_src(path)
                try:
                    return {"ok": True, "fields": _form_fields(doc[index])}
                finally:
                    doc.close()
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def get_preview(self, path, index):
        try:
            with self._lock:
                doc = self._open_src(path)
                try:
                    page = doc[index]
                    zoom = PREVIEW_PX / max(page.rect.width, page.rect.height, 1)
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                    b64 = base64.b64encode(pix.tobytes("jpeg", jpg_quality=85)).decode()
                finally:
                    doc.close()
            return {"ok": True, "b64": f"data:image/jpeg;base64,{b64}"}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def save_edited_pdf(self, pages, out, options=None):
        """
        pages   : list of {src, orig_idx, rotation, crop?: [l, t, r, b] pt, stamp?: {path, x, y, width, opacity}, textboxes?: [{text, x, y, size, color}], marks?: [{kind: highlight|rect|underline, x0, y0, x1, y1, color}], fields?: {field name: str|bool} (AcroForm values)} or {blank: true, width, height, rotation}
        out     : output path (empty = auto)
        options : {password, compress: "none" | "medium" | "high",
                   watermark: {text, size, opacity, diagonal},
                   page_numbers: {format, position, start, skip_first, size},
                   color_mode: "keep" | "gray" | "bw" (convert embedded images),
                   nup: {per_sheet: 2|4, orientation: portrait|landscape, margin (mm), border},
                   page_size: {size: A3|A4|A5|Letter|Legal|custom, width_mm, height_mm, fit: contain|cover},
                   redact: {keywords: [str]} (permanently removes the matching text),
                   bookmarks: [{level, title, bid}] (omit = keep source bookmarks),
                   meta_mode: "keep" | "clear" | "custom", title, author}
        """
        options = options or {}
        password = options.get("password", "")
        try:
            if not pages:
                return {"ok": False, "msg": "沒有頁面可儲存！"}

            first_src = next((p["src"] for p in pages if not p.get("blank")), "")
            first_dir = os.path.dirname(first_src) or "."
            out_path = out or _auto_name(first_dir, "edited")

            with self._lock:
                self._close_thumb_doc()   # output may overwrite that file
                self._build_and_save(pages, out_path, options)

            if password:
                self._passwords[out_path] = password
            else:
                self._passwords.pop(out_path, None)
            result = {"ok": True, "path": out_path, "msg": f"儲存成功！已儲存：{out_path}"}
            try:
                original, size = self._source_size(pages), os.path.getsize(out_path)
                result.update(original=original, size=size)
            except OSError:
                pass
            return result
        except Exception as e:
            return {"ok": False, "msg": str(e)}


def _bind_file_drop(window):
    """Files dropped from the OS: only the Python side gets their full paths."""
    def on_drop(e):
        files = e.get("dataTransfer", {}).get("files", [])
        paths = [f["pywebviewFullPath"] for f in files
                 if f.get("pywebviewFullPath", "").lower().endswith((".pdf",) + IMAGE_EXTS)]
        if paths:
            window.evaluate_js(f"handleDroppedFiles({json.dumps(paths)})")
        elif files:
            window.evaluate_js("showToast('只能拖入 PDF 或圖片檔案！', false)")

    doc_events = window.dom.document.events
    doc_events.dragenter += DOMEventHandler(lambda e: None, True, False)
    doc_events.dragover  += DOMEventHandler(lambda e: None, True, False, debounce=500)
    doc_events.drop      += DOMEventHandler(on_drop, True, False)


def _on_closing():
    if not _is_dirty:
        return True
    # Linux — GTK dialog
    try:
        import gi
        gi.require_version('Gtk', '3.0')
        from gi.repository import Gtk
        dialog = Gtk.MessageDialog(
            message_type=Gtk.MessageType.QUESTION,
            buttons=Gtk.ButtonsType.YES_NO,
            text="有未儲存的變更",
            secondary_text="確定要關閉嗎？未儲存的變更將會遺失。",
        )
        response = dialog.run()
        dialog.destroy()
        return response == Gtk.ResponseType.YES
    except Exception:
        pass
    # Windows — native MessageBox
    try:
        import ctypes
        result = ctypes.windll.user32.MessageBoxW(
            0,
            "確定要關閉嗎？未儲存的變更將會遺失。",
            "有未儲存的變更",
            0x0024,  # MB_YESNO | MB_ICONQUESTION
        )
        return result == 6  # IDYES
    except Exception:
        return True


if __name__ == "__main__":
    api = API()
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    web_dir = os.path.join(base_dir, "web")
    window = webview.create_window(
        "PDF Tools",
        url=os.path.join(web_dir, "index.html"),
        js_api=api,
        width=960,
        height=660,
        min_size=(720, 500),
    )
    window.events.closing += _on_closing
    webview.start(_bind_file_drop, window)
