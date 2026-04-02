"""
reporting/report_builder.py — Version 4
════════════════════════════════════════
SC Study DOCX Report Generator.

Changes in V4 (over V3)
────────────────────────
1.  Template compliance     — section order matches template exactly
2.  Heading + table glue    — w:keepWithNext on headings; table never orphaned
3.  Header/footer all pages — sectPr carries hdr/ftr refs through every section
4.  Ib Asym populated       — rated_ib_asym included in CB tables (Fix #4)
5.  Bus count logic         — only Switchgear + Switchboard counted (Fix #5)
6.  Column config           — all mappings live in reporting/column_config.py
7.  Excel export            — delegates to utils/excel_export.py (separate module)
8.  Code quality            — clear sections, docstrings, no duplication

Processing logic is completely unchanged.
"""

from __future__ import annotations

import copy
import io
import re
import zipfile
from datetime import date

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt, RGBColor

from reporting.column_config import (
    BUS_EVALUATED_TYPES, STATUS_CONDITIONAL, STATUS_EXCLUDED,
    STATUS_FAIL, STATUS_PASS,
    get_default_col_config, build_col_map,
    BUS_COLUMN_MAP, LVCB_COLUMN_MAP, HVCB_COLUMN_MAP,
)

# ── Colour palette ────────────────────────────────────────────────────────────
C_HDR   = RGBColor(0x1E, 0x3A, 0x5F)
C_SUB   = RGBColor(0x2E, 0x6D, 0xA4)
C_PASS  = RGBColor(0x1A, 0x7A, 0x4A)
C_FAIL  = RGBColor(0xC0, 0x39, 0x2B)
C_COND  = RGBColor(0xD6, 0x89, 0x10)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT  = RGBColor(0x22, 0x22, 0x22)
C_ROW1  = "EBF2FA"
C_ROW2  = "FFFFFF"
C_HDR_F = "1E3A5F"

# ── Page size constants (DXA: 1440/inch, ~56.7/mm) ───────────────────────────
PAGE_A4_PORTRAIT  = (11906, 16838, False)
PAGE_A3_PORTRAIT  = (16838, 23814, False)
PAGE_A3_LANDSCAPE = (23814, 16838, True)
MARGIN_NORMAL = 1440
MARGIN_WIDE   = 720

# Default relationship IDs — overridden dynamically from the template
# in _extract_hdr_ftr_rids().  These are fallback values only.
_HDR_RID = None
_FTR_RID = None


def _extract_hdr_ftr_rids(template_bytes: bytes) -> tuple[str | None, str | None]:
    """
    Read the template ZIP and find the **default** header/footer relationship IDs
    from the *last* body sectPr in word/document.xml.

    Returns (header_rId, footer_rId) or (None, None) if not found.
    """
    import zipfile as _zf

    try:
        with _zf.ZipFile(io.BytesIO(template_bytes), "r") as z:
            doc_xml = z.read("word/document.xml").decode("utf-8")
    except Exception:
        return (None, None)

    # Find the last sectPr (the body-level one kept after template strip)
    sect_matches = re.findall(
        r'<w:sectPr[^>]*>(.*?)</w:sectPr>', doc_xml, re.DOTALL
    )
    if not sect_matches:
        return (None, None)

    # Walk all sections to find the first one with type="default" hdr/ftr
    hdr_rid, ftr_rid = None, None
    for sect_body in sect_matches:
        h = re.search(
            r'<w:headerReference\s+w:type="default"\s+r:id="([^"]+)"', sect_body
        )
        f = re.search(
            r'<w:footerReference\s+w:type="default"\s+r:id="([^"]+)"', sect_body
        )
        if h and not hdr_rid:
            hdr_rid = h.group(1)
        if f and not ftr_rid:
            ftr_rid = f.group(1)
        if hdr_rid and ftr_rid:
            break

    return (hdr_rid, ftr_rid)


def _extract_all_section_configs(template_bytes: bytes) -> dict:
    """
    Read ALL sectPr blocks from the template and build a map of
    page-layout → (header_rId, footer_rId).

    Returns dict like:
      {
        "a4_portrait":   ("rId12", "rId13"),
        "a3_portrait":   ("rId14", "rId15"),
        "a3_landscape":  ("rId16", "rId17"),
        "default":       ("rId12", "rId13"),   # fallback
      }
    """
    import zipfile as _zf

    result = {}
    try:
        with _zf.ZipFile(io.BytesIO(template_bytes), "r") as z:
            doc_xml = z.read("word/document.xml").decode("utf-8")
    except Exception:
        return result

    sect_matches = re.findall(
        r'<w:sectPr[^>]*>(.*?)</w:sectPr>', doc_xml, re.DOTALL
    )

    for sect_body in sect_matches:
        h = re.search(
            r'<w:headerReference\s+w:type="default"\s+r:id="([^"]+)"', sect_body
        )
        f = re.search(
            r'<w:footerReference\s+w:type="default"\s+r:id="([^"]+)"', sect_body
        )
        if not h or not f:
            continue

        hdr_rid, ftr_rid = h.group(1), f.group(1)

        # Determine page layout from pgSz
        w_m = re.search(r'<w:pgSz[^>]+w:w="(\d+)"', sect_body)
        h_m = re.search(r'<w:pgSz[^>]+w:h="(\d+)"', sect_body)
        orient = re.search(r'w:orient="landscape"', sect_body)
        w_val = int(w_m.group(1)) if w_m else 11906
        h_val = int(h_m.group(1)) if h_m else 16838

        if orient:
            layout = "a3_landscape"
        elif w_val > 14000:
            layout = "a3_portrait"
        else:
            layout = "a4_portrait"

        if layout not in result:
            result[layout] = (hdr_rid, ftr_rid)

    # Always set a default fallback
    if "a4_portrait" in result:
        result["default"] = result["a4_portrait"]
    elif result:
        result["default"] = list(result.values())[0]

    return result


# ══════════════════════════════════════════════════════════════════════════════
# SECTION A — Template pre-processing  (header/footer merge-field resolution)
# ══════════════════════════════════════════════════════════════════════════════

def _resolve_jinja2_text(text: str, ctx: dict) -> str:
    """
    Resolve {{ var }}, {{ var | default('x') }}, and obj[N].attr patterns
    from *ctx*.  Used to pre-populate header/footer fields.
    """
    def _replace(m):
        expr        = m.group(1).strip()
        default_val = ""
        if "|" in expr:
            dflt = re.search(r"\|\s*default\(['\"]([^'\"]*)['\"]", expr)
            if dflt:
                default_val = dflt.group(1)
            expr = expr[:expr.index("|")].strip()

        # revisions[0].rev_no  etc.
        arr = re.match(r"(\w+)\[(\d+)\]\.(\w+)$", expr)
        if arr:
            base, idx, attr = arr.group(1), int(arr.group(2)), arr.group(3)
            lst = ctx.get(base, [])
            if isinstance(lst, list) and len(lst) > idx:
                item = lst[idx]
                return str(item.get(attr, default_val) if isinstance(item, dict) else default_val)
            return default_val

        # obj.attr
        if "." in expr:
            val = ctx
            for part in expr.split("."):
                val = val.get(part, default_val) if isinstance(val, dict) else default_val
            return str(val) if val else default_val

        return str(ctx.get(expr, default_val))

    return re.sub(r"\{\{(.+?)\}\}", _replace, text)


def _fix_xml_part(xml_bytes: bytes, ctx: dict) -> bytes:
    """
    Resolve Jinja2 placeholders inside one XML part (header/footer).
    Strips w:proofErr fragments that Word inserts around placeholder text,
    then replaces paragraph text with resolved values.
    """
    try:
        from lxml import etree
    except ImportError:
        s = xml_bytes.decode("utf-8")
        s = re.sub(r"<w:proofErr[^/]*/?>", "", s)
        return s.encode("utf-8")

    W  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    XS = "http://www.w3.org/XML/1998/namespace"

    try:
        root = etree.fromstring(xml_bytes)
    except Exception:
        return xml_bytes

    for proof in root.findall(f".//{{{W}}}proofErr"):
        p = proof.getparent()
        if p is not None:
            p.remove(proof)

    for para in root.iter(f"{{{W}}}p"):
        full_text = "".join(t.text or "" for t in para.iter(f"{{{W}}}t"))
        if "{{" not in full_text:
            continue
        resolved = _resolve_jinja2_text(full_text, ctx)
        if resolved == full_text:
            continue

        pPr       = para.find(f"{{{W}}}pPr")
        first_r   = para.find(f"{{{W}}}r")
        first_rPr = copy.deepcopy(first_r.find(f"{{{W}}}rPr")) if first_r is not None else None

        field_runs = [
            c for c in list(para)
            if c.tag == f"{{{W}}}r" and (
                c.find(f"{{{W}}}fldChar") is not None or
                c.find(f"{{{W}}}instrText") is not None
            )
        ]

        for child in list(para):
            para.remove(child)

        if pPr is not None:
            para.append(pPr)
        for fr in field_runs:
            para.append(fr)

        if not field_runs:
            r_elem = etree.SubElement(para, f"{{{W}}}r")
            if first_rPr is not None:
                r_elem.append(first_rPr)
            t_elem = etree.SubElement(r_elem, f"{{{W}}}t")
            t_elem.text = resolved
            if resolved and (resolved[0] == " " or resolved[-1] == " "):
                t_elem.set(f"{{{XS}}}space", "preserve")

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _preprocess_template(template_bytes: bytes, ctx: dict) -> bytes:
    """
    Pre-process DOCX template ZIP:
    1. Resolve {{ }} in ALL header*.xml and footer*.xml files
    2. Fix header table widths for A3 pages (header3.xml uses A4 width)
    3. Add w:updateFields to settings.xml for TOC auto-refresh

    NOTE: We no longer inject headerReference/footerReference into document.xml.
    The template already contains the correct references per section, and
    injecting wrong rIds was the root cause of missing headers/footers.
    """
    # Page content widths (page_w - left_margin - right_margin)
    _A3_PORTRAIT_CONTENT_W  = 16838 - 1440 - 1440   # 13958
    _A3_LANDSCAPE_CONTENT_W = 23814 - 1800 - 1800    # 20214

    in_buf  = io.BytesIO(template_bytes)
    out_buf = io.BytesIO()

    with zipfile.ZipFile(in_buf, "r") as zin, \
         zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)

            # Resolve merge fields in ALL header/footer XML parts
            fname = item.filename.split("/")[-1] if "/" in item.filename else ""
            if re.match(r"(header|footer)\d*\.xml$", fname) and \
               item.filename.startswith("word/"):
                data = _fix_xml_part(data, ctx)

                # Fix header3.xml table width for A3 portrait
                # The template ships with A4 width (9026) but A3 portrait
                # needs the full content width so client name aligns right.
                if fname == "header3.xml":
                    data = _fix_header_table_width(
                        data, _A3_PORTRAIT_CONTENT_W
                    )

            elif item.filename == "word/settings.xml":
                s = data.decode("utf-8")
                if "updateFields" not in s:
                    s = s.replace(
                        "</w:settings>",
                        '<w:updateFields w:val="true"/></w:settings>',
                    )
                data = s.encode("utf-8")

            zout.writestr(item, data)

    return out_buf.getvalue()


def _fix_header_table_width(xml_data: bytes, target_width: int) -> bytes:
    """
    Adjust <w:tblW> and <w:gridCol> widths in a header/footer XML part
    so the table stretches to the full page content width.
    Proportionally scales all columns.
    """
    s = xml_data.decode("utf-8") if isinstance(xml_data, bytes) else xml_data

    # Find current table width
    m = re.search(r'<w:tblW\s+w:w="(\d+)"', s)
    if not m:
        return xml_data if isinstance(xml_data, bytes) else xml_data.encode("utf-8")

    old_w = int(m.group(1))
    if old_w >= target_width - 100:  # already wide enough
        return xml_data if isinstance(xml_data, bytes) else xml_data.encode("utf-8")

    ratio = target_width / old_w

    # Scale tblW
    s = re.sub(
        r'(<w:tblW\s+w:w=")(\d+)(")',
        lambda m2: f'{m2.group(1)}{target_width}{m2.group(3)}',
        s,
    )
    # Scale gridCol widths
    s = re.sub(
        r'(<w:gridCol\s+w:w=")(\d+)(")',
        lambda m2: f'{m2.group(1)}{int(int(m2.group(2)) * ratio)}{m2.group(3)}',
        s,
    )
    # Scale tcW (cell widths)
    s = re.sub(
        r'(<w:tcW\s+w:w=")(\d+)(")',
        lambda m2: f'{m2.group(1)}{int(int(m2.group(2)) * ratio)}{m2.group(3)}',
        s,
    )

    return s.encode("utf-8") if isinstance(xml_data, bytes) else s


# ══════════════════════════════════════════════════════════════════════════════
# SECTION B — Page/section helpers
# ══════════════════════════════════════════════════════════════════════════════

def _get_page_config(n_cols: int) -> tuple:
    """Return (width_dxa, height_dxa, landscape) for the given column count."""
    if n_cols <= 5:  return PAGE_A4_PORTRAIT
    if n_cols <= 8:  return PAGE_A3_PORTRAIT
    return PAGE_A3_LANDSCAPE


def _apply_section_props(para, width_dxa: int, height_dxa: int,
                          landscape: bool, margin: int = MARGIN_NORMAL,
                          hdr_rid: str | None = _HDR_RID,
                          ftr_rid: str | None = _FTR_RID):
    """
    Embed a sectPr into *para*'s pPr.
    Carries hdr/ftr references so header+footer appear even on pages
    generated by section breaks (Fix #3).
    """
    pPr = para._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:sectPr")):
        pPr.remove(old)

    sectPr = OxmlElement("w:sectPr")

    # ── Fix #3: always carry hdr/ftr refs ────────────────────────────────────
    if hdr_rid:
        h = OxmlElement("w:headerReference")
        h.set(qn("w:type"), "default"); h.set(qn("r:id"), hdr_rid)
        sectPr.append(h)
    if ftr_rid:
        f = OxmlElement("w:footerReference")
        f.set(qn("w:type"), "default"); f.set(qn("r:id"), ftr_rid)
        sectPr.append(f)

    pgSz = OxmlElement("w:pgSz")
    pgSz.set(qn("w:w"), str(width_dxa))
    pgSz.set(qn("w:h"), str(height_dxa))
    if landscape:
        pgSz.set(qn("w:orient"), "landscape")
    sectPr.append(pgSz)

    pgMar = OxmlElement("w:pgMar")
    for attr, val in [
        ("w:top", MARGIN_NORMAL), ("w:bottom", MARGIN_NORMAL),
        ("w:left", margin),       ("w:right", margin),
        ("w:header", 708),        ("w:footer", 708), ("w:gutter", 0),
    ]:
        pgMar.set(qn(attr), str(val))
    sectPr.append(pgMar)
    pPr.append(sectPr)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION C — Row/table formatting helpers
# ══════════════════════════════════════════════════════════════════════════════

def _set_row_no_split(row) -> None:
    """Prevent a table row from splitting across pages (w:cantSplit)."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        el = OxmlElement("w:cantSplit")
        el.set(qn("w:val"), "true")
        trPr.append(el)


def _set_row_header(row) -> None:
    """Repeat this row as table header on each new page (w:tblHeader)."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def _keep_with_next(para) -> None:
    """
    Keep this paragraph on the same page as the next element (w:keepWithNext).
    Used on headings so they never appear orphaned at the bottom of a page
    with the table on the next page.  (Fix #2)
    """
    pPr = para._p.get_or_add_pPr()
    if pPr.find(qn("w:keepWithNext")) is None:
        kwn = OxmlElement("w:keepWithNext")
        kwn.set(qn("w:val"), "true")
        pPr.append(kwn)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION D — Table of Contents field
# ══════════════════════════════════════════════════════════════════════════════

def _insert_toc(doc) -> None:
    """Insert a Word TOC field (dirty=true; auto-updates when file opens)."""
    para = doc.add_paragraph()
    p    = para._p

    def _fld(ftype):
        r  = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), ftype)
        if ftype == "begin":
            fc.set(qn("w:dirty"), "true")
        r.append(fc)
        return r

    def _instr(txt):
        r  = OxmlElement("w:r")
        it = OxmlElement("w:instrText")
        it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        it.text = txt
        r.append(it)
        return r

    def _text(txt):
        r  = OxmlElement("w:r")
        rP = OxmlElement("w:rPr"); rP.append(OxmlElement("w:noProof"))
        r.append(rP)
        t  = OxmlElement("w:t"); t.text = txt
        r.append(t)
        return r

    p.append(_fld("begin"))
    p.append(_instr(' TOC \\o "1-3" \\h \\z \\u '))
    p.append(_fld("separate"))
    p.append(_text("[Press Ctrl+A then F9 in Word to update Table of Contents]"))
    p.append(_fld("end"))
    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION E — Low-level paragraph / run helpers
# ══════════════════════════════════════════════════════════════════════════════

def _shd(cell, fill_hex: str) -> None:
    """Apply solid shading to a table cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  fill_hex.lstrip("#").upper())
    tcPr.append(shd)


def _row_shd(row, fill_hex: str) -> None:
    """Apply shading to every cell in a row."""
    for c in row.cells:
        _shd(c, fill_hex)


def _run(para, text: str, bold=False, italic=False,
         color: RGBColor | None = None, size: int = 9) -> None:
    """Add a run to *para* with the given formatting."""
    r = para.add_run(str(text))
    r.bold, r.italic = bold, italic
    r.font.name, r.font.size = "Arial", Pt(size)
    if color:
        r.font.color.rgb = color


def _status_color(val: str) -> RGBColor | None:
    """Return colour for a status value, or None for default."""
    v = str(val).upper()
    if "FAIL" in v:        return C_FAIL
    if "CONDITIONAL" in v: return C_COND
    if "PASS" in v:        return C_PASS
    return C_TEXT


def _h(doc, text: str, level: int = 1):
    """
    Add a heading paragraph.
    Automatically applies w:keepWithNext so the heading stays with the
    next element (table or paragraph). (Fix #2)
    """
    for style_name in (f"heading {level}", f"Heading {level}"):
        try:
            para = doc.add_paragraph(text, style=style_name)
            _keep_with_next(para)   # ← Fix #2
            return para
        except KeyError:
            continue
    # Fallback for documents without heading styles
    para = doc.add_paragraph(text)
    for r in para.runs:
        r.bold = True
        r.font.size  = Pt(max(10, 18 - (level - 1) * 2))
        r.font.color.rgb = C_HDR
    _keep_with_next(para)
    return para


def _p(doc, text: str, bold=False, italic=False,
        size: int = 10, indent: bool = False):
    """Add a body paragraph."""
    para = doc.add_paragraph()
    if indent:
        para.paragraph_format.left_indent = Inches(0.3)
    _run(para, text, bold=bold, italic=italic, size=size)
    return para


def _bullet(doc, text: str):
    """Add a bullet-point paragraph."""
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Inches(0.3)
    _run(para, chr(8226) + " " + text, size=10)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION F — Result table builder (core)
# ══════════════════════════════════════════════════════════════════════════════

def _result_table(
    doc,
    df: pd.DataFrame,
    col_map: dict[str, str],
    status_col: str = "overall_status",
    *,
    use_template: bool = False,
    section_configs: dict | None = None,
    heading_text: str | None = None,
    heading_level: int = 3,
) -> None:
    """
    Build a styled, paginated result table.

    • Heading is placed INSIDE this function so it is always directly above
      the table, even when section breaks change the page size.
    • w:cantSplit on every data row (row never splits mid-page)
    • w:tblHeader on header row (repeats on continuation pages)
    • Auto-fit table to page width
    • Dynamic page sizing: section breaks with correct hdr/ftr rIds

    Parameters
    ----------
    heading_text  : If provided, inserts a heading before the table.
                    For wide tables, the heading is placed AFTER the section
                    break so heading + table are always on the same page.
    heading_level : Heading level (default 3 for sub-headings).
    """
    if df is None or df.empty:
        if heading_text:
            _h(doc, heading_text, heading_level)
        _p(doc, "No data available for this section.")
        return

    disp_cols = [k for k in col_map if k in df.columns]
    if not disp_cols:
        if heading_text:
            _h(doc, heading_text, heading_level)
        _p(doc, "No matching columns found.")
        return

    n_cols = len(disp_cols)
    needs_wide = n_cols > 5 and section_configs

    # Determine page config and font size
    if needs_wide:
        if n_cols > 8:
            layout_key = "a3_landscape"
            page_cfg   = PAGE_A3_LANDSCAPE
            font_sz    = 7
        else:
            layout_key = "a3_portrait"
            page_cfg   = PAGE_A3_PORTRAIT
            font_sz    = 7
        margin = MARGIN_WIDE

        # Get correct hdr/ftr rIds for this page layout
        rids = section_configs.get(
            layout_key, section_configs.get("default", (None, None))
        )
        hdr_rid, ftr_rid = rids if rids else (None, None)

        # Section break BEFORE — attach to LAST existing paragraph
        # (avoids creating an empty paragraph that becomes a blank page)
        a4_rids = section_configs.get(
            "a4_portrait", section_configs.get("default", (None, None))
        )
        last_para = doc.paragraphs[-1] if doc.paragraphs else doc.add_paragraph()
        _apply_section_props(
            last_para,
            *PAGE_A4_PORTRAIT,
            hdr_rid=a4_rids[0] if a4_rids else None,
            ftr_rid=a4_rids[1] if a4_rids else None,
        )
    else:
        font_sz = 8
        margin  = MARGIN_NORMAL

    # ── Heading — placed AFTER section break, BEFORE table ────────────────────
    if heading_text:
        _h(doc, heading_text, heading_level)

    # ── Build table ───────────────────────────────────────────────────────────
    tbl = doc.add_table(rows=1, cols=n_cols)
    tbl.style     = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Auto-fit behaviour: allow table to auto-fit to window width
    tbl.autofit = True
    tblPr = tbl._tbl.tblPr
    if tblPr is not None:
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "autofit")
        tblPr.append(layout)

    hdr_row = tbl.rows[0]
    _set_row_header(hdr_row)     # repeat on page break
    _set_row_no_split(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, key in enumerate(disp_cols):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, col_map[key], bold=True, color=C_WHITE, size=font_sz)

    for ri, (_, row) in enumerate(df[disp_cols].iterrows()):
        tr = tbl.add_row()
        _set_row_no_split(tr)    # row never splits across pages
        _row_shd(tr, C_ROW1 if ri % 2 == 0 else C_ROW2)
        for ci, key in enumerate(disp_cols):
            val = row[key]
            if pd.isna(val):
                val = "—"
            p = tr.cells[ci].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            color   = _status_color(str(val)) if key == status_col else None
            is_bold = key == status_col and str(val).upper() in ("FAIL", "PASS (CONDITIONAL)")
            val_str = f"{val:.3f}" if isinstance(val, float) else str(val)
            _run(p, val_str, bold=is_bold, color=color, size=font_sz)

    # Section break AFTER — restore A4 portrait with correct rIds
    if needs_wide:
        _apply_section_props(
            doc.add_paragraph(),
            page_cfg[0], page_cfg[1], page_cfg[2],
            margin=margin,
            hdr_rid=hdr_rid, ftr_rid=ftr_rid,
        )
    else:
        doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION G — Specialised tables
# ══════════════════════════════════════════════════════════════════════════════

def _meta_table(doc, rows: list[tuple[str, str]]) -> None:
    """Two-column project metadata table (cover page)."""
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.style = "Table Grid"
    for i, (label, value) in enumerate(rows):
        r = tbl.rows[i]
        _shd(r.cells[0], "2C4770")
        _run(r.cells[0].paragraphs[0], label, bold=True, color=C_WHITE, size=9)
        _run(r.cells[1].paragraphs[0], str(value) if value else "—", size=9)
    doc.add_paragraph()


def _summary_table(doc, processed: dict) -> None:
    """
    Executive summary pass/fail table.
    Fix #5: Bus counts only Switchgear + Switchboard (not 'Other').
    """
    hdrs = ["Scenario", "Equipment", "Evaluated", "Pass", "Fail", "Conditional", "Pass Rate"]
    tbl  = doc.add_table(rows=1, cols=len(hdrs))
    tbl.style = "Table Grid"

    hdr_row = tbl.rows[0]
    _set_row_header(hdr_row)
    _set_row_no_split(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, h in enumerate(hdrs):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=C_WHITE, size=8)

    ri = 0
    for sc_name, data in processed.items():
        for eq_type in ("bus", "lvcb", "hvcb"):
            df = data.get(eq_type)
            if df is None or df.empty or "overall_status" not in df.columns:
                continue

            # Fix #5: filter bus to evaluated types only
            if eq_type == "bus" and "bus_type" in df.columns:
                df_eval = df[df["bus_type"].isin(BUS_EVALUATED_TYPES)].copy()
            else:
                df_eval = df[df["overall_status"] != STATUS_EXCLUDED].copy()

            total = len(df_eval)
            pass_ = int((df_eval["overall_status"] == STATUS_PASS).sum())
            fail_ = int((df_eval["overall_status"] == STATUS_FAIL).sum())
            cond  = int(df_eval["overall_status"].str.contains("Conditional", na=False).sum())
            rate  = f"{round((pass_ + cond) / total * 100, 1)}%" if total > 0 else "—"

            # Equation validation: Total = Pass + Fail + Conditional
            # (verify the math is consistent)
            assert pass_ + fail_ + cond <= total, "Summary count mismatch"

            vals = [sc_name, eq_type.upper(), total, pass_, fail_, cond, rate]
            row  = tbl.add_row()
            _set_row_no_split(row)
            _row_shd(row, C_ROW1 if ri % 2 == 0 else C_ROW2)
            for ci, v in enumerate(vals):
                p = row.cells[ci].paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                color = C_FAIL if ci == 4 and isinstance(v, int) and v > 0 else None
                _run(p, str(v), color=color, size=8)
            ri += 1

    doc.add_paragraph()


def _non_compliant_table(doc, processed: dict, col_config: dict | None = None,
                         nc_columns: list[str] | None = None) -> None:
    """
    Non-compliant items table (Observations section).

    Parameters
    ----------
    nc_columns : list[str] | None — which columns to show.
        Valid keys: "Scenario", "Type", "Equipment ID", "Location / Bus",
                    "Rated", "Simulated", "Utilization", "Status", "Remark"
        If None, shows all columns.
    """
    # Build reverse label maps for rated/sim columns
    _bus_cfg  = col_config.get("bus", {}) if col_config else {}
    _lvcb_cfg = col_config.get("lvcb", {}) if col_config else {}
    _hvcb_cfg = col_config.get("hvcb", {}) if col_config else {}

    def _label(eq_type, key, fallback):
        cfg = {"bus": _bus_cfg, "lvcb": _lvcb_cfg, "hvcb": _hvcb_cfg}.get(eq_type, {})
        return cfg.get(key, fallback)

    # Default columns if none specified
    if not nc_columns:
        nc_columns = [
            "Scenario", "Type", "Equipment ID", "Location / Bus",
            "Rated", "Simulated", "Status", "Remark",
        ]

    rows_data = []
    for sc_name, data in processed.items():
        for eq_type, id_col in [("bus","bus_id"),("lvcb","cb_id"),("hvcb","cb_id")]:
            df = data.get(eq_type)
            if df is None or "overall_status" not in df.columns:
                continue
            for _, r in df[df.overall_status.isin(
                [STATUS_FAIL, STATUS_CONDITIONAL]
            )].iterrows():
                rated_val = r.get("rated_ik", r.get("rated_ip", "—"))
                sim_val   = r.get("sim_ik",   r.get("sim_ip",   "—"))
                util_val  = r.get("ik_utilization", r.get("ip_utilization", "—"))
                rated_lbl = _label(eq_type, "rated_ik",
                            _label(eq_type, "rated_ip", "Rated (kA)"))
                sim_lbl   = _label(eq_type, "sim_ik",
                            _label(eq_type, "sim_ip", "Simulated (kA)"))

                row_dict = {}
                if "Scenario" in nc_columns:
                    row_dict["Scenario"] = sc_name
                if "Type" in nc_columns:
                    row_dict["Type"] = eq_type.upper()
                if "Equipment ID" in nc_columns:
                    row_dict["Equipment ID"] = r.get(id_col, "—")
                if "Location / Bus" in nc_columns:
                    row_dict["Location / Bus"] = r.get("bus", r.get("nominal_kv", "—"))
                if "Rated" in nc_columns:
                    row_dict[rated_lbl] = rated_val
                if "Simulated" in nc_columns:
                    row_dict[sim_lbl] = sim_val
                if "Utilization" in nc_columns:
                    row_dict["Utilization %"] = util_val
                if "Status" in nc_columns:
                    row_dict["Status"] = r.get("overall_status", "—")
                if "Remark" in nc_columns:
                    row_dict["Remark"] = r.get("engineer_remark", "")

                rows_data.append(row_dict)

    if not rows_data:
        _p(doc, "No non-compliant items identified. All equipment ratings are adequate.")
        return
    df_nc = pd.DataFrame(rows_data)
    status_key = "Status" if "Status" in df_nc.columns else "overall_status"
    _result_table(doc, df_nc, {c: c for c in df_nc.columns}, status_key)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION H — Static boilerplate sections
# ══════════════════════════════════════════════════════════════════════════════

_METHODOLOGY_TEXT = (
    "A Short circuit study is done to ensure that the electrical equipment "
    "remain safe and physically intact in case of short circuit faults at "
    "various points on the power system and also provide the baseline "
    "information for properly setting up the corresponding protection devices. "
    "Two types of faults are generally considered — three phase fault and line "
    "to ground fault. Short circuit current values are calculated for both "
    "types of faults, as they are equally significant.\n\n"
    "The calculated short circuit currents are compared to the rating of the "
    "equipment as per the approved design drawings.\n\n"
    "Short circuit fault level calculations were performed in accordance with "
    "IEC 60909-0:2016 using the Voltage Source Method (Method C – Equivalent Frequency)."
)

_ASSUMPTIONS = [
    "The network data used in this study is based on the approved design drawings "
    "and equipment data sheets.",
    "Transformer impedances are at the rated tap positions unless otherwise stated.",
    "Motor contribution is included as per IEC 60909-0:2016 methodology.",
    "Grid source impedance is based on the utility data sheet or network equivalent.",
    "Cable impedances are calculated at operating temperature (90°C for XLPE).",
    "All circuit breakers are assumed to be in their normal open/closed positions.",
]

_GLOSSARY = [
    ("01", "A: Ampere"),
    ("02", "Bus: Busbar within a Panel Enclosure"),
    ("03", "CBL: Cable"),
    ("04", "CF: Crest Factor"),
    ("05", "'C' Factor: Correction Factor"),
    ("06", "COS-Phi: Cosine of phase angle difference between voltage and current"),
    ("07", "HVCB: High Voltage Circuit Breaker"),
    ("08", "I'k: steady-state fault current RMS value in kA (typically 6 to 30 cycles)"),
    ("09", 'I"k: Initial fault current RMS value in kA (typically 0 up to 6 cycles)'),
    ("10", "Ib aSym: 3 phase asymmetrical bolted fault current in kA"),
    ("11", "Ib Sym: 3 phase symmetrical bolted fault current in kA"),
    ("12", "Idc: Direct Current component of fault current in kA"),
    ("13", "Ip: Peak value of fault current in kA"),
    ("14", "Ith: Thermal Current value of fault current in kA"),
    ("15", "kA: kilo ampere"),
    ("16", "PF: Power Factor"),
    ("17", "RMS: Root Mean Square value"),
    ("18", "U: Line to Line voltage"),
    ("19", "V: Line-Neutral voltage"),
    ("20", "VA: Apparent Power unit in VA"),
    ("21", "VAr: Reactive Power unit in VA-reactive"),
    ("22", "W: Active Power unit in Watt"),
]

_DEFINITIONS = [
    ("01", 'Initial Symmetrical Short circuit current (I"k)',
     "This is the rms value of the AC symmetrical component of an available "
     "short-circuit current applicable at the instant of short-circuit if the "
     "impedance remains at zero time value."),
    ("02", "Peak Short Circuit Current (ip)",
     "This is the maximum possible instantaneous value of the available "
     "short-circuit current."),
    ("03", "Symmetrical Short Circuit Breaking Current (Ib)",
     "This is the rms value of an integral cycle of the symmetrical AC component "
     "of the available short-circuit current at the instant of contact separation "
     "of the first pole of a switching device."),
    ("04", "Steady-State Short Circuit Current (Ik)",
     "This is the rms value of the short-circuit current, which remains after "
     "the decay of the transient phenomena."),
    ("05", "Subtransient Voltage (E\") of a Synchronous Machine",
     "This is the rms value of the symmetrical internal voltage of a synchronous "
     "machine which is active behind the subtransient reactance Xd\" at the "
     "moment of short-circuit."),
    ("06", "Far-From-Generator Short Circuit",
     "A short-circuit condition during which the magnitude of the symmetrical AC "
     "component of available short-circuit current remains essentially constant."),
    ("07", "Near-To-Generator Short Circuit",
     "A short-circuit condition to which at least one synchronous machine "
     "contributes a prospective initial short-circuit current which is more than "
     "twice the generator's rated current."),
    ("08", "Subtransient Reactance (Xd\") of a Synchronous Machine",
     "This is the effective reactance at the moment of short-circuit. For "
     "calculation of short-circuit currents, the saturated value of (Xd\") is taken."),
]


def _add_methodology(doc, study_standard: str) -> None:
    _h(doc, "Study Methodology", 1)
    _p(doc, _METHODOLOGY_TEXT, size=10)
    _h(doc, "Calculation Method", 2)
    _p(doc, "Short Circuit Calculation IEC 60909, 2016", bold=True, size=10)
    for item in [
        'Initial symmetrical short-circuit current (I"k) is calculated: '
        'I"k = c × Un / (√3 × Zk)',
        "Peak short-circuit current (ip) is calculated: ip = κ × √2 × I\"k",
    ]:
        _bullet(doc, item)
    _h(doc, "Study Standard", 2)
    _p(doc, f"This study was conducted in accordance with {study_standard}.", size=10)


def _add_assumptions(doc) -> None:
    _h(doc, "Study Assumptions", 1)
    _p(doc, "The following assumptions apply to this study:", size=10)
    for i, a in enumerate(_ASSUMPTIONS, 1):
        _bullet(doc, f"{i}. {a}")


def _set_col_widths(tbl, widths_dxa: list[int]) -> None:
    """Set explicit column widths on a table (DXA units, 1440 = 1 inch)."""
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    if tblPr is not None:
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblPr.append(layout)
    for row in tbl.rows:
        for ci, w in enumerate(widths_dxa):
            if ci < len(row.cells):
                tc = row.cells[ci]._tc
                tcPr = tc.get_or_add_tcPr()
                tcW = OxmlElement("w:tcW")
                tcW.set(qn("w:w"), str(w))
                tcW.set(qn("w:type"), "dxa")
                tcPr.append(tcW)


def _add_glossary(doc) -> None:
    """Glossary table — Sr.No. narrow, Particulars wide (fit to content)."""
    doc.add_page_break()
    _h(doc, "Glossary of Terms", 1)
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Column widths: Sr.No (1 inch) | Particulars (remaining ~5.3 inches)
    _set_col_widths(tbl, [1080, 7946])

    hdr = tbl.rows[0]
    _set_row_header(hdr)
    _row_shd(hdr, C_HDR_F)
    for i, label in enumerate(["Sr. No.", "Particulars"]):
        p = hdr.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, label, bold=True, color=C_WHITE, size=9)

    for i, (num, text) in enumerate(_GLOSSARY):
        r = tbl.add_row()
        _set_row_no_split(r)
        _row_shd(r, C_ROW1 if i % 2 == 0 else C_ROW2)
        r.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(r.cells[0].paragraphs[0], num,  bold=True, size=9)
        _run(r.cells[1].paragraphs[0], text, size=9)
    # Set widths again after adding rows (python-docx resets on add_row)
    _set_col_widths(tbl, [1080, 7946])
    doc.add_paragraph()


def _add_definitions(doc) -> None:
    """Definition table — Sr.No. narrow, Term medium, Definition wide."""
    _h(doc, "Definition of Terms", 1)
    _p(doc, "IEC Standards use the following definitions, which are relevant "
       "in the calculations and outputs of ETAP.", size=10)
    tbl = doc.add_table(rows=1, cols=3)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Column widths: Sr.No (0.7in) | Term (2.3in) | Definition (remaining ~3.3in)
    _set_col_widths(tbl, [1008, 3312, 4706])

    hdr = tbl.rows[0]
    _set_row_header(hdr)
    _row_shd(hdr, C_HDR_F)
    for i, label in enumerate(["Sr. No.", "Term", "Definition"]):
        p = hdr.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, label, bold=True, color=C_WHITE, size=9)

    for i, (num, term, defn) in enumerate(_DEFINITIONS):
        r = tbl.add_row()
        _set_row_no_split(r)
        _row_shd(r, C_ROW1 if i % 2 == 0 else C_ROW2)
        r.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(r.cells[0].paragraphs[0], num,  bold=True, size=9)
        _run(r.cells[1].paragraphs[0], term, bold=True, size=9)
        _run(r.cells[2].paragraphs[0], defn, size=9)
    _set_col_widths(tbl, [1008, 3312, 4706])
    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION H2 — Utility/Grid, Scope auto-detect, Scenarios, Annexure helpers
# ══════════════════════════════════════════════════════════════════════════════

def _build_scope_from_bus_data(processed: dict) -> list[str]:
    """
    Auto-generate scope items from bus voltage data.
    Groups voltages into HV (≥ 1 kV) and LV (< 1 kV).
    """
    all_voltages = set()
    for _sc_name, data in processed.items():
        bus_df = data.get("bus")
        if bus_df is not None and "nominal_kv" in bus_df.columns:
            for v in bus_df["nominal_kv"].dropna().unique():
                try:
                    all_voltages.add(float(v))
                except (ValueError, TypeError):
                    pass
    if not all_voltages:
        return [
            "Refer to single line diagram for voltage levels",
            "All switchgear and switchboards connected to the evaluated buses",
        ]

    hv = sorted([v for v in all_voltages if v >= 1.0], reverse=True)
    lv = sorted([v for v in all_voltages if v < 1.0], reverse=True)

    items = []
    if hv:
        hv_str = ", ".join(f"{v:g} kV" for v in hv)
        items.append(f"High Voltage (HV) system — {hv_str}")
    if lv:
        lv_str = ", ".join(f"{v:g} kV" for v in lv)
        items.append(f"Low Voltage (LV) system — {lv_str}")
    items.append("All switchgear and switchboards connected to the evaluated buses")
    return items


def _utility_grid_table(doc, utility_data: list[dict]) -> None:
    """
    Utility / Grid Connection Data table.
    Each entry: {connection_point, three_phase_kA, phase_earth_kA, xr_ratio, voltage_kV}
    """
    _h(doc, "Utility / Grid Connection", 2)

    hdrs = ["Connection Point", "3-Phase (kA)", "Ph-E (kA)", "X/R Ratio", "Voltage (kV)"]
    tbl  = doc.add_table(rows=1, cols=len(hdrs))
    tbl.style = "Table Grid"
    tbl.autofit = True

    hdr_row = tbl.rows[0]
    _set_row_header(hdr_row)
    _set_row_no_split(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, h in enumerate(hdrs):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=C_WHITE, size=9)

    for ri, ud in enumerate(utility_data):
        row = tbl.add_row()
        _set_row_no_split(row)
        _row_shd(row, C_ROW1 if ri % 2 == 0 else C_ROW2)
        vals = [
            ud.get("connection_point", "—"),
            ud.get("three_phase_kA", "—"),
            ud.get("phase_earth_kA", "—"),
            ud.get("xr_ratio", "—"),
            ud.get("voltage_kV", "—"),
        ]
        for ci, v in enumerate(vals):
            p = row.cells[ci].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            v_str = f"{v:.3f}" if isinstance(v, float) else str(v)
            _run(p, v_str, size=9)
    doc.add_paragraph()


def _scenarios_studied_section(doc, scenarios: list[dict]) -> None:
    """
    Scenarios Studied section matching template structure.
    Each scenario: {name, description, fault_types: [...]}
    """
    _h(doc, "Scenarios Studied", 1)
    _p(doc, "The following operating scenarios were analysed:", size=10)

    # Scenario list with descriptions
    for idx, sc in enumerate(scenarios, 1):
        name = sc.get("name", f"Scenario {idx}")
        desc = sc.get("description", "")
        text = f"{idx}. {name}"
        if desc:
            text += f" — {desc}"
        _bullet(doc, text)

    # Fault Types Evaluated sub-section
    _h(doc, "Fault Types Evaluated", 2)
    for sc in scenarios:
        name = sc.get("name", "")
        fault_types = sc.get("fault_types", [])
        if fault_types:
            _p(doc, f"{name}:", bold=True, size=10)
            for ft in fault_types:
                _bullet(doc, ft)
    doc.add_paragraph()


def _annexure_blank_pages(doc, annexure_titles: list[str]) -> None:
    """
    Dynamic annexure heading pages for PDF insertion.
    Each non-empty title gets: page break → Heading 1 → placeholder text.
    No section breaks = header/footer stays intact from template.
    Up to 10 annexures (A through J).
    """
    if not annexure_titles:
        return

    for idx, title in enumerate(annexure_titles[:10]):
        title = (title or "").strip()
        if not title:
            continue
        letter = chr(ord("A") + idx)
        doc.add_page_break()
        _h(doc, f"Annexure {letter} — {title}", 1)
        _p(doc, " ", size=10)  # blank space for PDF merge
        _p(doc, f"[Reserved for PDF merge — attach {title} document here]",
           italic=True, size=9)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION I — Cover page (with optional logos)
# ══════════════════════════════════════════════════════════════════════════════

def _build_cover(
    doc,
    ctx: dict,
    consultant_logo_bytes: bytes | None = None,
    client_logo_bytes: bytes | None = None,
) -> None:
    """
    Cover page — professional navy-band design matching template v2.
    Logo row → Navy band (title) → Project metadata → Revision table → page break
    """
    # ── Logo row (borderless 2-col table) ────────────────────────────────────
    logo_tbl = doc.add_table(rows=1, cols=2)
    logo_tbl.style = "Table Grid"
    for cell in logo_tbl.rows[0].cells:
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcB  = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"),   "none"); el.set(qn("w:sz"),    "0")
            el.set(qn("w:space"), "0");    el.set(qn("w:color"), "FFFFFF")
            tcB.append(el)
        tcPr.append(tcB)

    def _logo_cell(cell, logo_bytes, fallback):
        p = cell.paragraphs[0]
        if logo_bytes:
            try:
                p.add_run().add_picture(io.BytesIO(logo_bytes), width=Mm(35))
                return
            except Exception:
                pass
        _run(p, fallback, bold=True, color=C_HDR, size=9)

    _logo_cell(logo_tbl.rows[0].cells[0], consultant_logo_bytes, "[CONSULTANT LOGO]")
    logo_tbl.rows[0].cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _logo_cell(logo_tbl.rows[0].cells[1], client_logo_bytes, "[CLIENT LOGO]")

    doc.add_paragraph()

    # ── Navy accent band (full-width shaded table for title) ─────────────────
    band = doc.add_table(rows=1, cols=1)
    band.style = "Table Grid"
    band_cell = band.rows[0].cells[0]
    # Remove visible borders, add navy fill
    tc   = band_cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcB  = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none"); el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0"); el.set(qn("w:color"), "FFFFFF")
        tcB.append(el)
    tcPr.append(tcB)
    _shd(band_cell, C_HDR_F)

    # Title text inside band
    p_title = band_cell.paragraphs[0]
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(16)
    p_title.paragraph_format.space_after = Pt(4)
    _run(p_title, "SHORT CIRCUIT FAULT STUDY", bold=True, color=C_WHITE, size=22)

    # Sub-title inside band
    p_sub = band_cell.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(2)
    p_sub.paragraph_format.space_after = Pt(16)
    _run(p_sub, ctx.get("report_type", "EQUIPMENT DUTY EVALUATION REPORT").upper(),
         bold=True, color=RGBColor(0xA0, 0xC4, 0xE8), size=13)

    doc.add_paragraph()

    # ── Project metadata ──────────────────────────────────────────────────────
    _meta_table(doc, [
        ("Project",             ctx.get("project_name",     "")),
        ("Client",              ctx.get("client_name",      "")),
        ("Site / Facility",     ctx.get("project_location", "")),
        ("Document No.",        ctx.get("document_no",      "")),
        ("Simulation Software", f"{ctx.get('software_name','ETAP')} {ctx.get('software_version','')}"),
        ("Study Standard",      ctx.get("study_standard",   "IEC 60909-0:2016")),
    ])

    # ── Revision table ────────────────────────────────────────────────────────
    revs = ctx.get("revisions", [{
        "rev_no":"01", "produced": ctx.get("engineer_name",""),
        "checked": ctx.get("reviewer_name",""),
        "date": str(date.today()), "remark": "Issued for Review", "status": "IFR",
    }])
    rev_tbl = doc.add_table(rows=1, cols=6)
    rev_tbl.style = "Table Grid"
    hdr_row = rev_tbl.rows[0]
    _set_row_header(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, h in enumerate(["Rev","Produced By","Checked By","Date","Remarks","Status"]):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=C_WHITE, size=8)
    for rev in revs:
        rw = rev_tbl.add_row()
        _set_row_no_split(rw)
        for ci, key in enumerate(["rev_no","produced","checked","date","remark","status"]):
            p = rw.cells[ci].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _run(p, str(rev.get(key, "")), size=8)

    _p(doc, "")
    _p(doc, f"Prepared by: {ctx.get('engineer_name','')}  |  "
            f"Reviewed by: {ctx.get('reviewer_name','')}", size=9)
    doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION J — Per-scenario and comparison result sections
# ══════════════════════════════════════════════════════════════════════════════

def _scenario_result_section(
    doc,
    sc_name: str,
    data: dict,
    seq: int,
    col_config: dict,
    use_template: bool = False,
    section_configs: dict | None = None,
) -> None:
    """
    Add Bus + HVCB + LVCB result tables for one scenario.
    Section order matches template exactly (Fix #1).
    Table headings are passed INTO _result_table so they are never
    separated from the table by a section break (Fix #6).
    """
    _h(doc, f"{seq}. Scenario: {sc_name}", 2)

    # ── Bus ───────────────────────────────────────────────────────────────────
    bus_df = data.get("bus")
    if bus_df is not None and not bus_df.empty:
        shown = {k: v for k, v in col_config.get("bus", {}).items()
                 if k in bus_df.columns}
        df_show = bus_df[bus_df["overall_status"] != STATUS_EXCLUDED] \
                  if "overall_status" in bus_df.columns else bus_df
        _result_table(
            doc, df_show,
            shown or {"bus_id":"Bus ID","overall_status":"Status"},
            section_configs=section_configs,
            heading_text=f"Table {seq}.1 — Bus Short Circuit Fault Current Results — {sc_name}",
            heading_level=3,
        )

    # ── HVCB ──────────────────────────────────────────────────────────────────
    hvcb_df = data.get("hvcb")
    if hvcb_df is not None and not hvcb_df.empty:
        shown = {k: v for k, v in col_config.get("hvcb", {}).items()
                 if k in hvcb_df.columns}
        _result_table(
            doc, hvcb_df,
            shown or {"cb_id":"Breaker ID","overall_status":"Status"},
            section_configs=section_configs,
            heading_text=f"Table {seq}.2 — High Voltage Circuit Breaker Results — {sc_name}",
            heading_level=3,
        )

    # ── LVCB ──────────────────────────────────────────────────────────────────
    lvcb_df = data.get("lvcb")
    if lvcb_df is not None and not lvcb_df.empty:
        shown = {k: v for k, v in col_config.get("lvcb", {}).items()
                 if k in lvcb_df.columns}
        _result_table(
            doc, lvcb_df,
            shown or {"cb_id":"Breaker ID","overall_status":"Status"},
            section_configs=section_configs,
            heading_text=f"Table {seq}.3 — Low Voltage Circuit Breaker Results — {sc_name}",
            heading_level=3,
        )


def _comparison_section(
    doc,
    comparison_result: dict,
    processed: dict,
    col_config: dict,
    use_template: bool = False,
    section_configs: dict | None = None,
) -> None:
    """Scenario comparison section (Comparison Mode)."""
    _h(doc, "Scenario Comparison Analysis", 1)
    _p(doc,
       "The following tables compare simulated values across all loaded "
       "scenarios. Worst-case values are highlighted.", size=10)

    for eq_type, label in [("bus","Bus"),("lvcb","LVCB"),("hvcb","HVCB")]:
        comp = comparison_result.get(eq_type) if comparison_result else None
        if comp is None or comp.empty:
            continue
        status_c = next(
            (c for c in comp.columns if "status" in c.lower()),
            "overall_status",
        )
        eq_cfg = col_config.get(eq_type, {})
        comp_col_map = {c: eq_cfg.get(c, c) for c in comp.columns}
        _result_table(
            doc, comp, comp_col_map, status_c,
            section_configs=section_configs,
            heading_text=f"{label} Comparison",
            heading_level=2,
        )

    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION K — Public API
# ══════════════════════════════════════════════════════════════════════════════

def build_report(
    template_bytes: bytes | None,
    context: dict,
    processed: dict,
    mode: str = "Sequential Scenario Mode",
    enable_ib_checks: bool = False,
    comparison_result: dict | None = None,
    annexures: list | None = None,
    report_col_config: dict | None = None,
    consultant_logo_bytes: bytes | None = None,
    client_logo_bytes: bytes | None = None,
    annexure_titles: list[str] | None = None,
    nc_columns: list[str] | None = None,
) -> bytes:
    """
    Generate complete SC Study DOCX report.

    Parameters
    ──────────
    template_bytes          : bytes | None — DOCX template (styles + header/footer)
    context                 : dict  — project metadata including:
                              utility_data: list[dict] — grid connection entries
                              scenarios: list[dict]    — {name, description, fault_types}
                              scope_items: list[str]   — override auto-detected scope
    processed               : dict  — {scenario_name: {bus/lvcb/hvcb: df}}
    mode                    : str   — "Sequential Scenario Mode" | "Scenario Comparison Mode"
    enable_ib_checks        : bool  — include Ib Sym/Asym checks in tables
    comparison_result       : dict | None — from scenario_processor.compare_scenarios
    annexures               : list | None — DEPRECATED; use annexure_titles instead
    report_col_config       : dict | None — override default column config
    consultant_logo_bytes   : bytes | None — PNG/JPG logo (displayed 35 mm wide)
    client_logo_bytes       : bytes | None — PNG/JPG logo (displayed 35 mm wide)
    annexure_titles         : list[str] | None — up to 10 titles for blank annexure pages
    nc_columns              : list[str] | None — columns for non-compliant table

    Returns
    ───────
    bytes — DOCX file content
    """
    # Use default column config if none provided (from column_config.py)
    if report_col_config is None:
        report_col_config = get_default_col_config()

    study_standard = context.get("study_standard", "IEC 60909-0:2016")
    use_template   = bool(template_bytes)

    # ── Extract section configs for safe page-sizing ─────────────────────────
    section_configs = None
    if template_bytes:
        try:
            section_configs = _extract_all_section_configs(template_bytes)
        except Exception:
            pass

    # ── Pre-process template (header/footer merge fields) ─────────────────────
    if template_bytes:
        try:
            template_bytes = _preprocess_template(template_bytes, context)
        except Exception:
            pass   # Never crash report generation over pre-processing

    # ── Initialise document ───────────────────────────────────────────────────
    if template_bytes:
        doc  = Document(io.BytesIO(template_bytes))
        body = doc.element.body
        for child in list(body):
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag != "sectPr":
                body.remove(child)
    else:
        doc = Document()
        try:
            doc.styles["Normal"].font.name = "Arial"
            doc.styles["Normal"].font.size = Pt(10)
        except Exception:
            pass

    # ══════════════════════════════════════════════════════════════════════════
    # Content — strictly follows template section order
    # ══════════════════════════════════════════════════════════════════════════

    # 1. Cover page
    _build_cover(doc, context, consultant_logo_bytes, client_logo_bytes)

    # 2. Table of Contents
    _h(doc, "Table of Contents", 1)
    _insert_toc(doc)
    doc.add_page_break()

    # 3. Executive Summary
    _h(doc, "Executive Summary", 1)
    _p(doc, context.get("executive_summary",
        "This report presents the results of the Short Circuit Fault Study "
        "conducted in accordance with IEC 60909-0:2016."), size=10)
    doc.add_paragraph()
    _summary_table(doc, processed)

    # 4. Study Objective
    _h(doc, "Study Objective", 1)
    _p(doc, context.get("study_objective",
        "The objective of this Short Circuit Fault Study is to calculate fault "
        "levels at each bus in the electrical network and evaluate whether the "
        "rated short circuit capacities of the installed equipment are adequate "
        "for the calculated fault currents."), size=10)
    _p(doc, f"The study was conducted using "
            f"{context.get('software_name','ETAP')} "
            f"{context.get('software_version','')} in accordance with "
            f"{study_standard}.", size=10)

    # 5. Study Scope — auto-detects voltage levels from bus data
    _h(doc, "Study Scope", 1)
    _p(doc, "The scope of this study covers the following systems and voltage levels:",
       size=10)
    scope_items = context.get("scope_items")
    if not scope_items:
        scope_items = _build_scope_from_bus_data(processed)
    for item in scope_items:
        _bullet(doc, item)

    # 6. System Description
    _h(doc, "System Description", 1)
    _p(doc, context.get("system_description",
        "The electrical system modelled in this study is as described in "
        "the as-built single line diagram (SLD)."), size=10)

    # 6a. Utility / Grid Connection Data (if provided)
    utility_data = context.get("utility_data")
    if utility_data:
        _utility_grid_table(doc, utility_data)

    # 7. Study Methodology
    _add_methodology(doc, study_standard)

    # 7a. Scenarios Studied (if scenario details provided)
    scenarios = context.get("scenarios", [])
    if scenarios:
        _scenarios_studied_section(doc, scenarios)

    # 8. Study Assumptions
    _add_assumptions(doc)

    # 9. Short Circuit Study Results
    doc.add_page_break()
    _h(doc, "Short Circuit Study Results", 1)
    _p(doc,
       "Results are tabulated by scenario. Items highlighted in red are "
       "non-compliant (simulated fault current exceeds equipment rating). "
       "Items in amber are marginal (*Pass — *Conditional Passed).", size=10)

    if mode == "Sequential Scenario Mode":
        for seq, (sc_name, data) in enumerate(processed.items(), 1):
            _scenario_result_section(
                doc, sc_name, data, seq, report_col_config, use_template,
                section_configs=section_configs,
            )
    else:
        if comparison_result:
            _comparison_section(
                doc, comparison_result, processed, report_col_config,
                use_template, section_configs=section_configs,
            )
        _h(doc, "Individual Scenario Results", 1)
        for seq, (sc_name, data) in enumerate(processed.items(), 1):
            _scenario_result_section(
                doc, sc_name, data, seq, report_col_config, use_template,
                section_configs=section_configs,
            )

    # 10. Observations & Findings
    doc.add_page_break()
    _h(doc, "Observations & Findings", 1)
    _p(doc, context.get("observations_intro",
        "Based on the results of the short circuit study, "
        "the following observations are noted:"), size=10)
    for obs in context.get("observations", []):
        _bullet(doc, obs)

    _h(doc, "Non-Compliant Equipment", 2)
    _p(doc, "The following equipment requires review and/or upgrade:", size=10)
    _non_compliant_table(doc, processed, report_col_config, nc_columns)

    # 11. Conclusion
    doc.add_page_break()
    _h(doc, "Conclusion", 1)
    _p(doc, context.get("conclusion",
        f"The Short Circuit Fault Study has been completed in accordance with "
        f"{study_standard}. The results confirm that the majority of equipment "
        f"in the system has adequate short circuit ratings for the calculated "
        f"fault levels."), size=10)

    # 12. Annexures — dynamic blank pages for PDF insertion
    _annexure_blank_pages(doc, annexure_titles or [])

    # 13. Glossary & Definitions
    _add_glossary(doc)
    _add_definitions(doc)

    _p(doc, "=" * 70, size=8)
    _p(doc, "END OF SHORT CIRCUIT STUDY REPORT", bold=True, size=9)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
