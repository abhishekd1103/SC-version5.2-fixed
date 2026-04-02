#!/usr/bin/env python3
"""
Generate SC Study Report Template — Professional Linear Design
═══════════════════════════════════════════════════════════════

Creates a .docx template with:
  • Professional cover page (dark navy band + clean layout)
  • 6 sections: Cover(A4) → Content(A4) → A3-Portrait → A3-Landscape → A3-Land(spare) → Final(A4)
  • Headers with {{ project_name }} and {{ client_name }} (table-based, right-aligned)
  • Footers with {{ document_no }}, {{ revisions[0].rev_no }}, page numbers
  • All body merge fields matching the SC Platform report_builder.py expectations
  • Heading styles (Heading1–3) with navy colour, consistent font
  • Table Grid style for data tables

Compatible with: reporting/report_builder.py v5
"""

import io
import re
import copy
import zipfile
from datetime import date

from docx import Document
from docx.shared import Pt, Inches, Mm, RGBColor, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Colours ──────────────────────────────────────────────────────────────────
NAVY    = RGBColor(0x1E, 0x3A, 0x5F)
SUBNAVY = RGBColor(0x2E, 0x6D, 0xA4)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
DARK    = RGBColor(0x22, 0x22, 0x22)
GREY    = RGBColor(0x66, 0x66, 0x66)

NAVY_HEX    = "1E3A5F"
SUBNAVY_HEX = "2E6DA4"
LIGHT_HEX   = "EBF2FA"

# ── Page dimensions (DXA units) ──────────────────────────────────────────────
A4_W, A4_H       = 11906, 16838
A3P_W, A3P_H     = 16838, 23811
A3L_W, A3L_H     = 23811, 16838
MARGIN_STD        = 1440    # 1 inch
MARGIN_WIDE       = 720     # 0.5 inch
MARGIN_TOP_BODY   = 1800    # extra for header space


def _shd_cell(cell, fill: str):
    """Apply solid shading to a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def _cell_borders(cell, style="none", color="FFFFFF"):
    """Remove or set borders on a cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcB = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), style)
        el.set(qn("w:sz"), "0" if style == "none" else "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        tcB.append(el)
    tcPr.append(tcB)


def _set_cell_vertical_align(cell, align="center"):
    tcPr = cell._tc.get_or_add_tcPr()
    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), align)
    tcPr.append(va)


def _run(para, text, bold=False, italic=False, color=None, size=10, font="Arial"):
    r = para.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.name = font
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    return r


def _styled_heading(doc, text, level=1):
    """Add heading with keepWithNext."""
    para = doc.add_paragraph(text, style=f"Heading {level}")
    pPr = para._p.get_or_add_pPr()
    kwn = OxmlElement("w:keepWithNext")
    kwn.set(qn("w:val"), "true")
    pPr.append(kwn)
    return para


def _body_text(doc, text, size=10, bold=False, italic=False):
    para = doc.add_paragraph()
    _run(para, text, bold=bold, italic=italic, size=size)
    return para


def _bullet(doc, text, size=10):
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Inches(0.4)
    _run(para, "\u2022  " + text, size=size)
    return para


# ═════════════════════════════════════════════════════════════════════════════
# COVER PAGE
# ═════════════════════════════════════════════════════════════════════════════

def _build_cover(doc):
    """Professional cover page with navy accent band."""

    # ── Logo row (borderless table) ──────────────────────────────────────────
    logo_tbl = doc.add_table(rows=1, cols=2)
    logo_tbl.style = "Table Grid"
    for cell in logo_tbl.rows[0].cells:
        _cell_borders(cell)

    left_cell = logo_tbl.rows[0].cells[0]
    p = left_cell.paragraphs[0]
    _run(p, "{{ consultant_logo | default('[CONSULTANT LOGO]') }}", bold=True, color=NAVY, size=9)

    right_cell = logo_tbl.rows[0].cells[1]
    p = right_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(p, "{{ client_logo | default('[CLIENT LOGO]') }}", bold=True, color=NAVY, size=9)

    doc.add_paragraph()

    # ── Navy accent band (full-width shaded table) ───────────────────────────
    band = doc.add_table(rows=1, cols=1)
    band.style = "Table Grid"
    _cell_borders(band.rows[0].cells[0], style="none")
    _shd_cell(band.rows[0].cells[0], NAVY_HEX)
    _set_cell_vertical_align(band.rows[0].cells[0], "center")
    p = band.rows[0].cells[0].paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    p.paragraph_format.space_after = Pt(20)
    _run(p, "SHORT CIRCUIT FAULT STUDY", bold=True, color=WHITE, size=24)
    # Sub-title
    p2 = band.rows[0].cells[0].add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(p2, "{{ report_type | upper }}", bold=True, color=RGBColor(0xA0, 0xC4, 0xE8), size=14)

    doc.add_paragraph()

    # ── Project Metadata Table ───────────────────────────────────────────────
    meta_rows = [
        ("Project",             "{{ project_name }}"),
        ("Client",              "{{ client_name }}"),
        ("Site / Facility",     "{{ project_location }}"),
        ("Document No.",        "{{ document_no }}"),
        ("Simulation Software", "{{ software_name }} {{ software_version }}"),
        ("Study Standard",      "{{ study_standard | default('IEC 60909-0:2016') }}"),
    ]
    tbl = doc.add_table(rows=len(meta_rows), cols=2)
    tbl.style = "Table Grid"
    for i, (label, value) in enumerate(meta_rows):
        _shd_cell(tbl.rows[i].cells[0], NAVY_HEX)
        p = tbl.rows[i].cells[0].paragraphs[0]
        _run(p, label, bold=True, color=WHITE, size=10)
        p2 = tbl.rows[i].cells[1].paragraphs[0]
        _run(p2, value, size=10)

    doc.add_paragraph()

    # ── Revision History Table ───────────────────────────────────────────────
    rev_tbl = doc.add_table(rows=2, cols=6)
    rev_tbl.style = "Table Grid"
    headers = ["Rev", "Produced By", "Checked By", "Date", "Remarks", "Status"]
    for i, h in enumerate(headers):
        _shd_cell(rev_tbl.rows[0].cells[i], NAVY_HEX)
        p = rev_tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=WHITE, size=9)

    # Merge field row (Jinja for-loop placeholder)
    fields = [
        "{{ r.rev_no }}", "{{ r.produced }}", "{{ r.checked }}",
        "{{ r.date }}", "{{ r.remark }}", "{{ r.status }}"
    ]
    for i, f in enumerate(fields):
        p = rev_tbl.rows[1].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, f, size=9)

    doc.add_paragraph()

    # ── Prepared / Reviewed line ─────────────────────────────────────────────
    _body_text(doc, "Prepared by: {{ engineer_name }}  |  Reviewed by: {{ reviewer_name }}", size=9)


# ═════════════════════════════════════════════════════════════════════════════
# BODY CONTENT (with all merge fields)
# ═════════════════════════════════════════════════════════════════════════════

def _build_body(doc):
    """All body sections with Jinja2 merge fields."""

    # ── Table of Contents ────────────────────────────────────────────────────
    doc.add_page_break()
    _styled_heading(doc, "Table of Contents", 1)
    _body_text(doc, "{{ toc_placeholder | default('') }}", size=10)
    doc.add_paragraph()

    # ── Executive Summary ────────────────────────────────────────────────────
    doc.add_page_break()
    _styled_heading(doc, "Executive Summary", 1)
    _body_text(doc, "{{ executive_summary }}", size=10)
    doc.add_paragraph()

    # Summary table (template placeholder)
    sum_tbl = doc.add_table(rows=2, cols=5)
    sum_tbl.style = "Table Grid"
    for i, h in enumerate(["Scenario", "Total Items", "Pass", "Fail", ""]):
        _shd_cell(sum_tbl.rows[0].cells[i], NAVY_HEX)
        p = sum_tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=WHITE, size=9)
    # Placeholder row
    fields = ["{{ s.name }}", "{{ s.summary.total | default('-') }}",
              "{{ s.summary.pass | default('-') }}", "{{ s.summary.fail | default('-') }}",
              "{{ s.summary.rate | default('-') }}"]
    for i, f in enumerate(fields):
        p = sum_tbl.rows[1].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, f, size=9)
    doc.add_paragraph()

    # ── Study Objective ──────────────────────────────────────────────────────
    _styled_heading(doc, "Study Objective", 1)
    _body_text(doc,
        "{{ study_objective | default('The objective of this Short Circuit Fault Study is to "
        "calculate fault levels at each bus in the electrical network and evaluate whether "
        "the rated short circuit capacities of the installed equipment are adequate for "
        "the calculated fault currents.') }}", size=10)
    _body_text(doc,
        "The study was conducted using {{ software_name }} {{ software_version }} "
        "in accordance with {{ study_standard | default('IEC 60909-0:2016') }}.", size=10)

    # ── Study Scope ──────────────────────────────────────────────────────────
    _styled_heading(doc, "Study Scope", 1)
    _body_text(doc, "The scope of this study covers the following systems and voltage levels:", size=10)
    _bullet(doc, "{{ item }}")

    # Voltage levels (conditional)
    _body_text(doc, "{% if voltage_levels %}", size=1)
    _body_text(doc, "Voltage Levels Studied:", bold=True, size=10)
    _bullet(doc, "{{ vl }}")
    _body_text(doc, "{% endif %}", size=1)

    # ── System Description ───────────────────────────────────────────────────
    _styled_heading(doc, "System Description", 1)
    _body_text(doc,
        "{{ system_description | default('The electrical system modelled in this study "
        "is as described in the as-built single line diagram (SLD).') }}", size=10)

    # ── Utility / Grid Connection ────────────────────────────────────────────
    _body_text(doc, "{% if utility_data %}", size=1)
    _styled_heading(doc, "Utility / Grid Connection", 2)
    util_tbl = doc.add_table(rows=2, cols=5)
    util_tbl.style = "Table Grid"
    for i, h in enumerate(["Connection Point", "3-Phase (kA)", "Ph-E (kA)", "X/R Ratio", "Voltage (kV)"]):
        _shd_cell(util_tbl.rows[0].cells[i], NAVY_HEX)
        p = util_tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=WHITE, size=9)
    fields = ["{{ ud.connection_point }}", "{{ ud.three_phase_kA | round(3) }}",
              "{{ ud.phase_earth_kA | round(3) }}", "{{ ud.xr_ratio }}", "{{ ud.voltage_kV }}"]
    for i, f in enumerate(fields):
        p = util_tbl.rows[1].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, f, size=9)
    _body_text(doc, "{% endif %}", size=1)

    # ── Study Methodology ────────────────────────────────────────────────────
    _styled_heading(doc, "Study Methodology", 1)
    _body_text(doc,
        "A Short circuit study is done to ensure that the electrical equipment "
        "remain safe and physically intact in case of short circuit faults at "
        "various points on the power system and also provide the baseline "
        "information for properly setting up the corresponding protection devices. "
        "Two types of faults are generally considered — three phase fault and line "
        "to ground fault. Short circuit current values are calculated for both "
        "types of faults, as they are equally significant.", size=10)
    doc.add_paragraph()
    _body_text(doc,
        "The calculated short circuit currents are compared to the rating of the "
        "equipment as per the approved design drawings.", size=10)
    doc.add_paragraph()
    _body_text(doc,
        "Short circuit fault level calculations were performed in accordance with "
        "IEC 60909-0:2016 using the Voltage Source Method (Method C \u2013 Equivalent Frequency).", size=10)

    _styled_heading(doc, "Calculation Method", 2)
    _body_text(doc, "Short Circuit Calculation IEC 60909, 2016", bold=True, size=10)
    _bullet(doc, 'Initial symmetrical short-circuit current (I\u201dk) is calculated: '
                 'I\u201dk = c \u00d7 Un / (\u221a3 \u00d7 Zk)')
    _bullet(doc, 'Peak short-circuit current (ip) is calculated: ip = \u03ba \u00d7 \u221a2 \u00d7 I\u201dk')

    _styled_heading(doc, "Study Standard", 2)
    _body_text(doc, "This study was conducted in accordance with {{ study_standard | default('IEC 60909-0:2016') }}.", size=10)

    # ── Scenarios Studied ────────────────────────────────────────────────────
    _styled_heading(doc, "Scenarios Studied", 1)
    _body_text(doc, "The following operating scenarios were analysed during least, "
               "normal and worst-case scenarios.", size=10)

    _styled_heading(doc, "Scenarios Studied", 2)
    _body_text(doc, "The following operating scenarios were analysed:", size=10)
    _bullet(doc, "{{ scenario.name }} \u2014 {{ scenario.description }}")

    _styled_heading(doc, "Fault Types Evaluated", 2)
    _bullet(doc, "{{ ft }}")

    # ── Study Assumptions ────────────────────────────────────────────────────
    _styled_heading(doc, "Study Assumptions", 1)
    _body_text(doc, "The following assumptions apply to this study:", size=10)
    _bullet(doc, "{{ assumption }}")
    _body_text(doc, "{% if additional_assumptions %}", size=1)
    _body_text(doc, "{{ additional_assumptions }}", size=10)
    _body_text(doc, "{% endif %}", size=1)

    # ── Short Circuit Study Results ──────────────────────────────────────────
    doc.add_page_break()
    _styled_heading(doc, "Short Circuit Study Results", 1)
    _body_text(doc,
        "Results are tabulated by scenario. Items highlighted in red are "
        "non-compliant (simulated fault current exceeds equipment rating). "
        "Items in yellow are marginal (*Pass \u2014 *Conditional Passed).", size=10)

    # Placeholder for dynamic result tables (report_builder generates these)
    _body_text(doc, "[Results tables are generated dynamically by the SC Platform engine]",
               italic=True, size=9)

    # ── Observations & Findings ──────────────────────────────────────────────
    doc.add_page_break()
    _styled_heading(doc, "Observations & Findings", 1)
    _body_text(doc,
        "{{ observations_intro | default('Based on the results of the short circuit study, "
        "the following observations are noted:') }}", size=10)
    _bullet(doc, "{{ obs }}")

    _styled_heading(doc, "Non-Compliant Equipment", 2)
    _body_text(doc, "The following equipment requires review and/or upgrade:", size=10)
    # Non-compliant table placeholder
    nc_tbl = doc.add_table(rows=2, cols=5)
    nc_tbl.style = "Table Grid"
    for i, h in enumerate(["Equipment ID", "Location / Bus", "Rated (kA)", "Required (kA)", "Action Required"]):
        _shd_cell(nc_tbl.rows[0].cells[i], NAVY_HEX)
        p = nc_tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=WHITE, size=9)
    fields = ["{{ item.equipment_id }}", "{{ item.location }}", "{{ item.rated_kA }}",
              "{{ item.required_kA }}", "{{ item.action }}"]
    for i, f in enumerate(fields):
        p = nc_tbl.rows[1].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, f, size=9)

    # ── Conclusion ───────────────────────────────────────────────────────────
    doc.add_page_break()
    _styled_heading(doc, "Conclusion", 1)
    _body_text(doc,
        "{{ conclusion | default('The Short Circuit Fault Study has been completed "
        "in accordance with IEC 60909-0:2016.') }}", size=10)

    # ── Annexure placeholder ─────────────────────────────────────────────────
    # Annexures are generated dynamically by _annexure_blank_pages()
    _body_text(doc, "[Annexure pages are generated dynamically]", italic=True, size=1)

    # ── Glossary ─────────────────────────────────────────────────────────────
    doc.add_page_break()
    _styled_heading(doc, "Glossary of Terms", 1)
    gloss_tbl = doc.add_table(rows=1, cols=2)
    gloss_tbl.style = "Table Grid"
    for i, h in enumerate(["Sr. No.", "Particulars"]):
        _shd_cell(gloss_tbl.rows[0].cells[i], NAVY_HEX)
        p = gloss_tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=WHITE, size=9)

    # ── Definitions ──────────────────────────────────────────────────────────
    _styled_heading(doc, "Definition of Terms", 1)
    _body_text(doc, "IEC Standards use the following definitions, which are relevant "
               "in the calculations and outputs of ETAP.", size=10)
    def_tbl = doc.add_table(rows=1, cols=3)
    def_tbl.style = "Table Grid"
    for i, h in enumerate(["Sr. No.", "", "Definition"]):
        _shd_cell(def_tbl.rows[0].cells[i], NAVY_HEX)
        p = def_tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=WHITE, size=9)

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(p, "=" * 50, size=8, color=GREY)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(p2, "END OF POWER SYSTEM STUDY REPORT", bold=True, size=9, color=NAVY)


# ═════════════════════════════════════════════════════════════════════════════
# STYLES
# ═════════════════════════════════════════════════════════════════════════════

def _setup_styles(doc):
    """Configure heading and body styles."""
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)
    style.font.color.rgb = DARK
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing = 1.15

    for level, size, color in [(1, 16, NAVY), (2, 13, NAVY), (3, 11, SUBNAVY)]:
        try:
            h = doc.styles[f"Heading {level}"]
            h.font.name = "Arial"
            h.font.size = Pt(size)
            h.font.bold = True
            h.font.color.rgb = color
            h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
            h.paragraph_format.space_after = Pt(6)
            h.paragraph_format.keep_with_next = True
        except KeyError:
            pass


# ═════════════════════════════════════════════════════════════════════════════
# XML HEADER/FOOTER GENERATORS
# ═════════════════════════════════════════════════════════════════════════════

def _make_header_xml(page_type: str) -> str:
    """Generate header XML with two-column table for project/client name."""
    # Content widths for different page types
    widths = {
        "a4":    (9026,  4964,  4062),
        "a3p":   (13958, 7679,  6279),
        "a3l":   (20214, 11118, 9096),
    }
    total_w, left_w, right_w = widths.get(page_type, widths["a4"])

    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
       xmlns:o="urn:schemas-microsoft-com:office:office"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
       xmlns:v="urn:schemas-microsoft-com:vml"
       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
       xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
       mc:Ignorable="w14 w15">
  <w:tbl>
    <w:tblPr>
      <w:tblStyle w:val="TableGrid"/>
      <w:tblW w:w="{total_w}" w:type="dxa"/>
      <w:tblBorders>
        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>
        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      </w:tblBorders>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid>
      <w:gridCol w:w="{left_w}"/>
      <w:gridCol w:w="{right_w}"/>
    </w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/><w:color w:val="{NAVY_HEX}"/><w:b/></w:rPr></w:pPr>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/><w:color w:val="{NAVY_HEX}"/><w:b/></w:rPr>
            <w:t xml:space="preserve">{{{{ project_name }}}} Short Circuit Study</w:t>
          </w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/><w:color w:val="{NAVY_HEX}"/><w:b/></w:rPr></w:pPr>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/><w:color w:val="{NAVY_HEX}"/><w:b/></w:rPr>
            <w:t>{{{{ client_name }}}}</w:t>
          </w:r>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
  <w:p><w:pPr><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>
</w:hdr>'''


def _make_footer_xml(page_type: str) -> str:
    """Generate footer XML with doc no, rev, standard, CONFIDENTIAL, page number."""
    widths = {
        "a4":    9026,
        "a3p":   13958,
        "a3l":   20214,
    }
    total_w = widths.get(page_type, 9026)

    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
       mc:Ignorable="w14">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="{total_w}" w:type="dxa"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>
        <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      </w:tblBorders>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid>
      <w:gridCol w:w="{total_w // 3}"/>
      <w:gridCol w:w="{total_w // 3}"/>
      <w:gridCol w:w="{total_w - 2 * (total_w // 3)}"/>
    </w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="{total_w // 3}" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr></w:pPr>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr>
            <w:t xml:space="preserve">{{{{ document_no }}}} | {{{{ revisions[0].rev_no | default('Rev-0') }}}}</w:t>
          </w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="{total_w // 3}" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr></w:pPr>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr>
            <w:t xml:space="preserve">{{{{ study_standard | default('IEC 60909') }}}} | CONFIDENTIAL</w:t>
          </w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="{total_w - 2 * (total_w // 3)}" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr></w:pPr>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr>
            <w:t xml:space="preserve">Page </w:t>
          </w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr><w:t>1</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr>
            <w:t xml:space="preserve"> of </w:t>
          </w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="14"/><w:color w:val="666666"/></w:rPr><w:t>1</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
  <w:p><w:pPr><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>
</w:ftr>'''


def _make_empty_header_xml():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:pPr><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>
</w:hdr>'''


def _make_empty_footer_xml():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:pPr><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>
</w:ftr>'''


# ═════════════════════════════════════════════════════════════════════════════
# MAIN: BUILD TEMPLATE
# ═════════════════════════════════════════════════════════════════════════════

def build_template(output_path: str):
    doc = Document()
    _setup_styles(doc)
    _build_cover(doc)
    _build_body(doc)

    # Save initial docx to buffer
    buf = io.BytesIO()
    doc.save(buf)
    raw_bytes = buf.getvalue()

    # ── Post-process: inject proper headers/footers and section breaks ────────
    in_buf = io.BytesIO(raw_bytes)
    out_buf = io.BytesIO()

    # Define header/footer file mapping
    hf_files = {
        "word/header1.xml": _make_empty_header_xml(),      # cover (first page - empty)
        "word/footer1.xml": _make_empty_footer_xml(),      # cover (first page - empty)
        "word/header2.xml": _make_header_xml("a4"),        # A4 portrait default
        "word/footer2.xml": _make_footer_xml("a4"),
        "word/header3.xml": _make_header_xml("a3p"),       # A3 portrait
        "word/footer3.xml": _make_footer_xml("a3p"),
        "word/header4.xml": _make_header_xml("a3l"),       # A3 landscape
        "word/footer4.xml": _make_footer_xml("a3l"),
        "word/header5.xml": _make_header_xml("a4"),        # Final A4 section
        "word/footer5.xml": _make_footer_xml("a4"),
    }

    # rId mapping
    rid_map = {
        "rId8":  ("header", "word/header1.xml"),
        "rId9":  ("footer", "word/footer1.xml"),
        "rId10": ("image",  "word/media/image1.png"),
        "rId11": ("image",  "word/media/image2.png"),
        "rId12": ("header", "word/header2.xml"),
        "rId13": ("footer", "word/footer2.xml"),
        "rId14": ("header", "word/header3.xml"),
        "rId15": ("footer", "word/footer3.xml"),
        "rId16": ("header", "word/header4.xml"),
        "rId17": ("footer", "word/footer4.xml"),
        "rId18": ("header", "word/header5.xml"),
        "rId19": ("footer", "word/footer5.xml"),
    }

    # Build sections XML for document.xml body sectPr
    # Section 0 (cover): A4, titlePg, first=rId8/9
    # Section 1 (content): A4, default=rId12/13
    # Section 2: A3 portrait, default=rId14/15
    # Section 3: A3 landscape, default=rId16/17
    # Section 4: A3 landscape (spare)
    # Section 5 (final body): A4, default=rId18/19

    sections_xml = [
        # Section 0 — Cover page (first page different)
        f'''<w:sectPr>
          <w:headerReference w:type="first" r:id="rId8"/>
          <w:footerReference w:type="first" r:id="rId9"/>
          <w:pgSz w:w="{A4_W}" w:h="{A4_H}"/>
          <w:pgMar w:top="{MARGIN_STD}" w:right="{MARGIN_STD}" w:bottom="{MARGIN_STD}" w:left="{MARGIN_STD}" w:header="708" w:footer="708" w:gutter="0"/>
          <w:cols w:space="720"/>
          <w:titlePg/>
          <w:docGrid w:linePitch="360"/>
        </w:sectPr>''',

        # Section 1 — A4 Portrait content
        f'''<w:sectPr>
          <w:headerReference w:type="default" r:id="rId12"/>
          <w:footerReference w:type="default" r:id="rId13"/>
          <w:pgSz w:w="{A4_W}" w:h="{A4_H}" w:code="9"/>
          <w:pgMar w:top="{MARGIN_TOP_BODY}" w:right="{MARGIN_STD}" w:bottom="{MARGIN_TOP_BODY}" w:left="{MARGIN_STD}" w:header="708" w:footer="708" w:gutter="0"/>
          <w:cols w:space="720"/>
          <w:docGrid w:linePitch="360"/>
        </w:sectPr>''',

        # Section 2 — A3 Portrait
        f'''<w:sectPr>
          <w:headerReference w:type="default" r:id="rId14"/>
          <w:footerReference w:type="default" r:id="rId15"/>
          <w:pgSz w:w="{A3P_W}" w:h="{A3P_H}" w:code="8"/>
          <w:pgMar w:top="{MARGIN_TOP_BODY}" w:right="{MARGIN_STD}" w:bottom="{MARGIN_TOP_BODY}" w:left="{MARGIN_STD}" w:header="708" w:footer="708" w:gutter="0"/>
          <w:cols w:space="720"/>
          <w:docGrid w:linePitch="360"/>
        </w:sectPr>''',

        # Section 3 — A3 Landscape
        f'''<w:sectPr>
          <w:headerReference w:type="default" r:id="rId16"/>
          <w:footerReference w:type="default" r:id="rId17"/>
          <w:pgSz w:w="{A3L_W}" w:h="{A3L_H}" w:orient="landscape" w:code="8"/>
          <w:pgMar w:top="{MARGIN_STD}" w:right="{MARGIN_TOP_BODY}" w:bottom="{MARGIN_STD}" w:left="{MARGIN_TOP_BODY}" w:header="708" w:footer="708" w:gutter="0"/>
          <w:cols w:space="720"/>
          <w:docGrid w:linePitch="360"/>
        </w:sectPr>''',

        # Section 4 — A3 Landscape (spare)
        f'''<w:sectPr>
          <w:pgSz w:w="{A3L_W}" w:h="{A3L_H}" w:orient="landscape" w:code="8"/>
          <w:pgMar w:top="{MARGIN_STD}" w:right="{MARGIN_TOP_BODY}" w:bottom="{MARGIN_STD}" w:left="{MARGIN_TOP_BODY}" w:header="708" w:footer="708" w:gutter="0"/>
          <w:cols w:space="720"/>
          <w:docGrid w:linePitch="360"/>
        </w:sectPr>''',

        # Section 5 — Final A4 (body-level sectPr)
        f'''<w:sectPr>
          <w:headerReference w:type="default" r:id="rId18"/>
          <w:footerReference w:type="default" r:id="rId19"/>
          <w:pgSz w:w="{A4_W}" w:h="{A4_H}"/>
          <w:pgMar w:top="{MARGIN_TOP_BODY}" w:right="{MARGIN_STD}" w:bottom="{MARGIN_TOP_BODY}" w:left="{MARGIN_STD}" w:header="708" w:footer="708" w:gutter="0"/>
          <w:cols w:space="720"/>
          <w:docGrid w:linePitch="360"/>
        </w:sectPr>''',
    ]

    with zipfile.ZipFile(in_buf, "r") as zin, \
         zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:

        for item in zin.infolist():
            data = zin.read(item.filename)

            if item.filename == "word/document.xml":
                s = data.decode("utf-8")

                # Replace the single body sectPr with our last section
                s = re.sub(
                    r'<w:sectPr[^>]*>.*?</w:sectPr>',
                    sections_xml[-1],
                    s,
                    count=0,
                    flags=re.DOTALL,
                )

                # Insert continuous section breaks for sections 0-4
                # Place them as pPr children in specific paragraphs
                # We'll insert section 0 (cover) after the first page break
                # and sections 1-4 as placeholder sections

                # Actually, the report_builder.py strips all content except
                # the LAST body sectPr. So we only need the body sectPr to
                # have the correct final section. The intermediate sections
                # are created dynamically by the engine.
                # But we DO need all 6 sectPr in the template for the engine
                # to extract rIds from.

                # Insert intermediate sections as continuous breaks in paragraphs
                # We'll wrap each in a <w:p><w:pPr><sectPr/></w:pPr></w:p>
                insert_sections = ""
                for sect in sections_xml[:-1]:  # all except last (body-level)
                    insert_sections += f'<w:p><w:pPr>{sect}</w:pPr></w:p>\n'

                # Insert before the final </w:body>
                s = s.replace(
                    '</w:body>',
                    insert_sections + '</w:body>',
                )

                data = s.encode("utf-8")

            elif item.filename == "word/_rels/document.xml.rels":
                s = data.decode("utf-8")
                # Add all header/footer relationships
                new_rels = ""
                for rid, (rtype, target) in rid_map.items():
                    target_file = target.replace("word/", "")
                    if rtype == "header":
                        ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
                    elif rtype == "footer":
                        ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
                    else:
                        continue  # skip images
                    if f'Id="{rid}"' not in s:
                        new_rels += f'<Relationship Id="{rid}" Type="{ns}" Target="{target_file}"/>\n'
                if new_rels:
                    s = s.replace("</Relationships>", new_rels + "</Relationships>")
                data = s.encode("utf-8")

            elif item.filename == "[Content_Types].xml":
                s = data.decode("utf-8")
                # Ensure header/footer content types exist
                for ext_type in [
                    ('"/word/header', "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
                    ('"/word/footer', "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
                ]:
                    for idx in range(1, 6):
                        part_name = f"/word/{'header' if 'header' in ext_type[0] else 'footer'}{idx}.xml"
                        if part_name not in s:
                            s = s.replace(
                                "</Types>",
                                f'<Override PartName="{part_name}" ContentType="{ext_type[1]}"/>\n</Types>',
                            )
                data = s.encode("utf-8")

            elif item.filename == "word/settings.xml":
                s = data.decode("utf-8")
                if "updateFields" not in s:
                    s = s.replace(
                        "</w:settings>",
                        '<w:updateFields w:val="true"/></w:settings>',
                    )
                data = s.encode("utf-8")

            zout.writestr(item, data)

        # Write all header/footer XML files
        for fname, content in hf_files.items():
            zout.writestr(fname, content.encode("utf-8"))

    # Save final template
    with open(output_path, "wb") as f:
        f.write(out_buf.getvalue())

    print(f"✓ Template saved: {output_path} ({len(out_buf.getvalue())} bytes)")
    return out_buf.getvalue()


if __name__ == "__main__":
    build_template("SC_Study_Report_Template_v2.docx")
