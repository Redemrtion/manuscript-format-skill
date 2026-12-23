#!/usr/bin/env python3
"""
paper_docx_builder.py
Standardized bilingual (ZH / ZH-Thesis / EN) Paper & Report .docx builder.
Implements all verified OOXML invariants:
  - Empty docDefaults/pPrDefault (zero leaked python-docx spacing)
  - Full <w:compat> with <w:adjustLineHeightInTable/> + compatibilityMode="15"
  - <m:mathPr> with Cambria Math, smallFrac="0", dispDef
  - 19 canonical unified Acad* + Heading 1-4 styles for lossless ZH <-> EN conversion
  - 100% native OMML inline symbols (<m:oMath>) & display equations (<m:oMathPara><m:eqArr>...#(n))
  - Bulletproof Chinese 1x2 fixed-width double-line header table + 1 pt exact trailing <w:p>
  - WD_SECTION.NEW_PAGE chapter breaks in Chinese (exact y0 = 125.67 pt on all Heading 1s)
  - Native Word SEQ captions, bookmarks, and clickable REF / HYPERLINK cross-references
"""

import argparse
import json
import os
import re
import sys
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BLACK = RGBColor(0x00, 0x00, 0x00)
EN_REF_BLUE = "0070C0"
ZH_REF_BLACK = "000000"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

GREEK_MAP = {
    r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ",
    r"\epsilon": "ε", r"\varepsilon": "ε", r"\zeta": "ζ", r"\eta": "η",
    r"\theta": "θ", r"\kappa": "κ", r"\lambda": "λ", r"\mu": "μ",
    r"\nu": "ν", r"\xi": "ξ", r"\pi": "π", r"\rho": "ρ", r"\sigma": "σ",
    r"\tau": "τ", r"\phi": "φ", r"\varphi": "φ", r"\chi": "χ", r"\psi": "ψ",
    r"\omega": "ω", r"\Gamma": "Γ", r"\Delta": "Δ", r"\Theta": "Θ",
    r"\Lambda": "Λ", r"\Pi": "Π", r"\Sigma": "Σ", r"\Phi": "Φ",
    r"\Psi": "Ψ", r"\Omega": "Ω", r"\times": "×", r"\cdot": "·",
    r"\pm": "±", r"\le": "≤", r"\leq": "≤", r"\ge": "≥", r"\geq": "≥",
    r"\neq": "≠", r"\approx": "≈", r"\infty": "∞", r"\partial": "∂",
    r"\nabla": "∇", r"\degree": "°",
}


# =============================================================================
# Low-level XML Utilities
# =============================================================================
def get_or_add_child(parent, tag_name):
    el = parent.find(qn(tag_name))
    if el is None:
        el = OxmlElement(tag_name)
        parent.append(el)
    return el


def set_rfonts(rPr, latin="Times New Roman", east_asia="宋体", cs="Times New Roman"):
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if qn(f"w:{attr}") in rFonts.attrib:
            del rFonts.attrib[qn(f"w:{attr}")]
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), cs)


def set_style_font(style, latin="Times New Roman", east_asia="宋体", size_pt=12.0,
                   bold=False, italic=False, color=BLACK):
    style.font.name = latin
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.italic = italic
    style.font.color.rgb = color
    rPr = style._element.get_or_add_rPr()
    set_rfonts(rPr, latin=latin, east_asia=east_asia, cs=latin)
    sz_val = str(int(round(size_pt * 2)))
    get_or_add_child(rPr, "w:sz").set(qn("w:val"), sz_val)
    get_or_add_child(rPr, "w:szCs").set(qn("w:val"), sz_val)
    for tag in ("w:b", "w:bCs"):
        get_or_add_child(rPr, tag).set(qn("w:val"), "1" if bold else "0")
    for tag in ("w:i", "w:iCs"):
        get_or_add_child(rPr, tag).set(qn("w:val"), "1" if italic else "0")
    col_el = get_or_add_child(rPr, "w:color")
    for a in list(col_el.attrib):
        del col_el.attrib[a]
    col_el.set(qn("w:val"), f"{color[0]:02X}{color[1]:02X}{color[2]:02X}")


def set_para_spacing_xml(pPr, before_pt=0.0, after_pt=0.0, line_pt=None,
                         line_rule="atLeast", line_mult=None):
    sp = get_or_add_child(pPr, "w:spacing")
    for k in list(sp.attrib):
        del sp.attrib[k]
    sp.set(qn("w:before"), str(int(round(before_pt * 20))))
    sp.set(qn("w:after"), str(int(round(after_pt * 20))))
    if line_mult is not None:
        sp.set(qn("w:line"), str(int(round(line_mult * 240))))
        sp.set(qn("w:lineRule"), "auto")
    elif line_pt is not None:
        sp.set(qn("w:line"), str(int(round(line_pt * 20))))
        sp.set(qn("w:lineRule"), line_rule)
    else:
        sp.set(qn("w:line"), "240")
        sp.set(qn("w:lineRule"), "auto")


def set_no_indent(pPr):
    ind = get_or_add_child(pPr, "w:ind")
    for k in list(ind.attrib):
        del ind.attrib[k]
    ind.set(qn("w:left"), "0")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")


def set_first_line_indent_chars(pPr, chars=2.0, twips=480):
    ind = get_or_add_child(pPr, "w:ind")
    for k in list(ind.attrib):
        del ind.attrib[k]
    ind.set(qn("w:firstLine"), str(twips))
    ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))


def set_hanging_indent_twips(pPr, twips=420):
    ind = get_or_add_child(pPr, "w:ind")
    for k in list(ind.attrib):
        del ind.attrib[k]
    ind.set(qn("w:left"), str(twips))
    ind.set(qn("w:hanging"), str(twips))


def set_snap_to_grid(pPr, enabled=True, explicit=False):
    el = pPr.find(qn("w:snapToGrid"))
    if enabled:
        if explicit:
            get_or_add_child(pPr, "w:snapToGrid").set(qn("w:val"), "1")
        elif el is not None:
            pPr.remove(el)
    else:
        get_or_add_child(pPr, "w:snapToGrid").set(qn("w:val"), "0")


def set_outline_lvl(pPr, lvl):
    get_or_add_child(pPr, "w:outlineLvl").set(qn("w:val"), str(lvl))


def add_or_get_para_style(doc, name, base="Normal"):
    try:
        st = doc.styles[name]
    except KeyError:
        st = doc.styles.add_style(name, docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles[base]
    return st


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = get_or_add_child(tcPr, "w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        el = get_or_add_child(tcBorders, f"w:{side}")
        if spec == "none":
            el.set(qn("w:val"), "none"); el.set(qn("w:sz"), "0")
            el.set(qn("w:space"), "0"); el.set(qn("w:color"), "auto")
        elif len(spec) == 3:
            val, sz, col = spec
            el.set(qn("w:val"), val); el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0"); el.set(qn("w:color"), col)
        else:
            sz, col = spec
            el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0"); el.set(qn("w:color"), col)


def set_cell_margins(cell, top=0, bottom=0, left=108, right=108):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = get_or_add_child(tcPr, "w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = get_or_add_child(tcMar, f"w:{side}")
        el.set(qn("w:w"), str(val)); el.set(qn("w:type"), "dxa")


def set_tbl_cell_margins(tblPr, top=0, bottom=0, left=108, right=108):
    old = tblPr.find(qn("w:tblCellMar"))
    if old is not None:
        tblPr.remove(old)
    tblPr.append(parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/>'
        '</w:tblCellMar>'
    ))


# =============================================================================
# Native Word OMML Math Helpers (100% Unified Cambria Math)
# =============================================================================
def _xml_escape(s):
    return (str(s)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;"))


def _omml_ctrl(sz_pt):
    sz_val = str(int(round(sz_pt * 2)))
    return (
        f'<m:ctrlPr><w:rPr>'
        f'<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Times New Roman"/>'
        f'<w:sz w:val="{sz_val}"/><w:szCs w:val="{sz_val}"/>'
        f'</w:rPr></m:ctrlPr>'
    )


def omml_run(txt, italic=True, sz_pt=12.0, font="Cambria Math"):
    sz_val = str(int(round(sz_pt * 2)))
    if italic:
        mrpr = "<m:rPr/>"
    else:
        mrpr = ('<m:rPr><m:nor/><m:sty m:val="p"/></m:rPr>'
                if font == "Times New Roman" else '<m:rPr><m:sty m:val="p"/></m:rPr>')
    return (
        f'<m:r>{mrpr}'
        f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="Times New Roman"/>'
        f'<w:sz w:val="{sz_val}"/><w:szCs w:val="{sz_val}"/></w:rPr>'
        f'<m:t xml:space="preserve">{_xml_escape(txt)}</m:t></m:r>'
    )


def omml_sub(base_xml, sub_xml, sz_pt=12.0):
    return f'<m:sSub><m:sSubPr>{_omml_ctrl(sz_pt)}</m:sSubPr><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>'


def omml_sup(base_xml, sup_xml, sz_pt=12.0):
    return f'<m:sSup><m:sSupPr>{_omml_ctrl(sz_pt)}</m:sSupPr><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>'


def omml_subsup(base_xml, sub_xml, sup_xml, sz_pt=12.0):
    return (f'<m:sSubSup><m:sSubSupPr>{_omml_ctrl(sz_pt)}</m:sSubSupPr>'
            f'<m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup></m:sSubSup>')


def omml_frac(num_xml, den_xml, sz_pt=12.0):
    return f'<m:f><m:fPr>{_omml_ctrl(sz_pt)}</m:fPr><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>'


def omml_delim(inner_xml, beg="(", end=")", sz_pt=12.0):
    return (f'<m:d><m:dPr><m:begChr m:val="{_xml_escape(beg)}"/>'
            f'<m:endChr m:val="{_xml_escape(end)}"/>{_omml_ctrl(sz_pt)}</m:dPr>'
            f'<m:e>{inner_xml}</m:e></m:d>')


def build_omml_symbol(sym, sub=None, sup=None, italic=True, sz_pt=12.0):
    """Build native inline <m:oMath> symbol element (Cambria Math)."""
    base = omml_run(sym, italic=italic, sz_pt=sz_pt)
    if sub and sup:
        inner = omml_subsup(base, omml_run(sub, False, sz_pt), omml_run(sup, False, sz_pt), sz_pt)
    elif sub:
        inner = omml_sub(base, omml_run(sub, False, sz_pt), sz_pt)
    elif sup:
        inner = omml_sup(base, omml_run(sup, False, sz_pt), sz_pt)
    else:
        inner = base
    return parse_xml(f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{inner}</m:oMath>')


def wrap_display_numbered_eq(inner_xml, num_str=None, sz_pt=12.0):
    """Native Word <m:oMathPara><m:oMath><m:eqArr maxDist="1">...#(num) (FULL display-size fractions!)."""
    ctrl = _omml_ctrl(sz_pt)
    num_tag = ""
    if num_str:
        num_tag = (
            f'{omml_run("#", True, sz_pt)}'
            f'<m:d><m:dPr>{ctrl}</m:dPr>'
            f'<m:e>{omml_run(str(num_str), False, sz_pt, font="Times New Roman")}</m:e></m:d>'
        )
    return parse_xml(
        f'<m:oMathPara xmlns:m="{M_NS}" xmlns:w="{W_NS}">'
        f'<m:oMath><m:eqArr>'
        f'<m:eqArrPr><m:maxDist m:val="1"/>{ctrl}</m:eqArrPr>'
        f'<m:e>{inner_xml}{num_tag}</m:e>'
        f'</m:eqArr></m:oMath>'
        f'</m:oMathPara>'
    )


def _extract_brace_group(s, pos):
    if pos >= len(s) or s[pos] != "{":
        return None, pos
    depth = 0
    for i in range(pos, len(s)):
        if s[i] == "{":
            depth += 1
        elif s[i] == "}":
            depth -= 1
            if depth == 0:
                return s[pos + 1:i], i + 1
    return s[pos + 1:], len(s)


def tex_to_omml_inner(expr, sz_pt=12.0):
    """
    Lightweight LaTeX-subset -> native OMML XML converter for clean academic equations.
    Supports: \\frac{a}{b}, \\mathrm{...}, \\text{...}, _{...}, ^{...}, |...|, (...),
    Greek symbols & standard operators (\\times, \\cdot, \\pm, \\le, \\ge, \\approx, etc.).
    """
    s = expr.strip()
    out = []
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch.isspace():
            i += 1
            continue
        # Commands
        if ch == "\\":
            m = re.match(r"\\[A-Za-z]+", s[i:])
            if m:
                cmd = m.group(0)
                j = i + len(cmd)
                if cmd == r"\frac":
                    num_s, j = _extract_brace_group(s, j)
                    den_s, j = _extract_brace_group(s, j)
                    atom = omml_frac(tex_to_omml_inner(num_s or "", sz_pt),
                                     tex_to_omml_inner(den_s or "", sz_pt), sz_pt)
                    i = j
                elif cmd in (r"\mathrm", r"\text"):
                    txt_s, j = _extract_brace_group(s, j)
                    atom = omml_run(txt_s or "", italic=False, sz_pt=sz_pt)
                    i = j
                elif cmd in (r"\left", r"\right"):
                    i = j
                    continue
                elif cmd in GREEK_MAP:
                    sym = GREEK_MAP[cmd]
                    # Upright for uppercase Greek operators (Δ, Ω, Σ, Π, Γ, Λ, Φ, Ψ, Θ) & math symbols
                    is_upright = sym in "×·±≤≥≠≈∂∇°ΔΓΘΛΠΣΦΨΩ"
                    atom = omml_run(sym, italic=not is_upright, sz_pt=sz_pt)
                    i = j
                else:
                    atom = omml_run(cmd[1:], italic=False, sz_pt=sz_pt)
                    i = j
            else:
                # Escaped symbol like \%
                atom = omml_run(s[i + 1:i + 2], italic=False, sz_pt=sz_pt)
                i += 2
        elif ch == "|":
            end = s.find("|", i + 1)
            if end != -1:
                atom = omml_delim(tex_to_omml_inner(s[i + 1:end], sz_pt), "|", "|", sz_pt)
                i = end + 1
            else:
                atom = omml_run("|", False, sz_pt)
                i += 1
        elif ch == "(":
            depth, end = 0, -1
            for k in range(i, n):
                if s[k] == "(": depth += 1
                elif s[k] == ")":
                    depth -= 1
                    if depth == 0: end = k; break
            if end != -1:
                atom = omml_delim(tex_to_omml_inner(s[i + 1:end], sz_pt), "(", ")", sz_pt)
                i = end + 1
            else:
                atom = omml_run("(", False, sz_pt)
                i += 1
        elif ch == "-":
            atom = omml_run("−", True, sz_pt)
            i += 1
        elif ch in "+=,<>/%":
            atom = omml_run(ch, italic=(ch in "+=<>"), sz_pt=sz_pt)
            i += 1
        elif ch.isdigit():
            m = re.match(r"[0-9]+(?:\.[0-9]+)?%?", s[i:])
            atom = omml_run(m.group(0), italic=False, sz_pt=sz_pt)
            i += len(m.group(0))
        elif ch.isalpha():
            atom = omml_run(ch, italic=True, sz_pt=sz_pt)
            i += 1
        elif ch == "{":
            grp, i = _extract_brace_group(s, i)
            atom = tex_to_omml_inner(grp or "", sz_pt)
        else:
            atom = omml_run(ch, italic=False, sz_pt=sz_pt)
            i += 1

        # Check trailing _ and ^ attachments on `atom`
        sub_xml = None
        sup_xml = None
        while i < n and s[i] in ("_", "^"):
            op = s[i]
            i += 1
            if i < n and s[i] == "{":
                grp, i = _extract_brace_group(s, i)
                # Multi-char ASCII identifier in subscript defaults to upright unless explicit \mathit
                if op == "_" and re.fullmatch(r"[A-Za-z0-9,\-−]+", grp) and len(grp) > 1:
                    val_xml = omml_run(grp.replace("-", "−"), italic=False, sz_pt=sz_pt)
                else:
                    val_xml = tex_to_omml_inner(grp, sz_pt)
            elif i < n:
                tok = s[i]; i += 1
                val_xml = omml_run(tok, italic=tok.isalpha(), sz_pt=sz_pt)
            else:
                val_xml = omml_run("", False, sz_pt)
            if op == "_":
                sub_xml = val_xml
            else:
                sup_xml = val_xml

        if sub_xml and sup_xml:
            out.append(omml_subsup(atom, sub_xml, sup_xml, sz_pt))
        elif sub_xml:
            out.append(omml_sub(atom, sub_xml, sz_pt))
        elif sup_xml:
            out.append(omml_sup(atom, sup_xml, sz_pt))
        else:
            out.append(atom)
    return "".join(out)


def tex_to_inline_omml(expr, sz_pt=12.0):
    inner = tex_to_omml_inner(expr, sz_pt)
    return parse_xml(f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{inner}</m:oMath>')


# =============================================================================
# Core Settings & Canonical Styles Registration (Shared by Builder & Converter)
# =============================================================================
def configure_document_settings(doc, mode="zh"):
    """Apply exact verified settings.xml, <w:compat>, <m:mathPr>, and clean docDefaults."""
    settings = doc.settings._element
    get_or_add_child(settings, "w:defaultTabStop").set(qn("w:val"), "420")
    get_or_add_child(settings, "w:characterSpacingControl").set(qn("w:val"), "compressPunctuation")
    get_or_add_child(settings, "w:updateFields").set(qn("w:val"), "true")
    tfl = get_or_add_child(settings, "w:themeFontLang")
    tfl.set(qn("w:val"), "en-US")
    tfl.set(qn("w:eastAsia"), "zh-CN")

    old_compat = settings.find(qn("w:compat"))
    if old_compat is not None:
        settings.remove(old_compat)
    settings.append(parse_xml(
        f'<w:compat xmlns:w="{W_NS}">'
        '<w:spaceForUL/>'
        '<w:balanceSingleByteDoubleByteWidth/>'
        '<w:doNotLeaveBackslashAlone/>'
        '<w:ulTrailSpace/>'
        '<w:doNotExpandShiftReturn/>'
        '<w:adjustLineHeightInTable/>'
        '<w:useFELayout/>'
        '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'
        '<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="differentiateMultirowTableHeaders" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '</w:compat>'
    ))

    old_mpr = settings.find(f"{{{M_NS}}}mathPr")
    if old_mpr is not None:
        settings.remove(old_mpr)
    settings.append(parse_xml(
        f'<m:mathPr xmlns:m="{M_NS}">'
        '<m:mathFont m:val="Cambria Math"/>'
        '<m:brkBin m:val="before"/><m:brkBinSub m:val="--"/>'
        '<m:smallFrac m:val="0"/><m:dispDef/>'
        '<m:lMargin m:val="0"/><m:rMargin m:val="0"/>'
        '<m:defJc m:val="centerGroup"/><m:wrapIndent m:val="1440"/>'
        '<m:intLim m:val="subSup"/><m:naryLim m:val="undOvr"/>'
        '</m:mathPr>'
    ))

    styles_el = doc.styles._element
    docDef = styles_el.find(qn("w:docDefaults"))
    if docDef is None:
        docDef = OxmlElement("w:docDefaults")
        styles_el.insert(0, docDef)
    for child in list(docDef):
        docDef.remove(child)
    rPrDef = OxmlElement("w:rPrDefault")
    rPr = OxmlElement("w:rPr")
    set_rfonts(rPr, "Times New Roman", "宋体", "Times New Roman")
    if mode == "en":
        get_or_add_child(rPr, "w:sz").set(qn("w:val"), "21")
        get_or_add_child(rPr, "w:szCs").set(qn("w:val"), "21")
        get_or_add_child(rPr, "w:color").set(qn("w:val"), "000000")
    rPrDef.append(rPr)
    docDef.append(rPrDef)
    docDef.append(OxmlElement("w:pPrDefault"))


def _register_toc_styles_zh(doc, text_w_cm=15.48):
    styles_el = doc.styles._element
    tab_tw = str(int(round(text_w_cm * 566.929133858)))
    for sid, sname, is_b, ind_ch, bef_tw in (
        ("TOC1", "toc 1", True,  0, 120),
        ("TOC2", "toc 2", False, 2, 0),
        ("TOC3", "toc 3", False, 4, 0),
        ("TOC4", "toc 4", False, 0, 120),  # 插图索引 (List of Figures): non-bold SimSun 12pt, before 6pt
        ("TOC5", "toc 5", False, 0, 120),  # 表格索引 (List of Tables): non-bold SimSun 12pt, before 6pt
    ):
        for existing in list(styles_el.findall(qn("w:style"))):
            if existing.get(qn("w:styleId")) == sid:
                styles_el.remove(existing)
        b_xml = '<w:b/><w:bCs/>' if is_b else '<w:b w:val="0"/><w:bCs w:val="0"/>'
        ind_xml = (f'<w:ind w:left="{ind_ch * 240}" w:leftChars="{ind_ch * 100}"/>'
                   if ind_ch > 0 else '<w:ind w:left="0" w:firstLine="0"/>')
        styles_el.append(parse_xml(
            f'<w:style {nsdecls("w")} w:type="paragraph" w:styleId="{sid}">'
            f'<w:name w:val="{sname}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
            f'<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{tab_tw}"/></w:tabs>'
            f'<w:spacing w:before="{bef_tw}" w:after="0" w:line="400" w:lineRule="atLeast"/>'
            f'{ind_xml}<w:jc w:val="both"/></w:pPr>'
            f'<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
            f'{b_xml}<w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>'
        ))


def _sanitize_unused_headings(doc, sz_pt=12.0):
    for lvl in range(5, 10):
        try:
            hx = doc.styles[f"Heading {lvl}"]
            set_style_font(hx, "Times New Roman", "宋体", sz_pt, bold=False, italic=False, color=BLACK)
        except KeyError:
            pass
    # Also strip flashy themeColor from linked built-in character styles ('Heading 1 Char'..'Heading 9 Char')
    for st in doc.styles._element.findall(qn("w:style")):
        nm_el = st.find(qn("w:name"))
        nm = nm_el.get(qn("w:val"), "") if nm_el is not None else ""
        if nm.startswith("Heading ") and nm.endswith(" Char"):
            rpr = st.find(qn("w:rPr"))
            if rpr is not None:
                col = rpr.find(qn("w:color"))
                if col is not None:
                    for a in list(col.attrib):
                        del col.attrib[a]
                    col.set(qn("w:val"), "000000")


def register_canonical_styles(doc, mode="zh"):
    """Register the complete 19-style canonical vocabulary for `zh`/`zh-thesis` or `en`."""
    if mode in ("zh", "zh-thesis"):
        normal = doc.styles["Normal"]
        set_style_font(normal, "Times New Roman", "宋体", 12.0, bold=False)
        normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = normal._element.get_or_add_pPr()
        get_or_add_child(pPr, "w:widowControl").set(qn("w:val"), "0")
        set_para_spacing_xml(pPr, 0, 0, line_pt=20.0, line_rule="atLeast")
        set_snap_to_grid(pPr, True)
        get_or_add_child(normal._element.get_or_add_rPr(), "w:kern").set(qn("w:val"), "2")

        h_specs = [
            ("Heading 1", "黑体", 16.0, True,  WD_ALIGN_PARAGRAPH.CENTER,  24, 18, 20.0, 0, "44"),
            ("Heading 2", "黑体", 14.0, True,  WD_ALIGN_PARAGRAPH.JUSTIFY, 24,  6, 18.0, 1, None),
            ("Heading 3", "黑体", 12.0, True,  WD_ALIGN_PARAGRAPH.JUSTIFY, 12,  6, 16.0, 2, None),
            ("Heading 4", "宋体", 12.0, False, WD_ALIGN_PARAGRAPH.JUSTIFY,  6,  6, 16.0, 3, None),
        ]
        for nm, ea, sz, bld, align, bef, aft, ln, ol, krn in h_specs:
            st = doc.styles[nm]
            set_style_font(st, "Times New Roman", ea, sz, bold=bld)
            if krn:
                get_or_add_child(st._element.get_or_add_rPr(), "w:kern").set(qn("w:val"), krn)
            st.paragraph_format.alignment = align
            st.paragraph_format.keep_with_next = True
            st.paragraph_format.keep_together = True
            st.paragraph_format.page_break_before = False
            hp = st._element.get_or_add_pPr()
            set_para_spacing_xml(hp, bef, aft, line_pt=ln, line_rule="atLeast")
            set_no_indent(hp); set_outline_lvl(hp, ol); set_snap_to_grid(hp, True)

        _sanitize_unused_headings(doc, 12.0)

        hdr_st = doc.styles["Header"]
        set_style_font(hdr_st, "Times New Roman", "宋体", 9.0, bold=False)
        hdr_st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hpPr = hdr_st._element.get_or_add_pPr()
        set_para_spacing_xml(hpPr, 0, 0, line_pt=12.0, line_rule="atLeast")
        set_snap_to_grid(hpPr, False)
        for tag in ("w:tabs", "w:pBdr"):
            old = hpPr.find(qn(tag))
            if old is not None: hpPr.remove(old)
        hpPr.append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:pos="8787"/></w:tabs>'))
        hpPr.append(parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="thinThickSmallGap" w:color="000000" w:sz="18" w:space="1"/></w:pBdr>'
        ))

        ftr_st = doc.styles["Footer"]
        set_style_font(ftr_st, "Times New Roman", "宋体", 9.0, bold=False)
        ftr_st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fpPr = ftr_st._element.get_or_add_pPr()
        set_para_spacing_xml(fpPr, 0, 0, line_pt=12.0, line_rule="atLeast")
        set_snap_to_grid(fpPr, False)

        _register_toc_styles_zh(doc, 15.48)

        # Canonical Acad* styles (ZH)
        st = add_or_get_para_style(doc, "AcadTitle")
        set_style_font(st, "Times New Roman", "宋体", 22.0, bold=True)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_pt=36.0, line_rule="atLeast"); set_no_indent(pPr)

        st = add_or_get_para_style(doc, "AcadSubtitle")
        set_style_font(st, "Times New Roman", "宋体", 18.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 6, 0, line_pt=30.0, line_rule="atLeast"); set_no_indent(pPr)

        st = add_or_get_para_style(doc, "AcadMeta")
        set_style_font(st, "Times New Roman", "宋体", 14.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 2, 2, line_pt=24.0, line_rule="atLeast")
        ind = get_or_add_child(pPr, "w:ind"); ind.set(qn("w:left"), str(int(Cm(3.2).twips)))

        st = add_or_get_para_style(doc, "AcadBody")
        set_style_font(st, "Times New Roman", "宋体", 12.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_pt=20.0, line_rule="atLeast")
        set_first_line_indent_chars(pPr, 2.0, 480)

        st = add_or_get_para_style(doc, "AcadBodyNoIndent", base="AcadBody")
        set_no_indent(st._element.get_or_add_pPr())

        add_or_get_para_style(doc, "AcadListItem", base="AcadBody")

        st = add_or_get_para_style(doc, "AcadKeywords")
        set_style_font(st, "Times New Roman", "宋体", 12.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_pt=20.0, line_rule="atLeast"); set_no_indent(pPr)

        st = add_or_get_para_style(doc, "AcadFigure")
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        st.paragraph_format.keep_with_next = True
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 6, 0, line_mult=1.0); set_no_indent(pPr)

        for nm, bld, bef, aft, kwn in (
            ("AcadFigCaption",    False, 6, 0, True),
            ("AcadFigCaptionSub", False, 0, 6, False),
            ("AcadTblCaption",    True,  6, 0, True),
            ("AcadTblCaptionSub", True,  0, 6, True),
        ):
            st = add_or_get_para_style(doc, nm)
            set_style_font(st, "Times New Roman", "宋体", 10.5, bold=bld)
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            st.paragraph_format.keep_with_next = kwn
            pPr = st._element.get_or_add_pPr()
            set_para_spacing_xml(pPr, bef, aft, line_pt=14.0, line_rule="atLeast"); set_no_indent(pPr)

        for tstyle in ("AcadTableHeader", "AcadTableCell"):
            st = add_or_get_para_style(doc, tstyle)
            set_style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pPr = st._element.get_or_add_pPr()
            set_para_spacing_xml(pPr, 0, 0, line_pt=15.6, line_rule="atLeast"); set_no_indent(pPr)

        st = add_or_get_para_style(doc, "AcadEquation")
        set_style_font(st, "Times New Roman", "宋体", 12.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 6, 6, line_pt=20.0, line_rule="atLeast"); set_no_indent(pPr)

        st = add_or_get_para_style(doc, "AcadRefHeading", base="Heading 1")
        set_style_font(st, "Times New Roman", "黑体", 16.0, bold=True)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        st.paragraph_format.keep_with_next = True
        st.paragraph_format.keep_together = True
        st.paragraph_format.page_break_before = False
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 24, 18, line_pt=20.0, line_rule="atLeast")
        set_no_indent(pPr); set_outline_lvl(pPr, 0)

        st = add_or_get_para_style(doc, "AcadReference")
        set_style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 3, line_pt=16.0, line_rule="atLeast")
        set_hanging_indent_twips(pPr, 420)
        st.paragraph_format.tab_stops.clear_all()
        st.paragraph_format.tab_stops.add_tab_stop(Pt(21.0))

        st = add_or_get_para_style(doc, "AcadNote")
        set_style_font(st, "Times New Roman", "宋体", 9.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 2, 2, line_pt=13.0, line_rule="atLeast"); set_no_indent(pPr)

    else:
        # EN mode (100% locked specification)
        normal = doc.styles["Normal"]
        set_style_font(normal, "Times New Roman", "宋体", 10.5, bold=False)
        normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = normal._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_mult=1.0)
        set_snap_to_grid(pPr, True, explicit=True)
        get_or_add_child(pPr, "w:widowControl").set(qn("w:val"), "0")

        for name, sz, olvl in (
            ("Heading 1", 12.0, 0),
            ("Heading 2", 12.0, 1),
            ("Heading 3", 12.0, 2),
            ("Heading 4", 10.5, 3),
        ):
            st = doc.styles[name]
            set_style_font(st, "Times New Roman", "宋体", sz, bold=False, italic=False)
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            st.paragraph_format.keep_with_next = True
            st.paragraph_format.keep_together = True
            st.paragraph_format.page_break_before = False
            hp = st._element.get_or_add_pPr()
            set_para_spacing_xml(hp, 0, 0, line_mult=1.0)
            set_no_indent(hp); set_snap_to_grid(hp, True, explicit=True); set_outline_lvl(hp, olvl)

        _sanitize_unused_headings(doc, 10.5)

        st = add_or_get_para_style(doc, "AcadTitle")
        set_style_font(st, "Times New Roman", "宋体", 10.0, bold=True)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_mult=1.0); set_no_indent(pPr); set_snap_to_grid(pPr, True, explicit=True)

        st = add_or_get_para_style(doc, "AcadSubtitle")
        set_style_font(st, "Times New Roman", "宋体", 10.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_mult=1.0); set_no_indent(pPr); set_snap_to_grid(pPr, True, explicit=True)

        st = add_or_get_para_style(doc, "AcadMeta")
        set_style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_mult=1.25); set_no_indent(pPr); set_snap_to_grid(pPr, False)

        st = add_or_get_para_style(doc, "AcadBody")
        set_style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = st._element.get_or_add_pPr()
        set_para_spacing_xml(pPr, 0, 0, line_mult=1.0)
        set_first_line_indent_chars(pPr, 2.0, 420); set_snap_to_grid(pPr, True, explicit=True)

        st = add_or_get_para_style(doc, "AcadBodyNoIndent", base="AcadBody")
        set_no_indent(st._element.get_or_add_pPr())

        add_or_get_para_style(doc, "AcadListItem", base="AcadBody")

        for nm, align, kwn in (
            ("AcadKeywords",      WD_ALIGN_PARAGRAPH.JUSTIFY, False),
            ("AcadFigure",        WD_ALIGN_PARAGRAPH.CENTER,  True),
            ("AcadFigCaption",    WD_ALIGN_PARAGRAPH.CENTER,  False),
            ("AcadFigCaptionSub", WD_ALIGN_PARAGRAPH.CENTER,  False),
            ("AcadTblCaption",    WD_ALIGN_PARAGRAPH.CENTER,  True),
            ("AcadTblCaptionSub", WD_ALIGN_PARAGRAPH.CENTER,  True),
            ("AcadTableHeader",   WD_ALIGN_PARAGRAPH.CENTER,  False),
            ("AcadTableCell",     WD_ALIGN_PARAGRAPH.CENTER,  False),
            ("AcadEquation",      WD_ALIGN_PARAGRAPH.JUSTIFY, False),
        ):
            st = add_or_get_para_style(doc, nm)
            if nm != "AcadFigure":
                set_style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
            st.paragraph_format.alignment = align
            st.paragraph_format.keep_with_next = kwn
            pPr = st._element.get_or_add_pPr()
            set_no_indent(pPr); set_para_spacing_xml(pPr, 0, 0, line_mult=1.0); set_snap_to_grid(pPr, True, explicit=True)

        st = add_or_get_para_style(doc, "AcadRefHeading")
        set_style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        st.paragraph_format.keep_with_next = True
        pPr = st._element.get_or_add_pPr()
        set_no_indent(pPr); set_para_spacing_xml(pPr, 0, 0, line_mult=1.0)
        set_snap_to_grid(pPr, True, explicit=True); set_outline_lvl(pPr, 0)

        st = add_or_get_para_style(doc, "AcadReference")
        set_style_font(st, "Times New Roman", "宋体", 10.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pPr = st._element.get_or_add_pPr()
        set_hanging_indent_twips(pPr, 720); set_para_spacing_xml(pPr, 0, 0, line_mult=1.0)
        set_snap_to_grid(pPr, True, explicit=True)

        st = add_or_get_para_style(doc, "AcadNote")
        set_style_font(st, "Times New Roman", "宋体", 9.0, bold=False)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pPr = st._element.get_or_add_pPr()
        set_no_indent(pPr); set_para_spacing_xml(pPr, 0, 0, line_mult=1.0)


def apply_page_setup(section, mode="zh"):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.different_first_page_header_footer = False
    sectPr = section._sectPr
    old_dg = sectPr.find(qn("w:docGrid"))
    if old_dg is not None:
        sectPr.remove(old_dg)
    dg = OxmlElement("w:docGrid")
    if mode in ("zh", "zh-thesis"):
        section.top_margin = Cm(3.5)
        section.bottom_margin = Cm(4.0)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.gutter = Cm(0.5)
        section.header_distance = Cm(2.5)
        section.footer_distance = Cm(3.0)
        pgMar = sectPr.find(qn("w:pgMar"))
        if pgMar is not None:
            pgMar.set(qn("w:header"), "1418")
        dg.set(qn("w:linePitch"), "312")
        dg.set(qn("w:charSpace"), "0")
    else:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.175)
        section.right_margin = Cm(3.175)
        section.gutter = Cm(0.0)
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.75)
        dg.set(qn("w:type"), "lines")
        dg.set(qn("w:linePitch"), "312")
        dg.set(qn("w:charSpace"), "0")
    sectPr.append(dg)


def set_section_pg_num(section, fmt="decimal", start=None):
    sectPr = section._sectPr
    pn = get_or_add_child(sectPr, "w:pgNumType")
    pn.set(qn("w:fmt"), fmt)
    if start is not None:
        pn.set(qn("w:start"), str(start))
    elif qn("w:start") in pn.attrib:
        del pn.attrib[qn("w:start")]


def make_run_el(text=None, sz_pt=12.0, latin="Times New Roman", east_asia="宋体",
                bold=False, color_hex=None, no_underline=False, field_char=None, instr_text=None):
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    set_rfonts(rPr, latin, east_asia, latin)
    sz_val = str(int(round(sz_pt * 2)))
    get_or_add_child(rPr, "w:sz").set(qn("w:val"), sz_val)
    get_or_add_child(rPr, "w:szCs").set(qn("w:val"), sz_val)
    if bold:
        get_or_add_child(rPr, "w:b")
        get_or_add_child(rPr, "w:bCs")
    if color_hex:
        get_or_add_child(rPr, "w:color").set(qn("w:val"), color_hex)
    if no_underline:
        get_or_add_child(rPr, "w:u").set(qn("w:val"), "none")
    r.append(rPr)
    if field_char:
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), field_char)
        r.append(fc)
    elif instr_text is not None:
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = instr_text
        r.append(it)
    elif text is not None:
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
    return r


def add_field_run(para, instr_text, display_text="", size_pt=9.0, bold=False):
    para._p.append(make_run_el(field_char="begin", sz_pt=size_pt, bold=bold, color_hex="000000"))
    para._p.append(make_run_el(instr_text=f" {instr_text} ", sz_pt=size_pt, bold=bold, color_hex="000000"))
    para._p.append(make_run_el(field_char="separate", sz_pt=size_pt, bold=bold, color_hex="000000"))
    if display_text:
        para._p.append(make_run_el(text=display_text, sz_pt=size_pt, bold=bold, color_hex="000000"))
    para._p.append(make_run_el(field_char="end", sz_pt=size_pt, bold=bold, color_hex="000000"))


def clear_header_footer(section):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    for part in (section.header, section.footer):
        el = part._element
        for child in list(el):
            el.remove(child)
        el.append(parse_xml(
            f'<w:p {nsdecls("w")}><w:pPr><w:pBdr>'
            '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:pBdr></w:pPr></w:p>'
        ))


def set_zh_no_header_with_footer(section, pg_fmt="upperRoman", pg_start=1):
    clear_header_footer(section)
    fp = section.footer.paragraphs[0]
    fp.style = "Footer"
    fp.text = ""
    add_field_run(fp, "PAGE", display_text="I" if pg_fmt == "upperRoman" else "1", size_pt=9.0)
    set_section_pg_num(section, fmt=pg_fmt, start=pg_start)


def set_zh_double_line_header(section, left_title="论文/报告", right_fallback="第\xa01\xa0章\u3000正文",
                              pg_fmt="decimal", pg_start=None, link_footer=False):
    """Bulletproof 1x2 fixed-width 15.50 cm header table + 1 pt exact trailing <w:p>."""
    section.header.is_linked_to_previous = False
    hdr = section.header
    for child in list(hdr._element):
        hdr._element.remove(child)
    hdr._element.append(OxmlElement("w:p"))

    htbl = hdr.add_table(rows=1, cols=2, width=Cm(15.50))
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    htbl.autofit = False
    tblPr = htbl._tbl.tblPr
    old_b = tblPr.find(qn("w:tblBorders"))
    if old_b is not None: tblPr.remove(old_b)
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="thinThickSmallGap" w:sz="18" w:space="0" w:color="000000"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    ))
    get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")

    widths = [Cm(5.50), Cm(10.00)]
    tblGrid = htbl._tbl.tblGrid
    for gc in list(tblGrid): tblGrid.remove(gc)
    for w_cm in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w_cm.twips)))
        tblGrid.append(gc)

    for ci, (align, lmar, rmar) in enumerate(((WD_ALIGN_PARAGRAPH.LEFT, 0, 40), (WD_ALIGN_PARAGRAPH.RIGHT, 40, 0))):
        cell = htbl.rows[0].cells[ci]
        cell.width = widths[ci]
        set_cell_margins(cell, top=0, bottom=20, left=lmar, right=rmar)
        set_cell_borders(cell, top="none", bottom=("thinThickSmallGap", 18, "000000"), left="none", right="none")
        p = cell.paragraphs[0]
        p.style = "Normal"
        p.alignment = align
        set_para_spacing_xml(p._p.get_or_add_pPr(), 0, 0, line_pt=12.0, line_rule="exact")
        set_snap_to_grid(p._p.get_or_add_pPr(), False)
        if ci == 0:
            p._p.append(make_run_el(text=left_title, sz_pt=9.0))
        else:
            add_field_run(p, "STYLEREF 1", display_text=right_fallback, size_pt=9.0)

    first_p = hdr.paragraphs[0]._p
    first_p.getparent().remove(first_p)
    hdr._element.append(parse_xml(
        f'<w:p {nsdecls("w")}><w:pPr>'
        '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
        '<w:snapToGrid w:val="0"/>'
        '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'
        '</w:pPr></w:p>'
    ))

    if link_footer:
        section.footer.is_linked_to_previous = True
    else:
        section.footer.is_linked_to_previous = False
        for child in list(section.footer._element):
            section.footer._element.remove(child)
        fp = section.footer.add_paragraph(style="Footer")
        add_field_run(fp, "PAGE", display_text="I" if pg_fmt == "upperRoman" else "1", size_pt=9.0)
    set_section_pg_num(section, fmt=pg_fmt, start=pg_start)


# =============================================================================
# High-Level PaperDocxBuilder
# =============================================================================
class PaperDocxBuilder:
    def __init__(self, mode="zh", header_left="论文/报告"):
        assert mode in ("zh", "zh-thesis", "en"), f"Unsupported mode: {mode}"
        self.mode = mode
        self.is_zh = mode in ("zh", "zh-thesis")
        self.header_left = header_left
        self.body_sz = 12.0 if self.is_zh else 10.5
        self.ref_color = ZH_REF_BLACK if self.is_zh else EN_REF_BLUE
        self._bm_id = 100
        self._has_started_zh_header = False

        self.doc = docx.Document()
        configure_document_settings(self.doc, mode=self.mode)
        register_canonical_styles(self.doc, mode=self.mode)

        sec0 = self.doc.sections[0]
        apply_page_setup(sec0, mode=self.mode)
        if self.is_zh:
            set_zh_no_header_with_footer(sec0, pg_fmt="upperRoman", pg_start=1)
        else:
            clear_header_footer(sec0)

    def _next_bm_id(self):
        self._bm_id += 1
        return str(self._bm_id)

    def add_blank_line(self):
        return self.doc.add_paragraph(style="Normal")

    def ensure_blank_line(self):
        """Insert a blank Normal paragraph only if the last body block is not already a blank paragraph."""
        body = self.doc._body._body
        last = body[-2] if (len(body) >= 2 and body[-1].tag == qn("w:sectPr")) else (body[-1] if len(body) else None)
        if last is not None and last.tag == qn("w:p"):
            has_txt = bool("".join(last.xpath(".//w:t/text()")).strip())
            has_obj = bool(last.xpath(".//w:drawing | .//m:oMath | .//w:fldChar | .//w:br"))
            if not has_txt and not has_obj:
                return None
        return self.add_blank_line()

    def start_chapter_section(self, pg_fmt="decimal", pg_start=None, new_footer=False,
                              right_fallback="第\xa01\xa0章\u3000正文"):
        """Start a new chapter/major section (ZH uses WD_SECTION.NEW_PAGE; EN inserts blank line)."""
        if not self.is_zh:
            self.add_blank_line()
            return self.doc.sections[-1]
        sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
        apply_page_setup(sec, mode=self.mode)
        if not self._has_started_zh_header:
            set_zh_double_line_header(
                sec, left_title=self.header_left, right_fallback=right_fallback,
                pg_fmt=pg_fmt, pg_start=pg_start, link_footer=not new_footer
            )
            self._has_started_zh_header = True
        else:
            sec.header.is_linked_to_previous = True
            if new_footer:
                sec.footer.is_linked_to_previous = False
                for child in list(sec.footer._element):
                    sec.footer._element.remove(child)
                fp = sec.footer.add_paragraph(style="Footer")
                add_field_run(fp, "PAGE", display_text="I" if pg_fmt == "upperRoman" else "1", size_pt=9.0)
            else:
                sec.footer.is_linked_to_previous = True
            set_section_pg_num(sec, fmt=pg_fmt, start=pg_start)
        return sec

    def add_cross_ref(self, para, bm_name, display_text, prefix="", suffix=""):
        c = self.ref_color
        sz = self.body_sz
        if prefix or suffix:
            hl = OxmlElement("w:hyperlink")
            hl.set(qn("w:anchor"), bm_name); hl.set(qn("w:history"), "1")
            if prefix:
                hl.append(make_run_el(text=prefix, sz_pt=sz, color_hex=c, no_underline=True))
            hl.append(make_run_el(field_char="begin", sz_pt=sz, color_hex=c, no_underline=True))
            hl.append(make_run_el(instr_text=f" REF {bm_name} \\* MERGEFORMAT ", sz_pt=sz, color_hex=c, no_underline=True))
            hl.append(make_run_el(field_char="separate", sz_pt=sz, color_hex=c, no_underline=True))
            hl.append(make_run_el(text=display_text, sz_pt=sz, color_hex=c, no_underline=True))
            hl.append(make_run_el(field_char="end", sz_pt=sz, color_hex=c, no_underline=True))
            if suffix:
                hl.append(make_run_el(text=suffix, sz_pt=sz, color_hex=c, no_underline=True))
            para._p.append(hl)
        else:
            para._p.append(make_run_el(field_char="begin", sz_pt=sz, color_hex=c, no_underline=True))
            para._p.append(make_run_el(instr_text=f" REF {bm_name} \\h \\* MERGEFORMAT ", sz_pt=sz, color_hex=c, no_underline=True))
            para._p.append(make_run_el(field_char="separate", sz_pt=sz, color_hex=c, no_underline=True))
            para._p.append(make_run_el(text=display_text, sz_pt=sz, color_hex=c, no_underline=True))
            para._p.append(make_run_el(field_char="end", sz_pt=sz, color_hex=c, no_underline=True))

    def append_rich_segments(self, para, segments, sz_pt=None):
        """
        Segments list items:
          - str: plain run
          - [text, flags] or (text, flags): 'b', '^', '_', '9' (NEVER 'i' for variables!)
          - ["REF", bm_name, display_text]
          - ["SECREF", bm_name, num_disp, prefix, suffix] (EN shorthand: ["SECREF", bm, num] -> "Section\\xa0")
          - ["VAR", sym, sub_or_None, italic_bool_optional] -> native inline <m:oMath>
          - ["TEX", latex_expr] -> native inline <m:oMath>
          - ["MATH", lxml_omath_el]
        """
        eff_sz = self.body_sz if sz_pt is None else sz_pt
        for seg in segments:
            if isinstance(seg, str):
                para.add_run(seg)
            elif isinstance(seg, (list, tuple)):
                tag = seg[0]
                if tag == "REF":
                    self.add_cross_ref(para, seg[1], seg[2])
                elif tag == "SECREF":
                    pref = seg[3] if len(seg) > 3 else ("Section\xa0" if not self.is_zh else "")
                    suff = seg[4] if len(seg) > 4 else ("\xa0节" if self.is_zh else "")
                    self.add_cross_ref(para, seg[1], seg[2], prefix=pref, suffix=suff)
                elif tag == "VAR":
                    sym = seg[1]
                    sub = seg[2] if len(seg) > 2 else None
                    it = seg[3] if len(seg) > 3 else True
                    para._p.append(build_omml_symbol(sym, sub=sub, italic=it, sz_pt=eff_sz))
                elif tag == "TEX":
                    para._p.append(tex_to_inline_omml(seg[1], sz_pt=eff_sz))
                elif tag == "MATH":
                    para._p.append(seg[1])
                else:
                    txt, flags = seg[0], seg[1]
                    r = para.add_run(txt)
                    if "b" in flags: r.bold = True
                    if "^" in flags: r.font.superscript = True
                    if "_" in flags: r.font.subscript = True
                    if "9" in flags: r.font.size = Pt(9.0)

    def add_rich_paragraph(self, style, segments, keep_with_next=False, keep_together=False):
        p = self.doc.add_paragraph(style=style)
        if keep_with_next: p.paragraph_format.keep_with_next = True
        if keep_together: p.paragraph_format.keep_together = True
        self.append_rich_segments(p, segments)
        return p

    def add_heading(self, level, num_str, title_str, bm_name=None):
        """Add Heading 1-4 with ZERO direct run-level rPr so Word/WPS TOC never inherits SimHei."""
        style_name = f"Heading {level}"
        p = self.doc.add_paragraph(style=style_name)
        sep = "\u3000" if self.is_zh else " "

        def _plain_run(txt):
            r = OxmlElement("w:r")
            t = OxmlElement("w:t")
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t.text = txt
            r.append(t)
            return r

        if bm_name and num_str:
            bid = self._next_bm_id()
            bms = OxmlElement("w:bookmarkStart")
            bms.set(qn("w:id"), bid); bms.set(qn("w:name"), bm_name)
            p._p.append(bms)
            p._p.append(_plain_run(num_str))
            bme = OxmlElement("w:bookmarkEnd"); bme.set(qn("w:id"), bid)
            p._p.append(bme)
            if title_str:
                p._p.append(_plain_run(f"{sep}{title_str}"))
        else:
            full = f"{num_str}{sep}{title_str}" if (num_str and title_str) else (num_str or title_str)
            p.add_run(full)
        return p

    def add_toc_zh(self, title="目\u3000录"):
        """Optional Table of Contents page (Heading 1 + TOC 1-3 auto field)."""
        self.doc.add_paragraph(title, style="Heading 1")
        p = self.doc.add_paragraph(style="Normal")
        add_field_run(p, r'TOC \o "1-3" \h \z \u', display_text="（按 F9 自动更新目录）", size_pt=12.0)
        return p

    def add_list_of_figures_zh(self, title="插图索引"):
        """Optional List of Figures page (auto-collects AcadFigCaption via TOC4 non-bold SimSun 12pt)."""
        self.doc.add_paragraph(title, style="Heading 1")
        p = self.doc.add_paragraph(style="Normal")
        add_field_run(p, r'TOC \h \z \t "AcadFigCaption,4"', display_text="（按 F9 自动更新插图索引）", size_pt=12.0)
        return p

    def add_list_of_tables_zh(self, title="表格索引"):
        """Optional List of Tables page (auto-collects AcadTblCaption via TOC5 non-bold SimSun 12pt)."""
        self.doc.add_paragraph(title, style="Heading 1")
        p = self.doc.add_paragraph(style="Normal")
        add_field_run(p, r'TOC \h \z \t "AcadTblCaption,5"', display_text="（按 F9 自动更新表格索引）", size_pt=12.0)
        return p

    def add_cover_zh(self, cfg):
        """Optional Chinese thesis/report cover page (headerless/footerless, zero hardcoded institutions)."""
        if cfg.get("logo_path") and os.path.exists(cfg["logo_path"]):
            pl = self.doc.add_paragraph(style="Normal")
            pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_para_spacing_xml(pl._p.get_or_add_pPr(), 0, 12, line_mult=1.0)
            pl.add_run().add_picture(cfg["logo_path"], width=Cm(cfg.get("logo_width_cm", 3.2)))

        banner = cfg.get("degree_banner", "学位论文 / 专题报告")
        pb = self.doc.add_paragraph(style="Normal")
        pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_para_spacing_xml(pb._p.get_or_add_pPr(), 18 if not cfg.get("logo_path") else 6, 0, line_pt=30.0, line_rule="atLeast")
        set_no_indent(pb._p.get_or_add_pPr())
        pb._p.append(make_run_el(text=banner, sz_pt=18.0, east_asia="宋体", bold=False))

        title = cfg.get("title", "")
        pt = self.doc.add_paragraph(style="Normal")
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_para_spacing_xml(pt._p.get_or_add_pPr(), 54, 72, line_pt=36.0, line_rule="atLeast")
        set_no_indent(pt._p.get_or_add_pPr())
        pt._p.append(make_run_el(text=title, sz_pt=22.0, east_asia="宋体", bold=True))

        fields = cfg.get("fields", [
            ["姓　　名", "作者姓名"],
            ["学　　号", "XXXXXXXX"],
            ["导　　师", "导师姓名 教授"],
            ["院　　系", "所属院系名称"],
            ["学科/专业", "专业名称"],
            ["申请学位", "工学硕士 / 博士"],
        ])
        tbl = self.doc.add_table(rows=len(fields), cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        old_b = tblPr.find(qn("w:tblBorders"))
        if old_b is not None: tblPr.remove(old_b)
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        ))
        col_tw = [int(round(3.1 * 566.929)), int(round(6.6 * 566.929))]
        tblW = get_or_add_child(tblPr, "w:tblW")
        tblW.set(qn("w:w"), str(sum(col_tw))); tblW.set(qn("w:type"), "dxa")
        get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
        tblGrid = tbl._tbl.tblGrid
        for gc in list(tblGrid): tblGrid.remove(gc)
        for wt in col_tw:
            gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), str(wt)); tblGrid.append(gc)
        for ri, (k, v) in enumerate(fields):
            row = tbl.rows[ri]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            trH = OxmlElement("w:trHeight"); trH.set(qn("w:val"), "600"); trH.set(qn("w:hRule"), "atLeast")
            trPr.append(trH)
            c0, c1 = row.cells[0], row.cells[1]
            c0.vertical_alignment = c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for ci, c in enumerate((c0, c1)):
                tcW = get_or_add_child(c._tc.get_or_add_tcPr(), "w:tcW")
                tcW.set(qn("w:w"), str(col_tw[ci])); tcW.set(qn("w:type"), "dxa")
            p0 = c0.paragraphs[0]; p0.style = "Normal"; p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_para_spacing_xml(p0._p.get_or_add_pPr(), 0, 0, line_pt=24.0, line_rule="atLeast")
            set_no_indent(p0._p.get_or_add_pPr())
            p0._p.append(make_run_el(text=f"{k}：", sz_pt=14.0, east_asia="黑体", bold=False))
            p1 = c1.paragraphs[0]; p1.style = "Normal"; p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_para_spacing_xml(p1._p.get_or_add_pPr(), 0, 0, line_pt=24.0, line_rule="atLeast")
            set_no_indent(p1._p.get_or_add_pPr())
            p1._p.append(make_run_el(text=str(v), sz_pt=14.0, east_asia="宋体", bold=False))

        if cfg.get("date"):
            pd = self.doc.add_paragraph(style="Normal")
            pd.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_para_spacing_xml(pd._p.get_or_add_pPr(), 84, 0, line_pt=24.0, line_rule="atLeast")
            set_no_indent(pd._p.get_or_add_pPr())
            pd._p.append(make_run_el(text=cfg["date"], sz_pt=14.0, east_asia="宋体", bold=True))

    def add_cover_en(self, cfg):
        """Optional English thesis/report cover page (Times New Roman 14/18/16pt, zero hardcoded institutions)."""
        for idx, line in enumerate(cfg.get("degree_lines", ["A Dissertation Submitted to", "University Name for the Degree of Doctor"])):
            p = self.doc.add_paragraph(style="Normal")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_para_spacing_xml(p._p.get_or_add_pPr(), 18 if idx == 0 else 0, 0, line_pt=24.0, line_rule="atLeast")
            set_no_indent(p._p.get_or_add_pPr())
            p._p.append(make_run_el(text=line, sz_pt=14.0, bold=True))

        pt = self.doc.add_paragraph(style="Normal")
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_para_spacing_xml(pt._p.get_or_add_pPr(), 66, 78, line_pt=30.0, line_rule="atLeast")
        set_no_indent(pt._p.get_or_add_pPr())
        pt._p.append(make_run_el(text=cfg.get("title", "THESIS TITLE"), sz_pt=18.0, bold=True))

        for idx, (lbl, val) in enumerate([
            ("Author: ", cfg.get("author", "Author Name")),
            ("Supervisor: ", cfg.get("supervisor", "Prof. Supervisor Name")),
        ]):
            pm = self.doc.add_paragraph(style="Normal")
            pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_para_spacing_xml(pm._p.get_or_add_pPr(), 0, 0, line_pt=30.0, line_rule="atLeast")
            set_no_indent(pm._p.get_or_add_pPr())
            pm._p.append(make_run_el(text=lbl, sz_pt=16.0, bold=True))
            pm._p.append(make_run_el(text=str(val), sz_pt=16.0, bold=False))

        bottom_lines = cfg.get("bottom_lines", [
            "School / Department Name",
            "Institution Name",
            "City, Country",
            "December 2026",
        ])
        for idx, line in enumerate(bottom_lines):
            pb = self.doc.add_paragraph(style="Normal")
            pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_para_spacing_xml(pb._p.get_or_add_pPr(), 72 if idx == 0 else 0, 0, line_pt=30.0, line_rule="atLeast")
            set_no_indent(pb._p.get_or_add_pPr())
            pb._p.append(make_run_el(text=str(line), sz_pt=16.0, bold=False))

    def add_declaration_zh(self, cfg=None):
        """Optional Originality Declaration & Authorization page (standard Chinese thesis layout, anonymized)."""
        cfg = cfg if isinstance(cfg, dict) else {}
        inst = cfg.get("institution", "")

        def _decl_title(lines, bef_pt=0):
            for i, t in enumerate(lines):
                if not t: continue
                p = self.doc.add_paragraph(style="Normal")
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_para_spacing_xml(p._p.get_or_add_pPr(), bef_pt if i == 0 else 0, 6 if i == len(lines) - 1 else 0,
                                     line_pt=28.0, line_rule="atLeast")
                set_no_indent(p._p.get_or_add_pPr())
                p._p.append(make_run_el(text=t, sz_pt=16.0, east_asia="黑体", bold=True))

        def _decl_body(txt, indent_chars=2.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, bef_pt=0):
            p = self.doc.add_paragraph(style="Normal")
            p.alignment = align
            set_para_spacing_xml(p._p.get_or_add_pPr(), bef_pt, 0, line_pt=24.0, line_rule="atLeast")
            if indent_chars > 0:
                set_first_line_indent_chars(p._p.get_or_add_pPr(), indent_chars, int(round(indent_chars * 240)))
            else:
                set_no_indent(p._p.get_or_add_pPr())
            p._p.append(make_run_el(text=txt, sz_pt=12.0, east_asia="宋体", bold=False))
            return p

        _decl_title([inst, "学位论文原创性声明"] if inst else ["学位论文原创性声明"], bef_pt=0)
        orig_text = cfg.get(
            "originality_text",
            "本人郑重声明：所呈交的学位论文，是本人在导师的指导下，独立进行研究工作所取得的成果。"
            "除文中已经注明引用的内容外，本论文不包含任何其他个人或集体已经发表或撰写过的作品成果。"
            "对本文的研究做出重要贡献的个人和集体，均已在文中以明确方式标明。本人完全知晓本声明的法律后果由本人承担。"
        )
        _decl_body(orig_text, indent_chars=2.0, bef_pt=10)

        for idx, line in enumerate(["学位论文作者签名：", "日期：　　　年　　月　　日"]):
            ps = self.doc.add_paragraph(style="Normal")
            ps.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pPr = ps._p.get_or_add_pPr()
            set_para_spacing_xml(pPr, 24 if idx == 0 else 0, 0, line_pt=28.0, line_rule="atLeast")
            ind = get_or_add_child(pPr, "w:ind")
            ind.set(qn("w:left"), str(int(round(7.4 * 566.929)))); ind.set(qn("w:firstLine"), "0")
            ps._p.append(make_run_el(text=line, sz_pt=14.0, east_asia="宋体", bold=False))

        _decl_title([inst, "学位论文使用授权书"] if inst else ["学位论文使用授权书"], bef_pt=24)
        auth_text = cfg.get(
            "authorization_text",
            "本人同意培养单位保留并向国家有关部门或机构送交论文的复印件和电子版，允许论文被查阅和借阅。"
        )
        _decl_body(auth_text, indent_chars=2.0, bef_pt=10)
        _decl_body("本学位论文属于：", indent_chars=0, bef_pt=6)
        for opt in (
            "□公开论文",
            "□内部论文，保密□1 年/□2 年/□3 年，过保密期后适用本授权书。",
            "□秘密论文，保密____年（不超过 10 年），过保密期后适用本授权书。",
            "□机密论文，保密____年（不超过 20 年），过保密期后适用本授权书。",
        ):
            _decl_body(opt, indent_chars=2.0, bef_pt=0)
        _decl_body("（请在以上方框内选择打“√”）", indent_chars=0, align=WD_ALIGN_PARAGRAPH.CENTER, bef_pt=4)

        # Dual signature row (Author + Supervisor) via clean borderless 2-col table
        tbl = self.doc.add_table(rows=2, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        old_b = tblPr.find(qn("w:tblBorders"))
        if old_b is not None: tblPr.remove(old_b)
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        ))
        col_tw = [int(round(7.4 * 566.929)), int(round(7.4 * 566.929))]
        tblW = get_or_add_child(tblPr, "w:tblW")
        tblW.set(qn("w:w"), str(sum(col_tw))); tblW.set(qn("w:type"), "dxa")
        get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
        tblGrid = tbl._tbl.tblGrid
        for gc in list(tblGrid): tblGrid.remove(gc)
        for wt in col_tw:
            gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), str(wt)); tblGrid.append(gc)
        sig_rows = [
            ("学位论文作者签名：", "指导教师签名："),
            ("日期：　　年　　月　　日", "日期：　　年　　月　　日"),
        ]
        for ri, (ltxt, rtxt) in enumerate(sig_rows):
            row = tbl.rows[ri]
            trH = OxmlElement("w:trHeight"); trH.set(qn("w:val"), "560"); trH.set(qn("w:hRule"), "atLeast")
            row._tr.get_or_add_trPr().append(trH)
            for ci, txt in enumerate((ltxt, rtxt)):
                c = row.cells[ci]
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                tcW = get_or_add_child(c._tc.get_or_add_tcPr(), "w:tcW")
                tcW.set(qn("w:w"), str(col_tw[ci])); tcW.set(qn("w:type"), "dxa")
                p = c.paragraphs[0]; p.style = "Normal"; p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                set_para_spacing_xml(p._p.get_or_add_pPr(), 18 if ri == 0 else 0, 0, line_pt=28.0, line_rule="atLeast")
                set_no_indent(p._p.get_or_add_pPr())
                p._p.append(make_run_el(text=txt, sz_pt=14.0, east_asia="宋体", bold=False))

    def add_achievements_zh(self, groups, title="学术论文和科研成果目录"):
        """Optional Publications & Research Achievements section (standard Chinese thesis format)."""
        self.start_chapter_section(pg_fmt="decimal", pg_start=None, new_footer=False, right_fallback=title)
        self.doc.add_paragraph(title, style="Heading 1")
        idx = 1
        for grp in groups:
            cat = grp.get("category")
            if cat:
                pc = self.doc.add_paragraph(style="Normal")
                pc.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                pc.paragraph_format.keep_with_next = True
                pPr = pc._p.get_or_add_pPr()
                set_para_spacing_xml(pPr, 12, 6, line_pt=16.0, line_rule="atLeast")
                set_no_indent(pPr)
                set_outline_lvl(pPr, 9)  # Keep category sub-labels out of main TOC
                pc._p.append(make_run_el(text=cat, sz_pt=12.0, east_asia="黑体", bold=True))
            for item in grp.get("items", []):
                pr = self.doc.add_paragraph(style="AcadReference")
                if isinstance(item, str):
                    txt = item if item.startswith("[") else f"[{idx}]\t{item}"
                    pr.add_run(txt)
                else:
                    segs = list(item)
                    if not (isinstance(segs[0], str) and segs[0].startswith("[")):
                        segs.insert(0, f"[{idx}]\t")
                    self.append_rich_segments(pr, segs, sz_pt=10.5)
                idx += 1

    def add_figure(self, img_path, caption_zh=None, caption_en=None, chapter=1,
                   seq_num=1, bm_name=None, width_cm=None):
        pf = self.doc.add_paragraph(style="AcadFigure")
        w = width_cm if width_cm else (14.5 if self.is_zh else 14.0)
        pf.add_run().add_picture(img_path, width=Cm(w))
        if self.is_zh:
            self._add_seq_caption("AcadFigCaption", f"图{chapter}-", f"FigCh{chapter}",
                                  seq_num, "\u3000", caption_zh or "", bm_name=bm_name, bold=False)
            if caption_en:
                self._add_seq_caption("AcadFigCaptionSub", f"Fig. {chapter}-", f"FigEnCh{chapter}",
                                      seq_num, " ", caption_en, bm_name=None, bold=False)
        else:
            self._add_seq_caption("AcadFigCaption", "Figure ", "Figure",
                                  seq_num, " ", caption_en or caption_zh or "", bm_name=bm_name, bold=False)
            self.add_blank_line()

    def add_table_caption(self, caption_zh=None, caption_en=None, chapter=1, seq_num=1, bm_name=None):
        if self.is_zh:
            self._add_seq_caption("AcadTblCaption", f"表{chapter}-", f"TblCh{chapter}",
                                  seq_num, "\u3000", caption_zh or "", bm_name=bm_name, bold=True)
            if caption_en:
                self._add_seq_caption("AcadTblCaptionSub", f"Table {chapter}-", f"TblEnCh{chapter}",
                                      seq_num, "  ", caption_en, bm_name=None, bold=True)
        else:
            self.add_blank_line()
            self._add_seq_caption("AcadTblCaption", "Table ", "Table",
                                  seq_num, " ", caption_en or caption_zh or "", bm_name=bm_name, bold=False)

    def _add_seq_caption(self, style_name, prefix, seq_name, seq_display, sep, caption_text, bm_name=None, bold=False):
        """Insert SEQ-numbered caption with style-inherited runs (no direct rPr font/bold overrides
        so Word/WPS List of Figures & List of Tables inherit clean non-bold SimSun 12pt)."""
        p = self.doc.add_paragraph(style=style_name)
        bid = self._next_bm_id() if bm_name else None

        def _srun(text=None, field_char=None, instr_text=None):
            r = OxmlElement("w:r")
            if field_char:
                fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), field_char); r.append(fc)
            if instr_text is not None:
                it = OxmlElement("w:instrText"); it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                it.text = instr_text; r.append(it)
            if text is not None:
                t = OxmlElement("w:t"); t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                t.text = text; r.append(t)
            return r

        if bm_name:
            bms = OxmlElement("w:bookmarkStart")
            bms.set(qn("w:id"), bid); bms.set(qn("w:name"), bm_name)
            p._p.append(bms)
        p._p.append(_srun(text=prefix))
        p._p.append(_srun(field_char="begin"))
        p._p.append(_srun(instr_text=f" SEQ {seq_name} \\* ARABIC "))
        p._p.append(_srun(field_char="separate"))
        p._p.append(_srun(text=str(seq_display)))
        p._p.append(_srun(field_char="end"))
        if bm_name:
            bme = OxmlElement("w:bookmarkEnd"); bme.set(qn("w:id"), bid)
            p._p.append(bme)
        p._p.append(_srun(text=f"{sep}{caption_text}"))
        return p

    def add_display_equation(self, tex_expr=None, omml_inner=None, num_str=None, keep_with_next=True):
        inner = omml_inner if omml_inner is not None else tex_to_omml_inner(tex_expr or "", sz_pt=self.body_sz)
        p = self.doc.add_paragraph(style="AcadEquation")
        if keep_with_next and self.is_zh:
            p.paragraph_format.keep_with_next = True
        p._p.append(wrap_display_numbered_eq(inner, num_str=num_str, sz_pt=self.body_sz))
        return p

    def add_grid_two_col_table_en(self, title, rows_data, is_math_col0=False):
        """EN Nomenclature / Abbreviations 2-col full-grid table (8296 twips, sz=6, grid-snapped)."""
        ph = self.doc.add_paragraph(title, style="AcadBodyNoIndent")
        ph.paragraph_format.keep_with_next = True
        tbl = self.doc.add_table(rows=len(rows_data), cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        old_b = tblPr.find(qn("w:tblBorders"))
        if old_b is not None: tblPr.remove(old_b)
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '</w:tblBorders>'
        ))
        tblW = get_or_add_child(tblPr, "w:tblW")
        tblW.set(qn("w:w"), "8296"); tblW.set(qn("w:type"), "dxa")
        get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
        set_tbl_cell_margins(tblPr, 0, 0, 108, 108)
        tblGrid = tbl._tbl.tblGrid
        for gc in list(tblGrid): tblGrid.remove(gc)
        for _ in range(2):
            gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), "4148"); tblGrid.append(gc)

        for ri, (col0, col1) in enumerate(rows_data):
            row = tbl.rows[ri]
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            for ci, val in enumerate((col0, col1)):
                c = row.cells[ci]
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                tcW = get_or_add_child(c._tc.get_or_add_tcPr(), "w:tcW")
                tcW.set(qn("w:w"), "4148"); tcW.set(qn("w:type"), "dxa")
                p = c.paragraphs[0]
                p.style = "AcadTableCell"
                if ci == 0 and is_math_col0:
                    if isinstance(val, (list, tuple)):
                        p._p.append(build_omml_symbol(val[0], val[1] if len(val) > 1 else None, italic=True, sz_pt=10.5))
                    else:
                        p._p.append(tex_to_inline_omml(str(val), sz_pt=10.5))
                else:
                    p.add_run(str(val))
        self.add_blank_line()
        return tbl

    def add_symbol_table_zh(self, label, headers, rows_data, col_widths_cm, math_cols=None,
                            math_italic=True, center_split_col=None, hdr_h_twips=535, row_h_twips=800):
        """ZH 主要符号说明 table (uniform 14.00 cm, 40 pt rows, center vertical split, OMML symbols)."""
        pl = self.add_rich_paragraph("AcadBodyNoIndent", [(label, "b")], keep_with_next=True)
        math_cols = set(math_cols or [])
        n_cols = len(col_widths_cm)
        has_hdr = headers is not None
        tbl = self.doc.add_table(rows=(1 if has_hdr else 0) + len(rows_data), cols=n_cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        old_b = tblPr.find(qn("w:tblBorders"))
        if old_b is not None: tblPr.remove(old_b)
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tblBorders>'
        ))
        total_tw = int(round(sum(col_widths_cm) * 566.929133858))
        tblW = get_or_add_child(tblPr, "w:tblW")
        tblW.set(qn("w:w"), str(total_tw)); tblW.set(qn("w:type"), "dxa")
        get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
        set_tbl_cell_margins(tblPr, 0, 0, 108, 108)
        tblGrid = tbl._tbl.tblGrid
        for gc in list(tblGrid): tblGrid.remove(gc)
        for w_cm in col_widths_cm:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w_cm * 566.929133858))))
            tblGrid.append(gc)

        def _sides(ci):
            rb = (4, "000000") if (center_split_col is not None and ci == center_split_col) else "none"
            lb = (4, "000000") if (center_split_col is not None and ci == center_split_col + 1) else "none"
            return lb, rb

        row_off = 0
        if has_hdr:
            r0 = tbl.rows[0]
            trPr = r0._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:tblHeader")); trPr.append(OxmlElement("w:cantSplit"))
            trH = OxmlElement("w:trHeight"); trH.set(qn("w:val"), str(hdr_h_twips)); trH.set(qn("w:hRule"), "atLeast")
            trPr.append(trH)
            for ci, htxt in enumerate(headers):
                c = r0.cells[ci]; c.width = Cm(col_widths_cm[ci]); c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                lb, rb = _sides(ci)
                set_cell_borders(c, top=(12, "000000"), bottom=(4, "000000"), left=lb, right=rb)
                p = c.paragraphs[0]; p.style = "Normal"; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run(htxt).bold = True
            row_off = 1

        last_ri = len(rows_data) - 1
        for ri, rdata in enumerate(rows_data):
            row = tbl.rows[ri + row_off]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            trH = OxmlElement("w:trHeight"); trH.set(qn("w:val"), str(row_h_twips)); trH.set(qn("w:hRule"), "atLeast")
            trPr.append(trH)
            tb = (12, "000000") if (not has_hdr and ri == 0) else ((4, "000000") if (has_hdr and ri == 0) else "none")
            bb = (12, "000000") if ri == last_ri else "none"
            for ci, val in enumerate(rdata):
                c = row.cells[ci]; c.width = Cm(col_widths_cm[ci]); c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                lb, rb = _sides(ci)
                set_cell_borders(c, top=tb, bottom=bb, left=lb, right=rb)
                p = c.paragraphs[0]; p.style = "Normal"; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if ci in math_cols and str(val).strip():
                    if isinstance(val, (list, tuple)):
                        p._p.append(build_omml_symbol(val[0], val[1] if len(val) > 1 else None, italic=math_italic, sz_pt=12.0))
                    else:
                        p._p.append(build_omml_symbol(str(val), None, italic=math_italic, sz_pt=12.0))
                else:
                    p.add_run(str(val))
        return tbl

    def add_three_line_table(self, headers, rows_data, col_widths_cm=None, subheader_rows=None):
        """Standard academic 3-line data table calibrated for ZH (sz=12/6/12) or EN (sz=12/4/12)."""
        n_cols = len(headers)
        if col_widths_cm is None:
            total_cm = 15.50 if self.is_zh else 12.75
            col_widths_cm = [round(total_cm / n_cols, 2)] * n_cols
        col_twips = [int(round(w * 566.929133858)) for w in col_widths_cm]
        mid_sz = 6 if self.is_zh else 4
        sub_rows = set(subheader_rows or [])

        tbl = self.doc.add_table(rows=1 + len(rows_data), cols=n_cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        old_b = tblPr.find(qn("w:tblBorders"))
        if old_b is not None: tblPr.remove(old_b)
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tblBorders>'
        ))
        tblW = get_or_add_child(tblPr, "w:tblW")
        tblW.set(qn("w:w"), str(sum(col_twips))); tblW.set(qn("w:type"), "dxa")
        get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
        set_tbl_cell_margins(tblPr, 0, 0, 108, 108)
        tblGrid = tbl._tbl.tblGrid
        for gc in list(tblGrid): tblGrid.remove(gc)
        for w_tw in col_twips:
            gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), str(w_tw)); tblGrid.append(gc)

        r0 = tbl.rows[0]
        r0._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        r0._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for ci, htxt in enumerate(headers):
            c = r0.cells[ci]; c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tcW = get_or_add_child(c._tc.get_or_add_tcPr(), "w:tcW")
            tcW.set(qn("w:w"), str(col_twips[ci])); tcW.set(qn("w:type"), "dxa")
            set_cell_borders(c, top=(12, "000000"), bottom=(mid_sz, "000000"), left="none", right="none")
            p = c.paragraphs[0]; p.style = "AcadTableHeader"
            if isinstance(htxt, list):
                self.append_rich_segments(p, htxt, sz_pt=10.5)
            else:
                p.add_run(str(htxt))

        last_ri = len(rows_data) - 1
        for ri, rdata in enumerate(rows_data):
            row = tbl.rows[ri + 1]
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            is_sub = ri in sub_rows
            tb = (mid_sz, "000000") if (is_sub or ri == 0) else "none"
            bb = (12, "000000") if ri == last_ri else ((mid_sz, "000000") if is_sub else "none")
            for ci, val in enumerate(rdata):
                c = row.cells[ci]; c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                tcW = get_or_add_child(c._tc.get_or_add_tcPr(), "w:tcW")
                tcW.set(qn("w:w"), str(col_twips[ci])); tcW.set(qn("w:type"), "dxa")
                set_cell_borders(c, top=tb, bottom=bb, left="none", right="none")
                p = c.paragraphs[0]; p.style = "AcadTableCell"
                if isinstance(val, list):
                    self.append_rich_segments(p, val, sz_pt=10.5)
                elif val:
                    p.add_run(str(val))
        if not self.is_zh:
            self.add_blank_line()
        return tbl

    def add_references(self, ref_list, heading_text=None):
        if self.is_zh:
            self.start_chapter_section(pg_fmt="decimal", pg_start=None, new_footer=False,
                                       right_fallback=heading_text or "参考文献")
            self.doc.add_paragraph(heading_text or "参考文献", style="Heading 1")
        else:
            self.doc.add_paragraph(heading_text or "Reference", style="AcadRefHeading")
        for idx, entry in enumerate(ref_list, 1):
            pr = self.doc.add_paragraph(style="AcadReference")
            if isinstance(entry, str):
                txt = entry if entry.startswith("[") else f"[{idx}]\t{entry}"
                pr.add_run(txt)
            else:
                segs = list(entry)
                if not (isinstance(segs[0], str) and segs[0].startswith("[")):
                    segs.insert(0, f"[{idx}]\t")
                self.append_rich_segments(pr, segs)

    def save(self, out_path):
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        self.doc.save(out_path)
        return out_path


# =============================================================================
# Declarative JSON Spec Builder & CLI
# =============================================================================
JSON_SCHEMA_DOC = """JSON Input Schema for paper_docx_builder.py:
{
  "title": "Document Title (use \\n for manual line break)",
  "authors": ["Author A", ["1", "^"], ", Author B", ["1", "^"]],      // EN optional
  "affiliations": [[["1", "^9"], " Department A, Institution A"]],    // EN optional
  "abstract_zh": [["Paragraph 1..."], ["Paragraph 2..."]],            // ZH/zh-thesis
  "keywords_zh": ["关键词1", "关键词2"],
  "abstract_en": [["English abstract paragraph 1..."]],
  "keywords_en": ["Keyword 1", "Keyword 2"],
  "cover_zh": {"degree_banner": "XX大学硕士/博士学位论文", "title": "...", "fields": [["姓　　名", "..."]], "date": "2026年12月"},
  "cover_en": {"degree_lines": ["A Dissertation Submitted to", "..."], "title": "...", "author": "...", "supervisor": "...", "bottom_lines": ["..."]},
  "declaration": {"institution": "XX大学"},
  "include_toc": false,                                               // opt-in (default true in zh-thesis)
  "list_of_figures": false,                                           // opt-in 插图索引
  "list_of_tables": false,                                            // opt-in 表格索引
  "nomenclature": [["m", "mass flow rate, kg/s"], [["η","th"], "efficiency"]],
  "abbreviations": [["CFD", "computational fluid dynamics"]],
  "symbols_zh": {                                                     // ZH optional
    "symbols": [["m", "kg/s", "质量流量", "Q", "kW", "热功率"]],
    "subscripts": [["in", "输入", "out", "输出"]],
    "abbreviations": [["CFD", "计算流体力学", "FEM", "有限元方法"]]
  },
  "chapters": [
    {
      "num": "第\\u00a01\\u00a0章", "title": "绪论", "bookmark": "_RefCh1",
      "blocks": [
        {"type": "heading", "level": 2, "num": "1.1", "title": "小节名", "bookmark": "_RefSec1_1"},
        {"type": "body", "segments": ["正文...", ["[1]", "^"], ["REF", "_RefFig1", "图1-1"]]},
        {"type": "body_noindent", "segments": ["式中：", ["VAR", "Q", "in"], " 为输入功率。"]},
        {"type": "list", "items": ["（1）要点一；", "（2）要点二。"]},
        {"type": "equation", "tex": "\\eta_{\\mathrm{th}} = \\frac{Q_{\\mathrm{out}}}{Q_{\\mathrm{in}}}", "num": "1.1"},
        {"type": "figure", "path": "fig.png", "caption_zh": "中文图题", "caption_en": "English caption", "chapter": 1, "seq": 1, "bookmark": "_RefFig1"},
        {"type": "table", "caption_zh": "中文表题", "caption_en": "English table title", "chapter": 1, "seq": 1, "bookmark": "_RefTbl1",
         "headers": ["列1", "列2"], "rows": [["a", "b"]], "col_widths_cm": [7.5, 8.0]}
      ]
    }
  ],
  "appendices": [{"num": "附录\\u00a0A", "title": "实验环境", "blocks": [...]}],
  "acknowledge": "Optional acknowledge text (EN ends with page break before Reference; ZH starts new section)",
  "achievements": [{"category": "学术论文", "items": ["Author A. Paper Title[J]. Journal, 2026."]}],
  "references": ["[1]\\tAuthor A. Sample Title[J]. Journal, 2025, 1(1): 1-10."]
}
"""


def _render_blocks(b, blocks, chapter_idx):
    for blk in blocks:
        bt = blk["type"]
        if bt == "heading":
            b.add_heading(blk.get("level", 2), blk.get("num", ""), blk.get("title", ""), bm_name=blk.get("bookmark"))
        elif bt == "body":
            segs = blk.get("segments", [blk.get("text", "")])
            b.add_rich_paragraph("AcadBody", segs,
                                 keep_with_next=blk.get("keep_with_next", False),
                                 keep_together=blk.get("keep_together", False))
        elif bt == "body_noindent":
            segs = blk.get("segments", [blk.get("text", "")])
            b.add_rich_paragraph("AcadBodyNoIndent", segs)
        elif bt == "list":
            for item in blk.get("items", []):
                b.add_rich_paragraph("AcadListItem", item if isinstance(item, list) else [item])
        elif bt == "equation":
            b.add_display_equation(tex_expr=blk.get("tex"), omml_inner=blk.get("omml_inner"),
                                   num_str=blk.get("num"), keep_with_next=blk.get("keep_with_next", True))
        elif bt == "figure":
            b.add_figure(blk["path"], caption_zh=blk.get("caption_zh"), caption_en=blk.get("caption_en"),
                         chapter=blk.get("chapter", chapter_idx + 1), seq_num=blk.get("seq", 1),
                         bm_name=blk.get("bookmark"), width_cm=blk.get("width_cm"))
        elif bt == "blank_line":
            b.add_blank_line()
        elif bt == "table":
            b.add_table_caption(caption_zh=blk.get("caption_zh"), caption_en=blk.get("caption_en"),
                                chapter=blk.get("chapter", chapter_idx + 1), seq_num=blk.get("seq", 1),
                                bm_name=blk.get("bookmark"))
            b.add_three_line_table(blk["headers"], blk["rows"],
                                   col_widths_cm=blk.get("col_widths_cm"),
                                   subheader_rows=blk.get("subheader_rows"))


def build_from_json_spec(spec, mode="zh", header_left="论文/报告", out_path="output.docx"):
    b = PaperDocxBuilder(mode=mode, header_left=header_left)
    doc = b.doc

    # Optional ZH unnumbered front pages (Cover ZH / Cover EN / Originality Declaration & Authorization)
    has_unnumbered_front = b.is_zh and any(spec.get(k) for k in ("cover_zh", "cover_en", "declaration"))
    if has_unnumbered_front:
        clear_header_footer(doc.sections[0])
        front_pages = []
        if spec.get("cover_zh"): front_pages.append(("cover_zh", spec["cover_zh"]))
        if spec.get("cover_en"): front_pages.append(("cover_en", spec["cover_en"]))
        if spec.get("declaration"): front_pages.append(("declaration", spec["declaration"]))
        for fi, (fk, fv) in enumerate(front_pages):
            if fi > 0:
                doc.add_page_break()
            if fk == "cover_zh": b.add_cover_zh(fv)
            elif fk == "cover_en": b.add_cover_en(fv)
            elif fk == "declaration": b.add_declaration_zh(fv)
        # Start Roman-numbered headerless abstract section after unnumbered covers/declaration
        sec_abs = doc.add_section(WD_SECTION.NEW_PAGE)
        apply_page_setup(sec_abs, mode=b.mode)
        set_zh_no_header_with_footer(sec_abs, pg_fmt="upperRoman", pg_start=1)

    # Title / Authors / Affiliations (skip top title on Abstract page when cover_zh already rendered it!)
    if spec.get("title") and not (b.is_zh and spec.get("cover_zh")):
        p = doc.add_paragraph(style="AcadTitle")
        p.add_run(spec["title"])
    if not b.is_zh:
        if spec.get("authors"):
            b.add_rich_paragraph("AcadSubtitle", spec["authors"])
        for aff in spec.get("affiliations", []):
            b.add_rich_paragraph("AcadMeta", aff if isinstance(aff, list) else [aff])
        b.add_blank_line()

    # Abstracts
    if b.is_zh and spec.get("abstract_zh"):
        doc.add_paragraph("摘　要", style="Heading 1")
        for para_segs in spec["abstract_zh"]:
            b.add_rich_paragraph("AcadBody", para_segs if isinstance(para_segs, list) else [para_segs])
        if spec.get("keywords_zh"):
            b.add_blank_line()
            kw = "，".join(spec["keywords_zh"]) if isinstance(spec["keywords_zh"], list) else spec["keywords_zh"]
            b.add_rich_paragraph("AcadKeywords", [("关键词：", "b"), kw])

    if spec.get("abstract_en"):
        if b.is_zh and has_unnumbered_front and spec.get("abstract_zh"):
            # In full thesis mode with covers, English Abstract begins cleanly on its own Roman page (Page II)
            sec_en_abs = doc.add_section(WD_SECTION.NEW_PAGE)
            apply_page_setup(sec_en_abs, mode=b.mode)
            sec_en_abs.header.is_linked_to_previous = True
            sec_en_abs.footer.is_linked_to_previous = True
            set_section_pg_num(sec_en_abs, fmt="upperRoman", start=None)
        doc.add_paragraph("Abstract", style="Heading 1")
        for para_segs in spec["abstract_en"]:
            pe = b.add_rich_paragraph("AcadBody", para_segs if isinstance(para_segs, list) else [para_segs])
            if b.is_zh:
                set_first_line_indent_chars(pe._p.get_or_add_pPr(), 1.5, 360)
        if spec.get("keywords_en"):
            b.add_blank_line()
            sep = ", " if b.is_zh else "; "
            kw = sep.join(spec["keywords_en"]) if isinstance(spec["keywords_en"], list) else spec["keywords_en"]
            if b.is_zh:
                b.add_rich_paragraph("AcadKeywords", [("Keywords:", "b"), " " + kw])
            else:
                b.add_rich_paragraph("AcadKeywords", ["Keywords: " + kw])
        if not b.is_zh:
            b.add_blank_line()

    # Optional TOC / List of Figures / List of Tables (opt-in on any ZH mode; TOC defaults True on zh-thesis)
    want_toc = spec.get("include_toc", mode == "zh-thesis")
    if b.is_zh and want_toc:
        b.start_chapter_section(pg_fmt="upperRoman", pg_start=None, new_footer=False, right_fallback="目\u3000录")
        b.add_toc_zh()

    if b.is_zh and spec.get("list_of_figures"):
        lof_title = spec["list_of_figures"].get("title", "插图索引") if isinstance(spec["list_of_figures"], dict) else "插图索引"
        b.start_chapter_section(pg_fmt="upperRoman", pg_start=None, new_footer=False, right_fallback=lof_title)
        b.add_list_of_figures_zh(title=lof_title)

    if b.is_zh and spec.get("list_of_tables"):
        lot_title = spec["list_of_tables"].get("title", "表格索引") if isinstance(spec["list_of_tables"], dict) else "表格索引"
        b.start_chapter_section(pg_fmt="upperRoman", pg_start=None, new_footer=False, right_fallback=lot_title)
        b.add_list_of_tables_zh(title=lot_title)

    # Symbols / Nomenclature / Abbreviations
    if b.is_zh and spec.get("symbols_zh"):
        szh = spec["symbols_zh"]
        b.start_chapter_section(pg_fmt="upperRoman", pg_start=None, new_footer=False, right_fallback="主要符号说明")
        doc.add_paragraph("主要符号说明", style="Heading 1")
        if szh.get("symbols"):
            b.add_symbol_table_zh("符号：", ["符号", "单位", "释义", "符号", "单位", "释义"],
                                  szh["symbols"], [1.35, 1.95, 3.70, 1.35, 1.95, 3.70],
                                  math_cols={0, 3}, math_italic=True, center_split_col=2, hdr_h_twips=535)
        if szh.get("subscripts"):
            b.add_blank_line()
            b.add_symbol_table_zh("下标：", ["符号", "释义", "符号", "释义"],
                                  szh["subscripts"], [3.50, 3.50, 3.50, 3.50],
                                  math_cols={0, 2}, math_italic=False, center_split_col=1, hdr_h_twips=510)
        if szh.get("abbreviations"):
            b.add_blank_line()
            b.add_symbol_table_zh("英文缩写：", None, szh["abbreviations"],
                                  [2.15, 4.85, 2.15, 4.85], math_cols=set(), center_split_col=1)
    elif not b.is_zh:
        if spec.get("nomenclature"):
            b.add_grid_two_col_table_en("Nomenclature", spec["nomenclature"], is_math_col0=True)
        if spec.get("abbreviations"):
            b.add_grid_two_col_table_en("Abbreviations", spec["abbreviations"], is_math_col0=False)

    # Chapters
    for ci, ch in enumerate(spec.get("chapters", [])):
        if b.is_zh:
            b.start_chapter_section(
                pg_fmt="decimal", pg_start=1 if ci == 0 else None, new_footer=(ci == 0),
                right_fallback=f"{ch.get('num', '')}\u3000{ch.get('title', '')}".strip()
            )
        elif ci > 0:
            b.ensure_blank_line()
        b.add_heading(1, ch.get("num", ""), ch.get("title", ""), bm_name=ch.get("bookmark"))
        _render_blocks(b, ch.get("blocks", []), ci)

    # Optional Acknowledge (EN: before page break -> Reference)
    if not b.is_zh and spec.get("acknowledge"):
        b.ensure_blank_line()
        doc.add_paragraph("Acknowledge", style="Heading 1")
        ack_items = spec["acknowledge"] if isinstance(spec["acknowledge"], list) else [spec["acknowledge"]]
        for ai, apara in enumerate(ack_items):
            pa = b.add_rich_paragraph("AcadBody", apara if isinstance(apara, list) else [apara])
            if ai == len(ack_items) - 1:
                pa.add_run().add_break(WD_BREAK.PAGE)

    if spec.get("references"):
        b.add_references(spec["references"])

    # Optional Appendices (ZH: after References, before Acknowledgements)
    for ai, app_ch in enumerate(spec.get("appendices", [])):
        if b.is_zh:
            b.start_chapter_section(
                pg_fmt="decimal", pg_start=None, new_footer=False,
                right_fallback=f"{app_ch.get('num', '')}\u3000{app_ch.get('title', '')}".strip()
            )
        else:
            b.ensure_blank_line()
        b.add_heading(1, app_ch.get("num", ""), app_ch.get("title", ""), bm_name=app_ch.get("bookmark"))
        _render_blocks(b, app_ch.get("blocks", []), ai)

    # Optional Acknowledgements (ZH: opt-in whenever `acknowledge` is present!)
    if b.is_zh and spec.get("acknowledge"):
        b.start_chapter_section(pg_fmt="decimal", pg_start=None, new_footer=False, right_fallback="致\u3000谢")
        doc.add_paragraph("致　谢", style="Heading 1")
        ack_items = spec["acknowledge"] if isinstance(spec["acknowledge"], list) else [spec["acknowledge"]]
        for apara in ack_items:
            b.add_rich_paragraph("AcadBody", apara if isinstance(apara, list) else [apara])

    # Optional Publications & Research Achievements (ZH: 学术论文和科研成果目录)
    if b.is_zh and spec.get("achievements"):
        ach = spec["achievements"]
        if isinstance(ach, dict):
            b.add_achievements_zh(ach.get("groups", []), title=ach.get("title", "学术论文和科研成果目录"))
        else:
            b.add_achievements_zh(ach)

    return b.save(out_path)


def main():
    ap = argparse.ArgumentParser(description="Build standardized ZH/ZH-Thesis/EN paper or report .docx")
    ap.add_argument("--mode", choices=["zh", "zh-thesis", "en"], default="zh")
    ap.add_argument("--input", help="Path to JSON document specification")
    ap.add_argument("--output", help="Path to output .docx file")
    ap.add_argument("--header-left", default="论文/报告", help="Left header text for Chinese modes")
    ap.add_argument("--schema", action="store_true", help="Print JSON schema and exit")
    args = ap.parse_args()

    if args.schema:
        print(JSON_SCHEMA_DOC)
        return
    if not args.input or not args.output:
        ap.error("--input and --output are required unless --schema is set")
    with open(args.input, "r", encoding="utf-8") as f:
        spec = json.load(f)
    saved = build_from_json_spec(spec, mode=args.mode, header_left=args.header_left, out_path=args.output)
    print(f"BUILT_OK ({args.mode}): {saved}")


if __name__ == "__main__":
    main()
