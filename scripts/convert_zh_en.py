#!/usr/bin/env python3
"""
convert_zh_en.py
Bidirectional ZH <-> EN paper & report Word (.docx) format converter.
Preserves all body text, embedded figures, native OMML equations/symbols, bookmarks, and fields
while rebuilding page setup, section breaks, headers/footers, canonical styles, table styling,
OMML math font sizes (12 pt <-> 10.5 pt), and cross-reference colors (#000000 <-> #0070C0).

Usage:
  python convert_zh_en.py --input paper_zh.docx --output paper_en.docx --to en
  python convert_zh_en.py --input paper_en.docx --output paper_zh.docx --to zh --header-left "论文/报告"
"""

import argparse
import copy
import os
import re
import sys
import docx
from lxml import etree
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# Allow importing sibling paper_docx_builder regardless of CWD
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from paper_docx_builder import (
    EN_REF_BLUE,
    ZH_REF_BLACK,
    M_NS,
    W_NS,
    apply_page_setup,
    clear_header_footer,
    configure_document_settings,
    get_or_add_child,
    register_canonical_styles,
    set_cell_borders,
    set_first_line_indent_chars,
    set_rfonts,
    set_section_pg_num,
    set_tbl_cell_margins,
    set_zh_double_line_header,
    set_zh_no_header_with_footer,
)

NS = {"w": W_NS, "m": M_NS, "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def _xp(el, expr):
    """Run XPath with explicit NS dict on python-docx BaseOxmlElement safely."""
    return etree.ElementBase.xpath(el, expr, namespaces=NS)


def _para_text(p_el):
    return "".join(t.text or "" for t in _xp(p_el, ".//w:t")).strip()


def _para_style_id(p_el):
    ps = p_el.find("w:pPr/w:pStyle", NS)
    return ps.get(qn("w:val")) if ps is not None else ""


def _resolve_style_name(doc, p_el):
    sid = _para_style_id(p_el)
    if not sid:
        return "Normal"
    for st in doc.styles:
        if st.style_id == sid:
            return st.name
    return sid


def _is_empty_para(p_el):
    if _xp(p_el, ".//w:drawing | .//m:oMath | .//m:oMathPara | .//w:pict"):
        return False
    return _para_text(p_el) == ""


def _has_page_break(p_el):
    return bool(_xp(p_el, './/w:br[@w:type="page"]'))


def _remove_page_breaks(p_el):
    for br in _xp(p_el, './/w:br[@w:type="page"]'):
        br.getparent().remove(br)


def _resize_all_omml(doc, target_sz_pt):
    """Resize every <m:oMath> / <m:oMathPara> font size (24 = 12 pt ZH, 21 = 10.5 pt EN)."""
    sz_val = str(int(round(target_sz_pt * 2)))
    body = doc.element.body
    for m_el in _xp(body, ".//m:oMath"):
        for rpr in _xp(m_el, ".//w:rPr"):
            get_or_add_child(rpr, "w:sz").set(qn("w:val"), sz_val)
            get_or_add_child(rpr, "w:szCs").set(qn("w:val"), sz_val)


def _recolor_and_resize_cross_refs(doc, target_mode):
    """Update REF/HYPERLINK cross-ref runs to #0070C0 (EN 10.5 pt) or #000000 (ZH 12 pt), no underline."""
    color_hex = ZH_REF_BLACK if target_mode in ("zh", "zh-thesis") else EN_REF_BLUE
    sz_val = "24" if target_mode in ("zh", "zh-thesis") else "21"
    body = doc.element.body

    # 1. Explicit <w:hyperlink> elements (Section 2.1 / 2.1 节)
    for hl in _xp(body, ".//w:hyperlink"):
        for r in _xp(hl, ".//w:r"):
            rpr = get_or_add_child(r, "w:rPr")
            get_or_add_child(rpr, "w:color").set(qn("w:val"), color_hex)
            get_or_add_child(rpr, "w:u").set(qn("w:val"), "none")
            get_or_add_child(rpr, "w:sz").set(qn("w:val"), sz_val)
            get_or_add_child(rpr, "w:szCs").set(qn("w:val"), sz_val)

    # 2. Standalone REF and WPS-expanded HYPERLINK fields (Figure 1 / Table 1 / Section 2.1 / 图2-1 / 表2-1 / 第 2 章)
    for p in _xp(body, ".//w:p"):
        in_ref = False
        ref_runs = []
        depth = 0
        for child in list(p):
            if child.tag != qn("w:r"):
                continue
            fc = child.find("w:fldChar", NS)
            if fc is not None:
                ft = fc.get(qn("w:fldCharType"))
                if ft == "begin":
                    if depth == 0:
                        in_ref = False
                        ref_runs = [child]
                    else:
                        ref_runs.append(child)
                    depth += 1
                elif ft == "end":
                    depth = max(0, depth - 1)
                    ref_runs.append(child)
                    if depth == 0:
                        if in_ref:
                            for rr in ref_runs:
                                rpr = get_or_add_child(rr, "w:rPr")
                                get_or_add_child(rpr, "w:color").set(qn("w:val"), color_hex)
                                get_or_add_child(rpr, "w:u").set(qn("w:val"), "none")
                                get_or_add_child(rpr, "w:sz").set(qn("w:val"), sz_val)
                                get_or_add_child(rpr, "w:szCs").set(qn("w:val"), sz_val)
                        in_ref = False
                        ref_runs = []
                else:
                    if depth > 0:
                        ref_runs.append(child)
            elif depth > 0:
                ref_runs.append(child)
                it = child.find("w:instrText", NS)
                if it is not None and it.text and re.search(r"\b(REF|HYPERLINK)\b.*_Ref", it.text):
                    in_ref = True

    # 3. Safety sweep when converting to ZH: no residual EN cross-ref blue (#0070C0) anywhere in body
    if target_mode in ("zh", "zh-thesis"):
        for col in _xp(body, './/w:r/w:rPr/w:color[@w:val="0070C0" or @w:val="0070c0"]'):
            col.set(qn("w:val"), ZH_REF_BLACK)


def _normalize_run_overrides_for_mode(doc, target_mode):
    """Align direct run formatting on Headings and Captions to match target mode cleanly."""
    is_zh = target_mode in ("zh", "zh-thesis")
    for p in doc.paragraphs:
        st = p.style.name if p.style else "Normal"
        if st in ("Heading 1", "Heading 2", "Heading 3", "Heading 4"):
            lvl = int(st.split()[-1])
            if is_zh:
                sz_val = {1: "32", 2: "28", 3: "24", 4: "24"}[lvl]
                ea = "黑体" if lvl <= 3 else "宋体"
                bld = "1" if lvl <= 3 else "0"
            else:
                sz_val = "24" if lvl <= 3 else "21"
                ea = "宋体"
                bld = "0"
            for r in _xp(p._p, "./w:r"):
                rpr = r.find("w:rPr", NS)
                if rpr is not None:
                    set_rfonts(rpr, "Times New Roman", ea, "Times New Roman")
                    get_or_add_child(rpr, "w:sz").set(qn("w:val"), sz_val)
                    get_or_add_child(rpr, "w:szCs").set(qn("w:val"), sz_val)
                    get_or_add_child(rpr, "w:b").set(qn("w:val"), bld)
                    get_or_add_child(rpr, "w:bCs").set(qn("w:val"), bld)
        elif st in ("AcadTblCaption", "AcadTblCaptionSub"):
            bld = "1" if is_zh else "0"
            for r in _xp(p._p, "./w:r"):
                rpr = r.find("w:rPr", NS)
                if rpr is not None:
                    get_or_add_child(rpr, "w:b").set(qn("w:val"), bld)
                    get_or_add_child(rpr, "w:bCs").set(qn("w:val"), bld)
        elif st == "AcadKeywords":
            # In ZH, label '关键词：'/'Keywords:' is bold; in EN, entire Keywords line is regular
            if not is_zh:
                for r in _xp(p._p, "./w:r"):
                    rpr = r.find("w:rPr", NS)
                    if rpr is not None:
                        get_or_add_child(rpr, "w:b").set(qn("w:val"), "0")
                        get_or_add_child(rpr, "w:bCs").set(qn("w:val"), "0")
            else:
                # Ensure first run starting with 关键词/Keywords is bold
                runs = _xp(p._p, "./w:r")
                if runs:
                    t0 = "".join(x.text or "" for x in runs[0].findall("w:t", NS))
                    if t0.startswith(("关键词", "Keywords")):
                        rpr = get_or_add_child(runs[0], "w:rPr")
                        get_or_add_child(rpr, "w:b").set(qn("w:val"), "1")
                        get_or_add_child(rpr, "w:bCs").set(qn("w:val"), "1")
        elif st == "AcadBody":
            # Clear explicit 1.5-char ZH English-abstract indent override when going to EN
            if not is_zh:
                ind = p._p.find("w:pPr/w:ind", NS)
                if ind is not None:
                    ind.getparent().remove(ind)


def _clamp_picture_widths(doc, max_w_cm):
    """Scale down pictures wider than max_w_cm preserving exact aspect ratio."""
    max_emu = int(round(max_w_cm * 360000))
    body = doc.element.body
    for ext in _xp(body, ".//wp:extent"):
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
        if cx > max_emu and cx > 0:
            ratio = max_emu / cx
            new_cx = str(max_emu)
            new_cy = str(int(round(cy * ratio)))
            ext.set("cx", new_cx)
            ext.set("cy", new_cy)
            # Also update nested a:ext inside drawing parent
            drawing = ext.getparent()
            for aext in _xp(drawing, ".//a:xfrm/a:ext"):
                aext.set("cx", new_cx)
                aext.set("cy", new_cy)


# =============================================================================
# Table Detection & Bidirectional Conversion
# =============================================================================
def _is_en_grid_table(tbl_el):
    """Detect EN 2-col full-grid Nomenclature/Abbreviations table."""
    grid = tbl_el.findall("w:tblGrid/w:gridCol", NS)
    if len(grid) != 2:
        return False
    inV = tbl_el.find("w:tblPr/w:tblBorders/w:insideV", NS)
    return inV is not None and inV.get(qn("w:val")) == "single"


def _is_zh_symbol_table(tbl_el):
    """Detect ZH 4-col or 6-col 主要符号说明 table (has center vertical divider & 40 pt rows)."""
    grid = tbl_el.findall("w:tblGrid/w:gridCol", NS)
    if len(grid) not in (4, 6):
        return False
    has_split = bool(_xp(tbl_el, './/w:tcBorders/w:right[@w:val="single"]'))
    return has_split


def _clone_cell_content_into(src_tc, dst_p, target_sz_pt):
    """Copy plain runs and native <m:oMath>/<m:oMathPara> elements from src_tc into dst_p, resizing math cleanly."""
    sz_val = str(int(round(target_sz_pt * 2)))
    src_p = src_tc.find("w:p", NS)
    if src_p is None:
        return
    for ch in src_p:
        tag = ch.tag
        if tag in (qn("w:r"), f"{{{M_NS}}}oMath", f"{{{M_NS}}}oMathPara"):
            cloned = copy.deepcopy(ch)
            if tag in (f"{{{M_NS}}}oMath", f"{{{M_NS}}}oMathPara"):
                for rpr in _xp(cloned, ".//w:rPr"):
                    get_or_add_child(rpr, "w:sz").set(qn("w:val"), sz_val)
                    get_or_add_child(rpr, "w:szCs").set(qn("w:val"), sz_val)
            else:
                rpr = cloned.find("w:rPr", NS)
                if rpr is not None:
                    for btag in ("w:b", "w:bCs"):
                        bel = rpr.find(qn(btag))
                        if bel is not None:
                            rpr.remove(bel)
            dst_p._p.append(cloned)


def _cell_text(tc_el):
    """Extract clean single-pass text from a table cell (never use CT_Tc.itertext(), which triples text in python-docx!)."""
    return "".join(t.text or "" for t in _xp(tc_el, ".//w:t | .//m:t")).strip()


def _convert_zh_symbol_tbl_to_en(doc, tbl_el):
    """Unpack a 4-col or 6-col ZH symbol table into a clean EN 2-col 8296-twip grid table."""
    trs = tbl_el.findall("w:tr", NS)
    ncols = len(tbl_el.findall("w:tblGrid/w:gridCol", NS))
    pairs = []
    for ri, tr in enumerate(trs):
        tcs = tr.findall("w:tc", NS)
        # Skip ZH header row ('符号', '单位', '释义'...)
        first_txt = _cell_text(tcs[0]) if tcs else ""
        if ri == 0 and first_txt in ("符号", "Symbol"):
            continue
        if ncols == 6 and len(tcs) >= 6:
            for base in (0, 3):
                sym_tc, unit_tc, desc_tc = tcs[base], tcs[base + 1], tcs[base + 2]
                if _cell_text(sym_tc):
                    u = _cell_text(unit_tc)
                    d = _cell_text(desc_tc)
                    desc_full = f"{d}, {u}" if (u and u not in ("—", "-", "/")) else d
                    pairs.append((sym_tc, desc_full))
        elif ncols == 4 and len(tcs) >= 4:
            for base in (0, 2):
                sym_tc, desc_tc = tcs[base], tcs[base + 1]
                if _cell_text(sym_tc):
                    pairs.append((sym_tc, _cell_text(desc_tc)))

    if not pairs:
        return
    new_tbl = doc.add_table(rows=len(pairs), cols=2)
    new_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    new_tbl.autofit = False
    tblPr = new_tbl._tbl.tblPr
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
    get_or_add_child(tblPr, "w:tblW").set(qn("w:w"), "8296")
    get_or_add_child(tblPr, "w:tblW").set(qn("w:type"), "dxa")
    get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
    set_tbl_cell_margins(tblPr, 0, 0, 108, 108)
    tblGrid = new_tbl._tbl.tblGrid
    for gc in list(tblGrid): tblGrid.remove(gc)
    for _ in range(2):
        gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), "4148"); tblGrid.append(gc)

    for ri, (sym_tc, desc_txt) in enumerate(pairs):
        row = new_tbl.rows[ri]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        c0, c1 = row.cells[0], row.cells[1]
        for c in (c0, c1):
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tcW = get_or_add_child(c._tc.get_or_add_tcPr(), "w:tcW")
            tcW.set(qn("w:w"), "4148"); tcW.set(qn("w:type"), "dxa")
        p0 = c0.paragraphs[0]; p0.style = "AcadTableCell"
        _clone_cell_content_into(sym_tc, p0, 10.5)
        p1 = c1.paragraphs[0]; p1.style = "AcadTableCell"; p1.add_run(desc_txt)

    # Replace old tbl_el in-place
    tbl_el.addprevious(new_tbl._tbl)
    tbl_el.getparent().remove(tbl_el)


def _convert_en_grid_tbl_to_zh(doc, tbl_el):
    """Pair a 2-col EN Nomenclature/Abbreviations grid table into a 4-col 14.00 cm ZH symbol table."""
    trs = tbl_el.findall("w:tr", NS)
    entries = []
    for tr in trs:
        tcs = tr.findall("w:tc", NS)
        if len(tcs) >= 2:
            entries.append((tcs[0], _cell_text(tcs[1])))
    if not entries:
        return
    # Pair into left/right columns
    half_rows = (len(entries) + 1) // 2
    col_widths_cm = [2.00, 5.00, 2.00, 5.00]  # 14.00 cm uniform ZH symbol table
    new_tbl = doc.add_table(rows=half_rows, cols=4)
    new_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    new_tbl.autofit = False
    tblPr = new_tbl._tbl.tblPr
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
    get_or_add_child(tblPr, "w:tblW").set(qn("w:w"), str(total_tw))
    get_or_add_child(tblPr, "w:tblW").set(qn("w:type"), "dxa")
    get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
    set_tbl_cell_margins(tblPr, 0, 0, 108, 108)
    tblGrid = new_tbl._tbl.tblGrid
    for gc in list(tblGrid): tblGrid.remove(gc)
    for w_cm in col_widths_cm:
        gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), str(int(round(w_cm * 566.929133858))))
        tblGrid.append(gc)

    for ri in range(half_rows):
        row = new_tbl.rows[ri]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        trH = OxmlElement("w:trHeight"); trH.set(qn("w:val"), "800"); trH.set(qn("w:hRule"), "atLeast")
        trPr.append(trH)
        tb = (12, "000000") if ri == 0 else "none"
        bb = (12, "000000") if ri == half_rows - 1 else "none"
        left_pair = entries[ri]
        right_pair = entries[ri + half_rows] if (ri + half_rows) < len(entries) else None
        for side_idx, pair in enumerate((left_pair, right_pair)):
            c_sym = row.cells[side_idx * 2]
            c_dsc = row.cells[side_idx * 2 + 1]
            c_sym.width = Cm(col_widths_cm[side_idx * 2]); c_sym.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            c_dsc.width = Cm(col_widths_cm[side_idx * 2 + 1]); c_dsc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            lb_sym = (4, "000000") if side_idx == 1 else "none"
            rb_dsc = (4, "000000") if side_idx == 0 else "none"
            set_cell_borders(c_sym, top=tb, bottom=bb, left=lb_sym, right="none")
            set_cell_borders(c_dsc, top=tb, bottom=bb, left="none", right=rb_dsc)
            p_sym = c_sym.paragraphs[0]; p_sym.style = "Normal"; p_sym.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_dsc = c_dsc.paragraphs[0]; p_dsc.style = "Normal"; p_dsc.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if pair is not None:
                _clone_cell_content_into(pair[0], p_sym, 12.0)
                p_dsc.add_run(pair[1])

    tbl_el.addprevious(new_tbl._tbl)
    tbl_el.getparent().remove(tbl_el)


def _restyle_data_three_line_table(tbl_el, target_mode):
    """Re-style a data three-line table to exact ZH (15.50 cm, 12/6/12) or EN (<=14.60 cm, 12/4/12) specs."""
    is_zh = target_mode in ("zh", "zh-thesis")
    mid_sz = 6 if is_zh else 4
    target_total_tw = int(round((15.50 if is_zh else 13.50) * 566.929133858))

    tblPr = tbl_el.find("w:tblPr", NS)
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tblPr)
    get_or_add_child(tblPr, "w:jc").set(qn("w:val"), "center")
    get_or_add_child(tblPr, "w:tblLayout").set(qn("w:type"), "fixed")
    set_tbl_cell_margins(tblPr, 0, 0, 108, 108)

    # Clear table-level borders (apply cleanly per cell)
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

    # Proportionally scale grid columns to target width
    gcols = tbl_el.findall("w:tblGrid/w:gridCol", NS)
    orig_ws = [int(gc.get(qn("w:w"), "2000")) for gc in gcols]
    orig_sum = sum(orig_ws) or 1
    new_ws = [int(round(w * target_total_tw / orig_sum)) for w in orig_ws]
    for gc, nw in zip(gcols, new_ws):
        gc.set(qn("w:w"), str(nw))
    get_or_add_child(tblPr, "w:tblW").set(qn("w:w"), str(sum(new_ws)))
    get_or_add_child(tblPr, "w:tblW").set(qn("w:type"), "dxa")

    trs = tbl_el.findall("w:tr", NS)
    last_ri = len(trs) - 1
    for ri, tr in enumerate(trs):
        trPr = get_or_add_child(tr, "w:trPr")
        # Remove fixed trHeight so grid-snap (EN) or 14 pt line (ZH) drives exact height!
        old_th = trPr.find(qn("w:trHeight"))
        if old_th is not None: trPr.remove(old_th)
        get_or_add_child(trPr, "w:cantSplit")
        if ri == 0:
            get_or_add_child(trPr, "w:tblHeader")
        tcs = tr.findall("w:tc", NS)
        # Detect if this interior row was a subheader row (had explicit top+bottom single border)
        is_subhdr = False
        if 0 < ri < last_ri and tcs:
            c0_b = tcs[0].find("w:tcPr/w:tcBorders/w:bottom", NS)
            if c0_b is not None and c0_b.get(qn("w:val")) == "single":
                is_subhdr = True
        for ci, tc in enumerate(tcs):
            tcPr = get_or_add_child(tc, "w:tcPr")
            if ci < len(new_ws):
                tcW = get_or_add_child(tcPr, "w:tcW")
                tcW.set(qn("w:w"), str(new_ws[ci])); tcW.set(qn("w:type"), "dxa")
            get_or_add_child(tcPr, "w:vAlign").set(qn("w:val"), "center")
            old_shd = tcPr.find(qn("w:shd"))
            if old_shd is not None: tcPr.remove(old_shd)
            tb = (12, "000000") if ri == 0 else ((mid_sz, "000000") if (ri == 1 or is_subhdr) else "none")
            bb = (mid_sz, "000000") if (ri == 0 or is_subhdr) else ((12, "000000") if ri == last_ri else "none")
            # Apply cell borders directly on tc element
            tcB = get_or_add_child(tcPr, "w:tcBorders")
            for side, spec in (("top", tb), ("bottom", bb), ("left", "none"), ("right", "none")):
                el = get_or_add_child(tcB, f"w:{side}")
                if spec == "none":
                    el.set(qn("w:val"), "none"); el.set(qn("w:sz"), "0"); el.set(qn("w:space"), "0"); el.set(qn("w:color"), "auto")
                else:
                    el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(spec[0])); el.set(qn("w:space"), "0"); el.set(qn("w:color"), spec[1])


# =============================================================================
# Top-Level Bidirectional Converter
# =============================================================================
def convert_docx(in_path, out_path, target_mode="en", header_left="论文/报告", update_via_wps=True):
    assert target_mode in ("en", "zh", "zh-thesis")
    doc = docx.Document(in_path)
    is_to_zh = target_mode in ("zh", "zh-thesis")

    # 1. Reconfigure settings.xml & canonical styles.xml for target mode
    configure_document_settings(doc, mode=target_mode)
    register_canonical_styles(doc, mode=target_mode)

    body = doc.element.body

    # 2. Strip all existing inline <w:pPr><w:sectPr> section breaks & redundant break-only empty paras
    for p_el in list(body.findall("w:p", NS)):
        sp = p_el.find("w:pPr/w:sectPr", NS)
        if sp is not None:
            sp.getparent().remove(sp)
            if _is_empty_para(p_el):
                body.remove(p_el)

    # 3. Convert tables in-place (symbol tables <-> 2-col grids; data 3-line tables)
    for tbl_el in list(body.findall("w:tbl", NS)):
        if not is_to_zh and _is_zh_symbol_table(tbl_el):
            _convert_zh_symbol_tbl_to_en(doc, tbl_el)
        elif is_to_zh and _is_en_grid_table(tbl_el):
            _convert_en_grid_tbl_to_zh(doc, tbl_el)
        else:
            _restyle_data_three_line_table(tbl_el, target_mode)

    # 4. Resize OMML equations & recolor cross-refs & normalize heading/caption run overrides
    _resize_all_omml(doc, 12.0 if is_to_zh else 10.5)
    _recolor_and_resize_cross_refs(doc, target_mode)
    _normalize_run_overrides_for_mode(doc, target_mode)
    _clamp_picture_widths(doc, 14.5 if is_to_zh else 14.0)

    # 5. Restructure section breaks, blank lines, and Reference heading mapping
    if not is_to_zh:
        # --- ZH -> EN ---
        # Single clean section with EN page setup & empty headers/footers
        sec0 = doc.sections[0]
        apply_page_setup(sec0, mode="en")
        clear_header_footer(sec0)

        # Map '参考文献' Heading 1 -> page break on prev para + AcadRefHeading
        # Insert 1 explicit blank Normal line before Heading 1 sections, table captions, and after figure captions & tables
        children = list(body)
        for idx, el in enumerate(children):
            if el.tag == qn("w:p"):
                st = _resolve_style_name(doc, el)
                txt = _para_text(el)
                if st == "Heading 1" and txt in ("参考文献", "Reference", "References"):
                    # Put page break before Reference and switch to AcadRefHeading
                    if idx > 0 and children[idx - 1].tag == qn("w:p"):
                        prev_p = children[idx - 1]
                        if not _has_page_break(prev_p):
                            r = OxmlElement("w:r")
                            br = OxmlElement("w:br"); br.set(qn("w:type"), "page")
                            r.append(br)
                            prev_p.append(r)
                    # Change style to AcadRefHeading
                    ref_sid = doc.styles["AcadRefHeading"].style_id
                    pPr = get_or_add_child(el, "w:pPr")
                    get_or_add_child(pPr, "w:pStyle").set(qn("w:val"), ref_sid)
                    # Update direct run size to 10.5 pt regular
                    for r in _xp(el, "./w:r"):
                        rpr = get_or_add_child(r, "w:rPr")
                        get_or_add_child(rpr, "w:sz").set(qn("w:val"), "21")
                        get_or_add_child(rpr, "w:szCs").set(qn("w:val"), "21")
                        get_or_add_child(rpr, "w:b").set(qn("w:val"), "0")
                        get_or_add_child(rpr, "w:bCs").set(qn("w:val"), "0")
                elif st in ("Heading 1", "AcadTblCaption") and idx > 0:
                    prev = el.getprevious()
                    if prev is not None and not (prev.tag == qn("w:p") and _is_empty_para(prev)):
                        el.addprevious(OxmlElement("w:p"))
                elif st == "AcadFigCaptionSub":
                    nxt = el.getnext()
                    if nxt is not None and not (nxt.tag == qn("w:p") and _is_empty_para(nxt)):
                        el.addnext(OxmlElement("w:p"))
            elif el.tag == qn("w:tbl"):
                nxt = el.getnext()
                if nxt is not None and nxt.tag != qn("w:sectPr") and not (nxt.tag == qn("w:p") and _is_empty_para(nxt)):
                    el.addnext(OxmlElement("w:p"))
    else:
        # --- EN -> ZH / ZH-Thesis ---
        # Strip explicit page breaks and standalone blank separator paragraphs
        # (EXCEPT the 1 blank line before Keywords/关键词 or between symbol/abbreviation sub-tables)
        for p_el in list(body.findall("w:p", NS)):
            _remove_page_breaks(p_el)
            if _is_empty_para(p_el):
                prev = p_el.getprevious()
                nxt = p_el.getnext()
                nxt_st = _resolve_style_name(doc, nxt) if (nxt is not None and nxt.tag == qn("w:p")) else ""
                nxt_txt = _para_text(nxt) if (nxt is not None and nxt.tag == qn("w:p")) else ""
                keep = (
                    nxt_st == "AcadKeywords"
                    or (prev is not None and prev.tag == qn("w:tbl") and nxt_txt in ("Abbreviations", "下标：", "英文缩写："))
                )
                if not keep:
                    body.remove(p_el)

        # Map AcadRefHeading ('Reference') -> Heading 1 (so STYLEREF 1 updates header!)
        # Also strip direct run-level rPr from all Heading 1-4 runs so TOC never inherits SimHei overrides.
        h1_sid = doc.styles["Heading 1"].style_id
        for p_el in body.findall("w:p", NS):
            st = _resolve_style_name(doc, p_el)
            txt = _para_text(p_el)
            if st == "AcadRefHeading":
                pPr = get_or_add_child(p_el, "w:pPr")
                get_or_add_child(pPr, "w:pStyle").set(qn("w:val"), h1_sid)
                st = "Heading 1"
            if st in ("Heading 1", "Heading 2", "Heading 3", "Heading 4"):
                for r in _xp(p_el, "./w:r"):
                    rpr = r.find(qn("w:rPr"))
                    if rpr is not None:
                        r.remove(rpr)

        # Identify section split points (start new WD_SECTION.NEW_PAGE before Nomenclature/主要符号说明 & each main Heading 1 chapter/Reference)
        split_points = []  # list of (p_el, is_front_matter_sec, fallback_title)
        seen_first_chapter = False
        for p_el in body.findall("w:p", NS):
            st = _resolve_style_name(doc, p_el)
            txt = _para_text(p_el)
            if txt in ("Nomenclature", "主要符号说明") and not seen_first_chapter:
                # Elevate Nomenclature label to Heading 1 if needed so STYLEREF 1 picks it up
                pPr = get_or_add_child(p_el, "w:pPr")
                get_or_add_child(pPr, "w:pStyle").set(qn("w:val"), h1_sid)
                split_points.append((p_el, True, txt))
            elif st == "Heading 1" and txt.replace(" ", "").replace("\u3000", "") not in ("摘要", "Abstract"):
                is_front = txt.replace(" ", "").replace("\u3000", "") in ("目录", "主要符号说明")
                if not is_front:
                    seen_first_chapter = True
                split_points.append((p_el, is_front, txt))

        # Create N valid sections via python-docx add_section(), then relocate break paragraphs cleanly!
        created_break_ps = []
        for _ in split_points:
            doc.add_section(WD_SECTION.NEW_PAGE)
            # The paragraph python-docx just appended to hold the previous section's sectPr is the last <w:p>
            all_ps = body.findall("w:p", NS)
            created_break_ps.append(all_ps[-1])

        for (target_p, _, _), brk_p in zip(split_points, created_break_ps):
            target_p.addprevious(brk_p)

        # Now configure all sections cleanly in exact order!
        secs = list(doc.sections)
        apply_page_setup(secs[0], mode=target_mode)
        set_zh_no_header_with_footer(secs[0], pg_fmt="upperRoman", pg_start=1)

        header_started = False
        arabic_started = False
        for idx, (sec, (_, is_front, title_fb)) in enumerate(zip(secs[1:], split_points), start=1):
            apply_page_setup(sec, mode=target_mode)
            want_arabic = not is_front
            restart_arabic = want_arabic and not arabic_started
            pg_fmt = "decimal" if want_arabic else "upperRoman"
            pg_start = 1 if restart_arabic else None
            if want_arabic:
                arabic_started = True
            if not header_started:
                set_zh_double_line_header(
                    sec, left_title=header_left, right_fallback=title_fb,
                    pg_fmt=pg_fmt, pg_start=pg_start, link_footer=not restart_arabic
                )
                header_started = True
            else:
                sec.header.is_linked_to_previous = True
                if restart_arabic:
                    sec.footer.is_linked_to_previous = False
                    for child in list(sec.footer._element):
                        sec.footer._element.remove(child)
                    fp = sec.footer.add_paragraph(style="Footer")
                    from paper_docx_builder import add_field_run
                    add_field_run(fp, "PAGE", display_text="1", size_pt=9.0)
                else:
                    sec.footer.is_linked_to_previous = True
                set_section_pg_num(sec, fmt=pg_fmt, start=pg_start)

        # Ensure English Abstract paragraph in ZH keeps 1.5-char indent, and standalone AcadTblCaption gets 6 pt after-space
        in_en_abs = False
        for p in doc.paragraphs:
            t = p.text.strip()
            if p.style.name == "Heading 1":
                in_en_abs = (t == "Abstract")
            elif in_en_abs and p.style.name == "AcadBody":
                set_first_line_indent_chars(p._p.get_or_add_pPr(), 1.5, 360)
            elif p.style.name == "AcadTblCaption":
                nxt = p._p.getnext()
                if not (nxt is not None and nxt.tag == qn("w:p") and _resolve_style_name(doc, nxt) == "AcadTblCaptionSub"):
                    sp = get_or_add_child(p._p.get_or_add_pPr(), "w:spacing")
                    sp.set(qn("w:after"), "120")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)

    if update_via_wps:
        try:
            import win32com.client as wc
            app = wc.DispatchEx("KWPS.Application")
            app.Visible = False
            app.DisplayAlerts = False
            try:
                d = app.Documents.Open(os.path.abspath(out_path))
                for toc in d.TablesOfContents:
                    toc.Update()
                d.Fields.Update()
                d.Save()
                d.Close(False)
            finally:
                app.Quit()
        except Exception as exc:
            print(f"WARN: WPS field update skipped ({exc})")

    print(f"CONVERTED_OK (-> {target_mode}): {out_path}")
    return out_path


def main():
    ap = argparse.ArgumentParser(description="Bidirectional ZH <-> EN paper & report Word format converter")
    ap.add_argument("--input", required=True, help="Source .docx path")
    ap.add_argument("--output", required=True, help="Target .docx path")
    ap.add_argument("--to", required=True, choices=["en", "zh", "zh-thesis"], help="Target format mode")
    ap.add_argument("--header-left", default="论文/报告", help="Left running header text (for ZH modes)")
    ap.add_argument("--no-wps-update", action="store_true", help="Skip WPS COM Fields.Update()")
    args = ap.parse_args()
    convert_docx(args.input, args.output, target_mode=args.to,
                 header_left=args.header_left, update_via_wps=not args.no_wps_update)


if __name__ == "__main__":
    main()
