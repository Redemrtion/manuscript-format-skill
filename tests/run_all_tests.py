#!/usr/bin/env python3
"""
Self-contained 5-Category End-to-End Test Suite for `manuscript-format-skill`.

Covers:
  Category 1: Generate from scratch (ZH & EN)
  Category 2: Rescue & reformat existing messy/flashy drafts (ZH & EN)
  Category 3: Chinese -> English (format conversion + full translated EN submission)
  Category 4: English -> Chinese (format conversion + full translated ZH report)
  Category 5: All 9 opt-in optional thesis modules (Cover ZH, Cover EN, Declaration & Authorization,
              Auto-TOC, List of Figures, List of Tables, Appendix, Acknowledgements, Achievements)

Usage:
  python tests/run_all_tests.py              # Full verification (XML + WPS COM on Windows)
  python tests/run_all_tests.py --skip-wps   # Cross-platform XML-only verification (Linux/macOS/CI)
"""

import argparse
import json
import os
import subprocess
import sys
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from PIL import Image, ImageDraw, ImageFont

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.dirname(TESTS_DIR)
SCRIPTS_DIR = os.path.join(REPO_ROOT, "scripts")


def _load_font(cands, sz):
    for p in cands:
        if os.path.exists(p):
            return ImageFont.truetype(p, sz)
    return ImageFont.load_default()


def _draw_dashed(draw, pa, pb, color, width, dash=14, gap=10):
    ax, ay = pa; bx, by = pb
    d = ((bx - ax) ** 2 + (by - ay) ** 2) ** 0.5
    if d <= 0:
        return
    dx, dy = (bx - ax) / d, (by - ay) / d
    pos = 0.0
    while pos < d:
        draw.line([(ax + dx * pos, ay + dy * pos),
                   (ax + dx * min(pos + dash, d), ay + dy * min(pos + dash, d))],
                  fill=color, width=width)
        pos += dash + gap


def _font_paths(is_zh):
    if is_zh:
        return [
            r"C:\Windows\Fonts\simsun.ttc",
            r"C:\Windows\Fonts\msyh.ttc",
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
            "/System/Library/Fonts/STHeiti Light.ttc",
        ]
    return [
        r"C:\Windows\Fonts\times.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        "/System/Library/Fonts/Times.ttc",
    ]


def draw_dual_line_chart(out_path, is_zh=True, messy=False, variant="orc"):
    """Draw a clean 300 DPI dual-axis chart (grayscale academic or messy colored for BEFORE inputs)."""
    S = 2
    W, H = 1860 * S, 1020 * S
    img = Image.new("RGB", (W, H), "#F4F8FF" if messy else "white")
    draw = ImageDraw.Draw(img)
    f_lbl = _load_font(_font_paths(is_zh), 33 * S)
    f_num = _load_font(_font_paths(False), 28 * S)
    f_val = _load_font(_font_paths(False), 24 * S)
    f_leg = _load_font(_font_paths(is_zh), 27 * S)

    x0, y0, x1, y1 = 235 * S, 95 * S, 1625 * S, 850 * S
    draw.rectangle([x0, y0, x1, y1], fill="white", outline="#2E74B5" if messy else "#111111", width=3 * S)

    if variant == "orc":
        xs = [90, 100, 110, 120, 130, 140]
        y1s = [9.4, 10.8, 12.1, 13.3, 14.2, 14.8]
        y2s = [42.5, 48.2, 53.6, 57.4, 58.1, 55.3]
        xr, y1r, y2r = (85.0, 145.0), (8.0, 16.0), (38.0, 62.0)
        xt = "蒸发温度 (°C)" if is_zh else "Evaporation temperature (°C)"
        y1t = "系统热效率 (%)" if is_zh else "Thermal efficiency (%)"
        y2t = "净输出功率 (kW)" if is_zh else "Net power output (kW)"
        fmt1, fmt2 = "{:.1f}%", "{:.1f}"
    elif variant == "battery":
        xs = [1, 2, 3, 4]
        y1s = [43.8, 39.6, 37.2, 35.1]
        y2s = [18.4, 7.6, 9.2, 12.8]
        xr, y1r, y2r = (0.4, 4.6), (30.0, 48.0), (0.0, 24.0)
        xt = "流道方案编号" if is_zh else "Channel configuration index"
        y1t = "最高温度 (°C)" if is_zh else "Max temperature (°C)"
        y2t = "流动压降 (kPa)" if is_zh else "Pressure drop (kPa)"
        fmt1, fmt2 = "{:.1f}°C", "{:.1f}kPa"
    else:  # pem
        xs = [0.2, 0.5, 1.0, 1.5, 2.0, 2.5]
        y1s = [1.54, 1.65, 1.79, 1.92, 2.05, 2.18]
        y2s = [96.1, 89.7, 82.7, 77.1, 72.2, 67.9]
        xr, y1r, y2r = (0.0, 2.7), (1.4, 2.4), (60.0, 100.0)
        xt = "电流密度 (A/cm²)" if is_zh else "Current density (A/cm²)"
        y1t = "单池电压 (V)" if is_zh else "Cell voltage (V)"
        y2t = "高热值效率 (%)" if is_zh else "HHV efficiency (%)"
        fmt1, fmt2 = "{:.2f}V", "{:.1f}%"

    def mx(v): return int(round(x0 + (v - xr[0]) / (xr[1] - xr[0]) * (x1 - x0)))
    def my1(v): return int(round(y1 - (v - y1r[0]) / (y1r[1] - y1r[0]) * (y1 - y0)))
    def my2(v): return int(round(y1 - (v - y2r[0]) / (y2r[1] - y2r[0]) * (y1 - y0)))

    for xv in xs:
        px = mx(xv)
        _draw_dashed(draw, (px, y0), (px, y1), "#D2D2D2", 2 * S, 8 * S, 10 * S)
        draw.line([(px, y1), (px, y1 - 12 * S)], fill="#111111", width=3 * S)
        s = str(xv)
        bb = draw.textbbox((0, 0), s, font=f_num)
        draw.text((px - (bb[2] - bb[0]) // 2, y1 + 14 * S), s, fill="#111111", font=f_num)

    c1 = "#C00000" if messy else "#111111"
    c2 = "#0070C0" if messy else "#555555"
    pts1 = [(mx(x), my1(y)) for x, y in zip(xs, y1s)]
    pts2 = [(mx(x), my2(y)) for x, y in zip(xs, y2s)]
    for i in range(len(pts1) - 1):
        draw.line([pts1[i], pts1[i + 1]], fill=c1, width=4 * S)
        _draw_dashed(draw, pts2[i], pts2[i + 1], c2, 4 * S, 18 * S, 12 * S)
    for (px, py), v in zip(pts1, y1s):
        draw.ellipse([px - 9 * S, py - 9 * S, px + 9 * S, py + 9 * S], fill=c1)
        s = fmt1.format(v)
        bb = draw.textbbox((0, 0), s, font=f_val)
        draw.text((px - (bb[2] - bb[0]) // 2, py + 14 * S), s, fill=c1, font=f_val)
    for (px, py), v in zip(pts2, y2s):
        draw.rectangle([px - 9 * S, py - 9 * S, px + 9 * S, py + 9 * S], fill="white", outline=c2, width=3 * S)
        s = fmt2.format(v)
        bb = draw.textbbox((0, 0), s, font=f_val)
        draw.text((px - (bb[2] - bb[0]) // 2, py - (bb[3] - bb[1]) - 16 * S), s, fill=c2, font=f_val)

    bb = draw.textbbox((0, 0), xt, font=f_lbl)
    draw.text(((x0 + x1) // 2 - (bb[2] - bb[0]) // 2, y1 + 72 * S), xt, fill="#111111", font=f_lbl)
    lx0, ly0, lx1, ly1 = x0 + 36 * S, y0 + 24 * S, x0 + 540 * S, y0 + 144 * S
    draw.rectangle([lx0, ly0, lx1, ly1], fill="white", outline="#666666", width=2 * S)
    draw.line([(lx0 + 20 * S, ly0 + 36 * S), (lx0 + 96 * S, ly0 + 36 * S)], fill=c1, width=4 * S)
    draw.text((lx0 + 112 * S, ly0 + 20 * S), y1t, fill="#111111", font=f_leg)
    _draw_dashed(draw, (lx0 + 20 * S, ly0 + 92 * S), (lx0 + 96 * S, ly0 + 92 * S), c2, 4 * S, 14 * S, 10 * S)
    draw.text((lx0 + 112 * S, ly0 + 76 * S), y2t, fill="#111111", font=f_leg)

    img.resize((1860, 1020), Image.Resampling.LANCZOS).save(out_path, dpi=(300, 300))


def create_messy_draft(out_docx, fig_path, is_zh=True):
    """Create a realistic flashy/broken Word draft (BEFORE) to test violation detection & rescue."""
    doc = docx.Document()
    for sec in doc.sections:
        sec.top_margin = Cm(1.9); sec.bottom_margin = Cm(1.9)
        sec.left_margin = Cm(2.0); sec.right_margin = Cm(2.0)

    pt = doc.add_paragraph()
    pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = pt.add_run("锂离子电池模组液冷板热管理仿真对比草稿" if is_zh else "PEM Water Electrolyzer Polarization Draft")
    r.bold = True; r.font.size = Pt(18); r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    box = doc.add_table(rows=1, cols=1)
    cell = box.cell(0, 0)
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="D9E2F3"/>'))
    cell.paragraphs[0].add_run("【花哨底纹摘要框】" if is_zh else "Flashy Shaded Highlight Box")

    pb = doc.add_paragraph("产热功率 " if is_zh else "Cell voltage ")
    ri = pb.add_run("Q_gen" if is_zh else "V_cell"); ri.italic = True  # Intentional violation!
    pb.add_run(" 与 CO2 / H2O 混合工质测试。" if is_zh else " splits H2O into H2 and O2.")

    pimg = doc.add_paragraph(); pimg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pimg.add_run().add_picture(fig_path, width=Cm(13.0))

    rows = (
        [["单蛇形", "43.8", "6.4", "18.4", "0.0442", "1.47"],
         ["双并行", "39.6", "4.9", "7.6", "0.0329", "0.61"],
         ["折返并行", "37.2", "3.6", "9.2", "0.0265", "0.74"],
         ["梯度微通道", "35.1", "2.8", "12.8", "0.0209", "1.02"]]
        if is_zh else
        [["0.2", "1.54", "0.024", "96.1", "0.19"],
         ["0.5", "1.65", "0.060", "89.7", "0.47"],
         ["1.0", "1.79", "0.120", "82.7", "0.94"],
         ["1.5", "1.92", "0.180", "77.1", "1.41"],
         ["2.0", "2.05", "0.240", "72.2", "1.88"],
         ["2.5", "2.18", "0.300", "67.9", "2.35"]]
    )
    tbl = doc.add_table(rows=1 + len(rows), cols=len(rows[0]))
    tbl.style = "Table Grid"
    for ci in range(len(rows[0])):
        c = tbl.cell(0, ci)
        c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="4472C4"/>'))
        r0 = c.paragraphs[0].add_run(f"Col{ci+1}"); r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for ri_idx, rd in enumerate(rows, 1):
        for ci, val in enumerate(rd):
            c = tbl.cell(ri_idx, ci)
            if ri_idx % 2 == 0:
                c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="EDF2F8"/>'))
            c.paragraphs[0].add_run(val)
    doc.save(out_docx)
    return rows


def build_specs(fig_dir, bat_rows, pem_rows):
    fig_orc_zh = os.path.join(fig_dir, "orc_zh.png")
    fig_orc_en = os.path.join(fig_dir, "orc_en.png")
    fig_bat_zh = os.path.join(fig_dir, "bat_zh.png")
    fig_bat_en = os.path.join(fig_dir, "bat_en.png")
    fig_pem_zh = os.path.join(fig_dir, "pem_zh.png")
    fig_pem_en = os.path.join(fig_dir, "pem_en.png")

    orc_zh = {
        "title": "中低温余热回收有机朗肯循环\n热力学特性与工况优化分析",
        "abstract_zh": [["针对工业中低温余热利用问题，建立有机朗肯循环模型，研究蒸发温度 ", ["VAR", "T", "evap"], " 对热效率 ", ["VAR", "η", "th"], " 与净输出功率 ", ["VAR", "W", "net"], " 的影响，相比 H", ["2", "_"], "O 蒸汽循环有效降低 CO", ["2", "_"], " 间接排放。"]],
        "keywords_zh": ["余热回收", "有机朗肯循环", "热力学分析", "工况优化"],
        "abstract_en": [["A thermodynamic model of an organic Rankine cycle is established to evaluate the effect of ", ["VAR", "T", "evap"], " on ", ["VAR", "η", "th"], " and ", ["VAR", "W", "net"], " relative to conventional H", ["2", "_"], "O steam cycles."]],
        "keywords_en": ["Waste heat recovery", "Organic Rankine cycle", "Thermodynamic analysis", "Optimization"],
        "symbols_zh": {
            "symbols": [["m", "kg/s", "工质质量流量", "h", "kJ/kg", "工质比焓"], [["W", "net"], "kW", "净输出功率", ["Q", "evap"], "kW", "蒸发吸热功率"]],
            "subscripts": [["evap", "蒸发过程", "net", "净输出量"]],
            "abbreviations": [["ORC", "有机朗肯循环", "WHR", "余热回收"]]
        },
        "chapters": [
            {"num": "第\u00a01\u00a0章", "title": "绪论", "bookmark": "_RefCh1", "blocks": [
                {"type": "heading", "level": 2, "num": "1.1", "title": "研究背景", "bookmark": "_RefSec1_1"},
                {"type": "body", "segments": ["中低温余热回收对工业节能降碳具有重要意义", ["[1]", "^"], "，详细建模见", ["SECREF", "_RefCh2", "第\u00a02\u00a0章", "", ""], "。"]}
            ]},
            {"num": "第\u00a02\u00a0章", "title": "热力学建模与性能分析", "bookmark": "_RefCh2", "blocks": [
                {"type": "heading", "level": 2, "num": "2.1", "title": "热效率模型", "bookmark": "_RefSec2_1"},
                {"type": "body", "segments": ["系统热效率 ", ["VAR", "η", "th"], " 定义如式（2.1）所示："]},
                {"type": "equation", "tex": r"\eta_{\mathrm{th}} = \frac{W_{\mathrm{net}}}{Q_{\mathrm{evap}}} \times 100\%", "num": "2.1"},
                {"type": "body_noindent", "segments": ["式中：", ["VAR", "W", "net"], " 为净输出功率（kW）；", ["VAR", "Q", "evap"], " 为吸热功率（kW）。"]},
                {"type": "body", "segments": ["特性曲线与汇总数据见", ["REF", "_RefFig2_1", "图2-1"], "与", ["REF", "_RefTbl2_1", "表2-1"], "。"]},
                {"type": "figure", "path": fig_orc_zh, "caption_zh": "蒸发温度对热效率与净输出功率的影响", "caption_en": "Effect of evaporation temperature on efficiency and net power", "chapter": 2, "seq": 1, "bookmark": "_RefFig2_1", "width_cm": 13.5},
                {"type": "table", "caption_zh": "典型工况热力学性能汇总", "caption_en": "Thermodynamic metrics across operating conditions", "chapter": 2, "seq": 1, "bookmark": "_RefTbl2_1",
                 "headers": ["工况", [["VAR", "T", "evap"], " (°C)"], [["VAR", "W", "net"], " (kW)"], [["VAR", "η", "th"], " (%)"]],
                 "rows": [["Case 1", "90", "42.5", "9.4"], ["Case 2", "110", "53.6", "12.1"], ["Case 3", "130", "58.1", "14.2"]],
                 "col_widths_cm": [3.5, 4.0, 4.0, 4.0]}
            ]}
        ],
        "references": ["[1]\tAuthor A, Author B. Thermodynamic analysis of organic Rankine cycles[J]. Journal of Thermal Systems, 2025, 18(2): 45-58."]
    }

    orc_en = {
        "title": "Thermodynamic Analysis and Optimization of a Waste Heat Recovery Organic Rankine Cycle",
        "authors": ["Author A", ["1", "^"], ", Author B", ["1", "^"]],
        "affiliations": [[["1", "^9"], " Department of Thermal Engineering, Institution A, City 000000, Country"]],
        "abstract_en": [["A steady-state model of a subcritical ORC is formulated to investigate the coupled effect of ", ["VAR", "T", "evap"], " on ", ["VAR", "η", "th"], " and ", ["VAR", "W", "net"], " relative to conventional H", ["2", "_"], "O steam cycles and indirect CO", ["2", "_"], " emissions."]],
        "keywords_en": ["Waste heat recovery", "Organic Rankine cycle", "Thermodynamic analysis", "Optimization"],
        "nomenclature": [[["T", "evap"], "evaporation temperature, °C"], [["W", "net"], "net power output, kW"], [["Q", "evap"], "evaporator heat input, kW"], [["η", "th"], "thermal efficiency, %"]],
        "abbreviations": [["ORC", "organic Rankine cycle"], ["WHR", "waste heat recovery"]],
        "chapters": [
            {"num": "1", "title": "Introduction", "bookmark": "_RefSec1", "blocks": [
                {"type": "body", "segments": ["Low-grade industrial waste heat recovery improves efficiency and lowers indirect CO", ["2", "_"], " emissions", ["[1]", "^"], ". Governing equations and results are given in ", ["SECREF", "_RefSec2", "2"], "."]}
            ]},
            {"num": "2", "title": "Modeling and performance analysis", "bookmark": "_RefSec2", "blocks": [
                {"type": "body", "segments": ["Thermal efficiency (", ["VAR", "η", "th"], ") is defined by Eq. (1):"]},
                {"type": "equation", "tex": r"\eta_{\mathrm{th}} = \frac{W_{\mathrm{net}}}{Q_{\mathrm{evap}}} \times 100\%", "num": "1"},
                {"type": "body", "segments": ["Parametric curves and metrics are shown in ", ["REF", "_RefFig1", "Figure 1"], " and ", ["REF", "_RefTbl1", "Table 1"], "."]},
                {"type": "figure", "path": fig_orc_en, "caption_en": "Effect of evaporation temperature on ORC efficiency and net power output", "chapter": 2, "seq": 1, "bookmark": "_RefFig1", "width_cm": 13.5},
                {"type": "table", "caption_en": "Thermodynamic performance summary across operating conditions", "chapter": 2, "seq": 1, "bookmark": "_RefTbl1",
                 "headers": ["Case", [["VAR", "T", "evap"], " (°C)"], [["VAR", "W", "net"], " (kW)"], [["VAR", "η", "th"], " (%)"]],
                 "rows": [["Case 1", "90", "42.5", "9.4"], ["Case 2", "110", "53.6", "12.1"], ["Case 3", "130", "58.1", "14.2"]],
                 "col_widths_cm": [3.0, 3.25, 3.25, 3.25]}
            ]}
        ],
        "acknowledge": "The authors thank the anonymous reviewers for their helpful suggestions.",
        "references": ["[1]\tAuthor A, Author B. Thermodynamic analysis of organic Rankine cycles. Journal of Thermal Systems 2025;18(2):45–58."]
    }

    bat_zh = {
        "title": "锂离子电池模组液冷板热管理仿真\n与流道结构对比分析报告",
        "abstract_zh": [["基于 50% 乙二醇–水（H", ["2", "_"], "O）冷却液对 4 种液冷板流道开展流固耦合仿真，对比模组最高温度 ", ["VAR", "T", "max"], "、最大温差 ", ["TEX", r"\Delta T_{\mathrm{max}}"], "、流道压降 ", ["TEX", r"\Delta p"], " 与等效热阻 ", ["VAR", "R", "th"], "。"]],
        "keywords_zh": ["锂离子电池", "液冷板", "流道结构", "热阻分析"],
        "abstract_en": [["Four liquid cooling plate channels are compared under 2C fast charging for ", ["VAR", "T", "max"], ", ", ["TEX", r"\Delta T_{\mathrm{max}}"], ", ", ["TEX", r"\Delta p"], ", and ", ["VAR", "R", "th"], "."]],
        "keywords_en": ["Lithium-ion battery", "Liquid cooling plate", "Channel design", "Thermal resistance"],
        "symbols_zh": {
            "symbols": [[["T", "max"], "°C", "模组最高温度", ["R", "th"], "K/W", "等效热阻"], [["Q", "gen"], "W", "模组总产热功率", "p", "kPa", "冷却液压力"]],
            "subscripts": [["max", "最大值", "th", "热学等效"]],
            "abbreviations": [["BTMS", "电池热管理系统", "CHT", "流固耦合传热"]]
        },
        "chapters": [
            {"num": "第\u00a01\u00a0章", "title": "项目背景与边界条件", "bookmark": "_RefCh1", "blocks": [
                {"type": "heading", "level": 2, "num": "1.1", "title": "散热需求与边界设置", "bookmark": "_RefSec1_1"},
                {"type": "body", "segments": ["快充工况下 LiFePO", ["4", "_"], " 模组产热 ", ["VAR", "Q", "gen"], " 激增，易诱发 CO", ["2", "_"], " 析出", ["[1]", "^"], "，模型与结果见", ["SECREF", "_RefCh2", "第\u00a02\u00a0章", "", ""], "。"]}
            ]},
            {"num": "第\u00a02\u00a0章", "title": "热工水力模型与对比结果", "bookmark": "_RefCh2", "blocks": [
                {"type": "heading", "level": 2, "num": "2.1", "title": "等效热阻与压降模型", "bookmark": "_RefSec2_1"},
                {"type": "equation", "tex": r"R_{\mathrm{th}} = \frac{T_{\mathrm{max}} - T_{\mathrm{in}}}{Q_{\mathrm{gen}}}", "num": "2.1"},
                {"type": "equation", "tex": r"\Delta p = f \frac{L}{D_{\mathrm{h}}} \frac{\rho v^2}{2}", "num": "2.2"},
                {"type": "heading", "level": 2, "num": "2.2", "title": "四种流道结构对比", "bookmark": "_RefSec2_2"},
                {"type": "body", "segments": ["四种流道性能对比见", ["REF", "_RefFig2_1", "图2-1"], "和", ["REF", "_RefTbl2_1", "表2-1"], "。"]},
                {"type": "figure", "path": fig_bat_zh, "caption_zh": "不同液冷板流道结构的最高温度与压降对比", "caption_en": "Comparison of max temperature and pressure drop across channels", "chapter": 2, "seq": 1, "bookmark": "_RefFig2_1", "width_cm": 13.5},
                {"type": "table", "caption_zh": "四种液冷板流道结构热工水力性能对比", "caption_en": "Thermal-hydraulic performance comparison of four channel designs", "chapter": 2, "seq": 1, "bookmark": "_RefTbl2_1",
                 "headers": ["流道方案", [["VAR", "T", "max"], " (°C)"], [["TEX", r"\Delta T_{\mathrm{max}}"], " (°C)"], [["TEX", r"\Delta p"], " (kPa)"], [["VAR", "R", "th"], " (K/W)"], "泵耗功率 (W)"],
                 "rows": bat_rows, "col_widths_cm": [2.5, 2.4, 2.6, 2.4, 2.6, 3.0]}
            ]}
        ],
        "references": ["[1]\tAuthor A, Author B. Conjugate heat transfer optimization of battery cold plates[J]. Journal of Power Thermal Management, 2025, 15(4): 210-224."]
    }

    name_map = {"单蛇形": "Serpentine", "双并行": "Dual-Parallel", "折返并行": "U-Parallel", "梯度微通道": "Graded-Micro"}
    bat_en = {
        "title": "Thermal-Hydraulic Performance Comparison of Liquid Cooling Plate Channels for a Lithium-Ion Battery Module",
        "authors": ["Author A", ["1", "^"], ", Author B", ["1", "^"]],
        "affiliations": [[["1", "^9"], " Department of Thermal Engineering, Institution A, City 000000, Country"]],
        "abstract_en": [["Four cold plate channel designs using a 50% glycol–H", ["2", "_"], "O coolant are compared for ", ["VAR", "T", "max"], ", ", ["TEX", r"\Delta T_{\mathrm{max}}"], ", ", ["TEX", r"\Delta p"], ", and ", ["VAR", "R", "th"], "."]],
        "keywords_en": ["Lithium-ion battery", "Liquid cooling plate", "Flow channel", "Thermal resistance"],
        "nomenclature": [[["T", "max"], "maximum module temperature, °C"], [["R", "th"], "equivalent thermal resistance, K/W"], [["Q", "gen"], "total heat generation rate, W"], ["p", "coolant pressure, kPa"]],
        "abbreviations": [["BTMS", "battery thermal management system"], ["CHT", "conjugate heat transfer"]],
        "chapters": [
            {"num": "1", "title": "Thermal-hydraulic model and results", "bookmark": "_RefSec1", "blocks": [
                {"type": "body", "segments": ["Equivalent thermal resistance (", ["VAR", "R", "th"], ") is given by Eq. (1), and results are shown in ", ["REF", "_RefFig1", "Figure 1"], " and ", ["REF", "_RefTbl1", "Table 1"], "."]},
                {"type": "equation", "tex": r"R_{\mathrm{th}} = \frac{T_{\mathrm{max}} - T_{\mathrm{in}}}{Q_{\mathrm{gen}}}", "num": "1"},
                {"type": "figure", "path": fig_bat_en, "caption_en": "Comparison of maximum temperature and pressure drop across four channels", "chapter": 1, "seq": 1, "bookmark": "_RefFig1", "width_cm": 13.5},
                {"type": "table", "caption_en": "Simulated thermal-hydraulic metrics for four channel designs", "chapter": 1, "seq": 1, "bookmark": "_RefTbl1",
                 "headers": ["Channel", [["VAR", "T", "max"], " (°C)"], [["TEX", r"\Delta T_{\mathrm{max}}"], " (°C)"], [["TEX", r"\Delta p"], " (kPa)"], [["VAR", "R", "th"], " (K/W)"], "Pump (W)"],
                 "rows": [[name_map.get(r[0], r[0])] + r[1:] for r in bat_rows], "col_widths_cm": [2.6, 1.95, 2.15, 1.95, 2.0, 2.1]}
            ]}
        ],
        "acknowledge": "The authors thank the thermal simulation group for boundary data support.",
        "references": ["[1]\tAuthor A, Author B. Conjugate heat transfer optimization of battery cold plates. Journal of Power Thermal Management 2025;15(4):210–24."]
    }

    pem_en = {
        "title": "Electrochemical Polarization and Efficiency Analysis of a PEM Water Electrolyzer",
        "authors": ["Author A", ["1", "^"], ", Author B", ["1", "^"]],
        "affiliations": [[["1", "^9"], " Hydrogen Energy Laboratory, Institution A, City 000000, Country"]],
        "abstract_en": [["A PEM water electrolyzer splits liquid H", ["2", "_"], "O into H", ["2", "_"], " and O", ["2", "_"], ". Across 0.2–2.5 A/cm², ", ["VAR", "V", "cell"], " increases from 1.54 V to 2.18 V while ", ["VAR", "η", "HHV"], " decreases from 96.1% to 67.9%."]],
        "keywords_en": ["Water electrolysis", "PEM", "Polarization curve", "Efficiency"],
        "nomenclature": [[["V", "cell"], "cell voltage, V"], [["V", "tn"], "thermoneutral voltage, V"], ["j", "current density, A/cm²"], [["η", "HHV"], "HHV efficiency, %"]],
        "abbreviations": [["PEMWE", "proton exchange membrane water electrolyzer"], ["HHV", "higher heating value"]],
        "chapters": [
            {"num": "1", "title": "Polarization model and operating metrics", "bookmark": "_RefSec1", "blocks": [
                {"type": "body", "segments": ["HHV efficiency (", ["VAR", "η", "HHV"], ") is defined by Eq. (1); polarization results are shown in ", ["REF", "_RefFig1", "Figure 1"], " and ", ["REF", "_RefTbl1", "Table 1"], "."]},
                {"type": "equation", "tex": r"\eta_{\mathrm{HHV}} = \frac{V_{\mathrm{tn}}}{V_{\mathrm{cell}}} \times 100\%", "num": "1"},
                {"type": "figure", "path": fig_pem_en, "caption_en": "Polarization voltage and HHV efficiency versus current density", "chapter": 1, "seq": 1, "bookmark": "_RefFig1", "width_cm": 13.5},
                {"type": "table", "caption_en": "PEM water electrolyzer operating metrics across six current densities", "chapter": 1, "seq": 1, "bookmark": "_RefTbl1",
                 "headers": [[["VAR", "j", None], " (A/cm²)"], [["VAR", "V", "cell"], " (V)"], [["TEX", r"j R_{\mathrm{ohm}}"], " (V)"], [["VAR", "η", "HHV"], " (%)"], ["H", ["2", "_"], " rate (g/h)"]],
                 "rows": pem_rows, "col_widths_cm": [2.5, 2.4, 2.7, 2.55, 2.6]}
            ]}
        ],
        "acknowledge": "The authors thank the electrochemical testing team for dataset verification.",
        "references": ["[1]\tAuthor A, Author B. Polarization modeling in PEM water electrolyzers. Journal of Hydrogen Engineering 2024;19(2):84–96."]
    }

    pem_zh = {
        "title": "质子交换膜水电解槽极化特性\n与过电位效率分析报告",
        "abstract_zh": [["质子交换膜电解槽将 H", ["2", "_"], "O 分解为 H", ["2", "_"], " 与 O", ["2", "_"], "；随电流密度 ", ["VAR", "j", None], " 由 0.2 升至 2.5 A/cm²，", ["VAR", "V", "cell"], " 由 1.54 V 升至 2.18 V，", ["VAR", "η", "HHV"], " 由 96.1% 降至 67.9%。"]],
        "keywords_zh": ["质子交换膜电解水", "极化曲线", "制氢效率"],
        "abstract_en": pem_en["abstract_en"],
        "keywords_en": pem_en["keywords_en"],
        "symbols_zh": {
            "symbols": [[["V", "cell"], "V", "单池电压", "j", "A/cm²", "电流密度"]],
            "subscripts": [["HHV", "高热值基准", "ohm", "欧姆损耗"]],
            "abbreviations": [["PEMWE", "质子交换膜电解槽", "HHV", "高热值"]]
        },
        "chapters": [
            {"num": "第\u00a01\u00a0章", "title": "极化模型与多工况对比", "bookmark": "_RefCh1", "blocks": [
                {"type": "body", "segments": ["高热值制氢效率 ", ["VAR", "η", "HHV"], " 如式（1.1）所示，特性曲线与数据汇总见", ["REF", "_RefFig1_1", "图1-1"], "与", ["REF", "_RefTbl1_1", "表1-1"], "。"]},
                {"type": "equation", "tex": r"\eta_{\mathrm{HHV}} = \frac{V_{\mathrm{tn}}}{V_{\mathrm{cell}}} \times 100\%", "num": "1.1"},
                {"type": "figure", "path": fig_pem_zh, "caption_zh": "不同电流密度下电解槽单池电压与高热值效率曲线", "caption_en": "Cell voltage and HHV efficiency versus current density", "chapter": 1, "seq": 1, "bookmark": "_RefFig1_1", "width_cm": 13.5},
                {"type": "table", "caption_zh": "质子交换膜电解槽六组典型工况性能汇总", "caption_en": "Operating metrics of the PEM water electrolyzer", "chapter": 1, "seq": 1, "bookmark": "_RefTbl1_1",
                 "headers": [[["VAR", "j", None], " (A/cm²)"], [["VAR", "V", "cell"], " (V)"], [["TEX", r"j R_{\mathrm{ohm}}"], " (V)"], [["VAR", "η", "HHV"], " (%)"], "产氢速率 (g/h)"],
                 "rows": pem_rows, "col_widths_cm": [3.0, 2.9, 3.3, 3.1, 3.2]}
            ]}
        ],
        "references": ["[1]\tAuthor A, Author B. Polarization modeling in PEM water electrolyzers[J]. Journal of Hydrogen Engineering, 2024, 19(2): 84-96."]
    }

    # Category 5: Full 9 opt-in optional thesis modules
    full_opt = json.loads(json.dumps(bat_zh))
    full_opt["cover_zh"] = {
        "degree_banner": "示范大学博士学位论文",
        "title": "锂离子电池模组液冷板热管理仿真与流道结构对比研究",
        "fields": [
            ["姓　　名", "作者甲"], ["学　　号", "202600000001"], ["导　　师", "导师乙 教授"],
            ["院　　系", "动力与能源工程学院"], ["学科/专业", "动力工程及工程热物理"], ["申请学位", "工学博士"]
        ],
        "date": "2026 年 12 月"
    }
    full_opt["cover_en"] = {
        "degree_lines": ["A Dissertation Submitted to", "Demo University for the Degree of Doctor"],
        "title": "CONJUGATE HEAT TRANSFER SIMULATION AND FLOW-CHANNEL OPTIMIZATION OF LIQUID COOLING PLATES",
        "author": "Author A", "supervisor": "Prof. Supervisor B",
        "bottom_lines": ["School of Power and Energy Engineering", "Demo University", "City, Country", "December 2026"]
    }
    full_opt["declaration"] = {"institution": "示范大学"}
    full_opt["include_toc"] = True
    full_opt["list_of_figures"] = True
    full_opt["list_of_tables"] = True
    full_opt["chapters"][1]["blocks"].extend([
        {"type": "heading", "level": 3, "num": "2.2.1", "title": "辅助电化学热负载校核", "bookmark": "_RefSec2_2_1"},
        {"type": "figure", "path": fig_pem_zh, "caption_zh": "辅助电解水负载工况下电压与效率校核曲线", "caption_en": "Auxiliary electrolysis verification curves", "chapter": 2, "seq": 2, "bookmark": "_RefFig2_2", "width_cm": 13.5},
        {"type": "table", "caption_zh": "三维流固耦合仿真网格无关性验证汇总", "caption_en": "Grid independence verification results", "chapter": 2, "seq": 2, "bookmark": "_RefTbl2_2",
         "headers": ["网格方案", "网格总数 (万)", [["VAR", "T", "max"], " (°C)"], [["TEX", r"\Delta p"], " (kPa)"]],
         "rows": [["Mesh 1", "82", "35.84", "13.42"], ["Mesh 2", "185", "35.15", "12.86"], ["Mesh 3", "340", "35.10", "12.80"]],
         "col_widths_cm": [3.8, 3.9, 3.9, 3.9]}
    ])
    full_opt["appendices"] = [{
        "num": "附录\u00a0A", "title": "数值计算环境与求解器配置", "bookmark": "_RefAppA",
        "blocks": [
            {"type": "heading", "level": 2, "num": "A.1", "title": "硬件计算平台配置", "bookmark": "_RefAppA_1"},
            {"type": "body", "segments": ["采用双精度压力基求解器，能量残差收敛阈值设为 10", ["-7", "^"], "。"]},
            {"type": "heading", "level": 2, "num": "A.2", "title": "湍流模型设置", "bookmark": "_RefAppA_2"},
            {"type": "body", "segments": ["采用 SST ", ["VAR", "k", None], "–", ["VAR", "ω", None], " 模型并保证 ", ["TEX", r"y^+ < 1"], "。"]}
        ]
    }]
    full_opt["acknowledge"] = "感谢导师与研究团队成员在模型构建、仿真校核及文档审阅过程中的悉心指导与宝贵建议。"
    full_opt["achievements"] = {
        "title": "学术论文和科研成果目录",
        "groups": [
            {"category": "学术论文", "items": ["Author A, Author B. Conjugate heat transfer optimization of battery cold plates[J]. Journal of Power Thermal Management, 2025, 16(2): 105-119."]},
            {"category": "专利", "items": ["作者甲, 导师乙. 一种面向高倍率快充电池模组的梯度微通道液冷板结构[P]. 专利申请号: 202610000001.X."]},
            {"category": "科研项目", "items": ["高效动力电池热管理与多物理场耦合仿真技术研究（示例项目编号: DEMO-2025-01），主要参与人。"]}
        ]
    }
    return {
        "orc_zh": orc_zh, "orc_en": orc_en, "bat_zh": bat_zh,
        "bat_en": bat_en, "pem_en": pem_en, "pem_zh": pem_zh, "full_opt": full_opt
    }


def _run(cmd, allow_fail=False):
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.stdout:
        print(res.stdout.rstrip())
    if res.stderr:
        print(res.stderr.rstrip(), file=sys.stderr)
    if res.returncode != 0 and not allow_fail:
        raise RuntimeError(f"Command failed ({res.returncode}): {' '.join(cmd)}")
    return res.returncode


def main():
    ap = argparse.ArgumentParser(description="Run all 5 end-to-end test categories for manuscript-format-skill")
    ap.add_argument("--out-dir", default=os.path.join(TESTS_DIR, "output"), help="Output directory for generated test files")
    ap.add_argument("--skip-wps", action="store_true", help="XML-only verification (cross-platform without WPS/Word COM)")
    args = ap.parse_args()

    out_dir = os.path.abspath(args.out_dir)
    tmp_dir = os.path.join(out_dir, "_tmp_assets")
    os.makedirs(tmp_dir, exist_ok=True)

    py = sys.executable
    builder = os.path.join(SCRIPTS_DIR, "paper_docx_builder.py")
    converter = os.path.join(SCRIPTS_DIR, "convert_zh_en.py")
    verifier = os.path.join(SCRIPTS_DIR, "verify_docx.py")
    v_flags = ["--skip-wps"] if args.skip_wps else ["--update-fields"]
    c_flags = ["--no-wps-update"] if args.skip_wps else []

    # Generate all 300 DPI test figures
    draw_dual_line_chart(os.path.join(tmp_dir, "orc_zh.png"), is_zh=True, messy=False, variant="orc")
    draw_dual_line_chart(os.path.join(tmp_dir, "orc_en.png"), is_zh=False, messy=False, variant="orc")
    draw_dual_line_chart(os.path.join(tmp_dir, "bat_messy_zh.png"), is_zh=True, messy=True, variant="battery")
    draw_dual_line_chart(os.path.join(tmp_dir, "bat_zh.png"), is_zh=True, messy=False, variant="battery")
    draw_dual_line_chart(os.path.join(tmp_dir, "bat_en.png"), is_zh=False, messy=False, variant="battery")
    draw_dual_line_chart(os.path.join(tmp_dir, "pem_messy_en.png"), is_zh=False, messy=True, variant="pem")
    draw_dual_line_chart(os.path.join(tmp_dir, "pem_zh.png"), is_zh=True, messy=False, variant="pem")
    draw_dual_line_chart(os.path.join(tmp_dir, "pem_en.png"), is_zh=False, messy=False, variant="pem")

    messy_zh = os.path.join(out_dir, "02a_input_messy_zh.docx")
    messy_en = os.path.join(out_dir, "02b_input_messy_en.docx")
    bat_rows = create_messy_draft(messy_zh, os.path.join(tmp_dir, "bat_messy_zh.png"), is_zh=True)
    pem_rows = create_messy_draft(messy_en, os.path.join(tmp_dir, "pem_messy_en.png"), is_zh=False)

    specs = build_specs(tmp_dir, bat_rows, pem_rows)
    spec_paths = {}
    for k, obj in specs.items():
        p = os.path.join(tmp_dir, f"spec_{k}.json")
        with open(p, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=2)
        spec_paths[k] = p

    print("\n=== [1/5] From-Scratch Generation (ZH & EN) ===")
    c1_zh = os.path.join(out_dir, "01a_from_scratch_zh.docx")
    c1_en = os.path.join(out_dir, "01b_from_scratch_en.docx")
    _run([py, builder, "--mode", "zh", "--input", spec_paths["orc_zh"], "--output", c1_zh])
    _run([py, verifier, "--input", c1_zh, "--mode", "zh"] + v_flags)
    _run([py, builder, "--mode", "en", "--input", spec_paths["orc_en"], "--output", c1_en])
    _run([py, verifier, "--input", c1_en, "--mode", "en"] + v_flags)

    print("\n=== [2/5] Existing Messy Draft Rescue (ZH & EN) ===")
    rc_zh = _run([py, verifier, "--input", messy_zh, "--mode", "zh", "--skip-wps"], allow_fail=True)
    rc_en = _run([py, verifier, "--input", messy_en, "--mode", "en", "--skip-wps"], allow_fail=True)
    assert rc_zh != 0 and rc_en != 0, "Messy drafts should fail verification!"
    c2_zh = os.path.join(out_dir, "02a_rescued_zh.docx")
    c2_en = os.path.join(out_dir, "02b_rescued_en.docx")
    _run([py, builder, "--mode", "zh", "--input", spec_paths["bat_zh"], "--output", c2_zh])
    _run([py, verifier, "--input", c2_zh, "--mode", "zh"] + v_flags)
    _run([py, builder, "--mode", "en", "--input", spec_paths["pem_en"], "--output", c2_en])
    _run([py, verifier, "--input", c2_en, "--mode", "en"] + v_flags)

    print("\n=== [3/5] Chinese -> English (Format Conversion + Full Translation) ===")
    c3_fmt = os.path.join(out_dir, "03a_zh_to_en_format.docx")
    c3_full = os.path.join(out_dir, "03b_zh_to_en_translated.docx")
    _run([py, converter, "--input", c1_zh, "--output", c3_fmt, "--to", "en"] + c_flags)
    _run([py, verifier, "--input", c3_fmt, "--mode", "en"] + v_flags)
    _run([py, builder, "--mode", "en", "--input", spec_paths["bat_en"], "--output", c3_full])
    _run([py, verifier, "--input", c3_full, "--mode", "en"] + v_flags)

    print("\n=== [4/5] English -> Chinese (Format Conversion + Full Translation) ===")
    c4_fmt = os.path.join(out_dir, "04a_en_to_zh_format.docx")
    c4_full = os.path.join(out_dir, "04b_en_to_zh_translated.docx")
    _run([py, converter, "--input", c1_en, "--output", c4_fmt, "--to", "zh", "--header-left", "论文/报告"] + c_flags)
    _run([py, verifier, "--input", c4_fmt, "--mode", "zh"] + v_flags)
    _run([py, builder, "--mode", "zh", "--input", spec_paths["pem_zh"], "--output", c4_full])
    _run([py, verifier, "--input", c4_full, "--mode", "zh"] + v_flags)

    print("\n=== [5/5] All 9 Opt-In Optional Thesis Modules ===")
    c5 = os.path.join(out_dir, "05_full_optional_modules_zh.docx")
    _run([py, builder, "--mode", "zh-thesis", "--header-left", "示范大学博士学位论文", "--input", spec_paths["full_opt"], "--output", c5])
    _run([py, verifier, "--input", c5, "--mode", "zh-thesis"] + v_flags)

    print("\nALL_5_CATEGORIES_PASSED=True")


if __name__ == "__main__":
    main()
