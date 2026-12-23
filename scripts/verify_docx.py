#!/usr/bin/env python3
"""
verify_docx.py
Automated formatting verifier, WPS COM field updater, and PDF/PNG preview renderer
for standardized ZH / ZH-Thesis / EN papers and reports.

Usage:
  python verify_docx.py --input report.docx --mode zh --update-fields --render-dir ./previews
"""

import argparse
import os
import sys
import zipfile
from lxml import etree

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}
def q(tag):
    p, l = tag.split(":")
    return f"{{{NS[p]}}}{l}"


def audit_xml(docx_path, mode):
    issues = []
    info = {}
    is_zh = mode in ("zh", "zh-thesis")

    with zipfile.ZipFile(docx_path) as z:
        # 1. settings.xml (<w:compat> & <m:mathPr>)
        sroot = etree.fromstring(z.read("word/settings.xml"))
        compat = sroot.find("w:compat", NS)
        if compat is None or compat.find("w:adjustLineHeightInTable", NS) is None:
            issues.append("settings.xml missing <w:adjustLineHeightInTable/> (table row heights may drift)")
        cm = sroot.xpath('.//w:compatSetting[@w:name="compatibilityMode"]/@w:val', namespaces=NS)
        if "15" not in cm:
            issues.append(f"settings.xml compatibilityMode={cm} (expected '15')")
        mpr = sroot.find("m:mathPr", NS)
        if mpr is None or mpr.find("m:smallFrac", NS) is None or mpr.find("m:smallFrac", NS).get(q("m:val")) != "0":
            issues.append("settings.xml <m:mathPr> missing smallFrac='0' (display fractions may shrink)")

        # 2. styles.xml (empty pPrDefault, no pageBreakBefore on ZH Heading 1, no themeColor headings)
        st_root = etree.fromstring(z.read("word/styles.xml"))
        ppr_def = st_root.find("w:docDefaults/w:pPrDefault", NS)
        if ppr_def is not None and len(ppr_def.xpath(".//w:spacing", namespaces=NS)) > 0:
            issues.append("styles.xml docDefaults/pPrDefault is non-empty (leaks 1.15x/after spacing)")
        for st in st_root.findall("w:style", NS):
            nm_el = st.find("w:name", NS)
            nm = nm_el.get(q("w:val"), "") if nm_el is not None else ""
            if is_zh and nm.lower() == "heading 1":
                pbb = st.find("w:pPr/w:pageBreakBefore", NS)
                if pbb is not None and pbb.get(q("w:val"), "1") not in ("0", "false"):
                    issues.append("ZH Heading 1 has pageBreakBefore=True (breaks top-of-page 24 pt spacing!)")
            if st.get(q("w:type")) == "paragraph" and nm.lower() in ("heading 1", "heading 2", "heading 3", "heading 4"):
                if st.find(".//w:color[@w:themeColor]", NS) is not None:
                    issues.append(f"Style '{nm}' still carries flashy themeColor")
            if is_zh and nm in ("AcadTableHeader", "AcadTableCell"):
                sp = st.find("w:pPr/w:spacing", NS)
                ln = sp.get(q("w:line")) if sp is not None else None
                lr = sp.get(q("w:lineRule")) if sp is not None else None
                if ln != "312" or lr != "atLeast":
                    issues.append(
                        f"ZH table style '{nm}' spacing mismatch: line={ln}, lineRule={lr} "
                        f"(expected line='312' [15.6 pt = 0.55 cm], lineRule='atLeast')"
                    )

        # 3. document.xml (page setup, 0 plain-text italic runs, 0 flashy colors, 0 shaded table cells, clean Heading/TOC fonts)
        droot = etree.fromstring(z.read("word/document.xml"))
        style_id_to_name = {
            st.get(q("w:styleId"), ""): (st.find("w:name", NS).get(q("w:val"), "") if st.find("w:name", NS) is not None else "")
            for st in st_root.findall("w:style", NS)
        }
        if is_zh:
            leaked_h_runs = []
            bad_toc_runs = []
            for p_el in droot.findall(".//w:body/w:p", NS):
                ps_el = p_el.find("w:pPr/w:pStyle", NS)
                sname = style_id_to_name.get(ps_el.get(q("w:val"), ""), "").lower() if ps_el is not None else ""
                if sname in ("heading 1", "heading 2", "heading 3", "heading 4"):
                    for r in p_el.findall("./w:r", NS):
                        rf = r.find("w:rPr/w:rFonts", NS)
                        if rf is not None and rf.get(q("w:eastAsia")):
                            leaked_h_runs.append("".join(r.xpath(".//w:t/text()", namespaces=NS)).strip()[:20])
                elif sname in ("toc 1", "toc 2", "toc 3", "toc 4", "toc 5"):
                    for r in p_el.xpath(".//w:r", namespaces=NS):
                        rf = r.find("w:rPr/w:rFonts", NS)
                        ea = rf.get(q("w:eastAsia")) if rf is not None else None
                        if ea and ea not in ("宋体", "SimSun"):
                            bad_toc_runs.append((sname, ea, "".join(r.xpath(".//w:t/text()", namespaces=NS)).strip()[:20]))
            if leaked_h_runs:
                issues.append(f"ZH Heading 1-4 runs carry direct eastAsia font overrides (leaks SimHei into TOC): {leaked_h_runs[:5]}")
            if bad_toc_runs:
                issues.append(f"TOC entries contain non-SimSun eastAsia font overrides: {bad_toc_runs[:5]}")
        italics = droot.xpath(
            './/w:r[not(ancestor::m:oMath)]/w:rPr/w:i[not(@w:val="0") and not(@w:val="false")]',
            namespaces=NS,
        )
        italic_txts = ["".join(el.getparent().getparent().xpath(".//w:t/text()", namespaces=NS)).strip() for el in italics]
        italic_txts = [t for t in italic_txts if t]
        info["plain_italic_runs"] = len(italic_txts)
        if italic_txts:
            issues.append(f"Found {len(italic_txts)} non-OMML plain-text italic runs: {italic_txts[:8]}")

        allowed_colors = {"000000", "auto"} if is_zh else {"000000", "0070C0", "auto"}
        bad_colors = set()
        for col in droot.xpath(".//w:r/w:rPr/w:color/@w:val", namespaces=NS):
            if col.upper() not in {c.upper() for c in allowed_colors}:
                bad_colors.add(col)
        if bad_colors:
            issues.append(f"Disallowed text colors found: {sorted(bad_colors)} (allowed: {sorted(allowed_colors)})")

        shaded = droot.xpath('.//w:tcPr/w:shd[@w:fill and @w:fill!="auto" and @w:fill!="FFFFFF"]', namespaces=NS)
        if shaded:
            issues.append(f"Found {len(shaded)} shaded table cells (zero shading required)")

        # Page margin verification on last sectPr
        sect_prs = droot.xpath(".//w:sectPr", namespaces=NS)
        info["sections"] = len(sect_prs)
        if sect_prs:
            pm = sect_prs[-1].find("w:pgMar", NS)
            if pm is not None:
                exp = ({"top": 1984, "bottom": 2268, "left": 1417, "right": 1417, "gutter": 283}
                       if is_zh else
                       {"top": 1440, "bottom": 1440, "left": 1800, "right": 1800, "gutter": 0})
                for k, ev in exp.items():
                    av = int(pm.get(q(f"w:{k}"), "-1"))
                    if abs(av - ev) > 5:
                        issues.append(f"Margin '{k}' mismatch: got {av} twips, expected {ev} twips")

        info["omath_para"] = len(droot.xpath(".//m:oMathPara", namespaces=NS))
        info["omath_total"] = len(droot.xpath(".//m:oMath", namespaces=NS))
        info["tables"] = len(droot.xpath(".//w:body/w:tbl", namespaces=NS))

    return issues, info


def run_wps_and_pdf_checks(docx_path, mode, update_fields=False, render_dir=None):
    issues = []
    info = {}
    is_zh = mode in ("zh", "zh-thesis")

    import win32com.client as wc
    import fitz

    abs_doc = os.path.abspath(docx_path)
    pdf_path = (os.path.join(os.path.abspath(render_dir), os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
                if render_dir else os.path.splitext(abs_doc)[0] + "_verify.pdf")
    if render_dir:
        os.makedirs(os.path.abspath(render_dir), exist_ok=True)

    app = wc.DispatchEx("KWPS.Application")
    app.Visible = False
    app.DisplayAlerts = False
    try:
        d = app.Documents.Open(abs_doc, ReadOnly=not update_fields)
        if update_fields:
            for toc in d.TablesOfContents:
                toc.Update()
            d.Fields.Update()
            d.Save()
        info["fields"] = d.Fields.Count
        d.ExportAsFixedFormat(pdf_path, 17)
        d.Close(False)
    finally:
        app.Quit()

    pdf = fitz.open(pdf_path)
    info["pages"] = len(pdf)
    links = []
    h1_ys = []
    for pi, page in enumerate(pdf, 1):
        if render_dir:
            base = os.path.splitext(os.path.basename(docx_path))[0]
            page.get_pixmap(dpi=150).save(os.path.join(os.path.abspath(render_dir), f"{base}_p{pi}.png"))
        for l in page.get_links():
            txt = page.get_text("text", clip=l["from"]).strip()
            if txt:
                links.append((pi, txt))
        if is_zh and pi >= 2:
            # Skip unnumbered Cover / Declaration front pages when checking chapter Heading 1 top baselines
            page_full_txt = page.get_text()
            if any(k in page_full_txt for k in ("学位论文原创性声明", "学位论文使用授权书", "A Dissertation Submitted")):
                continue
            # Check top-of-page Heading 1 typographic baseline (identical for CJK SimHei & TNR digits/English!)
            found_h1 = False
            is_toc_page = False
            for b in page.get_text("dict")["blocks"]:
                if "lines" not in b: continue
                for ln in b["lines"]:
                    y0 = ln["bbox"][1]
                    spans = [s for s in ln["spans"] if s["text"].strip()]
                    if not spans: continue
                    if not found_h1 and 95 < y0 < 145 and any(s["size"] >= 15.5 for s in spans):
                        base_y = round(spans[0]["origin"][1], 2)
                        txt = "".join(s["text"] for s in spans).strip()
                        h1_ys.append((pi, base_y, txt[:24]))
                        found_h1 = True
                        if txt.replace(" ", "").replace("\u3000", "") in ("目录", "插图索引", "表格索引"):
                            is_toc_page = True
                    elif is_toc_page and 155 < y0 < 730:
                        bad_f = [s["font"] for s in spans if "SimHei" in s["font"] or "Hei" in s["font"]]
                        if bad_f:
                            txt = "".join(s["text"] for s in spans).strip()
                            issues.append(f"TOC page {pi} entry uses non-SimSun font {bad_f}: {txt[:30]!r}")
    pdf.close()
    if not render_dir and os.path.exists(pdf_path):
        os.remove(pdf_path)

    info["pdf_links"] = len(links)
    info["zh_top_h1_baselines"] = h1_ys
    if is_zh and len(h1_ys) >= 2:
        ys = [y for _, y, _ in h1_ys]
        if max(ys) - min(ys) > 1.5:
            issues.append(f"Inconsistent ZH Heading 1 top baselines across pages: {h1_ys}")
        elif abs(ys[0] - 139.4) > 2.5:
            issues.append(f"ZH Heading 1 baseline={ys[0]} deviates from reference ~139.4 pt: {h1_ys}")
    return issues, info


def main():
    ap = argparse.ArgumentParser(description="Verify standardized paper/report .docx formatting")
    ap.add_argument("--input", required=True, help="Path to .docx file to verify")
    ap.add_argument("--mode", required=True, choices=["zh", "zh-thesis", "en"], help="Expected format mode")
    ap.add_argument("--update-fields", action="store_true", help="Refresh Word/WPS fields and save before auditing")
    ap.add_argument("--render-dir", default=None, help="Optional directory to export PDF and 150 DPI page PNGs")
    ap.add_argument("--skip-wps", action="store_true", help="Run XML audit only (skip WPS COM / PDF checks)")
    args = ap.parse_args()

    xml_issues, xml_info = audit_xml(args.input, args.mode)
    all_issues = list(xml_issues)
    wps_info = {}
    if not args.skip_wps:
        w_issues, wps_info = run_wps_and_pdf_checks(args.input, args.mode, args.update_fields, args.render_dir)
        all_issues.extend(w_issues)

    print(f"=== VERIFY ({args.mode}): {args.input} ===")
    print("XML summary:", xml_info)
    if wps_info:
        print("WPS/PDF summary:", wps_info)
    if all_issues:
        print("ISSUES FOUND:")
        for i, msg in enumerate(all_issues, 1):
            print(f"  {i}. {msg}")
        sys.exit(1)
    else:
        print("VERIFY_PASS=True (0 issues)")


if __name__ == "__main__":
    main()
