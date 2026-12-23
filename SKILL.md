---
name: manuscript-format-skill
description: >-
  Generate, format, verify, and bidirectionally convert (ZH <-> EN) standardized
  Chinese and English papers and reports in Microsoft Word (.docx) with strict
  zero-flashiness styling, native OMML equations/symbols, three-line tables
  (0.55 cm row height), dynamic Word cross-references, and opt-in thesis modules.
  Use whenever the user asks to create, draft, format, polish, fix, or convert a
  Chinese or English paper, thesis, or report Word (.docx) document.
---

# Paper & Report Bilingual Word Formatter (`manuscript-format-skill`)

Standardized Word (`.docx`) formatting specification, template suite, generator,
bidirectional **`ZH <-> EN`** converter, and automated verification gate for
**Chinese & English papers and reports**.

## Supported Modes & Reference Assets

- **`zh` (Default Chinese Paper/Report)**: Title + Chinese Abstract + English Abstract on headerless Roman-numbered front pages (default clean layout: no cover, no declaration, no TOC, no figure/table lists, no appendices, no Acknowledgements, no achievements); double-line header (`论文/报告` | `{ STYLEREF 1 }`) from `主要符号说明` onward; Arabic numbering from Chapter 1; data table row height unified to `0.55 cm` (`15.6 pt`). Reference template: [论文报告模板_中文版.docx](./resources/论文报告模板_中文版.docx).
- **Opt-In Modular Extensions (On User Request Only)**: None of the following appear in default templates; when the user asks for any subset, enable the corresponding JSON keys in `paper_docx_builder.py` (works in both `zh` and `zh-thesis` modes, strictly following reference typography while adapting institution/title/content to the user's context):
  1. **目录** (`include_toc: true`): `目　录` (`Heading 1`) + auto-updating `TOC 1–3` (`宋体+TNR 12 pt`, `TOC 1` bold `before 6 pt`, `TOC 2/3` regular `2/4-char` indent, `20 pt` line spacing).
  2. **中文封面** (`cover_zh`): Headerless/footerless page (`18 pt SimSun` banner, `22 pt Bold SimSun` title, `14 pt SimHei` labels + `14 pt SimSun/TNR` values, `14 pt Bold` date, optional logo).
  3. **英文封面** (`cover_en`): Headerless/footerless page (`14 pt Bold` degree header, `18 pt Bold` title, `16 pt` Author/Supervisor & bottom institution/date).
  4. **学位论文原创性声明及使用授权书页** (`declaration`): Headerless/footerless single page (`16 pt Bold SimHei` titles, `12 pt SimSun` `24 pt` line spacing body & confidentiality checkboxes, `14 pt` signature blocks).
  5. **插图索引** (`list_of_figures: true`): Roman-numbered section `插图索引` + auto-updating `TOC \t "AcadFigCaption,4"` (`TOC4` non-bold `宋体+TNR 12 pt`, `before 6 pt`, `20 pt` line spacing).
  6. **表格索引** (`list_of_tables: true`): Roman-numbered section `表格索引` + auto-updating `TOC \t "AcadTblCaption,5"` (`TOC5` non-bold `宋体+TNR 12 pt`, `before 6 pt`, `20 pt` line spacing).
  7. **附录** (`appendices`): Post-reference sections (`附录 A ...` `Heading 1`, `A.1` `Heading 2`, full block support).
  8. **致谢** (`acknowledge`): Post-appendix section (`致　谢` `Heading 1` + `AcadBody`).
  9. **学术论文和科研成果目录** (`achievements`): Final section (`Heading 1` + `12 pt Bold SimHei` category sub-labels + continuously numbered `AcadReference` entries).
- **`en` (English Paper/Report)**: A4 (`2.54 / 3.175 cm` margins), Times New Roman (`宋体` East Asian fallback), no header/footer, zero before/after spacing with explicit blank lines, 2-col grid Nomenclature/Abbreviations, three-line tables (`0.55 cm` / `15.6 pt` row height), standard-blue (`#0070C0`) clickable cross-references, `Acknowledge` + page break + `Reference`. Reference template: [论文报告模板_英文版.docx](./resources/论文报告模板_英文版.docx).
- Full parameter tables & canonical `Acad*` style mappings: [spec_zh_en.md](./references/spec_zh_en.md).

## Non-Negotiable Formatting Rules

1. **Zero Flashiness**: Never add colored headings, shaded table cells, vertical borders in data tables, decorative callout boxes, or ad-hoc fonts/sizes.
2. **Use the Builder & Canonical Styles**: Always build `.docx` files via [paper_docx_builder.py](./scripts/paper_docx_builder.py) (Python API or JSON CLI) so `docDefaults/pPrDefault` is empty, `<w:compat>` includes `<w:adjustLineHeightInTable/>` + `compatibilityMode="15"`, and all 19 canonical `Acad*` styles stay synchronized for lossless `ZH <-> EN` conversion.
3. **100% Native OMML Math & Symbols**:
   - Every math/physical variable in body text, nomenclature/symbol tables, table headers, and display equations MUST be native `<m:oMath>` (`Cambria Math`: `12 pt` ZH / `10.5 pt` EN; uppercase Greek operators like `Δ` upright, variables italic). Non-OMML plain-text italic variable count MUST be `0`.
   - Chemical formulas (`CO₂`, `H₂O`, `LiFePO₄`) use plain upright subscripts, NOT `<m:oMath>`.
   - Display equations MUST use `<m:oMathPara><m:oMath><m:eqArr maxDist="1">...#(n)` so fractions render at full display size.
4. **Chinese Chapter Breaks, Header Safety & Clean TOC Inheritance**:
   - Never enable `pageBreakBefore` on Chinese `Heading 1`; separate every chapter/major section with `WD_SECTION.NEW_PAGE` so every top-of-page `Heading 1` lands at exact `y0 = 125.67 pt` (`baseline = 139.37 pt`).
   - Never attach direct run-level `<w:rPr><w:rFonts w:eastAsia=...>` overrides on `Heading 1–4` or caption runs so Word/WPS auto-generated TOC, List of Figures, and List of Tables inherit pure `宋体` (`SimSun`) cleanly.
   - Use the builder's 1×2 fixed-width (`15.50 cm`) double-line header table + `1 pt exact` trailing `<w:p>` to prevent WPS/Word tab overflow and vertical push-down.
5. **Dynamic Fields & Cross-References**:
   - Number figures/tables with native `SEQ` fields wrapped in `_Ref...` bookmarks; cross-reference with `REF` / `HYPERLINK` fields (`#0070C0` no-underline in `en`; `#000000` no-underline in `zh`). Formula citations (`Eq. (1)`, `式（2.1）`) remain plain black text without links.

## Workflows

### 1. Generate a New Formatted `.docx` (Chinese or English)

Run [paper_docx_builder.py](./scripts/paper_docx_builder.py) from a structured JSON spec (use `--schema` to print all supported fields including the 9 optional modules):

```bash
python scripts/paper_docx_builder.py --mode zh --input doc_spec.json --output report_zh.docx
python scripts/paper_docx_builder.py --mode en --input doc_spec_en.json --output report_en.docx
python scripts/paper_docx_builder.py --mode zh-thesis --header-left "自定义页眉" --input thesis_spec.json --output thesis_zh.docx
```

### 2. Reformat / Rescue an Existing Messy `.docx`

Extract the source text, equations, figures, and tables from the existing draft, normalize every mathematical symbol into native OMML and every data table into a `0.55 cm` three-line table, strip all decorative colors/shading, and rebuild cleanly via `paper_docx_builder.py`.

### 3. Convert Existing `.docx` Between Chinese and English (`ZH <-> EN`)

Run [convert_zh_en.py](./scripts/convert_zh_en.py) to reformat page setup, section breaks, headers/footers, canonical styles, tables, OMML math sizes (`12 pt <-> 10.5 pt`), and cross-reference colors (`#000000 <-> #0070C0`) while preserving images, equations, bookmarks, and fields:

```bash
python scripts/convert_zh_en.py --input paper_zh.docx --output paper_en.docx --to en
python scripts/convert_zh_en.py --input paper_en.docx --output paper_zh.docx --to zh --header-left "论文/报告"
```

> When the user also wants text translation alongside format conversion, first translate the text, captions, figure labels, table headers, and references accurately (preserving math symbols, units, and citation keys), then build or convert the target `.docx`.

### 4. Mandatory Verification Gate (Before Delivering Any `.docx`)

Always run [verify_docx.py](./scripts/verify_docx.py) on every generated or converted file to audit XML/style invariants, refresh fields (on Windows with WPS/Word COM), check Heading 1 top-spacing uniformity and TOC font purity (`SimSun`), and render page PNGs for visual inspection:

```bash
python scripts/verify_docx.py --input report_zh.docx --mode zh --update-fields --render-dir ./preview_pngs
# Cross-platform XML-only audit (Linux / macOS / CI without WPS/Word):
python scripts/verify_docx.py --input report_zh.docx --mode zh --skip-wps
```

Inspect key rendered PNG pages (front page, TOC/index if enabled, symbol table, figure/equation page, data table page, references) before delivering the final `.docx` to the user.
