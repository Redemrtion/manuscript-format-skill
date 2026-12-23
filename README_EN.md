# manuscript-format-skill

[![CI](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-black.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-black.svg)](./SKILL.md)

[中文文档](./README.md) | [Full Bilingual Spec (ZH/EN)](./references/spec_zh_en.md) | [Skill Manifest](./SKILL.md)

**`manuscript-format-skill`** is a bilingual (**Chinese ↔ English**) Word (`.docx`) formatting specification, Agent Skill, generator, bidirectional format converter, and automated quality verifier for **academic papers, theses, and technical reports**.

It eliminates the most common formatting failures of AI-generated Word documents: garish colors and shaded boxes, leaked default spacing, plain-text italic variables instead of math equations, vertically squashed fractions, mismatched table row heights, inconsistent chapter top margins, bold SimHei fonts leaking into Tables of Contents, and lossy Chinese–English format conversion.

---

## Key Features

- **Strict Zero-Flashiness Styling**: Pure black-and-white publication aesthetic—no colored headings, no shaded callout boxes, no zebra-striped grids, no vertical rules in data tables.
- **100% Native OMML Math & Symbol Consistency**: All variables in body text, nomenclature/symbol tables, table headers, and display equations are native Office Math (`Cambria Math`, `12 pt` ZH / `10.5 pt` EN), with upright uppercase Greek operators ($\mathrm{\Delta} p$, $\mathrm{\Delta} T_{\max}$), italic variables, upright chemical subscripts ($\text{CO}_2$, $\text{H}_2\text{O}$, $\text{LiFePO}_4$), and full display-size fractions (`smallFrac="0"` + `m:eqArr`).
- **Unified `0.55 cm` Three-Line Tables & Dynamic Captions**: Both Chinese and English data tables enforce exact **`0.55 cm` (`15.6 pt`)** single-line row heights, paired with native Word `SEQ` captions and clickable `REF`/`HYPERLINK` cross-references (`#000000` in ZH, `#0070C0` in EN; plain black for equation references).
- **Bidirectional `ZH ↔ EN` Format Conversion**: Both templates share 19 canonical semantic styles (`Acad*` + `Heading 1–4`), enabling lossless reformatting of margins, section breaks, running headers/footers, symbol & data tables, OMML sizes (`12 pt ↔ 10.5 pt`), and reference colors.
- **9 Opt-In Thesis / Long-Report Modules**: Default templates remain concise; on user request, selectively enable any combination of: **Table of Contents (pure `SimSun` 12 pt)**, **Chinese Cover**, **English Cover**, **Originality Declaration & Authorization Page**, **List of Figures**, **List of Tables**, **Appendices**, **Acknowledgements**, and **Publications & Research Achievements**.
- **Automated Verification Gate (`verify_docx.py`)**: Audits OOXML settings, styles, zero plain-text italics, color whitelist, zero cell shading, table row heights, TOC font purity, and top-of-page `Heading 1` baseline uniformity, with optional Windows WPS/Word COM field refresh and PNG rendering.

---

## Before vs. After Examples

| Messy Draft (Before) | Standardized Output (After `manuscript-format-skill`) |
| :---: | :---: |
| ![Messy EN Draft](./docs/assets/before_messy_en.png) | ![Clean EN Output](./docs/assets/after_clean_en.png) |
| ![Messy ZH Draft](./docs/assets/before_messy_zh.png) | ![Clean ZH Output](./docs/assets/after_clean_zh.png) |

---

## Installation

```bash
pip install -r requirements.txt
# Optional on Windows for automatic Word/WPS COM field update & PDF/PNG verification:
pip install pywin32
```

Install as a global Agent Skill:

```bash
# Google Antigravity (Linux / macOS)
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.gemini/config/skills/manuscript-format-skill

# Google Antigravity (Windows PowerShell)
git clone https://github.com/Redemrtion/manuscript-format-skill.git "$env:USERPROFILE\.gemini\config\skills\manuscript-format-skill"
```

- **Workspace-only (Antigravity)**: Clone to `<workspace>/.agent/skills/manuscript-format-skill/`.
- **Claude Code / Cursor / Codex**: Clone under your agent's `skills/manuscript-format-skill/` directory.

---

## CLI Usage & End-to-End Tests

```bash
# Print full JSON schema (including all 9 opt-in modules)
python scripts/paper_docx_builder.py --schema

# Generate Chinese or English .docx
python scripts/paper_docx_builder.py --mode zh --input spec_zh.json --output paper_zh.docx
python scripts/paper_docx_builder.py --mode en --input spec_en.json --output paper_en.docx

# Bidirectional format conversion
python scripts/convert_zh_en.py --input paper_zh.docx --output converted_en.docx --to en
python scripts/convert_zh_en.py --input paper_en.docx --output converted_zh.docx --to zh --header-left "论文/报告"

# Verify formatting
python scripts/verify_docx.py --input paper_zh.docx --mode zh --update-fields --render-dir ./previews
python scripts/verify_docx.py --input paper_zh.docx --mode zh --skip-wps

# Run the complete 5-category test suite
python tests/run_all_tests.py
# Or XML-only on Linux / macOS:
python tests/run_all_tests.py --skip-wps
```

---

## License

MIT License — see [LICENSE](./LICENSE).
