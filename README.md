<div align="center">

# manuscript-format-skill

**Zero-Flashiness Bilingual (ZH ↔ EN) Word (`.docx`) Formatting Skill & Toolchain for Papers, Theses, and Reports**

[![CI](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-black.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-black.svg)](./SKILL.md)

**English** | **[简体中文](./README_CN.md)**

[Visual Showcase](#-before-vs-after) · [Quick Install](#-installation) · [Prompt Recipes](#-prompt-recipes-for-ai-agents) · [Optional Thesis Modules](#-opt-in-thesis--long-report-modules) · [Full Bilingual Spec](./references/spec_zh_en.md)

</div>

---

> **Personal-Use Share**: This project started as a personal-use Agent Skill built to stop fighting flashy, broken Word formatting in my own Chinese & English paper and report writing workflow. I cleaned up and anonymized all templates and open-sourced it here for anyone running into the same `.docx` headaches—feel free to use it as-is, fork it, or tweak the style parameters to match your own journal or university template!

---

## Why `manuscript-format-skill`?

AI assistants write great technical drafts, yet their `.docx` outputs almost always need hours of manual Word cleanup. `manuscript-format-skill` replaces ad-hoc Word generation with a deterministic OOXML builder, a lossless `ZH ↔ EN` converter, and an automated XML + layout verification gate:

| Common Pain Point in AI-Generated Word Files | Enforced by `manuscript-format-skill` |
| :--- | :--- |
| Garish blue headings, shaded callout boxes, zebra-striped grids | **Strict zero-flashiness styling**: pure B&W typography, zero cell shading, zero vertical rules in data tables |
| Fake plain-text italic variables (`Q_in`, `T_max`) mismatched with equations | **100% native OMML (`Cambria Math`)** across body text, symbol tables, table headers, and display equations (`0` plain-text italic runs); upright chemical subscripts ($\text{CO}_2$, $\text{H}_2\text{O}$, $\text{LiFePO}_4$) and upright uppercase Greek operators ($\mathrm{\Delta} p$, $\mathrm{\Delta} T_{\max}$) |
| Vertically squashed fractions in display equations | Native `<m:oMathPara><m:eqArr>` + `smallFrac="0"` + right-aligned `(1)` / `(2.1)` numbering |
| Drifting table row heights across Word & WPS | `<w:adjustLineHeightInTable/>` + `compatibilityMode="15"` locking both ZH & EN three-line data tables to exact **`0.55 cm` (`15.6 pt`)** single-line rows |
| Bold `SimHei` fonts leaking into auto-generated Chinese TOCs & figure/table lists | Style-inherited heading/caption runs (zero direct `<w:rPr>` overrides) guaranteeing **100% pure `SimSun 12 pt`** in TOC, List of Figures, and List of Tables |
| Inconsistent top spacing on new Chinese chapters & broken running headers | Section-based `WD_SECTION.NEW_PAGE` breaks (exact `139.37 pt` Heading 1 baseline) + fixed-width double-line header table with live `{ STYLEREF 1 }` |
| Starting over when switching between Chinese & English formats | **19 shared canonical `Acad*` styles** enabling one-command **`ZH ↔ EN`** format conversion (margins, sections, headers, tables, OMML `12 pt ↔ 10.5 pt`, cross-ref `#000000 ↔ #0070C0`) |

---

## Before vs. After

### 1. Rescuing Flashy / Messy Drafts into Publication-Grade `.docx`

| Messy Draft (Before) | Standardized Output (After `manuscript-format-skill`) |
| :---: | :---: |
| ![Messy EN Draft](./docs/assets/before_messy_en.png) | ![Clean EN Output](./docs/assets/after_clean_en.png) |
| ![Messy ZH Draft](./docs/assets/before_messy_zh.png) | ![Clean ZH Output](./docs/assets/after_clean_zh.png) |

### 2. Opt-In Chinese Thesis Auto-TOC (Zero `SimHei` Leak, Exact `SimSun 12 pt`)

<p align="center">
  <img src="./docs/assets/optional_toc_zh.png" alt="Standardized Chinese Auto-TOC" width="440"/>
</p>

---

## Workflow Architecture

```mermaid
flowchart LR
    A["Topic / Outline / Messy .docx"] --> B["paper_docx_builder.py<br/>(zh / zh-thesis / en)"]
    A2["Existing ZH or EN .docx"] --> C["convert_zh_en.py<br/>(ZH ↔ EN Format Engine)"]
    B --> D["verify_docx.py<br/>XML + Field + Layout Gate"]
    C --> D
    D --> E["Submission-Ready .docx<br/>(0 Issues + PNG Previews)"]
```

---

## Supported AI Clients & Platforms

| Client / Environment | Installation Path | Auto-Discovery |
| :--- | :--- | :---: |
| **Google Antigravity** (Global) | `~/.gemini/config/skills/manuscript-format-skill/` | Yes (`SKILL.md`) |
| **Google Antigravity** (Workspace) | `<project>/.agent/skills/manuscript-format-skill/` | Yes (`SKILL.md`) |
| **Claude Code** | `~/.claude/skills/manuscript-format-skill/` (or `<project>/.claude/skills/`) | Yes (`SKILL.md`) |
| **Cursor / Codex / OpenClaw** | Place in the agent's configured `skills/manuscript-format-skill/` folder | Yes (`SKILL.md`) |
| **Standalone Python CLI** | Run scripts directly from any local clone (Windows / macOS / Linux) | CLI |

---

## Installation

### 1. Clone into Your Agent Skills Directory

```bash
# Google Antigravity (Linux / macOS)
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.gemini/config/skills/manuscript-format-skill

# Google Antigravity (Windows PowerShell)
git clone https://github.com/Redemrtion/manuscript-format-skill.git "$env:USERPROFILE\.gemini\config\skills\manuscript-format-skill"

# Claude Code (Linux / macOS)
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.claude/skills/manuscript-format-skill
```

### 2. Install Python Dependencies

```bash
cd manuscript-format-skill
pip install -r requirements.txt

# Optional (Windows only, for automatic WPS/Word COM field refresh & PDF/PNG layout checks):
pip install pywin32
```

---

## Prompt Recipes for AI Agents

Once installed, simply talk to your AI coding assistant in natural language—it loads [SKILL.md](./SKILL.md) automatically:

- **1. Draft from scratch (ZH or EN)**
  > *"Using `manuscript-format-skill`, generate a standardized English (or Chinese) technical report on `[topic]` in Word (`.docx`) with native OMML equations, a three-line data table, clickable cross-references, and references."*
- **2. Rescue & reformat a messy existing Word draft**
  > *"Reformat `draft.docx` using `manuscript-format-skill`: strip all blue headings, shaded callouts, and grid borders; convert all variables to native OMML; rebuild data tables as `0.55 cm` three-line tables; and verify with `verify_docx.py`."*
- **3. Chinese → English conversion (format-only or full translation)**
  > *"Translate `report_zh.docx` into idiomatic academic English and convert its formatting to the English specification using `manuscript-format-skill`."*
- **4. English → Chinese conversion (format-only or full translation)**
  > *"Convert `paper_en.docx` to the Chinese report specification with double-line running headers (`论文/报告`) and `12 pt` OMML math."*
- **5. Add opt-in thesis modules on demand**
  > *"Generate a Chinese thesis draft using `manuscript-format-skill`, additionally enabling Chinese/English covers, originality declaration & authorization page, auto-TOC, List of Figures, List of Tables, Appendix A, Acknowledgements, and Publications list, with custom left header `XX University PhD Dissertation`."*

---

## Opt-In Thesis & Long-Report Modules

Default `zh` and `en` templates stay deliberately concise (Title + Abstracts + Symbols + Chapters + References). When needed, enable any combination of **9 optional modules** via JSON keys (all anonymized and customizable):

<details>
<summary><strong>Click to expand all 9 optional modules & JSON keys</strong></summary>

| # | Module | JSON Key | Layout & Typography Rule |
| :-: | :--- | :--- | :--- |
| 1 | **Chinese Cover** | `cover_zh` | Headerless/footerless; `18 pt SimSun` banner, `22 pt Bold SimSun` title, `14 pt SimHei` labels + `14 pt SimSun/TNR` values, `14 pt Bold` date, optional logo |
| 2 | **English Cover** | `cover_en` | Headerless/footerless; `14 pt Bold` degree header, `18 pt Bold` title, `16 pt` Author/Supervisor & institution block |
| 3 | **Declaration & Authorization** | `declaration` | Headerless/footerless single page; `16 pt Bold SimHei` titles, `12 pt SimSun` (`24 pt` line spacing) text & confidentiality checkboxes, `14 pt` signature blocks |
| 4 | **Auto Table of Contents** | `include_toc` | Roman-numbered section; `TOC \o "1-3" \h \z \u` in pure `SimSun + TNR 12 pt` (`TOC 1` bold `before 6 pt`, `TOC 2/3` regular `2/4-char` indent) |
| 5 | **List of Figures** | `list_of_figures` | Auto-collects `AcadFigCaption` via `TOC \h \z \t "AcadFigCaption,4"` (non-bold `SimSun 12 pt`, `before 6 pt`) |
| 6 | **List of Tables** | `list_of_tables` | Auto-collects `AcadTblCaption` via `TOC \h \z \t "AcadTblCaption,5"` (non-bold `SimSun 12 pt`, `before 6 pt`) |
| 7 | **Appendices** | `appendices` | Post-reference sections (`附录 A ...` `Heading 1`, `A.1` `Heading 2`), full support for text, equations, figures, and tables |
| 8 | **Acknowledgements** | `acknowledge` | Post-appendix section (`致　谢` `Heading 1` + `AcadBody`); in EN mode placed before page break + `Reference` |
| 9 | **Publications & Achievements** | `achievements` | Final section (`Heading 1` + `12 pt Bold SimHei` category sub-labels + continuously numbered `AcadReference` entries) |

</details>

---

## Standalone CLI & Automated Verification

```bash
# Print full JSON input schema (including all 9 opt-in modules)
python scripts/paper_docx_builder.py --schema

# Generate Chinese / English / Full Thesis .docx
python scripts/paper_docx_builder.py --mode zh --input spec_zh.json --output report_zh.docx
python scripts/paper_docx_builder.py --mode en --input spec_en.json --output report_en.docx
python scripts/paper_docx_builder.py --mode zh-thesis --header-left "Custom Header" --input thesis.json --output thesis.docx

# Bidirectional ZH <-> EN format conversion
python scripts/convert_zh_en.py --input report_zh.docx --output report_en.docx --to en
python scripts/convert_zh_en.py --input report_en.docx --output report_zh.docx --to zh --header-left "论文/报告"

# Mandatory verification gate (Windows + WPS COM refreshes fields & exports 150 DPI PNGs)
python scripts/verify_docx.py --input report_zh.docx --mode zh --update-fields --render-dir ./previews
# Cross-platform XML-only audit (Linux / macOS / CI)
python scripts/verify_docx.py --input report_zh.docx --mode zh --skip-wps

# Run the built-in 5-category end-to-end test suite
python tests/run_all_tests.py            # Full (Windows + WPS)
python tests/run_all_tests.py --skip-wps # Cross-platform XML-only
```

---

## Repository Structure

<details>
<summary><strong>Click to view directory tree</strong></summary>

```text
manuscript-format-skill/
├── SKILL.md                          # Agent Skill manifest (triggers, rules, workflows)
├── README.md                         # English README (default GitHub landing page)
├── README_CN.md                      # 简体中文说明文档
├── LICENSE                           # MIT License
├── requirements.txt                  # Python dependencies
├── .github/workflows/ci.yml          # GitHub Actions CI (template audit + 5-category E2E tests)
├── references/
│   └── spec_zh_en.md                 # Full bilingual ZH/EN formatting specification
├── resources/
│   ├── 论文报告模板_中文版.docx        # Anonymized self-documenting Chinese template
│   └── 论文报告模板_英文版.docx        # Anonymized self-documenting English template
├── scripts/
│   ├── paper_docx_builder.py         # Core OOXML builder (zh / zh-thesis / en + 9 opt-in modules)
│   ├── convert_zh_en.py              # Bidirectional ZH <-> EN format converter
│   └── verify_docx.py                # Automated XML + WPS/PDF layout verifier
├── docs/assets/                      # Before/after & TOC preview screenshots
└── tests/
    ├── README.md                     # Test suite guide
    └── run_all_tests.py              # Self-contained 5-category E2E test runner
```

</details>

---

## Customization & FAQ

- **How do I adapt margins, fonts, or header text for my own university/journal?**
  - Change the Chinese left running header anytime via `--header-left "Your Header"`.
  - To adjust margins, heading sizes, or line spacing permanently, edit `apply_page_setup()` and `register_canonical_styles()` in [scripts/paper_docx_builder.py](./scripts/paper_docx_builder.py) (both builder and `ZH ↔ EN` converter share these functions automatically), and update the expected margin constants in [scripts/verify_docx.py](./scripts/verify_docx.py).
- **Does it work on macOS / Linux without Microsoft Word or WPS?**
  - Yes! Document generation (`paper_docx_builder.py`), bidirectional conversion (`convert_zh_en.py --no-wps-update`), and full OOXML auditing (`verify_docx.py --skip-wps`) are 100% pure Python and tested in Ubuntu CI. Just press `Ctrl+A` then `F9` once when opening the generated `.docx` in Word/WPS to update dynamic page numbers and TOC fields.
- **Can I contribute or adapt this for other journal formats?**
  - Absolutely—since this started as a personal-use skill, issues, PRs, and custom style presets are very welcome!

---

## License

Released under the [MIT License](./LICENSE).
