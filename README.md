<div align="center">

<img src="./docs/assets/hero_banner.png" alt="manuscript-format-skill hero banner" width="100%" />

<br/>

[![CI](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml)
[![GitHub Stars](https://img.shields.io/github/stars/Redemrtion/manuscript-format-skill?style=flat&color=0F172A)](https://github.com/Redemrtion/manuscript-format-skill/stargazers)
[![License: MIT](https://img.shields.io/badge/License-MIT-0F172A.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-0070C0.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-0F172A.svg)](./SKILL.md)

**English** · **[简体中文](./README_CN.md)**

[Quick Start](#-30-second-quick-start) · [Visual Gallery](#-visual-showcase) · [Why This Skill](#-why-manuscript-format-skill) · [Prompt Recipes](#-prompt-recipes-for-ai-agents) · [Opt-In Modules](#-opt-in-thesis--long-report-modules) · [Bilingual Spec](./references/spec_zh_en.md)

</div>

> [!NOTE]
> **Personal-Use Share** — This project started as a personal Agent Skill I built to stop wasting hours fixing flashy, broken Word formatting in my own Chinese & English papers and reports. Everything has been cleaned up, fully anonymized, and open-sourced here for anyone dealing with the same `.docx` headaches. Feel free to use it out of the box, fork it, or tweak the style parameters to match your own university or journal guidelines!

---

## ⚡ 30-Second Quick Start

### Option A — Use as an AI Agent Skill (Recommended)

```bash
# Google Antigravity (Linux / macOS — global)
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.gemini/config/skills/manuscript-format-skill

# Google Antigravity (Windows PowerShell — global)
git clone https://github.com/Redemrtion/manuscript-format-skill.git "$env:USERPROFILE\.gemini\config\skills\manuscript-format-skill"

# Claude Code (Linux / macOS — global)
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.claude/skills/manuscript-format-skill
```

Install the Python dependencies inside the cloned folder:

```bash
cd manuscript-format-skill
pip install -r requirements.txt
# Optional on Windows (for automatic Word/WPS COM field update & PDF/PNG layout checks):
pip install pywin32
```

Then ask your AI assistant in plain language — it discovers [SKILL.md](./SKILL.md) automatically and runs the full build + verification pipeline.

### Option B — Run Standalone Python CLI

```bash
# 1. Generate standardized Chinese or English .docx from JSON spec
python scripts/paper_docx_builder.py --mode zh --input spec_zh.json --output report_zh.docx
python scripts/paper_docx_builder.py --mode en --input spec_en.json --output report_en.docx

# 2. Convert existing .docx between Chinese and English formats (ZH <-> EN)
python scripts/convert_zh_en.py --input report_zh.docx --output report_en.docx --to en
python scripts/convert_zh_en.py --input report_en.docx --output report_zh.docx --to zh --header-left "论文/报告"

# 3. Verify formatting (XML invariants + optional Windows WPS field update & PNG export)
python scripts/verify_docx.py --input report_zh.docx --mode zh --update-fields --render-dir ./previews
python scripts/verify_docx.py --input report_zh.docx --mode zh --skip-wps   # macOS / Linux / CI
```

---

## 🖼️ Visual Showcase

> All images below are **authentic rendered pages** exported from `.docx` documents generated and verified by this repository — zero hand-edited mockups.

### 1. Messy Chinese Draft → Standardized Chinese Report (Before vs. 2-Page Spread)

Strips garish blue headings, shaded summary boxes, fake italic variables (`Q_gen`, `T_max`), typed formulas, and split zebra-striped tables; rebuilds clean double-line `STYLEREF` headers, full-size native OMML fractions with upright `Δ`, 300 DPI monochrome charts with bilingual captions, and unified `0.55 cm` three-line tables.

<img src="./docs/assets/compare_zh_before_after.png" alt="Chinese messy draft before vs standardized 2-page spread after" width="100%" />

### 2. Messy English Draft → Journal-Ready English Manuscript (Before vs. 2-Page Spread)

Transforms flashy Calibri/blue drafts into submission-ready manuscripts: A4 (`2.54 / 3.175 cm`), Times New Roman, 2-column grid `Nomenclature` & `Abbreviations`, 10.5 pt native OMML equations & table headers, upright chemical subscripts ($\text{H}_2\text{O}$, $\text{H}_2$, $\text{O}_2$), clickable standard-blue (`#0070C0`) cross-references, `0.55 cm` three-line tables, and `Acknowledge` + page break + `Reference`.

<img src="./docs/assets/compare_en_before_after.png" alt="English messy draft before vs standardized 2-page spread after" width="100%" />

### 3. Full Bilingual Translation + Format Conversion (`ZH ↔ EN`)

Side-by-side comparison of **the exact same manuscript** converted in both **language and layout** between the Chinese and English specifications: body text, figure axis labels, captions, table headers, margins, running headers, OMML math font sizes (`12 pt ↔ 10.5 pt`), and cross-reference colors (`#000000 ↔ #0070C0`) align cleanly across both editions. *(Supports end-to-end translation + formatting via AI Agent, as well as standalone format-only conversion via `convert_zh_en.py`.)*

<img src="./docs/assets/compare_zh_en_bilingual.png" alt="Same manuscript in Chinese standard edition vs English journal edition (both language and format converted)" width="100%" />

### 4. Opt-In Thesis & Long-Report Modules Gallery (All 9 Modules)

Default `zh` and `en` templates remain clean and concise. When you explicitly request thesis or formal long-report components, enable any combination of the **9 built-in opt-in modules** (Chinese/English covers, originality declaration & authorization page, pure-`SimSun` auto-TOC, auto List of Figures, auto List of Tables, Appendices, Acknowledgements, and Publications & Research Achievements):

<img src="./docs/assets/showcase_optional_modules.png" alt="8-panel gallery of opt-in thesis modules" width="100%" />

---

## 🎯 Why `manuscript-format-skill`?

| Common Pain Point in AI-Generated Word Files | Enforced by `manuscript-format-skill` |
| :--- | :--- |
| Garish blue headings, shaded callout boxes, zebra-striped grids | **Strict zero-flashiness styling**: pure B&W typography, zero cell shading, zero vertical rules in data tables |
| Plain-text italic variables (`Q_in`, `T_max`) mismatched with equations | **100% native OMML (`Cambria Math`)** across body text, symbol tables, table headers, and display equations (`0` plain italic runs); upright chemical subscripts ($\text{CO}_2$, $\text{H}_2\text{O}$, $\text{LiFePO}_4$) and upright uppercase Greek operators ($\mathrm{\Delta} p$, $\mathrm{\Delta} T_{\max}$) |
| Vertically squashed fractions in display equations | Native `<m:oMathPara><m:eqArr>` + `smallFrac="0"` + right-aligned `(1)` / `(2.1)` numbering |
| Drifting table row heights across Word & WPS | `<w:adjustLineHeightInTable/>` + `compatibilityMode="15"` locking both ZH & EN data tables to exact **`0.55 cm` (`15.6 pt`)** single-line rows |
| Bold `SimHei` fonts leaking into auto-generated Chinese TOCs & figure/table indexes | Pure style-inherited heading & caption runs (zero direct `<w:rPr>` overrides) guaranteeing **100% pure `SimSun 12 pt`** in TOC, List of Figures, and List of Tables |
| Inconsistent top spacing on new Chinese chapters & overflowing running headers | `WD_SECTION.NEW_PAGE` chapter breaks (exact `139.37 pt` Heading 1 baseline) + fixed-width double-line header table with live `{ STYLEREF 1 }` |
| Manual rework when switching between Chinese & English formats | **19 shared canonical `Acad*` styles** enabling one-command **`ZH ↔ EN`** structural reformatting |

### Built-In Automated Verification Gate (`verify_docx.py`)

Every output passes a deterministic audit before delivery:

```text
# Before (Messy Draft) — 15 violations caught automatically:
ISSUES FOUND:
  1. settings.xml missing <w:adjustLineHeightInTable/>
  3. styles.xml docDefaults/pPrDefault is non-empty (leaks 1.15x/after spacing)
  8. Found 2 non-OMML plain-text italic runs: ['Q_gen', 'T_max']
  9. Disallowed text colors found: ['1F4E79', '2F5496', 'FFFFFF']
 10. Found 19 shaded table cells (zero shading required)
 11-15. Margin mismatches (top / bottom / left / right / gutter)

# After (manuscript-format-skill) — clean pass:
XML summary: {'plain_italic_runs': 0, 'sections': 6, 'omath_para': 2, 'omath_total': 57, 'tables': 4}
WPS/PDF summary: {'fields': 9, 'pages': 8, 'pdf_links': 5, 'zh_top_h1_baselines': [(3, 139.37, ...)]}
VERIFY_PASS=True (0 issues)
```

---

## 🧭 Architecture & Client Compatibility

```mermaid
flowchart LR
    A["Topic / Outline / Messy .docx"] --> B["paper_docx_builder.py<br/>(zh / zh-thesis / en)"]
    A2["Existing ZH or EN .docx"] --> C["convert_zh_en.py<br/>(ZH ↔ EN Engine)"]
    B --> D["verify_docx.py<br/>XML + Field + Layout Gate"]
    C --> D
    D --> E["Submission-Ready .docx<br/>(0 Issues + PNG Previews)"]
```

| Client / Runtime | Installation Location | Support |
| :--- | :--- | :---: |
| **Google Antigravity** (Global / Workspace) | `~/.gemini/config/skills/manuscript-format-skill/` or `.agent/skills/` | Native (`SKILL.md`) |
| **Claude Code** | `~/.claude/skills/manuscript-format-skill/` or `.claude/skills/` | Native (`SKILL.md`) |
| **Cursor / Codex / OpenClaw** | Agent's configured `skills/manuscript-format-skill/` folder | Native (`SKILL.md`) |
| **Standalone Python CLI** | Any Windows / macOS / Linux Python 3.9+ environment | Native CLI |

---

## 💬 Prompt Recipes for AI Agents

| Scenario | Ready-to-Use Natural Language Prompt |
| :--- | :--- |
| **① From Scratch (ZH / EN)** | *"Using `manuscript-format-skill`, generate a standardized English (or Chinese) technical report on `[topic]` in `.docx` with native OMML equations, a 300 DPI grayscale figure, a `0.55 cm` three-line table, clickable cross-references, and references."* |
| **② Rescue Messy Draft** | *"Reformat `draft.docx` with `manuscript-format-skill`: remove all blue headings, shaded callouts, and grid shading; convert all math variables to native OMML; rebuild tables as `0.55 cm` three-line tables; and verify with `verify_docx.py`."* |
| **③ Chinese → English** | *"Translate `report_zh.docx` into idiomatic academic English and apply the English manuscript specification via `manuscript-format-skill`."* |
| **④ English → Chinese** | *"Convert `paper_en.docx` to the Chinese report specification with double-line running headers (`论文/报告`) and `12 pt` OMML equations."* |
| **⑤ Opt-In Thesis Modules** | *"Build a Chinese thesis draft using `manuscript-format-skill`, enabling Chinese/English covers, originality declaration & authorization page, auto-TOC, List of Figures, List of Tables, Appendix A, Acknowledgements, and Publications list, with custom header `XX University PhD Dissertation`."* |

---

## 🧩 Opt-In Thesis & Long-Report Modules

<details>
<summary><strong>Click to expand all 9 optional modules & JSON keys (off by default)</strong></summary>

| # | Module | JSON Key | Typography & Layout Rule |
| :-: | :--- | :--- | :--- |
| 1 | **Chinese Cover** | `cover_zh` | Headerless/footerless; `18 pt SimSun` banner, `22 pt Bold SimSun` title, `14 pt SimHei` labels + `14 pt SimSun/TNR` values, `14 pt Bold` date, optional logo |
| 2 | **English Cover** | `cover_en` | Headerless/footerless; `14 pt Bold` degree header, `18 pt Bold` title, `16 pt` Author/Supervisor & institution block |
| 3 | **Declaration & Authorization** | `declaration` | Headerless/footerless single page; `16 pt Bold SimHei` titles, `12 pt SimSun` (`24 pt` line spacing) text & confidentiality checkboxes, `14 pt` signature blocks |
| 4 | **Auto Table of Contents** | `include_toc` | Roman-numbered section; `TOC \o "1-3" \h \z \u` in pure `SimSun + TNR 12 pt` (`TOC 1` bold `before 6 pt`, `TOC 2/3` regular `2/4-char` indent) |
| 5 | **List of Figures** | `list_of_figures` | Auto-collects `AcadFigCaption` via `TOC \h \z \t "AcadFigCaption,4"` (non-bold `SimSun 12 pt`, `before 6 pt`) |
| 6 | **List of Tables** | `list_of_tables` | Auto-collects `AcadTblCaption` via `TOC \h \z \t "AcadTblCaption,5"` (non-bold `SimSun 12 pt`, `before 6 pt`) |
| 7 | **Appendices** | `appendices` | Post-reference sections (`附录 A ...` `Heading 1`, `A.1` `Heading 2`), full support for text, OMML equations, figures, and tables |
| 8 | **Acknowledgements** | `acknowledge` | Post-appendix section (`致　谢` `Heading 1` + `AcadBody`); in EN mode placed before page break + `Reference` |
| 9 | **Publications & Achievements** | `achievements` | Final section (`Heading 1` + `12 pt Bold SimHei` category sub-labels + continuously numbered `AcadReference` entries) |

</details>

<details>
<summary><strong>Click to view full repository structure & end-to-end test suite</strong></summary>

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
├── docs/assets/                      # Hero banner + 4 multi-page showcase spreads
└── tests/
    ├── README.md                     # 5-category E2E test suite guide
    └── run_all_tests.py              # Self-contained E2E runner (①–⑤)
```

Run all 5 end-to-end test categories (from-scratch ZH/EN, messy draft rescue ZH/EN, ZH→EN, EN→ZH, and all 9 optional thesis modules):

```bash
python tests/run_all_tests.py            # Windows + WPS (full XML + COM field refresh + PDF checks)
python tests/run_all_tests.py --skip-wps # Linux / macOS / CI (cross-platform XML audit)
```

</details>

---

## 🛠️ Customization & FAQ

<details>
<summary><strong>How do I customize margins, fonts, or running headers for my own university/journal?</strong></summary>

- Pass `--header-left "Your Header"` on the CLI (or specify it in your prompt) to change the Chinese left running header anytime.
- To permanently adapt margins, font families, or heading sizes, edit `apply_page_setup()` and `register_canonical_styles()` in [scripts/paper_docx_builder.py](./scripts/paper_docx_builder.py) (both builder and `ZH ↔ EN` converter share them automatically), and update the expected margin twips in [scripts/verify_docx.py](./scripts/verify_docx.py).

</details>

<details>
<summary><strong>Does it work on macOS / Linux without Microsoft Word or WPS?</strong></summary>

Yes! Generation (`paper_docx_builder.py`), format conversion (`convert_zh_en.py --no-wps-update`), and full OOXML verification (`verify_docx.py --skip-wps`) are 100% pure Python and tested on Ubuntu in GitHub Actions CI. When opening the generated `.docx` in Word or WPS, press `Ctrl+A` then `F9` once to refresh dynamic page numbers and TOC fields.

</details>

---

## 🤝 Contributing & License

Since this started as a personal-use skill shared openly, **Issues, PRs, and custom journal/university style presets are very welcome**. If it saves you time fighting Word formatting, feel free to leave a ⭐ on GitHub!

Released under the [MIT License](./LICENSE).
