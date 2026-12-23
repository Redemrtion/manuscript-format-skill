<div align="center">

<img src="./docs/assets/hero_banner.png" alt="manuscript-format-skill 顶部展示图" width="100%" />

<br/>

[![CI](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml)
[![GitHub Stars](https://img.shields.io/github/stars/Redemrtion/manuscript-format-skill?style=flat&color=0F172A)](https://github.com/Redemrtion/manuscript-format-skill/stargazers)
[![License: MIT](https://img.shields.io/badge/License-MIT-0F172A.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-0070C0.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-0F172A.svg)](./SKILL.md)

**[English](./README.md)** · **简体中文**

[30 秒快速上手](#-30-秒快速上手) · [全景效果对比](#-全景效果展示) · [解决哪些痛点](#-为什么做-manuscript-format-skill) · [实操 Prompt](#-ai-agent-实操-prompt-示例) · [9 项可选模块](#-按需启用的-9-项可选扩展模块) · [完整规范](./references/spec_zh_en.md)

</div>

> [!NOTE]
> **自用分享说明** — 这个项目最初是为了解决我自己日常写中英文论文和报告时「AI 每次生成的 Word 格式太花哨、公式和三线表总要手动返工」的痛点，一点点对照正式排版标准打磨出的自用 Skill。现已彻底脱敏整理并开源分享，希望能帮到同样被 Word 排版折磨的朋友——所有样式参数完全透明开放，非常欢迎直接自用、Fork 或按你所在学校/目标期刊的要求自由魔改！

---

## ⚡ 30 秒快速上手

### 方式一：安装为 AI Agent Skill（推荐）

```bash
# Google Antigravity（Linux / macOS 全局生效）
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.gemini/config/skills/manuscript-format-skill

# Google Antigravity（Windows PowerShell 全局生效）
git clone https://github.com/Redemrtion/manuscript-format-skill.git "$env:USERPROFILE\.gemini\config\skills\manuscript-format-skill"

# Claude Code（Linux / macOS 全局生效）
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.claude/skills/manuscript-format-skill
```

进入目录安装 Python 依赖：

```bash
cd manuscript-format-skill
pip install -r requirements.txt
# Windows 可选（如需自动调用 WPS/Word COM 刷新全部动态域并导出高清 PNG 视觉复核）：
pip install pywin32
```

完成后无需再反复粘贴排版要求，直接用自然语言让 AI 写论文/改格式即可自动触发 [SKILL.md](./SKILL.md)。

### 方式二：命令行直接使用（Python CLI）

```bash
# 1. 从 JSON 规范生成中文 / 英文标准 Word
python scripts/paper_docx_builder.py --mode zh --input spec_zh.json --output report_zh.docx
python scripts/paper_docx_builder.py --mode en --input spec_en.json --output report_en.docx

# 2. 中英文双向格式一键互转（ZH <-> EN）
python scripts/convert_zh_en.py --input report_zh.docx --output report_en.docx --to en
python scripts/convert_zh_en.py --input report_en.docx --output report_zh.docx --to zh --header-left "论文/报告"

# 3. 自动化 XML + 版面质检
python scripts/verify_docx.py --input report_zh.docx --mode zh --update-fields --render-dir ./previews
python scripts/verify_docx.py --input report_zh.docx --mode zh --skip-wps   # macOS / Linux / CI
```

---

## 🖼️ 全景效果展示

> 以下展示图均由本仓库脚本生成的 `.docx` **直接导出渲染所得**，无任何手动修图。

### 1. 中文花哨乱稿 → 规范中文成稿（改造前 vs 改造后双页全景）

彻底清除蓝色微软雅黑标题、浅蓝底纹总结框、普通文本斜体变量（`Q_gen`、`T_max`）、手敲公式与蓝底斑马纹跨页网格表；自动重构为固定双线页眉（`STYLEREF 1`）、全尺寸原生 OMML 分式（正体 `Δ` 算符 + 斜体变量）、300 DPI 黑白柱线图配双语题注，以及统一 **`0.55 cm`** 行高纯三线表。

<img src="./docs/assets/compare_zh_before_after.png" alt="中文花哨乱稿改造前与规范双页成稿对比" width="100%" />

### 2. 英文花哨乱稿 → 期刊级英文投稿版（改造前 vs 改造后双页全景）

将杂乱的 Calibri 蓝字草稿重排为标准英文投稿排版：A4（`2.54 / 3.175 cm`）、Times New Roman、双栏全框 `Nomenclature` / `Abbreviations`、`10.5 pt` 原生 OMML 公式与表头变量、正体化学式下标（$\text{H}_2\text{O}$、$\text{H}_2$、$\text{O}_2$）、可点击标准蓝（`#0070C0`）交叉引用、`0.55 cm` 三线表以及 `Acknowledge` 后独立分页接 `Reference`。

<img src="./docs/assets/compare_en_before_after.png" alt="英文花哨乱稿改造前与期刊级英文双页成稿对比" width="100%" />

### 3. 中英文全文翻译与格式同步双向转换（`ZH ↔ EN`）

同一篇论文在**中英文两套完整规范**下的同步对照：正文、图表坐标标签、双语/单语题注、表头变量、页边距、页眉页脚、OMML 公式字号（`12 pt ↔ 10.5 pt`）与交叉引用色值（`#000000 ↔ #0070C0`）全部同步对齐。*（配合 AI Agent 可一键完成“翻译 + 格式重构”，也可通过 `convert_zh_en.py` 单独执行纯格式互转。）*

<img src="./docs/assets/compare_zh_en_bilingual.png" alt="同一篇论文中文标准版与英文投稿版（语言与格式同步转换）对比" width="100%" />

### 4. 按需启用的 9 项学位论文 / 长报告扩展模块全景

默认中英文模板保持精简不含以下页面；当你需要完整学位论文或正式长报告时，可按需自由组合启用全部 **9 项内置扩展模块**（中英文封面、原创性声明与使用授权书页、纯宋体自动目录、自动插图索引、自动表格索引、附录、致谢、学术论文和科研成果目录）：

<img src="./docs/assets/showcase_optional_modules.png" alt="9 项按需启用学位论文扩展模块 8 联全景图" width="100%" />

---

## 🎯 为什么做 `manuscript-format-skill`？

| AI 生成 Word 的高频痛点 | `manuscript-format-skill` 的确定性约束 |
| :--- | :--- |
| 彩色标题、浅蓝底纹总结框、斑马纹网格表 | **严格零花哨风格**：全局纯黑白灰学术排版，零单元格底纹，数据三线表零竖线 |
| 正文用普通斜体 `Q_in`/`T_max` 充当变量，与公式字形割裂 | **100% 原生 OMML（`Cambria Math`）** 覆盖正文行内、符号表、表头变量与独立公式（普通斜体变量为 `0`）；化学式（$\text{CO}_2$、$\text{H}_2\text{O}$、$\text{LiFePO}_4$）正体下标，大写希腊算符（$\mathrm{\Delta} p$、$\mathrm{\Delta} T_{\max}$）正体 |
| 独立公式里的分式分子分母被压扁变小 | 原生 `<m:oMathPara><m:eqArr>` + `smallFrac="0"` + 右对齐括号编号 `(1)` / `(2.1)`，分式保持完整显示字号 |
| 中英文表格行高不统一，Word/WPS 打开漂移 | 强制写入 `<w:adjustLineHeightInTable/>` + `compatibilityMode="15"`，中英文数据三线表统一精确 **`0.55 cm`（`15.6 pt`）** 单行行高 |
| 自动更新中文目录/图表索引时混入黑体或错乱字号 | 标题与题注采用纯样式继承（零运行级 `<w:rPr>` 覆盖），保证目录、插图索引、表格索引 **100% 纯宋体 `12 pt`** |
| 中文换章后一级标题距顶高度不一致、页眉制表位溢出 | 强制 `WD_SECTION.NEW_PAGE` 分节换章（全部首行一级标题精确对齐 `139.37 pt`）+ 定宽双底线页眉表 + `{ STYLEREF 1 }` 自动章名 |
| 中英文稿件互转格式必须推倒重排 | 中英文共享 **19 个统一语义样式（`Acad*` + `Heading 1–4`）**，一条命令完成 **`ZH ↔ EN`** 结构级格式重构 |

### 内置自动化格式质检门禁（`verify_docx.py`）

每次生成或转换后自动执行 XML 与版面核验，拦截所有隐蔽格式回退：

```text
# 改造前（花哨乱稿）— 自动检出 15 项格式违规：
ISSUES FOUND:
  1. settings.xml missing <w:adjustLineHeightInTable/>
  3. styles.xml docDefaults/pPrDefault is non-empty (leaks 1.15x/after spacing)
  8. Found 2 non-OMML plain-text italic runs: ['Q_gen', 'T_max']
  9. Disallowed text colors found: ['1F4E79', '2F5496', 'FFFFFF']
 10. Found 19 shaded table cells (zero shading required)
 11-15. Margin mismatches (top / bottom / left / right / gutter)

# 改造后（经 manuscript-format-skill 重排）— 零缺陷通过：
XML summary: {'plain_italic_runs': 0, 'sections': 6, 'omath_para': 2, 'omath_total': 57, 'tables': 4}
WPS/PDF summary: {'fields': 9, 'pages': 8, 'pdf_links': 5, 'zh_top_h1_baselines': [(3, 139.37, ...)]}
VERIFY_PASS=True (0 issues)
```

---

## 🧭 工作流架构与兼容客户端

```mermaid
flowchart LR
    A["选题大纲 / 现有乱稿 .docx"] --> B["paper_docx_builder.py<br/>(zh / zh-thesis / en)"]
    A2["已有中文或英文规范 .docx"] --> C["convert_zh_en.py<br/>(ZH ↔ EN 格式互转)"]
    B --> D["verify_docx.py<br/>XML + 域刷新 + 版面质检"]
    C --> D
    D --> E["可直接提交的规范 .docx<br/>(0 Issues + PNG 视觉复核)"]
```

| 客户端 / 运行环境 | 放置路径 | 支持方式 |
| :--- | :--- | :---: |
| **Google Antigravity（全局 / 单项目）** | `~/.gemini/config/skills/manuscript-format-skill/` 或 `.agent/skills/` | 原生自动发现（`SKILL.md`） |
| **Claude Code** | `~/.claude/skills/manuscript-format-skill/` 或 `.claude/skills/` | 原生自动发现（`SKILL.md`） |
| **Cursor / Codex / OpenClaw** | 对应工具配置的 `skills/manuscript-format-skill/` 目录 | 原生自动发现（`SKILL.md`） |
| **独立 Python CLI** | 任意 Windows / macOS / Linux 的 Python 3.9+ 环境 | 原生命令行 |

---

## 💬 AI Agent 实操 Prompt 示例

| 使用场景 | 可直接复制使用的自然语言指令 |
| :--- | :--- |
| **① 从零生成（中/英文）** | “请用 `manuscript-format-skill`，以《xxx》为题从零生成一份标准中文（或英文）报告 Word，包含原生 OMML 公式、300 DPI 黑白图、`0.55 cm` 三线表、可点击交叉引用和参考文献。” |
| **② 已有乱稿整理重排** | “帮我用 `manuscript-format-skill` 重排 `草稿.docx`：去掉所有蓝字标题、底纹框和网格竖线，把数学变量全部转为原生 OMML，数据表改为 `0.55 cm` 三线表，并用 `verify_docx.py` 核验通过。” |
| **③ 中文转英文** | “把 `中文报告.docx` 翻译成地道学术英文，并按 `manuscript-format-skill` 的英文版规范重新排版输出。” |
| **④ 英文转中文** | “将 `paper_en.docx` 转换成中文论文报告格式，启用 `论文/报告` 双线页眉，并将公式字号统一调整为 `12 pt`。” |
| **⑤ 按需启用学位论文模块** | “按 `manuscript-format-skill` 生成中文学位论文初稿，额外加入中英文封面、原创性声明及使用授权书页、自动目录、插图索引、表格索引、附录 A、致谢和学术论文与科研成果目录，页眉左侧改为‘XX 大学博士学位论文’。” |

---

## 🧩 按需启用的 9 项可选扩展模块

<details>
<summary><strong>点击展开查看 9 项可选模块及对应 JSON 启用键（默认关闭）</strong></summary>

| 序号 | 可选模块 | JSON 启用键 | 字体、字号与段落规范 |
| :-: | :--- | :--- | :--- |
| 1 | **中文封面** | `cover_zh` | 无页眉无页码；题头宋体小二（`18 pt`）居中，主标题宋体二号（`22 pt`）加粗居中，信息栏黑体/宋体四号（`14 pt`）对齐，日期四号加粗居中，可选徽标 |
| 2 | **英文封面** | `cover_en` | 无页眉无页码；学位行 TNR 四号（`14 pt`）加粗，英文标题小二（`18 pt`）加粗，Author/Supervisor 与底部单位日期三号（`16 pt`）居中 |
| 3 | **原创性声明与使用授权书** | `declaration` | 无页眉无页码单页排布；黑体三号（`16 pt`）双标题，宋体小四（`12 pt`、`24 pt` 行距）正文与保密复选框，宋体四号（`14 pt`）单/双人签名对齐栏 |
| 4 | **自动目录** | `include_toc` | 罗马页码 + 双线页眉；`TOC \o "1-3" \h \z \u` 自动域，纯宋体+TNR `12 pt`（`目录 1` 加粗段前 `6 pt`，`目录 2/3` 常规左缩进 `2/4 字符`） |
| 5 | **插图索引** | `list_of_figures` | 自动抓取全部 `AcadFigCaption`（`TOC \h \z \t "AcadFigCaption,4"`），纯宋体 `12 pt` 常规不加粗，段前 `6 pt` |
| 6 | **表格索引** | `list_of_tables` | 自动抓取全部 `AcadTblCaption`（`TOC \h \z \t "AcadTblCaption,5"`），纯宋体 `12 pt` 常规不加粗，段前 `6 pt` |
| 7 | **附录** | `appendices` | 接参考文献后新节起页（`附录 A ...` 一级标题、`A.1` 二级标题），完整支持正文、原生 OMML 公式、插图与三线表并自动入目录 |
| 8 | **致谢** | `acknowledge` | 新节起页（`致　谢` 一级标题 + `AcadBody` 正文）；英文版置于分页符 + `Reference` 之前 |
| 9 | **学术论文和科研成果目录** | `achievements` | 末节起页（`Heading 1` + 黑体 `12 pt` 加粗分类小标题 + `AcadReference` 连续编号悬挂缩进条目） |

</details>

<details>
<summary><strong>点击展开完整目录结构与 5 大类端到端测试命令</strong></summary>

```text
manuscript-format-skill/
├── SKILL.md                          # Agent Skill 主清单（触发规则、约束与工作流）
├── README.md                         # English README（GitHub 默认首页）
├── README_CN.md                      # 简体中文说明文档
├── LICENSE                           # MIT 开源协议
├── requirements.txt                  # Python 依赖清单
├── .github/workflows/ci.yml          # GitHub Actions 自动 CI（双模板核验 + 5 大类测试）
├── references/
│   └── spec_zh_en.md                 # 完整中英文对照排版规范（含 9 项可选模块）
├── resources/
│   ├── 论文报告模板_中文版.docx        # 脱敏自说明中文标准模板
│   └── 论文报告模板_英文版.docx        # 脱敏自说明英文标准模板
├── scripts/
│   ├── paper_docx_builder.py         # 核心 OOXML 构建引擎（zh / zh-thesis / en + 9 项扩展模块）
│   ├── convert_zh_en.py              # 中英文双向格式互转脚本
│   └── verify_docx.py                # XML + WPS/PDF 自动质检门禁
├── docs/assets/                      # 顶部 Hero 图 + 4 组高清多页全景对比图
└── tests/
    ├── README.md                     # 5 大类端到端测试说明
    └── run_all_tests.py              # 覆盖 ①–⑤ 全场景的自包含测试脚本
```

一键复现全部 5 大类端到端测试（从零生成中/英、乱稿清洗中/英、中转英、英转中、9 项可选扩展模块全集）：

```bash
python tests/run_all_tests.py            # Windows + WPS（全量 XML + COM 刷新域 + PDF 核验）
python tests/run_all_tests.py --skip-wps # Linux / macOS / CI（跨平台纯 XML 核验）
```

</details>

---

## 🛠️ 自定义魔改与常见问题

<details>
<summary><strong>如何按自己学校或期刊的要求调整页眉、页边距或字体？</strong></summary>

- 页眉左侧文字随时可通过 `--header-left "你的页眉文字"`（或在对话中直接说明）自由替换；
- 页边距、字体族、各级标题字号与行距集中在 [scripts/paper_docx_builder.py](./scripts/paper_docx_builder.py) 的 `apply_page_setup()` 与 `register_canonical_styles()` 中（生成脚本和 `ZH ↔ EN` 互转脚本共用这两处配置），同步更新 [scripts/verify_docx.py](./scripts/verify_docx.py) 里的对应页边距校验值即可。

</details>

<details>
<summary><strong>macOS / Linux 没有安装 Word 或 WPS 可以运行吗？</strong></summary>

完全可以。文档生成（`paper_docx_builder.py`）、双向互转（`convert_zh_en.py --no-wps-update`）及全量 OOXML 核验（`verify_docx.py --skip-wps`）均为纯 Python 实现，并已在 GitHub Actions 的 Ubuntu 环境中持续通过自动测试。生成的 `.docx` 在任意电脑用 Word 或 WPS 打开后按一次 `Ctrl+A` → `F9` 即可自动刷新全部动态页码与目录。

</details>

---

## 🤝 参与贡献与开源协议

本项目本就是自用沉淀顺手分享，**非常欢迎提 Issue、PR 或分享你适配其他院校/期刊的样式分支**；如果它帮你省下了不少改 Word 格式的时间，欢迎顺手点个 ⭐ Star！

基于 [MIT License](./LICENSE) 开源。
