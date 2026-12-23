<div align="center">

# manuscript-format-skill

**零花哨、可互转的中英文论文与报告 Word（`.docx`）标准化排版 Agent Skill 与工具链**

[![CI](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-black.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-black.svg)](./SKILL.md)

**[English](./README.md)** | **简体中文**

[前后效果对比](#-前后效果对比) · [快速安装](#-安装与接入) · [实操 Prompt 示例](#-ai-agent-实操-prompt-示例) · [9 项可选扩展模块](#-按需启用的-9-项可选扩展模块) · [完整排版规范](./references/spec_zh_en.md)

</div>

---

> **自用分享说明**：本项目最初是为了解决我自己日常用 AI 写中英文论文和报告时「每次生成的 Word 格式都很花哨、公式和三线表总要手动返工」的痛点，逐项对照标准文档打磨出的自用 Skill。现已彻底脱敏整理后开源分享，希望能帮到同样被 Word 排版折磨的朋友——所有样式参数完全透明开放，欢迎直接自用、Fork 或按你所在学校/目标期刊的要求自由微调！

---

## 为什么做 `manuscript-format-skill`？

大模型写技术内容很强，但直接输出的 `.docx` 往往逃不开“蓝字花哨标题 + 底纹框 + 假斜体公式 + 压扁分式 + 参差不齐表格”，改格式比写正文还累。`manuscript-format-skill` 用确定性 OOXML 构建引擎 + 双向互转脚本 + 自动质检门禁，把这些高频坑一次性封死：

| 常见 AI 生成 Word 痛点 | `manuscript-format-skill` 的规范约束 |
| :--- | :--- |
| 彩色标题、浅蓝底纹总结框、斑马纹网格表 | **严格零花哨风格**：全局纯黑白灰学术排版，零单元格底纹，数据三线表零竖线 |
| 正文用普通斜体 `Q_in`/`T_max` 充当变量，与公式字形割裂 | **100% 原生 OMML（`Cambria Math`）** 覆盖正文行内、符号表、表头变量与独立公式（普通斜体变量为 `0`）；化学式（$\text{CO}_2$、$\text{H}_2\text{O}$、$\text{LiFePO}_4$）正体下标，大写希腊算符（$\mathrm{\Delta} p$、$\mathrm{\Delta} T_{\max}$）正体 |
| 独立公式里的分式分子分母被压缩变小 | 原生 `<m:oMathPara><m:eqArr>` + `smallFrac="0"` + 右对齐括号编号 `(1)` / `(2.1)`，分式保持完整显示字号 |
| 中英文表格行高不统一，Word/WPS 打开漂移 | 强制开启 `<w:adjustLineHeightInTable/>` + `compatibilityMode="15"`，中英文数据三线表统一精确 **`0.55 cm`（`15.6 pt`）** 单行行高 |
| 自动更新中文目录/图表索引时混入黑体或错乱字号 | 标题与题注采用纯样式继承（零运行级 `<w:rPr>` 覆盖），保证目录、插图索引、表格索引 **100% 纯宋体 `12 pt`** |
| 中文换章后一级标题距顶高度不一致、页眉制表位溢出 | 强制 `WD_SECTION.NEW_PAGE` 分节换章（全部首行一级标题精确对齐 `139.37 pt`）+ 定宽双底线页眉表 + `{ STYLEREF 1 }` 自动章名 |
| 中英文稿件互转格式必须推倒重排 | 中英文共享 **19 个统一语义样式（`Acad*` + `Heading 1–4`）**，一条命令完成 **`ZH ↔ EN`** 边距、分节、页眉页脚、符号表/三线表、OMML 字号（`12 pt ↔ 10.5 pt`）与引用色值（`#000000 ↔ #0070C0`）重构 |

---

## 前后效果对比

### 1. 花哨乱稿一键清洗 → 标准中文 / 英文规范文档

| 改造前（典型花哨乱稿） | 改造后（经 `manuscript-format-skill` 规范重排） |
| :---: | :---: |
| ![中文乱稿改造前](./docs/assets/before_messy_zh.png) | ![中文规范成稿改造后](./docs/assets/after_clean_zh.png) |
| ![英文乱稿改造前](./docs/assets/before_messy_en.png) | ![英文规范成稿改造后](./docs/assets/after_clean_en.png) |

### 2. 按需启用自动目录（纯宋体 12 pt 规范，零黑体泄漏）

<p align="center">
  <img src="./docs/assets/optional_toc_zh.png" alt="纯宋体规范自动目录效果" width="440"/>
</p>

---

## 整体工作流

```mermaid
flowchart LR
    A["选题大纲 / 现有乱稿 .docx"] --> B["paper_docx_builder.py<br/>(zh / zh-thesis / en)"]
    A2["已有中文或英文规范 .docx"] --> C["convert_zh_en.py<br/>(ZH ↔ EN 格式互转)"]
    B --> D["verify_docx.py<br/>XML + 域刷新 + 版面质检"]
    C --> D
    D --> E["可直接提交的规范 .docx<br/>(0 Issues + PNG 视觉复核)"]
```

---

## 兼容平台与客户端

| 客户端 / 使用方式 | 放置路径 | 自动发现 |
| :--- | :--- | :---: |
| **Google Antigravity（全局）** | `~/.gemini/config/skills/manuscript-format-skill/` | 自动加载（`SKILL.md`） |
| **Google Antigravity（单项目）** | `<项目根目录>/.agent/skills/manuscript-format-skill/` | 自动加载（`SKILL.md`） |
| **Claude Code** | `~/.claude/skills/manuscript-format-skill/`（或项目 `.claude/skills/`） | 自动加载（`SKILL.md`） |
| **Cursor / Codex / OpenClaw** | 放置于对应工具的 `skills/manuscript-format-skill/` 目录 | 自动加载（`SKILL.md`） |
| **独立 Python CLI** | 任意本地目录直接运行脚本（Windows / macOS / Linux） | 命令行 |

---

## 安装与接入

### 1. 克隆到 Agent Skills 目录

```bash
# Google Antigravity（Linux / macOS 全局生效）
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.gemini/config/skills/manuscript-format-skill

# Google Antigravity（Windows PowerShell 全局生效）
git clone https://github.com/Redemrtion/manuscript-format-skill.git "$env:USERPROFILE\.gemini\config\skills\manuscript-format-skill"

# Claude Code（Linux / macOS）
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.claude/skills/manuscript-format-skill
```

### 2. 安装 Python 依赖

```bash
cd manuscript-format-skill
pip install -r requirements.txt

# Windows 可选（如需自动调用 WPS/Word COM 刷新全部动态域并导出高清 PNG 复核）：
pip install pywin32
```

---

## AI Agent 实操 Prompt 示例

安装好后，直接用自然语言向 AI 提需求即可自动触发 [SKILL.md](./SKILL.md)：

- **① 从零生成（中/英文）**
  > “请用 `manuscript-format-skill`，以《xxx》为题从零生成一份标准中文（或英文）报告 Word，包含原生公式、三线表、动态交叉引用和参考文献。”
- **② 已有乱稿整理重排**
  > “帮我用 `manuscript-format-skill` 重排 `草稿.docx`：去掉所有蓝色标题、底纹框和网格竖线，把变量全部改为原生 OMML 公式，数据表改成 `0.55 cm` 三线表，并用 `verify_docx.py` 核验通过。”
- **③ 中文转英文（含翻译或纯格式转换）**
  > “把 `中文报告.docx` 翻译成地道学术英文，并按 `manuscript-format-skill` 的英文版规范重新排版输出。”
- **④ 英文转中文（含翻译或纯格式转换）**
  > “将 `paper_en.docx` 转换成中文论文报告格式，启用 `论文/报告` 双线页眉，并将公式字号统一调整为 `12 pt`。”
- **⑤ 按需组合启用学位论文扩展模块**
  > “按 `manuscript-format-skill` 生成完整中文学位论文初稿，额外加入中英文封面、原创性声明及使用授权书页、自动目录、插图索引、表格索引、附录 A、致谢和学术论文与科研成果目录，页眉左侧改为‘XX 大学博士学位论文’。”

---

## 按需启用的 9 项可选扩展模块

默认 `zh` 和 `en` 模板保持精简（标题 + 摘要 + 符号表 + 正文 + 参考文献），**不包含**多余前后置页；当使用者明确提出需求时，可按需自由组合启用以下 9 项模块（全部脱敏并支持自定义单位/内容）：

<details>
<summary><strong>点击展开查看 9 项可选模块及对应 JSON 启用键</strong></summary>

| 序号 | 可选模块 | JSON 启用键 | 字体、字号与段落规范 |
| :-: | :--- | :--- | :--- |
| 1 | **中文封面** | `cover_zh` | 无页眉无页码；题头宋体小二（`18 pt`）居中，主标题宋体二号（`22 pt`）加粗居中，信息栏黑体/宋体四号（`14 pt`）对齐，日期四号加粗居中，可选徽标 |
| 2 | **英文封面** | `cover_en` | 无页眉无页码；学位行 TNR 四号（`14 pt`）加粗，英文标题小二（`18 pt`）加粗，Author/Supervisor 与底部单位日期三号（`16 pt`）居中 |
| 3 | **原创性声明与使用授权书** | `declaration` | 无页眉无页码单页排布；黑体三号（`16 pt`）双标题，宋体小四（`12 pt`、`24 pt` 行距）正文与保密复选框，宋体四号（`14 pt`）单/双人签名对齐栏 |
| 4 | **自动目录** | `include_toc` | 罗马页码 + 双线页眉；`TOC \o "1-3" \h \z \u` 自动域，纯宋体+TNR `12 pt`（`目录 1` 加粗段前 `6 pt`，`目录 2/3` 常规左缩进 `2/4 字符`） |
| 5 | **插图索引** | `list_of_figures` | 自动抓取全部 `AcadFigCaption`（`TOC \h \z \t "AcadFigCaption,4"`），纯宋体 `12 pt` 常规不加粗，段前 `6 pt` |
| 6 | **表格索引** | `list_of_tables` | 自动抓取全部 `AcadTblCaption`（`TOC \h \z \t "AcadTblCaption,5"`），纯宋体 `12 pt` 常规不加粗，段前 `6 pt` |
| 7 | **附录** | `appendices` | 接参考文献后新节起页（`附录 A ...` 一级标题、`A.1` 二级标题），完整支持正文、公式、插图与三线表并自动入目录 |
| 8 | **致谢** | `acknowledge` | 新节起页（`致　谢` 一级标题 + `AcadBody` 正文）；英文版置于分页符 + `Reference` 之前 |
| 9 | **学术论文和科研成果目录** | `achievements` | 末节起页（`Heading 1` + 黑体 `12 pt` 加粗分类小标题 + `AcadReference` 连续编号悬挂缩进条目） |

</details>

---

## 命令行直接调用与端到端测试

```bash
# 查看完整 JSON 输入 Schema（含 9 项可选模块）
python scripts/paper_docx_builder.py --schema

# 生成中文 / 英文 / 带扩展模块的长报告或学位论文
python scripts/paper_docx_builder.py --mode zh --input spec_zh.json --output report_zh.docx
python scripts/paper_docx_builder.py --mode en --input spec_en.json --output report_en.docx
python scripts/paper_docx_builder.py --mode zh-thesis --header-left "自定义页眉" --input thesis.json --output thesis.docx

# 中英文双向格式互转
python scripts/convert_zh_en.py --input report_zh.docx --output report_en.docx --to en
python scripts/convert_zh_en.py --input report_en.docx --output report_zh.docx --to zh --header-left "论文/报告"

# 自动化质检（Windows + WPS 刷新域并导出 150 DPI 逐页 PNG）
python scripts/verify_docx.py --input report_zh.docx --mode zh --update-fields --render-dir ./previews
# 跨平台纯 XML 核验（Linux / macOS / CI）
python scripts/verify_docx.py --input report_zh.docx --mode zh --skip-wps

# 运行覆盖 ①–⑤ 全部 5 大类场景的自包含端到端测试套件
python tests/run_all_tests.py            # 完整运行（Windows + WPS）
python tests/run_all_tests.py --skip-wps # 跨平台纯 XML 运行
```

---

## 仓库目录结构

<details>
<summary><strong>点击展开查看完整文件树</strong></summary>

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
├── docs/assets/                      # README 前后对比与目录效果图
└── tests/
    ├── README.md                     # 5 大类测试说明
    └── run_all_tests.py              # 自包含 5 大类端到端测试脚本
```

</details>

---

## 自定义修改与常见问题

- **怎么按我自己的学校或期刊要求改页眉、边距、字体？**
  - 页眉左侧文字随时可通过 `--header-left "你的页眉文字"` 切换；
  - 页边距、标题字号、行距集中定义在 [scripts/paper_docx_builder.py](./scripts/paper_docx_builder.py) 的 `apply_page_setup()` 与 `register_canonical_styles()` 中（生成脚本和双向互转脚本共用这两处配置），同步更新 [scripts/verify_docx.py](./scripts/verify_docx.py) 对应阈值即可。
- **macOS / Linux 没有安装 Word 或 WPS 能用吗？**
  - 完全可以。文档生成、格式互转（`--no-wps-update`）与 XML 全量质检（`--skip-wps`）均为纯 Python 实现，已在 Ubuntu GitHub Actions CI 通过验证；生成的 `.docx` 在任意电脑用 Word 或 WPS 打开后按一次 `Ctrl+A` → `F9` 即可刷新全部动态页码与目录。
- **欢迎交流与魔改**：
  - 本项目本就是自用沉淀顺手分享，如果你改出了适合其他期刊或院校的样式分支，非常欢迎提 Issue 或 PR！

---

## License

基于 [MIT License](./LICENSE) 开源。
