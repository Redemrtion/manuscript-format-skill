# manuscript-format-skill

[![CI](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/Redemrtion/manuscript-format-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-black.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-black.svg)](./SKILL.md)

[English Documentation](./README_EN.md) | [完整中英文排版规范](./references/spec_zh_en.md) | [Skill 定义文件](./SKILL.md)

**`manuscript-format-skill`** 是一套面向 AI Agent（Antigravity / Claude Code / Cursor / Codex）与 Python CLI 的**中英文论文与报告 Word（`.docx`）标准化排版 Skill 与工具链**。

它彻底解决 AI 生成 Word 文档常见的痛点：**花哨配色与底纹、行距段距错乱、普通文本斜体冒充公式符号、独立公式分式被压扁、三线表行高不一、中文换章顶距飘移、自动目录混入黑体、中英文排版无法互转**。

---

## 核心特性

- **零花哨克制风格**：全局黑白灰学术排版，禁止彩色标题、底纹文本框、表格底纹与数据表竖线，开箱即符合正式论文/技术报告投稿与提交标准。
- **100% 原生 OMML 公式与符号统一**：正文行内变量、符号表、表头变量与独立公式全部采用原生 Office Math（`Cambria Math`，中文 `12 pt` / 英文 `10.5 pt`），大写希腊算符（如 $\mathrm{\Delta} p$、$\mathrm{\Delta} T_{\max}$）正体、变量斜体、化学式（$\text{CO}_2$、$\text{H}_2\text{O}$、$\text{LiFePO}_4$）纯正体下标，独立公式分式保持完整显示字号不压缩。
- **统一 `0.55 cm` 三线表与双语题注**：中英文数据表统一单行行高 **`0.55 cm`（`15.6 pt`）**，中文配双语图题/表题，英文配标准单行题注，全部采用 Word 原生 `SEQ` 编号域与书签。
- **原生动态交叉引用与双线页眉**：图表与章节引用采用可点击 `REF` / `HYPERLINK` 域（中文纯黑无下划线、英文标准蓝 `#0070C0` 无下划线，公式引用保持纯黑无链接）；中文页眉采用固定宽度双底线表 + `STYLEREF 1` 自动章名，杜绝 WPS/Word 制表位溢出与一级标题顶距偏移。
- **中英文双向格式互转（`ZH ↔ EN`）**：中英文共享 19 个语义样式（`Acad*` + `Heading 1–4`），支持一键重构页边距、分节符、页眉页脚、符号表/三线表、OMML 字号（`12 pt ↔ 10.5 pt`）与引用颜色（`#000000 ↔ #0070C0`）。
- **9 项按需启用的可选扩展模块**：默认模板保持精简，使用者提出需求时可按需自由组合加入：**目录（纯宋体规范）、中文封面、英文封面、学位论文原创性声明及使用授权书页、插图索引、表格索引、附录、致谢、学术论文和科研成果目录**。
- **自动化 XML + 版面质检门禁（`verify_docx.py`）**：自动拦截花哨色值、表格底纹、普通文本斜体变量、页边距偏差、表内行高不符、标题运行级黑体泄漏至目录、一级标题顶距不一致等问题，并支持刷新域与导出高清逐页 PNG 供视觉复核。

---

## 效果对比

### 1. 花哨乱稿一键清洗 → 标准中文/英文规范报告

| 改造前（典型花哨乱稿） | 改造后（经 `manuscript-format-skill` 规范重排） |
| :---: | :---: |
| ![中文乱稿改造前](./docs/assets/before_messy_zh.png) | ![中文规范成稿改造后](./docs/assets/after_clean_zh.png) |
| ![英文乱稿改造前](./docs/assets/before_messy_en.png) | ![英文规范成稿改造后](./docs/assets/after_clean_en.png) |

### 2. 按需启用可选模块（自动目录 / 图表索引 / 封面 / 声明 / 附录 / 成果目录）

<p align="center">
  <img src="./docs/assets/optional_toc_zh.png" alt="纯宋体规范自动目录效果" width="460"/>
</p>

---

## 目录结构

```text
manuscript-format-skill/
├── SKILL.md                          # Agent Skill 主清单（触发说明与工作流）
├── README.md                         # 中文说明文档
├── README_EN.md                      # English README
├── LICENSE                           # MIT License
├── requirements.txt                  # Python 依赖清单
├── references/
│   └── spec_zh_en.md                 # 完整中英文对照 Word 排版规范（含 9 项可选模块）
├── resources/
│   ├── 论文报告模板_中文版.docx        # 脱敏自说明中文标准模板
│   └── 论文报告模板_英文版.docx        # 脱敏自说明英文标准模板
├── scripts/
│   ├── paper_docx_builder.py         # 核心生成器（支持 zh / zh-thesis / en 与 9 项可选模块）
│   ├── convert_zh_en.py              # 中英文双向格式互转脚本
│   └── verify_docx.py                # XML + WPS/PDF 自动核验与截图导出脚本
├── docs/
│   └── assets/                       # README 展示对比图
└── tests/
    ├── README.md                     # 5 大类测试说明
    └── run_all_tests.py              # 覆盖 ①–⑤ 全部 5 类场景的端到端测试脚本
```

---

## 安装与接入

### 1. 安装 Python 依赖

```bash
pip install -r requirements.txt
# Windows 如需自动调用 WPS/Word COM 刷新域并导出 PDF/PNG，额外安装：
pip install pywin32
```

### 2. 一键安装为 Agent Skill

```bash
# Google Antigravity（全局生效，Linux / macOS）
git clone https://github.com/Redemrtion/manuscript-format-skill.git ~/.gemini/config/skills/manuscript-format-skill

# Google Antigravity（全局生效，Windows PowerShell）
git clone https://github.com/Redemrtion/manuscript-format-skill.git "$env:USERPROFILE\.gemini\config\skills\manuscript-format-skill"
```

- **单项目生效（Antigravity）**：克隆到 `<项目根目录>/.agent/skills/manuscript-format-skill/`
- **Claude Code / Cursor / Codex**：克隆到对应工具的 `skills/manuscript-format-skill/` 目录即可自动识别。

---

## 快速使用

### 场景示例（向 AI Agent 直接下达自然语言指令）

- **① 从零生成**：“请按中文/英文论文报告规范，以《xxx》为题从零生成一份标准 Word 报告，包含三线表、公式与参考文献。”
- **② 已有乱稿整理**：“帮我把这份格式很花哨的中文/英文 Word 草稿按规范彻底重排，去掉底纹和彩色标题，统一原生公式符号与三线表。”
- **③ 中文转英文**：“把这份中文 Word 转换成英文版格式（或先翻译成地道学术英文再按英文版规范排版）。”
- **④ 英文转中文**：“把这份英文论文转成中文版格式（或翻译后按中文版规范排版）。”
- **⑤ 按需添加扩展模块**：“在中文规范基础上，额外加入中英文封面、原创性声明与使用授权书、自动目录、插图索引、表格索引、附录 A、致谢和学术论文与科研成果目录，页眉左侧改为‘XX 大学博士学位论文’。”

### 命令行直接调用

```bash
# 查看完整 JSON 输入 Schema（含 9 项可选模块说明）
python scripts/paper_docx_builder.py --schema

# 从 JSON 生成中文 / 英文标准 Word
python scripts/paper_docx_builder.py --mode zh --input spec_zh.json --output out_zh.docx
python scripts/paper_docx_builder.py --mode en --input spec_en.json --output out_en.docx

# 启用扩展模块与自定义页眉（如学位论文 / 长报告）
python scripts/paper_docx_builder.py --mode zh-thesis --header-left "自定义页眉" --input thesis.json --output thesis.docx

# 中英文双向格式互转
python scripts/convert_zh_en.py --input out_zh.docx --output out_zh_to_en.docx --to en
python scripts/convert_zh_en.py --input out_en.docx --output out_en_to_zh.docx --to zh --header-left "论文/报告"

# 自动化格式质检（Windows 带 WPS 刷新域并导出 PNG）
python scripts/verify_docx.py --input out_zh.docx --mode zh --update-fields --render-dir ./previews
# 跨平台纯 XML 质检（无需 WPS/Word）
python scripts/verify_docx.py --input out_zh.docx --mode zh --skip-wps
```

---

## 5 大类端到端自动化测试

内置 [tests/run_all_tests.py](./tests/run_all_tests.py) 覆盖全部 5 类真实场景：

1. **① 从零生成**：中文版 & 英文版从零构建；
2. **② 乱稿整理**：中文花哨乱稿清洗 + 英文花哨乱稿清洗（自动检出原稿全部违规项，输出 `0 issues`）；
3. **③ 中文转英文**：纯格式转换 + 完整双语翻译投稿版；
4. **④ 英文转中文**：纯格式转换 + 完整双语翻译中文版；
5. **⑤ 可选扩展模块全集**：一次性组合测试全部 9 项可选模块（中英文封面、原创性声明及使用授权书、自动目录、插图索引、表格索引、附录、致谢、学术论文和科研成果目录）。

```bash
# 完整运行（Windows + WPS 环境自动刷新所有目录/索引/交叉引用域并核验版面）
python tests/run_all_tests.py

# Linux / macOS 或无 WPS 环境（运行全部构建、转换与 XML 质检）
python tests/run_all_tests.py --skip-wps
```

---

## License

MIT License — 详见 [LICENSE](./LICENSE)。
