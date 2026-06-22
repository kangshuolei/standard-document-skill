# standard-document-skill

生成、格式化、检查校正符合**中文排版规范**的 Word 文档（.docx）的 [ZCode](https://z.ai) Skill。

> 也兼容遵循 [Agent Skills](https://agentskills.io) 开放规范（SKILL.md）的其他 Agent 工具，如 Claude Code、Cursor、Codex 等。

## 这个 Skill 能做什么

| 场景 | 命令/方式 | 说明 |
|------|----------|------|
| 从零创建文档 | `create_doc.py --outline outline.json` | 用 JSON 大纲生成规范 docx |
| 格式化已有内容 | `format_content.py --input content.md` | Markdown/文本 → 规范 docx |
| 套用空白模板 | 复制 `assets/blank-template.docx` | 在 Word 里直接填内容 |
| 检查并校正 | `check_doc.py doc.docx [--fix]` | 检测规范问题，可自动修正 |

## 排版规范

| 元素 | 规范 |
|------|------|
| 中文字体 | 微软雅黑（标题用黑体） |
| 英文字体 | Times New Roman |
| 字体颜色 | 纯黑（#000000） |
| 正文字号 | 小四 12pt，首行缩进 2 字符，1.5 倍行距，两端对齐 |
| 表格 | 五号 10.5pt（比正文小一号），单倍行距，单元格垂直居中 |
| 项目符号 | 两端对齐 + 1.5 倍行距 + 段前后 0（无首行缩进） |
| 题注 | 套用 **Caption 题注样式**；表注在表上方，图注在图下方；**STYLEREF（章节号）+ SEQ 域**自动编号，格式为 `表X-X` / `图X-X`（如 表3-1） |

题注采用真正的 Word 题注样式（含 `STYLEREF` + `SEQ` 域 + `fldChar separate`），可在 Word「引用 → 交叉引用」中引用，增删表/章后按 **F9** 自动更新编号。

## 安装

### 方式 A：手动安装（ZCode）

```bash
# 1. 下载或 clone 本仓库
git clone https://github.com/kangshuolei/standard-document-skill.git

# 2. 复制到 ZCode skills 目录
cp -r standard-document-skill ~/.zcode/skills/standard-document
```

### 方式 B：用 skill-installer（如有）

```bash
# 从 zip 安装
zcode skill install standard-document-skill.zip
```

### 方式 C：其他 Agent 工具

将本目录放到对应工具的 skills 目录下即可（遵循 Agent Skills 开放规范）。

## 首次使用

```bash
# 检查环境（python-docx 依赖）
bash scripts/setup.sh
```

## 使用示例

### 创建文档

```bash
python3 scripts/create_doc.py --outline outline.json --output out.docx
```

`outline.json` 示例：
```json
{
  "title": "文档标题",
  "sections": [
    {
      "heading": "一、概述",
      "level": 1,
      "paragraphs": ["正文段落……"],
      "tables": [
        {"caption": "对比表", "header": ["项", "值"], "rows": [["A", "1"]]}
      ]
    }
  ]
}
```

### 检查并修正现有文档

```bash
# 仅检查
python3 scripts/check_doc.py path/to/doc.docx

# 自动修正（字体、字号、行距、对齐、缩进、题注）
python3 scripts/check_doc.py path/to/doc.docx --fix

# 修正并升级为章节编号题注（表X-X / 图X-X）
python3 scripts/check_doc.py path/to/doc.docx --fix --chapter-caption
```

## 目录结构

```
standard-document/
├── SKILL.md              # Skill 入口（Agent 读取的指令）
├── scripts/
│   ├── doc_style.py      # 核心样式库（被所有脚本复用）
│   ├── create_doc.py     # 场景1：从 JSON 大纲创建
│   ├── format_content.py # 场景2：格式化 Markdown/文本
│   ├── check_doc.py      # 场景4：检查并校正
│   └── setup.sh          # 环境检查
├── assets/
│   └── blank-template.docx  # 空白规范模板
├── references/
│   └── format-spec.md       # 深入规范参考
└── agents/
    └── openai.yaml          # Agent 接口配置
```

## 核心 API（`doc_style.py`）

| 函数 | 作用 |
|------|------|
| `new_document()` | 新建文档，预设 Normal + Caption 样式 |
| `configure_page(doc)` | A4 页面 + 页边距 |
| `set_run_fonts(run, ...)` | 设置中英双字体 + 纯黑色 |
| `add_body_paragraph(doc, text)` | 添加规范正文段落 |
| `add_bullet_paragraph(doc, text)` | 添加项目符号段落 |
| `add_heading_custom(doc, text, level)` | 添加标题（黑体/TNR） |
| `setup_heading_numbering(doc)` | 配置 Heading 多级列表自动编号（1./1.1/1.1.1） |
| `ensure_caption_style(doc)` | 确保存在规范的 Caption 题注样式（居中、纯黑） |
| `add_chapter_caption(doc, kind, text)` | 添加章节编号题注（表X-X） |
| `add_caption(doc, kind, text)` | 添加简单编号题注（表 N） |
| `style_table(table)` | 统一表格字号五号、垂直居中 |

## 技术要点

- **题注域结构**：`fldChar(begin) → instrText → fldChar(separate) → 结果 → fldChar(end)`，`separate` 不可省略（否则序号不显示）
- **章节编号题注**：`STYLEREF 1 \n`（取 Heading 1 编号）+ `SEQ 表 \* ARABIC`（章内序号），依赖标题多级列表自动编号
- **中文字体**：必须同时设置 `w:ascii`（英文字体）和 `w:eastAsia`（中文字体），否则中文不生效

## 依赖

- Python 3.8+
- [python-docx](https://python-docx.org/) >= 0.8.11（`pip install python-docx`）

## 许可证

[MIT](LICENSE)
