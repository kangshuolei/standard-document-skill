---
name: standard-document
description: 生成、格式化、套用模板和检查校正符合中文排版规范的 Word 文档（.docx）。规范包括：中文微软雅黑、英文 Times New Roman、正文小四首行缩进两字符 1.5 倍行距两端对齐、表格五号（比正文小一号）、图表自动编号题注。适用于创建新文档、格式化已有 Markdown/文本内容、套用空白模板、检查并自动修正现有文档的排版规范。
---

# 规范文档（Standard Document）

生成符合中文排版规范的 Word 文档。所有输出自动满足以下规范。

## 规范速查表

| 元素 | 规范 |
|------|------|
| 中文字体 | 微软雅黑（标题用黑体） |
| 英文字体 | Times New Roman |
| 字体颜色 | 纯黑（所有文字默认 #000000） |
| 正文字号 | 小四 12pt |
| 正文段前段后 | 0 |
| 正文首行缩进 | 2 字符 |
| 正文行距 | 1.5 倍 |
| 正文对齐 | 两端对齐 |
| 项目符号 | 两端对齐 + 首行缩进 2 字符 + 1.5 倍行距 + 段前段后 0 |
| 表格字号 | 五号 10.5pt（比正文小一号） |
| 表格行距 | 单倍行距 |
| 表格垂直对齐 | 单元格内容垂直居中（表头与数据行均居中） |
| 题注 | 段落套用 **Caption 题注样式**；图注在图下方，表注在表上方；使用 **STYLEREF（章节号）+ SEQ 域**自动编号，格式为 **表X-X / 图X-X**（X-X = 章节-序号，如 表3-1） |

## 环境准备（首次使用必做）

```bash
bash "$SKILL_DIR/scripts/setup.sh"
```

检查并安装 python-docx，验证核心模块可导入。

## 场景路由

根据用户意图选择操作路径：

| 用户意图 | 场景 | 操作 |
|----------|------|------|
| "写一份/生成一份 XX 文档" | 1. 从零创建 | 用 `scripts/create_doc.py` 或直接调用 `doc_style` |
| "把这个 Markdown/文本排版成规范文档" | 2. 格式化内容 | 用 `scripts/format_content.py` |
| "给我一个空白规范模板" | 3. 套用模板 | 复制 `assets/blank-template.docx` |
| "检查这个文档是否符合规范/帮我修正" | 4. 检查校正 | 用 `scripts/check_doc.py [--fix]` |

> `$SKILL_DIR` 指本 skill 目录（即此 SKILL.md 所在目录）。所有脚本路径用绝对路径调用。

---

## 场景 1：从零创建文档

### 方式 A：用脚本 + JSON 大纲（适合结构化内容）

```bash
python3 "$SKILL_DIR/scripts/create_doc.py" --outline outline.json --output out.docx
```

`outline.json` 结构：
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
      ],
      "images": [
        {"caption": "架构图", "path": "arch.png", "width_inches": 5.0}
      ]
    }
  ]
}
```

### 方式 B：直接调用 doc_style 组装（适合动态生成）

```python
import sys, os
SKILL_DIR = "<skill_directory>"
sys.path.insert(0, os.path.join(SKILL_DIR, "scripts"))
import doc_style

doc = doc_style.new_document()
doc_style.configure_page(doc)

# 标题（居中、二号、加粗）
p = doc.add_paragraph()
p.alignment = doc_style.WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("文档标题")
doc_style.set_run_fonts(run, cn=doc_style.CN_HEADING_FONT,
                        en=doc_style.EN_FONT, size_pt=22, bold=True)

# 一级标题
doc_style.add_heading_custom(doc, "一、概述", level=1)

# 正文段落（自动：首行缩进2字符、1.5倍行距、两端对齐、微软雅黑/TNR 小四）
doc_style.add_body_paragraph(doc, "这是正文内容……")

# 表格（表注在上方，字号五号）
doc_style.add_caption(doc, "表", "数据表", position="above")
table = doc.add_table(rows=2, cols=2)
table.style = 'Table Grid'
table.rows[0].cells[0].text = "项"; table.rows[0].cells[1].text = "值"
table.rows[1].cells[0].text = "A";  table.rows[1].cells[1].text = "1"
doc_style.style_table(table)  # 统一字号五号

# 图片（图注在下方）
p = doc.add_paragraph(); p.alignment = doc_style.WD_ALIGN_PARAGRAPH.CENTER
p.add_run().add_picture("arch.png", width=doc_style.Inches(5.0))
doc_style.add_caption(doc, "图", "架构图", position="below")

doc.save("out.docx")
```

---

## 场景 2：格式化已有内容

把 Markdown 或纯文本转成规范 docx。支持 `#` 标题、`|表格|`、`![](图)` 语法。

```bash
python3 "$SKILL_DIR/scripts/format_content.py" --input content.md --output out.docx --title "文档标题"
```

---

## 场景 3：套用空白模板

复制预置模板，用户在 Word 中填内容即可（模板已含正确样式）：

```bash
cp "$SKILL_DIR/assets/blank-template.docx" my-doc.docx
```

也可在此基础上用 python-docx 打开追加内容，`doc_style` 的函数同样适用。

---

## 场景 4：检查并校正现有文档

```bash
# 仅检查，输出报告
python3 "$SKILL_DIR/scripts/check_doc.py" path/to/doc.docx

# 自动修正（字体、字号、行距、对齐、缩进）
python3 "$SKILL_DIR/scripts/check_doc.py" path/to/doc.docx --fix

# 自动修正并升级为章节编号题注（表X-X / 图X-X，需配合 --fix）
python3 "$SKILL_DIR/scripts/check_doc.py" path/to/doc.docx --fix --chapter-caption

# 机器可读 JSON 报告
python3 "$SKILL_DIR/scripts/check_doc.py" path/to/doc.docx --json
```

检查项：中英字体、正文字号、首行缩进、行距、对齐、表格字号、题注样式与 SEQ 域、题注章节编号格式、题注存在性。
退出码：0 = 全通过，2 = 有问题，1 = 错误。

---

## 核心 API（doc_style.py）

被所有场景复用，也可被 Codex 在自定义脚本中直接 import。

| 函数 | 作用 |
|------|------|
| `new_document()` | 新建文档，预设 Normal 样式为微软雅黑/TNR 小四 |
| `configure_page(doc, margin_cm=2.54)` | A4 页面 + 页边距 |
| `set_run_fonts(run, cn, en, size_pt, bold, color)` | 设置中英双字体+纯黑色（关键：写 eastAsia） |
| `set_first_line_indent_chars(p, chars=2)` | 首行缩进 N 字符（字符单位+磅值双设） |
| `set_paragraph_format(p, size_pt, first_line_indent)` | 正文段落格式（缩进2字符+1.5倍行距+两端对齐+段前后0） |
| `set_bullet_paragraph_format(p, size_pt)` | 项目符号段落格式（与正文一致：两端对齐+首行缩进2字符+段前后0） |
| `set_table_cell_vertical_center(cell)` | 表格单元格垂直居中（w:vAlign=center） |
| `add_body_paragraph(doc, text, size_pt, bold)` | 添加一个规范正文段落 |
| `add_bullet_paragraph(doc, text, size_pt, bold)` | 添加一个规范项目符号段落 |
| `add_heading_custom(doc, text, level)` | 添加标题（黑体/TNR，居左） |
| `style_table_cell_text(cell, text, size_pt, bold, align)` | 格式化单元格文字（单倍行距+垂直居中） |
| `style_table(table, size_pt=10.5)` | 统一表格字号五号、单倍行距、垂直居中 |
| `ensure_caption_style(doc)` | 确保文档存在规范化的 Caption 题注样式（不存在则创建） |
| `setup_heading_numbering(doc)` | 为 Heading 1/2/3 配置多级列表自动编号（1. / 1.1 / 1.1.1），章节题注的前提 |
| `add_chapter_caption(doc, kind, text, position, before_element)` | 添加章节编号题注（表X-X / 图X-X，STYLEREF + SEQ 域） |
| `add_caption(doc, kind, text, position, use_caption_style=True, before_element=None)` | 添加简单编号题注（表 N，默认套用 Caption 题注样式 + SEQ 域） |

**规范常量**（改这里即可全局调整）：
```python
CN_FONT = "微软雅黑"          # 中文字体
CN_HEADING_FONT = "黑体"      # 标题中文字体
EN_FONT = "Times New Roman"   # 英文字体
FONT_COLOR = "000000"         # 字体颜色：纯黑（所有文字默认）
BODY_PT = 12                  # 正文小四
TABLE_PT = 10.5               # 表格五号
LINE_SPACING = 1.5            # 正文/项目符号行距
TABLE_LINE_SPACING = 1.0      # 表格单倍行距
INDENT_CHARS = 2              # 正文/项目符号首行缩进字符数
BODY_SPACE_BEFORE = 0         # 正文/项目符号段前间距
BODY_SPACE_AFTER = 0          # 正文/项目符号段后间距
```

---

## 生成后检查清单

交付文档前逐项确认（或直接用 `check_doc.py`）：

- [ ] 中文字符显示为微软雅黑（标题为黑体）
- [ ] 英文字符显示为 Times New Roman
- [ ] 所有文字颜色为纯黑（#000000）
- [ ] 正文字号为小四 12pt
- [ ] 正文段落首行缩进 2 字符
- [ ] 正文行距为 1.5 倍
- [ ] 正文两端对齐
- [ ] 正文段前段后间距为 0
- [ ] 项目符号段落：两端对齐 + 首行缩进 2 字符 + 段前后 0
- [ ] 表格字号为五号 10.5pt（比正文小一号）
- [ ] 表格单元格单倍行距
- [ ] 表格单元格内容垂直居中（表头与数据行）
- [ ] 每张图下方有图注（图 N，SEQ 域）
- [ ] 每张表上方有表注（表 N，SEQ 域）
- [ ] 题注段落应用 Caption 题注样式（被 Word 识别为真正题注）
- [ ] 题注序号在 Word 中按 F9 更新后正确

---

## 深入参考

需要调整字号、理解题注 SEQ 域原理、排查中文字体问题时，阅读：

→ [`references/format-spec.md`](references/format-spec.md)

涵盖：中文字号对照表、单位换算、中英双字体 OOXML 原理、首行缩进双设机制、
SEQ 域题注构造、7 个常见误区与排查方法。
