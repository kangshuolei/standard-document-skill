# 规范文档格式细则（format-spec.md）

本文档是 `standard-document` skill 的完整规范参考。当需要调整字号、理解题注编号原理、
排查中文字体不生效等问题时查阅。

## 目录

1. [排版规范总览](#1-排版规范总览)
2. [中文字号对照表](#2-中文字号对照表)
3. [单位换算](#3-单位换算)
4. [中英双字体原理](#4-中英双字体原理)
5. [首行缩进实现](#5-首行缩进实现)
6. [题注（SEQ 域）原理](#6-题注seq-域原理)
7. [常见误区与排查](#7-常见误区与排查)

---

## 1. 排版规范总览

| 元素 | 规范 | 默认值 |
|------|------|--------|
| 中文字体 | 微软雅黑（正文/表格/题注） | `CN_FONT = "微软雅黑"` |
| 中文标题字体 | 黑体 | `CN_HEADING_FONT = "黑体"` |
| 英文字体 | Times New Roman | `EN_FONT = "Times New Roman"` |
| 字体颜色 | 纯黑（所有文字） | `FONT_COLOR = "000000"` |
| 正文字号 | 小四 12pt | `BODY_PT = 12` |
| 表格字号 | 五号 10.5pt（比正文小一号） | `TABLE_PT = 10.5` |
| 题注字号 | 五号 10.5pt | `CAPTION_PT = 10.5` |
| 正文首行缩进 | 2 字符 | `INDENT_CHARS = 2` |
| 项目符号首行缩进 | 2 字符 | `INDENT_CHARS = 2` |
| 正文行距 | 1.5 倍 | `LINE_SPACING = 1.5` |
| 项目符号行距 | 1.5 倍 | `LINE_SPACING = 1.5` |
| 表格行距 | 单倍 | `TABLE_LINE_SPACING = 1.0` |
| 正文段前段后 | 0 | `BODY_SPACE_BEFORE/AFTER = 0` |
| 项目符号段前段后 | 0 | `BODY_SPACE_BEFORE/AFTER = 0` |
| 对齐 | 两端对齐（正文与项目符号），居中（题注/图） | `WD_ALIGN_PARAGRAPH.JUSTIFY` |
| 表格垂直对齐 | 单元格内容垂直居中 | `set_table_cell_vertical_center()` |
| 图注位置 | 图片下方，SEQ 域 | `add_caption(doc, "图", text, "below")` |
| 表注位置 | 表格上方，SEQ 域 | `add_caption(doc, "表", text, "above")` |
| 页边距 | 四周 2.54 cm | `configure_page(doc)` |

---

## 2. 中文字号对照表

中文字号名 → 磅值 → python-docx `Pt()` 调用 → `size` 半磅值。

| 中文字号 | 磅值 (pt) | python-docx | 用途示例 |
|----------|-----------|-------------|----------|
| 初号 | 42 | `Pt(42)` | 大标题 |
| 小初 | 36 | `Pt(36)` | 封面标题 |
| 一号 | 26 | `Pt(26)` | — |
| 小一 | 24 | `Pt(24)` | — |
| 二号 | 22 | `Pt(22)` | 文档标题 |
| 小二 | 18 | `Pt(18)` | — |
| 三号 | 16 | `Pt(16)` | 一级标题 |
| 小三 | 15 | `Pt(15)` | — |
| 四号 | 14 | `Pt(14)` | 二级标题 |
| 小四 | 12 | `Pt(12)` | **正文（默认）** |
| 五号 | 10.5 | `Pt(10.5)` | **表格/题注** |
| 小五 | 9 | `Pt(9)` | 脚注/页眉 |
| 六号 | 7.5 | `Pt(7.5)` | — |
| 小六 | 6.5 | `Pt(6.5)` | — |

> **关键**：python-docx 的 `run.font.size` 直接接收 `Pt(磅值)`，不是半磅值。
> 半磅值（half-points）是 docx-js 的写法，python-docx 不需要。

---

## 3. 单位换算

| 单位 | 换算 |
|------|------|
| 1 磅 (pt) | 1/72 英寸 ≈ 0.353 mm |
| 1 厘米 | ≈ 28.346 pt |
| 1 英寸 | 72 pt |
| 1 twip | 1/20 pt = 1/1440 英寸 |
| 1 cm | 567 twips |
| A4 纸 | 21 × 29.7 cm = 595 × 842 pt |

python-docx 辅助：
```python
from docx.shared import Pt, Cm, Inches, Twips
run.font.size = Pt(12)        # 磅
section.top_margin = Cm(2.54) # 厘米
section.left_margin = Inches(1)
```

---

## 4. 中英双字体原理

**问题**：python-docx 的 `run.font.name = "Times New Roman"` 只设置 XML 的
`w:rFonts/@w:ascii` 和 `@w:hAnsi`（拉丁字符）。中文字符由 `@w:eastAsia` 控制，
若不单独设置，中文仍用 Word 默认字体（通常是宋体/等线）。

**正确做法**（`doc_style.set_run_fonts` 已封装）：
```python
run.font.name = "Times New Roman"
rPr = run._element.get_or_add_rPr()
rFonts = rPr.find(qn('w:rFonts'))
if rFonts is None:
    rFonts = OxmlElement('w:rFonts')
    rPr.insert(0, rFonts)
rFonts.set(qn('w:ascii'), 'Times New Roman')      # 拉丁
rFonts.set(qn('w:hAnsi'), 'Times New Roman')      # 拉丁（高 ANSI）
rFonts.set(qn('w:eastAsia'), '微软雅黑')           # 中文 ← 关键
rFonts.set(qn('w:cs'), 'Times New Roman')         # 复杂文种
```

`w:rFonts` 的四个属性：
- `w:ascii`：ASCII 字符（基本拉丁）
- `w:hAnsi`：扩展拉丁字符
- `w:eastAsia`：东亚字符（中日韩）← **中文走这里**
- `w:cs`：复杂文种（阿拉伯语、希伯来语等）

---

## 5. 首行缩进实现

**目标**：首行缩进 2 个中文字符。

**两种写法**（`doc_style.set_first_line_indent_chars` 同时写两者以兼容）：

1. **字符单位**（推荐，随字号自适应）：
```xml
<w:pPr>
  <w:ind w:firstLineChars="200"/>
</w:pPr>
```
`firstLineChars="200"` 表示 2 个字符（单位：1/100 字符）。

2. **磅值**（兼容旧版 Word）：
```xml
<w:ind w:firstLine="480"/>
```
`firstLine` 单位是 twips。12pt 下 2 字符 = 2 × 12pt × 20 twips/pt = **480 twips**。

> 为什么两个都写？不同 Word 版本读取优先级不同。同时设置可确保缩进在任何版本
> 下都正确。本 skill 在 `doc_style.py` 中用 `set_first_line_indent_chars()` 实现。

---

## 6. 题注（SEQ 域）原理

**目标**：图/表自动编号，如"图 1"、"图 2"，增删图后序号自动更新。

**原理**：使用 Word 的 SEQ 域（`{ SEQ Figure \* ARABIC }`）。python-docx 不直接
支持域，需手动构造 OOXML：

```xml
<w:r>
  <w:fldChar w:fldCharType="begin"/>
</w:r>
<w:r>
  <w:instrText xml:space="preserve"> SEQ Figure \* ARABIC </w:instrText>
</w:r>
<w:r>
  <w:t>1</w:t>                          <!-- 预填值，Word 打开后按 F9 更新 -->
</w:r>
<w:r>
  <w:fldChar w:fldCharType="end"/>
</w:r>
```

- `Figure` 是题注序列名（图用 Figure，表用 Table，必须英文字母开头）
- `\* ARABIC` 指定阿拉伯数字格式
- 图与表是**两个独立序列**，各自从 1 开始编号

**位置约定**（本 skill 默认）：
- 图注：图片**下方**，居中
- 表注：表格**上方**，居中

**用户首次打开文档**：Word 通常自动更新域；若序号显示为"1"未更新，按 `Ctrl+A`
全选后按 `F9` 即可刷新所有题注序号。

`doc_style.add_caption(doc, kind, text, position)` 已封装上述逻辑。

---

## 7. 常见误区与排查

### 7.1 中文不显示微软雅黑
**原因**：只设了 `run.font.name`，未设 `w:eastAsia`。
**解决**：用 `doc_style.set_run_fonts()`，不要直接设 `run.font.name`。

### 7.2 首行缩进在不同字号下看起来不一致
**原因**：用固定磅值（`firstLine=480`）设置缩进，换字号后不匹配。
**解决**：用 `firstLineChars="200"`（字符单位），`doc_style.set_first_line_indent_chars()`。

### 7.3 题注序号全是"1"
**原因**：域未更新。生成的 docx 里预填的是占位"1"。
**解决**：Word 中 `Ctrl+A` → `F9` 更新域；或右键题注 → "更新域"。

### 7.4 表格字号没变小
**原因**：表格继承了 `Table Grid` 样式的默认字体，未单独设置 run 字号。
**解决**：遍历表格每个 cell 的每个 run，调用 `doc_style.set_run_fonts(size_pt=10.5)`。
`doc_style.style_table(table)` 已封装。

### 7.5 行距不是精确 1.5 倍
**原因**：`paragraph_format.line_spacing = 1.5` 需配合 `line_spacing_rule = WD_LINE_SPACING.MULTIPLE`。
**解决**：两者都设。`doc_style.set_paragraph_format()` 已封装。

### 7.6 Normal 样式改了但新建段落字体仍不对
**原因**：直接 `add_paragraph()` + `add_run()` 时，run 继承样式，但若手动设了
`run.font.name` 会覆盖样式的中文字体设置。
**解决**：统一用 `doc_style.add_body_paragraph()`，避免手动拼装。

### 7.7 标题用了 heading 样式后字体被重置
**原因**：`p.style = doc.styles['Heading 1']` 会应用该样式的字体，覆盖之前的设置。
**解决**：设 style **之后**再调用 `set_run_fonts()`（`add_heading_custom()` 已按此顺序）。

### 7.8 字体颜色不是纯黑
**原因**：run 继承了带颜色的样式，或手动设置过非黑色。
**解决**：用 `doc_style.set_run_fonts()`（默认 `color=FONT_COLOR="000000"`），
或 `run.font.color.rgb = RGBColor.from_string("000000")`。

### 7.9 表格内容未垂直居中
**原因**：python-docx 默认单元格垂直对齐为 top，需单独设置 `w:vAlign`。
**解决**：`doc_style.set_table_cell_vertical_center(cell)`，或直接用 `style_table()`
（已对所有单元格设置 `vAlign=center`）。对应 XML：
```xml
<w:tcPr>
  <w:vAlign w:val="center"/>
</w:tcPr>
```

### 7.10 表格行距偏大
**原因**：表格段落继承了正文 1.5 倍行距。
**解决**：表格内段落应为单倍行距（`TABLE_LINE_SPACING = 1.0`），
`style_table()` 与 `style_table_cell_text()` 已统一设置为 SINGLE。

### 7.11 项目符号段落未缩进或未两端对齐
**原因**：List Bullet 样式默认无首行缩进、左对齐。
**解决**：用 `doc_style.add_bullet_paragraph()`，或对已有段落调用
`set_bullet_paragraph_format()`（两端对齐 + 首行缩进2字符 + 段前后0）。
