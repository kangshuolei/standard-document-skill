#!/usr/bin/env python3
"""
doc_style.py — 规范文档核心样式库

被 create_doc.py / format_content.py / check_doc.py 复用，统一封装：
  - 中英双字体（微软雅黑 + Times New Roman）
  - 正文：首行缩进2字符、1.5倍行距、两端对齐
  - 标题：黑体（中文）+ Times New Roman（英文），居左
  - 表格：五号（10.5pt），比正文小一号
  - 题注：图下表上，居中，SEQ 域自动编号

依赖：python-docx (>=0.8.11)
"""

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---------------------------------------------------------------------------
# 规范常量 —— 所有脚本共享，改这里即可全局调整
# ---------------------------------------------------------------------------
CN_FONT = "微软雅黑"            # 中文字体（正文）
CN_HEADING_FONT = "黑体"        # 中文标题字体
EN_FONT = "Times New Roman"     # 英文字体
CAPTION_FONT = "微软雅黑"       # 题注中文字体

BODY_PT = 12                    # 正文小四
TABLE_PT = 10.5                 # 表格五号（比正文小一号）
CAPTION_PT = 10.5               # 题注五号
HEADING_PT = {1: 16, 2: 14, 3: 12}  # 三号/四号/小四

LINE_SPACING = 1.5              # 1.5倍行距（正文/项目符号/标题）
TABLE_LINE_SPACING = 1.0        # 表格单倍行距
INDENT_CHARS = 2                # 首行缩进2字符（正文与项目符号）
INDENT_CHARS_VAL = str(INDENT_CHARS * 100)  # firstLineChars="200"（单位：百分之一字符）

FONT_COLOR = "000000"           # 字体颜色：纯黑（所有文字默认）
BODY_SPACE_BEFORE = 0           # 正文/项目符号段前间距（pt）
BODY_SPACE_AFTER = 0            # 正文/项目符号段后间距（pt）

CAPTION_STYLE_NAME = "Caption"  # Word 内置题注样式名（题注段落必须套用此样式）

# 章节编号题注（表X-X / 图X-X）相关常量
CAPTION_LABEL_TABLE = "表"          # 表题注中文标签（SEQ 域标识符）
CAPTION_LABEL_FIGURE = "图"         # 图题注中文标签
CAPTION_CHAPTER_SEPARATOR = "-"     # 章节号与序号之间的分隔符
HEADING1_STYLE_NAME = "Heading 1"   # STYLEREF 引用的章节标题样式
HEADING_NUMBERING_NAME = "HeadingNumbering"  # 多级列表名称（内部标识）


# ---------------------------------------------------------------------------
# 低层 run / 段落设置
# ---------------------------------------------------------------------------
def set_run_fonts(run, cn=CN_FONT, en=EN_FONT, size_pt=BODY_PT,
                  bold=False, color=FONT_COLOR):
    """
    为一个 run 设置中英双字体、字号、加粗、颜色。

    关键点：python-docx 的 run.font.name 只设置 w:ascii/w:hAnsi，
    中文（w:eastAsia）必须单独写 rFonts 节点，否则中文仍用默认字体。
    默认颜色为纯黑（FONT_COLOR="000000"）。
    """
    run.font.name = en
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)

    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), en)
    rFonts.set(qn('w:hAnsi'), en)
    rFonts.set(qn('w:eastAsia'), cn)
    rFonts.set(qn('w:cs'), en)


def set_first_line_indent_chars(paragraph, chars=INDENT_CHARS):
    """
    按字符数设置首行缩进。同时写 firstLineChars（字符单位）和
    firstLine（磅，12pt 下 2字符=24pt）以兼容不同 Word 版本。
    """
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.append(ind)
    ind.set(qn('w:firstLineChars'), str(chars * 100))
    ind.set(qn('w:firstLine'), str(int(chars * BODY_PT * 20)))  # twips


def set_paragraph_format(paragraph, size_pt=BODY_PT, first_line_indent=True):
    """
    正文段落格式：首行缩进2字符 + 1.5倍行距 + 两端对齐 + 段前段后0。
    """
    pf = paragraph.paragraph_format
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = LINE_SPACING
    pf.space_before = Pt(BODY_SPACE_BEFORE)
    pf.space_after = Pt(BODY_SPACE_AFTER)
    if first_line_indent:
        set_first_line_indent_chars(paragraph, INDENT_CHARS)


def set_bullet_paragraph_format(paragraph, size_pt=BODY_PT):
    """
    项目符号段落格式：1.5倍行距 + 两端对齐 + 段前段后0。
    不设置首行缩进——项目符号的符号与文字间距由 List Bullet 样式自带的
    悬挂缩进（hanging）控制，若再叠加首行缩进会导致符号与文字间距过大。
    """
    pf = paragraph.paragraph_format
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = LINE_SPACING
    pf.space_before = Pt(BODY_SPACE_BEFORE)
    pf.space_after = Pt(BODY_SPACE_AFTER)
    # 清除可能存在的首行缩进（避免符号与文字间距过大）
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is not None:
        for attr in ('firstLineChars', 'firstLine'):
            if ind.get(qn('w:' + attr)) is not None:
                del ind.attrib[qn('w:' + attr)]


def set_table_cell_vertical_center(cell):
    """表格单元格内容垂直居中（w:vAlign="center"）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = tcPr.find(qn('w:vAlign'))
    if vAlign is None:
        vAlign = OxmlElement('w:vAlign')
        tcPr.append(vAlign)
    vAlign.set(qn('w:val'), 'center')


# ---------------------------------------------------------------------------
# 高层构建函数
# ---------------------------------------------------------------------------
def add_body_paragraph(doc_or_cell, text, size_pt=BODY_PT, bold=False):
    """添加一个规范正文段落。doc_or_cell 可为 Document 或 _Cell。"""
    p = doc_or_cell.add_paragraph()
    set_paragraph_format(p, size_pt=size_pt, first_line_indent=True)
    run = p.add_run(text)
    set_run_fonts(run, cn=CN_FONT, en=EN_FONT, size_pt=size_pt, bold=bold)
    return p


def add_bullet_paragraph(doc, text, size_pt=BODY_PT, bold=False):
    """
    添加一个规范项目符号段落：List Bullet 样式 + 两端对齐 + 首行缩进2字符
    + 1.5倍行距 + 段前段后0。
    """
    p = doc.add_paragraph(style='List Bullet')
    set_bullet_paragraph_format(p, size_pt=size_pt)
    run = p.add_run(text)
    set_run_fonts(run, cn=CN_FONT, en=EN_FONT, size_pt=size_pt, bold=bold)
    return p


def add_heading_custom(doc, text, level=1):
    """
    添加标题：黑体（中文）+ Times New Roman（英文），居左，不缩进。
    level: 1/2/3 → 三号16pt / 四号14pt / 小四12pt 加粗
    """
    size = HEADING_PT.get(level, 14)
    p = doc.add_paragraph()
    pf = p.paragraph_format
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = LINE_SPACING
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    run = p.add_run(text)
    set_run_fonts(run, cn=CN_HEADING_FONT, en=EN_FONT,
                  size_pt=size, bold=True)
    # 标记为 heading 样式以便 TOC/检查识别
    p.style = doc.styles['Heading %d' % level] if level <= 3 else doc.styles['Heading 3']
    # heading 样式会覆盖字体，需重新设置
    set_run_fonts(run, cn=CN_HEADING_FONT, en=EN_FONT,
                  size_pt=size, bold=True)
    return p


def style_table_cell_text(cell, text=None, size_pt=TABLE_PT, bold=False,
                          align=WD_ALIGN_PARAGRAPH.LEFT):
    """
    设置单元格内文字样式（五号、微软雅黑/TNR、纯黑）。
    若 text 非空则替换单元格首段文字；否则只格式化已有 run。
    单元格单倍行距、垂直居中。
    """
    # 取第一个段落，没有则新建
    if cell.paragraphs:
        p = cell.paragraphs[0]
        # 清掉多余的段落
        for extra in cell.paragraphs[1:]:
            extra._element.getparent().remove(extra._element)
    else:
        p = cell.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.line_spacing = TABLE_LINE_SPACING

    # 清空已有 run
    for r in list(p.runs):
        r._element.getparent().remove(r._element)

    run = p.add_run(text if text is not None else "")
    set_run_fonts(run, cn=CN_FONT, en=EN_FONT, size_pt=size_pt, bold=bold)

    # 单元格垂直居中
    set_table_cell_vertical_center(cell)
    return p


def style_table(table, size_pt=TABLE_PT):
    """
    统一设置整张表格字体为五号（比正文小一号），纯黑。
    表头行加粗居中；所有单元格单倍行距、垂直居中。
    """
    for i, row in enumerate(table.rows):
        for cell in row.cells:
            bold = (i == 0)  # 首行（表头）加粗
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
                pf = p.paragraph_format
                pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
                pf.line_spacing = TABLE_LINE_SPACING
                for run in p.runs:
                    set_run_fonts(run, cn=CN_FONT, en=EN_FONT,
                                  size_pt=size_pt, bold=bold)
            # 单元格垂直居中
            set_table_cell_vertical_center(cell)


# ---------------------------------------------------------------------------
# 题注（SEQ 域自动编号 + Caption 题注样式）
# ---------------------------------------------------------------------------
def ensure_caption_style(doc):
    """
    确保文档存在规范化的 Caption 题注样式；不存在则创建。
    规范：微软雅黑（中文）/ Times New Roman（英文）、五号 10.5pt、纯黑、居中对齐。
    返回该样式对象。题注段落必须套用此样式才能被 Word 识别为真正的题注。
    """
    from docx.enum.style import WD_STYLE_TYPE
    try:
        style = doc.styles[CAPTION_STYLE_NAME]
    except KeyError:
        style = doc.styles.add_style(CAPTION_STYLE_NAME, WD_STYLE_TYPE.PARAGRAPH)

    style.font.name = EN_FONT
    style.font.size = Pt(CAPTION_PT)
    style.font.color.rgb = RGBColor.from_string(FONT_COLOR)

    # 段落属性：居中对齐
    pPr = style.element.get_or_add_pPr()
    for old in pPr.findall(qn('w:jc')):
        pPr.remove(old)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'center')
    pPr.append(jc)

    rPr = style.element.get_or_add_rPr()
    # 移除 w14:textFill（主题色填充，会覆盖 w:color 导致彩色显示）
    for child in list(rPr):
        if child.tag.endswith('}textFill') or 'textFill' in child.tag:
            rPr.remove(child)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), EN_FONT)
    rFonts.set(qn('w:hAnsi'), EN_FONT)
    rFonts.set(qn('w:eastAsia'), CAPTION_FONT)
    rFonts.set(qn('w:cs'), EN_FONT)
    return style


def _make_field(instr_text):
    """
    构造一个 Word 域的完整结构。
    返回 (fld_begin, instr, fld_separate, fld_end) 四元组。
    
    正确的 Word 域结构（按顺序）：
      fldChar(begin) → instrText(指令) → fldChar(separate) → [w:t 结果] → fldChar(end)
    
    separate（分隔符）必不可少：它把"域指令"和"域结果"分开。
    缺少 separate 时，Word 会把结果文字当作指令的一部分，导致序号不显示。
    调用方需在 instr 和 fld_end 之间插入 w:t 元素（域结果预填值）。
    """
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = instr_text

    fld_separate = OxmlElement('w:fldChar')
    fld_separate.set(qn('w:fldCharType'), 'separate')

    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')

    return fld_begin, instr, fld_separate, fld_end


def setup_heading_numbering(doc):
    """
    为 Heading 1/2/3 配置多级列表自动编号，使标题自动显示 "1." / "1.1" / "1.1.1"。

    这是章节编号题注（表X-X）的前提：STYLEREF 域依赖标题自身的自动编号。

    实现要点：
      1. 在 numbering part 注入 abstractNum（3 级：%1. / %1.%2 / %1.%2.%3）
      2. 创建 num 关联 abstractNum
      3. 给 Heading 1/2/3 样式添加 numPr，绑定到对应级别

    返回 numId（int）。重复调用幂等：已配置则直接返回现有 numId。
    """
    numbering = doc.part.numbering_part
    if numbering is None:
        # python-docx 默认新建文档无 numbering part，需触发创建
        from docx.oxml.ns import nsmap
        from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
        from docx.oxml import parse_xml
        # 通过添加临时列表触发 numbering part 创建
        doc.add_paragraph("", style='List Bullet')
        numbering = doc.part.numbering_part

    elem = numbering.element

    # 幂等：检查是否已配置（遍历查找标记 lvlText 含 'ChapterNumMarker' 属性）
    # 我们用 abstractNum 内是否含特征格式 %1.%2.%3 来识别
    for abstract in elem.findall(qn('w:abstractNum')):
        for lvl in abstract.findall(qn('w:lvl')):
            txt = lvl.find(qn('w:lvlText'))
            if txt is not None and txt.get(qn('w:val')) == 'ChapterNumMarker':
                abs_id = abstract.get(qn('w:abstractNumId'))
                for num in elem.findall(qn('w:num')):
                    ref = num.find(qn('w:abstractNumId'))
                    if ref is not None and ref.get(qn('w:val')) == abs_id:
                        return int(num.get(qn('w:numId')))

    # 生成新的 abstractNumId / numId（取当前最大值 + 1）
    abs_ids = [int(a.get(qn('w:abstractNumId')))
               for a in elem.findall(qn('w:abstractNum'))]
    num_ids = [int(n.get(qn('w:numId')))
               for n in elem.findall(qn('w:num'))]
    new_abs_id = (max(abs_ids) + 1) if abs_ids else 1000
    new_num_id = (max(num_ids) + 1) if num_ids else 1000

    # 构造 abstractNum：3 级多级列表 + 1 个标记级（lvl 9，不使用）
    # 级别格式：1 → "1."；2 → "1.1"；3 → "1.1.1"
    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), str(new_abs_id))

    nsid = OxmlElement('w:nsid')
    nsid.set(qn('w:val'), 'FFFFFF01')
    abstract.append(nsid)
    multi = OxmlElement('w:multiLevelType')
    multi.set(qn('w:val'), 'multilevel')
    abstract.append(multi)

    lvl_defs = [
        (0, '%1.',      0,   416),   # ilvl, 格式, 左缩进(twips), 悬挂
        (1, '%1.%2',    416, 416),
        (2, '%1.%2.%3', 832, 416),
    ]
    for ilvl, fmt, left, hanging in lvl_defs:
        lvl = OxmlElement('w:lvl')
        lvl.set(qn('w:ilvl'), str(ilvl))
        lvl.set(qn('w:tentative'), '1')
        start = OxmlElement('w:start'); start.set(qn('w:val'), '1'); lvl.append(start)
        fmt_el = OxmlElement('w:numFmt'); fmt_el.set(qn('w:val'), 'decimal'); lvl.append(fmt_el)
        txt = OxmlElement('w:lvlText'); txt.set(qn('w:val'), fmt); lvl.append(txt)
        lvlJc = OxmlElement('w:lvlJc'); lvlJc.set(qn('w:val'), 'left'); lvl.append(lvlJc)
        pPr = OxmlElement('w:pPr')
        ind = OxmlElement('w:ind')
        ind.set(qn('w:left'), str(left))
        ind.set(qn('w:hanging'), str(hanging))
        pPr.append(ind)
        lvl.append(pPr)
        abstract.append(lvl)

    # 标记级 ilvl=9：用于幂等识别（lvlText 固定为 ChapterNumMarker，不绑定任何样式）
    marker_lvl = OxmlElement('w:lvl')
    marker_lvl.set(qn('w:ilvl'), '9')
    marker_lvl.set(qn('w:tentative'), '1')
    m_start = OxmlElement('w:start'); m_start.set(qn('w:val'), '1'); marker_lvl.append(m_start)
    m_fmt = OxmlElement('w:numFmt'); m_fmt.set(qn('w:val'), 'decimal'); marker_lvl.append(m_fmt)
    m_txt = OxmlElement('w:lvlText'); m_txt.set(qn('w:val'), 'ChapterNumMarker'); marker_lvl.append(m_txt)
    abstract.append(marker_lvl)

    elem.append(abstract)

    # 创建 num 关联
    num = OxmlElement('w:num')
    num.set(qn('w:numId'), str(new_num_id))
    abs_ref = OxmlElement('w:abstractNumId')
    abs_ref.set(qn('w:val'), str(new_abs_id))
    num.append(abs_ref)
    elem.append(num)

    # 绑定到 Heading 1/2/3 样式
    for level, style_name in [(0, 'Heading 1'), (1, 'Heading 2'), (2, 'Heading 3')]:
        try:
            style = doc.styles[style_name]
        except KeyError:
            continue
        style_el = style.element
        spPr = style_el.find(qn('w:pPr'))
        if spPr is None:
            spPr = OxmlElement('w:pPr')
            style_el.insert(0, spPr)
        # 移除已有 numPr
        for old in spPr.findall(qn('w:numPr')):
            spPr.remove(old)
        numPr = OxmlElement('w:numPr')
        ilvl_el = OxmlElement('w:ilvl'); ilvl_el.set(qn('w:val'), str(level)); numPr.append(ilvl_el)
        numId_el = OxmlElement('w:numId'); numId_el.set(qn('w:val'), str(new_num_id)); numPr.append(numId_el)
        spPr.append(numPr)

    return new_num_id


def _make_styleref_field(style_heading_level=1):
    """
    构造 STYLEREF 域：取最近一个 Heading N 的编号部分。
    \n 开关：只显示段落的自动编号，不显示文字。
    返回 (fld_begin, instrText, fld_separate, fld_end) 四元组。
    """
    instr_text = ' STYLEREF %d \\n ' % style_heading_level
    return _make_field(instr_text)


def add_chapter_caption(doc, kind, text, position="above",
                        chapter_heading_level=1, before_element=None):
    """
    添加按章节编号的真题注（表X-X / 图X-X 格式）。

    参数:
      kind: "表" 或 "图"
      text: 题注说明文字（如 "系统架构图"）
      position: "above" 表注（表上方）/ "below" 图注（图下方）
      chapter_heading_level: 章节号取自哪级标题（默认 Heading 1）
      before_element: 传入 XML 元素时题注插入到该元素前

    生成结构（表3-1 数据表）：
      [表] [STYLEREF 1 \\n] [-] [SEQ 表 \\* ARABIC] [ 数据表]

    前提：文档已调用 setup_heading_numbering 配置标题自动编号。
    """
    kind_map = {"图": CAPTION_LABEL_FIGURE, "表": CAPTION_LABEL_TABLE,
                "Figure": CAPTION_LABEL_FIGURE, "Table": CAPTION_LABEL_TABLE}
    label = kind_map.get(kind, kind)

    # 确保题注样式存在
    caption_style = ensure_caption_style(doc)

    # 创建段落
    if before_element is not None:
        p = doc.add_paragraph()
        before_element.addprevious(p._p)
    else:
        p = doc.add_paragraph()
    p.style = caption_style

    # run 1: 标签 "表"
    r_label = p.add_run(label)
    r_label.font.bold = True

    # run 2: STYLEREF 域（取章节号）
    fb1, instr1, fsep1, fe1 = _make_styleref_field(chapter_heading_level)
    r_chapter = p.add_run()
    r_chapter.font.bold = True
    r_chapter._element.append(fb1)
    r_chapter._element.append(instr1)
    r_chapter._element.append(fsep1)
    t1 = OxmlElement('w:t'); t1.text = "1"; r_chapter._element.append(t1)
    r_chapter._element.append(fe1)

    # run 3: 分隔符 "-"
    r_sep = p.add_run(CAPTION_CHAPTER_SEPARATOR)
    r_sep.font.bold = True

    # run 4: SEQ 域（章内序号，标识符用中文标签"表"/"图"）
    fb2, instr2, fsep2, fe2 = _make_field(' SEQ %s \\* ARABIC ' % label)
    r_seq = p.add_run()
    r_seq.font.bold = True
    r_seq._element.append(fb2)
    r_seq._element.append(instr2)
    r_seq._element.append(fsep2)
    t2 = OxmlElement('w:t'); t2.text = "1"; r_seq._element.append(t2)
    r_seq._element.append(fe2)

    # run 5: 说明文字
    p.add_run(" %s" % text)

    return p


def add_caption(doc, kind, text, position="below", use_caption_style=True,
                before_element=None):
    """
    添加题注（SEQ 域自动编号）。

    参数:
      kind: "图" 或 "表"（或 "Figure"/"Table"，自动映射）
      text: 题注说明文字（如 "系统架构图"）
      position: "below" 图注（图下方）/ "above" 表注（表上方）。仅作语义标记。
      use_caption_style: True（默认）→ 段落套用 Word 内置 Caption 题注样式，
                         能被 Word「引用→插入题注」识别，可交叉引用；
                         False → 回退为普通居中段落（向后兼容）。
      before_element: 传入 XML 元素（如 table._tbl）时，题注插入到该元素前
                      （用于在表格正上方插题注）；None 时追加到文档末尾。

    生成效果：表 1 数据表    （数字为 SEQ 域，Word 中 F9 更新）
    """
    kind_map = {"图": "图", "表": "表", "Figure": "图", "Table": "表"}
    label = kind_map.get(kind, kind)
    seq_id = "Figure" if label == "图" else "Table"

    if before_element is not None:
        # 先正常追加段落（保证 python-docx 的 parent 链正确），
        # 再把 XML 元素移动到目标元素前。
        p = doc.add_paragraph()
        before_element.addprevious(p._p)
    else:
        p = doc.add_paragraph()

    if use_caption_style:
        # 套用 Caption 题注样式；不在段落级覆盖对齐/行距/字号，
        # 让样式定义生效（Word 才会识别为真正题注）。
        caption_style = ensure_caption_style(doc)
        p.style = caption_style
    else:
        # 向后兼容：普通居中段落 + 直接格式
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = LINE_SPACING
        pf.space_before = Pt(3)
        pf.space_after = Pt(3)

    # 标签部分（如 "表 "）
    run_label = p.add_run("%s " % label)
    if not use_caption_style:
        set_run_fonts(run_label, cn=CAPTION_FONT, en=EN_FONT,
                      size_pt=CAPTION_PT, bold=True)
    else:
        # 题注样式已定义字体/字号/颜色，仅需保留加粗
        run_label.font.bold = True

    # SEQ 域（数字）
    fld_begin, instr, fld_separate, fld_end = _make_field(' SEQ %s \\* ARABIC ' % seq_id)
    run_num = p.add_run()
    if not use_caption_style:
        set_run_fonts(run_num, cn=CAPTION_FONT, en=EN_FONT,
                      size_pt=CAPTION_PT, bold=True)
    else:
        run_num.font.bold = True
    run_num._element.append(fld_begin)
    run_num._element.append(instr)
    run_num._element.append(fld_separate)
    # 预填一个 "1"，Word 打开更新域后变成正确序号
    t = OxmlElement('w:t')
    t.text = "1"
    run_num._element.append(t)
    run_num._element.append(fld_end)

    # 说明文字
    run_text = p.add_run(" %s" % text)
    if not use_caption_style:
        set_run_fonts(run_text, cn=CAPTION_FONT, en=EN_FONT,
                      size_pt=CAPTION_PT)

    return p


# ---------------------------------------------------------------------------
# 文档初始化
# ---------------------------------------------------------------------------
def new_document():
    """
    新建一个规范文档，预设 Normal 样式（正文默认微软雅黑/TNR 小四）。
    """
    doc = Document()
    # 设置 Normal 样式默认字体
    style = doc.styles['Normal']
    style.font.name = EN_FONT
    style.font.size = Pt(BODY_PT)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), EN_FONT)
    rFonts.set(qn('w:hAnsi'), EN_FONT)
    rFonts.set(qn('w:eastAsia'), CN_FONT)
    rFonts.set(qn('w:cs'), EN_FONT)
    # 预置规范化的 Caption 题注样式，供 add_caption 使用
    ensure_caption_style(doc)
    return doc


def configure_page(doc, margin_cm=2.54):
    """配置页面：A4，默认四周 2.54cm 页边距。"""
    for section in doc.sections:
        section.top_margin = Pt(cm_to_pt(margin_cm))
        section.bottom_margin = Pt(cm_to_pt(margin_cm))
        section.left_margin = Pt(cm_to_pt(margin_cm))
        section.right_margin = Pt(cm_to_pt(margin_cm))


# ---------------------------------------------------------------------------
# 单位换算工具
# ---------------------------------------------------------------------------
def cm_to_pt(cm):
    """厘米 → 磅（1 cm = 28.346 pt）"""
    return cm * 28.346


def pt_to_twip(pt):
    """磅 → twips（1 pt = 20 twips）"""
    return pt * 20
