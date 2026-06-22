#!/usr/bin/env python3
"""
check_doc.py — 场景4：检查并校正现有文档

读取 .docx，逐段检查是否符合规范，可选 --fix 自动修正可修项。

检查项:
  1. 正文 run 中英字体（微软雅黑 / Times New Roman）
  2. 正文字号（小四 12pt）
  3. 首行缩进（2字符）
  4. 行距（1.5倍）
  5. 对齐（两端对齐）
  6. 表格字号（五号 10.5pt）
  7. 题注存在性（图/表 标签 + SEQ 域）

--fix 可自动修正：字体、字号、行距、对齐、缩进。
不可自动修正：缺题注（需人工判断图/表归属）。

用法:
    python3 check_doc.py doc.docx
    python3 check_doc.py doc.docx --fix
    python3 check_doc.py doc.docx --json   # 机器可读报告
"""

import argparse
import json
import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import doc_style


# 识别"正文段落"：排除标题、题注、空段、表格内段落
def _is_heading(p):
    style_name = (p.style.name or "") if p.style else ""
    return style_name.startswith("Heading") or style_name == "Title"


def _line_spacing_ok(pf):
    """
    判断行距是否符合 1.5 倍。接受两种等价表示：
      - MULTIPLE 规则 + line_spacing == 1.5
      - ONE_POINT_FIVE 规则（OOXML line="360" lineRule="auto"，即 1.5 倍）
    """
    rule = pf.line_spacing_rule
    if rule == WD_LINE_SPACING.MULTIPLE:
        return abs((pf.line_spacing or 0) - doc_style.LINE_SPACING) < 0.01
    if rule == WD_LINE_SPACING.ONE_POINT_FIVE:
        return True
    return False


def _has_seq_field(p):
    """段落是否含 SEQ 域（图/表自动编号）。"""
    for it in p._p.findall('.//' + qn('w:instrText')):
        if it.text and 'SEQ' in it.text:
            return True
    return False


def _has_styleref_field(p):
    """段落是否含 STYLEREF 域（章节号引用）。"""
    for it in p._p.findall('.//' + qn('w:instrText')):
        if it.text and 'STYLEREF' in it.text:
            return True
    return False


def _caption_is_chapter_numbered(p):
    """
    题注是否为章节编号格式（表X-X）：同时含 STYLEREF 域 + SEQ 域。
    """
    return _has_styleref_field(p) and _has_seq_field(p)


def _caption_style_ok(p):
    """题注段落是否应用了 Caption 题注样式。"""
    style_name = (p.style.name or "") if p.style else ""
    return style_name == doc_style.CAPTION_STYLE_NAME


def _looks_like_caption_text(p):
    """段落文字是否形如 '图 N ...' / '表 N ...'（纯文字表题，可能无 SEQ 域）。"""
    import re
    text = p.text.strip()
    return bool(re.match(r'^(图|表)\s*\d+', text))


def _is_caption(p):
    """
    识别题注段落（用于从正文检查中排除）。满足任一即视为题注：
      - 应用了 Caption 题注样式
      - 含 SEQ 域
      - 文字形如 '图 N ...' / '表 N ...'
    """
    if _caption_style_ok(p):
        return True
    if _has_seq_field(p):
        return True
    if _looks_like_caption_text(p):
        return True
    return False


def _inject_seq_field(p):
    """
    把纯文字题注（如 "表 1 数据表"）中的硬编码数字替换为 SEQ 域。
    保留前缀"图 "/"表 "与说明文字，仅替换首个数字。
    """
    import re
    text = p.text
    m = re.match(r'^(\s*(?:图|表)\s*)\d+(.*)$', text, re.DOTALL)
    if not m:
        return False
    prefix, suffix = m.group(1), m.group(2)

    # 清空原 run
    for r in list(p._p.findall(qn('w:r'))):
        r.getparent().remove(r)

    # 重建：前缀 run
    r_pre = p.add_run(prefix)
    r_pre.font.bold = True

    # SEQ 域 run
    fld_begin, instr, fld_sep, fld_end = doc_style._make_field(' SEQ Table \\* ARABIC ')
    r_num = p.add_run()
    r_num.font.bold = True
    r_num._element.append(fld_begin)
    r_num._element.append(instr)
    r_num._element.append(fld_sep)
    t = OxmlElement('w:t')
    t.text = "1"
    r_num._element.append(t)
    r_num._element.append(fld_end)

    # 说明文字 run
    p.add_run(suffix)
    return True


def _is_bullet(p):
    """是否为项目符号段落（List Bullet / List Paragraph 等列表样式）。"""
    style_name = (p.style.name or "") if p.style else ""
    return style_name in ("List Bullet", "List Paragraph") or \
        style_name.startswith("List Bullet")


def _table_line_spacing_ok(pf):
    """判断表格内段落是否符合单倍行距。"""
    rule = pf.line_spacing_rule
    if rule == WD_LINE_SPACING.SINGLE:
        return True
    if rule == WD_LINE_SPACING.MULTIPLE:
        return abs((pf.line_spacing or 0) - doc_style.TABLE_LINE_SPACING) < 0.01
    return False


def _cell_vertical_centered(cell):
    """判断单元格是否已设置垂直居中。"""
    tcPr = cell._tc.find(qn('w:tcPr'))
    if tcPr is None:
        return False
    vAlign = tcPr.find(qn('w:vAlign'))
    if vAlign is None:
        return False
    return vAlign.get(qn('w:val')) == 'center'


def _is_body(p):
    """是否为正文段落（应接受规范检查，含项目符号段落）。"""
    if not p.text.strip():
        return False
    if _is_heading(p):
        return False
    if _is_caption(p):
        return False
    return True


def _get_run_fonts(run):
    """返回 (ascii_font, eastAsia_font)。"""
    rPr = run._element.find(qn('w:rPr'))
    if rPr is None:
        return (run.font.name, None)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        return (run.font.name, None)
    return (rFonts.get(qn('w:ascii')), rFonts.get(qn('w:eastAsia')))


def _get_first_line_indent_chars(p):
    """返回 firstLineChars 值（字符串），无则 None。"""
    pPr = p._p.find(qn('w:pPr'))
    if pPr is None:
        return None
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        return None
    return ind.get(qn('w:firstLineChars'))


def check_document(path, require_chapter_numbering=False):
    """
    检查文档，返回 (issues, stats)。
    require_chapter_numbering: True 时要求题注采用表X-X 章节编号格式（含 STYLEREF 域）。
    """
    doc = Document(path)
    issues = []
    stats = {"body_paras": 0, "tables": 0, "captions": 0,
             "headings": 0, "runs_checked": 0}

    # 1. 正文段落检查
    for idx, p in enumerate(doc.paragraphs):
        if _is_heading(p):
            stats["headings"] += 1
            continue
        if _is_caption(p):
            stats["captions"] += 1
            # 题注规范检查：必须应用 Caption 样式 + 含 SEQ 域
            if not _caption_style_ok(p):
                issues.append({
                    "type": "caption_style", "severity": "warn",
                    "para": idx, "text": p.text[:30],
                    "detail": "题注段落应套用 Caption 题注样式，当前样式：%s" %
                              ((p.style.name if p.style else "None"))})
            if not _has_seq_field(p):
                issues.append({
                    "type": "caption_seq", "severity": "warn",
                    "para": idx, "text": p.text[:30],
                    "detail": "题注应使用 SEQ 域自动编号（图 N / 表 N），当前为纯文字编号"})
            # 章节编号格式检查（表X-X）：需含 STYLEREF 域
            if require_chapter_numbering and not _caption_is_chapter_numbered(p):
                issues.append({
                    "type": "caption_chapter", "severity": "warn",
                    "para": idx, "text": p.text[:30],
                    "detail": "题注应采用章节编号格式（表X-X / 图X-X），需含 STYLEREF 域"})
            continue
        if not _is_body(p):
            continue
        stats["body_paras"] += 1

        # 对齐（正文与项目符号均应两端对齐）
        if p.alignment not in (WD_ALIGN_PARAGRAPH.JUSTIFY, None):
            issues.append({
                "type": "alignment", "severity": "warn",
                "para": idx, "text": p.text[:30],
                "detail": "正文/项目符号段落应为两端对齐，当前：%s" % p.alignment})

        # 行距
        pf = p.paragraph_format
        if not _line_spacing_ok(pf):
            issues.append({
                "type": "line_spacing", "severity": "warn",
                "para": idx, "text": p.text[:30],
                "detail": "行距应为 1.5 倍，当前规则：%s 值：%s" %
                          (pf.line_spacing_rule, pf.line_spacing)})

        # 段前段后间距应为 0
        if pf.space_before and pf.space_before.pt > 0.01:
            issues.append({
                "type": "space_before", "severity": "warn",
                "para": idx, "text": p.text[:30],
                "detail": "段前间距应为 0，当前：%spt" % pf.space_before.pt})
        if pf.space_after and pf.space_after.pt > 0.01:
            issues.append({
                "type": "space_after", "severity": "warn",
                "para": idx, "text": p.text[:30],
                "detail": "段后间距应为 0，当前：%spt" % pf.space_after.pt})

        # 首行缩进（正文应为 2 字符；项目符号不应有首行缩进）
        flc = _get_first_line_indent_chars(p)
        is_b = _is_bullet(p)
        if is_b:
            # 项目符号段落不应有首行缩进（否则符号与文字间距过大）
            if flc is not None:
                issues.append({
                    "type": "indent", "severity": "warn",
                    "para": idx, "text": p.text[:30],
                    "detail": "项目符号段落不应有首行缩进（由 List Bullet 样式悬挂缩进控制），当前 firstLineChars=%s" % flc})
        elif flc != doc_style.INDENT_CHARS_VAL:
            issues.append({
                "type": "indent", "severity": "warn",
                "para": idx, "text": p.text[:30],
                "detail": "正文段落首行缩进应为2字符(firstLineChars=%s)，当前：%s" %
                          (doc_style.INDENT_CHARS_VAL, flc)})

        # 字体与字号（检查每个 run）
        for run in p.runs:
            if not run.text.strip():
                continue
            stats["runs_checked"] += 1
            ascii_f, ea_f = _get_run_fonts(run)
            if ascii_f and ascii_f != doc_style.EN_FONT:
                issues.append({
                    "type": "font_en", "severity": "warn",
                    "para": idx, "text": run.text[:20],
                    "detail": "英文字体应为 %s，当前：%s" %
                              (doc_style.EN_FONT, ascii_f)})
            if ea_f and ea_f != doc_style.CN_FONT:
                issues.append({
                    "type": "font_cn", "severity": "warn",
                    "para": idx, "text": run.text[:20],
                    "detail": "中文字体应为 %s，当前：%s" %
                              (doc_style.CN_FONT, ea_f)})
            if run.font.size and run.font.size != Pt(doc_style.BODY_PT):
                issues.append({
                    "type": "font_size", "severity": "warn",
                    "para": idx, "text": run.text[:20],
                    "detail": "正文字号应为 %spt，当前：%spt" %
                              (doc_style.BODY_PT, run.font.size.pt)})
            # 字体颜色检查（应为纯黑）
            color = run.font.color.rgb if run.font.color and run.font.color.type is not None else None
            if color is not None and str(color).upper() != doc_style.FONT_COLOR:
                issues.append({
                    "type": "font_color", "severity": "warn",
                    "para": idx, "text": run.text[:20],
                    "detail": "字体颜色应为纯黑(%s)，当前：%s" %
                              (doc_style.FONT_COLOR, color)})

    # 2. 表格检查（字号、单倍行距、垂直居中）
    for t_idx, table in enumerate(doc.tables):
        stats["tables"] += 1
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                # 单元格垂直居中检查
                if not _cell_vertical_centered(cell):
                    issues.append({
                        "type": "table_valign", "severity": "warn",
                        "table": t_idx, "row": r_idx, "col": c_idx,
                        "detail": "单元格应垂直居中(vAlign=center)"})
                for p in cell.paragraphs:
                    # 表格内段落应为单倍行距
                    if not _table_line_spacing_ok(p.paragraph_format):
                        pf = p.paragraph_format
                        issues.append({
                            "type": "table_line_spacing", "severity": "warn",
                            "table": t_idx, "row": r_idx, "col": c_idx,
                            "detail": "表格行距应为单倍，当前规则：%s 值：%s" %
                                      (pf.line_spacing_rule, pf.line_spacing)})
                    for run in p.runs:
                        if not run.text.strip():
                            continue
                        if run.font.size and run.font.size != Pt(doc_style.TABLE_PT):
                            issues.append({
                                "type": "table_font_size", "severity": "warn",
                                "table": t_idx, "row": r_idx, "col": c_idx,
                                "text": run.text[:20],
                                "detail": "表格字号应为 %spt，当前：%spt" %
                                          (doc_style.TABLE_PT, run.font.size.pt)})
                        # 表格内字体颜色应为纯黑
                        color = run.font.color.rgb if run.font.color and run.font.color.type is not None else None
                        if color is not None and str(color).upper() != doc_style.FONT_COLOR:
                            issues.append({
                                "type": "table_font_color", "severity": "warn",
                                "table": t_idx, "row": r_idx, "col": c_idx,
                                "text": run.text[:20],
                                "detail": "表格字体颜色应为纯黑(%s)，当前：%s" %
                                          (doc_style.FONT_COLOR, color)})

    # 3. 题注存在性（统计性检查）
    if stats["tables"] > 0 and stats["captions"] == 0:
        issues.append({
            "type": "missing_caption", "severity": "info",
            "detail": "文档含 %d 个表格但未检测到题注" % stats["tables"]})

    return issues, stats


def upgrade_captions_to_chapter(doc):
    """
    把文档中的题注升级为章节编号格式（表X-X / 图X-X）。
    前提：已调用 setup_heading_numbering 配置标题自动编号。
    对每个题注段落：保留说明文字，重建为 STYLEREF + SEQ 结构。
    返回升级数量。
    """
    import re
    count = 0
    # 收集所有题注段落（含 SEQ 域 或 Caption 样式 或 "图N/表N" 文字）
    caption_paras = [p for p in doc.paragraphs if _is_caption(p)]

    for p in caption_paras:
        # 提取标签（图/表）和说明文字
        text = p.text.strip()
        m = re.match(r'^(图|表)\s*[\d\-]+\s*(.*)$', text, re.DOTALL)
        if not m:
            continue
        label = m.group(1)
        suffix = m.group(2).strip()

        # 清空段落所有 run 和域
        for child in list(p._p):
            if child.tag == qn('w:r') or child.tag == qn('w:fldSimple') or \
               child.tag == qn('w:hyperlink'):
                p._p.remove(child)
        # 清理段落级直接格式
        pPr = p._p.find(qn('w:pPr'))
        if pPr is not None:
            for tag in ('w:jc', 'w:spacing', 'w:ind'):
                el = pPr.find(qn(tag))
                if el is not None:
                    pPr.remove(el)

        # 确保套用 Caption 样式
        doc_style.ensure_caption_style(doc)
        p.style = doc.styles[doc_style.CAPTION_STYLE_NAME]

        # 重建：[标签][STYLEREF][-][SEQ][ 说明]
        r1 = p.add_run(label)
        r1.font.bold = True

        fb1, instr1, fsep1, fe1 = doc_style._make_styleref_field(1)
        r_ch = p.add_run()
        r_ch.font.bold = True
        r_ch._element.append(fb1)
        r_ch._element.append(instr1)
        r_ch._element.append(fsep1)
        from docx.oxml import OxmlElement as _OE
        t1 = _OE('w:t'); t1.text = "1"; r_ch._element.append(t1)
        r_ch._element.append(fe1)

        r_sep = p.add_run(doc_style.CAPTION_CHAPTER_SEPARATOR)
        r_sep.font.bold = True

        fb2, instr2, fsep2, fe2 = doc_style._make_field(' SEQ %s \\* ARABIC ' % label)
        r_seq = p.add_run()
        r_seq.font.bold = True
        r_seq._element.append(fb2)
        r_seq._element.append(instr2)
        r_seq._element.append(fsep2)
        t2 = _OE('w:t'); t2.text = "1"; r_seq._element.append(t2)
        r_seq._element.append(fe2)

        p.add_run(" %s" % suffix)
        count += 1

    return count


def fix_document(path, chapter_numbering=False):
    """自动修正字体、字号、颜色、行距、对齐、缩进、段间距、表格垂直居中。返回修正计数。"""
    doc = Document(path)
    fixed = {"font": 0, "size": 0, "color": 0, "line_spacing": 0,
             "alignment": 0, "indent": 0, "space": 0,
             "table_size": 0, "table_color": 0,
             "table_line_spacing": 0, "table_valign": 0,
             "caption_style": 0, "caption_seq": 0, "caption_chapter": 0}

    for p in doc.paragraphs:
        # 题注修正（在正文检查之前，避免被 _is_body 跳过）
        if _is_caption(p):
            # 1. 套用 Caption 题注样式
            if not _caption_style_ok(p):
                doc_style.ensure_caption_style(doc)
                p.style = doc.styles[doc_style.CAPTION_STYLE_NAME]
                # 清理段落级直接格式覆盖，让 Caption 样式定义生效
                pPr = p._p.find(qn('w:pPr'))
                if pPr is not None:
                    for tag in ('w:jc', 'w:spacing', 'w:ind'):
                        el = pPr.find(qn(tag))
                        if el is not None:
                            pPr.remove(el)
                # 清理 run 级字号覆盖
                for r in p._p.findall(qn('w:r')):
                    rPr = r.find(qn('w:rPr'))
                    if rPr is not None:
                        for tag in ('w:sz', 'w:szCs'):
                            el = rPr.find(qn(tag))
                            if el is not None:
                                rPr.remove(el)
                fixed["caption_style"] += 1

            # 2. 纯文字表题补 SEQ 域
            if not _has_seq_field(p) and _looks_like_caption_text(p):
                _inject_seq_field(p)
                fixed["caption_seq"] += 1
            continue

        if not _is_body(p):
            continue

        is_bullet = _is_bullet(p)

        # 对齐（正文与项目符号均两端对齐）
        if p.alignment not in (WD_ALIGN_PARAGRAPH.JUSTIFY, None):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            fixed["alignment"] += 1

        # 行距
        pf = p.paragraph_format
        if not _line_spacing_ok(pf):
            pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            pf.line_spacing = doc_style.LINE_SPACING
            fixed["line_spacing"] += 1

        # 段前段后间距置 0
        if (pf.space_before and pf.space_before.pt > 0.01) or \
           (pf.space_after and pf.space_after.pt > 0.01):
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            fixed["space"] += 1

        # 首行缩进：正文设 2 字符；项目符号清除首行缩进
        is_b = _is_bullet(p)
        flc = _get_first_line_indent_chars(p)
        if is_b:
            # 项目符号段落：清除首行缩进
            if flc is not None:
                pPr = p._p.find(qn('w:pPr'))
                if pPr is not None:
                    ind = pPr.find(qn('w:ind'))
                    if ind is not None:
                        for attr in ('firstLineChars', 'firstLine'):
                            if ind.get(qn('w:' + attr)) is not None:
                                del ind.attrib[qn('w:' + attr)]
                        fixed["indent"] += 1
        else:
            if flc != doc_style.INDENT_CHARS_VAL:
                doc_style.set_first_line_indent_chars(p, doc_style.INDENT_CHARS)
                fixed["indent"] += 1

        # 字体、字号、颜色
        for run in p.runs:
            if not run.text.strip():
                continue
            ascii_f, ea_f = _get_run_fonts(run)
            if (ascii_f and ascii_f != doc_style.EN_FONT) or \
               (ea_f and ea_f != doc_style.CN_FONT) or \
               not ascii_f or not ea_f:
                doc_style.set_run_fonts(run, cn=doc_style.CN_FONT,
                                        en=doc_style.EN_FONT,
                                        size_pt=doc_style.BODY_PT,
                                        bold=run.font.bold or False)
                fixed["font"] += 1
            if run.font.size and run.font.size != Pt(doc_style.BODY_PT):
                run.font.size = Pt(doc_style.BODY_PT)
                fixed["size"] += 1
            # 颜色置纯黑
            color = run.font.color.rgb if run.font.color and run.font.color.type is not None else None
            if color is not None and str(color).upper() != doc_style.FONT_COLOR:
                run.font.color.rgb = RGBColor.from_string(doc_style.FONT_COLOR)
                fixed["color"] += 1

    # 表格：字号、颜色、单倍行距、垂直居中
    for table in doc.tables:
        for r_idx, row in enumerate(table.rows):
            for cell in row.cells:
                # 垂直居中
                if not _cell_vertical_centered(cell):
                    doc_style.set_table_cell_vertical_center(cell)
                    fixed["table_valign"] += 1
                for p in cell.paragraphs:
                    # 表格单倍行距
                    if not _table_line_spacing_ok(p.paragraph_format):
                        pf = p.paragraph_format
                        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
                        pf.line_spacing = doc_style.TABLE_LINE_SPACING
                        fixed["table_line_spacing"] += 1
                    for run in p.runs:
                        if not run.text.strip():
                            continue
                        if run.font.size and run.font.size != Pt(doc_style.TABLE_PT):
                            run.font.size = Pt(doc_style.TABLE_PT)
                            fixed["table_size"] += 1
                        # 表格字体颜色置纯黑
                        color = run.font.color.rgb if run.font.color and run.font.color.type is not None else None
                        if color is not None and str(color).upper() != doc_style.FONT_COLOR:
                            run.font.color.rgb = RGBColor.from_string(doc_style.FONT_COLOR)
                            fixed["table_color"] += 1

    # 题注升级为章节编号格式（表X-X）
    if chapter_numbering:
        doc_style.setup_heading_numbering(doc)
        n = upgrade_captions_to_chapter(doc)
        if n > 0:
            fixed["caption_chapter"] = n

    doc.save(path)
    return fixed


def print_report(issues, stats, fixed=None):
    """打印人类可读报告。"""
    print("=" * 60)
    print("规范文档检查报告")
    print("=" * 60)
    print("\n【文档统计】")
    print("  正文段落: %d" % stats["body_paras"])
    print("  标题段落: %d" % stats["headings"])
    print("  题注:     %d" % stats["captions"])
    print("  表格:     %d" % stats["tables"])
    print("  检查run数: %d" % stats["runs_checked"])

    if fixed:
        print("\n【已自动修正】")
        for k, v in fixed.items():
            if v > 0:
                print("  %-14s %d 处" % (k + ":", v))

    if not issues:
        print("\n✓ 全部检查通过，符合规范。")
        return

    print("\n【问题清单】共 %d 项" % len(issues))
    # 按类型分组
    by_type = {}
    for it in issues:
        by_type.setdefault(it["type"], []).append(it)
    type_names = {
        "font_en": "英文字体", "font_cn": "中文字体",
        "font_size": "正文字号", "font_color": "字体颜色",
        "table_font_size": "表格字号", "table_font_color": "表格字体颜色",
        "table_line_spacing": "表格行距", "table_valign": "表格垂直对齐",
        "line_spacing": "行距", "alignment": "对齐",
        "space_before": "段前间距", "space_after": "段后间距",
        "indent": "首行缩进", "missing_caption": "缺失题注",
        "caption_style": "题注样式", "caption_seq": "题注SEQ域",
        "caption_chapter": "题注章节编号"}
    for t, items in by_type.items():
        name = type_names.get(t, t)
        print("\n  %s（%d）" % (name, len(items)))
        for it in items[:3]:  # 每类最多显示3条
            loc = "段%d" % it.get("para", "?") if "para" in it else \
                  "表%d" % it.get("table", "?") if "table" in it else ""
            print("    [%s] %s" % (loc, it.get("detail", "")))
        if len(items) > 3:
            print("    ... 还有 %d 条" % (len(items) - 3))

    print("\n" + "=" * 60)


def main():
    parser = argparse.ArgumentParser(description="检查/校正 Word 文档规范")
    parser.add_argument("path", help=".docx 文件路径")
    parser.add_argument("--fix", action="store_true", help="自动修正可修项")
    parser.add_argument("--chapter-caption", action="store_true",
                        help="启用章节编号题注（表X-X / 图X-X），需配合 --fix")
    parser.add_argument("--json", action="store_true", help="输出 JSON 报告")
    args = parser.parse_args()

    if not os.path.exists(args.path):
        print("[ERROR] 文件不存在：%s" % args.path, file=sys.stderr)
        sys.exit(1)

    fixed = None
    if args.fix:
        fixed = fix_document(args.path, chapter_numbering=args.chapter_caption)

    issues, stats = check_document(args.path,
                                   require_chapter_numbering=args.chapter_caption)

    if args.json:
        out = {"issues": issues, "stats": stats}
        if fixed:
            out["fixed"] = fixed
        print(json.dumps(out, ensure_ascii=False, indent=2))
    else:
        print_report(issues, stats, fixed)

    sys.exit(0 if not issues else 2)


if __name__ == "__main__":
    main()
