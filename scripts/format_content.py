#!/usr/bin/env python3
"""
format_content.py — 场景2：格式化已有内容

读取 Markdown 或纯文本，套用规范样式输出 .docx。

支持的 Markdown 语法（轻量解析）:
    # / ## / ###          → 一/二/三级标题
    | a | b |             → 表格（自动加表注"表 N"，可选 caption 行）
    ![alt](path)          → 图片（自动加图注"图 N"）
    其它非空行            → 正文段落（首行缩进、1.5倍行距、两端对齐）
    空行                  → 段落分隔

用法:
    python3 format_content.py --input content.md --output out.docx
    python3 format_content.py --input content.txt --output out.docx --title "我的文档"
"""

import argparse
import os
import re
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

import doc_style


def parse_table_row(line):
    """解析 Markdown 表格行 '| a | b |' → ['a', 'b']。"""
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|'):
        line = line[:-1]
    return [cell.strip() for cell in line.split('|')]


def is_table_separator(line):
    """判断是否为表格分隔行 '|---|---|'。"""
    return bool(re.match(r'^\s*\|?\s*[-:]+[-|\s:]+$', line.strip()))


def is_image_line(line):
    """匹配 ![alt](path) 图片语法。"""
    return re.match(r'^!\[(.*?)\]\((.*?)\)\s*$', line.strip())


def format_from_lines(lines, output_path, title=None):
    """将已读取的文本行列表转为规范 docx。"""
    doc = doc_style.new_document()
    doc_style.configure_page(doc)

    if title:
        # 标题：居中二号，用 Title 样式以便识别
        p = doc.add_paragraph()
        try:
            p.style = doc.styles['Title']
        except KeyError:
            pass
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_after = doc_style.Pt(18)
        pf.line_spacing = doc_style.LINE_SPACING
        run = p.add_run(title)
        doc_style.set_run_fonts(run, cn=doc_style.CN_HEADING_FONT,
                                en=doc_style.EN_FONT, size_pt=22, bold=True)

    i = 0
    n = len(lines)
    # 用于自动题注计数（虽然 SEQ 域会自动算，这里仅作日志）
    table_count = 0
    image_count = 0

    while i < n:
        line = lines[i].rstrip('\n')
        stripped = line.strip()

        # 空行跳过
        if not stripped:
            i += 1
            continue

        # 标题
        m = re.match(r'^(#{1,3})\s+(.*)$', stripped)
        if m:
            level = len(m.group(1))
            doc_style.add_heading_custom(doc, m.group(2).strip(), level=level)
            i += 1
            continue

        # 图片
        m_img = is_image_line(stripped)
        if m_img:
            alt, path = m_img.group(1), m_img.group(2)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if path and os.path.exists(path):
                run = p.add_run()
                run.add_picture(path, width=Inches(5.0))
            else:
                run = p.add_run("【图片占位：%s】" % path)
                doc_style.set_run_fonts(run, size_pt=doc_style.BODY_PT)
                print("[WARN] 图片不存在：%s" % path)
            # 图注在图下方
            caption = alt if alt else "图片"
            doc_style.add_caption(doc, "图", caption, position="below")
            image_count += 1
            i += 1
            continue

        # 表格：当前行以 | 开头，且下一行是分隔行
        if stripped.startswith('|') and i + 1 < n and is_table_separator(lines[i + 1]):
            header = parse_table_row(stripped)
            i += 2  # 跳过分隔行
            rows = []
            while i < n and lines[i].strip().startswith('|'):
                rows.append(parse_table_row(lines[i]))
                i += 1

            # 表注在表格上方
            table_count += 1
            doc_style.add_caption(doc, "表", "表格%d" % table_count, position="above")

            n_cols = len(header) if header else (len(rows[0]) if rows else 0)
            table = doc.add_table(rows=1 + len(rows), cols=n_cols)
            table.style = 'Table Grid'
            for j, cell_text in enumerate(header[:n_cols]):
                doc_style.style_table_cell_text(
                    table.rows[0].cells[j], cell_text,
                    size_pt=doc_style.TABLE_PT, bold=True,
                    align=WD_ALIGN_PARAGRAPH.CENTER)
            for ri, row in enumerate(rows, start=1):
                for j, cell_text in enumerate(row[:n_cols]):
                    doc_style.style_table_cell_text(
                        table.rows[ri].cells[j], str(cell_text),
                        size_pt=doc_style.TABLE_PT, bold=False,
                        align=WD_ALIGN_PARAGRAPH.LEFT)
            doc_style.style_table(table, size_pt=doc_style.TABLE_PT)
            continue

        # 普通正文段落
        doc_style.add_body_paragraph(doc, stripped)
        i += 1

    doc.save(output_path)
    print("[OK] 格式化完成：%s（%d 表格，%d 图片）" %
          (output_path, table_count, image_count))
    return output_path


def main():
    parser = argparse.ArgumentParser(description="将 Markdown/文本格式化为规范 Word 文档")
    parser.add_argument("--input", "-i", required=True, help="输入 .md/.txt 文件")
    parser.add_argument("--output", "-o", required=True, help="输出 .docx 路径")
    parser.add_argument("--title", help="文档标题（可选）")
    args = parser.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        lines = f.readlines()

    format_from_lines(lines, args.output, title=args.title)


if __name__ == "__main__":
    main()
