#!/usr/bin/env python3
"""
create_doc.py — 场景1：从零创建规范文档

从 JSON 大纲生成符合规范的 .docx。也可作为模块被其他脚本 import。

用法:
    python3 create_doc.py --outline outline.json --output out.docx
    python3 create_doc.py --title "示例文档" --output out.docx

outline.json 结构示例:
{
  "title": "文档标题",
  "sections": [
    {
      "heading": "一、概述",
      "level": 1,
      "paragraphs": ["这是正文段落……"],
      "tables": [
        {
          "caption": "功能对比",
          "header": ["项目", "说明"],
          "rows": [["A", "AAA"], ["B", "BBB"]]
        }
      ],
      "images": [
        {"caption": "架构图", "path": "arch.png"}
      ]
    }
  ]
}
"""

import argparse
import json
import os
import sys

# 确保 import 本目录的 doc_style
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

import doc_style


def build_title(doc, title_text):
    """文档标题：居中、二号22pt、加粗、黑体/TNR。使用 Title 样式以便识别。"""
    p = doc.add_paragraph()
    try:
        p.style = doc.styles['Title']
    except KeyError:
        pass  # 某些模板可能无 Title 样式，忽略
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(18)
    pf.line_spacing_rule = None
    pf.line_spacing = doc_style.LINE_SPACING
    run = p.add_run(title_text)
    doc_style.set_run_fonts(run, cn=doc_style.CN_HEADING_FONT,
                            en=doc_style.EN_FONT, size_pt=22, bold=True)


def build_table(doc, table_spec):
    """
    构建表格 + 表注（表上方）。
    table_spec: {caption, header:[...], rows:[[...], ...]}
    """
    header = table_spec.get("header", [])
    rows = table_spec.get("rows", [])
    n_cols = len(header) if header else (len(rows[0]) if rows else 0)
    if n_cols == 0:
        return

    # 表注在表格上方
    caption_text = table_spec.get("caption", "")
    if caption_text:
        doc_style.add_caption(doc, "表", caption_text, position="above")

    table = doc.add_table(rows=1 + len(rows), cols=n_cols)
    table.style = 'Table Grid'

    # 表头
    if header:
        for j, cell_text in enumerate(header):
            doc_style.style_table_cell_text(
                table.rows[0].cells[j], cell_text,
                size_pt=doc_style.TABLE_PT, bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER)

    # 数据行
    for i, row in enumerate(rows, start=1):
        for j, cell_text in enumerate(row):
            if j >= n_cols:
                break
            doc_style.style_table_cell_text(
                table.rows[i].cells[j], str(cell_text),
                size_pt=doc_style.TABLE_PT, bold=False,
                align=WD_ALIGN_PARAGRAPH.LEFT)

    # 统一再保一遍字体（覆盖 Table Grid 样式默认）
    doc_style.style_table(table, size_pt=doc_style.TABLE_PT)


def build_image(doc, image_spec):
    """
    插入图片 + 图注（图下方）。
    image_spec: {caption, path, width_inches}
    """
    path = image_spec.get("path", "")
    width = image_spec.get("width_inches", 5.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if path and os.path.exists(path):
        run = p.add_run()
        run.add_picture(path, width=Inches(width))
    else:
        # 无图片文件时留占位
        run = p.add_run("【图片占位：%s】" % path)
        doc_style.set_run_fonts(run, size_pt=doc_style.BODY_PT)
        print("[WARN] 图片不存在，已留占位：%s" % path)

    caption_text = image_spec.get("caption", "")
    if caption_text:
        doc_style.add_caption(doc, "图", caption_text, position="below")


def build_section(doc, section):
    """构建一个章节：标题 → 段落 → 表格 → 图片。"""
    heading = section.get("heading", "")
    level = section.get("level", 1)
    if heading:
        doc_style.add_heading_custom(doc, heading, level=level)

    for para_text in section.get("paragraphs", []):
        doc_style.add_body_paragraph(doc, str(para_text))

    for table_spec in section.get("tables", []):
        build_table(doc, table_spec)

    for image_spec in section.get("images", []):
        build_image(doc, image_spec)


def create_from_outline(outline, output_path):
    """从 outline dict 生成文档。"""
    doc = doc_style.new_document()
    doc_style.configure_page(doc)

    title = outline.get("title", "")
    if title:
        build_title(doc, title)

    for section in outline.get("sections", []):
        build_section(doc, section)

    doc.save(output_path)
    print("[OK] 文档已生成：%s" % output_path)
    return output_path


def main():
    parser = argparse.ArgumentParser(description="从 JSON 大纲生成规范 Word 文档")
    parser.add_argument("--outline", help="JSON 大纲文件路径")
    parser.add_argument("--title", help="仅生成标题（快速测试用）")
    parser.add_argument("--output", "-o", required=True, help="输出 .docx 路径")
    args = parser.parse_args()

    if args.outline:
        with open(args.outline, "r", encoding="utf-8") as f:
            outline = json.load(f)
    elif args.title:
        outline = {"title": args.title, "sections": []}
    else:
        parser.error("必须提供 --outline 或 --title")

    create_from_outline(outline, args.output)


if __name__ == "__main__":
    main()
