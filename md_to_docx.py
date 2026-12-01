#!/usr/bin/env python3
"""将 Obsidian 学术/智库 Markdown 终稿高保真转换为公文级 Word (.docx) 文档。"""

import argparse
import os
import re
import sys
from pathlib import Path
from typing import List, Optional, Tuple

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


def set_run_font(run, cn_font: str = "仿宋", en_font: str = "Times New Roman", size_pt: float = 16.0, bold: bool = False) -> None:
    """设置 Run 的中英双轨字体、字号与加粗属性。"""
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:cs"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)


def clean_markdown_artifacts(text: str) -> str:
    """清理从编辑器或历史转码中残留的星号碎片与多余空白。"""
    text = text.replace("\u00a0", " ")
    # 修复如 `摘**  要：` 或 `**表****1**` 之类的碎片
    text = re.sub(r"\*{2,}", "**", text)
    # 去掉孤立不成对的 **（例如 `摘** 要：`）
    if text.count("**") % 2 == 1:
        text = text.replace("**", "")
    return text.strip()


def add_formatted_runs(paragraph, text: str, cn_font: str = "仿宋", en_font: str = "Times New Roman", size_pt: float = 16.0, base_bold: bool = False) -> None:
    """解析行内加粗 (**...**) 与行内公式 ($...$) 并写入段落。"""
    # 清理残留单星号或行内公式边界 $
    segments = re.split(r"(\*\*.*?\*\*)", text)
    for seg in segments:
        if not seg:
            continue
        is_bold = base_bold
        content = seg
        if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
            is_bold = True
            content = seg[2:-2]
        # 去除行内 $ 包裹（保留数学符号文本）
        content = re.sub(r"\$([^$]+)\$", r"\1", content)
        if content:
            run = paragraph.add_run(content)
            set_run_font(run, cn_font=cn_font, en_font=en_font, size_pt=size_pt, bold=is_bold)


def set_cell_border_and_style(cell, top=None, bottom=None, bg_color: Optional[str] = None) -> None:
    """配置三线表单元格的上下边框与可选底色。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
    for b_name, b_val in [("top", top), ("bottom", bottom), ("left", None), ("right", None)]:
        if b_val:
            b_xml = parse_xml(
                f'<w:{b_name} {nsdecls("w")} w:val="{b_val.get("val", "single")}" '
                f'w:sz="{b_val.get("sz", "6")}" w:space="0" w:color="{b_val.get("color", "000000")}"/>'
            )
            tcBorders.append(b_xml)
        else:
            tcBorders.append(parse_xml(f'<w:{b_name} {nsdecls("w")} w:val="none"/>'))
    tcPr.append(tcBorders)
    if bg_color:
        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_color}"/>'))


def parse_markdown_table(lines: List[str], start_idx: int) -> Tuple[List[List[str]], int]:
    """解析连续的 Markdown 表格行，自动剔除分隔行和空占位表头行。"""
    raw_rows: List[List[str]] = []
    idx = start_idx
    while idx < len(lines):
        line = lines[idx].strip()
        if not (line.startswith("|") and line.endswith("|")):
            break
        # 跳过 |---|---| 分隔行
        inner = line[1:-1].strip()
        if re.fullmatch(r"[\s|:-]+", inner):
            idx += 1
            continue
        cells = [clean_markdown_artifacts(c.strip()) for c in line.strip("|").split("|")]
        # 跳过全部单元格为空的占位行
        if any(c for c in cells):
            raw_rows.append(cells)
        idx += 1
    return raw_rows, idx


def render_three_line_table(doc: docx.Document, rows_data: List[List[str]]) -> None:
    """渲染标准学术三线表（五号字 10.5pt 仿宋+Times New Roman）。"""
    if not rows_data:
        return
    num_cols = max(len(r) for r in rows_data)
    table = doc.add_table(rows=len(rows_data), cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    thick_border = {"val": "single", "sz": "12", "color": "000000"}
    thin_border = {"val": "single", "sz": "6", "color": "000000"}

    for r_idx, row_vals in enumerate(rows_data):
        row = table.rows[r_idx]
        for c_idx in range(num_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15
            if r_idx == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_formatted_runs(p, val, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5, base_bold=True)
                set_cell_border_and_style(cell, top=thick_border, bottom=thin_border, bg_color="F5F5F5")
            elif r_idx == len(rows_data) - 1:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                add_formatted_runs(p, val, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5, base_bold=(c_idx == 0))
                set_cell_border_and_style(cell, bottom=thick_border)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                add_formatted_runs(p, val, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5, base_bold=(c_idx == 0))
                set_cell_border_and_style(cell)


def resolve_image_path(img_ref: str, md_dir: Path) -> Optional[Path]:
    """解析 Markdown 中的图片路径（支持相对路径、绝对路径与 Obsidian 文件名）。"""
    img_ref = img_ref.strip().strip("<>").split("|")[0].strip()
    candidate = Path(img_ref)
    if candidate.is_absolute() and candidate.exists():
        return candidate
    rel = (md_dir / candidate).resolve()
    if rel.exists():
        return rel
    # 在上级目录常见 images 文件夹中回退查找
    for parent in [md_dir, md_dir.parent, md_dir.parent.parent]:
        for sub in ["images", "attachments", "模型数据/images"]:
            p = parent / sub / candidate.name
            if p.exists():
                return p
    return None


def convert_md_to_docx(md_path: Path, out_path: Path) -> None:
    """读取 Markdown 终稿并按公文终稿标准生成 Word (.docx)。"""
    raw_text = md_path.read_text(encoding="utf-8")
    lines = raw_text.splitlines()
    md_dir = md_path.parent

    doc = docx.Document()
    # 1. 页面设置：A4，上下 2.54cm，左右 3.17cm
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)

    # 设置基础 Normal 样式
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(16)

    i = 0
    title_emitted = False
    in_references = False

    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue

        # 1. Markdown 表格块
        if line.startswith("|") and line.endswith("|"):
            table_rows, next_idx = parse_markdown_table(lines, i)
            render_three_line_table(doc, table_rows)
            i = next_idx
            continue

        # 2. 独立公式块 $$ ... $$
        if line.startswith("$$"):
            formula_lines = [line.lstrip("$").strip()]
            if not (line.endswith("$$") and len(line) > 2):
                i += 1
                while i < len(lines):
                    cur = lines[i].strip()
                    if cur.endswith("$$"):
                        formula_lines.append(cur.rstrip("$").strip())
                        break
                    formula_lines.append(cur)
                    i += 1
            else:
                formula_lines = [line.strip("$").strip()]
            formula_text = " ".join(f for f in formula_lines if f)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(formula_text)
            set_run_font(run, cn_font="仿宋", en_font="Times New Roman", size_pt=14.0, bold=False)
            i += 1
            continue

        # 3. 图片嵌入 ![alt](path)
        img_match = re.match(r"^!\[(.*?)\]\((.*?)\)$", line)
        if img_match:
            alt_text, img_ref = img_match.group(1), img_match.group(2)
            resolved = resolve_image_path(img_ref, md_dir)
            if resolved:
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.add_run().add_picture(str(resolved), width=Cm(14.0))
                if alt_text:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    add_formatted_runs(p_cap, clean_markdown_artifacts(alt_text), cn_font="仿宋", en_font="Times New Roman", size_pt=12.0, base_bold=True)
            i += 1
            continue

        clean_line = clean_markdown_artifacts(line.lstrip("#").strip())

        # 4. 主标题（首个非空文本行）
        if not title_emitted:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(12)
            add_formatted_runs(p, clean_line, cn_font="黑体", en_font="Times New Roman", size_pt=22.0, base_bold=False)
            title_emitted = True
            i += 1
            # 处理紧跟其后的副标题（——...）
            if i < len(lines) and lines[i].strip().startswith("——"):
                sub_p = doc.add_paragraph()
                sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                sub_p.paragraph_format.space_after = Pt(12)
                add_formatted_runs(sub_p, clean_markdown_artifacts(lines[i].strip()), cn_font="黑体", en_font="Times New Roman", size_pt=22.0, base_bold=False)
                i += 1
            continue

        # 5. 摘要与关键词
        if re.match(r"^摘\s*要[：:]", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(32)
            p.paragraph_format.line_spacing = 1.25
            parts = re.split(r"([：:])", clean_line, maxsplit=1)
            prefix = parts[0] + (parts[1] if len(parts) > 1 else "：")
            body = parts[2] if len(parts) > 2 else ""
            add_formatted_runs(p, prefix, cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=True)
            add_formatted_runs(p, body.strip(), cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=False)
            i += 1
            continue

        if re.match(r"^关键词[：:]", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Pt(32)
            p.paragraph_format.space_after = Pt(8)
            parts = re.split(r"([：:])", clean_line, maxsplit=1)
            prefix = parts[0] + (parts[1] if len(parts) > 1 else "：")
            body = parts[2] if len(parts) > 2 else ""
            add_formatted_runs(p, prefix, cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=True)
            add_formatted_runs(p, body.strip(), cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=False)
            i += 1
            continue

        # 6. 参考文献区块
        if re.match(r"^参考文献[：:]?$", clean_line):
            in_references = True
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, "参考文献：", cn_font="黑体", en_font="Times New Roman", size_pt=16.0, base_bold=True)
            i += 1
            continue

        if in_references:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.25
            add_formatted_runs(p, clean_line, cn_font="仿宋", en_font="Times New Roman", size_pt=14.0, base_bold=False)
            i += 1
            continue

        # 7. 一级标题：一、...
        if re.match(r"^[一二三四五六七八九十]+、", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Pt(32)
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="黑体", en_font="Times New Roman", size_pt=16.0, base_bold=True)
            i += 1
            continue

        # 8. 二级标题：（一）...
        if re.match(r"^（[一二三四五六七八九十]+）", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Pt(32)
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(2)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="楷体", en_font="Times New Roman", size_pt=16.0, base_bold=False)
            i += 1
            continue

        # 9. 表题与图题
        if re.match(r"^(\*\*)?表\s*\d+", clean_line) or re.match(r"^表\s*\d+", clean_line.replace("**", "")):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="黑体", en_font="Times New Roman", size_pt=14.0, base_bold=True)
            i += 1
            continue

        if re.match(r"^(\*\*)?图\s*\d+", clean_line) or re.match(r"^图\s*\d+", clean_line.replace("**", "")):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(8)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="黑体", en_font="Times New Roman", size_pt=14.0, base_bold=True)
            i += 1
            continue

        # 10. 数据来源与附注行
        if clean_line.startswith("【数据来源：") or clean_line.startswith("注："):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(6)
            add_formatted_runs(p, clean_line, cn_font="仿宋", en_font="Times New Roman", size_pt=12.0, base_bold=False)
            i += 1
            continue

        # 11. 默认正文段落：三号仿宋 + Times New Roman，首行缩进 2 字符，两端对齐
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Pt(32)
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_after = Pt(2)
        add_formatted_runs(p, clean_line, cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=False)
        i += 1

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"Successfully converted: {md_path} -> {out_path}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert Obsidian Markdown thesis to standard Word (.docx)")
    parser.add_argument("input_md", help="Path to source Markdown file")
    parser.add_argument("output_docx", help="Path to destination .docx file")
    args = parser.parse_args()

    md_path = Path(args.input_md).expanduser().resolve()
    out_path = Path(args.output_docx).expanduser().resolve()
    if not md_path.exists():
        print(f"Error: input file not found: {md_path}", file=sys.stderr)
        sys.exit(1)
    convert_md_to_docx(md_path, out_path)


if __name__ == "__main__":
    main()
