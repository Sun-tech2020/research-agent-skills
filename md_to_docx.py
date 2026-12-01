#!/usr/bin/env python3
"""将 Obsidian 学术/智库 Markdown 终稿严格按《郑商所研究报告撰写及版面格式规定》转换为 Word (.docx)。"""

import argparse
import re
import sys
from pathlib import Path
from typing import List, Optional, Tuple

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt


def set_run_font(
    run,
    cn_font: str = "仿宋",
    en_font: str = "Times New Roman",
    size_pt: float = 16.0,
    bold: bool = False,
    superscript: bool = False,
    force_east_asia: bool = False,
) -> None:
    """设置 Run 的中英双轨字体、字号、加粗与上标属性。"""
    target_en = cn_font if force_east_asia else en_font
    run.font.name = target_en
    run.font.size = Pt(size_pt)
    run.bold = bold
    if superscript:
        run.font.superscript = True
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), target_en)
    rFonts.set(qn("w:hAnsi"), target_en)
    rFonts.set(qn("w:cs"), target_en)
    rFonts.set(qn("w:eastAsia"), cn_font)
    if force_east_asia:
        rFonts.set(qn("w:hint"), "eastAsia")


def init_zero_spacing(p, line_spacing: float = 1.5) -> None:
    """清除段前段后多余空白，严格统一行距。"""
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = line_spacing


def add_page_number_footer(section) -> None:
    """在页面底端居中插入普通数字页码（Word PAGE 域代码）。"""
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    init_zero_spacing(p, line_spacing=1.0)

    run_pre = p.add_run()
    set_run_font(run_pre, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5)
    run_pre._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w")))

    run_instr = p.add_run()
    set_run_font(run_instr, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5)
    run_instr._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w")))

    run_sep = p.add_run()
    set_run_font(run_sep, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5)
    run_sep._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))

    run_end = p.add_run()
    set_run_font(run_end, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5)
    run_end._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))


def normalize_chinese_quotes(text: str) -> str:
    """将正文中的英文直双引号 "..." 与孤立直引号规范替换为中文全角引号 “...”。"""
    # 成对直双引号替换
    result = []
    open_quote = True
    for ch in text:
        if ch == '"':
            result.append("“" if open_quote else "”")
            open_quote = not open_quote
        else:
            result.append(ch)
    return "".join(result)


def clean_markdown_artifacts(text: str) -> str:
    """清理历史转码或编辑残留的星号碎片、不间断空格并规范中文双引号。"""
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\*{2,}", "**", text)
    if text.count("**") % 2 == 1:
        text = text.replace("**", "")
    text = normalize_chinese_quotes(text)
    return text.strip()


def add_formatted_runs(
    paragraph,
    text: str,
    cn_font: str = "仿宋",
    en_font: str = "Times New Roman",
    size_pt: float = 16.0,
    base_bold: bool = False,
    enable_superscript_citations: bool = True,
) -> None:
    """解析行内加粗 (**...**)、行内公式 ($...$) 以及右上角上标引注 ([1]) 并写入段落。"""
    segments = re.split(r"(\*\*.*?\*\*)", text)
    for seg in segments:
        if not seg:
            continue
        is_bold = base_bold
        content = seg
        if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
            is_bold = True
            content = seg[2:-2]
        content = re.sub(r"\$([^$]+)\$", r"\1", content)
        if not content:
            continue

        # 拆出中文共享标点（“ ” ‘ ’ — …）单独强制走 eastAsia 中文字体，避免被 Times New Roman 渲染成窄西文引号
        tokens = re.split(r"([“”‘’—…]+|\[\d+\])", content) if enable_superscript_citations else re.split(r"([“”‘’—…]+)", content)
        for token in tokens:
            if not token:
                continue
            is_sup = bool(enable_superscript_citations and re.fullmatch(r"\[\d+\]", token))
            is_cn_punct = bool(re.fullmatch(r"[“”‘’—…]+", token))
            run = paragraph.add_run(token)
            set_run_font(
                run,
                cn_font=cn_font,
                en_font=en_font,
                size_pt=size_pt,
                bold=is_bold,
                superscript=is_sup,
                force_east_asia=is_cn_punct,
            )


def set_full_black_table_borders(table) -> None:
    """设置整张表格为全框黑色实线（杜绝 Word 虚线网格）。"""
    tblPr = table._tbl.tblPr
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        tblPr.remove(tblBorders)
    borders_xml = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders_xml)


def set_cell_shading(cell, fill_hex: str) -> None:
    """设置单元格背景填充色。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def parse_markdown_table(lines: List[str], start_idx: int) -> Tuple[List[List[str]], int]:
    """解析连续的 Markdown 表格行，自动剔除分隔行和空占位表头行。"""
    raw_rows: List[List[str]] = []
    idx = start_idx
    while idx < len(lines):
        line = lines[idx].strip()
        if not (line.startswith("|") and line.endswith("|")):
            break
        inner = line[1:-1].strip()
        if re.fullmatch(r"[\s|:-]+", inner):
            idx += 1
            continue
        cells = [clean_markdown_artifacts(c.strip()) for c in line.strip("|").split("|")]
        if any(c for c in cells):
            raw_rows.append(cells)
        idx += 1
    return raw_rows, idx


def render_black_grid_table(doc: docx.Document, rows_data: List[List[str]]) -> None:
    """按官方规定渲染纯白底、全黑实线表格：表头小4号(12pt)仿宋加粗，表内小4号(12pt)仿宋。"""
    if not rows_data:
        return
    num_cols = max(len(r) for r in rows_data)
    table = doc.add_table(rows=len(rows_data), cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_full_black_table_borders(table)

    for r_idx, row_vals in enumerate(rows_data):
        row = table.rows[r_idx]
        for c_idx in range(num_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cell.text = ""
            p = cell.paragraphs[0]
            init_zero_spacing(p, line_spacing=1.15)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            if r_idx == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_formatted_runs(p, val, cn_font="仿宋", en_font="Times New Roman", size_pt=12.0, base_bold=True, enable_superscript_citations=False)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                add_formatted_runs(p, val, cn_font="仿宋", en_font="Times New Roman", size_pt=12.0, base_bold=False, enable_superscript_citations=False)
    # 表格与下方紧邻段落/标题之间增加缓冲空行，避免标题紧贴表框
    add_blank_line(doc, size_pt=10.5, line_spacing=1.0)


def resolve_image_path(img_ref: str, md_dir: Path) -> Optional[Path]:
    """解析 Markdown 中的图片路径。"""
    img_ref = img_ref.strip().strip("<>").split("|")[0].strip()
    candidate = Path(img_ref)
    if candidate.is_absolute() and candidate.exists():
        return candidate
    rel = (md_dir / candidate).resolve()
    if rel.exists():
        return rel
    for parent in [md_dir, md_dir.parent, md_dir.parent.parent]:
        for sub in ["images", "attachments", "模型数据/images"]:
            p = parent / sub / candidate.name
            if p.exists():
                return p
    return None


def add_blank_line(doc: docx.Document, size_pt: float = 16.0, line_spacing: float = 1.5) -> None:
    """插入严格 0 段距的标准空行。"""
    p = doc.add_paragraph()
    init_zero_spacing(p, line_spacing=line_spacing)
    run = p.add_run("")
    set_run_font(run, cn_font="仿宋", en_font="Times New Roman", size_pt=size_pt)


def convert_md_to_docx(md_path: Path, out_path: Path) -> None:
    """读取 Markdown 终稿并严格按郑商所官方版面规定生成 Word (.docx)。"""
    raw_text = md_path.read_text(encoding="utf-8")
    lines = raw_text.splitlines()
    md_dir = md_path.parent

    doc = docx.Document()
    # 1. 页面设置：A4 (210mm x 297mm)，上下 25.4mm，左右 31.8mm，页码居中
    sec = doc.sections[0]
    sec.page_width = Mm(210.0)
    sec.page_height = Mm(297.0)
    sec.top_margin = Mm(25.4)
    sec.bottom_margin = Mm(25.4)
    sec.left_margin = Mm(31.8)
    sec.right_margin = Mm(31.8)
    sec.footer_distance = Cm(1.75)
    add_page_number_footer(sec)

    # 清除 Normal 样式默认段后距，全局锁定 1.5 倍行距
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(16)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(0)
    normal_style.paragraph_format.line_spacing = 1.5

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
            render_black_grid_table(doc, table_rows)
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
            init_zero_spacing(p, line_spacing=1.5)
            run = p.add_run(formula_text)
            set_run_font(run, cn_font="仿宋", en_font="Times New Roman", size_pt=14.0)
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
                init_zero_spacing(p_img, line_spacing=1.0)
                p_img.add_run().add_picture(str(resolved), width=Cm(14.0))
                if alt_text:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    init_zero_spacing(p_cap, line_spacing=1.5)
                    add_formatted_runs(p_cap, clean_markdown_artifacts(alt_text), cn_font="仿宋", en_font="Times New Roman", size_pt=14.0, base_bold=True, enable_superscript_citations=False)
            i += 1
            continue

        clean_line = clean_markdown_artifacts(line.lstrip("#").strip())

        # 4. 主标题：顶部空一行，2号(22pt)方正小标宋简体，居中，固定行距 35 磅，下方空一行
        if not title_emitted:
            add_blank_line(doc, size_pt=16.0, line_spacing=1.0)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            p.paragraph_format.line_spacing = Pt(35)
            add_formatted_runs(p, clean_line, cn_font="方正小标宋简体", en_font="Times New Roman", size_pt=22.0, base_bold=False, enable_superscript_citations=False)
            title_emitted = True
            i += 1
            if i < len(lines) and lines[i].strip().startswith("——"):
                sub_p = doc.add_paragraph()
                sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                sub_p.paragraph_format.space_before = Pt(0)
                sub_p.paragraph_format.space_after = Pt(0)
                sub_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                sub_p.paragraph_format.line_spacing = Pt(35)
                add_formatted_runs(sub_p, clean_markdown_artifacts(lines[i].strip()), cn_font="方正小标宋简体", en_font="Times New Roman", size_pt=22.0, base_bold=False, enable_superscript_citations=False)
                i += 1
            add_blank_line(doc, size_pt=16.0, line_spacing=1.0)
            continue

        # 5. 摘要：3号(16pt)楷体加粗前缀，3号楷体正文，1.5倍行距，首行缩进2字符，下方空一行
        if re.match(r"^摘\s*要[：:]", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            init_zero_spacing(p, line_spacing=1.5)
            p.paragraph_format.first_line_indent = Pt(32)
            parts = re.split(r"([：:])", clean_line, maxsplit=1)
            prefix = "摘  要："
            body = parts[2].strip() if len(parts) > 2 else ""
            if len(body) > 290:
                print(f"[WARNING] 摘要正文长度为 {len(body)} 字，建议控制在 260 字以内以确保摘要与关键词稳居第一页！", file=sys.stderr)
            add_formatted_runs(p, prefix, cn_font="楷体", en_font="Times New Roman", size_pt=16.0, base_bold=True, enable_superscript_citations=False)
            add_formatted_runs(p, body, cn_font="楷体", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=False)
            add_blank_line(doc, size_pt=16.0, line_spacing=1.0)
            i += 1
            continue

        # 6. 关键词：3号(16pt)楷体加粗前缀，3号楷体正文，1.5倍行距，首行缩进2字符，随后正文另起一页
        if re.match(r"^关键词[：:]", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            init_zero_spacing(p, line_spacing=1.5)
            p.paragraph_format.first_line_indent = Pt(32)
            parts = re.split(r"([：:])", clean_line, maxsplit=1)
            prefix = "关键词："
            body = parts[2].strip() if len(parts) > 2 else ""
            add_formatted_runs(p, prefix, cn_font="楷体", en_font="Times New Roman", size_pt=16.0, base_bold=True, enable_superscript_citations=False)
            add_formatted_runs(p, body, cn_font="楷体", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=False)
            doc.add_page_break()
            i += 1
            continue

        # 7. 参考文献区块：强制另起一页，黑体3号(16pt)居左；条目3号(16pt)仿宋+TNR，序号后无多余空格
        if re.match(r"^参考文献[：:]?$", clean_line):
            in_references = True
            doc.add_page_break()
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            init_zero_spacing(p, line_spacing=1.5)
            add_formatted_runs(p, "参考文献：", cn_font="黑体", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=False)
            i += 1
            continue

        if in_references:
            ref_line = re.sub(r"^(\[\d+\])\s+", r"\1", clean_line)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            init_zero_spacing(p, line_spacing=1.5)
            add_formatted_runs(p, ref_line, cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=False)
            i += 1
            continue

        # 8. 一级标题：3号黑体，左空二字，严格1.5倍行距且无额外段距
        if re.match(r"^[一二三四五六七八九十]+、", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            init_zero_spacing(p, line_spacing=1.5)
            p.paragraph_format.first_line_indent = Pt(32)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="黑体", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=False)
            i += 1
            continue

        # 9. 二级标题：3号楷体，左空二字，严格1.5倍行距且无额外段距
        if re.match(r"^（[一二三四五六七八九十]+）", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            init_zero_spacing(p, line_spacing=1.5)
            p.paragraph_format.first_line_indent = Pt(32)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="楷体", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=False)
            i += 1
            continue

        # 10. 三/四级标题：3号仿宋，左空二字，严格1.5倍行距
        if re.match(r"^(\d+\.\s+|（\d+）)", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            init_zero_spacing(p, line_spacing=1.5)
            p.paragraph_format.first_line_indent = Pt(32)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=True)
            i += 1
            continue

        # 11. 表题与图题：4号(14pt)仿宋加粗居中，1.5倍行距
        if re.match(r"^(\*\*)?表\s*\d+", clean_line) or re.match(r"^表\s*\d+", clean_line.replace("**", "")):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            init_zero_spacing(p, line_spacing=1.5)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="仿宋", en_font="Times New Roman", size_pt=14.0, base_bold=True, enable_superscript_citations=False)
            i += 1
            continue

        if re.match(r"^(\*\*)?图\s*\d+", clean_line) or re.match(r"^图\s*\d+", clean_line.replace("**", "")):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            init_zero_spacing(p, line_spacing=1.5)
            add_formatted_runs(p, clean_line.replace("**", ""), cn_font="仿宋", en_font="Times New Roman", size_pt=14.0, base_bold=True, enable_superscript_citations=False)
            i += 1
            continue

        # 12. 表格单位行：5号(10.5pt)仿宋居右
        if re.match(r"^单位[：:]", clean_line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            init_zero_spacing(p, line_spacing=1.0)
            add_formatted_runs(p, clean_line, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5, base_bold=False, enable_superscript_citations=False)
            i += 1
            continue

        # 13. 资料来源与附注行：5号(10.5pt)仿宋居左，单倍行距
        if clean_line.startswith("【数据来源：") or clean_line.startswith("数据来源：") or clean_line.startswith("注："):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            init_zero_spacing(p, line_spacing=1.0)
            add_formatted_runs(p, clean_line, cn_font="仿宋", en_font="Times New Roman", size_pt=10.5, base_bold=False, enable_superscript_citations=False)
            i += 1
            continue

        # 14. 正文段落：3号(16pt)仿宋 + Times New Roman，首行缩进2字符，严格1.5倍行距，引注上标
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        init_zero_spacing(p, line_spacing=1.5)
        p.paragraph_format.first_line_indent = Pt(32)
        add_formatted_runs(p, clean_line, cn_font="仿宋", en_font="Times New Roman", size_pt=16.0, base_bold=False, enable_superscript_citations=True)
        i += 1

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"Successfully converted: {md_path} -> {out_path}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert Obsidian Markdown thesis to ZCE standard Word (.docx)")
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
