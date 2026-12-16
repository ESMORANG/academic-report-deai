#!/usr/bin/env python3
"""通用中文高校课程报告/学术论文 Word 生成器（纯黑传统学术排版：无页眉、无彩色与装饰横线、极简数字页码、防打开弹窗）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

BLACK = RGBColor(0x00, 0x00, 0x00)


def set_run_font(run, cn="宋体", en="Times New Roman", size=12, bold=False, color=BLACK):
    run.font.name = en
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), cn)
    rFonts.set(qn("w:ascii"), en)
    rFonts.set(qn("w:hAnsi"), en)


def add_field(run, field_name):
    fld1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    instr = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>')
    fld2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    fld3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    for el in (fld1, instr, fld2, fld3):
        run._r.append(el)


def set_cell_borders(cell, top=None, bottom=None, left="none", right="none"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        if spec == "none" or spec is None:
            el.set(qn("w:val"), "nil")
        else:
            val, sz, color = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def parse_md(md_path: Path):
    lines = md_path.read_text(encoding="utf-8").splitlines()
    meta, refs, body = {}, [], []
    for line in lines:
        if line.startswith("@REF "):
            k, v = line[5:].split("|", 1)
            refs.append((k.strip(), v.strip()))
        elif line.startswith("@") and " " in line:
            k, v = line[1:].split(" ", 1)
            meta[k.strip().upper()] = v.strip()
        else:
            body.append(line)
    ref_map = {k: i + 1 for i, (k, _) in enumerate(refs)}
    return meta, refs, ref_map, body


def write_body_runs(para, text, ref_map, size=12, cn="宋体", color=BLACK):
    parts = re.split(r"(\[@[a-zA-Z0-9_]+(?:,\s*@[a-zA-Z0-9_]+)*\])", text)
    for part in parts:
        if part.startswith("[@") and part.endswith("]"):
            keys = [k.strip().lstrip("@") for k in part[1:-1].split(",")]
            nums = [str(ref_map[k]) for k in keys]
            r = para.add_run(f"[{','.join(nums)}]")
            set_run_font(r, cn=cn, size=size, color=BLACK)
            r.font.superscript = True
        elif part:
            r = para.add_run(part)
            set_run_font(r, cn=cn, size=size, color=color)


def add_body_para(doc, text, ref_map, indent=True, size=12, space_after=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    if indent:
        pf.first_line_indent = Pt(size * 2)
    write_body_runs(p, text, ref_map, size=size)
    return p


def configure_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = BLACK
    rPr = normal._element.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:eastAsia"), "宋体")
    rPr.insert(0, rFonts)

    for lvl, cn, sz in ((1, "黑体", 15), (2, "黑体", 13.5)):
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = BLACK
        rPr = st._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), cn)

    # 禁止写入 w:updateFields=true，避免 Word COM 打开时弹“是否更新域”确认框导致挂起；
    # 目录域与页码域由 export_word_pdf.ps1 显式调用 Update() 更新并保存。


def build_doc(md_path: Path, out_path: Path, overrides: dict):
    meta, refs, ref_map, body = parse_md(md_path)
    meta.update({k: v for k, v in overrides.items() if v})

    course_name = meta.get("COURSE_NAME", meta.get("COURSE", "课程名称"))
    course_title = meta.get("COURSE_TITLE", f"《{course_name}》课程报告")
    author = meta.get("AUTHOR", "姓名")
    stu_id = meta.get("STUDENT_ID", "")
    class_id = meta.get("CLASS_ID", "")
    date_str = meta.get("DATE", "")
    title = meta.get("TITLE", md_path.stem)
    subtitle = meta.get("SUBTITLE", "")

    doc = Document()
    configure_styles(doc)

    # 页面与传统纯黑高校课程报告封面（无彩色、无顶部装饰线）
    s = doc.sections[0]
    s.different_first_page_header_footer = True
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.top_margin, s.bottom_margin = Cm(2.54), Cm(2.54)
    s.left_margin, s.right_margin = Cm(2.8), Cm(2.8)

    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_before = Pt(42)
    p_top.paragraph_format.space_after = Pt(10)
    set_run_font(p_top.add_run(course_title), cn="黑体", size=20, bold=True, color=BLACK)

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(76)
    p_t.paragraph_format.space_after = Pt(14)
    set_run_font(p_t.add_run(title), cn="黑体", size=22, bold=True, color=BLACK)

    if subtitle:
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_after = Pt(110)
        set_run_font(p_sub.add_run(subtitle), cn="宋体", size=14, bold=False, color=BLACK)

    info_rows = [("课程名称", course_name), ("姓　　名", author)]
    if stu_id:
        info_rows.append(("学　　号", stu_id))
    if class_id:
        info_rows.append(("班　　级", class_id))
    if date_str:
        info_rows.append(("完成日期", date_str))

    tbl = doc.add_table(rows=len(info_rows), cols=2)
    tbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for i, (k, v) in enumerate(info_rows):
        c0, c1 = tbl.cell(i, 0), tbl.cell(i, 1)
        c0.width, c1.width = Cm(3.2), Cm(6.4)
        set_cell_borders(c0, bottom=None)
        set_cell_borders(c1, bottom=("single", 4, "000000"))
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.alignment, p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER
        for p in (p0, p1):
            p.paragraph_format.space_before = Pt(7)
            p.paragraph_format.space_after = Pt(7)
        set_run_font(p0.add_run(k + "："), cn="宋体", size=14, bold=True, color=BLACK)
        set_run_font(p1.add_run(v), cn="宋体", size=14, bold=False, color=BLACK)
    doc.add_page_break()

    # 默认彻底清空所有页眉（无文字、无边框）；首页无页码，普通页居中纯黑数字页码
    for hdr in (s.header, s.first_page_header):
        hdr.is_linked_to_previous = False
        for p in hdr.paragraphs:
            p.text = ""
    s.first_page_footer.is_linked_to_previous = False
    for p in s.first_page_footer.paragraphs:
        p.text = ""

    ftr = s.footer
    ftr.is_linked_to_previous = False
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_pg = fp.add_run()
    set_run_font(r_pg, cn="宋体", en="Times New Roman", size=10, color=BLACK)
    add_field(r_pg, "PAGE")

    # 第2页：纯黑自动更新目录
    p_toc_h = doc.add_paragraph()
    p_toc_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_h.paragraph_format.space_before = Pt(6)
    p_toc_h.paragraph_format.space_after = Pt(16)
    set_run_font(p_toc_h.add_run("目　　录"), cn="黑体", size=16, bold=True, color=BLACK)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    set_run_font(r_toc, cn="宋体", size=12, color=BLACK)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    doc.add_page_break()

    # 第3页顶部：纯黑题头 + 摘要 + 关键词（无装饰底线）
    p_ht = doc.add_paragraph()
    p_ht.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ht.paragraph_format.space_before = Pt(0)
    p_ht.paragraph_format.space_after = Pt(4)
    set_run_font(p_ht.add_run(title), cn="黑体", size=16, bold=True, color=BLACK)

    if subtitle:
        p_hst = doc.add_paragraph()
        p_hst.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_hst.paragraph_format.space_before = Pt(0)
        p_hst.paragraph_format.space_after = Pt(6)
        set_run_font(p_hst.add_run(subtitle), cn="宋体", size=13, bold=True, color=BLACK)

    au_bits = [x for x in (f"学号：{stu_id}" if stu_id else "", f"班级：{class_id}" if class_id else "") if x]
    au_line = f"{author}（{'，'.join(au_bits)}）" if au_bits else author
    p_au = doc.add_paragraph()
    p_au.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_au.paragraph_format.space_after = Pt(14)
    set_run_font(p_au.add_run(au_line), cn="楷体", size=11, color=BLACK)

    if meta.get("ABSTRACT"):
        p_abs = doc.add_paragraph()
        p_abs.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_abs.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        p_abs.paragraph_format.first_line_indent = Pt(21)
        p_abs.paragraph_format.space_after = Pt(4)
        set_run_font(p_abs.add_run("摘要："), cn="黑体", size=10.5, bold=True, color=BLACK)
        set_run_font(p_abs.add_run(meta["ABSTRACT"]), cn="宋体", size=10.5, color=BLACK)

    if meta.get("KEYWORDS"):
        p_kw = doc.add_paragraph()
        p_kw.paragraph_format.first_line_indent = Pt(21)
        p_kw.paragraph_format.space_before = Pt(2)
        p_kw.paragraph_format.space_after = Pt(14)
        set_run_font(p_kw.add_run("关键词："), cn="黑体", size=10.5, bold=True, color=BLACK)
        set_run_font(p_kw.add_run(meta["KEYWORDS"]), cn="宋体", size=10.5, color=BLACK)

    # 正文与插图（全部纯黑、无底边框线、段后 0pt）
    fig_idx = 0
    first_h1 = True
    base_dir = md_path.resolve().parent
    for raw in body:
        line = raw.strip()
        if not line:
            continue
        if line.startswith("# "):
            p = doc.add_heading(level=1)
            pf = p.paragraph_format
            pf.space_before = Pt(8 if first_h1 else 14)
            pf.space_after = Pt(6)
            pf.keep_with_next = True
            first_h1 = False
            set_run_font(p.add_run(line[2:].strip()), cn="黑体", size=15, bold=True, color=BLACK)
        elif line.startswith("## "):
            p = doc.add_heading(level=2)
            pf = p.paragraph_format
            pf.space_before = Pt(10)
            pf.space_after = Pt(4)
            pf.keep_with_next = True
            set_run_font(p.add_run(line[3:].strip()), cn="黑体", size=13.5, bold=True, color=BLACK)
        elif line.startswith("!["):
            m = re.match(r"!\[(.*?)\]\((.*?)\)", line)
            if not m:
                continue
            caption, img_rel = m.group(1), m.group(2)
            img_path = (base_dir / img_rel).resolve()
            fig_idx += 1
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(3)
            p_img.paragraph_format.keep_with_next = True
            p_img.add_run().add_picture(str(img_path), width=Inches(5.4))

            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_before = Pt(0)
            p_cap.paragraph_format.space_after = Pt(8)
            set_run_font(p_cap.add_run(f"图{fig_idx} {caption}"), cn="宋体", size=10.5, color=BLACK)
        else:
            add_body_para(doc, line, ref_map, space_after=0)

    if refs:
        p_rh = doc.add_heading(level=1)
        p_rh.paragraph_format.space_before = Pt(14)
        p_rh.paragraph_format.space_after = Pt(6)
        p_rh.paragraph_format.keep_with_next = True
        set_run_font(p_rh.add_run("参考文献"), cn="黑体", size=15, bold=True, color=BLACK)
        for i, (_, citation) in enumerate(refs, 1):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf = p.paragraph_format
            pf.left_indent = Pt(22)
            pf.first_line_indent = Pt(-22)
            pf.line_spacing = 1.25
            pf.space_after = Pt(2)
            set_run_font(p.add_run(f"[{i}] {citation}"), cn="宋体", size=10.5, color=BLACK)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"SAVED: {out_path}")


def main():
    parser = argparse.ArgumentParser(description="将 Markdown 报告生成纯黑高校传统排版中文 Word 文档")
    parser.add_argument("md", help="输入 Markdown 文件路径")
    parser.add_argument("-o", "--output", help="输出 .docx 路径（默认同目录同名.docx）")
    parser.add_argument("--course-name", default="", help="课程名称（务必与作业要求逐字一致）")
    parser.add_argument("--course-title", default="", help="封面顶部报告标头（默认《课程名称》课程报告）")
    parser.add_argument("--author", default="")
    parser.add_argument("--student-id", default="")
    parser.add_argument("--class-id", default="")
    parser.add_argument("--date", default="")
    args = parser.parse_args()

    md_path = Path(args.md)
    if not md_path.exists():
        print(f"错误: 文件不存在 -> {md_path}")
        sys.exit(1)
    out_path = Path(args.output) if args.output else md_path.with_suffix(".docx")
    overrides = {
        "COURSE_NAME": args.course_name,
        "COURSE_TITLE": args.course_title,
        "AUTHOR": args.author,
        "STUDENT_ID": args.student_id,
        "CLASS_ID": args.class_id,
        "DATE": args.date,
    }
    build_doc(md_path, out_path, overrides)


if __name__ == "__main__":
    main()
