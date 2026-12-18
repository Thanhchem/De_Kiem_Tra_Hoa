# -*- coding: utf-8 -*-
"""
XUẤT 6 FILE WORD (.docx) CHO 3 ĐỀ KIỂM TRA CUỐI HỌC KÌ 1 - HÓA HỌC 11 (NĂM HỌC 2026 - 2027)
Mã đề: 111 (Đề 01), 112 (Đề 02), 113 (Đề 03).
Tuân thủ 100% quy chuẩn FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH).
"""

import os
import sys
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from form_de_kiem_tra import (
    setup_header_footer, build_title_block, add_section_header,
    render_question_prompt, render_options_no_table, render_statement,
    add_solution_no_table, add_student_writing_lines, render_rich_text,
    COLOR_PRIMARY, COLOR_CORRECT, COLOR_SOLUTION
)
from data_3_de_ck1_hoa11_2026_2027 import ALL_EXAMS, verify_matrix

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
os.makedirs(OUT_DIR, exist_ok=True)


def set_cell_background(cell, hex_color):
    tcPr = cell._element.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=80, bottom=80, left=100, right=100):
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(tbl, color="B0BEC5", sz="4"):
    tblPr = tbl._element.xpath('w:tblPr')
    if tblPr:
        tblBorders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'</w:tblBorders>'
        )
        tblPr[0].append(tblBorders)


def add_answer_key_page(doc, exam):
    """Thêm trang Bảng đáp án & Biểu điểm tổng hợp ở cuối Bản Giáo Viên."""
    doc.add_page_break()

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(4)
    p_title.paragraph_format.space_after = Pt(6)
    r = p_title.add_run(f"BẢNG ĐÁP ÁN & BIỂU ĐIỂM TỔNG HỢP (ĐỀ SỐ {exam['exam_num']} – MÃ ĐỀ {exam['exam_code']})")
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.color.rgb = COLOR_CORRECT

    # 1. Phần I
    p1h = doc.add_paragraph()
    p1h.paragraph_format.space_before = Pt(4)
    p1h.paragraph_format.space_after = Pt(3)
    render_rich_text(p1h, "*1. Phần I – Trắc nghiệm nhiều phương án lựa chọn (3,0 điểm – 0,25 đ/câu)*", base_size=10.5, base_bold=True, base_color=COLOR_PRIMARY)

    t1 = doc.add_table(rows=2, cols=13)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t1)
    for j in range(13):
        w = Cm(1.8) if j == 0 else Cm(1.35)
        for i in range(2):
            c = t1.cell(i, j)
            c.width = w
            set_cell_margins(c, top=70, bottom=70, left=50, right=50)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if i == 0:
                set_cell_background(c, "E8F5E9")
                txt = "Câu" if j == 0 else str(j)
                rr = p.add_run(txt)
                rr.bold = True
            else:
                txt = "Đáp án" if j == 0 else exam["p1"][j - 1]["correct"]
                rr = p.add_run(txt)
                rr.bold = True
                if j > 0:
                    rr.font.color.rgb = COLOR_CORRECT
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(10)

    # 2. Phần II
    p2h = doc.add_paragraph()
    p2h.paragraph_format.space_before = Pt(8)
    p2h.paragraph_format.space_after = Pt(3)
    render_rich_text(p2h, "*2. Phần II – Trắc nghiệm Đúng / Sai (2,0 điểm – 0,25 đ/ý)*", base_size=10.5, base_bold=True, base_color=COLOR_PRIMARY)

    t2 = doc.add_table(rows=3, cols=6)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t2)
    h2 = ["Câu", "Chủ đề", "Ý a)", "Ý b)", "Ý c)", "Ý d)"]
    w2 = [Cm(2.0), Cm(8.8), Cm(1.8), Cm(1.8), Cm(1.8), Cm(1.8)]
    for j, txt in enumerate(h2):
        c = t2.cell(0, j)
        c.width = w2[j]
        set_cell_background(c, "E8F5E9")
        set_cell_margins(c, top=70, bottom=70, left=80, right=80)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = p.add_run(txt)
        rr.bold = True
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(10)

    for idx, q in enumerate(exam["p2"]):
        row_cells = [f"Câu {q['num']}", q["title"]] + [it[2] for it in q["items"]]
        for j, txt in enumerate(row_cells):
            c = t2.cell(idx + 1, j)
            c.width = w2[j]
            set_cell_margins(c, top=70, bottom=70, left=80, right=80)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 1 else WD_ALIGN_PARAGRAPH.CENTER
            rr = p.add_run(txt)
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(10)
            if j == 0:
                rr.bold = True
            elif j >= 2:
                rr.bold = True
                rr.font.color.rgb = COLOR_CORRECT if txt == "Đúng" else RGBColor(97, 97, 97)

    # 3. Phần III
    p3h = doc.add_paragraph()
    p3h.paragraph_format.space_before = Pt(8)
    p3h.paragraph_format.space_after = Pt(3)
    render_rich_text(p3h, "*3. Phần III – Trắc nghiệm Trả lời ngắn (2,0 điểm – 0,5 đ/câu)*", base_size=10.5, base_bold=True, base_color=COLOR_PRIMARY)

    t3 = doc.add_table(rows=2, cols=5)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t3)
    w3 = [Cm(2.8), Cm(3.8), Cm(3.8), Cm(3.8), Cm(3.8)]
    for j in range(5):
        for i in range(2):
            c = t3.cell(i, j)
            c.width = w3[j]
            set_cell_margins(c, top=70, bottom=70, left=80, right=80)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if i == 0:
                set_cell_background(c, "E8F5E9")
                txt = "Câu" if j == 0 else f"Câu {exam['p3'][j - 1]['num']} ({exam['p3'][j - 1]['lesson']})"
                rr = p.add_run(txt)
                rr.bold = True
            else:
                txt = "Đáp án" if j == 0 else exam["p3"][j - 1]["answer"]
                rr = p.add_run(txt)
                rr.bold = True
                if j > 0:
                    rr.font.color.rgb = COLOR_CORRECT
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(10)

    # 4. Phần IV
    p4h = doc.add_paragraph()
    p4h.paragraph_format.space_before = Pt(8)
    p4h.paragraph_format.space_after = Pt(3)
    render_rich_text(p4h, "*4. Phần IV – Tự luận (3,0 điểm – 1,0 đ/câu)*", base_size=10.5, base_bold=True, base_color=COLOR_PRIMARY)

    t4 = doc.add_table(rows=4, cols=3)
    t4.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t4)
    w4 = [Cm(2.4), Cm(13.8), Cm(1.8)]
    h4 = ["Câu", "Tóm tắt đáp số & Biểu điểm", "Điểm"]
    for j, txt in enumerate(h4):
        c = t4.cell(0, j)
        c.width = w4[j]
        set_cell_background(c, "E8F5E9")
        set_cell_margins(c, top=70, bottom=70, left=80, right=80)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = p.add_run(txt)
        rr.bold = True
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(10)

    for idx, q in enumerate(exam["p4"]):
        c0 = t4.cell(idx + 1, 0)
        c0.width = w4[0]
        set_cell_margins(c0, top=70, bottom=70, left=80, right=80)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(f"Câu {q['num']}\n({q['lesson']})")
        r0.bold = True
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(9.5)

        c1 = t4.cell(idx + 1, 1)
        c1.width = w4[1]
        set_cell_margins(c1, top=70, bottom=70, left=100, right=100)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        render_rich_text(p1, q["summary_ans"], base_size=10)

        c2 = t4.cell(idx + 1, 2)
        c2.width = w4[2]
        set_cell_margins(c2, top=70, bottom=70, left=50, right=50)
        p2 = c2.paragraphs[0]
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run("1,0 đ")
        r2.bold = True
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(10)
        r2.font.color.rgb = COLOR_CORRECT


def export_exam_docx(exam, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)

    num = exam["exam_num"]
    code = exam["exam_code"]

    build_title_block(
        doc,
        school_line="SỞ GIÁO DỤC VÀ ĐÀO TẠO THÀNH PHỐ HUẾ",
        exam_title=f"ĐỀ KIỂM TRA CUỐI HỌC KÌ I – NĂM HỌC 2026 - 2027 (ĐỀ SỐ {num})",
        subject_line="MÔN: HOÁ HỌC - LỚP 11",
        num_pages="04",
        duration="45 phút",
        exam_code=code,
        atomic_masses=exam["atomic_masses"],
        is_teacher=is_teacher
    )

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm)",
        "Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án (0,25 điểm/câu)."
    )
    for q in exam["p1"]:
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(3)
        p_q.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p_q, f"Câu {q['num']}. {q['stem']}")
        render_options_no_table(doc, q["opts"], is_teacher=is_teacher)
        if is_teacher:
            add_solution_no_table(doc, q["solution"])

    # PHẦN II
    add_section_header(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm)",
        "Thí sinh trả lời từ câu 13 đến câu 14. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai (0,25 điểm/ý)."
    )
    for q in exam["p2"]:
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(4)
        p_q.paragraph_format.space_after = Pt(2)
        render_question_prompt(p_q, f"Câu {q['num']}. {q['stem']}")
        for lbl, txt, ans, _, _ in q["items"]:
            p_it = doc.add_paragraph()
            p_it.paragraph_format.left_indent = Cm(0.6)
            p_it.paragraph_format.space_before = Pt(1.5)
            p_it.paragraph_format.space_after = Pt(1.5)
            render_statement(p_it, f"{lbl}) {txt}", ans=(ans if is_teacher else None), is_teacher=is_teacher)
        if is_teacher:
            add_solution_no_table(doc, q["solution"])

    # PHẦN III
    add_section_header(
        doc,
        "PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (2,0 điểm)",
        "Thí sinh trả lời từ câu 15 đến câu 18. Mỗi câu trả lời đúng được 0,5 điểm."
    )
    for q in exam["p3"]:
        lines = q["stem"].split("\n")
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(3.5)
        p_q.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p_q, f"Câu {q['num']}. {lines[0]}")
        for extra in lines[1:]:
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.left_indent = Cm(0.5)
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(1)
            render_rich_text(p_ex, extra.strip(), base_size=10.5)

        if not is_teacher:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.6)
            p_ans.paragraph_format.space_before = Pt(2)
            p_ans.paragraph_format.space_after = Pt(3)
            r_ans = p_ans.add_run("Đáp số / Trả lời: .......................................................................................")
            r_ans.font.name = "Times New Roman"
            r_ans.font.size = Pt(10.5)
            r_ans.italic = True
        else:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.6)
            p_ans.paragraph_format.space_before = Pt(2)
            p_ans.paragraph_format.space_after = Pt(1.5)
            render_rich_text(p_ans, f"► *Đáp số chuẩn:* *{q['answer']}*", base_size=10.5, base_bold=True, base_color=COLOR_CORRECT)
            add_solution_no_table(doc, q["solution"])

    # PHẦN IV
    add_section_header(
        doc,
        "PHẦN IV. Tự luận (3,0 điểm)",
        "Thí sinh trình bày lời giải chi tiết từ câu 19 đến câu 21 (1,0 điểm/câu)."
    )
    for q in exam["p4"]:
        lines = q["stem"].split("\n")
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(4)
        p_q.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p_q, f"Câu {q['num']}. ({q['points']}) {lines[0]}")
        for extra in lines[1:]:
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.left_indent = Cm(0.5)
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(1)
            render_rich_text(p_ex, extra.strip(), base_size=10.5)

        if not is_teacher:
            p_lb = doc.add_paragraph()
            p_lb.paragraph_format.left_indent = Cm(0.4)
            p_lb.paragraph_format.space_before = Pt(2)
            p_lb.paragraph_format.space_after = Pt(1)
            r_lb = p_lb.add_run("Bài làm:")
            r_lb.font.name = "Times New Roman"
            r_lb.font.size = Pt(10.5)
            r_lb.italic = True
            add_student_writing_lines(doc, num_lines=6)
        else:
            add_solution_no_table(doc, q["solution"])

    # Kết đề
    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(4)
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_end = p_end.add_run("---------- HẾT ----------")
    r_end.font.name = "Times New Roman"
    r_end.font.size = Pt(11)
    r_end.bold = True

    if is_teacher:
        add_answer_key_page(doc, exam)

    suffix = "GiaoVien" if is_teacher else "HocSinh"
    fname = f"De_Kiem_Tra_CK1_Hoa_11_2026_2027_De{num}_Ma{code}_{suffix}.docx"
    fpath = os.path.join(OUT_DIR, fname)
    doc.save(fpath)
    print(f"  [DOCX] {fname}")
    return fpath


def main():
    verify_matrix()
    for ex in ALL_EXAMS:
        export_exam_docx(ex, is_teacher=False)
        export_exam_docx(ex, is_teacher=True)
    print("HOAN THANH XUAT 6 FILE WORD!")


if __name__ == "__main__":
    main()
