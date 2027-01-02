# -*- coding: utf-8 -*-
"""
Xuất bản 2 file Word (.docx) chuẩn FORM ĐỀ KIỂM TRA (0 bảng trong nội dung):
Đề kiểm tra Cuối kì I - Môn Hóa học 11 - Trường THPT Phan Đăng Lưu - Mã đề 1118
"""

import os
import sys
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_HF_GREEN_HEX,
    COLOR_CORRECT,
    add_p_border_bottom,
    set_run_style,
    setup_header_footer,
    add_section_header,
    add_student_writing_lines,
)
from docx_helper_pdl1118 import (
    COLOR_BLACK,
    OUT_DIR,
    BASE_NAME,
    render_rich,
    build_title_block,
    add_question_p,
    add_center_image,
    add_mcq_options,
    add_solution_block,
)
from data_pdl1118_part1 import P1_QUESTIONS, P2_QUESTIONS
from data_pdl1118_part2 import P3_QUESTIONS, P4_QUESTIONS


def verify_math():
    """Kiểm chứng tự động 100% phép toán bằng Python."""
    # P3 Câu 4: C3H8O
    m_x = 3 * 12 + 8 * 1 + 16
    pct_c = round((3 * 12 / m_x) * 100, 1)
    assert m_x == 60 and pct_c == 60.0, f"P3Q4 mismatch: {m_x}, {pct_c}"

    # P4 Câu 3: Acetone
    pct_h = round(100 - 62.07 - 27.59, 2)
    assert pct_h == 10.34, f"pct_h={pct_h}"
    x = round(62.07 * 58 / 1200)
    y = round(10.34 * 58 / 100)
    z = round(27.59 * 58 / 1600)
    assert (x, y, z) == (3, 6, 1) and (3 * 12 + 6 + 16 == 58), f"P4Q3 mismatch: {(x, y, z)}"
    print("[MATH CHECK OK] P3-Q4: 60.0% | P4-Q3: C3H6O (M=58)")


def add_teacher_summary_no_table(doc):
    p_hd = doc.add_paragraph()
    p_hd.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hd.paragraph_format.space_before = Pt(3)
    p_hd.paragraph_format.space_after = Pt(3)
    render_rich(p_hd, "!BẢNG ĐÁP ÁN RÚT GỌN (MÃ ĐỀ 1118)!", size=11)

    ans_letters = ["A", "B", "C", "D"]
    p1 = doc.add_paragraph()
    p1.paragraph_format.space_before = Pt(1)
    p1.paragraph_format.space_after = Pt(2)
    p1_str = "   ".join(f"{q['num']}.{ans_letters[q['ans']]}" for q in P1_QUESTIONS)
    render_rich(p1, f"*Phần I (3,0 đ):*  !{p1_str}!", size=10)

    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(1)
    p2.paragraph_format.space_after = Pt(2)
    p2_items = []
    for q in P2_QUESTIONS:
        code = "–".join("Đ" if a == "Đúng" else "S" for _, _, a in q["stmts"])
        p2_items.append(f"Câu {q['num']}: !{code}!")
    render_rich(p2, "*Phần II (2,0 đ):*  " + "   |   ".join(p2_items), size=10)

    p3 = doc.add_paragraph()
    p3.paragraph_format.space_before = Pt(1)
    p3.paragraph_format.space_after = Pt(3)
    p3_items = [f"Câu {q['num']}: !{q['ans']}!" for q in P3_QUESTIONS]
    render_rich(p3, "*Phần III (2,0 đ):*  " + "   |   ".join(p3_items), size=10)

    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(0)
    p_sep.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_sep, color=COLOR_HF_GREEN_HEX, sz="4")


def audit_docx(doc, path):
    assert len(doc.tables) == 0, f"ERROR: Found {len(doc.tables)} tables in body of {path}!"
    leftovers = []
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text
        for ch in ("~", "^", "!", "*", "_"):
            if ch in txt:
                leftovers.append((idx, ch, txt[:90]))
    assert not leftovers, f"ERROR: Markup leftovers in {path}: {leftovers[:5]}"
    print(f"[AUDIT OK] {os.path.basename(path)} -> 0 tables, 0 markup leftovers, {len(doc.paragraphs)} paragraphs")


def build_docx(is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_title_block(doc, is_teacher=is_teacher)

    if is_teacher:
        add_teacher_summary_no_table(doc)

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.",
        "Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án. (12 Câu; 3,0 điểm)",
    )
    for q in P1_QUESTIONS:
        lines = q["prompt"].split("\n")
        add_question_p(doc, f"Câu {q['num']}.", lines[0])
        for extra in lines[1:]:
            pe = doc.add_paragraph()
            pe.paragraph_format.space_before = Pt(1)
            pe.paragraph_format.space_after = Pt(2)
            pe.paragraph_format.line_spacing = 1.15
            render_rich(pe, extra, size=10.5)
        add_mcq_options(doc, q["opts"], q["ans"], is_teacher=is_teacher, layout=q.get("layout", "auto"))
        if is_teacher:
            add_solution_block(doc, q["sol"])

    # PHẦN II
    add_section_header(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai.",
        "Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai. (2 Câu; 2,0 điểm)",
    )
    for q in P2_QUESTIONS:
        lines = q["prompt"].split("\n")
        add_question_p(doc, f"Câu {q['num']}.", lines[0])
        for extra in lines[1:]:
            pe = doc.add_paragraph()
            pe.paragraph_format.left_indent = Cm(0.4)
            pe.paragraph_format.space_before = Pt(1)
            pe.paragraph_format.space_after = Pt(1)
            pe.paragraph_format.line_spacing = 1.15
            render_rich(pe, extra, size=10.5)
        for lbl, body, ans in q["stmts"]:
            ps = doc.add_paragraph()
            ps.paragraph_format.left_indent = Cm(0.5)
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(1)
            ps.paragraph_format.line_spacing = 1.15
            rl = ps.add_run(lbl + " ")
            set_run_style(rl, font_size=10.5, bold=True, color=COLOR_BLACK)
            render_rich(ps, body, size=10.5)
            if is_teacher:
                r_arr = ps.add_run("  ➔ ")
                set_run_style(r_arr, font_size=10.5, bold=False, color=COLOR_BLACK)
                r_ans = ps.add_run(f"({ans})")
                set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)
        if is_teacher:
            add_solution_block(doc, q["sol"])

    # PHẦN III
    add_section_header(
        doc,
        "PHẦN III. Câu trắc nghiệm trả lời ngắn.",
        "Thí sinh trả lời từ câu 1 đến câu 4. (4 Câu; 2,0 điểm)",
    )
    for q in P3_QUESTIONS:
        lines = q["prompt"].split("\n")
        add_question_p(doc, f"Câu {q['num']}.", lines[0])
        for extra in lines[1:]:
            pe = doc.add_paragraph()
            pe.paragraph_format.left_indent = Cm(0.4)
            pe.paragraph_format.space_before = Pt(1)
            pe.paragraph_format.space_after = Pt(1)
            pe.paragraph_format.line_spacing = 1.15
            render_rich(pe, extra, size=10.5)
        if q.get("img"):
            add_center_image(doc, q["img"], q["img_w"])
        if q.get("prompt_after"):
            pa = doc.add_paragraph()
            pa.paragraph_format.space_before = Pt(1)
            pa.paragraph_format.space_after = Pt(2)
            pa.paragraph_format.line_spacing = 1.15
            render_rich(pa, q["prompt_after"], size=10.5)
        if is_teacher:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.4)
            p_ans.paragraph_format.space_before = Pt(1)
            p_ans.paragraph_format.space_after = Pt(1)
            r_a = p_ans.add_run(f"► Đáp án: {q['ans']}")
            set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)
            add_solution_block(doc, q["sol"])

    # PHẦN IV
    add_section_header(
        doc,
        "PHẦN IV. Tự luận.",
        "Thí sinh trả lời từ câu 1 đến câu 3. (3 Câu; 3,0 điểm)",
    )
    for q in P4_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']} ({q['score']}).", q["prompt"])
        for item in q.get("sub_items", []):
            ps = doc.add_paragraph()
            ps.paragraph_format.left_indent = Cm(0.5)
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(1)
            ps.paragraph_format.line_spacing = 1.15
            render_rich(ps, item, size=10.5)
        if q.get("img"):
            add_center_image(doc, q["img"], q["img_w"])
        if is_teacher:
            add_solution_block(doc, q["sol"], sol_img=q.get("sol_img"), sol_img_w=q.get("sol_img_w", 12.0))
        else:
            add_student_writing_lines(doc, num_lines=q["lines"])

    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(2)
    r_end = p_end.add_run("---------- HẾT ----------")
    set_run_style(r_end, font_size=10.5, bold=True, color=COLOR_BLACK)

    p_note_end = doc.add_paragraph()
    p_note_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_note_end.paragraph_format.space_before = Pt(2)
    p_note_end.paragraph_format.space_after = Pt(2)
    r_ne = p_note_end.add_run("Học sinh không được sử dụng tài liệu; Giáo viên không được giải thích gì thêm")
    set_run_style(r_ne, font_size=10, bold=True, italic=True, color=COLOR_BLACK)

    suffix = "_GiaoVien.docx" if is_teacher else "_HocSinh.docx"
    out_path = os.path.join(OUT_DIR, BASE_NAME + suffix)
    audit_docx(doc, out_path)
    doc.save(out_path)
    print(f"[OK] Saved Word: {out_path}")


if __name__ == "__main__":
    verify_math()
    build_docx(is_teacher=False)
    build_docx(is_teacher=True)
