# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – MÔN: KHOA HỌC TỰ NHIÊN LỚP 8
UBND PHƯỜNG KIM LONG – TRƯỜNG THCS KIM LONG
Bao gồm đầy đủ 3 phân môn: KHTN 1 (Hóa học), KHTN 2 (Vật lí), KHTN 3 (Sinh học).

Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803):
- Khổ A4 (21.0 x 29.7 cm), lề 1.5 cm đều 4 phía, Header/Footer 0.6 cm.
- Header/Footer 1x2 bảng 18.0 cm màu Coral Red (#D32F2F), viền Sage Green (#8BC390).
- TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) trong nội dung phương án A-B-C-D, Đúng/Sai và lời giải.

Xuất 3 file Word (.docx):
1. San_Pham/Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_HocSinh.docx
2. San_Pham/Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_GiaoVien.docx
3. San_Pham/Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_DayTrenManHinh_16x9.docx
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from form_de_kiem_tra import (
    COLOR_HF_RED, COLOR_PRIMARY, COLOR_CORRECT, COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX, add_p_border_bottom, set_run_style,
    setup_header_footer, add_student_writing_lines
)
from data_khtn8_ck1_kimlong import (
    KHTN1_THEORY, KHTN1_MCQ, KHTN1_TF, KHTN1_SHORT, KHTN1_ESSAY,
    KHTN2_MCQ, KHTN2_SHORT, KHTN2_ESSAY,
    KHTN3_MCQ, KHTN3_TF, KHTN3_SHORT, KHTN3_ESSAY,
)

OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô (KHTN 1, KHTN 2, KHTN 3)
COLOR_SUBSEC = RGBColor(21, 101, 192)  # Xanh lam đậm
COLOR_GREEN = RGBColor(46, 125, 50)    # Xanh lá đậm


def render_inline(p, text, base_size=10.5, base_bold=False, base_italic=False, base_color=None):
    parts = re.split(r'(\*\*[^*]+\*\*)', text)
    for part in parts:
        if not part:
            continue
        if part.startswith('**') and part.endswith('**'):
            _render_sub_sup_italic(p, part[2:-2], base_size, True, base_italic, base_color)
        else:
            _render_sub_sup_italic(p, part, base_size, base_bold, base_italic, base_color)


def _render_sub_sup_italic(p, text, base_size, is_bold, base_italic, base_color):
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^|_[^_]+_)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith('_') and tok.endswith('_'):
            inner = tok[1:-1]
            for st in re.split(r'(~[^~]+~|\^[^\^]+\^)', inner):
                if not st:
                    continue
                if st.startswith('~') and st.endswith('~'):
                    r = p.add_run(st[1:-1])
                    set_run_style(r, font_size=base_size, bold=is_bold, italic=True, subscript=True, color=base_color)
                elif st.startswith('^') and st.endswith('^'):
                    r = p.add_run(st[1:-1])
                    set_run_style(r, font_size=base_size, bold=is_bold, italic=True, superscript=True, color=base_color)
                else:
                    r = p.add_run(st)
                    set_run_style(r, font_size=base_size, bold=is_bold, italic=True, color=base_color)
        elif tok.startswith('~') and tok.endswith('~'):
            r = p.add_run(tok[1:-1])
            set_run_style(r, font_size=base_size, bold=is_bold, italic=base_italic, subscript=True, color=base_color)
        elif tok.startswith('^') and tok.endswith('^'):
            r = p.add_run(tok[1:-1])
            set_run_style(r, font_size=base_size, bold=is_bold, italic=base_italic, superscript=True, color=base_color)
        else:
            r = p.add_run(tok)
            set_run_style(r, font_size=base_size, bold=is_bold, italic=base_italic, color=base_color)


def add_para(doc, text, size=10.5, bold=False, italic=False, color=None,
             left_indent=0.0, space_before=1.5, space_after=2.0, align=None, line_spacing=1.15):
    p = doc.add_paragraph()
    if left_indent:
        p.paragraph_format.left_indent = Cm(left_indent)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if align is not None:
        p.alignment = align
    render_inline(p, text, base_size=size, base_bold=bold, base_italic=italic, base_color=color)
    return p


def add_question_prompt(doc, label, body, size=10.5, space_before=3.5, space_after=1.5, line_spacing=1.15):
    lines = body.split("\n")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after if len(lines) == 1 else 1.0)
    p.paragraph_format.line_spacing = line_spacing
    r_lbl = p.add_run(label + " ")
    set_run_style(r_lbl, font_size=size, bold=True)
    render_inline(p, lines[0], base_size=size)
    for idx, ln in enumerate(lines[1:]):
        p2 = doc.add_paragraph()
        p2.paragraph_format.left_indent = Cm(0.45)
        p2.paragraph_format.space_before = Pt(0.8)
        p2.paragraph_format.space_after = Pt(space_after if idx == len(lines) - 2 else 1.0)
        p2.paragraph_format.line_spacing = line_spacing
        render_inline(p2, ln, base_size=size)
    return p


def add_centered_image(doc, img_path, width_cm=8.5, space_before=3.0, space_after=3.0):
    if not img_path or not os.path.exists(img_path):
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run()
    run.add_picture(img_path, width=Cm(width_cm))


def render_mcq_options(doc, opts, correct_letter, is_teacher=False, size=10.5, page_width_cm=18.0, is_screen=False):
    if not opts:
        return
    clean_opts = [re.sub(r'(\*\*|[_~^])', '', opt) for opt in opts]
    max_len = max(len(o) for o in clean_opts)

    def _draw_opt(p, opt_text):
        m = re.match(r'^([A-D])\.\s*(.*)$', opt_text.strip())
        letter = m.group(1) if m else ""
        body = m.group(2) if m else opt_text
        is_ans = is_teacher and (letter == correct_letter)
        r_lbl = p.add_run(f"{letter}. ")
        set_run_style(r_lbl, font_size=size, bold=True, color=COLOR_CORRECT if is_ans else None)
        render_inline(p, body, base_size=size, base_bold=is_ans, base_color=COLOR_CORRECT if is_ans else None)

    limit_4 = 16 if is_screen else 18
    limit_2 = 38 if is_screen else 40
    sp_a = 4.0 if is_screen else 2.0

    if max_len <= limit_4:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(sp_a)
        p.paragraph_format.tab_stops.clear_all()
        step = page_width_cm / 4.0
        for i in range(1, 4):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(step * i), WD_TAB_ALIGNMENT.LEFT)
        for idx, opt in enumerate(opts):
            if idx > 0:
                p.add_run('\t')
            _draw_opt(p, opt)
    elif max_len <= limit_2:
        half = page_width_cm / 2.0
        for row in [(0, 1), (2, 3)]:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(sp_a)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(half), WD_TAB_ALIGNMENT.LEFT)
            _draw_opt(p, opts[row[0]])
            p.add_run('\t')
            _draw_opt(p, opts[row[1]])
    else:
        for opt in opts:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(sp_a if is_screen else 1.5)
            p.paragraph_format.line_spacing = 1.18 if is_screen else 1.15
            _draw_opt(p, opt)


def render_tf_statement(doc, stmt, ans, is_teacher=False, size=10.5, is_screen=False):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(2.0 if is_screen else 1.5)
    p.paragraph_format.space_after = Pt(4.5 if is_screen else 1.5)
    p.paragraph_format.line_spacing = 1.18 if is_screen else 1.15
    m = re.match(r'^([a-d][\.\)])\s*(.*)$', stmt.strip())
    if m:
        r_lbl = p.add_run(m.group(1) + " ")
        set_run_style(r_lbl, font_size=size, bold=True)
        render_inline(p, m.group(2), base_size=size)
    else:
        render_inline(p, stmt, base_size=size)

    if is_teacher and ans:
        r_arr = p.add_run("  ➔  ")
        set_run_style(r_arr, font_size=size, bold=True, color=COLOR_CORRECT)
        r_ans = p.add_run(f"({ans})")
        set_run_style(r_ans, font_size=size, bold=True, color=COLOR_CORRECT)
    elif is_screen:
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(27.0), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t[      ]")


def add_solution_block(doc, lines, answer_badge=None):
    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(2.5)
    p_head.paragraph_format.space_after = Pt(1.0)
    r_h = p_head.add_run("► Lời giải chi tiết:")
    set_run_style(r_h, font_size=10.5, bold=True, color=COLOR_SOLUTION)
    if answer_badge:
        p_head.add_run("  ")
        r_b = p_head.add_run(answer_badge)
        set_run_style(r_b, font_size=10.5, bold=True, color=COLOR_CORRECT)

    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_before = Pt(1.0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.line_spacing = 1.15
        render_inline(p, line, base_size=10.0)


def build_title_block(doc, is_teacher=False):
    headers_data = [
        ("UBND PHƯỜNG KIM LONG", "HƯỚNG DẪN ÔN TẬP CUỐI KÌ I", 10.0, False, 11.5, True),
        ("TRƯỜNG THCS KIM LONG", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8", 10.5, True, 11.0, True),
        ("(Gồm 3 phân môn: KHTN 1 – KHTN 2 – KHTN 3)", "Năm học: 2026 – 2027", 9.5, False, 10.0, True),
    ]
    for l_text, r_text, l_size, l_bold, r_size, r_bold in headers_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)
        rl = p.add_run(l_text)
        set_run_style(rl, font_size=l_size, bold=l_bold, italic=(l_text.startswith("(")))
        p.add_run('\t')
        rr = p.add_run(r_text)
        set_run_style(rr, font_size=r_size, bold=r_bold, italic=False)

    if is_teacher:
        add_para(doc, "**(BẢN GIÁO VIÊN – CÓ ĐÁP ÁN VÀ LỜI GIẢI CHI TIẾT)**",
                 size=11, bold=True, color=COLOR_CORRECT, space_before=3, space_after=3,
                 align=WD_ALIGN_PARAGRAPH.CENTER)

    add_para(doc, "**Họ và tên học sinh:** ...........................................................................   **Lớp:** ................",
             size=10.5, space_before=4, space_after=2)
    add_para(doc, "_(Cho biết nguyên tử khối: H = 1; C = 12; N = 14; O = 16; Mg = 24; Al = 27; P = 31; S = 32; Cl = 35,5; Ca = 40; Fe = 56. Thể tích 1 mol khí ở đkc (25 °C, 1 bar) là 24,79 lít)._",
             size=9.5, italic=True, space_before=0, space_after=3)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def build_a4_doc(is_teacher=False):
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(1.5)
    sec.right_margin = Cm(1.5)
    sec.header_distance = Cm(0.6)
    sec.footer_distance = Cm(0.6)

    setup_header_footer(doc)
    build_title_block(doc, is_teacher=is_teacher)

    # ==================================================================
    # PHÂN MÔN KHTN 1 (HÓA HỌC)
    # ==================================================================
    add_para(doc, "**KHTN 1 (PHÂN MÔN HOÁ HỌC)**", size=12.5, bold=True, color=COLOR_DOMAIN,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=3)

    add_para(doc, "**A/ LÝ THUYẾT:** Kiến thức từ bài 1 đến bài 7.", size=10.5, space_before=2, space_after=1.5)
    for ln in KHTN1_THEORY:
        add_para(doc, ln, size=10.5, left_indent=0.4, space_before=0.5, space_after=1.0)

    add_para(doc, "**B/ BÀI TẬP:** Một số dạng câu hỏi ôn tập tham khảo", size=10.5, space_before=4, space_after=2)

    # KHTN 1 - Phần I: MCQ
    add_para(doc, "**I. TRẮC NGHIỆM NHIỀU LỰA CHỌN**", size=11.0, bold=True, color=COLOR_GREEN,
             space_before=3, space_after=1.5)
    for item in KHTN1_MCQ:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    # KHTN 1 - Phần II: Đúng / Sai
    add_para(doc, "**II. TRẮC NGHIỆM ĐÚNG/SAI:** _Hãy lựa chọn Đ/S cho các ý a, b, c, d:_",
             size=11.0, bold=False, color=COLOR_GREEN, space_before=5, space_after=1.5)
    for item in KHTN1_TF:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            summary = "  |  ".join(f"{chr(97+i)}) {a}" for i, (_, a) in enumerate(item["items"]))
            add_solution_block(doc, item["sol"], answer_badge=summary)

    # KHTN 1 - Phần III: Trả lời ngắn
    add_para(doc, "**III. TRẮC NGHIỆM TRẢ LỜI NGẮN**", size=11.0, bold=True, color=COLOR_GREEN,
             space_before=5, space_after=1.5)
    for item in KHTN1_SHORT:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ........................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=2.5)

    # KHTN 1 - Phần IV: Tự luận
    add_para(doc, "**IV. TỰ LUẬN**", size=11.0, bold=True, color=COLOR_GREEN,
             space_before=5, space_after=1.5)
    for item in KHTN1_ESSAY:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 5))

    # ==================================================================
    # PHÂN MÔN KHTN 2 (VẬT LÍ)
    # ==================================================================
    p_sep2 = doc.add_paragraph()
    p_sep2.paragraph_format.space_before = Pt(6)
    p_sep2.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_sep2, color=COLOR_BORDER_GREY_HEX, sz="6")

    add_para(doc, "**KHTN 2 (PHÂN MÔN VẬT LÍ)**", size=12.5, bold=True, color=COLOR_DOMAIN,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=3)

    add_para(doc, "**I. CÂU HỎI TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 7)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=2, space_after=1.5)
    for item in KHTN2_MCQ:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    add_para(doc, "**II. CÂU HỎI TRẢ LỜI NGẮN – TÍNH TOÁN (Câu 8 – Câu 11)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=1.5)
    for item in KHTN2_SHORT:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ........................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=2.5)

    add_para(doc, "**III. TỰ LUẬN VẬN DỤNG (Câu 12 – Câu 13)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=1.5)
    for item in KHTN2_ESSAY:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=8.2)
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 5))

    # ==================================================================
    # PHÂN MÔN KHTN 3 (SINH HỌC)
    # ==================================================================
    p_sep3 = doc.add_paragraph()
    p_sep3.paragraph_format.space_before = Pt(6)
    p_sep3.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_sep3, color=COLOR_BORDER_GREY_HEX, sz="6")

    add_para(doc, "**KHTN 3 (PHÂN MÔN SINH HỌC)**", size=12.5, bold=True, color=COLOR_DOMAIN,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=3)

    add_para(doc, "**Phần I. Câu trắc nghiệm nhiều phương án lựa chọn**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=2, space_after=1.5)
    for item in KHTN3_MCQ:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    add_para(doc, "**Phần II. Câu trắc nghiệm đúng sai**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=1.5)
    for item in KHTN3_TF:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            summary = "  |  ".join(f"{chr(97+i)}) {a}" for i, (_, a) in enumerate(item["items"]))
            add_solution_block(doc, item["sol"], answer_badge=summary)

    add_para(doc, "**Phần III. Câu trắc nghiệm trả lời ngắn**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=1.5)
    for item in KHTN3_SHORT:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ........................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=2.5)

    add_para(doc, "**Phần IV. Tự luận**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=1.5)
    for item in KHTN3_ESSAY:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 5))

    add_para(doc, "******** Chúc các em ôn tập và thi tốt! ******", size=11.0, bold=True, italic=True,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=2)

    out_name = (
        "Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_GiaoVien.docx"
        if is_teacher
        else "Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_HocSinh.docx"
    )
    out_path = os.path.join(OUTPUT_DIR, out_name)
    doc.save(out_path)
    return out_path


def _add_screen_mcq_list(doc, mcq_list, section_banner, page_w):
    i = 0
    first = True
    while i < len(mcq_list):
        it1 = mcq_list[i]
        is_long1 = (len(it1["q"]) > 155 or "\n" in it1["q"] or max(len(o) for o in it1["opts"]) > 62)
        can_pair = False
        if not is_long1 and i + 1 < len(mcq_list):
            it2 = mcq_list[i + 1]
            is_long2 = (len(it2["q"]) > 155 or "\n" in it2["q"] or max(len(o) for o in it2["opts"]) > 62)
            if not is_long2:
                can_pair = True

        if first:
            add_para(doc, f"**{section_banner}**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
            first = False

        if can_pair:
            sz = 20.0
            add_question_prompt(doc, f"Câu {it1['num']}.", it1["q"], size=sz, space_before=2, space_after=4)
            render_mcq_options(doc, it1["opts"], it1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            add_para(doc, "", size=8, space_before=6, space_after=6)
            it2 = mcq_list[i + 1]
            add_question_prompt(doc, f"Câu {it2['num']}.", it2["q"], size=sz, space_before=4, space_after=4)
            render_mcq_options(doc, it2["opts"], it2["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            i += 2
        else:
            sz = 22.0 if len(it1["q"]) <= 180 else 19.0
            add_question_prompt(doc, f"Câu {it1['num']}.", it1["q"], size=sz, space_before=2, space_after=5)
            render_mcq_options(doc, it1["opts"], it1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            i += 1
        doc.add_page_break()


def _add_screen_tf_list(doc, tf_list, section_banner):
    for idx, it in enumerate(tf_list):
        if idx == 0:
            add_para(doc, f"**{section_banner}**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=6)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=20.0, space_before=2, space_after=5)
        for stmt, ans in it["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=19.5, is_screen=True)
        doc.add_page_break()


def _add_screen_short_list(doc, short_list, section_banner):
    for idx, it in enumerate(short_list):
        if idx == 0:
            add_para(doc, f"**{section_banner}**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
        sz = 21.0 if ("\n" in it["q"] or len(it["q"]) > 200) else 25.0
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=sz, space_before=4, space_after=10)
        add_para(doc, "**Trả lời:** ............................................................",
                 size=22.0, space_before=12, space_after=4)
        doc.add_page_break()


def _add_screen_essay_list(doc, essay_list, section_banner, is_last_section=False):
    for idx, it in enumerate(essay_list):
        if idx == 0:
            add_para(doc, f"**{section_banner}**", size=18, bold=True, color=COLOR_DOMAIN, space_before=0, space_after=6)
        sz = 19.5 if (len(it["q"]) > 220 or len(it["q"].split("\n")) >= 4) else 23.0
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=sz, space_before=2, space_after=6)
        if it.get("img"):
            add_centered_image(doc, it["img"], width_cm=11.0, space_before=4, space_after=4)
        if not (is_last_section and idx == len(essay_list) - 1):
            doc.add_page_break()


def build_screen_16x9_doc():
    doc = docx.Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Cm(29.7)
    sec.page_height = Cm(16.706)
    sec.top_margin = Cm(0.95)
    sec.bottom_margin = Cm(0.95)
    sec.left_margin = Cm(1.2)
    sec.right_margin = Cm(1.2)
    sec.header_distance = Cm(0.0)
    sec.footer_distance = Cm(0.0)
    page_w = 27.3

    # Slide 1: Tiêu đề
    add_para(doc, "**UBND PHƯỜNG KIM LONG – TRƯỜNG THCS KIM LONG**",
             size=20, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=26, space_after=10)
    add_para(doc, "**HƯỚNG DẪN ÔN TẬP CUỐI KÌ I**",
             size=34, bold=True, color=COLOR_GREEN, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8)
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8**",
             size=26, bold=True, color=COLOR_SUBSEC, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=8)
    add_para(doc, "_KHTN 1 (Hóa học)   |   KHTN 2 (Vật lí)   |   KHTN 3 (Sinh học)_",
             size=18, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=24)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**",
             size=20, bold=True, color=COLOR_HF_RED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=10, space_after=4)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
    doc.add_page_break()

    # Slide 2: KHTN 1 - Lý thuyết
    add_para(doc, "**KHTN 1 (HOÁ HỌC) – A/ NỘI DUNG LÝ THUYẾT (Bài 1 – Bài 7)**",
             size=20, bold=True, color=COLOR_DOMAIN, space_before=2, space_after=10)
    for ln in KHTN1_THEORY:
        add_para(doc, f"• {ln}", size=19.5, left_indent=0.5, space_before=4, space_after=4)
    doc.add_page_break()

    # KHTN 1
    _add_screen_mcq_list(doc, KHTN1_MCQ, "KHTN 1 – I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 12)", page_w)
    _add_screen_tf_list(doc, KHTN1_TF, "KHTN 1 – II. TRẮC NGHIỆM ĐÚNG/SAI (Câu 13 – Câu 15)")
    _add_screen_short_list(doc, KHTN1_SHORT, "KHTN 1 – III. TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 16 – Câu 18)")
    _add_screen_essay_list(doc, KHTN1_ESSAY, "KHTN 1 – IV. TỰ LUẬN (Câu 19 – Câu 22)")

    # KHTN 2
    _add_screen_mcq_list(doc, KHTN2_MCQ, "KHTN 2 (VẬT LÍ) – TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 7)", page_w)
    _add_screen_short_list(doc, KHTN2_SHORT, "KHTN 2 (VẬT LÍ) – TRẢ LỜI NGẮN / TÍNH TOÁN (Câu 8 – Câu 11)")
    _add_screen_essay_list(doc, KHTN2_ESSAY, "KHTN 2 (VẬT LÍ) – TỰ LUẬN VẬN DỤNG (Câu 12 – Câu 13)")

    # KHTN 3
    _add_screen_mcq_list(doc, KHTN3_MCQ, "KHTN 3 (SINH HỌC) – PHẦN I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 7)", page_w)
    _add_screen_tf_list(doc, KHTN3_TF, "KHTN 3 (SINH HỌC) – PHẦN II. TRẮC NGHIỆM ĐÚNG/SAI (Câu 1 – Câu 2)")
    _add_screen_short_list(doc, KHTN3_SHORT, "KHTN 3 (SINH HỌC) – PHẦN III. TRẢ LỜI NGẮN (Câu 1 – Câu 5)")
    _add_screen_essay_list(doc, KHTN3_ESSAY, "KHTN 3 (SINH HỌC) – PHẦN IV. TỰ LUẬN (Câu 1 – Câu 4)", is_last_section=True)

    out_path = os.path.join(OUTPUT_DIR, "Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_DayTrenManHinh_16x9.docx")
    doc.save(out_path)
    return out_path


def main():
    p_hs = build_a4_doc(is_teacher=False)
    p_gv = build_a4_doc(is_teacher=True)
    p_sc = build_screen_16x9_doc()
    print("[OK] Ban Hoc Sinh :", p_hs)
    print("[OK] Ban Giao Vien:", p_gv)
    print("[OK] Ban 16:9 Word:", p_sc)

    # Kiểm tra chắc chắn không có Table trong thân bài (chỉ có 2 bảng ở Header/Footer)
    for tag, path in [("HS", p_hs), ("GV", p_gv), ("16x9", p_sc)]:
        d = docx.Document(path)
        assert len(d.tables) == 0, f"ERROR: Found {len(d.tables)} body tables in {tag}!"
        print(f"  [VERIFIED] {tag}: {len(d.paragraphs)} paragraphs, 0 body tables.")


if __name__ == "__main__":
    main()
