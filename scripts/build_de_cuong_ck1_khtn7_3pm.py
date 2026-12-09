# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I NĂM HỌC 2026 – 2027
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7 (BÀI 1 & ĐỦ 3 PHÂN MÔN)
- Bài 1: Phương pháp và kĩ năng học tập môn Khoa học tự nhiên
- Phân môn 1: KHTN – Chất và sự biến đổi chất (Hóa học)
- Phân môn 2: KHTN – Năng lượng (Vật lí)
- Phân môn 3: KHTN – Vật sống (Sinh học)

Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803)
TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) TRONG TOÀN BỘ NỘI DUNG ĐỀ THI & LỜI GIẢI.

Xuất 3 file Word (.docx):
1. Bản Học sinh (A4):     San_Pham/De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_HocSinh.docx
2. Bản Giáo viên (A4):    San_Pham/De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_GiaoVien.docx
3. Bản Dạy màn hình 16:9: San_Pham/De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_DayTrenManHinh_16x9.docx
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
from data_khtn7_3pm import (
    INTRO_BAI1,
    HOA_THEORY, HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
    NL_THEORY, NL_MCQ, NL_SHORT, NL_ESSAY,
    VS_THEORY, VS_MCQ, VS_TF, VS_SHORT, VS_ESSAY
)

IMG_DIR = r'c:\Antigravity_Thanh\San_Pham\images_khtn7_3pm'
OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô cho tên phân môn
COLOR_SUBSEC = RGBColor(21, 101, 192)  # Xanh lam đậm cho tiêu mục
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


def add_centered_image(doc, img_name, width_cm=7.0, space_before=3, space_after=3):
    img_path = os.path.join(IMG_DIR, img_name)
    if os.path.exists(img_path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.add_run().add_picture(img_path, width=Cm(width_cm))
    else:
        print(f"Warning: Image not found: {img_path}")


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
    limit_2 = 38 if is_screen else 42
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
    p.paragraph_format.space_after = Pt(4.0 if is_screen else 1.5)
    p.paragraph_format.line_spacing = 1.18 if is_screen else 1.15
    m = re.match(r'^([a-f][\.\)])\s*(.*)$', stmt.strip())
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
        ("TỔ KHOA HỌC TỰ NHIÊN", "ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I", 10.5, True, 11.5, True),
        ("NĂM HỌC 2026 – 2027", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7", 10.0, True, 11.0, True),
        ("(Gồm Bài 1 & Đủ 3 Phân môn)", "Chất & Sự biến đổi chất  |  Năng lượng  |  Vật sống", 9.5, False, 10.0, False),
    ]
    for l_text, r_text, l_size, l_bold, r_size, r_bold in headers_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)
        rl = p.add_run(l_text)
        set_run_style(rl, font_size=l_size, bold=l_bold, italic=(not l_bold))
        p.add_run('\t')
        rr = p.add_run(r_text)
        set_run_style(rr, font_size=r_size, bold=r_bold, italic=(not r_bold))

    if is_teacher:
        add_para(doc, "**(BẢN GIÁO VIÊN – CÓ ĐÁP ÁN VÀ LỜI GIẢI CHI TIẾT DƯỚI MỖI CÂU HỎI)**",
                 size=11, bold=True, color=COLOR_CORRECT, space_before=3, space_after=3,
                 align=WD_ALIGN_PARAGRAPH.CENTER)

    add_para(doc, "**Họ và tên học sinh:** ...........................................................................   **Lớp:** ................",
             size=10.5, space_before=4, space_after=3)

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

    # ===== MỞ ĐẦU: BÀI 1 =====
    for idx, ln in enumerate(INTRO_BAI1):
        add_para(doc, ln, size=10.5, left_indent=(0.4 if idx >= 2 else 0.0),
                 space_before=(2.0 if idx == 0 else 1.0), space_after=1.5)

    # ===== PHÂN MÔN 1: HÓA HỌC =====
    add_para(doc, "**KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=7, space_after=2)
    for ln in HOA_THEORY:
        add_para(doc, ln, size=10.5, space_before=1.0, space_after=2.0)

    add_para(doc, "**II. BÀI TẬP MINH HỌA**", size=11.0, bold=True, color=COLOR_SUBSEC, space_before=3, space_after=1.5)
    add_para(doc, "**Phần 1: Trắc nghiệm khách quan nhiều lựa chọn**", size=10.5, bold=True, color=COLOR_GREEN,
             space_before=2, space_after=2)
    for item in HOA_MCQ:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    add_para(doc, "**Phần 2: Trắc nghiệm khách quan “Đúng – Sai”**", size=10.5, bold=True, color=COLOR_GREEN,
             space_before=5, space_after=1)
    add_para(doc, "_Trong mỗi ý a), b), c), d) ở mỗi câu hỏi, học sinh chọn Đúng (Đ) hoặc Sai (S)._",
             size=10.0, italic=True, space_before=0, space_after=2)
    for item in HOA_TF:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            badge = "  |  ".join(f"{chr(97+i)}) {a}" for i, (_, a) in enumerate(item["items"]))
            add_solution_block(doc, item["sol"], answer_badge=badge)

    add_para(doc, "**Phần 3: Trắc nghiệm khách quan “Trả lời ngắn”**", size=10.5, bold=True, color=COLOR_GREEN,
             space_before=5, space_after=1)
    add_para(doc, "_Học sinh suy luận khoa học và viết kết quả/đáp số ngắn gọn vào ô đáp số tương ứng._",
             size=10.0, italic=True, space_before=0, space_after=2)
    for item in HOA_SHORT:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ...........................................................................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=3.0)

    add_para(doc, "**Phần 4: Tự luận**", size=10.5, bold=True, color=COLOR_GREEN, space_before=5, space_after=2)
    for item in HOA_ESSAY:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=item.get("img_w", 3.0))
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 5))

    # ===== PHÂN MÔN 2: NĂNG LƯỢNG =====
    add_para(doc, "**KHTN – NĂNG LƯỢNG**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=9, space_after=2)
    for idx, ln in enumerate(NL_THEORY):
        add_para(doc, ln, size=10.5, left_indent=(0.4 if idx >= 1 else 0.0), space_before=1.0, space_after=1.5)

    add_para(doc, "**II. BÀI TẬP MINH HỌA**", size=11.0, bold=True, color=COLOR_SUBSEC, space_before=3, space_after=1.5)
    add_para(doc, "**1. Trắc nghiệm – Trắc nghiệm nhiều lựa chọn**", size=10.5, bold=True, color=COLOR_GREEN,
             space_before=2, space_after=2)
    for item in NL_MCQ:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    add_para(doc, "**Trắc nghiệm trả lời ngắn:**", size=10.5, bold=True, color=COLOR_GREEN, space_before=4, space_after=2)
    for item in NL_SHORT:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=item.get("img_w", 7.6))
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ...........................................................................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=3.0)

    add_para(doc, "**2. Tự luận**", size=10.5, bold=True, color=COLOR_GREEN, space_before=5, space_after=2)
    for item in NL_ESSAY:
        add_question_prompt(doc, f"Bài {item['num']}.", item["q"], size=10.5)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=item.get("img_w", 7.4))
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 6))

    # ===== PHÂN MÔN 3: VẬT SỐNG =====
    add_para(doc, "**KHTN – VẬT SỐNG**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=9, space_after=2)
    for idx, ln in enumerate(VS_THEORY):
        ind = 0.35 if ln.startswith("-") else 0.0
        add_para(doc, ln, size=10.2, left_indent=ind, space_before=(2.0 if ln.startswith("**") and idx > 0 else 0.8), space_after=1.2)

    add_para(doc, "**II. CÁC DẠNG BÀI TẬP THAM KHẢO**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=5, space_after=1.5)
    add_para(doc, "**1. Trắc nghiệm nhiều lựa chọn**", size=10.5, bold=True, color=COLOR_GREEN,
             space_before=2, space_after=2)
    for item in VS_MCQ:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    add_para(doc, "**2. Trắc nghiệm Đúng – Sai**", size=10.5, bold=True, color=COLOR_GREEN, space_before=5, space_after=2)
    for item in VS_TF:
        add_para(doc, item["q"], size=10.5, italic=True, space_before=1.0, space_after=2.0)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            badge = "  |  ".join(f"{chr(97+i)}) {a}" for i, (_, a) in enumerate(item["items"]))
            add_solution_block(doc, item["sol"], answer_badge=badge)

    add_para(doc, "**3. Trắc nghiệm Trả lời ngắn**", size=10.5, bold=True, color=COLOR_GREEN, space_before=5, space_after=2)
    for item in VS_SHORT:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ...........................................................................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=3.0)

    add_para(doc, "**4. Tự luận**", size=10.5, bold=True, color=COLOR_GREEN, space_before=5, space_after=2)
    for item in VS_ESSAY:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 5))

    add_para(doc, "**CÁC EM XEM THÊM CÁC BÀI TẬP Ở SÁCH GIÁO KHOA VÀ SÁCH BÀI TẬP CÓ NỘI DUNG LIÊN QUAN.**",
             size=10.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=2)

    out_name = (
        "De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_GiaoVien.docx"
        if is_teacher
        else "De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_HocSinh.docx"
    )
    out_path = os.path.join(OUTPUT_DIR, out_name)
    doc.save(out_path)
    return out_path


def build_screen_16x9_doc():
    """Tạo file Word 16:9 trình chiếu màn hình lớn đẹp, chữ to, không khung."""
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
    add_para(doc, "**TỔ KHOA HỌC TỰ NHIÊN – NĂM HỌC 2026 – 2027**",
             size=20, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=26, space_after=10)
    add_para(doc, "**ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I**",
             size=34, bold=True, color=COLOR_GREEN, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8)
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7**",
             size=26, bold=True, color=COLOR_SUBSEC, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=8)
    add_para(doc, "_Bài 1  |  KHTN – Chất & Sự biến đổi chất  |  KHTN – Năng lượng  |  KHTN – Vật sống_",
             size=18, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=26)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**",
             size=20, bold=True, color=COLOR_HF_RED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=4)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
    doc.add_page_break()

    def _emit_mcq_list(title, mcq_list):
        i = 0
        first = True
        while i < len(mcq_list):
            it1 = mcq_list[i]
            long1 = "\n" in it1["q"] or len(it1["q"]) > 140 or max(len(o) for o in it1["opts"]) > 62
            can_pair = False
            if not long1 and i + 1 < len(mcq_list):
                it2 = mcq_list[i + 1]
                long2 = "\n" in it2["q"] or len(it2["q"]) > 140 or max(len(o) for o in it2["opts"]) > 62
                if not long2:
                    can_pair = True
            if first:
                add_para(doc, f"**{title}**", size=18, bold=True, color=COLOR_DOMAIN, space_before=0, space_after=8)
                first = False
            if can_pair:
                sz = 20.0
                add_question_prompt(doc, f"Câu {it1['num']}.", it1["q"], size=sz, space_before=2, space_after=4)
                render_mcq_options(doc, it1["opts"], it1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
                add_para(doc, "", size=8, space_before=8, space_after=8)
                it2 = mcq_list[i + 1]
                add_question_prompt(doc, f"Câu {it2['num']}.", it2["q"], size=sz, space_before=4, space_after=4)
                render_mcq_options(doc, it2["opts"], it2["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
                i += 2
            else:
                sz = 17.5 if "\n" in it1["q"] else 20.5
                add_question_prompt(doc, f"Câu {it1['num']}.", it1["q"], size=sz, space_before=2, space_after=4)
                render_mcq_options(doc, it1["opts"], it1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
                i += 1
            doc.add_page_break()

    # 1. HÓA HỌC
    _emit_mcq_list("KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT | PHẦN 1: TRẮC NGHIỆM", HOA_MCQ)
    for idx, it in enumerate(HOA_TF):
        if idx == 0:
            add_para(doc, "**HÓA HỌC – PHẦN 2: TRẮC NGHIỆM ĐÚNG – SAI**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=6)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=18.5, space_before=2, space_after=6)
        for stmt, ans in it["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=18.5, is_screen=True)
        doc.add_page_break()
    for idx, it in enumerate(HOA_SHORT):
        if idx == 0:
            add_para(doc, "**HÓA HỌC – PHẦN 3: TRẮC NGHIỆM TRẢ LỜI NGẮN**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=21.0, space_before=4, space_after=8)
        add_para(doc, "**Trả lời:** ............................................................", size=21.0, space_before=12, space_after=4)
        doc.add_page_break()
    for idx, it in enumerate(HOA_ESSAY):
        if idx == 0:
            add_para(doc, "**HÓA HỌC – PHẦN 4: TỰ LUẬN**", size=18, bold=True, color=COLOR_SUBSEC, space_before=0, space_after=8)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=20.0, space_before=4, space_after=6)
        if it.get("img"):
            add_centered_image(doc, it["img"], width_cm=4.2)
        doc.add_page_break()

    # 2. NĂNG LƯỢNG
    _emit_mcq_list("KHTN – NĂNG LƯỢNG | TRẮC NGHIỆM NHIỀU LỰA CHỌN", NL_MCQ)
    for it in NL_SHORT:
        add_para(doc, "**NĂNG LƯỢNG – TRẮC NGHIỆM TRẢ LỜI NGẮN**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=4)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=15.5, space_before=2, space_after=4)
        if it.get("img"):
            add_centered_image(doc, it["img"], width_cm=7.2)
        doc.add_page_break()
    for idx, it in enumerate(NL_ESSAY):
        if idx == 0:
            add_para(doc, "**NĂNG LƯỢNG – TỰ LUẬN**", size=18, bold=True, color=COLOR_SUBSEC, space_before=0, space_after=6)
        add_question_prompt(doc, f"Bài {it['num']}.", it["q"], size=18.5, space_before=2, space_after=4)
        if it.get("img"):
            add_centered_image(doc, it["img"], width_cm=8.5)
        doc.add_page_break()

    # 3. VẬT SỐNG
    _emit_mcq_list("KHTN – VẬT SỐNG | 1. TRẮC NGHIỆM NHIỀU LỰA CHỌN", VS_MCQ)
    for it in VS_TF:
        add_para(doc, "**VẬT SỐNG – 2. TRẮC NGHIỆM ĐÚNG – SAI**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=4)
        add_para(doc, it["q"], size=16.5, italic=True, space_before=0, space_after=4)
        for stmt, ans in it["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=15.8, is_screen=True)
        doc.add_page_break()
    for it in VS_SHORT:
        add_para(doc, "**VẬT SỐNG – 3. TRẮC NGHIỆM TRẢ LỜI NGẮN**", size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=6)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=17.5, space_before=2, space_after=6)
        add_para(doc, "**Trả lời:** ............................................................", size=19.0, space_before=8, space_after=4)
        doc.add_page_break()
    for idx, it in enumerate(VS_ESSAY):
        if idx == 0:
            add_para(doc, "**VẬT SỐNG – 4. TỰ LUẬN**", size=18, bold=True, color=COLOR_SUBSEC, space_before=0, space_after=8)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=21.0, space_before=4, space_after=8)
        if idx < len(VS_ESSAY) - 1:
            doc.add_page_break()

    out_path = os.path.join(OUTPUT_DIR, "De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_DayTrenManHinh_16x9.docx")
    doc.save(out_path)
    return out_path


def audit_docx(path):
    doc = docx.Document(path)
    leaks = []
    for idx, p in enumerate(doc.paragraphs):
        if re.search(r'(\*\*|[~^_])', p.text):
            leaks.append((idx, p.text[:90]))
    print(f"[AUDIT] {os.path.basename(path)} -> paras={len(doc.paragraphs)}, tables={len(doc.tables)}, leaks={len(leaks)}")
    for l in leaks[:5]:
        print("   LEAK:", l)
    return len(leaks)


if __name__ == "__main__":
    p_hs = build_a4_doc(is_teacher=False)
    p_gv = build_a4_doc(is_teacher=True)
    p_sc = build_screen_16x9_doc()
    l1 = audit_docx(p_hs)
    l2 = audit_docx(p_gv)
    l3 = audit_docx(p_sc)
    assert l1 == 0 and l2 == 0 and l3 == 0, "Markdown leak detected!"
    print("ALL 3 WORD FILES GENERATED & VERIFIED CLEAN (0 TABLES, 0 LEAKS)!")
