# -*- coding: utf-8 -*-
"""
Script tạo 2 file Word (.docx) chuẩn FORM ĐỀ KIỂM TRA (0 bảng trong nội dung):
Đề kiểm tra Cuối kì I - Môn Hóa học 11
Trường THPT Phan Đăng Lưu - Mã đề 1118
"""

import os
import re
import sys
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_HF_GREEN_HEX,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX,
    add_p_border_bottom,
    set_run_style,
    setup_header_footer,
    add_section_header,
    add_student_writing_lines,
)

COLOR_BLACK = RGBColor(0, 0, 0)
OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_ck1_hoa11_phandangluu_1118"
BASE_NAME = "De_Kiem_Tra_CK1_Hoa_11_PhanDangLuu_Ma1118"


def render_rich(p, text, font="Times New Roman", size=10.5, bold=False, italic=False, color=COLOR_BLACK):
    pattern = r'(~[^~]+~|\^[^\^]+\^|\*[^\*]+\*|![^!]+!|_[^_]+_)'
    tokens = re.split(pattern, text)
    for tok in tokens:
        if not tok:
            continue
        is_b, is_i, is_sub, is_sup, c = bold, italic, False, False, color
        content = tok
        if tok.startswith('*') and tok.endswith('*'):
            is_b = True
            content = tok[1:-1]
        elif tok.startswith('!') and tok.endswith('!'):
            is_b = True
            c = COLOR_CORRECT
            content = tok[1:-1]
        elif tok.startswith('_') and tok.endswith('_'):
            is_i = True
            content = tok[1:-1]
        elif tok.startswith('~') and tok.endswith('~'):
            is_sub = True
            content = tok[1:-1]
        elif tok.startswith('^') and tok.endswith('^'):
            is_sup = True
            content = tok[1:-1]

        if (tok.startswith('*') or tok.startswith('!') or tok.startswith('_')) and ('~' in content or '^' in content):
            render_rich(p, content, font=font, size=size, bold=is_b, italic=is_i, color=c)
        else:
            r = p.add_run(content)
            set_run_style(r, font_name=font, font_size=size, bold=is_b, italic=is_i,
                          subscript=is_sub, superscript=is_sup, color=c)


def build_title_block(doc, is_teacher=False):
    rows = [
        ("SỞ GD&ĐT THÀNH PHỐ HUẾ", "ĐỀ KIỂM TRA CUỐI KÌ I", 10, True, 11, True),
        ("TRƯỜNG THPT PHAN ĐĂNG LƯU", "MÔN: HOÁ HỌC – LỚP 11", 10, True, 11, True),
        ("ĐỀ CHÍNH THỨC", "Thời gian làm bài: 45 phút (không kể thời gian phát đề)", 10, True, 9.5, False),
        ("(Đề kiểm tra có 03 trang)", "MÃ ĐỀ: 1118", 9.5, False, 10.5, True),
    ]
    for l_txt, r_txt, l_sz, l_b, r_sz, r_b in rows:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)
        rl = p.add_run(l_txt)
        set_run_style(rl, font_size=l_sz, bold=l_b, italic=(not l_b), color=COLOR_BLACK)
        p.add_run("\t")
        rr = p.add_run(r_txt)
        set_run_style(rr, font_size=r_sz, bold=r_b, italic=(not r_b), color=COLOR_BLACK)

    if is_teacher:
        p_gv = doc.add_paragraph()
        p_gv.paragraph_format.space_before = Pt(3)
        p_gv.paragraph_format.space_after = Pt(3)
        p_gv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rgv = p_gv.add_run("(BẢN GIÁO VIÊN – CÓ ĐÁP ÁN VÀ LỜI GIẢI CHI TIẾT)")
        set_run_style(rgv, font_size=11, bold=True, color=COLOR_CORRECT)

    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(2)
    render_rich(p_info, "*Họ, tên thí sinh:* .......................................................... *Lớp:* ............ *Số báo danh:* ............", size=10.5)

    p_ntk = doc.add_paragraph()
    p_ntk.paragraph_format.space_before = Pt(0)
    p_ntk.paragraph_format.space_after = Pt(3)
    render_rich(p_ntk, "_(Cho biết nguyên tử khối của các nguyên tố: H = 1; C = 12; N = 14; O = 16; S = 32)._", size=10)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def add_question_p(doc, q_label, prompt_text, space_before=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    rl = p.add_run(q_label + " ")
    set_run_style(rl, font_size=10.5, bold=True, color=COLOR_BLACK)
    render_rich(p, prompt_text, size=10.5)
    return p


def add_center_image(doc, img_path, width_cm):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    p.add_run().add_picture(img_path, width=Cm(width_cm))
    return p


def render_mcq_opt(p, label, body, is_correct, is_teacher):
    if is_teacher and is_correct:
        rl = p.add_run(label + " ")
        set_run_style(rl, font_size=10.5, bold=True, color=COLOR_CORRECT)
        render_rich(p, body, size=10.5, bold=True, color=COLOR_CORRECT)
    else:
        rl = p.add_run(label + " ")
        set_run_style(rl, font_size=10.5, bold=True, color=COLOR_BLACK)
        render_rich(p, body, size=10.5, bold=False, color=COLOR_BLACK)


def add_mcq_options(doc, opts, ans_idx, is_teacher, layout="auto"):
    if layout == "auto":
        clean_lens = [len(re.sub(r'[*_~^!]', '', f"{lbl} {txt}")) for lbl, txt in opts]
        mx = max(clean_lens)
        if mx <= 18:
            layout = "1row"
        elif mx <= 38:
            layout = "2rows"
        else:
            layout = "4rows"

    if layout == "1row":
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.tab_stops.clear_all()
        for pos in (4.5, 9.0, 13.5):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(pos), WD_TAB_ALIGNMENT.LEFT)
        for i, (lbl, body) in enumerate(opts):
            if i > 0:
                p.add_run("\t")
            render_mcq_opt(p, lbl, body, i == ans_idx, is_teacher)
    elif layout == "2rows":
        for row_pair in ((0, 1), (2, 3)):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1 if row_pair[0] == 0 else 2)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
            i1, i2 = row_pair
            render_mcq_opt(p, opts[i1][0], opts[i1][1], i1 == ans_idx, is_teacher)
            p.add_run("\t")
            render_mcq_opt(p, opts[i2][0], opts[i2][1], i2 == ans_idx, is_teacher)
    else:
        for i, (lbl, body) in enumerate(opts):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.15
            render_mcq_opt(p, lbl, body, i == ans_idx, is_teacher)


def add_solution_block(doc, sol_lines, sol_img=None, sol_img_w=12.0):
    p_h = doc.add_paragraph()
    p_h.paragraph_format.left_indent = Cm(0.4)
    p_h.paragraph_format.space_before = Pt(3)
    p_h.paragraph_format.space_after = Pt(1)
    render_rich(p_h, "► *Lời giải chi tiết:*", size=10.5, bold=True, color=COLOR_SOLUTION)

    for line in sol_lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.15
        render_rich(p, line, size=10)

    if sol_img:
        add_center_image(doc, sol_img, sol_img_w)
