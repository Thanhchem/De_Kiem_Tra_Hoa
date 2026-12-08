# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I – NĂM HỌC 2026 – 2027
UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7

Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803)
TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) TRONG NỘI DUNG PHƯƠNG ÁN A-B-C-D / ĐÚNG-SAI / LỜI GIẢI.

Xuất 3 file Word (.docx):
1. Bản Học sinh (A4):
   San_Pham/De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_HocSinh.docx
2. Bản Giáo viên (A4):
   San_Pham/De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_GiaoVien.docx
3. Bản Dạy trên màn hình 16:9:
   San_Pham/De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_DayTrenManHinh_16x9.docx
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from form_de_kiem_tra import (
    COLOR_HF_RED, COLOR_PRIMARY, COLOR_CORRECT, COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX, add_p_border_bottom, set_run_style,
    setup_header_footer, add_student_writing_lines
)
from data_khtn7_ntmk import (
    MCQ_LIST, TF_YEU_CAU_CAN_DAT, TF_LIST, SHORT_LIST, ESSAY_LIST
)

IMG_DIR = r'c:\Antigravity_Thanh\San_Pham\images_khtn7_ntmk'
OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô cho tiêu mục lớn
COLOR_SUBSEC = RGBColor(21, 101, 192)  # Xanh lam đậm cho tiêu mục nhỏ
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


def add_centered_image(doc, img_name, width_cm=8.0, caption=None, cap_size=9.5, space_before=3, space_after=3):
    img_path = os.path.join(IMG_DIR, img_name)
    if os.path.exists(img_path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(1.5 if caption else space_after)
        p.add_run().add_picture(img_path, width=Cm(width_cm))
        if caption:
            add_para(doc, f"_{caption}_", size=cap_size, italic=True,
                     align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=space_after)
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


def add_solution_block(doc, lines, answer_badge=None, sol_img=None, sol_img_w=8.5):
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
        if line == "__SOL_IMG__" and sol_img:
            add_centered_image(doc, sol_img, width_cm=sol_img_w, space_before=3, space_after=4)
            continue
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_before = Pt(1.0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.line_spacing = 1.15
        render_inline(p, line, base_size=10.0)


def add_speed_safety_table(doc, font_size=10.0, width_cm=12.0):
    """Bảng quy định khoảng cách an toàn tối thiểu trong đề Tự luận Câu 1c (dữ liệu đề gốc)."""
    rows_data = [
        ("Tốc độ lưu hành v (km/h)", "Khoảng cách an toàn tối thiểu (m)"),
        ("v = 60", "35"),
        ("60 < v < 80", "55"),
        ("80 < v ≤ 100", "70"),
        ("100 < v ≤ 120", "100"),
    ]
    tbl = doc.add_table(rows=len(rows_data), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    # Set thin grey borders
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

    col_w = width_cm / 2.0
    for r_idx, (c1, c2) in enumerate(rows_data):
        row = tbl.rows[r_idx]
        for c_idx, val in enumerate([c1, c2]):
            cell = row.cells[c_idx]
            cell.width = Cm(col_w)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if r_idx == 0:
                shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="E3F2FD"/>')
                cell._tc.get_or_add_tcPr().append(shading)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2.0)
            p.paragraph_format.space_after = Pt(2.0)
            r = p.add_run(val)
            set_run_style(r, font_size=font_size, bold=(r_idx == 0))


def build_title_block(doc, is_teacher=False):
    headers_data = [
        ("UBND PHƯỜNG THỦY XUÂN", "ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I", 10.0, False, 11.5, True),
        ("TRƯỜNG THCS NGUYỄN THỊ MINH KHAI", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7", 10.5, True, 11.0, True),
        ("(Tài liệu ôn tập học kì I)", "Năm học: 2026 – 2027", 9.5, False, 10.0, True),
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

    # ===== A. PHẦN TRẮC NGHIỆM KHÁCH QUAN =====
    add_para(doc, "**A. PHẦN TRẮC NGHIỆM KHÁCH QUAN**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=4, space_after=2)

    # Phần I: 60 MCQ
    add_para(doc, "**Phần I. Câu trắc nghiệm nhiều lựa chọn**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=2, space_after=1)
    add_para(doc, "_Học sinh trả lời từ câu 01 đến câu 60. Mỗi câu hỏi, học sinh chọn một phương án đúng nhất._",
             size=10.0, italic=True, space_before=0, space_after=3)

    for item in MCQ_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=item.get("img_w", 7.0),
                               caption=item.get("img_caption"))
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    # Phần II: 6 Đúng - Sai
    add_para(doc, "**Phần II. Câu trắc nghiệm Đúng – Sai**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=6, space_after=1)
    add_para(doc, "_Mỗi câu hỏi có 4 ý a, b, c, d – học sinh chọn Đúng hoặc Sai ghi vào giấy làm bài kiểm tra._",
             size=10.0, italic=True, space_before=0, space_after=2)
    add_para(doc, "**YÊU CẦU CẦN ĐẠT (Chủ đề Bảng tuần hoàn các nguyên tố hóa học):**",
             size=10.0, bold=True, space_before=1, space_after=1)
    for req in TF_YEU_CAU_CAN_DAT:
        add_para(doc, req, size=9.8, italic=True, left_indent=0.4, space_before=0.5, space_after=1.0)

    for item in TF_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5, space_before=4.0)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            summary = "  |  ".join(f"{chr(97+i)}) {a}" for i, (_, a) in enumerate(item["items"]))
            add_solution_block(doc, item["sol"], answer_badge=summary)

    # Phần III: 28 Trả lời ngắn
    add_para(doc, "**Phần III. Câu trắc nghiệm trả lời ngắn**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=6, space_after=2)
    add_para(doc, "_Học sinh tính toán, ghi số hoặc dãy số theo yêu cầu (nếu có nhiều số, ghi liền nhau theo thứ tự tăng dần)._",
             size=10.0, italic=True, space_before=0, space_after=3)

    for item in SHORT_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5, space_before=3.5)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=item.get("img_w", 5.5),
                               caption=item.get("img_caption"))
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Trả lời:** ...........................................................................................................................",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=3.0)

    # ===== B. PHẦN TỰ LUẬN =====
    add_para(doc, "**B. PHẦN TỰ LUẬN**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=8, space_after=3)

    for item in ESSAY_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5, space_before=4.5)
        if item.get("has_table_c1"):
            add_speed_safety_table(doc, font_size=10.0, width_cm=12.5)
            add_para(doc, item["q_after_table"], size=10.5, left_indent=0.45, space_before=3.0, space_after=2.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], sol_img=item.get("sol_img"), sol_img_w=item.get("sol_img_w", 8.8))
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 7))

    add_para(doc, "**CHÚC CÁC EM ÔN TẬP TỐT!**", size=11.0, bold=True,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=2)

    out_name = (
        "De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_GiaoVien.docx"
        if is_teacher
        else "De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_HocSinh.docx"
    )
    out_path = os.path.join(OUTPUT_DIR, out_name)
    doc.save(out_path)
    return out_path


def build_screen_16x9_doc():
    """Tạo file Word trình chiếu màn hình 16:9 đẹp, chữ to, không khung, dễ dạy trên Tivi."""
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
    add_para(doc, "**UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI**",
             size=20, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=28, space_after=10)
    add_para(doc, "**ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I**",
             size=32, bold=True, color=COLOR_GREEN, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8)
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7**",
             size=26, bold=True, color=COLOR_SUBSEC, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=8)
    add_para(doc, "_Năm học: 2026 – 2027   |   60 Câu TNKQ   |   6 Câu Đúng – Sai   |   28 Câu Trả lời ngắn   |   12 Câu Tự luận_",
             size=18, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=28)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**",
             size=20, bold=True, color=COLOR_HF_RED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=4)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
    doc.add_page_break()

    # Phần I: MCQ (tự động ghép 2 câu ngắn / trang, 1 câu dài hoặc có hình / trang)
    i = 0
    first_mcq = True
    while i < len(MCQ_LIST):
        item1 = MCQ_LIST[i]
        is_long1 = (
            bool(item1.get("img"))
            or len(item1["q"]) > 170
            or "\n" in item1["q"]
            or max(len(o) for o in item1["opts"]) > 68
        )
        can_pair = False
        if not is_long1 and i + 1 < len(MCQ_LIST):
            item2 = MCQ_LIST[i + 1]
            is_long2 = (
                bool(item2.get("img"))
                or len(item2["q"]) > 170
                or "\n" in item2["q"]
                or max(len(o) for o in item2["opts"]) > 68
            )
            if not is_long2:
                can_pair = True

        if first_mcq:
            add_para(doc, "**A. PHẦN I – TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 60)**",
                     size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
            first_mcq = False

        if can_pair:
            sz = 19.5
            add_question_prompt(doc, f"Câu {item1['num']}.", item1["q"], size=sz, space_before=2, space_after=4)
            render_mcq_options(doc, item1["opts"], item1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)

            add_para(doc, "", size=8, space_before=6, space_after=6)

            item2 = MCQ_LIST[i + 1]
            add_question_prompt(doc, f"Câu {item2['num']}.", item2["q"], size=sz, space_before=4, space_after=4)
            render_mcq_options(doc, item2["opts"], item2["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            i += 2
        else:
            sz = 18.0 if item1.get("img") else 20.5
            if len(item1["q"]) > 260:
                sz = 17.5
            add_question_prompt(doc, f"Câu {item1['num']}.", item1["q"], size=sz, space_before=2, space_after=4)
            if item1.get("img"):
                w_sc = min(item1.get("img_w", 7.0) * 1.15, 13.0)
                if item1["num"] == 9:
                    w_sc = 14.0
                elif item1["num"] == 46:
                    w_sc = 14.5
                add_centered_image(doc, item1["img"], width_cm=w_sc, caption=item1.get("img_caption"), cap_size=14)
            render_mcq_options(doc, item1["opts"], item1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            i += 1
        doc.add_page_break()

    # Phần II: Đúng - Sai (1 câu / trang)
    for idx, item in enumerate(TF_LIST):
        if idx == 0:
            add_para(doc, "**PHẦN II – TRẮC NGHIỆM ĐÚNG – SAI (Câu 1 – Câu 6)**",
                     size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=6)
        sz = 16.5 if len(item["q"]) > 280 else 18.5
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=sz, space_before=2, space_after=6)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=sz, is_screen=True)
        doc.add_page_break()

    # Phần III: Trả lời ngắn (1 câu / trang, để trống phía dưới giảng bài)
    for idx, item in enumerate(SHORT_LIST):
        if idx == 0:
            add_para(doc, "**PHẦN III – TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 1 – Câu 28)**",
                     size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
        sz = 17.0 if ("\n" in item["q"] or len(item["q"]) > 300) else 22.0
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=sz, space_before=4, space_after=6)
        if item.get("img"):
            add_centered_image(doc, item["img"], width_cm=6.2, caption=item.get("img_caption"), cap_size=14)
        add_para(doc, "**Trả lời:** ............................................................",
                 size=21.0, space_before=12, space_after=4)
        doc.add_page_break()

    # Phần B: Tự luận (1 câu / trang)
    for idx, item in enumerate(ESSAY_LIST):
        if idx == 0:
            add_para(doc, "**B. PHẦN TỰ LUẬN (Câu 1 – Câu 12)**",
                     size=18, bold=True, color=COLOR_DOMAIN, space_before=0, space_after=6)
        sz = 15.5 if (item.get("has_table_c1") or len(item["q"]) > 430) else 17.5
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=sz, space_before=2, space_after=4)
        if item.get("has_table_c1"):
            add_speed_safety_table(doc, font_size=13.5, width_cm=15.0)
            add_para(doc, item["q_after_table"], size=sz, left_indent=0.45, space_before=4, space_after=2)
        if idx < len(ESSAY_LIST) - 1:
            doc.add_page_break()

    out_path = os.path.join(OUTPUT_DIR, "De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_DayTrenManHinh_16x9.docx")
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
    print("ALL 3 WORD FILES GENERATED & VERIFIED CLEAN!")
