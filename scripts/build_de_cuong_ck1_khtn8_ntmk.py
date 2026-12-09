# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ ĐỀ CƯƠNG ÔN TẬP KIỂM TRA HỌC KÌ I – NĂM HỌC 2026 – 2027
UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8 (100 CÂU HỎI)

Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803)
TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) TRONG PHƯƠNG ÁN A-B-C-D / ĐÚNG-SAI / LỜI GIẢI.

Xuất 3 file Word (.docx):
1. Bản Học sinh (A4):
   San_Pham/De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_HocSinh.docx
2. Bản Giáo viên (A4):
   San_Pham/De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_GiaoVien.docx
3. Bản Dạy trên màn hình 16:9:
   San_Pham/De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_DayTrenManHinh_16x9.docx
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from form_de_kiem_tra import (
    COLOR_HF_RED, COLOR_PRIMARY, COLOR_CORRECT, COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX, add_p_border_bottom, set_run_style,
    setup_header_footer, add_student_writing_lines
)
from data_khtn8_ntmk import MCQ_LIST, TF_LIST, SHORT_LIST, ESSAY_LIST

OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô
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


def add_data_table(doc, rows_data, font_size=10.0, total_width_cm=15.0, left_align_cols=None):
    """Chỉ dùng cho bảng số liệu/ghép cột vốn có trong đề bài gốc."""
    ncols = len(rows_data[0])
    tbl = doc.add_table(rows=len(rows_data), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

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

    col_w = total_width_cm / ncols
    for r_idx, row_vals in enumerate(rows_data):
        row = tbl.rows[r_idx]
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            cell.width = Cm(col_w)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if r_idx == 0:
                shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="E3F2FD"/>')
                cell._tc.get_or_add_tcPr().append(shading)
            p = cell.paragraphs[0]
            if left_align_cols and c_idx in left_align_cols and r_idx > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2.0)
            p.paragraph_format.space_after = Pt(2.0)
            render_inline(p, val, base_size=font_size, base_bold=(r_idx == 0))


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
        ("UBND PHƯỜNG THỦY XUÂN", "ĐỀ CƯƠNG ÔN TẬP KIỂM TRA HỌC KÌ I", 10.0, False, 11.5, True),
        ("TRƯỜNG THCS NGUYỄN THỊ MINH KHAI", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8", 10.5, True, 11.0, True),
        ("(Đề cương gồm 100 câu hỏi ôn tập)", "Năm học: 2026 – 2027", 9.5, False, 10.0, True),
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
             size=10.5, space_before=4, space_after=2)
    add_para(doc, "_(Cho biết nguyên tử khối: H = 1; O = 16; Mg = 24; Al = 27; Cl = 35,5; Fe = 56; Zn = 65. Thể tích 1 mol khí ở đkc (1 bar, 25 °C) là 24,79 lít)._",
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

    # ===== A. PHẦN TRẮC NGHIỆM KHÁCH QUAN =====
    add_para(doc, "**A. PHẦN TRẮC NGHIỆM KHÁCH QUAN**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=4, space_after=2)

    # Phần I: 60 MCQ
    add_para(doc, "**Phần I. Câu trắc nghiệm nhiều lựa chọn**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=2, space_after=1)
    add_para(doc, "_Mỗi câu hỏi, học sinh chọn một phương án đúng nhất._",
             size=10.0, italic=True, space_before=0, space_after=3)

    for item in MCQ_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5)
        if item.get("table_data"):
            add_data_table(doc, item["table_data"], font_size=10.0, total_width_cm=13.5, left_align_cols={0})
        if item.get("q_after"):
            add_para(doc, item["q_after"], size=10.5, space_before=2.5, space_after=1.5)
        render_mcq_options(doc, item["opts"], item["ans"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")

    # Phần II: 2 Đúng – Sai
    add_para(doc, "**Phần II. Câu trắc nghiệm Đúng – Sai**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=6, space_after=1)
    add_para(doc, "_Mỗi câu hỏi có 4 ý a, b, c, d – học sinh chọn Đúng hoặc Sai cho mỗi ý._",
             size=10.0, italic=True, space_before=0, space_after=3)

    for item in TF_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5, space_before=3.5)
        for stmt, ans in item["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            summary = "  |  ".join(f"{chr(97+i)}) {a}" for i, (_, a) in enumerate(item["items"]))
            add_solution_block(doc, item["sol"], answer_badge=summary)

    # Phần III: 23 Trả lời ngắn
    add_para(doc, "**Phần III. Câu trắc nghiệm trả lời ngắn**", size=11.0, bold=True, color=COLOR_SUBSEC,
             space_before=6, space_after=1)
    add_para(doc, "_Mỗi câu hỏi, học sinh ghi câu trả lời ngắn gọn (không quá 4 kí tự)._",
             size=10.0, italic=True, space_before=0, space_after=3)

    for item in SHORT_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5, space_before=3.5)
        if item.get("table_data"):
            add_data_table(doc, item["table_data"], font_size=10.0, total_width_cm=16.5, left_align_cols={0, 1})
        if is_teacher:
            add_solution_block(doc, item["sol"], answer_badge=f"Đáp án: {item['ans']}")
        else:
            add_para(doc, "**Đáp án (Tối đa 4 kí tự):** [  .  .  .  .  ]",
                     size=10.5, left_indent=0.4, space_before=1.5, space_after=3.0)

    # ===== PHẦN IV. TỰ LUẬN =====
    add_para(doc, "**PHẦN IV. TỰ LUẬN**", size=12.0, bold=True, color=COLOR_DOMAIN,
             space_before=8, space_after=3)

    for item in ESSAY_LIST:
        add_question_prompt(doc, f"Câu {item['num']}.", item["q"], size=10.5, space_before=4.5)
        if item.get("table_data"):
            add_data_table(doc, item["table_data"], font_size=10.0, total_width_cm=15.0)
        if item.get("q_after"):
            add_para(doc, item["q_after"], size=10.5, left_indent=0.45, space_before=2.5, space_after=2.0)
        if is_teacher:
            add_solution_block(doc, item["sol"])
        else:
            add_student_writing_lines(doc, num_lines=item.get("lines", 6))

    add_para(doc, "**CHÚC CÁC EM ÔN TẬP TỐT!**", size=11.0, bold=True,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=2)

    out_name = (
        "De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_GiaoVien.docx"
        if is_teacher
        else "De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_HocSinh.docx"
    )
    out_path = os.path.join(OUTPUT_DIR, out_name)
    doc.save(out_path)
    return out_path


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
    add_para(doc, "**UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI**",
             size=20, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=28, space_after=10)
    add_para(doc, "**ĐỀ CƯƠNG ÔN TẬP KIỂM TRA HỌC KÌ I**",
             size=34, bold=True, color=COLOR_GREEN, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8)
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8**",
             size=26, bold=True, color=COLOR_SUBSEC, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=8)
    add_para(doc, "_Năm học: 2026 – 2027   |   60 TNKQ   |   2 Đúng – Sai   |   23 Trả lời ngắn   |   15 Tự luận_",
             size=18, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=26)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**",
             size=20, bold=True, color=COLOR_HF_RED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=4)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
    doc.add_page_break()

    # Phần I: MCQ
    i = 0
    first_mcq = True
    while i < len(MCQ_LIST):
        it1 = MCQ_LIST[i]
        is_long1 = (
            bool(it1.get("table_data"))
            or len(it1["q"]) > 165
            or "\n" in it1["q"]
            or max(len(o) for o in it1["opts"]) > 68
        )
        can_pair = False
        if not is_long1 and i + 1 < len(MCQ_LIST):
            it2 = MCQ_LIST[i + 1]
            is_long2 = (
                bool(it2.get("table_data"))
                or len(it2["q"]) > 165
                or "\n" in it2["q"]
                or max(len(o) for o in it2["opts"]) > 68
            )
            if not is_long2:
                can_pair = True

        if first_mcq:
            add_para(doc, "**A. PHẦN I – TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 60)**",
                     size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
            first_mcq = False

        if can_pair:
            sz = 19.5
            add_question_prompt(doc, f"Câu {it1['num']}.", it1["q"], size=sz, space_before=2, space_after=4)
            render_mcq_options(doc, it1["opts"], it1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            add_para(doc, "", size=8, space_before=6, space_after=6)
            it2 = MCQ_LIST[i + 1]
            add_question_prompt(doc, f"Câu {it2['num']}.", it2["q"], size=sz, space_before=4, space_after=4)
            render_mcq_options(doc, it2["opts"], it2["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            i += 2
        else:
            sz = 17.5 if (it1.get("table_data") or len(it1["q"]) > 260 or "\n" in it1["q"]) else 20.0
            add_question_prompt(doc, f"Câu {it1['num']}.", it1["q"], size=sz, space_before=2, space_after=4)
            if it1.get("table_data"):
                add_data_table(doc, it1["table_data"], font_size=15.0, total_width_cm=19.0, left_align_cols={0})
            if it1.get("q_after"):
                add_para(doc, it1["q_after"], size=sz, space_before=4, space_after=4)
            render_mcq_options(doc, it1["opts"], it1["ans"], is_teacher=False, size=sz, page_width_cm=page_w, is_screen=True)
            i += 1
        doc.add_page_break()

    # Phần II: Đúng – Sai
    for idx, it in enumerate(TF_LIST):
        if idx == 0:
            add_para(doc, "**PHẦN II – TRẮC NGHIỆM ĐÚNG – SAI (Câu 1 – Câu 2)**",
                     size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=6)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=17.5, space_before=2, space_after=6)
        for stmt, ans in it["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=17.5, is_screen=True)
        doc.add_page_break()

    # Phần III: Trả lời ngắn
    for idx, it in enumerate(SHORT_LIST):
        if idx == 0:
            add_para(doc, "**PHẦN III – TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 1 – Câu 23)**",
                     size=18, bold=True, color=COLOR_GREEN, space_before=0, space_after=8)
        sz = 16.5 if ("\n" in it["q"] or it.get("table_data") or len(it["q"]) > 300) else 21.5
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=sz, space_before=3, space_after=6)
        if it.get("table_data"):
            add_data_table(doc, it["table_data"], font_size=15.5, total_width_cm=23.5, left_align_cols={0, 1})
        add_para(doc, "**Đáp án (Tối đa 4 kí tự):** [   .   .   .   .   ]",
                 size=20.0, space_before=12, space_after=4)
        doc.add_page_break()

    # Phần IV: Tự luận
    for idx, it in enumerate(ESSAY_LIST):
        if idx == 0:
            add_para(doc, "**PHẦN IV – TỰ LUẬN (Câu 1 – Câu 15)**",
                     size=18, bold=True, color=COLOR_DOMAIN, space_before=0, space_after=6)
        sz = 14.5 if it.get("table_data") else (16.5 if len(it["q"]) > 430 else 19.0)
        add_question_prompt(doc, f"Câu {it['num']}.", it["q"], size=sz, space_before=2, space_after=4)
        if it.get("table_data"):
            add_data_table(doc, it["table_data"], font_size=13.5, total_width_cm=22.0)
        if it.get("q_after"):
            add_para(doc, it["q_after"], size=sz, left_indent=0.45, space_before=4, space_after=2)
        if idx < len(ESSAY_LIST) - 1:
            doc.add_page_break()

    out_path = os.path.join(OUTPUT_DIR, "De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_DayTrenManHinh_16x9.docx")
    doc.save(out_path)
    return out_path


def audit_docx(path):
    doc = docx.Document(path)
    leaks = []
    for idx, p in enumerate(doc.paragraphs):
        if re.search(r'(\*\*|[~^_])', p.text):
            leaks.append(("P", idx, p.text[:90]))
    for t_i, t in enumerate(doc.tables):
        for r in t.rows:
            for c in r.cells:
                if re.search(r'(\*\*|[~^_])', c.text):
                    leaks.append(("T", t_i, c.text[:90]))
    print(f"[AUDIT] {os.path.basename(path)} -> paras={len(doc.paragraphs)}, data_tables={len(doc.tables)}, leaks={len(leaks)}")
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
