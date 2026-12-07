# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – KHTN 9 (ĐỦ 3 PHÂN MÔN)
- Phân môn 1: KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (Hóa học)
- Phân môn 2: KHTN – NĂNG LƯỢNG (Vật lí)
- Phân môn 3: KHTN – VẬT SỐNG (Sinh học)

Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803)
TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) TRONG NỘI DUNG CÂU HỎI / ĐÁP ÁN / LỜI GIẢI.

Xuất 3 file Word (.docx):
1. Bản Học sinh (A4):     San_Pham/Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_HocSinh.docx
2. Bản Giáo viên (A4):    San_Pham/Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_GiaoVien.docx
3. Bản Dạy màn hình 16:9: San_Pham/Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_DayTrenManHinh_16x9.docx
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START, WD_ORIENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from form_de_kiem_tra import (
    COLOR_HF_RED, COLOR_PRIMARY, COLOR_CORRECT, COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX, add_p_border_bottom, set_run_style,
    setup_header_footer, add_student_writing_lines
)

IMG_DIR = r'c:\Antigravity_Thanh\San_Pham\images_khtn9_ontap_ck1'
OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô cho tên phân môn
COLOR_SUBSEC = RGBColor(21, 101, 192)  # Xanh lam đậm cho tiêu mục


def render_inline(p, text, base_size=10.5, base_bold=False, base_italic=False, base_color=None):
    """Phân tích **bold**, _italic_, ~subscript~, ^superscript^ sạch 100%, không rò ký tự thô."""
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


def add_centered_image(doc, img_path, width_cm=11.0, space_before=3, space_after=4):
    if os.path.exists(img_path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.add_run().add_picture(img_path, width=Cm(width_cm))
    else:
        print(f"Warning: Image not found: {img_path}")


def add_question_prompt(doc, label, body, size=10.5, space_before=3.5, space_after=1.5, line_spacing=1.15):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    r_lbl = p.add_run(label + " ")
    set_run_style(r_lbl, font_size=size, bold=True)
    render_inline(p, body, base_size=size)
    return p


def render_mcq_options(doc, opts, correct_letter, is_teacher=False, size=10.5, page_width_cm=18.0):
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

    if max_len <= 18:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.tab_stops.clear_all()
        step = page_width_cm / 4.0
        for i in range(1, 4):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(step * i), WD_TAB_ALIGNMENT.LEFT)
        for idx, opt in enumerate(opts):
            if idx > 0:
                p.add_run('\t')
            _draw_opt(p, opt)
    elif max_len <= 42:
        half = page_width_cm / 2.0
        for row in [(0, 1), (2, 3)]:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.0)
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
            p.paragraph_format.space_after = Pt(1.5)
            _draw_opt(p, opt)


def render_tf_statement(doc, stmt, ans, is_teacher=False, size=10.5, is_screen=False):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(2.0 if is_screen else 1.5)
    p.paragraph_format.space_after = Pt(4.0 if is_screen else 1.5)
    p.paragraph_format.line_spacing = 1.2 if is_screen else 1.15
    m = re.match(r'^([a-e][\.\)])\s*(.*)$', stmt.strip())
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
        p.paragraph_format.tab_stops.add_tab_stop(Cm(26.5), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t[      ]")


def add_solution_block(doc, lines, answer_badge=None, image_path=None, image_width_cm=12.0):
    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(3.0)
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

    if image_path and os.path.exists(image_path):
        add_centered_image(doc, image_path, width_cm=image_width_cm, space_before=3, space_after=4)


def build_title_block(doc, is_teacher=False):
    headers_data = [
        ("TỔ KHOA HỌC TỰ NHIÊN", "HƯỚNG DẪN ÔN TẬP CUỐI KÌ I", 10.5, True, 11.5, True),
        ("NĂM HỌC 2026 – 2027", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9", 10.0, True, 11.0, True),
        ("(Tài liệu ôn tập gồm 3 phân môn)", "Chất và sự biến đổi chất  |  Năng lượng  |  Vật sống", 9.5, False, 10.0, False),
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
             size=10.5, space_before=4, space_after=2)
    add_para(doc, "_(Cho biết nguyên tử khối: H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; Al = 27; Cl = 35,5; Fe = 56; Cu = 64; Zn = 65; Ag = 108; Pb = 207. Thể tích 1 mol khí ở đkc là 24,79 lít)._",
             size=9.5, italic=True, space_before=0, space_after=4)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


# ==============================================================================
# DỮ LIỆU PHÂN MÔN 1: KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)
# ==============================================================================
HOA_THEORY = [
    "**Bài 1.** Nhận biết một số dụng cụ, hóa chất. Thuyết trình một vấn đề khoa học _(Tìm hiểu về một số dụng cụ, hóa chất trong SGK)_.",
    "**I. KIẾN THỨC CẦN NHỚ:** Bài 1 (BÀI MỞ ĐẦU), Bài 18, 19, 20, 21, 22, 23."
]

HOA_MCQ = [
    {
        "num": 1,
        "prompt": "Điện kế trong thí nghiệm điện từ dùng để làm gì?",
        "options": ["A. Đo hiệu điện thế.", "B. Phát hiện dòng điện.", "C. Đo cường độ ánh sáng.", "D. Đo nhiệt độ."],
        "correct": "B",
        "solution": [
            "- Trong thí nghiệm điện từ (Bài 1 – KHTN 9), **điện kế** dùng để **phát hiện dòng điện** (và xác định chiều/cường độ dòng điện rất nhỏ). Dụng cụ đo hiệu điện thế là vôn kế. Chọn **B**."
        ]
    },
    {
        "num": 2,
        "prompt": "Kim loại có những tính chất vật lí chung nào sau đây?",
        "options": [
            "A. Tính dẻo, tính dẫn điện, nhiệt độ nóng chảy cao.",
            "B. Tính dẻo, tính dẫn nhiệt, rất cứng.",
            "C. Tính dẻo, tính dẫn điện, tính dẫn nhiệt và tính ánh kim.",
            "D. Tính dẻo, có ánh kim, dẫn điện kém."
        ],
        "correct": "C",
        "solution": [
            "- Kim loại có 4 tính chất vật lí chung là: **tính dẻo, tính dẫn điện, tính dẫn nhiệt và tính ánh kim**. Chọn **C**."
        ]
    },
    {
        "num": 3,
        "prompt": "Cho dây sắt (iron) quấn hình lò xo (đã được nung nóng đỏ) vào lọ đựng khí chlorine. Hiện tượng xảy ra là",
        "options": [
            "A. Sắt cháy tạo thành khói trắng dày đặc bám vào thành bình.",
            "B. Không thấy hiện tượng phản ứng.",
            "C. Sắt cháy sáng tạo thành khói màu nâu đỏ.",
            "D. Sắt cháy sáng tạo thành khói màu đen."
        ],
        "correct": "C",
        "solution": [
            "- Sắt cháy sáng mạnh trong khí chlorine tạo thành khói màu **nâu đỏ** là muối iron(III) chloride (FeCl~3~): 2Fe + 3Cl~2~  _(t°)_→  2FeCl~3~. Chọn **C**."
        ]
    },
    {
        "num": 4,
        "prompt": "Dãy kim loại nào sau đây được sắp xếp theo chiều hoạt động hóa học tăng dần?",
        "options": [
            "A. K, Mg, Cu, Al, Zn.",
            "B. Fe, Cu, K, Mg, Al.",
            "C. Ag, Cu, Fe, Al, K.",
            "D. Fe, K, Mg, Cu, Na."
        ],
        "correct": "C",
        "solution": [
            "- Dãy hoạt động hóa học giảm dần: K, Na, Ca, Mg, Al, Zn, Fe, Pb, (H), Cu, Ag, Au.",
            "- Xếp theo chiều **tăng dần**: **Ag < Cu < Fe < Al < K**. Chọn **C**."
        ]
    },
    {
        "num": 5,
        "prompt": "Kim loại nào sau đây dùng làm sạch dung dịch Cu(NO~3~)~2~ có lẫn AgNO~3~?",
        "options": ["A. Fe.", "B. Cu.", "C. K.", "D. Ag."],
        "correct": "B",
        "solution": [
            "- Cho **Cu** dư vào dung dịch: Cu đẩy Ag ra khỏi tạp chất AgNO~3~ tạo thêm Cu(NO~3~)~2~ mà không sinh ra tạp chất mới: Cu + 2AgNO~3~  →  Cu(NO~3~)~2~ + 2Ag↓. Lọc bỏ chất rắn (Ag và Cu dư) thu được dung dịch Cu(NO~3~)~2~ tinh khiết. Chọn **B**."
        ]
    },
    {
        "num": 6,
        "prompt": "Gang và thép là hợp kim của",
        "options": ["A. nhôm với đồng.", "B. sắt với carbon.", "C. carbon với silicon.", "D. sắt với nhôm."],
        "correct": "B",
        "solution": [
            "- Gang (2% – 5% C) và thép (< 2% C) đều là hợp kim của **sắt với carbon** (và một lượng nhỏ nguyên tố khác như Si, Mn, S, P). Chọn **B**."
        ]
    },
    {
        "num": 7,
        "prompt": "Kim loại nào sau đây được điều chế bằng phương pháp điện phân nóng chảy?",
        "options": ["A. Cu và Fe.", "B. Ag và Hg.", "C. Na và Al.", "D. Fe và K."],
        "correct": "C",
        "solution": [
            "- Các kim loại hoạt động hóa học mạnh (K, Na, Ca, Mg, Al) được điều chế bằng phương pháp **điện phân nóng chảy** muối halide hoặc oxide (như NaCl, Al~2~O~3~). Chọn **C**."
        ]
    },
    {
        "num": 8,
        "prompt": "Loại than nào sau đây có tính hấp phụ cao, được dùng để khử mùi?",
        "options": ["A. Than hoạt tính.", "B. Than cốc.", "C. Than chì.", "D. Than đá."],
        "correct": "A",
        "solution": [
            "- **Than hoạt tính** có cấu trúc xốp với diện tích bề mặt rất lớn nên có tính hấp phụ cao, dùng làm lõi lọc nước, mặt nạ phòng độc, khử mùi. Chọn **A**."
        ]
    },
    {
        "num": 9,
        "prompt": "Dãy các hợp chất nào sau đây là hợp chất hữu cơ?",
        "options": [
            "A. CH~4~, C~2~H~6~, CO.",
            "B. C~6~H~6~, CH~4~, C~2~H~5~OH.",
            "C. CH~4~, C~2~H~2~, CO~2~.",
            "D. C~2~H~2~, C~2~H~6~O, BaCO~3~."
        ],
        "correct": "B",
        "solution": [
            "- Hợp chất hữu cơ là hợp chất của carbon (trừ CO, CO~2~, H~2~CO~3~, muối carbonate, carbide, cyanide...).",
            "- Loại A (có CO), loại C (có CO~2~), loại D (có BaCO~3~). Dãy **C~6~H~6~, CH~4~, C~2~H~5~OH** hoàn toàn là hợp chất hữu cơ. Chọn **B**."
        ]
    },
    {
        "num": 10,
        "prompt": "Cho các công thức phân tử sau: CH~4~, C~2~H~2~, C~3~H~8~, C~2~H~5~OH, C~4~H~10~, C~5~H~8~. Có bao nhiêu chất là alkane?",
        "options": ["A. 2.", "B. 3.", "C. 4.", "D. 5."],
        "correct": "B",
        "solution": [
            "- Alkane là hydrocarbon no mạch hở có công thức chung C~n~H~2n+2~ (n ≥ 1).",
            "- Các chất thỏa mãn là: **CH~4~, C~3~H~8~, C~4~H~10~** ⇒ có **3** chất. Chọn **B**."
        ]
    },
    {
        "num": 11,
        "prompt": "Số công thức cấu tạo của C~4~H~10~ là:",
        "options": ["A. 1.", "B. 2.", "C. 3.", "D. 4."],
        "correct": "B",
        "solution": [
            "- C~4~H~10~ có **2** công thức cấu tạo: mạch không nhánh CH~3~–CH~2~–CH~2~–CH~3~ (butane) và mạch nhánh CH~3~–CH(CH~3~)–CH~3~ (isobutane). Chọn **B**."
        ]
    },
    {
        "num": 12,
        "prompt": "Alkane CH~3~–CH~2~–CH~2~–CH~3~ có tên gọi là",
        "options": ["A. methane.", "B. ethane.", "C. propane.", "D. butane."],
        "correct": "D",
        "solution": [
            "- Alkane mạch không nhánh có 4 nguyên tử carbon (C~4~H~10~) có tên là **butane**. Chọn **D**."
        ]
    }
]

HOA_TF = {
    "num": 13,
    "prompt": "Cho các nhận định sau, hãy xác định các nhận định đúng/sai:",
    "items": [
        ("a. Fe tác dụng với nước ở nhiệt độ thường giải phóng khí hydrogen.", "Sai"),
        ("b. Kim loại Mg hoạt động hóa học mạnh hơn Na.", "Sai"),
        ("c. Kim loại Au, Zn, Ag không tan trong dung dịch HCl.", "Sai"),
        ("d. Kim loại Al hoạt động hóa học mạnh hơn Cu nên có thể đẩy Cu ra khỏi dung dịch muối.", "Đúng")
    ],
    "badge": "a) Sai  |  b) Sai  |  c) Sai  |  d) Đúng",
    "solution": [
        "- **a) Sai:** Fe không tác dụng với nước ở nhiệt độ thường (chỉ phản ứng với hơi nước ở nhiệt độ cao). Các kim loại tác dụng với nước ở nhiệt độ thường là K, Na, Ca, Ba.",
        "- **b) Sai:** Trong dãy hoạt động hóa học, Na đứng trước Mg nên Na hoạt động hóa học mạnh hơn Mg.",
        "- **c) Sai:** Kim loại Au và Ag đứng sau H nên không tan trong dung dịch HCl, nhưng **Zn đứng trước H** nên tan trong dung dịch HCl (Zn + 2HCl  →  ZnCl~2~ + H~2~↑).",
        "- **d) Đúng:** Al đứng trước Cu trong dãy hoạt động hóa học nên đẩy được Cu ra khỏi dung dịch muối (2Al + 3CuSO~4~  →  Al~2~(SO~4~)~3~ + 3Cu↓)."
    ]
}

HOA_SHORT = [
    {
        "num": 14,
        "prompt": "Cho các cặp chất sau: Cu và HCl; Fe và AgNO~3~; Zn và Pb(NO~3~)~2~; Fe và MgSO~4~; Al và HCl. Có bao nhiêu cặp chất xảy ra phản ứng?",
        "answer": "3",
        "solution": [
            "Xét từng cặp chất theo dãy hoạt động hóa học:",
            "- Cu + HCl: Không phản ứng (Cu đứng sau H).",
            "- **Fe + AgNO~3~:** Có phản ứng (Fe + 2AgNO~3~  →  Fe(NO~3~)~2~ + 2Ag↓).",
            "- **Zn + Pb(NO~3~)~2~:** Có phản ứng (Zn + Pb(NO~3~)~2~  →  Zn(NO~3~)~2~ + Pb↓).",
            "- Fe + MgSO~4~: Không phản ứng (Fe yếu hơn Mg).",
            "- **Al + HCl:** Có phản ứng (2Al + 6HCl  →  2AlCl~3~ + 3H~2~↑).",
            "⇒ Có **3** cặp chất xảy ra phản ứng."
        ]
    },
    {
        "num": 15,
        "prompt": "Cho các chất sau: CH~4~, C~2~H~5~OH, CH~3~COOH, CO~2~, NaHCO~3~, NaCN, C~6~H~12~O~6~, CCl~4~. Số chất thuộc dẫn xuất hydrocarbon là bao nhiêu?",
        "answer": "4",
        "solution": [
            "- **Hydrocarbon** (chỉ chứa C và H): CH~4~.",
            "- **Hợp chất vô cơ:** CO~2~ (oxide của C), NaHCO~3~ (muối carbonate), NaCN (muối cyanide).",
            "- **Dẫn xuất hydrocarbon** (ngoài C, H còn có O, Cl...): **C~2~H~5~OH, CH~3~COOH, C~6~H~12~O~6~, CCl~4~**.",
            "⇒ Có **4** chất thuộc dẫn xuất hydrocarbon."
        ]
    }
]

HOA_ESSAY = [
    {
        "num": 16,
        "prompt": "Hãy viết tất cả công thức cấu tạo thu gọn của các chất có công thức phân tử sau: C~5~H~12~, C~2~H~4~, C~2~H~6~O.",
        "solution": [
            "- **Với C~5~H~12~** (có 3 công thức cấu tạo thu gọn):",
            "  1) CH~3~–CH~2~–CH~2~–CH~2~–CH~3~ _(pentane)_",
            "  2) CH~3~–CH(CH~3~)–CH~2~–CH~3~ _(isopentane / 2-methylbutane)_",
            "  3) CH~3~–C(CH~3~)~2~–CH~3~ hay C(CH~3~)~4~ _(neopentane / 2,2-dimethylpropane)_",
            "- **Với C~2~H~4~** (có 1 công thức cấu tạo thu gọn):",
            "  1) CH~2~=CH~2~ _(ethylene / ethene)_",
            "- **Với C~2~H~6~O** (có 2 công thức cấu tạo thu gọn):",
            "  1) CH~3~–CH~2~–OH _(ethanol)_",
            "  2) CH~3~–O–CH~3~ _(dimethyl ether)_"
        ]
    },
    {
        "num": 17,
        "prompt": "Đốt cháy hoàn toàn 12,395 lít khí methane. Thể tích khí carbon dioxide tạo thành là bao nhiêu? (Biết thể tích các khí đều được đo ở điều kiện chuẩn).",
        "solution": [
            "- Số mol khí methane (CH~4~) ở đkc: n~CH4~ = 12,395 / 24,79 = **0,5 (mol)**.",
            "- Phương trình hóa học: CH~4~ + 2O~2~  _(t°)_→  CO~2~ + 2H~2~O.",
            "- Theo PTHH: n~CO2~ = n~CH4~ = 0,5 (mol).",
            "- Thể tích khí CO~2~ tạo thành ở đkc: V~CO2~ = 0,5 × 24,79 = **12,395 (lít)**."
        ]
    },
    {
        "num": 18,
        "prompt": "Phân tử hợp chất hữu cơ A có hai nguyên tố. Khi đốt cháy 3 gam chất A thu được 5,4 gam H~2~O. Hãy xác định công thức phân tử và công thức cấu tạo của A, biết khối lượng mol của A là 30 g/mol (C = 12; H = 1; O = 16).",
        "solution": [
            "- Hợp chất hữu cơ A gồm 2 nguyên tố, khi đốt cháy tạo H~2~O nên A chỉ chứa nguyên tố C và H (hydrocarbon C~x~H~y~).",
            "- Số mol của A: n~A~ = 3 / 30 = 0,1 (mol).",
            "- Số mol H~2~O: n~H2O~ = 5,4 / 18 = 0,3 (mol) ⇒ n~H~ = 2 × 0,3 = 0,6 (mol) ⇒ m~H~ = 0,6 × 1 = 0,6 (gam).",
            "- Khối lượng carbon trong 3 gam A: m~C~ = m~A~ − m~H~ = 3 − 0,6 = 2,4 (gam) ⇒ n~C~ = 2,4 / 12 = 0,2 (mol).",
            "- Số nguyên tử trong 1 phân tử A: x = n~C~ / n~A~ = 0,2 / 0,1 = 2;  y = n~H~ / n~A~ = 0,6 / 0,1 = 6.",
            "- **Công thức phân tử của A:** **C~2~H~6~** _(ethane)_.",
            "- **Công thức cấu tạo thu gọn:** **CH~3~–CH~3~**."
        ]
    }
]

# ==============================================================================
# DỮ LIỆU PHÂN MÔN 2: KHTN – NĂNG LƯỢNG (VẬT LÍ)
# ==============================================================================
VL_THEORY = [
    "**I. KIẾN THỨC CẦN NHỚ:**",
    "• Bài 2. Động năng. Thế năng   |   • Bài 3. Cơ năng   |   • Bài 4. Công và công suất",
    "• Bài 5. Khúc xạ ánh sáng   |   • Bài 6. Phản xạ toàn phần   |   • Bài 7. Lăng kính",
    "• Bài 8. Thấu kính   |   • Bài 9. Thực hành đo tiêu cự thấu kính hội tụ"
]

VL_MCQ = [
    {
        "num": 1,
        "prompt": "Một vật có khối lượng m đang chuyển động với vận tốc v thì động năng của nó là",
        "options": ["A. W~đ~ = mv^2^", "B. W~đ~ = vm^2^", "C. W~đ~ = (1/2)m·v^2^", "D. W~đ~ = (1/2)v·m^2^"],
        "correct": "C",
        "solution": [
            "- Động năng của vật khối lượng m chuyển động với tốc độ v được tính bằng công thức **W~đ~ = (1/2)m·v^2^**. Chọn **C**."
        ]
    },
    {
        "num": 2,
        "prompt": "Một học sinh thả rơi hòn đá nặng 500 g từ sân thượng của tòa nhà cao 4,5 m. Chọn mốc tính thế năng tại mặt đất thì thế năng trọng trường của hòn đá là",
        "options": ["A. 22,5 J.", "B. 225 J.", "C. 9 J.", "D. 0,9 J."],
        "correct": "A",
        "solution": [
            "- Đổi m = 500 g = 0,5 kg ⇒ Trọng lượng hòn đá: P = 10m = 5 N.",
            "- Thế năng trọng trường: W~t~ = P · h = 5 × 4,5 = **22,5 J**. Chọn **A**."
        ]
    },
    {
        "num": 3,
        "prompt": "Một thùng hàng được kéo trượt trên mặt sàn bằng phẳng bởi một lực kéo F có phương nằm ngang và độ lớn không đổi 20 N. Khi thùng hàng dịch chuyển một đoạn 3,5 m thì công thực hiện bởi lực kéo F có độ lớn là",
        "options": ["A. 7 J.", "B. 0,7 J.", "C. 70 J.", "D. 0,375 J."],
        "correct": "C",
        "solution": [
            "- Công của lực kéo cùng hướng dịch chuyển: A = F · s = 20 × 3,5 = **70 J**. Chọn **C**."
        ]
    },
    {
        "num": 4,
        "prompt": "Khi tia sáng truyền từ môi trường (1) có chiết suất n~1~ sang môi trường (2) có chiết suất n~2~ với góc tới i thì góc khúc xạ là r. Chọn biểu thức đúng",
        "options": [
            "A. n~1~sin r = n~2~sin i.",
            "B. n~1~sin i = n~2~sin r.",
            "C. n~1~cos r = n~2~cos i.",
            "D. n~1~tan r = n~2~tan i."
        ],
        "correct": "B",
        "solution": [
            "- Theo định luật khúc xạ ánh sáng: sin i / sin r = n~2~ / n~1~  ⇔  **n~1~sin i = n~2~sin r**. Chọn **B**."
        ]
    },
    {
        "num": 5,
        "prompt": "Trường hợp nào sau đây có công cơ học? Chọn đáp án đúng nhất.",
        "options": [
            "A. Khi có lực tác dụng vào vật.",
            "B. Khi có lực tác dụng vào vật và vật chuyển động theo phương vuông góc với phương của lực.",
            "C. Khi có lực tác dụng vào vật và vật chuyển động theo phương không vuông góc với phương của lực.",
            "D. Khi có lực tác dụng vào vật nhưng vật vẫn đứng yên."
        ],
        "correct": "C",
        "solution": [
            "- Có công cơ học khi có lực tác dụng vào vật làm vật dịch chuyển theo phương **không vuông góc** với phương của lực. Chọn **C**."
        ]
    },
    {
        "num": 6,
        "prompt": "Phát biểu nào sau đây là nội dung của định luật khúc xạ ánh sáng?",
        "options": [
            "A. Tia khúc xạ nằm trong mặt phẳng tới và ở bên kia pháp tuyến so với tia sáng tới.",
            "B. Góc khúc xạ bao giờ cũng khác 0.",
            "C. Góc tới tăng bao nhiêu lần thì góc khúc xạ tăng bấy nhiêu lần.",
            "D. Góc tới luôn luôn lớn hơn góc khúc xạ."
        ],
        "correct": "A",
        "solution": [
            "- Định luật khúc xạ ánh sáng: Tia khúc xạ nằm trong mặt phẳng tới và ở phía bên kia pháp tuyến so với tia tới; với hai môi trường trong suốt nhất định, tỉ số sin i / sin r là hằng số. Chọn **A**."
        ]
    },
    {
        "num": 7,
        "prompt": "Một tia sáng truyền từ không khí đến bề mặt của một khối chất rắn trong suốt dưới góc tới 50° thì tia khúc xạ bị lệch 18° so với tia tới. Tính chiết suất của khối chất rắn.",
        "options": ["A. 1,45", "B. 1,32", "C. 1,33", "D. 1,55"],
        "correct": "A",
        "solution": [
            "- Tia sáng đi từ không khí (n~1~ = 1) vào chất rắn (n~2~ = n > 1) nên r < i.",
            "- Góc lệch D = i − r = 18° ⇒ góc khúc xạ r = 50° − 18° = 32°.",
            "- Chiết suất khối chất rắn: n = sin i / sin r = sin 50° / sin 32° ≈ 0,7660 / 0,5299 ≈ **1,45**. Chọn **A**."
        ]
    }
]

VL_TF = {
    "num": 1,
    "prompt": "Một bạn học sinh quan sát được cầu vồng sau cơn mưa giông và có các phát biểu sau:",
    "items": [
        ("a) Cầu vồng là hiện tượng tán sắc của ánh sáng từ Mặt Trời khi ánh sáng Mặt Trời khúc xạ và phản xạ qua các giọt nước mưa.", "Đúng"),
        ("b) Các giọt nước mưa trong không khí đóng vai trò như lăng kính, phân tích ánh sáng Mặt Trời.", "Đúng"),
        ("c) Ánh sáng Mặt Trời là ánh sáng màu, có nhiều màu sắc sặc sỡ do vậy có thể nhìn thấy cầu vồng nhiều màu sắc.", "Sai"),
        ("d) Vì bầu trời có màu xanh đặc biệt vào ban ngày nên ta mới có thể quan sát được cầu vồng.", "Sai")
    ],
    "badge": "a) Đúng  |  b) Đúng  |  c) Sai  |  d) Sai",
    "solution": [
        "- **a) Đúng:** Cầu vồng hình thành do hiện tượng tán sắc (khúc xạ và phản xạ) ánh sáng Mặt Trời qua các giọt nước mưa.",
        "- **b) Đúng:** Mỗi giọt nước mưa đóng vai trò như một lăng kính nhỏ tách chùm sáng trắng thành dải màu cầu vồng từ đỏ đến tím.",
        "- **c) Sai:** Ánh sáng Mặt Trời là **ánh sáng trắng** (hỗn hợp của nhiều ánh sáng đơn sắc có màu từ đỏ đến tím), không phải ánh sáng màu.",
        "- **d) Sai:** Việc nhìn thấy cầu vồng là do sự tán sắc ánh sáng Mặt Trời qua giọt nước mưa, không liên quan đến màu xanh của bầu trời."
    ]
}

VL_SHORT = [
    {
        "num": 1,
        "prompt": "Tính góc tới hạn phản xạ toàn phần khi ánh sáng truyền từ nước sang không khí. Biết chiết suất của nước là 4/3 _(làm tròn đến hàng đơn vị)_.",
        "answer": "49°",
        "solution": [
            "- Ánh sáng truyền từ nước (n~1~ = 4/3) sang không khí (n~2~ = 1):",
            "  sin i~th~ = n~2~ / n~1~ = 1 / (4/3) = 3/4 = 0,75  ⇒  i~th~ = arcsin(0,75) ≈ 48,59° ≈ **49°**."
        ]
    }
]

VL_ESSAY = [
    {
        "num": 1,
        "prompt": "a) Điều kiện xảy ra phản xạ toàn phần?\nb) Tia sáng đi từ thủy tinh có chiết suất 1,5 đến mặt phân cách của nước có chiết suất 4/3. Hãy tìm điều kiện của góc tới để không có tia khúc xạ vào trong nước.",
        "solution": [
            "**a) Hai điều kiện đồng thời để xảy ra phản xạ toàn phần:**",
            "  1) Ánh sáng truyền từ môi trường chiết suất lớn hơn sang môi trường chiết suất nhỏ hơn (n~1~ > n~2~).",
            "  2) Góc tới lớn hơn hoặc bằng góc tới hạn: i ≥ i~th~ (với sin i~th~ = n~2~ / n~1~).",
            "**b) Tìm điều kiện góc tới để không có tia khúc xạ vào nước:**",
            "- Thủy tinh có n~1~ = 1,5 > n~2~ = 4/3 ≈ 1,333 (thỏa mãn điều kiện 1).",
            "- Góc tới hạn phản xạ toàn phần: sin i~th~ = n~2~ / n~1~ = (4/3) / 1,5 = 8/9 ≈ 0,8889  ⇒  i~th~ ≈ **62,73°** (hay 62°44').",
            "- Để không có tia khúc xạ đi vào nước (xảy ra phản xạ toàn phần) thì góc tới phải thỏa mãn: **i ≥ 62,73°**."
        ]
    },
    {
        "num": 2,
        "prompt": "Một chất lỏng có chiết suất 1,36.\na) Xác định tốc độ lan truyền ánh sáng trong chất lỏng này.\nb) Một tia sáng truyền từ không khí tới bề mặt phẳng lặng của chất lỏng này dưới góc tới 40°. Xác định góc lệch giữa tia khúc xạ trong chất lỏng này và tia tới.",
        "solution": [
            "**a) Tốc độ ánh sáng trong chất lỏng:**",
            "- Ta có n = c / v  ⇒  v = c / n = (3 × 10^8^) / 1,36 ≈ **2,206 × 10^8^ m/s** (≈ 220 588 km/s).",
            "**b) Góc lệch giữa tia khúc xạ và tia tới:**",
            "- Áp dụng định luật khúc xạ ánh sáng (n~1~ = 1; n~2~ = 1,36; i = 40°):",
            "  sin r = (n~1~ · sin i) / n~2~ = sin 40° / 1,36 ≈ 0,64279 / 1,36 ≈ 0,47264  ⇒  r ≈ **28,21°** (hay 28°12').",
            "- Góc lệch giữa tia khúc xạ và phương tia tới: D = i − r = 40° − 28,21° ≈ **11,79°** (hay 11°48')."
        ]
    },
    {
        "num": 3,
        "prompt": "Một thấu kính phân kì có tiêu cự 20 cm. Một vật sáng AB có độ cao 8 cm được đặt trước thấu kính, vuông góc với trục chính, A nằm trên trục chính, cách thấu kính một đoạn 20 cm, với tỉ lệ tùy chọn, vẽ ảnh A'B' của AB được tạo bởi thấu kính. Từ sơ đồ tỉ lệ xác định:\na) khoảng cách từ ảnh đến thấu kính.\nb) độ cao của ảnh.",
        "sol_image": "vl_cau3_tkpk.png",
        "sol_img_w": 11.5,
        "solution": [
            "- **Cách vẽ ảnh A'B' (chọn tỉ lệ 1 ô = 5 cm):** Đặt vật AB tại điểm A ≡ F (OA = OF = 20 cm, AB = 8 cm). Vẽ 2 tia đặc biệt từ B: tia BI song song trục chính cho tia ló có đường kéo dài đi qua tiêu điểm F; tia BO qua quang tâm truyền thẳng. Giao điểm của đường kéo dài tia ló BI và tia BO là ảnh ảo B'. Hạ B'A' ⊥ Δ thu được ảnh ảo A'B' cùng chiều, nhỏ hơn vật.",
            "**a) Khoảng cách từ ảnh đến thấu kính (OA'):**",
            "- Xét ΔOAB ∽ ΔOA'B' ⇒ AB / A'B' = OA / OA'   (1)",
            "- Xét ΔFIO ∽ ΔFA'B' (với OI = AB) ⇒ OI / A'B' = OF / FA' = OF / (OF − OA')   (2)",
            "- Từ (1) và (2) ⇒ OA / OA' = OF / (OF − OA'). Thay OA = OF = 20 cm ⇒ 20 / OA' = 20 / (20 − OA') ⇒ 2OA' = 20 ⇒ **OA' = 10 cm**.",
            "**b) Độ cao của ảnh (A'B'):**",
            "- Từ (1) ⇒ A'B' = AB × (OA' / OA) = 8 × (10 / 20) = **4 cm**."
        ]
    },
    {
        "num": 4,
        "prompt": "Một thấu kính hội tụ có tiêu cự 5 cm. Một vật sáng AB có độ cao 2 cm được đặt trước thấu kính, vuông góc với trục chính, A nằm trên trục chính, cách thấu kính một đoạn 4 cm, với tỉ lệ tùy chọn, vẽ ảnh A'B' của AB được tạo bởi thấu kính. Từ sơ đồ tỉ lệ xác định:\na) khoảng cách từ ảnh đến thấu kính.\nb) độ cao của ảnh.",
        "sol_image": "vl_cau4_tkht.png",
        "sol_img_w": 12.5,
        "solution": [
            "- **Cách vẽ ảnh A'B' (chọn tỉ lệ 1 đơn vị = 2,5 cm):** Vì OA = 4 cm < OF = 5 cm nên thấu kính hội tụ cho **ảnh ảo A'B' cùng chiều, lớn hơn vật**. Vẽ tia BI // Δ cho tia ló qua F'; tia BO qua quang tâm O truyền thẳng. Kéo dài hai tia ló về phía trước thấu kính cắt nhau tại B', hạ B'A' ⊥ Δ được ảnh ảo A'B'.",
            "**a) Khoảng cách từ ảnh đến thấu kính (OA'):**",
            "- Xét ΔOAB ∽ ΔOA'B' ⇒ A'B' / AB = OA' / OA   (1)",
            "- Xét ΔF'OI ∽ ΔF'A'B' (với OI = AB) ⇒ A'B' / OI = F'A' / F'O = (OA' + OF') / OF'   (2)",
            "- Từ (1) và (2) ⇒ OA' / OA = (OA' + OF') / OF'  ⇔  OA' / 4 = (OA' + 5) / 5  ⇔  5OA' = 4OA' + 20  ⇒  **OA' = 20 cm**.",
            "**b) Độ cao của ảnh (A'B'):**",
            "- Từ (1) ⇒ A'B' = AB × (OA' / OA) = 2 × (20 / 4) = **10 cm**."
        ]
    }
]

# ==============================================================================
# DỮ LIỆU PHÂN MÔN 3: KHTN – VẬT SỐNG (SINH HỌC)
# ==============================================================================
SINH_THEORY = [
    "**I. KIẾN THỨC CẦN NHỚ:**",
    "**BÀI 36: KHÁI QUÁT VỀ DI TRUYỀN HỌC:** học SGK.",
    "**BÀI 37: CÁC QUY LUẬT DI TRUYỀN CỦA MENDEL:** học SGK.",
    "**BÀI 38: NUCLEIC ACID VÀ GENE**",
    "**1. DNA:** Cấu trúc: học SGK. Chức năng: DNA có chức năng lưu trữ, bảo quản và truyền đạt thông tin di truyền.",
    "**2. RNA:** Cấu trúc: học SGK. Dựa vào chức năng RNA được chia thành 3 loại chính:",
    "  + mRNA: Mang thông tin quy định trình tự amino acid của chuỗi polypeptide.",
    "  + tRNA: Vận chuyển amino acid đến ribosome.",
    "  + rRNA: Kết hợp với protein cấu thành nên ribosome.",
    "**BÀI 39: QUÁ TRÌNH TÁI BẢN VÀ PHIÊN MÃ TẠO RNA**",
    "**1. Quá trình tái bản DNA:** Diễn ra trong nhân tế bào, trước mỗi lần phân bào, có sự tham gia của nhiều loại enzyme.",
    "  + _Giai đoạn 1:_ Phân tử DNA tháo xoắn và tách thành hai mạch đơn.",
    "  + _Giai đoạn 2:_ Các nucleotide tự do trong môi trường tế bào liên kết với các nucleotide trên mỗi mạch khuôn theo nguyên tắc bổ sung (A liên kết với T, G liên kết với C).",
    "  + _Giai đoạn 3:_ Mỗi mạch khuôn kết hợp với mạch mới tổng hợp và xoắn trở lại, tạo thành 2 phân tử DNA con giống nhau và giống hệt DNA ban đầu (mỗi phân tử gồm 1 mạch cũ và 1 mạch mới).",
    "  + _Kết quả:_ Từ 1 DNA mẹ sau k lần tái bản tạo ra **2^k^ DNA con**; từ n DNA mẹ sau k lần tái bản tạo ra **n · 2^k^ DNA con**.",
    "  + _Ý nghĩa:_ Giúp truyền đạt thông tin di truyền cho các thế hệ tế bào con một cách chính xác.",
    "**2. Quá trình phiên mã:** Phiên mã là quá trình tổng hợp các phân tử RNA dựa trên mạch khuôn của gene (truyền đạt thông tin di truyền từ DNA sang RNA). Diễn ra chủ yếu trong nhân tế bào ở sinh vật nhân thực (hoặc vùng nhân ở sinh vật nhân sơ).",
    "  + _Giai đoạn 1:_ Enzyme RNA polymerase bám vào vị trí khởi đầu phiên mã trên DNA, cắt đứt liên kết hydrogen làm hai mạch đơn tách nhau ra.",
    "  + _Giai đoạn 2:_ RNA polymerase lắp ghép các nucleotide tự do trong môi trường nội bào theo NTBS (A–U, T–A, G–C, C–G) với mạch khuôn của DNA để tạo phân tử RNA mạch đơn theo chiều 5' → 3'. Phân tử RNA mới tách dần ra khỏi mạch kép, vùng nào trên gene vừa phiên mã xong thì 2 mạch đơn đóng xoắn ngay lại.",
    "  + _Giai đoạn 3:_ Khi enzyme di chuyển đến cuối gene gặp tín hiệu kết thúc thì quá trình phiên mã dừng lại, phân tử RNA được giải phóng gồm 1 mạch đơn có chiều 5' → 3'.",
    "**BÀI 40: DỊCH MÃ VÀ MỐI QUAN HỆ TỪ GENE ĐẾN TÍNH TRẠNG**",
    "**1. Mã di truyền:** Là trình tự nucleotide trên gene (DNA) quy định thành phần và trình tự amino acid trên phân tử protein qua mRNA. Đặc điểm: là mã bộ ba (codon), có 64 loại codon tạo từ 4 loại ribonucleotide (A, U, G, C).",
    "**2. Mã di truyền quy định thành phần hóa học và cấu trúc của protein:** Trình tự mã di truyền trên gene và bản phiên mã (mRNA) quy định trình tự amino acid trên chuỗi polypeptide, từ đó quy định cấu trúc của protein.",
    "**3. Quá trình dịch mã:** Là quá trình tổng hợp chuỗi polypeptide (protein) dựa trên trình tự nucleotide của mRNA. Vị trí diễn ra: ở **tế bào chất** _(tại ribosome)_, khi tế bào có nhu cầu về sản phẩm do gene quy định."
]

SINH_MCQ = [
    {
        "num": 1,
        "prompt": "Tên gọi đầy đủ của phân tử DNA là",
        "options": ["A. deoxyribonucleic acid.", "B. ribonucleic acid.", "C. nucleotide.", "D. nucleic acid."],
        "correct": "A",
        "solution": [
            "- DNA là viết tắt của **Deoxyribonucleic acid** (còn RNA là Ribonucleic acid). Chọn **A**."
        ]
    },
    {
        "num": 2,
        "prompt": "Loại nucleotide nào chỉ có trong phân tử RNA mà không có trong phân tử DNA?",
        "options": ["A. Adenine", "B. Guanine", "C. Uracil", "D. Thymine"],
        "correct": "C",
        "solution": [
            "- DNA có 4 loại đơn phân A, T, G, C; RNA có 4 loại đơn phân A, U, G, C. Do đó **Uracil (U)** chỉ có ở RNA mà không có ở DNA. Chọn **C**."
        ]
    },
    {
        "num": 3,
        "prompt": "Bốn loại đơn phân cấu tạo DNA có kí hiệu là",
        "options": ["A. A, U, G, C.", "B. A, T, G, C.", "C. A, D, R, T.", "D. U, R, D, C."],
        "correct": "B",
        "solution": [
            "- Bốn loại nucleotide cấu tạo nên phân tử DNA là Adenine (A), Thymine (T), Guanine (G), Cytosine (C) ⇒ **A, T, G, C**. Chọn **B**."
        ]
    },
    {
        "num": 4,
        "prompt": "Sự thay đổi một hoặc một số cặp nucleotide của cấu trúc gene gọi là",
        "options": ["A. phiên mã.", "B. đột biến gene.", "C. đột biến nhiễm sắc thể.", "D. tái bản DNA."],
        "correct": "B",
        "solution": [
            "- Những biến đổi trong cấu trúc của gene liên quan tới một hoặc một số cặp nucleotide gọi là **đột biến gene**. Chọn **B**."
        ]
    }
]

SINH_ESSAY_5 = {
    "num": 5,
    "prompt": "Một gene có trình tự các nucleotide như sau:\n   5'– ATGGCTAGCCGGAAATTG –3'\n   3'– TACCGATCGGCCTTTAAC –5'\nHãy xác định trình tự nucleotide của phân tử mRNA được sinh ra từ gene trên biết chiều phiên mã là chiều 3' → 5'.",
    "solution": [
        "- Trong quá trình phiên mã, enzyme RNA polymerase trượt dọc theo **mạch khuôn có chiều 3' → 5'** để tổng hợp phân tử mRNA theo chiều 5' → 3' theo nguyên tắc bổ sung: A~khuôn~ – U; T~khuôn~ – A; G~khuôn~ – C; C~khuôn~ – G.",
        "- Mạch khuôn (3' → 5'):  3'– T A C C G A T C G G C C T T T A A C –5'",
        "- Trình tự mRNA tạo thành: **5'– A U G G C U A G C C G G A A A U U G –3'** (viết gọn: **5'– AUGGCUAGCCGGAAAUUG –3'**)."
    ]
}

SINH_TF = [
    {
        "num": 6,
        "prompt": "Khi nói về khái niệm và đặc điểm của quá trình dịch mã, mỗi nhận định sau đây là Đúng hay Sai?",
        "items": [
            ("a) Dịch mã là quá trình tổng hợp chuỗi polipeptide dựa trên trình tự nucleotide của mRNA.", "Đúng"),
            ("b) Ở sinh vật nhân thực, quá trình dịch mã chỉ diễn ra trong nhân tế bào.", "Sai"),
            ("c) Ribosome trượt trên phân tử mRNA theo chiều 5' → 3'.", "Đúng"),
            ("d) Nhiều ribosome cùng trượt trên một phân tử mRNA (polysome) giúp tăng hiệu suất tổng hợp protein.", "Đúng")
        ],
        "badge": "a) Đúng  |  b) Sai  |  c) Đúng  |  d) Đúng",
        "solution": [
            "- **a) Đúng:** Đúng định nghĩa quá trình dịch mã.",
            "- **b) Sai:** Ở sinh vật nhân thực, quá trình dịch mã diễn ra ở **tế bào chất** (tại các ribosome), không phải trong nhân tế bào.",
            "- **c) Đúng:** Ribosome đọc các bộ ba mã sao (codon) trên mRNA theo chiều 5' → 3'.",
            "- **d) Đúng:** Sự hình thành polysome cho phép tổng hợp đồng thời nhiều chuỗi polypeptide cùng loại từ một phân tử mRNA, làm tăng hiệu suất tổng hợp protein."
        ]
    },
    {
        "num": 7,
        "prompt": "Xét các nhận định sau Đúng hay Sai về quá trình phiên mã:",
        "items": [
            ("a) Phiên mã là quá trình tổng hợp phân tử RNA dựa trên trình tự nucleotide của gene.", "Đúng"),
            ("b) Cả hai mạch đơn của phân tử DNA đều được dùng làm khuôn trong quá trình phiên mã.", "Sai"),
            ("c) Enzyme RNA polymerase tham gia xúc tác quá trình phiên mã.", "Đúng"),
            ("d) Trong quá trình phiên mã, nucleotide loại G của môi trường liên kết bổ sung với A trên mạch khuôn của DNA.", "Sai"),
            ("e) Phiên mã là quá trình tổng hợp trực tiếp chuỗi polypeptide.", "Sai")
        ],
        "badge": "a) Đúng  |  b) Sai  |  c) Đúng  |  d) Sai  |  e) Sai",
        "solution": [
            "- **a) Đúng:** Đúng khái niệm quá trình phiên mã.",
            "- **b) Sai:** Trong phiên mã, chỉ có **1 mạch đơn** (mạch khuôn chiều 3' → 5') của gene được dùng làm khuôn tổng hợp RNA.",
            "- **c) Đúng:** Enzyme RNA polymerase vừa tháo xoắn cục bộ DNA vừa xúc tác lắp ghép các ribonucleotide tự do.",
            "- **d) Sai:** Theo NTBS trong phiên mã, liên kết bổ sung với A trên mạch khuôn DNA là **U** (không phải G; G liên kết bổ sung với C).",
            "- **e) Sai:** Phiên mã tổng hợp phân tử **RNA**; quá trình tổng hợp trực tiếp chuỗi polypeptide là **dịch mã**."
        ]
    }
]


def generate_a4_docx(is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_title_block(doc, is_teacher=is_teacher)

    # ==========================================================================
    # PHÂN MÔN 1: HÓA HỌC
    # ==========================================================================
    add_para(doc, "**PHẦN A. KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)**",
             size=12, bold=True, color=COLOR_DOMAIN, space_before=6, space_after=2)
    for line in HOA_THEORY:
        add_para(doc, line, size=10.5, space_before=1, space_after=1.5)

    add_para(doc, "**II. BÀI TẬP MINH HỌA**", size=11, bold=True, color=COLOR_PRIMARY, space_before=4, space_after=2)
    add_para(doc, "**Phần 1: Trắc nghiệm khách quan nhiều lựa chọn.** _Chọn phương án trả lời đúng cho các câu sau:_",
             size=10.5, color=COLOR_SUBSEC, space_before=2, space_after=2)

    for q in HOA_MCQ:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    add_para(doc, "**Phần 2: Trắc nghiệm khách quan “Đúng – Sai”**",
             size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    add_question_prompt(doc, f"Câu {HOA_TF['num']}.", HOA_TF["prompt"])
    for stmt, ans in HOA_TF["items"]:
        render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
    if is_teacher:
        add_solution_block(doc, HOA_TF["solution"], answer_badge=HOA_TF["badge"])

    add_para(doc, "**Phần 3: Trắc nghiệm khách quan “Trả lời ngắn”**",
             size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in HOA_SHORT:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        if not is_teacher:
            add_para(doc, "**Trả lời:** ...........................................................................................................", size=10.5, space_before=1.5, space_after=3)
        else:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp số: {q['answer']}")

    add_para(doc, "**Phần 4: Tự luận**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in HOA_ESSAY:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        if not is_teacher:
            add_student_writing_lines(doc, num_lines=5)
        else:
            add_solution_block(doc, q["solution"])

    # ==========================================================================
    # PHÂN MÔN 2: VẬT LÍ
    # ==========================================================================
    add_para(doc, "**PHẦN B. KHTN – NĂNG LƯỢNG (VẬT LÍ)**",
             size=12, bold=True, color=COLOR_DOMAIN, space_before=8, space_after=2)
    for line in VL_THEORY:
        add_para(doc, line, size=10.5, space_before=1, space_after=1.5)

    add_para(doc, "**II. BÀI TẬP (THAM KHẢO)**", size=11, bold=True, color=COLOR_PRIMARY, space_before=4, space_after=2)
    add_para(doc, "**A. Câu trắc nghiệm nhiều lựa chọn.** _Chọn phương án trả lời đúng cho các câu sau:_",
             size=10.5, color=COLOR_SUBSEC, space_before=2, space_after=2)

    for q in VL_MCQ:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    add_para(doc, "**B. Câu trắc nghiệm đúng sai.** _Trong mỗi ý a), b), c), d) ở mỗi câu, chọn đúng hoặc sai._",
             size=10.5, color=COLOR_SUBSEC, space_before=5, space_after=2)
    add_question_prompt(doc, f"Câu {VL_TF['num']}.", VL_TF["prompt"])
    for stmt, ans in VL_TF["items"]:
        render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
    if is_teacher:
        add_solution_block(doc, VL_TF["solution"], answer_badge=VL_TF["badge"])

    add_para(doc, "**C. Câu trắc nghiệm trả lời ngắn**",
             size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in VL_SHORT:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        if not is_teacher:
            add_para(doc, "**Trả lời:** ...........................................................................................................", size=10.5, space_before=1.5, space_after=3)
        else:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp số: {q['answer']}")

    add_para(doc, "**D. Câu hỏi tự luận**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in VL_ESSAY:
        lines_p = q["prompt"].split("\n")
        add_question_prompt(doc, f"Câu {q['num']}.", lines_p[0])
        for subl in lines_p[1:]:
            add_para(doc, subl, size=10.5, left_indent=0.4, space_before=1, space_after=1)
        if not is_teacher:
            add_student_writing_lines(doc, num_lines=6)
        else:
            sol_img = os.path.join(IMG_DIR, q["sol_image"]) if "sol_image" in q else None
            add_solution_block(doc, q["solution"], image_path=sol_img, image_width_cm=q.get("sol_img_w", 11.5))

    # ==========================================================================
    # PHÂN MÔN 3: SINH HỌC
    # ==========================================================================
    add_para(doc, "**PHẦN C. KHTN – VẬT SỐNG (SINH HỌC)**",
             size=12, bold=True, color=COLOR_DOMAIN, space_before=8, space_after=2)
    for line in SINH_THEORY:
        indent = 0.5 if line.startswith("  +") else 0.0
        add_para(doc, line.strip(), size=10.0, left_indent=indent, space_before=1, space_after=1.2)

    add_para(doc, "**II. BÀI TẬP THAM KHẢO**", size=11, bold=True, color=COLOR_PRIMARY, space_before=5, space_after=2)
    for q in SINH_MCQ:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    # Câu 5 Sinh
    c5_lines = SINH_ESSAY_5["prompt"].split("\n")
    add_question_prompt(doc, "Câu 5.", c5_lines[0])
    for subl in c5_lines[1:]:
        indent = 0.6 if subl.startswith("   ") else 0.0
        add_para(doc, subl.strip(), size=10.5, left_indent=indent, space_before=1, space_after=1)
    if not is_teacher:
        add_student_writing_lines(doc, num_lines=3)
    else:
        add_solution_block(doc, SINH_ESSAY_5["solution"], answer_badge="5'– AUGGCUAGCCGGAAAUUG –3'")

    # Câu 6, 7 Sinh (Đúng - Sai)
    for q in SINH_TF:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        for stmt, ans in q["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=q["badge"])

    add_para(doc, "-------------------- **HẾT** --------------------", size=10.5, bold=True,
             space_before=10, space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)

    fname = "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_GiaoVien.docx" if is_teacher else "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_HocSinh.docx"
    fpath = os.path.join(OUTPUT_DIR, fname)
    doc.save(fpath)
    print(f"[OK] Created: {fpath}")
    return fpath


def generate_screen_16x9_docx():
    """Tạo file Word 16:9 DẠY TRÊN MÀN HÌNH (29,7 cm x 16,706 cm) dễ nhìn, đẹp."""
    doc = docx.Document()
    doc.styles['Normal'].paragraph_format.tab_stops.clear_all()

    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Cm(29.7)
    sec.page_height = Cm(16.706)
    sec.top_margin = Cm(1.0)
    sec.bottom_margin = Cm(1.0)
    sec.left_margin = Cm(1.3)
    sec.right_margin = Cm(1.3)
    sec.header_distance = Cm(0.4)
    sec.footer_distance = Cm(0.4)
    sec.start_type = WD_SECTION_START.NEW_PAGE
    usable_w = 27.1

    # Slide 1: Tiêu đề
    add_para(doc, "**TỔ KHOA HỌC TỰ NHIÊN – NĂM HỌC 2026 – 2027**", size=20, bold=True,
             space_before=24, space_after=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**HƯỚNG DẪN ÔN TẬP CUỐI HỌC KÌ I**", size=32, bold=True,
             color=COLOR_PRIMARY, space_before=4, space_after=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9**", size=26, bold=True,
             color=COLOR_SUBSEC, space_before=4, space_after=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "_Chất và sự biến đổi chất (Hóa học)  |  Năng lượng (Vật lí)  |  Vật sống (Sinh học)_",
             size=19, italic=True, space_before=4, space_after=26, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**", size=20, bold=True,
             color=COLOR_HF_RED, space_before=8, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, space_before=2, space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)

    # PHẦN A: HÓA HỌC (2 câu TN / slide)
    for i in range(0, len(HOA_MCQ), 2):
        doc.add_page_break()
        if i == 0:
            add_para(doc, "**A. HÓA HỌC – PHẦN 1: TRẮC NGHIỆM NHIỀU LỰA CHỌN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
        for q in HOA_MCQ[i:i+2]:
            add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=20, space_before=6, space_after=4, line_spacing=1.2)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=19, page_width_cm=usable_w)

    # Hóa: Câu 13 Đúng-Sai
    doc.add_page_break()
    add_para(doc, "**A. HÓA HỌC – PHẦN 2: TRẮC NGHIỆM ĐÚNG – SAI**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
    add_question_prompt(doc, "Câu 13.", HOA_TF["prompt"], size=21, space_before=4, space_after=8)
    for stmt, ans in HOA_TF["items"]:
        render_tf_statement(doc, stmt, ans, is_teacher=False, size=20, is_screen=True)

    # Hóa: Câu 14, 15 Trả lời ngắn (1 câu/slide)
    for idx, q in enumerate(HOA_SHORT):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**A. HÓA HỌC – PHẦN 3: TRẮC NGHIỆM TRẢ LỜI NGẮN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=23, space_before=6, space_after=14, line_spacing=1.25)
        add_para(doc, "**Trả lời:** ...............................................................", size=22, space_before=10, space_after=4)

    # Hóa: Câu 16, 17, 18 Tự luận (1 câu/slide)
    for idx, q in enumerate(HOA_ESSAY):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**A. HÓA HỌC – PHẦN 4: TỰ LUẬN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=23, space_before=6, space_after=10, line_spacing=1.25)

    # PHẦN B: VẬT LÍ (2 câu TN / slide)
    for i in range(0, len(VL_MCQ), 2):
        doc.add_page_break()
        if i == 0:
            add_para(doc, "**B. VẬT LÍ – A. TRẮC NGHIỆM NHIỀU LỰA CHỌN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        for q in VL_MCQ[i:i+2]:
            sz = 18.5 if q["num"] in (5, 6) else 20
            add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=sz, space_before=5, space_after=3, line_spacing=1.18)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=sz - 1, page_width_cm=usable_w)

    # Vật lí: Đúng-Sai
    doc.add_page_break()
    add_para(doc, "**B. VẬT LÍ – B. TRẮC NGHIỆM ĐÚNG – SAI**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
    add_question_prompt(doc, "Câu 1.", VL_TF["prompt"], size=20, space_before=4, space_after=6)
    for stmt, ans in VL_TF["items"]:
        render_tf_statement(doc, stmt, ans, is_teacher=False, size=18.5, is_screen=True)

    # Vật lí: Trả lời ngắn
    doc.add_page_break()
    add_para(doc, "**B. VẬT LÍ – C. TRẮC NGHIỆM TRẢ LỜI NGẮN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
    add_question_prompt(doc, "Câu 1.", VL_SHORT[0]["prompt"], size=24, space_before=8, space_after=16, line_spacing=1.25)
    add_para(doc, "**Trả lời:** ...............................................................", size=22, space_before=10, space_after=4)

    # Vật lí: Tự luận (1 câu/slide)
    for idx, q in enumerate(VL_ESSAY):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**B. VẬT LÍ – D. CÂU HỎI TỰ LUẬN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
        lines_p = q["prompt"].split("\n")
        add_question_prompt(doc, f"Câu {q['num']}.", lines_p[0], size=21, space_before=4, space_after=6, line_spacing=1.25)
        for subl in lines_p[1:]:
            add_para(doc, subl, size=21, left_indent=0.6, space_before=3, space_after=4, line_spacing=1.22)

    # PHẦN C: SINH HỌC (2 câu TN / slide)
    for i in range(0, len(SINH_MCQ), 2):
        doc.add_page_break()
        if i == 0:
            add_para(doc, "**C. SINH HỌC – BÀI TẬP THAM KHẢO**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
        for q in SINH_MCQ[i:i+2]:
            add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=21, space_before=8, space_after=4, line_spacing=1.2)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=20, page_width_cm=usable_w)

    # Sinh Câu 5
    doc.add_page_break()
    c5_lines = SINH_ESSAY_5["prompt"].split("\n")
    add_question_prompt(doc, "Câu 5 (Sinh học).", c5_lines[0], size=22, space_before=6, space_after=8)
    for subl in c5_lines[1:]:
        add_para(doc, subl.strip(), size=21, left_indent=(1.0 if subl.startswith("   ") else 0.0), space_before=4, space_after=6)

    # Sinh Câu 6, 7 (Đúng - Sai, 1 câu/slide)
    for q in SINH_TF:
        doc.add_page_break()
        add_question_prompt(doc, f"Câu {q['num']} (Sinh học).", q["prompt"], size=20, space_before=4, space_after=8)
        for stmt, ans in q["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=18.5, is_screen=True)

    # Slide cuối: Bảng đáp án tổng hợp
    doc.add_page_break()
    add_para(doc, "**BẢNG ĐÁP ÁN TỔNG HỢP – ÔN TẬP CUỐI KÌ I KHTN 9**", size=20, bold=True,
             color=COLOR_PRIMARY, space_before=2, space_after=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    summary = [
        "**• HÓA HỌC (TN 1–12):** 1–**B** | 2–**C** | 3–**C** | 4–**C** | 5–**B** | 6–**B** | 7–**C** | 8–**A** | 9–**B** | 10–**B** | 11–**B** | 12–**D**",
        "   – Câu 13 (Đ/S): **a) S – b) S – c) S – d) Đ**  |  Trả lời ngắn: Câu 14: **3**;  Câu 15: **4**.",
        "   – Tự luận: Câu 17: **12,395 lít CO~2~**;  Câu 18: **C~2~H~6~ (CH~3~–CH~3~)**.",
        "**• VẬT LÍ (TN 1–7):** 1–**C** | 2–**A** | 3–**C** | 4–**B** | 5–**C** | 6–**A** | 7–**A** (1,45)",
        "   – Câu 1 (Đ/S): **a) Đ – b) Đ – c) S – d) S**  |  Trả lời ngắn: **49°**.",
        "   – Tự luận: Câu 1b: **i ≥ 62,73°**;  Câu 2: **v ≈ 2,206×10^8^ m/s**, **D ≈ 11,79°**;  Câu 3 (TKPK): **OA' = 10 cm, A'B' = 4 cm**;  Câu 4 (TKHT): **OA' = 20 cm, A'B' = 10 cm**.",
        "**• SINH HỌC (TN 1–4):** 1–**A** | 2–**C** | 3–**B** | 4–**B**",
        "   – Câu 5 (mRNA): **5'– AUGGCUAGCCGGAAAUUG –3'**",
        "   – Câu 6 (Đ/S): **a) Đ – b) S – c) Đ – d) Đ**  |  Câu 7 (Đ/S): **a) Đ – b) S – c) Đ – d) S – e) S**."
    ]
    for line in summary:
        add_para(doc, line, size=16.5, space_before=3, space_after=3, line_spacing=1.18)

    fpath = os.path.join(OUTPUT_DIR, "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_DayTrenManHinh_16x9.docx")
    doc.save(fpath)
    print(f"[OK] Created: {fpath}")
    return fpath


if __name__ == '__main__':
    generate_a4_docx(is_teacher=False)
    generate_a4_docx(is_teacher=True)
    generate_screen_16x9_docx()
