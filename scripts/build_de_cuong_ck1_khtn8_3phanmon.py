# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ HƯỚNG DẪN ÔN TẬP CUỐI HỌC KÌ 1 – NĂM HỌC 2026 – 2027
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8 (ĐỦ PHẦN MỞ ĐẦU & 3 PHÂN MÔN)
- Phần Mở đầu: Bài 1 – Dụng cụ, hóa chất, thiết bị phòng thí nghiệm
- Phân môn KHTN 1: Chất và sự biến đổi chất (Hóa học)
- Phân môn KHTN 2: Năng lượng (Vật lí)
- Phân môn KHTN 3: Vật sống (Sinh học)

Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803)
TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) TRONG NỘI DUNG CÂU HỎI / ĐÁP ÁN / LỜI GIẢI.

Xuất 3 file Word (.docx):
1. Bản Học sinh (A4):     San_Pham/Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_HocSinh.docx
2. Bản Giáo viên (A4):    San_Pham/Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_GiaoVien.docx
3. Bản Dạy màn hình 16:9: San_Pham/Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_DayTrenManHinh_16x9.docx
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

IMG_DIR = r'c:\Antigravity_Thanh\San_Pham\images_khtn8_ontap_ck1'
OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô cho tên phân môn
COLOR_SUBSEC = RGBColor(21, 101, 192)  # Xanh lam đậm cho tiêu mục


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


def add_centered_image(doc, img_path, width_cm=8.0, space_before=3, space_after=4):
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
        p.paragraph_format.tab_stops.add_tab_stop(Cm(26.5), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t[      ]")


def add_solution_block(doc, lines, answer_badge=None):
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


def build_title_block(doc, is_teacher=False):
    headers_data = [
        ("TỔ KHOA HỌC TỰ NHIÊN", "HƯỚNG DẪN ÔN TẬP CUỐI HỌC KÌ 1", 10.5, True, 11.5, True),
        ("NĂM HỌC 2026 – 2027", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8", 10.0, True, 11.0, True),
        ("(Đề cương gồm Phần Mở đầu & 3 phân môn)", "Chất và sự biến đổi chất  |  Năng lượng  |  Vật sống", 9.5, False, 10.0, False),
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
    add_para(doc, "_(Cho biết nguyên tử khối: H = 1; C = 12; N = 14; O = 16; Na = 23; S = 32; Cl = 35,5; Fe = 56; Cu = 64; Zn = 65; Ba = 137. Thể tích 1 mol khí ở đkc (25 °C, 1 bar) là 24,79 lít)._",
             size=9.5, italic=True, space_before=0, space_after=4)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


# ==============================================================================
# 0. PHẦN MỞ ĐẦU (BÀI 1)
# ==============================================================================
MODAU_MCQ = [
    {
        "num": 1,
        "prompt": "Kí hiệu cảnh báo nào sau đây dùng để chỉ các chất ăn mòn?",
        "image": "cau1_canh_bao_ABCD.png",
        "img_w": 15.0,
        "options": [],
        "correct": "A",
        "solution": [
            "- **Hình A** (ống nghiệm đổ chất lỏng làm ăn mòn bề mặt và bàn tay): kí hiệu cảnh báo **chất ăn mòn**.",
            "- Hình B (đầu lâu xương chéo): chất độc cấp tính; Hình C: nguy hại sức khỏe; Hình D: độc với môi trường thủy sinh. Chọn **A**."
        ]
    },
    {
        "num": 2,
        "prompt": "Một thí nghiệm cần bộ nguồn điện có hiệu điện thế là 6 V thì có thể sử dụng bao nhiêu pin 2 V?",
        "options": ["A. 2.", "B. 3.", "C. 4.", "D. 1."],
        "correct": "B",
        "solution": [
            "- Để tạo bộ nguồn 6 V từ các pin 2 V mắc nối tiếp, số pin cần dùng là: 6 / 2 = **3 pin**. Chọn **B**."
        ]
    },
    {
        "num": 3,
        "prompt": "Ampe kế dùng để làm gì?",
        "options": ["A. Đo hiệu điện thế.", "B. Đo cường độ dòng điện.", "C. Đo chiều dòng điện.", "D. Kiểm tra có điện hay không."],
        "correct": "B",
        "solution": [
            "- **Ampe kế** là thiết bị điện dùng để **đo cường độ dòng điện** (đơn vị A hoặc mA). Chọn **B**."
        ]
    },
    {
        "num": 4,
        "prompt": "Khi đun nóng hóa chất trong ống nghiệm cần kẹp ống nghiệm bằng kẹp ở khoảng bao nhiêu so với ống nghiệm tính từ miệng ống?",
        "options": ["A. 1/2.", "B. 1/4.", "C. 1/6.", "D. 1/3."],
        "correct": "D",
        "solution": [
            "- Quy tắc an toàn khi đun nóng ống nghiệm: kẹp gỗ phải kẹp ở vị trí khoảng **1/3 chiều dài ống nghiệm tính từ miệng ống** xuống để tránh nóng tay, tránh cháy kẹp và giữ ống chắc chắn. Chọn **D**."
        ]
    },
    {
        "num": 5,
        "prompt": "Joulemeter là gì?",
        "options": [
            "A. Thiết bị đo dòng điện, điện áp, công suất và năng lượng điện cung cấp cho mạch điện.",
            "B. Thiết bị đo điện áp.",
            "C. Thiết bị đo dòng điện.",
            "D. Thiết bị đo công suất và năng lượng điện cung cấp cho mạch điện."
        ],
        "correct": "A",
        "solution": [
            "- Theo SGK KHTN 8 (Bài 1), **Joulemeter** là thiết bị dùng để đo dòng điện, điện áp, công suất và năng lượng điện cung cấp cho mạch điện. Chọn **A**."
        ]
    },
    {
        "num": 6,
        "prompt": "Dụng cụ sau đây có tên gọi là gì?",
        "image": "cau6_coc_thuy_tinh.png",
        "img_w": 2.6,
        "options": ["A. Cốc thủy tinh.", "B. Bình nón.", "C. Đèn cồn.", "D. Ống đong."],
        "correct": "A",
        "solution": [
            "- Dụng cụ hình trụ miệng rộng có mỏ rót và vạch chia thể tích là **cốc thủy tinh** (cốc đốt / beaker). Chọn **A**."
        ]
    }
]

# ==============================================================================
# 1. PHÂN MÔN KHTN 1 (CHẤT VÀ SỰ BIẾN ĐỔI CHẤT – HÓA HỌC)
# ==============================================================================
HOA_THEORY = [
    "**I. KIẾN THỨC:** Chương I. Phản ứng hóa học – các bài 2, 3, 4, 5 / SGK.",
    "**1. Nắm được:**",
    "  + Các công thức chuyển đổi giữa số mol và khối lượng chất (n = m / M), giữa số mol và thể tích chất khí ở điều kiện chuẩn 25 °C, 1 bar (V = 24,79 · n); tỉ khối của chất khí: khí A đối với khí B (d~A/B~ = M~A~ / M~B~), khí A đối với không khí (d~A/kk~ = M~A~ / 29); độ tan của một chất trong nước (S); nồng độ phần trăm (C%) và nồng độ mol (C~M~) của dung dịch.",
    "  + Lí thuyết về phản ứng hóa học, định luật bảo toàn khối lượng và phương pháp giải toán áp dụng định luật; nắm vững các bước lập phương trình hóa học và ý nghĩa của phương trình hóa học.",
    "**2. Các dạng bài tập:** Tính khối lượng chất, thể tích khí ở đkc (25 °C, 1 bar), tỉ khối, độ tan; tính C%, C~M~ của dung dịch; giải toán theo ĐLBTKL; pha chế dung dịch theo nồng độ cho trước."
]

HOA_MCQ = [
    {
        "num": 1,
        "prompt": "Cho 50 gam NaOH khan vào 350 gam dung dịch NaOH 20% thu được dung dịch NaOH có nồng độ x%. Giá trị x là:",
        "options": ["A. 10", "B. 20", "C. 30", "D. 40"],
        "correct": "C",
        "solution": [
            "- Khối lượng NaOH ban đầu trong 350 g dd 20%: m~1~ = 350 × 20% = 70 (gam).",
            "- Tổng khối lượng chất tan NaOH sau khi hòa tan thêm 50 g: m~ct~ = 70 + 50 = 120 (gam).",
            "- Khối lượng dung dịch mới: m~dd~ = 350 + 50 = 400 (gam).",
            "- Nồng độ phần trăm mới: C% = (120 / 400) × 100% = **30%** ⇒ x = 30. Chọn **C**."
        ]
    },
    {
        "num": 2,
        "prompt": "Trộn 250 mL dung dịch Ba(OH)~2~ 2 M với 90 mL dung dịch Ba(OH)~2~ 5 M. Tính C~M~ của dung dịch thu được.",
        "options": ["A. 2,09 M", "B. 2,79 M", "C. 3,01 M", "D. 3,12 M"],
        "correct": "B",
        "solution": [
            "- Đổi thể tích: V~1~ = 250 mL = 0,25 L; V~2~ = 90 mL = 0,09 L.",
            "- Tổng số mol Ba(OH)~2~: n = 0,25 × 2 + 0,09 × 5 = 0,50 + 0,45 = 0,95 (mol).",
            "- Tổng thể tích dung dịch sau trộn: V = 0,25 + 0,09 = 0,34 (L).",
            "- Nồng độ mol dung dịch thu được: C~M~ = 0,95 / 0,34 ≈ **2,79 M**. Chọn **B**."
        ]
    },
    {
        "num": 3,
        "prompt": "Biết tỉ khối của khí A so với khí oxygen là 0,5. Khối lượng mol của khí A là",
        "options": ["A. 14", "B. 26", "C. 16", "D. 8"],
        "correct": "C",
        "solution": [
            "- Ta có: d~A/O2~ = M~A~ / M~O2~ = 0,5  ⇒  M~A~ = 0,5 × 32 = **16 (g/mol)**. Chọn **C**."
        ]
    },
    {
        "num": 4,
        "prompt": "Định luật bảo toàn khối lượng do những nhà khoa học nào tìm ra?",
        "options": [
            "A. Lomonosov và Mendeleev",
            "B. Mendeleev và Lavoisier",
            "C. Pasteur và Mendeleev",
            "D. Lomonosov và Lavoisier"
        ],
        "correct": "D",
        "solution": [
            "- Định luật bảo toàn khối lượng do hai nhà khoa học **M. V. Lomonosov** (Nga) và **A. Lavoisier** (Pháp) độc lập phát hiện ra. Chọn **D**."
        ]
    },
    {
        "num": 5,
        "prompt": "Cho sơ đồ phản ứng hóa học dạng chữ:\n   Acetic acid + Sodium hydrogencarbonate  →  Sodium acetate + Carbon dioxide (khí) + Nước\nÁp dụng định luật bảo toàn khối lượng cho sơ đồ trên:",
        "options": [
            "A. m~Acetic acid~ + m~Sodium hydrogencarbonate~ = m~Sodium acetate~ − m~Carbon dioxide~ − m~Nước~",
            "B. m~Acetic acid~ + m~Sodium hydrogencarbonate~ = m~Sodium acetate~ − m~Carbon dioxide~ + m~Nước~",
            "C. m~Acetic acid~ + m~Sodium hydrogencarbonate~ = m~Sodium acetate~ + m~Carbon dioxide~ − m~Nước~",
            "D. m~Acetic acid~ + m~Sodium hydrogencarbonate~ = m~Sodium acetate~ + m~Carbon dioxide~ + m~Nước~"
        ],
        "correct": "D",
        "solution": [
            "- Theo ĐLBTKL, tổng khối lượng các chất tham gia phản ứng bằng tổng khối lượng các chất sản phẩm: **m~Acetic acid~ + m~Sodium hydrogencarbonate~ = m~Sodium acetate~ + m~Carbon dioxide~ + m~Nước~**. Chọn **D**."
        ]
    },
    {
        "num": 6,
        "prompt": "Cho biết tỉ lệ giữa các chất tham gia phản ứng trong phương trình sau: Ba(OH)~2~ + CuSO~4~  →  Cu(OH)~2~ + BaSO~4~",
        "options": ["A. 1 : 1", "B. 1 : 2", "C. 2 : 1", "D. 2 : 3"],
        "correct": "A",
        "solution": [
            "- Phương trình đã tự cân bằng với hệ số các chất tham gia Ba(OH)~2~ : CuSO~4~ là **1 : 1**. Chọn **A**."
        ]
    }
]

HOA_TF = [
    {
        "num": 7,
        "prompt": "Nếu cho 15 gam muối A vào cốc chứa 150 gam nước ở 20 °C dùng đũa khuấy đều cho đến khi muối A tan hết và thu được dung dịch bão hòa. Cho các phát biểu sau, phát biểu nào đúng, phát biểu nào sai:",
        "items": [
            ("a) Khối lượng nước muối thu được trong cốc là 200 gam.", "Sai"),
            ("b) Độ tan của muối A ở 20 °C là 10 gam.", "Đúng"),
            ("c) Nồng độ phần trăm của dung dịch muối A bão hòa là 14%.", "Sai"),
            ("d) Khối lượng muối A cần cho vào 120 gam nước ở 20 °C để đạt dung dịch bão hòa là 12 gam.", "Đúng")
        ],
        "badge": "a) Sai  |  b) Đúng  |  c) Sai  |  d) Đúng",
        "solution": [
            "- **a) Sai:** Khối lượng dung dịch nước muối thu được là m~dd~ = 15 + 150 = **165 gam** (không phải 200 gam).",
            "- **b) Đúng:** Độ tan của muối A ở 20 °C: S = (m~ct~ / m~nước~) × 100 = (15 / 150) × 100 = **10 g / 100 g nước**.",
            "- **c) Sai:** Nồng độ phần trăm dd bão hòa: C% = (15 / 165) × 100% ≈ **9,09%** (không phải 14%).",
            "- **d) Đúng:** Với S = 10 g / 100 g nước, khối lượng muối A tan tối đa trong 120 g nước ở 20 °C là: m~A~ = (120 × 10) / 100 = **12 gam**."
        ]
    },
    {
        "num": 8,
        "prompt": "Cốc (1) chứa dung dịch sulfuric acid loãng, cốc (2) chứa một viên zinc (kẽm). Cân cả hai cốc trên thu được khối lượng là a gam. Đổ cốc (1) vào cốc (2), zinc tác dụng với sulfuric acid loãng tạo thành zinc sulfate và khí hydrogen. Đổ hết dung dịch trong cốc (1) vào cốc (2), sau một thời gian đem cân cả hai cốc thì thu được khối lượng là b gam. Cho các phát biểu sau, phát biểu nào đúng, phát biểu nào sai:",
        "items": [
            ("a) Phương trình dạng chữ: Sulfuric acid + Zinc  →  Zinc sulfate + Hydrogen.", "Đúng"),
            ("b) Mối liên hệ giữa a và b là a = b.", "Sai"),
            ("c) Phương trình bảo toàn khối lượng: m~sulfuric acid~ + m~zinc~ = m~zinc sulfate~ + m~hydrogen~.", "Đúng"),
            ("d) Ta so sánh được giá trị của a nhỏ hơn giá trị của b.", "Sai")
        ],
        "badge": "a) Đúng  |  b) Sai  |  c) Đúng  |  d) Sai",
        "solution": [
            "- **a) Đúng:** Phản ứng giữa kẽm và dung dịch sulfuric acid loãng tạo muối zinc sulfate và khí hydrogen.",
            "- **b) Sai:** Do thí nghiệm tiến hành trong cốc hở, khí hydrogen sinh ra bay thoát ra ngoài không khí nên khối lượng đo được sau phản ứng giảm đi: **b = a − m~H2~ < a**.",
            "- **c) Đúng:** Tổng khối lượng các chất tham gia luôn bằng tổng khối lượng các chất sản phẩm (kể cả khí H~2~ sinh ra).",
            "- **d) Sai:** Vì b = a − m~H2~ nên **a lớn hơn b** (không phải a nhỏ hơn b)."
        ]
    }
]

HOA_SHORT = [
    {
        "num": 9,
        "prompt": "Cho phản ứng hóa học giữa BaCl~2~ và Na~2~SO~4~, kết thúc phản ứng tạo ra BaSO~4~ và NaCl. Biết khối lượng của BaCl~2~ và Na~2~SO~4~ đã tham gia phản ứng lần lượt là 20,8 gam và 14,2 gam; khối lượng BaSO~4~ tạo thành là 23,3 gam. Khối lượng NaCl tạo thành là ............ gam.",
        "answer": "11,7 gam",
        "solution": [
            "- Áp dụng ĐLBTKL: m~BaCl2~ + m~Na2SO4~ = m~BaSO4~ + m~NaCl~",
            "  ⇒ m~NaCl~ = 20,8 + 14,2 − 23,3 = **11,7 (gam)**."
        ]
    }
]

HOA_ESSAY = [
    {
        "num": 10,
        "prompt": "Mô tả thí nghiệm kiểm chứng định luật bảo toàn khối lượng:\n  + Nêu hóa chất, dụng cụ cần thiết, các bước tiến hành.\n  + Nêu hiện tượng, kết quả thí nghiệm và rút ra kết luận về định luật bảo toàn khối lượng.",
        "solution": [
            "- **Hóa chất & dụng cụ:** Dung dịch BaCl~2~ (không màu), dung dịch Na~2~SO~4~ (không màu) _(hoặc dd CuSO~4~ và dd NaOH)_; 2 cốc thủy tinh (100 mL), cân điện tử.",
            "- **Các bước tiến hành:**",
            "  1) Rót khoảng 20 mL dd BaCl~2~ vào cốc (1) và 20 mL dd Na~2~SO~4~ vào cốc (2). Đặt cả 2 cốc lên đĩa cân điện tử, ghi giá trị tổng khối lượng m~1~.",
            "  2) Đổ từ từ cốc (1) vào cốc (2) rồi đặt lại cả 2 cốc lên đĩa cân, lắc nhẹ cho phản ứng xảy ra hoàn toàn. Đọc tổng khối lượng m~2~ trên cân.",
            "- **Hiện tượng & kết quả:** Xuất hiện chất rắn màu trắng không tan (kết tủa BaSO~4~) trong cốc (2). Số chỉ trên cân trước và sau phản ứng hoàn toàn bằng nhau (**m~1~ = m~2~**).",
            "- **Kết luận (Định luật bảo toàn khối lượng):** Trong một phản ứng hóa học, tổng khối lượng của các chất sản phẩm bằng tổng khối lượng của các chất tham gia phản ứng."
        ]
    },
    {
        "num": 11,
        "prompt": "Tỉ khối của khí X đối với khí hydrogen bằng 16. Khí X có khối lượng mol là bao nhiêu g/mol?",
        "solution": [
            "- Ta có: d~X/H2~ = M~X~ / M~H2~ = 16  ⇒  M~X~ = 16 × 2 = **32 (g/mol)** _(khí X là O~2~)_."
        ]
    },
    {
        "num": 12,
        "prompt": "Cho dãy các chất khí sau đây: H~2~S, N~2~, H~2~S, H~2~, CO~2~. Hỏi có bao nhiêu chất nhẹ hơn không khí?",
        "solution": [
            "- Khối lượng mol trung bình của không khí là M~kk~ = 29 g/mol. Khí nhẹ hơn không khí khi M < 29 g/mol.",
            "- Tính khối lượng mol từng khí: M~H2S~ = 34 (> 29); **M~N2~ = 28 (< 29)**; **M~H2~ = 2 (< 29)**; M~CO2~ = 44 (> 29).",
            "⇒ Có **2 chất khí** nhẹ hơn không khí là **N~2~** và **H~2~**."
        ]
    },
    {
        "num": 13,
        "prompt": "a/ Viết công thức tính C%. Vận dụng: Tính khối lượng CuSO~4~ có trong 30 g dung dịch nồng độ 3%.\nb/ Viết công thức tính C~M~. Vận dụng: Tính khối lượng NaOH có trong 300 mL dung dịch nồng độ 0,15 M.",
        "solution": [
            "**a/ Nồng độ phần trăm:** Công thức **C% = (m~ct~ / m~dd~) × 100%**.",
            "- Vận dụng: m~CuSO4~ = (m~dd~ × C%) / 100% = (30 × 3) / 100 = **0,9 (gam)**.",
            "**b/ Nồng độ mol:** Công thức **C~M~ = n / V** _(trong đó n là số mol chất tan, V là thể tích dung dịch tính bằng lít)_.",
            "- Vận dụng: Đổi V = 300 mL = 0,3 L ⇒ n~NaOH~ = C~M~ × V = 0,15 × 0,3 = 0,045 (mol) ⇒ m~NaOH~ = 0,045 × 40 = **1,8 (gam)**."
        ]
    },
    {
        "num": 14,
        "prompt": "Hãy cho biết trong 6,022 × 10^23^ phân tử SO~2~:\n  a/ Có bao nhiêu mol phân tử SO~2~?\n  b/ Có bao nhiêu gam phân tử SO~2~?\n  c/ Có bao nhiêu lít phân tử SO~2~ ở đkc (ở 25 °C và 1 bar)?",
        "solution": [
            "- a/ Số mol phân tử SO~2~: n~SO2~ = (6,022 × 10^23^) / (6,022 × 10^23^) = **1 (mol)**.",
            "- b/ Khối lượng mol M~SO2~ = 32 + 16 × 2 = 64 g/mol ⇒ Khối lượng SO~2~: m~SO2~ = 1 × 64 = **64 (gam)**.",
            "- c/ Thể tích khí SO~2~ ở đkc (25 °C, 1 bar): V~SO2~ = 1 × 24,79 = **24,79 (lít)**."
        ]
    },
    {
        "num": 15,
        "prompt": "Trình bày cách pha chế 350 mL dung dịch Na~2~CO~3~ 0,2 M với các dụng cụ và hóa chất có sẵn.",
        "solution": [
            "- **Bước 1 (Tính toán):** Đổi V = 350 mL = 0,35 L. Số mol chất tan: n~Na2CO3~ = 0,2 × 0,35 = 0,07 (mol). Khối lượng Na~2~CO~3~ khan cần dùng: m = 0,07 × 106 = **7,42 (gam)**.",
            "- **Bước 2 (Pha chế):** Cân lấy **7,42 gam** Na~2~CO~3~ khan cho vào cốc thủy tinh chia độ (loại 500 mL). Thêm khoảng 200 mL nước cất, dùng đũa thủy tinh khuấy đều cho muối tan hoàn toàn. Tiếp tục đổ thêm nước cất cho đến đúng vạch **350 mL**, khuấy đều, ta thu được 350 mL dung dịch Na~2~CO~3~ 0,2 M."
        ]
    },
    {
        "num": 16,
        "prompt": "Cân bằng các phương trình hóa học sau:\n  1) Fe(OH)~3~  -->  Fe~2~O~3~ + H~2~O\n  2) FeS + O~2~  -->  Fe~2~O~3~ + SO~2~\n  3) C~2~H~5~OH + O~2~  -->  CO~2~ + H~2~O\n  4) C~2~H~2~ + O~2~  -->  CO~2~ + H~2~O\n  5) Al(OH)~3~ + HCl  -->  AlCl~3~ + H~2~O\n  6) NaOH + H~2~SO~4~  -->  Na~2~SO~4~ + H~2~O",
        "solution": [
            "1) **2**Fe(OH)~3~  _(t°)_→  Fe~2~O~3~ + **3**H~2~O",
            "2) **4**FeS + **7**O~2~  _(t°)_→  **2**Fe~2~O~3~ + **4**SO~2~",
            "3) C~2~H~5~OH + **3**O~2~  _(t°)_→  **2**CO~2~ + **3**H~2~O",
            "4) **2**C~2~H~2~ + **5**O~2~  _(t°)_→  **4**CO~2~ + **2**H~2~O",
            "5) Al(OH)~3~ + **3**HCl  →  AlCl~3~ + **3**H~2~O",
            "6) **2**NaOH + H~2~SO~4~  →  Na~2~SO~4~ + **2**H~2~O"
        ]
    }
]

# ==============================================================================
# 2. PHÂN MÔN KHTN 2 (NĂNG LƯỢNG – VẬT LÍ)
# ==============================================================================
VL_THEORY = [
    "**A. KIẾN THỨC CẦN NHỚ:**",
    "**Chương III: Khối lượng riêng và áp suất** _(Nội dung ôn tập gồm cả nội dung giữa kì 1 từ bài: Khối lượng riêng)_.",
    "**1. Áp suất chất lỏng, áp suất khí quyển:**",
    "  + Chất lỏng gây ra áp suất theo mọi phương lên các vật ở trong lòng nó. Vật ở càng sâu trong lòng chất lỏng thì chịu tác dụng của áp suất chất lỏng càng lớn.",
    "  + Áp suất tác dụng vào chất lỏng được chất lỏng truyền đi nguyên vẹn theo mọi hướng.",
    "  + Áp suất do lớp không khí bao quanh Trái Đất tác dụng lên mọi vật trên Trái Đất theo mọi phương gọi là áp suất khí quyển. Giải thích sự tạo thành tiếng động trong tai khi thay đổi áp suất đột ngột, nêu ứng dụng của áp suất không khí.",
    "**2. Lực đẩy Archimedes:** Một vật đặt trong chất lỏng chịu tác dụng một lực đẩy hướng thẳng đứng từ dưới lên trên gọi là lực đẩy Archimedes. Độ lớn: **F~A~ = d · V** _(d: trọng lượng riêng chất lỏng (N/m^3^); V: thể tích phần chất lỏng bị vật chiếm chỗ (m^3^))_. Vật chìm xuống khi F~A~ < P (d~l~ < d~v~); nổi lên khi F~A~ > P (d~l~ > d~v~).",
    "**Chương IV: Tác dụng làm quay của lực – Moment lực:** Khi lực tác dụng vào vật có giá không song song và không cắt trục quay thì có thể làm quay vật. Tác dụng làm quay được đặc trưng bằng moment lực: lực càng lớn, giá của lực càng xa trục quay thì moment lực càng lớn, tác dụng làm quay càng lớn."
]

VL_MCQ = [
    {
        "num": 1,
        "prompt": "Một vật rắn được làm từ kim loại có khối lượng m = 540 g và thể tích V = 200 cm^3^. Khối lượng riêng của kim loại làm nên vật là:",
        "options": ["A. 2,7 g/cm^3^", "B. 0,37 g/cm^3^", "C. 108 g/cm^3^", "D. 740 g/cm^3^"],
        "correct": "A",
        "solution": [
            "- Khối lượng riêng: D = m / V = 540 / 200 = **2,7 g/cm^3^** _(nhôm)_. Chọn **A**."
        ]
    },
    {
        "num": 2,
        "prompt": "Một vật càng ở sâu trong lòng chất lỏng thì:",
        "options": [
            "A. Áp suất chất lỏng tác dụng lên vật càng nhỏ",
            "B. Áp suất chất lỏng không thay đổi",
            "C. Áp suất chất lỏng tác dụng lên vật càng lớn",
            "D. Không chịu áp suất chất lỏng"
        ],
        "correct": "C",
        "solution": [
            "- Vật càng ở sâu trong lòng chất lỏng thì cột chất lỏng phía trên càng cao nên **áp suất chất lỏng tác dụng lên vật càng lớn**. Chọn **C**."
        ]
    },
    {
        "num": 3,
        "prompt": "Phát biểu nào sau đây đúng khi nói về sự truyền áp suất trong chất lỏng?",
        "options": [
            "A. Áp suất chỉ truyền theo phương thẳng đứng",
            "B. Áp suất truyền nguyên vẹn theo mọi hướng",
            "C. Áp suất truyền giảm dần theo chiều sâu",
            "D. Áp suất chỉ truyền theo một hướng xác định"
        ],
        "correct": "B",
        "solution": [
            "- Theo nguyên lí Pascal: Áp suất tác dụng vào chất lỏng được chất lỏng **truyền đi nguyên vẹn theo mọi hướng**. Chọn **B**."
        ]
    },
    {
        "num": 4,
        "prompt": "Áp suất khí quyển là áp suất do:",
        "options": [
            "A. Nước trong khí quyển gây ra",
            "B. Không khí bao quanh Trái Đất tác dụng lên mọi vật",
            "C. Trái Đất tác dụng lên không khí",
            "D. Gió tạo ra"
        ],
        "correct": "B",
        "solution": [
            "- Áp suất khí quyển là áp suất do lớp **không khí bao quanh Trái Đất tác dụng lên mọi vật** trên Trái Đất theo mọi phương. Chọn **B**."
        ]
    },
    {
        "num": 5,
        "prompt": "Khi đi máy bay, lúc máy bay cất cánh hoặc hạ cánh ta thường thấy ù tai vì:",
        "options": [
            "A. Tai bị nhiễm lạnh",
            "B. Do tiếng động của động cơ",
            "C. Áp suất không khí thay đổi đột ngột",
            "D. Do rung lắc của máy bay"
        ],
        "correct": "C",
        "solution": [
            "- Khi máy bay cất cánh hoặc hạ cánh nhanh, độ cao thay đổi đột ngột làm **áp suất không khí thay đổi đột ngột**, gây chênh lệch áp suất hai bên màng nhĩ khiến ta bị ù tai. Chọn **C**."
        ]
    },
    {
        "num": 6,
        "prompt": "Một vật ở trong lòng chất lỏng chịu tác dụng của những lực nào?",
        "options": [
            "A. Lực đẩy Archimedes",
            "B. Lực đẩy Archimedes và lực ma sát",
            "C. Trọng lực",
            "D. Trọng lực và lực đẩy Archimedes"
        ],
        "correct": "D",
        "solution": [
            "- Mọi vật đặt trong lòng chất lỏng đều chịu đồng thời tác dụng của **trọng lực** (hướng xuống) và **lực đẩy Archimedes** (hướng thẳng đứng từ dưới lên). Chọn **D**."
        ]
    },
    {
        "num": 7,
        "prompt": "Công thức tính lực đẩy Archimedes là:",
        "options": ["A. F~A~ = D · V", "B. F~A~ = P~vật~", "C. F~A~ = d · V", "D. F~A~ = d · h"],
        "correct": "C",
        "solution": [
            "- Độ lớn lực đẩy Archimedes: **F~A~ = d · V**, trong đó d là trọng lượng riêng của chất lỏng (N/m^3^), V là thể tích phần chất lỏng bị vật chiếm chỗ (m^3^). Chọn **C**."
        ]
    },
    {
        "num": 8,
        "prompt": "Lực đẩy Archimedes có hướng:",
        "options": [
            "A. Nằm ngang, từ trái sang phải",
            "B. Thẳng đứng, chiều từ trên xuống",
            "C. Thẳng đứng, chiều từ dưới lên",
            "D. Nằm ngang, từ phải sang trái"
        ],
        "correct": "C",
        "solution": [
            "- Lực đẩy Archimedes luôn có phương **thẳng đứng, chiều từ dưới lên trên**. Chọn **C**."
        ]
    },
    {
        "num": 9,
        "prompt": "Moment lực đặc trưng cho:",
        "options": [
            "A. Tác dụng làm biến dạng của lực",
            "B. Tác dụng làm chuyển động thẳng của lực",
            "C. Tác dụng làm quay của lực",
            "D. Trọng lượng của vật"
        ],
        "correct": "C",
        "solution": [
            "- Moment lực là đại lượng vật lí đặc trưng cho **tác dụng làm quay của lực** quanh một điểm hoặc một trục cố định. Chọn **C**."
        ]
    },
    {
        "num": 10,
        "prompt": "Trong các trường hợp sau, trường hợp nào tạo ra moment lực lớn nhất đối với cùng một trục quay?",
        "options": [
            "A. Lực nhỏ, tác dụng gần trục quay",
            "B. Lực lớn, tác dụng gần trục quay",
            "C. Lực nhỏ, tác dụng xa trục quay",
            "D. Lực lớn, tác dụng xa trục quay"
        ],
        "correct": "D",
        "solution": [
            "- Lực càng lớn và giá của lực càng xa trục quay thì moment lực càng lớn ⇒ **Lực lớn, tác dụng xa trục quay**. Chọn **D**."
        ]
    }
]

VL_SHORT = [
    {
        "num": 11,
        "prompt": "Một bình kín chứa đầy chất lỏng được gắn hai pít-tông. Khi tác dụng một lực lên pít-tông nhỏ gây ra một độ tăng áp suất là 500 Pa. Theo nguyên lí Pascal, độ tăng áp suất truyền tới pít-tông lớn bằng bao nhiêu Pa?",
        "answer": "500 Pa",
        "solution": [
            "- Theo nguyên lí Pascal, độ tăng áp suất tác dụng vào chất lỏng trong bình kín được truyền đi **nguyên vẹn** theo mọi hướng đến mọi điểm trong chất lỏng ⇒ độ tăng áp suất truyền tới pít-tông lớn cũng bằng **500 Pa**."
        ]
    },
    {
        "num": 12,
        "prompt": "Cho các phát biểu sau:\n  (1) Áp suất tác dụng vào chất lỏng được truyền đi nguyên vẹn theo mọi hướng.\n  (2) Áp suất chất lỏng chỉ tác dụng lên đáy bình chứa.\n  (3) Tiếng \"lục cục\" trong tai khi đi thang máy cao tầng lên xuống nhanh là do áp suất không khí thay đổi đột ngột.\n  (4) Áp suất khí quyển chỉ tác dụng theo phương thẳng đứng từ trên xuống.\nCó bao nhiêu phát biểu đúng?",
        "answer": "2",
        "solution": [
            "- (1) **Đúng** (nguyên lí Pascal).",
            "- (2) **Sai** (áp suất chất lỏng tác dụng theo mọi phương: lên đáy bình, thành bình và các vật trong lòng nó).",
            "- (3) **Đúng** (áp suất khí quyển thay đổi nhanh theo độ cao khi đi thang máy nhà cao tầng).",
            "- (4) **Sai** (áp suất khí quyển tác dụng theo mọi phương).",
            "⇒ Có **2** phát biểu đúng là (1) và (3)."
        ]
    }
]

# ==============================================================================
# 3. PHÂN MÔN KHTN 3 (VẬT SỐNG – SINH HỌC)
# ==============================================================================
SINH_THEORY = [
    "**I. KIẾN THỨC:**",
    "**1. Khái quát về cơ thể người:** Nêu tên và vai trò chính của các cơ quan và hệ cơ quan trong cơ thể người (SGK).",
    "**2. Hệ vận động ở người:** Gồm bộ xương và hệ cơ; có chức năng định hình cơ thể, bảo vệ nội quan, giúp cơ thể vận động và di chuyển.",
    "**3. Dinh dưỡng và tiêu hóa ở người:** Ống tiêu hóa (miệng, hầu, thực quản, dạ dày, ruột non, ruột già, trực tràng, hậu môn) và tuyến tiêu hóa (tuyến nước bọt, gan, tuyến tụy, mật...). Chức năng: biến đổi thức ăn thành chất dinh dưỡng cơ thể hấp thụ được và loại bỏ chất thải.",
    "**4. Máu và hệ tuần hoàn ở người:** Máu gồm huyết tương và tế bào máu (hồng cầu, tiểu cầu, bạch cầu). Hệ nhóm máu ABO gồm 4 nhóm máu A, B, AB, O dựa vào kháng nguyên (A, B) trên hồng cầu và kháng thể (α, β) trong huyết tương (α gây kết dính A, β gây kết dính B). Khi truyền máu phải xét nghiệm chọn nhóm máu phù hợp (không để kháng thể người nhận kết dính hồng cầu người cho) và tránh nhận máu nhiễm bệnh.",
    "__BLOOD_DIAGRAM__",
    "**5. Hệ hô hấp ở người:** Gồm đường dẫn khí (mũi, họng, thanh quản, khí quản, phế quản – dẫn khí, ngăn bụi, làm ẩm, làm ấm, bảo vệ phổi) và hai lá phổi (trao đổi khí giữa môi trường ngoài và máu). Nắm một số bệnh hô hấp (viêm đường hô hấp, viêm phổi, lao phổi) và cách phòng tránh.",
    "**6. Hệ bài tiết:** Lọc và thải chất cặn bã, chất độc ra môi trường ngoài, duy trì ổn định môi trường trong. Cơ quan chủ yếu: phổi (CO~2~, hơi nước), da (mồ hôi) và thận (lọc máu tạo nước tiểu – thải tới 90% sản phẩm bài tiết). Hệ bài tiết nước tiểu gồm: 2 quả thận (mỗi thận khoảng 1 triệu đơn vị chức năng gồm cầu thận, nang cầu thận và ống thận), ống dẫn nước tiểu, bóng đái, ống đái.",
    "**7. Điều hòa môi trường trong của cơ thể:** Môi trường trong gồm máu, nước mô và bạch huyết. Các chỉ số đánh giá cân bằng: nồng độ glucose (lúc đói bình thường 3,9 – 6,4 mmol/L), sodium chloride, urea, uric acid và pH máu.",
    "**8. Hệ thần kinh và các giác quan:** Điều khiển, điều hòa và phối hợp hoạt động các cơ quan. Hệ thần kinh dạng ống gồm bộ phận trung ương (não, tủy sống) và bộ phận ngoại biên (dây thần kinh, hạch thần kinh). Thị giác gồm mắt, dây thần kinh thị giác, vùng thị giác ở thùy chẩm; môi trường trong suốt của cầu mắt gồm thủy dịch, thể thủy tinh, dịch thủy tinh; các tật về mắt (cận thị, viễn thị, loạn thị) và bệnh về mắt. Thính giác gồm tai ngoài (vành tai, ống tai), tai giữa (màng nhĩ, chuỗi xương tai, vòi tai), tai trong (tiền đình, ống bán khuyên, ốc tai).",
    "**9. Hệ nội tiết:** Các tuyến nội tiết tiết hormone đi theo đường máu điều hòa hoạt động cơ quan (tuyến yên, tuyến giáp, tuyến tụy, tuyến trên thận, tuyến sinh dục; tuyến pha gồm tuyến tụy, tuyến sinh dục). Nắm nguyên nhân, triệu chứng và phòng tránh bệnh đái tháo đường (thiếu/giảm tác dụng insulin) và bệnh bướu cổ do thiếu iodine.",
    "**10. Da và điều hòa thân nhiệt:** Cấu tạo gồm 3 lớp (biểu bì, bì, mỡ dưới da); chức năng bảo vệ, điều hòa thân nhiệt, nhận biết kích thích, bài tiết mồ hôi và tạo vẻ đẹp."
]

SINH_MCQ = [
    {
        "num": 1,
        "prompt": "Việc xác định chính xác nhóm máu của người cho và người nhận trước khi truyền máu có vai trò quan trọng nhất là gì?",
        "options": [
            "A. Đảm bảo lượng máu truyền vào cơ thể người nhận đạt tốc độ nhanh nhất.",
            "B. Tránh hiện tượng hồng cầu người cho bị kết dính bởi kháng thể trong huyết tương người nhận.",
            "C. Giúp cơ thể người nhận tăng cường sản sinh thêm nhiều tế bào bạch cầu.",
            "D. Giảm chi phí xét nghiệm và bảo quản máu tại các cơ sở y tế."
        ],
        "correct": "B",
        "solution": [
            "- Nguyên tắc truyền máu cốt lõi là không để kháng thể trong huyết tương người nhận gây kết dính kháng nguyên trên hồng cầu người cho (dẫn đến tắc mạch, tử vong). Chọn **B**."
        ]
    },
    {
        "num": 2,
        "prompt": "Để bảo vệ phổi và tăng hiệu quả hô hấp, chúng ta cần lưu ý điều nào sau đây?",
        "options": [
            "A. Đeo khẩu trang khi tiếp xúc với khói bụi hay môi trường có nhiều hóa chất độc hại.",
            "B. Thường xuyên luyện tập thể dục thể thao, bao gồm cả luyện thở.",
            "C. Nói không với thuốc lá.",
            "D. Tất cả các phương án còn lại."
        ],
        "correct": "D",
        "solution": [
            "- Đeo khẩu trang nơi khói bụi, luyện tập thể dục thể thao/luyện thở và nói không với thuốc lá đều là biện pháp quan trọng bảo vệ phổi và nâng cao hiệu quả hô hấp. Chọn **D**."
        ]
    },
    {
        "num": 3,
        "prompt": "Cấu tạo của hệ bài tiết nước tiểu bao gồm",
        "options": [
            "A. Thận và ống đái.",
            "B. Thận, ống dẫn nước tiểu, bóng đái.",
            "C. Thận, ống dẫn nước tiểu, bóng đái, ống đái.",
            "D. Thận, ống dẫn nước tiểu, bóng đái, ống đái, phổi, da."
        ],
        "correct": "C",
        "solution": [
            "- Hệ bài tiết nước tiểu gồm 4 cơ quan: **hai quả thận, ống dẫn nước tiểu, bóng đái (bàng quang) và ống đái**. Chọn **C**."
        ]
    },
    {
        "num": 4,
        "prompt": "Kết quả xét nghiệm máu lúc đói của một người cho thấy nồng độ Glucose là 8,4 mmol/L (bình thường: 3,9 – 6,4 mmol/L) và Uric acid là 320 μmol/L (bình thường: 210 – 420 μmol/L). Nhận định nào sau đây đúng?",
        "options": [
            "A. Người này có nguy cơ cao mắc bệnh Gout.",
            "B. Người này có dấu hiệu mắc bệnh tiểu đường (đái tháo đường).",
            "C. Người này đang bị hạ đường huyết nghiêm trọng.",
            "D. Các chỉ số sinh hóa máu của người này đều bình thường."
        ],
        "correct": "B",
        "solution": [
            "- Nồng độ Uric acid = 320 μmol/L nằm trong giới hạn bình thường (210 – 420 μmol/L) ⇒ không có dấu hiệu Gout.",
            "- Nồng độ Glucose lúc đói = **8,4 mmol/L > 6,4 mmol/L** (vượt ngưỡng bình thường) ⇒ **có dấu hiệu mắc bệnh tiểu đường (đái tháo đường)**. Chọn **B**."
        ]
    },
    {
        "num": 5,
        "prompt": "Cấu tạo bộ phận thần kinh trung ương ở người gồm:",
        "options": [
            "A. Não bộ và dây thần kinh.",
            "B. Não bộ và tủy sống.",
            "C. Não bộ và hạch thần kinh.",
            "D. Dây thần kinh và hạch thần kinh."
        ],
        "correct": "B",
        "solution": [
            "- Bộ phận trung ương của hệ thần kinh gồm **não bộ và tủy sống** (bộ phận ngoại biên gồm dây thần kinh và hạch thần kinh). Chọn **B**."
        ]
    }
]

SINH_TF = {
    "prompt": "Trong các phát biểu sau đây, phát biểu nào đúng, phát biểu nào sai về hệ thần kinh và các giác quan ở người?",
    "items": [
        ("a. Bộ phận trung ương của hệ thần kinh gồm não bộ và dây thần kinh.", "Sai"),
        ("b. Môi trường trong suốt của cầu mắt bao gồm thủy dịch, thể thủy tinh và dịch thủy tinh.", "Đúng"),
        ("c. Tai ngoài gồm vành tai và ống tai ngoài, có chức năng hứng sóng âm và hướng sóng âm truyền tới màng nhĩ.", "Đúng"),
        ("d. Người bị tật cận thị chỉ nhìn rõ các vật ở xa, không nhìn rõ các vật ở gần và cần đeo kính hội tụ để khắc phục.", "Sai")
    ],
    "badge": "a) Sai  |  b) Đúng  |  c) Đúng  |  d) Sai",
    "solution": [
        "- **a) Sai:** Bộ phận trung ương của hệ thần kinh gồm **não bộ và tủy sống**; dây thần kinh thuộc bộ phận ngoại biên.",
        "- **b) Đúng:** Các môi trường trong suốt cho ánh sáng truyền qua bên trong cầu mắt gồm thủy dịch, thể thủy tinh và dịch thủy tinh (phía ngoài cùng là giác mạc).",
        "- **c) Đúng:** Đúng cấu tạo và chức năng của tai ngoài.",
        "- **d) Sai:** Người bị cận thị chỉ nhìn rõ vật ở **gần**, không nhìn rõ vật ở **xa**, và cần đeo **kính phân kì (kính cận)** để đưa ảnh lùi về đúng màng lưới."
    ]
}

SINH_ESSAY = {
    "prompt": "a. Bằng kiến thức về cơ quan thị giác, em hãy giải thích nguyên nhân gây cận thị khi ngồi học cúi sát mắt vào vở trong thời gian dài?\nb. Đề xuất 4 biện pháp cụ thể để phòng tránh cận thị học đường.",
    "solution": [
        "**a. Giải thích nguyên nhân gây cận thị khi cúi sát mắt vào vở lâu dài:**",
        "- Khi nhìn vật ở quá gần trong thời gian dài, cơ thể mi phải co thắt liên tục làm **thể thủy tinh luôn phồng to**, lâu ngày mất dần khả năng đàn hồi (không dãn dẹt lại như bình thường được).",
        "- Do thể thủy tinh quá phồng (tiêu cự ngắn), chùm ánh sáng từ vật ở xa khi khúc xạ qua mắt sẽ **hội tụ ở phía trước màng lưới (võng mạc)** thay vì đúng trên màng lưới ⇒ hình ảnh bị mờ, gây tật cận thị.",
        "**b. Đề xuất 4 biện pháp cụ thể phòng tránh cận thị học đường:**",
        "  1) Ngồi học đúng tư thế: lưng thẳng, giữ khoảng cách từ mắt đến sách vở khoảng **30 – 35 cm**.",
        "  2) Đảm bảo đầy đủ ánh sáng nơi học tập (ưu tiên ánh sáng tự nhiên hoặc đèn học chiếu từ bên trái/trên xuống), không đọc sách nơi thiếu sáng hoặc khi nằm, khi đi tàu xe rung lắc.",
        "  3) Cho mắt nghỉ ngơi hợp lí: áp dụng quy tắc 20–20–20 (cứ 20 phút nhìn gần thì nhìn xa 6 m trong 20 giây), hạn chế dùng điện thoại/máy tính quá lâu, tăng cường hoạt động ngoài trời.",
        "  4) Ăn uống đủ chất dinh dưỡng, tăng cường thực phẩm giàu vitamin A (cà rốt, bí đỏ, rau xanh đậm, cá, trứng...) và khám mắt định kì 6 tháng/lần."
    ]
}


def generate_a4_docx(is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_title_block(doc, is_teacher=is_teacher)

    # 0. PHẦN MỞ ĐẦU
    add_para(doc, "**PHẦN MỞ ĐẦU: Bài 1 – Sử dụng một số hóa chất, thiết bị cơ bản trong phòng thí nghiệm**",
             size=11.5, bold=True, color=COLOR_DOMAIN, space_before=5, space_after=2)
    for q in MODAU_MCQ:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=q["img_w"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    # 1. PHÂN MÔN KHTN 1 (HÓA HỌC)
    add_para(doc, "**PHÂN MÔN KHTN 1: CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)**",
             size=12, bold=True, color=COLOR_DOMAIN, space_before=8, space_after=2)
    for line in HOA_THEORY:
        indent = 0.5 if line.startswith("  +") else 0.0
        add_para(doc, line.strip(), size=10.0, left_indent=indent, space_before=1, space_after=1.2)

    add_para(doc, "**II. BÀI TẬP THAM KHẢO**", size=11, bold=True, color=COLOR_PRIMARY, space_before=4, space_after=2)
    add_para(doc, "**1) Trắc nghiệm khách quan nhiều lựa chọn**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=2, space_after=2)
    for q in HOA_MCQ:
        lines_p = q["prompt"].split("\n")
        add_question_prompt(doc, f"Câu {q['num']}.", lines_p[0])
        for subl in lines_p[1:]:
            add_para(doc, subl.strip(), size=10.5, left_indent=(0.5 if subl.startswith("   ") else 0.0), space_before=1, space_after=1)
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    add_para(doc, "**2) Trắc nghiệm khách quan đúng – sai**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in HOA_TF:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        for stmt, ans in q["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=q["badge"])

    add_para(doc, "**3) Trắc nghiệm khách quan trả lời ngắn**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in HOA_SHORT:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        if not is_teacher:
            add_para(doc, "**Trả lời:** ...........................................................................................................", size=10.5, space_before=1.5, space_after=3)
        else:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp số: {q['answer']}")

    add_para(doc, "**4) Câu hỏi tự luận**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for q in HOA_ESSAY:
        lines_p = q["prompt"].split("\n")
        add_question_prompt(doc, f"Câu {q['num']}.", lines_p[0])
        for subl in lines_p[1:]:
            add_para(doc, subl.strip(), size=10.5, left_indent=0.5, space_before=1, space_after=1)
        if not is_teacher:
            add_student_writing_lines(doc, num_lines=(6 if q["num"] in (10, 15, 16) else 4))
        else:
            add_solution_block(doc, q["solution"])

    # 2. PHÂN MÔN KHTN 2 (VẬT LÍ)
    add_para(doc, "**PHÂN MÔN KHTN 2: NĂNG LƯỢNG (VẬT LÍ)**",
             size=12, bold=True, color=COLOR_DOMAIN, space_before=8, space_after=2)
    for line in VL_THEORY:
        indent = 0.5 if line.startswith("  +") else 0.0
        add_para(doc, line.strip(), size=10.0, left_indent=indent, space_before=1, space_after=1.2)

    add_para(doc, "**B. BÀI TẬP TRẮC NGHIỆM**", size=11, bold=True, color=COLOR_PRIMARY, space_before=5, space_after=2)
    for q in VL_MCQ:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    add_para(doc, "**Câu hỏi trả lời ngắn (Vật lí):**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=4, space_after=2)
    for q in VL_SHORT:
        lines_p = q["prompt"].split("\n")
        add_question_prompt(doc, f"Câu {q['num']}.", lines_p[0])
        for subl in lines_p[1:]:
            add_para(doc, subl.strip(), size=10.5, left_indent=(0.5 if subl.startswith("  (") else 0.0), space_before=1, space_after=1)
        if not is_teacher:
            add_para(doc, "**Trả lời:** ...........................................................................................................", size=10.5, space_before=1.5, space_after=3)
        else:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp số: {q['answer']}")

    # 3. PHÂN MÔN KHTN 3 (SINH HỌC)
    add_para(doc, "**PHÂN MÔN KHTN 3: VẬT SỐNG (SINH HỌC)**",
             size=12, bold=True, color=COLOR_DOMAIN, space_before=8, space_after=2)
    for line in SINH_THEORY:
        if line == "__BLOOD_DIAGRAM__":
            add_centered_image(doc, os.path.join(IMG_DIR, "so_do_truyen_mau.png"), width_cm=7.2, space_before=3, space_after=3)
        else:
            add_para(doc, line, size=10.0, space_before=1, space_after=1.2)

    add_para(doc, "**II. BÀI TẬP MINH HỌA**", size=11, bold=True, color=COLOR_PRIMARY, space_before=5, space_after=2)
    add_para(doc, "**1. Trắc nghiệm nhiều lựa chọn**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=2, space_after=2)
    for q in SINH_MCQ:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    add_para(doc, "**2. Trắc nghiệm khách quan đúng – sai**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    add_para(doc, SINH_TF["prompt"], size=10.5, space_before=1.5, space_after=1.5)
    for stmt, ans in SINH_TF["items"]:
        render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
    if is_teacher:
        add_solution_block(doc, SINH_TF["solution"], answer_badge=SINH_TF["badge"])

    add_para(doc, "**3. Trả lời câu hỏi (Tự luận)**", size=10.5, bold=True, color=COLOR_SUBSEC, space_before=5, space_after=2)
    for subl in SINH_ESSAY["prompt"].split("\n"):
        add_para(doc, subl, size=10.5, left_indent=0.4, space_before=1.5, space_after=1.5)
    if not is_teacher:
        add_student_writing_lines(doc, num_lines=7)
    else:
        add_solution_block(doc, SINH_ESSAY["solution"])

    add_para(doc, "-------------------- **HẾT** --------------------", size=10.5, bold=True,
             space_before=10, space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)

    fname = "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_GiaoVien.docx" if is_teacher else "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_HocSinh.docx"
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
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8**", size=26, bold=True,
             color=COLOR_SUBSEC, space_before=4, space_after=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "_Phần Mở đầu  |  KHTN 1 (Hóa học)  |  KHTN 2 (Vật lí)  |  KHTN 3 (Sinh học)_",
             size=19, italic=True, space_before=4, space_after=26, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**", size=20, bold=True,
             color=COLOR_HF_RED, space_before=8, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, space_before=2, space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Phần Mở đầu (2 câu/slide)
    for i in range(0, len(MODAU_MCQ), 2):
        doc.add_page_break()
        if i == 0:
            add_para(doc, "**PHẦN MỞ ĐẦU: DỤNG CỤ, HÓA CHẤT PHÒNG THÍ NGHIỆM**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        for q in MODAU_MCQ[i:i+2]:
            add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=19.5, space_before=6, space_after=4)
            if "image" in q:
                w_img = 19.0 if q["num"] == 1 else 3.2
                add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=w_img, space_before=3, space_after=4)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=18.5, page_width_cm=usable_w)

    # KHTN 1 (Hóa học) TN (2 câu/slide; Câu 5 đứng riêng vì dài)
    for grp in [(0, 2), (2, 4), (4, 5), (5, 6)]:
        doc.add_page_break()
        if grp[0] == 0:
            add_para(doc, "**KHTN 1 (HÓA HỌC) – TRẮC NGHIỆM NHIỀU LỰA CHỌN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        for q in HOA_MCQ[grp[0]:grp[1]]:
            lines_p = q["prompt"].split("\n")
            sz = 18.5 if q["num"] == 5 else 21
            add_question_prompt(doc, f"Câu {q['num']}.", lines_p[0], size=sz, space_before=6, space_after=3)
            for subl in lines_p[1:]:
                add_para(doc, subl.strip(), size=sz - 0.5, left_indent=0.5, space_before=1.5, space_after=2)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=sz - 1, page_width_cm=usable_w)

    # Hóa Đúng-Sai (1 câu/slide)
    for q in HOA_TF:
        doc.add_page_break()
        add_question_prompt(doc, f"Câu {q['num']} (Đúng – Sai).", q["prompt"], size=18.5, space_before=2, space_after=6, line_spacing=1.18)
        for stmt, ans in q["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=18.5, is_screen=True)

    # Hóa Trả lời ngắn & Tự luận (1 câu/slide)
    doc.add_page_break()
    add_question_prompt(doc, "Câu 9 (Trả lời ngắn).", HOA_SHORT[0]["prompt"], size=22, space_before=6, space_after=14, line_spacing=1.25)
    add_para(doc, "**Trả lời:** ...............................................................", size=22, space_before=10, space_after=4)

    for q in HOA_ESSAY:
        doc.add_page_break()
        lines_p = q["prompt"].split("\n")
        sz = 20 if q["num"] in (13, 14, 16) else 22
        add_question_prompt(doc, f"Câu {q['num']} (Tự luận Hóa học).", lines_p[0], size=sz, space_before=4, space_after=6, line_spacing=1.22)
        for subl in lines_p[1:]:
            add_para(doc, subl.strip(), size=sz, left_indent=0.7, space_before=3, space_after=3)

    # KHTN 2 (Vật lí) TN (2 câu/slide)
    for i in range(0, len(VL_MCQ), 2):
        doc.add_page_break()
        if i == 0:
            add_para(doc, "**KHTN 2 (VẬT LÍ) – BÀI TẬP TRẮC NGHIỆM**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        for q in VL_MCQ[i:i+2]:
            add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=19.5, space_before=6, space_after=3)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=18.5, page_width_cm=usable_w)

    # Vật lí Trả lời ngắn (1 câu/slide)
    for q in VL_SHORT:
        doc.add_page_break()
        lines_p = q["prompt"].split("\n")
        add_question_prompt(doc, f"Câu {q['num']} (Trả lời ngắn Vật lí).", lines_p[0], size=21, space_before=4, space_after=6, line_spacing=1.22)
        for subl in lines_p[1:]:
            add_para(doc, subl.strip(), size=20, left_indent=0.5, space_before=2, space_after=3)
        add_para(doc, "**Trả lời:** ...............................................................", size=21, space_before=10, space_after=4)

    # KHTN 3 (Sinh học) TN (Câu 1 & 2, Câu 3 & 4, Câu 5)
    for grp in [(0, 2), (2, 4), (4, 5)]:
        doc.add_page_break()
        if grp[0] == 0:
            add_para(doc, "**KHTN 3 (SINH HỌC) – TRẮC NGHIỆM NHIỀU LỰA CHỌN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        for q in SINH_MCQ[grp[0]:grp[1]]:
            sz = 17.5 if q["num"] in (1, 2, 4) else 20
            add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=sz, space_before=4, space_after=3, line_spacing=1.15)
            render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=sz - 0.5, page_width_cm=usable_w)

    # Sinh Đúng-Sai
    doc.add_page_break()
    add_para(doc, "**KHTN 3 (SINH HỌC) – TRẮC NGHIỆM ĐÚNG – SAI**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
    add_para(doc, SINH_TF["prompt"], size=19.5, space_before=2, space_after=6)
    for stmt, ans in SINH_TF["items"]:
        render_tf_statement(doc, stmt, ans, is_teacher=False, size=18.5, is_screen=True)

    # Sinh Tự luận
    doc.add_page_break()
    add_para(doc, "**KHTN 3 (SINH HỌC) – CÂU HỎI TỰ LUẬN**", size=17, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=10)
    for subl in SINH_ESSAY["prompt"].split("\n"):
        add_para(doc, subl, size=22, left_indent=0.5, space_before=6, space_after=10, line_spacing=1.25)

    # Slide cuối: Bảng đáp án tổng hợp
    doc.add_page_break()
    add_para(doc, "**BẢNG ĐÁP ÁN TỔNG HỢP – ÔN TẬP CUỐI KÌ I KHTN 8**", size=20, bold=True,
             color=COLOR_PRIMARY, space_before=2, space_after=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    summary = [
        "**• PHẦN MỞ ĐẦU (1–6):** 1–**A** | 2–**B** | 3–**B** | 4–**D** | 5–**A** | 6–**A**",
        "**• HÓA HỌC (KHTN 1):** TN (1–6): 1–**C** | 2–**B** | 3–**C** | 4–**D** | 5–**D** | 6–**A**",
        "   – Đúng/Sai: Câu 7: **a) S – b) Đ – c) S – d) Đ**  |  Câu 8: **a) Đ – b) S – c) Đ – d) S**",
        "   – Trả lời ngắn & Tự luận: Câu 9: **11,7 g**;  Câu 11: **32 g/mol**;  Câu 12: **2 khí (N~2~, H~2~)**;",
        "     Câu 13: **0,9 g CuSO~4~** và **1,8 g NaOH**;  Câu 14: **1 mol / 64 g / 24,79 L**;  Câu 15: **7,42 g Na~2~CO~3~**.",
        "**• VẬT LÍ (KHTN 2):** TN (1–10): 1–**A** | 2–**C** | 3–**B** | 4–**B** | 5–**C** | 6–**D** | 7–**C** | 8–**C** | 9–**C** | 10–**D**",
        "   – Trả lời ngắn: Câu 11: **500 Pa**;  Câu 12: **2 phát biểu đúng (1, 3)**.",
        "**• SINH HỌC (KHTN 3):** TN (1–5): 1–**B** | 2–**D** | 3–**C** | 4–**B** | 5–**B**  |  Đúng/Sai: **a) S – b) Đ – c) Đ – d) S**."
    ]
    for line in summary:
        add_para(doc, line, size=16.5, space_before=3, space_after=3, line_spacing=1.18)

    fpath = os.path.join(OUTPUT_DIR, "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_DayTrenManHinh_16x9.docx")
    doc.save(fpath)
    print(f"[OK] Created: {fpath}")
    return fpath


if __name__ == '__main__':
    generate_a4_docx(is_teacher=False)
    generate_a4_docx(is_teacher=True)
    generate_screen_16x9_docx()
