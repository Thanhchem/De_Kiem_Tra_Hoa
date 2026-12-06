# -*- coding: utf-8 -*-
"""
BIÊN SOẠN TRỌN BỘ ĐỀ THI CHỌN HỌC SINH GIỎI THÀNH PHỐ THCS - TP HUẾ 2025 - 2026
Môn: Khoa học tự nhiên - Mã đề thi: 1203 (Thời gian: 120 phút)
Chuẩn 100% FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803)

Xuất 3 file Word (.docx):
1. Bản Học sinh (A4):     San_Pham/De_Thi_HSG_KHTN9_TPHue_2025_2026_HocSinh.docx
2. Bản Giáo viên (A4):    San_Pham/De_Thi_HSG_KHTN9_TPHue_2025_2026_GiaoVien.docx
3. Bản Dạy màn hình 16:9: San_Pham/De_Thi_HSG_KHTN9_TPHue_2025_2026_DayTrenManHinh_16x9.docx
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from form_de_kiem_tra import (
    COLOR_HF_RED, COLOR_HF_GREEN_HEX, COLOR_PRIMARY, COLOR_CORRECT,
    COLOR_SOLUTION, COLOR_GRAY, COLOR_BORDER_GREY_HEX,
    add_p_border_bottom, set_run_style, setup_header_footer,
    add_student_writing_lines
)

IMG_DIR = r'c:\Antigravity_Thanh\San_Pham\images_khtn9_hue'
OUTPUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
COLOR_BLACK = RGBColor(0, 0, 0)
COLOR_ACCENT_BLUE = RGBColor(21, 101, 192)


def render_inline(p, text, base_size=10.5, base_bold=False, base_italic=False, base_color=None):
    """
    Phân tích cú pháp sạch đẹp, hỗ trợ lồng nhau không rò rỉ ký tự thô:
    - **text**: in đậm (giữ nguyên màu base_color)
    - _text_: in nghiêng
    - ~text~: chỉ số dưới (Subscript)
    - ^text^: chỉ số trên (Superscript)
    """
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
            sub_toks = re.split(r'(~[^~]+~|\^[^\^]+\^)', inner)
            for st in sub_toks:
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


def add_centered_image(doc, img_path, width_cm=6.5, space_before=3, space_after=4):
    if os.path.exists(img_path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        run = p.add_run()
        run.add_picture(img_path, width=Cm(width_cm))
    else:
        print(f"Warning: Image not found: {img_path}")


def add_question_prompt(doc, label, body, size=10.5, space_before=4, space_after=2, line_spacing=1.15):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    r_lbl = p.add_run(label + " ")
    set_run_style(r_lbl, font_size=size, bold=True)
    render_inline(p, body, base_size=size)
    return p


def render_mcq_options(doc, opts, correct_letter, is_teacher=False, size=10.5, page_width_cm=18.0):
    """Trình bày 4 phương án A, B, C, D không dùng bảng (Tab Stops)."""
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
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.tab_stops.clear_all()
        step = page_width_cm / 4.0
        for i in range(1, 4):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(step * i), WD_TAB_ALIGNMENT.LEFT)
        for idx, opt in enumerate(opts):
            if idx > 0:
                p.add_run('\t')
            _draw_opt(p, opt)
    elif max_len <= 40:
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
    p.paragraph_format.space_before = Pt(2 if is_screen else 1.5)
    p.paragraph_format.space_after = Pt(4 if is_screen else 1.5)
    p.paragraph_format.line_spacing = 1.2 if is_screen else 1.15
    m = re.match(r'^([a-d]\))\s*(.*)$', stmt.strip())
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


def add_solution_block(doc, lines, answer_badge=None, image_path=None, image_width_cm=11.0):
    """Trình bày lời giải chi tiết KHÔNG DÙNG BẢNG ngay dưới mỗi câu hỏi (Bản Giáo viên)."""
    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(3.5)
    p_head.paragraph_format.space_after = Pt(1.5)
    r_h = p_head.add_run("► Lời giải chi tiết:")
    set_run_style(r_h, font_size=10.5, bold=True, color=COLOR_SOLUTION)
    if answer_badge:
        r_sp = p_head.add_run("  ")
        set_run_style(r_sp, font_size=10.5)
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


def build_exam_title_block(doc, is_teacher=False):
    headers_data = [
        ("UBND THÀNH PHỐ HUẾ", "KỲ THI CHỌN HỌC SINH GIỎI THÀNH PHỐ", 10, True, 10.5, True),
        ("SỞ GIÁO DỤC VÀ ĐÀO TẠO", "TRUNG HỌC CƠ SỞ NĂM HỌC 2025 – 2026", 10, True, 10.5, True),
        ("ĐỀ THI CHÍNH THỨC", "MÔN: KHOA HỌC TỰ NHIÊN", 10.5, True, 11, True),
        ("(Đề thi gồm 04 trang)", "Thời gian: 120 phút (không kể thời gian giao đề)  |  Mã đề thi: 1203", 9.5, False, 10, True)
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

    add_para(doc, "**Họ và tên học sinh:** .....................................................................   **Số báo danh:** ............................",
             size=10.5, space_before=4, space_after=2)

    add_para(doc, "_* Cho biết khối lượng nguyên tử (amu) của các nguyên tố: H = 1; He = 4; C = 12; N = 14; O = 16; Na = 23; Mg = 24; Al = 27; S = 32; Cl = 35,5; K = 39; Ca = 40; Mn = 55; Fe = 56; Cu = 64; Zn = 65; Br = 80; Ag = 108; Ba = 137._",
             size=9.5, italic=True, space_before=1, space_after=1)
    add_para(doc, "_* Các thể tích khí đều đo ở điều kiện chuẩn (đkc), giả thiết các khí sinh ra không tan trong nước._",
             size=9.5, italic=True, space_before=0, space_after=4)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def build_dna_table(doc, font_size=10.0, col_widths_cm=None):
    """Bảng số liệu Câu 1 Phần III (tỉ lệ nucleotide 2 mạch đơn)."""
    if col_widths_cm is None:
        col_widths_cm = [2.6, 2.0, 2.0, 2.0, 2.0]
    tbl = doc.add_table(rows=3, cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    data = [
        ["", "A", "T", "G", "C"],
        ["Mạch 1", "0,28", "0,12", "–", "–"],
        ["Mạch 2", "–", "–", "0,38", "–"]
    ]
    for r_idx, row in enumerate(tbl.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.width = Cm(col_widths_cm[c_idx])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(data[r_idx][c_idx])
            set_run_style(r, font_size=font_size, bold=(r_idx == 0 or c_idx == 0))
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                f'<w:top w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
                f'<w:left w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
                f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
                f'<w:right w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
                f'</w:tcBorders>'
            )
            tcPr.append(tcBorders)


# ==============================================================================
# DỮ LIỆU ĐỀ THI CHUẨN HÓA (DÙNG CHUNG CHO CẢ 3 PHIÊN BẢN WORD)
# ==============================================================================
PART1_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Cho các phát biểu sau:",
        "bullets": [
            "(a) Trong công nghiệp, aluminium được điều chế bằng cách nhiệt phân aluminium oxide.",
            "(b) Nước vôi trong là dung dịch calcium hydroxide.",
            "(c) Sodium hydrogencarbonate (NaHCO~3~) được dùng làm bột nở, thuốc giảm đau dạ dày.",
            "(d) Trong dãy các kim loại aluminium, copper, gold (Au) thì copper là kim loại có tính dẫn điện tốt nhất."
        ],
        "tail": "Số phát biểu đúng là",
        "options": ["A. 4.", "B. 1.", "C. 3.", "D. 2."],
        "correct": "C",
        "solution": [
            "- Phát biểu (a) **sai**: Trong công nghiệp, aluminium (Al) được điều chế bằng phương pháp **điện phân nóng chảy** aluminium oxide (Al~2~O~3~) có mặt criolit (Na~3~AlF~6~): 2Al~2~O~3~  →  4Al + 3O~2~↑ (Al~2~O~3~ rất bền nhiệt, không bị nhiệt phân).",
            "- Phát biểu (b) **đúng**: Nước vôi trong là dung dịch calcium hydroxide Ca(OH)~2~ trong nước.",
            "- Phát biểu (c) **đúng**: NaHCO~3~ được dùng làm bột nở (bị nhiệt phân sinh khí CO~2~ làm xốp bánh) và thuốc giảm đau dạ dày (trung hòa bớt HCl dư trong dịch vị).",
            "- Phát biểu (d) **đúng**: Thứ tự dẫn điện giảm dần của các kim loại là Ag > Cu > Au > Al > Fe. Do đó trong dãy Al, Cu, Au thì copper (Cu) dẫn điện tốt nhất.",
            "⇒ Có **3** phát biểu đúng là (b), (c), (d). Chọn **C**."
        ]
    },
    {
        "num": 2,
        "prompt": "Cho các phát biểu sau:",
        "bullets": [
            "(a) Khí methane có trong thành phần của khí bùn ao, khí mỏ dầu, khí thiên nhiên.",
            "(b) Thủy phân hoàn toàn tinh bột và saccharose trong môi trường acid chỉ sinh ra glucose.",
            "(c) Trong thành phần của xăng sinh học E5 có ethanol.",
            "(d) Chất béo là triester của glycerol với các acid."
        ],
        "tail": "Số phát biểu đúng là",
        "options": ["A. 3.", "B. 2.", "C. 4.", "D. 1."],
        "correct": "B",
        "solution": [
            "- Phát biểu (a) **đúng**: Khí methane (CH~4~) có trong thành phần khí thiên nhiên, khí mỏ dầu, khí bùn ao và khí biogas.",
            "- Phát biểu (b) **sai**: Thủy phân hoàn toàn tinh bột chỉ tạo glucose, nhưng thủy phân saccharose sinh ra cả **glucose và fructose**.",
            "- Phát biểu (c) **đúng**: Xăng sinh học E5 gồm 5% ethanol (C~2~H~5~OH) và 95% xăng khoáng truyền thống theo thể tích.",
            "- Phát biểu (d) **sai**: Chất béo là triester của glycerol với các **acid béo** (acid carboxylic mạch carbon dài, không phân nhánh), không phải với các acid nói chung.",
            "⇒ Có **2** phát biểu đúng là (a), (c). Chọn **B**."
        ]
    },
    {
        "num": 3,
        "prompt": "Chuyển động của một vật trên trục Ox được mô tả bằng đồ thị phụ thuộc quãng đường s theo thời gian t như hình vẽ bên. Trong những khoảng thời gian nào, vật chuyển động thẳng đều?",
        "image": "cau3_dothi_st.png",
        "img_w": 5.8,
        "options": [
            "A. Trong khoảng thời gian từ 0 đến t~1~ và từ t~1~ đến t~2~.",
            "B. Trong khoảng thời gian từ t~1~ đến t~3~.",
            "C. Trong khoảng thời gian từ 0 đến t~1~ và từ t~2~ đến t~3~.",
            "D. Trong khoảng thời gian từ t~1~ đến t~2~."
        ],
        "correct": "C",
        "solution": [
            "- Trong khoảng từ 0 đến t~1~: Đồ thị là đoạn thẳng xiên có độ dốc không đổi ⇒ vật chuyển động thẳng đều.",
            "- Trong khoảng từ t~1~ đến t~2~: Đồ thị là đoạn thẳng nằm ngang song song trục Ot (tọa độ không đổi) ⇒ vật đứng yên.",
            "- Trong khoảng từ t~2~ đến t~3~: Đồ thị là đoạn thẳng xiên có độ dốc không đổi ⇒ vật chuyển động thẳng đều.",
            "⇒ Vật chuyển động thẳng đều trong khoảng từ **0 đến t~1~** và từ **t~2~ đến t~3~**. Chọn **C**."
        ]
    },
    {
        "num": 4,
        "prompt": "Dạng đột biến gene nào sau đây khi xảy ra có thể làm thay đổi số liên kết hydrogen nhưng không làm thay đổi số lượng nucleotide của gene?",
        "options": [
            "A. Đảo vị trí một số cặp nucleotide.",
            "B. Thêm một cặp nucleotide.",
            "C. Mất một cặp nucleotide.",
            "D. Thay thế một cặp nucleotide khác."
        ],
        "correct": "D",
        "solution": [
            "- Đột biến **thêm** hoặc **mất** cặp nucleotide làm thay đổi tổng số lượng nucleotide của gene.",
            "- Đột biến **đảo vị trí** một số cặp nucleotide không làm thay đổi số lượng nucleotide và cũng không làm thay đổi tổng số liên kết hydrogen.",
            "- Đột biến **thay thế một cặp nucleotide khác** (ví dụ thay cặp A–T có 2 liên kết H bằng cặp G–C có 3 liên kết H hoặc ngược lại) làm tăng hoặc giảm 1 liên kết hydrogen nhưng vẫn giữ nguyên số lượng nucleotide của gene. Chọn **D**."
        ]
    },
    {
        "num": 5,
        "prompt": "Nam và Tuấn chơi trò \"điện thoại dây\" bằng hai ống nghe nối với nhau bởi một sợi chỉ bông dài 268 m. Khi Tuấn nói một từ, Nam nghe được âm thanh đó hai lần: lần thứ nhất do âm truyền qua sợi chỉ, và một lúc sau nghe lại lần thứ hai do âm truyền qua không khí. Biết rằng tốc độ truyền âm trong không khí là 340 m/s và tốc độ truyền âm trong sợi chỉ là 2 680 m/s. Khoảng thời gian giữa hai lần Nam nghe được từ đó là bao nhiêu?",
        "image": "cau5_dienthoai.png",
        "img_w": 5.8,
        "options": ["A. 1,11 s.", "B. 0,79 s.", "C. 0,69 s.", "D. 1,50 s."],
        "correct": "C",
        "solution": [
            "- Thời gian âm thanh truyền qua sợi chỉ bông: t~1~ = s / v~chỉ~ = 268 / 2 680 = 0,10 (s).",
            "- Thời gian âm thanh truyền qua không khí: t~2~ = s / v~kk~ = 268 / 340 ≈ 0,7882 (s).",
            "- Khoảng thời gian giữa hai lần Nam nghe thấy âm thanh: Δt = t~2~ − t~1~ = 0,7882 − 0,10 = 0,6882 s ≈ **0,69 s**. Chọn **C**."
        ]
    },
    {
        "num": 6,
        "prompt": "Hình bên mô tả số lượng NST ở các tế bào sinh dưỡng A và B của hai cơ thể thuộc một loài sinh vật lưỡng bội. Nếu tế bào A là tế bào của cơ thể bình thường, thì tế bào B thuộc thể đột biến nào sau đây?",
        "image": "cau6_nst.png",
        "img_w": 6.2,
        "options": ["A. Thể ba nhiễm.", "B. Thể đa bội.", "C. Thể tam bội.", "D. Thể một nhiễm."],
        "correct": "A",
        "solution": [
            "- Tế bào A (bình thường) có 3 cặp NST tương đồng (mỗi cặp gồm 2 chiếc) ⇒ bộ NST lưỡng bội 2n = 6.",
            "- Tế bào B có 2 cặp NST bình thường (2 chiếc/cặp) và 1 cặp NST có 3 chiếc ⇒ bộ NST có dạng 2n + 1 = 7 chiếc.",
            "⇒ Tế bào B thuộc **thể ba nhiễm** (thể ba). Chọn **A**."
        ]
    }
]

PART2_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Để phù hợp với các loại vải khác nhau, hệ thống điều chỉnh nhiệt của bàn là điện được thiết kế với nhiều mức nhiệt khác nhau. Sơ đồ mạch điện của hệ thống điều chỉnh nhiệt của bàn là được cho ở hình vẽ bên. Trên mạch có các chốt (1), (2), (3), (4) là những tiếp điểm dùng để nối các thanh dẫn có điện trở không đáng kể, nhằm thay đổi cách mắc các điện trở trong mạch và từ đó điều chỉnh công suất tỏa nhiệt của bàn là.",
        "image": "cau1_p2_mach_ban_la.png",
        "img_w": 6.0,
        "extra_lines": [
            "Các chế độ hoạt động của bàn là tương ứng với các loại vải thường gặp được thiết lập như sau:",
            "+ Chế độ là vải lụa: nối tắt chốt (3) với chốt (4).",
            "+ Chế độ là vải len: nối tắt chốt (1) với chốt (2), đồng thời nối chung chốt (3) với chốt (4).",
            "+ Chế độ là vải bông: nối tắt chốt (1) với chốt (4) và chốt (1) với chốt (3).",
            "+ Chế độ là vải dày: nối tắt chốt (2) với chốt (4) và chốt (1) với chốt (3).",
            "Khi bàn là cắm vào nguồn điện có hiệu điện thế U = 220 V và hoạt động lần lượt ở các chế độ trên thì công suất tiêu thụ tương ứng của bàn là sẽ bằng bao nhiêu?"
        ],
        "items": [
            ("a) Ở chế độ là vải lụa, công suất tiêu thụ của bàn là là 403,3 W.", "Đúng"),
            ("b) Ở chế độ là vải len, công suất tiêu thụ của bàn là là 1 210 W.", "Sai"),
            ("c) Ở chế độ là vải bông, công suất tiêu thụ của bàn là là 605 W.", "Sai"),
            ("d) Ở chế độ là vải dày, công suất tiêu thụ của bàn là là 1 815 W.", "Đúng")
        ],
        "badge": "a) Đúng  |  b) Sai  |  c) Sai  |  d) Đúng",
        "solution": [
            "- Đặt R~1~ = 80 Ω, R~2~ = 40 Ω, hiệu điện thế nguồn U = 220 V.",
            "- **Ý a) Đúng:** Nối (3) với (4) ⇒ hai điện trở mắc nối tiếp (R~1~ nt R~2~): R~tđ~ = 80 + 40 = 120 Ω ⇒ P = U^2^ / R~tđ~ = 220^2^ / 120 ≈ **403,3 W**.",
            "- **Ý b) Sai:** Nối (1) với (2) và (3) với (4) ⇒ hai đầu R~2~ (40 Ω) bị nối tắt (đoản mạch), dòng điện chỉ đi qua R~1~ = 80 Ω ⇒ P = 220^2^ / 80 = **605 W** (không phải 1 210 W).",
            "- **Ý c) Sai:** Nối (1) với (4) và (1) với (3) ⇒ hai đầu R~1~ (80 Ω) bị nối tắt (đoản mạch), dòng điện chỉ đi qua R~2~ = 40 Ω ⇒ P = 220^2^ / 40 = **1 210 W** (không phải 605 W).",
            "- **Ý d) Đúng:** Nối (2) với (4) và (1) với (3) ⇒ R~1~ mắc song song R~2~ (R~1~ // R~2~): R~tđ~ = (80 × 40)/(80 + 40) = 80/3 Ω ⇒ P = 220^2^ / (80/3) = 605 + 1 210 = **1 815 W**."
        ]
    },
    {
        "num": 2,
        "prompt": "Cho ester X có công thức: CH~3~COOC~2~H~5~.",
        "items": [
            ("a) Nhiệt độ sôi của X cao hơn so với butane.", "Đúng"),
            ("b) Phần trăm khối lượng nguyên tố oxygen trong X là 54,55%.", "Sai"),
            ("c) Thủy phân hoàn toàn X trong môi trường acid thu được hai chất Y và Z (M~Y~ < M~Z~), từ Y có thể điều chế trực tiếp được Z.", "Đúng"),
            ("d) Thủy phân hoàn toàn m gam X bằng dung dịch sodium hydroxide, đun nóng thu được 28,70 gam muối. Giá trị của m là 30,8 gam.", "Đúng")
        ],
        "badge": "a) Đúng  |  b) Sai  |  c) Đúng  |  d) Đúng",
        "solution": [
            "- **Ý a) Đúng:** Butane (C~4~H~10~, M = 58 amu) là chất khí ở điều kiện thường (t~sôi~ ≈ −0,5 °C), còn ethyl acetate X (C~4~H~8~O~2~, M = 88 amu) là chất lỏng có nhóm ester phân cực nên nhiệt độ sôi cao hơn nhiều (t~sôi~ ≈ 77,1 °C).",
            "- **Ý b) Sai:** M~X~ = 88 g/mol ⇒ %m~O~ = (32 / 88) × 100% ≈ **36,36%** (con số 54,55% là %m~C~).",
            "- **Ý c) Đúng:** Thủy phân X trong môi trường acid tạo ethanol C~2~H~5~OH (Y, M~Y~ = 46) và acetic acid CH~3~COOH (Z, M~Z~ = 60). Từ ethanol lên men giấm trực tiếp thu được acetic acid: C~2~H~5~OH + O~2~  _(men giấm)_→  CH~3~COOH + H~2~O.",
            "- **Ý d) Đúng:** CH~3~COOC~2~H~5~ + NaOH  _(t°)_→  CH~3~COONa + C~2~H~5~OH. Số mol muối: n~CH3COONa~ = 28,70 / 82 = 0,35 mol ⇒ n~X~ = 0,35 mol ⇒ m = 0,35 × 88 = **30,8 gam**."
        ]
    },
    {
        "num": 3,
        "prompt": "Ở thực vật, xét hai cặp gene A, a và B, b quy định hai tính trạng khác nhau, các allele trội hoàn toàn, các gene phân li độc lập. Khi giao phấn giữa hai cây dị hợp hai cặp gene (P) thu được F~1~.",
        "items": [
            ("a) Khi (P) giao phấn thì F~1~ có 8 loại kiểu gene.", "Sai"),
            ("b) Các cây chứa hai tính trạng trội ở F~1~ có tỉ lệ tối đa là 50%.", "Sai"),
            ("c) Tỉ lệ kiểu gene dị hợp ở F~1~ có tỉ lệ 75%.", "Đúng"),
            ("d) Cho các cây trội hai tính trạng ở F~1~ giao phấn ngẫu nhiên có thể thu được F~2~ mang hai tính trạng lặn là 1/81.", "Đúng")
        ],
        "badge": "a) Sai  |  b) Sai  |  c) Đúng  |  d) Đúng",
        "solution": [
            "- Phép lai (P): AaBb × AaBb (các gene phân li độc lập, trội hoàn toàn).",
            "- **Ý a) Sai:** Số loại kiểu gene ở F~1~ là 3 × 3 = **9 loại kiểu gene** (không phải 8).",
            "- **Ý b) Sai:** Tỉ lệ các cây mang hai tính trạng trội (A–B–) ở F~1~ là (3/4) × (3/4) = 9/16 = **56,25%** (> 50%).",
            "- **Ý c) Đúng:** Tỉ lệ kiểu gene đồng hợp cả 2 cặp gene (AABB, AAbb, aaBB, aabb) là 4/16 = 25% ⇒ Tỉ lệ kiểu gene dị hợp (ít nhất 1 cặp gene) ở F~1~ là 100% − 25% = **75%**.",
            "- **Ý d) Đúng:** Nhóm cây trội hai tính trạng (A–B–) ở F~1~ gồm (1/3 AA : 2/3 Aa)(1/3 BB : 2/3 Bb) cho giao tử ab với tỉ lệ (1/3) × (1/3) = 1/9. Khi giao phấn ngẫu nhiên, tỉ lệ kiểu hình hai tính trạng lặn (aabb) ở F~2~ là (1/9) × (1/9) = **1/81**."
        ]
    }
]

PART3_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Một phân tử nucleic acid mạch kép có tỉ lệ từng loại nucleotide của từng mạch được thể hiện ở bảng sau (dấu \"–\" thể hiện chưa xác định số liệu). Biết rằng tổng tỉ lệ 4 loại nucleotide trên mỗi mạch đơn là 1,00.",
        "has_dna_table": True,
        "tail": "Theo lí thuyết, cytosine (C) ở mạch 2 chiếm tỉ lệ bao nhiêu? _(kết quả làm tròn đến chữ số hàng phần trăm)_",
        "answer": "0,22",
        "solution": [
            "- Theo nguyên tắc bổ sung giữa 2 mạch đơn của phân tử DNA: A~1~ = T~2~; T~1~ = A~2~; G~1~ = C~2~; C~1~ = G~2~.",
            "- Từ bảng số liệu: G~2~ = 0,38 ⇒ C~1~ = G~2~ = 0,38.",
            "- Trên mạch 1: A~1~ + T~1~ + G~1~ + C~1~ = 1,00 ⇒ 0,28 + 0,12 + G~1~ + 0,38 = 1,00 ⇒ G~1~ = 1,00 − 0,78 = 0,22.",
            "- Do đó tỉ lệ cytosine (C) ở mạch 2 là: C~2~ = G~1~ = **0,22**."
        ]
    },
    {
        "num": 2,
        "prompt": "Cho dung dịch barium hydroxide đến dư lần lượt vào các dung dịch sau: NaHCO~3~, AlCl~3~, NaHSO~4~, NH~4~Cl, FeCl~3~, Na~2~SO~4~ và Na~3~PO~4~. Có bao nhiêu trường hợp thu được kết tủa sau khi kết thúc thí nghiệm?",
        "answer": "5",
        "solution": [
            "Xét phản ứng của dung dịch Ba(OH)~2~ dư với từng dung dịch:",
            "- **NaHCO~3~:** Ba(OH)~2~ + NaHCO~3~  →  BaCO~3~↓ (trắng) + NaOH + H~2~O ⇒ **Có kết tủa**.",
            "- **AlCl~3~:** 2AlCl~3~ + 3Ba(OH)~2~  →  2Al(OH)~3~↓ + 3BaCl~2~; sau đó kết tủa tan hết trong Ba(OH)~2~ dư: 2Al(OH)~3~ + Ba(OH)~2~  →  Ba[Al(OH)~4~]~2~ (tan) ⇒ **Không có kết tủa**.",
            "- **NaHSO~4~:** Ba(OH)~2~ + NaHSO~4~  →  BaSO~4~↓ (trắng) + NaOH + H~2~O ⇒ **Có kết tủa**.",
            "- **NH~4~Cl:** Ba(OH)~2~ + 2NH~4~Cl  →  BaCl~2~ + 2NH~3~↑ + 2H~2~O ⇒ **Không có kết tủa**.",
            "- **FeCl~3~:** 3Ba(OH)~2~ + 2FeCl~3~  →  2Fe(OH)~3~↓ (nâu đỏ) + 3BaCl~2~ ⇒ **Có kết tủa**.",
            "- **Na~2~SO~4~:** Ba(OH)~2~ + Na~2~SO~4~  →  BaSO~4~↓ (trắng) + 2NaOH ⇒ **Có kết tủa**.",
            "- **Na~3~PO~4~:** 3Ba(OH)~2~ + 2Na~3~PO~4~  →  Ba~3~(PO~4~)~2~↓ (trắng) + 6NaOH ⇒ **Có kết tủa**.",
            "⇒ Tổng cộng có **5** trường hợp thu được kết tủa (NaHCO~3~, NaHSO~4~, FeCl~3~, Na~2~SO~4~, Na~3~PO~4~)."
        ]
    },
    {
        "num": 3,
        "prompt": "Đun nóng 54,0 gam dung dịch glucose nồng độ a% với lượng dư dung dịch silver nitrate trong dung dịch ammonia. Sau khi phản ứng xảy ra hoàn toàn thu được 6,48 gam silver (Ag). Giá trị của a là bao nhiêu?",
        "answer": "10",
        "solution": [
            "- Số mol Ag thu được: n~Ag~ = 6,48 / 108 = 0,06 (mol).",
            "- Phương trình phản ứng tráng bạc (tỉ lệ 1 mol C~6~H~12~O~6~ tạo 2 mol Ag):",
            "  C~6~H~12~O~6~ + Ag~2~O  _(NH~3~, t°)_→  C~6~H~12~O~7~ + 2Ag↓",
            "- Số mol glucose phản ứng: n~glucose~ = n~Ag~ / 2 = 0,06 / 2 = 0,03 (mol).",
            "- Khối lượng glucose trong dung dịch: m~glucose~ = 0,03 × 180 = 5,4 (gam).",
            "- Nồng độ phần trăm của dung dịch glucose: a% = (5,4 / 54,0) × 100% = 10% ⇒ **a = 10**."
        ]
    },
    {
        "num": 4,
        "prompt": "Một vật bắt đầu trượt không ma sát từ đầu đỉnh một máng nghiêng. Chọn mốc thế năng tại chân máng nghiêng B, bỏ qua mọi lực cản. Tại vị trí thế năng bằng 2 lần động năng của vật trên máng nghiêng, tốc độ của vật là 240 cm/s. Khi vật đến chân của máng nghiêng, vật ngay lập tức đi vào một đoạn đường tròn bán kính R = 40 cm nằm trong mặt phẳng thẳng đứng và trượt lên trên như hình vẽ bên. Tốc độ của vật tại vị trí M trên đoạn đường tròn khi α = 30° bằng bao nhiêu m/s? _(kết quả làm tròn đến chữ số hàng phần trăm)_",
        "image": "cau4_p3_mang_nghieng.png",
        "img_w": 6.5,
        "answer": "4,03",
        "solution": [
            "- Đổi đơn vị: v~1~ = 240 cm/s = 2,4 m/s; R = 40 cm = 0,4 m. Bỏ qua mọi ma sát và lực cản nên cơ năng W của vật được bảo toàn.",
            "- Tại vị trí có W~t1~ = 2W~đ1~: Cơ năng của vật là W = W~đ1~ + W~t1~ = 3W~đ1~ = 3 × (1/2)mv~1~^2^ = 1,5 × m × (2,4)^2^ = 8,64m (J).",
            "- Tại vị trí M trên đoạn đường tròn ứng với góc α = 30°: độ cao của M so với mốc thế năng tại chân B là:",
            "  z~M~ = R(1 − cos 30°) = 0,4 × (1 − √3/2) ≈ 0,05359 (m).",
            "- Áp dụng định luật bảo toàn cơ năng (lấy g = 10 m/s^2^):",
            "  (1/2)mv~M~^2^ + mgz~M~ = W  ⇒  0,5v~M~^2^ = 8,64 − 10 × 0,05359 = 8,1041  ⇒  v~M~ = √16,2082 ≈ **4,03 m/s**.",
            "_(Lưu ý: Nếu lấy g = 9,8 m/s^2^ thì v~M~ = √16,2296 ≈ 4,03 m/s, kết quả làm tròn hoàn toàn trùng khớp)._"
        ]
    },
    {
        "num": 5,
        "prompt": "Hình bên là của tế bào một loài động vật đang phân bào bình thường. Một nhóm gồm 10 tế bào sinh dục sơ khai loài trên tiến hành nguyên phân 4 lần, các tế bào con tạo ra đều qua vùng chín giảm phân. Tổng số NST môi trường cung cấp cho nhóm tế bào sinh dục sơ khai thực hiện quá trình tạo giao tử là bao nhiêu?",
        "image": "cau5_p3_te_bao.png",
        "img_w": 6.0,
        "answer": "1 860",
        "solution": [
            "- Quan sát hình vẽ: tế bào đang ở **kì sau nguyên phân** (ở mỗi cực có 6 NST đơn gồm 3 cặp tương đồng: AB/ab, C/C và Hf/Hf) ⇒ bộ NST lưỡng bội của loài là **2n = 6**.",
            "- Xét nhóm a = 10 tế bào sinh dục sơ khai nguyên phân liên tiếp k = 4 lần:",
            "  + Số NST môi trường cung cấp cho quá trình nguyên phân: NST~NP~ = a × 2n × (2^k^ − 1) = 10 × 6 × (2^4^ − 1) = 60 × 15 = **900 NST**.",
            "  + Số tế bào con tạo ra bước vào vùng chín giảm phân: 10 × 2^4^ = 160 tế bào.",
            "  + Số NST môi trường cung cấp cho quá trình giảm phân: NST~GP~ = 160 × 2n = 160 × 6 = **960 NST**.",
            "- Tổng số NST môi trường cung cấp cho cả quá trình tạo giao tử: NST~tổng~ = 900 + 960 = **1 860 NST**."
        ]
    },
    {
        "num": 6,
        "prompt": "Một hộ gia đình sử dụng 8 bóng đèn loại 220 V - 40 W. Vào buổi tối, do sụt áp nên hiệu điện thế của mạng điện gia đình chỉ còn 193,6 V. Năng lượng điện năng mà hộ gia đình này tiêu thụ trong mỗi buổi tối hoạt động liên tục 240 phút bằng bao nhiêu kWh? _(kết quả làm tròn đến chữ số hàng phần trăm)_",
        "answer": "0,99",
        "solution": [
            "- Đổi thời gian hoạt động: t = 240 phút = 4 giờ.",
            "- Điện trở của mỗi bóng đèn (coi không đổi): R~đ~ = U~đm~^2^ / P~đm~ = 220^2^ / 40 = 1 210 (Ω).",
            "- Khi hiệu điện thế mạng điện còn U = 193,6 V, công suất tiêu thụ thực tế của 1 bóng đèn là:",
            "  P~1~ = U^2^ / R~đ~ = (193,6)^2^ / 1 210 = 30,976 (W).",
            "- Tổng công suất tiêu thụ của 8 bóng đèn: P~tổng~ = 8 × 30,976 = 247,808 W = 0,247808 kW.",
            "- Năng lượng điện năng tiêu thụ trong 4 giờ: A = P~tổng~ × t = 0,247808 × 4 = 0,991232 kWh ≈ **0,99 kWh**."
        ]
    }
]

ESSAY_QUESTIONS = [
    {
        "num": 1,
        "score": "(2,5 điểm)",
        "paragraphs": [
            "Trong giải chạy bán Marathon 21 km do thành phố Huế tổ chức, ban kỹ thuật muốn phân tích mô hình chiến thuật tốc độ của hai vận động viên chuyên nghiệp A và B nhằm phục vụ việc xây dựng chiến thuật chạy cho các vận động viên trong các giải chạy sau này.",
            "- Dữ liệu về vận động viên A: Các thống kê từ đồng hồ GPS cho thấy vận động viên A duy trì chiến thuật giảm tốc theo thời gian:",
            "  + Trong 1/3 thời gian đầu, A chạy với tốc độ v~A~ (không đổi).",
            "  + Trong 1/3 thời gian tiếp theo, tốc độ giảm còn 96% so với ban đầu.",
            "  + Trong 1/3 thời gian cuối, tốc độ chạy lại bé hơn tốc độ trong khoảng thời gian trước đó là 4%.",
            "- Dữ liệu về vận động viên B: Theo chip gắn trên giày, vận động viên B áp dụng chiến thuật tăng tốc theo quãng đường:",
            "  + Trên 1/3 quãng đường đầu, B chạy với tốc độ v~B~ (không đổi).",
            "  + Trên 1/3 quãng đường tiếp theo, tốc độ lớn hơn 4% so với v~B~.",
            "  + Trên 1/3 quãng đường cuối, tốc độ lớn hơn tốc độ trong 1/3 quãng đường trước đó 4%.",
            "Hai vận động viên này cùng xuất phát và về đích cùng lúc.",
            "**1.1.** Tính tỉ số v~A~ / v~B~.",
            "**1.2.** Thực tế, lúc sắp về đích vận động viên B có dừng lại 07 phút để giúp sơ cứu một vận động viên khác bị thương, nhưng cuối cùng vận động viên B vẫn về đích cùng lúc với vận động viên A. Biết tốc độ ban đầu của A là 11,75 km/h.",
            "  a) Tính v~B~.",
            "  b) Lúc vận động viên B chạy được một nửa chặng đường, tính khoảng cách của hai vận động viên lúc này."
        ],
        "solution": [
            "**1.1. Tính tỉ số v~A~ / v~B~:**",
            "- Gọi S = 21 km là chiều dài chặng đua, T là tổng thời gian chạy của mỗi vận động viên (do xuất phát và về đích cùng lúc).",
            "- Xét vận động viên A (mỗi giai đoạn có thời gian T/3):",
            "  + Giai đoạn 1: v~A1~ = v~A~  ⇒  s~A1~ = v~A~ · (T/3).",
            "  + Giai đoạn 2: v~A2~ = 0,96v~A~  ⇒  s~A2~ = 0,96v~A~ · (T/3).",
            "  + Giai đoạn 3: v~A3~ = 0,96 · (0,96v~A~) = 0,9216v~A~  ⇒  s~A3~ = 0,9216v~A~ · (T/3).",
            "  ⇒ Tổng quãng đường: S = (T/3) · v~A~ · (1 + 0,96 + 0,9216) = (2,8816 / 3) · v~A~ · T  ⇒  T~A~ = 3S / (2,8816 · v~A~).",
            "- Xét vận động viên B (mỗi đoạn dài S/3 = 7 km):",
            "  + Đoạn 1: v~B1~ = v~B~  ⇒  t~B1~ = S / (3v~B~).",
            "  + Đoạn 2: v~B2~ = 1,04v~B~  ⇒  t~B2~ = S / (3 × 1,04v~B~).",
            "  + Đoạn 3: v~B3~ = (1,04)^2^v~B~ = 1,0816v~B~  ⇒  t~B3~ = S / (3 × 1,0816v~B~).",
            "  ⇒ Tổng thời gian: T~B~ = [S / (3v~B~)] · (1 + 1/1,04 + 1/1,0816) = [S / (3v~B~)] · (1 951 / 676) = (1 951 · S) / (2 028 · v~B~).",
            "- Vì T~A~ = T~B~ nên: 3S / (2,8816 · v~A~) = (1 951 · S) / (2 028 · v~B~)",
            "  ⇒ **v~A~ / v~B~** = (3 × 2 028) / (2,8816 × 1 951) = 3 802 500 / 3 513 751 ≈ **1,082**.",
            "**1.2. Trường hợp thực tế B dừng lại 7 phút lúc sắp về đích:**",
            "a) Tính tốc độ v~B~:",
            "- Với v~A~ = 11,75 km/h, thời gian A chạy hết chặng đường là:",
            "  T~A~ = (3 × 21) / (2,8816 × 11,75) ≈ **1,86067 giờ** (≈ 111,64 phút).",
            "- B dừng 7 phút = 7/60 giờ ≈ 0,11667 giờ nhưng vẫn về đích cùng lúc với A nên thời gian thực chạy của B là:",
            "  T~B,chạy~ = T~A~ − 7/60 = 1,86067 − 0,11667 = **1,74400 giờ** (≈ 104,64 phút).",
            "- Từ T~B,chạy~ = (1 951 × 21) / (2 028 × v~B~)  ⇒  **v~B~** = (1 951 × 21) / (2 028 × 1,74400) ≈ **11,58 km/h**.",
            "b) Khoảng cách hai VĐV khi B chạy được một nửa chặng đường (10,5 km):",
            "- Thời gian B chạy 7 km đầu: t~1~ = 7 / 11,584 ≈ 0,60428 giờ.",
            "- Thời gian B chạy tiếp 3,5 km (trong 1/3 quãng đường thứ hai với tốc độ 1,04v~B~ ≈ 12,047 km/h): t~2~ = 3,5 / 12,047 ≈ 0,29052 giờ.",
            "- Thời điểm B đạt mốc 10,5 km là: t~0~ = t~1~ + t~2~ = 0,89480 giờ (≈ 53,69 phút).",
            "- Xét A tại thời điểm t~0~ (biết mỗi giai đoạn của A dài T~A~/3 ≈ 0,62022 giờ ≈ 37,21 phút):",
            "  + Do 0,62022 < t~0~ < 2 × 0,62022 nên A đã đi hết giai đoạn 1 và đang chạy trong giai đoạn 2 được Δt = 0,89480 − 0,62022 = 0,27458 giờ.",
            "  + Quãng đường A chạy được: s~A~ = v~A~ · (T~A~/3) + 0,96v~A~ · Δt = 11,75 × 0,62022 + 11,28 × 0,27458 ≈ 7,2876 + 3,0973 = **10,385 km**.",
            "- Khoảng cách giữa hai vận động viên lúc này: d = 10,500 − 10,385 = **0,115 km = 115 m** (B đang dẫn trước A 115 m)."
        ]
    },
    {
        "num": 2,
        "score": "(2,5 điểm)",
        "paragraphs": [
            "Trong một cốc hình trụ đặt thẳng đứng, hai vật m~1~ và m~2~ có dạng hình hộp chữ nhật và có cùng khối lượng riêng được treo bằng các sợi chỉ vào lực kế gắn trên một giá đỡ cố định. Ban đầu cốc chưa chứa chất lỏng. Sau đó, người ta rót từ từ chất lỏng vào cốc, làm cho mực chất lỏng tăng dần theo độ cao h. Trong quá trình đó, lực kế đo lực căng của sợi chỉ treo vật m~1~. Kết quả thí nghiệm cho thấy lực căng của sợi chỉ T~1~ phụ thuộc vào độ cao mực chất lỏng h theo đồ thị biểu diễn trong hình vẽ bên.",
            "a) Xác định độ cao mực nước trong cốc khi vật m~2~ vừa ngập trong chất lỏng và vật m~1~ vừa ngập trong chất lỏng.",
            "b) Xác định lực căng dây T~2~ của sợi chỉ treo m~2~ tại thời điểm chất lỏng vừa ngập vật m~2~."
        ],
        "image": "cau2_tl_luc_ke_dothi.png",
        "img_w": 9.0,
        "solution": [
            "**a) Xác định độ cao mực chất lỏng khi từng vật vừa ngập hoàn toàn:**",
            "- Quan sát đồ thị phụ thuộc của T~1~ theo độ cao h:",
            "  + Từ h = 0 đến h = 1 cm: T~1~ = 12 N (không đổi) ⇒ chất lỏng chưa chạm đáy vật m~2~ (đáy m~2~ cách đáy cốc 1 cm).",
            "  + Từ h = 1 cm đến h = 2 cm: T~1~ giảm tuyến tính từ 12 N xuống 6 N do vật m~2~ đang bị chìm dần, lực đẩy Ác-si-mét tăng dần.",
            "  + Từ h = 2 cm đến h = 3 cm: T~1~ = 6 N (không đổi) ⇒ vật m~2~ đã ngập hoàn toàn và mực chất lỏng đang dâng trong khoảng giữa m~2~ và m~1~.",
            "  + Từ h = 3 cm đến h = 4 cm: T~1~ giảm tuyến tính từ 6 N xuống 3 N do vật m~1~ bắt đầu bị chìm dần trong chất lỏng.",
            "  + Từ h = 4 cm trở đi: T~1~ = 3 N (không đổi) ⇒ cả hai vật m~1~ và m~2~ đều đã ngập hoàn toàn.",
            "- **Kết luận a:** Độ cao mực chất lỏng khi vật m~2~ vừa ngập hoàn toàn là **h = 2 cm**; khi vật m~1~ vừa ngập hoàn toàn là **h = 4 cm**.",
            "**b) Xác định lực căng dây T~2~ treo m~2~ khi chất lỏng vừa ngập vật m~2~ (h = 2 cm):**",
            "- Khi chưa có chất lỏng (h = 0): T~1(0)~ = P~1~ + P~2~ = 12 N.",
            "- Lực đẩy Ác-si-mét cực đại tác dụng lên vật m~2~ (khi m~2~ ngập hoàn toàn): F~A2~ = 12 − 6 = 6 N.",
            "- Lực đẩy Ác-si-mét cực đại tác dụng lên vật m~1~ (khi m~1~ ngập hoàn toàn): F~A1~ = 6 − 3 = 3 N.",
            "- Vì lực đẩy Ác-si-mét F~A~ = d~lỏng~ · V nên tỉ số thể tích hai vật: V~2~ / V~1~ = F~A2~ / F~A1~ = 6 / 3 = 2  ⇒  V~2~ = 2V~1~.",
            "- Do hai vật có cùng khối lượng riêng nên trọng lượng tỉ lệ thuận với thể tích: P~2~ = 2P~1~.",
            "- Kết hợp P~1~ + P~2~ = 12 N  ⇒  3P~1~ = 12 N  ⇒  **P~1~ = 4 N** và **P~2~ = 8 N**.",
            "- Xét điều kiện cân bằng của vật m~2~ tại thời điểm vừa ngập hoàn toàn (h = 2 cm):",
            "  T~2~ + F~A2~ = P~2~  ⇒  **T~2~** = P~2~ − F~A2~ = 8 − 6 = **2 N**.",
            "_(Kiểm tra lại với vật m~1~ chưa ngập: T~1~ = P~1~ + T~2~ = 4 + 2 = 6 N, khớp hoàn toàn với đồ thị)._"
        ]
    },
    {
        "num": 3,
        "score": "(2,5 điểm)",
        "paragraphs": [
            "Làn đường thoát hiểm là khu vực khẩn cấp được đặt bên cạnh đoạn đường xuống dốc. Nó cho phép các phương tiện mất phanh giảm tốc độ và dừng lại mà không ảnh hưởng đến các phương tiện tham gia giao thông khác. Khi xe mất phanh thay vì đi trên đường cao tốc xuống dốc sẽ rẽ vào làn đường thoát hiểm. Làn đường thoát hiểm dài 200 m và nằm bên phải đường cao tốc có độ dốc i = 6%. Chọn mốc thế năng tại mặt đường cao tốc ngay trước làn đường thoát hiểm, biết độ dốc i (%) có công thức: i = (h / d) × 100 (%).",
            "Trong đó: i là độ dốc của đường (%); h là chênh lệch độ cao giữa điểm đầu và cuối đoạn đường (m); d là chiều dài đoạn đường theo phương nằm ngang (m).",
            "Một tài xế có khối lượng 50 kg đang lái xe ô tô 04 chỗ của hãng X có khối lượng 1 450 kg đang chuyển động trên đường cao tốc và đang xuống dốc. Bất ngờ, xe gặp sự cố kĩ thuật mất phanh, tài xế cho xe rẽ chạy vào làn đường thoát hiểm trên.",
            "a) Nêu sự chuyển hóa năng lượng khi xe chuyển động từ mặt đường cao tốc lên làn đường thoát hiểm.",
            "b) Tính cơ năng của ô tô khi bắt đầu chuyển động vào làn đường thoát hiểm với tốc độ 72 km/h.",
            "c) Giả sử xe dừng lại tại làn đường thoát hiểm cách đỉnh làn 50 m, hãy tính phần năng lượng chuyển hóa thành do ma sát trên đoạn đường thoát hiểm."
        ],
        "solution": [
            "**a) Sự chuyển hóa năng lượng:**",
            "- Khi ô tô chuyển động từ mặt đường cao tốc lên làn đường thoát hiểm dốc lên, **động năng** ban đầu của xe giảm dần và chuyển hóa thành:",
            "  + **Thế năng trọng trường** (tăng dần khi xe lên cao hơn so với mốc thế năng).",
            "  + **Nhiệt năng** làm nóng lốp xe, lớp sỏi cát/mặt đường thoát hiểm và môi trường không khí do công cản của lực ma sát.",
            "- Khi xe dừng lại hẳn (động năng bằng 0), toàn bộ động năng ban đầu đã chuyển hóa hoàn toàn thành thế năng và nhiệt năng do ma sát.",
            "**b) Tính cơ năng của ô tô khi bắt đầu vào làn đường thoát hiểm:**",
            "- Tổng khối lượng của xe và tài xế: M = 1 450 + 50 = 1 500 (kg).",
            "- Tốc độ ban đầu: v~0~ = 72 km/h = 20 m/s.",
            "- Do chọn mốc thế năng tại mặt đường cao tốc ngay trước làn thoát hiểm nên h~0~ = 0  ⇒  W~t0~ = 0.",
            "- Cơ năng ban đầu của xe: W~0~ = W~đ0~ + W~t0~ = (1/2)Mv~0~^2^ + 0 = 0,5 × 1 500 × 20^2^ = **300 000 J = 300 kJ**.",
            "**c) Phần năng lượng chuyển hóa do ma sát khi xe dừng lại cách đỉnh làn 50 m:**",
            "- Quãng đường xe đi được dọc theo làn đường thoát hiểm: s = 200 − 50 = 150 (m).",
            "- Gọi α là góc nghiêng của làn đường so với phương ngang: tan α = h / d = i = 6% = 0,06.",
            "- Chênh lệch độ cao h của vị trí xe dừng so với mốc thế năng:",
            "  + Tính chính xác theo lượng giác: sin α = tan α / √(1 + tan^2^α) = 0,06 / √(1 + 0,0036) ≈ 0,059892  ⇒  h = s · sin α ≈ 150 × 0,059892 ≈ **8,984 m**.",
            "  + Thế năng trọng trường tại điểm dừng (với P = 10M, tức g = 10 m/s^2^): W~t1~ = 10 · M · h = 10 × 1 500 × 8,984 = **134 757 J ≈ 134,76 kJ**.",
            "  + Phần năng lượng chuyển hóa thành nhiệt do ma sát: ΔE~ms~ = W~0~ − W~t1~ = 300 000 − 134 757 = **165 243 J ≈ 165,24 kJ**.",
            "_(Ghi chú: Nếu dùng phép xấp xỉ góc nhỏ h ≈ s · i = 150 × 0,06 = 9 m thì W~t1~ = 135 000 J và ΔE~ms~ = 165 000 J = 165 kJ)._"
        ]
    },
    {
        "num": 4,
        "score": "(2,5 điểm)",
        "paragraphs": [
            "**4.1.** Cho lăng kính làm bằng chất có chiết suất 1,74 đặt trong không khí, có tiết diện thẳng là tam giác ABC cân tại A, góc chiết quang A = 36°. Chiếu chùm tia sáng hẹp SI đến mặt bên AB của lăng kính theo phương vuông góc với AB như hình vẽ bên. Hãy vẽ đường truyền của tia sáng qua lăng kính và giải thích cách vẽ.",
            "**4.2.** Theo thứ tự có 3 điểm A, B, C nằm trên quang trục chính xy của một thấu kính, biết AB = 15 cm, AC = 45 cm.",
            "Khi đặt điểm sáng tại A thì ta thu được ảnh thật của nó tạo bởi thấu kính ở tại C.",
            "Khi đặt điểm sáng tại B thì ta thu được ảnh ảo của nó tạo bởi thấu kính cũng ở tại C.",
            "a) Đây là thấu kính gì? Hãy xác định vị trí đặt thấu kính, giải thích.",
            "b) Tính khoảng cách từ thấu kính đến điểm A và tiêu cự của thấu kính.",
            "Cho công thức thấu kính: 1/f = 1/d + 1/d'; trong đó f là tiêu cự của thấu kính; d và d' lần lượt là khoảng cách từ thấu kính đến vật và ảnh của vật qua thấu kính, d' > 0 là ảnh thật, d' < 0 là ảnh ảo."
        ],
        "image": "cau41_tl_lang_kinh.png",
        "img_w": 4.2,
        "sol_image": "cau41_giai_chi_tiet.png",
        "sol_img_w": 12.5,
        "solution": [
            "**4.1. Đường truyền tia sáng qua lăng kính ABC cân tại A (A = 36°, n = 1,74):**",
            "- Góc giới hạn phản xạ toàn phần giữa chất làm lăng kính và không khí: sin i~gh~ = 1 / n = 1 / 1,74 ≈ 0,5747  ⇒  **i~gh~ ≈ 35,08°**.",
            "- Tam giác ABC cân tại A (góc A = 36°) nên hai góc đáy: góc B = góc C = (180° − 36°) / 2 = **72°**.",
            "- Tại mặt bên AB (điểm I): Tia SI vuông góc với AB (i~1~ = 0°) nên truyền thẳng vào lăng kính đến gặp mặt AC tại điểm J.",
            "- Tại mặt bên AC (điểm J): Trong tam giác AIJ vuông tại I có góc A = 36° ⇒ góc AJI = 54° ⇒ góc tới tại J là **i~2~ = 90° − 54° = 36° > i~gh~** ⇒ xảy ra **phản xạ toàn phần**, góc phản xạ i~2~' = 36°, tia phản xạ hợp với JC góc 54° hướng xuống dưới. Tùy vào vị trí điểm tới I trên AB có 2 trường hợp:",
            "  + **Trường hợp 1 (như vị trí điểm I trên hình đề bài, 0,309·AB < AI < 0,809·AB):**",
            "    • Tia phản xạ từ J gặp đáy BC tại K. Trong ΔCJK có góc C = 72°, góc CJK = 54° ⇒ góc CKJ = 54° ⇒ góc tới tại K là **i~3~ = 36° > i~gh~** ⇒ **phản xạ toàn phần**, tia phản xạ KL đi lên gặp mặt AB tại L (góc BKL = 54°).",
            "    • Trong ΔBKL có góc B = 72°, góc BKL = 54° ⇒ góc BLK = 54° ⇒ góc tới tại L là **i~4~ = 36° > i~gh~** ⇒ **phản xạ toàn phần**, tia phản xạ LM đi sang gặp mặt AC tại M (góc ALM = 54°).",
            "    • Trong ΔALM có góc A = 36°, góc ALM = 54° ⇒ **góc AML = 90°** ⇒ góc tới tại M là **i~5~ = 0° < i~gh~** ⇒ tia sáng **ló thẳng ra ngoài không khí vuông góc với mặt bên AC** (xem Hình bên trái).",
            "  + **Trường hợp 2 (nếu điểm tới I nằm gần đỉnh A, AI < AB·sin 18° ≈ 0,309·AB):**",
            "    • Tia phản xạ từ J gặp lại mặt bên AB tại K (trong ΔAJK có góc A = 36°, góc AJK = 126° ⇒ góc AKJ = 18° ⇒ góc tới i~3~ = 72° > i~gh~) ⇒ **phản xạ toàn phần**, tia phản xạ KL hướng xuống đáy BC tại L với góc BKL = 18°.",
            "    • Trong ΔBKL có góc B = 72°, góc BKL = 18° ⇒ **góc BLK = 90°** ⇒ góc tới tại L là **i~4~ = 0°** ⇒ tia sáng **ló thẳng ra ngoài vuông góc với đáy BC** (xem Hình bên phải).",
            "**4.2. Bài toán thấu kính:**",
            "a) Loại thấu kính và vị trí đặt thấu kính:",
            "- Vì vật thật đặt tại A cho **ảnh thật** tại C nên đây chắc chắn là **thấu kính hội tụ** (thấu kính phân kì luôn cho ảnh ảo đối với vật thật).",
            "- Vật thật A cho ảnh thật C ⇒ A và C nằm ở **hai phía** đối với quang tâm O của thấu kính (O nằm giữa A và C).",
            "- Vật thật B cho ảnh ảo C ⇒ B và C nằm ở **cùng một phía** đối với quang tâm O (O không nằm giữa B và C).",
            "- Kết hợp thứ tự 3 điểm A, B, C trên trục chính suy ra **quang tâm O của thấu kính nằm giữa A và B** (thứ tự: A – O – B – C).",
            "b) Tính khoảng cách OA và tiêu cự f:",
            "- Đặt OA = d~A~ (0 < d~A~ < 15 cm). Ta có: OB = d~B~ = 15 − d~A~; OC = 45 − d~A~.",
            "- Vật ở A cho ảnh thật ở C (d' = +OC): 1/f = 1/d~A~ + 1/(45 − d~A~)    (1)",
            "- Vật ở B cho ảnh ảo ở C (d' = −OC): 1/f = 1/(15 − d~A~) − 1/(45 − d~A~)    (2)",
            "- Từ (1) và (2) ⇒ 1/d~A~ + 2/(45 − d~A~) = 1/(15 − d~A~)",
            "  ⇔ (45 − d~A~)(15 − d~A~) + 2d~A~(15 − d~A~) = d~A~(45 − d~A~)",
            "  ⇔ 675 − 60d~A~ + d~A~^2^ + 30d~A~ − 2d~A~^2^ = 45d~A~ − d~A~^2^  ⇔  75d~A~ = 675  ⇒  **d~A~ = 9 cm** (thỏa mãn 0 < d~A~ < 15).",
            "- Thay d~A~ = 9 cm vào (1): 1/f = 1/9 + 1/(45 − 9) = 1/9 + 1/36 = 5/36  ⇒  **f = 36/5 = 7,2 cm**."
        ]
    },
    {
        "num": 5,
        "score": "(3,0 điểm)",
        "paragraphs": [
            "Cho mạch điện như hình vẽ bên. Điện trở R = 50 Ω, ampe kế được coi là lí tưởng nên có điện trở không đáng kể. Nguồn điện có hiệu điện thế U~AB~ có thể thay đổi được. Các chốt (1) và (2) dùng để cắm dây nối vào mạch. Bỏ qua điện trở của các dây dẫn.",
            "a) Điều chỉnh để U~AB~ = U~1~ = 220 V: nối một bóng đèn dây tóc có ghi 200 V – 80 W vào giữa hai chốt (1) và (2). Tính số chỉ ampe kế; nhận xét độ sáng của bóng đèn lúc này.",
            "b) Thay bóng đèn nối vào giữa hai chốt (1) và (2) ở câu 5a) bằng một hộp X chứa n bóng đèn giống hệt nhau mắc song song. Biết trên mỗi bóng đèn dây tóc có ghi 220 V – 20 W. Điều chỉnh hiệu điện thế của nguồn điện đến khi U~AB~ = U~2~ thì các đèn trong hộp X đều sáng bình thường, khi đó công suất tiêu thụ của toàn mạch là 460 W. Tính giá trị của U~2~ và n."
        ],
        "image": "cau5_tl_mach_dien.png",
        "img_w": 8.5,
        "solution": [
            "**a) Tính số chỉ ampe kế và nhận xét độ sáng của bóng đèn:**",
            "- Các thông số định mức của bóng đèn Đ (200 V – 80 W):",
            "  + Điện trở của đèn: R~Đ~ = U~đm~^2^ / P~đm~ = 200^2^ / 80 = 500 (Ω).",
            "  + Cường độ dòng điện định mức: I~đm~ = P~đm~ / U~đm~ = 80 / 200 = 0,4 (A).",
            "- Mạch điện gồm điện trở R mắc nối tiếp với đèn Đ và ampe kế lí tưởng: R~tđ~ = R + R~Đ~ = 50 + 500 = 550 (Ω).",
            "- Số chỉ của ampe kế (cường độ dòng điện mạch chính): I~A~ = U~1~ / R~tđ~ = 220 / 550 = **0,4 A**.",
            "- Nhận xét: Vì dòng điện thực tế chạy qua đèn bằng đúng dòng điện định mức (I = I~đm~ = 0,4 A, hay U~Đ~ = 200 V = U~đm~) nên **bóng đèn sáng bình thường**.",
            "**b) Tính số bóng đèn n trong hộp X và hiệu điện thế nguồn U~2~:**",
            "- Hộp X gồm n bóng đèn (220 V – 20 W) mắc song song. Khi các đèn đều sáng bình thường:",
            "  + Hiệu điện thế hai đầu hộp X: U~X~ = 220 V.",
            "  + Dòng điện định mức qua mỗi bóng đèn: I~0~ = 20 / 220 = 1/11 (A).",
            "  + Cường độ dòng điện mạch chính (qua R và hộp X): I = n · I~0~ = n / 11 (A).",
            "  + Công suất tiêu thụ của hộp X: P~X~ = n × 20 = 20n (W).",
            "- Công suất tỏa nhiệt trên điện trở R: P~R~ = I^2^ · R = (n / 11)^2^ × 50 = (50 / 121)n^2^ (W).",
            "- Tổng công suất tiêu thụ toàn mạch: P~mạch~ = P~R~ + P~X~ = (50 / 121)n^2^ + 20n = 460",
            "  ⇔ 50n^2^ + 2 420n − 55 660 = 0  ⇔  5n^2^ + 242n − 5 566 = 0.",
            "- Giải phương trình bậc hai: Δ' = 121^2^ − 5 × (−5 566) = 42 471  ⇒  √Δ' ≈ 206,085.",
            "- Nghiệm dương: n = (−121 + 206,085) / 5 ≈ 17,017.",
            "- Do n là số nguyên dương (số lượng bóng đèn) nên chọn **n = 17 bóng** _(khi đó công suất thực tế của toàn mạch là 459,42 W ≈ 460 W)_.",
            "- Hiệu điện thế của nguồn điện U~2~:",
            "  U~2~ = U~X~ + I · R = 220 + (17 / 11) × 50 = 220 + 850 / 11 = **3 270 / 11 ≈ 297,27 V**."
        ]
    },
    {
        "num": 6,
        "score": "(1,0 điểm)",
        "paragraphs": [
            "Cho các dụng cụ: 01 thước dài tiết diện đều có vạch chia nhỏ nhất đến milimet, 01 giá đỡ, dây treo nhẹ, 01 cốc nước đã biết khối lượng riêng D~n~, 01 cốc có chất lỏng cần xác định khối lượng riêng D~x~, 02 vật rắn khối lượng m~1~, m~2~ khác nhau có thể chìm trong nước và chất lỏng nói trên.",
            "Hãy trình bày phương án xác định khối lượng riêng của một chất lỏng trên."
        ],
        "solution": [
            "**1. Cơ sở lí thuyết:**",
            "- Dùng thước thẳng đồng chất, tiết diện đều làm đòn bẩy quay quanh trọng tâm O (khi đó trọng lượng của thước không gây mômen làm quay).",
            "- Áp dụng quy tắc mômen lực (P~1~ · l~1~ = P~2~ · l~2~) kết hợp công thức lực đẩy Ác-si-mét (F~A~ = 10 · D · V) khi nhúng chìm hoàn toàn vật m~2~ lần lượt vào nước (D~n~) và chất lỏng cần đo (D~x~) để khử các đại lượng chưa biết m~1~, m~2~, V~2~.",
            "**2. Các bước tiến hành thí nghiệm:**",
            "- _Bước 1 (Xác định điểm tựa O):_ Dùng dây nhẹ treo thước lên giá đỡ, điều chỉnh vị trí dây treo đến khi thước nằm cân bằng nằm ngang. Đánh dấu điểm treo O (trọng tâm thước) và giữ cố định trục quay tại O.",
            "- _Bước 2 (Cân bằng trong không khí):_ Treo vật m~1~ ở nhánh trái cách O đoạn l~1~, treo vật m~2~ ở nhánh phải cách O đoạn l~2~ sao cho thước cân bằng nằm ngang. Đọc giá trị l~1~, l~2~ trên thước.",
            "  Ta có điều kiện cân bằng: P~1~ · l~1~ = P~2~ · l~2~    (1)",
            "- _Bước 3 (Nhúng m~2~ vào cốc nước D~n~):_ Giữ nguyên vị trí treo vật m~2~ (cánh tay đòn l~2~). Đưa cốc nước lại gần cho m~2~ chìm hoàn toàn trong nước (không chạm thành và đáy cốc). Dịch chuyển vật m~1~ đến vị trí mới cách O đoạn l~1~' để thước cân bằng nằm ngang trở lại. Ghi giá trị l~1~'.",
            "  Ta có: P~1~ · l~1~' = (P~2~ − 10 · D~n~ · V~2~) · l~2~    (2)",
            "  Lấy (1) trừ (2): P~1~ · (l~1~ − l~1~') = 10 · D~n~ · V~2~ · l~2~    (3)",
            "- _Bước 4 (Nhúng m~2~ vào cốc chất lỏng cần đo D~x~):_ Lấy m~2~ ra khỏi nước, lau thật khô rồi nhúng chìm hoàn toàn vào cốc chất lỏng có khối lượng riêng D~x~ (giữ nguyên cánh tay đòn l~2~). Dịch chuyển vật m~1~ đến vị trí cách O đoạn l~1~'' để thước cân bằng nằm ngang. Ghi giá trị l~1~''.",
            "  Ta có: P~1~ · l~1~'' = (P~2~ − 10 · D~x~ · V~2~) · l~2~    (4)",
            "  Lấy (1) trừ (4): P~1~ · (l~1~ − l~1~'') = 10 · D~x~ · V~2~ · l~2~    (5)",
            "**3. Công thức tính khối lượng riêng D~x~:**",
            "- Chia (5) cho (3) theo từng vế: (l~1~ − l~1~'') / (l~1~ − l~1~') = D~x~ / D~n~",
            "  ⇒ **D~x~ = D~n~ · (l~1~ − l~1~'') / (l~1~ − l~1~')**.",
            "**4. Biện pháp giảm sai số:** Lặp lại thí nghiệm 3 – 5 lần với các giá trị l~2~ khác nhau rồi lấy giá trị trung bình; lau thật khô vật m~2~ trước khi chuyển sang chất lỏng khác; bảo đảm dây treo thẳng đứng và vật không chạm thành hay đáy cốc."
        ]
    }
]


def generate_a4_docx(is_teacher=False):
    """Tạo file Word A4 chuẩn FORM ĐỀ KIỂM TRA (Bản Học sinh hoặc Bản Giáo viên)."""
    doc = docx.Document()
    setup_header_footer(doc)
    build_exam_title_block(doc, is_teacher=is_teacher)

    # I. PHẦN CHUNG
    add_para(doc, "**I. PHẦN CHUNG (6,0 điểm)**", size=12, bold=True, color=COLOR_PRIMARY, space_before=6, space_after=2)

    # PHẦN I
    add_para(doc, "**PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.**", size=11, bold=True, color=COLOR_PRIMARY, space_before=4, space_after=1.5)
    add_para(doc, "_Thí sinh trả lời từ Câu 1 đến Câu 6. Mỗi câu hỏi thí sinh chỉ chọn một phương án._", size=10.5, italic=True, space_before=0, space_after=3)

    for q in PART1_QUESTIONS:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=10.5)
        for b in q.get("bullets", []):
            add_para(doc, b, size=10.5, left_indent=0.5, space_before=1, space_after=1)
        if "tail" in q:
            add_para(doc, q["tail"], size=10.5, space_before=1.5, space_after=1.5)
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=q["img_w"])
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=is_teacher, size=10.5, page_width_cm=18.0)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp án: {q['correct']}")

    # PHẦN II
    add_para(doc, "**PHẦN II. Câu trắc nghiệm đúng sai.**", size=11, bold=True, color=COLOR_PRIMARY, space_before=6, space_after=1.5)
    add_para(doc, "_Thí sinh trả lời từ Câu 1 đến Câu 3. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai._", size=10.5, italic=True, space_before=0, space_after=3)

    for q in PART2_QUESTIONS:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=10.5)
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=q["img_w"])
        for line in q.get("extra_lines", []):
            add_para(doc, line, size=10.5, left_indent=(0.4 if line.startswith("+") else 0.0), space_before=1, space_after=1.5)
        for stmt, ans in q["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=is_teacher, size=10.5)
        if is_teacher:
            add_solution_block(doc, q["solution"], answer_badge=q["badge"])

    # PHẦN III
    add_para(doc, "**PHẦN III. Câu trắc nghiệm trả lời ngắn.**", size=11, bold=True, color=COLOR_PRIMARY, space_before=6, space_after=1.5)
    add_para(doc, "_Thí sinh trả lời từ Câu 1 đến Câu 6._", size=10.5, italic=True, space_before=0, space_after=3)

    for q in PART3_QUESTIONS:
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=10.5)
        if q.get("has_dna_table"):
            build_dna_table(doc, font_size=10.0)
        if "tail" in q:
            add_para(doc, q["tail"], size=10.5, space_before=2, space_after=1.5)
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=q["img_w"])
        if not is_teacher:
            add_para(doc, "**Trả lời:** ...........................................................................................................", size=10.5, space_before=1.5, space_after=4)
        else:
            add_solution_block(doc, q["solution"], answer_badge=f"Đáp số: {q['answer']}")

    # II. PHẦN NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI
    add_para(doc, "**II. PHẦN NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI (14,0 điểm)**", size=12, bold=True, color=COLOR_PRIMARY, space_before=8, space_after=3)

    for q in ESSAY_QUESTIONS:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(f"Câu {q['num']}. ")
        set_run_style(r1, font_size=10.5, bold=True)
        r2 = p.add_run(q["score"])
        set_run_style(r2, font_size=10.5, bold=True, italic=True, color=COLOR_PRIMARY)

        for idx, para_txt in enumerate(q["paragraphs"]):
            indent = 0.4 if para_txt.startswith("  +") or para_txt.startswith("  a)") or para_txt.startswith("  b)") else 0.0
            add_para(doc, para_txt.strip(), size=10.5, left_indent=indent, space_before=1, space_after=1.5)
            if idx == 0 and "image" in q:
                add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=q["img_w"])

        if not is_teacher:
            add_student_writing_lines(doc, num_lines=7)
        else:
            sol_img = os.path.join(IMG_DIR, q["sol_image"]) if "sol_image" in q else None
            add_solution_block(doc, q["solution"], image_path=sol_img, image_width_cm=q.get("sol_img_w", 11.0))

    # Cuối đề
    add_para(doc, "-------------------- **HẾT** --------------------", size=10.5, bold=True, space_before=10, space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "_Thí sinh không được sử dụng tài liệu; Giám thị không giải thích gì thêm._", size=9.5, italic=True, space_before=1, space_after=1, align=WD_ALIGN_PARAGRAPH.CENTER)

    filename = "De_Thi_HSG_KHTN9_TPHue_2025_2026_GiaoVien.docx" if is_teacher else "De_Thi_HSG_KHTN9_TPHue_2025_2026_HocSinh.docx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)
    print(f"[OK] Created: {filepath}")
    return filepath


def generate_screen_16x9_docx():
    """
    Tạo file Word DẠY TRÊN MÀN HÌNH 16:9 (29,7 cm x 16,706 cm)
    Dễ nhìn, cỡ chữ lớn 18-22pt, không khung rườm rà, 1 câu/slide có khoảng trống chữa bài.
    """
    doc = docx.Document()
    normal_style = doc.styles['Normal']
    normal_style.paragraph_format.tab_stops.clear_all()

    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Cm(29.7)
    sec.page_height = Cm(16.706)
    sec.top_margin = Cm(1.0)
    sec.bottom_margin = Cm(1.0)
    sec.left_margin = Cm(1.4)
    sec.right_margin = Cm(1.4)
    sec.header_distance = Cm(0.4)
    sec.footer_distance = Cm(0.4)
    sec.start_type = WD_SECTION_START.NEW_PAGE

    usable_w = 26.9  # 29.7 - 2.8 cm

    # SLIDE 1: TRANG TIÊU ĐỀ
    add_para(doc, "**UBND THÀNH PHỐ HUẾ – SỞ GIÁO DỤC VÀ ĐÀO TẠO**", size=20, bold=True,
             space_before=24, space_after=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**KỲ THI CHỌN HỌC SINH GIỎI THÀNH PHỐ THCS**", size=28, bold=True,
             color=COLOR_PRIMARY, space_before=4, space_after=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**MÔN: KHOA HỌC TỰ NHIÊN – NĂM HỌC 2025 – 2026**", size=24, bold=True,
             space_before=4, space_after=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "_Thời gian làm bài: 120 phút  |  Mã đề thi: 1203_", size=20, italic=True,
             space_before=4, space_after=24, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "**Thầy TRẦN VĂN THẠNH – 0777.470.803**", size=20, bold=True,
             color=COLOR_HF_RED, space_before=12, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế",
             size=15, italic=True, space_before=2, space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)

    # PHẦN I: 1 câu/slide (vì các câu HSG khá dài và có hình vẽ, 1 câu/slide cực thoáng dễ nhìn!)
    for idx, q in enumerate(PART1_QUESTIONS):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**I. PHẦN CHUNG – PHẦN I: TRẮC NGHIỆM NHIỀU LỰA CHỌN**",
                     size=16, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=8)
        sz = 20 if len(q.get("bullets", [])) > 0 or "image" in q else 22
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=sz, space_before=4, space_after=6, line_spacing=1.2)
        for b in q.get("bullets", []):
            add_para(doc, b, size=19, left_indent=0.7, space_before=2, space_after=3, line_spacing=1.2)
        if "tail" in q:
            add_para(doc, q["tail"], size=19, space_before=4, space_after=6)
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=8.5, space_before=4, space_after=6)
        render_mcq_options(doc, q["options"], q["correct"], is_teacher=False, size=19, page_width_cm=usable_w)

    # PHẦN II: 1 câu/slide
    for idx, q in enumerate(PART2_QUESTIONS):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**PHẦN II: CÂU TRẮC NGHIỆM ĐÚNG – SAI**",
                     size=16, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        sz = 15 if q["num"] == 1 else 20
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=sz, space_before=2, space_after=4, line_spacing=1.15)
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=6.2, space_before=2, space_after=3)
        for line in q.get("extra_lines", []):
            add_para(doc, line, size=14.5, left_indent=(0.6 if line.startswith("+") else 0.0), space_before=1, space_after=1.5, line_spacing=1.12)
        for stmt, ans in q["items"]:
            render_tf_statement(doc, stmt, ans, is_teacher=False, size=(15 if q["num"] == 1 else 19.5), is_screen=True)

    # PHẦN III: 1 câu/slide
    for idx, q in enumerate(PART3_QUESTIONS):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**PHẦN III: CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN**",
                     size=16, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=6)
        sz = 19 if "image" in q or q.get("has_dna_table") else 22
        add_question_prompt(doc, f"Câu {q['num']}.", q["prompt"], size=sz, space_before=4, space_after=6, line_spacing=1.2)
        if q.get("has_dna_table"):
            build_dna_table(doc, font_size=16.0, col_widths_cm=[3.8, 3.0, 3.0, 3.0, 3.0])
        if "tail" in q:
            add_para(doc, q["tail"], size=19, space_before=6, space_after=6)
        if "image" in q:
            add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=8.0, space_before=4, space_after=6)
        add_para(doc, "**Trả lời:** .................................................................", size=20, space_before=10, space_after=4)

    # II. PHẦN NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI (Tự luận - mỗi câu 1 slide)
    for idx, q in enumerate(ESSAY_QUESTIONS):
        doc.add_page_break()
        if idx == 0:
            add_para(doc, "**II. PHẦN NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI (14,0 ĐIỂM)**",
                     size=16, bold=True, color=COLOR_PRIMARY, space_before=0, space_after=4)
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        r1 = p.add_run(f"Câu {q['num']}. ")
        set_run_style(r1, font_size=18, bold=True)
        r2 = p.add_run(q["score"])
        set_run_style(r2, font_size=18, bold=True, italic=True, color=COLOR_PRIMARY)

        # Cỡ chữ tự động vừa vặn không tràn slide 16:9
        sz_map = {1: 14.5, 2: 16.5, 3: 15.5, 4: 15.0, 5: 16.5, 6: 20.0}
        img_w_map = {2: 10.5, 4: 4.5, 5: 10.0}
        sz = sz_map[q["num"]]
        for pidx, para_txt in enumerate(q["paragraphs"]):
            indent = 0.6 if para_txt.startswith("  +") or para_txt.startswith("  a)") or para_txt.startswith("  b)") else 0.0
            add_para(doc, para_txt.strip(), size=sz, left_indent=indent, space_before=1.5, space_after=2.5, line_spacing=1.15)
            if pidx == 0 and "image" in q:
                add_centered_image(doc, os.path.join(IMG_DIR, q["image"]), width_cm=img_w_map[q["num"]], space_before=3, space_after=3)

    # SLIDE CUỐI: BẢNG ĐÁP ÁN TỔNG HỢP
    doc.add_page_break()
    add_para(doc, "**BẢNG ĐÁP ÁN NHANH – ĐỀ HSG THÀNH PHỐ KHTN 9 (HUẾ 2025 – 2026)**",
             size=20, bold=True, color=COLOR_PRIMARY, space_before=4, space_after=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    summary_lines = [
        "**• PHẦN I (TN Nhiều lựa chọn):**  1–**C**  |  2–**B**  |  3–**C**  |  4–**D**  |  5–**C**  |  6–**A**",
        "**• PHẦN II (TN Đúng / Sai):**",
        "   – Câu 1: **a) Đ  –  b) S  –  c) S  –  d) Đ**",
        "   – Câu 2: **a) Đ  –  b) S  –  c) Đ  –  d) Đ**",
        "   – Câu 3: **a) S  –  b) S  –  c) Đ  –  d) Đ**",
        "**• PHẦN III (Trả lời ngắn):**  1: **0,22**  |  2: **5**  |  3: **10**  |  4: **4,03**  |  5: **1 860**  |  6: **0,99**",
        "**• PHẦN TỰ LUẬN (Năng lượng và sự biến đổi):**",
        "   – Câu 1: 1.1) v~A~/v~B~ ≈ **1,082**;  1.2) v~B~ ≈ **11,58 km/h**, khoảng cách d = **115 m**.",
        "   – Câu 2: a) m~2~ ngập tại **h = 2 cm**, m~1~ ngập tại **h = 4 cm**;  b) **T~2~ = 2 N**.",
        "   – Câu 3: b) **W~0~ = 300 kJ**;  c) **ΔE~ms~ ≈ 165,24 kJ** (xấp xỉ góc nhỏ: **165 kJ**).",
        "   – Câu 4: 4.1) i~gh~ ≈ **35,08°**, ló vuông góc mặt AC (hoặc đáy BC nếu AI < 0,309·AB);  4.2) TKHT, **d~A~ = 9 cm**, **f = 7,2 cm**.",
        "   – Câu 5: a) **I~A~ = 0,4 A**, đèn sáng bình thường;  b) **n = 17 bóng**, **U~2~ ≈ 297,27 V**.",
        "   – Câu 6: **D~x~ = D~n~ · (l~1~ − l~1~'') / (l~1~ − l~1~')**."
    ]
    for line in summary_lines:
        add_para(doc, line, size=16.5, space_before=3, space_after=3, line_spacing=1.18)

    filepath = os.path.join(OUTPUT_DIR, "De_Thi_HSG_KHTN9_TPHue_2025_2026_DayTrenManHinh_16x9.docx")
    doc.save(filepath)
    print(f"[OK] Created: {filepath}")
    return filepath


if __name__ == '__main__':
    generate_a4_docx(is_teacher=False)
    generate_a4_docx(is_teacher=True)
    generate_screen_16x9_docx()
