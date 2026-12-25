# -*- coding: utf-8 -*-
"""
Tạo Đề Ôn Tập Học Kì I - Hóa Học 10 (40 câu trắc nghiệm 4 phương án)
Phạm vi: Chương 1 (14 câu), Chương 2 (14 câu), Chương 3 (12 câu - KHÔNG gồm Liên kết Hydrogen & Tương tác van der Waals).
Bao gồm đầy đủ: Lý thuyết cơ bản/thông hiểu (20 câu), Tính toán (12 câu), Lý thuyết đếm (8 câu).
Chuẩn FORM ĐỀ KIỂM TRA Thầy Trần Văn Thạnh (không dùng Table trong nội dung đề thi).
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_de_kiem_tra import (
    setup_header_footer,
    add_p_border_bottom,
    set_run_style,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX,
)

COLOR_BLACK = RGBColor(0, 0, 0)


def render_text_clean(p, text, base_font="Times New Roman", base_size=10.5,
                      base_bold=False, base_italic=False, base_color=None):
    """
    Render văn bản giàu định dạng:
      *text*  -> in đậm (giữ màu base_color, không tự đổi sang đỏ)
      _text_  -> in nghiêng
      ~text~  -> chỉ số dưới (Subscript)
      ^text^  -> chỉ số trên (Superscript)
    """
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^|\*[^\*]+\*|_[^_]+_)', text)
    for token in tokens:
        if not token:
            continue
        is_bold = base_bold
        is_italic = base_italic
        is_sub = False
        is_sup = False
        content = token

        if token.startswith('*') and token.endswith('*'):
            is_bold = True
            content = token[1:-1]
        elif token.startswith('_') and token.endswith('_'):
            is_italic = True
            content = token[1:-1]
        elif token.startswith('~') and token.endswith('~'):
            is_sub = True
            content = token[1:-1]
        elif token.startswith('^') and token.endswith('^'):
            is_sup = True
            content = token[1:-1]

        run = p.add_run(content)
        set_run_style(
            run,
            font_name=base_font,
            font_size=base_size,
            bold=is_bold,
            italic=is_italic,
            subscript=is_sub,
            superscript=is_sup,
            color=base_color,
        )


def build_title_block_clean(doc, is_teacher=False):
    """Khối tiêu đề đề thi chuẩn FORM ĐỀ KIỂM TRA (dùng Tab Stop phải 18.0 cm, không dùng bảng)."""
    num_pages = "08" if is_teacher else "04"
    headers_data = [
        ("LỚP HÓA THẦY TRẦN VĂN THẠNH", "ĐỀ ÔN TẬP KIỂM TRA HỌC KÌ I", 10, True, 11, True),
        ("TÀI LIỆU ÔN TẬP CHƯƠNG 1, 2, 3", "MÔN: HOÁ HỌC - LỚP 10", 10, True, 11, True),
        (f"(Đề gồm 40 câu trắc nghiệm - {num_pages} trang)", "Thời gian làm bài: 50 phút | MÃ ĐỀ: 101", 9.5, False, 10, True),
    ]
    for l_text, r_text, l_size, l_bold, r_size, r_bold in headers_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)

        rl = p.add_run(l_text)
        set_run_style(rl, font_size=l_size, bold=l_bold, italic=(not l_bold))
        p.add_run("\t")
        rr = p.add_run(r_text)
        set_run_style(rr, font_size=r_size, bold=r_bold, italic=(not r_bold))

    if is_teacher:
        p_gv = doc.add_paragraph()
        p_gv.paragraph_format.space_before = Pt(2)
        p_gv.paragraph_format.space_after = Pt(2)
        p_gv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rgv = p_gv.add_run("(BẢN GIÁO VIÊN -- CÓ LỜI GIẢI CHI TIẾT)")
        set_run_style(rgv, font_size=11, bold=True, color=COLOR_CORRECT)

    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(2)
    render_text_clean(
        p_info,
        "*Họ, tên thí sinh:* ............................................................ *Lớp:* ............. *Số báo danh:* .............",
        base_size=10.5,
    )

    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(0)
    p_note.paragraph_format.space_after = Pt(3)
    render_text_clean(
        p_note,
        "_(Cho biết nguyên tử khối: H = 1; Li = 7; C = 12; N = 14; O = 16; F = 19; Na = 23; Mg = 24; Al = 27; Si = 28; P = 31; S = 32; Cl = 35,5; K = 39; Ca = 40; Cu = 64; Zn = 65,38)._",
        base_size=9.5,
        base_italic=True,
    )

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def add_section_header_clean(doc, title, subtitle=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    render_text_clean(p, title, base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY)
    if subtitle:
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(4)
        render_text_clean(p2, subtitle, base_size=10.5, base_italic=True)


def render_single_option_clean(p, label, text, is_correct=False, is_teacher=False, base_size=10.5):
    if is_teacher and is_correct:
        r_lbl = p.add_run(f"{label}. ")
        set_run_style(r_lbl, font_size=base_size, bold=True, color=COLOR_CORRECT)
        render_text_clean(p, text, base_size=base_size, base_bold=True, base_color=COLOR_CORRECT)
    else:
        r_lbl = p.add_run(f"{label}. ")
        set_run_style(r_lbl, font_size=base_size, bold=True, color=None)
        render_text_clean(p, text, base_size=base_size, base_bold=False, base_color=None)


def render_options_clean(doc, opts_dict, correct_key, is_teacher=False):
    labels = ["A", "B", "C", "D"]
    clean_lens = [len(re.sub(r'[*_~^]', '', f"{k}. {opts_dict[k]}")) for k in labels]
    max_len = max(clean_lens)

    if max_len <= 18:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(4.5), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(13.5), WD_TAB_ALIGNMENT.LEFT)
        for idx, k in enumerate(labels):
            if idx > 0:
                p.add_run("\t")
            render_single_option_clean(p, k, opts_dict[k], is_correct=(k == correct_key), is_teacher=is_teacher)
    elif max_len <= 38:
        for pair in [("A", "B"), ("C", "D")]:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1.5 if pair == ("A", "B") else 2.5)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
            render_single_option_clean(p, pair[0], opts_dict[pair[0]], is_correct=(pair[0] == correct_key), is_teacher=is_teacher)
            p.add_run("\t")
            render_single_option_clean(p, pair[1], opts_dict[pair[1]], is_correct=(pair[1] == correct_key), is_teacher=is_teacher)
    else:
        for idx, k in enumerate(labels):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1 if idx < 3 else 2.5)
            p.paragraph_format.line_spacing = 1.15
            render_single_option_clean(p, k, opts_dict[k], is_correct=(k == correct_key), is_teacher=is_teacher)


def render_question(doc, q_num, q, is_teacher=False):
    lines = q["stem"].strip().split("\n")
    p0 = doc.add_paragraph()
    p0.paragraph_format.space_before = Pt(3)
    p0.paragraph_format.space_after = Pt(1.5)
    p0.paragraph_format.line_spacing = 1.15
    r_lbl = p0.add_run(f"Câu {q_num}. ")
    set_run_style(r_lbl, font_size=10.5, bold=True)
    render_text_clean(p0, lines[0].strip(), base_size=10.5)

    for extra_line in lines[1:]:
        txt = extra_line.strip()
        if not txt:
            continue
        p_ext = doc.add_paragraph()
        p_ext.paragraph_format.space_before = Pt(0.5)
        p_ext.paragraph_format.space_after = Pt(1)
        p_ext.paragraph_format.line_spacing = 1.15
        if re.match(r'^(\(\d+\)|\([a-z]\))', txt):
            p_ext.paragraph_format.left_indent = Cm(0.5)
        render_text_clean(p_ext, txt, base_size=10.5)

    render_options_clean(doc, q["options"], q["answer"], is_teacher=is_teacher)

    if is_teacher:
        p_head = doc.add_paragraph()
        p_head.paragraph_format.left_indent = Cm(0.4)
        p_head.paragraph_format.space_before = Pt(2)
        p_head.paragraph_format.space_after = Pt(1)
        render_text_clean(p_head, "► Lời giải chi tiết:", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

        for sline in q["solution"].strip().split("\n"):
            sline = sline.strip()
            if not sline:
                continue
            p_s = doc.add_paragraph()
            p_s.paragraph_format.left_indent = Cm(0.8)
            p_s.paragraph_format.space_before = Pt(0.5)
            p_s.paragraph_format.space_after = Pt(1)
            p_s.paragraph_format.line_spacing = 1.12
            render_text_clean(p_s, sline, base_size=10)


def render_answer_key_no_table(doc, questions):
    """Bảng đáp án rút gọn ở cuối bản Giáo viên dùng Tab Stops (KHÔNG dùng Table)."""
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    render_text_clean(p_title, "BẢNG ĐÁP ÁN TỔNG HỢP (40 CÂU)", base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY)

    # 8 hàng × 5 cột, Tab stops cách đều 3.6 cm
    for row_start in range(0, len(questions), 5):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        for col in range(1, 5):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(col * 3.6), WD_TAB_ALIGNMENT.LEFT)
        for offset in range(5):
            idx = row_start + offset
            if idx >= len(questions):
                break
            if offset > 0:
                p.add_run("\t")
            r_num = p.add_run(f"Câu {idx + 1:02d}: ")
            set_run_style(r_num, font_size=10.5, bold=True)
            r_ans = p.add_run(questions[idx]["answer"])
            set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)


# ==============================================================================
# DỮ LIỆU 40 CÂU HỎI ÔN TẬP HỌC KÌ I – HÓA HỌC 10 (CHƯƠNG 1, 2, 3)
# KHÔNG bao gồm bài Liên kết Hydrogen và Tương tác van der Waals
# ==============================================================================

QUESTIONS = [
    # ==================== CHƯƠNG 1: CẤU TẠO NGUYÊN TỬ (14 câu: 1 -> 14) ====================
    {
        "ch": "C1", "type": "LT",
        "stem": "Phát biểu nào sau đây *không đúng* về cấu tạo nguyên tử?",
        "options": {
            "A": "Nguyên tử có cấu trúc đặc khít, gồm vỏ nguyên tử và hạt nhân nguyên tử.",
            "B": "Nguyên tử được cấu thành từ các hạt cơ bản là proton, neutron và electron.",
            "C": "Hầu hết hạt nhân nguyên tử được cấu thành từ các hạt proton và neutron.",
            "D": "Vỏ nguyên tử được cấu thành từ các hạt electron mang điện tích âm.",
        },
        "answer": "A",
        "solution": (
            "Nguyên tử có cấu trúc *rỗng* (không phải đặc khít): hạt nhân có kích thước vô cùng nhỏ nằm ở tâm, "
            "còn các electron chuyển động xung quanh trong không gian rộng lớn hơn nhiều so với kích thước hạt nhân.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Fluorine và hợp chất của nó được sử dụng làm chất chống sâu răng, chất cách điện, vật liệu chống dính,... Nguyên tử fluorine có 9 electron và số khối bằng 19. Tổng số hạt proton, neutron và electron trong một nguyên tử fluorine là",
        "options": {
            "A": "19.",
            "B": "28.",
            "C": "30.",
            "D": "32.",
        },
        "answer": "B",
        "solution": (
            "Trong nguyên tử fluorine trung hòa về điện: p = e = 9.\n"
            "Số khối A = p + n = 19 ⇒ n = 19 – 9 = 10.\n"
            "Tổng số hạt cơ bản trong nguyên tử fluorine là: p + e + n = 9 + 9 + 10 = 28.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Cho ba nguyên tử có kí hiệu lần lượt là ^26^~13~X, ^26^~12~Y và ^24^~12~Z. Phát biểu nào sau đây *đúng*?",
        "options": {
            "A": "X và Y là các đồng vị của cùng một nguyên tố hóa học.",
            "B": "X, Y và Z là các đồng vị của cùng một nguyên tố hóa học.",
            "C": "Y và Z là các đồng vị của cùng một nguyên tố hóa học.",
            "D": "X và Z có cùng số neutron trong hạt nhân.",
        },
        "answer": "C",
        "solution": (
            "Đồng vị là những nguyên tử có cùng số proton (Z) nhưng khác nhau về số neutron (N) nên khác nhau về số khối (A).\n"
            "Ta có: Y và Z đều có Z = 12 nhưng số khối khác nhau (26 và 24) ⇒ Y và Z là đồng vị của cùng một nguyên tố.\n"
            "Số neutron của X là 26 – 13 = 13; của Z là 24 – 12 = 12 (khác nhau).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Phát biểu nào sau đây *đúng* về năng lượng của electron trong nguyên tử?",
        "options": {
            "A": "Các electron trong cùng một lớp có mức năng lượng bằng nhau.",
            "B": "Các electron trên cùng một phân lớp có mức năng lượng bằng nhau.",
            "C": "Các electron ở các phân lớp 1s, 2s, 3s có mức năng lượng bằng nhau.",
            "D": "Những electron ở lớp ngoài cùng có mức năng lượng thấp nhất.",
        },
        "answer": "B",
        "solution": (
            "Các electron thuộc cùng một lớp có mức năng lượng *gần bằng nhau*, còn các electron thuộc cùng một phân lớp mới có mức năng lượng *bằng nhau*.\n"
            "Electron ở lớp càng gần hạt nhân (như lớp K, phân lớp 1s) có mức năng lượng càng thấp.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Lớp electron có số electron tối đa gọi là lớp electron bão hòa. Tổng số electron tối đa có trong lớp M (n = 3) là",
        "options": {
            "A": "18.",
            "B": "8.",
            "C": "10.",
            "D": "32.",
        },
        "answer": "A",
        "solution": (
            "Số electron tối đa trong lớp thứ n (với n ≤ 4) là 2n^2^.\n"
            "Với lớp M (n = 3): số electron tối đa = 2 × 3^2^ = 18 electron (gồm 3s^2^, 3p^6^, 3d^10^).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Nguyên tử của nguyên tố X có tổng số electron trong các phân lớp s là 6 và tổng số electron ở lớp ngoài cùng là 7. Nguyên tố X là",
        "options": {
            "A": "P (Z = 15).",
            "B": "S (Z = 16).",
            "C": "Cl (Z = 17).",
            "D": "F (Z = 9).",
        },
        "answer": "C",
        "solution": (
            "Nguyên tử X có tổng số electron ở các phân lớp s là 6 ⇒ có các phân lớp 1s^2^, 2s^2^, 3s^2^ (lớp ngoài cùng là lớp thứ 3).\n"
            "Vì lớp ngoài cùng (n = 3) có 7 electron nên cấu hình lớp ngoài cùng là 3s^2^3p^5^.\n"
            "Cấu hình đầy đủ của X: 1s^2^2s^2^2p^6^3s^2^3p^5^ ⇒ Z = 17 (Cl).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Phổ khối lượng của một mẫu lithium cho thấy nó chứa hai đồng vị là ^6^Li và ^7^Li với tỉ lệ phần trăm số nguyên tử lần lượt là 7,42% và 92,58%. Nguyên tử khối trung bình của mẫu lithium này (làm tròn đến hàng phần trăm) là",
        "options": {
            "A": "6,07.",
            "B": "6,50.",
            "C": "6,90.",
            "D": "6,93.",
        },
        "answer": "D",
        "solution": (
            "Nguyên tử khối trung bình của lithium:\n"
            "A~tb~(Li) = (6 × 7,42 + 7 × 92,58) / 100 = (44,52 + 648,06) / 100 = 6,9258 ≈ 6,93.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Trong tự nhiên, nguyên tố đồng (Cu) có hai đồng vị bền là ^63^Cu và ^65^Cu. Biết nguyên tử khối trung bình của Cu là 63,54. Thành phần phần trăm số nguyên tử của đồng vị ^63^Cu là",
        "options": {
            "A": "27%.",
            "B": "50%.",
            "C": "54%.",
            "D": "73%.",
        },
        "answer": "D",
        "solution": (
            "Gọi x (%) là phần trăm số nguyên tử của đồng vị ^63^Cu ⇒ phần trăm số nguyên tử của ^65^Cu là (100 – x) (%).\n"
            "Ta có phương trình: [63x + 65(100 – x)] / 100 = 63,54\n"
            "⇔ 6500 – 2x = 6354 ⇔ 2x = 146 ⇔ x = 73 (%).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Nguyên tử của nguyên tố X có tổng số hạt cơ bản (proton, neutron, electron) là 46, trong đó số hạt mang điện nhiều hơn số hạt không mang điện là 14. Số khối của nguyên tử X là",
        "options": {
            "A": "27.",
            "B": "31.",
            "C": "32.",
            "D": "35.",
        },
        "answer": "B",
        "solution": (
            "Gọi Z là số proton (= số electron) và N là số neutron của nguyên tử X.\n"
            "Theo đề bài ta có hệ phương trình:\n"
            "2Z + N = 46 và 2Z – N = 14\n"
            "Giải hệ thu được: 4Z = 60 ⇒ Z = 15; N = 46 – 30 = 16.\n"
            "Số khối của X: A = Z + N = 15 + 16 = 31.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Oxide Y có công thức là X~2~O. Tổng số hạt cơ bản trong phân tử Y là 92, trong đó số hạt mang điện nhiều hơn số hạt không mang điện là 28. Biết nguyên tử oxygen là ^16^~8~O. Nguyên tố X là",
        "options": {
            "A": "K (Z = 19).",
            "B": "Mg (Z = 12).",
            "C": "Na (Z = 11).",
            "D": "Ca (Z = 20).",
        },
        "answer": "C",
        "solution": (
            "Trong phân tử X~2~O, gọi Z~X~, N~X~ là số proton và neutron của X; nguyên tử ^16^~8~O có Z~O~ = 8, N~O~ = 8.\n"
            "Tổng số hạt mang điện: 2(2Z~X~) + 2Z~O~ = 4Z~X~ + 16.\n"
            "Tổng số hạt không mang điện: 2N~X~ + N~O~ = 2N~X~ + 8.\n"
            "Ta có hệ:\n"
            "(4Z~X~ + 16) + (2N~X~ + 8) = 92  (1)\n"
            "(4Z~X~ + 16) – (2N~X~ + 8) = 28  (2)\n"
            "Cộng (1) và (2): 2(4Z~X~ + 16) = 120 ⇒ 4Z~X~ + 16 = 60 ⇒ 4Z~X~ = 44 ⇒ Z~X~ = 11 (Na).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Ở 25^o^C, nguyên tử kẽm (Zn) có bán kính là 0,138 nm và khối lượng mol nguyên tử là 65,38 g/mol. Biết trong tinh thể, các nguyên tử Zn là những hình cầu chiếm 74% thể tích tinh thể, phần còn lại là khe rỗng. Cho π = 3,14 và N~A~ = 6,02.10^23^ mol^-1^. Khối lượng riêng của tinh thể Zn (theo g/cm^3^, làm tròn đến hàng phần trăm) là",
        "options": {
            "A": "8,96.",
            "B": "11,34.",
            "C": "7,30.",
            "D": "7,87.",
        },
        "answer": "C",
        "solution": (
            "Đổi đơn vị bán kính: r = 0,138 nm = 0,138 × 10^-7^ cm = 1,38 × 10^-8^ cm.\n"
            "Thể tích của 1 nguyên tử Zn: V~1nt~ = (4/3) × π × r^3^ = (4/3) × 3,14 × (1,38 × 10^-8^)^3^ ≈ 1,1003 × 10^-23^ cm^3^.\n"
            "Thể tích tinh thể ứng với 1 nguyên tử Zn: V~tt~ = V~1nt~ / 0,74 ≈ 1,4869 × 10^-23^ cm^3^.\n"
            "Khối lượng của 1 nguyên tử Zn: m~1nt~ = 65,38 / (6,02 × 10^23^) ≈ 1,08605 × 10^-22^ g.\n"
            "Khối lượng riêng của tinh thể Zn: D = m~1nt~ / V~tt~ = (1,08605 × 10^-22^) / (1,4869 × 10^-23^) ≈ 7,30 g/cm^3^.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "LTD",
        "stem": (
            "Cho các phát biểu sau về thành phần nguyên tử và đồng vị:\n"
            "(1) Trong một nguyên tử luôn có số hạt proton bằng số hạt neutron.\n"
            "(2) Tổng số hạt proton và số hạt neutron trong hạt nhân được gọi là số khối.\n"
            "(3) Điện tích hạt nhân của nguyên tử có 26 proton là +26.\n"
            "(4) Nguyên tử ^39^~19~K có 20 neutron trong hạt nhân.\n"
            "(5) Các đồng vị của cùng một nguyên tố hóa học có cùng số khối.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "2.",
            "B": "3.",
            "C": "4.",
            "D": "5.",
        },
        "answer": "B",
        "solution": (
            "Xét từng phát biểu:\n"
            "(1) Sai – Trong nguyên tử luôn có số proton bằng số electron, còn số neutron có thể khác số proton (ví dụ ^23^~11~Na có 11p, 12n).\n"
            "(2) Đúng – Số khối A = Z + N.\n"
            "(3) Đúng – Nguyên tử có Z = 26 có điện tích hạt nhân là +26.\n"
            "(4) Đúng – Số neutron của ^39^~19~K là N = 39 – 19 = 20.\n"
            "(5) Sai – Các đồng vị có cùng số proton nhưng khác số neutron nên khác nhau về số khối.\n"
            "Có 3 phát biểu đúng là (2), (3), (4).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "LTD",
        "stem": (
            "Cho các phát biểu sau về cấu trúc lớp vỏ electron nguyên tử:\n"
            "(1) Theo mô hình hiện đại, các electron chuyển động xung quanh hạt nhân theo những quỹ đạo tròn hay bầu dục xác định.\n"
            "(2) Những electron ở lớp gần hạt nhân nhất có mức năng lượng thấp nhất.\n"
            "(3) Theo nguyên lí Pauli, mỗi orbital nguyên tử chứa tối đa 2 electron có chiều tự quay ngược nhau.\n"
            "(4) Số electron tối đa trong lớp N (n = 4) là 18.\n"
            "(5) Phân lớp d có 5 orbital và chứa tối đa 10 electron.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "2.",
            "B": "1.",
            "C": "3.",
            "D": "4.",
        },
        "answer": "C",
        "solution": (
            "Xét từng phát biểu:\n"
            "(1) Sai – Theo mô hình hiện đại, electron chuyển động rất nhanh xung quanh hạt nhân không theo quỹ đạo xác định.\n"
            "(2) Đúng – Lớp K gần hạt nhân nhất có năng lượng thấp nhất.\n"
            "(3) Đúng – Nội dung nguyên lí Pauli.\n"
            "(4) Sai – Lớp N (n = 4) chứa tối đa 2 × 4^2^ = 32 electron.\n"
            "(5) Đúng – Phân lớp d gồm 5 AO, chứa tối đa 5 × 2 = 10 electron.\n"
            "Có 3 phát biểu đúng là (2), (3), (5).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "LTD",
        "stem": "Có bao nhiêu nguyên tố hóa học (có Z ≤ 30) mà nguyên tử ở trạng thái cơ bản có phân lớp electron ngoài cùng là 4s^1^?",
        "options": {
            "A": "3.",
            "B": "1.",
            "C": "2.",
            "D": "4.",
        },
        "answer": "A",
        "solution": (
            "Các nguyên tố có Z ≤ 30 có phân lớp electron lớp ngoài cùng là 4s^1^ gồm 3 nguyên tố:\n"
            "• K (Z = 19): [Ar]4s^1^.\n"
            "• Cr (Z = 24): [Ar]3d^5^4s^1^ (cấu hình bán bão hòa phân lớp 3d bền vững).\n"
            "• Cu (Z = 29): [Ar]3d^10^4s^1^ (cấu hình bão hòa phân lớp 3d bền vững).\n"
            "→ Chọn đáp án *A*."
        ),
    },

    # ==================== CHƯƠNG 2: BẢNG TUẦN HOÀN (14 câu: 15 -> 28) ====================
    {
        "ch": "C2", "type": "LT",
        "stem": "Bảng tuần hoàn các nguyên tố hóa học hiện đại *không* áp dụng nguyên tắc sắp xếp nào sau đây?",
        "options": {
            "A": "Các nguyên tố được sắp xếp theo chiều tăng dần điện tích hạt nhân nguyên tử.",
            "B": "Các nguyên tố được sắp xếp theo chiều tăng dần khối lượng nguyên tử.",
            "C": "Các nguyên tố có cùng số lớp electron trong nguyên tử được xếp thành một hàng.",
            "D": "Các nguyên tố có cùng số electron hóa trị trong nguyên tử được xếp thành một cột.",
        },
        "answer": "B",
        "solution": (
            "Bảng tuần hoàn hiện đại sắp xếp các nguyên tố theo chiều tăng dần *điện tích hạt nhân nguyên tử (Z)*, "
            "không sắp xếp theo chiều tăng dần khối lượng nguyên tử (đó là nguyên tắc ban đầu của Mendeleev).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Nguyên tử của nguyên tố A và B có phân lớp electron có mức năng lượng cao nhất lần lượt là 3d^6^ và 3p^2^. Trong bảng tuần hoàn, vị trí của A và B lần lượt là",
        "options": {
            "A": "chu kì 4, nhóm VIA và chu kì 3, nhóm IVA.",
            "B": "chu kì 4, nhóm VIB và chu kì 3, nhóm IIIA.",
            "C": "chu kì 3, nhóm VIIIB và chu kì 3, nhóm IVA.",
            "D": "chu kì 4, nhóm VIIIB và chu kì 3, nhóm IVA.",
        },
        "answer": "D",
        "solution": (
            "• Nguyên tố A có mức năng lượng cao nhất 3d^6^ ⇒ cấu hình electron: 1s^2^2s^2^2p^6^3s^2^3p^6^3d^6^4s^2^ (Z = 26, Fe).\n"
            "  A có 4 lớp electron (chu kì 4), là nguyên tố d có 6 + 2 = 8 electron hóa trị ⇒ thuộc nhóm VIIIB.\n"
            "• Nguyên tố B có mức năng lượng cao nhất 3p^2^ ⇒ cấu hình electron: 1s^2^2s^2^2p^6^3s^2^3p^2^ (Z = 14, Si).\n"
            "  B có 3 lớp electron (chu kì 3), là nguyên tố p có 4 electron lớp ngoài cùng ⇒ thuộc nhóm IVA.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Trong một chu kì, theo chiều tăng của điện tích hạt nhân nguyên tử (trừ nhóm khí hiếm), xu hướng biến đổi nào sau đây *đúng*?",
        "options": {
            "A": "Bán kính nguyên tử giảm, độ âm điện tăng.",
            "B": "Bán kính nguyên tử và độ âm điện đều tăng.",
            "C": "Bán kính nguyên tử tăng, độ âm điện giảm.",
            "D": "Bán kính nguyên tử và độ âm điện đều giảm.",
        },
        "answer": "A",
        "solution": (
            "Trong một chu kì, theo chiều tăng của điện tích hạt nhân Z: số lớp electron không đổi, lực hút của hạt nhân với electron lớp ngoài cùng tăng "
            "⇒ bán kính nguyên tử *giảm dần*, khả năng hút electron tăng ⇒ độ âm điện *tăng dần*.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Cho các nguyên tố: K (Z = 19), N (Z = 7), Si (Z = 14), Mg (Z = 12). Dãy gồm các nguyên tố được sắp xếp theo chiều *giảm dần* bán kính nguyên tử từ trái sang phải là",
        "options": {
            "A": "N, Si, Mg, K.",
            "B": "K, Mg, Si, N.",
            "C": "K, Mg, N, Si.",
            "D": "Mg, K, Si, N.",
        },
        "answer": "B",
        "solution": (
            "Xác định vị trí các nguyên tố:\n"
            "• K (Z = 19): chu kì 4, nhóm IA (4 lớp electron).\n"
            "• Mg (Z = 12): chu kì 3, nhóm IIA; Si (Z = 14): chu kì 3, nhóm IVA (3 lớp electron).\n"
            "• N (Z = 7): chu kì 2, nhóm VA (2 lớp electron).\n"
            "Số lớp càng nhiều thì bán kính càng lớn; trong cùng chu kì 3, Z tăng nên bán kính giảm (Mg > Si).\n"
            "Thứ tự giảm dần bán kính nguyên tử: K > Mg > Si > N.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Phát biểu nào sau đây *không đúng* về xu hướng biến đổi tính chất trong bảng tuần hoàn?",
        "options": {
            "A": "Trong bảng tuần hoàn, fluorine (F) là nguyên tố có độ âm điện lớn nhất.",
            "B": "Bán kính nguyên tử của các nguyên tố trong cùng một chu kì có xu hướng giảm từ trái sang phải.",
            "C": "Trong bảng tuần hoàn, khi điện tích hạt nhân tăng lên thì độ âm điện luôn tăng lên.",
            "D": "Trong một nhóm A (trừ nhóm VIIIA), tính kim loại tăng dần từ trên xuống dưới.",
        },
        "answer": "C",
        "solution": (
            "Phát biểu C sai vì độ âm điện biến đổi *tuần hoàn*, không luôn tăng theo chiều tăng của điện tích hạt nhân. "
            "Cụ thể, trong cùng một nhóm A, khi điện tích hạt nhân tăng (từ trên xuống dưới) thì độ âm điện lại *giảm dần*.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Nguyên tử của nguyên tố R có cấu hình electron là 1s^2^2s^2^2p^6^3s^2^3p^2^. Công thức oxide cao nhất của R là",
        "options": {
            "A": "RO~3~.",
            "B": "R~2~O~3~.",
            "C": "R~2~O.",
            "D": "RO~2~.",
        },
        "answer": "D",
        "solution": (
            "Nguyên tử R có 4 electron lớp ngoài cùng (3s^2^3p^2^) ⇒ R thuộc nhóm IVA.\n"
            "Hóa trị cao nhất của R với oxygen bằng số thứ tự nhóm (IV) ⇒ công thức oxide cao nhất là RO~2~ (cụ thể là SiO~2~).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Cho số hiệu nguyên tử của các nguyên tố: Mg (Z = 12), Al (Z = 13), K (Z = 19), Ca (Z = 20). Tính base của các oxide tăng dần theo thứ tự nào sau đây?",
        "options": {
            "A": "K~2~O, Al~2~O~3~, MgO, CaO.",
            "B": "Al~2~O~3~, MgO, CaO, K~2~O.",
            "C": "MgO, CaO, Al~2~O~3~, K~2~O.",
            "D": "CaO, Al~2~O~3~, K~2~O, MgO.",
        },
        "answer": "B",
        "solution": (
            "So sánh tính kim loại:\n"
            "• Cùng chu kì 3: Al < Mg.\n"
            "• Cùng nhóm IIA: Mg < Ca.\n"
            "• Cùng chu kì 4: Ca < K.\n"
            "Suy ra tính kim loại tăng dần: Al < Mg < Ca < K ⇒ tính base của các oxide tăng dần: Al~2~O~3~ < MgO < CaO < K~2~O.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Nguyên tố T có phân lớp electron ngoài cùng là 3p^4^. Phát biểu nào sau đây *sai*?",
        "options": {
            "A": "T thuộc nhóm IVA trong bảng tuần hoàn các nguyên tố hóa học.",
            "B": "Hydroxide ứng với hóa trị cao nhất của T có công thức là H~2~TO~4~.",
            "C": "Oxide ứng với hóa trị cao nhất của T là TO~3~, thuộc loại acidic oxide.",
            "D": "Độ âm điện của T lớn hơn so với phosphorus (Z = 15).",
        },
        "answer": "A",
        "solution": (
            "Cấu hình electron của T: 1s^2^2s^2^2p^6^3s^2^3p^4^ (Z = 16, S) ⇒ T có 6 electron lớp ngoài cùng nên thuộc *nhóm VIA* (không phải nhóm IVA).\n"
            "Các phát biểu B, C, D đều đúng: oxide cao nhất SO~3~ (acidic oxide), hydroxide cao nhất H~2~SO~4~, cùng chu kì 3 nên χ(S) > χ(P).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "TT",
        "stem": "X và Y là hai nguyên tố kế tiếp nhau trong một chu kì của bảng tuần hoàn (Z~X~ < Z~Y~). Tổng số hạt mang điện trong hai nguyên tử X và Y là 50. Vị trí của X và Y trong bảng tuần hoàn lần lượt thuộc",
        "options": {
            "A": "nhóm IIIA và IIA, chu kì 3.",
            "B": "nhóm IIIA và IIA, chu kì 2.",
            "C": "nhóm IIA và IIIA, chu kì 3.",
            "D": "nhóm IIA và IIIA, chu kì 2.",
        },
        "answer": "C",
        "solution": (
            "Tổng số hạt mang điện trong 2 nguyên tử X và Y: 2Z~X~ + 2Z~Y~ = 50 ⇒ Z~X~ + Z~Y~ = 25.\n"
            "Vì X, Y kế tiếp nhau trong cùng một chu kì (Z~X~ < Z~Y~) nên Z~Y~ – Z~X~ = 1.\n"
            "Giải hệ thu được: Z~X~ = 12 (Mg: 1s^2^2s^2^2p^6^3s^2^ – chu kì 3, nhóm IIA) và Z~Y~ = 13 (Al: 1s^2^2s^2^2p^6^3s^2^3p^1^ – chu kì 3, nhóm IIIA).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C2", "type": "TT",
        "stem": "Ion X^2+^ có tổng số hạt cơ bản là 58. Trong nguyên tử X, số hạt mang điện nhiều hơn số hạt không mang điện là 20. Vị trí của X trong bảng tuần hoàn là",
        "options": {
            "A": "ô số 20, chu kì 4, nhóm IIIA.",
            "B": "ô số 20, chu kì 3, nhóm IIA.",
            "C": "ô số 19, chu kì 4, nhóm IA.",
            "D": "ô số 20, chu kì 4, nhóm IIA.",
        },
        "answer": "D",
        "solution": (
            "Ion X^2+^ được tạo thành khi nguyên tử X nhường đi 2 electron ⇒ tổng số hạt trong X^2+^ là (2Z + N) – 2 = 58 ⇒ 2Z + N = 60.\n"
            "Trong nguyên tử X: 2Z – N = 20.\n"
            "Cộng hai phương trình: 4Z = 80 ⇒ Z = 20 (Ca).\n"
            "Cấu hình electron của Ca (Z = 20): 1s^2^2s^2^2p^6^3s^2^3p^6^4s^2^ ⇒ ô số 20, chu kì 4, nhóm IIA.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C2", "type": "TT",
        "stem": "Một nguyên tố R thuộc nhóm VA trong bảng tuần hoàn. Trong oxide cao nhất của R, nguyên tố oxygen chiếm 74,07% về khối lượng. Nguyên tố R là",
        "options": {
            "A": "N (M = 14).",
            "B": "Si (M = 28).",
            "C": "P (M = 31).",
            "D": "S (M = 32).",
        },
        "answer": "A",
        "solution": (
            "R thuộc nhóm VA ⇒ công thức oxide cao nhất là R~2~O~5~.\n"
            "Phần trăm khối lượng của oxygen trong R~2~O~5~:\n"
            "%m~O~ = (5 × 16) / (2M~R~ + 80) × 100% = 74,07%\n"
            "⇒ 2M~R~ + 80 = 80 / 0,7407 ≈ 108 ⇒ 2M~R~ = 28 ⇒ M~R~ = 14 (Nitrogen, N).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "TT",
        "stem": "Nguyên tố Y là phi kim thuộc chu kì 3, có công thức oxide cao nhất là Y~2~O~7~. Nguyên tố Y tạo với kim loại M hợp chất có công thức MY, trong đó M chiếm 52,35% về khối lượng. Kim loại M là",
        "options": {
            "A": "Na.",
            "B": "K.",
            "C": "Mg.",
            "D": "Ca.",
        },
        "answer": "B",
        "solution": (
            "Oxide cao nhất là Y~2~O~7~ ⇒ Y thuộc nhóm VIIA; kết hợp Y ở chu kì 3 ⇒ Y là Chlorine (Cl, M = 35,5).\n"
            "Trong hợp chất MCl, ta có:\n"
            "%m~M~ = M / (M + 35,5) × 100% = 52,35%\n"
            "⇒ M = 0,5235M + 18,58425 ⇒ 0,4765M = 18,58425 ⇒ M = 39 (Potassium, K).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LTD",
        "stem": "Cho các nguyên tố có số hiệu nguyên tử sau: Mg (Z = 12), K (Z = 19), P (Z = 15), F (Z = 9), Na (Z = 11), N (Z = 7), Cl (Z = 17). Có bao nhiêu nguyên tố thuộc *chu kì 3* trong bảng tuần hoàn?",
        "options": {
            "A": "4.",
            "B": "3.",
            "C": "5.",
            "D": "2.",
        },
        "answer": "A",
        "solution": (
            "Các nguyên tố thuộc chu kì 3 có 3 lớp electron (11 ≤ Z ≤ 18), gồm:\n"
            "Na (Z = 11), Mg (Z = 12), P (Z = 15) và Cl (Z = 17) ⇒ có *4* nguyên tố.\n"
            "(F và N thuộc chu kì 2; K thuộc chu kì 4).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "LTD",
        "stem": (
            "Sulfur (S) là nguyên tố thuộc chu kì 3, nhóm VIA của bảng tuần hoàn. Cho các phát biểu sau về sulfur:\n"
            "(1) Nguyên tử S có 3 lớp electron và có 10 electron thuộc các phân lớp p.\n"
            "(2) Nguyên tử S có 6 electron hóa trị.\n"
            "(3) Công thức oxide cao nhất của S là SO~3~ và là acidic oxide.\n"
            "(4) Tính phi kim của S mạnh hơn oxygen (Z = 8).\n"
            "(5) Hydroxide ứng với hóa trị cao nhất của S là H~2~SO~4~ và có tính acid mạnh.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "2.",
            "B": "3.",
            "C": "4.",
            "D": "5.",
        },
        "answer": "C",
        "solution": (
            "Cấu hình electron của S (Z = 16): 1s^2^2s^2^2p^6^3s^2^3p^4^.\n"
            "(1) Đúng – Có 3 lớp electron; tổng electron phân lớp p = 6 + 4 = 10.\n"
            "(2) Đúng – Thuộc nhóm VIA nên có 6 electron hóa trị.\n"
            "(3) Đúng – Oxide cao nhất là SO~3~ (acidic oxide).\n"
            "(4) Sai – Trong cùng nhóm VIA, đi từ trên xuống dưới tính phi kim giảm nên tính phi kim của O mạnh hơn S.\n"
            "(5) Đúng – H~2~SO~4~ là acid mạnh.\n"
            "Có 4 phát biểu đúng là (1), (2), (3), (5).\n"
            "→ Chọn đáp án *C*."
        ),
    },

    # ==================== CHƯƠNG 3: LIÊN KẾT HÓA HỌC (12 câu: 29 -> 40) ====================
    # (KHÔNG gồm bài Liên kết Hydrogen & Tương tác van der Waals)
    {
        "ch": "C3", "type": "LT",
        "stem": "Theo quy tắc octet, khi hình thành liên kết hóa học, các nguyên tử nguyên tố nhóm A có xu hướng nhường, nhận hoặc góp chung electron để đạt tới cấu hình electron bền vững của",
        "options": {
            "A": "nguyên tử kim loại kiềm gần kề.",
            "B": "nguyên tử kim loại kiềm thổ gần kề.",
            "C": "nguyên tử halogen gần kề.",
            "D": "nguyên tử khí hiếm gần kề.",
        },
        "answer": "D",
        "solution": (
            "Theo quy tắc octet, khi tham gia liên kết hóa học, các nguyên tử có xu hướng nhường, nhận hoặc góp chung electron "
            "để đạt cấu hình electron bền vững giống *nguyên tử khí hiếm gần kề* (8 electron lớp ngoài cùng, riêng He là 2 electron).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Để đạt cấu hình electron bền vững theo quy tắc octet, nguyên tử nitrogen (Z = 7) và nguyên tử aluminium (Z = 13) có xu hướng nhận hoặc nhường lần lượt bao nhiêu electron?",
        "options": {
            "A": "Nhận 3 electron, nhường 3 electron.",
            "B": "Nhận 5 electron, nhường 5 electron.",
            "C": "Nhường 3 electron, nhận 3 electron.",
            "D": "Nhường 5 electron, nhận 3 electron.",
        },
        "answer": "A",
        "solution": (
            "• N (Z = 7): 1s^2^2s^2^2p^3^ có 5 electron lớp ngoài cùng ⇒ xu hướng *nhận 3 electron* để đạt cấu hình bền 1s^2^2s^2^2p^6^ (Ne).\n"
            "• Al (Z = 13): 1s^2^2s^2^2p^6^3s^2^3p^1^ có 3 electron lớp ngoài cùng ⇒ xu hướng *nhường 3 electron* để đạt cấu hình bền 1s^2^2s^2^2p^6^ (Ne).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Liên kết ion là loại liên kết hóa học được hình thành nhờ lực hút tĩnh điện giữa",
        "options": {
            "A": "các anion mang điện tích âm.",
            "B": "cation và anion mang điện tích trái dấu.",
            "C": "cation và các electron tự do.",
            "D": "electron và hạt nhân nguyên tử.",
        },
        "answer": "B",
        "solution": (
            "Liên kết ion được hình thành bởi lực hút tĩnh điện giữa các ion mang điện tích trái dấu (cation mang điện tích dương và anion mang điện tích âm).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Cho các nguyên tử: Na (Z = 11), Mg (Z = 12), O (Z = 8), F (Z = 9). Khi tạo thành các ion tương ứng Na^+^, Mg^2+^, O^2–^, F^–^, cấu hình electron của các ion này đều giống cấu hình electron của nguyên tử khí hiếm nào?",
        "options": {
            "A": "Helium (Z = 2).",
            "B": "Argon (Z = 18).",
            "C": "Krypton (Z = 36).",
            "D": "Neon (Z = 10).",
        },
        "answer": "D",
        "solution": (
            "Số electron của các ion: Na^+^ (11 – 1 = 10e), Mg^2+^ (12 – 2 = 10e), O^2–^ (8 + 2 = 10e), F^–^ (9 + 1 = 10e).\n"
            "Cả bốn ion đều có cấu hình electron là 1s^2^2s^2^2p^6^, giống khí hiếm Neon (Z = 10).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Dãy nào sau đây gồm các hợp chất đều chỉ chứa liên kết cộng hóa trị?",
        "options": {
            "A": "NaCl, CaO, HCl.",
            "B": "KCl, Al~2~O~3~, H~2~O.",
            "C": "HCl, CO~2~, NH~3~.",
            "D": "MgCl~2~, Na~2~O, CH~4~.",
        },
        "answer": "C",
        "solution": (
            "Liên kết cộng hóa trị thường được hình thành giữa các nguyên tử phi kim với nhau.\n"
            "Các chất HCl, CO~2~, NH~3~ đều chỉ chứa liên kết cộng hóa trị.\n"
            "(NaCl, CaO, KCl, Al~2~O~3~, MgCl~2~, Na~2~O là các hợp chất ion).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Liên kết σ (sigma) được hình thành do",
        "options": {
            "A": "sự xen phủ trục của hai orbital nguyên tử.",
            "B": "sự xen phủ bên của hai orbital nguyên tử.",
            "C": "lực hút tĩnh điện giữa hai ion trái dấu.",
            "D": "sự nhường nhận electron giữa kim loại và phi kim.",
        },
        "answer": "A",
        "solution": (
            "Liên kết σ được tạo thành bởi sự *xen phủ trục* (vùng xen phủ nằm trên đường nối tâm hai nguyên tử), "
            "còn liên kết π được tạo thành bởi sự xen phủ bên.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C3", "type": "TT",
        "stem": "Cho giá trị độ âm điện của các nguyên tố: Ca (1,00), H (2,20), C (2,55), Cl (3,16), O (3,44). Dựa vào hiệu độ âm điện (Δχ), dãy chất nào sau đây sắp xếp đúng theo thứ tự: *liên kết cộng hóa trị không phân cực – liên kết cộng hóa trị phân cực – liên kết ion*?",
        "options": {
            "A": "HCl, CH~4~, CaO.",
            "B": "CH~4~, HCl, CaO.",
            "C": "CaO, HCl, CH~4~.",
            "D": "CH~4~, CaO, HCl.",
        },
        "answer": "B",
        "solution": (
            "Tính hiệu độ âm điện Δχ của các liên kết:\n"
            "• Liên kết C–H trong CH~4~: Δχ = |2,55 – 2,20| = 0,35 (< 0,4) ⇒ liên kết cộng hóa trị không phân cực.\n"
            "• Liên kết H–Cl trong HCl: Δχ = |3,16 – 2,20| = 0,96 (0,4 ≤ Δχ < 1,7) ⇒ liên kết cộng hóa trị phân cực.\n"
            "• Liên kết Ca–O trong CaO: Δχ = |3,44 – 1,00| = 2,44 (≥ 1,7) ⇒ liên kết ion.\n"
            "Vậy thứ tự đúng là: CH~4~, HCl, CaO.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Số liên kết σ và số liên kết π có trong một phân tử ethyne (C~2~H~2~) lần lượt là",
        "options": {
            "A": "2 và 2.",
            "B": "2 và 3.",
            "C": "3 và 2.",
            "D": "3 và 1.",
        },
        "answer": "C",
        "solution": (
            "Công thức cấu tạo của phân tử ethyne (C~2~H~2~): H–C≡C–H.\n"
            "• Có 2 liên kết đơn C–H (mỗi liên kết đơn gồm 1 liên kết σ) ⇒ 2 liên kết σ.\n"
            "• Có 1 liên kết ba C≡C (gồm 1 liên kết σ và 2 liên kết π).\n"
            "Tổng cộng trong phân tử C~2~H~2~ có 3 liên kết σ và 2 liên kết π.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "type": "TT",
        "stem": "Biết năng lượng liên kết của phân tử H~2~ là 436 kJ/mol và của phân tử Cl~2~ là 243 kJ/mol. Để phá vỡ hoàn toàn các liên kết trong hỗn hợp gồm 0,5 mol khí H~2~ và 1,5 mol khí Cl~2~ thành các nguyên tử tự do (ở thể khí), cần cung cấp một năng lượng tối thiểu là",
        "options": {
            "A": "679,0 kJ.",
            "B": "339,5 kJ.",
            "C": "1018,5 kJ.",
            "D": "582,5 kJ.",
        },
        "answer": "D",
        "solution": (
            "Năng lượng liên kết E~b~ là năng lượng cần thiết để phá vỡ 1 mol liên kết ở thể khí thành các nguyên tử tự do.\n"
            "• Năng lượng cần để phá vỡ 0,5 mol liên kết H–H: 0,5 × 436 = 218,0 kJ.\n"
            "• Năng lượng cần để phá vỡ 1,5 mol liên kết Cl–Cl: 1,5 × 243 = 364,5 kJ.\n"
            "Tổng năng lượng tối thiểu cần cung cấp: E = 218,0 + 364,5 = 582,5 kJ.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "LTD",
        "stem": "Cho dãy các ion sau: Al^3+^, SO~4~^2–^, NH~4~^+^, Fe^3+^, PO~4~^3–^, OH^–^, Cl^–^. Số *ion đa nguyên tử* trong dãy là",
        "options": {
            "A": "6.",
            "B": "5.",
            "C": "4.",
            "D": "3.",
        },
        "answer": "C",
        "solution": (
            "Ion đa nguyên tử là nhóm gồm từ hai nguyên tử trở lên liên kết với nhau và mang điện tích.\n"
            "Trong dãy trên có *4* ion đa nguyên tử là: SO~4~^2–^, NH~4~^+^, PO~4~^3–^ và OH^–^.\n"
            "(Các ion Al^3+^, Fe^3+^, Cl^–^ là ion đơn nguyên tử).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "type": "LTD",
        "stem": "Cho các phân tử sau: H~2~, CO~2~, Cl~2~, N~2~, I~2~, C~2~H~4~, C~2~H~2~. Có bao nhiêu phân tử có chứa *liên kết ba*?",
        "options": {
            "A": "1.",
            "B": "2.",
            "C": "3.",
            "D": "4.",
        },
        "answer": "B",
        "solution": (
            "Xét công thức cấu tạo của từng phân tử:\n"
            "• Chỉ có liên kết đơn: H–H, Cl–Cl, I–I.\n"
            "• Có liên kết đôi: O=C=O, CH~2~=CH~2~.\n"
            "• Có liên kết ba: N≡N và H–C≡C–H.\n"
            "Vậy có *2* phân tử chứa liên kết ba là N~2~ và C~2~H~2~.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C3", "type": "LTD",
        "stem": (
            "Cho các phát biểu sau về liên kết hóa học:\n"
            "(1) Liên kết ion được tạo thành do lực hút tĩnh điện giữa các ion mang điện tích trái dấu.\n"
            "(2) Ở điều kiện thường, hợp chất ion thường tồn tại ở thể rắn, có nhiệt độ nóng chảy và nhiệt độ sôi cao.\n"
            "(3) Các hợp chất cộng hóa trị thường có nhiệt độ nóng chảy và nhiệt độ sôi thấp hơn các hợp chất ion.\n"
            "(4) Chỉ có các orbital có hình dạng giống nhau mới có thể xen phủ với nhau để tạo liên kết cộng hóa trị.\n"
            "(5) Khi hình thành liên kết cộng hóa trị (đơn, đôi hoặc ba) giữa hai nguyên tử, luôn có một liên kết σ.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "2.",
            "B": "3.",
            "C": "5.",
            "D": "4.",
        },
        "answer": "D",
        "solution": (
            "Xét từng phát biểu:\n"
            "(1) Đúng – Bản chất của liên kết ion.\n"
            "(2) Đúng – Do lực hút tĩnh điện giữa các ion trong mạng tinh thể rất bền vững.\n"
            "(3) Đúng – Hợp chất cộng hóa trị thường có nhiệt độ nóng chảy, nhiệt độ sôi thấp hơn hợp chất ion.\n"
            "(4) Sai – Các orbital khác hình dạng vẫn có thể xen phủ tạo liên kết (ví dụ: AO s và AO p xen phủ trục trong phân tử HCl).\n"
            "(5) Đúng – Liên kết đơn gồm 1σ; liên kết đôi gồm 1σ + 1π; liên kết ba gồm 1σ + 2π.\n"
            "Có 4 phát biểu đúng là (1), (2), (3), (5).\n"
            "→ Chọn đáp án *D*."
        ),
    },
]


def generate_docx(out_path, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_title_block_clean(doc, is_teacher=is_teacher)

    add_section_header_clean(
        doc,
        "PHẦN TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN (10,0 điểm)",
        "Thí sinh trả lời từ câu 1 đến câu 40. Mỗi câu hỏi thí sinh chỉ chọn một phương án (0,25 điểm/câu).",
    )

    for idx, q in enumerate(QUESTIONS, start=1):
        render_question(doc, idx, q, is_teacher=is_teacher)

    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(4)
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    render_text_clean(p_end, "-------------- HẾT --------------", base_size=10.5, base_bold=True)

    if is_teacher:
        render_answer_key_no_table(doc, QUESTIONS)

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    print(f"Saved: {out_path}")


def main():
    assert len(QUESTIONS) == 40, f"Expected 40 questions, got {len(QUESTIONS)}"

    # Kiểm tra phân bố chương, dạng câu hỏi, đáp án và điều kiện loại trừ Hydrogen/van der Waals
    forbidden = re.compile(r'hydrogen|hiđro|hiđrô|van\s*der\s*waal|vanderwaal|tương\s*tác\s*yếu', re.I)
    ch_cnt, type_cnt, ans_cnt = {}, {}, {}
    for i, q in enumerate(QUESTIONS, 1):
        full = q["stem"] + " " + " ".join(q["options"].values()) + " " + q["solution"]
        assert not forbidden.search(full), f"Forbidden term found in Q{i}: {forbidden.search(full).group(0)}"
        ch_cnt[q["ch"]] = ch_cnt.get(q["ch"], 0) + 1
        type_cnt[q["type"]] = type_cnt.get(q["type"], 0) + 1
        ans_cnt[q["answer"]] = ans_cnt.get(q["answer"], 0) + 1

    print("Chapter breakdown:", ch_cnt)
    print("Type breakdown (LT=Lý thuyết, TT=Tính toán, LTD=Lý thuyết đếm):", type_cnt)
    print("Answer key distribution:", dict(sorted(ans_cnt.items())))

    out_dir = r"c:\Antigravity_Thanh\San_Pham"
    hs_path = os.path.join(out_dir, "De_On_Tap_HK1_Hoa_10_Ch123_40Cau_HocSinh.docx")
    gv_path = os.path.join(out_dir, "De_On_Tap_HK1_Hoa_10_Ch123_40Cau_GiaoVien.docx")

    generate_docx(hs_path, is_teacher=False)
    generate_docx(gv_path, is_teacher=True)


if __name__ == "__main__":
    main()
