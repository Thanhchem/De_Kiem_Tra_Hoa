# -*- coding: utf-8 -*-
"""
Tạo Đề Ôn Tập Học Kì I - Hóa Học 10 - ĐỀ SỐ 02 (Mã đề 102, 40 câu trắc nghiệm 4 phương án)
- Phạm vi: Chương 1 (14 câu), Chương 2 (14 câu), Chương 3 (12 câu - KHÔNG gồm Liên kết Hydrogen & Tương tác van der Waals).
- Ít tính toán hơn Đề 01: 27 câu Lý thuyết cơ bản/thông hiểu + 7 câu Lý thuyết đếm + 6 câu Tính toán nhẹ nhàng.
- Không trùng lặp câu hỏi với Đề 01.
- Xuất đủ 3 phiên bản:
  1. Bản Học sinh (.docx) chuẩn FORM ĐỀ KIỂM TRA (không dùng bảng trong nội dung).
  2. Bản Giáo viên (.docx) chuẩn FORM ĐỀ KIỂM TRA (đáp án đỏ + lời giải chi tiết + bảng đáp án).
  3. Bản Azota (.docx) chuẩn import Azota (nhãn Câu X. và A./B./C./D. xanh đậm, GẠCH CHÂN đáp án đúng, kèm Lời giải:).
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

COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)


def render_text_clean(p, text, base_font="Times New Roman", base_size=10.5,
                      base_bold=False, base_italic=False, base_color=None):
    """
    Render văn bản giàu định dạng:
      *text*  -> in đậm (giữ màu base_color)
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
    num_pages = "08" if is_teacher else "04"
    headers_data = [
        ("LỚP HÓA THẦY TRẦN VĂN THẠNH", "ĐỀ ÔN TẬP KIỂM TRA HỌC KÌ I – ĐỀ SỐ 02", 10, True, 11, True),
        ("TÀI LIỆU ÔN TẬP CHƯƠNG 1, 2, 3", "MÔN: HOÁ HỌC - LỚP 10", 10, True, 11, True),
        (f"(Đề gồm 40 câu trắc nghiệm - {num_pages} trang)", "Thời gian làm bài: 50 phút | MÃ ĐỀ: 102", 9.5, False, 10, True),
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
        "_(Cho biết nguyên tử khối: H = 1; Li = 7; C = 12; N = 14; O = 16; F = 19; Na = 23; Mg = 24; Al = 27; Si = 28; P = 31; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Br = 80; Rb = 85,5)._",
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
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    render_text_clean(p_title, "BẢNG ĐÁP ÁN TỔNG HỢP – ĐỀ SỐ 02 (40 CÂU)", base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY)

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
# DỮ LIỆU 40 CÂU HỎI ÔN TẬP HỌC KÌ I – HÓA HỌC 10 – ĐỀ SỐ 02 (MÃ ĐỀ 102)
# Ít tính toán hơn (6 câu TT, 7 câu LT đếm, 27 câu LT cơ bản/thông hiểu)
# KHÔNG bao gồm bài Liên kết Hydrogen & Tương tác van der Waals
# ==============================================================================

QUESTIONS = [
    # ==================== CHƯƠNG 1: CẤU TẠO NGUYÊN TỬ (14 câu: 1 -> 14) ====================
    {
        "ch": "C1", "type": "LT",
        "stem": "Trong nguyên tử, loại hạt cơ bản nào nằm trong hạt nhân và *không mang điện tích*?",
        "options": {
            "A": "Proton.",
            "B": "Electron.",
            "C": "Neutron.",
            "D": "Proton và electron.",
        },
        "answer": "C",
        "solution": (
            "Hạt nhân nguyên tử gồm proton (mang điện tích dương +1) và neutron (không mang điện tích).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Nhận định nào sau đây *không đúng* về các hạt cấu tạo nên nguyên tử?",
        "options": {
            "A": "Proton mang điện tích dương (+1), nằm trong hạt nhân, có khối lượng xấp xỉ 1 amu.",
            "B": "Electron mang điện tích âm (–1), chuyển động ở lớp vỏ, có khối lượng rất nhỏ so với proton.",
            "C": "Nguyên tử trung hòa về điện vì số hạt proton bằng số hạt electron.",
            "D": "Tất cả các hạt nhân nguyên tử đều chứa cả hai loại hạt proton và neutron.",
        },
        "answer": "D",
        "solution": (
            "Nhận định D sai vì hạt nhân của đồng vị phổ biến nhất của nguyên tố H (^1^~1~H) chỉ chứa 1 proton, không có neutron.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Theo mô hình hiện đại về nguyên tử, các electron chuyển động",
        "options": {
            "A": "rất nhanh xung quanh hạt nhân không theo một quỹ đạo xác định.",
            "B": "rất chậm gần hạt nhân theo những quỹ đạo tròn đồng tâm.",
            "C": "theo những quỹ đạo hình bầu dục xác định xung quanh hạt nhân.",
            "D": "cố định tại các vị trí xác định trên từng lớp vỏ nguyên tử.",
        },
        "answer": "A",
        "solution": (
            "Theo mô hình hiện đại, trong nguyên tử các electron chuyển động rất nhanh xung quanh hạt nhân không theo quỹ đạo xác định, tạo thành đám mây electron.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Tổng số hạt proton, neutron và electron có trong một nguyên tử sắt (^56^~26~Fe) là",
        "options": {
            "A": "56.",
            "B": "82.",
            "C": "30.",
            "D": "26.",
        },
        "answer": "B",
        "solution": (
            "Trong nguyên tử ^56^~26~Fe: số proton p = số electron e = 26; số neutron n = 56 – 26 = 30.\n"
            "Tổng số hạt cơ bản: p + e + n = 26 + 26 + 30 = 82.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Nguyên tố hóa học là tập hợp những nguyên tử có cùng",
        "options": {
            "A": "số khối.",
            "B": "số hạt neutron.",
            "C": "số hạt proton.",
            "D": "khối lượng nguyên tử.",
        },
        "answer": "C",
        "solution": (
            "Nguyên tố hóa học là tập hợp các nguyên tử có cùng số đơn vị điện tích hạt nhân (cùng số proton, Z).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Phát biểu nào sau đây *đúng* về đồng vị của cùng một nguyên tố hóa học?",
        "options": {
            "A": "Những nguyên tử có cùng số proton nhưng khác nhau về số neutron.",
            "B": "Những phân tử có cùng số electron nhưng khác nhau về số neutron.",
            "C": "Những nguyên tử có cùng số neutron nhưng khác nhau về số proton.",
            "D": "Những nguyên tử có cùng số khối nhưng khác nhau về điện tích hạt nhân.",
        },
        "answer": "A",
        "solution": (
            "Đồng vị của cùng một nguyên tố hóa học là những nguyên tử có cùng số hạt proton (Z) nhưng khác nhau về số hạt neutron (N), nên khác nhau về số khối (A).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Cho ba nguyên tử có kí hiệu lần lượt là ^63^~29~X, ^65^~29~Y và ^65^~30~Z. Nhận định nào sau đây *đúng*?",
        "options": {
            "A": "Y và Z là đồng vị của cùng một nguyên tố hóa học.",
            "B": "X và Y có cùng số khối.",
            "C": "X và Z có cùng số hạt neutron.",
            "D": "X và Y là đồng vị của cùng một nguyên tố hóa học.",
        },
        "answer": "D",
        "solution": (
            "X và Y đều có cùng số proton Z = 29 nhưng khác số khối (63 và 65) ⇒ X và Y là đồng vị của cùng một nguyên tố (Cu).\n"
            "Số neutron của X là 63 – 29 = 34; của Z là 65 – 30 = 35 (khác nhau).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Trong tự nhiên, bromine có hai đồng vị bền là ^79^Br chiếm 50,69% số nguyên tử và ^81^Br chiếm 49,31% số nguyên tử. Nguyên tử khối trung bình của bromine là",
        "options": {
            "A": "80,112.",
            "B": "80,986.",
            "C": "79,986.",
            "D": "80,000.",
        },
        "answer": "C",
        "solution": (
            "Nguyên tử khối trung bình của bromine:\n"
            "A~tb~(Br) = (79 × 50,69 + 81 × 49,31) / 100 = (4004,51 + 3994,11) / 100 = 79,9862 ≈ 79,986.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "TT",
        "stem": "Nguyên tử của nguyên tố X có tổng số hạt cơ bản (proton, neutron, electron) là 28, trong đó số hạt không mang điện nhiều hơn số hạt mang điện dương là 1 hạt. Số electron của nguyên tử X là",
        "options": {
            "A": "9.",
            "B": "10.",
            "C": "11.",
            "D": "14.",
        },
        "answer": "A",
        "solution": (
            "Gọi Z là số proton (= số electron) và N là số neutron của nguyên tử X.\n"
            "Ta có hệ phương trình: 2Z + N = 28 và N – Z = 1.\n"
            "Thế N = Z + 1 vào phương trình đầu: 3Z + 1 = 28 ⇒ Z = 9 ⇒ số electron của X là 9 (Fluorine).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Orbital nguyên tử (AO) là",
        "options": {
            "A": "quỹ đạo tròn có bán kính xác định mà electron quay quanh hạt nhân.",
            "B": "khu vực không gian xung quanh hạt nhân mà tại đó xác suất tìm thấy electron là lớn nhất (khoảng 90%).",
            "C": "lớp vỏ ngoài cùng chứa toàn bộ các electron hóa trị của nguyên tử.",
            "D": "đường chuyển động cố định của electron ở gần hạt nhân nhất.",
        },
        "answer": "B",
        "solution": (
            "Theo định nghĩa, orbital nguyên tử (AO) là khu vực không gian xung quanh hạt nhân nguyên tử mà tại đó xác suất có mặt (tìm thấy) electron là lớn nhất (khoảng 90%).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Phát biểu nào sau đây *không đúng* về lớp và phân lớp electron?",
        "options": {
            "A": "Lớp L (n = 2) có 4 orbital và chứa tối đa 8 electron.",
            "B": "Phân lớp p gồm 3 orbital (p~x~, p~y~, p~z~) có dạng hình số 8 nổi.",
            "C": "Orbital s có dạng hình cầu, đối xứng quanh hạt nhân.",
            "D": "Lớp M (n = 3) gồm có 9 phân lớp electron.",
        },
        "answer": "D",
        "solution": (
            "Phát biểu D sai vì lớp M (n = 3) có *3 phân lớp* (3s, 3p, 3d) và có 3^2^ = 9 *orbital* (không phải 9 phân lớp).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C1", "type": "LT",
        "stem": "Cấu hình electron của nguyên tử nguyên tố X ở trạng thái cơ bản là 1s^2^2s^2^2p^6^3s^2^3p^3^. Số electron độc thân của nguyên tử X là",
        "options": {
            "A": "1.",
            "B": "3.",
            "C": "2.",
            "D": "5.",
        },
        "answer": "B",
        "solution": (
            "Các phân lớp 1s^2^, 2s^2^, 2p^6^, 3s^2^ đều đã ghép đôi hoàn toàn.\n"
            "Ở phân lớp 3p^3^ (gồm 3 orbital), theo quy tắc Hund, 3 electron phân bố vào 3 orbital khác nhau nên có *3 electron độc thân*.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "type": "LTD",
        "stem": (
            "Cho các nguyên tử có kí hiệu: ^14^~7~X, ^15^~7~Y, ^16^~8~Z, ^18^~8~T, ^14^~6~Q. Xét các phát biểu sau:\n"
            "(1) X và Y là hai đồng vị của cùng một nguyên tố hóa học.\n"
            "(2) Z và T là hai đồng vị của cùng một nguyên tố hóa học.\n"
            "(3) X và Q có cùng số khối nên thuộc cùng một nguyên tố hóa học.\n"
            "(4) Nguyên tử Z và nguyên tử Q có cùng số hạt neutron.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "1.",
            "B": "2.",
            "C": "3.",
            "D": "4.",
        },
        "answer": "C",
        "solution": (
            "Xét từng phát biểu:\n"
            "(1) Đúng – X và Y cùng Z = 7, khác số khối (14 và 15).\n"
            "(2) Đúng – Z và T cùng Z = 8, khác số khối (16 và 18).\n"
            "(3) Sai – X (Z = 7) và Q (Z = 6) khác số proton nên thuộc hai nguyên tố khác nhau.\n"
            "(4) Đúng – Số neutron của Z là 16 – 8 = 8; của Q là 14 – 6 = 8.\n"
            "Có 3 phát biểu đúng là (1), (2), (4).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "type": "LTD",
        "stem": (
            "Cho cấu hình electron nguyên tử ở trạng thái cơ bản của các nguyên tố sau:\n"
            "(1) 1s^2^2s^2^2p^6^3s^1^;\n"
            "(2) 1s^2^2s^2^2p^6^3s^2^3p^4^;\n"
            "(3) 1s^2^2s^2^2p^6^3s^2^3p^6^3d^10^4s^1^;\n"
            "(4) 1s^2^2s^2^2p^6^;\n"
            "(5) 1s^2^2s^2^2p^6^3s^2^3p^1^.\n"
            "Có bao nhiêu nguyên tố là *kim loại*?"
        ),
        "options": {
            "A": "2.",
            "B": "3.",
            "C": "4.",
            "D": "1.",
        },
        "answer": "B",
        "solution": (
            "Các nguyên tử có 1, 2, 3 electron ở lớp ngoài cùng thường là kim loại (trừ H, He, B):\n"
            "• (1) Na (1e ngoài cùng): kim loại.\n"
            "• (2) S (6e ngoài cùng): phi kim.\n"
            "• (3) Cu (1e ngoài cùng): kim loại.\n"
            "• (4) Ne (8e ngoài cùng): khí hiếm.\n"
            "• (5) Al (3e ngoài cùng): kim loại.\n"
            "Vậy có 3 nguyên tố kim loại là (1), (3), (5).\n"
            "→ Chọn đáp án *B*."
        ),
    },

    # ==================== CHƯƠNG 2: BẢNG TUẦN HOÀN (14 câu: 15 -> 28) ====================
    {
        "ch": "C2", "type": "LT",
        "stem": "Trong bảng tuần hoàn các nguyên tố hóa học, chu kì là tập hợp các nguyên tố mà nguyên tử của chúng có cùng",
        "options": {
            "A": "số lớp electron.",
            "B": "số electron ở lớp ngoài cùng.",
            "C": "số electron hóa trị.",
            "D": "số khối của hạt nhân.",
        },
        "answer": "A",
        "solution": (
            "Chu kì là dãy các nguyên tố mà nguyên tử của chúng có cùng *số lớp electron*, được xếp theo chiều điện tích hạt nhân tăng dần từ trái sang phải.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Số chu kì và số nhóm A trong bảng tuần hoàn các nguyên tố hóa học hiện đại lần lượt là",
        "options": {
            "A": "6 và 8.",
            "B": "7 và 8.",
            "C": "8 và 7.",
            "D": "7 và 16.",
        },
        "answer": "B",
        "solution": (
            "Bảng tuần hoàn hiện đại gồm *7 chu kì* (đánh số từ 1 đến 7) và *8 nhóm A* (từ IA đến VIIIA) cùng 8 nhóm B (từ IB đến VIIIB).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Nguyên tử của nguyên tố X có cấu hình electron là 1s^2^2s^2^2p^6^3s^2^3p^5^. Vị trí của X trong bảng tuần hoàn là",
        "options": {
            "A": "ô số 17, chu kì 3, nhóm VA.",
            "B": "ô số 17, chu kì 2, nhóm VIIA.",
            "C": "ô số 17, chu kì 3, nhóm VIIB.",
            "D": "ô số 17, chu kì 3, nhóm VIIA.",
        },
        "answer": "D",
        "solution": (
            "Nguyên tử X có tổng số electron Z = 17 ⇒ ô số 17; có 3 lớp electron ⇒ chu kì 3; là nguyên tố p có 7 electron lớp ngoài cùng ⇒ nhóm VIIA.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Nguyên tử của nguyên tố A có tổng số electron ở các phân lớp p là 5. Vị trí của nguyên tố A trong bảng tuần hoàn là",
        "options": {
            "A": "chu kì 2, nhóm VIIA.",
            "B": "chu kì 3, nhóm VA.",
            "C": "chu kì 2, nhóm VA.",
            "D": "chu kì 3, nhóm VIIA.",
        },
        "answer": "A",
        "solution": (
            "Nguyên tử A có tổng số electron phân lớp p bằng 5 ⇒ cấu hình electron là 1s^2^2s^2^2p^5^ (Z = 9, Fluorine).\n"
            "A có 2 lớp electron (chu kì 2) và 7 electron lớp ngoài cùng (nhóm VIIA).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Trong một nhóm A (trừ nhóm VIIIA), theo chiều tăng của điện tích hạt nhân nguyên tử (từ trên xuống dưới), xu hướng biến đổi nào sau đây *đúng*?",
        "options": {
            "A": "Tính kim loại giảm dần, độ âm điện tăng dần.",
            "B": "Tính phi kim giảm dần, bán kính nguyên tử tăng dần.",
            "C": "Độ âm điện giảm dần, tính phi kim tăng dần.",
            "D": "Tính kim loại tăng dần, bán kính nguyên tử giảm dần.",
        },
        "answer": "B",
        "solution": (
            "Trong một nhóm A, từ trên xuống dưới số lớp electron tăng nhanh nên bán kính nguyên tử *tăng dần*, lực hút hạt nhân với electron lớp ngoài cùng giảm "
            "⇒ độ âm điện và tính phi kim *giảm dần*, tính kim loại *tăng dần*.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Trong các nhóm A, sự biến đổi tuần hoàn tính chất của các nguyên tố khi chuyển từ chu kì này sang chu kì tiếp theo là do sự lặp lại tuần hoàn của",
        "options": {
            "A": "khối lượng nguyên tử.",
            "B": "số lớp electron trong nguyên tử.",
            "C": "cấu hình electron lớp ngoài cùng của nguyên tử.",
            "D": "số hạt neutron trong hạt nhân nguyên tử.",
        },
        "answer": "C",
        "solution": (
            "Nguyên nhân của sự biến đổi tuần hoàn tính chất các nguyên tố là sự lặp lại tuần hoàn *cấu hình electron lớp ngoài cùng* của nguyên tử sau mỗi chu kì.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Cho bốn nguyên tố thuộc nhóm VIIA trong bảng tuần hoàn có số hiệu nguyên tử lần lượt là: F (Z = 9), Cl (Z = 17), Br (Z = 35), I (Z = 53). Thứ tự *tăng dần độ âm điện* từ trái sang phải là",
        "options": {
            "A": "F, Cl, Br, I.",
            "B": "I, Br, Cl, F.",
            "C": "Cl, F, Br, I.",
            "D": "I, Cl, Br, F.",
        },
        "answer": "B",
        "solution": (
            "Bốn nguyên tố F, Cl, Br, I cùng thuộc nhóm VIIA. Đi từ trên xuống dưới (F → Cl → Br → I), độ âm điện giảm dần.\n"
            "Do đó thứ tự tăng dần độ âm điện là: I < Br < Cl < F.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Trong một chu kì, theo chiều tăng dần của điện tích hạt nhân nguyên tử (trừ nhóm khí hiếm), tính chất của các oxide và hydroxide tương ứng biến đổi theo xu hướng nào sau đây?",
        "options": {
            "A": "Tính base giảm dần, tính acid tăng dần.",
            "B": "Tính base tăng dần, tính acid giảm dần.",
            "C": "Tính base và tính acid đều tăng dần.",
            "D": "Tính base và tính acid đều giảm dần.",
        },
        "answer": "A",
        "solution": (
            "Trong một chu kì, từ trái sang phải tính kim loại giảm dần và tính phi kim tăng dần ⇒ tính base của oxide và hydroxide tương ứng *giảm dần*, đồng thời tính acid *tăng dần*.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Cho ba nguyên tố thuộc chu kì 3: P (Z = 15), S (Z = 16), Cl (Z = 17). Dãy sắp xếp các hydroxide cao nhất theo chiều *tăng dần tính acid* là",
        "options": {
            "A": "HClO~4~, H~2~SO~4~, H~3~PO~4~.",
            "B": "H~2~SO~4~, H~3~PO~4~, HClO~4~.",
            "C": "H~3~PO~4~, H~2~SO~4~, HClO~4~.",
            "D": "H~3~PO~4~, HClO~4~, H~2~SO~4~.",
        },
        "answer": "C",
        "solution": (
            "Ba nguyên tố P (VA), S (VIA), Cl (VIIA) cùng thuộc chu kì 3, theo chiều tăng Z tính phi kim tăng dần: P < S < Cl.\n"
            "Suy ra tính acid của các hydroxide cao nhất tăng dần: H~3~PO~4~ < H~2~SO~4~ < HClO~4~.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C2", "type": "TT",
        "stem": "Hai nguyên tố X và Y đứng kế tiếp nhau trong một chu kì của bảng tuần hoàn (Z~X~ < Z~Y~) có tổng số hạt proton bằng 33. Hai nguyên tố X và Y lần lượt là",
        "options": {
            "A": "P (Z = 15) và S (Z = 16).",
            "B": "Si (Z = 14) và P (Z = 15).",
            "C": "O (Z = 8) và F (Z = 9).",
            "D": "S (Z = 16) và Cl (Z = 17).",
        },
        "answer": "D",
        "solution": (
            "Vì X và Y kế tiếp nhau trong một chu kì (Z~X~ < Z~Y~) nên: Z~Y~ – Z~X~ = 1.\n"
            "Kết hợp với Z~X~ + Z~Y~ = 33 ⇒ Z~X~ = 16 (S) và Z~Y~ = 17 (Cl).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C2", "type": "TT",
        "stem": "Y là hydroxide của kim loại kiềm X (thuộc nhóm IA), được dùng rộng rãi trong sản xuất giấy, xà phòng và chất tẩy rửa. Thành phần phần trăm về khối lượng của nguyên tố oxygen trong Y là 40%. Công thức của Y là",
        "options": {
            "A": "LiOH.",
            "B": "NaOH.",
            "C": "KOH.",
            "D": "RbOH.",
        },
        "answer": "B",
        "solution": (
            "X thuộc nhóm IA ⇒ hydroxide Y có công thức XOH.\n"
            "Phần trăm khối lượng của oxygen trong XOH:\n"
            "%m~O~ = 16 / (M~X~ + 17) × 100% = 40% ⇒ M~X~ + 17 = 40 ⇒ M~X~ = 23 (Na).\n"
            "Vậy công thức của Y là NaOH.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "type": "LT",
        "stem": "Nội dung nào sau đây phát biểu *đúng* về định luật tuần hoàn các nguyên tố hóa học?",
        "options": {
            "A": "Tính chất của các nguyên tố và đơn chất, cũng như thành phần và tính chất của hợp chất tạo nên từ các nguyên tố đó biến đổi tuần hoàn theo chiều tăng của điện tích hạt nhân nguyên tử.",
            "B": "Tính chất của các nguyên tố biến đổi tuần hoàn theo chiều tăng dần của số khối nguyên tử.",
            "C": "Tính chất của các nguyên tố và đơn chất biến đổi tuần hoàn theo chiều tăng của số lớp electron.",
            "D": "Thành phần và tính chất của các hợp chất biến đổi tuần hoàn theo chiều tăng của số neutron trong hạt nhân.",
        },
        "answer": "A",
        "solution": (
            "Định luật tuần hoàn: Tính chất của các nguyên tố và đơn chất, cũng như thành phần và tính chất của các hợp chất tạo nên từ các nguyên tố đó biến đổi tuần hoàn theo chiều tăng của điện tích hạt nhân nguyên tử.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "type": "LTD",
        "stem": (
            "Cho các phát biểu sau về xu hướng biến đổi tuần hoàn trong bảng tuần hoàn:\n"
            "(1) Trong một nhóm A, theo chiều từ trên xuống dưới, số lớp electron tăng dần nên bán kính nguyên tử có xu hướng tăng.\n"
            "(2) Trong một chu kì, theo chiều từ trái sang phải, tính phi kim của các nguyên tố tăng dần (trừ khí hiếm).\n"
            "(3) Trong bảng tuần hoàn (không xét nguyên tố phóng xạ), caesium (Cs) là nguyên tố có tính kim loại mạnh nhất.\n"
            "(4) Trong một chu kì, theo chiều từ trái sang phải, tính base của các oxide cao nhất tăng dần.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "1.",
            "B": "2.",
            "C": "3.",
            "D": "4.",
        },
        "answer": "C",
        "solution": (
            "Xét từng phát biểu:\n"
            "(1) Đúng – Từ trên xuống dưới trong nhóm A, số lớp electron tăng nên bán kính tăng.\n"
            "(2) Đúng – Trong một chu kì, từ trái sang phải tính phi kim tăng dần.\n"
            "(3) Đúng – Caesium (Cs) là kim loại mạnh nhất (trong các nguyên tố bền).\n"
            "(4) Sai – Trong một chu kì, từ trái sang phải tính base của các oxide cao nhất giảm dần.\n"
            "Có 3 phát biểu đúng là (1), (2), (3).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C2", "type": "LTD",
        "stem": "Cho các nguyên tố thuộc chu kì 3: Na (Z = 11), Mg (Z = 12), Al (Z = 13), Si (Z = 14), P (Z = 15), S (Z = 16). Có bao nhiêu nguyên tố mà oxide cao nhất của chúng thuộc loại *acidic oxide*?",
        "options": {
            "A": "2.",
            "B": "4.",
            "C": "5.",
            "D": "3.",
        },
        "answer": "D",
        "solution": (
            "Phân loại oxide cao nhất của các nguyên tố trên:\n"
            "• Basic oxide: Na~2~O, MgO.\n"
            "• Oxide lưỡng tính (amphoteric oxide): Al~2~O~3~.\n"
            "• Acidic oxide: SiO~2~, P~2~O~5~, SO~3~.\n"
            "Vậy có *3* nguyên tố (Si, P, S) có oxide cao nhất là acidic oxide.\n"
            "→ Chọn đáp án *D*."
        ),
    },

    # ==================== CHƯƠNG 3: LIÊN KẾT HÓA HỌC (12 câu: 29 -> 40) ====================
    # (KHÔNG gồm bài Liên kết Hydrogen & Tương tác van der Waals)
    {
        "ch": "C3", "type": "LT",
        "stem": "Khi hình thành liên kết hóa học, nguyên tử lưu huỳnh (S, Z = 16) có xu hướng như thế nào để đạt lớp vỏ thỏa mãn quy tắc octet?",
        "options": {
            "A": "Nhường 2 electron.",
            "B": "Nhận 2 electron.",
            "C": "Nhận 6 electron.",
            "D": "Nhường 6 electron.",
        },
        "answer": "B",
        "solution": (
            "Lưu huỳnh (Z = 16) có cấu hình electron 1s^2^2s^2^2p^6^3s^2^3p^4^ (6 electron lớp ngoài cùng) ⇒ có xu hướng *nhận thêm 2 electron* để đạt 8 electron lớp ngoài cùng (giống khí hiếm Ar).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Nguyên tử nào trong các nguyên tử sau đây *không* có xu hướng nhường electron để đạt lớp vỏ thỏa mãn quy tắc octet?",
        "options": {
            "A": "Sodium (Z = 11).",
            "B": "Magnesium (Z = 12).",
            "C": "Potassium (Z = 19).",
            "D": "Chlorine (Z = 17).",
        },
        "answer": "D",
        "solution": (
            "Na (1e ngoài cùng), Mg (2e ngoài cùng), K (1e ngoài cùng) là các kim loại điển hình nên có xu hướng nhường electron.\n"
            "Chlorine (Z = 17, 7e lớp ngoài cùng) là phi kim điển hình, có xu hướng *nhận 1 electron* (hoặc góp chung electron).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Quá trình biểu diễn sự hình thành ion nào sau đây *đúng*?",
        "options": {
            "A": "Al → Al^3+^ + 3e.",
            "B": "Na + 1e → Na^+^.",
            "C": "Mg + 2e → Mg^2+^.",
            "D": "Cl → Cl^–^ + 1e.",
        },
        "answer": "A",
        "solution": (
            "Nguyên tử kim loại nhường electron tạo thành cation: Al → Al^3+^ + 3e (đúng).\n"
            "Các quá trình đúng phải là: Na → Na^+^ + 1e; Mg → Mg^2+^ + 2e; Cl + 1e → Cl^–^.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Phát biểu nào sau đây *không đúng* khi nói về ion?",
        "options": {
            "A": "Ion là phần tử mang điện tích dương hoặc âm.",
            "B": "Ion được hình thành khi nguyên tử nhường hoặc nhận electron.",
            "C": "Ion âm gọi là cation, ion dương gọi là anion.",
            "D": "Ion được phân loại thành ion đơn nguyên tử và ion đa nguyên tử.",
        },
        "answer": "C",
        "solution": (
            "Phát biểu C sai vì ion dương gọi là *cation*, còn ion âm gọi là *anion*.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Phát biểu nào sau đây về hợp chất ion là *không đúng*?",
        "options": {
            "A": "Liên kết trong hợp chất ion được tạo thành do lực hút tĩnh điện giữa các ion mang điện tích trái dấu.",
            "B": "Hợp chất ion thường được tạo thành giữa kim loại điển hình và phi kim điển hình.",
            "C": "Hợp chất ion có nhiệt độ nóng chảy và nhiệt độ sôi cao.",
            "D": "Ở điều kiện thường, các hợp chất ion thường tồn tại ở trạng thái khí.",
        },
        "answer": "D",
        "solution": (
            "Do lực hút tĩnh điện giữa các ion trong mạng tinh thể rất bền vững nên ở điều kiện thường, các hợp chất ion đều tồn tại ở *trạng thái rắn* (không phải trạng thái khí).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Phân tử nào sau đây có chứa *liên kết cộng hóa trị không phân cực*?",
        "options": {
            "A": "H~2~O.",
            "B": "HCl.",
            "C": "Cl~2~.",
            "D": "NH~3~.",
        },
        "answer": "C",
        "solution": (
            "Phân tử Cl~2~ được tạo thành từ hai nguyên tử chlorine giống nhau (Δχ = 0), cặp electron dùng chung không bị lệch về phía nguyên tử nào ⇒ liên kết cộng hóa trị không phân cực.\n"
            "(Các phân tử H~2~O, HCl, NH~3~ đều chứa liên kết cộng hóa trị phân cực).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Trong phân tử hydrogen fluoride (HF), số cặp electron dùng chung và số cặp electron hóa trị riêng của nguyên tử F lần lượt là",
        "options": {
            "A": "1 và 3.",
            "B": "2 và 2.",
            "C": "3 và 1.",
            "D": "1 và 2.",
        },
        "answer": "A",
        "solution": (
            "Nguyên tử F (Z = 9) có 7 electron hóa trị, góp chung 1 electron với H tạo thành *1 cặp electron dùng chung*.\n"
            "Số electron hóa trị chưa tham gia liên kết của F còn lại là 7 – 1 = 6 electron = *3 cặp electron hóa trị riêng*.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C3", "type": "LT",
        "stem": "Phát biểu nào sau đây về năng lượng liên kết (E~b~) là *đúng*?",
        "options": {
            "A": "Năng lượng liên kết càng nhỏ thì liên kết đó càng bền.",
            "B": "Độ bền của liên kết không phụ thuộc vào giá trị năng lượng liên kết.",
            "C": "Năng lượng liên kết là năng lượng cần để chuyển 1 mol chất từ thể rắn sang thể lỏng.",
            "D": "Năng lượng liên kết càng lớn thì liên kết đó càng bền.",
        },
        "answer": "D",
        "solution": (
            "Năng lượng liên kết (E~b~) là năng lượng cần thiết để phá vỡ 1 mol liên kết ở thể khí thành các nguyên tử tự do; E~b~ càng lớn thì liên kết càng khó bị phá vỡ, tức là liên kết *càng bền*.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "TT",
        "stem": "Cho giá trị độ âm điện của các nguyên tố: H (2,20), C (2,55), O (3,44), F (3,98), Na (0,93). Dựa vào hiệu độ âm điện (Δχ), hợp chất nào sau đây là *hợp chất ion*?",
        "options": {
            "A": "CO~2~.",
            "B": "NaF.",
            "C": "CH~4~.",
            "D": "H~2~O.",
        },
        "answer": "B",
        "solution": (
            "Tính hiệu độ âm điện Δχ của các liên kết:\n"
            "• NaF: Δχ = |3,98 – 0,93| = 3,05 (≥ 1,7) ⇒ hợp chất ion.\n"
            "• CO~2~: Δχ = |3,44 – 2,55| = 0,89 (< 1,7) ⇒ cộng hóa trị phân cực.\n"
            "• CH~4~: Δχ = |2,55 – 2,20| = 0,35 (< 0,4) ⇒ cộng hóa trị không phân cực.\n"
            "• H~2~O: Δχ = |3,44 – 2,20| = 1,24 (< 1,7) ⇒ cộng hóa trị phân cực.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C3", "type": "LTD",
        "stem": "Cho dãy các ion sau: Na^+^, Al^3+^, SO~4~^2–^, NH~4~^+^, NO~3~^–^, Cl^–^, Ca^2+^. Số *cation* có trong dãy là",
        "options": {
            "A": "2.",
            "B": "3.",
            "C": "4.",
            "D": "5.",
        },
        "answer": "C",
        "solution": (
            "Cation là các ion mang điện tích dương.\n"
            "Trong dãy trên có *4* cation là: Na^+^, Al^3+^, NH~4~^+^ và Ca^2+^.\n"
            "(Các ion SO~4~^2–^, NO~3~^–^, Cl^–^ là anion).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "type": "LTD",
        "stem": (
            "Cho các phát biểu sau về hợp chất tạo thành giữa ion Na^+^ và ion O^2–^:\n"
            "(1) Là hợp chất ion.\n"
            "(2) Có công thức hóa học là NaO.\n"
            "(3) Ở điều kiện thường tồn tại ở thể rắn.\n"
            "(4) Có nhiệt độ nóng chảy và nhiệt độ sôi cao.\n"
            "(5) Lực tương tác giữa ion Na^+^ và ion O^2–^ là lực hút tĩnh điện.\n"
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
            "(1) Đúng – Hợp chất tạo từ ion kim loại Na^+^ và ion phi kim O^2–^ là hợp chất ion.\n"
            "(2) Sai – Công thức hóa học đúng là Na~2~O (tổng điện tích bằng 0: 2(+1) + (–2) = 0).\n"
            "(3) Đúng – Hợp chất ion tồn tại ở thể rắn tinh thể ở điều kiện thường.\n"
            "(4) Đúng – Hợp chất ion có nhiệt độ nóng chảy và nhiệt độ sôi cao.\n"
            "(5) Đúng – Bản chất liên kết ion là lực hút tĩnh điện giữa các ion trái dấu.\n"
            "Có 4 phát biểu đúng là (1), (3), (4), (5).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "type": "LTD",
        "stem": (
            "Cho các phát biểu sau về liên kết cộng hóa trị:\n"
            "(1) Liên kết đôi được tạo nên từ 1 liên kết σ và 1 liên kết π.\n"
            "(2) Liên kết ba được tạo nên từ 1 liên kết σ và 2 liên kết π.\n"
            "(3) Nếu cặp electron chung bị lệch về phía một nguyên tử thì đó là liên kết cộng hóa trị phân cực.\n"
            "(4) Trong phân tử N~2~, giữa hai nguyên tử nitrogen có 3 cặp electron dùng chung.\n"
            "(5) Tất cả các hợp chất cộng hóa trị đều dẫn điện tốt ở trạng thái rắn.\n"
            "Số phát biểu *đúng* là"
        ),
        "options": {
            "A": "4.",
            "B": "3.",
            "C": "2.",
            "D": "5.",
        },
        "answer": "A",
        "solution": (
            "Xét từng phát biểu:\n"
            "(1) Đúng – Liên kết đôi gồm 1σ và 1π.\n"
            "(2) Đúng – Liên kết ba gồm 1σ và 2π.\n"
            "(3) Đúng – Định nghĩa liên kết cộng hóa trị phân cực.\n"
            "(4) Đúng – Công thức cấu tạo N≡N có 3 cặp electron dùng chung.\n"
            "(5) Sai – Hợp chất cộng hóa trị không dẫn điện ở trạng thái rắn (nhiều chất không dẫn điện ở mọi trạng thái).\n"
            "Có 4 phát biểu đúng là (1), (2), (3), (4).\n"
            "→ Chọn đáp án *A*."
        ),
    },
]


def generate_standard_docx(out_path, is_teacher=False):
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


def generate_azota_docx(out_path):
    """
    Xuất bản Word chuẩn nhập đề tự động vào AZOTA:
    - Không có Header/Footer/khung tiêu đề rườm rà.
    - Mở đầu bằng: PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn...
    - Mỗi câu: 'Câu X. ' in đậm màu xanh dương (#0000FF).
    - Phương án A., B., C., D.: nhãn in đậm màu xanh dương (#0000FF),
      riêng ĐÁP ÁN ĐÚNG ĐƯỢC GẠCH CHÂN nhãn (underline=True).
    - Dưới mỗi câu có mục 'Lời giải:' để Azota tự động nhận diện lời giải chi tiết.
    """
    doc = docx.Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)

    p_sec = doc.add_paragraph()
    p_sec.paragraph_format.space_before = Pt(4)
    p_sec.paragraph_format.space_after = Pt(4)
    r_s1 = p_sec.add_run("PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ")
    set_run_style(r_s1, font_size=12, bold=True)
    r_s2 = p_sec.add_run("Thí sinh trả lời từ câu 1 đến câu 40. Mỗi câu hỏi thí sinh chỉ chọn một phương án.")
    set_run_style(r_s2, font_size=12, bold=False)

    for idx, q in enumerate(QUESTIONS, start=1):
        lines = q["stem"].strip().split("\n")
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(6)
        p_q.paragraph_format.space_after = Pt(2)
        r_qn = p_q.add_run(f"Câu {idx}. ")
        set_run_style(r_qn, font_size=12, bold=True, color=COLOR_AZOTA_BLUE)
        render_text_clean(p_q, lines[0].strip(), base_size=12)

        for extra_ln in lines[1:]:
            txt = extra_ln.strip()
            if not txt:
                continue
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(2)
            if re.match(r'^(\(\d+\)|\([a-z]\))', txt):
                p_ex.paragraph_format.left_indent = Cm(0.5)
            render_text_clean(p_ex, txt, base_size=12)

        # Phương án A, B, C, D chuẩn Azota (gạch chân nhãn đáp án đúng)
        opts = q["options"]
        correct_ans = q["answer"]
        clean_lens = [len(re.sub(r'[*_~^]', '', opts[k])) for k in ["A", "B", "C", "D"]]
        max_len = max(clean_lens)

        def add_azota_opt(p, letter, txt, prefix_tab=False):
            if prefix_tab:
                p.add_run("\t")
            r_lbl = p.add_run(f"{letter}.")
            set_run_style(r_lbl, font_size=12, bold=True, color=COLOR_AZOTA_BLUE)
            r_lbl.underline = (letter == correct_ans)
            r_sp = p.add_run(" ")
            set_run_style(r_sp, font_size=12)
            render_text_clean(p, txt, base_size=12)

        if max_len <= 34:
            for pair in [("A", "B"), ("C", "D")]:
                p_opt = doc.add_paragraph()
                p_opt.paragraph_format.left_indent = Cm(0.5)
                p_opt.paragraph_format.space_before = Pt(1.5)
                p_opt.paragraph_format.space_after = Pt(1.5)
                p_opt.paragraph_format.tab_stops.add_tab_stop(Cm(8.5), WD_TAB_ALIGNMENT.LEFT)
                add_azota_opt(p_opt, pair[0], opts[pair[0]], prefix_tab=False)
                add_azota_opt(p_opt, pair[1], opts[pair[1]], prefix_tab=True)
        else:
            for letter in ["A", "B", "C", "D"]:
                p_opt = doc.add_paragraph()
                p_opt.paragraph_format.left_indent = Cm(0.5)
                p_opt.paragraph_format.space_before = Pt(1.5)
                p_opt.paragraph_format.space_after = Pt(1.5)
                add_azota_opt(p_opt, letter, opts[letter], prefix_tab=False)

        # Lời giải chuẩn Azota
        p_lg = doc.add_paragraph()
        p_lg.paragraph_format.space_before = Pt(2)
        p_lg.paragraph_format.space_after = Pt(1)
        r_lg = p_lg.add_run("Lời giải:")
        set_run_style(r_lg, font_size=12, bold=True)

        for sln in q["solution"].strip().split("\n"):
            sln = sln.strip()
            if not sln:
                continue
            p_sl = doc.add_paragraph()
            p_sl.paragraph_format.space_before = Pt(1)
            p_sl.paragraph_format.space_after = Pt(1.5)
            render_text_clean(p_sl, sln, base_size=12)

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    print(f"Saved: {out_path}")


def main():
    assert len(QUESTIONS) == 40, f"Expected 40 questions, got {len(QUESTIONS)}"

    forbidden = re.compile(r'hydrogen\b|hiđro|hiđrô|van\s*der\s*waal|vanderwaal|tương\s*tác\s*yếu|liên\s*kết\s*H\b', re.I)
    # Lưu ý: Câu 35 có tên hợp chất "hydrogen fluoride (HF)" -> kiểm tra riêng không dính "liên kết hydrogen"
    forbidden_topic = re.compile(r'liên\s*kết\s*hydrogen|liên\s*kết\s*hiđro|liên\s*kết\s*hydro|van\s*der\s*waal|vanderwaal|tương\s*tác\s*yếu|liên\s*kết\s*H\b', re.I)

    ch_cnt, type_cnt, ans_cnt = {}, {}, {}
    prev_ans = None
    for i, q in enumerate(QUESTIONS, 1):
        full = q["stem"] + " " + " ".join(q["options"].values()) + " " + q["solution"]
        assert not forbidden_topic.search(full), f"Forbidden topic found in Q{i}: {forbidden_topic.search(full).group(0)}"
        assert q["answer"] != prev_ans, f"Consecutive identical answer at Q{i}: {q['answer']}"
        prev_ans = q["answer"]
        ch_cnt[q["ch"]] = ch_cnt.get(q["ch"], 0) + 1
        type_cnt[q["type"]] = type_cnt.get(q["type"], 0) + 1
        ans_cnt[q["answer"]] = ans_cnt.get(q["answer"], 0) + 1

    print("Chapter breakdown:", ch_cnt)
    print("Type breakdown (LT=Lý thuyết, TT=Tính toán, LTD=Lý thuyết đếm):", type_cnt)
    print("Answer key distribution:", dict(sorted(ans_cnt.items())))

    out_dir = r"c:\Antigravity_Thanh\San_Pham"
    hs_path = os.path.join(out_dir, "De_On_Tap_HK1_Hoa_10_Ch123_De02_40Cau_HocSinh.docx")
    gv_path = os.path.join(out_dir, "De_On_Tap_HK1_Hoa_10_Ch123_De02_40Cau_GiaoVien.docx")
    az_path = os.path.join(out_dir, "De_On_Tap_HK1_Hoa_10_Ch123_De02_40Cau_Azota.docx")

    generate_standard_docx(hs_path, is_teacher=False)
    generate_standard_docx(gv_path, is_teacher=True)
    generate_azota_docx(az_path)


if __name__ == "__main__":
    main()
