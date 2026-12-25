# -*- coding: utf-8 -*-
"""
ĐỀ KIỂM TRA HỌC KÌ I – HÓA HỌC 10 (CHUẨN CẤU TRÚC BGD&ĐT – PHÂN LOẠI MẠNH)
- Cấu trúc chuẩn BGD&ĐT (10,0 điểm – 50 phút):
  + PHẦN I (4,5 điểm): 18 câu trắc nghiệm nhiều phương án lựa chọn (0,25 đ/câu).
  + PHẦN II (4,0 điểm): 4 câu trắc nghiệm Đúng / Sai (mỗi câu 4 ý a, b, c, d; 1,0 đ/câu).
  + PHẦN III (1,5 điểm): 6 câu trắc nghiệm Trả lời ngắn (0,25 đ/câu – vận dụng & vận dụng cao).
- Phạm vi: Chương 1, Chương 2, Chương 3 (KHÔNG lấy nội dung bài Liên kết Hydrogen & tương tác van der Waals).
- Định dạng chuẩn FORM ĐỀ KIỂM TRA Thầy Trần Văn Thạnh (TUYỆT ĐỐI KHÔNG DÙNG TABLE trong phần nội dung).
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


def render_text_clean(p, text, base_font="Times New Roman", base_size=10.5,
                      base_bold=False, base_italic=False, base_color=None):
    """
    Render văn bản giàu định dạng:
      *text*  -> in đậm (giữ nguyên màu base_color)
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
        ("LỚP HÓA THẦY TRẦN VĂN THẠNH", "ĐỀ KIỂM TRA CUỐI HỌC KÌ I (CHUẨN BGD)", 10, True, 11, True),
        ("ĐỀ PHÂN LOẠI MẠNH (CHƯƠNG 1, 2, 3)", "MÔN: HOÁ HỌC - LỚP 10", 10, True, 11, True),
        (f"(Đề thi có {num_pages} trang)", "Thời gian làm bài: 50 phút | MÃ ĐỀ: 103", 9.5, False, 10, True),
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
        "(Cho biết nguyên tử khối: H = 1; Be = 9; C = 12; N = 14; O = 16; F = 19; Na = 23; Mg = 24; Al = 27; Si = 28; P = 31; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Cu = 64; Sr = 88; Ba = 137; Au = 196,97. Thể tích 1 mol khí ở đkc 25^o^C, 1 bar là 24,79 lít).",
        base_size=9.5,
        base_italic=True,
    )

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def add_section_header_clean(doc, title, subtitle=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    render_text_clean(p, title, base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY)
    if subtitle:
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(4)
        render_text_clean(p2, subtitle, base_size=10.5, base_italic=True)


def render_solution_block(doc, sol_text):
    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(2)
    p_head.paragraph_format.space_after = Pt(1)
    render_text_clean(p_head, "► Lời giải chi tiết:", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    for sline in sol_text.strip().split("\n"):
        sline = sline.strip()
        if not sline:
            continue
        p_s = doc.add_paragraph()
        p_s.paragraph_format.left_indent = Cm(0.8)
        p_s.paragraph_format.space_before = Pt(0.5)
        p_s.paragraph_format.space_after = Pt(1)
        p_s.paragraph_format.line_spacing = 1.12
        render_text_clean(p_s, sline, base_size=10)


def render_single_option_clean(p, label, text, is_correct=False, is_teacher=False, base_size=10.5):
    if is_teacher and is_correct:
        r_lbl = p.add_run(f"{label}. ")
        set_run_style(r_lbl, font_size=base_size, bold=True, color=COLOR_CORRECT)
        render_text_clean(p, text, base_size=base_size, base_bold=True, base_color=COLOR_CORRECT)
    else:
        r_lbl = p.add_run(f"{label}. ")
        set_run_style(r_lbl, font_size=base_size, bold=True, color=None)
        render_text_clean(p, text, base_size=base_size, base_bold=False, base_color=None)


def render_p1_question(doc, q_num, q, is_teacher=False):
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

    labels = ["A", "B", "C", "D"]
    opts_dict = q["options"]
    correct_key = q["answer"]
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

    if is_teacher:
        render_solution_block(doc, q["solution"])


def render_p2_question(doc, q_num, q, is_teacher=False):
    lines = q["stem"].strip().split("\n")
    p0 = doc.add_paragraph()
    p0.paragraph_format.space_before = Pt(4)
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
        p_ext.paragraph_format.left_indent = Cm(0.4)
        p_ext.paragraph_format.space_before = Pt(0.5)
        p_ext.paragraph_format.space_after = Pt(1)
        p_ext.paragraph_format.line_spacing = 1.15
        render_text_clean(p_ext, txt, base_size=10.5)

    for key in ["a", "b", "c", "d"]:
        stmt_text, is_true = q["items"][key]
        p_st = doc.add_paragraph()
        p_st.paragraph_format.left_indent = Cm(0.5)
        p_st.paragraph_format.space_before = Pt(1)
        p_st.paragraph_format.space_after = Pt(1.5)
        p_st.paragraph_format.line_spacing = 1.15
        r_k = p_st.add_run(f"{key}) ")
        set_run_style(r_k, font_size=10.5, bold=True)
        render_text_clean(p_st, stmt_text, base_size=10.5)
        if is_teacher:
            r_ar = p_st.add_run("  ➔ ")
            set_run_style(r_ar, font_size=10.5, bold=True, color=COLOR_CORRECT)
            r_ans = p_st.add_run("(Đúng)" if is_true else "(Sai)")
            set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)

    if is_teacher:
        render_solution_block(doc, q["solution"])


def render_p3_question(doc, q_num, q, is_teacher=False):
    lines = q["stem"].strip().split("\n")
    p0 = doc.add_paragraph()
    p0.paragraph_format.space_before = Pt(4)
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
        p_ext.paragraph_format.left_indent = Cm(0.4)
        p_ext.paragraph_format.space_before = Pt(0.5)
        p_ext.paragraph_format.space_after = Pt(1)
        p_ext.paragraph_format.line_spacing = 1.15
        render_text_clean(p_ext, txt, base_size=10.5)

    if is_teacher:
        p_ans = doc.add_paragraph()
        p_ans.paragraph_format.left_indent = Cm(0.4)
        p_ans.paragraph_format.space_before = Pt(1.5)
        p_ans.paragraph_format.space_after = Pt(1)
        r_a = p_ans.add_run(f"► Đáp án: {q['answer']}")
        set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)
        render_solution_block(doc, q["solution"])
    else:
        p_tr = doc.add_paragraph()
        p_tr.paragraph_format.left_indent = Cm(0.4)
        p_tr.paragraph_format.space_before = Pt(1.5)
        p_tr.paragraph_format.space_after = Pt(3)
        render_text_clean(p_tr, "*Trả lời:* ..............................", base_size=10.5)


def render_summary_answer_key_no_table(doc):
    """Bảng đáp án tổng hợp cả 3 phần ở cuối Bản Giáo Viên (KHÔNG dùng bảng)."""
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    render_text_clean(p_title, "BẢNG ĐÁP ÁN TỔNG HỢP (MÃ ĐỀ 103)", base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY)

    # Phần I (3 hàng x 6 cột)
    p_h1 = doc.add_paragraph()
    p_h1.paragraph_format.space_before = Pt(3)
    p_h1.paragraph_format.space_after = Pt(2)
    render_text_clean(p_h1, "*PHẦN I (18 câu – 4,5 điểm):*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    for row_start in range(0, len(PART1_QUESTIONS), 6):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        for col in range(1, 6):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(col * 3.0), WD_TAB_ALIGNMENT.LEFT)
        for offset in range(6):
            idx = row_start + offset
            if idx >= len(PART1_QUESTIONS):
                break
            if offset > 0:
                p.add_run("\t")
            r_n = p.add_run(f"Câu {idx + 1:02d}: ")
            set_run_style(r_n, font_size=10.5, bold=True)
            r_a = p.add_run(PART1_QUESTIONS[idx]["answer"])
            set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)

    # Phần II
    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(4)
    p_h2.paragraph_format.space_after = Pt(2)
    render_text_clean(p_h2, "*PHẦN II (4 câu – 4,0 điểm):*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    for idx, q in enumerate(PART2_QUESTIONS, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        r_c = p.add_run(f"Câu {idx}:  ")
        set_run_style(r_c, font_size=10.5, bold=True)
        parts_str = "   |   ".join(f"{k}) {'Đúng' if q['items'][k][1] else 'Sai'}" for k in ["a", "b", "c", "d"])
        r_v = p.add_run(parts_str)
        set_run_style(r_v, font_size=10.5, bold=True, color=COLOR_CORRECT)

    # Phần III
    p_h3 = doc.add_paragraph()
    p_h3.paragraph_format.space_before = Pt(4)
    p_h3.paragraph_format.space_after = Pt(2)
    render_text_clean(p_h3, "*PHẦN III (6 câu – 1,5 điểm):*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    p3 = doc.add_paragraph()
    p3.paragraph_format.space_before = Pt(1)
    p3.paragraph_format.space_after = Pt(2)
    p3.paragraph_format.tab_stops.clear_all()
    for col in range(1, 6):
        p3.paragraph_format.tab_stops.add_tab_stop(Cm(col * 3.0), WD_TAB_ALIGNMENT.LEFT)
    for idx, q in enumerate(PART3_QUESTIONS):
        if idx > 0:
            p3.add_run("\t")
        r_n = p3.add_run(f"Câu {idx + 1}: ")
        set_run_style(r_n, font_size=10.5, bold=True)
        r_a = p3.add_run(str(q["answer"]))
        set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)


# ==============================================================================
# PHẦN I: 18 CÂU TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN (4,5 ĐIỂM)
# ==============================================================================
PART1_QUESTIONS = [
    # --- CHƯƠNG 1 (Câu 1 -> 6) ---
    {
        "ch": "C1", "level": "NB",
        "stem": "Khi so sánh khối lượng và điện tích của các hạt cơ bản trong nguyên tử, phát biểu nào sau đây *đúng*?",
        "options": {
            "A": "Khối lượng nguyên tử gần bằng tổng khối lượng các electron ở lớp vỏ.",
            "B": "Hạt proton và hạt neutron có khối lượng xấp xỉ nhau và bằng khoảng 1 amu.",
            "C": "Hạt electron có khối lượng xấp xỉ bằng khối lượng hạt proton.",
            "D": "Điện tích tuyệt đối của hạt proton lớn hơn điện tích tuyệt đối của hạt electron.",
        },
        "answer": "B",
        "solution": (
            "m~p~ ≈ 1,673.10^-27^ kg ≈ 1 amu; m~n~ ≈ 1,675.10^-27^ kg ≈ 1 amu; m~e~ ≈ 9,109.10^-31^ kg ≈ 0,00055 amu (rất nhỏ so với m~p~, m~n~).\n"
            "Điện tích tuyệt đối của proton (+e) và electron (–e) có độ lớn bằng nhau (1,602.10^-19^ C).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C1", "level": "NB",
        "stem": "Số orbital nguyên tử (AO) tối đa trong các phân lớp s, p, d, f lần lượt là",
        "options": {
            "A": "1, 3, 5, 7.",
            "B": "2, 6, 10, 14.",
            "C": "1, 4, 9, 16.",
            "D": "1, 2, 3, 4.",
        },
        "answer": "A",
        "solution": (
            "Số AO trong các phân lớp s, p, d, f lần lượt là 1, 3, 5, 7 (tương ứng số electron tối đa là 2, 6, 10, 14).\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "level": "TH",
        "stem": "Cho nguyên tử sắt có số hiệu nguyên tử Z = 26. Cấu hình electron của ion Fe^3+^ ở trạng thái cơ bản là",
        "options": {
            "A": "1s^2^2s^2^2p^6^3s^2^3p^6^3d^3^4s^2^.",
            "B": "1s^2^2s^2^2p^6^3s^2^3p^6^3d^6^.",
            "C": "1s^2^2s^2^2p^6^3s^2^3p^6^3d^5^.",
            "D": "1s^2^2s^2^2p^6^3s^2^3p^6^3d^4^4s^1^.",
        },
        "answer": "C",
        "solution": (
            "Cấu hình electron của nguyên tử Fe (Z = 26): 1s^2^2s^2^2p^6^3s^2^3p^6^3d^6^4s^2^.\n"
            "Khi tạo ion Fe^3+^, nguyên tử Fe nhường lần lượt 2 electron ở lớp ngoài cùng 4s^2^ trước, sau đó nhường tiếp 1 electron ở phân lớp 3d^6^:\n"
            "⇒ Cấu hình của Fe^3+^ là 1s^2^2s^2^2p^6^3s^2^3p^6^3d^5^ (bán bão hòa 3d^5^ bền vững).\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C1", "level": "TH",
        "stem": "Ở trạng thái cơ bản, nguyên tử của nguyên tố nào sau đây có *nhiều electron độc thân nhất*?",
        "options": {
            "A": "N (Z = 7).",
            "B": "P (Z = 15).",
            "C": "Fe (Z = 26).",
            "D": "Cr (Z = 24).",
        },
        "answer": "D",
        "solution": (
            "Xét số electron độc thân ở trạng thái cơ bản:\n"
            "• N (Z = 7): [He]2s^2^2p^3^ ⇒ 3 electron độc thân.\n"
            "• P (Z = 15): [Ne]3s^2^3p^3^ ⇒ 3 electron độc thân.\n"
            "• Fe (Z = 26): [Ar]3d^6^4s^2^ ⇒ phân lớp 3d^6^ có 1 cặp ghép đôi và 4 electron độc thân.\n"
            "• Cr (Z = 24): [Ar]3d^5^4s^1^ ⇒ phân lớp 3d^5^ (5e độc thân) + 4s^1^ (1e độc thân) = *6 electron độc thân* (nhiều nhất).\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C1", "level": "VD",
        "stem": "Ion R^2–^ có tổng số hạt cơ bản (proton, neutron, electron) là 50. Biết trong hạt nhân nguyên tử R có số hạt proton bằng số hạt neutron. Kí hiệu nguyên tử của R là",
        "options": {
            "A": "^32^~16~S.",
            "B": "^16^~8~O.",
            "C": "^34^~16~S.",
            "D": "^28^~14~Si.",
        },
        "answer": "A",
        "solution": (
            "Ion R^2–^ hình thành khi nguyên tử R nhận thêm 2 electron ⇒ tổng số hạt trong R^2–^ là 2Z + N + 2 = 50 ⇒ 2Z + N = 48.\n"
            "Vì Z = N nên 3Z = 48 ⇒ Z = N = 16 (Sulfur, S) ⇒ số khối A = 16 + 16 = 32.\n"
            "Kí hiệu nguyên tử của R là ^32^~16~S.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C1", "level": "VD",
        "stem": (
            "Cho các phát biểu sau về cấu tạo nguyên tử:\n"
            "(1) Trong nguyên tử, số đơn vị điện tích hạt nhân luôn bằng số electron ở lớp vỏ.\n"
            "(2) Các đồng vị của cùng một nguyên tố hóa học có tính chất hóa học tương tự nhau.\n"
            "(3) Nguyên tử ^24^~12~Mg và nguyên tử ^23^~11~Na có cùng số hạt neutron trong hạt nhân.\n"
            "(4) Ở trạng thái cơ bản, nguyên tử Cu (Z = 29) có 1 electron ở phân lớp ngoài cùng và 1 electron độc thân.\n"
            "(5) Phân lớp 3d có mức năng lượng thấp hơn phân lớp 4s nên luôn được điền electron trước phân lớp 4s.\n"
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
            "Xét từng phát biểu:\n"
            "(1) Đúng – Nguyên tử trung hòa điện nên Z = p = e.\n"
            "(2) Đúng – Các đồng vị có cùng cấu hình electron vỏ nguyên tử nên tính chất hóa học tương tự nhau.\n"
            "(3) Đúng – Số neutron của ^24^~12~Mg là 24 – 12 = 12; của ^23^~11~Na là 23 – 11 = 12.\n"
            "(4) Đúng – Cu (Z = 29): [Ar]3d^10^4s^1^ có 1e ở phân lớp ngoài cùng 4s^1^ và đúng 1e độc thân.\n"
            "(5) Sai – Phân lớp 4s có mức năng lượng thấp hơn 3d nên electron được điền vào 4s trước 3d.\n"
            "Có 4 phát biểu đúng là (1), (2), (3), (4).\n"
            "→ Chọn đáp án *C*."
        ),
    },

    # --- CHƯƠNG 2 (Câu 7 -> 12) ---
    {
        "ch": "C2", "level": "NB",
        "stem": "Trong bảng tuần hoàn các nguyên tố hóa học, nguyên tố manganese (Mn, Z = 25) thuộc khối nguyên tố nào và nằm ở nhóm nào?",
        "options": {
            "A": "Nguyên tố s, nhóm IIA.",
            "B": "Nguyên tố d, nhóm VIIB.",
            "C": "Nguyên tố d, nhóm VB.",
            "D": "Nguyên tố p, nhóm VIIA.",
        },
        "answer": "B",
        "solution": (
            "Cấu hình electron của Mn (Z = 25): 1s^2^2s^2^2p^6^3s^2^3p^6^3d^5^4s^2^.\n"
            "Electron cuối cùng điền vào phân lớp 3d ⇒ Mn là nguyên tố d.\n"
            "Số electron hóa trị = 5 + 2 = 7 ⇒ thuộc nhóm VIIB (chu kì 4).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "level": "TH",
        "stem": "Trong hợp chất ion, ion X^3+^ và ion Y^2–^ có cấu hình electron phân lớp ngoài cùng lần lượt là 2p^6^ và 3p^6^. Vị trí của X và Y trong bảng tuần hoàn lần lượt là",
        "options": {
            "A": "chu kì 3, nhóm IIIA và chu kì 3, nhóm VIA.",
            "B": "chu kì 2, nhóm IIIA và chu kì 3, nhóm VIA.",
            "C": "chu kì 3, nhóm IIIA và chu kì 4, nhóm VIA.",
            "D": "chu kì 3, nhóm IIA và chu kì 3, nhóm VIIA.",
        },
        "answer": "A",
        "solution": (
            "• Ion X^3+^ có cấu hình 1s^2^2s^2^2p^6^ (10e) ⇒ nguyên tử X có 10 + 3 = 13e (1s^2^2s^2^2p^6^3s^2^3p^1^, Al) ⇒ chu kì 3, nhóm IIIA.\n"
            "• Ion Y^2–^ có cấu hình 1s^2^2s^2^2p^6^3s^2^3p^6^ (18e) ⇒ nguyên tử Y có 18 – 2 = 16e (1s^2^2s^2^2p^6^3s^2^3p^4^, S) ⇒ chu kì 3, nhóm VIA.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C2", "level": "TH",
        "stem": "Cho các nguyên tố: F (Z = 9), Cl (Z = 17), S (Z = 16), P (Z = 15). Dãy sắp xếp các nguyên tố theo chiều *giảm dần tính phi kim* là",
        "options": {
            "A": "P, S, Cl, F.",
            "B": "Cl, F, S, P.",
            "C": "F, Cl, P, S.",
            "D": "F, Cl, S, P.",
        },
        "answer": "D",
        "solution": (
            "• Trong nhóm VIIA: F ở trên Cl nên tính phi kim của F > Cl.\n"
            "• Trong chu kì 3: Z tăng theo thứ tự P (15) < S (16) < Cl (17) nên tính phi kim tăng dần: P < S < Cl.\n"
            "Kết hợp suy ra thứ tự giảm dần tính phi kim: F > Cl > S > P.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C2", "level": "TH",
        "stem": "Nguyên tố phi kim R có công thức hợp chất khí với hydrogen là RH~3~. Trong oxide cao nhất của R, nguyên tố R chiếm 43,66% về khối lượng. Nguyên tố R là",
        "options": {
            "A": "N (M = 14).",
            "B": "P (M = 31).",
            "C": "As (M = 75).",
            "D": "C (M = 12).",
        },
        "answer": "B",
        "solution": (
            "Hợp chất khí với hydrogen là RH~3~ (hóa trị III) ⇒ hóa trị cao nhất với oxygen là 8 – 3 = V ⇒ công thức oxide cao nhất là R~2~O~5~.\n"
            "Phần trăm khối lượng của R trong R~2~O~5~:\n"
            "%m~R~ = 2M~R~ / (2M~R~ + 80) × 100% = 43,66%\n"
            "⇒ 2M~R~ = 0,4366(2M~R~ + 80) ⇒ 1,1268M~R~ = 34,928 ⇒ M~R~ ≈ 31 (Phosphorus, P).\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C2", "level": "VD",
        "stem": "Hai nguyên tố X và Y thuộc cùng một nhóm A và ở hai chu kì liên tiếp trong bảng tuần hoàn (Z~X~ < Z~Y~), có tổng số hiệu nguyên tử là 32. Phát biểu nào sau đây *không đúng*?",
        "options": {
            "A": "X và Y đều là các nguyên tố kim loại kiềm thổ (nhóm IIA).",
            "B": "Bán kính nguyên tử của Y lớn hơn bán kính nguyên tử của X.",
            "C": "Tính base của X(OH)~2~ mạnh hơn tính base của Y(OH)~2~.",
            "D": "Độ âm điện của X lớn hơn độ âm điện của Y.",
        },
        "answer": "C",
        "solution": (
            "Hai nguyên tố thuộc cùng nhóm A ở hai chu kì liên tiếp nên Z~Y~ – Z~X~ bằng 8 hoặc 18.\n"
            "• Nếu Z~Y~ – Z~X~ = 8 kết hợp Z~X~ + Z~Y~ = 32 ⇒ Z~X~ = 12 (Mg: chu kì 3, nhóm IIA) và Z~Y~ = 20 (Ca: chu kì 4, nhóm IIA) → thỏa mãn.\n"
            "• Nếu Z~Y~ – Z~X~ = 18 ⇒ Z~X~ = 7 (N, chu kì 2), Z~Y~ = 25 (Mn, chu kì 4, nhóm VIIB) → loại.\n"
            "Trong nhóm IIA, từ trên xuống dưới tính kim loại tăng (Ca > Mg) ⇒ tính base của Ca(OH)~2~ *mạnh hơn* Mg(OH)~2~. Vậy C sai.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C2", "level": "VD",
        "stem": (
            "Cho các phát biểu sau về bảng tuần hoàn và định luật tuần hoàn:\n"
            "(1) Tất cả các nguyên tố nhóm B đều là nguyên tố kim loại.\n"
            "(2) Đối với các nguyên tố nhóm A (trừ helium), số thứ tự của nhóm bằng số electron ở lớp ngoài cùng của nguyên tử.\n"
            "(3) Tính base của các hydroxide tăng dần theo thứ tự: Al(OH)~3~ < Mg(OH)~2~ < NaOH < KOH.\n"
            "(4) Hợp chất khí với hydrogen của các nguyên tố nhóm VIA có công thức chung là RH~2~.\n"
            "(5) Trong cùng chu kì 2, nguyên tố có độ âm điện lớn nhất là neon (Ne).\n"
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
            "(1) Đúng – Các nguyên tố nhóm B (kim loại chuyển tiếp, họ lanthanide, actinide) đều là kim loại.\n"
            "(2) Đúng – Các nguyên tố nhóm A (trừ He thuộc nhóm VIIIA chỉ có 2e) đều có số thứ tự nhóm bằng số electron lớp ngoài cùng.\n"
            "(3) Đúng – Tính kim loại tăng dần: Al < Mg < Na < K ⇒ tính base tăng dần: Al(OH)~3~ < Mg(OH)~2~ < NaOH < KOH.\n"
            "(4) Đúng – Nhóm VIA có hóa trị cao nhất với O là VI ⇒ hóa trị với H là 8 – 6 = II ⇒ công thức RH~2~.\n"
            "(5) Sai – Khí hiếm Ne bền vững, không xét giá trị độ âm điện trong bảng tuần hoàn phổ thông; trong chu kì 2, fluorine (F) có độ âm điện lớn nhất.\n"
            "Có 4 phát biểu đúng là (1), (2), (3), (4).\n"
            "→ Chọn đáp án *A*."
        ),
    },

    # --- CHƯƠNG 3 (Câu 13 -> 18) — KHÔNG CÓ LK HYDROGEN & VAN DER WAALS ---
    {
        "ch": "C3", "level": "NB",
        "stem": "Trong các phân tử sau, phân tử nào có nguyên tử trung tâm *không* thỏa mãn quy tắc octet?",
        "options": {
            "A": "CO~2~.",
            "B": "NH~3~.",
            "C": "CH~4~.",
            "D": "BF~3~.",
        },
        "answer": "D",
        "solution": (
            "Nguyên tử B (Z = 5) có 3 electron lớp ngoài cùng; trong phân tử BF~3~, nguyên tử B góp chung 3 electron với 3 nguyên tử F "
            "nên xung quanh B chỉ có *6 electron* (chưa đạt 8 electron theo quy tắc octet). Các phân tử CO~2~, NH~3~, CH~4~ đều thỏa mãn quy tắc octet.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "level": "TH",
        "stem": "Phân tử hoặc ion nào sau đây có chứa *liên kết cho – nhận* (liên kết phối trí)?",
        "options": {
            "A": "CH~4~.",
            "B": "C~2~H~4~.",
            "C": "NH~4~^+^.",
            "D": "CO~2~.",
        },
        "answer": "C",
        "solution": (
            "Trong ion ammonium (NH~4~^+^), ngoài 3 liên kết cộng hóa trị thông thường N–H còn có *1 liên kết cho – nhận* (N → H^+^) "
            "được hình thành khi nguyên tử N dùng cặp electron hóa trị riêng góp chung với orbital trống của ion H^+^.\n"
            "→ Chọn đáp án *C*."
        ),
    },
    {
        "ch": "C3", "level": "TH",
        "stem": "Cho giá trị độ âm điện của các nguyên tố: H (2,20), C (2,55), N (3,04), Cl (3,16), O (3,44). Liên kết cộng hóa trị trong phân tử nào sau đây *phân cực mạnh nhất*?",
        "options": {
            "A": "H~2~O.",
            "B": "HCl.",
            "C": "NH~3~.",
            "D": "CH~4~.",
        },
        "answer": "A",
        "solution": (
            "Tính hiệu độ âm điện Δχ của liên kết trong từng phân tử:\n"
            "• H–O trong H~2~O: Δχ = |3,44 – 2,20| = 1,24 (lớn nhất).\n"
            "• H–Cl trong HCl: Δχ = |3,16 – 2,20| = 0,96.\n"
            "• H–N trong NH~3~: Δχ = |3,04 – 2,20| = 0,84.\n"
            "• H–C trong CH~4~: Δχ = |2,55 – 2,20| = 0,35.\n"
            "Vậy liên kết O–H trong H~2~O phân cực mạnh nhất.\n"
            "→ Chọn đáp án *A*."
        ),
    },
    {
        "ch": "C3", "level": "TH",
        "stem": "Liên kết cộng hóa trị trong phân tử HCl được hình thành do sự xen phủ trục giữa hai orbital nguyên tử nào sau đây?",
        "options": {
            "A": "AO 1s của H và AO 3s của Cl.",
            "B": "AO 1s của H và AO 3p của Cl.",
            "C": "AO 2p của H và AO 3p của Cl.",
            "D": "AO 1s của H và AO 2p của Cl.",
        },
        "answer": "B",
        "solution": (
            "Cấu hình electron: H (1s^1^) có 1 electron độc thân ở AO 1s; Cl ([Ne]3s^2^3p^5^) có 1 electron độc thân ở AO 3p.\n"
            "Khi hình thành phân tử HCl, AO 1s của H xen phủ trục với AO 3p của Cl tạo thành 1 liên kết σ.\n"
            "→ Chọn đáp án *B*."
        ),
    },
    {
        "ch": "C3", "level": "VD",
        "stem": "Cho dãy các chất sau: NaCl, NaOH, NH~4~Cl, CO~2~, K~2~SO~4~, HCl. Có bao nhiêu chất mà trong thành phần *vừa chứa liên kết ion, vừa chứa liên kết cộng hóa trị*?",
        "options": {
            "A": "1.",
            "B": "2.",
            "C": "4.",
            "D": "3.",
        },
        "answer": "D",
        "solution": (
            "Các chất chứa đồng thời cả liên kết ion và liên kết cộng hóa trị là những hợp chất ion có chứa ít nhất một ion đa nguyên tử:\n"
            "• NaOH: liên kết ion giữa Na^+^ và OH^–^; liên kết cộng hóa trị O–H trong OH^–^.\n"
            "• NH~4~Cl: liên kết ion giữa NH~4~^+^ và Cl^–^; liên kết cộng hóa trị N–H trong NH~4~^+^.\n"
            "• K~2~SO~4~: liên kết ion giữa K^+^ và SO~4~^2–^; liên kết cộng hóa trị S–O trong SO~4~^2–^.\n"
            "(NaCl chỉ có liên kết ion; CO~2~ và HCl chỉ có liên kết cộng hóa trị).\n"
            "Vậy có *3* chất thỏa mãn.\n"
            "→ Chọn đáp án *D*."
        ),
    },
    {
        "ch": "C3", "level": "VD",
        "stem": (
            "Cho các phát biểu sau về liên kết hóa học:\n"
            "(1) Liên kết σ được tạo thành do sự xen phủ trục, thường bền vững hơn liên kết π được tạo thành do sự xen phủ bên.\n"
            "(2) Giữa hai nguyên tử cùng loại, khi số lượng liên kết tăng (từ đơn đến đôi, ba) thì độ dài liên kết giảm và năng lượng liên kết tăng.\n"
            "(3) Trong phân tử CO~2~ có 2 liên kết σ và 2 liên kết π.\n"
            "(4) Hợp chất ion dẫn điện tốt ở trạng thái rắn do các ion trong mạng tinh thể chuyển động tự do.\n"
            "(5) Cặp electron dùng chung trong phân tử HCl bị lệch về phía nguyên tử chlorine.\n"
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
            "Xét từng phát biểu:\n"
            "(1) Đúng – Xen phủ trục có vùng xen phủ lớn hơn xen phủ bên nên liên kết σ bền hơn liên kết π.\n"
            "(2) Đúng – Ví dụ liên kết C–C, C=C, C≡C có độ dài giảm dần và năng lượng liên kết tăng dần.\n"
            "(3) Đúng – Công thức cấu tạo O=C=O gồm 2 liên kết đôi ⇒ 2σ và 2π.\n"
            "(4) Sai – Ở trạng thái rắn, các ion bị giữ chặt ở nút mạng tinh thể nên hợp chất ion *không* dẫn điện; chúng chỉ dẫn điện khi nóng chảy hoặc tan trong nước.\n"
            "(5) Đúng – Vì độ âm điện của Cl (3,16) lớn hơn H (2,20).\n"
            "Có 4 phát biểu đúng là (1), (2), (3), (5).\n"
            "→ Chọn đáp án *C*."
        ),
    },
]

# ==============================================================================
# PHẦN II: 4 CÂU TRẮC NGHIỆM ĐÚNG SAI (4,0 ĐIỂM – MỖI CÂU 4 Ý PHÂN HÓA NB->VDC)
# ==============================================================================
PART2_QUESTIONS = [
    {
        "ch": "C1",
        "stem": (
            "Đồng (Copper, Cu, Z = 29) là kim loại màu đỏ có độ dẫn điện và dẫn nhiệt cao, được sử dụng rộng rãi làm dây dẫn điện và hợp kim. "
            "Phổ khối lượng của một mẫu đồng tự nhiên cho thấy đồng gồm hai đồng vị bền là ^63^Cu (chiếm 69,15% số nguyên tử) và ^65^Cu (chiếm 30,85% số nguyên tử)."
        ),
        "items": {
            "a": ("Ở trạng thái cơ bản, cấu hình electron của nguyên tử Cu là [Ar]3d^10^4s^1^ và có 1 electron độc thân.", True),
            "b": ("Trong một nguyên tử đồng vị ^63^~29~Cu, số hạt mang điện nhiều hơn số hạt không mang điện là 24 hạt.", True),
            "c": ("Nguyên tử khối trung bình của mẫu đồng trên bằng 63,54.", False),
            "d": ("Lấy 16,0 gam muối khan CuSO~4~ (điều chế từ mẫu đồng trên, biết M~S~ = 32, M~O~ = 16). Khối lượng đồng vị ^63^Cu có trong lượng muối đó xấp xỉ 4,37 gam.", True),
        },
        "solution": (
            "a) *Đúng:* Cu (Z = 29) có sự chuyển 1e từ 4s sang 3d để đạt phân lớp 3d^10^ bão hòa bền vững: [Ar]3d^10^4s^1^ (có 1 electron độc thân ở 4s^1^).\n"
            "b) *Đúng:* Nguyên tử ^63^~29~Cu có p = e = 29 ⇒ số hạt mang điện = 2 × 29 = 58; số neutron N = 63 – 29 = 34 ⇒ hiệu = 58 – 34 = 24 hạt.\n"
            "c) *Sai:* A~tb~(Cu) = (63 × 69,15 + 65 × 30,85) / 100 = (4356,45 + 2005,25) / 100 = 63,617 ≠ 63,54.\n"
            "d) *Đúng:* M(CuSO~4~) = 63,617 + 32 + 64 = 159,617 g/mol ⇒ n(Cu) = n(CuSO~4~) = 16,0 / 159,617 ≈ 0,10024 mol.\n"
            "   Số mol đồng vị ^63^Cu: n(^63^Cu) = 0,10024 × 69,15% ≈ 0,069316 mol ⇒ m(^63^Cu) = 0,069316 × 63 ≈ 4,367 ≈ 4,37 gam."
        ),
    },
    {
        "ch": "C2",
        "stem": (
            "Cho bốn nguyên tố thuộc nhóm A trong bảng tuần hoàn là X, Y, Z và T thỏa mãn các dữ kiện sau:\n"
            "• X và Y là hai nguyên tố đứng kế tiếp nhau trong cùng một chu kì (Z~X~ < Z~Y~), tổng số hạt mang điện trong hai nguyên tử X và Y là 50.\n"
            "• Z và T là hai nguyên tố thuộc cùng một nhóm A ở hai chu kì liên tiếp (Z~Z~ < Z~T~), tổng số hạt proton trong hai nguyên tử Z và T là 24."
        ),
        "items": {
            "a": ("Ba nguyên tố X, Y và T cùng thuộc chu kì 3 trong bảng tuần hoàn.", True),
            "b": ("Thứ tự tăng dần bán kính nguyên tử của bốn nguyên tố là: X < Y < T < Z.", False),
            "c": ("Oxide cao nhất của Y là oxide lưỡng tính, còn hydroxide cao nhất của T là một acid yếu.", False),
            "d": ("Độ âm điện tăng dần theo thứ tự X < Y < T < Z; hợp chất XZ là hợp chất ion còn TZ~2~ là hợp chất cộng hóa trị.", True),
        },
        "solution": (
            "Xác định 4 nguyên tố:\n"
            "• 2Z~X~ + 2Z~Y~ = 50 ⇒ Z~X~ + Z~Y~ = 25; kết hợp Z~Y~ – Z~X~ = 1 ⇒ Z~X~ = 12 (Mg: chu kì 3, IIA) và Z~Y~ = 13 (Al: chu kì 3, IIIA).\n"
            "• Z~Z~ + Z~T~ = 24; vì cùng nhóm A ở 2 chu kì liên tiếp nên Z~T~ – Z~Z~ = 8 ⇒ Z~Z~ = 8 (O: chu kì 2, VIA) và Z~T~ = 16 (S: chu kì 3, VIA).\n"
            "a) *Đúng:* Mg, Al, S đều thuộc chu kì 3.\n"
            "b) *Sai:* O (2 lớp e) nhỏ nhất; trong chu kì 3, Z tăng nên bán kính giảm (S < Al < Mg). Do đó thứ tự tăng dần đúng phải là Z < T < Y < X.\n"
            "c) *Sai:* Oxide cao nhất của Y là Al~2~O~3~ (oxide lưỡng tính – đúng), nhưng hydroxide cao nhất của T là H~2~SO~4~ (acid *mạnh*, không phải acid yếu).\n"
            "d) *Đúng:* Độ âm điện tăng dần Mg (1,31) < Al (1,61) < S (2,58) < O (3,44); MgO là hợp chất ion, SO~2~ là hợp chất cộng hóa trị."
        ),
    },
    {
        "ch": "C3",
        "stem": (
            "Các hợp chất ion có vai trò quan trọng trong đời sống và công nghiệp (như muối ăn NaCl, vôi nung MgO dùng làm vật liệu chịu lửa, Al~2~O~3~ làm vật liệu gốm kỹ thuật,...). "
            "Cho biết giá trị độ âm điện của một số nguyên tố: Na (0,93); Mg (1,31); Al (1,61); Cl (3,16); O (3,44); F (3,98)."
        ),
        "items": {
            "a": ("Trong tinh thể NaCl, mỗi ion Na^+^ được bao quanh bởi 6 ion Cl^–^ gần nhất và ngược lại.", True),
            "b": ("Các ion đơn nguyên tử Na^+^, Mg^2+^, Al^3+^, O^2–^ và F^–^ đều có cấu hình electron giống nguyên tử khí hiếm neon (Z = 10).", True),
            "c": ("Dựa vào quy ước hiệu độ âm điện (Δχ ≥ 1,7 là liên kết ion), cả bốn hợp chất NaCl, MgO, AlCl~3~ và Al~2~O~3~ đều có liên kết ion.", False),
            "d": ("Nhiệt độ nóng chảy của NaCl cao hơn nhiệt độ nóng chảy của MgO do hiệu độ âm điện của NaCl lớn hơn hiệu độ âm điện của MgO.", False),
        },
        "solution": (
            "a) *Đúng:* Mạng tinh thể lập phương tâm diện của NaCl có số phối trí 6 : 6.\n"
            "b) *Đúng:* Tất cả 5 ion trên đều có đúng 10 electron với cấu hình 1s^2^2s^2^2p^6^ (giống Ne).\n"
            "c) *Sai:* Tính hiệu độ âm điện: Δχ(NaCl) = 2,23 ≥ 1,7 (ion); Δχ(MgO) = 2,13 ≥ 1,7 (ion); Δχ(Al~2~O~3~) = 1,83 ≥ 1,7 (ion); "
            "nhưng Δχ(AlCl~3~) = |3,16 – 1,61| = *1,55 < 1,7* (liên kết cộng hóa trị phân cực).\n"
            "d) *Sai:* Nhiệt độ nóng chảy của MgO (2852^o^C) cao hơn rất nhiều so với NaCl (801^o^C) vì các ion Mg^2+^, O^2–^ có điện tích lớn hơn (±2 so với ±1) "
            "và bán kính nhỏ hơn, làm lực hút tĩnh điện trong mạng tinh thể MgO mạnh hơn rất nhiều."
        ),
    },
    {
        "ch": "C3",
        "stem": (
            "Liên kết cộng hóa trị quyết định cấu trúc hình học, độ bền và tính chất của đa số các phân tử khí và hợp chất hữu cơ. "
            "Xét các phân tử và ion sau: CO~2~, NH~3~, NH~4~^+^, N~2~, C~2~H~4~."
        ),
        "items": {
            "a": ("Trong phân tử CO~2~, vì liên kết C=O là liên kết cộng hóa trị phân cực nên toàn bộ phân tử CO~2~ là phân tử phân cực.", False),
            "b": ("Trong ion NH~4~^+^ có 4 liên kết cộng hóa trị, bao gồm 3 liên kết cộng hóa trị thông thường và 1 liên kết cho – nhận.", True),
            "c": ("Số liên kết σ trong một phân tử C~2~H~4~ lớn hơn số liên kết σ trong một phân tử CO~2~ là 2 liên kết.", False),
            "d": ("Ở điều kiện thường, khí nitrogen (N~2~) rất bền và kém hoạt động hóa học do trong phân tử có liên kết ba N≡N (1σ, 2π) với năng lượng liên kết rất lớn.", True),
        },
        "solution": (
            "a) *Sai:* Dù mỗi liên kết C=O đều phân cực (Δχ = 0,89), nhưng phân tử CO~2~ có cấu tạo *thẳng đối xứng* (O=C=O) nên hai vector lưỡng cực triệt tiêu nhau ⇒ phân tử CO~2~ *không phân cực*.\n"
            "b) *Đúng:* Nguyên tử N trong NH~3~ góp cặp electron hóa trị riêng với ion H^+^ tạo thành 1 liên kết cho – nhận (cùng 3 liên kết N–H sẵn có).\n"
            "c) *Sai:* Phân tử C~2~H~4~ (CH~2~=CH~2~) có 4 liên kết đơn C–H (4σ) và 1 liên kết đôi C=C (1σ, 1π) ⇒ tổng *5 liên kết σ*. "
            "Phân tử CO~2~ (O=C=O) có *2 liên kết σ*. Vậy số liên kết σ của C~2~H~4~ nhiều hơn CO~2~ là 5 – 2 = *3 liên kết* (không phải 2).\n"
            "d) *Đúng:* Liên kết ba N≡N có năng lượng liên kết rất lớn (E~b~ = 945 kJ/mol) nên rất khó bị phá vỡ ở điều kiện thường."
        ),
    },
]

# ==============================================================================
# PHẦN III: 6 CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN (1,5 ĐIỂM – VẬN DỤNG & VẬN DỤNG CAO)
# ==============================================================================
PART3_QUESTIONS = [
    {
        "ch": "C1",
        "stem": (
            "Hợp chất ion A có công thức phân tử MX~2~ (M là kim loại, X là phi kim). Tổng số hạt cơ bản (proton, neutron, electron) trong một phân tử MX~2~ là 140, "
            "trong đó số hạt mang điện nhiều hơn số hạt không mang điện là 44. Số khối của nguyên tử X lớn hơn số khối của nguyên tử M là 11. "
            "Tổng số hạt cơ bản trong ion X^–^ nhiều hơn trong ion M^2+^ là 19 hạt. Xác định số hiệu nguyên tử (Z) của nguyên tố M."
        ),
        "answer": "12",
        "solution": (
            "Gọi Z~M~, N~M~ và Z~X~, N~X~ lần lượt là số proton và số neutron của nguyên tử M và X.\n"
            "• Tổng hạt và hiệu hạt trong MX~2~:\n"
            "  (2Z~M~ + 4Z~X~) + (N~M~ + 2N~X~) = 140 và (2Z~M~ + 4Z~X~) – (N~M~ + 2N~X~) = 44\n"
            "  ⇒ 2Z~M~ + 4Z~X~ = 92 ⇒ Z~M~ + 2Z~X~ = 46  (1).\n"
            "• Số khối của X lớn hơn M là 11: (Z~X~ + N~X~) – (Z~M~ + N~M~) = 11  (2).\n"
            "• Tổng hạt trong X^–^ nhiều hơn trong M^2+^ là 19:\n"
            "  (2Z~X~ + N~X~ + 1) – (2Z~M~ + N~M~ – 2) = 19 ⇒ (2Z~X~ + N~X~) – (2Z~M~ + N~M~) = 16  (3).\n"
            "• Lấy (3) trừ (2): Z~X~ – Z~M~ = 5  (4).\n"
            "• Từ (1) và (4): 3Z~M~ + 10 = 46 ⇒ Z~M~ = 12 (Mg) và Z~X~ = 17 (Cl; hợp chất là MgCl~2~)."
        ),
    },
    {
        "ch": "C1",
        "stem": (
            "Ở 20^o^C, khối lượng riêng của kim loại vàng (Au) là 19,32 g/cm^3^ và khối lượng mol nguyên tử là 196,97 g/mol. "
            "Giả thiết trong tinh thể, các nguyên tử Au là những hình cầu chiếm 74% thể tích tinh thể, phần còn lại là khe rỗng. "
            "Cho π = 3,1416 và số Avogadro N~A~ = 6,022.10^23^ mol^-1^. Tính bán kính nguyên tử của Au theo đơn vị picômét (pm), làm tròn kết quả đến hàng đơn vị."
        ),
        "answer": "144",
        "solution": (
            "• Khối lượng của 1 nguyên tử Au: m~1nt~ = 196,97 / (6,022 × 10^23^) ≈ 3,27084 × 10^-22^ g.\n"
            "• Thể tích tinh thể ứng với 1 nguyên tử Au: V~tt~ = m~1nt~ / D = (3,27084 × 10^-22^) / 19,32 ≈ 1,69298 × 10^-23^ cm^3^.\n"
            "• Thể tích thực của 1 nguyên tử Au (chiếm 74%): V~1nt~ = 0,74 × V~tt~ ≈ 1,25281 × 10^-23^ cm^3^.\n"
            "• Từ V~1nt~ = (4/3)πr^3^ ⇒ r = [(3 × 1,25281 × 10^-23^) / (4 × 3,1416)]^(1/3)^ ≈ 1,4408 × 10^-8^ cm = 144,08 pm ≈ 144 pm."
        ),
    },
    {
        "ch": "C1",
        "stem": (
            "Trong tự nhiên, nguyên tố chlorine có hai đồng vị bền là ^35^Cl (chiếm 75,77% số nguyên tử) và ^37^Cl (chiếm 24,23% số nguyên tử). "
            "Tính thành phần phần trăm về khối lượng của đồng vị ^35^Cl trong hợp chất potassium chlorate (KClO~3~), biết nguyên tử khối của K = 39 và O = 16 (làm tròn kết quả đến hàng phần mười)."
        ),
        "answer": "21,7",
        "solution": (
            "• Nguyên tử khối trung bình của Cl: A~tb~(Cl) = (35 × 75,77 + 37 × 24,23) / 100 = 35,4846.\n"
            "• Phân tử khối trung bình của KClO~3~: M(KClO~3~) = 39 + 35,4846 + 3 × 16 = 122,4846.\n"
            "• Xét 1 mol KClO~3~ có 1 mol nguyên tử Cl, trong đó có 0,7577 mol đồng vị ^35^Cl.\n"
            "• Phần trăm khối lượng của đồng vị ^35^Cl trong KClO~3~:\n"
            "  %m(^35^Cl) = (0,7577 × 35) / 122,4846 × 100% = 26,5195 / 122,4846 × 100% ≈ 21,65% ≈ 21,7%."
        ),
    },
    {
        "ch": "C2",
        "stem": (
            "Hòa tan hoàn toàn 6,4 gam hỗn hợp gồm hai kim loại thuộc nhóm IIA ở hai chu kì liên tiếp trong bảng tuần hoàn bằng dung dịch HCl dư, "
            "thu được 4,958 lít khí H~2~ (ở điều kiện chuẩn 25^o^C, 1 bar). "
            "Tính thành phần phần trăm về khối lượng của kim loại có nguyên tử khối lớn hơn trong hỗn hợp ban đầu (làm tròn kết quả đến hàng phần mười)."
        ),
        "answer": "62,5",
        "solution": (
            "• Số mol khí H~2~: n(H~2~) = 4,958 / 24,79 = 0,20 mol.\n"
            "• Gọi M~tb~ là kim loại trung bình thay thế hai kim loại nhóm IIA:\n"
            "  M~tb~ + 2HCl → M~tb~Cl~2~ + H~2~↑\n"
            "  ⇒ n(hh) = n(H~2~) = 0,20 mol ⇒ M~tb~ = 6,4 / 0,20 = 32,0 g/mol.\n"
            "• Hai kim loại nhóm IIA ở hai chu kì liên tiếp thỏa mãn M~1~ < 32 < M~2~ là Mg (24) và Ca (40).\n"
            "• Đặt n(Mg) = x mol, n(Ca) = y mol ⇒ x + y = 0,20 và 24x + 40y = 6,4 ⇒ x = 0,10 mol; y = 0,10 mol.\n"
            "• Phần trăm khối lượng của Ca (kim loại có nguyên tử khối lớn hơn): %m(Ca) = (0,10 × 40) / 6,4 × 100% = 62,5%."
        ),
    },
    {
        "ch": "C2",
        "stem": (
            "Nguyên tố phi kim R thuộc nhóm A trong bảng tuần hoàn. Trong oxide cao nhất của R, nguyên tố oxygen chiếm 60% về khối lượng; "
            "còn trong hợp chất khí của R với hydrogen, nguyên tố R chiếm 94,12% về khối lượng. "
            "Xác định phân tử khối của hydroxide ứng với hóa trị cao nhất của R."
        ),
        "answer": "98",
        "solution": (
            "Giả sử R thuộc nhóm nA (với 4 ≤ n ≤ 7) ⇒ hóa trị cao nhất với oxygen là n, hóa trị trong hợp chất khí với hydrogen là (8 – n).\n"
            "• Trong oxide cao nhất (R~2~O~n~): tỉ lệ khối lượng m~O~ / m~R~ = (16n) / (2M~R~) = 60 / 40 = 1,5 ⇒ M~R~ = (16/3)n.\n"
            "• Thử các giá trị n ∈ {4, 5, 6, 7}, chỉ có n = 6 cho nghiệm nguyên phù hợp: M~R~ = (16/3) × 6 = 32 (Sulfur, S).\n"
            "• Kiểm tra với hợp chất khí H~2~S: %m~S~ = 32 / (32 + 2) × 100% = 94,12% (hoàn toàn thỏa mãn).\n"
            "• Hydroxide ứng với hóa trị cao nhất của S là H~2~SO~4~, có phân tử khối M = 2 × 1 + 32 + 4 × 16 = 98."
        ),
    },
    {
        "ch": "C3",
        "stem": (
            "Cho 6 phân tử sau: N~2~, CO~2~, C~2~H~2~, C~2~H~4~, NH~3~, H~2~O. "
            "Gọi a là tổng số liên kết π và b là tổng số cặp electron hóa trị riêng (chưa tham gia liên kết) có trong 6 phân tử trên (mỗi chất xét 1 phân tử). "
            "Tính giá trị của biểu thức (a + b)."
        ),
        "answer": "16",
        "solution": (
            "Viết công thức Lewis và đếm số liên kết π và số cặp electron hóa trị riêng cho từng phân tử:\n"
            "• N~2~ (N≡N): 2 liên kết π; 2 cặp e riêng (mỗi nguyên tử N còn 1 cặp).\n"
            "• CO~2~ (O=C=O): 2 liên kết π; 4 cặp e riêng (mỗi nguyên tử O còn 2 cặp).\n"
            "• C~2~H~2~ (H–C≡C–H): 2 liên kết π; 0 cặp e riêng.\n"
            "• C~2~H~4~ (CH~2~=CH~2~): 1 liên kết π; 0 cặp e riêng.\n"
            "• NH~3~: 0 liên kết π; 1 cặp e riêng (trên nguyên tử N).\n"
            "• H~2~O: 0 liên kết π; 2 cặp e riêng (trên nguyên tử O).\n"
            "Suy ra: a = 2 + 2 + 2 + 1 + 0 + 0 = 7; b = 2 + 4 + 0 + 0 + 1 + 2 = 9 ⇒ a + b = 7 + 9 = 16."
        ),
    },
]


def generate_docx(out_path, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_title_block_clean(doc, is_teacher=is_teacher)

    # PHẦN I
    add_section_header_clean(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (4,5 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 18. Mỗi câu hỏi thí sinh chỉ chọn một phương án (0,25 điểm/câu).",
    )
    for idx, q in enumerate(PART1_QUESTIONS, start=1):
        render_p1_question(doc, idx, q, is_teacher=is_teacher)

    # PHẦN II
    add_section_header_clean(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai (4,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 4. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.",
    )
    for idx, q in enumerate(PART2_QUESTIONS, start=1):
        render_p2_question(doc, idx, q, is_teacher=is_teacher)

    # PHẦN III
    add_section_header_clean(
        doc,
        "PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (1,5 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 6 (0,25 điểm/câu).",
    )
    for idx, q in enumerate(PART3_QUESTIONS, start=1):
        render_p3_question(doc, idx, q, is_teacher=is_teacher)

    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(4)
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    render_text_clean(p_end, "-------------- HẾT --------------", base_size=10.5, base_bold=True)

    if is_teacher:
        render_summary_answer_key_no_table(doc)

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    print(f"Saved: {out_path}")


def main():
    assert len(PART1_QUESTIONS) == 18
    assert len(PART2_QUESTIONS) == 4
    assert len(PART3_QUESTIONS) == 6

    forbidden = re.compile(
        r'liên\s*kết\s*hydrogen|liên\s*kết\s*hiđro|liên\s*kết\s*hydro|van\s*der\s*waal|vanderwaal|tương\s*tác\s*yếu|liên\s*kết\s*H\b',
        re.I,
    )
    ans_cnt = {}
    for i, q in enumerate(PART1_QUESTIONS, 1):
        full = q["stem"] + " " + " ".join(q["options"].values()) + " " + q["solution"]
        assert not forbidden.search(full), f"Forbidden term in P1 Q{i}"
        ans_cnt[q["answer"]] = ans_cnt.get(q["answer"], 0) + 1
    for i, q in enumerate(PART2_QUESTIONS, 1):
        full = q["stem"] + " " + " ".join(v[0] for v in q["items"].values()) + " " + q["solution"]
        assert not forbidden.search(full), f"Forbidden term in P2 Q{i}"
    for i, q in enumerate(PART3_QUESTIONS, 1):
        full = q["stem"] + " " + q["solution"]
        assert not forbidden.search(full), f"Forbidden term in P3 Q{i}"

    print("Part I answer distribution:", dict(sorted(ans_cnt.items())))

    out_dir = r"c:\Antigravity_Thanh\San_Pham"
    hs_path = os.path.join(out_dir, "De_Kiem_Tra_HK1_Hoa_10_ChuanBGD_PhanLoai_Ma103_HocSinh.docx")
    gv_path = os.path.join(out_dir, "De_Kiem_Tra_HK1_Hoa_10_ChuanBGD_PhanLoai_Ma103_GiaoVien.docx")

    generate_docx(hs_path, is_teacher=False)
    generate_docx(gv_path, is_teacher=True)


if __name__ == "__main__":
    main()
