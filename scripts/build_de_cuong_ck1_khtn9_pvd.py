# -*- coding: utf-8 -*-
"""
BIÊN SOẠN 2 FILE WORD (.docx) CHUẨN FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH):
1. Bản Học sinh: De_Cuong_On_Tap_CK1_KHTN_9_PhamVanDong_HocSinh.docx
2. Bản Giáo viên (có đáp án và lời giải chi tiết dưới mỗi câu):
   De_Cuong_On_Tap_CK1_KHTN_9_PhamVanDong_GiaoVien.docx

Đề cương: TRƯỜNG THCS PHẠM VĂN ĐỒNG - TỔ KHTN - CN
ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KÌ 1 - MÔN KHTN LỚP 9 - Năm học 2025-2026
Gồm 3 lĩnh vực: KHTN 1 (Vật lí), KHTN 2 (Hóa học), KHTN 3 (Sinh học).
TUYỆT ĐỐI KHÔNG DÙNG BẢNG (TABLE) TRONG NỘI DUNG.
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_HF_RED, COLOR_PRIMARY, COLOR_CORRECT, COLOR_SOLUTION,
    COLOR_GRAY, COLOR_BORDER_GREY_HEX,
    add_p_border_bottom, set_run_style, setup_header_footer,
    add_student_writing_lines
)

COLOR_BLACK = RGBColor(0, 0, 0)
COLOR_DOMAIN = RGBColor(183, 28, 28)   # Đỏ đô đậm cho tiêu đề lĩnh vực KHTN 1, 2, 3
COLOR_SUBSEC = RGBColor(21, 101, 192)  # Xanh lam đậm cho tiêu mục dạng bài

IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_ck1_pvd"
OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"


def render_inline(p, text, base_size=10.5, base_bold=False, base_italic=False, base_color=None):
    """
    Phân tích cú pháp lồng nhau sạch đẹp:
    - **text**: in đậm (giữ nguyên màu base_color, không tự chuyển đỏ)
    - _text_: in nghiêng
    - ~text~: chỉ số dưới (Subscript)
    - ^text^: chỉ số trên (Superscript)
    """
    # Tách bold **...** trước
    parts = re.split(r'(\*\*[^*]+\*\*)', text)
    for part in parts:
        if not part:
            continue
        if part.startswith('**') and part.endswith('**'):
            inner = part[2:-2]
            _render_sub_sup_italic(p, inner, base_size, True, base_italic, base_color)
        else:
            _render_sub_sup_italic(p, part, base_size, base_bold, base_italic, base_color)


def _render_sub_sup_italic(p, text, base_size, is_bold, base_italic, base_color):
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^|_[^_]+_)', text)
    for tok in tokens:
        if not tok:
            continue
        it = base_italic
        sub = False
        sup = False
        content = tok
        if tok.startswith('_') and tok.endswith('_'):
            it = True
            content = tok[1:-1]
            # Xử lý sub/sup bên trong chữ nghiêng nếu có
            sub_toks = re.split(r'(~[^~]+~|\^[^\^]+\^)', content)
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
            continue
        elif tok.startswith('~') and tok.endswith('~'):
            sub = True
            content = tok[1:-1]
        elif tok.startswith('^') and tok.endswith('^'):
            sup = True
            content = tok[1:-1]
        r = p.add_run(content)
        set_run_style(r, font_size=base_size, bold=is_bold, italic=it, subscript=sub, superscript=sup, color=base_color)


def add_para(doc, text, size=10.5, bold=False, italic=False, color=None,
             left_indent=0.0, space_before=1.5, space_after=2.0, align=None):
    p = doc.add_paragraph()
    if left_indent:
        p.paragraph_format.left_indent = Cm(left_indent)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if align is not None:
        p.alignment = align
    render_inline(p, text, base_size=size, base_bold=bold, base_italic=italic, base_color=color)
    return p


def add_title_block(doc, is_teacher=False):
    headers_data = [
        ("TRƯỜNG THCS PHẠM VĂN ĐỒNG", "ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KÌ 1", 10.5, True, 11.5, True),
        ("TỔ KHTN – CN", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9", 10.5, True, 11.0, True),
        ("Năm học 2025 – 2026", "Gồm 3 lĩnh vực: Vật lí – Hóa học – Sinh học", 9.5, False, 10.0, False),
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
        p_gv = doc.add_paragraph()
        p_gv.paragraph_format.space_before = Pt(3)
        p_gv.paragraph_format.space_after = Pt(3)
        p_gv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rgv = p_gv.add_run("(BẢN GIÁO VIÊN -- CÓ ĐÁP ÁN VÀ LỜI GIẢI CHI TIẾT)")
        set_run_style(rgv, font_size=11, bold=True, color=COLOR_CORRECT)

    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(3)
    render_inline(
        p_info,
        "**Họ và tên học sinh:** ........................................................................... **Lớp:** 9/........",
        base_size=10.5
    )

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="6")


def add_domain_header(doc, title, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title)
    set_run_style(r, font_size=13, bold=True, color=COLOR_DOMAIN)
    add_p_border_bottom(p, color="B71C1C", sz="6")


def add_part_header(doc, title, subtitle=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    render_inline(p, f"**{title}**", base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY)
    if subtitle:
        add_para(doc, f"_{subtitle}_", size=10.5, italic=True, space_before=0, space_after=3)


def add_sub_header(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    render_inline(p, f"**{title}**", base_size=10.5, base_bold=True, base_color=COLOR_SUBSEC)


def add_image_centered(doc, filename, width_cm=15.5, caption=None):
    path = os.path.join(IMG_DIR, filename)
    if not os.path.exists(path):
        add_para(doc, f"_[Thiếu hình ảnh: {filename}]_", size=9.5, italic=True, color=COLOR_CORRECT, align=WD_ALIGN_PARAGRAPH.CENTER)
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(path, width=Cm(width_cm))
    if caption:
        add_para(doc, f"_{caption}_", size=9.5, italic=True, color=COLOR_GRAY, space_before=0, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER)


def add_question_prompt(doc, q_label, q_body, extra_lines=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    r_lbl = p.add_run(q_label + " ")
    set_run_style(r_lbl, font_size=10.5, bold=True)
    render_inline(p, q_body, base_size=10.5)
    if extra_lines:
        for line in extra_lines:
            add_para(doc, line, size=10.5, left_indent=0.6, space_before=1, space_after=1)


def _render_mcq_option(p, label, body, is_correct, is_teacher):
    if is_teacher and is_correct:
        r_lbl = p.add_run(f"{label}. ")
        set_run_style(r_lbl, font_size=10.5, bold=True, color=COLOR_CORRECT)
        render_inline(p, body, base_size=10.5, base_bold=True, base_color=COLOR_CORRECT)
    else:
        r_lbl = p.add_run(f"{label}. ")
        set_run_style(r_lbl, font_size=10.5, bold=True)
        render_inline(p, body, base_size=10.5)


def add_mcq_options(doc, options, correct_letter, is_teacher=False):
    """
    options: list of 4 strings (không kèm 'A. ', 'B. ', ...).
    Tự động chọn layout 1 dòng / 2 dòng / 4 dòng dùng Tab Stops - KHÔNG DÙNG TABLE.
    """
    labels = ["A", "B", "C", "D"]
    clean_lens = [len(re.sub(r'[*_~^]', '', o)) + 3 for o in options]
    max_len = max(clean_lens)

    if max_len <= 18:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(4.5), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(13.5), WD_TAB_ALIGNMENT.LEFT)
        for i, (lbl, body) in enumerate(zip(labels, options)):
            if i > 0:
                p.add_run('\t')
            _render_mcq_option(p, lbl, body, lbl == correct_letter, is_teacher)
    elif max_len <= 38:
        for row_idx in (0, 2):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1.5 if row_idx == 2 else 1)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
            _render_mcq_option(p, labels[row_idx], options[row_idx], labels[row_idx] == correct_letter, is_teacher)
            p.add_run('\t')
            _render_mcq_option(p, labels[row_idx + 1], options[row_idx + 1], labels[row_idx + 1] == correct_letter, is_teacher)
    else:
        for lbl, body in zip(labels, options):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.15
            _render_mcq_option(p, lbl, body, lbl == correct_letter, is_teacher)


def add_solution_block(doc, lines, answer_banner=None, image_file=None, image_width=10.5, image_caption=None):
    """Hiển thị đáp án ngắn (nếu có) và lời giải chi tiết KHÔNG DÙNG TABLE."""
    if answer_banner:
        p_ans = doc.add_paragraph()
        p_ans.paragraph_format.left_indent = Cm(0.4)
        p_ans.paragraph_format.space_before = Pt(2)
        p_ans.paragraph_format.space_after = Pt(1)
        render_inline(p_ans, f"► **Đáp án:** {answer_banner}", base_size=10.5, base_bold=True, base_color=COLOR_CORRECT)

    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(2.5)
    p_head.paragraph_format.space_after = Pt(1)
    r = p_head.add_run("► Lời giải chi tiết:")
    set_run_style(r, font_size=10.5, bold=True, color=COLOR_SOLUTION)

    if image_file:
        add_image_centered(doc, image_file, width_cm=image_width, caption=image_caption)

    for line in lines:
        add_para(doc, line, size=10.0, left_indent=0.8, space_before=1.0, space_after=1.5)


def add_mcq_question(doc, num, prompt, options, correct_letter, solution_lines, is_teacher=False, extra_lines=None):
    add_question_prompt(doc, f"Câu {num}.", prompt, extra_lines=extra_lines)
    add_mcq_options(doc, options, correct_letter, is_teacher=is_teacher)
    if is_teacher:
        add_solution_block(doc, solution_lines)


def add_tf_question(doc, num, prompt, statements, solution_lines, is_teacher=False):
    """
    statements: list of tuples (letter, text, "Đúng" or "Sai")
    KHÔNG DÙNG TABLE.
    """
    add_question_prompt(doc, f"Câu {num}.", prompt)
    for letter, text, ans in statements:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.line_spacing = 1.15
        r_lbl = p.add_run(f"{letter}) ")
        set_run_style(r_lbl, font_size=10.5, bold=True)
        render_inline(p, text, base_size=10.5)
        if is_teacher:
            r_arr = p.add_run("  ➔ ")
            set_run_style(r_arr, font_size=10.5, bold=True, color=COLOR_CORRECT)
            r_ans = p.add_run(f"({ans})")
            set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)
    if is_teacher:
        add_solution_block(doc, solution_lines)


def add_short_question(doc, num, prompt, answer, solution_lines, is_teacher=False):
    add_question_prompt(doc, f"Câu {num}.", prompt)
    if not is_teacher:
        add_para(doc, "**Trả lời:** ........................................................................................................",
                 size=10.5, left_indent=0.5, space_before=1, space_after=3)
    else:
        add_solution_block(doc, solution_lines, answer_banner=answer)


def add_essay_question(doc, label, prompt, sub_items, solution_lines, is_teacher=False,
                       writing_lines=5, image_file=None, image_width=10.5, image_caption=None):
    add_question_prompt(doc, label, prompt, extra_lines=sub_items)
    if not is_teacher:
        add_student_writing_lines(doc, num_lines=writing_lines)
    else:
        add_solution_block(doc, solution_lines, image_file=image_file, image_width=image_width, image_caption=image_caption)


# ==============================================================================
# XÂY DỰNG NỘI DUNG CHI TIẾT 3 LĨNH VỰC
# ==============================================================================

def build_vat_li(doc, is_teacher=False):
    add_domain_header(doc, "KHTN 1: LĨNH VỰC VẬT LÍ", page_break=False)

    # I. LÝ THUYẾT
    add_part_header(doc, "I. LÝ THUYẾT")
    add_sub_header(doc, "1. Chủ đề 1: Năng lượng cơ học")

    # Trình bày 5 đại lượng chuẩn đẹp không dùng Table (dùng Tab Stop gọn gàng)
    quantities = [
        ("Động năng (W~đ~)", "Năng lượng có được do vật đang **chuyển động**.", "W~đ~ = ½ m.v^2^", "Jun (J)"),
        ("Thế năng (W~t~)", "Năng lượng có được do vị trí tương đối (**độ cao**) của vật so với mốc thế năng.", "W~t~ = P.h = 10.m.h", "Jun (J)"),
        ("Cơ năng (W)", "**Tổng** động năng và thế năng của vật.", "W = W~đ~ + W~t~", "Jun (J)"),
        ("Công cơ học (A)", "Công xuất hiện khi có **lực** tác dụng và làm vật **dịch chuyển** theo phương của lực.", "A = F.s", "Jun (J)"),
        ("Công suất (𝒫)", "Đại lượng đặc trưng cho **tốc độ thực hiện công**.", "𝒫 = A / t", "Watt (W)"),
    ]
    for name, defn, formula, unit in quantities:
        add_para(
            doc,
            f"• **{name}:** {defn} — **Công thức:** _{formula}_ — **Đơn vị:** {unit}.",
            size=10.5, left_indent=0.4, space_before=1.5, space_after=1.5
        )

    add_sub_header(doc, "2. Chủ đề 5: Năng lượng với cuộc sống")
    add_para(doc, "**a. Nguồn gốc năng lượng trên Trái Đất:** chủ yếu từ năng lượng đến từ Mặt Trời.", left_indent=0.4)
    add_para(doc, "**b. Năng lượng hóa thạch, năng lượng tái tạo:** nắm vững khái niệm, ví dụ, ưu điểm và nhược điểm của từng loại.", left_indent=0.4)

    add_sub_header(doc, "3. Chủ đề 2: Ánh sáng")
    add_image_centered(doc, "so_do_khuc_xa_pxtp.png", width_cm=16.5,
                       caption="Sơ đồ tóm tắt Khúc xạ ánh sáng và Phản xạ toàn phần")
    add_image_centered(doc, "so_do_tan_sac_thau_kinh.png", width_cm=16.5,
                       caption="Sơ đồ tóm tắt Tán sắc ánh sáng và Thấu kính")

    add_para(doc, "**• Lưu ý cách vẽ ảnh của một vật tạo bởi TKHT và TKPK:**", left_indent=0.2, space_before=3)
    add_para(doc, "– Với vật sáng AB (A ∈ Δ) đặt vuông góc với trục chính, chỉ cần vẽ ảnh của điểm sáng B.", left_indent=0.6)
    add_para(doc, "– Xuất phát từ điểm sáng B vẽ 2 trong 3 tia sáng đặc biệt qua thấu kính.", left_indent=0.6)
    add_para(doc, "– Giao điểm của 2 tia ló qua thấu kính (hoặc đường kéo dài của chúng) chính là ảnh B' của điểm sáng B. Từ B' kẻ vuông góc xuống trục chính tìm được ảnh A' của điểm sáng A.", left_indent=0.6)

    # II. BÀI TẬP
    add_part_header(doc, "II. BÀI TẬP VẬT LÍ")
    add_sub_header(doc, "1. TRẮC NGHIỆM")
    add_para(doc, "_**Dạng 1: Trắc nghiệm nhiều phương án lựa chọn** (Mỗi câu hỏi chỉ chọn một phương án đúng)._", size=10.5, italic=True, space_after=3)

    add_mcq_question(
        doc, 1,
        "Đặc điểm nào sau đây là ưu điểm nổi bật của các nguồn năng lượng tái tạo so với năng lượng hóa thạch?",
        [
            "Khí thải sinh ra trong quá trình vận hành là carbon dioxide nguyên chất.",
            "Chúng có khả năng bổ sung liên tục và không cạn kiệt.",
            "Năng lượng được tạo ra luôn ổn định, không phụ thuộc vào điều kiện thời tiết.",
            "Chi phí khai thác và lắp đặt ban đầu thấp.",
        ],
        "B",
        [
            "– Các nguồn năng lượng tái tạo (năng lượng mặt trời, gió, nước, sinh khối, địa nhiệt...) có sẵn trong tự nhiên, có khả năng bổ sung liên tục, không bị cạn kiệt và ít gây ô nhiễm môi trường.",
            "– Phương án A sai (năng lượng tái tạo gần như không phát thải CO~2~ khi vận hành); C và D sai (nhược điểm của năng lượng tái tạo là phụ thuộc vào thời tiết và chi phí đầu tư, lắp đặt ban đầu cao).",
            "➔ Chọn **B**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 2,
        "Đâu **không phải** là ưu điểm của các nguồn năng lượng tái tạo?",
        [
            "Ít tác động tiêu cực đến môi trường.",
            "Có khả năng bổ sung, tái tạo nhanh chóng.",
            "Rẻ tiền, là dạng chất đốt quan trọng trong đời sống cũng như sản xuất.",
            "Sẵn có trong tự nhiên để sử dụng.",
        ],
        "C",
        [
            "– Các đặc điểm ở A, B, D đều là ưu điểm của năng lượng tái tạo.",
            "– Phương án C mô tả đặc điểm của **năng lượng hóa thạch** (than đá, dầu mỏ, khí thiên nhiên: giá thành khai thác thấp hơn, dùng làm chất đốt phổ biến), không phải ưu điểm của năng lượng tái tạo.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 3,
        "Biện pháp nào sau đây thể hiện việc sử dụng tài nguyên hiệu quả và góp phần giảm thiểu rác thải tốt nhất?",
        [
            "Mua sắm quần áo mới thường xuyên để theo kịp các xu hướng thời trang mới nhất.",
            "Sử dụng các sản phẩm nhựa dùng một lần thay vì đồ dùng bằng thủy tinh hoặc sứ để tránh vỡ.",
            "Tận dụng tối đa ánh sáng tự nhiên và thông gió tự nhiên, hạn chế sử dụng đèn điện và điều hòa không khí.",
            "Vứt bỏ tất cả các loại rác thải vào cùng một thùng rác để tiết kiệm thời gian phân loại.",
        ],
        "C",
        [
            "– Tận dụng tối đa ánh sáng tự nhiên và thông gió tự nhiên giúp tiết kiệm điện năng, giảm khai thác tài nguyên nhiên liệu và giảm phát thải nhiệt/khí nhà kính.",
            "– Các biện pháp A (lãng phí tài nguyên, tăng rác thải dệt may), B (tăng rác thải nhựa khó phân hủy), D (cản trở tái chế rác thải) đều đi ngược lại mục tiêu bảo vệ môi trường.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 4,
        "Chiếu chùm ánh sáng trắng đến quả táo màu đỏ thì",
        [
            "Quả táo phản xạ mạnh ánh sáng màu đỏ và phản xạ kém ánh sáng màu còn lại.",
            "Quả táo phản xạ mạnh ánh sáng màu đỏ và hấp thụ hầu hết ánh sáng màu còn lại.",
            "Quả táo hấp thụ mạnh ánh sáng màu đỏ và phản xạ hầu hết ánh sáng màu còn lại.",
            "Quả táo hấp thụ mạnh ánh sáng màu đỏ và hấp thụ kém ánh sáng màu còn lại.",
        ],
        "B",
        [
            "– Khi chiếu ánh sáng trắng (gồm hỗn hợp nhiều ánh sáng màu từ đỏ đến tím) tới một vật có màu sắc xác định, vật màu nào sẽ **phản xạ mạnh ánh sáng màu đó** và **hấp thụ hầu hết các ánh sáng màu còn lại**.",
            "– Do đó quả táo màu đỏ phản xạ mạnh ánh sáng màu đỏ tới mắt ta và hấp thụ hầu hết các ánh sáng màu khác.",
            "➔ Chọn **B**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 5,
        "Sau khi chiếu ánh sáng mặt trời qua lăng kính, ta thu được một dải ánh sáng từ màu đỏ đến màu tím. Sở dĩ như vậy là vì:",
        [
            "Ánh sáng mặt trời chứa các ánh sáng màu.",
            "Lăng kính chứa các ánh sáng màu.",
            "Phản ứng hóa học giữa lăng kính và ánh sáng mặt trời sinh ra các màu.",
            "Lăng kính làm đổi màu ánh sáng mặt trời.",
        ],
        "A",
        [
            "– Ánh sáng Mặt Trời là ánh sáng trắng, vốn là hỗn hợp của nhiều ánh sáng màu khác nhau (từ đỏ đến tím).",
            "– Lăng kính chỉ có tác dụng tách các ánh sáng màu đã có sẵn trong chùm ánh sáng trắng (nhờ chiết suất của lăng kính đối với mỗi ánh sáng màu là khác nhau), chứ không tự tạo ra màu.",
            "➔ Chọn **A**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 6,
        "Một tia sáng Mặt Trời truyền qua một lăng kính sẽ ló ra như thế nào?",
        [
            "Bị tách ra thành nhiều tia sáng có màu khác nhau.",
            "Vẫn là một tia sáng trắng.",
            "Bị tách ra thành nhiều tia sáng trắng.",
            "Là một tia sáng trắng có viền màu.",
        ],
        "A",
        [
            "– Tia sáng Mặt Trời là tia sáng trắng. Khi truyền qua lăng kính xảy ra hiện tượng tán sắc ánh sáng: các thành phần đơn sắc bị khúc xạ với các góc lệch khác nhau (đỏ lệch ít nhất, tím lệch nhiều nhất) nên tách ra thành nhiều tia sáng có màu sắc khác nhau (từ đỏ đến tím).",
            "➔ Chọn **A**."
        ],
        is_teacher=is_teacher
    )

    # Dạng 2: Trắc nghiệm đúng - sai (Vật lí)
    add_para(doc, "_**Dạng 2: Trắc nghiệm đúng – sai** (Trong mỗi ý a), b), c), d) ở mỗi câu, học sinh chọn Đúng hoặc Sai)._",
             size=10.5, italic=True, space_before=5, space_after=3)

    add_tf_question(
        doc, 1,
        "Một người đang câu cá trên bờ hồ, đặt chiếc cần câu nhúng nghiêng một phần vào trong nước. Người này quan sát thấy chiếc cần câu có vẻ như bị \"gãy khúc\" tại mặt nước. Sau đó, anh ta dùng đèn pin rọi một tia sáng hẹp từ nước (nước có chiết suất _n_ = 4/3) ra không khí (_n_ = 1) dưới góc tới _i_ = 50^o^.",
        [
            ("a", "Hiện tượng cần câu cá bị \"gãy\" khi nhúng vào nước là ví dụ thực tế minh họa cho hiện tượng khúc xạ ánh sáng.", "Đúng"),
            ("b", "Chiết suất của nước _n_ = 4/3 có nghĩa là tốc độ ánh sáng truyền trong nước bằng 4/3 lần tốc độ ánh sáng truyền trong không khí.", "Sai"),
            ("c", "Tia sáng từ đèn pin rọi từ nước ra không khí dưới góc tới _i_ = 50^o^ sẽ bị phản xạ toàn phần trở lại môi trường nước.", "Đúng"),
            ("d", "Nếu tia sáng truyền từ không khí vào nước dưới góc tới _i_ = 50^o^, góc khúc xạ _r_ (làm tròn đến độ) sẽ có giá trị là 35^o^.", "Đúng"),
        ],
        [
            "– **a) Đúng:** Ánh sáng từ phần cần câu chìm dưới nước truyền ra không khí bị đổi phương đột ngột tại mặt phân cách (hiện tượng khúc xạ ánh sáng), khiến mắt ta nhìn thấy cần câu như bị gãy khúc.",
            "– **b) Sai:** Ta có chiết suất _n_ = _c_ / _v_ ⇒ _v_ = _c_ / _n_ = (3/4)_c_. Như vậy tốc độ ánh sáng trong nước **nhỏ hơn** trong không khí, chỉ bằng 3/4 lần tốc độ ánh sáng trong không khí.",
            "– **c) Đúng:** Tia sáng đi từ nước (_n_~1~ = 4/3) sang không khí (_n_~2~ = 1) thỏa mãn điều kiện _n_~1~ > _n_~2~. Góc tới hạn: sin _i_~th~ = _n_~2~ / _n_~1~ = 1 / (4/3) = 0,75 ⇒ _i_~th~ ≈ 48,59^o^. Vì _i_ = 50^o^ > _i_~th~ nên xảy ra hiện tượng phản xạ toàn phần trở lại môi trường nước.",
            "– **d) Đúng:** Khi truyền từ không khí (_n_~1~ = 1) vào nước (_n_~2~ = 4/3) với _i_ = 50^o^, áp dụng định luật khúc xạ: sin _i_ / sin _r_ = _n_~2~ / _n_~1~ ⇒ sin _r_ = (3/4).sin 50^o^ ≈ 0,75 × 0,7660 ≈ 0,5745 ⇒ _r_ ≈ 35,07^o^ ≈ 35^o^."
        ],
        is_teacher=is_teacher
    )

    add_tf_question(
        doc, 2,
        "Một người câu cá đang đứng trên bờ hồ (môi trường không khí) nhìn xuống một con cá đang bơi dưới nước. Biết chiết suất của nước là _n_~nước~ = 1,33.",
        [
            ("a", "Khi ánh sáng truyền xiên góc từ nước sang môi trường không khí, tia sáng sẽ bị \"gãy khúc\" (lệch khỏi phương truyền ban đầu) tại mặt phân cách.", "Đúng"),
            ("b", "Nếu góc tới của tia sáng truyền từ nước ra không khí lớn hơn 49^o^, tia sáng sẽ bị phản xạ toàn phần trở lại môi trường nước.", "Đúng"),
            ("c", "Người câu cá nhìn thấy ảnh con cá gần mặt nước hơn vị trí thực của nó.", "Đúng"),
            ("d", "Nếu tia sáng từ con cá truyền đến mặt nước với góc tới _i_ = 30^o^, thì góc khúc xạ _r_ (làm tròn đến độ) có giá trị là 41^o^.", "Sai"),
        ],
        [
            "– **a) Đúng:** Đó chính là hiện tượng khúc xạ ánh sáng khi tia sáng truyền xiên góc qua mặt phân cách giữa hai môi trường trong suốt khác nhau.",
            "– **b) Đúng:** Góc tới hạn khi truyền từ nước (_n_~1~ = 1,33) ra không khí (_n_~2~ = 1): sin _i_~th~ = 1 / 1,33 ≈ 0,7519 ⇒ _i_~th~ ≈ 48,75^o^. Do đó nếu _i_ > 49^o^ thì _i_ > _i_~th~, tia sáng chắc chắn bị phản xạ toàn phần trở lại nước.",
            "– **c) Đúng:** Tia sáng từ con cá đi ra không khí bị khúc xạ lệch ra xa pháp tuyến; đường kéo dài của các tia khúc xạ cắt nhau ở vị trí cao hơn vị trí thực của con cá nên người câu cá thấy ảnh con cá gần mặt nước hơn.",
            "– **d) Sai:** Áp dụng định luật khúc xạ: _n_~1~.sin _i_ = _n_~2~.sin _r_ ⇒ sin _r_ = 1,33 × sin 30^o^ = 1,33 × 0,5 = 0,665 ⇒ _r_ ≈ 41,68^o^. Làm tròn đến độ được **42^o^** (không phải 41^o^)."
        ],
        is_teacher=is_teacher
    )

    # Dạng 3: Trắc nghiệm trả lời ngắn (Vật lí)
    add_para(doc, "_**Dạng 3: Trắc nghiệm trả lời ngắn.**_", size=10.5, italic=True, space_before=5, space_after=3)

    add_short_question(
        doc, 1,
        "Đơn vị đo động năng trong hệ SI là gì?",
        "Jun (J)",
        ["Động năng là một dạng năng lượng nên đơn vị chuẩn trong hệ SI là Jun (kí hiệu: J)."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 2,
        "Đại lượng vật lí bằng tổng động năng và thế năng của vật được gọi là gì?",
        "Cơ năng",
        ["Theo định nghĩa, tổng động năng và thế năng của một vật gọi là cơ năng: _W_ = _W_~đ~ + _W_~t~."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 3,
        "Đại lượng đặc trưng cho tốc độ thực hiện công là gì?",
        "Công suất",
        ["Công suất (𝒫 = _A_ / _t_) là đại lượng đặc trưng cho tốc độ thực hiện công (công thực hiện được trong một đơn vị thời gian)."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 4,
        "Nguồn năng lượng nào là động lực chính của vòng tuần hoàn năng lượng trên Trái Đất, chi phối hầu hết các quá trình khí hậu và sinh học?",
        "Năng lượng Mặt Trời",
        ["Hầu hết các dạng năng lượng trên Trái Đất (gió, nước chảy, sóng biển, sinh khối, nhiên liệu hóa thạch...) đều bắt nguồn trực tiếp hoặc gián tiếp từ năng lượng Mặt Trời."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 5,
        "Chiếu tia sáng từ dầu (_n_ = 1,45) ra không khí. Góc tới hạn để xảy ra phản xạ toàn phần là bao nhiêu độ (kết quả làm tròn đến độ)?",
        "44^o^ (hoặc 44)",
        [
            "– Điều kiện để xảy ra phản xạ toàn phần khi truyền từ dầu (_n_~1~ = 1,45) sang không khí (_n_~2~ = 1):",
            "  sin _i_~th~ = _n_~2~ / _n_~1~ = 1 / 1,45 ≈ 0,6897 ⇒ _i_~th~ = arcsin(0,6897) ≈ 43,60^o^.",
            "– Làm tròn đến độ: _i_~th~ ≈ **44^o^**."
        ],
        is_teacher=is_teacher
    )

    # 2. TỰ LUẬN VẬT LÍ
    add_sub_header(doc, "2. TỰ LUẬN")

    add_essay_question(
        doc, "Câu 1.",
        "Cho thấu kính hội tụ có tiêu cự _f_ = 20 cm, vật sáng AB đặt vuông góc với trục chính (A nằm trên trục chính) cách thấu kính _d_ = 60 cm và có chiều cao _h_ = 3 cm.",
        [
            "a) Vẽ ảnh của vật qua thấu kính. Nêu tính chất ảnh.",
            "b) Vận dụng kiến thức hình học hãy tính khoảng cách từ ảnh đến thấu kính và chiều cao của ảnh."
        ],
        [
            "**a) Dựng ảnh và nêu tính chất ảnh:**",
            "– Dựng ảnh B' của B bằng giao điểm của 2 tia sáng đặc biệt: tia BI song song trục chính cho tia ló đi qua tiêu điểm F'; tia BO đi qua quang tâm O truyền thẳng. Từ B' hạ vuông góc xuống trục chính Δ tại A' thu được ảnh A'B'.",
            "– **Tính chất ảnh:** Vì _d_ = 60 cm > 2_f_ = 40 cm nên A'B' là **ảnh thật, ngược chiều và nhỏ hơn vật**.",
            "**b) Tính khoảng cách từ ảnh đến thấu kính (_d'_ = OA') và chiều cao ảnh (_h'_ = A'B'):**",
            "– Xét △OAB ∽ △OA'B' (g.g):  AB / A'B' = OA / OA'   (1)",
            "– Xét △F'OI ∽ △F'A'B' (g.g) (với OI = AB):  OI / A'B' = OF' / F'A'  ⇔  AB / A'B' = OF' / (OA' – OF')   (2)",
            "– Từ (1) và (2) suy ra:  OA / OA' = OF' / (OA' – OF')",
            "  ⇔  60 / _d'_ = 20 / (_d'_ – 20)  ⇔  60(_d'_ – 20) = 20_d'_  ⇔  60_d'_ – 1200 = 20_d'_  ⇔  40_d'_ = 1200  ⇒  **_d'_ = 30 cm**.",
            "– Thay _d'_ = 30 cm vào (1):  _h'_ / _h_ = _d'_ / _d_  ⇒  _h'_ = 3 × (30 / 60) = **1,5 cm**.",
            "– **Kết luận:** Ảnh cách thấu kính **30 cm** và có chiều cao **1,5 cm**."
        ],
        is_teacher=is_teacher,
        writing_lines=7,
        image_file="tl_vatli_cau1_tkht.png",
        image_width=11.5,
        image_caption="Hình vẽ dựng ảnh A'B' qua thấu kính hội tụ (Câu 1 – Tự luận Vật lí)"
    )

    add_essay_question(
        doc, "Câu 2.",
        "Một vật sáng AB có dạng mũi tên có độ cao _h_ = 2 cm, đặt vuông góc với trục chính của một thấu kính hội tụ (TKHT) có tiêu cự _f_ = 20 cm, điểm A nằm trên trục chính và cách thấu kính một khoảng _d_ = 15 cm.",
        [
            "a) Dựng ảnh A'B' của vật sáng AB tạo bởi thấu kính hội tụ đó. Nêu tính chất ảnh A'B' vừa dựng được.",
            "b) Vận dụng kiến thức hình học hãy tính khoảng cách từ ảnh đến thấu kính và chiều cao của ảnh."
        ],
        [
            "**a) Dựng ảnh và nêu tính chất ảnh:**",
            "– Từ B vẽ tia BI song song trục chính Δ cho tia ló đi qua tiêu điểm F'; vẽ tia BO qua quang tâm O truyền thẳng. Kéo dài 2 tia ló về phía trước thấu kính cắt nhau tại B'. Từ B' hạ đường nét đứt vuông góc xuống trục chính Δ tại A' thu được ảnh ảo A'B'.",
            "– **Tính chất ảnh:** Vì _d_ = 15 cm < _f_ = 20 cm nên A'B' là **ảnh ảo, cùng chiều và lớn hơn vật**.",
            "**b) Tính khoảng cách từ ảnh đến thấu kính (_d'_ = OA') và chiều cao ảnh (_h'_ = A'B'):**",
            "– Xét △OAB ∽ △OA'B' (g.g):  AB / A'B' = OA / OA'   (1)",
            "– Xét △F'OI ∽ △F'A'B' (g.g) (với OI = AB):  OI / A'B' = OF' / F'A'  ⇔  AB / A'B' = OF' / (OA' + OF')   (2)",
            "– Từ (1) và (2) suy ra:  OA / OA' = OF' / (OA' + OF')",
            "  ⇔  15 / _d'_ = 20 / (_d'_ + 20)  ⇔  15(_d'_ + 20) = 20_d'_  ⇔  15_d'_ + 300 = 20_d'_  ⇔  5_d'_ = 300  ⇒  **_d'_ = 60 cm**.",
            "– Thay _d'_ = 60 cm vào (1):  _h'_ / _h_ = _d'_ / _d_  ⇒  _h'_ = 2 × (60 / 15) = **8 cm**.",
            "– **Kết luận:** Ảnh ảo cách thấu kính **60 cm** và có chiều cao **8 cm**."
        ],
        is_teacher=is_teacher,
        writing_lines=7,
        image_file="tl_vatli_cau2_tkht.png",
        image_width=11.5,
        image_caption="Hình vẽ dựng ảnh ảo A'B' qua thấu kính hội tụ (Câu 2 – Tự luận Vật lí)"
    )

    add_essay_question(
        doc, "Câu 3.",
        "Cho thấu kính phân kì có tiêu cự _f_ = 12 cm. Đặt trước thấu kính một vật sáng AB vuông góc với trục chính (A nằm trên trục chính) và cách thấu kính một khoảng _d_ = 36 cm, ta thu được ảnh A'B'.",
        [
            "a) Dựng ảnh A'B' qua TKPK, nêu tính chất ảnh.",
            "b) Khoảng cách từ ảnh A'B' đến thấu kính là bao nhiêu cm? Khi AB = 1 cm, độ cao ảnh A'B' thu được có giá trị bao nhiêu?"
        ],
        [
            "**a) Dựng ảnh và nêu tính chất ảnh:**",
            "– Từ B vẽ tia BI song song trục chính Δ cho tia ló có đường kéo dài đi qua tiêu điểm F (cùng phía với vật); vẽ tia BO qua quang tâm O truyền thẳng. Đường kéo dài của tia ló thứ nhất cắt tia BO tại B'. Từ B' hạ đường nét đứt vuông góc xuống trục chính tại A' thu được ảnh ảo A'B'.",
            "– **Tính chất ảnh:** A'B' là **ảnh ảo, cùng chiều, nhỏ hơn vật** và luôn nằm trong khoảng tiêu cự OF.",
            "**b) Tính khoảng cách từ ảnh đến thấu kính (_d'_ = OA') và độ cao ảnh (_h'_ = A'B'):**",
            "– Xét △OAB ∽ △OA'B' (g.g):  AB / A'B' = OA / OA'   (1)",
            "– Xét △FOI ∽ △FA'B' (g.g) (với OI = AB):  OI / A'B' = OF / FA'  ⇔  AB / A'B' = OF / (OF – OA')   (2)",
            "– Từ (1) và (2) suy ra:  OA / OA' = OF / (OF – OA')",
            "  ⇔  36 / _d'_ = 12 / (12 – _d'_)  ⇔  3(12 – _d'_) = _d'_  ⇔  36 – 3_d'_ = _d'_  ⇔  4_d'_ = 36  ⇒  **_d'_ = 9 cm**.",
            "– Thay _d'_ = 9 cm vào (1):  _h'_ / _h_ = _d'_ / _d_  ⇒  _h'_ = 1 × (9 / 36) = **0,25 cm**.",
            "– **Kết luận:** Ảnh ảo cách thấu kính **9 cm** và có độ cao **0,25 cm**."
        ],
        is_teacher=is_teacher,
        writing_lines=7,
        image_file="tl_vatli_cau3_tkpk.png",
        image_width=11.5,
        image_caption="Hình vẽ dựng ảnh ảo A'B' qua thấu kính phân kì (Câu 3 – Tự luận Vật lí)"
    )


def build_hoa_hoc(doc, is_teacher=False):
    add_domain_header(doc, "KHTN 2: LĨNH VỰC HOÁ HỌC", page_break=True)

    # A. LÝ THUYẾT
    add_part_header(doc, "A. LÝ THUYẾT")
    chem_theory = [
        ("**1/ Alkane:**", "Nêu được khái niệm hydrocarbon, alkane, công thức tổng quát của alkane (C~n~H~2n+2~, n ≥ 1)."),
        ("**2/ Alkene:**", "Nêu công thức hóa học, đặc điểm cấu tạo và các ứng dụng quan trọng nhất của Ethylene (C~2~H~4~). Giải thích vai trò của ethylene trong việc làm chín trái cây."),
        ("**3/ Nguồn nhiên liệu:**", "Nêu được khái niệm, thành phần, trạng thái tự nhiên của dầu mỏ, khí thiên nhiên và khí mỏ dầu."),
        ("**4/ Acetic acid:**", "Trình bày được tính chất hóa học của acetic acid (CH~3~COOH): tính chất của một acid (phản ứng với quỳ tím, muối carbonate, một số kim loại, oxide kim loại, base); phản ứng với ethylic alcohol tạo ester. Viết được các phương trình hóa học xảy ra."),
        ("**5/ Lipid, chất béo:**", ""),
    ]
    for head, body in chem_theory:
        if body:
            add_para(doc, f"{head} {body}", left_indent=0.2)
        else:
            add_para(doc, head, left_indent=0.2)

    add_para(doc, "+ Nêu được khái niệm lipid, khái niệm chất béo, trạng thái thiên nhiên, công thức tổng quát của chất béo đơn giản là (R–COO)~3~C~3~H~5~, đặc điểm cấu tạo. Trình bày được tính chất hóa học (phản ứng xà phòng hóa). Viết được phương trình hóa học xảy ra.", left_indent=0.6)
    add_para(doc, "+ Nêu sự khác biệt về trạng thái vật lí giữa chất béo có nguồn gốc từ mỡ động vật và dầu thực vật. Nêu các tính chất vật lí cơ bản của chất béo.", left_indent=0.6)

    add_para(doc, "**6/ Glucose – Saccharose:**", left_indent=0.2)
    add_para(doc, "+ Nêu được công thức phân tử, trạng thái tự nhiên, tính chất vật lí (trạng thái, màu sắc, mùi, vị, tính tan, khối lượng riêng) của glucose (C~6~H~12~O~6~) và saccharose (C~12~H~22~O~11~).", left_indent=0.6)
    add_para(doc, "+ Trình bày được tính chất hóa học của glucose (phản ứng tráng bạc, phản ứng lên men rượu), của saccharose (phản ứng thủy phân có xúc tác acid hoặc enzyme). Viết được các phương trình hóa học xảy ra dưới dạng công thức phân tử.", left_indent=0.6)
    add_para(doc, "+ Trình bày được vai trò và ứng dụng của glucose (chất dinh dưỡng quan trọng của người và động vật) và của saccharose (nguyên liệu quan trọng trong công nghiệp thực phẩm).", left_indent=0.6)
    add_para(doc, "+ Nhận biết được các loại thực phẩm giàu saccharose và hoa quả giàu glucose.", left_indent=0.6)

    add_para(doc, "**7/ Tinh bột – Cellulose:**", left_indent=0.2)
    add_para(doc, "+ Nêu được trạng thái tự nhiên, tính chất vật lí của tinh bột và cellulose.", left_indent=0.6)
    add_para(doc, "+ Trình bày được ứng dụng của tinh bột và cellulose trong đời sống và sản xuất.", left_indent=0.6)
    add_para(doc, "+ Trình bày được tính chất hóa học của tinh bột và cellulose: phản ứng thủy phân; hồ tinh bột có phản ứng màu với iodine (iot). Viết được các phương trình hóa học của phản ứng thủy phân dưới dạng công thức phân tử.", left_indent=0.6)

    add_para(doc, "**8/ Protein:**", left_indent=0.2)
    add_para(doc, "+ Nêu được khái niệm, đặc điểm cấu tạo phân tử (do nhiều amino acid tạo nên, liên kết peptide) và khối lượng phân tử của protein.", left_indent=0.6)
    add_para(doc, "+ Trình bày được tính chất hóa học của protein: phản ứng thủy phân có xúc tác acid, base hoặc enzyme; bị đông tụ khi có tác dụng của acid, base hoặc nhiệt độ; dễ bị phân hủy khi đun nóng mạnh.", left_indent=0.6)
    add_para(doc, "+ Nhận biết được các loại thực phẩm hay vật liệu (vải tơ tằm,...) giàu protein và biết cách sử dụng hợp lí.", left_indent=0.6)

    add_para(doc, "**9/ Polymer:** Nêu được khái niệm polymer, monomer, mắt xích,..., cấu tạo, phân loại polymer theo nguồn gốc (polymer thiên nhiên và polymer tổng hợp).", left_indent=0.2)

    # B. BÀI TẬP
    add_part_header(doc, "B. BÀI TẬP HÓA HỌC")
    add_sub_header(doc, "I. TRẮC NGHIỆM")
    add_para(doc, "_**1.1. Trắc nghiệm nhiều phương án lựa chọn** (Mỗi câu hỏi chỉ chọn một phương án đúng)._", size=10.5, italic=True, space_after=3)

    add_mcq_question(
        doc, 1,
        "Hydrocarbon là hợp chất hữu cơ mà trong phân tử chỉ chứa các nguyên tố nào sau đây?",
        [
            "Carbon, Hydrogen và Nitrogen.",
            "Carbon, Hydrogen và Oxygen.",
            "Carbon và Hydrogen.",
            "Carbon và Oxygen.",
        ],
        "C",
        [
            "– Theo định nghĩa, hydrocarbon là loại hợp chất hữu cơ mà thành phần phân tử **chỉ gồm hai nguyên tố Carbon (C) và Hydrogen (H)** (công thức tổng quát C~x~H~y~).",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 2,
        "Phát biểu nào sau đây về alkane là **không đúng**?",
        [
            "Chỉ các alkane là chất khí ở điều kiện thường được dùng làm nhiên liệu.",
            "Các alkane lỏng được dùng sản xuất xăng, dầu và làm dung môi.",
            "Công thức chung của alkane là C~n~H~2n+2~, với _n_ ≥ 1.",
            "Trong phân tử alkane chỉ có liên kết đơn.",
        ],
        "A",
        [
            "– Các phát biểu B, C, D đều đúng về alkane.",
            "– Phát biểu A **không đúng** vì không chỉ các alkane thể khí (methane, propane, butane dùng làm khí đốt/gas) mà cả các alkane thể lỏng (xăng, dầu hỏa, dầu diesel) cũng được dùng rất phổ biến làm nhiên liệu.",
            "➔ Chọn **A**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 3,
        "Nhận định nào sau đây về dầu mỏ, khí thiên nhiên và khí mỏ dầu là **sai**?",
        [
            "Dầu mỏ là nguồn nhiên liệu hóa thạch có hạn, cần phải tiết kiệm.",
            "Dầu mỏ là hỗn hợp lỏng của nhiều hydrocarbon phức tạp, có trong lòng đất.",
            "Khí thiên nhiên và khí mỏ dầu đều là chất lỏng không màu, dễ bay hơi.",
            "Khí mỏ dầu là khí thoát ra từ mỏ dầu, còn khí thiên nhiên là khí khai thác từ mỏ riêng biệt.",
        ],
        "C",
        [
            "– Khí thiên nhiên và khí mỏ dầu tồn tại ở **trạng thái khí** ở điều kiện thường (thành phần chính là khí methane CH~4~), không phải là chất lỏng.",
            "– Các nhận định A, B, D đều đúng.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 4,
        "Khi vận chuyển cà chua xanh đi xa, người ta thường tránh đặt chung với chuối đang chín. Vì lí do gì?",
        [
            "Chuối hút nước của cà chua.",
            "Chuối giải phóng CO~2~ gây ngạt cà chua.",
            "Chuối làm nhiệt độ tăng mạnh.",
            "Chuối sản sinh nhiều ethylene làm cà chua chín nhanh.",
        ],
        "D",
        [
            "– Quá trình chín của trái cây (như chuối chín) giải phóng khí **ethylene (C~2~H~4~)** — là hormone thực vật kích thích sự chín của quả.",
            "– Nếu đặt chung cà chua xanh với chuối chín, khí ethylene từ chuối sẽ làm cà chua chín quá nhanh và dễ hư hỏng trong quá trình vận chuyển.",
            "➔ Chọn **D**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 5,
        "Dầu mỏ tồn tại trong tự nhiên ở dạng nào?",
        [
            "Chất rắn ở dạng tinh thể.",
            "Chất khí nhẹ, dễ bay hơi vào khí quyển.",
            "Dạng bột lẫn trong các lớp đất đá.",
            "Chất lỏng, nằm sâu dưới lòng đất và dưới biển.",
        ],
        "D",
        [
            "– Trong tự nhiên, dầu mỏ là chất lỏng sánh, màu nâu đen, không tan và nhẹ hơn nước, tập trung thành từng mỏ lớn nằm sâu trong lòng đất hoặc dưới đáy biển.",
            "➔ Chọn **D**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 6,
        "Ứng dụng nào sau đây của ethylene được xem là quan trọng nhất đối với ngành công nghiệp vật liệu?",
        [
            "Ethylene là thành phần cơ bản và quan trọng nhất để sản xuất chất dẻo Polyethylene (PE).",
            "Ethylene được sử dụng để làm chín trái cây xanh sau khi đã thu hoạch và vận chuyển.",
            "Ethylene được dùng làm chất phụ gia tạo mùi thơm cho các loại mỹ phẩm.",
            "Ethylene được dùng làm dung môi hòa tan chất béo trong công nghiệp.",
        ],
        "A",
        [
            "– Trong công nghiệp vật liệu (chất dẻo), ứng dụng lớn nhất và quan trọng nhất của ethylene là làm monomer tham gia phản ứng trùng hợp sản xuất nhựa **Polyethylene (PE)** — loại nhựa phổ biến hàng đầu thế giới.",
            "➔ Chọn **A**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 7,
        "Cho các phát biểu sau:",
        ["2", "3", "4", "5"],
        "B",
        [
            "Xét từng phát biểu:",
            "– (a) **Đúng:** Ethylic alcohol (C~2~H~5~OH) có tên thay thế là ethanol.",
            "– (b) **Sai:** Acetic acid (CH~3~COOH) có **vị chua**, không phải vị ngọt.",
            "– (c) **Đúng:** Chất béo là chất lỏng (dầu thực vật) hoặc rắn (mỡ động vật), nhẹ hơn nước và không tan trong nước.",
            "– (d) **Sai:** Chỉ acetic acid làm quỳ tím hóa đỏ; ethylic alcohol có môi trường trung tính nên không làm đổi màu quỳ tím.",
            "– (e) **Đúng:** Chất béo tham gia phản ứng thủy phân trong môi trường kiềm (NaOH, đun nóng) tạo glycerol và muối của acid béo (phản ứng xà phòng hóa).",
            "⇒ Có **3** phát biểu đúng là (a), (c), (e). ➔ Chọn **B**."
        ],
        is_teacher=is_teacher,
        extra_lines=[
            "(a) Ethylic alcohol có tên gọi khác là ethanol.",
            "(b) Acetic acid là chất lỏng, không màu, vị ngọt, tan tốt trong nước.",
            "(c) Chất béo là chất lỏng hoặc rắn, nhẹ hơn nước, không tan trong nước.",
            "(d) Ethylic alcohol và acetic acid đều làm đổi màu quỳ tím.",
            "(e) Chất béo tác dụng được với dung dịch NaOH khi đun nóng.",
            "Có bao nhiêu phát biểu đúng?"
        ]
    )

    add_mcq_question(
        doc, 8,
        "Viết công thức cấu tạo của một loại chất béo được tạo thành từ palmitic acid (C~15~H~31~COOH) và glycerol.",
        [
            "(RCOO)~3~C~3~H~5~",
            "(C~17~H~33~COO)~3~C~3~H~5~",
            "(C~17~H~35~COO)~3~C~3~H~5~",
            "(C~15~H~31~COO)~3~C~3~H~5~",
        ],
        "D",
        [
            "– Chất béo là triester của glycerol C~3~H~5~(OH)~3~ với các acid béo R–COOH, có dạng (RCOO)~3~C~3~H~5~.",
            "– Với palmitic acid (C~15~H~31~COOH), gốc R– là C~15~H~31~– nên chất béo tương ứng là **(C~15~H~31~COO)~3~C~3~H~5~** (tripalmitin).",
            "➔ Chọn **D**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 9,
        "Cho các phát biểu sau:",
        ["2.", "3.", "4.", "5."],
        "C",
        [
            "Xét từng phát biểu:",
            "– (1) **Đúng:** Thành phần nguyên tố chủ yếu của protein là C, H, O, N và một lượng nhỏ S, P, kim loại...",
            "– (2) **Đúng:** Protein bị thủy phân trong môi trường acid, base (đun nóng) hoặc nhờ xúc tác enzyme tạo ra các amino acid.",
            "– (3) **Đúng:** Khi đốt cháy hoặc đun nóng mạnh, protein bị phân hủy tạo các chất bay hơi có mùi khét đặc trưng (mùi tóc cháy).",
            "– (4) **Đúng:** Protein làm thức ăn giàu đạm và ứng dụng trong công nghiệp dệt (len, tơ tằm), thuộc da, đồ mĩ nghệ (sừng, ngà).",
            "– (5) **Sai:** Làm dung dịch iodine đổi màu xanh tím là phản ứng đặc trưng nhận biết **hồ tinh bột**, không phải protein.",
            "⇒ Có **4** phát biểu đúng là (1), (2), (3), (4). ➔ Chọn **C**."
        ],
        is_teacher=is_teacher,
        extra_lines=[
            "(1) Thành phần nguyên tố chủ yếu của protein là C, H, O, N và một lượng nhỏ S, P, kim loại...",
            "(2) Khi đun nóng protein trong dung dịch acid hoặc base, protein bị thủy phân sinh ra các amino acid.",
            "(3) Khi đun nóng mạnh hoặc đốt cháy, protein bị phân hủy tạo thành những chất bay hơi và có mùi khét.",
            "(4) Ứng dụng chính của protein là làm thức ăn, ngoài ra protein còn có các ứng dụng khác trong công nghiệp dệt (len, tơ tằm), da, mĩ nghệ (sừng, ngà)...",
            "(5) Dấu hiệu để nhận biết protein là làm dung dịch iodine đổi màu xanh.",
            "Số phát biểu đúng là:"
        ]
    )

    add_mcq_question(
        doc, 10,
        "Chọn câu đúng nhất trong các câu sau:",
        [
            "Polymer là những chất có phân tử khối lớn.",
            "Polymer là những chất có phân tử khối nhỏ.",
            "Polymer là những chất có phân tử khối rất lớn do nhiều mắt xích liên kết với nhau tạo nên.",
            "Polymer là những chất có phân tử khối rất lớn do nhiều loại nguyên tử liên kết với nhau tạo nên.",
        ],
        "C",
        [
            "– Theo định nghĩa chuẩn trong SGK KHTN 9: Polymer là những chất có khối lượng phân tử **rất lớn** do **nhiều mắt xích** liên kết với nhau tạo nên.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    # 1.2. Trắc nghiệm đúng sai (Hóa học)
    add_para(doc, "_**1.2. Trắc nghiệm đúng sai:** Trong mỗi ý a), b), c), d) ở mỗi câu, học sinh chọn Đúng hoặc Sai._",
             size=10.5, italic=True, space_before=5, space_after=3)

    add_tf_question(
        doc, 11,
        "Trong bữa ăn hằng ngày, nhiều gia đình sử dụng dầu ăn, mỡ động vật và các thực phẩm giàu chất béo như thịt, cá béo,... Những thực phẩm này giúp cung cấp năng lượng và tham gia cấu tạo các bộ phận của cơ thể. Dựa vào kiến thức đã học, em hãy cho biết các nhận định sau Đúng hay Sai?",
        [
            ("a", "Chất béo là một loại lipid, có vai trò dự trữ và cung cấp năng lượng cho cơ thể.", "Đúng"),
            ("b", "So với glucose, 1 gam chất béo cung cấp ít năng lượng hơn cho cơ thể.", "Sai"),
            ("c", "Không phải tất cả lipid đều là chất béo; một số lipid tham gia cấu tạo màng tế bào.", "Đúng"),
            ("d", "Ăn càng nhiều chất béo thì cơ thể càng khỏe mạnh vì được cung cấp nhiều năng lượng hơn.", "Sai"),
        ],
        [
            "– **a) Đúng:** Chất béo thuộc nhóm lipid, là nguồn dự trữ và cung cấp năng lượng quan trọng cho cơ thể.",
            "– **b) Sai:** 1 gam chất béo khi oxi hóa hoàn toàn cung cấp khoảng 9 kcal (~37,7 kJ), cao hơn gấp đôi so với 1 gam glucose (~4 kcal ≈ 16,7 kJ).",
            "– **c) Đúng:** Lipid bao gồm chất béo, sáp, steroid, phospholipid...; trong đó phospholipid là thành phần quan trọng cấu tạo nên màng tế bào.",
            "– **d) Sai:** Ăn quá nhiều chất béo (nhất là mỡ động vật chứa nhiều acid béo no) sẽ gây dư thừa năng lượng, dẫn đến thừa cân, béo phì, tăng cholesterol máu và nguy cơ mắc bệnh tim mạch."
        ],
        is_teacher=is_teacher
    )

    add_tf_question(
        doc, 12,
        "Carbohydrate là nhóm chất dinh dưỡng quan trọng, có nhiều trong lương thực – thực phẩm hằng ngày như gạo, khoai, bánh mì và trái cây. Dựa vào kiến thức đã học, hãy xác định các nhận định sau là Đúng hay Sai.",
        [
            ("a", "Carbohydrate là hợp chất hữu cơ chứa ba nguyên tố C, H, O, thường có công thức chung là C~n~(H~2~O)~m~.", "Đúng"),
            ("b", "Glucose là đường đơn nên có thể được cơ thể hấp thụ trực tiếp và cung cấp năng lượng nhanh.", "Đúng"),
            ("c", "Tinh bột là chất rắn màu trắng, không tan trong nước lạnh, chỉ trương phồng và tạo thành hồ tinh bột khi đun nóng trong nước.", "Đúng"),
            ("d", "Bánh mì hầu như không chứa tinh bột mà chủ yếu cung cấp chất béo và chất đạm.", "Sai"),
        ],
        [
            "– **a) Đúng:** Carbohydrate (glucid) là hợp chất hữu cơ chứa 3 nguyên tố C, H, O, thường có công thức chung C~n~(H~2~O)~m~.",
            "– **b) Đúng:** Glucose (C~6~H~12~O~6~) là đường đơn, không cần trải qua quá trình tiêu hóa thủy phân nên được hấp thụ trực tiếp qua thành ruột vào máu, cung cấp năng lượng nhanh cho cơ thể.",
            "– **c) Đúng:** Tinh bột ở dạng bột rắn màu trắng, không tan trong nước lạnh; khi đun nóng trong nước, các hạt tinh bột trương phồng và tan một phần tạo dung dịch keo gọi là hồ tinh bột.",
            "– **d) Sai:** Bánh mì được làm chủ yếu từ bột mì nên thành phần dinh dưỡng chính là **tinh bột** (carbohydrate)."
        ],
        is_teacher=is_teacher
    )

    add_tf_question(
        doc, 13,
        "Trong đời sống hằng ngày, nhiều vật dụng như túi nilon, chai nhựa, quần áo sợi tổng hợp và đồ dùng cao su được sử dụng rộng rãi nhờ độ bền và tính tiện lợi. Các vật liệu này đều có liên quan đến polime. Dựa vào kiến thức đã học, em hãy cho biết các nhận định sau Đúng hay Sai?",
        [
            ("a", "Polime là các hợp chất có phân tử khối lớn, được tạo thành từ nhiều mắt xích liên kết với nhau.", "Đúng"),
            ("b", "Túi nilon và chai nhựa đều được làm từ các polime tổng hợp.", "Đúng"),
            ("c", "Tất cả các polime đều có nguồn gốc tự nhiên và an toàn tuyệt đối cho môi trường.", "Sai"),
            ("d", "Việc sử dụng hợp lí và tái chế các sản phẩm từ polime góp phần bảo vệ môi trường.", "Đúng"),
        ],
        [
            "– **a) Đúng:** Đúng theo khái niệm về polymer (polime).",
            "– **b) Đúng:** Túi nilon (thường làm từ PE, PP) và chai nhựa (thường làm từ PET, HDPE) đều là các polymer tổng hợp do con người điều chế từ các monomer.",
            "– **c) Sai:** Polymer có cả loại thiên nhiên và loại tổng hợp; đa số chất dẻo (polymer tổng hợp) rất khó phân hủy sinh học, nếu thải bừa bãi sẽ gây ô nhiễm môi trường nghiêm trọng (ô nhiễm trắng).",
            "– **d) Đúng:** Hạn chế dùng nhựa một lần, tái sử dụng và tái chế các sản phẩm polymer giúp tiết kiệm tài nguyên và giảm rác thải nhựa bảo vệ môi trường."
        ],
        is_teacher=is_teacher
    )

    # 1.3. Trắc nghiệm trả lời ngắn (Hóa học)
    add_para(doc, "_**1.3. Trắc nghiệm trả lời ngắn.**_", size=10.5, italic=True, space_before=5, space_after=3)

    add_short_question(
        doc, 14,
        "Phản ứng thủy phân chất béo trong môi trường kiềm (phản ứng xà phòng hóa) tạo ra sản phẩm là muối của acid béo và chất X. CTCT của chất X là gì?",
        "C~3~H~5~(OH)~3~ (hay CH~2~(OH)–CH(OH)–CH~2~(OH))",
        [
            "– Phương trình phản ứng xà phòng hóa: (RCOO)~3~C~3~H~5~ + 3NaOH →(t^o^) 3RCOONa + C~3~H~5~(OH)~3~.",
            "– Vậy chất X là **glycerol**, có công thức cấu tạo là **CH~2~(OH)–CH(OH)–CH~2~(OH)** (viết gọn: **C~3~H~5~(OH)~3~**)."
        ],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 15,
        "Công thức cấu tạo của các monomer tạo thành PE?",
        "CH~2~=CH~2~",
        [
            "– Polyethylene (PE) được tổng hợp bằng phản ứng trùng hợp ethylene: _n_CH~2~=CH~2~ →(t^o^, p, xt) (–CH~2~–CH~2~–)~n~.",
            "– Vậy monomer tạo thành PE là **ethylene**, công thức cấu tạo: **CH~2~=CH~2~**."
        ],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 16,
        "Viết công thức cấu tạo tổng quát của chất béo?",
        "(R–COO)~3~C~3~H~5~",
        [
            "– Chất béo là các triester của glycerol với các acid béo (R–COOH), có công thức cấu tạo tổng quát (đơn giản) là **(R–COO)~3~C~3~H~5~** (trong đó R là gốc hydrocarbon của acid béo như C~15~H~31~–, C~17~H~35~–, C~17~H~33~–...)."
        ],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 17,
        "Cho các chất sau: Copper (II) oxide, đá vôi, ethylic alcohol, sodium hydroxide, kim loại Iron. Có bao nhiêu chất tác dụng với Acetic acid?",
        "5",
        [
            "Cả **5** chất đều phản ứng được với acetic acid (CH~3~COOH):",
            "1. Copper (II) oxide (CuO): 2CH~3~COOH + CuO → (CH~3~COO)~2~Cu + H~2~O",
            "2. Đá vôi (CaCO~3~): 2CH~3~COOH + CaCO~3~ → (CH~3~COO)~2~Ca + CO~2~↑ + H~2~O",
            "3. Ethylic alcohol (C~2~H~5~OH): CH~3~COOH + C~2~H~5~OH ⇌(H~2~SO~4~ đặc, t^o^) CH~3~COOC~2~H~5~ + H~2~O",
            "4. Sodium hydroxide (NaOH): CH~3~COOH + NaOH → CH~3~COONa + H~2~O",
            "5. Kim loại Iron (Fe): 2CH~3~COOH + Fe → (CH~3~COO)~2~Fe + H~2~↑"
        ],
        is_teacher=is_teacher
    )

    # II. TỰ LUẬN HÓA HỌC
    add_sub_header(doc, "II. TỰ LUẬN")

    add_essay_question(
        doc, "Câu 18.",
        "Hãy chọn những từ và cụm từ thích hợp và điền vào các chỗ trống:",
        [
            "a) ...(1)... là những chất có khối lượng phân tử rất lớn do nhiều mắt xích liên kết với nhau tạo nên.",
            "b) Các phân tử ban đầu tạo nên polymer được gọi là ...(2)...",
            "c) Dựa vào nguồn gốc, polymer được phân làm 2 loại: polymer ...(3)... và polymer ...(4)...",
            "d) Hầu hết các polime đều ...(5)... trong nước và các dung môi thông thường.",
            "e) Các polymer có sẵn trong thiên nhiên gọi là polymer ...(6)... còn các polymer do con người tổng hợp ra từ các chất đơn giản gọi là polymer ...(7)...",
            "f) PE và PVC là loại polymer ...(8)... còn tinh bột và cellulose là loại polymer ...(9)..."
        ],
        [
            "Điền từ thích hợp vào từng chỗ trống:",
            "– **(1)** Polymer (hoặc Polime)    |    **(2)** monomer (hoặc monome)",
            "– **(3)** thiên nhiên    |    **(4)** tổng hợp",
            "– **(5)** không tan",
            "– **(6)** thiên nhiên    |    **(7)** tổng hợp",
            "– **(8)** tổng hợp    |    **(9)** thiên nhiên"
        ],
        is_teacher=is_teacher,
        writing_lines=4
    )

    add_essay_question(
        doc, "Câu 19.",
        "Nêu hiện tượng và viết PTHH xảy ra (nếu có) trong các thí nghiệm sau:",
        [
            "(1) Nhỏ acetic acid vào dung dịch NaOH.",
            "(2) Nhỏ acetic acid lên đá vôi (CaCO~3~).",
            "(3) Cho acetic acid tiếp xúc với kim loại Zn.",
            "(4) Cho quỳ tím vào acetic acid loãng."
        ],
        [
            "**(1) Nhỏ acetic acid vào dung dịch NaOH:**",
            "– _Hiện tượng:_ Phản ứng xảy ra không có dấu hiệu thay đổi màu sắc hay sủi bọt (dung dịch vẫn trong suốt không màu, có tỏa nhiệt nhẹ; nếu trước đó nhỏ thêm vài giọt phenolphthalein vào dung dịch NaOH thấy có màu hồng thì khi nhỏ dư acetic acid, màu hồng nhạt dần rồi mất màu).",
            "– _PTHH:_ CH~3~COOH + NaOH → CH~3~COONa + H~2~O.",
            "**(2) Nhỏ acetic acid lên đá vôi (CaCO~3~):**",
            "– _Hiện tượng:_ Đá vôi tan dần, có sủi bọt khí không màu thoát ra (khí CO~2~).",
            "– _PTHH:_ 2CH~3~COOH + CaCO~3~ → (CH~3~COO)~2~Ca + CO~2~↑ + H~2~O.",
            "**(3) Cho acetic acid tiếp xúc với kim loại Zn:**",
            "– _Hiện tượng:_ Kim loại kẽm tan dần, có sủi bọt khí không màu thoát ra (khí H~2~).",
            "– _PTHH:_ 2CH~3~COOH + Zn → (CH~3~COO)~2~Zn + H~2~↑.",
            "**(4) Cho quỳ tím vào acetic acid loãng:**",
            "– _Hiện tượng:_ Giấy quỳ tím chuyển sang màu đỏ (hồng đỏ) do dung dịch acetic acid có tính acid. (Không viết PTHH)."
        ],
        is_teacher=is_teacher,
        writing_lines=6
    )

    add_essay_question(
        doc, "Câu 20.",
        "Thực hiện chuỗi phản ứng:",
        [
            "Tinh bột  ──(1)──►  Glucose  ──(2)──►  Ethylic alcohol  ──(3)──►  Sodium ethylate"
        ],
        [
            "Các phương trình hóa học (ghi rõ điều kiện phản ứng):",
            "– **(1) Thủy phân tinh bột:**  (C~6~H~10~O~5~)~n~ + _n_H~2~O  ──(H^+^ hoặc enzyme, t^o^)──►  _n_C~6~H~12~O~6~",
            "– **(2) Lên men rượu glucose:**  C~6~H~12~O~6~  ──(enzyme / men rượu, 30–35^o^C)──►  2C~2~H~5~OH + 2CO~2~↑",
            "– **(3) Ethylic alcohol tác dụng với Na:**  2C~2~H~5~OH + 2Na  ──►  2C~2~H~5~ONa + H~2~↑"
        ],
        is_teacher=is_teacher,
        writing_lines=4
    )

    add_essay_question(
        doc, "Câu 21.",
        "So sánh trạng thái vật lí của chất béo có nguồn gốc từ mỡ động vật và dầu thực vật ở nhiệt độ phòng (25^o^C).",
        None,
        [
            "– **Mỡ động vật** (mỡ lợn, mỡ bò, mỡ cừu...): ở nhiệt độ phòng (25^o^C) thường tồn tại ở **trạng thái rắn** (do chứa chủ yếu gốc của các acid béo no).",
            "– **Dầu thực vật** (dầu lạc, dầu vừng, dầu đậu nành, dầu ô liu...): ở nhiệt độ phòng (25^o^C) thường tồn tại ở **trạng thái lỏng** (do chứa chủ yếu gốc của các acid béo không no).",
            "– **Điểm giống nhau:** Cả hai đều nhẹ hơn nước, không tan trong nước, nhưng tan tốt trong một số dung môi hữu cơ (xăng, benzene, dầu hỏa...)."
        ],
        is_teacher=is_teacher,
        writing_lines=3
    )

    add_essay_question(
        doc, "Câu 22.",
        "Trong quá trình nấu canh cua, thấy xuất hiện các tảng \"gạch cua\" nổi lên. Giải thích hiện tượng trên và cho biết thành phần hóa học chính của \"gạch cua\"?",
        None,
        [
            "– **Thành phần hóa học chính của \"gạch cua\" (riêu cua):** Là **protein** (ngoài ra còn có một lượng nhỏ chất béo/lipid và chất khoáng).",
            "– **Giải thích:** Trong nước lọc từ cua giã có chứa nhiều phân tử protein hòa tan. Khi đun nóng (nhiệt độ tăng), protein bị **đông tụ** lại tạo thành các mảng (tảng) kết tủa trắng xám, nhẹ hơn nước nên nổi lên trên mặt nồi canh, gọi là riêu cua hay \"gạch cua\"."
        ],
        is_teacher=is_teacher,
        writing_lines=4
    )

    add_essay_question(
        doc, "Câu 23.",
        "Khi cho chanh hoặc giấm vào sữa tươi và sữa đậu nành thấy có kết tủa xuất hiện. Giải thích?",
        None,
        [
            "– Trong sữa tươi và sữa đậu nành đều chứa hàm lượng lớn **protein** (ở dạng dung dịch keo).",
            "– Nước cốt chanh (chứa citric acid) và giấm ăn (chứa acetic acid) đều có tính **acid**.",
            "– Khi nhỏ chanh hoặc giấm vào sữa tươi / sữa đậu nành, dưới tác dụng của **acid**, các phân tử protein bị **đông tụ** tạo thành chất rắn kết tủa (vón cục) màu trắng."
        ],
        is_teacher=is_teacher,
        writing_lines=3
    )


def build_sinh_hoc(doc, is_teacher=False):
    add_domain_header(doc, "KHTN 3: LĨNH VỰC SINH HỌC", page_break=True)

    # PHẦN I. TRẮC NGHIỆM
    add_part_header(doc, "PHẦN I. TRẮC NGHIỆM")
    add_sub_header(doc, "1. Trắc nghiệm nhiều phương án lựa chọn")

    add_mcq_question(
        doc, 1,
        "Một nhóm học sinh chuẩn bị thí nghiệm đo pH dung dịch bằng giấy quỳ tím. Học sinh A cầm ống nghiệm đã dùng và bơm dung dịch thêm vào ống nghiệm khác. Biện pháp an toàn nào là **không hợp lý** trong tình huống này?",
        [
            "Rửa sạch ống nghiệm trước khi dùng lại.",
            "Dùng pipette bơm thay vì rót trực tiếp để tránh rơi vãi.",
            "Dùng ống nghiệm đã chứa hóa chất khác mà không rửa vì tiết kiệm thời gian.",
            "Đeo kính bảo hộ và găng tay khi thao tác hóa chất.",
        ],
        "C",
        [
            "– Dùng ống nghiệm đã chứa hóa chất khác mà không rửa sạch sẽ làm nhiễm tạp chất (sai lệch kết quả đo pH) và đặc biệt có thể gây ra các phản ứng hóa học ngoài ý muốn, tỏa nhiệt hoặc bắn hóa chất gây nguy hiểm.",
            "– Các biện pháp A, B, D đều là quy tắc an toàn đúng trong phòng thí nghiệm.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 2,
        "Trong phòng thí nghiệm có hóa chất acid loãng và base loãng. Một học sinh làm đổ acid lên tay bạn. Bước xử trí khẩn cấp phù hợp nhất ngay khi bị acid đổ lên da là gì?",
        [
            "Dùng nước lạnh rửa thật nhiều và liên tục vùng da bị đổ acid.",
            "Lau bằng giấy khô rồi bôi thuốc mỡ.",
            "Pha thêm base vào vùng da để trung hòa acid.",
            "Đắp gạo nếp lên chỗ bị bỏng.",
        ],
        "A",
        [
            "– Khi bị acid dính vào da, cần ngay lập tức xả vùng da đó dưới vòi nước sạch, mát thật nhiều và liên tục (khoảng 15–20 phút) để nhanh chóng rửa trôi và pha loãng acid, làm dịu nhiệt.",
            "– Tuyệt đối không dùng base đổ trực tiếp lên da để trung hòa (vì phản ứng trung hòa tỏa nhiệt mạnh làm bỏng nặng hơn) và không bôi/đắp tùy tiện lên vết bỏng hóa chất.",
            "➔ Chọn **A**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 3,
        "Một học sinh dùng các thuật ngữ học được từ bài học: \"tính trạng\", \"nhân tố di truyền\", \"allele\", \"kiểu gene\", \"kiểu hình\", \"thuần chủng\", \"dị hợp\", \"đồng hợp\". Khi nói \"Aa\" thì \"A\" và \"a\" được gọi là gì?",
        [
            "Hai kiểu hình.",
            "Hai nhân tố di truyền.",
            "Hai allele.",
            "Hai tính trạng tương phản.",
        ],
        "C",
        [
            "– Trong di truyền học hiện đại (chương trình KHTN 9 mới), các trạng thái biểu hiện khác nhau của cùng một gene nằm tại cùng một vị trí trên cặp NST tương đồng (như A và a trong cặp dị hợp Aa) được gọi chính xác là **hai allele** (alen).",
            "– _(Lưu ý: \"Nhân tố di truyền\" là thuật ngữ lịch sử do Mendel sử dụng trước khi khái niệm gene và allele ra đời)._",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 4,
        "Trong quá trình giảm phân tạo giao tử của một cá thể có kiểu gene AaBb, theo lý thuyết mỗi cặp gene phân li độc lập. Số loại giao tử khác nhau về lý thuyết mà cá thể này có thể tạo ra là bao nhiêu?",
        ["2", "4", "8", "16"],
        "B",
        [
            "– Cá thể có kiểu gene AaBb gồm _n_ = 2 cặp gene dị hợp phân li độc lập.",
            "– Số loại giao tử tạo ra theo lý thuyết là: 2^n^ = 2^2^ = **4** loại giao tử (gồm AB, Ab, aB, ab).",
            "➔ Chọn **B**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 5,
        "Một nhà nghiên cứu môi trường phát hiện rằng ở khu vực chịu ô nhiễm tia cực tím mạnh (tia UV), tỉ lệ đột biến gene ở động vật hoang dã tăng, dẫn đến xuất hiện cá thể mang gene lạ, một vài cá thể có khả năng kháng bệnh tốt hơn, một số lại bị dị tật nghiêm trọng hoặc chết sớm. Thông qua ví dụ này, ta thấy đột biến gene đóng vai trò nào trong sự tiến hóa và biến đổi của quần thể?",
        [
            "Đột biến gene luôn làm quần thể suy yếu, nên quần thể sẽ biến mất.",
            "Đột biến gene không ảnh hưởng đến quần thể.",
            "Đột biến gene cung cấp allele mới, làm tăng đa dạng di truyền, giúp quần thể có khả năng thích nghi với môi trường thay đổi.",
            "Đột biến gene làm quần thể đồng nhất, ít đa dạng hơn.",
        ],
        "C",
        [
            "– Đột biến gene tạo ra các allele mới, làm phong phú vốn gene và tăng đa dạng di truyền của quần thể; trong đó những đột biến có lợi (như kháng bệnh tốt hơn) giúp sinh vật thích nghi hơn với môi trường, tạo nguồn nguyên liệu sơ cấp cho quá trình tiến hóa.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 6,
        "Một nhà sinh học phát hiện trong một quần thể thực vật, một số cây có quả to hơn bình thường, người ta nghi là do đột biến gene. Một số khác lại có lá méo, cây yếu, khó sống, cũng có thể do đột biến. Nhận xét nào sau đây phản ánh đúng cả \"tác hại\" và \"ý nghĩa\" của đột biến gene?",
        [
            "Đột biến gene chỉ gây hại, do đó tất cả cá thể đột biến nên bị loại bỏ khỏi quần thể.",
            "Đột biến gene luôn có lợi, vì tạo ra allele mới, tính trạng mới.",
            "Đột biến gene có thể có lợi hoặc có hại, vì vậy không nên loại bỏ tất cả cá thể đột biến.",
            "Đột biến gene không ảnh hưởng gì, nên không cần quan tâm.",
        ],
        "C",
        [
            "– Đột biến gene mang tính ngẫu nhiên, vô hướng: có thể gây hại (lá méo, cây yếu, giảm sức sống), trung tính, hoặc có lợi (quả to, năng suất cao).",
            "– Vì vậy không được loại bỏ tất cả cá thể đột biến mà cần chọn lọc, giữ lại những biến dị có lợi cho chọn giống và tiến hóa.",
            "➔ Chọn **C**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 7,
        "Trong giờ thực hành, giáo viên trình chiếu sơ đồ: DNA → (phiên mã) → mRNA → (dịch mã) → chuỗi polypeptide → protein → tính trạng. Ý nào sau đây mô tả chính xác vai trò của gene trong sơ đồ trên?",
        [
            "Gene trực tiếp tạo nên tính trạng mà không cần trung gian.",
            "Gene quy định trình tự nucleotide trên mRNA; mRNA quy định trình tự amino acid trong protein; protein góp phần tạo nên tính trạng.",
            "Gene chỉ là vật chất lưu trữ, không tham gia quyết định tính trạng.",
            "Gene chỉ tác động lên tính trạng khi môi trường thay đổi.",
        ],
        "B",
        [
            "– Theo sơ đồ mối quan hệ từ gene đến tính trạng: trình tự nucleotide trên mạch khuôn của gene (DNA) quy định trình tự nucleotide trên mRNA (qua phiên mã); trình tự nucleotide trên mRNA quy định trình tự amino acid trong chuỗi polypeptide/protein (qua dịch mã); protein thực hiện chức năng sinh học biểu hiện thành tính trạng.",
            "➔ Chọn **B**."
        ],
        is_teacher=is_teacher
    )

    add_mcq_question(
        doc, 8,
        "Một học sinh hỏi: \"Tại sao hai cá thể cùng loài nhưng có nhiều tính trạng khác nhau (màu hoa khác nhau, chiều cao khác nhau...)?\" Giáo viên nhắc rằng sự khác nhau có thể do các gene khác nhau, sự khác nhau của allele và ảnh hưởng của môi trường. Yếu tố nào **không thuộc** cơ sở gây ra đa dạng về tính trạng?",
        [
            "Tồn tại các allele khác nhau của cùng một gene trong quần thể.",
            "Đột biến tạo allele mới.",
            "Tương tác giữa nhiều gene và ảnh hưởng của môi trường.",
            "Mọi cá thể đều có cùng một kiểu gene hoàn toàn giống nhau.",
        ],
        "D",
        [
            "– Sự đa dạng về tính trạng trong loài bắt nguồn từ sự tồn tại nhiều allele khác nhau (A), đột biến tạo allele mới (B), sự tổ hợp/tương tác giữa các gene và tác động của môi trường (C).",
            "– Nếu mọi cá thể đều có kiểu gene hoàn toàn giống nhau (D) thì tính đa dạng di truyền sẽ không có.",
            "➔ Chọn **D**."
        ],
        is_teacher=is_teacher
    )

    # 2. Trắc nghiệm trả lời ngắn (Sinh học)
    add_sub_header(doc, "2. Trắc nghiệm trả lời ngắn")

    add_short_question(
        doc, 1,
        "Các anh chị em trong một gia đình có những điểm giống nhau vì thừa hưởng thông tin từ bố mẹ. Đặc điểm giống nhau này do yếu tố nào chi phối?",
        "Di truyền (hoặc hiện tượng di truyền)",
        ["Di truyền là hiện tượng truyền đạt các tính trạng của bố mẹ, tổ tiên cho các thế hệ con cháu."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 2,
        "Hai cây cùng loài nhưng hoa có màu khác nhau. Điều này cho thấy loài có sự đa dạng. Sự khác nhau giữa các cá thể cùng loài được gọi là gì?",
        "Biến dị",
        ["Biến dị là hiện tượng con sinh ra có các đặc điểm khác nhau và khác với bố mẹ (sự khác nhau giữa các cá thể cùng loài)."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 3,
        "Sản phẩm của quá trình phiên mã là gì?",
        "RNA (mRNA, tRNA, rRNA)",
        ["Phiên mã là quá trình tổng hợp phân tử RNA (gồm mRNA, tRNA, rRNA) dựa trên mạch khuôn của gene (DNA)."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 4,
        "Tên viết tắt của 4 loại nucleotide cấu tạo nên phân tử DNA là gì?",
        "A, T, G, C",
        ["Phân tử DNA được cấu tạo theo nguyên tắc đa phân từ 4 loại đơn phân (nucleotide) kí hiệu viết tắt là: **A** (Adenine), **T** (Thymine), **G** (Guanine), **C** (Cytosine)."],
        is_teacher=is_teacher
    )
    add_short_question(
        doc, 5,
        "Một nhà khoa học tổng hợp phân tử mRNA nhân tạo với vùng mã hóa protein chứa 1200 nucleotide (bao gồm cả mã mở đầu và mã kết thúc). Nhà khoa học thực hiện phản ứng dịch mã phân tử mRNA mới tổng hợp trong tế bào vi khuẩn _E. coli_. Hãy cho biết chuỗi polypeptide được dịch mã có bao nhiêu amino acid?",
        "399 amino acid",
        [
            "– Cứ 3 nucleotide kế tiếp trên mRNA tạo thành 1 bộ ba (codon) mã hóa cho 1 amino acid.",
            "– Tổng số bộ ba trên vùng mã hóa của mRNA: 1200 / 3 = 400 (bộ ba).",
            "– Vì bộ ba kết thúc không mã hóa amino acid nên số amino acid trong chuỗi polypeptide vừa được dịch mã là: 400 – 1 = **399 amino acid**.",
            "– _(Lưu ý mở rộng: Sau khi kết thúc dịch mã, nếu cắt bỏ amino acid mở đầu để tạo chuỗi polypeptide hoàn chỉnh thực hiện chức năng thì còn 399 – 1 = 398 amino acid)._"
        ],
        is_teacher=is_teacher
    )

    # PHẦN II. TỰ LUẬN (SINH HỌC)
    add_part_header(doc, "PHẦN II. TỰ LUẬN")

    add_essay_question(
        doc, "* Bài 37:",
        "Nucleic acid và ứng dụng",
        [
            "– Mô tả cấu trúc của phân tử DNA, RNA.",
            "– Trình bày chức năng của DNA, RNA.",
            "– Một đoạn phân tử DNA có trình tự các nucleotide trên một mạch như sau:  -T-G-C-A-A-A-C-G-T-T-G-C-C-. Hãy xác định trình tự các nucleotide của mạch còn lại?"
        ],
        [
            "**1. Cấu trúc của phân tử DNA và RNA:**",
            "– **DNA:** Là đại phân tử sinh học cấu tạo theo nguyên tắc đa phân từ 4 loại đơn phân nucleotide là **A, T, G, C**. Phân tử DNA gồm **2 mạch polynucleotide** xoắn kép đều đặn quanh một trục tưởng tượng (xoắn phải); giữa hai mạch, các nucleotide liên kết với nhau bằng liên kết hydrogen theo **nguyên tắc bổ sung** (A liên kết với T bằng 2 liên kết hydrogen; G liên kết với C bằng 3 liên kết hydrogen).",
            "– **RNA:** Cũng là đại phân tử sinh học cấu tạo theo nguyên tắc đa phân từ 4 loại đơn phân nucleotide là **A, U, G, C** (Uracil thay cho Thymine). Phần lớn phân tử RNA chỉ gồm **1 mạch polynucleotide** (mạch đơn) có kích thước và khối lượng nhỏ hơn DNA.",
            "**2. Chức năng của DNA và RNA:**",
            "– **Chức năng của DNA:** Lưu giữ, bảo quản và truyền đạt thông tin di truyền qua các thế hệ tế bào và cơ thể.",
            "– **Chức năng của RNA:** Trực tiếp tham gia vào quá trình tổng hợp protein, gồm 3 loại chính:",
            "  + **mRNA (RNA thông tin):** Làm khuôn cho quá trình dịch mã, truyền đạt thông tin di truyền từ nhân ra tế bào chất.",
            "  + **tRNA (RNA vận chuyển):** Vận chuyển các amino acid tương ứng đến ribosome để lắp ráp thành chuỗi polypeptide.",
            "  + **rRNA (RNA ribosome):** Là thành phần chủ yếu cấu tạo nên ribosome — nơi diễn ra quá trình tổng hợp protein.",
            "**3. Xác định trình tự nucleotide của mạch DNA còn lại:**",
            "– Áp dụng nguyên tắc bổ sung giữa hai mạch DNA (**A – T**, **T – A**, **G – C**, **C – G**):",
            "  + Mạch đã cho:    `-T-G-C-A-A-A-C-G-T-T-G-C-C-`",
            "  + **Mạch còn lại:** **`-A-C-G-T-T-T-G-C-A-A-C-G-G-`**"
        ],
        is_teacher=is_teacher,
        writing_lines=8
    )

    add_essay_question(
        doc, "* Bài 38:",
        "Đột biến gene",
        [
            "– Khái niệm đột biến gene.",
            "– Ý nghĩa và tác hại của đột biến gene."
        ],
        [
            "**1. Khái niệm đột biến gene:**",
            "– Đột biến gene là những biến đổi trong cấu trúc của gene, thường liên quan đến một hoặc một số cặp nucleotide (gồm 3 dạng chính: mất, thêm hoặc thay thế một cặp nucleotide).",
            "**2. Ý nghĩa của đột biến gene:**",
            "– Trong tự nhiên (tiến hóa): Đột biến gene tạo ra các allele mới, làm tăng đa dạng di truyền trong quần thể, cung cấp nguồn nguyên liệu sơ cấp cho quá trình tiến hóa giúp sinh vật thích nghi với môi trường thay đổi.",
            "– Trong thực tiễn (chọn giống): Cung cấp nguồn biến dị di truyền cho con người chọn tạo các giống cây trồng, vật nuôi mới có năng suất cao, phẩm chất tốt, khả năng chống chịu sâu bệnh (như giống lúa đột biến ngắn ngày, năng suất cao; hoa lan đột biến...).",
            "**3. Tác hại của đột biến gene:**",
            "– Phần lớn đột biến gene ở dạng tự nhiên là có hại hoặc trung tính vì chúng phá vỡ sự hài hòa vốn có trong kiểu gene, làm giảm sức sống, gây dị tật bẩm sinh hoặc bệnh di truyền ở người và sinh vật (ví dụ: bệnh bạch tạng, bệnh hồng cầu hình liềm, bệnh máu khó đông...)."
        ],
        is_teacher=is_teacher,
        writing_lines=6
    )

    add_essay_question(
        doc, "* Bài 39:",
        "Quá trình tái bản, phiên mã và dịch mã",
        [
            "– Trình bày quá trình tái bản, phiên mã, dịch mã.",
            "– Mã di truyền là gì?"
        ],
        [
            "**1. Quá trình tái bản DNA (nhân đôi DNA):**",
            "– Diễn ra trong nhân tế bào (ở sinh vật nhân thực) tại kì trung gian trước khi tế bào phân chia.",
            "– Hai mạch của phân tử DNA mẹ tách nhau dần; các nucleotide tự do trong môi trường nội bào liên kết với từng mạch khuôn của DNA mẹ theo **nguyên tắc bổ sung** (A–T, G–C) nhờ hệ enzyme (như DNA polymerase).",
            "– _Kết quả:_ Từ 1 phân tử DNA mẹ tạo ra **2 phân tử DNA con giống hệt nhau và giống DNA mẹ**, trong đó mỗi phân tử DNA con có 1 mạch cũ của mẹ và 1 mạch mới tổng hợp (nguyên tắc bán bảo toàn).",
            "**2. Quá trình phiên mã (tổng hợp RNA):**",
            "– Là quá trình tổng hợp phân tử RNA dựa trên 1 mạch khuôn của gene (DNA) nhờ enzyme RNA polymerase.",
            "– Các nucleotide tự do (A, U, G, C) liên kết với mạch khuôn DNA theo nguyên tắc bổ sung: **A~gốc~ – U~môi trường~**, **T~gốc~ – A**, **G~gốc~ – C**, **C~gốc~ – G**.",
            "– _Kết quả:_ Tạo ra phân tử RNA mạch đơn (mRNA, tRNA, rRNA) có trình tự nucleotide bổ sung với mạch khuôn của gene.",
            "**3. Quá trình dịch mã (tổng hợp chuỗi polypeptide/protein):**",
            "– Diễn ra tại ribosome ở tế bào chất. Ribosome bám vào mRNA, trượt dọc theo mRNA từ bộ ba mở đầu (AUG) đến bộ ba kết thúc (UAA, UAG hoặc UGA).",
            "– Các phân tử tRNA mang amino acid tương ứng tiến vào ribosome, khớp bộ ba đối mã (anticodon) với bộ ba mã sao (codon) trên mRNA theo nguyên tắc bổ sung (A–U, G–C); các amino acid được nối với nhau bằng liên kết peptide tạo thành **chuỗi polypeptide**.",
            "**4. Khái niệm mã di truyền:**",
            "– **Mã di truyền** là trình tự các nucleotide trong gene (hoặc trên mRNA) quy định thành phần và trình tự các amino acid trong phân tử protein. Mã di truyền là **mã bộ ba**: cứ 3 nucleotide đứng kế tiếp nhau quy định 1 amino acid (có 64 bộ ba, trong đó 61 bộ ba mã hóa amino acid và 3 bộ ba kết thúc UAA, UAG, UGA)."
        ],
        is_teacher=is_teacher,
        writing_lines=8
    )

    add_essay_question(
        doc, "* Bài 40:",
        "Từ gene đến tính trạng",
        [
            "– Trình bày mối quan hệ từ gene đến tính trạng."
        ],
        [
            "**Mối quan hệ từ gene đến tính trạng:**",
            "– Sơ đồ khái quát:  **Gene (DNA)  ──(Phiên mã)──►  mRNA  ──(Dịch mã)──►  Chuỗi polypeptide / Protein  ──►  Tính trạng**.",
            "– **Bản chất mối quan hệ:**",
            "  + Trình tự các nucleotide trên mạch khuôn của gene (DNA) quy định trình tự các nucleotide trên phân tử mRNA thông qua quá trình phiên mã.",
            "  + Trình tự các nucleotide trên phân tử mRNA quy định trình tự các amino acid trong chuỗi polypeptide (cấu trúc bậc 1 của protein) thông qua quá trình dịch mã.",
            "  + Chuỗi polypeptide cuộn xoắn tạo thành phân tử protein có cấu trúc không gian đặc thù, thực hiện các chức năng sinh học trong tế bào và cơ thể, từ đó biểu hiện thành **tính trạng** của cơ thể sinh vật.",
            "– **Ý nghĩa:** Như vậy, thông tin di truyền chứa trong gene (DNA) đã được truyền đạt và biểu hiện thành tính trạng thông qua các phân tử trung gian là mRNA và protein (có chịu ảnh hưởng của điều kiện môi trường). Nếu gene bị đột biến làm thay đổi cấu trúc protein thì có thể làm thay đổi tính trạng của cơ thể."
        ],
        is_teacher=is_teacher,
        writing_lines=6
    )

    # Lời chúc cuối đề cương
    add_para(
        doc,
        "................... ^_^ Chúc các em ôn tập và kiểm tra tốt ^_^ ...................",
        size=11.0, bold=True, italic=True, color=COLOR_PRIMARY,
        space_before=10, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER
    )


def generate_doc(out_path, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    add_title_block(doc, is_teacher=is_teacher)
    build_vat_li(doc, is_teacher=is_teacher)
    build_hoa_hoc(doc, is_teacher=is_teacher)
    build_sinh_hoc(doc, is_teacher=is_teacher)
    doc.save(out_path)
    print(f"[OK] Saved: {out_path}")


if __name__ == "__main__":
    hs_path = os.path.join(OUT_DIR, "De_Cuong_On_Tap_CK1_KHTN_9_PhamVanDong_HocSinh.docx")
    gv_path = os.path.join(OUT_DIR, "De_Cuong_On_Tap_CK1_KHTN_9_PhamVanDong_GiaoVien.docx")
    generate_doc(hs_path, is_teacher=False)
    generate_doc(gv_path, is_teacher=True)
