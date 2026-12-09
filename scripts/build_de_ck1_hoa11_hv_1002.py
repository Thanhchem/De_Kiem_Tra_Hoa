# -*- coding: utf-8 -*-
"""
Script tạo 2 file Word (.docx) chuẩn FORM ĐỀ KIỂM TRA (KHÔNG DÙNG BẢNG trong nội dung):
Đề kiểm tra Cuối Học Kỳ I - Môn Hóa học 11
Trường THPT Hương Vinh - TP Huế (Năm học 2025 - 2026) - Mã đề 1002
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
IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_hoa11_hv_1002"
BASE_NAME = "De_Kiem_Tra_CK1_Hoa_11_HuongVinh_Ma1002"


def render_rich(p, text, font="Times New Roman", size=10.5, bold=False, italic=False, color=COLOR_BLACK):
    pattern = r'(~[^~]+~|\^[^\^]+\^|\*[^\*]+\*|![^!]+!|_[^_]+_)'
    tokens = re.split(pattern, text)
    for tok in tokens:
        if not tok:
            continue
        is_b = bold
        is_i = italic
        is_sub = False
        is_sup = False
        c = color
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


def build_custom_title_block(doc, is_teacher=False):
    rows = [
        ("SỞ GD&ĐT THÀNH PHỐ HUẾ", "KIỂM TRA CUỐI HỌC KỲ I – NĂM HỌC 2025 - 2026", 10, True, 10.5, True),
        ("TRƯỜNG THPT HƯƠNG VINH", "MÔN: HÓA HỌC 11", 10, True, 11, True),
        ("ĐỀ CHÍNH THỨC", "Thời gian làm bài: 45 phút (không kể thời gian phát đề)", 10, True, 9.5, False),
        ("(Đề thi có 03 trang)", "MÃ ĐỀ: 1002", 9.5, False, 10.5, True),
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


def add_question_p(doc, q_num_label, prompt_text, space_before=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    rl = p.add_run(q_num_label + " ")
    set_run_style(rl, font_size=10.5, bold=True, color=COLOR_BLACK)
    render_rich(p, prompt_text, size=10.5)
    return p


def add_center_image(doc, img_path, width_cm):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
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
        if mx <= 19:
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
        p.paragraph_format.tab_stops.add_tab_stop(Cm(4.5), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(13.5), WD_TAB_ALIGNMENT.LEFT)
        for i, (lbl, txt) in enumerate(opts):
            if i > 0:
                p.add_run("\t")
            render_mcq_opt(p, lbl, txt, i == ans_idx, is_teacher)
    elif layout == "2rows":
        for row_idx in (0, 2):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1 if row_idx == 0 else 2)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
            render_mcq_opt(p, opts[row_idx][0], opts[row_idx][1], row_idx == ans_idx, is_teacher)
            p.add_run("\t")
            render_mcq_opt(p, opts[row_idx + 1][0], opts[row_idx + 1][1], (row_idx + 1) == ans_idx, is_teacher)
    else:
        for i, (lbl, txt) in enumerate(opts):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.4)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.15
            render_mcq_opt(p, lbl, txt, i == ans_idx, is_teacher)


def add_solution_block(doc, lines):
    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(2.5)
    p_head.paragraph_format.space_after = Pt(1)
    r = p_head.add_run("► Lời giải chi tiết:")
    set_run_style(r, font_size=10.5, bold=True, color=COLOR_SOLUTION)

    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.15
        render_rich(p, line, size=10, color=COLOR_BLACK)


# ==============================================================================
# DỮ LIỆU ĐỀ THI CHUẨN XÁC 100%
# ==============================================================================

P1_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Chất lỏng cần tách được chuyển sang pha hơi, rồi làm lạnh cho hơi ngưng tụ, thu lấy chất lỏng ở khoảng nhiệt độ thích hợp. Đây là cách tiến hành của phương pháp nào sau đây?",
        "opts": [
            ("A.", "Sắc kí cột."),
            ("B.", "Phương pháp chưng cất."),
            ("C.", "Phương pháp chiết."),
            ("D.", "Phương pháp kết tinh."),
        ],
        "ans": 1,
        "layout": "2rows",
        "sol": [
            "Chưng cất là phương pháp tách chất lỏng dựa trên sự khác nhau về nhiệt độ sôi: đun nóng cho chất lỏng bay hơi rồi làm lạnh ngưng tụ hơi thu lấy chất lỏng ở khoảng nhiệt độ sôi thích hợp.",
            "!Chọn B.!",
        ],
    },
    {
        "num": 2,
        "prompt": "Chất nào sau đây khi nhiệt phân tạo ra khí N~2~?",
        "opts": [("A.", "NH~4~Cl."), ("B.", "NH~4~HCO~3~."), ("C.", "NH~4~NO~2~."), ("D.", "NaHCO~3~.")],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Nhiệt phân ammonium nitrite (NH~4~NO~2~) thu được khí nitrogen (N~2~): NH~4~NO~2~ —(t^o^)→ N~2~↑ + 2H~2~O.",
            "Các chất còn lại: NH~4~Cl → NH~3~ + HCl; NH~4~HCO~3~ → NH~3~ + CO~2~ + H~2~O; 2NaHCO~3~ → Na~2~CO~3~ + CO~2~ + H~2~O.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 3,
        "prompt": "Phát biểu nào sau đây *sai*?",
        "opts": [
            ("A.", "Sulfur tác dụng với thủy ngân (mercury) ngay ở nhiệt độ thường."),
            ("B.", "Ở điều kiện thường, sulfur ở thể rắn."),
            ("C.", "Sulfur vừa có tính oxi hóa, vừa có tính khử."),
            ("D.", "Sulfur dễ tan trong nước."),
        ],
        "ans": 3,
        "layout": "4rows",
        "sol": [
            "Ở điều kiện thường, sulfur là chất rắn màu vàng, *không tan trong nước*, ít tan trong alcohol và tan nhiều trong CS~2~, benzene. Do đó phát biểu D sai.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 4,
        "prompt": "Phú dưỡng là hiện tượng xảy ra do sự gia tăng hàm lượng của nguyên tố nào trong nước?",
        "opts": [("A.", "N, P."), ("B.", "Ca, Mg."), ("C.", "Fe, Mn."), ("D.", "Cl, F.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Hiện tượng phú dưỡng xảy ra khi nước ao, hồ bị dư thừa các chất dinh dưỡng chứa nguyên tố *nitrogen (N)* và *phosphorus (P)* (như NH~4~^+^, NO~3~^-^, PO~4~^3-^), làm tảo phát triển mạnh, gây thiếu oxygen trong nước.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 5,
        "prompt": "Ở nhiệt độ thường, nitrogen khá trơ về mặt hoạt động hóa học là do",
        "opts": [
            ("A.", "nitrogen có bán kính nguyên tử nhỏ."),
            ("B.", "nitrogen có độ âm điện lớn nhất."),
            ("C.", "phân tử nitrogen có liên kết ba bền vững."),
            ("D.", "phân tử nitrogen không phân cực."),
        ],
        "ans": 2,
        "layout": "4rows",
        "sol": [
            "Phân tử nitrogen (N≡N) có liên kết ba rất bền vững với năng lượng liên kết lớn (E~b~ = 945 kJ/mol), khó bị phá vỡ ở nhiệt độ thường nên N~2~ khá trơ về mặt hóa học.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 6,
        "prompt": "Phát biểu nào sau đây đúng khi nói về sự điện li?",
        "opts": [
            ("A.", "Sự điện li là quá trình phân li một chất trong nước thành ion."),
            ("B.", "Sự điện li thực chất là quá trình oxi hóa – khử."),
            ("C.", "Sự điện li là quá trình phân li một chất dưới tác dụng của dòng điện."),
            ("D.", "Sự điện li là quá trình hòa tan một chất vào nước tạo thành dung dịch."),
        ],
        "ans": 0,
        "layout": "4rows",
        "sol": [
            "Sự điện li là quá trình phân li các chất khi tan trong nước (hoặc ở trạng thái nóng chảy) thành các ion (không cần tác dụng của dòng điện và không phải quá trình oxi hóa – khử).",
            "!Chọn A.!",
        ],
    },
    {
        "num": 7,
        "prompt": "Cặp chất nào dưới đây là đồng đẳng của nhau?",
        "opts": [
            ("A.", "CH~3~COOH và CH~3~COOCH~3~."),
            ("B.", "CH~3~OH và CH~3~CH~2~CH~2~CH~2~OH."),
            ("C.", "CH~3~CH~2~OH và HOCH~2~CH~2~OH."),
            ("D.", "CH~3~CH~2~CHO và CH~3~COCH~2~CH~3~."),
        ],
        "ans": 1,
        "layout": "2rows",
        "sol": [
            "Đồng đẳng là các chất có thành phần phân tử hơn kém nhau một hay nhiều nhóm –CH~2~– và có tính chất hóa học tương tự nhau (cùng dãy đồng đẳng, cùng nhóm chức).",
            "– B đúng: CH~3~OH và CH~3~CH~2~CH~2~CH~2~OH đều là alcohol no, đơn chức, mạch hở, hơn kém nhau 3 nhóm –CH~2~–.",
            "– Loại A (carboxylic acid và ester), C (alcohol đơn chức và alcohol 2 chức), D (aldehyde và ketone).",
            "!Chọn B.!",
        ],
    },
    {
        "num": 8,
        "prompt": "Chọn phát biểu *đúng* về 4 chất đều có phân tử khối là 60 sau đây:",
        "img_common": os.path.join(IMG_DIR, "p1_cau8_1234.png"),
        "img_w": 15.0,
        "opts": [
            ("A.", "Chất (1), (2) và (4) là đồng phân của nhau."),
            ("B.", "Chất (1) và (2) là đồng phân của nhau."),
            ("C.", "Chất (1) và (4) là đồng phân của nhau."),
            ("D.", "Cả 4 chất là đồng phân của nhau."),
        ],
        "ans": 2,
        "layout": "4rows",
        "sol": [
            "Xác định công thức phân tử của từng chất:",
            "– (1) CH~3~CH~2~CH~2~OH: *C~3~H~8~O* (M = 60).",
            "– (2) CH~3~COOH: C~2~H~4~O~2~ (M = 60).",
            "– (3) NH~2~CH~2~CH~2~NH~2~: C~2~H~8~N~2~ (M = 60).",
            "– (4) CH~3~CH(CH~3~)OH: *C~3~H~8~O* (M = 60).",
            "⇒ Chỉ có chất (1) và chất (4) có cùng công thức phân tử (C~3~H~8~O) nhưng khác nhau về công thức cấu tạo nên chúng là đồng phân của nhau.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 9,
        "prompt": "Kim loại iron *không* phản ứng được với dung dịch nào sau đây?",
        "opts": [
            ("A.", "H~2~SO~4~ loãng."),
            ("B.", "HNO~3~ loãng."),
            ("C.", "HNO~3~ đặc, nguội."),
            ("D.", "H~2~SO~4~ đặc, nóng."),
        ],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Các kim loại Al, Fe, Cr bị thụ động hóa trong dung dịch HNO~3~ đặc, nguội và H~2~SO~4~ đặc, nguội nên không phản ứng.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 10,
        "prompt": "Từ phổ MS của benzene, người ta xác định được ion phân tử [M^+^] có giá trị _m/z_ bằng 78. Vậy, phân tử khối của benzene là",
        "opts": [("A.", "76."), ("B.", "77."), ("C.", "79."), ("D.", "78.")],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "Giá trị _m/z_ của peak ion phân tử [M^+^] bằng đúng giá trị phân tử khối của chất nghiên cứu ⇒ M(benzene) = 78.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 11,
        "prompt": "Cho các hợp chất sau: CH~3~OH, C~2~H~5~O~2~N, CH~4~, CCl~4~, C~2~H~4~, C~6~H~5~Br, C~2~H~2~. Số hợp chất thuộc loại hydrocarbon là",
        "opts": [("A.", "3."), ("B.", "2."), ("C.", "1."), ("D.", "4.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Hydrocarbon là hợp chất hữu cơ mà phân tử chỉ được cấu tạo từ hai nguyên tố là carbon (C) và hydrogen (H).",
            "– Các chất là hydrocarbon gồm 3 chất: *CH~4~*, *C~2~H~4~*, *C~2~H~2~*.",
            "– Các chất còn lại đều chứa thêm nguyên tố khác (O, N, Cl, Br) thuộc loại dẫn xuất của hydrocarbon.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 12,
        "prompt": "Xét cân bằng: N~2~(g) + 3H~2~(g) ⇌ 2NH~3~(g). Biểu thức tính hằng số cân bằng của phản ứng là",
        "img_hs": os.path.join(IMG_DIR, "p1_cau12_abcd_hs.png"),
        "img_gv": os.path.join(IMG_DIR, "p1_cau12_abcd_gv.png"),
        "img_w": 11.2,
        "opts": None,
        "ans": 0,
        "sol": [
            "Đối với phản ứng thuận nghịch aA + bB ⇌ cC + dD (tất cả ở thể khí), hằng số cân bằng nồng độ được viết: K~C~ = ([C]^c^·[D]^d^) / ([A]^a^·[B]^b^).",
            "Với cân bằng N~2~(g) + 3H~2~(g) ⇌ 2NH~3~(g): K~C~ = [NH~3~]^2^ / ([N~2~]·[H~2~]^3^).",
            "!Chọn A.!",
        ],
    },
]

P2_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Xét tính chất hóa học của H~2~SO~4~ đặc.",
        "stmts": [
            ("a)", "Tất cả các kim loại đều có thể tan được trong dung dịch H~2~SO~4~ đặc nóng.", "Sai"),
            ("b)", "H~2~SO~4~ đặc ngoài có tính chất của acid mạnh còn có tính oxi hóa mạnh.", "Đúng"),
            ("c)", "Al, Fe, Cr không tan trong dung dịch H~2~SO~4~ đặc, nguội do bị thụ động hóa.", "Đúng"),
            ("d)", "Khi cho H~2~SO~4~ đặc vào cốc saccharose thì thấy chất rắn chuyển dần sang màu đen và trào lên khỏi miệng cốc.", "Đúng"),
        ],
        "sol": [
            "– *a) Sai:* H~2~SO~4~ đặc, nóng oxi hóa được hầu hết các kim loại (kể cả Cu, Ag...), *trừ Au và Pt*.",
            "– *b) Đúng:* Do chứa nguyên tử S ở số oxi hóa cao nhất (+6), H~2~SO~4~ đặc vừa có tính acid mạnh vừa có tính oxi hóa mạnh (và tính háo nước).",
            "– *c) Đúng:* Al, Fe, Cr bị thụ động hóa trong H~2~SO~4~ đặc, nguội (và HNO~3~ đặc, nguội).",
            "– *d) Đúng:* H~2~SO~4~ đặc háo nước than hóa saccharose (C~12~H~22~O~11~ → 12C + 11H~2~O) tạo khối rắn màu đen; sau đó một phần C bị H~2~SO~4~ đặc oxi hóa sinh ra khí CO~2~ và SO~2~ đẩy khối than xốp trào lên khỏi miệng cốc.",
        ],
    },
    {
        "num": 2,
        "prompt": "Xét các phát biểu về phương pháp tách và tinh chế các chất:",
        "stmts": [
            ("a)", "Sử dụng phương pháp kết tinh để làm đường cát, đường phèn từ nước mía.", "Đúng"),
            ("b)", "Mật ong để lâu thường có những hạt rắn xuất hiện ở đáy chai do có sự kết tinh đường.", "Đúng"),
            ("c)", "Nấu rượu uống thuộc phương pháp kết tinh.", "Sai"),
            ("d)", "Để thu được tinh dầu sả người ta dùng phương pháp chưng cất lôi cuốn hơi nước.", "Đúng"),
        ],
        "sol": [
            "– *a) Đúng:* Làm đường cát, đường phèn từ nước mía bằng cách cô đặc dung dịch rồi để nguội cho đường tách ra dạng tinh thể là ứng dụng của phương pháp kết tinh.",
            "– *b) Đúng:* Mật ong là dung dịch đường quá bão hòa (chủ yếu glucose và fructose), để lâu đường glucose kết tinh lắng thành các hạt rắn dưới đáy chai.",
            "– *c) Sai:* Nấu rượu uống là quá trình tách ethanol khỏi hỗn hợp lên men dựa trên sự khác nhau về nhiệt độ sôi → thuộc *phương pháp chưng cất*.",
            "– *d) Đúng:* Tinh dầu sả ít tan trong nước và dễ bay hơi theo hơi nước nên được tách bằng phương pháp chưng cất lôi cuốn hơi nước.",
        ],
    },
]

P3_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Cho SO~2~ tác dụng với các chất: (1) H~2~O, (2) CaO, (3) H~2~S, (4) Mg, (5) NaOH, (6) O~2~, (7) NO~2~. Hãy sắp xếp các phản ứng chứng tỏ SO~2~ là một acidic oxide thành bộ số theo số thứ tự tăng dần _(ví dụ 12, 134, ...)_",
        "ans": "125",
        "sol": [
            "Các phản ứng chứng tỏ SO~2~ là acidic oxide (không thay đổi số oxi hóa của S):",
            "– (1) SO~2~ + H~2~O ⇌ H~2~SO~3~ (tác dụng với nước tạo acid) → *Chọn*.",
            "– (2) SO~2~ + CaO → CaSO~3~ (tác dụng với basic oxide tạo muối) → *Chọn*.",
            "– (5) SO~2~ + 2NaOH → Na~2~SO~3~ + H~2~O (hoặc tạo NaHSO~3~) (tác dụng với base tạo muối) → *Chọn*.",
            "Các phản ứng (3) H~2~S, (4) Mg chứng tỏ SO~2~ có tính oxi hóa; các phản ứng (6) O~2~, (7) NO~2~ chứng tỏ SO~2~ có tính khử.",
            "⇒ Bộ số theo thứ tự tăng dần là *125*.",
            "!Đáp án: 125!",
        ],
    },
    {
        "num": 2,
        "prompt": "Cho Ag, Pt, CuO, Fe(OH)~3~, CaCO~3~, NaCl lần lượt tác dụng với HNO~3~ loãng.",
        "sub_items": [
            "a) Có một chất tan ra và xuất hiện khí không màu.",
            "b) Có hai chất tan ra tạo dung dịch màu xanh lam.",
            "c) Có một chất tan ra tạo dung dịch màu vàng nâu.",
            "d) Có hai chất không tan.",
        ],
        "prompt_after": "Có bao nhiêu phát biểu đúng?",
        "ans": "1",
        "sol": [
            "Xét hiện tượng khi cho từng chất tác dụng với dung dịch HNO~3~ loãng:",
            "– Ag: tan, xuất hiện khí không màu NO (hóa nâu ngoài không khí): 3Ag + 4HNO~3~ → 3AgNO~3~ + NO↑ + 2H~2~O.",
            "– Pt: *không tan* (không phản ứng).",
            "– CuO: tan, tạo dung dịch Cu(NO~3~)~2~ màu *xanh lam*.",
            "– Fe(OH)~3~: tan, tạo dung dịch Fe(NO~3~)~3~ màu *vàng nâu*.",
            "– CaCO~3~: tan, xuất hiện khí không màu CO~2~: CaCO~3~ + 2HNO~3~ → Ca(NO~3~)~2~ + CO~2~↑ + H~2~O.",
            "– NaCl: tan hoàn toàn trong nước (không xảy ra phản ứng hóa học với HNO~3~ loãng).",
            "Đối chiếu từng phát biểu:",
            "– a) *Sai:* Có *hai* chất tan ra và xuất hiện khí không màu (Ag tạo khí NO và CaCO~3~ tạo khí CO~2~).",
            "– b) *Sai:* Chỉ có *một* chất tạo dung dịch màu xanh lam (CuO).",
            "– c) *Đúng:* Có *một* chất tạo dung dịch màu vàng nâu (Fe(OH)~3~).",
            "– d) *Sai:* Chỉ có *một* chất không tan (Pt); NaCl tan tốt trong dung dịch.",
            "⇒ Có *1* phát biểu đúng (phát biểu c).",
            "!Đáp án: 1!",
        ],
    },
    {
        "num": 3,
        "prompt": "Cho các chất (phân tử và ion): (1) NaOH, (2) H~2~S, (3) NH~3~, (4) CO~3~^2-^, (5) S^2-^, (6) NH~4~^+^, (7) HSO~4~^-^. Hãy sắp xếp các chất là base theo quan điểm của Bronsted – Lowry theo số thứ tự tăng dần _(ví dụ 12, 123, ...)_",
        "ans": "1345",
        "sol": [
            "Theo thuyết Brønsted – Lowry, base là chất (phân tử hoặc ion) có khả năng nhận proton (H^+^):",
            "– (1) *NaOH*: base (trong nước phân li tạo OH^-^ nhận H^+^: OH^-^ + H^+^ → H~2~O).",
            "– (2) H~2~S: acid (cho H^+^).",
            "– (3) *NH~3~*: base (NH~3~ + H~2~O ⇌ NH~4~^+^ + OH^-^).",
            "– (4) *CO~3~^2-^*: base (CO~3~^2-^ + H~2~O ⇌ HCO~3~^-^ + OH^-^).",
            "– (5) *S^2-^*: base (S^2-^ + H~2~O ⇌ HS^-^ + OH^-^).",
            "– (6) NH~4~^+^: acid (NH~4~^+^ + H~2~O ⇌ NH~3~ + H~3~O^+^).",
            "– (7) HSO~4~^-^: acid (HSO~4~^-^ + H~2~O ⇌ SO~4~^2-^ + H~3~O^+^).",
            "⇒ Các chất là base theo thứ tự tăng dần là (1), (3), (4), (5).",
            "!Đáp án: 1345!",
        ],
    },
    {
        "num": 4,
        "prompt": "Số đồng phân cấu tạo mạch hở có cùng công thức C~5~H~12~ là bao nhiêu?",
        "ans": "3",
        "sol": [
            "C~5~H~12~ là alkane (k = 0), có *3* đồng phân cấu tạo mạch hở:",
            "1. CH~3~–CH~2~–CH~2~–CH~2~–CH~3~ (pentane).",
            "2. CH~3~–CH(CH~3~)–CH~2~–CH~3~ (2-methylbutane).",
            "3. C(CH~3~)~4~ (2,2-dimethylpropane).",
            "!Đáp án: 3!",
        ],
    },
]

ESSAY_QUESTIONS = [
    {
        "num": 1,
        "score": "1,0 điểm",
        "prompt": "Viết công thức cấu tạo thu gọn của những hợp chất sau:",
        "img_common": os.path.join(IMG_DIR, "p4_cau1_abcd.png"),
        "img_w": 11.5,
        "lines": 5,
        "sol": [
            "Công thức cấu tạo thu gọn của từng hợp chất (mỗi ý đúng 0,25 điểm):",
            "– *a)* CH~2~=CH–CH~2~–OH _(hoặc CH~2~=CH–CH~2~OH, prop-2-en-1-ol)_.",
            "– *b)* (CH~3~)~2~CH–CHO _(hoặc CH~3~–CH(CH~3~)–CHO, 2-methylpropanal)_.",
            "– *c)* CH~3~–CH~2~–CH~2~–COOH _(hoặc CH~3~CH~2~CH~2~COOH, butanoic acid)_.",
            "– *d)* CH~3~–COO–CH~2~–CH~3~ _(hoặc CH~3~COOC~2~H~5~, ethyl acetate)_.",
        ],
    },
    {
        "num": 2,
        "score": "1,0 điểm",
        "prompt": "Tại nhiều làng nghề thủ công mĩ nghệ, sulfur dioxide được dùng là chất chống mốc cho các sản phẩm mây tre đan. Trong một ngày, một làng nghề đốt cháy 20 kg sulfur (lưu huỳnh) để tạo thành sulfur dioxide.",
        "sub_items": [
            "a) Tính thể tích khí SO~2~ (đkc) tối đa tạo ra?",
            "b) Giả thiết có 20% lượng khí SO~2~ trên bay vào khí quyển và chuyển hóa hết thành H~2~SO~4~ trong nước mưa theo sơ đồ: SO~2~ —(+O~2~, xt)→ SO~3~ —(+H~2~O)→ H~2~SO~4~. Tính thể tích nước mưa bị nhiễm acid nếu nồng độ H~2~SO~4~ trong nước mưa là 1,25·10^-5^ M.",
        ],
        "lines": 6,
        "sol": [
            "*a) Tính thể tích khí SO~2~ (đkc) tối đa tạo ra:*",
            "– Đổi đơn vị: 20 kg = 20 000 g ⇒ n(S) = 20 000 / 32 = 625 (mol).",
            "– PTHH: S + O~2~ —(t^o^)→ SO~2~",
            "– Theo PTHH: n(SO~2~) = n(S) = 625 (mol).",
            "– Thể tích khí SO~2~ (đkc, V~m~ = 24,79 L/mol): V(SO~2~) = 625 × 24,79 = *15 493,75 lít* (hay *15,49375 m^3^*).",
            "*b) Tính thể tích nước mưa bị nhiễm acid:*",
            "– Số mol SO~2~ bay vào khí quyển: n(SO~2~ bay) = 625 × 20% = 125 (mol).",
            "– Theo sơ đồ phản ứng (bảo toàn nguyên tố S): SO~2~ → SO~3~ → H~2~SO~4~ ⇒ n(H~2~SO~4~) = n(SO~2~ bay) = 125 (mol).",
            "– Thể tích nước mưa bị nhiễm acid (C~M~ = 1,25·10^-5^ M):",
            "  V(nước mưa) = n / C~M~ = 125 / (1,25·10^-5^) = *10 000 000 lít* = *10^7^ lít* = *10 000 m^3^*.",
        ],
    },
    {
        "num": 3,
        "score": "1,0 điểm",
        "prompt": "Chưng cất lôi cuốn hơi nước cây Hương nhu thu được hỗn hợp tinh dầu với nước. Cho hỗn hợp này tác dụng với dung dịch NaOH dư, loại bỏ phần không tan, sau đó acid hóa dung dịch bằng acid HCl thu được hỗn hợp chứa chất lỏng X nặng hơn nước. Loại bỏ nước để lấy X là chất có mùi thơm dịu, được sử dụng nhiều trong y học. Kết quả phân tích nguyên tố trong phân tử X như sau: %C = 73,17%; %H = 7,32% và %O = 19,51% về khối lượng. Dưới đây là phổ khối lượng (MS) của chất X:",
        "img_common": os.path.join(IMG_DIR, "p4_cau3_ms.png"),
        "img_w": 12.8,
        "prompt_after": "Xác định công thức phân tử của X.",
        "lines": 6,
        "sol": [
            "– Từ phổ khối lượng (MS), peak ion phân tử [M^+^] có giá trị _m/z_ lớn nhất bằng *164* ⇒ Phân tử khối của X là *M~X~ = 164*.",
            "– Gọi công thức phân tử của X là C~x~H~y~O~z~ (x, y, z ∈ N^*^). Ta có:",
            "  • x = (%C × M~X~) / (100 × 12) = (73,17 × 164) / 1 200 ≈ *10*.",
            "  • y = (%H × M~X~) / (100 × 1) = (7,32 × 164) / 100 ≈ *12*.",
            "  • z = (%O × M~X~) / (100 × 16) = (19,51 × 164) / 1 600 ≈ *2*.",
            "– Kiểm tra lại: M(C~10~H~12~O~2~) = 10×12 + 12×1 + 2×16 = 164 (thỏa mãn).",
            "– Vậy công thức phân tử của X là *C~10~H~12~O~2~* _(eugenol)_.",
        ],
    },
]


def build_docx(is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_custom_title_block(doc, is_teacher=is_teacher)

    if is_teacher:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.space_before = Pt(2)
        p_t.paragraph_format.space_after = Pt(2)
        r_t = p_t.add_run("TÓM TẮT ĐÁP ÁN NHANH (MÃ ĐỀ 1002)")
        set_run_style(r_t, font_size=11, bold=True, color=COLOR_CORRECT)

        p_k1 = doc.add_paragraph()
        p_k1.paragraph_format.space_before = Pt(1)
        p_k1.paragraph_format.space_after = Pt(1)
        p_k1.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k1,
            "*Phần I (3,0 điểm):*  1.!B!  2.!C!  3.!D!  4.!A!  5.!C!  6.!A!  7.!B!  8.!C!  9.!C!  10.!D!  11.!A!  12.!A!",
            size=10,
        )
        p_k2 = doc.add_paragraph()
        p_k2.paragraph_format.space_before = Pt(1)
        p_k2.paragraph_format.space_after = Pt(1)
        p_k2.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k2,
            "*Phần II (2,0 điểm):*  Câu 1: a)!S! – b)!Đ! – c)!Đ! – d)!Đ!   |   Câu 2: a)!Đ! – b)!Đ! – c)!S! – d)!Đ!",
            size=10,
        )
        p_k3 = doc.add_paragraph()
        p_k3.paragraph_format.space_before = Pt(1)
        p_k3.paragraph_format.space_after = Pt(3)
        p_k3.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k3,
            "*Phần III (2,0 điểm):*  Câu 1: !125!   |   Câu 2: !1!   |   Câu 3: !1345!   |   Câu 4: !3!",
            size=10,
        )
        p_sep = doc.add_paragraph()
        p_sep.paragraph_format.space_before = Pt(0)
        p_sep.paragraph_format.space_after = Pt(4)
        add_p_border_bottom(p_sep, color=COLOR_HF_GREEN_HEX, sz="4")

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án.",
    )
    for q in P1_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
        if q.get("img_common"):
            add_center_image(doc, q["img_common"], q["img_w"])
        if q.get("img_hs"):
            add_center_image(doc, q["img_gv"] if is_teacher else q["img_hs"], q["img_w"])
        if q["opts"]:
            add_mcq_options(doc, q["opts"], q["ans"], is_teacher=is_teacher, layout=q.get("layout", "auto"))
        if is_teacher:
            add_solution_block(doc, q["sol"])

    # PHẦN II
    add_section_header(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.",
    )
    for q in P2_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
        for lbl, body, ans in q["stmts"]:
            ps = doc.add_paragraph()
            ps.paragraph_format.left_indent = Cm(0.5)
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(1)
            ps.paragraph_format.line_spacing = 1.15
            rl = ps.add_run(lbl + " ")
            set_run_style(rl, font_size=10.5, bold=True, color=COLOR_BLACK)
            render_rich(ps, body, size=10.5)
            if is_teacher:
                r_arr = ps.add_run("  ➔ ")
                set_run_style(r_arr, font_size=10.5, bold=False, color=COLOR_BLACK)
                r_ans = ps.add_run(f"({ans})")
                set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)
        if is_teacher:
            add_solution_block(doc, q["sol"])

    # PHẦN III
    add_section_header(
        doc,
        "PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (2,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 4.",
    )
    for q in P3_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
        if q.get("sub_items"):
            for item in q["sub_items"]:
                ps = doc.add_paragraph()
                ps.paragraph_format.left_indent = Cm(0.5)
                ps.paragraph_format.space_before = Pt(1)
                ps.paragraph_format.space_after = Pt(1)
                ps.paragraph_format.line_spacing = 1.15
                render_rich(ps, item, size=10.5)
        if q.get("prompt_after"):
            pa = doc.add_paragraph()
            pa.paragraph_format.space_before = Pt(1)
            pa.paragraph_format.space_after = Pt(2)
            render_rich(pa, q["prompt_after"], size=10.5)
        if is_teacher:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.4)
            p_ans.paragraph_format.space_before = Pt(1)
            p_ans.paragraph_format.space_after = Pt(1)
            r_a = p_ans.add_run(f"► Đáp án: {q['ans']}")
            set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)
            add_solution_block(doc, q["sol"])

    # PHẦN IV
    add_section_header(doc, "PHẦN IV. Tự luận (3,0 điểm).")
    for q in ESSAY_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']} ({q['score']}).", q["prompt"])
        if q.get("img_common"):
            add_center_image(doc, q["img_common"], q["img_w"])
        if q.get("sub_items"):
            for item in q["sub_items"]:
                ps = doc.add_paragraph()
                ps.paragraph_format.left_indent = Cm(0.5)
                ps.paragraph_format.space_before = Pt(1)
                ps.paragraph_format.space_after = Pt(1)
                ps.paragraph_format.line_spacing = 1.15
                render_rich(ps, item, size=10.5)
        if q.get("prompt_after"):
            pa = doc.add_paragraph()
            pa.paragraph_format.space_before = Pt(2)
            pa.paragraph_format.space_after = Pt(2)
            render_rich(pa, q["prompt_after"], size=10.5)
        if is_teacher:
            add_solution_block(doc, q["sol"])
        else:
            add_student_writing_lines(doc, num_lines=q["lines"])

    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(2)
    re_run = p_end.add_run("---------- HẾT ----------")
    set_run_style(re_run, font_size=10.5, bold=True, color=COLOR_BLACK)

    suffix = "_GiaoVien.docx" if is_teacher else ".docx"
    out_path = os.path.join(OUT_DIR, BASE_NAME + suffix)
    doc.save(out_path)
    print(f"[OK] Saved Word: {out_path}")


if __name__ == "__main__":
    build_docx(is_teacher=False)
    build_docx(is_teacher=True)
