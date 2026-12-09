# -*- coding: utf-8 -*-
"""
Script tạo 2 file Word (.docx) chuẩn FORM ĐỀ KIỂM TRA (KHÔNG DÙNG BẢNG trong nội dung):
Đề kiểm tra Cuối Kì II - Môn Hóa học 12
Trường THPT Hai Bà Trưng - TP Huế (Năm học 2025 - 2026) - Mã đề 485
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
IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_hoa12_hbt_485"
BASE_NAME = "De_Kiem_Tra_CK2_Hoa_12_HaiBaTrung_Ma485"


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
        ("SỞ GIÁO DỤC & ĐÀO TẠO TP HUẾ", "ĐỀ KIỂM TRA CUỐI KÌ II – NĂM HỌC 2025 - 2026", 10, True, 10.5, True),
        ("TRƯỜNG THPT HAI BÀ TRƯNG", "MÔN: HÓA HỌC – LỚP 12", 10, True, 11, True),
        ("ĐỀ CHÍNH THỨC", "Thời gian làm bài: 45 phút (không kể thời gian phát đề)", 10, True, 9.5, False),
        ("(Đề thi có 03 trang)", "MÃ ĐỀ THI: 485", 9.5, False, 10.5, True),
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
    render_rich(p_info, "*Họ, tên học sinh:* .......................................................... *Lớp:* ............ *Số báo danh:* ............", size=10.5)

    p_ntk = doc.add_paragraph()
    p_ntk.paragraph_format.space_before = Pt(0)
    p_ntk.paragraph_format.space_after = Pt(3)
    render_rich(
        p_ntk,
        "_(Cho NTK: Na = 23; Mg = 24; Ca = 40; Ba = 137; Cu = 64; Fe = 56; H = 1; O = 16; C = 12; S = 32)._",
        size=10,
    )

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
        "prompt": "Thép \"304\" là một loại thép không gỉ được dùng phổ biến trong đời sống. Các kim loại chủ yếu tạo nên loại thép này bao gồm:",
        "opts": [("A.", "Fe, Ag, Cr."), ("B.", "Fe, Cu, Cr."), ("C.", "Fe, Cr, Ni."), ("D.", "Fe, C, Cr.")],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Thép không gỉ (inox 304) có các *kim loại* chủ yếu là sắt (Fe), chromium (Cr, ~18%) và nickel (Ni, ~8–10%). Lưu ý carbon (C) là phi kim, không phải kim loại.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 2,
        "prompt": "Nguyên tử Manganese có số oxi hóa +4 trong hợp chất nào sau đây?",
        "opts": [("A.", "MnO~2~."), ("B.", "KMnO~4~."), ("C.", "K~2~MnO~4~."), ("D.", "MnSO~4~.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Số oxi hóa của Mn trong các hợp chất: MnO~2~ (*+4*); KMnO~4~ (+7); K~2~MnO~4~ (+6); MnSO~4~ (+2).",
            "!Chọn A.!",
        ],
    },
    {
        "num": 3,
        "prompt": "Liên kết trong mạng tinh thể kim loại là loại liên kết",
        "opts": [("A.", "cộng hóa trị."), ("B.", "ion."), ("C.", "Van der Waals."), ("D.", "kim loại.")],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "Liên kết hình thành do lực hút tĩnh điện giữa các ion dương kim loại ở nút mạng với các electron hóa trị tự do trong tinh thể là *liên kết kim loại*.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 4,
        "prompt": "Có thể nhận biết dung dịch CaCl~2~ bằng dung dịch chất nào sau đây?",
        "opts": [("A.", "Na~2~CO~3~."), ("B.", "NaCl."), ("C.", "NaOH."), ("D.", "NaNO~3~.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Dung dịch Na~2~CO~3~ tác dụng với dung dịch CaCl~2~ tạo kết tủa trắng CaCO~3~ đặc trưng: CaCl~2~ + Na~2~CO~3~ → CaCO~3~↓ (trắng) + 2NaCl.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 5,
        "prompt": "Kim loại nào sau đây tan hết trong nước dư ở nhiệt độ thường?",
        "opts": [("A.", "Na."), ("B.", "Al."), ("C.", "Mg."), ("D.", "Ag.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Na là kim loại kiềm nên phản ứng mãnh liệt và tan hết trong nước dư ở nhiệt độ thường: 2Na + 2H~2~O → 2NaOH + H~2~↑.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 6,
        "prompt": "Nước cứng gây nhiều tác hại trong đời sống và sản xuất như đóng cặn đường ống dẫn nước, làm cho xà phòng có ít bọt khi giặt quần áo, làm giảm mùi vị thực phẩm khi nấu ăn. Nước có chứa các ion nào sau đây với hàm lượng vượt mức cho phép thì được gọi là nước cứng?",
        "opts": [
            ("A.", "Na^+^ và K^+^."),
            ("B.", "Ca^2+^ và Mg^2+^."),
            ("C.", "Cl^-^ và SO~4~^2-^."),
            ("D.", "HCO~3~^-^ và Cl^-^."),
        ],
        "ans": 1,
        "layout": "1row",
        "sol": [
            "Nước chứa nhiều các ion *Ca^2+^* và *Mg^2+^* (vượt mức cho phép) được gọi là nước cứng.",
            "!Chọn B.!",
        ],
    },
    {
        "num": 7,
        "prompt": "Trong tự nhiên, quặng bauxite là nguyên liệu chính để sản xuất nhôm trong công nghiệp. Thành phần chính của quặng bauxite là",
        "opts": [
            ("A.", "Na~3~AlF~6~."),
            ("B.", "KAl(SO~4~)~2~·12H~2~O."),
            ("C.", "Al~2~O~3~·2H~2~O."),
            ("D.", "K~2~O·Al~2~O~3~·6SiO~2~."),
        ],
        "ans": 2,
        "layout": "2rows",
        "sol": [
            "Thành phần chính của quặng bauxite là *Al~2~O~3~·2H~2~O* (Na~3~AlF~6~ là cryolite; KAl(SO~4~)~2~·12H~2~O là phèn chua).",
            "!Chọn C.!",
        ],
    },
    {
        "num": 8,
        "prompt": "Khử hoàn toàn 4,8 gam Fe~2~O~3~ bằng CO dư ở nhiệt độ cao. Khối lượng Fe thu được sau phản ứng là",
        "opts": [("A.", "1,44 gam."), ("B.", "2,52 gam."), ("C.", "1,68 gam."), ("D.", "3,36 gam.")],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "– Số mol Fe~2~O~3~: n(Fe~2~O~3~) = 4,8 / 160 = 0,03 (mol).",
            "– PTHH: Fe~2~O~3~ + 3CO —(t^o^)→ 2Fe + 3CO~2~",
            "– Theo PTHH: n(Fe) = 2 × 0,03 = 0,06 (mol) ⇒ m(Fe) = 0,06 × 56 = *3,36 (gam)*.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 9,
        "prompt": "Nguyên tử Cr có cấu hình electron ở trạng thái cơ bản là [Ar]3d^5^4s^1^. Trong phản ứng hóa học, khi nguyên tử Cr nhường đi 3 electron để tạo thành ion Cr^3+^, số electron còn lại trên phân lớp 3d của ion Cr^3+^ là",
        "opts": [("A.", "5."), ("B.", "4."), ("C.", "2."), ("D.", "3.")],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "Khi nguyên tử Cr ([Ar]3d^5^4s^1^) nhường 3 electron, nó nhường lần lượt 1 electron ở phân lớp ngoài cùng 4s trước, sau đó nhường tiếp 2 electron ở phân lớp 3d:",
            "Cr ([Ar]3d^5^4s^1^) → Cr^3+^ ([Ar]3d^3^) + 3e.",
            "⇒ Số electron còn lại trên phân lớp 3d của ion Cr^3+^ là *3*.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 10,
        "prompt": "Có thể dát mỏng, kéo sợi kim loại vàng (Au) là do kim loại vàng có",
        "opts": [
            ("A.", "độ cứng cao."),
            ("B.", "tính dẻo cao."),
            ("C.", "tính dẫn điện tốt."),
            ("D.", "nhiệt độ nóng chảy cao."),
        ],
        "ans": 1,
        "layout": "2rows",
        "sol": [
            "Vàng (Au) là kim loại có *tính dẻo cao nhất* trong các kim loại nên có thể dát cực mỏng hoặc kéo thành sợi rất mảnh.",
            "!Chọn B.!",
        ],
    },
    {
        "num": 11,
        "prompt": "Đồ thị khối lượng riêng của các nguyên tố kim loại chu kì 4 (từ nhóm IA đến IB):",
        "img_common": os.path.join(IMG_DIR, "p1_cau11_density.png"),
        "img_w": 15.0,
        "prompt_after": "Dựa vào đồ thị, nhận định nào *đúng* trong các nhận định sau:",
        "opts": [
            ("A.", "Khối lượng riêng tăng dần theo chiều tăng của bán kính nguyên tử."),
            ("B.", "Kim loại họ s có khối lượng riêng bé hơn kim loại chuyển tiếp."),
            ("C.", "Kim loại họ s có khối lượng riêng lớn hơn kim loại chuyển tiếp."),
            ("D.", "Kim loại họ s có khối lượng riêng gần bằng kim loại chuyển tiếp."),
        ],
        "ans": 1,
        "layout": "4rows",
        "sol": [
            "Từ đồ thị, các kim loại họ s ở chu kì 4 là K (0,89 g/cm^3^) và Ca (1,54 g/cm^3^) có khối lượng riêng *bé hơn hẳn* so với các kim loại chuyển tiếp dãy thứ nhất từ Sc đến Cu (từ 3 đến 9 g/cm^3^).",
            "!Chọn B.!",
        ],
    },
    {
        "num": 12,
        "prompt": "Cho dãy các kim loại: Cs, Cr, Rb, K. Ở điều kiện thường, kim loại cứng nhất trong dãy là",
        "opts": [("A.", "Rb."), ("B.", "K."), ("C.", "Cr."), ("D.", "Cs.")],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Chromium (Cr) là kim loại cứng nhất trong tất cả các kim loại (độ cứng Mohs ≈ 9, có thể rạch được thủy tinh); các kim loại kiềm K, Rb, Cs đều rất mềm.",
            "!Chọn C.!",
        ],
    },
]

P2_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Sắt là kim loại phổ biến trong vỏ Trái Đất, là thành phần chính tạo nên gang và thép có ứng dụng rộng rãi trong xây dựng, chế tạo máy và đời sống.",
        "stmts": [
            ("a)", "Trong quá trình luyện gang từ quặng chứa 80% Fe~2~O~3~, ban đầu không khí nóng được nén vào lò cao, đốt cháy hoàn toàn than cốc kèm theo tỏa nhiệt mạnh: C + O~2~ —(t^o^)→ CO~2~ (1). Khí CO~2~ đi lên phía trên, gặp các lớp than cốc và bị khử thành CO: CO~2~ + C —(t^o^)→ 2CO (2). Tiếp đó, khí CO khử Fe~2~O~3~ thành Fe theo sơ đồ phản ứng tổng quát: Fe~2~O~3~ + 3CO —(t^o^)→ 2Fe + 3CO~2~ (3). Để sản xuất được 56 tấn gang (chứa 95% Fe) với hiệu suất quá trình điều chế là 90% thì cần dùng 100 tấn quặng trên.", "Sai"),
            ("b)", "Sắt tinh khiết thường có độ dẫn điện, dẫn nhiệt kém hơn gang và thép.", "Sai"),
            ("c)", "Trong tự nhiên, sắt tồn tại chủ yếu dưới dạng hợp chất. Một trong số các quặng có thành phần chính Fe~2~O~3~ là quặng hematite.", "Đúng"),
            ("d)", "Hàm lượng C trong gang chiếm khoảng từ 2% – 5%, trong thép dưới 2% về khối lượng.", "Đúng"),
        ],
        "sol": [
            "– *a) Sai:* Khối lượng Fe có trong 56 tấn gang (95% Fe): m(Fe) = 56 × 95% = 53,2 (tấn).",
            "  Theo sơ đồ Fe~2~O~3~ (160) → 2Fe (112), khối lượng Fe~2~O~3~ lí thuyết cần là: 53,2 × 160 / 112 = 76 (tấn).",
            "  Với hiệu suất 90% và quặng chứa 80% Fe~2~O~3~, khối lượng quặng cần dùng là: m(quặng) = 76 / (0,90 × 0,80) ≈ *105,56 tấn* (≠ 100 tấn).",
            "– *b) Sai:* Hợp kim (gang, thép) thường có độ dẫn điện, dẫn nhiệt *kém hơn* kim loại nguyên chất (sắt tinh khiết dẫn điện, dẫn nhiệt tốt hơn gang và thép).",
            "– *c) Đúng:* Sắt là kim loại hoạt động trung bình nên trong tự nhiên tồn tại chủ yếu ở dạng hợp chất; quặng hematite có thành phần chính là Fe~2~O~3~.",
            "– *d) Đúng:* Gang là hợp kim Fe–C chứa 2% – 5% C; thép chứa dưới 2% C về khối lượng.",
        ],
    },
    {
        "num": 2,
        "prompt": "Nguyên tố nhóm IA và IIA trong bảng tuần hoàn là những kim loại có tính khử mạnh. Hợp chất của các kim loại này có nhiều ứng dụng trong thực tiễn.",
        "stmts": [
            ("a)", "Kim loại nhóm IA có bán kính nguyên tử lớn, cấu trúc mạng tinh thể kém đặc khít nên khối lượng riêng nhỏ.", "Đúng"),
            ("b)", "Nhiệt độ nóng chảy, khối lượng riêng và độ cứng của kim loại nhóm IIA cao hơn so với kim loại nhóm IA cùng chu kì.", "Đúng"),
            ("c)", "Hợp chất sodium hydrogencarbonate (NaHCO~3~) được sử dụng làm bột nở do dễ phân hủy thành khí và hơi tạo ra các lỗ xốp trong bánh.", "Đúng"),
            ("d)", "Ion Ba^2+^ trong dung dịch thường được nhận biết bằng ion SO~4~^2-^. Dung dịch X chứa 0,25 mol BaCl~2~ tác dụng hoàn toàn với 200 mL dung dịch H~2~SO~4~ 1M tạo ra 58,25g kết tủa.", "Sai"),
        ],
        "sol": [
            "– *a) Đúng:* Kim loại kiềm (nhóm IA) có bán kính nguyên tử lớn nhất chu kì, mạng tinh thể lập phương tâm khối kém đặc khít (68%) nên khối lượng riêng nhỏ.",
            "– *b) Đúng:* So với kim loại nhóm IA cùng chu kì, kim loại nhóm IIA có bán kính nguyên tử nhỏ hơn và có 2 electron hóa trị nên liên kết kim loại bền hơn ⇒ nhiệt độ nóng chảy, khối lượng riêng và độ cứng đều cao hơn.",
            "– *c) Đúng:* Khi nướng bánh, NaHCO~3~ bị nhiệt phân: 2NaHCO~3~ —(t^o^)→ Na~2~CO~3~ + CO~2~↑ + H~2~O↑ làm bánh nở xốp.",
            "– *d) Sai:* n(Ba^2+^) = 0,25 mol; n(SO~4~^2-^) = 0,2 × 1 = 0,20 mol < 0,25 mol ⇒ SO~4~^2-^ phản ứng hết, Ba^2+^ dư. Khối lượng kết tủa BaSO~4~ thu được là: m = 0,20 × 233 = *46,6 gam* (≠ 58,25 gam).",
        ],
    },
]

P3_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Kim loại chuyển tiếp dãy thứ nhất gồm các nguyên tố từ Sc (Scandium) đến Cu (Copper) có đặc điểm:",
        "sub_items": [
            "(1) Cấu hình electron nguyên tử có dạng [Ar]3d^1→5^4s^1→2^.",
            "(2) Đa số các kim loại dãy này có nhiều trạng thái oxi hóa khác nhau.",
            "(3) Các kim loại chuyển tiếp dãy thứ nhất có nhiệt độ nóng chảy, khối lượng riêng, độ cứng cao hơn kim loại nhóm IA và nhóm IIA trong cùng chu kì.",
            "(4) Trong dung dịch, ion kim loại chuyển tiếp dãy thứ nhất thường có màu.",
        ],
        "prompt_after": "Có bao nhiêu phát biểu đúng?",
        "ans": "3",
        "sol": [
            "– (1) *Sai:* Cấu hình electron nguyên tử của kim loại chuyển tiếp dãy thứ nhất (từ Sc đến Cu) có dạng [Ar]3d^1→10^4s^1→2^ (không phải 3d^1→5^).",
            "– (2) *Đúng:* Do có các electron ở phân lớp 3d và 4s gần mức năng lượng nên đa số có nhiều trạng thái oxi hóa.",
            "– (3) *Đúng:* Nhiệt độ nóng chảy, khối lượng riêng và độ cứng của kim loại chuyển tiếp dãy thứ nhất đều cao hơn hẳn K (IA) và Ca (IIA) cùng chu kì 4.",
            "– (4) *Đúng:* Ion kim loại chuyển tiếp dãy thứ nhất trong dung dịch tạo phức chất aqua thường có màu đặc trưng.",
            "⇒ Có *3* phát biểu đúng là (2), (3), (4).",
            "!Đáp án: 3!",
        ],
    },
    {
        "num": 2,
        "prompt": "Nhỏ từ từ V lít dung dịch NaOH 0,01M vào dung dịch A chứa 0,02 mol CuCl~2~ và 0,015 mol FeCl~3~. Khi phản ứng kết thúc thu được kết tủa B gồm Cu(OH)~2~ và Fe(OH)~3~. Tính giá trị của V cần dùng để thu được lượng kết tủa B lớn nhất?",
        "ans": "8,5",
        "sol": [
            "– Các phương trình ion tạo kết tủa:",
            "  Cu^2+^ + 2OH^-^ → Cu(OH)~2~↓  (cần 2 × 0,02 = 0,04 mol OH^-^)",
            "  Fe^3+^ + 3OH^-^ → Fe(OH)~3~↓  (cần 3 × 0,015 = 0,045 mol OH^-^)",
            "– Để lượng kết tủa B lớn nhất, tổng số mol NaOH tối thiểu cần dùng là:",
            "  n(NaOH) = n(OH^-^) = 0,04 + 0,045 = 0,085 (mol).",
            "– Thể tích dung dịch NaOH 0,01M cần dùng: V = 0,085 / 0,01 = *8,5 (lít)*.",
            "!Đáp án: 8,5!",
        ],
    },
    {
        "num": 3,
        "prompt": "Cho giá trị thế điện cực chuẩn của một số cặp oxi hóa – khử: E^o^(Fe^2+^/Fe) = −0,44 V; E^o^(Zn^2+^/Zn) = −0,76 V; E^o^(Cu^2+^/Cu) = +0,34 V; E^o^(Ag^+^/Ag) = +0,80 V. Dung dịch X chứa các ion sau: Zn^2+^; Cu^2+^; Ag^+^; NO~3~^-^. Có bao nhiêu ion có thể oxi hóa được kim loại Fe?",
        "ans": "2",
        "sol": [
            "– Ion kim loại M^n+^ oxi hóa được kim loại Fe khi E^o^(M^n+^/M) > E^o^(Fe^2+^/Fe) = −0,44 V:",
            "  • Zn^2+^ (−0,76 V < −0,44 V): không oxi hóa được Fe.",
            "  • *Cu^2+^* (+0,34 V > −0,44 V): oxi hóa được Fe (Fe + Cu^2+^ → Fe^2+^ + Cu).",
            "  • *Ag^+^* (+0,80 V > −0,44 V): oxi hóa được Fe (Fe + 2Ag^+^ → Fe^2+^ + 2Ag).",
            "– Ion NO~3~^-^ trong môi trường trung tính (không có H^+^) không oxi hóa được kim loại Fe.",
            "⇒ Có *2* ion là Cu^2+^ và Ag^+^.",
            "!Đáp án: 2!",
        ],
    },
    {
        "num": 4,
        "prompt": "Lượng muối NaCl tiêu thụ hàng năm trong công nghiệp chiếm hơn 80% sản lượng muối trên toàn thế giới, tương đương lên đến khoảng 200 triệu tấn. Trong công nghiệp, NaCl là nguyên liệu ban đầu để sản xuất chlorine và xút, sử dụng trong nhiều ngành công nghiệp bằng cách điện phân dung dịch NaCl bão hòa có màng ngăn với hiệu điện thế khoảng 3,5 V. Có các phát biểu sau:",
        "sub_items": [
            "(1) Ở cathode xảy ra quá trình oxi hóa: 2Cl^-^ → Cl~2~ + 2e.",
            "(2) Ở anode xảy ra quá trình khử: 2H~2~O + 2e → H~2~ + 2OH^-^.",
            "(3) Phương trình điện phân: 2NaCl + 2H~2~O —(đpdd, mn)→ 2NaOH + H~2~ + Cl~2~.",
            "(4) Màng ngăn có tác dụng ngăn cực âm và cực dương, do vậy không xảy ra phản ứng giữa Cl~2~ và NaOH.",
        ],
        "prompt_after": "Có bao nhiêu phát biểu đúng trong số các phát biểu trên?",
        "ans": "2",
        "sol": [
            "– (1) *Sai:* Ở cathode (cực âm) xảy ra quá trình *khử* nước: 2H~2~O + 2e → H~2~↑ + 2OH^-^.",
            "– (2) *Sai:* Ở anode (cực dương) xảy ra quá trình *oxi hóa* ion Cl^-^: 2Cl^-^ → Cl~2~↑ + 2e.",
            "– (3) *Đúng:* Phương trình điện phân dung dịch NaCl có màng ngăn thu được NaOH, H~2~ và Cl~2~.",
            "– (4) *Đúng:* Màng ngăn xốp ngăn không cho khí Cl~2~ (ở anode) tiếp xúc phản ứng với dung dịch NaOH (ở cathode) tạo nước Javel.",
            "⇒ Có *2* phát biểu đúng là (3) và (4).",
            "!Đáp án: 2!",
        ],
    },
]

ESSAY_QUESTIONS = [
    {
        "num": 1,
        "score": "1,0 điểm",
        "prompt": "Có ba dung dịch NaCl, LiCl, KCl đựng trong các lọ bị mất nhãn. Hãy trình bày phương pháp nhận biết các dung dịch trên.",
        "lines": 5,
        "sol": [
            "Do cả ba dung dịch đều chứa ion Cl^-^ và các cation kim loại kiềm (Li^+^, Na^+^, K^+^) đều không tạo kết tủa với các thuốc thử thông thường, ta sử dụng *phương pháp thử màu ngọn lửa*:",
            "– Lấy một ít từng dung dịch làm mẫu thử (dùng dây platinum sạch nhúng lần lượt vào mỗi dung dịch rồi đưa vào ngọn lửa không màu của đèn khí):",
            "  • Mẫu thử làm ngọn lửa cháy có màu *đỏ tía* là dung dịch *LiCl*.",
            "  • Mẫu thử làm ngọn lửa cháy có màu *vàng* là dung dịch *NaCl*.",
            "  • Mẫu thử làm ngọn lửa cháy có màu *tím nhạt* (tím hoa cà) là dung dịch *KCl*.",
        ],
    },
    {
        "num": 2,
        "score": "1,0 điểm",
        "prompt": "Nung 13,4 gam hỗn hợp 2 muối carbonate của 2 kim loại thuộc nhóm IIA thu được 6,8 gam chất rắn và một chất khí X. Cho toàn bộ X hấp thụ hết vào 200 mL dung dịch NaOH 1,0 M thu được dung dịch Y. Tính khối lượng muối trong dung dịch Y?",
        "lines": 6,
        "sol": [
            "– Gọi công thức chung của 2 muối carbonate kim loại nhóm IIA là MCO~3~.",
            "– PTHH nhiệt phân: MCO~3~ —(t^o^)→ MO + CO~2~↑  (khí X là CO~2~).",
            "– Áp dụng định luật bảo toàn khối lượng: m(CO~2~) = 13,4 − 6,8 = 6,6 (gam) ⇒ n(CO~2~) = 6,6 / 44 = 0,15 (mol).",
            "– Số mol NaOH: n(NaOH) = 0,2 × 1,0 = 0,20 (mol).",
            "– Xét tỉ lệ: T = n(NaOH) / n(CO~2~) = 0,20 / 0,15 = 1,33 (1 < T < 2) ⇒ Phản ứng tạo đồng thời 2 muối Na~2~CO~3~ (x mol) và NaHCO~3~ (y mol):",
            "  CO~2~ + 2NaOH → Na~2~CO~3~ + H~2~O",
            "  CO~2~ + NaOH → NaHCO~3~",
            "– Ta có hệ phương trình: x + y = 0,15 và 2x + y = 0,20 ⇒ x = 0,05 (mol); y = 0,10 (mol).",
            "– Khối lượng muối trong dung dịch Y: m(muối) = 0,05 × 106 + 0,10 × 84 = 5,3 + 8,4 = *13,7 (gam)*.",
        ],
    },
    {
        "num": 3,
        "score": "1,0 điểm",
        "prompt": "Tiến hành thí nghiệm theo các bước sau:",
        "sub_items": [
            "_Bước 1:_ Dùng pipette hút chính xác 5 mL dung dịch FeSO~4~ nồng độ a mol/L cho vào bình định mức loại 50 mL. Thêm tiếp nước cất và định mức đến vạch, thu được 50 mL dung dịch Y.",
            "_Bước 2:_ Chuẩn độ 10 mL dung dịch Y trong môi trường H~2~SO~4~ loãng cần vừa đủ 8,8 mL dung dịch KMnO~4~ 0,02M. Tính giá trị của a?",
        ],
        "lines": 6,
        "sol": [
            "– PTHH phản ứng chuẩn độ:",
            "  10FeSO~4~ + 2KMnO~4~ + 8H~2~SO~4~ → 5Fe~2~(SO~4~)~3~ + K~2~SO~4~ + 2MnSO~4~ + 8H~2~O",
            "  _(hoặc phương trình ion thu gọn: 5Fe^2+^ + MnO~4~^-^ + 8H^+^ → 5Fe^3+^ + Mn^2+^ + 4H~2~O)_.",
            "– Số mol KMnO~4~ dùng chuẩn độ 10 mL dung dịch Y: n(KMnO~4~) = 0,0088 × 0,02 = 1,76·10^-4^ (mol).",
            "– Theo PTHH, số mol FeSO~4~ trong 10 mL dung dịch Y: n(FeSO~4~ trong 10 mL Y) = 5 × 1,76·10^-4^ = 8,8·10^-4^ (mol).",
            "– Số mol FeSO~4~ trong 50 mL dung dịch Y (bằng số mol trong 5 mL dung dịch FeSO~4~ ban đầu):",
            "  n(FeSO~4~ ban đầu) = 8,8·10^-4^ × (50 / 10) = 4,4·10^-3^ (mol).",
            "– Nồng độ mol ban đầu của dung dịch FeSO~4~: a = (4,4·10^-3^) / 0,005 = *0,88 (mol/L)*.",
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
        r_t = p_t.add_run("TÓM TẮT ĐÁP ÁN NHANH (MÃ ĐỀ 485)")
        set_run_style(r_t, font_size=11, bold=True, color=COLOR_CORRECT)

        p_k1 = doc.add_paragraph()
        p_k1.paragraph_format.space_before = Pt(1)
        p_k1.paragraph_format.space_after = Pt(1)
        p_k1.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k1,
            "*Phần I (3,0 điểm):*  1.!C!  2.!A!  3.!D!  4.!A!  5.!A!  6.!B!  7.!C!  8.!D!  9.!D!  10.!B!  11.!B!  12.!C!",
            size=10,
        )
        p_k2 = doc.add_paragraph()
        p_k2.paragraph_format.space_before = Pt(1)
        p_k2.paragraph_format.space_after = Pt(1)
        p_k2.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k2,
            "*Phần II (2,0 điểm):*  Câu 1: a)!S! – b)!S! – c)!Đ! – d)!Đ!   |   Câu 2: a)!Đ! – b)!Đ! – c)!Đ! – d)!S!",
            size=10,
        )
        p_k3 = doc.add_paragraph()
        p_k3.paragraph_format.space_before = Pt(1)
        p_k3.paragraph_format.space_after = Pt(3)
        p_k3.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k3,
            "*Phần III (2,0 điểm):*  Câu 1: !3!   |   Câu 2: !8,5!   |   Câu 3: !2!   |   Câu 4: !2!",
            size=10,
        )
        p_sep = doc.add_paragraph()
        p_sep.paragraph_format.space_before = Pt(0)
        p_sep.paragraph_format.space_after = Pt(4)
        add_p_border_bottom(p_sep, color=COLOR_HF_GREEN_HEX, sz="4")

    # A. PHẦN TRẮC NGHIỆM
    p_a = doc.add_paragraph()
    p_a.paragraph_format.space_before = Pt(4)
    p_a.paragraph_format.space_after = Pt(2)
    ra = p_a.add_run("A. PHẦN TRẮC NGHIỆM (7,0 điểm)")
    set_run_style(ra, font_size=12, bold=True, color=COLOR_PRIMARY)

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một đáp án.",
    )
    for q in P1_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
        if q.get("img_common"):
            add_center_image(doc, q["img_common"], q["img_w"])
        if q.get("prompt_after"):
            pa = doc.add_paragraph()
            pa.paragraph_format.space_before = Pt(1)
            pa.paragraph_format.space_after = Pt(2)
            render_rich(pa, q["prompt_after"], size=10.5)
        if q["opts"]:
            add_mcq_options(doc, q["opts"], q["ans"], is_teacher=is_teacher, layout=q.get("layout", "auto"))
        if is_teacher:
            add_solution_block(doc, q["sol"])

    # PHẦN II
    add_section_header(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng (Đ) hoặc sai (S).",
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

    # B. PHẦN TỰ LUẬN
    p_b = doc.add_paragraph()
    p_b.paragraph_format.space_before = Pt(8)
    p_b.paragraph_format.space_after = Pt(3)
    rb = p_b.add_run("B. PHẦN TỰ LUẬN (3,0 điểm)")
    set_run_style(rb, font_size=12, bold=True, color=COLOR_PRIMARY)

    for q in ESSAY_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']} ({q['score']}).", q["prompt"])
        if q.get("sub_items"):
            for item in q["sub_items"]:
                ps = doc.add_paragraph()
                ps.paragraph_format.left_indent = Cm(0.5)
                ps.paragraph_format.space_before = Pt(1)
                ps.paragraph_format.space_after = Pt(1)
                ps.paragraph_format.line_spacing = 1.15
                render_rich(ps, item, size=10.5)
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

    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(2)
    p_note.paragraph_format.space_after = Pt(1)
    render_rich(p_note, "_– Thí sinh không được sử dụng tài liệu.   – Cán bộ coi kiểm tra không giải thích gì thêm._", size=9.5)

    suffix = "_GiaoVien.docx" if is_teacher else ".docx"
    out_path = os.path.join(OUT_DIR, BASE_NAME + suffix)
    doc.save(out_path)
    print(f"[OK] Saved Word: {out_path}")


if __name__ == "__main__":
    build_docx(is_teacher=False)
    build_docx(is_teacher=True)
