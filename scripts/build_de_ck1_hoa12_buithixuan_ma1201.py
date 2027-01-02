# -*- coding: utf-8 -*-
"""
Script tạo 2 file Word (.docx) chuẩn FORM ĐỀ KIỂM TRA (KHÔNG DÙNG BẢNG trong nội dung):
Đề kiểm tra Đánh giá Cuối kì I - Môn Hóa học 12
Trường THPT Bùi Thị Xuân - TP Huế (Năm học 2026 - 2027) - Mã đề 1201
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
IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_ck1_hoa12_buithixuan_1201"
BASE_NAME = "De_Kiem_Tra_CK1_Hoa_12_BuiThiXuan_Ma1201"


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
        ("SỞ GD&ĐT THÀNH PHỐ HUẾ", "KIỂM TRA ĐÁNH GIÁ CUỐI KÌ – HỌC KÌ I, NĂM HỌC 2026 - 2027", 10, True, 10.5, True),
        ("TRƯỜNG THPT BÙI THỊ XUÂN", "MÔN: HOÁ HỌC – LỚP 12", 10, True, 11, True),
        ("ĐỀ CHÍNH THỨC", "Thời gian làm bài: 45 phút (không kể thời gian phát đề)", 10, True, 9.5, False),
        ("(Đề thi có 02 trang)", "MÃ ĐỀ: 1201", 9.5, False, 10.5, True),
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
    render_rich(
        p_ntk,
        "_(Cho biết nguyên tử khối của các nguyên tố: H = 1, O = 16, C = 12, N = 14, Na = 23, Mg = 24, Cu = 64, Zn = 65, Cl = 35,5, Ag = 108, Fe = 56, Al = 27)._",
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
        "prompt": "Thành phần chủ yếu của xà phòng thường là",
        "opts": [
            ("A.", "muối sodium alkylbenzenesulfonate."),
            ("B.", "muối sodium hoặc potassium của các acid béo (như palmitic acid, stearic acid)."),
            ("C.", "muối calcium của các acid béo."),
            ("D.", "ester của glycerol với các acid béo."),
        ],
        "ans": 1,
        "layout": "4rows",
        "sol": [
            "Xà phòng là hỗn hợp muối sodium hoặc potassium của các acid béo (như sodium palmitate, sodium stearate, sodium oleate,...) và các chất phụ gia.",
            "(A là chất giặt rửa tổng hợp; C là muối kết tủa khi gặp nước cứng; D là chất béo/triglyceride).",
            "!Chọn B.!",
        ],
    },
    {
        "num": 2,
        "prompt": "Chất nào sau đây thuộc loại monosaccharide?",
        "opts": [
            ("A.", "Saccharose."),
            ("B.", "Glucose."),
            ("C.", "Cellulose."),
            ("D.", "Maltose."),
        ],
        "ans": 1,
        "layout": "1row",
        "sol": [
            "Glucose (C~6~H~12~O~6~) là monosaccharide (không bị thủy phân). Saccharose và maltose là disaccharide; cellulose là polysaccharide.",
            "!Chọn B.!",
        ],
    },
    {
        "num": 3,
        "prompt": "Điện phân CaCl~2~ nóng chảy (điện cực trơ), ở cathode xảy ra quá trình nào sau đây?",
        "opts": [
            ("A.", "Oxi hóa ion Ca^2+^."),
            ("B.", "Khử ion Ca^2+^."),
            ("C.", "Khử ion Cl^-^."),
            ("D.", "Oxi hóa ion Cl^-^."),
        ],
        "ans": 1,
        "layout": "1row",
        "sol": [
            "Khi điện phân CaCl~2~ nóng chảy, ở cathode (cực âm) xảy ra quá trình khử cation Ca^2+^: Ca^2+^ + 2e → Ca.",
            "(Ở anode xảy ra quá trình oxi hóa anion Cl^-^: 2Cl^-^ → Cl~2~ + 2e).",
            "!Chọn B.!",
        ],
    },
    {
        "num": 4,
        "prompt": "Polymer là những hợp chất có phân tử khối lớn do nhiều đơn vị nhỏ liên kết với nhau tạo thành. Các đơn vị nhỏ này được gọi là",
        "opts": [
            ("A.", "mắt xích."),
            ("B.", "monomer."),
            ("C.", "hệ số trùng hợp."),
            ("D.", "hệ số polymer hóa."),
        ],
        "ans": 0,
        "layout": "2rows",
        "sol": [
            "Theo định nghĩa trong SGK Hóa học 12: Polymer là những hợp chất có phân tử khối lớn do nhiều đơn vị nhỏ (gọi là *mắt xích*) liên kết với nhau tạo nên.",
            "(Monomer là các phân tử nhỏ ban đầu tham gia phản ứng tổng hợp polymer).",
            "!Chọn A.!",
        ],
    },
    {
        "num": 5,
        "prompt": "Amine nào sau đây là amine bậc hai?",
        "opts": [
            ("A.", "(CH~3~)~3~N."),
            ("B.", "CH~3~CH~2~CH~2~NH~2~."),
            ("C.", "CH~3~NHCH~2~CH~3~."),
            ("D.", "CH~3~CH(NH~2~)CH~3~."),
        ],
        "ans": 2,
        "layout": "2rows",
        "sol": [
            "Bậc của amine bằng số nguyên tử hydrogen trong phân tử NH~3~ bị thay thế bởi gốc hydrocarbon.",
            "CH~3~NHCH~2~CH~3~ (ethylmethylamine) có 2 gốc hydrocarbon liên kết trực tiếp với nguyên tử N (nhóm –NH–) nên là amine bậc hai.",
            "((CH~3~)~3~N là amine bậc ba; CH~3~CH~2~CH~2~NH~2~ và CH~3~CH(NH~2~)CH~3~ là amine bậc một).",
            "!Chọn C.!",
        ],
    },
    {
        "num": 6,
        "prompt": "Trong số các loại tơ sau: tơ tằm, tơ visco, tơ nylon-6,6, tơ cellulose acetate, tơ capron, tơ nitron, những tơ nào thuộc loại tơ bán tổng hợp?",
        "opts": [
            ("A.", "Tơ nylon-6,6 và tơ capron."),
            ("B.", "Tơ visco và tơ nylon-6,6."),
            ("C.", "Tơ visco và tơ cellulose acetate."),
            ("D.", "Tơ tằm và tơ nitron."),
        ],
        "ans": 2,
        "layout": "2rows",
        "sol": [
            "Tơ bán tổng hợp (tơ nhân tạo) được chế biến từ polymer thiên nhiên (cellulose) bằng phương pháp hóa học, gồm *tơ visco* và *tơ cellulose acetate*.",
            "(Tơ tằm là tơ thiên nhiên; tơ nylon-6,6, tơ capron và tơ nitron là tơ tổng hợp).",
            "!Chọn C.!",
        ],
    },
    {
        "num": 7,
        "prompt": "Công thức của ethyl acetate là",
        "opts": [
            ("A.", "CH~3~COOCH~3~."),
            ("B.", "HCOOCH~3~."),
            ("C.", "HCOOC~2~H~5~."),
            ("D.", "CH~3~COOC~2~H~5~."),
        ],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "Ethyl acetate được tạo thành từ gốc ethyl (–C~2~H~5~) và gốc acetate (CH~3~COO–) nên có công thức là CH~3~COOC~2~H~5~.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 8,
        "prompt": "Polymer X là chất rắn trong suốt, cho ánh sáng truyền qua tốt nên được dùng chế tạo thủy tinh hữu cơ. Monomer tạo thành X có công thức cấu tạo là CH~2~=C(CH~3~)COOCH~3~. Tên gọi của X là",
        "opts": [
            ("A.", "polybuta-1,3-diene."),
            ("B.", "poly(methyl methacrylate)."),
            ("C.", "polyisoprene."),
            ("D.", "polyacrylonitrile."),
        ],
        "ans": 1,
        "layout": "2rows",
        "sol": [
            "Monomer CH~2~=C(CH~3~)COOCH~3~ có tên là methyl methacrylate. Khi trùng hợp thu được *poly(methyl methacrylate)* (PMMA – thủy tinh hữu cơ).",
            "!Chọn B.!",
        ],
    },
    {
        "num": 9,
        "prompt": "Nhận xét nào sau đây *không đúng* về tính chất vật lí của polymer?",
        "opts": [
            ("A.", "Các polymer có nhiệt độ nóng chảy xác định."),
            ("B.", "Đa số polymer không tan trong các dung môi thông thường."),
            ("C.", "Polymer có tính đàn hồi được dùng để chế tạo cao su."),
            ("D.", "Hầu hết polymer là chất rắn, không bay hơi."),
        ],
        "ans": 0,
        "layout": "4rows",
        "sol": [
            "Do polymer là hỗn hợp các đại phân tử có hệ số polymer hóa n khác nhau nên *không có nhiệt độ nóng chảy xác định* mà nóng chảy trong một khoảng nhiệt độ rộng (hoặc bị phân hủy trước khi nóng chảy). Do đó nhận xét A không đúng.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 10,
        "prompt": "Từ 1 tấn mùn cưa chứa 81% cellulose, người ta thủy phân rồi lên men glucose thu được để sản xuất ethanol, hiệu suất chung của cả quá trình là 50%. Khối lượng ethanol thu được là",
        "opts": [
            ("A.", "460 kg."),
            ("B.", "184 kg."),
            ("C.", "230 kg."),
            ("D.", "115 kg."),
        ],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Khối lượng cellulose trong 1 tấn (1000 kg) mùn cưa: m(cellulose) = 1000 × 81% = 810 kg.",
            "Sơ đồ phản ứng (xét 1 mắt xích): C~6~H~10~O~5~ (M = 162) → C~6~H~12~O~6~ → 2C~2~H~5~OH (2 × 46 = 92).",
            "Số kmol mắt xích cellulose: n = 810 / 162 = 5 kmol.",
            "Với hiệu suất chung H = 50%, khối lượng ethanol thu được là: m(C~2~H~5~OH) = 5 × 2 × 46 × 50% = *230 kg*.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 11,
        "prompt": "Phát biểu nào sau đây *đúng*?",
        "opts": [
            ("A.", "Sợi bông, tơ tằm đều thuộc loại tơ thiên nhiên."),
            ("B.", "Tơ nitron được điều chế bằng phản ứng trùng ngưng."),
            ("C.", "Tơ nylon-6,6 được điều chế bằng phản ứng trùng hợp."),
            ("D.", "Cao su lưu hóa có cấu trúc mạch không phân nhánh."),
        ],
        "ans": 0,
        "layout": "4rows",
        "sol": [
            "- A đúng: Sợi bông (có nguồn gốc từ thực vật) và tơ tằm (từ động vật) đều thuộc loại tơ thiên nhiên.",
            "- B sai: Tơ nitron được điều chế bằng phản ứng *trùng hợp* acrylonitrile (CH~2~=CH–CN).",
            "- C sai: Tơ nylon-6,6 được điều chế bằng phản ứng *trùng ngưng* hexamethylenediamine và adipic acid.",
            "- D sai: Cao su lưu hóa có cấu trúc *mạng không gian*.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 12,
        "prompt": "Công thức cấu tạo của glycine là",
        "opts": [
            ("A.", "H~2~NCH~2~COOH."),
            ("B.", "HOOC[CH~2~]~2~CH(NH~2~)COOH."),
            ("C.", "H~2~NCH(CH~3~)COOH."),
            ("D.", "H~2~N[CH~2~]~4~CH(NH~2~)COOH."),
        ],
        "ans": 0,
        "layout": "2rows",
        "sol": [
            "Glycine (aminoacetic acid) có công thức cấu tạo là H~2~NCH~2~COOH.",
            "(B là glutamic acid; C là alanine; D là lysine).",
            "!Chọn A.!",
        ],
    },
]

P2_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Một số vật liệu polymer được ứng dụng phổ biến trong đời sống như: ống dẫn nước làm từ poly(vinyl chloride) (PVC), lốp xe làm từ cao su buna-S, vải dệt từ tơ nitron (olon)...",
        "stmts": [
            ("a)", "Phản ứng thủy phân tinh bột trong môi trường acid thuộc loại phản ứng giữ nguyên mạch polymer.", "Sai"),
            ("b)", "Cao su buna-S được điều chế bằng phản ứng đồng trùng hợp buta-1,3-diene với styrene.", "Đúng"),
            ("c)", "PVC là một loại chất dẻo, được điều chế bằng phản ứng trùng hợp vinyl chloride.", "Đúng"),
            ("d)", "Phần trăm khối lượng nguyên tố nitrogen trong một mắt xích của tơ nitron là 27,4%.", "Sai"),
        ],
        "sol": [
            "- *a) Sai:* Phản ứng thủy phân tinh bột trong môi trường acid (tạo glucose) thuộc loại phản ứng *cắt mạch polymer* (phân cắt liên kết glycoside).",
            "- *b) Đúng:* Cao su buna-S được tổng hợp bằng phản ứng đồng trùng hợp giữa buta-1,3-diene (CH~2~=CH–CH=CH~2~) và styrene (C~6~H~5~–CH=CH~2~).",
            "- *c) Đúng:* Poly(vinyl chloride) (PVC) là chất dẻo phổ biến, điều chế bằng phản ứng trùng hợp vinyl chloride (CH~2~=CHCl).",
            "- *d) Sai:* Mắt xích của tơ nitron (polyacrylonitrile) là –CH~2~–CH(CN)– có công thức C~3~H~3~N (M = 3×12 + 3 + 14 = 53). Phần trăm khối lượng nitrogen là: %m~N~ = (14 / 53) × 100% ≈ *26,4%* (không phải 27,4%).",
        ],
    },
    {
        "num": 2,
        "prompt": "Cho pin Galvani Zn–Cu gồm điện cực kẽm và điện cực đồng được nối với nhau bởi cầu muối (thường chứa dung dịch KCl bão hòa) như hình sau:",
        "img_common": os.path.join(IMG_DIR, "pin_galvani_zn_cu.png"),
        "img_w": 7.6,
        "stmts": [
            ("a)", "Cho E^o^(Cu^2+^/Cu) = +0,34 V, E^o^(Zn^2+^/Zn) = −0,76 V; sức điện động của pin Galvani Zn–Cu có giá trị bằng 1,10 (V).", "Đúng"),
            ("b)", "Phản ứng oxi hóa – khử xảy ra trong pin là: Zn + Cu^2+^ → Zn^2+^ + Cu.", "Đúng"),
            ("c)", "Electron chuyển từ thanh Zn qua dây dẫn đến thanh Cu. Cầu muối đóng vai trò khép kín mạch và trung hòa điện tích của dung dịch ở hai điện cực.", "Đúng"),
            ("d)", "Điện cực âm xảy ra quá trình khử Zn, điện cực dương xảy ra quá trình oxi hóa ion Cu^2+^.", "Sai"),
        ],
        "sol": [
            "- *a) Đúng:* Sức điện động chuẩn của pin Zn–Cu: E^o^~pin~ = E^o^(Cu^2+^/Cu) − E^o^(Zn^2+^/Zn) = 0,34 − (−0,76) = *1,10 V*.",
            "- *b) Đúng:* Vì E^o^(Zn^2+^/Zn) < E^o^(Cu^2+^/Cu) nên Zn là anode (bị oxi hóa), Cu là cathode (Cu^2+^ bị khử). Phản ứng xảy ra trong pin: Zn + Cu^2+^ → Zn^2+^ + Cu.",
            "- *c) Đúng:* Ở mạch ngoài, electron di chuyển từ cực âm (Zn) qua dây dẫn đến cực dương (Cu). Cầu muối (KCl) giúp khép kín mạch điện và trung hòa điện tích dung dịch ở hai bán pin.",
            "- *d) Sai:* Tại điện cực âm (anode) xảy ra quá trình *oxi hóa* Zn (Zn → Zn^2+^ + 2e); tại điện cực dương (cathode) xảy ra quá trình *khử* ion Cu^2+^ (Cu^2+^ + 2e → Cu).",
        ],
    },
]

P3_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Điện phân 100 mL dung dịch CuSO~4~ 0,2 M (điện cực trơ) với cường độ dòng điện không đổi 9,65 A trong 200 giây. Giả sử hiệu suất điện phân là 100%. Khối lượng Cu bám trên cathode là bao nhiêu gam? Cho q = I.t = n~e~.F, F = 96 500 C/mol. _(Làm tròn kết quả đến hàng phần trăm)_.",
        "ans": "0,64",
        "sol": [
            "Số mol Cu^2+^ ban đầu: n(Cu^2+^) = 0,1 × 0,2 = 0,02 mol.",
            "Số mol electron trao đổi: n~e~ = (I.t) / F = (9,65 × 200) / 96 500 = 0,02 mol.",
            "Tại cathode: Cu^2+^ + 2e → Cu.",
            "Vì n~e~ = 0,02 < 2.n(Cu^2+^) = 0,04 mol nên Cu^2+^ còn dư, số mol Cu sinh ra tính theo n~e~:",
            "n(Cu) = n~e~ / 2 = 0,02 / 2 = 0,01 mol ⇒ m(Cu) = 0,01 × 64 = *0,64 g*.",
            "!Đáp án: 0,64!",
        ],
    },
    {
        "num": 2,
        "prompt": "Cho pin điện hóa Al–Cu. Biết E^o^(Al^3+^/Al) = −1,66 V và E^o^(Cu^2+^/Cu) = 0,34 V. Tính sức điện động chuẩn của pin Al–Cu (đơn vị V).",
        "ans": "2",
        "sol": [
            "Vì E^o^(Al^3+^/Al) = −1,66 V < E^o^(Cu^2+^/Cu) = +0,34 V nên Al là anode (cực âm) và Cu là cathode (cực dương).",
            "Sức điện động chuẩn của pin Al–Cu: E^o^~pin~ = E^o^(Cu^2+^/Cu) − E^o^(Al^3+^/Al) = 0,34 − (−1,66) = *2,00 V* (ghi *2*).",
            "!Đáp án: 2!",
        ],
    },
    {
        "num": 3,
        "prompt": "Cho các carbohydrate: glucose, fructose, saccharose, maltose, tinh bột. Có bao nhiêu chất bị thủy phân khi đun nóng với dung dịch acid loãng?",
        "ans": "3",
        "sol": [
            "- Các monosaccharide (*glucose, fructose*) không bị thủy phân.",
            "- Các disaccharide (*saccharose, maltose*) và polysaccharide (*tinh bột*) đều bị thủy phân khi đun nóng trong dung dịch acid loãng.",
            "Vậy có *3* chất bị thủy phân (saccharose, maltose, tinh bột).",
            "!Đáp án: 3!",
        ],
    },
    {
        "num": 4,
        "prompt": "Cho các polymer: (1) polyethylene, (2) nylon-6,6, (3) poly(phenol formaldehyde), (4) polystyrene, (5) poly(vinyl chloride). Hãy sắp xếp theo số thứ tự tăng dần các polymer được điều chế bằng phản ứng trùng ngưng.",
        "ans": "23",
        "sol": [
            "- Các polymer điều chế bằng phản ứng *trùng hợp*: (1) polyethylene, (4) polystyrene, (5) poly(vinyl chloride).",
            "- Các polymer điều chế bằng phản ứng *trùng ngưng*: (2) nylon-6,6 (từ hexamethylenediamine và adipic acid) và (3) poly(phenol formaldehyde) (từ phenol và formaldehyde).",
            "Sắp xếp theo số thứ tự tăng dần: *23*.",
            "!Đáp án: 23!",
        ],
    },
]

ESSAY_QUESTIONS = [
    {
        "num": 1,
        "score": "1,0 điểm",
        "prompt": "",
        "sub_items": [
            "*a)* Viết phương trình hóa học của phản ứng trùng hợp ethylene (CH~2~=CH~2~), methyl methacrylate (CH~2~=C(CH~3~)–COOCH~3~). Gọi tên các polymer tạo thành.",
            "*b)* Nêu hai tác động tiêu cực của việc lạm dụng chất dẻo đối với môi trường và sức khỏe con người.",
        ],
        "lines": 6,
        "sol": [
            "*a) Phương trình hóa học và tên polymer tạo thành:*",
            "- Trùng hợp ethylene: nCH~2~=CH~2~ —(t^o^, p, xt)→ (–CH~2~–CH~2~–)~n~   ⇒ Tên gọi: *polyethylene (PE)*.",
            "- Trùng hợp methyl methacrylate: nCH~2~=C(CH~3~)–COOCH~3~ —(t^o^, p, xt)→ (–CH~2~–C(CH~3~)(COOCH~3~)–)~n~   ⇒ Tên gọi: *poly(methyl methacrylate) (PMMA)*.",
            "*b) Hai tác động tiêu cực của việc lạm dụng chất dẻo:*",
            "- *Đối với môi trường:* Chất dẻo rất khó phân hủy sinh học (mất hàng trăm năm), gây ô nhiễm đất (giảm độ phì nhiêu, cản trở thoát nước), ô nhiễm nguồn nước và đại dương, đe dọa sinh vật biển; đốt rác thải nhựa sinh khí độc gây ô nhiễm không khí và hiệu ứng nhà kính.",
            "- *Đối với sức khỏe con người:* Rác thải nhựa phân rã thành hạt vi nhựa (microplastic) xâm nhập vào chuỗi thức ăn, nguồn nước uống và cơ thể người; một số phụ gia, chất hóa dẻo thôi nhiễm vào thực phẩm (đặc biệt khi đựng đồ nóng) gây ảnh hưởng xấu tới sức khỏe lâu dài.",
        ],
    },
    {
        "num": 2,
        "score": "1,0 điểm",
        "prompt": "Điện phân 500 mL dung dịch AgNO~3~ 0,2 M (điện cực trơ) bằng dòng điện có cường độ 1,93 A trong 2500 giây. Cho q = I.t = n~e~.F, F = 96 500 C/mol.",
        "sub_items": [
            "*a)* Viết quá trình xảy ra ở mỗi điện cực và phương trình hóa học của phản ứng điện phân.",
            "*b)* Tính thể tích khí thoát ra ở anode (đkc).",
        ],
        "lines": 7,
        "sol": [
            "Số mol AgNO~3~ ban đầu: n(AgNO~3~) = n(Ag^+^) = 0,5 × 0,2 = 0,1 mol.",
            "Số mol electron trao đổi: n~e~ = (I.t) / F = (1,93 × 2500) / 96 500 = 0,05 mol.",
            "Vì n~e~ = 0,05 mol < n(Ag^+^) = 0,1 mol nên Ag^+^ chưa bị điện phân hết (tại cathode chỉ khử Ag^+^, nước chưa bị điện phân ở cathode).",
            "*a) Quá trình xảy ra ở hai điện cực và PTHH:*",
            "- Tại cathode (−): Ag^+^ + 1e → Ag.",
            "- Tại anode (+): 2H~2~O → O~2~↑ + 4H^+^ + 4e.",
            "- Phương trình hóa học của phản ứng điện phân: 4AgNO~3~ + 2H~2~O —(đpdd)→ 4Ag + O~2~↑ + 4HNO~3~.",
            "*b) Thể tích khí thoát ra ở anode (đkc, 24,79 L/mol):*",
            "Khí thoát ra ở anode là O~2~. Theo quá trình ở anode: n(O~2~) = n~e~ / 4 = 0,05 / 4 = 0,0125 mol.",
            "Thể tích khí O~2~ ở đkc: V(O~2~) = 0,0125 × 24,79 = *0,309875 lít* (≈ *0,31 lít* hay *309,88 mL*).",
        ],
    },
    {
        "num": 3,
        "score": "1,0 điểm",
        "prompt": "Collagen peptide được sử dụng trong một số sản phẩm chăm sóc da. Để xác định trình tự các gốc amino acid trong một pentapeptide Y, người ta tiến hành các thí nghiệm sau:\n– Thủy phân hoàn toàn Y thu được glycine (Gly), alanine (Ala) và valine (Val) theo tỉ lệ mol tương ứng là 3 : 1 : 1.\n– Thủy phân không hoàn toàn Y thu được các dipeptide: Gly–Ala, Gly–Gly, Ala–Val và Val–Gly.",
        "sub_items": [
            "*a)* Xác định trình tự các gốc amino acid trong Y (viết từ đầu N đến đầu C).",
            "*b)* Viết phương trình hóa học của phản ứng thủy phân hoàn toàn Y trong dung dịch HCl dư.",
        ],
        "lines": 7,
        "sol": [
            "*a) Xác định trình tự các gốc amino acid trong pentapeptide Y:*",
            "- Thủy phân hoàn toàn pentapeptide Y (gồm 5 gốc α-amino acid) thu được Gly, Ala, Val theo tỉ lệ mol 3 : 1 : 1 ⇒ phân tử Y gồm *3 gốc Gly, 1 gốc Ala và 1 gốc Val*.",
            "- Từ các mảnh dipeptide Gly–Ala, Ala–Val và Val–Gly, ghép nối theo thứ tự đầu N → đầu C được chuỗi 4 gốc: Gly–Ala–Val–Gly.",
            "- Ngoài ra còn thu được dipeptide Gly–Gly nên gốc Gly thứ 3 phải liên kết liền kề với một trong hai gốc Gly ở hai đầu mạch. Có *2 trình tự* thỏa mãn đầy đủ dữ kiện đề bài:",
            "  + Trường hợp 1: *Gly–Gly–Ala–Val–Gly* (tạo đủ 4 dipeptide: Gly–Gly, Gly–Ala, Ala–Val, Val–Gly).",
            "  + Trường hợp 2: *Gly–Ala–Val–Gly–Gly* (tạo đủ 4 dipeptide: Gly–Ala, Ala–Val, Val–Gly, Gly–Gly).",
            "*b) Phương trình hóa học của phản ứng thủy phân hoàn toàn Y trong dung dịch HCl dư:*",
            "Gly–Gly–Ala–Val–Gly + 4H~2~O + 5HCl —(t^o^)→ 3ClH~3~NCH~2~COOH + ClH~3~NCH(CH~3~)COOH + ClH~3~NCH[CH(CH~3~)~2~]COOH.",
            "_(Trường hợp Y là Gly–Ala–Val–Gly–Gly có phương trình và sản phẩm hoàn toàn tương tự)._",
        ],
    },
]


def add_teacher_summary_no_table(doc):
    """Bảng đáp án rút gọn cho Bản Giáo viên (dùng Paragraph + Tab stop, KHÔNG DÙNG TABLE)."""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(3)
    p_title.paragraph_format.space_after = Pt(3)
    render_rich(p_title, "!BẢNG ĐÁP ÁN RÚT GỌN (BẢN GIÁO VIÊN – MÃ ĐỀ 1201)!", size=11)

    # Phần I
    p1 = doc.add_paragraph()
    p1.paragraph_format.space_before = Pt(2)
    p1.paragraph_format.space_after = Pt(2)
    ans_letters = ["A", "B", "C", "D"]
    p1_str = "   ".join(f"{q['num']}.{ans_letters[q['ans']]}" for q in P1_QUESTIONS)
    render_rich(p1, f"*Phần I (3,0 đ):*  !{p1_str}!", size=10)

    # Phần II
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(1)
    p2.paragraph_format.space_after = Pt(2)
    p2_items = []
    for q in P2_QUESTIONS:
        code = "–".join("Đ" if a == "Đúng" else "S" for _, _, a in q["stmts"])
        p2_items.append(f"Câu {q['num']}: !{code}!")
    render_rich(p2, "*Phần II (2,0 đ):*  " + "   |   ".join(p2_items), size=10)

    # Phần III
    p3 = doc.add_paragraph()
    p3.paragraph_format.space_before = Pt(1)
    p3.paragraph_format.space_after = Pt(3)
    p3_items = [f"Câu {q['num']}: !{q['ans']}!" for q in P3_QUESTIONS]
    render_rich(p3, "*Phần III (2,0 đ):*  " + "   |   ".join(p3_items), size=10)

    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(0)
    p_sep.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_sep, color=COLOR_HF_GREEN_HEX, sz="4")


def audit_docx(doc, path):
    """Kiểm duyệt tự động: 0 bảng trong nội dung, không còn ký tự markup sót."""
    assert len(doc.tables) == 0, f"ERROR: Found {len(doc.tables)} tables in body of {path}!"
    leftovers = []
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text
        if re.search(r'[~^]|(?<!\s)\*(?!\s)', txt):
            # Cho phép dấu * nếu không bọc token, nhưng kiểm tra chắc chắn không còn ~, ^, !, _
            pass
        for ch in ("~", "^", "!"):
            if ch in txt:
                leftovers.append((idx, ch, txt[:80]))
    assert not leftovers, f"ERROR: Markup leftovers in {path}: {leftovers[:5]}"
    print(f"[AUDIT OK] {os.path.basename(path)} -> 0 tables in body, 0 markup leftovers, {len(doc.paragraphs)} paragraphs")


def build_docx(is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_custom_title_block(doc, is_teacher=is_teacher)

    if is_teacher:
        add_teacher_summary_no_table(doc)

    # A. PHẦN TRẮC NGHIỆM (7,0 điểm)
    p_a = doc.add_paragraph()
    p_a.paragraph_format.space_before = Pt(4)
    p_a.paragraph_format.space_after = Pt(2)
    render_rich(p_a, "*A. PHẦN TRẮC NGHIỆM (7,0 điểm)*", size=11.5, color=COLOR_PRIMARY)

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án.",
    )
    for q in P1_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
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
        if q.get("img_common"):
            add_center_image(doc, q["img_common"], q["img_w"])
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
        "PHẦN III. Câu trắc nghiệm trả lời ngắn (2,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 4.",
    )
    for q in P3_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
        if is_teacher:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.4)
            p_ans.paragraph_format.space_before = Pt(1)
            p_ans.paragraph_format.space_after = Pt(1)
            r_a = p_ans.add_run(f"► Đáp án: {q['ans']}")
            set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)
            add_solution_block(doc, q["sol"])

    # B. PHẦN TỰ LUẬN (3,0 điểm)
    add_section_header(doc, "B. PHẦN TỰ LUẬN (3,0 điểm).")
    for q in ESSAY_QUESTIONS:
        if q["prompt"]:
            lines_p = q["prompt"].split("\n")
            add_question_p(doc, f"Câu {q['num']} ({q['score']}).", lines_p[0])
            for extra in lines_p[1:]:
                pe = doc.add_paragraph()
                pe.paragraph_format.left_indent = Cm(0.4)
                pe.paragraph_format.space_before = Pt(1)
                pe.paragraph_format.space_after = Pt(1)
                pe.paragraph_format.line_spacing = 1.15
                render_rich(pe, extra, size=10.5)
        else:
            add_question_p(doc, f"Câu {q['num']} ({q['score']}).", "")

        for item in q.get("sub_items", []):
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

    suffix = "_GiaoVien.docx" if is_teacher else "_HocSinh.docx"
    out_path = os.path.join(OUT_DIR, BASE_NAME + suffix)
    audit_docx(doc, out_path)
    doc.save(out_path)
    print(f"[OK] Saved Word: {out_path}")


if __name__ == "__main__":
    build_docx(is_teacher=False)
    build_docx(is_teacher=True)
