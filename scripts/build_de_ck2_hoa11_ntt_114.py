# -*- coding: utf-8 -*-
"""
Script tạo bộ đề kiểm tra Cuối Học Kỳ II - Môn Hóa học 11
Trường THPT Nguyễn Trường Tộ - TP Huế (Năm học 2025 - 2026) - Mã đề 114
Xuất đồng thời:
1. 2 file Word (.docx) chuẩn FORM ĐỀ KIỂM TRA (Bản Học sinh & Bản Giáo viên) - KHÔNG DÙNG BẢNG trong nội dung.
2. 2 file LaTeX (.tex) chuẩn ex_test + mhchem + fancyhdr (Bản Học sinh & Bản Giáo viên).
"""

import os
import re
import sys
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_HF_RED,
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
IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_hoa11_ntt_114"
BASE_NAME = "De_Kiem_Tra_CK2_Hoa_11_NguyenTruongTo_Ma114"


def render_rich(p, text, font="Times New Roman", size=10.5, bold=False, italic=False, color=COLOR_BLACK):
    """
    Hỗ trợ cú pháp:
    - *text*: in đậm (giữ màu hiện tại, KHÔNG tự đổi sang đỏ!)
    - !text!: in đậm + màu đỏ (#C62828)
    - _text_: in nghiêng
    - ~text~: chỉ số dưới
    - ^text^: chỉ số trên
    """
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

        # Nếu bên trong *...* hoặc _..._ còn chứa ~sub~ hoặc ^sup^
        if (tok.startswith('*') or tok.startswith('!') or tok.startswith('_')) and ('~' in content or '^' in content):
            render_rich(p, content, font=font, size=size, bold=is_b, italic=is_i, color=c)
        else:
            r = p.add_run(content)
            set_run_style(r, font_name=font, font_size=size, bold=is_b, italic=is_i,
                          subscript=is_sub, superscript=is_sup, color=c)


def build_custom_title_block(doc, is_teacher=False):
    """Khối tiêu đề chuẩn dùng Tab Stop phải ở 18.0 cm, KHÔNG dùng bảng."""
    rows = [
        ("SỞ GD&ĐT THÀNH PHỐ HUẾ", "KIỂM TRA CUỐI HỌC KỲ II – NĂM HỌC 2025 - 2026", 10, True, 10.5, True),
        ("TRƯỜNG THPT NGUYỄN TRƯỜNG TỘ", "MÔN: HÓA HỌC 11", 10, True, 11, True),
        ("ĐỀ CHÍNH THỨC", "Thời gian làm bài: 45 phút (không kể thời gian phát đề)", 10, True, 9.5, False),
        ("(Đề thi có 03 trang)", "MÃ ĐỀ: 114", 9.5, False, 10.5, True),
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
        "_(Cho nguyên tử khối: C = 12, O = 16, H = 1, Ca = 40, Ag = 108, Cu = 64, Na = 23, S = 32, N = 14)._",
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
    """
    opts: list of 4 tuples (label, text)
    ans_idx: 0..3
    layout: 'auto' | '1row' | '2rows' | '4rows'
    """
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
    """Lời giải chi tiết KHÔNG DÙNG BẢNG."""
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
        "prompt": "Cho phản ứng hóa học sau:",
        "extra_center": "CH~3~–CH(OH)–CH~2~–CH~3~   —(H~2~SO~4~ đặc, 170^o^C)→",
        "prompt_after": "Sản phẩm chính theo quy tắc Zaisev trong phản ứng trên là",
        "opts": [("A.", "but-2-yne."), ("B.", "but-1-ene."), ("C.", "but-1-yne."), ("D.", "but-2-ene.")],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "Phản ứng tách nước của alcohol butan-2-ol (CH~3~–CH(OH)–CH~2~–CH~3~) có xúc tác H~2~SO~4~ đặc ở 170^o^C tuân theo quy tắc Zaitsev (Zaisev): nhóm –OH ưu tiên tách cùng nguyên tử H ở nguyên tử carbon bậc cao hơn bên cạnh để tạo thành alkene có nhiều nhóm thế hơn (bền hơn).",
            "PTHH: CH~3~–CH(OH)–CH~2~–CH~3~ —(H~2~SO~4~ đặc, 170^o^C)→ CH~3~–CH=CH–CH~3~ (sản phẩm chính: but-2-ene) + H~2~O.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 2,
        "prompt": "Chất nào sau đây là alcohol bậc II?",
        "opts": [
            ("A.", "propan-1-ol."),
            ("B.", "propan-2-ol."),
            ("C.", "2-methylpropan-2-ol."),
            ("D.", "2-methylpropan-1-ol."),
        ],
        "ans": 1,
        "layout": "2rows",
        "sol": [
            "Bậc của alcohol bằng bậc của nguyên tử carbon liên kết trực tiếp với nhóm –OH:",
            "– propan-1-ol (CH~3~–CH~2~–CH~2~–OH): alcohol bậc I.",
            "– propan-2-ol (CH~3~–CH(OH)–CH~3~): nhóm –OH gắn vào nguyên tử C bậc II → *alcohol bậc II*.",
            "– 2-methylpropan-2-ol ((CH~3~)~3~C–OH): alcohol bậc III.",
            "– 2-methylpropan-1-ol ((CH~3~)~2~CH–CH~2~–OH): alcohol bậc I.",
            "!Chọn B.!",
        ],
    },
    {
        "num": 3,
        "prompt": "Hợp chất nào sau đây *không* phải là phenol?",
        "img_hs": os.path.join(IMG_DIR, "cau3_abcd_hs.png"),
        "img_gv": os.path.join(IMG_DIR, "cau3_abcd_gv.png"),
        "img_w": 15.5,
        "opts": None,
        "ans": 1,
        "sol": [
            "Phenol là những hợp chất hữu cơ trong phân tử có nhóm –OH liên kết *trực tiếp* với nguyên tử carbon của vòng benzene.",
            "– Các chất A (benzene-1,2-diol), C (benzene-1,2,4-triol), D (2,5-dimethylphenol) đều có nhóm –OH gắn trực tiếp vào vòng benzene → đều thuộc loại phenol.",
            "– Chất B (C~6~H~5~–CH~2~OH, benzyl alcohol) có nhóm –OH gắn vào nguyên tử carbon no ở mạch nhánh ngoài vòng benzene → là *alcohol thơm*, *không* phải là phenol.",
            "!Chọn B.!",
        ],
    },
    {
        "num": 4,
        "prompt": "Alkene nào sau đây có đồng phân hình học?",
        "opts": [
            ("A.", "CH~3~–C(CH~3~)=CH–CH~3~."),
            ("B.", "(CH~3~)~2~CH–CH=CH~2~."),
            ("C.", "CH~2~=CH–CH~2~–CH~2~–CH~3~."),
            ("D.", "CH~3~–CH~2~–CH=CH–CH~3~."),
        ],
        "ans": 3,
        "layout": "2rows",
        "sol": [
            "Điều kiện để alkene R~1~R~2~C=CR~3~R~4~ có đồng phân hình học (_cis–trans_) là đồng thời thỏa mãn: R~1~ ≠ R~2~ và R~3~ ≠ R~4~.",
            "– A sai vì nguyên tử C nối đôi bên trái gắn 2 nhóm –CH~3~ giống nhau.",
            "– B và C sai vì nguyên tử C nối đôi đầu mạch gắn 2 nguyên tử H giống nhau (=CH~2~).",
            "– D đúng: CH~3~–CH~2~–CH=CH–CH~3~ (pent-2-ene) có C~2~ gắn (–H ≠ –CH~3~) và C~3~ gắn (–H ≠ –C~2~H~5~) nên có đồng phân hình học _cis_-pent-2-ene và _trans_-pent-2-ene.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 5,
        "prompt": "Phát biểu nào sau đây *không* phù hợp với tính chất vật lí của dẫn xuất halogen?",
        "opts": [
            ("A.", "Nhiệt độ sôi của các dẫn xuất halogen tăng dần theo chiều tăng khối lượng phân tử."),
            ("B.", "Các dẫn xuất halogen có khối lượng phân tử nhỏ thường là chất khí ở điều kiện thường."),
            ("C.", "Dẫn xuất halogen không tan trong nước và các dung môi hữu cơ."),
            ("D.", "Trong điều kiện thường, dẫn xuất halogen tồn tại ở 3 thể rắn, lỏng hoặc khí."),
        ],
        "ans": 2,
        "layout": "4rows",
        "sol": [
            "Dẫn xuất halogen hầu như không tan trong nước (vì không tạo được liên kết hydrogen với nước), nhưng *tan tốt trong các dung môi hữu cơ* như hydrocarbon, ether, alcohol... Do đó phát biểu C sai.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 6,
        "prompt": "Cho các chất: CH~3~CH~2~CHO, CH~3~COCH~3~, CH~3~CH~2~OH, CH~3~CHO, HCHO, CH~3~COCH~2~CH~3~. Có bao nhiêu hợp chất tác dụng được với I~2~/NaOH tạo hợp chất iodoform?",
        "opts": [("A.", "2."), ("B.", "3."), ("C.", "4."), ("D.", "5.")],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Điều kiện để hợp chất hữu cơ tác dụng với I~2~/NaOH tạo kết tủa vàng iodoform (CHI~3~↓) là trong phân tử có nhóm CH~3~–CO– (acetaldehyde, methyl ketone) hoặc nhóm CH~3~–CH(OH)– (ethanol, alcohol bậc II có nhóm CH~3~–CH(OH)–):",
            "– Các chất phản ứng tạo CHI~3~ gồm 4 chất: *CH~3~COCH~3~*, *CH~3~CH~2~OH*, *CH~3~CHO*, *CH~3~COCH~2~CH~3~*.",
            "– Phương trình minh họa với ethanol: CH~3~CH~2~OH + 4I~2~ + 6NaOH → CHI~3~↓ + HCOONa + 5NaI + 5H~2~O.",
            "– Hai chất CH~3~CH~2~CHO và HCHO không có nhóm CH~3~–CO– nên không tạo iodoform.",
            "_Lưu ý sư phạm:_ Nếu chỉ xét thu hẹp theo phạm vi hợp chất carbonyl có nhóm CH~3~–CO– trong SGK Hóa 11 đại trà (bỏ qua ethanol) thì có 3 chất (phương án B); tuy nhiên về mặt bản chất hóa học chính xác, ethanol (CH~3~CH~2~OH) phản ứng rất rõ với I~2~/NaOH tạo CHI~3~ nên đáp án đúng khoa học là 4 chất.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 7,
        "prompt": "Cho các alcohol: C~2~H~5~OH, HOCH~2~–CH~2~OH, HOCH~2~–CH~2~–CH~2~OH, CH~3~–CH(OH)–CH~2~OH, CH~2~OH–CHOH–CH~2~OH, CH~3~OH. Số alcohol phản ứng được với Cu(OH)~2~ ở nhiệt độ thường là",
        "opts": [("A.", "5."), ("B.", "3."), ("C.", "2."), ("D.", "4.")],
        "ans": 1,
        "layout": "1row",
        "sol": [
            "Các polyalcohol có ít nhất 2 nhóm –OH gắn vào 2 nguyên tử carbon liền kề nhau phản ứng được với Cu(OH)~2~ ở nhiệt độ thường tạo dung dịch phức chất màu xanh lam đậm.",
            "– Các chất thỏa mãn (3 chất): *HOCH~2~–CH~2~OH* (ethylene glycol), *CH~3~–CH(OH)–CH~2~OH* (propane-1,2-diol), *CH~2~OH–CHOH–CH~2~OH* (glycerol).",
            "– Các chất không phản ứng: C~2~H~5~OH, CH~3~OH (đơn chức); HOCH~2~–CH~2~–CH~2~OH (2 nhóm –OH ở vị trí 1,3 không liền kề).",
            "!Chọn B.!",
        ],
    },
    {
        "num": 8,
        "prompt": "Alkyne là những hydrocarbon có đặc điểm",
        "opts": [
            ("A.", "không no, mạch hở, có một liên kết ba C≡C."),
            ("B.", "không no, mạch vòng, có một liên kết ba C≡C."),
            ("C.", "không no, mạch hở, có một liên kết đôi C=C."),
            ("D.", "no, mạch hở, chỉ chứa liên kết đơn."),
        ],
        "ans": 0,
        "layout": "4rows",
        "sol": [
            "Alkyne là những hydrocarbon không no, mạch hở, phân tử có chứa một liên kết ba C≡C, công thức chung C~n~H~2n−2~ (n ≥ 2).",
            "!Chọn A.!",
        ],
    },
    {
        "num": 9,
        "prompt": "Trong những cặp chất sau đây, cặp chất nào thuộc loại hợp chất carbonyl?",
        "opts": [
            ("A.", "CH~3~OH, C~2~H~5~OH."),
            ("B.", "C~6~H~5~OH, C~6~H~5~CH~2~OH."),
            ("C.", "CH~3~CHO, CH~3~COCH~3~."),
            ("D.", "CH~3~CHO, CH~3~OCH~3~."),
        ],
        "ans": 2,
        "layout": "2rows",
        "sol": [
            "Hợp chất carbonyl là các hợp chất hữu cơ trong phân tử chứa nhóm chức carbonyl (>C=O), gồm aldehyde (R–CHO) và ketone (R–CO–R').",
            "– Cặp chất CH~3~CHO (aldehyde) và CH~3~COCH~3~ (ketone) đều thuộc loại hợp chất carbonyl.",
            "– Loại A (đều là alcohol), B (phenol và alcohol thơm), D (CH~3~OCH~3~ là ether).",
            "!Chọn C.!",
        ],
    },
    {
        "num": 10,
        "prompt": "Hợp chất thuộc loại dẫn xuất halogen của hydrocarbon là",
        "opts": [("A.", "CH~2~BrCl."), ("B.", "C~3~H~3~N."), ("C.", "HIO~4~."), ("D.", "C~6~H~6~O.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Khi thay thế một hay nhiều nguyên tử hydrogen trong phân tử hydrocarbon bằng nguyên tử halogen (F, Cl, Br, I) ta thu được dẫn xuất halogen của hydrocarbon.",
            "– CH~2~BrCl (bromochloromethane) là dẫn xuất halogen của CH~4~.",
            "– C~3~H~3~N (chứa N), HIO~4~ (acid vô cơ), C~6~H~6~O (chứa O) đều không phải dẫn xuất halogen của hydrocarbon.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 11,
        "prompt": "Hợp chất carbonyl nào sau đây ở trạng thái khí trong điều kiện thường?",
        "opts": [("A.", "Butanal."), ("B.", "Acetone."), ("C.", "Methanal."), ("D.", "Propanal.")],
        "ans": 2,
        "layout": "1row",
        "sol": [
            "Ở điều kiện thường, formaldehyde (methanal, HCHO, t~s~ = −19^o^C) là chất khí (ethanal t~s~ = 20,2^o^C là chất khí/lỏng rất dễ bay hơi), còn các aldehyde và ketone có phân tử khối lớn hơn như propanal (49^o^C), acetone (56^o^C), butanal (75^o^C) đều là chất lỏng.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 12,
        "prompt": "Alcohol no, đơn chức, mạch hở có công thức tổng quát là",
        "opts": [
            ("A.", "C~n~H~2n~O~2~ (n ≥ 2)."),
            ("B.", "C~n~H~2n−1~OH (n ≥ 2)."),
            ("C.", "C~n~H~2n~O (n ≥ 1)."),
            ("D.", "C~n~H~2n+1~OH (n ≥ 1)."),
        ],
        "ans": 3,
        "layout": "2rows",
        "sol": [
            "Alcohol no, đơn chức, mạch hở có 1 nhóm –OH gắn vào gốc alkyl no C~n~H~2n+1~– nên công thức tổng quát là C~n~H~2n+1~OH (hay C~n~H~2n+2~O) với n ≥ 1.",
            "!Chọn D.!",
        ],
    },
    {
        "num": 13,
        "prompt": "Phát biểu nào sau đây là *không* đúng?",
        "opts": [
            ("A.", "Các chất trong phân tử có vòng benzene được gọi là hydrocarbon thơm."),
            ("B.", "Hydrocarbon thơm là những hydrocarbon trong phân tử có vòng benzene."),
            ("C.", "Những hydrocarbon trong phân tử có vòng benzene được gọi là hydrocarbon thơm."),
            ("D.", "Dãy đồng đẳng của benzene có công thức tổng quát C~n~H~2n−6~ (n ≥ 6)."),
        ],
        "ans": 0,
        "layout": "4rows",
        "sol": [
            "Phát biểu A *không* đúng vì nhiều hợp chất chứa vòng benzene nhưng có thêm các nguyên tố khác ngoài C và H (như phenol C~6~H~5~OH, chlorobenzene C~6~H~5~Cl, aniline C~6~H~5~NH~2~...) không phải là hydrocarbon, do đó không được gọi là hydrocarbon thơm.",
            "!Chọn A.!",
        ],
    },
    {
        "num": 14,
        "prompt": "Cho các chất có công thức sau:",
        "img_common": os.path.join(IMG_DIR, "cau14_1234.png"),
        "img_w": 13.5,
        "prompt_after": "Trong các chất trên, những chất là sản phẩm chính khi cho toluene tác dụng với chlorine trong điều kiện đun nóng và có mặt FeCl~3~ là",
        "opts": [("A.", "(1) và (4)."), ("B.", "(1) và (2)."), ("C.", "(3)."), ("D.", "(2) và (4).")],
        "ans": 3,
        "layout": "1row",
        "sol": [
            "Khi cho toluene (C~6~H~5~–CH~3~) tác dụng với Cl~2~ đun nóng có xúc tác FeCl~3~, phản ứng thế xảy ra trên *vòng benzene*.",
            "Nhóm thế –CH~3~ là nhóm đẩy electron, định hướng nhóm thế mới vào vị trí _ortho_ và _para_, tạo hỗn hợp 2 sản phẩm chính là _p_-chlorotoluene (2) và _o_-chlorotoluene (4).",
            "(Nếu chiếu sáng không có xúc tác FeCl~3~ mới thế vào nhánh –CH~3~ tạo benzyl chloride (3)).",
            "!Chọn D.!",
        ],
    },
    {
        "num": 15,
        "prompt": "Phát biểu nào sau đây *không* đúng khi nói về phenol?",
        "opts": [
            ("A.", "Phenol có tính acid mạnh hơn ethanol."),
            ("B.", "Phenol gây bỏng khi tiếp xúc với da, gây ngộ độc qua đường miệng."),
            ("C.", "Phenol không tan trong nước nhưng tan trong ethanol."),
            ("D.", "Phenol là chất rắn không màu hoặc màu hồng nhạt."),
        ],
        "ans": 2,
        "layout": "4rows",
        "sol": [
            "Phát biểu C *không* đúng vì phenol *ít tan trong nước lạnh* và *tan vô hạn trong nước nóng* (trên 66^o^C), chứ không phải \"không tan trong nước\".",
            "Các phát biểu A, B, D đều đúng theo tính chất vật lí và hóa học của phenol.",
            "!Chọn C.!",
        ],
    },
    {
        "num": 16,
        "prompt": "Trong số các phát biểu sau về phenol (C~6~H~5~OH):",
        "sub_items": [
            "(a) Phenol tan ít trong nước nhưng tan nhiều trong dung dịch HCl.",
            "(b) Phenol có tính acid, làm quỳ tím hoá đỏ.",
            "(c) Phenol dùng để sản xuất keo dán, chất diệt nấm mốc.",
            "(d) Phenol tham gia phản ứng thế bromine và thế nitro dễ hơn benzene.",
        ],
        "prompt_after": "Số phát biểu đúng là",
        "opts": [("A.", "2."), ("B.", "3."), ("C.", "4."), ("D.", "1.")],
        "ans": 0,
        "layout": "1row",
        "sol": [
            "Phân tích từng phát biểu:",
            "– (a) *Sai:* Phenol có tính acid yếu nên không phản ứng với HCl; phenol tan nhiều trong dung dịch kiềm (NaOH) do tạo muối C~6~H~5~ONa tan.",
            "– (b) *Sai:* Tính acid của phenol rất yếu (yếu hơn H~2~CO~3~) nên *không* làm đổi màu giấy quỳ tím.",
            "– (c) *Đúng:* Phenol được dùng sản xuất nhựa phenol-formaldehyde (keo dán gỗ), phẩm nhuộm, chất diệt cỏ, chất diệt nấm mốc, dược phẩm...",
            "– (d) *Đúng:* Do ảnh hưởng của nhóm –OH đẩy electron làm tăng mật độ electron ở các vị trí _ortho_, _para_ của vòng benzene nên phenol thế bromine và thế nitro dễ hơn benzene nhiều lần.",
            "⇒ Có 2 phát biểu đúng là (c) và (d).",
            "!Chọn A.!",
        ],
    },
]

P2_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Carveol được chiết xuất từ lá ngải cứu tự nhiên có cấu trúc như sau:",
        "img_common": os.path.join(IMG_DIR, "p2_cau1_carveol.png"),
        "img_w": 4.8,
        "stmts": [
            ("a)", "Carveol là một alcohol thơm.", "Sai"),
            ("b)", "1 mol carveol phản ứng vừa đủ với 2 mol sodium.", "Sai"),
            ("c)", "Công thức phân tử của carveol là C~10~H~16~O.", "Đúng"),
            ("d)", "Carveol làm mất màu nước bromine.", "Đúng"),
        ],
        "sol": [
            "– *a) Sai:* Vòng 6 cạnh trong phân tử carveol là vòng cyclohexene (chỉ có 1 liên kết đôi C=C), *không* phải vòng thơm benzene. Vì vậy carveol là alcohol không no, có vòng, không phải alcohol thơm.",
            "– *b) Sai:* Trong phân tử carveol chỉ có *1 nhóm –OH* (alcohol đơn chức) nên 1 mol carveol chỉ phản ứng vừa đủ với *1 mol Na* (giải phóng 0,5 mol H~2~).",
            "– *c) Đúng:* Phân tử carveol có 10 nguyên tử C (6 C vòng + 1 C nhánh methyl + 3 C nhánh isopropenyl), 1 nguyên tử O, độ bất bão hòa k = 1 (vòng) + 2 (liên kết đôi C=C) = 3 ⇒ số nguyên tử H = 2×10 + 2 − 2×3 = 16. Vậy CTPT là *C~10~H~16~O*.",
            "– *d) Đúng:* Phân tử carveol có 2 liên kết đôi C=C (1 trong vòng, 1 ở mạch nhánh) nên tham gia phản ứng cộng với Br~2~, làm mất màu nước bromine.",
        ],
    },
    {
        "num": 2,
        "prompt": "Cho các phát biểu về hợp chất carbonyl:",
        "stmts": [
            ("a)", "Ketone có phản ứng tạo iodoform còn aldehyde thì không.", "Sai"),
            ("b)", "Aldehyde và ketone đều bị oxi hóa bởi LiAlH~4~.", "Sai"),
            ("c)", "Aldehyde và ketone đều có phản ứng cộng với HCN.", "Đúng"),
            ("d)", "Aldehyde và ketone đều làm mất màu nước bromine.", "Sai"),
        ],
        "sol": [
            "– *a) Sai:* Không phải mọi ketone đều tạo iodoform (chỉ methyl ketone có nhóm CH~3~–CO– mới phản ứng), đồng thời aldehyde *CH~3~CHO* (acetaldehyde) cũng có nhóm CH~3~–CO– nên *có* phản ứng tạo iodoform.",
            "– *b) Sai:* LiAlH~4~ (và NaBH~4~) là chất *khử* mạnh, nên aldehyde và ketone bị *khử* (không phải bị oxi hóa) bởi LiAlH~4~ tạo thành alcohol tương ứng.",
            "– *c) Đúng:* Cả aldehyde và ketone đều chứa nhóm carbonyl (>C=O) nên đều tham gia phản ứng cộng HCN tạo sản phẩm cyanohydrin.",
            "– *d) Sai:* Chỉ aldehyde (có nhóm –CHO) bị oxi hóa làm mất màu nước bromine (RCHO + Br~2~ + H~2~O → RCOOH + 2HBr); ketone no đơn chức không làm mất màu nước bromine ở điều kiện thường.",
        ],
    },
]

P3_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Cho các chất: CH~3~CHO, C~2~H~6~, C~2~H~5~OH và các giá trị nhiệt độ sôi (không theo thứ tự) là −88^o^C; 78,3^o^C; 20,2^o^C. Nhiệt độ sôi của ethanol (C~2~H~5~OH) có giá trị là bao nhiêu?",
        "ans": "78,3",
        "sol": [
            "– Ethanol (C~2~H~5~OH, M = 46) có nhóm –OH tạo được liên kết hydrogen liên phân tử bền vững nên có nhiệt độ sôi cao nhất: *78,3^o^C*.",
            "– Acetaldehyde (CH~3~CHO, M = 44) phân cực nhưng không tạo được liên kết hydrogen giữa các phân tử nên nhiệt độ sôi trung bình: 20,2^o^C.",
            "– Ethane (C~2~H~6~, M = 30) là phân tử không phân cực, khối lượng phân tử nhỏ nhất nên nhiệt độ sôi thấp nhất: −88^o^C.",
            "!Đáp án: 78,3!",
        ],
    },
    {
        "num": 2,
        "prompt": "Nghiên cứu phản ứng của acetaldehyde với Cu(OH)~2~/OH^-^ trong phòng thí nghiệm tiến hành theo các bước sau:",
        "sub_items": [
            "_Bước 1:_ Cho vào ống nghiệm khoảng 2 đến 3 giọt dung dịch CuSO~4~ 5%.",
            "_Bước 2:_ Thêm tiếp 5 mL dung dịch NaOH loãng 10% vào và lắc đều cho đến khi lượng kết tủa không tăng thêm.",
            "_Bước 3:_ Cho khoảng 3 mL dung dịch acetaldehyde 10% lắc đều, sau đó đun nóng hỗn hợp.",
            "(1) Sau bước 2, trong ống nghiệm thu được kết tủa màu xanh.",
            "(2) Sau bước 3, trong ống nghiệm có kết tủa màu vàng.",
            "(3) Phản ứng xảy ra trong ống nghiệm ở bước 3, chứng tỏ acetaldehyde có nhóm chức –CHO.",
            "(4) Phản ứng xảy ra trong ống nghiệm ở bước 3, chứng tỏ acetaldehyde có tính oxi hóa.",
            "(5) Nếu thay acetaldehyde bằng glycerol thì hiện tượng xảy ra tương tự.",
            "(6) Nếu thay acetaldehyde bằng acetone thì không có hiện tượng xảy ra.",
        ],
        "prompt_after": "Hãy liệt kê theo thứ tự tăng dần các phát biểu đúng? _(ví dụ 123, 234,...)_",
        "ans": "136",
        "sol": [
            "– (1) *Đúng:* CuSO~4~ + 2NaOH → Cu(OH)~2~↓ (màu xanh lam) + Na~2~SO~4~.",
            "– (2) *Sai:* Khi đun nóng, acetaldehyde khử Cu(OH)~2~ tạo kết tủa *đỏ gạch* Cu~2~O (không phải màu vàng): CH~3~CHO + 2Cu(OH)~2~ + NaOH —(t^o^)→ CH~3~COONa + Cu~2~O↓ (đỏ gạch) + 3H~2~O.",
            "– (3) *Đúng:* Phản ứng tạo kết tủa đỏ gạch Cu~2~O với Cu(OH)~2~/OH^-^ khi đun nóng là phản ứng đặc trưng của nhóm chức aldehyde –CHO.",
            "– (4) *Sai:* Trong phản ứng này, số oxi hóa của nguyên tử C nhóm –CHO tăng từ +1 lên +3 (trong CH~3~COONa) nên acetaldehyde thể hiện *tính khử* (Cu(OH)~2~ là chất oxi hóa).",
            "– (5) *Sai:* Thay bằng glycerol sẽ hòa tan Cu(OH)~2~ ngay ở nhiệt độ thường tạo *dung dịch phức màu xanh lam thẫm*, không tạo kết tủa đỏ gạch Cu~2~O.",
            "– (6) *Đúng:* Acetone là ketone, không phản ứng với Cu(OH)~2~/OH^-^ nên không có hiện tượng xảy ra.",
            "⇒ Các phát biểu đúng theo thứ tự tăng dần là (1), (3), (6).",
            "!Đáp án: 136!",
        ],
    },
    {
        "num": 3,
        "prompt": "Một trong những ứng dụng quan trọng của acetylene là để hàn, cắt kim loại. Muốn điều chế 37,185 lít khí acetylene (đkc) để hàn cắt kim loại, cần m gam đất đèn (chứa 80% CaC~2~). Giả sử các phản ứng xảy ra hoàn toàn. Tính giá trị của m? _(Làm tròn kết quả cuối cùng đến hàng đơn vị)_",
        "ans": "120",
        "sol": [
            "– Số mol khí acetylene (đkc, V~m~ = 24,79 L/mol): n(C~2~H~2~) = 37,185 / 24,79 = 1,5 (mol).",
            "– PTHH: CaC~2~ + 2H~2~O → Ca(OH)~2~ + C~2~H~2~↑",
            "– Theo PTHH: n(CaC~2~) = n(C~2~H~2~) = 1,5 (mol).",
            "– Khối lượng CaC~2~ nguyên chất: m(CaC~2~) = 1,5 × (40 + 24) = 1,5 × 64 = 96 (gam).",
            "– Vì đất đèn chứa 80% CaC~2~ nên khối lượng đất đèn cần dùng: m = 96 × 100 / 80 = *120* (gam).",
            "!Đáp án: 120!",
        ],
    },
    {
        "num": 4,
        "prompt": "Cho hỗn hợp X gồm 0,01 mol ethanol và 0,03 mol phenol phản ứng vừa đủ với V mL dung dịch NaOH 0,2M. Tìm giá trị của V? _(Làm tròn kết quả cuối cùng đến hàng đơn vị)_",
        "ans": "150",
        "sol": [
            "– Trong hỗn hợp X, chỉ có phenol phản ứng được với dung dịch NaOH (ethanol không phản ứng với NaOH).",
            "– PTHH: C~6~H~5~OH + NaOH → C~6~H~5~ONa + H~2~O",
            "– Theo PTHH: n(NaOH) = n(C~6~H~5~OH) = 0,03 (mol).",
            "– Thể tích dung dịch NaOH 0,2M cần dùng: V = 0,03 / 0,2 = 0,15 (L) = *150* (mL).",
            "!Đáp án: 150!",
        ],
    },
]

ESSAY_QUESTIONS = [
    {
        "num": 1,
        "score": "1,0 điểm",
        "prompt": "C~3~H~7~Cl là các dẫn xuất halogen được ứng dụng rộng rãi làm chất trung gian trong tổng hợp hữu cơ, đặc biệt để sản xuất dược phẩm, hóa chất nông nghiệp và là dung môi trong phòng thí nghiệm. Viết công thức cấu tạo của các chất có công thức phân tử C~3~H~7~Cl và gọi tên chúng theo danh pháp thay thế.",
        "lines": 4,
        "sol": [
            "Hợp chất có công thức phân tử C~3~H~7~Cl có 2 đồng phân cấu tạo:",
            "1. CH~3~–CH~2~–CH~2~–Cl : *1-chloropropane*",
            "2. CH~3~–CH(Cl)–CH~3~ : *2-chloropropane*",
        ],
    },
    {
        "num": 2,
        "score": "1,0 điểm",
        "prompt": "Nêu hiện tượng và viết phương trình hóa học của phản ứng xảy ra trong mỗi thí nghiệm sau:",
        "sub_items": [
            "a) Nhỏ dung dịch acetaldehyde (CH~3~CHO) vào ống nghiệm chứa nước bromine.",
            "b) Cho dung dịch acetaldehyde (CH~3~CHO) vào ống nghiệm chứa dung dịch [Ag(NH~3~)~2~]OH, đun nóng.",
        ],
        "lines": 6,
        "sol": [
            "*a) Acetaldehyde tác dụng với nước bromine:*",
            "– *Hiện tượng:* Nước bromine (màu vàng nâu/da cam) bị *mất màu* (nhạt màu dần đến không màu).",
            "– *PTHH:* CH~3~CHO + Br~2~ + H~2~O → CH~3~COOH + 2HBr",
            "*b) Acetaldehyde tác dụng với thuốc thử Tollens ([Ag(NH~3~)~2~]OH), đun nóng:*",
            "– *Hiện tượng:* Có lớp kim loại *bạc (Ag) sáng bóng* bám lên thành ống nghiệm (phản ứng tráng bạc).",
            "– *PTHH:* CH~3~CHO + 2[Ag(NH~3~)~2~]OH —(t^o^)→ CH~3~COONH~4~ + 2Ag↓ + 3NH~3~ + H~2~O",
        ],
    },
    {
        "num": 3,
        "score": "1,0 điểm",
        "prompt": "Từ 1 tấn tinh bột ngô có thể sản xuất được bao nhiêu lít xăng E5 (chứa 5% ethanol về thể tích), biết tinh bột ngô chứa 75% tinh bột, hiệu suất chung của cả quá trình điều chế ethanol là 70%, khối lượng riêng của ethanol là 0,789 g/mL.",
        "lines": 6,
        "sol": [
            "– Đổi đơn vị: 1 tấn = 1 000 kg; D(C~2~H~5~OH) = 0,789 g/mL = 0,789 kg/L.",
            "– Khối lượng tinh bột nguyên chất có trong 1 tấn tinh bột ngô:",
            "  m(tinh bột) = 1 000 × 75% = 750 (kg).",
            "– Sơ đồ phản ứng điều chế ethanol từ tinh bột:",
            "  (C~6~H~10~O~5~)~n~ + nH~2~O —(enzyme)→ nC~6~H~12~O~6~ —(enzyme)→ 2nC~2~H~5~OH + 2nCO~2~↑",
            "  Cứ 162 kg tinh bột tạo tối đa 2 × 46 = 92 kg ethanol.",
            "– Với hiệu suất chung H = 70%, khối lượng ethanol thực tế thu được là:",
            "  m(C~2~H~5~OH) = (750 × 92 / 162) × 70% = 298,148 (kg).",
            "– Thể tích ethanol nguyên chất thu được:",
            "  V(C~2~H~5~OH) = m / D = 298,148 / 0,789 ≈ 377,881 (lít).",
            "– Vì xăng E5 chứa 5% ethanol về thể tích, thể tích xăng E5 sản xuất được là:",
            "  V(xăng E5) = 377,881 / 5% = 377,881 × 20 ≈ *7 557,62 lít* (làm tròn hàng đơn vị: *7 558 lít*).",
        ],
    },
]


def build_docx(is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_custom_title_block(doc, is_teacher=is_teacher)

    # Nếu là Bản Giáo viên: thêm Tóm tắt Đáp án nhanh KHÔNG DÙNG BẢNG
    if is_teacher:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.space_before = Pt(2)
        p_t.paragraph_format.space_after = Pt(2)
        r_t = p_t.add_run("TÓM TẮT ĐÁP ÁN NHANH (MÃ ĐỀ 114)")
        set_run_style(r_t, font_size=11, bold=True, color=COLOR_CORRECT)

        # Phần I - 2 dòng Tab stops
        p_k1 = doc.add_paragraph()
        p_k1.paragraph_format.space_before = Pt(1)
        p_k1.paragraph_format.space_after = Pt(1)
        p_k1.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k1,
            "*Phần I (0,25 đ/câu):*  1.!D!  2.!B!  3.!B!  4.!D!  5.!C!  6.!C!*  7.!B!  8.!A!  9.!C!  10.!A!  11.!C!  12.!D!  13.!A!  14.!D!  15.!C!  16.!A!",
            size=10,
        )
        p_k1n = doc.add_paragraph()
        p_k1n.paragraph_format.space_before = Pt(0)
        p_k1n.paragraph_format.space_after = Pt(1)
        p_k1n.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k1n,
            "_(Lưu ý Câu 6: Về khoa học hóa học chuẩn là !C (4 chất)! gồm cả ethanol; nếu giới hạn chỉ xét hợp chất carbonyl trong SGK Hóa 11 thì là B (3 chất))._",
            size=9.5,
        )
        p_k2 = doc.add_paragraph()
        p_k2.paragraph_format.space_before = Pt(1)
        p_k2.paragraph_format.space_after = Pt(1)
        p_k2.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k2,
            "*Phần II (2,0 điểm):*  Câu 1: a)!S! – b)!S! – c)!Đ! – d)!Đ!   |   Câu 2: a)!S! – b)!S! – c)!Đ! – d)!S!",
            size=10,
        )
        p_k3 = doc.add_paragraph()
        p_k3.paragraph_format.space_before = Pt(1)
        p_k3.paragraph_format.space_after = Pt(3)
        p_k3.paragraph_format.left_indent = Cm(0.3)
        render_rich(
            p_k3,
            "*Phần III (1,0 điểm):*  Câu 1: !78,3!   |   Câu 2: !136!   |   Câu 3: !120!   |   Câu 4: !150!",
            size=10,
        )
        p_sep = doc.add_paragraph()
        p_sep.paragraph_format.space_before = Pt(0)
        p_sep.paragraph_format.space_after = Pt(4)
        add_p_border_bottom(p_sep, color=COLOR_HF_GREEN_HEX, sz="4")

    # A. TRẮC NGHIỆM KHÁCH QUAN
    p_a = doc.add_paragraph()
    p_a.paragraph_format.space_before = Pt(4)
    p_a.paragraph_format.space_after = Pt(2)
    ra = p_a.add_run("A. TRẮC NGHIỆM KHÁCH QUAN (7,0 điểm)")
    set_run_style(ra, font_size=12, bold=True, color=COLOR_PRIMARY)

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (4,0 điểm).",
        "Học sinh trả lời từ câu 1 đến câu 16. Mỗi câu hỏi Học sinh chỉ chọn một phương án.",
    )

    for q in P1_QUESTIONS:
        add_question_p(doc, f"Câu {q['num']}.", q["prompt"])
        if q.get("extra_center"):
            pe = doc.add_paragraph()
            pe.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pe.paragraph_format.space_before = Pt(1)
            pe.paragraph_format.space_after = Pt(2)
            render_rich(pe, q["extra_center"], size=10.5)
        if q.get("img_hs"):
            img_path = q["img_gv"] if is_teacher else q["img_hs"]
            add_center_image(doc, img_path, q["img_w"])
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
        "Học sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, học sinh chọn đúng hoặc sai.",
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
        "PHẦN III. Câu hỏi trắc nghiệm yêu cầu trả lời ngắn (1,0 điểm).",
        "Học sinh trả lời từ câu 1 đến câu 4.",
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

    # B. TỰ LUẬN
    p_b = doc.add_paragraph()
    p_b.paragraph_format.space_before = Pt(8)
    p_b.paragraph_format.space_after = Pt(3)
    rb = p_b.add_run("B. TỰ LUẬN (3,0 điểm)")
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

    # Dòng HẾT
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
