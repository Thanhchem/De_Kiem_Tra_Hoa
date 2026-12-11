# -*- coding: utf-8 -*-
"""
Sinh trọn bộ 5 Đề Kiểm tra Cuối Học kì I - Hóa học 12 (Năm học 2025-2026) tại Huế:
1. THPT Nguyễn Huệ (Mã đề 0002)
2. THPT Chuyên Quốc Học (Mã đề 1207)
3. THPT Hai Bà Trưng (Mã đề 132)
4. THPT Nguyễn Trường Tộ (Mã đề 101)
5. THPT Gia Hội (Mã đề 485)

Xuất 2 bản Word (.docx) chuẩn FORM ĐỀ KIỂM TRA cho mỗi đề:
- De_Kiem_Tra_CK1_Hoa_12_<Truong>_Ma<Ma>_HocSinh.docx
- De_Kiem_Tra_CK1_Hoa_12_<Truong>_Ma<Ma>_GiaoVien.docx
"""

import os
import sys
import re
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
import form_de_kiem_tra as fdk

OUT_DIR = r'c:\Antigravity_Thanh\San_Pham'
IMG_DIR = os.path.join(OUT_DIR, 'images_ck1_hoa12_5de')

COLOR_BLACK = RGBColor(0, 0, 0)


SUP_UNICODE = str.maketrans('0123456789+-o', '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ᵒ')

def _fix_nested_sub(text):
    """Inside ~...~ convert inner ^...^ to Unicode superscripts so Word renders clean sub+charge."""
    def repl(m):
        inner = m.group(1)
        inner = re.sub(r'\^([^\^]+)\^', lambda sm: sm.group(1).translate(SUP_UNICODE), inner)
        return '~' + inner + '~'
    return re.sub(r'~([^~]+)~', repl, text)

def render_rich_black(p, text, base_size=10.5, base_bold=False, base_italic=False, base_sub=False, base_sup=False, base_color=None):
    """Recursively render markdown (~sub~, ^sup^, *bold*, _italic_) keeping bold in base_color."""
    text = _fix_nested_sub(text) if not (base_sub or base_sup) else text
    tokens = re.split(r'(\*[^\*]+\*|_[^_]+_|~[^~]+~|\^[^\^]+\^)', text)
    for token in tokens:
        if not token:
            continue
        if token.startswith('*') and token.endswith('*') and len(token) > 2:
            render_rich_black(p, token[1:-1], base_size=base_size, base_bold=True, base_italic=base_italic, base_sub=base_sub, base_sup=base_sup, base_color=base_color)
        elif token.startswith('_') and token.endswith('_') and len(token) > 2:
            render_rich_black(p, token[1:-1], base_size=base_size, base_bold=base_bold, base_italic=True, base_sub=base_sub, base_sup=base_sup, base_color=base_color)
        elif token.startswith('~') and token.endswith('~') and len(token) > 2:
            render_rich_black(p, token[1:-1], base_size=base_size, base_bold=base_bold, base_italic=base_italic, base_sub=True, base_sup=base_sup, base_color=base_color)
        elif token.startswith('^') and token.endswith('^') and len(token) > 2:
            render_rich_black(p, token[1:-1], base_size=base_size, base_bold=base_bold, base_italic=base_italic, base_sub=base_sub, base_sup=True, base_color=base_color)
        else:
            run = p.add_run(token)
            fdk.set_run_style(
                run, font_name="Times New Roman", font_size=base_size,
                bold=base_bold, italic=base_italic, subscript=base_sub, superscript=base_sup,
                color=base_color
            )


def add_question_prompt_clean(doc, text, base_size=10.5):
    lines = text.strip().split('\n')
    for idx, line in enumerate(lines):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3 if idx == 0 else 1)
        p.paragraph_format.space_after = Pt(1.5)
        if idx == 0:
            m = re.match(r'^(Câu\s+\d+\.(?:\s*\([^)]+\))?)\s*(.*)$', line.strip(), re.DOTALL)
            if m:
                r_lbl = p.add_run(m.group(1) + ' ')
                fdk.set_run_style(r_lbl, font_size=base_size, bold=True)
                render_rich_black(p, m.group(2), base_size=base_size)
                continue
        render_rich_black(p, line.strip(), base_size=base_size)


def add_centered_image(doc, img_name, width_cm=8.0):
    img_path = os.path.join(IMG_DIR, img_name)
    if not os.path.exists(img_path):
        raise FileNotFoundError(f'Missing image: {img_path}')
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run()
    run.add_picture(img_path, width=Cm(width_cm))


def add_stimulus_table(doc, rows):
    """Add compact bordered data table strictly for question stimulus data (e.g. E° values)."""
    ncols = len(rows[0])
    tbl = doc.add_table(rows=len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)
    for ri, row_data in enumerate(rows):
        for ci, cell_txt in enumerate(row_data):
            cell = tbl.cell(ri, ci)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            render_rich_black(p, cell_txt, base_size=10, base_bold=(ri == 0 or ci == 0))


def add_solution_clean(doc, solution_text, highlight_answer=None):
    p_head = doc.add_paragraph()
    p_head.paragraph_format.left_indent = Cm(0.4)
    p_head.paragraph_format.space_before = Pt(2.5)
    p_head.paragraph_format.space_after = Pt(1)
    r = p_head.add_run('► Lời giải chi tiết:')
    fdk.set_run_style(r, font_size=10.5, bold=True, color=fdk.COLOR_SOLUTION)

    if highlight_answer:
        p_ans = doc.add_paragraph()
        p_ans.paragraph_format.left_indent = Cm(0.8)
        p_ans.paragraph_format.space_before = Pt(1)
        p_ans.paragraph_format.space_after = Pt(1)
        render_rich_black(p_ans, highlight_answer, base_size=10, base_bold=True, base_color=fdk.COLOR_CORRECT)

    for line in solution_text.strip().split('\n'):
        if not line.strip():
            continue
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        render_rich_black(p, line.strip(), base_size=10)


def build_exam_docx(exam, is_teacher=False):
    doc = docx.Document()
    fdk.setup_header_footer(doc)

    fdk.build_title_block(
        doc,
        school_line=exam['school'],
        exam_title=exam['exam_title'],
        subject_line='MÔN: HÓA HỌC - LỚP 12',
        num_pages=exam.get('num_pages', '04'),
        duration=exam['duration'],
        exam_code=exam['code'],
        atomic_masses=exam['atomic_masses'],
        is_teacher=is_teacher,
    )

    # PHẦN I
    n1 = len(exam['part1'])
    fdk.add_section_header(
        doc,
        exam.get('p1_title', 'PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.'),
        f'Thí sinh trả lời từ câu 1 đến câu {n1}. Mỗi câu hỏi thí sinh chỉ chọn một phương án.'
    )
    for idx, q in enumerate(exam['part1'], 1):
        add_question_prompt_clean(doc, f"Câu {idx}. {q['q']}")
        if q.get('table'):
            add_stimulus_table(doc, q['table'])
        if q.get('img'):
            add_centered_image(doc, q['img'], width_cm=q.get('img_w', 8.0))
        if q.get('q_after'):
            p_a = doc.add_paragraph()
            p_a.paragraph_format.space_before = Pt(1)
            p_a.paragraph_format.space_after = Pt(1.5)
            render_rich_black(p_a, q['q_after'], base_size=10.5)

        ans_idx = ['A', 'B', 'C', 'D'].index(q['ans'])
        opts_fmt = []
        for oi, opt_txt in enumerate(q['opts']):
            lbl = ['A', 'B', 'C', 'D'][oi]
            s = f'{lbl}. {opt_txt}'
            if oi == ans_idx:
                s = f'*{s}*'
            opts_fmt.append(s)
        fdk.render_options_no_table(doc, opts_fmt, is_teacher=is_teacher)
        if is_teacher:
            add_solution_clean(doc, q['sol'], highlight_answer=f"Đáp án đúng: {q['ans']}.")

    # PHẦN II
    n2 = len(exam['part2'])
    fdk.add_section_header(
        doc,
        exam.get('p2_title', 'PHẦN II. Câu trắc nghiệm đúng sai.'),
        f'Thí sinh trả lời từ câu 1 đến câu {n2}. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.'
    )
    for idx, q in enumerate(exam['part2'], 1):
        add_question_prompt_clean(doc, f"Câu {idx}. {q['q']}")
        if q.get('table'):
            add_stimulus_table(doc, q['table'])
        if q.get('img'):
            add_centered_image(doc, q['img'], width_cm=q.get('img_w', 9.0))
        for sk in ('a', 'b', 'c', 'd'):
            st_txt, st_val = q['stmts'][sk]
            p_st = doc.add_paragraph()
            p_st.paragraph_format.left_indent = Cm(0.4)
            p_st.paragraph_format.space_before = Pt(1)
            p_st.paragraph_format.space_after = Pt(1)
            ans_str = 'Đúng' if st_val else 'Sai'
            r_lbl = p_st.add_run(f'{sk}) ')
            fdk.set_run_style(r_lbl, font_size=10.5, bold=True)
            render_rich_black(p_st, st_txt, base_size=10.5)
            if is_teacher:
                p_st.add_run('  ➔ ')
                r_ans = p_st.add_run(f'({ans_str})')
                fdk.set_run_style(r_ans, font_size=10.5, bold=True, color=fdk.COLOR_CORRECT)
        if is_teacher:
            add_solution_clean(doc, q['sol'])

    # PHẦN III
    n3 = len(exam['part3'])
    fdk.add_section_header(
        doc,
        exam.get('p3_title', 'PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn.'),
        f'Thí sinh trả lời từ câu 1 đến câu {n3}.'
    )
    for idx, q in enumerate(exam['part3'], 1):
        add_question_prompt_clean(doc, f"Câu {idx}. {q['q']}")
        if q.get('table'):
            add_stimulus_table(doc, q['table'])
        if q.get('img'):
            add_centered_image(doc, q['img'], width_cm=q.get('img_w', 8.0))
        if q.get('q_after'):
            p_a = doc.add_paragraph()
            p_a.paragraph_format.space_before = Pt(1)
            p_a.paragraph_format.space_after = Pt(1.5)
            render_rich_black(p_a, q['q_after'], base_size=10.5)
        if is_teacher:
            add_solution_clean(doc, q['sol'], highlight_answer=f"► Đáp án: {q['ans']}")

    # PHẦN IV (Tự luận)
    n4 = len(exam['part4'])
    fdk.add_section_header(
        doc,
        exam.get('p4_title', 'PHẦN IV. Tự luận (3,0 điểm).'),
        f'Thí sinh trả lời từ câu 1 đến câu {n4}.'
    )
    for idx, q in enumerate(exam['part4'], 1):
        pts_str = f" ({q['pts']})" if q.get('pts') else ''
        add_question_prompt_clean(doc, f"Câu {idx}.{pts_str} {q['q']}")
        if q.get('table'):
            add_stimulus_table(doc, q['table'])
        if q.get('img'):
            add_centered_image(doc, q['img'], width_cm=q.get('img_w', 10.5))
        if q.get('q_after'):
            p_a = doc.add_paragraph()
            p_a.paragraph_format.space_before = Pt(1)
            p_a.paragraph_format.space_after = Pt(1.5)
            render_rich_black(p_a, q['q_after'], base_size=10.5)
        if is_teacher:
            add_solution_clean(doc, q['sol'])
        else:
            fdk.add_student_writing_lines(doc, num_lines=q.get('lines', 4))

    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(8)
    r_end = p_end.add_run('---------- HẾT ----------')
    fdk.set_run_style(r_end, font_size=10.5, bold=True)

    suffix = 'GiaoVien' if is_teacher else 'HocSinh'
    out_path = os.path.join(OUT_DIR, f"{exam['stem']}_{suffix}.docx")
    doc.save(out_path)
    print(f'Saved: {out_path}')


# ==============================================================================
# DỮ LIỆU 5 ĐỀ KIỂM TRA CUỐI HK1 - HÓA HỌC 12 (2025-2026) TẠI HUẾ
# ==============================================================================

EXAMS_DATA = [
    # --------------------------------------------------------------------------
    # ĐỀ 1: THPT NGUYỄN HUỆ (Mã đề 0002)
    # --------------------------------------------------------------------------
    {
        'stem': 'De_Kiem_Tra_CK1_Hoa_12_NguyenHue_Ma0002',
        'school': 'TRƯỜNG THPT NGUYỄN HUỆ - TP HUẾ',
        'exam_title': 'KIỂM TRA CUỐI KÌ I - NĂM HỌC 2025 - 2026',
        'duration': '45 phút',
        'code': '0002',
        'num_pages': '04',
        'atomic_masses': 'H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; Al = 27; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Cu = 64; Zn = 65; Ag = 108',
        'p1_title': 'PHẦN I. Câu hỏi trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).',
        'p2_title': 'PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).',
        'p3_title': 'PHẦN III. Câu trắc nghiệm trả lời ngắn (2,0 điểm).',
        'p4_title': 'PHẦN IV. Tự luận (3,0 điểm).',
        'part1': [
            {
                'q': 'Cho các cặp oxi hóa – khử với thế điện cực chuẩn tương ứng như sau:',
                'table': [
                    ['Cặp oxi hóa – khử', 'Fe^2+^/Fe', 'Na^+^/Na', 'Ag^+^/Ag', 'Mg^2+^/Mg', 'Cu^2+^/Cu'],
                    ['E^o^ (V)', '−0,44', '−2,71', '0,80', '−2,37', '0,34'],
                ],
                'q_after': 'Nhận xét nào sau đây đúng về các cặp oxi hóa – khử trên?',
                'opts': [
                    'Fe có tính khử mạnh hơn Ag.',
                    'Mg là chất khử yếu nhất.',
                    'Na^+^ là chất oxi hóa mạnh nhất.',
                    'Cu^2+^ có tính oxi hóa yếu hơn Mg^2+^.',
                ],
                'ans': 'A',
                'sol': (
                    '• Thế điện cực chuẩn càng nhỏ thì tính khử của kim loại càng mạnh và tính oxi hóa của ion kim loại càng yếu.\n'
                    '• Ta có: E^o^(Na^+^/Na) = −2,71 V < E^o^(Mg^2+^/Mg) = −2,37 V < E^o^(Fe^2+^/Fe) = −0,44 V < E^o^(Cu^2+^/Cu) = 0,34 V < E^o^(Ag^+^/Ag) = 0,80 V.\n'
                    '• Do E^o^(Fe^2+^/Fe) < E^o^(Ag^+^/Ag) nên Fe có tính khử mạnh hơn Ag (A đúng). B, C, D đều sai.'
                ),
            },
            {
                'q': 'Lipid là những hợp chất ...(1)... có trong tế bào sống, không tan trong nước nhưng tan trong các dung môi ...(2)... như ether, chloroform, carbon tetrachloride,... Cụm từ thích hợp điền vào các ô trống (1) và (2) lần lượt là:',
                'opts': [
                    'vô cơ, phân cực.',
                    'vô cơ, không phân cực.',
                    'hữu cơ, phân cực.',
                    'hữu cơ, không phân cực.',
                ],
                'ans': 'D',
                'sol': 'Lipid là những hợp chất *hữu cơ* có trong tế bào sống, không tan trong nước nhưng tan trong các dung môi hữu cơ *không phân cực* (ether, chloroform, CCl~4~,...).',
            },
            {
                'q': 'Thành phần chính của chất giặt rửa tổng hợp thường là:',
                'opts': [
                    'muối sodium, potassium với gốc sulfate.',
                    'muối sodium alkylsulfate, sodium alkylbenzenesulfonate, ...',
                    'muối sodium, potassium của acid béo.',
                    'muối sodium của carboxylic acid đơn chức, no.',
                ],
                'ans': 'B',
                'sol': 'Thành phần chính của chất giặt rửa tổng hợp thường là muối sodium alkylsulfate (R–OSO~3~Na) hoặc sodium alkylbenzenesulfonate (R–C~6~H~4~–SO~3~Na). (Phương án C là thành phần của xà phòng).',
            },
            {
                'q': 'Ở điều kiện thường, carbohydrate X là một chất rắn, có vị ngọt. Trong mật ong chứa trung bình 40% chất X theo khối lượng. Chất X là:',
                'opts': ['glucose.', 'maltose.', 'fructose.', 'saccharose.'],
                'ans': 'C',
                'sol': 'Fructose là monosaccharide có vị ngọt sắc, chiếm khoảng 40% khối lượng trong mật ong (làm mật ong có vị ngọt đặc trưng).',
            },
            {
                'q': 'Các polymer không bị nóng chảy mà bị phân hủy bởi nhiệt được gọi là:',
                'opts': ['cao su.', 'polymer nhiệt rắn.', 'polymer nhiệt dẻo.', 'tơ.'],
                'ans': 'B',
                'sol': 'Polymer nhiệt rắn khi đun nóng không nóng chảy mà bị phân hủy bởi nhiệt (ví dụ: nhựa phenol-formaldehyde). Polymer nhiệt dẻo khi đun nóng thì mềm, nóng chảy thành chất lỏng nhớt.',
            },
            {
                'q': 'Dầu mỡ khi chiên rán nhiều lần thường có mùi khó chịu do nguyên nhân chính là dầu mỡ bị:',
                'opts': ['hydrogen hóa.', 'xà phòng hóa.', 'oxi hóa.', 'thủy phân.'],
                'ans': 'C',
                'sol': 'Các gốc acid béo không no trong dầu mỡ chứa liên kết đôi C=C bị *oxi hóa* chậm bởi oxygen không khí (đặc biệt nhanh hơn khi chiên rán ở nhiệt độ cao nhiều lần) tạo ra peroxide, aldehyde, ketone... có mùi ôi khét khó chịu.',
            },
            {
                'q': 'α-Linolenic acid (ALA) là một acid béo được tìm thấy trong nhiều loại hạt (hạt lanh, quả óc chó, hạt chia,...) và nhiều loại dầu thực vật thông thường. Đây là một trong hai acid béo thiết yếu vì cơ thể không thể tự tổng hợp được mà phải lấy từ nguồn thực phẩm bên ngoài. ALA có công thức cấu tạo như sau:',
                'img': 'NguyenHue_image1.png',
                'img_w': 6.5,
                'q_after': 'ALA thuộc loại acid béo nào sau đây?',
                'opts': ['Acid béo omega-3.', 'Acid béo omega-9.', 'Acid béo no.', 'Acid béo omega-6.'],
                'ans': 'A',
                'sol': 'Đánh số từ nguyên tử carbon đầu nhóm methyl (–CH~3~) cuối mạch, liên kết đôi C=C đầu tiên xuất hiện ở vị trí C số 3 (C3=C4) nên α-linolenic acid (ALA) thuộc loại *acid béo omega-3*.',
            },
            {
                'q': 'Ở điều kiện thường, methylamine tan nhiều trong nước do ảnh hưởng của yếu tố nào sau đây?',
                'opts': [
                    'Liên kết cộng hóa trị có cực hình thành giữa phân tử methylamine và phân tử nước.',
                    'Liên kết ion hình thành giữa phân tử methylamine và phân tử nước.',
                    'Liên kết cộng hóa trị không cực hình thành giữa phân tử methylamine và phân tử nước.',
                    'Liên kết hydrogen hình thành giữa phân tử methylamine và phân tử nước.',
                ],
                'ans': 'D',
                'sol': 'Phân tử methylamine (CH~3~NH~2~) chứa nhóm –NH~2~ có khả năng tạo *liên kết hydrogen* với các phân tử nước (H~2~O) nên tan rất tốt trong nước.',
            },
            {
                'q': 'Cao su là vật liệu polymer có khả năng bị biến dạng khi chịu tác dụng của lực bên ngoài và trở lại trạng thái ban đầu khi lực dừng tác dụng. Điều đó chứng tỏ cao su có tính chất nào sau đây?',
                'opts': ['Tính trơ.', 'Tính dẫn điện.', 'Tính đàn hồi.', 'Tính dẻo.'],
                'ans': 'C',
                'sol': 'Khả năng bị biến dạng khi chịu lực bên ngoài và phục hồi lại hình dạng ban đầu khi thôi tác dụng lực là *tính đàn hồi* đặc trưng của cao su.',
            },
            {
                'q': 'Phát biểu nào sau đây *không đúng*?',
                'opts': [
                    'α-Glucose có khả năng phản ứng với methanol khi có mặt HCl khan tạo ra methyl α-glucoside tồn tại ở dạng mạch vòng.',
                    'Có thể phân biệt glucose và fructose bằng phản ứng với thuốc thử Tollens.',
                    'Trong dung dịch, glucose và saccharose đều hòa tan Cu(OH)~2~ tạo phức màu xanh lam.',
                    'Khi thủy phân hoàn toàn saccharose trong môi trường acid thu được hai loại monosaccharide.',
                ],
                'ans': 'B',
                'sol': (
                    '• B sai vì trong môi trường kiềm của thuốc thử Tollens ([Ag(NH~3~)~2~]OH), fructose chuyển hóa thành glucose nên *cả glucose và fructose* đều tham gia phản ứng tráng bạc tạo Ag. Do đó không thể dùng thuốc thử Tollens để phân biệt chúng (dùng nước bromine).\n'
                    '• Các phát biểu A, C, D đều đúng.'
                ),
            },
            {
                'q': 'Amino acid là hợp chất hữu cơ có đặc điểm nào sau đây?',
                'opts': [
                    'Đa chức, trong phân tử chứa đồng thời nhóm carboxyl và nhóm amino.',
                    'Tạp chức, trong phân tử luôn chứa một nhóm carboxyl và một nhóm amino.',
                    'Đa chức, trong phân tử luôn chứa một nhóm carboxyl và một nhóm amino.',
                    'Tạp chức, trong phân tử chứa đồng thời nhóm carboxyl và nhóm amino.',
                ],
                'ans': 'D',
                'sol': 'Amino acid là hợp chất hữu cơ *tạp chức*, phân tử chứa đồng thời nhóm chức amino (–NH~2~) và nhóm chức carboxyl (–COOH) (số lượng mỗi nhóm có thể từ 1 trở lên, ví dụ glutamic acid có 2 nhóm –COOH, lysine có 2 nhóm –NH~2~).',
            },
            {
                'q': 'Thế điện cực chuẩn của kim loại (E^o^~M^n+^/M~) càng lớn thì tính oxi hóa của cation M^n+^ kim loại và tính khử của kim loại M biến đổi như thế nào?',
                'opts': [
                    'tính oxi hóa của cation M^n+^ và tính khử của kim loại M càng yếu.',
                    'tính oxi hóa của cation M^n+^ và tính khử của kim loại M càng mạnh.',
                    'tính oxi hóa của cation M^n+^ càng mạnh, tính khử của kim loại M càng yếu.',
                    'tính oxi hóa của cation M^n+^ càng yếu, tính khử của kim loại M càng mạnh.',
                ],
                'ans': 'C',
                'sol': 'Giá trị thế điện cực chuẩn E^o^(M^n+^/M) càng lớn thì dạng oxi hóa (cation M^n+^) có tính oxi hóa *càng mạnh*, còn dạng khử (kim loại M) có tính khử *càng yếu*.',
            },
        ],
        'part2': [
            {
                'q': 'Nhựa số 2, còn gọi là HDPE (High Density Polyethylene, Polyethylene mật độ cao) được sản xuất từ nguyên liệu chính là ethylene, là loại nhựa an toàn, đa năng, được sử dụng cho bình sữa, chai nước giặt, chai dầu gội, túi nhựa và hộp đựng thực phẩm, ống dẫn nước, đồ nội thất ngoài trời, các bộ phận ô tô, đồ chơi,... HDPE khi bị đun nóng đến nóng chảy thì trở nên mềm, dễ ăn khuôn và khi nguội thì đóng rắn lại nên vật liệu này có thể được tạo hình nhiều lần.',
                'stmts': {
                    'a': ('HDPE là vật liệu polymer có tính dẻo.', True),
                    'b': ('HDPE được tổng hợp từ phản ứng trùng ngưng ethylene.', False),
                    'c': ('HDPE là một trong những loại nhựa được tái chế phổ biến, góp phần giảm rác thải nhựa và tiết kiệm tài nguyên.', True),
                    'd': ('Ở điều kiện thường, HDPE là chất rắn, không tan trong nước.', True),
                },
                'sol': (
                    '• a) Đúng: HDPE (polyethylene mật độ cao) nóng chảy khi đun nóng và đóng rắn khi để nguội, có tính dẻo (thuộc nhóm nhựa nhiệt dẻo).\n'
                    '• b) Sai: HDPE được tổng hợp bằng phản ứng *trùng hợp* ethylene: nCH~2~=CH~2~ → (–CH~2~–CH~2~–)~n~, không phải trùng ngưng.\n'
                    '• c) Đúng: Nhựa số 2 (HDPE) nằm trong nhóm 6 loại nhựa nhiệt dẻo dễ thu gom và tái chế phổ biến.\n'
                    '• d) Đúng: Ở điều kiện thường, HDPE là chất rắn, bền hóa học và không tan trong nước.'
                ),
            },
            {
                'q': 'Cho cấu tạo của pin Galvani Zn–Cu ở điều kiện chuẩn với cầu muối chứa dung dịch KNO~3~ bão hòa như sau:',
                'img': 'NguyenHue_image3.png',
                'img_w': 7.5,
                'stmts': {
                    'a': ('Thanh Zn nhúng vào dung dịch ZnSO~4~ đóng vai trò là điện cực âm (anode).', True),
                    'b': ('Các electron từ điện cực âm theo dây dẫn di chuyển sang điện cực dương.', True),
                    'c': ('Khi pin hoạt động, ion K^+^ trong cầu muối di chuyển vào dung dịch CuSO~4~, ion NO~3~^-^ trong cầu muối di chuyển về dung dịch ZnSO~4~.', True),
                    'd': ('Vôn kế hiển thị giá trị bằng hiệu giữa thế điện cực chuẩn của anode và thế điện cực chuẩn của cathode.', False),
                },
                'sol': (
                    '• a) Đúng: E^o^(Zn^2+^/Zn) = −0,76 V < E^o^(Cu^2+^/Cu) = +0,34 V nên điện cực Zn là cực âm (anode), điện cực Cu là cực dương (cathode).\n'
                    '• b) Đúng: Ở anode, Zn nhường electron (Zn → Zn^2+^ + 2e), các electron theo dây dẫn ngoài chạy từ cực âm (Zn) sang cực dương (Cu).\n'
                    '• c) Đúng: Để trung hòa điện tích dung dịch, cation K^+^ di chuyển sang cốc cathode (CuSO~4~, nơi Cu^2+^ bị giảm), còn anion NO~3~^-^ di chuyển sang cốc anode (ZnSO~4~, nơi Zn^2+^ tăng thêm).\n'
                    '• d) Sai: Sức điện động chuẩn trên vôn kế bằng hiệu giữa thế điện cực chuẩn của *cathode* trừ *anode*: E^o^~pin~ = E^o^~cathode~ − E^o^~anode~.'
                ),
            },
        ],
        'part3': [
            {
                'q': 'Trong các tơ sau: tơ cellulose acetate, tơ capron, tơ nitron, tơ nylon-6,6, có bao nhiêu tơ chứa nhóm chức –COO– trong cấu tạo phân tử?',
                'ans': '1',
                'sol': (
                    '• Tơ cellulose acetate: được điều chế từ cellulose và acetic anhydride, chứa nhóm chức ester *–COO–*.\n'
                    '• Tơ capron và tơ nylon-6,6: là tơ polyamide, chứa nhóm amide –CO–NH–.\n'
                    '• Tơ nitron (olon): polyacrylonitrile, chứa nhóm –CN.\n'
                    '⇒ Có *1* tơ thỏa mãn (tơ cellulose acetate).'
                ),
            },
            {
                'q': 'Phân tử pentapeptide chứa bao nhiêu liên kết peptide?',
                'ans': '4',
                'sol': 'Một phân tử pentapeptide được tạo thành từ 5 gốc α-amino acid nên số liên kết peptide = 5 − 1 = *4*.',
            },
            {
                'q': 'Dựa vào công thức chung thường gặp của carbohydrate, hãy cho biết số nguyên tố hóa học có trong phân tử carbohydrate là bao nhiêu?',
                'ans': '3',
                'sol': 'Công thức chung thường gặp của carbohydrate là C~n~(H~2~O)~m~, gồm *3* nguyên tố hóa học là C, H và O.',
            },
            {
                'q': (
                    'Rác thải nhựa ("ô nhiễm trắng") là vấn đề môi trường toàn cầu nghiêm trọng, đòi hỏi nhiều giải pháp cấp thiết. Trong số các biện pháp đề cập sau đây:\n'
                    '(1) Phân loại rác thải ngay từ đầu để phục vụ cho các mục đích xử lý khác nhau.\n'
                    '(2) Sử dụng vật liệu sinh học cho đồ dùng một lần.\n'
                    '(3) Nên đốt rác thải nhựa sau khi sử dụng.\n'
                    '(4) Tái chế đúng cách, tái sử dụng đồ nhựa hoặc chuyển đổi mục đích sử dụng nếu có thể.\n'
                    '(5) Tăng cường sử dụng đồ nhựa dùng một lần.\n'
                    'Hãy liệt kê theo số thứ tự tăng dần các biện pháp nhằm hạn chế sử dụng một số loại chất dẻo, giảm thiểu rác thải nhựa, giảm thiểu ô nhiễm môi trường, bảo vệ sức khỏe con người. (Ví dụ: 123, 234,...)'
                ),
                'ans': '124',
                'sol': (
                    '• Các biện pháp đúng: (1), (2), (4).\n'
                    '• (3) sai vì đốt rác thải nhựa phát sinh khí độc (CO, dioxin, HCl...) gây ô nhiễm không khí nghiêm trọng.\n'
                    '• (5) sai vì tăng cường đồ nhựa dùng một lần làm gia tăng rác thải nhựa.\n'
                    '⇒ Dãy số thứ tự tăng dần: *124*.'
                ),
            },
        ],
        'part4': [
            {
                'pts': '1,0 điểm',
                'q': 'Viết các quá trình oxi hóa, quá trình khử xảy ra tại các điện cực và phương trình hóa học của phản ứng xảy ra trong quá trình điện phân Al~2~O~3~ nóng chảy (biết rằng sự điện phân có mặt Na~3~AlF~6~ nóng chảy, các điện cực làm bằng than chì; bỏ qua các quá trình và các phản ứng của sản phẩm điện phân với chất làm điện cực cũng như có liên quan đến Na~3~AlF~6~ nóng chảy).',
                'lines': 5,
                'sol': (
                    '• Tại anode (+) xảy ra quá trình oxi hóa ion O^2-^ thành khí O~2~:\n'
                    '  2O^2-^ → O~2~ + 4e\n'
                    '• Tại cathode (−) xảy ra quá trình khử ion Al^3+^ thành kim loại Al:\n'
                    '  Al^3+^ + 3e → Al\n'
                    '• Phương trình hóa học của phản ứng điện phân:\n'
                    '  2Al~2~O~3~ —(đpnc, Na~3~AlF~6~)→ 4Al + 3O~2~↑'
                ),
            },
            {
                'pts': '1,0 điểm',
                'q': 'Cho các cặp oxi hóa – khử và thế điện cực chuẩn tương ứng như sau:',
                'table': [
                    ['Cặp oxi hóa – khử', 'Zn^2+^/Zn', 'Fe^2+^/Fe', 'Cu^2+^/Cu', 'Ag^+^/Ag'],
                    ['E^o^ (V)', '−0,76', '−0,44', '0,34', '0,80'],
                ],
                'q_after': 'Một pin điện hóa được thiết lập từ hai điện cực tạo bởi hai cặp oxi hóa – khử là M^n+^/M và Cu^2+^/Cu. Nếu M là một trong số các kim loại sau: Zn, Fe, Ag thì sức điện động chuẩn lớn nhất của pin bằng bao nhiêu vôn? Giải thích bằng cách tính sức điện động chuẩn của các pin điện hóa đó.',
                'lines': 5,
                'sol': (
                    'Áp dụng công thức sức điện động chuẩn: E^o^~pin~ = E^o^~cathode~ − E^o^~anode~ (với E^o^~cathode~ > E^o^~anode~):\n'
                    '• Pin Zn–Cu: E^o^~pin(Zn–Cu)~ = E^o^(Cu^2+^/Cu) − E^o^(Zn^2+^/Zn) = 0,34 − (−0,76) = 1,10 V.\n'
                    '• Pin Fe–Cu: E^o^~pin(Fe–Cu)~ = E^o^(Cu^2+^/Cu) − E^o^(Fe^2+^/Fe) = 0,34 − (−0,44) = 0,78 V.\n'
                    '• Pin Cu–Ag: E^o^~pin(Cu–Ag)~ = E^o^(Ag^+^/Ag) − E^o^(Cu^2+^/Cu) = 0,80 − 0,34 = 0,46 V.\n'
                    '⇒ Vậy sức điện động chuẩn lớn nhất của pin bằng *1,10 V* (tương ứng với pin điện hóa Zn–Cu).'
                ),
            },
            {
                'pts': '1,0 điểm',
                'q': 'Polymer X được dùng làm vật liệu tơ polyamide, một đoạn mạch của X có số lượng mắt xích là 152 và có phân tử khối là 17176. Biết mắt xích của X có 1 nguyên tử nitrogen và 1 nguyên tử oxygen. Hãy viết công thức cấu tạo và gọi tên của polymer X.',
                'lines': 5,
                'sol': (
                    '• Phân tử khối trung bình của 1 mắt xích polymer X:\n'
                    '  M~mắt xích~ = 17176 / 152 = 113 (amu).\n'
                    '• Vì X là tơ polyamide và mỗi mắt xích chứa 1 nguyên tử N và 1 nguyên tử O nên mắt xích có dạng: –NH–[CH~2~]~k~–CO–.\n'
                    '• Ta có: 15 + 14k + 28 = 113 ⇒ 14k = 70 ⇒ k = 5.\n'
                    '• Công thức cấu tạo của polymer X: (–NH–[CH~2~]~5~–CO–)~n~.\n'
                    '• Tên gọi của polymer X: *Polycaproamide* (hay *tơ capron*, *nylon-6*).'
                ),
            },
        ],
    },

    # --------------------------------------------------------------------------
    # ĐỀ 2: THPT CHUYÊN QUỐC HỌC (Mã đề 1207)
    # --------------------------------------------------------------------------
    {
        'stem': 'De_Kiem_Tra_CK1_Hoa_12_QuocHoc_Ma1207',
        'school': 'TRƯỜNG THPT CHUYÊN QUỐC HỌC - TP HUẾ',
        'exam_title': 'KIỂM TRA CUỐI KÌ I - NĂM HỌC 2025 - 2026',
        'duration': '45 phút',
        'code': '1207',
        'num_pages': '04',
        'atomic_masses': 'H = 1; C = 12; N = 14; O = 16; Ag = 108',
        'p1_title': 'PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).',
        'p2_title': 'PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).',
        'p3_title': 'PHẦN III. Câu trắc nghiệm trả lời ngắn (2,0 điểm).',
        'p4_title': 'PHẦN IV. Câu hỏi tự luận (3,0 điểm).',
        'part1': [
            {
                'q': 'Cho dãy các chất sau: ethylamine; tripalmitin; hemoglobin; glucose; Gly-Ala-Val-Gly. Có bao nhiêu chất trong dãy hòa tan được Cu(OH)~2~ trong điều kiện thích hợp?',
                'opts': ['1.', '2.', '4.', '3.'],
                'ans': 'C',
                'sol': (
                    'Các chất hòa tan được Cu(OH)~2~ gồm 4 chất:\n'
                    '• *ethylamine* (C~2~H~5~NH~2~): tạo phức chất tan màu xanh lam đậm [Cu(C~2~H~5~NH~2~)~4~](OH)~2~.\n'
                    '• *hemoglobin* (protein) và *Gly-Ala-Val-Gly* (tetrapeptide): có từ 2 liên kết peptide trở lên nên phản ứng màu biuret tạo phức màu tím.\n'
                    '• *glucose*: có nhiều nhóm –OH kề nhau nên hòa tan Cu(OH)~2~ tạo dung dịch màu xanh lam.\n'
                    '• Tripalmitin là chất béo, không hòa tan Cu(OH)~2~. ⇒ Có *4* chất.'
                ),
            },
            {
                'q': 'Cho cấu tạo của pin chanh gồm 2 điện cực kim loại Cu và Zn như sau:',
                'img': 'QuocHoc_image1.jpeg',
                'img_w': 4.8,
                'q_after': 'Quá trình xảy ra ở anode khi pin chanh trên hoạt động là',
                'opts': [
                    'Cu^2+^ + 2e → Cu.',
                    'Zn → Zn^2+^ + 2e.',
                    'Zn^2+^ + 2e → Zn.',
                    'Cu → Cu^2+^ + 2e.',
                ],
                'ans': 'B',
                'sol': 'Vì Zn có tính khử mạnh hơn Cu (E^o^~Zn^2+^/Zn~ = −0,76 V < E^o^~Cu^2+^/Cu~ = +0,34 V) nên điện cực Zn là cực âm (anode). Tại anode xảy ra quá trình oxi hóa Zn: *Zn → Zn^2+^ + 2e*.',
            },
            {
                'q': 'Cho sơ đồ mô tả cơ chế giặt rửa của xà phòng và chất giặt rửa như sau:',
                'img': 'QuocHoc_image2.png',
                'img_w': 11.5,
                'q_after': 'Phát biểu nào sau đây là đúng?',
                'opts': [
                    'Phần 1 là đuôi kị nước, phần 2 là đầu ưa nước.',
                    'Nếu sử dụng xà phòng trong nước có tính cứng (chứa nhiều ion Ca^2+^, Mg^2+^) thì không ảnh hưởng đến chất lượng vải, đồng thời làm tăng tác dụng giặt rửa của xà phòng.',
                    'Trong chất giặt rửa tổng hợp, đầu ưa nước là đầu –COO^-^; còn trong xà phòng, đầu ưa nước là đầu –SO~3~^-^ hoặc –OSO~3~^-^.',
                    'Phân tử xà phòng và chất giặt rửa có khả năng xâm nhập vào vết bẩn dầu mỡ nhờ đuôi kị nước.',
                ],
                'ans': 'D',
                'sol': (
                    '• A sai vì Phần 1 (hình tròn) là đầu ưa nước, Phần 2 (mạch hydrocarbon) là đuôi kị nước.\n'
                    '• B sai vì nước cứng tạo kết tủa với muối của acid béo ((RCOO)~2~Ca, (RCOO)~2~Mg) bám lên sợi vải làm giảm tác dụng giặt rửa và giảm độ bền vải.\n'
                    '• C sai vì bị đảo ngược giữa xà phòng (–COO^-^) và chất giặt rửa tổng hợp (–SO~3~^-^, –OSO~3~^-^).\n'
                    '• D đúng: Đuôi kị nước (gốc hydrocarbon không phân cực) dễ xâm nhập vào vết bẩn dầu mỡ.'
                ),
            },
            {
                'q': 'Thủy phân propyl acetate trong môi trường acid hoặc môi trường kiềm đều thu được sản phẩm nào sau đây?',
                'opts': ['CH~3~COOH.', 'CH~3~CH~2~CH~2~OH.', 'CH~3~COONa.', 'CH~3~CH~2~OH.'],
                'ans': 'B',
                'sol': 'Propyl acetate (CH~3~COOCH~2~CH~2~CH~3~) khi thủy phân trong môi trường acid (tạo CH~3~COOH + CH~3~CH~2~CH~2~OH) hay môi trường kiềm NaOH (tạo CH~3~COONa + CH~3~CH~2~CH~2~OH) đều thu được alcohol *CH~3~CH~2~CH~2~OH* (propan-1-ol).',
            },
            {
                'q': 'Sức điện động chuẩn của các pin điện hóa như sau (X, Y, Z là các kim loại): E^o^~pin(X–Y)~ = 1,41 V; E^o^~pin(Y–Z)~ = 0,59 V. Giá trị E^o^~pin(X–Z)~ là',
                'opts': ['0,82 V.', '0,55 V.', '2,36 V.', '2,00 V.'],
                'ans': 'D',
                'sol': (
                    'Theo quy ước kí hiệu pin: anode bên trái, cathode bên phải:\n'
                    '• E^o^~pin(X–Y)~ = E^o^(Y) − E^o^(X) = 1,41 V\n'
                    '• E^o^~pin(Y–Z)~ = E^o^(Z) − E^o^(Y) = 0,59 V\n'
                    'Cộng hai biểu thức: E^o^~pin(X–Z)~ = E^o^(Z) − E^o^(X) = 1,41 + 0,59 = *2,00 V*.'
                ),
            },
            {
                'q': 'Aniline *không* phản ứng được với chất nào sau đây?',
                'opts': ['NaOH.', 'HNO~2~.', 'Br~2~.', 'H~2~SO~4~.'],
                'ans': 'A',
                'sol': 'Aniline (C~6~H~5~NH~2~) có tính base yếu nên không phản ứng với base mạnh *NaOH*. Aniline phản ứng được với acid (H~2~SO~4~), HNO~2~ (tạo muối diazonium hoặc phenol) và nước Br~2~ (tạo kết tủa trắng 2,4,6-tribromoaniline).',
            },
            {
                'q': 'Cho chất có cấu tạo sau:',
                'img': 'QuocHoc_image8.png',
                'img_w': 3.2,
                'q_after': 'Tên thay thế của chất trên là',
                'opts': ['isopropylamine.', 'propan-1-amine.', 'propylamine.', 'propan-2-amine.'],
                'ans': 'D',
                'sol': 'Công thức cấu tạo đầy đủ là CH~3~–CH(NH~2~)–CH~3~. Mạch chính gồm 3 nguyên tử C (propane), nhóm –NH~2~ gắn ở vị trí C số 2 ⇒ tên thay thế là *propan-2-amine*. (Isopropylamine là tên gốc – chức).',
            },
            {
                'q': 'Trong các loại polymer sau: cao su buna-S, len lông cừu, tơ cellulose acetate, amylose, tơ tằm, poly(vinyl chloride), cao su thiên nhiên, có bao nhiêu polymer thiên nhiên?',
                'opts': ['4.', '5.', '3.', '2.'],
                'ans': 'A',
                'sol': (
                    '• 4 polymer thiên nhiên: *len lông cừu*, *amylose*, *tơ tằm*, *cao su thiên nhiên*.\n'
                    '• Tơ cellulose acetate là polymer bán tổng hợp (nhân tạo).\n'
                    '• Cao su buna-S và poly(vinyl chloride) là polymer tổng hợp.\n'
                    '⇒ Có *4* polymer thiên nhiên.'
                ),
            },
            {
                'q': 'Leucine là một amino acid thiết yếu, có khả năng điều hòa sự tổng hợp protein của cơ, đóng vai trò quan trọng trong việc rèn luyện cơ bắp. Leucine có cấu tạo như sau: (CH~3~)~2~CHCH~2~CH(NH~2~)COOH. Tại pH = 5,98, leucine tồn tại chủ yếu dạng ion lưỡng cực. Trong môi trường có pH = 2, leucine di chuyển như thế nào trong điện trường?',
                'opts': [
                    'Di chuyển về phía cực dương.',
                    'Di chuyển về phía cực âm hoặc cực dương tùy thuộc vào hiệu điện thế của điện trường.',
                    'Di chuyển về phía cực âm.',
                    'Không di chuyển.',
                ],
                'ans': 'C',
                'sol': 'Tại pH = 2 < pI = 5,98 (môi trường acid mạnh), leucine nhận H^+^ và tồn tại chủ yếu ở dạng cation (CH~3~)~2~CHCH~2~CH(NH~3~^+^)COOH nên *di chuyển về phía cực âm* của điện trường.',
            },
            {
                'q': (
                    'Hằng ngày, cơ thể chúng ta cần cung cấp nhiều thực phẩm có nguồn gốc là carbohydrate như tinh bột, saccharose, glucose, fructose, cellulose... Cho các phát biểu về các carbohydrate như sau:\n'
                    'a) Trong môi trường kiềm, fructose chuyển hóa thành glucose nên fructose có khả năng làm nhạt màu nước bromine.\n'
                    'b) Cellulose và tinh bột là các polysaccharide đồng phân của nhau, đều có công thức phân tử là (C~6~H~10~O~5~)~n~.\n'
                    'c) Amylopectin được cấu tạo từ nhiều đơn vị α-glucose liên kết với nhau qua liên kết α-1,4-glycoside và β-1,6-glycoside hình thành cấu tạo mạch phân nhánh.\n'
                    'd) Có thể phân biệt maltose và saccharose bằng thuốc thử Tollens.\n'
                    'Số phát biểu đúng là'
                ),
                'opts': ['1.', '4.', '2.', '3.'],
                'ans': 'A',
                'sol': (
                    '• a) Sai: Nước bromine có môi trường acid nên fructose không chuyển hóa thành glucose và không làm mất màu nước bromine.\n'
                    '• b) Sai: Tinh bột và cellulose có hệ số polymer hóa n khác nhau nên *không phải* là đồng phân của nhau.\n'
                    '• c) Sai: Amylopectin chứa liên kết α-1,4-glycoside và *α-1,6-glycoside* (không phải β-1,6-glycoside).\n'
                    '• d) Đúng: Maltose có nhóm –OH hemiacetal nên mở vòng phản ứng với thuốc thử Tollens (tráng bạc), còn saccharose không phản ứng.\n'
                    '⇒ Chỉ có *1* phát biểu đúng.'
                ),
            },
            {
                'q': 'Vật liệu composite sợi thủy tinh còn gọi là vật liệu FRP (Fibreglass Reinforced Plastic) có nhiều tính chất vượt trội như nhẹ, độ bền cao, không bị ăn mòn nên được sử dụng trong nhiều lĩnh vực của đời sống và sản xuất. Vật liệu FRP là sự tổ hợp giữa hai vật liệu chính gồm vật liệu nền là ...(1)... và vật liệu cốt là ...(2)... Nội dung phù hợp trong các ô trống (1), (2) lần lượt là',
                'opts': [
                    'sợi thủy tinh, vật liệu composite.',
                    'sợi thủy tinh, polymer.',
                    'polymer, sợi thủy tinh.',
                    'vật liệu composite, sợi thủy tinh.',
                ],
                'ans': 'C',
                'sol': 'Trong vật liệu composite cốt sợi thủy tinh (FRP), vật liệu nền là *polymer* (nhựa nhiệt rắn hoặc nhiệt dẻo) và vật liệu cốt là *sợi thủy tinh*.',
            },
            {
                'q': 'Cấu trúc mạch vòng của carbohydrate nào sau đây *không* có nhóm –OH hemiacetal hoặc –OH hemiketal?',
                'opts': ['Glucose.', 'Fructose.', 'Maltose.', 'Saccharose.'],
                'ans': 'D',
                'sol': 'Trong phân tử *saccharose*, nhóm –OH hemiacetal (ở C1 của α-glucose) và nhóm –OH hemiketal (ở C2 của β-fructose) đều đã tham gia tạo liên kết α-1,2-glycoside nên phân tử không còn nhóm –OH hemiacetal hay hemiketal tự do.',
            },
        ],
        'part2': [
            {
                'q': 'Cho thế điện cực chuẩn của các cặp oxi hóa – khử sau: E^o^~Zn^2+^/Zn~ = −0,76 V; E^o^~Cu^2+^/Cu~ = 0,34 V; E^o^~Fe^3+^/Fe^2+^~ = 0,77 V; E^o^~Ag^+^/Ag~ = 0,80 V.',
                'stmts': {
                    'a': ('Nhúng thanh kim loại Cu dư vào dung dịch Fe~2~(SO~4~)~3~ thu được dung dịch chứa hai muối.', True),
                    'b': ('Tính oxi hóa của các ion sắp xếp theo chiều tăng dần là Zn^2+^, Cu^2+^, Fe^3+^, Ag^+^.', True),
                    'c': ('Sức điện động chuẩn của pin điện hóa tạo bởi điện cực Ag và điện cực Zn là 0,04 V. Trong quá trình pin hoạt động, sức điện động của pin giảm dần.', False),
                    'd': ('Trong pin Galvani Zn – Cu ở điều kiện chuẩn với cầu muối chứa KCl, có dòng chuyển dời electron từ điện cực Zn sang điện cực Cu và ion K^+^ chuyển từ cầu muối sang dung dịch trong điện cực Zn.', False),
                },
                'sol': (
                    '• a) Đúng: Cu + Fe~2~(SO~4~)~3~ → CuSO~4~ + 2FeSO~4~. Do Cu không khử được Fe^2+^ nên dù Cu dư, dung dịch thu được vẫn chứa 2 muối là CuSO~4~ và FeSO~4~.\n'
                    '• b) Đúng: Vì E^o^ tăng dần: −0,76 < 0,34 < 0,77 < 0,80 nên tính oxi hóa tăng dần: Zn^2+^ < Cu^2+^ < Fe^3+^ < Ag^+^.\n'
                    '• c) Sai: E^o^~pin(Zn–Ag)~ = E^o^(Ag^+^/Ag) − E^o^(Zn^2+^/Zn) = 0,80 − (−0,76) = *1,56 V* (không phải 0,04 V).\n'
                    '• d) Sai: Ion K^+^ di chuyển từ cầu muối sang dung dịch ở điện cực dương (*Cu*), còn ion Cl^-^ di chuyển sang điện cực âm (Zn).'
                ),
            },
            {
                'q': 'Sợi Kevlar có độ bền lớn nên được sử dụng làm sợi gia cường trong lốp xe đua, vật liệu composite, vải thuyền buồm, áo giáp chống đạn,... Một đoạn mạch Kevlar có cấu tạo như sau:',
                'img': 'QuocHoc_image9.png',
                'img_w': 11.0,
                'stmts': {
                    'a': ('Sợi Kevlar kém bền trong môi trường kiềm do xảy ra phản ứng cắt mạch polymer.', True),
                    'b': ('Để điều chế sợi Kevlar, người ta tiến hành phản ứng trùng ngưng giữa 2 monomer là H~2~N–C~6~H~4~–NH~2~ và O=CH–C~6~H~4~–CH=O.', False),
                    'c': ('Đoạn mạch Kevlar trên gồm 4 mắt xích.', False),
                    'd': ('Một đoạn mạch Kevlar khác có phân tử khối là 111384. Số mắt xích có trong đoạn mạch Kevlar đó là 468.', True),
                },
                'sol': (
                    '• a) Đúng: Sợi Kevlar chứa các liên kết amide –CO–NH– trong mạch chính nên bị thủy phân cắt mạch trong môi trường kiềm (hoặc acid).\n'
                    '• b) Sai: Hai monomer điều chế Kevlar là _p_-phenylenediamine (H~2~N–C~6~H~4~–NH~2~) và terephthalic acid (HOOC–C~6~H~4~–COOH) (hoặc terephthaloyl chloride ClOC–C~6~H~4~–COCl), không phải dialdehyde.\n'
                    '• c) Sai: Một mắt xích Kevlar là (–NH–C~6~H~4~–NH–CO–C~6~H~4~–CO–). Quan sát hình vẽ, đoạn mạch chỉ gồm *2 mắt xích* (chứa 4 vòng benzene).\n'
                    '• d) Đúng: Mắt xích Kevlar có CTPT C~14~H~10~N~2~O~2~ ⇒ M = 14×12 + 10 + 2×14 + 2×16 = 238 (amu). Số mắt xích = 111384 / 238 = *468*.'
                ),
            },
        ],
        'part3': [
            {
                'q': (
                    'Chất béo (triglyceride) là thành phần chính của mỡ động vật và dầu thực vật. Chất béo không chỉ có vai trò quan trọng trong cơ thể mà còn là nguồn nguyên liệu trong sản xuất xà phòng, thực phẩm, mỹ phẩm... Cho các phát biểu sau về chất béo:\n'
                    'a. Chất béo là nguồn cung cấp và dự trữ năng lượng trong cơ thể người và động vật.\n'
                    'b. Dầu mỡ bị ôi do các liên kết C=O trong chất béo bị oxi hóa chậm bởi oxygen trong không khí tạo ra các chất có mùi khó chịu.\n'
                    'c. Thủy phân triglyceride X trong dung dịch NaOH đun nóng thu được hỗn hợp sodium stearate và sodium palmitate. Có tất cả 4 triglyceride thỏa mãn tính chất của X.\n'
                    'd. Triolein có công thức phân tử là C~54~H~104~O~6~.\n'
                    'Có bao nhiêu phát biểu đúng?'
                ),
                'ans': '2',
                'sol': (
                    '• a) Đúng.\n'
                    '• b) Sai: Dầu mỡ bị ôi do các liên kết đôi *C=C* (trong gốc acid béo không no) bị oxi hóa chậm bởi oxygen không khí, không phải C=O.\n'
                    '• c) Đúng: Kí hiệu gốc stearate là S, palmitate là P, các đồng phân triglyceride chứa đồng thời cả S và P gồm 4 chất: S–S–P, S–P–S, P–P–S, P–S–P.\n'
                    '• d) Sai: Triolein (C~17~H~33~COO)~3~C~3~H~5~ có CTPT là *C~57~H~104~O~6~*.\n'
                    '⇒ Có *2* phát biểu đúng.'
                ),
            },
            {
                'q': (
                    'Tiến hành các thí nghiệm sau:\n'
                    '(1) Cao su isoprene tác dụng với dung dịch Br~2~.\n'
                    '(2) Thủy phân protein trong xúc tác enzyme.\n'
                    '(3) Đun nóng cao su thiên nhiên với sulfur để lưu hóa cao su.\n'
                    '(4) Thủy phân poly(methyl methacrylate) trong môi trường kiềm.\n'
                    'Liệt kê các thí nghiệm xảy ra phản ứng giữ nguyên mạch polymer theo dãy số thứ tự tăng dần (ví dụ: 1234, 134, 23...).'
                ),
                'ans': '14',
                'sol': (
                    '• (1) Phản ứng cộng Br~2~ vào liên kết đôi C=C: *giữ nguyên mạch* polymer.\n'
                    '• (2) Thủy phân protein: phản ứng *cắt mạch* polymer.\n'
                    '• (3) Lưu hóa cao su: phản ứng *tăng mạch* (khâu mạch tạo mạng không gian).\n'
                    '• (4) Thủy phân nhóm ester ở mạch nhánh của poly(methyl methacrylate): *giữ nguyên mạch* carbon chính.\n'
                    '⇒ Dãy số thứ tự tăng dần: *14*.'
                ),
            },
            {
                'q': 'Trong công nghiệp, người ta thường sử dụng saccharose là nguồn nguyên liệu đầu để tráng bạc lên gương, ruột phích... Sau khi thủy phân 342 gam saccharose, người ta cho dung dịch thu được phản ứng với dung dịch AgNO~3~ trong NH~3~ dư, đun nóng. Lượng Ag tạo thành được tráng lên một số chiếc gương soi có diện tích bề mặt 0,4 m^2^ với độ dày lớp Ag 0,1 μm. Khối lượng riêng của Ag là 10,5 g/cm^3^. Biết hiệu suất của cả quá trình sản xuất là 84%. Có tối đa bao nhiêu chiếc gương soi được sản xuất ra? _(Chỉ làm tròn kết quả của phép tính cuối, kết quả được làm tròn đến hàng đơn vị)._',
                'ans': '864',
                'sol': (
                    '• Số mol saccharose: n~C12H22O11~ = 342 / 342 = 1 mol.\n'
                    '• Sơ đồ: C~12~H~22~O~11~ → C~6~H~12~O~6~ (glucose) + C~6~H~12~O~6~ (fructose) → 4Ag.\n'
                    '• Khối lượng Ag thu được (H = 84%): m~Ag~ = 1 × 4 × 108 × 0,84 = 362,88 gam.\n'
                    '• Thể tích lớp bạc trên 1 chiếc gương:\n'
                    '  S = 0,4 m^2^ = 4000 cm^2^; d = 0,1 μm = 10^-5^ cm ⇒ V~1 gương~ = 4000 × 10^-5^ = 0,04 cm^3^.\n'
                    '• Khối lượng bạc trên 1 chiếc gương: m~1 gương~ = V × D = 0,04 × 10,5 = 0,42 gam.\n'
                    '• Số chiếc gương tối đa sản xuất được = 362,88 / 0,42 = *864* chiếc.'
                ),
            },
            {
                'q': (
                    'Pin nhiên liệu methane hoạt động dựa trên phản ứng oxi hóa – khử giữa nhiên liệu methane với khí oxygen. Phản ứng xảy ra trong pin như sau:\n'
                    'CH~4~(g) + 2O~2~(g) → CO~2~(g) + 2H~2~O(l)\n'
                    'Một nhà máy sử dụng pin nhiên liệu methane cung cấp điện cho khu dân cư với hiệu suất là 65% (nghĩa là có 65% năng lượng của phản ứng chuyển hóa thành điện năng). Biết khu dân cư đó tiêu thụ 10000 kWh điện mỗi ngày. Khối lượng methane (kg) nhà máy sử dụng trong một ngày là bao nhiêu? _(Kết quả được làm tròn đến hàng đơn vị)._\n'
                    '_Cho biết: 1 kWh = 3,6.10^6^ J; pin nhiên liệu methane trên hoạt động trong điều kiện nhiệt độ gần với 25^o^C. Nhiệt tạo thành chuẩn ở 25^o^C của CH~4~(g); CO~2~(g); H~2~O(l) lần lượt là −74,8 kJ/mol; −393,5 kJ/mol; −285,5 kJ/mol._'
                ),
                'ans': '996',
                'sol': (
                    '• Biến thiên enthalpy chuẩn của phản ứng đốt cháy 1 mol CH~4~:\n'
                    '  Δ~r~H^o^~298~ = Δ~f~H^o^(CO~2~) + 2.Δ~f~H^o^(H~2~O) − Δ~f~H^o^(CH~4~)\n'
                    '  = (−393,5) + 2×(−285,5) − (−74,8) = −889,7 kJ/mol.\n'
                    '  (Mỗi mol CH~4~ phản ứng tỏa ra 889,7 kJ nhiệt lượng).\n'
                    '• Điện năng tiêu thụ mỗi ngày: A = 10000 × 3,6.10^6^ J = 3,6.10^7^ kJ.\n'
                    '• Tổng nhiệt lượng phản ứng cần cung cấp (H = 65%): Q = 3,6.10^7^ / 0,65 ≈ 55384615,38 kJ.\n'
                    '• Số mol CH~4~ cần dùng: n~CH4~ = 55384615,38 / 889,7 ≈ 62250,89 mol.\n'
                    '• Khối lượng CH~4~ cần dùng: m = 62250,89 × 16 / 1000 ≈ 996,01 kg ≈ *996* kg.'
                ),
            },
        ],
        'part4': [
            {
                'pts': '2,0 điểm',
                'q': (
                    'Viết các phương trình hóa học (ghi rõ điều kiện phản ứng nếu có):\n'
                    'a) Thủy phân cellulose trong môi trường acid, đun nóng.\n'
                    'b) Điều chế polyethylene.\n'
                    'c) Cho hỗn hợp gồm Fe và Cu vào dung dịch AgNO~3~ (dư).'
                ),
                'lines': 6,
                'sol': (
                    'a) (C~6~H~10~O~5~)~n~ + nH~2~O —(H^+^, t^o^)→ nC~6~H~12~O~6~ (glucose)\n'
                    'b) nCH~2~=CH~2~ —(t^o^, p, xt)→ (–CH~2~–CH~2~–)~n~\n'
                    'c) Thứ tự phản ứng xảy ra khi cho hỗn hợp Fe, Cu vào dung dịch AgNO~3~ dư:\n'
                    '   • Fe + 2AgNO~3~ → Fe(NO~3~)~2~ + 2Ag↓\n'
                    '   • Cu + 2AgNO~3~ → Cu(NO~3~)~2~ + 2Ag↓\n'
                    '   • Do AgNO~3~ dư nên tiếp tục oxi hóa Fe^2+^ thành Fe^3+^:\n'
                    '     Fe(NO~3~)~2~ + AgNO~3~ → Fe(NO~3~)~3~ + Ag↓\n'
                    '   (Hoặc viết gộp cho Fe với AgNO~3~ dư: Fe + 3AgNO~3~ → Fe(NO~3~)~3~ + 3Ag↓).'
                ),
            },
            {
                'pts': '0,5 điểm',
                'q': (
                    'Các chất X, Y, Z là đồng phân của nhau, có công thức phân tử là C~3~H~7~NO~2~.\n'
                    '• Chất X phản ứng với dung dịch NaOH, đun nóng thu được dung dịch chứa 1 muối của amino acid và 1 alcohol.\n'
                    '• Chất Y phản ứng với dung dịch NaOH, đun nóng nhẹ thu được dung dịch chứa 1 muối và có sủi bọt khí không màu, làm quỳ tím ẩm hóa xanh.\n'
                    '• Chất Z phản ứng với dung dịch NaOH vừa đủ thu được dung dịch chỉ chứa 1 muối của α-amino acid.\n'
                    'Xác định công thức cấu tạo của các chất X, Y, Z và viết các phương trình phản ứng xảy ra.'
                ),
                'lines': 6,
                'sol': (
                    '• X là ester của amino acid: *H~2~N–CH~2~–COOCH~3~* (methyl aminoacetate).\n'
                    '  PTHH: H~2~N–CH~2~–COOCH~3~ + NaOH —(t^o^)→ H~2~N–CH~2~–COONa + CH~3~OH.\n'
                    '• Y là muối ammonium của acid không no: *CH~2~=CH–COONH~4~* (ammonium acrylate).\n'
                    '  PTHH: CH~2~=CH–COONH~4~ + NaOH —(t^o^)→ CH~2~=CH–COONa + NH~3~↑ + H~2~O.\n'
                    '• Z là α-amino acid (alanine): *CH~3~–CH(NH~2~)–COOH*.\n'
                    '  PTHH: CH~3~–CH(NH~2~)–COOH + NaOH → CH~3~–CH(NH~2~)–COONa + H~2~O.'
                ),
            },
            {
                'pts': '0,5 điểm',
                'q': 'Polymer A trong suốt được sử dụng làm đồ chơi trẻ em, hộp đựng thực phẩm, vỏ đĩa CD, DVD... Trong công nghiệp sản xuất chất dẻo, polymer A được điều chế theo sơ đồ sau:',
                'img': 'QuocHoc_image10.png',
                'img_w': 11.5,
                'q_after': 'Từ 150 kg benzene và 48 m^3^ ethylene ở 25^o^C, 1 bar, với hiệu suất của mỗi quá trình (1), (2), (3) lần lượt là 65%, 70%, 60%, khối lượng polymer A thu được là bao nhiêu kg?',
                'lines': 5,
                'sol': (
                    '• Polymer A là polystyrene (PS), có phân tử khối mắt xích C~8~H~8~ là M = 104 g/mol.\n'
                    '• Số mol benzene: n~C6H6~ = 150 / 78 ≈ 1,9231 kmol.\n'
                    '• Số mol ethylene (ở 25^o^C, 1 bar, V~m~ = 24,79 L/mol): n~C2H4~ = 48 / 24,79 ≈ 1,9363 kmol.\n'
                    '• So sánh: n~C6H6~ < n~C2H4~ ⇒ tính lượng sản phẩm theo chất hết là benzene (150/78 kmol).\n'
                    '• Hiệu suất chung của cả quá trình: H = 65% × 70% × 60% = 27,3% = 0,273.\n'
                    '• Khối lượng polymer A (polystyrene) thu được:\n'
                    '  m~A~ = (150 / 78) × 104 × 0,273 = *54,6 kg*.'
                ),
            },
        ],
    },

    # --------------------------------------------------------------------------
    # ĐỀ 3: THPT HAI BÀ TRƯNG (Mã đề 132)
    # --------------------------------------------------------------------------
    {
        'stem': 'De_Kiem_Tra_CK1_Hoa_12_HaiBaTrung_Ma132',
        'school': 'TRƯỜNG THPT HAI BÀ TRƯNG - TP HUẾ',
        'exam_title': 'KIỂM TRA CUỐI KÌ I - NĂM HỌC 2025 - 2026',
        'duration': '45 phút',
        'code': '132',
        'num_pages': '04',
        'atomic_masses': 'H = 1; C = 12; N = 14; O = 16; Na = 23; Cl = 35,5',
        'p1_title': 'PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).',
        'p2_title': 'PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).',
        'p3_title': 'PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (2,0 điểm).',
        'p4_title': 'PHẦN IV. Tự luận (3,0 điểm).',
        'part1': [
            {
                'q': 'Khi pin Galvani Cu–Ag hoạt động thì nồng độ',
                'opts': [
                    'Ag^+^ giảm, Cu^2+^ giảm.',
                    'Ag^+^ tăng, Cu^2+^ tăng.',
                    'Ag^+^ giảm, Cu^2+^ tăng.',
                    'Ag^+^ tăng, Cu^2+^ giảm.',
                ],
                'ans': 'C',
                'sol': 'Phản ứng xảy ra trong pin Cu–Ag là: Cu + 2Ag^+^ → Cu^2+^ + 2Ag. Do đó khi pin hoạt động, nồng độ ion *Ag^+^ giảm*, còn nồng độ ion *Cu^2+^ tăng*.',
            },
            {
                'q': (
                    'Cho các phát biểu sau:\n'
                    '(1) Glutamic acid có tính chất lưỡng tính.\n'
                    '(2) Protein dạng hình cầu có thể tan trong nước tạo dung dịch keo.\n'
                    '(3) Trong phân tử protein luôn chứa liên kết peptide.\n'
                    '(4) Thực hiện phản ứng trùng ngưng các amino acid đều thu được peptide.\n'
                    '(5) Protein phản ứng với dung dịch HNO~3~ tạo hợp chất rắn có màu tím.\n'
                    'Số phát biểu *sai* là'
                ),
                'opts': ['1.', '3.', '2.', '4.'],
                'ans': 'C',
                'sol': (
                    '• (1), (2), (3) đều đúng.\n'
                    '• (4) Sai: Chỉ trùng ngưng các *α-amino acid* mới thu được peptide (còn các ω-amino acid như 6-aminohexanoic acid trùng ngưng tạo nylon-6).\n'
                    '• (5) Sai: Protein phản ứng với dung dịch HNO~3~ đặc tạo sản phẩm rắn có *màu vàng* (phản ứng với Cu(OH)~2~/OH^-^ mới cho màu tím).\n'
                    '⇒ Có *2* phát biểu sai.'
                ),
            },
            {
                'q': 'Protein là hợp chất cao phân tử được hình thành từ một hay nhiều chuỗi polypeptide. Protein không chỉ là vật liệu xây dựng cơ thể mà còn là nhà điều phối mọi hoạt động sống, từ tạo cơ bắp, tóc, da, xương đến hệ miễn dịch và cân bằng dịch thể, là nền tảng cho sự phát triển và duy trì sự sống. Thiếu protein là thiếu sức sống và tiềm ẩn nhiều bệnh tật. Liên kết peptide trong phân tử protein bị thủy phân trong môi trường acid, base hoặc nhờ xúc tác enzyme. Khi thủy phân hoàn toàn 500 gam protein X thì thu được 178 gam alanine. Nếu phân tử khối của X là 50000 amu thì số mắt xích alanine trong phân tử X là bao nhiêu?',
                'opts': ['100.', '300.', '400.', '200.'],
                'ans': 'D',
                'sol': (
                    '• Số mol protein X: n~X~ = 500 / 50000 = 0,01 mol.\n'
                    '• Số mol alanine (M = 89): n~Ala~ = 178 / 89 = 2 mol.\n'
                    '• Số mắt xích alanine có trong 1 phân tử X = n~Ala~ / n~X~ = 2 / 0,01 = *200*.'
                ),
            },
            {
                'q': 'Ethyl acetate chủ yếu được dùng làm dung môi trong nhiều ngành công nghiệp. Công thức hóa học của ethyl acetate là',
                'opts': ['CH~3~COOC~2~H~5~.', 'C~2~H~5~COOC~2~H~5~.', 'C~2~H~5~COOCH~3~.', 'HCOOC~2~H~5~.'],
                'ans': 'A',
                'sol': 'Ethyl acetate được tạo từ acetic acid (CH~3~COOH) và ethanol (C~2~H~5~OH) nên có công thức là *CH~3~COOC~2~H~5~*.',
            },
            {
                'q': 'Dãy nào sau đây gồm các polymer dùng làm chất dẻo?',
                'opts': [
                    'Polybuta-1,3-diene; poly(vinyl chloride); poly(methyl methacrylate).',
                    'Polystyrene; nylon-6,6; polyethylene.',
                    'Polyethylene; poly(vinyl chloride); poly(methyl methacrylate).',
                    'Nylon-6; cellulose triacetate; poly(phenol formaldehyde).',
                ],
                'ans': 'C',
                'sol': (
                    '• C gồm PE, PVC, PMMA đều là vật liệu chất dẻo phổ biến.\n'
                    '• Loại A (polybuta-1,3-diene là cao su), B (nylon-6,6 là tơ), D (nylon-6, cellulose triacetate là tơ).'
                ),
            },
            {
                'q': (
                    'Có các phát biểu sau:\n'
                    '(1) Xà phòng và chất giặt rửa tổng hợp làm sạch các vết bẩn nhờ vào các phản ứng hóa học.\n'
                    '(2) Xà phòng và chất giặt rửa tổng hợp đều có cấu tạo chung gồm 2 phần: đầu ưa nước và đuôi kị nước.\n'
                    '(3) Đuôi kị nước của xà phòng hay chất giặt rửa hướng về phía nước để chúng có thể bị rửa trôi.\n'
                    '(4) Phản ứng thủy phân chất béo trong môi trường kiềm (NaOH, KOH, …) còn được gọi là phản ứng xà phòng hóa.\n'
                    '(5) Một số chất giặt rửa tổng hợp khó bị phân hủy sinh học, gây ô nhiễm môi trường.\n'
                    'Số phát biểu đúng là'
                ),
                'opts': ['3.', '1.', '4.', '2.'],
                'ans': 'A',
                'sol': (
                    '• (1) Sai: Xà phòng và chất giặt rửa làm sạch vết bẩn nhờ cơ chế vật lí (hòa tan/nhũ tương hóa dầu mỡ bằng đuôi kị nước và kéo trôi nhờ đầu ưa nước), không phải phản ứng hóa học.\n'
                    '• (2), (4), (5) Đúng.\n'
                    '• (3) Sai: *Đầu ưa nước* hướng về phía nước, còn đuôi kị nước quay vào vết bẩn dầu mỡ.\n'
                    '⇒ Có *3* phát biểu đúng.'
                ),
            },
            {
                'q': 'Polymer được tổng hợp bằng phản ứng trùng ngưng là',
                'opts': [
                    'poly(ethylene terephthalate).',
                    'poly(methyl methacrylate).',
                    'polystyrene.',
                    'polyacrylonitrile.',
                ],
                'ans': 'A',
                'sol': 'Poly(ethylene terephthalate) (PET) được điều chế bằng phản ứng trùng ngưng giữa terephthalic acid và ethylene glycol. Các polymer còn lại (PMMA, PS, PAN) đều điều chế bằng phản ứng trùng hợp.',
            },
            {
                'q': 'Phát biểu nào sau đây là *đúng*?',
                'opts': [
                    'Trong môi trường acid mạnh, glycine tồn tại chủ yếu ở dạng anion.',
                    'Amino acid thuộc loại hợp chất hữu cơ tạp chức.',
                    'Ở nhiệt độ thường, các amino acid đều là chất lỏng.',
                    'Các amino acid thiên nhiên hầu hết là các β-amino acid.',
                ],
                'ans': 'B',
                'sol': (
                    '• A sai (tồn tại chủ yếu ở dạng cation Cl^-^ H~3~N^+^–CH~2~–COOH).\n'
                    '• B đúng (chứa đồng thời nhóm –NH~2~ và –COOH).\n'
                    '• C sai (ở điều kiện thường là chất rắn kết tinh).\n'
                    '• D sai (hầu hết là các *α-amino acid*).'
                ),
            },
            {
                'q': 'Trong điều kiện thích hợp, glucose lên men tạo thành khí CO~2~ và',
                'opts': ['HCOOH.', 'C~2~H~5~OH.', 'CH~3~CHO.', 'CH~3~COOH.'],
                'ans': 'B',
                'sol': 'Phản ứng lên men rượu của glucose: C~6~H~12~O~6~ —(enzyme)→ 2*C~2~H~5~OH* + 2CO~2~↑.',
            },
            {
                'q': 'Tên gọi của hợp chất CH~3~–CH~2~–NH–CH~3~ là',
                'opts': ['N-methylethylamine.', 'methylethanamine.', 'methylethylamine.', 'ethylmethylamine.'],
                'ans': 'D',
                'sol': 'Theo danh pháp gốc – chức, đọc tên các gốc hydrocarbon theo thứ tự bảng chữ cái (ethyl trước methyl) + amine ⇒ *ethylmethylamine*. (Tên thay thế chuẩn là _N_-methylethanamine).',
            },
            {
                'q': 'Phân tử saccharose được tạo bởi',
                'opts': [
                    'Hai gốc α-glucose.',
                    '1 gốc β-glucose và 1 gốc β-fructose.',
                    '1 gốc β-glucose và 1 gốc α-fructose.',
                    '1 gốc α-glucose và 1 gốc β-fructose.',
                ],
                'ans': 'D',
                'sol': 'Phân tử saccharose gồm 1 đơn vị *α-glucose* liên kết với 1 đơn vị *β-fructose* qua liên kết α-1,2-glycoside.',
            },
            {
                'q': 'Phát biểu nào sau đây là *đúng*?',
                'opts': [
                    'Hầu hết polymer là những chất rắn, không bay hơi, tan trong các dung môi thông thường.',
                    'Cao su buna có tính đàn hồi và độ bền kém hơn cao su thiên nhiên.',
                    'Cao su lưu hóa, amylose có cấu trúc mạch không phân nhánh.',
                    'Cao su thiên nhiên có tính dẫn điện rất tốt.',
                ],
                'ans': 'B',
                'sol': (
                    '• A sai vì hầu hết polymer *không tan* trong nước và các dung môi thông thường.\n'
                    '• B đúng: Cao su buna có tính đàn hồi và độ bền kém hơn cao su thiên nhiên.\n'
                    '• C sai vì cao su lưu hóa có cấu trúc *mạng không gian*.\n'
                    '• D sai vì cao su thiên nhiên *cách điện* (không dẫn điện).'
                ),
            },
        ],
        'part2': [
            {
                'q': 'Pin Galvani Zn–Cu gồm một điện cực zinc và một điện cực copper được nối với nhau bởi cầu muối (chứa dung dịch KCl bão hòa) như hình bên. Biết: E^o^~Zn^2+^/Zn~ = −0,76 V; E^o^~Cu^2+^/Cu~ = 0,34 V.',
                'img': 'HaiBaTrung_image1.png',
                'img_w': 7.5,
                'stmts': {
                    'a': ('Cực dương là kim loại Cu được nhúng vào dung dịch CuSO~4~.', True),
                    'b': ('Khi pin hoạt động, năng lượng được chuyển đổi từ nhiệt năng thành điện năng.', False),
                    'c': ('Biết sức điện động chuẩn của pin Cu–Ag là 0,46 V thì sức điện động chuẩn của pin Zn–Ag là 1,65 V.', False),
                    'd': ('Điện cực âm xảy ra quá trình oxi hóa Zn, điện cực dương xảy ra quá trình khử ion Cu^2+^.', True),
                },
                'sol': (
                    '• a) Đúng: E^o^(Cu^2+^/Cu) > E^o^(Zn^2+^/Zn) nên Cu/CuSO~4~ là cực dương (cathode).\n'
                    '• b) Sai: Pin điện hóa chuyển đổi *hóa năng* (năng lượng của phản ứng hóa học) thành điện năng.\n'
                    '• c) Sai: E^o^~pin(Zn–Cu)~ = 0,34 − (−0,76) = 1,10 V ⇒ E^o^~pin(Zn–Ag)~ = 1,10 + 0,46 = *1,56 V* (không phải 1,65 V).\n'
                    '• d) Đúng: Tại anode (−): Zn → Zn^2+^ + 2e (oxi hóa); tại cathode (+): Cu^2+^ + 2e → Cu (khử).'
                ),
            },
            {
                'q': (
                    'Tơ capron là polymer có nhiều ứng dụng trong ngành may mặc, ngoài ra nó còn được sử dụng làm dây cáp, đan lưới, chế tạo các chi tiết máy… Một quy trình sản xuất tơ capron từ cyclohexanol được thực hiện theo sơ đồ sau:\n'
                    'Cyclohexanol —(1)→ Cyclohexanone —(2)→ Caprolactam —(3)→ Tơ capron'
                ),
                'stmts': {
                    'a': ('Tơ capron có thể bị thủy phân cắt mạch trong môi trường acid với điều kiện nhiệt độ thích hợp.', True),
                    'b': ('Tơ capron thuộc loại tơ polypeptide, có tính dai, bền, óng mượt, thấm nước tốt.', False),
                    'c': ('Nếu hiệu suất quá trình chuyển hóa từ cyclohexanol đến tơ capron là 80%, thì cứ 1 tấn cyclohexanol thu được 0,92 tấn tơ capron.', False),
                    'd': ('Phản ứng (3) là phản ứng trùng hợp.', True),
                },
                'sol': (
                    '• a) Đúng: Tơ capron có nhóm –CO–NH– nên bị thủy phân cắt mạch trong môi trường acid hoặc kiềm đun nóng.\n'
                    '• b) Sai: Tơ capron thuộc loại *tơ polyamide* (không phải tơ polypeptide) và *ít thấm nước*.\n'
                    '• c) Sai: Bảo toàn khung vòng 6C: C~6~H~11~OH (M = 100) → mắt xích tơ capron (–NH–[CH~2~]~5~–CO–, M = 113).\n'
                    '  Với H = 80%: m~tơ capron~ = (1 / 100) × 113 × 0,80 = *0,904 tấn* (không phải 0,92 tấn).\n'
                    '• d) Đúng: Phản ứng (3) là phản ứng *trùng hợp mở vòng* caprolactam.'
                ),
            },
        ],
        'part3': [
            {
                'q': 'Cho 15 gam aminoacetic acid tác dụng vừa đủ với dung dịch HCl thu được _m_ gam muối. Giá trị của _m_ bằng bao nhiêu?',
                'ans': '22,3',
                'sol': (
                    '• PTHH: H~2~N–CH~2~–COOH + HCl → ClH~3~N–CH~2~–COOH.\n'
                    '• Số mol glycine (M = 75): n~Gly~ = 15 / 75 = 0,2 mol.\n'
                    '• Khối lượng muối (M = 111,5): m = 0,2 × 111,5 = *22,3* gam.'
                ),
            },
            {
                'q': 'Thuật ngữ 3R bao gồm _Reduce_ (tiết giảm), _Reuse_ (tái sử dụng) và _Recycle_ (tái chế) nhằm hạn chế rác thải (trong đó chủ yếu là vật liệu polymer). Xét các chất dẻo PVC, PP và PS, hãy cho biết số lượng chất dẻo có khả năng tái chế theo công nghệ phổ biến hiện nay?',
                'ans': '3',
                'sol': 'Cả *3* chất dẻo PVC (mã số 3), PP (mã số 5) và PS (mã số 6) đều thuộc 6 loại polymer nhiệt dẻo phổ biến có mã nhận diện và khả năng tái chế.',
            },
            {
                'q': 'Cho các cặp oxi hóa – khử và thế điện cực chuẩn tương ứng sau:',
                'table': [
                    ['Cặp oxi hóa – khử', 'Na^+^/Na', 'Ca^2+^/Ca', 'Ni^2+^/Ni', 'Au^3+^/Au', 'Zn^2+^/Zn'],
                    ['Thế điện cực chuẩn (V)', '−2,71', '−2,87', '−0,25', '1,50', '−0,76'],
                ],
                'q_after': 'Trong các kim loại Na, Ca, Ni, Au có bao nhiêu kim loại có tính khử mạnh hơn kim loại Zn?',
                'ans': '2',
                'sol': 'Kim loại có tính khử mạnh hơn Zn phải có E^o^(M^n+^/M) < E^o^(Zn^2+^/Zn) = −0,76 V. Các kim loại thỏa mãn là *Na* (−2,71 V) và *Ca* (−2,87 V) ⇒ có *2* kim loại.',
            },
            {
                'q': 'Ethanol có thể được sản xuất từ cellulose hoặc tinh bột, nó được dùng để sản xuất xăng E5 (xăng chứa 5% ethanol về thể tích). Lượng ethanol thu được từ 1 tấn mùn cưa (chứa 50% cellulose, phần còn lại là chất trơ) có thể dùng để pha chế bao nhiêu lít xăng E5? Biết hiệu suất quá trình sản xuất ethanol từ cellulose là 60% và ethanol có khối lượng riêng là 0,8 g/mL. _(Kết quả làm tròn đến hàng đơn vị)._',
                'ans': '4259',
                'sol': (
                    '• Khối lượng cellulose = 1000 × 50% = 500 kg.\n'
                    '• Sơ đồ: (C~6~H~10~O~5~)~n~ (162n) → 2n C~2~H~5~OH (92n).\n'
                    '• Khối lượng ethanol thu được (H = 60%): m~C2H5OH~ = 500 × (92 / 162) × 0,60 ≈ 170,3704 kg.\n'
                    '• Thể tích ethanol nguyên chất: V~C2H5OH~ = 170,3704 / 0,8 ≈ 212,963 lít.\n'
                    '• Thể tích xăng E5 (chứa 5% ethanol): V~E5~ = 212,963 / 0,05 = 4259,26 lít ≈ *4259* lít.'
                ),
            },
        ],
        'part4': [
            {
                'pts': '1,0 điểm',
                'q': (
                    'Cho pin điện hóa tạo bởi hai cặp oxi hóa – khử ở điều kiện chuẩn: Pb^2+^/Pb và Zn^2+^/Zn với thế điện cực chuẩn tương ứng là −0,13 V và −0,76 V.\n'
                    'a) Xác định anode, cathode của pin điện.\n'
                    'b) Viết quá trình xảy ra ở mỗi điện cực và phương trình hóa học của phản ứng xảy ra khi pin hoạt động.'
                ),
                'lines': 5,
                'sol': (
                    'a) Vì E^o^(Zn^2+^/Zn) = −0,76 V < E^o^(Pb^2+^/Pb) = −0,13 V nên:\n'
                    '   • Anode (cực âm): điện cực Zn (Zn/Zn^2+^).\n'
                    '   • Cathode (cực dương): điện cực Pb (Pb/Pb^2+^).\n'
                    'b) Quá trình xảy ra tại các điện cực:\n'
                    '   • Tại anode (−): xảy ra quá trình oxi hóa Zn: Zn → Zn^2+^ + 2e.\n'
                    '   • Tại cathode (+): xảy ra quá trình khử Pb^2+^: Pb^2+^ + 2e → Pb.\n'
                    '   • Phương trình hóa học của phản ứng trong pin: Zn(s) + Pb^2+^(aq) → Zn^2+^(aq) + Pb(s).'
                ),
            },
            {
                'pts': '1,0 điểm',
                'q': (
                    'Bạn có bao giờ tự hỏi, vị ngọt ngào của kẹo táo, hương thơm nồng nàn của nước hoa hay mùi chuối chín dịu dàng trong bánh kẹo đến từ đâu? Đó chính là hương thơm diệu kỳ của ester được tạo ra từ sự kết hợp tinh tế giữa carboxylic acid và alcohol. Isoamyl acetate có mùi thơm đặc trưng của chuối chín nên còn được gọi là dầu chuối. Khi đun nóng hỗn hợp gồm 16,2 gam acetic acid và 14,96 gam isoamyl alcohol (CH~3~)~2~CHCH~2~CH~2~OH với xúc tác là H~2~SO~4~ đặc, sau phản ứng thu được 14,16 gam dầu chuối.\n'
                    'a) Viết phương trình phản ứng tạo dầu chuối.\n'
                    'b) Tính hiệu suất của phản ứng điều chế dầu chuối trên.'
                ),
                'lines': 5,
                'sol': (
                    'a) Phương trình hóa học:\n'
                    '   CH~3~COOH + (CH~3~)~2~CHCH~2~CH~2~OH ⇌ (H~2~SO~4~ đặc, t^o^) CH~3~COOCH~2~CH~2~CH(CH~3~)~2~ + H~2~O.\n'
                    'b) Tính hiệu suất:\n'
                    '   • n~CH3COOH~ = 16,2 / 60 = 0,27 mol.\n'
                    '   • n~isoamyl alcohol~ = 14,96 / 88 = 0,17 mol.\n'
                    '   • Do n~alcohol~ < n~acid~ nên hiệu suất tính theo isoamyl alcohol (0,17 mol).\n'
                    '   • Khối lượng isoamyl acetate (M = 130) theo lí thuyết: m~LT~ = 0,17 × 130 = 22,1 gam.\n'
                    '   • Hiệu suất phản ứng: H = (14,16 / 22,1) × 100% ≈ *64,1%*.'
                ),
            },
            {
                'pts': '1,0 điểm',
                'q': (
                    'Poly(vinyl chloride) viết tắt là PVC không chỉ là một loại nhựa thông thường, mà còn là vật liệu đa năng, bền bỉ, chống cháy, cách điện tuyệt vời và chống ăn mòn hiệu quả. Trong công nghiệp, PVC dùng làm chất dẻo được sản xuất từ ethylene với hiệu suất giả định cho từng bước theo sơ đồ sau:\n'
                    'C~2~H~4~ —(1, H = 85%)→ C~2~H~4~Cl~2~ —(2, H = 68%)→ CH~2~=CHCl —(3, H = 79%)→ PVC\n'
                    'Để sản xuất 1,2 tấn PVC thì cần bao nhiêu tấn ethylene theo sơ đồ trên?'
                ),
                'lines': 5,
                'sol': (
                    '• Hiệu suất chung của cả quá trình: H = 85% × 68% × 79% = 0,85 × 0,68 × 0,79 = 0,45662.\n'
                    '• Tỉ lệ bảo toàn nguyên tử C: nC~2~H~4~ (28n) → (–CH~2~–CHCl–)~n~ (62,5n).\n'
                    '• Khối lượng ethylene cần dùng để sản xuất 1,2 tấn PVC:\n'
                    '  m~C2H4~ = 1,2 × (28 / 62,5) / 0,45662 ≈ 1,1774 tấn ≈ *1,18 tấn*.'
                ),
            },
        ],
    },

    # --------------------------------------------------------------------------
    # ĐỀ 4: THPT NGUYỄN TRƯỜNG TỘ (Mã đề 101)
    # --------------------------------------------------------------------------
    {
        'stem': 'De_Kiem_Tra_CK1_Hoa_12_NguyenTruongTo_Ma101',
        'school': 'TRƯỜNG THPT NGUYỄN TRƯỜNG TỘ - TP HUẾ',
        'exam_title': 'ĐỀ KIỂM TRA HỌC KỲ I - NĂM HỌC 2025 - 2026',
        'duration': '50 phút',
        'code': '101',
        'num_pages': '04',
        'atomic_masses': 'H = 1; C = 12; N = 14; O = 16; Cl = 35,5',
        'p1_title': 'PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (4,0 điểm).',
        'p2_title': 'PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).',
        'p3_title': 'PHẦN III. Câu hỏi trắc nghiệm yêu cầu trả lời ngắn (1,0 điểm).',
        'p4_title': 'PHẦN IV. Tự luận (3,0 điểm, mỗi câu 0,5 điểm).',
        'part1': [
            {
                'q': 'Trong phân tử amylopectin các mắt xích ở mạch nhánh và mạch chính liên kết với nhau bằng liên kết nào?',
                'opts': ['β-1,4-glycoside.', 'β-1,6-glycoside.', 'α-1,6-glycoside.', 'α-1,4-glycoside.'],
                'ans': 'C',
                'sol': 'Trong amylopectin, các đơn vị α-glucose trên cùng một mạch nối bằng liên kết α-1,4-glycoside, còn tại điểm phân nhánh nối bằng liên kết *α-1,6-glycoside*.',
            },
            {
                'q': 'Thuốc thử được dùng để phân biệt Gly-Ala-Gly với Gly-Ala là',
                'opts': ['Dung dịch NaOH.', 'Quỳ tím.', 'Dung dịch NaCl.', 'Cu(OH)~2~ / OH^-^.'],
                'ans': 'D',
                'sol': 'Gly-Ala-Gly là tripeptide (có 2 liên kết peptide) nên tác dụng với *Cu(OH)~2~/OH^-^* tạo phức màu tím đặc trưng (phản ứng biuret), còn dipeptide Gly-Ala không có phản ứng này.',
            },
            {
                'q': 'Cho dãy các chất: C~2~H~5~NH~2~, CH~3~NH~2~, CH~3~COOH, CH~3~–NH–CH~3~. Số chất trong dãy phản ứng với HCl trong dung dịch là',
                'opts': ['4.', '1.', '3.', '2.'],
                'ans': 'C',
                'sol': '3 amine (*C~2~H~5~NH~2~*, *CH~3~NH~2~*, *CH~3~–NH–CH~3~*) đều có tính base nên tác dụng với dung dịch HCl. CH~3~COOH là acid nên không phản ứng với HCl. ⇒ Có *3* chất.',
            },
            {
                'q': 'Đường saccharose (đường mía) thuộc loại saccharide nào?',
                'opts': ['polysaccharide.', 'monosaccharide.', 'oligosaccharide.', 'disaccharide.'],
                'ans': 'D',
                'sol': 'Saccharose (C~12~H~22~O~11~) cấu tạo từ 2 đơn vị monosaccharide (α-glucose và β-fructose) nên thuộc loại *disaccharide*.',
            },
            {
                'q': 'Tơ nitron dai, bền với nhiệt, giữ nhiệt tốt, thường được dùng để dệt vải và may quần áo ấm. Trùng hợp chất nào sau đây tạo thành polymer dùng để sản xuất tơ nitron?',
                'opts': [
                    'H~2~N–[CH~2~]~5~–COOH.',
                    'CH~2~=CH–CH~3~.',
                    'H~2~N–[CH~2~]~6~–NH~2~.',
                    'CH~2~=CH–CN.',
                ],
                'ans': 'D',
                'sol': 'Tơ nitron (olon) là polyacrylonitrile, được tổng hợp từ phản ứng trùng hợp vinyl cyanide (acrylonitrile): *CH~2~=CH–CN*.',
            },
            {
                'q': 'Phát biểu nào sau đây là đúng khi nói về pin Galvani?',
                'opts': [
                    'Anode là điện cực dương.',
                    'Dòng electron di chuyển từ cathode sang anode.',
                    'Cathode là điện cực âm.',
                    'Ở điện cực âm xảy ra quá trình oxi hóa.',
                ],
                'ans': 'D',
                'sol': 'Trong pin Galvani: anode là điện cực âm (xảy ra quá trình *oxi hóa*), cathode là điện cực dương (xảy ra quá trình khử), dòng electron đi từ anode sang cathode.',
            },
            {
                'q': 'Hợp chất nào dưới đây được sử dụng làm xà phòng?',
                'opts': [
                    'CH~3~(CH~2~)~5~O(CH~2~)~5~CH~3~.',
                    'CH~3~COONa.',
                    'CH~3~(CH~2~)~12~COONa.',
                    'CH~3~(CH~2~)~12~COOCH~3~.',
                ],
                'ans': 'C',
                'sol': 'Xà phòng là muối sodium hoặc potassium của acid béo mạch dài (thường 12–18 C) ⇒ *CH~3~(CH~2~)~12~COONa* (sodium myristate, C~13~H~27~COONa).',
            },
            {
                'q': 'Glucose và fructose hòa tan Cu(OH)~2~ ở nhiệt độ thường tạo dung dịch xanh lam. Trong phản ứng này đã thể hiện tính chất của loại nhóm chức nào của glucose và fructose?',
                'opts': [
                    'Tính chất aldehyde.',
                    'Tính chất ketone.',
                    'Tính chất polyalcohol.',
                    'Tính chất nhóm –OH hemiacetal.',
                ],
                'ans': 'C',
                'sol': 'Glucose và fructose đều có nhiều nhóm –OH gắn ở các nguyên tử carbon kề nhau nên hòa tan được Cu(OH)~2~ ở nhiệt độ thường tạo phức xanh lam — đây là *tính chất của polyalcohol*.',
            },
            {
                'q': (
                    'Cho các phát biểu sau:\n'
                    '(1) Trong tất cả các phân tử peptide, amino acid đầu C phải chứa nhóm –NH~2~.\n'
                    '(2) Glutamic acid được dùng làm thuốc hỗ trợ thần kinh.\n'
                    '(3) H~2~N–CH~2~–CO–NH–CH~2~–CH~2~–COOH là một dipeptide.\n'
                    '(4) Liên kết của nhóm CO với nhóm NH giữa hai đơn vị amino acid được gọi là liên kết peptide.\n'
                    'Số phát biểu đúng là'
                ),
                'opts': ['3.', '1.', '4.', '2.'],
                'ans': 'B',
                'sol': (
                    '• (1) Sai: Amino acid đầu C chứa nhóm *–COOH* (đầu N mới chứa nhóm –NH~2~).\n'
                    '• (2) Đúng: Glutamic acid là thuốc hỗ trợ thần kinh (và muối monosodium glutamate làm mì chính).\n'
                    '• (3) Sai: Gốc –NH–CH~2~–CH~2~–COOH xuất phát từ β-amino acid (không phải α-amino acid) nên hợp chất này không phải dipeptide.\n'
                    '• (4) Sai: Phải là liên kết giữa hai đơn vị *α-amino acid*.\n'
                    '⇒ Chỉ có *1* phát biểu đúng.'
                ),
            },
            {
                'q': 'Một số ester có mùi thơm, không độc, được dùng làm chất tạo mùi hương trong công nghiệp thực phẩm, mỹ phẩm. Benzyl acetate có mùi thơm của loại hoa (quả) nào sau đây?',
                'opts': ['Chuối chín.', 'Dứa chín.', 'Hoa hồng.', 'Hoa nhài.'],
                'ans': 'D',
                'sol': 'Benzyl acetate (CH~3~COOCH~2~C~6~H~5~) có mùi thơm đặc trưng của *hoa nhài*. (Chuối chín: isoamyl acetate; dứa chín: ethyl butyrate; hoa hồng: geranyl acetate).',
            },
            {
                'q': 'Hình dưới đây là ký hiệu của 6 polymer nhiệt dẻo phổ biến có thể tái chế:',
                'img': 'NguyenTruongTo_image18.png',
                'img_w': 12.0,
                'q_after': 'Các ký hiệu này thường được in trên bao bì, vỏ hộp, đồ dùng,... để giúp nhận biết vật liệu polymer cũng như thuận lợi cho việc thu gom, tái chế. Polymer có ký hiệu số 3 được điều chế bằng phản ứng trùng hợp monomer nào dưới đây?',
                'opts': ['CH~2~=CH~2~.', 'CH~2~=CH–C~6~H~5~.', 'CH~2~=CH–Cl.', 'CH~2~=CH–CH~3~.'],
                'ans': 'C',
                'sol': 'Polymer có ký hiệu số 3 là *PVC* (poly(vinyl chloride)), được điều chế bằng phản ứng trùng hợp vinyl chloride (*CH~2~=CH–Cl*).',
            },
            {
                'q': 'Cho biết giá trị thế điện cực chuẩn của các cặp oxi hóa – khử sau:',
                'table': [
                    ['Cặp oxi hóa – khử', 'Mg^2+^/Mg', 'Al^3+^/Al', 'Zn^2+^/Zn', 'Fe^2+^/Fe', 'Cu^2+^/Cu', 'Fe^3+^/Fe^2+^'],
                    ['E^o^~oxh/kh~ (V)', '−2,356', '−1,676', '−0,763', '−0,440', '0,340', '0,771'],
                ],
                'q_after': 'Kim loại nào sau đây khi lấy dư chỉ khử được Fe^3+^ trong dung dịch Fe(NO~3~)~3~ thành Fe^2+^?',
                'opts': ['Cu.', 'Al.', 'Mg.', 'Zn.'],
                'ans': 'A',
                'sol': 'Để kim loại dư chỉ khử Fe^3+^ về Fe^2+^ mà không khử tiếp Fe^2+^ về Fe, thế điện cực chuẩn phải thỏa mãn: E^o^(Fe^2+^/Fe) < E^o^(M^n+^/M) < E^o^(Fe^3+^/Fe^2+^) ⇔ −0,440 < E^o^ < 0,771 ⇒ Kim loại đó là *Cu* (0,340 V).',
            },
            {
                'q': 'Polymer nào sau đây được điều chế bằng phản ứng trùng ngưng?',
                'opts': [
                    'Poly(methyl methacrylate).',
                    'Polyethylene.',
                    'Polybutadiene.',
                    'Poly(phenol formaldehyde).',
                ],
                'ans': 'D',
                'sol': '*Poly(phenol formaldehyde)* được điều chế bằng phản ứng trùng ngưng giữa phenol và formaldehyde (giải phóng H~2~O). Các polymer A, B, C đều điều chế bằng phản ứng trùng hợp.',
            },
            {
                'q': 'Nhận xét về tính chất vật lí chung của polymer nào dưới đây *không đúng*?',
                'opts': [
                    'Một số polymer không nóng chảy khi đun mà bị phân hủy, gọi là chất nhiệt rắn.',
                    'Hầu hết là những chất rắn, không bay hơi, không có nhiệt độ nóng chảy xác định.',
                    'Khi nóng chảy, đa số polymer cho chất lỏng nhớt, để nguội sẽ rắn lại gọi là chất nhiệt dẻo.',
                    'Polymer không tan trong nước và trong bất kỳ dung môi nào.',
                ],
                'ans': 'D',
                'sol': 'D sai vì tuy hầu hết polymer không tan trong nước và các dung môi thông thường, nhưng một số polymer *có thể tan trong dung môi hữu cơ thích hợp* (ví dụ polystyrene tan trong benzene/toluene, cao su thiên nhiên tan trong xăng/benzene).',
            },
            {
                'q': 'Khối lượng của một đoạn mạch nylon-6,6 là 27346 amu và của một đoạn mạch capron (nylon-6) là 17176 amu. Số lượng mắt xích trong đoạn mạch nylon-6,6 và capron nêu trên lần lượt là',
                'opts': ['113 và 152.', '121 và 114.', '113 và 114.', '121 và 152.'],
                'ans': 'D',
                'sol': (
                    '• Mắt xích nylon-6,6 (–HN–[CH~2~]~6~–NH–CO–[CH~2~]~4~–CO–) có M = 226 ⇒ số mắt xích = 27346 / 226 = *121*.\n'
                    '• Mắt xích capron (–HN–[CH~2~]~5~–CO–) có M = 113 ⇒ số mắt xích = 17176 / 113 = *152*.'
                ),
            },
            {
                'q': 'Amino acid X có phân tử khối bằng 89. Tên gọi của X là',
                'opts': ['Lysine.', 'Valine.', 'Alanine.', 'Glycine.'],
                'ans': 'C',
                'sol': 'Phân tử khối các amino acid quen thuộc: Glycine = 75, *Alanine = 89*, Valine = 117, Lysine = 146 ⇒ X là *Alanine*.',
            },
        ],
        'part2': [
            {
                'q': 'Lysine đóng vai trò chính trong quá trình tổng hợp protein, sản xuất hormone, enzyme và hấp thụ calcium. Ngoài ra, lysine còn giúp sản xuất năng lượng, hệ miễn dịch, collagen và elastin. Cho công thức khung của lysine như sau:',
                'img': 'NguyenTruongTo_image27.png',
                'img_w': 5.8,
                'stmts': {
                    'a': ('Phân tử khối lysine là 146.', True),
                    'b': ('Dung dịch lysine làm quỳ tím hóa xanh.', True),
                    'c': ('Cơ thể không tự tổng hợp được lysine, nên cần bổ sung qua chế độ ăn uống từ các thực phẩm giàu protein như thịt, cá, sữa và trứng. Cần dự trữ thực phẩm trong tủ lạnh 48 giờ ở nhiệt độ 4^o^C hoặc trong tủ đông 15 ngày ở nhiệt độ −20^o^C để hàm lượng lysine tăng.', False),
                    'd': ('Dưới tác dụng của điện trường ở pH = 6, lysine không dịch chuyển.', False),
                },
                'sol': (
                    '• a) Đúng: Lysine có CTCT H~2~N–[CH~2~]~4~–CH(NH~2~)–COOH (C~6~H~14~N~2~O~2~) ⇒ M = 146.\n'
                    '• b) Đúng: Phân tử có 2 nhóm –NH~2~ và 1 nhóm –COOH nên dung dịch có tính base, làm quỳ tím hóa xanh.\n'
                    '• c) Sai: Bảo quản lạnh/đông giúp hạn chế vi khuẩn phân hủy, duy trì chất lượng dinh dưỡng chứ *không làm tăng* hàm lượng lysine trong thực phẩm.\n'
                    '• d) Sai: Điểm đẳng điện của lysine là pI ≈ 9,7. Ở pH = 6 < pI, lysine tồn tại chủ yếu ở dạng cation (tích điện dương) nên *di chuyển về cực âm* của điện trường.'
                ),
            },
            {
                'q': 'Cho Pin Galvani Zn–Cu gồm điện cực kẽm và điện cực đồng được nối với nhau bởi cầu muối như hình vẽ:',
                'img': 'NguyenTruongTo_image31.png',
                'img_w': 7.5,
                'stmts': {
                    'a': ('Sức điện động chuẩn của pin Zn–Cu bằng 1,10 V và E^o^~Zn^2+^/Zn~ = −0,76 V thì E^o^~Cu^2+^/Cu~ = 0,340 V.', True),
                    'b': ('Cầu muối trong pin Galvani có tác dụng trung hòa điện tích của dung dịch trong pin. Cầu muối cho phép dòng điện chạy qua. Dòng điện chạy qua cầu muối là dòng electron.', False),
                    'c': ('Khi pin hoạt động thì nồng độ của Cu^2+^ giảm, nồng độ của Zn^2+^ tăng lên.', True),
                    'd': ('Tại anode xảy ra quá trình oxi hóa Zn, tại cathode xảy ra quá trình khử Cu.', False),
                },
                'sol': (
                    '• a) Đúng: E^o^~pin~ = E^o^(Cu^2+^/Cu) − E^o^(Zn^2+^/Zn) ⇒ E^o^(Cu^2+^/Cu) = 1,10 + (−0,76) = 0,340 V.\n'
                    '• b) Sai: Dòng điện chạy qua cầu muối là *dòng chuyển dời có hướng của các ion*, không phải dòng electron (electron chạy ở dây dẫn mạch ngoài).\n'
                    '• c) Đúng: Phản ứng Zn + Cu^2+^ → Zn^2+^ + Cu làm [Cu^2+^] giảm và [Zn^2+^] tăng.\n'
                    '• d) Sai: Tại cathode xảy ra quá trình khử *ion Cu^2+^* (Cu^2+^ + 2e → Cu), không phải khử kim loại Cu.'
                ),
            },
        ],
        'part3': [
            {
                'q': 'Poly(ethylene terephthalate) (viết tắt là PET) là một polymer được điều chế từ terephthalic acid (C~6~H~4~(COOH)~2~) và ethylene glycol. PET được sử dụng để sản xuất tơ, chai đựng nước uống, hộp đựng thực phẩm. Trong một mắt xích PET, phần trăm khối lượng carbon là _x_%. Giá trị _x_ bằng bao nhiêu?',
                'ans': '62,5',
                'sol': (
                    '• Mắt xích PET: –OC–C~6~H~4~–CO–O–CH~2~–CH~2~–O– có CTPT là C~10~H~8~O~4~.\n'
                    '• Phân tử khối mắt xích: M = 10×12 + 8 + 4×16 = 192.\n'
                    '• Phần trăm khối lượng carbon: x = (120 / 192) × 100% = *62,5%* ⇒ x = *62,5*.'
                ),
            },
            {
                'q': 'Trong số các amine sau: ethylamine; dimethylamine; aniline; diphenylamine; propan-2-amine. Có bao nhiêu amine bậc 1?',
                'ans': '3',
                'sol': (
                    '• Amine bậc 1 (dạng R–NH~2~) gồm *3* chất: *ethylamine* (C~2~H~5~NH~2~), *aniline* (C~6~H~5~NH~2~), *propan-2-amine* ((CH~3~)~2~CH–NH~2~).\n'
                    '• Dimethylamine ((CH~3~)~2~NH) và diphenylamine ((C~6~H~5~)~2~NH) là amine bậc 2.'
                ),
            },
            {
                'q': 'Cho các ester: ethyl formate, vinyl acetate, triolein, methyl acrylate, phenyl acetate. Có bao nhiêu chất trong dãy khi thủy phân trong dung dịch NaOH (dư), đun nóng sinh ra alcohol?',
                'ans': '3',
                'sol': (
                    'Các chất thủy phân trong NaOH dư tạo alcohol gồm *3* chất:\n'
                    '• *ethyl formate* → HCOONa + C~2~H~5~OH.\n'
                    '• *triolein* → 3C~17~H~33~COONa + C~3~H~5~(OH)~3~ (glycerol).\n'
                    '• *methyl acrylate* → CH~2~=CH–COONa + CH~3~OH.\n'
                    '(Vinyl acetate tạo aldehyde CH~3~CHO; phenyl acetate tạo 2 muối CH~3~COONa và C~6~H~5~ONa).'
                ),
            },
            {
                'q': 'Lắp ráp pin điện hóa Sn–Cu ở điều kiện chuẩn. Cho biết các giá trị thế điện cực chuẩn: E^o^~Sn^2+^/Sn~ = −0,137 V và E^o^~Cu^2+^/Cu~ = +0,340 V. Sức điện động của pin điện hóa trên là bao nhiêu vôn? _(Kết quả làm tròn đến hàng phần trăm)._',
                'ans': '0,48',
                'sol': 'E^o^~pin(Sn–Cu)~ = E^o^(Cu^2+^/Cu) − E^o^(Sn^2+^/Sn) = 0,340 − (−0,137) = 0,477 V ≈ *0,48* V.',
            },
        ],
        'part4': [
            {
                'pts': '0,5 điểm',
                'q': 'Viết công thức cấu tạo và gọi tên ester có công thức phân tử C~2~H~4~O~2~.',
                'lines': 2,
                'sol': '• Công thức cấu tạo: *HCOOCH~3~*.\n• Tên gọi: *methyl formate* (hoặc methyl methanoate).',
            },
            {
                'pts': '0,5 điểm',
                'q': 'Viết phương trình điều chế cao su isoprene từ isoprene.',
                'lines': 2,
                'sol': 'nCH~2~=C(CH~3~)–CH=CH~2~ —(t^o^, p, xt)→ (–CH~2~–C(CH~3~)=CH–CH~2~–)~n~ (polyisoprene / cao su isoprene).',
            },
            {
                'pts': '0,5 điểm',
                'q': (
                    'Tiến hành thí nghiệm theo các bước sau:\n'
                    '• Bước 1: Cho khoảng 2 mL dung dịch NaOH 10% vào ống nghiệm. Sau đó, thêm khoảng 0,5 mL dung dịch CuSO~4~ 5% vào, lắc nhẹ.\n'
                    '• Bước 2: Cho thêm tiếp khoảng 3 mL dung dịch glucose 2% vào ống nghiệm và lắc đều.\n'
                    '• Bước 3: Đun nóng ống nghiệm bằng ngọn lửa đèn cồn trong vài phút.\n'
                    'Nêu hiện tượng và viết phương trình phản ứng xảy ra sau bước 3.'
                ),
                'lines': 4,
                'sol': (
                    '• Hiện tượng sau bước 3: Dung dịch màu xanh lam chuyển dần sang tạo *kết tủa màu đỏ gạch* (Cu~2~O).\n'
                    '• Phương trình hóa học:\n'
                    '  CH~2~OH[CHOH]~4~CHO + 2Cu(OH)~2~ + NaOH —(t^o^)→ CH~2~OH[CHOH]~4~COONa + Cu~2~O↓ (đỏ gạch) + 3H~2~O.'
                ),
            },
            {
                'pts': '0,5 điểm',
                'q': 'Ethanol có thể được sản xuất từ cellulose hoặc tinh bột. Loại ethanol này được dùng để sản xuất xăng E10 (chứa 10% ethanol về thể tích). Lượng ethanol thu được từ 1 tấn mùn cưa (chứa 50% cellulose, phần còn lại là chất trơ) có thể dùng để pha chế bao nhiêu lít xăng E10? Biết hiệu suất quá trình sản xuất ethanol từ cellulose là 60% và ethanol có khối lượng riêng là 0,8 g/mL.',
                'lines': 4,
                'sol': (
                    '• Khối lượng cellulose = 1000 × 50% = 500 kg.\n'
                    '• Sơ đồ: (C~6~H~10~O~5~)~n~ (162n) → 2n C~2~H~5~OH (92n).\n'
                    '• Khối lượng ethanol thu được (H = 60%): m~C2H5OH~ = 500 × (92 / 162) × 0,60 ≈ 170,3704 kg.\n'
                    '• Thể tích ethanol: V~C2H5OH~ = 170,3704 / 0,8 ≈ 212,963 lít.\n'
                    '• Thể tích xăng E10 (chứa 10% ethanol): V~E10~ = 212,963 / 0,10 = *2129,63 lít*.'
                ),
            },
            {
                'pts': '0,5 điểm',
                'q': (
                    'Cho sơ đồ tổng hợp poly(vinyl chloride) như sau:\n'
                    'Methane —(H = 15%)→ Acetylene —(H = 95%)→ Vinyl chloride —(H = 90%)→ Poly(vinyl chloride)\n'
                    'Để tổng hợp 250 kg PVC thì cần bao nhiêu m^3^ khí thiên nhiên (ở 25^o^C và 1 bar)? Biết CH~4~ chiếm 80% thể tích khí thiên nhiên.'
                ),
                'lines': 5,
                'sol': (
                    '• Bảo toàn nguyên tử C: 2nCH~4~ → nC~2~H~2~ → nCH~2~=CHCl → (–CH~2~–CHCl–)~n~.\n'
                    '• Số mol mắt xích PVC (M = 62,5): n~PVC~ = 250 / 62,5 = 4 kmol.\n'
                    '• Số mol CH~4~ theo lí thuyết: n~CH4(LT)~ = 2 × 4 = 8 kmol.\n'
                    '• Hiệu suất cả quá trình: H = 0,15 × 0,95 × 0,90 = 0,12825.\n'
                    '• Số mol CH~4~ thực tế cần dùng: n~CH4(TT)~ = 8 / 0,12825 ≈ 62,3782 kmol.\n'
                    '• Thể tích CH~4~ (ở 25^o^C, 1 bar): V~CH4~ = 62,3782 × 24,79 ≈ 1546,355 m^3^.\n'
                    '• Thể tích khí thiên nhiên (CH~4~ chiếm 80%): V = 1546,355 / 0,80 = *1932,94 m^3^*.'
                ),
            },
            {
                'pts': '0,5 điểm',
                'q': 'Học sinh tiến hành làm thí nghiệm sau: Cho Mg tác dụng với dung dịch FeCl~3~ dư thu được dung dịch X. Cho biết chất tan có trong dung dịch X và viết phương trình hóa học xảy ra.',
                'lines': 3,
                'sol': (
                    '• Do dung dịch FeCl~3~ lấy *dư*, Mg phản ứng hết chỉ khử Fe^3+^ về Fe^2+^:\n'
                    '  PTHH: Mg + 2FeCl~3~ → MgCl~2~ + 2FeCl~2~.\n'
                    '• Chất tan có trong dung dịch X gồm 3 muối: *MgCl~2~*, *FeCl~2~* và *FeCl~3~ dư*.'
                ),
            },
        ],
    },

    # --------------------------------------------------------------------------
    # ĐỀ 5: THPT GIA HỘI (Mã đề 485)
    # --------------------------------------------------------------------------
    {
        'stem': 'De_Kiem_Tra_CK1_Hoa_12_GiaHoi_Ma485',
        'school': 'TRƯỜNG THPT GIA HỘI - TP HUẾ',
        'exam_title': 'ĐỀ KIỂM TRA CUỐI HỌC KÌ I - NĂM HỌC 2025 - 2026',
        'duration': '45 phút',
        'code': '485',
        'num_pages': '04',
        'atomic_masses': 'H = 1; C = 12; N = 14; O = 16; Cl = 35,5',
        'p1_title': 'PHẦN I. Trắc nghiệm 4 lựa chọn (3,0 điểm).',
        'p2_title': 'PHẦN II. Câu hỏi đúng/sai (2,0 điểm).',
        'p3_title': 'PHẦN III. Câu hỏi trả lời ngắn (2,0 điểm).',
        'p4_title': 'PHẦN IV. Tự luận (3,0 điểm).',
        'part1': [
            {
                'q': 'Hình dưới đây là ký hiệu của 6 polymer nhiệt dẻo phổ biến có thể tái chế:',
                'img': 'GiaHoi_image1.png',
                'img_w': 12.0,
                'q_after': 'Các ký hiệu này thường được in trên bao bì, vỏ hộp, đồ dùng,... để giúp nhận biết vật liệu polymer cũng như thuận lợi cho việc thu gom, tái chế. Polymer có ký hiệu số 5 được điều chế bằng phản ứng trùng hợp monomer nào dưới đây?',
                'opts': ['CH~2~=CH–CH~3~.', 'CH~2~=CH–C~6~H~5~.', 'CH~2~=CH~2~.', 'CH~2~=CH–Cl.'],
                'ans': 'A',
                'sol': 'Polymer có ký hiệu số 5 là *PP* (polypropylene), được điều chế bằng phản ứng trùng hợp propylene (*CH~2~=CH–CH~3~*).',
            },
            {
                'q': 'Cho tripeptide X: Gly–Ala–Gly. Số liên kết peptide có trong X là',
                'opts': ['2.', '4.', '3.', '1.'],
                'ans': 'A',
                'sol': 'Tripeptide cấu tạo từ 3 gốc α-amino acid nên số liên kết peptide = 3 − 1 = *2*.',
            },
            {
                'q': 'Phát biểu nào sau đây là đúng khi nói về pin Galvani?',
                'opts': [
                    'Dòng electron di chuyển từ cathode sang anode.',
                    'Cathode là điện cực âm.',
                    'Ở điện cực âm xảy ra quá trình oxi hóa.',
                    'Anode là điện cực dương.',
                ],
                'ans': 'C',
                'sol': 'Trong pin Galvani, anode là điện cực âm, nơi xảy ra *quá trình oxi hóa*; cathode là điện cực dương, nơi xảy ra quá trình khử; electron chạy từ anode sang cathode.',
            },
            {
                'q': 'Aminoacetic acid (H~2~NCH~2~COOH) *không* phản ứng được với dung dịch nào sau đây?',
                'opts': ['HCl.', 'NaOH.', 'C~2~H~5~OH.', 'Br~2~.'],
                'ans': 'D',
                'sol': 'Glycine (H~2~NCH~2~COOH) có tính lưỡng tính nên phản ứng với HCl và NaOH; có nhóm –COOH nên ester hóa với C~2~H~5~OH (xúc tác HCl khí); phân tử no và không có vòng benzene nên không phản ứng với dung dịch *Br~2~*.',
            },
            {
                'q': 'Chất nào sau đây là ester?',
                'opts': ['CH~3~OH.', 'CH~3~COOCH~3~.', 'CH~3~CHO.', 'CH~3~COOH.'],
                'ans': 'B',
                'sol': '*CH~3~COOCH~3~* (methyl acetate) là ester. (CH~3~OH là alcohol, CH~3~CHO là aldehyde, CH~3~COOH là carboxylic acid).',
            },
            {
                'q': 'Cho các thế điện cực chuẩn E^o^ của các cặp oxi hóa – khử sau: E^o^(Al^3+^/Al) = −1,66 V; E^o^(Zn^2+^/Zn) = −0,76 V; E^o^(Pb^2+^/Pb) = −0,13 V; E^o^(Cu^2+^/Cu) = +0,34 V. Kim loại có tính khử yếu nhất là',
                'opts': ['Pb.', 'Al.', 'Cu.', 'Zn.'],
                'ans': 'C',
                'sol': 'Thế điện cực chuẩn càng lớn thì tính khử của kim loại càng yếu. Do E^o^(Cu^2+^/Cu) = +0,34 V lớn nhất nên *Cu* có tính khử yếu nhất.',
            },
            {
                'q': 'Các peptide có từ hai liên kết peptide trở lên phản ứng với thuốc thử biuret (Cu(OH)~2~ trong môi trường kiềm) tạo phức chất màu',
                'opts': ['vàng.', 'xanh lam.', 'trắng.', 'tím.'],
                'ans': 'D',
                'sol': 'Peptide có từ 2 liên kết peptide trở lên (tripeptide trở lên) tác dụng với Cu(OH)~2~ trong môi trường kiềm tạo phức chất *màu tím* đặc trưng (phản ứng màu biuret).',
            },
            {
                'q': 'Quá trình kết hợp nhiều phân tử nhỏ (monomer) thành phân tử lớn (polymer), đồng thời giải phóng những phân tử nhỏ khác (thường là H~2~O) được gọi là phản ứng',
                'opts': ['trùng hợp.', 'thế.', 'trùng ngưng.', 'tách.'],
                'ans': 'C',
                'sol': 'Phản ứng kết hợp nhiều monomer tạo polymer đồng thời tách các phân tử nhỏ (như H~2~O) là phản ứng *trùng ngưng*.',
            },
            {
                'q': 'Chất nào sau đây là amine bậc II?',
                'opts': ['C~6~H~5~NH~2~.', '(CH~3~)~2~NH.', 'CH~3~NH~2~.', '(CH~3~)~3~N.'],
                'ans': 'B',
                'sol': 'Amine bậc II có dạng R–NH–R\'. Trong các chất trên, *(CH~3~)~2~NH* là amine bậc II (C~6~H~5~NH~2~ và CH~3~NH~2~ là bậc I; (CH~3~)~3~N là bậc III).',
            },
            {
                'q': 'Tơ nào sau đây thuộc loại tơ thiên nhiên?',
                'opts': ['Tơ visco.', 'Tơ nitron.', 'Tơ nylon-6,6.', 'Tơ tằm.'],
                'ans': 'D',
                'sol': '*Tơ tằm* là tơ thiên nhiên (nguồn gốc protein động vật). Tơ visco là tơ bán tổng hợp; tơ nitron và tơ nylon-6,6 là tơ tổng hợp.',
            },
            {
                'q': 'Saccharose là carbohydrate có trong nhiều loại thực vật, có nhiều nhất trong',
                'opts': ['quả nho chín.', 'quả chuối chín.', 'quả táo.', 'cây mía.'],
                'ans': 'D',
                'sol': 'Saccharose có nhiều nhất trong *cây mía*, củ cải đường và hoa thốt nốt (quả nho chín giàu glucose).',
            },
            {
                'q': 'Poly(vinyl chloride) được điều chế trực tiếp từ monomer nào sau đây?',
                'opts': ['CH~2~=CH–CH=CH~2~.', 'CH~2~=CH–Cl.', 'CH~2~=CH–CN.', 'CH~2~=CH~2~.'],
                'ans': 'B',
                'sol': 'PVC được điều chế trực tiếp bằng phản ứng trùng hợp vinyl chloride: n*CH~2~=CH–Cl* —(t^o^, p, xt)→ (–CH~2~–CHCl–)~n~.',
            },
        ],
        'part2': [
            {
                'q': '(1,0 điểm) Cho amino acid X có công thức: CH~3~–CH(CH~3~)–CH(NH~2~)–COOH.',
                'stmts': {
                    'a': ('X có tên thường là alanine.', False),
                    'b': ('X không làm thay đổi màu quỳ tím.', True),
                    'c': ('Công thức phân tử của X là C~5~H~11~NO~2~.', True),
                    'd': ('X tác dụng được với dung dịch NaOH nhưng không tác dụng được với dung dịch HCl.', False),
                },
                'sol': (
                    '• a) Sai: CH~3~–CH(CH~3~)–CH(NH~2~)–COOH có tên thường là *valine* (Val), không phải alanine.\n'
                    '• b) Đúng: Phân tử có 1 nhóm –NH~2~ và 1 nhóm –COOH nên môi trường gần trung tính, không làm đổi màu quỳ tím.\n'
                    '• c) Đúng: Đếm nguyên tử thu được CTPT là *C~5~H~11~NO~2~*.\n'
                    '• d) Sai: Valine là hợp chất lưỡng tính nên tác dụng được với *cả* dung dịch NaOH và dung dịch HCl.'
                ),
            },
            {
                'q': '(1,0 điểm) Cho các cặp oxi hóa – khử và thế điện cực chuẩn sau:',
                'table': [
                    ['Cặp oxi hóa – khử', 'Zn^2+^/Zn', 'Fe^2+^/Fe', 'Cu^2+^/Cu', 'Fe^3+^/Fe^2+^'],
                    ['E^o^ (V)', '−0,76', '−0,44', '0,34', '0,77'],
                ],
                'stmts': {
                    'a': ('Ion Fe^3+^ có tính oxi hóa mạnh hơn Fe^2+^.', True),
                    'b': ('Zn có thể khử được Fe^3+^ tạo ra Zn^2+^ và Fe^2+^.', True),
                    'c': ('E^o^~pin(Zn–Cu)~ < E^o^~pin(Fe–Cu)~.', False),
                    'd': ('Zn có tính khử mạnh nhất trong các kim loại Zn, Fe, Cu.', True),
                },
                'sol': (
                    '• a) Đúng: E^o^(Fe^3+^/Fe^2+^) = 0,77 V > E^o^(Fe^2+^/Fe) = −0,44 V nên Fe^3+^ có tính oxi hóa mạnh hơn Fe^2+^.\n'
                    '• b) Đúng: Vì E^o^(Zn^2+^/Zn) = −0,76 V < E^o^(Fe^3+^/Fe^2+^) = 0,77 V nên Zn khử được Fe^3+^ theo phương trình Zn + 2Fe^3+^ → Zn^2+^ + 2Fe^2+^.\n'
                    '• c) Sai: E^o^~pin(Zn–Cu)~ = 0,34 − (−0,76) = 1,10 V > E^o^~pin(Fe–Cu)~ = 0,34 − (−0,44) = 0,78 V.\n'
                    '• d) Đúng: E^o^(Zn^2+^/Zn) = −0,76 V nhỏ nhất trong 3 cặp kim loại nên Zn có tính khử mạnh nhất.'
                ),
            },
        ],
        'part3': [
            {
                'q': '(0,5 điểm) Cho các loại tơ: bông, tơ capron, tơ cellulose acetate, tơ tằm, tơ nitron, nylon-6,6. Số tơ tổng hợp là bao nhiêu?',
                'ans': '3',
                'sol': 'Có *3* tơ tổng hợp: *tơ capron*, *tơ nitron*, *nylon-6,6*. (Bông, tơ tằm là tơ thiên nhiên; tơ cellulose acetate là tơ bán tổng hợp).',
            },
            {
                'q': '(0,5 điểm) Cho pin điện hóa Pb–Cu có sức điện động chuẩn E^o^~pin(Pb–Cu)~ = 0,47 V; pin Zn–Cu có sức điện động chuẩn E^o^~pin(Zn–Cu)~ = 1,10 V. Sức điện động chuẩn của pin Zn–Pb là bao nhiêu?',
                'ans': '0,63',
                'sol': (
                    'Ta có: E^o^~pin(Zn–Cu)~ = E^o^(Cu) − E^o^(Zn) = 1,10 V; E^o^~pin(Pb–Cu)~ = E^o^(Cu) − E^o^(Pb) = 0,47 V.\n'
                    '⇒ E^o^~pin(Zn–Pb)~ = E^o^(Pb) − E^o^(Zn) = 1,10 − 0,47 = *0,63* V.'
                ),
            },
            {
                'q': '(0,5 điểm) Trong số các chất sau: methylamine, glycine, aniline, glutamic acid, lysine. Có bao nhiêu chất làm quỳ tím chuyển sang màu xanh?',
                'ans': '2',
                'sol': (
                    '• Làm quỳ tím hóa xanh gồm *2* chất: *methylamine* (CH~3~NH~2~) và *lysine* (2 nhóm –NH~2~, 1 nhóm –COOH).\n'
                    '• Glycine và aniline không làm đổi màu quỳ tím; glutamic acid làm quỳ tím hóa đỏ.'
                ),
            },
            {
                'q': '(0,5 điểm) Nếu thủy phân không hoàn toàn pentapeptide Gly–Ala–Gly–Val–Ala thì thu được tối đa bao nhiêu dipeptide khác nhau?',
                'ans': '4',
                'sol': 'Các dipeptide tạo thành khi cắt liên kết peptide của Gly–Ala–Gly–Val–Ala là: *Gly–Ala*, *Ala–Gly*, *Gly–Val*, *Val–Ala*. Cả *4* dipeptide này đều khác nhau.',
            },
        ],
        'part4': [
            {
                'pts': '1,0 điểm',
                'q': 'Cho sức điện động chuẩn của các pin điện hóa sau: E^o^~pin(Cu–X)~ = 0,46 V; E^o^~pin(Y–Cu)~ = 1,10 V; E^o^~pin(Z–Cu)~ = 1,47 V (với X, Y, Z là ba kim loại). Sắp xếp các kim loại theo chiều tăng dần tính khử.',
                'lines': 4,
                'sol': (
                    'Theo quy ước pin điện hóa (anode bên trái có tính khử mạnh hơn, thế điện cực chuẩn nhỏ hơn):\n'
                    '• Pin Cu–X: E^o^(X) = E^o^(Cu) + 0,46 V ⇒ E^o^(X) > E^o^(Cu).\n'
                    '• Pin Y–Cu: E^o^(Y) = E^o^(Cu) − 1,10 V ⇒ E^o^(Y) < E^o^(Cu).\n'
                    '• Pin Z–Cu: E^o^(Z) = E^o^(Cu) − 1,47 V ⇒ E^o^(Z) < E^o^(Y).\n'
                    'Ta có thứ tự thế điện cực chuẩn giảm dần: E^o^(X) > E^o^(Cu) > E^o^(Y) > E^o^(Z).\n'
                    '⇒ Chiều tăng dần tính khử của các kim loại: *X < Cu < Y < Z*.'
                ),
            },
            {
                'pts': '1,0 điểm',
                'q': (
                    'Trong công nghiệp, người ta điều chế PVC từ ethylene (thu được từ dầu mỏ) theo sơ đồ sau:\n'
                    'Ethylene —(+Cl~2~)→ 1,2-dichloroethane —(500^o^C)→ vinyl chloride —(t^o^, p, xt)→ PVC\n'
                    'Giả sử hiệu suất mỗi quá trình (1), (2) và (3) tương ứng là 50%, 65% và 60%. Cần bao nhiêu kg ethylene để sản xuất 1,5 tấn PVC theo sơ đồ hiệu suất trên?'
                ),
                'lines': 4,
                'sol': (
                    '• Đổi 1,5 tấn PVC = 1500 kg PVC.\n'
                    '• Hiệu suất chung của cả quá trình: H = 50% × 65% × 60% = 0,50 × 0,65 × 0,60 = 0,195.\n'
                    '• Bảo toàn C: nC~2~H~4~ (28n) → PVC (62,5n).\n'
                    '• Khối lượng ethylene cần dùng:\n'
                    '  m~C2H4~ = 1500 × (28 / 62,5) / 0,195 = 672 / 0,195 ≈ *3446,15 kg*.'
                ),
            },
            {
                'pts': '1,0 điểm',
                'q': 'Cho biết giá trị thế điện cực chuẩn của các cặp oxi hóa – khử sau:',
                'table': [
                    ['Cặp oxi hóa – khử', 'Fe^2+^/Fe', 'Zn^2+^/Zn', 'Ag^+^/Ag', 'Cu^2+^/Cu', 'Fe^3+^/Fe^2+^', 'Pb^2+^/Pb'],
                    ['E^o^ (V)', '−0,44', '−0,76', '0,80', '0,34', '0,77', '−0,13'],
                ],
                'q_after': 'Trong các ion trên, có bao nhiêu ion oxi hóa được kim loại Fe tạo Fe^2+^? Viết các phương trình ion thu gọn.',
                'lines': 5,
                'sol': (
                    '• Điều kiện để ion M^n+^ oxi hóa được Fe thành Fe^2+^ là: E^o^(cặp chứa ion) > E^o^(Fe^2+^/Fe) = −0,44 V.\n'
                    '• Các ion thỏa mãn gồm *4 ion*: *Ag^+^* (0,80 V), *Fe^3+^* (0,77 V), *Cu^2+^* (0,34 V), *Pb^2+^* (−0,13 V). (Zn^2+^ có E^o^ = −0,76 V < −0,44 V nên không oxi hóa được Fe).\n'
                    '• Các phương trình ion thu gọn:\n'
                    '  1. Fe + 2Ag^+^ → Fe^2+^ + 2Ag↓\n'
                    '  2. Fe + 2Fe^3+^ → 3Fe^2+^\n'
                    '  3. Fe + Cu^2+^ → Fe^2+^ + Cu↓\n'
                    '  4. Fe + Pb^2+^ → Fe^2+^ + Pb↓'
                ),
            },
        ],
    },
]


def main():
    for exam in EXAMS_DATA:
        build_exam_docx(exam, is_teacher=False)
        build_exam_docx(exam, is_teacher=True)
    print(f'Successfully generated {len(EXAMS_DATA) * 2} Word files!')


if __name__ == '__main__':
    main()
