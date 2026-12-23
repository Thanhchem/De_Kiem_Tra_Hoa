# -*- coding: utf-8 -*-
r"""
TẠO 2 FILE WORD CHUẨN FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803):
1. File Học sinh:
   c:\Antigravity_Thanh\San_Pham\Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_HocSinh.docx
   - Trọn bộ 3 Chủ đề (Hoá học – Vật lí – Sinh học): Kiến thức trọng tâm + Bài tập tham khảo.
   - Đầy đủ hình minh hoạ (3 loại RNA, mRNA–polypeptide, sơ đồ DNA–RNA–Protein Câu 12).
   - TUYỆT ĐỐI 0 bảng (Table) trong toàn bộ nội dung thân bài.
2. File Đáp án:
   c:\Antigravity_Thanh\San_Pham\Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_DapAn.docx
   - Phần A: Bảng đáp án nhanh cả 3 Chủ đề (TNKQ, Đúng/Sai, Trả lời ngắn) gọn đẹp dễ tra cứu.
   - Phần B: Đáp án điền chỗ trống Kiến thức trọng tâm (Sinh học) + Hướng dẫn giải chi tiết 100%
     tất cả các câu hỏi của cả 3 Chủ đề (thuần đoạn văn bản, KHÔNG dùng bảng).
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_BORDER_GREY_HEX,
    add_p_border_bottom,
    set_run_style,
    setup_header_footer,
    add_student_writing_lines,
)
from data_khtn9_ck1_thongnhat import (
    IMG_THREE_RNAS, IMG_CODON_POLY,
    HOA_THEORY, HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
    LY_THEORY, LY_MCQ, LY_TF, LY_SHORT, LY_ESSAY,
    SINH_THEORY_STUDENT, SINH_THEORY_ANSWERS,
    SINH_MCQ, SINH_TF, SINH_SHORT, SINH_ESSAY,
)

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
PATH_STUDENT = os.path.join(OUT_DIR, "Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_HocSinh.docx")
PATH_ANSWER = os.path.join(OUT_DIR, "Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_DapAn.docx")

COLOR_DOMAIN = RGBColor(183, 28, 28)        # Đỏ đô (#B71C1C)
COLOR_TITLE_RED = RGBColor(192, 0, 0)       # Đỏ đậm (#C00000)
COLOR_GREEN = RGBColor(46, 125, 50)         # Xanh lá (#2E7D32)
COLOR_BLUE = RGBColor(21, 101, 192)         # Xanh lam (#1565C0)
COLOR_DARK = RGBColor(33, 33, 33)
COLOR_BORDER_HEX = "4CAF50"
COLOR_HEADER_BG_HEX = "E8F5E9"


def render_inline(p, text, base_size=10.5, base_bold=False, base_italic=False, base_color=None):
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            _render_sub_sup_italic(p, part[2:-2], base_size, True, base_italic, base_color)
        else:
            _render_sub_sup_italic(p, part, base_size, base_bold, base_italic, base_color)


def _render_sub_sup_italic(p, text, base_size, is_bold, base_italic, base_color):
    tokens = re.split(r"(~[^~]+~|\^[^\^]+\^|_[^_]+_)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("_") and tok.endswith("_"):
            inner = tok[1:-1]
            for st in re.split(r"(~[^~]+~|\^[^\^]+\^)", inner):
                if not st:
                    continue
                if st.startswith("~") and st.endswith("~"):
                    r = p.add_run(st[1:-1])
                    set_run_style(r, font_size=base_size, bold=is_bold, italic=True, subscript=True, color=base_color)
                elif st.startswith("^") and st.endswith("^"):
                    r = p.add_run(st[1:-1])
                    set_run_style(r, font_size=base_size, bold=is_bold, italic=True, superscript=True, color=base_color)
                else:
                    r = p.add_run(st)
                    set_run_style(r, font_size=base_size, bold=is_bold, italic=True, color=base_color)
        elif tok.startswith("~") and tok.endswith("~"):
            r = p.add_run(tok[1:-1])
            set_run_style(r, font_size=base_size, bold=is_bold, italic=base_italic, subscript=True, color=base_color)
        elif tok.startswith("^") and tok.endswith("^"):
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


def add_centered_image(doc, img_path, width_cm=11.0, space_before=2.5, space_after=2.5):
    if not img_path or not os.path.exists(img_path):
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.add_run().add_picture(img_path, width=Cm(width_cm))


def add_question_prompt(doc, label, body, size=10.5, space_before=3.0, space_after=1.5):
    lines = body.split("\n")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after if len(lines) == 1 else 1.0)
    p.paragraph_format.line_spacing = 1.15
    r_lbl = p.add_run(label + " ")
    set_run_style(r_lbl, font_size=size, bold=True, color=COLOR_BLUE)
    render_inline(p, lines[0], base_size=size)
    for idx, ln in enumerate(lines[1:]):
        p2 = doc.add_paragraph()
        p2.paragraph_format.left_indent = Cm(0.45)
        p2.paragraph_format.space_before = Pt(0.6)
        p2.paragraph_format.space_after = Pt(space_after if idx == len(lines) - 2 else 0.8)
        p2.paragraph_format.line_spacing = 1.15
        render_inline(p2, ln, base_size=size)


def render_mcq_options_student(doc, opts, size=10.5, page_width_cm=18.0):
    """Bố trí 4 phương án A, B, C, D bằng Paragraph + Tab stops, TUYỆT ĐỐI KHÔNG DÙNG BẢNG."""
    clean_opts = [re.sub(r"(\*\*|[_~^])", "", o) for o in opts]
    max_len = max(len(o) for o in clean_opts)

    def _draw_opt(p, opt_text):
        m = re.match(r"^([A-D])\.\s*(.*)$", opt_text.strip())
        letter = m.group(1) if m else ""
        body = m.group(2) if m else opt_text
        if letter:
            r_lbl = p.add_run(f"{letter}. ")
            set_run_style(r_lbl, font_size=size, bold=True)
        render_inline(p, body, base_size=size)

    if max_len <= 18:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.tab_stops.clear_all()
        step = page_width_cm / 4.0
        for i in range(1, 4):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(step * i), WD_TAB_ALIGNMENT.LEFT)
        for idx, opt in enumerate(opts):
            if idx > 0:
                p.add_run("\t")
            _draw_opt(p, opt)
    elif max_len <= 40:
        half = page_width_cm / 2.0
        for row in [(0, 1), (2, 3)]:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1.0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(half), WD_TAB_ALIGNMENT.LEFT)
            _draw_opt(p, opts[row[0]])
            p.add_run("\t")
            _draw_opt(p, opts[row[1]])
    else:
        for opt in opts:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(0.8)
            p.paragraph_format.space_after = Pt(1.2)
            p.paragraph_format.line_spacing = 1.15
            _draw_opt(p, opt)


def render_tf_statement_student(doc, stmt, size=10.5):
    """Trình bày các ý Đúng/Sai thuần văn bản + ô chọn [ Đ / S ] căn phải 18.0 cm, KHÔNG DÙNG BẢNG."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.45)
    p.paragraph_format.space_before = Pt(1.0)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.15
    m = re.match(r"^([a-g]\))\s*(.*)$", stmt.strip())
    if m:
        r_lbl = p.add_run(m.group(1) + " ")
        set_run_style(r_lbl, font_size=size, bold=True)
        render_inline(p, m.group(2), base_size=size)
    else:
        render_inline(p, stmt, base_size=size)
    r_box = p.add_run("   [  Đ  /  S  ]")
    set_run_style(r_box, font_size=9.5, bold=True, color=RGBColor(110, 110, 110))


# ==============================================================================
# 1. TẠO FILE HỌC SINH (.docx – 0 BẢNG TRONG NỘI DUNG)
# ==============================================================================

def build_student_doc():
    doc = docx.Document()
    setup_header_footer(doc)

    # Khối tiêu đề đầu trang (Tab stop phải 18.0 cm, không dùng bảng)
    headers_data = [
        ("TRƯỜNG THCS THỐNG NHẤT", "HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I", 10.5, True, 11.5, True),
        ("TỔ: KHOA HỌC TỰ NHIÊN", "MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9", 10.0, True, 11.0, True),
        ("(Gồm 3 Chủ đề: Hoá học – Vật lí – Sinh học)", "Năm học: 2026 – 2027", 9.5, False, 10.0, True),
    ]
    for l_text, r_text, l_size, l_bold, r_size, r_bold in headers_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)
        rl = p.add_run(l_text)
        set_run_style(rl, font_size=l_size, bold=l_bold, italic=l_text.startswith("("))
        p.add_run("\t")
        rr = p.add_run(r_text)
        set_run_style(rr, font_size=r_size, bold=r_bold)

    add_para(
        doc,
        "**Họ và tên học sinh:** ...........................................................................   **Lớp:** ................",
        size=10.5, space_before=4, space_after=2,
    )
    add_para(
        doc,
        "_(Cho biết nguyên tử khối: H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; Al = 27; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Cu = 64; Ag = 108. Thể tích 1 mol khí ở đkc (25 °C, 1 bar) là 24,79 lít)._",
        size=9.5, italic=True, space_before=0, space_after=3,
    )
    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")

    # Helper render 1 chủ đề đầy đủ
    def render_domain_student(domain_title, theory_lines, mcq, tf, short, essay,
                              extra_theory_imgs=None, add_divider=False):
        if add_divider:
            doc.add_page_break()
        add_para(doc, f"**{domain_title}**", size=12.5, bold=True, color=COLOR_DOMAIN,
                 align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=3)

        add_para(doc, "**A. KIẾN THỨC TRỌNG TÂM**", size=11.0, bold=True, color=COLOR_GREEN,
                 space_before=2, space_after=1.5)
        for idx_ln, ln in enumerate(theory_lines):
            indent = 0.35 if ln.startswith(("–", "•", "+")) else 0.0
            add_para(doc, ln, size=10.2, left_indent=indent, space_before=0.6, space_after=1.2)
            if extra_theory_imgs and idx_ln in extra_theory_imgs:
                img_p, w_cm = extra_theory_imgs[idx_ln]
                add_centered_image(doc, img_p, width_cm=w_cm)

        add_para(doc, "**B. BÀI TẬP THAM KHẢO**", size=11.0, bold=True, color=COLOR_GREEN,
                 space_before=5, space_after=1.5)

        add_para(doc, "**I. TRẮC NGHIỆM**", size=10.8, bold=True, color=COLOR_BLUE,
                 space_before=2, space_after=1.5)
        add_para(doc, "**Dạng 1: Trắc nghiệm lựa chọn 1 đáp án đúng nhất.**", size=10.5, bold=True,
                 space_before=1.5, space_after=1.5)
        for it in mcq:
            add_question_prompt(doc, f"Câu {it['num']}.", it["q"])
            render_mcq_options_student(doc, it["opts"])

        add_para(doc, "**Dạng 2: Trắc nghiệm đúng/sai.** _Trong mỗi ý a), b), c), d)... học sinh khoanh chọn Đúng (Đ) hoặc Sai (S)._",
                 size=10.5, space_before=4, space_after=1.5)
        for it in tf:
            add_question_prompt(doc, f"Câu {it['num']}.", it["q"])
            if it.get("img"):
                add_centered_image(doc, it["img"], width_cm=11.5)
            for stmt, _ in it["items"]:
                render_tf_statement_student(doc, stmt)

        add_para(doc, "**Dạng 3: Trắc nghiệm trả lời ngắn.**", size=10.5, bold=True,
                 space_before=4, space_after=1.5)
        for it in short:
            add_question_prompt(doc, f"Câu {it['num']}.", it["q"])
            add_para(doc, "**Trả lời:** ........................................................................",
                     size=10.5, left_indent=0.45, space_before=1.0, space_after=2.5)

        add_para(doc, "**II. TỰ LUẬN**", size=10.8, bold=True, color=COLOR_BLUE,
                 space_before=5, space_after=1.5)
        for it in essay:
            add_question_prompt(doc, f"Câu {it['num']}.", it["q"])
            add_student_writing_lines(doc, num_lines=it.get("lines", 5))

    # Chủ đề 1: Hoá học
    render_domain_student(
        'CHỦ ĐỀ 1: "CHẤT VÀ SỰ BIẾN ĐỔI CHẤT" (PHÂN MÔN HOÁ HỌC)',
        HOA_THEORY, HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
        add_divider=False,
    )
    # Chủ đề 2: Vật lí
    render_domain_student(
        'CHỦ ĐỀ 2: "NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI" (PHÂN MÔN VẬT LÍ)',
        LY_THEORY, LY_MCQ, LY_TF, LY_SHORT, LY_ESSAY,
        add_divider=True,
    )
    # Chủ đề 3: Sinh học (chèn 2 hình kiến thức trọng tâm ở đúng vị trí Bài 38 & Bài 40)
    idx_rna = next(i for i, s in enumerate(SINH_THEORY_STUDENT) if "Các loại RNA trong tế bào" in s)
    idx_codon = next(i for i, s in enumerate(SINH_THEORY_STUDENT) if "Trình tự mã di truyền trên gene" in s)
    render_domain_student(
        'CHỦ ĐỀ 3: "VẬT SỐNG" (PHÂN MÔN SINH HỌC)',
        SINH_THEORY_STUDENT, SINH_MCQ, SINH_TF, SINH_SHORT, SINH_ESSAY,
        extra_theory_imgs={
            idx_rna: (IMG_THREE_RNAS, 13.5),
            idx_codon: (IMG_CODON_POLY, 13.5),
        },
        add_divider=True,
    )

    add_para(doc, "**— Chúc các em ôn tập tốt và đạt kết quả cao! —**",
             size=11.0, bold=True, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=8, space_after=2)

    doc.save(PATH_STUDENT)
    d_check = docx.Document(PATH_STUDENT)
    assert len(d_check.tables) == 0, f"ERROR: Found {len(d_check.tables)} body tables in Student docx!"
    print(f"[OK] File Hoc Sinh: {PATH_STUDENT} ({len(d_check.paragraphs)} paragraphs, 0 body tables)")


# ==============================================================================
# 2. TẠO FILE ĐÁP ÁN & HƯỚNG DẪN GIẢI CHI TIẾT (.docx)
# ==============================================================================

def set_cell_bg(cell, fill_hex):
    tcPr = cell._element.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_tbl_borders(tbl, color=COLOR_BORDER_HEX, sz="6"):
    tblPr = tbl._element.xpath("w:tblPr")
    if tblPr:
        borders = parse_xml(f"""
            <w:tblBorders {nsdecls("w")}>
                <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            </w:tblBorders>
        """)
        tblPr[0].append(borders)


def set_cell_pad(cell, top=45, bottom=45, left=65, right=65):
    tcPr = cell._element.get_or_add_tcPr()
    tcPr.append(parse_xml(f"""
        <w:tcMar {nsdecls("w")}>
            <w:top w:w="{top}" w:type="dxa"/>
            <w:bottom w:w="{bottom}" w:type="dxa"/>
            <w:left w:w="{left}" w:type="dxa"/>
            <w:right w:w="{right}" w:type="dxa"/>
        </w:tcMar>
    """))


def set_cell_w(cell, cm_val):
    cell.width = Cm(cm_val)
    tcPr = cell._element.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(cm_val * 567)}" w:type="dxa"/>'))


def fill_cell(cell, text, size=9.2, bold=False, color=None, align=WD_ALIGN_PARAGRAPH.CENTER, bg=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.text = ""
    p.alignment = align
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(0.5)
    p.paragraph_format.line_spacing = 1.08
    render_inline(p, text, base_size=size, base_bold=bold, base_color=color)
    if bg:
        set_cell_bg(cell, bg)
    set_cell_pad(cell)


def add_quick_mcq_table(doc, mcq_list):
    n = len(mcq_list)
    tbl = doc.add_table(rows=2, cols=n + 1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_tbl_borders(tbl)
    c0_w = 1.6
    cw = round((18.0 - c0_w) / n, 2)
    set_cell_w(tbl.cell(0, 0), c0_w)
    set_cell_w(tbl.cell(1, 0), c0_w)
    fill_cell(tbl.cell(0, 0), "Câu", size=9.2, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
    fill_cell(tbl.cell(1, 0), "Đ/A", size=9.2, bold=True, color=COLOR_GREEN)
    for i, it in enumerate(mcq_list):
        set_cell_w(tbl.cell(0, i + 1), cw)
        set_cell_w(tbl.cell(1, i + 1), cw)
        fill_cell(tbl.cell(0, i + 1), str(it["num"]), size=9.2, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
        fill_cell(tbl.cell(1, i + 1), it["ans"], size=9.8, bold=True, color=COLOR_TITLE_RED)


def add_quick_tf_table(doc, tf_list):
    tbl = doc.add_table(rows=1 + len(tf_list), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_tbl_borders(tbl)
    ws = [1.8, 9.7, 6.5]
    for ci, h in enumerate(["Câu", "Nội dung tóm tắt", "Đáp án từng ý"]):
        set_cell_w(tbl.cell(0, ci), ws[ci])
        fill_cell(tbl.cell(0, ci), h, size=9.2, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
    for ri, it in enumerate(tf_list, start=1):
        set_cell_w(tbl.cell(ri, 0), ws[0])
        fill_cell(tbl.cell(ri, 0), f"Câu {it['num']}", size=9.2, bold=True, color=COLOR_DARK)
        set_cell_w(tbl.cell(ri, 1), ws[1])
        fill_cell(tbl.cell(ri, 1), it["summary"], size=9.2, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
        set_cell_w(tbl.cell(ri, 2), ws[2])
        ans_tokens = []
        for idx, (_, a) in enumerate(it["items"]):
            ltr = chr(97 + idx)
            short_a = "Đ" if a.startswith("Đ") else "S"
            ans_tokens.append(f"{ltr}) **{short_a}**" if short_a == "Đ" else f"{ltr}) {short_a}")
        fill_cell(tbl.cell(ri, 2), "  |  ".join(ans_tokens), size=9.2, color=COLOR_TITLE_RED)


def add_quick_short_table(doc, short_list):
    n = len(short_list)
    if n <= 4:
        tbl = doc.add_table(rows=1 + n, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_tbl_borders(tbl)
        ws = [1.8, 12.2, 4.0]
        for ci, h in enumerate(["Câu", "Nội dung tóm tắt", "Đáp án"]):
            set_cell_w(tbl.cell(0, ci), ws[ci])
            fill_cell(tbl.cell(0, ci), h, size=9.2, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
        for ri, it in enumerate(short_list, start=1):
            set_cell_w(tbl.cell(ri, 0), ws[0])
            fill_cell(tbl.cell(ri, 0), f"Câu {it['num']}", size=9.2, bold=True, color=COLOR_DARK)
            set_cell_w(tbl.cell(ri, 1), ws[1])
            fill_cell(tbl.cell(ri, 1), it["label"], size=9.2, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
            set_cell_w(tbl.cell(ri, 2), ws[2])
            fill_cell(tbl.cell(ri, 2), it["ans"], size=9.5, bold=True, color=COLOR_TITLE_RED)
    else:
        # 2 cột đôi cho Vật lí (9 câu -> 5 hàng)
        half = (n + 1) // 2
        tbl = doc.add_table(rows=1 + half, cols=6)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_tbl_borders(tbl)
        ws = [1.5, 5.5, 2.0, 1.5, 5.5, 2.0]
        for ci, h in enumerate(["Câu", "Nội dung", "Đáp án", "Câu", "Nội dung", "Đáp án"]):
            set_cell_w(tbl.cell(0, ci), ws[ci])
            fill_cell(tbl.cell(0, ci), h, size=9.0, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
        left = short_list[:half]
        right = short_list[half:]
        for i in range(half):
            r = i + 1
            for side, lst in enumerate((left, right)):
                bc = side * 3
                for k in range(3):
                    set_cell_w(tbl.cell(r, bc + k), ws[bc + k])
                if i < len(lst):
                    it = lst[i]
                    fill_cell(tbl.cell(r, bc), f"Câu {it['num']}", size=9.0, bold=True, color=COLOR_DARK)
                    fill_cell(tbl.cell(r, bc + 1), it["label"], size=8.8, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
                    fill_cell(tbl.cell(r, bc + 2), it["ans"], size=9.2, bold=True, color=COLOR_TITLE_RED)
                else:
                    for k in range(3):
                        fill_cell(tbl.cell(r, bc + k), "", size=9.0)


def build_answer_doc():
    doc = docx.Document()
    setup_header_footer(doc)

    # Tiêu đề chính
    add_para(doc, "**ĐÁP ÁN VÀ HƯỚNG DẪN GIẢI CHI TIẾT**", size=14.0, bold=True,
             color=COLOR_TITLE_RED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)
    add_para(doc, "**HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I – TRƯỜNG THCS THỐNG NHẤT – KHTN LỚP 9**",
             size=11.0, bold=True, color=COLOR_BLUE, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)
    add_para(doc, "_(Trọn bộ 3 Chủ đề: Hoá học • Vật lí • Sinh học – Năm học 2026 – 2027)_",
             size=9.5, italic=True, color=COLOR_DARK, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")

    # ==================================================================
    # PHẦN A: BẢNG ĐÁP ÁN NHANH CẢ 3 CHỦ ĐỀ
    # ==================================================================
    add_para(doc, "**A. BẢNG ĐÁP ÁN NHANH TRẮC NGHIỆM (CẢ 3 CHỦ ĐỀ)**", size=11.5, bold=True,
             color=COLOR_TITLE_RED, space_before=1, space_after=2)

    for title, mcq, tf, short in [
        ('1. CHỦ ĐỀ "CHẤT VÀ SỰ BIẾN ĐỔI CHẤT" (HOÁ HỌC)', HOA_MCQ, HOA_TF, HOA_SHORT),
        ('2. CHỦ ĐỀ "NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI" (VẬT LÍ)', LY_MCQ, LY_TF, LY_SHORT),
        ('3. CHỦ ĐỀ "VẬT SỐNG" (SINH HỌC)', SINH_MCQ, SINH_TF, SINH_SHORT),
    ]:
        add_para(doc, f"**{title}**", size=10.5, bold=True, color=COLOR_BLUE, space_before=5, space_after=2)
        add_para(doc, "**Dạng 1 – Trắc nghiệm nhiều lựa chọn:**", size=9.5, bold=True, color=COLOR_GREEN, space_before=1, space_after=1.5)
        add_quick_mcq_table(doc, mcq)
        add_para(doc, "**Dạng 2 – Trắc nghiệm Đúng/Sai:**", size=9.5, bold=True, color=COLOR_GREEN, space_before=3, space_after=1.5)
        add_quick_tf_table(doc, tf)
        add_para(doc, "**Dạng 3 – Trắc nghiệm trả lời ngắn:**", size=9.5, bold=True, color=COLOR_GREEN, space_before=3, space_after=1.5)
        add_quick_short_table(doc, short)

    doc.add_page_break()

    # ==================================================================
    # PHẦN B: HƯỚNG DẪN GIẢI CHI TIẾT (THUẦN ĐOẠN VĂN BẢN, KHÔNG DÙNG BẢNG)
    # ==================================================================
    add_para(doc, "**B. HƯỚNG DẪN GIẢI CHI TIẾT TỪNG CHỦ ĐỀ**", size=12.0, bold=True,
             color=COLOR_TITLE_RED, space_before=0, space_after=4)

    def render_domain_solutions(domain_title, mcq, tf, short, essay, extra_theory_ans=None):
        add_para(doc, f"**{domain_title}**", size=11.5, bold=True, color=COLOR_DOMAIN,
                 space_before=5, space_after=2.5)

        if extra_theory_ans:
            add_para(doc, "**A. GỢI Ý ĐIỀN CHỖ TRỐNG KIẾN THỨC TRỌNG TÂM**", size=10.5, bold=True,
                     color=COLOR_GREEN, space_before=2, space_after=1.5)
            for ln in extra_theory_ans:
                add_para(doc, f"• {ln}", size=10.0, left_indent=0.45, space_before=0.8, space_after=1.2)

        add_para(doc, "**I. TRẮC NGHIỆM – DẠNG 1: NHIỀU LỰA CHỌN**", size=10.5, bold=True,
                 color=COLOR_GREEN, space_before=3.5, space_after=1.5)
        for it in mcq:
            ans_ltr = it["ans"]
            chosen_opt = next((o.strip() for o in it["opts"] if o.strip().startswith(f"{ans_ltr}.")), "")
            p_h = doc.add_paragraph()
            p_h.paragraph_format.space_before = Pt(2.5)
            p_h.paragraph_format.space_after = Pt(0.8)
            p_h.paragraph_format.line_spacing = 1.15
            set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
            set_run_style(p_h.add_run(f"Chọn {ans_ltr}"), font_size=10.5, bold=True, color=COLOR_TITLE_RED)
            if chosen_opt:
                set_run_style(p_h.add_run("  ("), font_size=9.8, italic=True, color=COLOR_DARK)
                render_inline(p_h, chosen_opt, base_size=9.8, base_italic=True, base_color=COLOR_DARK)
                set_run_style(p_h.add_run(")"), font_size=9.8, italic=True, color=COLOR_DARK)
            for ln in it["sol"]:
                add_para(doc, f"– {ln}", size=10.0, left_indent=0.5, space_before=0.5, space_after=1.0)

        add_para(doc, "**I. TRẮC NGHIỆM – DẠNG 2: ĐÚNG / SAI**", size=10.5, bold=True,
                 color=COLOR_GREEN, space_before=4.5, space_after=1.5)
        for it in tf:
            summary_str = "  |  ".join(f"{chr(97 + idx)}) {a}" for idx, (_, a) in enumerate(it["items"]))
            p_h = doc.add_paragraph()
            p_h.paragraph_format.space_before = Pt(2.5)
            p_h.paragraph_format.space_after = Pt(1.0)
            set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
            set_run_style(p_h.add_run(summary_str), font_size=10.2, bold=True, color=COLOR_TITLE_RED)
            for ln in it["sol"]:
                add_para(doc, ln, size=10.0, left_indent=0.5, space_before=0.6, space_after=1.0)

        add_para(doc, "**I. TRẮC NGHIỆM – DẠNG 3: TRẢ LỜI NGẮN**", size=10.5, bold=True,
                 color=COLOR_GREEN, space_before=4.5, space_after=1.5)
        for it in short:
            p_h = doc.add_paragraph()
            p_h.paragraph_format.space_before = Pt(2.5)
            p_h.paragraph_format.space_after = Pt(1.0)
            set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
            set_run_style(p_h.add_run("Đáp án: "), font_size=10.2, bold=True, color=COLOR_DARK)
            render_inline(p_h, it["ans"], base_size=10.2, base_bold=True, base_color=COLOR_TITLE_RED)
            for ln in it["sol"]:
                add_para(doc, ln, size=10.0, left_indent=0.5, space_before=0.6, space_after=1.0)

        add_para(doc, "**II. TỰ LUẬN**", size=10.5, bold=True, color=COLOR_GREEN,
                 space_before=4.5, space_after=1.5)
        for it in essay:
            p_h = doc.add_paragraph()
            p_h.paragraph_format.space_before = Pt(3.0)
            p_h.paragraph_format.space_after = Pt(1.2)
            set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
            render_inline(p_h, f"**{it['title']}**", base_size=10.5, base_bold=True, base_color=COLOR_DARK)
            for ln in it["sol"]:
                add_para(doc, ln, size=10.0, left_indent=0.5, space_before=0.6, space_after=1.2)

    render_domain_solutions('CHỦ ĐỀ 1: "CHẤT VÀ SỰ BIẾN ĐỔI CHẤT" (HOÁ HỌC)',
                            HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY)
    doc.add_page_break()
    render_domain_solutions('CHỦ ĐỀ 2: "NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI" (VẬT LÍ)',
                            LY_MCQ, LY_TF, LY_SHORT, LY_ESSAY)
    doc.add_page_break()
    render_domain_solutions('CHỦ ĐỀ 3: "VẬT SỐNG" (SINH HỌC)',
                            SINH_MCQ, SINH_TF, SINH_SHORT, SINH_ESSAY,
                            extra_theory_ans=SINH_THEORY_ANSWERS)

    add_para(doc, "**— HẾT —**", size=10.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=8, space_after=2)

    doc.save(PATH_ANSWER)
    print(f"[OK] File Dap An  : {PATH_ANSWER}")


if __name__ == "__main__":
    build_student_doc()
    build_answer_doc()
