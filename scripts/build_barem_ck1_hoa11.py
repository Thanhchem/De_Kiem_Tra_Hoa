# -*- coding: utf-8 -*-
"""
Tạo file Barem điểm & Hướng dẫn chấm chi tiết cho Đề Kiểm tra Cuối Học kì I - Hóa học 11
Áp dụng chuẩn FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH).
"""

import os
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_de_kiem_tra import (
    setup_header_footer,
    set_run_style,
    render_rich_text,
    add_p_border_bottom,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
    COLOR_GRAY,
    COLOR_HF_RED,
)

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
OUT_DOCX = os.path.join(OUT_DIR, "Barem_Diem_Huong_Dan_Cham_CK1_Hoa_11.docx")
OUT_PDF = os.path.join(OUT_DIR, "Barem_Diem_Huong_Dan_Cham_CK1_Hoa_11.pdf")


def set_table_borders(table, color="78909C", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:cantSplit'))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:tblHeader'))


def set_col_widths(table, widths_cm):
    table.autofit = False
    for row in table.rows:
        for idx, w in enumerate(widths_cm):
            cell = row.cells[idx]
            cell.width = Cm(w)
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW')
                tcPr.append(tcW)
            tcW.set(qn('w:w'), str(int(w * 567)))
            tcW.set(qn('w:type'), 'dxa')


import re

def render_chem_rich(p, text, base_font="Times New Roman", base_size=10.0, base_bold=False, base_italic=False, base_color=None):
    """
    Hỗ trợ định dạng lồng nhau chuẩn Hóa học:
    - {r}...{/r}: đậm màu đỏ (COLOR_CORRECT)
    - {b}...{/b}: đậm màu mặc định (đen / base_color)
    - _..._: in nghiêng
    - ~...~: chỉ số dưới (Subscript), hỗ trợ nghiêng bên trong nếu dùng _x_
    - ^...^: chỉ số trên (Superscript)
    """
    # Tokenize theo tag đơn giản state-machine
    pattern = re.compile(r'(\{r\}|\{/r\}|\{b\}|\{/b\}|~|\^|_)')
    parts = pattern.split(text)
    bold = base_bold
    italic = base_italic
    sub = False
    sup = False
    color = base_color

    for part in parts:
        if not part:
            continue
        if part == '{r}':
            bold = True
            color = COLOR_CORRECT
        elif part == '{/r}':
            bold = base_bold
            color = base_color
        elif part == '{b}':
            bold = True
        elif part == '{/b}':
            bold = base_bold
        elif part == '~':
            sub = not sub
        elif part == '^':
            sup = not sup
        elif part == '_':
            italic = not italic
        else:
            run = p.add_run(part)
            set_run_style(
                run,
                font_name=base_font,
                font_size=base_size,
                bold=bold,
                italic=italic,
                subscript=sub,
                superscript=sup,
                color=color,
            )


def add_multiline_rich_text(cell, lines, base_size=10.0, space_after=2):
    """Thêm nhiều dòng văn bản giàu định dạng vào một ô bảng."""
    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after if i < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.15
        render_chem_rich(p, line, base_size=base_size)


def build_barem_docx():
    doc = docx.Document()
    setup_header_footer(doc)

    # Giảm nhẹ margin trên/dưới nếu cần nhưng vẫn giữ đúng 1.5 cm chuẩn quy tắc
    # --- KHỐI TIÊU ĐỀ ---
    tbl_hdr = doc.add_table(rows=1, cols=2)
    tbl_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(tbl_hdr)
    set_col_widths(tbl_hdr, [7.2, 10.8])

    c_left = tbl_hdr.cell(0, 0)
    c_right = tbl_hdr.cell(0, 1)
    set_cell_margins(c_left, top=20, bottom=40, left=20, right=40)
    set_cell_margins(c_right, top=20, bottom=40, left=40, right=20)

    p_l1 = c_left.paragraphs[0]
    p_l1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_l1.paragraph_format.space_after = Pt(1)
    set_run_style(p_l1.add_run("LỚP HÓA THẦY TRẦN VĂN THẠNH"), font_size=10.5, bold=True)

    p_l2 = c_left.add_paragraph()
    p_l2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_l2.paragraph_format.space_after = Pt(1)
    set_run_style(p_l2.add_run("HƯỚNG DẪN CHẤM CHÍNH THỨC"), font_size=10.5, bold=True, color=COLOR_CORRECT)

    p_l3 = c_left.add_paragraph()
    p_l3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_l3.paragraph_format.space_after = Pt(0)
    set_run_style(p_l3.add_run("(Barem chấm gồm 02 trang)"), font_size=9.5, italic=True)

    p_r1 = c_right.paragraphs[0]
    p_r1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r1.paragraph_format.space_after = Pt(1)
    set_run_style(p_r1.add_run("ĐÁP ÁN VÀ THANG ĐIỂM (BAREM CHẤM)"), font_size=11.5, bold=True, color=COLOR_PRIMARY)

    p_r2 = c_right.add_paragraph()
    p_r2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r2.paragraph_format.space_after = Pt(1)
    set_run_style(p_r2.add_run("ĐỀ KIỂM TRA CUỐI HỌC KÌ I – MÔN: HÓA HỌC 11"), font_size=10.5, bold=True)

    p_r3 = c_right.add_paragraph()
    p_r3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r3.paragraph_format.space_after = Pt(0)
    set_run_style(p_r3.add_run("Tổng điểm toàn bài: 10,0 điểm (Trắc nghiệm: 7,0 điểm – Tự luận: 3,0 điểm)"), font_size=9.5, italic=True)

    # Đường kẻ ngang phân cách tiêu đề
    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(2)
    p_sep.paragraph_format.space_after = Pt(6)
    add_p_border_bottom(p_sep, color="2E7D32", sz="8")

    # =========================================================================
    # TÓM TẮT CẤU TRÚC ĐIỂM
    # =========================================================================
    p_sum_title = doc.add_paragraph()
    p_sum_title.paragraph_format.space_before = Pt(2)
    p_sum_title.paragraph_format.space_after = Pt(3)
    set_run_style(p_sum_title.add_run("I. PHÂN BỔ THANG ĐIỂM TOÀN ĐỀ (10,0 ĐIỂM)"), font_size=11, bold=True, color=COLOR_SOLUTION)

    tbl_sum = doc.add_table(rows=2, cols=5)
    tbl_sum.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_sum, color="90A4AE", sz="4")
    set_col_widths(tbl_sum, [3.6, 4.4, 3.6, 3.6, 2.8])

    sum_headers = [
        "Phần I (Nhiều lựa chọn)",
        "Phần II (Đúng / Sai)",
        "Phần III (Trả lời ngắn)",
        "Phần IV (Tự luận)",
        "TỔNG ĐIỂM",
    ]
    sum_vals = [
        "12 câu × 0,25 đ = 3,0 đ",
        "2 câu (8 ý) × 0,25 đ = 2,0 đ",
        "4 câu × 0,50 đ = 2,0 đ",
        "3 câu × 1,00 đ = 3,0 đ",
        "10,0 điểm",
    ]
    for j in range(5):
        c_h = tbl_sum.cell(0, j)
        set_cell_background(c_h, "E8F5E9" if j < 4 else "FFEBEE")
        set_cell_margins(c_h, top=45, bottom=45, left=40, right=40)
        p = c_h.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_style(p.add_run(sum_headers[j]), font_size=9.5, bold=True, color=COLOR_PRIMARY if j < 4 else COLOR_CORRECT)

        c_v = tbl_sum.cell(1, j)
        set_cell_margins(c_v, top=45, bottom=45, left=40, right=40)
        p = c_v.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_style(p.add_run(sum_vals[j]), font_size=9.5, bold=(j == 4), color=COLOR_CORRECT if j == 4 else None)

    # =========================================================================
    # PHẦN A: ĐÁP ÁN PHẦN TRẮC NGHIỆM (7,0 ĐIỂM)
    # =========================================================================
    p_a = doc.add_paragraph()
    p_a.paragraph_format.space_before = Pt(8)
    p_a.paragraph_format.space_after = Pt(3)
    set_run_style(p_a.add_run("II. ĐÁP ÁN PHẦN TRẮC NGHIỆM (7,0 ĐIỂM)"), font_size=11, bold=True, color=COLOR_SOLUTION)

    # --- 1. Phần I ---
    p_p1 = doc.add_paragraph()
    p_p1.paragraph_format.space_before = Pt(2)
    p_p1.paragraph_format.space_after = Pt(3)
    render_chem_rich(p_p1, "{b}1. Phần I – Trắc nghiệm nhiều phương án lựa chọn (3,0 điểm):{/b} Mỗi câu chọn đúng được {r}0,25 điểm{/r}.", base_size=10)

    ans_p1 = ["A", "C", "D", "B", "C", "D", "B", "A", "B", "B", "A", "C"]
    tbl_p1 = doc.add_table(rows=2, cols=13)
    tbl_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_p1, color="90A4AE", sz="4")
    set_col_widths(tbl_p1, [1.8] + [1.35] * 12)

    # Cột nhãn
    for r_i, lbl in enumerate(["Câu", "Đáp án"]):
        c = tbl_p1.cell(r_i, 0)
        set_cell_background(c, "E3F2FD" if r_i == 0 else "F5F5F5")
        set_cell_margins(c, top=45, bottom=45, left=40, right=40)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_style(p.add_run(lbl), font_size=9.5, bold=True, color=COLOR_PRIMARY if r_i == 0 else None)

    for idx, ans in enumerate(ans_p1):
        c0 = tbl_p1.cell(0, idx + 1)
        set_cell_background(c0, "E3F2FD")
        set_cell_margins(c0, top=45, bottom=45, left=30, right=30)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        set_run_style(p0.add_run(str(idx + 1)), font_size=9.5, bold=True, color=COLOR_PRIMARY)

        c1 = tbl_p1.cell(1, idx + 1)
        set_cell_margins(c1, top=45, bottom=45, left=30, right=30)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        set_run_style(p1.add_run(ans), font_size=10, bold=True, color=COLOR_CORRECT)

    # --- 2. Phần II ---
    p_p2 = doc.add_paragraph()
    p_p2.paragraph_format.space_before = Pt(7)
    p_p2.paragraph_format.space_after = Pt(3)
    render_chem_rich(p_p2, "{b}2. Phần II – Trắc nghiệm Đúng / Sai (2,0 điểm):{/b} Mỗi ý trả lời đúng được {r}0,25 điểm{/r} (tối đa 1,0 điểm/câu).", base_size=10)

    tbl_p2 = doc.add_table(rows=3, cols=6)
    tbl_p2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_p2, color="90A4AE", sz="4")
    set_col_widths(tbl_p2, [2.4, 3.0, 3.0, 3.0, 3.0, 3.6])

    headers_p2 = ["Câu", "Ý a)", "Ý b)", "Ý c)", "Ý d)", "Điểm tối đa"]
    for j, h in enumerate(headers_p2):
        c = tbl_p2.cell(0, j)
        set_cell_background(c, "E3F2FD")
        set_cell_margins(c, top=45, bottom=45, left=50, right=50)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_style(p.add_run(h), font_size=9.5, bold=True, color=COLOR_PRIMARY)

    rows_p2 = [
        ("Câu 13", ["Đúng", "Đúng", "Đúng", "Sai"], "1,0 điểm (4 × 0,25đ)"),
        ("Câu 14", ["Đúng", "Sai", "Đúng", "Đúng"], "1,0 điểm (4 × 0,25đ)"),
    ]
    for i, (q_lbl, vals, max_pt) in enumerate(rows_p2):
        r_idx = i + 1
        c0 = tbl_p2.cell(r_idx, 0)
        set_cell_margins(c0, top=45, bottom=45, left=50, right=50)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        set_run_style(p0.add_run(q_lbl), font_size=9.5, bold=True)

        for j, v in enumerate(vals):
            cj = tbl_p2.cell(r_idx, j + 1)
            set_cell_margins(cj, top=45, bottom=45, left=50, right=50)
            pj = cj.paragraphs[0]
            pj.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pj.paragraph_format.space_after = Pt(0)
            col = COLOR_PRIMARY if v == "Đúng" else COLOR_CORRECT
            set_run_style(pj.add_run(v), font_size=9.5, bold=True, color=col)

        cl = tbl_p2.cell(r_idx, 5)
        set_cell_margins(cl, top=45, bottom=45, left=50, right=50)
        pl = cl.paragraphs[0]
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pl.paragraph_format.space_after = Pt(0)
        set_run_style(pl.add_run(max_pt), font_size=9.0, italic=True)

    # Ghi chú giải thích ngắn cho ý sai phần Đúng/Sai
    p_p2_note = doc.add_paragraph()
    p_p2_note.paragraph_format.space_before = Pt(3)
    p_p2_note.paragraph_format.space_after = Pt(2)
    render_chem_rich(
        p_p2_note,
        "_Lưu ý kiểm chứng ý Sai:_ Câu 13d sai vì trong phản ứng SO~2~ + 2H~2~S → 3S + 2H~2~O, số oxi hóa của S giảm từ +4 xuống 0 nên SO~2~ là chất oxi hóa; Câu 14b sai vì HOOC–COOH là carboxylic acid (nhóm –COOH), không phải alcohol.",
        base_size=9.0,
        base_color=COLOR_GRAY,
    )

    # --- 3. Phần III ---
    p_p3 = doc.add_paragraph()
    p_p3.paragraph_format.space_before = Pt(5)
    p_p3.paragraph_format.space_after = Pt(3)
    render_chem_rich(p_p3, "{b}3. Phần III – Trắc nghiệm trả lời ngắn (2,0 điểm):{/b} Mỗi câu trả lời đúng được {r}0,5 điểm{/r}.", base_size=10)

    tbl_p3 = doc.add_table(rows=3, cols=5)
    tbl_p3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_p3, color="90A4AE", sz="4")
    set_col_widths(tbl_p3, [2.8, 3.8, 3.8, 3.8, 3.8])

    p3_data = [
        ("Câu 15", "1,7", "pH = –lg(0,02) ≈ 1,70 → 1,7"),
        ("Câu 16", "1", "Chỉ quá trình (3) là chiết"),
        ("Câu 17", "4", "C~2~H~4~O~2~ (M = 60) → 4 nguyên tử H"),
        ("Câu 18", "4", "HCOOH, C~2~H~6~O, CH~3~COOH, CH~3~Cl"),
    ]
    for r_i, lbl in enumerate(["Câu", "Đáp án (0,5đ/câu)", "Tóm tắt căn cứ"]):
        c = tbl_p3.cell(r_i, 0)
        set_cell_background(c, "E3F2FD" if r_i == 0 else "F5F5F5")
        set_cell_margins(c, top=45, bottom=45, left=50, right=50)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_style(p.add_run(lbl), font_size=9.5, bold=True, color=COLOR_PRIMARY if r_i == 0 else None)

    for j, (q_lbl, ans, note) in enumerate(p3_data):
        c0 = tbl_p3.cell(0, j + 1)
        set_cell_background(c0, "E3F2FD")
        set_cell_margins(c0, top=45, bottom=45, left=40, right=40)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        set_run_style(p0.add_run(q_lbl), font_size=9.5, bold=True, color=COLOR_PRIMARY)

        c1 = tbl_p3.cell(1, j + 1)
        set_cell_margins(c1, top=45, bottom=45, left=40, right=40)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        set_run_style(p1.add_run(ans), font_size=10.5, bold=True, color=COLOR_CORRECT)

        c2 = tbl_p3.cell(2, j + 1)
        set_cell_margins(c2, top=40, bottom=40, left=40, right=40)
        p2 = c2.paragraphs[0]
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(0)
        render_chem_rich(p2, note, base_size=8.8, base_italic=True, base_color=COLOR_GRAY)

    # =========================================================================
    # PHẦN B: HƯỚNG DẪN CHẤM VÀ THANG ĐIỂM PHẦN TỰ LUẬN (3,0 ĐIỂM)
    # =========================================================================
    p_b = doc.add_paragraph()
    p_b.paragraph_format.space_before = Pt(10)
    p_b.paragraph_format.space_after = Pt(4)
    set_run_style(p_b.add_run("III. HƯỚNG DẪN CHẤM VÀ BIỂU ĐIỂM CHI TIẾT PHẦN TỰ LUẬN (3,0 ĐIỂM)"), font_size=11, bold=True, color=COLOR_SOLUTION)

    rubric_rows = [
        # --- CÂU 19 (1,0 điểm) ---
        (
            "Câu 19",
            "Giai đoạn 1\n(Đốt quặng)",
            [
                "Đốt cháy quặng pyrite sắt trong không khí:",
                "4FeS~2~ + 11O~2~  ──(t^o^)──→  2Fe~2~O~3~ + 8SO~2~",
            ],
            "0,25 đ",
            True,
        ),
        (
            "",
            "Giai đoạn 2\n(Oxi hóa SO~2~)",
            [
                "Oxi hóa SO~2~ thành SO~3~ (phản ứng thuận nghịch có xúc tác và nhiệt độ):",
                "2SO~2~ + O~2~  ⇌  2SO~3~    (điều kiện: V~2~O~5~, 450^o^C – 500^o^C)",
            ],
            "0,25 đ",
            False,
        ),
        (
            "",
            "Giai đoạn 3\n(Tạo oleum)",
            [
                "Dùng dung dịch H~2~SO~4~ đặc (98%) hấp thụ SO~3~ tạo oleum:",
                "H~2~SO~4~ + _n_SO~3~  →  H~2~SO~4~·_n_SO~3~",
            ],
            "0,25 đ",
            False,
        ),
        (
            "",
            "Giai đoạn 4\n(Pha loãng oleum)",
            [
                "Pha loãng oleum bằng lượng nước thích hợp thu được sulfuric acid đặc:",
                "H~2~SO~4~·_n_SO~3~ + _n_H~2~O  →  (_n_ + 1)H~2~SO~4~",
            ],
            "0,25 đ",
            False,
        ),
        # --- CÂU 20 (1,0 điểm) ---
        (
            "Câu 20",
            "Ý a)\n(0,75 điểm)",
            [
                "Viết đúng và đủ 3 công thức cấu tạo thu gọn của C~3~H~8~O (mỗi CTCT đúng được {r}0,25 đ{/r}):",
                "• CH~3~–CH~2~–CH~2~–OH  _(propan-1-ol)_",
                "• CH~3~–CH(OH)–CH~3~  _(propan-2-ol)_",
                "• CH~3~–O–CH~2~–CH~3~  _(ethyl methyl ether / methoxyethane)_",
            ],
            "0,25 đ\n0,25 đ\n0,25 đ",
            True,
        ),
        (
            "",
            "Ý b)\n(0,25 điểm)",
            [
                "Chỉ rõ đúng loại nhóm chức trong từng đồng phân:",
                "• Hai đồng phân CH~3~–CH~2~–CH~2~–OH và CH~3~–CH(OH)–CH~3~ chứa nhóm chức {r}alcohol{/r} (nhóm –OH liên kết với nguyên tử C no).",
                "• Đồng phân CH~3~–O–CH~2~–CH~3~ chứa nhóm chức {r}ether{/r} (nhóm –O–).",
            ],
            "0,125 đ\n\n0,125 đ",
            False,
        ),
        # --- CÂU 21 (1,0 điểm) ---
        (
            "Câu 21",
            "Ý a)\n(0,25 điểm)",
            [
                "Dựa vào phổ khối lượng (MS) của X, mảnh ion phân tử [M^+^] có giá trị _m/z_ lớn nhất bằng 86.",
                "⇒ Phân tử khối của hợp chất hữu cơ X là: {r}M~X~ = 86{/r} (amu hoặc g/mol).",
            ],
            "0,25 đ",
            True,
        ),
        (
            "",
            "Ý b)\nBước 1\n(0,25 điểm)",
            [
                "Đặt công thức phân tử của X là C~_x_~H~_y_~O~_z_~ (_x, y, z_ nguyên dương).",
                "• _Cách 1 (Tính trực tiếp):_ Thiết lập đúng công thức:",
                "  _x_ = (%C · M~X~) / (12 · 100);   _y_ = (%H · M~X~) / (1 · 100);   _z_ = (%O · M~X~) / (16 · 100)",
                "• _Cách 2 (Qua CTĐGN):_ Lập tỉ lệ _x_ : _y_ : _z_ = 55,81/12 : 6,98/1 : 37,21/16 = 4,651 : 6,980 : 2,326 = 2 : 3 : 1 ⇒ Công thức đơn giản nhất là C~2~H~3~O.",
            ],
            "0,25 đ",
            False,
        ),
        (
            "",
            "Ý b)\nBước 2\n(0,25 điểm)",
            [
                "Thay số tính đúng các chỉ số (hoặc tìm hệ số _n_):",
                "• _Cách 1:_ _x_ = (55,81 × 86) / 1200 ≈ 4;   _y_ = (6,98 × 86) / 100 ≈ 6;   _z_ = (37,21 × 86) / 1600 ≈ 2.",
                "• _Cách 2:_ CTPT dạng (C~2~H~3~O)~_n_~ có M~X~ = (12×2 + 1×3 + 16)_n_ = 43_n_ = 86 ⇒ _n_ = 2.",
            ],
            "0,25 đ",
            False,
        ),
        (
            "",
            "Ý b)\nBước 3\n(0,25 điểm)",
            [
                "Kết luận đúng công thức phân tử của hợp chất hữu cơ X là: {r}C~4~H~6~O~2~{/r}.",
            ],
            "0,25 đ",
            False,
        ),
    ]

    tbl_tl = doc.add_table(rows=len(rubric_rows) + 1, cols=3)
    tbl_tl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_tl, color="78909C", sz="6")
    col_widths_tl = [2.6, 13.2, 2.2]

    headers_tl = ["Câu / Ý", "Nội dung đáp án & Yêu cầu cần đạt", "Điểm"]
    set_row_header(tbl_tl.rows[0])
    set_row_cant_split(tbl_tl.rows[0])
    for j, h in enumerate(headers_tl):
        c = tbl_tl.cell(0, j)
        set_cell_background(c, "DCE775" if j == 2 else "CFD8DC")
        set_cell_margins(c, top=70, bottom=70, left=80, right=80)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_style(p.add_run(h), font_size=10, bold=True, color=RGBColor(0x26, 0x32, 0x38))

    for i, (q_name, sub_lbl, content_lines, score_str, is_new_q) in enumerate(rubric_rows):
        row = tbl_tl.rows[i + 1]
        set_row_cant_split(row)

        c0, c1, c2 = row.cells[0], row.cells[1], row.cells[2]
        for cell in (c0, c1, c2):
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(c0, top=55, bottom=55, left=60, right=60)
        set_cell_margins(c1, top=55, bottom=55, left=90, right=90)
        set_cell_margins(c2, top=55, bottom=55, left=50, right=50)

        if is_new_q:
            set_cell_background(c0, "F1F8E9")

        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        if q_name:
            set_run_style(p0.add_run(q_name + "\n"), font_size=10, bold=True, color=COLOR_PRIMARY)
            set_run_style(p0.add_run("(1,0 điểm)\n"), font_size=8.5, italic=True, color=COLOR_GRAY)
        render_chem_rich(p0, sub_lbl, base_size=9.2, base_bold=True)

        add_multiline_rich_text(c1, content_lines, base_size=9.8, space_after=2)

        p2 = c2.paragraphs[0]
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(0)
        set_run_style(p2.add_run(score_str), font_size=9.8, bold=True, color=COLOR_CORRECT)

    set_col_widths(tbl_tl, col_widths_tl)

    # =========================================================================
    # QUY ƯỚC CHẤM BÀI CHUNG
    # =========================================================================
    p_nt = doc.add_paragraph()
    p_nt.paragraph_format.space_before = Pt(8)
    p_nt.paragraph_format.space_after = Pt(2)
    set_run_style(p_nt.add_run("IV. QUY ƯỚC CHẤM BÀI CHUNG:"), font_size=10.5, bold=True, color=COLOR_SOLUTION)

    notes = [
        "{b}1. Nguyên tắc chung:{/b} Học sinh giải theo cách khác đúng bản chất hóa học và cho kết quả chính xác vẫn được hưởng trọn số điểm của phần/ý tương ứng. Điểm toàn bài được làm tròn theo quy chế hiện hành.",
        "{b}2. Câu 19 (Phương trình hóa học):{/b} Mỗi phương trình viết đúng chất tham gia, sản phẩm, cân bằng đúng và ghi đủ điều kiện (nhiệt độ t^o^ ở PT 1; mũi tên thuận nghịch ⇌, V~2~O~5~, 450^o^C – 500^o^C ở PT 2) được 0,25 điểm. Thiếu hoặc sai hệ số cân bằng HOẶC thiếu/sai điều kiện phản ứng trừ {r}0,125 điểm/phương trình{/r} (thiếu cả hai không cho điểm PT đó). Trường hợp học sinh viết gộp bước 3 và 4 thành SO~3~ + H~2~O → H~2~SO~4~ cho tối đa {r}0,25 điểm{/r} cho cả giai đoạn hấp thụ.",
        "{b}3. Câu 20 (Đồng phân & nhóm chức):{/b} Học sinh viết công thức cấu tạo đầy đủ hoặc viết gọn (vd: C~2~H~5~–O–CH~3~) thể hiện rõ mạch carbon và vị trí nhóm chức đều được đủ điểm; không bắt buộc gọi tên thay thế. Nếu viết thừa công thức sai hoặc trùng lặp thì không cho điểm công thức đó.",
        "{b}4. Câu 21 (Phổ MS & CTPT):{/b} Học sinh làm tròn số trung gian hợp lí và tính ra đúng _x_ = 4, _y_ = 6, _z_ = 2, kết luận đúng {r}C~4~H~6~O~2~{/r} vẫn hưởng trọn điểm. Thiếu bước tính mà chỉ ghi đáp số chỉ cho tối đa 0,25 điểm cho phần kết luận.",
        "{b}5. Phần III (Trả lời ngắn):{/b} Chấp nhận cả dấu phẩy thập phân (1,7) và dấu chấm thập phân (1.7) ở Câu 15.",
    ]
    for line in notes:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.35)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15
        render_chem_rich(p, line, base_size=9.5)

    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(6)
    p_end.paragraph_format.space_after = Pt(0)
    set_run_style(p_end.add_run("-------------------- HẾT HƯỚNG DẪN CHẤM --------------------"), font_size=10, bold=True)

    os.makedirs(OUT_DIR, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"[OK] Đã tạo file Word: {OUT_DOCX}")


def export_pdf_via_word(docx_path, pdf_path):
    """Chuyển đổi .docx sang .pdf bằng Microsoft Word COM (Windows) hoặc LibreOffice nếu có."""
    try:
        import win32com.client
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(docx_path))
        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)  # 17 = wdFormatPDF
        pages = doc.ComputeStatistics(2)  # 2 = wdStatisticPages
        doc.Close(False)
        word.Quit()
        print(f"[OK] Đã xuất PDF qua MS Word: {pdf_path} ({pages} trang)")
        return pages
    except Exception as e:
        print(f"[INFO] Không xuất được qua Word COM ({e}), thử soffice...")
        import subprocess
        res = subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf", "--outdir", os.path.dirname(pdf_path), docx_path],
            capture_output=True, text=True
        )
        if res.returncode == 0 and os.path.exists(pdf_path):
            print(f"[OK] Đã xuất PDF qua LibreOffice: {pdf_path}")
            return None
        print(f"[WARN] Không xuất được PDF tự động: {res.stderr}")
        return None


if __name__ == "__main__":
    build_barem_docx()
    export_pdf_via_word(OUT_DOCX, OUT_PDF)
