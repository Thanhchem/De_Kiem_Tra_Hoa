# -*- coding: utf-8 -*-
r"""
TẠO FILE ĐÁP ÁN & HƯỚNG DẪN GIẢI CHI TIẾT (CÂU 1 – CÂU 53)
HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – TRƯỜNG THCS KIM LONG – KHOA HỌC TỰ NHIÊN 8

Chuẩn FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH - 0777.470.803):
- Khổ A4 (21,0 x 29,7 cm), lề 1,5 cm đều 4 phía, Header/Footer cách mép 0,6 cm.
- Header/Footer 1x2 bảng 18,0 cm màu Coral Red (#D32F2F), viền Sage Green (#8BC390).
- Trang 1: Bảng đáp án nhanh (Phần I: Câu 1–26, Phần II: Câu 27–31, Phần III: Câu 32–43).
- Tiếp theo: Hướng dẫn giải chi tiết toàn bộ 53 câu (thuần đoạn văn bản, KHÔNG dùng bảng).
- Xử lý triệt để chỉ số dưới (subscript) và chỉ số trên (superscript) cho công thức hoá học & đơn vị.

Xuất 1 file duy nhất:
  c:\Antigravity_Thanh\San_Pham\Dap_An_Huong_Dan_On_Tap_CK1_KHTN_8_KimLong.docx
"""

import os
import re
import sys
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_HF_RED,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX,
    add_p_border_bottom,
    set_run_style,
    setup_header_footer,
)
from data_khtn8_ck1_kimlong import (
    KHTN1_MCQ, KHTN1_TF, KHTN1_SHORT, KHTN1_ESSAY,
    KHTN2_MCQ, KHTN2_SHORT, KHTN2_ESSAY,
    KHTN3_MCQ, KHTN3_TF, KHTN3_SHORT, KHTN3_ESSAY,
)

OUTPUT_PATH = r"c:\Antigravity_Thanh\San_Pham\Dap_An_Huong_Dan_On_Tap_CK1_KHTN_8_KimLong.docx"

COLOR_TITLE_RED = RGBColor(192, 0, 0)       # #C00000
COLOR_SECTION_GREEN = RGBColor(46, 125, 50) # #2E7D32
COLOR_BLUE = RGBColor(21, 101, 192)         # #1565C0
COLOR_DARK = RGBColor(33, 33, 33)
COLOR_BORDER_HEX = "4CAF50"
COLOR_HEADER_BG_HEX = "E8F5E9"
COLOR_SUB_BG_HEX = "F5FBF5"


def render_inline(p, text, base_size=10.5, base_bold=False, base_italic=False, base_color=None):
    """Render **bold**, _italic_, ~sub~, ^sup^ chính xác bằng Times New Roman."""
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


def set_cell_background(cell, fill_hex):
    tcPr = cell._element.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_table_borders(tbl, color=COLOR_BORDER_HEX, sz="6"):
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


def set_cell_padding(cell, top=55, bottom=55, left=75, right=75):
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = parse_xml(f"""
        <w:tcMar {nsdecls("w")}>
            <w:top w:w="{top}" w:type="dxa"/>
            <w:bottom w:w="{bottom}" w:type="dxa"/>
            <w:left w:w="{left}" w:type="dxa"/>
            <w:right w:w="{right}" w:type="dxa"/>
        </w:tcMar>
    """)
    tcPr.append(tcMar)


def set_cell_width(cell, cm_val):
    cell.width = Cm(cm_val)
    tcPr = cell._element.get_or_add_tcPr()
    tcW = parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(cm_val * 567)}" w:type="dxa"/>')
    tcPr.append(tcW)


def set_cell_text(cell, text, size=9.5, bold=False, color=None, align=WD_ALIGN_PARAGRAPH.CENTER, bg=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.text = ""
    p.alignment = align
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(0.5)
    p.paragraph_format.line_spacing = 1.08
    render_inline(p, text, base_size=size, base_bold=bold, base_color=color)
    if bg:
        set_cell_background(cell, bg)
    set_cell_padding(cell)


def build_ordered_questions():
    """
    Ánh xạ chính xác thứ tự Câu 1 -> Câu 53 theo file PDF:
    - Phần I (Câu 1 – 26): KHTN1_MCQ (1–12), KHTN2_MCQ (13–19), KHTN3_MCQ (20–26)
    - Phần II (Câu 27 – 31): KHTN1_TF (27–29), KHTN3_TF (30–31)
    - Phần III (Câu 32 – 43): KHTN1_SHORT (32–34), KHTN3_SHORT (35–39), KHTN2_SHORT (40–43)
    - Phần IV (Câu 44 – 53): KHTN1_ESSAY (44–47), KHTN2_ESSAY (48–49), KHTN3_ESSAY (50–53)
    """
    mcq_all = KHTN1_MCQ + KHTN2_MCQ + KHTN3_MCQ
    tf_all = KHTN1_TF + KHTN3_TF
    short_all = KHTN1_SHORT + KHTN3_SHORT + KHTN2_SHORT
    essay_all = KHTN1_ESSAY + KHTN2_ESSAY + KHTN3_ESSAY

    assert len(mcq_all) == 26
    assert len(tf_all) == 5
    assert len(short_all) == 12
    assert len(essay_all) == 10

    p1 = [{**it, "num": i + 1} for i, it in enumerate(mcq_all)]
    p2 = [{**it, "num": 27 + i} for i, it in enumerate(tf_all)]
    p3 = [{**it, "num": 32 + i} for i, it in enumerate(short_all)]
    p4 = [{**it, "num": 44 + i} for i, it in enumerate(essay_all)]
    return p1, p2, p3, p4


TF_SUMMARIES = {
    27: "Phản ứng 10 g CaCO~3~ với 100 mL dung dịch HCl 1M (25 °C)",
    28: "Tốc độ phản ứng và các yếu tố ảnh hưởng đến tốc độ phản ứng",
    29: "Dẫn 3,7185 lít CO~2~ (đkc) vào dung dịch nước vôi trong Ca(OH)~2~ dư",
    30: "Các phát biểu về hệ tuần hoàn ở người",
    31: "Các phát biểu về hệ hô hấp ở người",
}

SHORT_LABELS = {
    32: "Số phản ứng nhanh / chậm",
    33: "m~O2~ (4,8 g Mg → 8,0 g MgO)",
    34: "m~CO2~ (25,0 g CaCO~3~ → 14,0 g CaO)",
    35: "Mạch máu đưa máu từ tim đi",
    36: "Mạch máu đưa máu về tim",
    37: "Mạch máu thành mỏng nhất",
    38: "Không điều hoà được môi trường trong",
    39: "Môi trường trong mất cân bằng gây rối loạn",
    40: "Áp suất vật 5 kg, S = 40 dm^2^",
    41: "Cánh tay người là đòn bẩy loại mấy",
    42: "Trọng lượng (p = 1,7.10^4^ N/m^2^; S = 0,04 m^2^)",
    43: "Số dụng cụ ứng dụng đòn bẩy",
}


def build_answer_key_doc():
    p1, p2, p3, p4 = build_ordered_questions()

    doc = docx.Document()
    setup_header_footer(doc)

    # ===== TIÊU ĐỀ CHÍNH =====
    add_para(
        doc,
        "**ĐÁP ÁN VÀ HƯỚNG DẪN GIẢI CHI TIẾT**",
        size=14.0,
        bold=True,
        color=COLOR_TITLE_RED,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0,
        space_after=2,
    )
    add_para(
        doc,
        "**HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – TRƯỜNG THCS KIM LONG – KHOA HỌC TỰ NHIÊN 8**",
        size=11.0,
        bold=True,
        color=COLOR_BLUE,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0,
        space_after=2,
    )
    add_para(
        doc,
        "_(Trọn bộ 53 câu: 26 Trắc nghiệm nhiều lựa chọn • 5 Đúng/Sai • 12 Trả lời ngắn • 10 Tự luận)_",
        size=9.5,
        italic=True,
        color=COLOR_DARK,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0,
        space_after=4,
    )

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")

    # ==================================================================
    # PHẦN A: BẢNG ĐÁP ÁN NHANH (TRANG 1 – TIỆN TRA CỨU / CHẤM BÀI)
    # ==================================================================
    add_para(
        doc,
        "**A. BẢNG ĐÁP ÁN NHANH (CÂU 1 – CÂU 43)**",
        size=11.5,
        bold=True,
        color=COLOR_TITLE_RED,
        space_before=2,
        space_after=3,
    )

    # --- A.1. Bảng đáp án Phần I (Câu 1 – 26, chia 2 hàng x 13 câu) ---
    add_para(
        doc,
        "**I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 26)**",
        size=10.5,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=2,
        space_after=2,
    )

    chunks = [p1[:13], p1[13:]]
    tbl1 = doc.add_table(rows=4, cols=14)
    tbl1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl1)
    col0_w = 1.6
    col_w = round((18.0 - col0_w) / 13.0, 2)

    for block_idx, chunk in enumerate(chunks):
        r_q = block_idx * 2
        r_a = block_idx * 2 + 1
        set_cell_width(tbl1.cell(r_q, 0), col0_w)
        set_cell_width(tbl1.cell(r_a, 0), col0_w)
        set_cell_text(tbl1.cell(r_q, 0), "Câu", size=9.5, bold=True, color=COLOR_SECTION_GREEN, bg=COLOR_HEADER_BG_HEX)
        set_cell_text(tbl1.cell(r_a, 0), "Đ/A", size=9.5, bold=True, color=COLOR_SECTION_GREEN)
        for j, it in enumerate(chunk):
            c_idx = j + 1
            set_cell_width(tbl1.cell(r_q, c_idx), col_w)
            set_cell_width(tbl1.cell(r_a, c_idx), col_w)
            set_cell_text(tbl1.cell(r_q, c_idx), str(it["num"]), size=9.5, bold=True, color=COLOR_SECTION_GREEN, bg=COLOR_HEADER_BG_HEX)
            set_cell_text(tbl1.cell(r_a, c_idx), it["ans"], size=10.0, bold=True, color=COLOR_TITLE_RED)

    # --- A.2. Bảng đáp án Phần II (Câu 27 – 31) ---
    add_para(
        doc,
        "**II. TRẮC NGHIỆM ĐÚNG/SAI (Câu 27 – Câu 31)**",
        size=10.5,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=5,
        space_after=2,
    )

    tbl2 = doc.add_table(rows=1 + len(p2), cols=6)
    tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl2)
    w_p2 = [1.7, 9.5, 1.7, 1.7, 1.7, 1.7]
    headers_p2 = ["Câu", "Nội dung câu hỏi", "Ý a)", "Ý b)", "Ý c)", "Ý d)"]
    for ci, h in enumerate(headers_p2):
        set_cell_width(tbl2.cell(0, ci), w_p2[ci])
        set_cell_text(tbl2.cell(0, ci), h, size=9.5, bold=True, color=COLOR_SECTION_GREEN, bg=COLOR_HEADER_BG_HEX)

    for ri, it in enumerate(p2, start=1):
        set_cell_width(tbl2.cell(ri, 0), w_p2[0])
        set_cell_text(tbl2.cell(ri, 0), f"Câu {it['num']}", size=9.5, bold=True, color=COLOR_DARK)
        set_cell_width(tbl2.cell(ri, 1), w_p2[1])
        set_cell_text(tbl2.cell(ri, 1), TF_SUMMARIES[it["num"]], size=9.5, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
        for oi, (_, ans) in enumerate(it["items"]):
            cell = tbl2.cell(ri, 2 + oi)
            set_cell_width(cell, w_p2[2 + oi])
            is_true = ans.strip().lower().startswith("đ")
            set_cell_text(
                cell,
                "ĐÚNG" if is_true else "SAI",
                size=9.5,
                bold=is_true,
                color=COLOR_TITLE_RED if is_true else COLOR_DARK,
            )

    # --- A.3. Bảng đáp án Phần III (Câu 32 – 43, bố trí 2 cột đôi 6x2 gọn gàng) ---
    add_para(
        doc,
        "**III. TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 32 – Câu 43)**",
        size=10.5,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=5,
        space_after=2,
    )

    tbl3 = doc.add_table(rows=7, cols=6)
    tbl3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl3)
    w_p3 = [1.45, 4.95, 2.6, 1.45, 4.95, 2.6]
    headers_p3 = ["Câu", "Nội dung tóm tắt", "Đáp án", "Câu", "Nội dung tóm tắt", "Đáp án"]
    for ci, h in enumerate(headers_p3):
        set_cell_width(tbl3.cell(0, ci), w_p3[ci])
        set_cell_text(tbl3.cell(0, ci), h, size=9.5, bold=True, color=COLOR_SECTION_GREEN, bg=COLOR_HEADER_BG_HEX)

    left_p3 = p3[:6]
    right_p3 = p3[6:]
    for i in range(6):
        row_idx = i + 1
        for side, item in enumerate((left_p3[i], right_p3[i])):
            base_col = side * 3
            set_cell_width(tbl3.cell(row_idx, base_col), w_p3[base_col])
            set_cell_text(tbl3.cell(row_idx, base_col), f"Câu {item['num']}", size=9.5, bold=True, color=COLOR_DARK)
            set_cell_width(tbl3.cell(row_idx, base_col + 1), w_p3[base_col + 1])
            set_cell_text(tbl3.cell(row_idx, base_col + 1), SHORT_LABELS[item["num"]], size=9.2, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
            set_cell_width(tbl3.cell(row_idx, base_col + 2), w_p3[base_col + 2])
            set_cell_text(tbl3.cell(row_idx, base_col + 2), item["ans"], size=9.5, bold=True, color=COLOR_TITLE_RED)

    # Ngắt trang để Phần B (Giải chi tiết) bắt đầu sạch sẽ ở đầu trang 2
    doc.add_page_break()

    # ==================================================================
    # PHẦN B: HƯỚNG DẪN GIẢI CHI TIẾT TOÀN BỘ 53 CÂU (KHÔNG DÙNG BẢNG)
    # ==================================================================
    add_para(
        doc,
        "**B. HƯỚNG DẪN GIẢI CHI TIẾT (CÂU 1 – CÂU 53)**",
        size=12.0,
        bold=True,
        color=COLOR_TITLE_RED,
        space_before=0,
        space_after=4,
    )

    # --- B.I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – 26) ---
    add_para(
        doc,
        "**I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 26)**",
        size=11.0,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=3,
        space_after=2,
    )

    for it in p1:
        # Tìm text của đáp án đúng để in kèm cho dễ theo dõi
        ans_letter = it["ans"]
        chosen_opt = ""
        for opt in it["opts"]:
            if opt.strip().startswith(f"{ans_letter}."):
                chosen_opt = opt.strip()
                break

        p_head = doc.add_paragraph()
        p_head.paragraph_format.space_before = Pt(2.5)
        p_head.paragraph_format.space_after = Pt(1.0)
        p_head.paragraph_format.line_spacing = 1.15
        r_c = p_head.add_run(f"Câu {it['num']}. ")
        set_run_style(r_c, font_size=10.5, bold=True, color=COLOR_BLUE)
        r_a = p_head.add_run(f"Chọn {ans_letter}")
        set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_TITLE_RED)
        if chosen_opt:
            r_sep = p_head.add_run("  (")
            set_run_style(r_sep, font_size=10.0, italic=True, color=COLOR_DARK)
            render_inline(p_head, chosen_opt, base_size=10.0, base_italic=True, base_color=COLOR_DARK)
            r_end = p_head.add_run(")")
            set_run_style(r_end, font_size=10.0, italic=True, color=COLOR_DARK)

        for ln in it["sol"]:
            add_para(doc, f"– {ln}", size=10.0, left_indent=0.55, space_before=0.5, space_after=1.0)

    # --- B.II. TRẮC NGHIỆM ĐÚNG/SAI (Câu 27 – 31) ---
    add_para(
        doc,
        "**II. TRẮC NGHIỆM ĐÚNG/SAI (Câu 27 – Câu 31)**",
        size=11.0,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=6,
        space_after=2,
    )

    for it in p2:
        summary_str = "  |  ".join(f"{chr(97 + idx)}) {a}" for idx, (_, a) in enumerate(it["items"]))
        p_head = doc.add_paragraph()
        p_head.paragraph_format.space_before = Pt(3.0)
        p_head.paragraph_format.space_after = Pt(1.0)
        p_head.paragraph_format.line_spacing = 1.15
        r_c = p_head.add_run(f"Câu {it['num']}. ")
        set_run_style(r_c, font_size=10.5, bold=True, color=COLOR_BLUE)
        r_s = p_head.add_run(summary_str)
        set_run_style(r_s, font_size=10.5, bold=True, color=COLOR_TITLE_RED)

        for ln in it["sol"]:
            add_para(doc, ln, size=10.0, left_indent=0.55, space_before=0.8, space_after=1.0)

    # --- B.III. TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 32 – 43) ---
    add_para(
        doc,
        "**III. TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 32 – Câu 43)**",
        size=11.0,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=6,
        space_after=2,
    )

    for it in p3:
        p_head = doc.add_paragraph()
        p_head.paragraph_format.space_before = Pt(3.0)
        p_head.paragraph_format.space_after = Pt(1.0)
        p_head.paragraph_format.line_spacing = 1.15
        r_c = p_head.add_run(f"Câu {it['num']}. ")
        set_run_style(r_c, font_size=10.5, bold=True, color=COLOR_BLUE)
        r_lbl = p_head.add_run("Đáp án: ")
        set_run_style(r_lbl, font_size=10.5, bold=True, color=COLOR_DARK)
        render_inline(p_head, it["ans"], base_size=10.5, base_bold=True, base_color=COLOR_TITLE_RED)

        for ln in it["sol"]:
            add_para(doc, ln, size=10.0, left_indent=0.55, space_before=0.8, space_after=1.0)

    # --- B.IV. TỰ LUẬN (Câu 44 – 53) ---
    add_para(
        doc,
        "**IV. TỰ LUẬN (Câu 44 – Câu 53)**",
        size=11.0,
        bold=True,
        color=COLOR_SECTION_GREEN,
        space_before=6,
        space_after=2,
    )

    ESSAY_SHORT_TITLES = {
        44: "Lập phương trình hoá học và nêu ý nghĩa",
        45: "Yếu tố ảnh hưởng đến tốc độ cháy của than & tác dụng các lỗ trên viên than tổ ong",
        46: "Đốt cháy hoàn toàn 12,8 g lưu huỳnh bằng khí oxygen",
        47: "Tính hiệu suất phản ứng giữa 5,4 g Al và bột S dư",
        48: "Tháo đai ốc (bu lông) bằng cờ lê và nối dài cán cờ lê",
        49: "Tác dụng làm quay khi đẩy vuông góc vào tay nắm cửa",
        50: "Tác hại của thói quen nhịn tiểu thường xuyên và cách khắc phục",
        51: "Điều chỉnh chế độ uống nước vào mùa hè để bảo vệ thận",
        52: "Nguy cơ và biện pháp phòng tránh khi uống ít nước, ăn mặn, ít vận động",
        53: "Một số biện pháp bảo vệ sức khoẻ hệ bài tiết ở người",
    }

    for it in p4:
        p_head = doc.add_paragraph()
        p_head.paragraph_format.space_before = Pt(3.5)
        p_head.paragraph_format.space_after = Pt(1.5)
        p_head.paragraph_format.line_spacing = 1.15
        r_c = p_head.add_run(f"Câu {it['num']}. ")
        set_run_style(r_c, font_size=10.5, bold=True, color=COLOR_BLUE)
        render_inline(p_head, f"**{ESSAY_SHORT_TITLES[it['num']]}**", base_size=10.5, base_bold=True, base_color=COLOR_DARK)

        for ln in it["sol"]:
            add_para(doc, ln, size=10.0, left_indent=0.55, space_before=0.8, space_after=1.2)

    add_para(
        doc,
        "**— HẾT —**",
        size=10.5,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=8,
        space_after=2,
    )

    doc.save(OUTPUT_PATH)
    print(f"[OK] Da xuat file dap an: {OUTPUT_PATH}")
    print(f"     Tong so cau: P1={len(p1)}, P2={len(p2)}, P3={len(p3)}, P4={len(p4)} -> {len(p1)+len(p2)+len(p3)+len(p4)} cau.")


if __name__ == "__main__":
    build_answer_key_doc()
