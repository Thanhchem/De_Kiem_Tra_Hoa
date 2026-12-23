# -*- coding: utf-8 -*-
r"""
TẠO FILE ĐÁP ÁN & HƯỚNG DẪN GIẢI CHI TIẾT (ĐÁNH SỐ LIÊN TỤC CÂU 1 – CÂU 66)
TRƯỜNG THCS THỐNG NHẤT – HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I – KHTN LỚP 9
Khớp 100% thứ tự câu trong bản Học sinh 6 trang (Câu 1 -> Câu 66):
- Phần I (Trắc nghiệm nhiều lựa chọn): Câu 1 – Câu 28
- Dạng 2 (Trắc nghiệm Đúng/Sai):       Câu 29 – Câu 37
- Dạng 3 (Trắc nghiệm Trả lời ngắn):   Câu 38 – Câu 52
- Phần II (Tự luận):                   Câu 53 – Câu 66

Xuất file:
  c:\Antigravity_Thanh\San_Pham\Dap_An_Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_66Cau.docx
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
    COLOR_BORDER_GREY_HEX,
    add_p_border_bottom,
    set_run_style,
    setup_header_footer,
)
from data_khtn9_ck1_thongnhat import (
    HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
    LY_MCQ, LY_TF, LY_SHORT, LY_ESSAY,
    SINH_MCQ, SINH_TF, SINH_SHORT, SINH_ESSAY,
)

OUTPUT_PATH = r"c:\Antigravity_Thanh\San_Pham\Dap_An_Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_66Cau.docx"

COLOR_TITLE_RED = RGBColor(192, 0, 0)       # #C00000
COLOR_GREEN = RGBColor(46, 125, 50)         # #2E7D32
COLOR_BLUE = RGBColor(21, 101, 192)         # #1565C0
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
                    set_run_style(p.add_run(st[1:-1]), font_size=base_size, bold=is_bold, italic=True, subscript=True, color=base_color)
                elif st.startswith("^") and st.endswith("^"):
                    set_run_style(p.add_run(st[1:-1]), font_size=base_size, bold=is_bold, italic=True, superscript=True, color=base_color)
                else:
                    set_run_style(p.add_run(st), font_size=base_size, bold=is_bold, italic=True, color=base_color)
        elif tok.startswith("~") and tok.endswith("~"):
            set_run_style(p.add_run(tok[1:-1]), font_size=base_size, bold=is_bold, italic=base_italic, subscript=True, color=base_color)
        elif tok.startswith("^") and tok.endswith("^"):
            set_run_style(p.add_run(tok[1:-1]), font_size=base_size, bold=is_bold, italic=base_italic, superscript=True, color=base_color)
        else:
            set_run_style(p.add_run(tok), font_size=base_size, bold=is_bold, italic=base_italic, color=base_color)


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


def set_cell_bg(cell, fill_hex):
    cell._element.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_tbl_borders(tbl, color=COLOR_BORDER_HEX, sz="6"):
    tblPr = tbl._element.xpath("w:tblPr")
    if tblPr:
        tblPr[0].append(parse_xml(f"""
            <w:tblBorders {nsdecls("w")}>
                <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            </w:tblBorders>
        """))


def set_cell_pad(cell, top=42, bottom=42, left=60, right=60):
    cell._element.get_or_add_tcPr().append(parse_xml(f"""
        <w:tcMar {nsdecls("w")}>
            <w:top w:w="{top}" w:type="dxa"/>
            <w:bottom w:w="{bottom}" w:type="dxa"/>
            <w:left w:w="{left}" w:type="dxa"/>
            <w:right w:w="{right}" w:type="dxa"/>
        </w:tcMar>
    """))


def set_cell_w(cell, cm_val):
    cell.width = Cm(cm_val)
    cell._element.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(cm_val * 567)}" w:type="dxa"/>'))


def fill_cell(cell, text, size=9.0, bold=False, color=None, align=WD_ALIGN_PARAGRAPH.CENTER, bg=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.text = ""
    p.alignment = align
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(0.5)
    p.paragraph_format.line_spacing = 1.06
    render_inline(p, text, base_size=size, base_bold=bold, base_color=color)
    if bg:
        set_cell_bg(cell, bg)
    set_cell_pad(cell)


def build_ordered_66():
    p1 = [{**it, "num": i + 1} for i, it in enumerate(HOA_MCQ + LY_MCQ + SINH_MCQ)]
    p2 = [{**it, "num": 29 + i} for i, it in enumerate(HOA_TF + LY_TF + SINH_TF)]
    p3 = [{**it, "num": 38 + i} for i, it in enumerate(HOA_SHORT + LY_SHORT + SINH_SHORT)]
    p4 = [{**it, "num": 53 + i} for i, it in enumerate(HOA_ESSAY + LY_ESSAY + SINH_ESSAY)]
    assert len(p1) == 28 and len(p2) == 9 and len(p3) == 15 and len(p4) == 14
    return p1, p2, p3, p4


def build_doc():
    p1, p2, p3, p4 = build_ordered_66()

    doc = docx.Document()
    setup_header_footer(doc)

    # ===== TIÊU ĐỀ =====
    add_para(doc, "**ĐÁP ÁN VÀ HƯỚNG DẪN GIẢI CHI TIẾT**", size=14.0, bold=True,
             color=COLOR_TITLE_RED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)
    add_para(doc, "**TRƯỜNG THCS THỐNG NHẤT – HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I – KHTN 9**",
             size=11.0, bold=True, color=COLOR_BLUE, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)
    add_para(doc, "_(Đánh số liên tục Câu 1 – Câu 66: 28 TNKQ • 9 Đúng/Sai • 15 Trả lời ngắn • 14 Tự luận)_",
             size=9.5, italic=True, color=COLOR_DARK, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=3)
    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")

    # ==================================================================
    # A. BẢNG ĐÁP ÁN NHANH (CÂU 1 – CÂU 52)
    # ==================================================================
    add_para(doc, "**A. BẢNG ĐÁP ÁN NHANH (CÂU 1 – CÂU 52)**", size=11.5, bold=True,
             color=COLOR_TITLE_RED, space_before=1, space_after=2)

    # I. TNKQ: Câu 1 – 28 (2 khối x 14 câu)
    add_para(doc, "**I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 28)**", size=10.2, bold=True,
             color=COLOR_GREEN, space_before=1, space_after=2)
    chunks = [p1[:14], p1[14:]]
    tbl1 = doc.add_table(rows=4, cols=15)
    tbl1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_tbl_borders(tbl1)
    c0_w = 1.48
    cw = round((18.0 - c0_w) / 14.0, 2)
    for bi, ch in enumerate(chunks):
        rq, ra = bi * 2, bi * 2 + 1
        set_cell_w(tbl1.cell(rq, 0), c0_w)
        set_cell_w(tbl1.cell(ra, 0), c0_w)
        fill_cell(tbl1.cell(rq, 0), "Câu", size=9.0, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
        fill_cell(tbl1.cell(ra, 0), "Đ/A", size=9.0, bold=True, color=COLOR_GREEN)
        for j, it in enumerate(ch):
            set_cell_w(tbl1.cell(rq, j + 1), cw)
            set_cell_w(tbl1.cell(ra, j + 1), cw)
            fill_cell(tbl1.cell(rq, j + 1), str(it["num"]), size=9.0, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
            fill_cell(tbl1.cell(ra, j + 1), it["ans"], size=9.5, bold=True, color=COLOR_TITLE_RED)

    # Dạng 2: Đúng/Sai Câu 29 – 37
    add_para(doc, "**DẠNG 2: TRẮC NGHIỆM ĐÚNG/SAI (Câu 29 – Câu 37)**", size=10.2, bold=True,
             color=COLOR_GREEN, space_before=4, space_after=2)
    tbl2 = doc.add_table(rows=1 + len(p2), cols=3)
    tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_tbl_borders(tbl2)
    w2 = [1.65, 9.65, 6.7]
    for ci, h in enumerate(["Câu", "Nội dung câu hỏi", "Đáp án từng ý"]):
        set_cell_w(tbl2.cell(0, ci), w2[ci])
        fill_cell(tbl2.cell(0, ci), h, size=9.0, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
    for ri, it in enumerate(p2, start=1):
        set_cell_w(tbl2.cell(ri, 0), w2[0])
        fill_cell(tbl2.cell(ri, 0), f"Câu {it['num']}", size=9.0, bold=True, color=COLOR_DARK)
        set_cell_w(tbl2.cell(ri, 1), w2[1])
        fill_cell(tbl2.cell(ri, 1), it["summary"], size=8.9, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
        set_cell_w(tbl2.cell(ri, 2), w2[2])
        toks = []
        for idx, (_, a) in enumerate(it["items"]):
            ltr = chr(97 + idx)
            sh = "Đ" if a.startswith("Đ") else "S"
            toks.append(f"{ltr}) **{sh}**" if sh == "Đ" else f"{ltr}) {sh}")
        fill_cell(tbl2.cell(ri, 2), " | ".join(toks), size=8.8, color=COLOR_TITLE_RED)

    # Dạng 3: Trả lời ngắn Câu 38 – 52 (2 cột đôi -> 8 hàng)
    add_para(doc, "**DẠNG 3: TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 38 – Câu 52)**", size=10.2, bold=True,
             color=COLOR_GREEN, space_before=4, space_after=2)
    half = 8
    tbl3 = doc.add_table(rows=1 + half, cols=6)
    tbl3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_tbl_borders(tbl3)
    w3 = [1.45, 5.25, 2.3, 1.45, 5.25, 2.3]
    for ci, h in enumerate(["Câu", "Nội dung tóm tắt", "Đáp án", "Câu", "Nội dung tóm tắt", "Đáp án"]):
        set_cell_w(tbl3.cell(0, ci), w3[ci])
        fill_cell(tbl3.cell(0, ci), h, size=8.8, bold=True, color=COLOR_GREEN, bg=COLOR_HEADER_BG_HEX)
    left3, right3 = p3[:half], p3[half:]
    for i in range(half):
        r = i + 1
        for side, lst in enumerate((left3, right3)):
            bc = side * 3
            for k in range(3):
                set_cell_w(tbl3.cell(r, bc + k), w3[bc + k])
            if i < len(lst):
                it = lst[i]
                fill_cell(tbl3.cell(r, bc), f"Câu {it['num']}", size=8.8, bold=True, color=COLOR_DARK)
                fill_cell(tbl3.cell(r, bc + 1), it["label"], size=8.6, align=WD_ALIGN_PARAGRAPH.LEFT, color=COLOR_DARK)
                fill_cell(tbl3.cell(r, bc + 2), it["ans"], size=9.0, bold=True, color=COLOR_TITLE_RED)
            else:
                for k in range(3):
                    fill_cell(tbl3.cell(r, bc + k), "", size=8.8)

    doc.add_page_break()

    # ==================================================================
    # B. HƯỚNG DẪN GIẢI CHI TIẾT (CÂU 1 – CÂU 66, KHÔNG DÙNG BẢNG)
    # ==================================================================
    add_para(doc, "**B. HƯỚNG DẪN GIẢI CHI TIẾT (CÂU 1 – CÂU 66)**", size=12.0, bold=True,
             color=COLOR_TITLE_RED, space_before=0, space_after=3)

    # I. TNKQ (Câu 1 – 28)
    add_para(doc, "**I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 – Câu 28)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=2, space_after=2)
    for it in p1:
        ans_ltr = it["ans"]
        chosen_opt = next((o.strip() for o in it["opts"] if o.strip().startswith(f"{ans_ltr}.")), "")
        p_h = doc.add_paragraph()
        p_h.paragraph_format.space_before = Pt(2.2)
        p_h.paragraph_format.space_after = Pt(0.8)
        p_h.paragraph_format.line_spacing = 1.15
        set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
        set_run_style(p_h.add_run(f"Chọn {ans_ltr}"), font_size=10.5, bold=True, color=COLOR_TITLE_RED)
        if chosen_opt:
            set_run_style(p_h.add_run("  ("), font_size=9.8, italic=True, color=COLOR_DARK)
            render_inline(p_h, chosen_opt, base_size=9.8, base_italic=True, base_color=COLOR_DARK)
            set_run_style(p_h.add_run(")"), font_size=9.8, italic=True, color=COLOR_DARK)
        for ln in it["sol"]:
            add_para(doc, f"– {ln}", size=10.0, left_indent=0.5, space_before=0.5, space_after=0.9)

    # Dạng 2: Đúng/Sai (Câu 29 – 37)
    add_para(doc, "**DẠNG 2: TRẮC NGHIỆM ĐÚNG/SAI (Câu 29 – Câu 37)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=2)
    for it in p2:
        summary_str = "  |  ".join(f"{chr(97 + idx)}) {a}" for idx, (_, a) in enumerate(it["items"]))
        p_h = doc.add_paragraph()
        p_h.paragraph_format.space_before = Pt(2.5)
        p_h.paragraph_format.space_after = Pt(1.0)
        set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
        set_run_style(p_h.add_run(summary_str), font_size=10.2, bold=True, color=COLOR_TITLE_RED)
        for ln in it["sol"]:
            add_para(doc, ln, size=10.0, left_indent=0.5, space_before=0.6, space_after=1.0)

    # Dạng 3: Trả lời ngắn (Câu 38 – 52)
    add_para(doc, "**DẠNG 3: TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 38 – Câu 52)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=2)
    for it in p3:
        p_h = doc.add_paragraph()
        p_h.paragraph_format.space_before = Pt(2.5)
        p_h.paragraph_format.space_after = Pt(1.0)
        set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
        set_run_style(p_h.add_run("Đáp án: "), font_size=10.2, bold=True, color=COLOR_DARK)
        render_inline(p_h, it["ans"], base_size=10.2, base_bold=True, base_color=COLOR_TITLE_RED)
        for ln in it["sol"]:
            add_para(doc, ln, size=10.0, left_indent=0.5, space_before=0.6, space_after=1.0)

    # Phần II: Tự luận (Câu 53 – 66)
    add_para(doc, "**II. TỰ LUẬN (Câu 53 – Câu 66)**", size=11.0, bold=True,
             color=COLOR_GREEN, space_before=5, space_after=2)
    for it in p4:
        p_h = doc.add_paragraph()
        p_h.paragraph_format.space_before = Pt(3.0)
        p_h.paragraph_format.space_after = Pt(1.2)
        set_run_style(p_h.add_run(f"Câu {it['num']}. "), font_size=10.5, bold=True, color=COLOR_BLUE)
        render_inline(p_h, f"**{it['title']}**", base_size=10.5, base_bold=True, base_color=COLOR_DARK)
        for ln in it["sol"]:
            add_para(doc, ln, size=10.0, left_indent=0.5, space_before=0.6, space_after=1.2)

    add_para(doc, "**— HẾT —**", size=10.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=8, space_after=2)

    doc.save(OUTPUT_PATH)
    print(f"[OK] Da xuat file dap an 66 cau: {OUTPUT_PATH}")


if __name__ == "__main__":
    build_doc()
