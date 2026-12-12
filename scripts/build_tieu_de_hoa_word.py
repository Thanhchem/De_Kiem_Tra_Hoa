# -*- coding: utf-8 -*-
"""
Tạo file Word (.docx) mẫu Khung Tiêu Đề Đề Kiểm Tra Hóa Học - LỚP HÓA THẦY THẠNH
Theo đúng Form Đề Kiểm Tra chuẩn (A4, lề 1.5 cm, Header/Footer Coral Red & Sage Green).
Bao gồm:
- Khung tiêu đề chỉnh sửa trực tiếp trong Word (viền xanh dương bo góc bằng Rounded Rectangle chứa bảng không viền, vạch đứng xanh, vạch ngang nét đứt xanh, logo nhúng sẵn).
- Kèm phiên bản ảnh HD 600 DPI để lựa chọn.
"""
import os
import sys
import docx
from docx.shared import Cm, Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    COLOR_HF_RED,
    COLOR_HF_GREEN_HEX,
    set_run_style,
    add_page_number_field,
)

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\Tieu_De_De_Hoa"
LOGO_PATH = os.path.join(OUT_DIR, "logo_lop_hoa_thay_thanh.png")
BANNER_HD_PATH = os.path.join(OUT_DIR, "tieu_de_hoa_thay_thanh_hd.png")
OUT_DOCX = os.path.join(OUT_DIR, "Tieu_De_Hoa_Thay_Thanh.docx")

HEADER_BLUE_HEX = "0060DF"
HEADER_BLUE_RGB = RGBColor(0x00, 0x60, 0xDF)
TITLE_RED_RGB = RGBColor(0xD6, 0x00, 0x00)
BLACK_RGB = RGBColor(0x00, 0x00, 0x00)


def setup_page_and_hf(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(1.5)
    sec.right_margin = Cm(1.5)
    sec.header_distance = Cm(0.6)
    sec.footer_distance = Cm(0.6)

    # Header
    header = sec.header
    hp = header.paragraphs[0]
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)
    htbl = header.add_table(rows=1, cols=2, width=Cm(18.0))
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    htbl.autofit = False
    # Remove unused default empty paragraph above table
    hp._element.getparent().remove(hp._element)

    widths = [Cm(8.0), Cm(10.0)]
    for i, w in enumerate(widths):
        cell = htbl.cell(0, i)
        cell.width = w
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="4" w:color="{COLOR_HF_GREEN_HEX}"/>'
            f'</w:tcBorders>'
        ))
    pL = htbl.cell(0, 0).paragraphs[0]
    pL.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pL.paragraph_format.space_after = Pt(2)
    rL = pL.add_run("Tài liệu lưu hành nội bộ")
    set_run_style(rL, font_size=10, italic=True, color=COLOR_HF_RED)

    pR = htbl.cell(0, 1).paragraphs[0]
    pR.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pR.paragraph_format.space_after = Pt(2)
    set_run_style(pR.add_run("Thầy "), font_size=10, color=COLOR_HF_RED)
    set_run_style(pR.add_run("TRẦN VĂN THẠNH"), font_size=10, bold=True, color=COLOR_HF_RED)
    set_run_style(pR.add_run(" - 0777.470.803"), font_size=10, color=COLOR_HF_RED)

    # Footer
    footer = sec.footer
    fp = footer.paragraphs[0]
    ftbl = footer.add_table(rows=1, cols=2, width=Cm(18.0))
    ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ftbl.autofit = False
    fp._element.getparent().remove(fp._element)

    fwidths = [Cm(14.5), Cm(3.5)]
    for i, w in enumerate(fwidths):
        cell = ftbl.cell(0, i)
        cell.width = w
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:bottom w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
            f'<w:top w:val="single" w:sz="6" w:space="4" w:color="{COLOR_HF_GREEN_HEX}"/>'
            f'</w:tcBorders>'
        ))
    fpL = ftbl.cell(0, 0).paragraphs[0]
    fpL.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fpL.paragraph_format.space_before = Pt(2)
    set_run_style(
        fpL.add_run("CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế"),
        font_size=9.5, italic=True, color=COLOR_HF_RED,
    )
    fpR = ftbl.cell(0, 1).paragraphs[0]
    fpR.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fpR.paragraph_format.space_before = Pt(2)
    add_page_number_field(fpR, font_size=10, bold=True, color=COLOR_HF_RED)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(existing)
    parts = []
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            parts.append(f'<w:{side} w:val="none"/>')
        else:
            val, sz, color = spec
            parts.append(f'<w:{side} w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>')
    tcPr.append(parse_xml(f'<w:tcBorders {nsdecls("w")}>{"".join(parts)}</w:tcBorders>'))


def set_cell_margins(cell, top=80, bottom=80, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(existing)
    tcPr.append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))


def add_editable_header_box(doc):
    """Tạo khung tiêu đề chỉnh sửa trực tiếp trong Word (viền xanh dương, vạch chia dọc, vạch đứt ngang, logo)."""
    tbl = doc.add_table(rows=2, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    # Khóa chiều rộng bảng cố định 18.0 cm
    tblPr = tbl._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10206" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    col_widths = [Cm(2.5), Cm(6.7), Cm(8.8)]  # Tổng = 18.0 cm
    for row in tbl.rows:
        for i, w in enumerate(col_widths):
            row.cells[i].width = w

    # Hàng 1: Logo | Lớp Hóa Thầy Thạnh | Đề Kiểm Tra Định Kỳ
    c_logo = tbl.cell(0, 0)
    c_left = tbl.cell(0, 1)
    c_right = tbl.cell(0, 2)

    for c in (c_logo, c_left, c_right):
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Đường viền khung ngoài màu xanh dương (#0060DF), vạch ngăn dọc màu xanh, vạch ngang nét đứt màu xanh
    blue_outer = ("single", "12", HEADER_BLUE_HEX)
    blue_mid_v = ("single", "8", HEADER_BLUE_HEX)
    blue_dash_h = ("dashed", "6", HEADER_BLUE_HEX)

    set_cell_borders(c_logo, top=blue_outer, left=blue_outer, bottom=blue_dash_h, right=None)
    set_cell_borders(c_left, top=blue_outer, left=None, bottom=blue_dash_h, right=blue_mid_v)
    set_cell_borders(c_right, top=blue_outer, left=blue_mid_v, bottom=blue_dash_h, right=blue_outer)

    set_cell_margins(c_logo, top=90, bottom=90, left=100, right=40)
    set_cell_margins(c_left, top=90, bottom=90, left=40, right=100)
    set_cell_margins(c_right, top=90, bottom=90, left=100, right=100)

    # Logo
    p_logo = c_logo.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(0)
    p_logo.add_run().add_picture(LOGO_PATH, width=Cm(2.15))

    # Cột trái: Tên lớp + GV + SĐT
    p1 = c_left.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(5)
    set_run_style(p1.add_run("LỚP HÓA THẦY THẠNH"), font_size=13.5, bold=True, color=HEADER_BLUE_RGB)

    p2 = c_left.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(2)
    set_run_style(p2.add_run("GV: TRẦN VĂN THẠNH"), font_size=11, bold=True, color=BLACK_RGB)

    p3 = c_left.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_before = Pt(0)
    p3.paragraph_format.space_after = Pt(0)
    set_run_style(p3.add_run("SĐT: 0777.470.803"), font_size=11, bold=True, color=BLACK_RGB)

    # Cột phải: Tiêu đề đề thi
    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_before = Pt(0)
    pr1.paragraph_format.space_after = Pt(4)
    set_run_style(pr1.add_run("ĐỀ KIỂM TRA ĐỊNH KỲ"), font_size=14.5, bold=True, color=TITLE_RED_RGB)

    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_before = Pt(0)
    pr2.paragraph_format.space_after = Pt(3)
    set_run_style(pr2.add_run("LUYỆN THI THPT QUỐC GIA – MÃ 01"), font_size=10.5, bold=True, color=BLACK_RGB)

    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr3.paragraph_format.space_before = Pt(0)
    pr3.paragraph_format.space_after = Pt(3)
    set_run_style(pr3.add_run("Môn: HÓA HỌC 12 – Năm học 2026 – 2027"), font_size=11, bold=True, color=BLACK_RGB)

    pr4 = c_right.add_paragraph()
    pr4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr4.paragraph_format.space_before = Pt(0)
    pr4.paragraph_format.space_after = Pt(0)
    set_run_style(pr4.add_run("Thời gian làm bài: 45 phút (Không kể thời gian phát đề)"), font_size=9.5, italic=True, color=BLACK_RGB)

    # Hàng 2: Gộp 3 ô cho thông tin thí sinh
    c_bot = tbl.cell(1, 0).merge(tbl.cell(1, 2))
    c_bot.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_borders(c_bot, top=blue_dash_h, bottom=blue_outer, left=blue_outer, right=blue_outer)
    set_cell_margins(c_bot, top=90, bottom=90, left=140, right=140)

    pb = c_bot.paragraphs[0]
    pb.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pb.paragraph_format.space_before = Pt(0)
    pb.paragraph_format.space_after = Pt(0)
    set_run_style(pb.add_run("Họ và tên thí sinh: "), font_size=11, bold=True, color=BLACK_RGB)
    set_run_style(pb.add_run(".........................................................   "), font_size=11, color=BLACK_RGB)
    set_run_style(pb.add_run("SBD: "), font_size=11, bold=True, color=BLACK_RGB)
    set_run_style(pb.add_run("......................   "), font_size=11, color=BLACK_RGB)
    set_run_style(pb.add_run("Mã đề thi: H1201"), font_size=11, bold=True, color=BLACK_RGB)


def main():
    doc = docx.Document()
    setup_page_and_hf(doc)

    # Ghi chú nhỏ hướng dẫn
    p_lbl1 = doc.add_paragraph()
    p_lbl1.paragraph_format.space_before = Pt(0)
    p_lbl1.paragraph_format.space_after = Pt(4)
    set_run_style(
        p_lbl1.add_run("MẪU 1: KHUNG TIÊU ĐỀ CHỈNH SỬA TRỰC TIẾP TRÊN WORD (Click vào chữ để sửa tên đề / lớp / mã đề):"),
        font_size=9.5, bold=True, italic=True, color=RGBColor(0x15, 0x65, 0xC0),
    )

    add_editable_header_box(doc)

    p_ntk = doc.add_paragraph()
    p_ntk.paragraph_format.space_before = Pt(6)
    p_ntk.paragraph_format.space_after = Pt(18)
    set_run_style(
        p_ntk.add_run("(Cho biết nguyên tử khối: H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; Al = 27; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Cu = 64; Zn = 65; Br = 80; Ag = 108; Ba = 137)."),
        font_size=9.5, italic=True, color=BLACK_RGB,
    )

    # Mẫu 2: Ảnh HD bo góc chuẩn LaTeX 600 DPI
    p_lbl2 = doc.add_paragraph()
    p_lbl2.paragraph_format.space_before = Pt(6)
    p_lbl2.paragraph_format.space_after = Pt(4)
    set_run_style(
        p_lbl2.add_run("MẪU 2: BẢN ẢNH KHUNG BO GÓC SIÊU NÉT 600 DPI (Xuất từ LaTeX, chuẩn bo tròn 100% giống ảnh mẫu):"),
        font_size=9.5, bold=True, italic=True, color=RGBColor(0x15, 0x65, 0xC0),
    )
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(BANNER_HD_PATH, width=Cm(18.0))

    doc.save(OUT_DOCX)
    print("Saved Word doc:", OUT_DOCX)


if __name__ == "__main__":
    main()
