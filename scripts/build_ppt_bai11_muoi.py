# -*- coding: utf-8 -*-
"""
Script tạo bài giảng PowerPoint: KHTN 8 (Kết nối tri thức) - Bài 11: MUỐI
Thiết kế chuẩn theo phong cách file mẫu KHTN8-HOAHOC-9-Base_Thang_Ph.pptx
"""
import os
import re
from lxml import etree
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn, nsdecls
from pptx.oxml import parse_xml

# ===== PATHS =====
ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai11_Muoi\assets'
COVER_DIR = os.path.join(ASSETS_DIR, 'cover_from_sample')
OUT_PATH = r'c:\Antigravity_Thanh\San_Pham\KHTN8-HOAHOC-11-Muoi.pptx'

# ===== COLOR PALETTE (Exact match to sample PPTX) =====
C_BANNER_BG   = RGBColor(0xE2, 0xEF, 0xDA)  # Soft sage green top banner
C_RED         = RGBColor(0xFF, 0x00, 0x00)  # Section header & key conclusions
C_DARK_RED    = RGBColor(0xC0, 0x00, 0x00)  # Highlight / insoluble badge
C_NAVY        = RGBColor(0x1F, 0x49, 0x7D)  # Guiding questions & headers
C_TITLE_BLUE  = RGBColor(0x44, 0x72, 0xC4)  # Cover title & table header blue
C_ACCENT_BLUE = RGBColor(0x00, 0x70, 0xC0)  # Emphasis / precipitate colors
C_GREEN       = RGBColor(0x2E, 0x7D, 0x32)  # Soluble / checkmark green
C_ORANGE      = RGBColor(0xD8, 0x6A, 0x00)  # Slightly soluble
C_BLACK       = RGBColor(0x00, 0x00, 0x00)
C_DARK_GRAY   = RGBColor(0x33, 0x33, 0x33)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_ROW_ODD     = RGBColor(0xD9, 0xE1, 0xF2)  # Office blue alternating row 1
C_ROW_EVEN    = RGBColor(0xED, 0xF2, 0xF8)  # Office blue alternating row 2
C_CALLOUT_BG  = RGBColor(0xF2, 0xF7, 0xFC)  # Soft ice-blue box fill
C_YELLOW_BG   = RGBColor(0xFF, 0xF9, 0xE6)  # Soft warm highlight fill
C_TEAL_BOX    = RGBColor(0xA9, 0xDF, 0xD8)  # Diagram node teal
C_TEAL_DARK   = RGBColor(0x1B, 0x5E, 0x63)

FONT_MAIN = 'Times New Roman'
FONT_SANS = 'Calibri'

# ===== XML HELPERS =====
def set_run_baseline(run, baseline_val):
    rPr = run._r.get_or_add_rPr()
    rPr.set('baseline', str(baseline_val))

def add_chem_runs(p, text, font_name=FONT_MAIN, font_size=24, bold=False, italic=False, color=C_BLACK):
    pattern = re.compile(r'(_\{[^}]+\}|\^\{[^}]+\})')
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith('_{') and part.endswith('}'):
            r = p.add_run()
            r.text = part[2:-1]
            r.font.name = font_name
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color
            set_run_baseline(r, -25000)
        elif part.startswith('^{') and part.endswith('}'):
            r = p.add_run()
            r.text = part[2:-1]
            r.font.name = font_name
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color
            set_run_baseline(r, 30000)
        else:
            r = p.add_run()
            r.text = part
            r.font.name = font_name
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color

def set_cell_fill(cell, rgb):
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb

def set_cell_border(cell, color_hex='FFFFFF', width_pt=1.0):
    tcPr = cell._tc.get_or_add_tcPr()
    w = str(int(width_pt * 12700))
    for edge in ('lnL', 'lnR', 'lnT', 'lnB'):
        old = tcPr.find(qn(f'a:{edge}'))
        if old is not None:
            tcPr.remove(old)
        ln = parse_xml(
            f'<a:{edge} {nsdecls("a")} w="{w}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
            f'</a:{edge}>'
        )
        tcPr.append(ln)

def set_cell_margins(cell, left=0.16, right=0.16, top=0.06, bottom=0.06):
    cell.margin_left = Cm(left)
    cell.margin_right = Cm(right)
    cell.margin_top = Cm(top)
    cell.margin_bottom = Cm(bottom)

def fill_cell(cell, text, font_size=21, bold=False, italic=False, color=C_BLACK,
              align=PP_ALIGN.CENTER, font_name=FONT_MAIN, bg=None, border_hex='FFFFFF',
              margin_tb=0.06, line_spacing=1.08):
    if bg is not None:
        set_cell_fill(cell, bg)
    set_cell_border(cell, border_hex, 1.0)
    set_cell_margins(cell, top=margin_tb, bottom=margin_tb)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    lines = text.split('\n')
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_before = Pt(0)
        p.space_after = Pt(2 if idx < len(lines) - 1 else 0)
        add_chem_runs(p, line, font_name=font_name, font_size=font_size,
                      bold=bold, italic=italic, color=color)

def add_click_appear_animations(slide, shape_ids):
    if not shape_ids:
        return
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    par_blocks = []
    cid = 3
    for spid in shape_ids:
        block = f'''
        <p:par>
          <p:cTn id="{cid}" fill="hold">
            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{cid+1}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{cid+2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>
                          <p:set>
                            <p:cBhvr>
                              <p:cTn id="{cid+3}" dur="1" fill="hold">
                                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                              </p:cTn>
                              <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                              <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                            </p:cBhvr>
                            <p:to><p:strVal val="visible"/></p:to>
                          </p:set>
                        </p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
        </p:par>'''
        par_blocks.append(block)
        cid += 4

    timing_xml = f'''
    <p:timing xmlns:p="{p_ns}">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>
                    {''.join(par_blocks)}
                  </p:childTnLst>
                </p:cTn>
                <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
                <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
              </p:seq>
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
    </p:timing>'''
    timing_el = etree.fromstring(timing_xml)
    slide._element.append(timing_el)

# ===== LAYOUT HELPERS =====
def new_blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])

def add_banner(slide, title):
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(0), Cm(0), Cm(33.867), Cm(1.45))
    rect.fill.solid()
    rect.fill.fore_color.rgb = C_BANNER_BG
    rect.line.fill.background()
    rect.shadow.inherit = False
    tf = rect.text_frame
    tf.word_wrap = True
    tf.margin_left = Cm(0.8)
    tf.margin_top = Cm(0.10)
    tf.margin_bottom = Cm(0.10)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    add_chem_runs(p, title, font_name=FONT_MAIN, font_size=28, bold=True, color=C_RED)
    return rect

def add_textbox(slide, left, top, width, height, text='', font_name=FONT_MAIN, font_size=24,
                bold=False, italic=False, color=C_BLACK, align=PP_ALIGN.LEFT,
                bg=None, border_color=None, border_pt=1.5, rounded=False,
                line_spacing=1.15, valign=MSO_ANCHOR.TOP):
    if bg is not None or border_color is not None or rounded:
        stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        sh = slide.shapes.add_shape(stype, Cm(left), Cm(top), Cm(width), Cm(height))
        sh.shadow.inherit = False
        if rounded:
            sh.adjustments[0] = 0.08
        if bg is not None:
            sh.fill.solid()
            sh.fill.fore_color.rgb = bg
        else:
            sh.fill.background()
        if border_color is not None:
            sh.line.color.rgb = border_color
            sh.line.width = Pt(border_pt)
        else:
            sh.line.fill.background()
    else:
        sh = slide.shapes.add_textbox(Cm(left), Cm(top), Cm(width), Cm(height))

    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Cm(0.32 if (bg or border_color) else 0.1)
    tf.margin_right = Cm(0.32 if (bg or border_color) else 0.1)
    tf.margin_top = Cm(0.18 if (bg or border_color) else 0.05)
    tf.margin_bottom = Cm(0.16 if (bg or border_color) else 0.05)
    if text:
        lines = text.split('\n')
        for idx, line in enumerate(lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            p.space_after = Pt(4 if idx < len(lines) - 1 else 0)
            add_chem_runs(p, line, font_name=font_name, font_size=font_size,
                          bold=bold, italic=italic, color=color)
    else:
        tf.paragraphs[0].alignment = align
    return sh

def add_slide_number(slide, num):
    sh = slide.shapes.add_textbox(Cm(32.1), Cm(18.25), Cm(1.5), Cm(0.65))
    p = sh.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    add_chem_runs(p, str(num), font_name=FONT_SANS, font_size=13, bold=True, color=RGBColor(0x88, 0x99, 0xAA))

def add_arrow_line(slide, x1, y1, x2, y2, color=C_NAVY, width_pt=2.2, end_arrow=True, start_arrow=False):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Cm(x1), Cm(y1), Cm(x2), Cm(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width_pt)
    ln = conn.line._get_or_add_ln()
    if end_arrow:
        ln.append(parse_xml(f'<a:tailEnd {nsdecls("a")} type="triangle" w="med" len="med"/>'))
    if start_arrow:
        ln.append(parse_xml(f'<a:headEnd {nsdecls("a")} type="triangle" w="med" len="med"/>'))
    return conn


# ===== BUILD PRESENTATION =====
prs = Presentation()
prs.slide_width = Cm(33.867)
prs.slide_height = Cm(19.05)

# ==============================================================================
# SLIDE 1: BÌA BÀI HỌC (Chuẩn phom Slide 1 của mẫu KHTN 8)
# ==============================================================================
s1 = new_blank_slide(prs)
bg_img = os.path.join(COVER_DIR, 'image1.png')
if os.path.exists(bg_img):
    s1.shapes.add_picture(bg_img, Cm(0), Cm(0), width=Cm(33.867), height=Cm(19.05))
img2 = os.path.join(COVER_DIR, 'image2.png')
img3 = os.path.join(COVER_DIR, 'image3.png')
img4 = os.path.join(COVER_DIR, 'image4.wmf')
img5 = os.path.join(COVER_DIR, 'image5.GIF')
if os.path.exists(img2):
    s1.shapes.add_picture(img2, Cm(5.5), Cm(11.7), width=Cm(4.5))
if os.path.exists(img3):
    s1.shapes.add_picture(img3, Cm(9.5), Cm(11.7), width=Cm(2.6))
if os.path.exists(img4):
    s1.shapes.add_picture(img4, Cm(22.0), Cm(14.8), width=Cm(6.8))
if os.path.exists(img5):
    s1.shapes.add_picture(img5, Cm(23.1), Cm(11.5), width=Cm(4.8))

tb1 = add_textbox(s1, 6.5, 4.6, 20.8, 5.5, align=PP_ALIGN.CENTER)
tf = tb1.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_chem_runs(p0, 'KHOA HỌC TỰ NHIÊN 8 – PHÂN MÔN HÓA HỌC', font_name=FONT_SANS, font_size=22, bold=True, color=C_RED)

p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(16)
add_chem_runs(p1, 'BÀI 11:', font_name=FONT_MAIN, font_size=48, bold=True, color=C_TITLE_BLUE)

p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.CENTER
p2.space_before = Pt(6)
add_chem_runs(p2, 'MUỐI', font_name=FONT_MAIN, font_size=62, bold=True, color=C_TITLE_BLUE)

# ==============================================================================
# SLIDE 2: KHỞI ĐỘNG – ỨNG DỤNG CỦA MUỐI TRONG ĐỜI SỐNG
# ==============================================================================
s2 = new_blank_slide(prs)
inf_ud = os.path.join(ASSETS_DIR, 'infographic_ung_dung_muoi.jpg')
if os.path.exists(inf_ud):
    s2.shapes.add_picture(inf_ud, Cm(3.35), Cm(0.25), height=Cm(14.8))

add_textbox(
    s2, 1.4, 15.25, 31.1, 3.2,
    text='Câu hỏi mở đầu: Muối có rất nhiều ứng dụng trong đời sống như làm phân bón, bảo quản thực phẩm, làm bột nở cho các loại bánh, gia vị,... Vậy muối có những tính chất hoá học nào và được điều chế như thế nào?',
    font_name=FONT_MAIN, font_size=20, bold=True, italic=True, color=C_NAVY,
    align=PP_ALIGN.CENTER, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8,
    rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18
)
add_slide_number(s2, 2)

# ==============================================================================
# SLIDE 3: I. KHÁI NIỆM (Bảng 11.1 – Tìm hiểu các phản ứng tạo muối)
# ==============================================================================
s3 = new_blank_slide(prs)
add_banner(s3, 'I. KHÁI NIỆM')

add_textbox(s3, 1.0, 1.55, 31.8, 0.85,
            text='Bảng 11.1. Phản ứng tạo thành muối, tên gọi và thành phần phân tử của một số muối',
            font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

tbl_shape = s3.shapes.add_table(5, 4, Cm(1.2), Cm(2.45), Cm(31.5), Cm(7.3))
tbl = tbl_shape.table
tbl.columns[0].width = Cm(12.2)
tbl.columns[1].width = Cm(8.3)
tbl.columns[2].width = Cm(5.5)
tbl.columns[3].width = Cm(5.5)

row_heights_3 = [0.95, 0.95, 1.8, 1.8, 1.8]
for r_i, rh in enumerate(row_heights_3):
    tbl.rows[r_i].height = Cm(rh)

tbl.cell(0, 0).merge(tbl.cell(1, 0))
tbl.cell(0, 1).merge(tbl.cell(1, 1))
tbl.cell(0, 2).merge(tbl.cell(0, 3))

fill_cell(tbl.cell(0, 0), 'Phản ứng', font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(tbl.cell(0, 1), 'Công thức phân tử và tên gọi', font_size=19, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(tbl.cell(0, 2), 'Thành phần phân tử của muối', font_size=19, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(tbl.cell(1, 2), 'Cation kim loại', font_size=18, bold=True, color=C_WHITE, bg=RGBColor(0x5B, 0x84, 0xC8))
fill_cell(tbl.cell(1, 3), 'Anion gốc acid', font_size=18, bold=True, color=C_WHITE, bg=RGBColor(0x5B, 0x84, 0xC8))

rows_11_1 = [
    ('Kim loại + Acid → Muối + Hydrogen\nZn + 2HCl → ZnCl_{2} + H_{2}', 'ZnCl_{2}\nZinc chloride', 'Zn^{2+}', 'Cl^{-}'),
    ('Acid + Base → Muối + Nước\nH_{2}SO_{4} + Cu(OH)_{2} → CuSO_{4} + 2H_{2}O', 'CuSO_{4}\nCopper(II) sulfate', 'Cu^{2+}', 'SO_{4}^{2-}'),
    ('Acid + Oxide base → Muối + Nước\nH_{2}SO_{4} + FeO → FeSO_{4} + H_{2}O', 'FeSO_{4}\nIron(II) sulfate', 'Fe^{2+}', 'SO_{4}^{2-}'),
]
for i, row in enumerate(rows_11_1):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(tbl.cell(i+2, 0), row[0], font_size=17.5, align=PP_ALIGN.LEFT, bg=bg, margin_tb=0.04)
    fill_cell(tbl.cell(i+2, 1), row[1], font_size=18.5, align=PP_ALIGN.CENTER, bg=bg, margin_tb=0.04)
    fill_cell(tbl.cell(i+2, 2), row[2], font_size=21, bold=True, color=C_NAVY, bg=bg, margin_tb=0.04)
    fill_cell(tbl.cell(i+2, 3), row[3], font_size=21, bold=True, color=C_DARK_RED, bg=bg, margin_tb=0.04)

# Cleanly spaced Q&A below table (table ends at ~10.0 cm)
add_textbox(s3, 1.2, 10.25, 31.5, 1.25,
            text='1. Nhận xét sự khác nhau giữa thành phần phân tử của acid và muối. Đặc điểm chung của các phản ứng ở Bảng 11.1 là gì?',
            font_name=FONT_SANS, font_size=19, bold=True, color=C_NAVY, line_spacing=1.1)
ans3_1 = add_textbox(s3, 1.5, 11.65, 31.0, 2.35,
            text='→ Trong muối, ion H^{+} của acid đã được thay thế bằng ion kim loại (Zn^{2+}, Cu^{2+}, Fe^{2+}).\n→ Điểm chung: Đều thay thế ion H^{+} trong phân tử acid bằng ion kim loại để tạo thành muối.',
            font_name=FONT_SANS, font_size=19, bold=True, color=C_RED, line_spacing=1.15)

add_textbox(s3, 1.2, 14.35, 31.5, 0.9,
            text='2. Nhận xét về cách gọi tên muối?',
            font_name=FONT_SANS, font_size=19, bold=True, color=C_NAVY)
ans3_2 = add_textbox(s3, 1.5, 15.35, 31.0, 1.8,
            text='→ Tên muối = Tên kim loại (kèm hóa trị La Mã đối với kim loại nhiều hóa trị) + tên gốc acid.',
            font_name=FONT_SANS, font_size=19, bold=True, color=C_RED)

add_click_appear_animations(s3, [ans3_1.shape_id, ans3_2.shape_id])
add_slide_number(s3, 3)

# ==============================================================================
# SLIDE 4: I. KHÁI NIỆM (Khái niệm muối & Quy tắc gọi tên)
# ==============================================================================
s4 = new_blank_slide(prs)
add_banner(s4, 'I. KHÁI NIỆM')

add_textbox(s4, 1.5, 1.75, 12.0, 0.95, text='1. Khái niệm về muối',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

b_kn = add_textbox(s4, 1.5, 2.8, 30.8, 4.1,
                   bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = b_kn.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.LEFT
p0.line_spacing = 1.22
add_chem_runs(p0, '• Muối là hợp chất, được tạo thành từ sự thay thế ion H^{+} của acid bằng ion kim loại hoặc ion ammonium (NH_{4}^{+}).',
              font_name=FONT_MAIN, font_size=23, bold=True, color=C_RED)
p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.LEFT
p1.space_before = Pt(10)
add_chem_runs(p1, '• Ví dụ: ', font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY)
add_chem_runs(p1, 'Na_{2}SO_{4} (sodium sulfate);   NH_{4}Cl (ammonium chloride);   CuSO_{4} (copper(II) sulfate).',
              font_name=FONT_MAIN, font_size=22, color=C_BLACK)

add_textbox(s4, 1.5, 7.3, 15.0, 0.95, text='2. Cách gọi tên muối',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

add_textbox(s4, 1.5, 8.3, 30.8, 0.85,
            text='Công thức phân tử của muối gồm cation kim loại và anion gốc acid được gọi tên theo quy tắc:',
            font_name=FONT_MAIN, font_size=21, color=C_BLACK)

add_textbox(s4, 1.8, 9.3, 30.2, 2.1,
            text='Tên muối  =  Tên kim loại (hoá trị, đối với kim loại nhiều hoá trị)  +  tên gốc acid',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_RED,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

tbl4_s = s4.shapes.add_table(3, 3, Cm(1.8), Cm(12.0), Cm(30.2), Cm(5.6))
t4 = tbl4_s.table
t4.columns[0].width = Cm(6.8)
t4.columns[1].width = Cm(13.4)
t4.columns[2].width = Cm(10.0)
fill_cell(t4.cell(0, 0), 'Công thức hóa học', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t4.cell(0, 1), 'Phân tích thành phần', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t4.cell(0, 2), 'Tên gọi của muối', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t4.cell(1, 0), 'FeSO_{4}', font_size=22, bold=True, bg=C_ROW_ODD)
fill_cell(t4.cell(1, 1), 'Fe (hóa trị II – nhiều hóa trị) + gốc =SO_{4}', font_size=20, bg=C_ROW_ODD)
fill_cell(t4.cell(1, 2), 'Iron(II) sulfate', font_size=22, bold=True, color=C_NAVY, bg=C_ROW_ODD)
fill_cell(t4.cell(2, 0), 'Fe_{2}(SO_{4})_{3}', font_size=22, bold=True, bg=C_ROW_EVEN)
fill_cell(t4.cell(2, 1), 'Fe (hóa trị III – nhiều hóa trị) + gốc =SO_{4}', font_size=20, bg=C_ROW_EVEN)
fill_cell(t4.cell(2, 2), 'Iron(III) sulfate', font_size=22, bold=True, color=C_NAVY, bg=C_ROW_EVEN)
add_slide_number(s4, 4)

# ==============================================================================
# SLIDE 5: I. KHÁI NIỆM (Bảng 11.2 – Tên gọi một số gốc acid)
# ==============================================================================
s5 = new_blank_slide(prs)
add_banner(s5, 'I. KHÁI NIỆM')

add_textbox(s5, 1.5, 1.7, 30.8, 1.0,
            text='Bảng 11.2. Tên gọi một số gốc acid thông dụng',
            font_name=FONT_MAIN, font_size=27, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

tbl5_s = s5.shapes.add_table(8, 4, Cm(1.8), Cm(3.0), Cm(30.2), Cm(13.8))
t5 = tbl5_s.table
t5.columns[0].width = Cm(5.3)
t5.columns[1].width = Cm(9.8)
t5.columns[2].width = Cm(5.3)
t5.columns[3].width = Cm(9.8)

headers5 = ['Gốc acid', 'Tên gọi', 'Gốc acid', 'Tên gọi']
for j, h in enumerate(headers5):
    fill_cell(t5.cell(0, j), h, font_size=23, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

data_11_2 = [
    ('–Cl',     'chloride',         '–CH_{3}COO', 'acetate'),
    ('–Br',     'bromide',          '=S',         'sulfide'),
    ('–I',      'iodide',           '–HS',        'hydrogensulfide'),
    ('–NO_{3}', 'nitrate',          '=CO_{3}',    'carbonate'),
    ('=SO_{4}', 'sulfate',          '–HCO_{3}',   'hydrogencarbonate'),
    ('–HSO_{4}','hydrogensulfate',  '≡PO_{4}',    'phosphate'),
    ('=SO_{3}', 'sulfite',          '=HPO_{4}',   'hydrogenphosphate'),
]
for i, row in enumerate(data_11_2):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t5.cell(i+1, 0), row[0], font_size=23, bold=True, color=C_DARK_RED, bg=bg)
    fill_cell(t5.cell(i+1, 1), row[1], font_size=22, color=C_BLACK, bg=bg)
    fill_cell(t5.cell(i+1, 2), row[2], font_size=23, bold=True, color=C_DARK_RED, bg=bg)
    fill_cell(t5.cell(i+1, 3), row[3], font_size=22, color=C_BLACK, bg=bg)

add_textbox(s5, 1.8, 17.2, 30.2, 1.0,
            text='Lưu ý: Số gạch nối trước gốc acid (–, =, ≡) tương ứng với hóa trị (I, II, III) của gốc acid đó.',
            font_name=FONT_MAIN, font_size=21, bold=True, italic=True, color=C_NAVY, align=PP_ALIGN.CENTER)
add_slide_number(s5, 5)

# ==============================================================================
# SLIDE 6: I. KHÁI NIỆM (Luyện tập 1 – Viết công thức hóa học muối)
# ==============================================================================
s6 = new_blank_slide(prs)
add_banner(s6, 'I. KHÁI NIỆM – LUYỆN TẬP')

add_textbox(s6, 1.4, 1.75, 31.0, 1.0,
            text='Bài tập 1: Viết công thức hóa học của các muối sau đây:',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

salts_q1 = [
    ('potassium sulfate',        'K_{2}SO_{4}'),
    ('sodium hydrogensulfate',   'NaHSO_{4}'),
    ('sodium hydrogencarbonate', 'NaHCO_{3}'),
    ('sodium chloride',          'NaCl'),
    ('sodium nitrate',           'NaNO_{3}'),
    ('calcium hydrogenphosphate','CaHPO_{4}'),
    ('magnesium sulfate',        'MgSO_{4}'),
    ('copper(II) sulfate',       'CuSO_{4}'),
]

anim_ids_6 = []
for half in range(2):
    x_left = 1.4 if half == 0 else 17.4
    t_sh = s6.shapes.add_table(5, 2, Cm(x_left), Cm(3.15), Cm(15.1), Cm(13.2))
    t = t_sh.table
    t.columns[0].width = Cm(10.1)
    t.columns[1].width = Cm(5.0)
    fill_cell(t.cell(0, 0), 'Tên muối', font_size=23, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
    fill_cell(t.cell(0, 1), 'CTHH', font_size=23, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
    for r_i in range(4):
        idx = half * 4 + r_i
        name, formula = salts_q1[idx]
        bg = C_ROW_ODD if r_i % 2 == 0 else C_ROW_EVEN
        fill_cell(t.cell(r_i + 1, 0), f'{idx+1}. {name}', font_size=21, align=PP_ALIGN.LEFT, bg=bg)
        fill_cell(t.cell(r_i + 1, 1), '', font_size=22, bg=bg)
        y_box = 3.15 + (r_i + 1) * (13.2 / 5.0)
        ab = add_textbox(s6, x_left + 10.15, y_box + 0.15, 4.9, 2.3,
                         text=formula, font_name=FONT_MAIN, font_size=25, bold=True,
                         color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        anim_ids_6.append(ab.shape_id)

add_textbox(s6, 1.4, 16.95, 31.0, 1.1,
            text='Gợi ý: Áp dụng quy tắc hóa trị giữa kim loại (K, Na hóa trị I; Mg, Ca, Cu(II) hóa trị II) và gốc acid.',
            font_name=FONT_MAIN, font_size=21, italic=True, color=C_DARK_GRAY, align=PP_ALIGN.CENTER)
add_click_appear_animations(s6, anim_ids_6)
add_slide_number(s6, 6)

# ==============================================================================
# SLIDE 7: I. KHÁI NIỆM (Luyện tập 2 & 3)
# ==============================================================================
s7 = new_blank_slide(prs)
add_banner(s7, 'I. KHÁI NIỆM – LUYỆN TẬP')

add_textbox(s7, 1.4, 1.7, 31.0, 0.95,
            text='Bài tập 2: Gọi tên các muối sau: AlCl_{3}, KCl, Al_{2}(SO_{4})_{3}, MgSO_{4}, NH_{4}NO_{3}, NaHCO_{3}.',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY)

q2_data = [
    ('AlCl_{3}',         'Aluminium chloride',      'MgSO_{4}',    'Magnesium sulfate'),
    ('KCl',              'Potassium chloride',      'NH_{4}NO_{3}','Ammonium nitrate'),
    ('Al_{2}(SO_{4})_{3}','Aluminium sulfate',      'NaHCO_{3}',   'Sodium hydrogencarbonate'),
]
t7_sh = s7.shapes.add_table(4, 4, Cm(1.4), Cm(2.8), Cm(31.0), Cm(7.4))
t7 = t7_sh.table
t7.columns[0].width = Cm(5.0)
t7.columns[1].width = Cm(10.5)
t7.columns[2].width = Cm(5.0)
t7.columns[3].width = Cm(10.5)
for j, h in enumerate(['CTHH', 'Tên gọi', 'CTHH', 'Tên gọi']):
    fill_cell(t7.cell(0, j), h, font_size=22, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

anim_ids_7 = []
for r_i, row in enumerate(q2_data):
    bg = C_ROW_ODD if r_i % 2 == 0 else C_ROW_EVEN
    fill_cell(t7.cell(r_i+1, 0), row[0], font_size=23, bold=True, bg=bg)
    fill_cell(t7.cell(r_i+1, 1), '', bg=bg)
    fill_cell(t7.cell(r_i+1, 2), row[2], font_size=23, bold=True, bg=bg)
    fill_cell(t7.cell(r_i+1, 3), '', bg=bg)
    y_b = 2.8 + (r_i + 1) * (7.4 / 4.0)
    aL = add_textbox(s7, 6.45, y_b + 0.08, 10.4, 1.68, text=row[1], font_size=22, bold=True,
                     color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    aR = add_textbox(s7, 21.95, y_b + 0.08, 10.4, 1.68, text=row[3], font_size=22, bold=True,
                     color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    anim_ids_7.extend([aL.shape_id, aR.shape_id])

add_textbox(s7, 1.4, 10.75, 31.0, 0.95,
            text='Bài tập 3: Viết phương trình hoá học của phản ứng tạo thành muối KCl và MgSO_{4}.',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY)

ans7_3 = add_textbox(s7, 1.4, 11.85, 31.0, 5.8,
                     bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf7 = ans7_3.text_frame
p = tf7.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_chem_runs(p, '• Phản ứng tạo thành KCl:   ', font_size=22, bold=True, color=C_NAVY)
add_chem_runs(p, 'KOH + HCl → KCl + H_{2}O', font_size=23, bold=True, color=C_RED)
p1b = tf7.add_paragraph()
p1b.alignment = PP_ALIGN.LEFT
p1b.space_before = Pt(4)
add_chem_runs(p1b, '   (hoặc K_{2}O + 2HCl → 2KCl + H_{2}O)', font_size=20, italic=True, color=C_DARK_GRAY)
p2 = tf7.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(14)
add_chem_runs(p2, '• Phản ứng tạo thành MgSO_{4}:   ', font_size=22, bold=True, color=C_NAVY)
add_chem_runs(p2, 'Mg + H_{2}SO_{4} → MgSO_{4} + H_{2}↑', font_size=23, bold=True, color=C_RED)
p3 = tf7.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(4)
add_chem_runs(p3, '   (hoặc MgO + H_{2}SO_{4} → MgSO_{4} + H_{2}O;   Mg(OH)_{2} + H_{2}SO_{4} → MgSO_{4} + 2H_{2}O)',
              font_size=20, italic=True, color=C_DARK_GRAY)
anim_ids_7.append(ans7_3.shape_id)

add_click_appear_animations(s7, anim_ids_7)
add_slide_number(s7, 7)

# ==============================================================================
# SLIDE 8: II. TÍNH TAN CỦA MUỐI (Bảng 11.3)
# ==============================================================================
s8 = new_blank_slide(prs)
add_banner(s8, 'II. TÍNH TAN CỦA MUỐI')

add_textbox(s8, 1.0, 1.6, 31.8, 0.9,
            text='Bảng 11.3. Bảng tính tan trong nước của một số muối',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

tbl8_s = s8.shapes.add_table(7, 13, Cm(1.0), Cm(2.65), Cm(31.8), Cm(11.9))
t8 = tbl8_s.table
t8.columns[0].width = Cm(3.8)
for c in range(1, 13):
    t8.columns[c].width = Cm(2.33)

t8.cell(0, 0).merge(t8.cell(1, 0))
t8.cell(0, 1).merge(t8.cell(0, 12))

fill_cell(t8.cell(0, 0), 'GỐC ACID', font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t8.cell(0, 1), 'CÁC KIM LOẠI (KÈM HÓA TRỊ)', font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

metals = [
    ('K\nI'), ('Na\nI'), ('Ag\nI'), ('Mg\nII'), ('Ca\nII'), ('Ba\nII'),
    ('Zn\nII'), ('Pb\nII'), ('Cu\nII'), ('Fe\nII'), ('Fe\nIII'), ('Al\nIII')
]
for idx, m in enumerate(metals):
    fill_cell(t8.cell(1, idx+1), m, font_size=18, bold=True, color=C_WHITE, bg=RGBColor(0x5B, 0x84, 0xC8))

sol_rows = [
    ('–Cl',     ['t','t','k','t','t','t','t','i','t','t','t','t']),
    ('–NO_{3}', ['t','t','t','t','t','t','t','t','t','t','t','t']),
    ('=SO_{4}', ['t','t','i','t','i','k','t','k','t','t','t','t']),
    ('=CO_{3}', ['t','t','k','k','k','k','k','k','–','k','–','–']),
    ('≡PO_{4}', ['t','t','k','k','k','k','k','k','k','k','k','k']),
]

BG_T = RGBColor(0xE8, 0xF5, 0xE9)
BG_I = RGBColor(0xFF, 0xF8, 0xE1)
BG_K = RGBColor(0xFF, 0xEB, 0xEE)
BG_D = RGBColor(0xEC, 0xEF, 0xF1)

for r_i, (anion, vals) in enumerate(sol_rows):
    fill_cell(t8.cell(r_i+2, 0), anion, font_size=21, bold=True, color=C_NAVY, bg=C_ROW_ODD)
    for c_i, v in enumerate(vals):
        if v == 't':
            bg, col = BG_T, C_GREEN
        elif v == 'i':
            bg, col = BG_I, C_ORANGE
        elif v == 'k':
            bg, col = BG_K, C_DARK_RED
        else:
            bg, col = BG_D, C_DARK_GRAY
        fill_cell(t8.cell(r_i+2, c_i+1), v, font_size=21, bold=True, color=col, bg=bg)

leg = add_textbox(s8, 1.0, 15.05, 31.8, 3.0,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.5, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfl = leg.text_frame
pl1 = tfl.paragraphs[0]
pl1.alignment = PP_ALIGN.LEFT
add_chem_runs(pl1, '• t: ', font_size=20, bold=True, color=C_GREEN)
add_chem_runs(pl1, 'chất dễ tan trong nước.                        ', font_size=20, color=C_BLACK)
add_chem_runs(pl1, '• k: ', font_size=20, bold=True, color=C_DARK_RED)
add_chem_runs(pl1, 'chất không tan (độ tan nhỏ hơn 0,01 g/100 g nước).', font_size=20, color=C_BLACK)

pl2 = tfl.add_paragraph()
pl2.alignment = PP_ALIGN.LEFT
pl2.space_before = Pt(8)
add_chem_runs(pl2, '• i: ', font_size=20, bold=True, color=C_ORANGE)
add_chem_runs(pl2, 'chất ít tan (độ tan nhỏ hơn 1 g/100 g nước).  ', font_size=20, color=C_BLACK)
add_chem_runs(pl2, '• (–): ', font_size=20, bold=True, color=C_DARK_GRAY)
add_chem_runs(pl2, 'chất không tồn tại hoặc bị nước phân huỷ.', font_size=20, color=C_BLACK)
add_slide_number(s8, 8)

# ==============================================================================
# SLIDE 9: II. TÍNH TAN CỦA MUỐI (Infographic Mẹo ghi nhớ nhanh tính tan)
# ==============================================================================
s9 = new_blank_slide(prs)
add_banner(s9, 'II. TÍNH TAN CỦA MUỐI')
inf_tt = os.path.join(ASSETS_DIR, 'infographic_tinh_tan_muoi.jpg')
if os.path.exists(inf_tt):
    s9.shapes.add_picture(inf_tt, Cm(1.9), Cm(1.65), height=Cm(16.9))
add_slide_number(s9, 9)

# ==============================================================================
# SLIDE 10: III. TÍNH CHẤT HÓA HỌC CỦA MUỐI (Thí nghiệm Hình 11.1)
# ==============================================================================
s10 = new_blank_slide(prs)
add_banner(s10, 'III. TÍNH CHẤT HÓA HỌC CỦA MUỐI')

t10_sh = s10.shapes.add_table(4, 1, Cm(0.9), Cm(1.75), Cm(13.5), Cm(16.2))
t10 = t10_sh.table
t10.columns[0].width = Cm(13.5)
for r_i, rh in enumerate([1.6, 6.2, 1.3, 7.1]):
    t10.rows[r_i].height = Cm(rh)

fill_cell(t10.cell(0, 0), 'THÍ NGHIỆM: TÍNH CHẤT HÓA HỌC CỦA MUỐI', font_size=18.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(
    t10.cell(1, 0),
    'Chuẩn bị:\n• Dung dịch: H_{2}SO_{4} loãng, NaOH loãng, Na_{2}SO_{4}, CuSO_{4}.\n• 4 ống nghiệm:\n  - Ống (1): chứa 1 đinh sắt đã làm sạch.\n  - Ống (2), (3): mỗi ống chứa ~1 mL dd BaCl_{2}.\n  - Ống (4): chứa ~1 mL dd CuSO_{4}.',
    font_size=16.5, align=PP_ALIGN.LEFT, bg=C_ROW_ODD, line_spacing=1.12
)
fill_cell(t10.cell(2, 0), 'Cách tiến hành:', font_size=18.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(
    t10.cell(3, 0),
    '• Ống (1): Cho ~2 mL dd CuSO_{4} vào đinh sắt.\n• Ống (2): Nhỏ ~1 mL dd H_{2}SO_{4} vào dd BaCl_{2}.\n• Ống (3): Nhỏ ~1 mL dd Na_{2}SO_{4} vào dd BaCl_{2}.\n• Ống (4): Nhỏ ~1 mL dd NaOH vào dd CuSO_{4}.',
    font_size=17, align=PP_ALIGN.LEFT, bg=C_ROW_EVEN, line_spacing=1.18
)

# Right side: 4-test-tube diagram + crisp caption + discussion card (zero overlap!)
tn_img = os.path.join(ASSETS_DIR, 'thi_nghiem_4_ong_nghiem.jpg')
if os.path.exists(tn_img):
    s10.shapes.add_picture(tn_img, Cm(15.1), Cm(1.75), width=Cm(17.7))

add_textbox(s10, 14.9, 11.9, 18.1, 0.9,
            text='Hình 11.1. Mô tả thí nghiệm tìm hiểu về tính chất hoá học của muối',
            font_name=FONT_MAIN, font_size=18, bold=True, italic=True, color=C_RED, align=PP_ALIGN.CENTER)

add_textbox(s10, 14.9, 13.0, 18.1, 4.9,
            text='Yêu cầu thảo luận nhóm:\n1. Quan sát hiện tượng xảy ra ở mỗi ống nghiệm, viết phương trình hoá học và giải thích.\n2. Rút ra kết luận về tính chất hoá học của muối.',
            font_name=FONT_SANS, font_size=19, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
add_slide_number(s10, 10)

# ==============================================================================
# SLIDE 11: III. TÍNH CHẤT HÓA HỌC (Bảng Hiện tượng & Giải thích)
# ==============================================================================
s11 = new_blank_slide(prs)
add_banner(s11, 'III. TÍNH CHẤT HÓA HỌC CỦA MUỐI')

add_textbox(s11, 1.2, 1.65, 31.4, 0.95,
            text='Kết quả quan sát thí nghiệm và phương trình hoá học giải thích:',
            font_name=FONT_MAIN, font_size=25, bold=True, color=C_NAVY)

t11_sh = s11.shapes.add_table(5, 4, Cm(1.0), Cm(2.75), Cm(31.8), Cm(14.8))
t11 = t11_sh.table
t11.columns[0].width = Cm(3.4)
t11.columns[1].width = Cm(6.4)
t11.columns[2].width = Cm(11.0)
t11.columns[3].width = Cm(11.0)

for j, h in enumerate(['Ống nghiệm', 'Phản ứng xảy ra', 'Hiện tượng quan sát', 'Phương trình hoá học']):
    fill_cell(t11.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

exp_rows = [
    ('Ống (1)', 'Đinh sắt (Fe)\n+ dd CuSO_{4}',
     'Có lớp kim loại màu đỏ (Cu) bám ngoài đinh sắt; màu xanh của dung dịch nhạt dần.',
     'Fe + CuSO_{4} → FeSO_{4} + Cu\n(Muối + Kim loại)'),
    ('Ống (2)', 'dd BaCl_{2}\n+ dd H_{2}SO_{4}',
     'Xuất hiện kết tủa màu trắng (BaSO_{4}) lắng xuống đáy ống nghiệm.',
     'BaCl_{2} + H_{2}SO_{4} → BaSO_{4}↓ + 2HCl\n(Muối + Dung dịch acid)'),
    ('Ống (3)', 'dd BaCl_{2}\n+ dd Na_{2}SO_{4}',
     'Xuất hiện kết tủa màu trắng (BaSO_{4}) lắng xuống đáy ống nghiệm.',
     'BaCl_{2} + Na_{2}SO_{4} → BaSO_{4}↓ + 2NaCl\n(Muối + Dung dịch muối)'),
    ('Ống (4)', 'dd CuSO_{4}\n+ dd NaOH',
     'Xuất hiện kết tủa màu xanh lam (Cu(OH)_{2}) lắng xuống đáy ống nghiệm.',
     'CuSO_{4} + 2NaOH → Cu(OH)_{2}↓ + Na_{2}SO_{4}\n(Muối + Dung dịch base)'),
]

anim_ids_11 = []
row_h = 14.8 / 5.0
for i, row in enumerate(exp_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t11.cell(i+1, 0), row[0], font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t11.cell(i+1, 1), row[1], font_size=20, bold=True, bg=bg)
    fill_cell(t11.cell(i+1, 2), '', bg=bg)
    fill_cell(t11.cell(i+1, 3), '', bg=bg)
    y_top = 2.75 + (i + 1) * row_h
    b_ht = add_textbox(s11, 10.9, y_top + 0.08, 10.8, row_h - 0.16, text=row[2],
                       font_name=FONT_MAIN, font_size=19, color=C_BLACK, align=PP_ALIGN.LEFT,
                       valign=MSO_ANCHOR.MIDDLE)
    b_pt = add_textbox(s11, 21.9, y_top + 0.08, 10.8, row_h - 0.16, text=row[3],
                       font_name=FONT_MAIN, font_size=19, bold=True, color=C_RED, align=PP_ALIGN.CENTER,
                       valign=MSO_ANCHOR.MIDDLE)
    anim_ids_11.extend([b_ht.shape_id, b_pt.shape_id])

add_click_appear_animations(s11, anim_ids_11)
add_slide_number(s11, 11)

# ==============================================================================
# SLIDE 12: III. TÍNH CHẤT HÓA HỌC (Tính chất 1 & 2)
# ==============================================================================
s12 = new_blank_slide(prs)
add_banner(s12, 'III. TÍNH CHẤT HÓA HỌC CỦA MUỐI')

c1 = add_textbox(s12, 1.4, 2.0, 31.0, 7.2,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_chem_runs(p, '1. Dung dịch muối tác dụng với kim loại', font_size=27, bold=True, color=C_RED)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
add_chem_runs(p2, '• Dung dịch muối có thể tác dụng với một số kim loại tạo thành ', font_size=23, color=C_BLACK)
add_chem_runs(p2, 'muối mới và kim loại mới.', font_size=23, bold=True, color=C_NAVY)
p3 = tf.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(12)
add_chem_runs(p3, '• Ví dụ:   ', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p3, 'Zn + FeSO_{4} → ZnSO_{4} + Fe', font_size=24, bold=True, color=C_RED)
p4 = tf.add_paragraph()
p4.alignment = PP_ALIGN.LEFT
p4.space_before = Pt(6)
add_chem_runs(p4, '               Fe + CuSO_{4} → FeSO_{4} + Cu   (đồng màu đỏ bám ngoài đinh sắt)', font_size=22, color=C_BLACK)

c2 = add_textbox(s12, 1.4, 9.9, 31.0, 7.9,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_chem_runs(p, '2. Muối tác dụng với dung dịch acid', font_size=27, bold=True, color=C_RED)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
add_chem_runs(p2, '• Muối có thể tác dụng với một số dung dịch acid tạo thành ', font_size=23, color=C_BLACK)
add_chem_runs(p2, 'muối mới và acid mới.', font_size=23, bold=True, color=C_NAVY)
p3 = tf.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(8)
add_chem_runs(p3, '• Điều kiện: ', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p3, 'Sản phẩm tạo thành có ít nhất một chất là ', font_size=23, color=C_BLACK)
add_chem_runs(p3, 'chất khí / chất ít tan / không tan,...', font_size=23, bold=True, color=C_DARK_RED)
p4 = tf.add_paragraph()
p4.alignment = PP_ALIGN.LEFT
p4.space_before = Pt(10)
add_chem_runs(p4, '• Ví dụ:   ', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p4, 'CaCO_{3} + 2HCl → CaCl_{2} + CO_{2}↑ + H_{2}O', font_size=24, bold=True, color=C_RED)
p5 = tf.add_paragraph()
p5.alignment = PP_ALIGN.LEFT
p5.space_before = Pt(6)
add_chem_runs(p5, '               BaCl_{2} + H_{2}SO_{4} → BaSO_{4}↓ (trắng) + 2HCl', font_size=22, color=C_BLACK)
add_slide_number(s12, 12)

# ==============================================================================
# SLIDE 13: III. TÍNH CHẤT HÓA HỌC (Tính chất 3 & 4)
# ==============================================================================
s13 = new_blank_slide(prs)
add_banner(s13, 'III. TÍNH CHẤT HÓA HỌC CỦA MUỐI')

c3 = add_textbox(s13, 1.4, 2.0, 31.0, 7.6,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c3.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_chem_runs(p, '3. Dung dịch muối tác dụng với dung dịch base', font_size=27, bold=True, color=C_RED)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
add_chem_runs(p2, '• Dung dịch muối tác dụng với dung dịch base tạo thành ', font_size=23, color=C_BLACK)
add_chem_runs(p2, 'muối mới và base mới', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p2, ', trong đó có ít nhất một sản phẩm là ', font_size=23, color=C_BLACK)
add_chem_runs(p2, 'chất khí / chất ít tan / không tan,...', font_size=23, bold=True, color=C_DARK_RED)
p3 = tf.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(12)
add_chem_runs(p3, '• Ví dụ:   ', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p3, 'FeSO_{4} + 2NaOH → Fe(OH)_{2}↓ + Na_{2}SO_{4}', font_size=24, bold=True, color=C_RED)
p4 = tf.add_paragraph()
p4.alignment = PP_ALIGN.LEFT
p4.space_before = Pt(6)
add_chem_runs(p4, '               CuSO_{4} + 2NaOH → Cu(OH)_{2}↓ (xanh lam) + Na_{2}SO_{4}', font_size=22, color=C_BLACK)

c4 = add_textbox(s13, 1.4, 10.2, 31.0, 7.6,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c4.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_chem_runs(p, '4. Dung dịch muối tác dụng với dung dịch muối', font_size=27, bold=True, color=C_RED)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
add_chem_runs(p2, '• Hai dung dịch muối tác dụng với nhau tạo thành ', font_size=23, color=C_BLACK)
add_chem_runs(p2, 'hai muối mới', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p2, ', trong đó có ít nhất một ', font_size=23, color=C_BLACK)
add_chem_runs(p2, 'muối không tan hoặc ít tan.', font_size=23, bold=True, color=C_DARK_RED)
p3 = tf.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(12)
add_chem_runs(p3, '• Ví dụ:   ', font_size=23, bold=True, color=C_NAVY)
add_chem_runs(p3, '2AgNO_{3} + BaCl_{2} → 2AgCl↓ + Ba(NO_{3})_{2}', font_size=24, bold=True, color=C_RED)
p4 = tf.add_paragraph()
p4.alignment = PP_ALIGN.LEFT
p4.space_before = Pt(6)
add_chem_runs(p4, '               BaCl_{2} + Na_{2}SO_{4} → BaSO_{4}↓ (trắng) + 2NaCl', font_size=22, color=C_BLACK)
add_slide_number(s13, 13)

# ==============================================================================
# SLIDE 14: III. TÍNH CHẤT HÓA HỌC (Phản ứng trao đổi trong dung dịch)
# ==============================================================================
s14 = new_blank_slide(prs)
add_banner(s14, 'III. TÍNH CHẤT HÓA HỌC CỦA MUỐI')

# Single-line wide navy pill header
add_textbox(s14, 6.9, 1.85, 20.0, 1.25, text='PHẢN ỨNG TRAO ĐỔI TRONG DUNG DỊCH',
            font_name=FONT_SANS, font_size=23, bold=True, color=C_WHITE,
            align=PP_ALIGN.CENTER, bg=C_NAVY, rounded=True, valign=MSO_ANCHOR.MIDDLE)

# Definition card
card14 = add_textbox(s14, 1.6, 3.4, 30.6, 5.8,
                     bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = card14.text_frame
p1 = tf.paragraphs[0]
p1.alignment = PP_ALIGN.LEFT
p1.line_spacing = 1.15
add_chem_runs(p1, '• Khái niệm: ', font_size=20.5, bold=True, color=C_NAVY)
add_chem_runs(p1, 'Các phản ứng trong dung dịch giữa muối với acid, base, muối thuộc loại ', font_size=20.5, color=C_BLACK)
add_chem_runs(p1, 'phản ứng trao đổi', font_size=20.5, bold=True, color=C_RED)
add_chem_runs(p1, ', trong đó hai hợp chất tham gia phản ứng trao đổi với nhau những thành phần cấu tạo của chúng để tạo ra những hợp chất mới.', font_size=20.5, color=C_BLACK)

p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
p2.line_spacing = 1.15
add_chem_runs(p2, '• Điều kiện xảy ra: ', font_size=20.5, bold=True, color=C_NAVY)
add_chem_runs(p2, 'Sản phẩm tạo thành có ít nhất một ', font_size=20.5, color=C_BLACK)
add_chem_runs(p2, 'chất không tan (kết tủa ↓) / chất khí (↑) / nước (H_{2}O)...', font_size=20.5, bold=True, color=C_RED)

# Schematic box
sch = add_textbox(s14, 4.4, 9.55, 25.0, 2.8,
                  bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
ps = sch.text_frame.paragraphs[0]
ps.alignment = PP_ALIGN.CENTER
add_chem_runs(ps, 'Mô hình tổng quát:     ', font_size=24, bold=True, color=C_NAVY)
add_chem_runs(ps, 'A', font_size=32, bold=True, color=C_RED)
add_chem_runs(ps, 'B', font_size=32, bold=True, color=C_ACCENT_BLUE)
add_chem_runs(ps, '  +  ', font_size=30, bold=True, color=C_BLACK)
add_chem_runs(ps, 'C', font_size=32, bold=True, color=C_GREEN)
add_chem_runs(ps, 'D', font_size=32, bold=True, color=C_ORANGE)
add_chem_runs(ps, '   →   ', font_size=30, bold=True, color=C_BLACK)
add_chem_runs(ps, 'A', font_size=32, bold=True, color=C_RED)
add_chem_runs(ps, 'D', font_size=32, bold=True, color=C_ORANGE)
add_chem_runs(ps, '  +  ', font_size=30, bold=True, color=C_BLACK)
add_chem_runs(ps, 'C', font_size=32, bold=True, color=C_GREEN)
add_chem_runs(ps, 'B', font_size=32, bold=True, color=C_ACCENT_BLUE)

# Examples box
ex14 = add_textbox(s14, 1.6, 12.9, 30.6, 5.1,
                   bg=C_WHITE, border_color=C_GREEN, border_pt=1.8, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfe = ex14.text_frame
pe1 = tfe.paragraphs[0]
pe1.alignment = PP_ALIGN.LEFT
add_chem_runs(pe1, 'Ví dụ minh họa điều kiện phản ứng trao đổi:', font_size=21, bold=True, color=C_GREEN)

pe2 = tfe.add_paragraph()
pe2.alignment = PP_ALIGN.LEFT
pe2.space_before = Pt(8)
add_chem_runs(pe2, '✓ Tạo kết tủa:   ', font_size=20, bold=True, color=C_NAVY)
add_chem_runs(pe2, 'BaCl_{2} + Na_{2}SO_{4} → BaSO_{4}↓ + 2NaCl', font_size=20, color=C_BLACK)

pe3 = tfe.add_paragraph()
pe3.alignment = PP_ALIGN.LEFT
pe3.space_before = Pt(6)
add_chem_runs(pe3, '✓ Tạo chất khí:  ', font_size=20, bold=True, color=C_NAVY)
add_chem_runs(pe3, 'Na_{2}CO_{3} + 2HCl → 2NaCl + CO_{2}↑ + H_{2}O', font_size=20, color=C_BLACK)

pe4 = tfe.add_paragraph()
pe4.alignment = PP_ALIGN.LEFT
pe4.space_before = Pt(6)
add_chem_runs(pe4, '✗ Không xảy ra:  ', font_size=20, bold=True, color=C_DARK_RED)
add_chem_runs(pe4, 'NaCl + KNO_{3} → Không phản ứng (vì NaNO_{3} và KCl đều tan, không tạo kết tủa hay khí).', font_size=19, italic=True, color=C_DARK_GRAY)
add_slide_number(s14, 14)

# ==============================================================================
# SLIDE 15: III. TÍNH CHẤT HÓA HỌC (Luyện tập bảng cặp chất phản ứng)
# ==============================================================================
s15 = new_blank_slide(prs)
add_banner(s15, 'III. TÍNH CHẤT HÓA HỌC – LUYỆN TẬP')

add_textbox(s15, 1.2, 1.6, 31.4, 0.9,
            text='Trong dung dịch, giữa các cặp chất nào sau đây xảy ra phản ứng? Viết PTHH của các phản ứng đó.',
            font_name=FONT_MAIN, font_size=19.5, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

t15_sh = s15.shapes.add_table(4, 5, Cm(1.4), Cm(2.65), Cm(31.0), Cm(6.3))
t15 = t15_sh.table
t15.columns[0].width = Cm(6.2)
for c in range(1, 5):
    t15.columns[c].width = Cm(6.2)

cols15 = ['', 'Na_{2}CO_{3}', 'KCl', 'Na_{2}SO_{4}', 'NaNO_{3}']
for j, h in enumerate(cols15):
    fill_cell(t15.cell(0, j), h, font_size=22, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

matrix_rows = [
    ('Ca(NO_{3})_{2}', [('✓ (CaCO_{3}↓)', True),  ('✗', False), ('✓ (CaSO_{4} ít tan)', True), ('✗', False)]),
    ('BaCl_{2}',       [('✓ (BaCO_{3}↓)', True),  ('✗', False), ('✓ (BaSO_{4}↓)', True),       ('✗', False)]),
    ('HNO_{3}',        [('✓ (CO_{2}↑)', True),    ('✗', False), ('✗', False),                  ('✗', False)]),
]

anim_ids_15 = []
rh15 = 6.3 / 4.0
for r_i, (rname, cells) in enumerate(matrix_rows):
    bg = C_ROW_ODD if r_i % 2 == 0 else C_ROW_EVEN
    fill_cell(t15.cell(r_i+1, 0), rname, font_size=22, bold=True, color=C_NAVY, bg=bg)
    for c_i, (lbl, is_yes) in enumerate(cells):
        fill_cell(t15.cell(r_i+1, c_i+1), '', bg=bg)
        bx = 1.4 + (c_i + 1) * 6.2
        by = 2.65 + (r_i + 1) * rh15
        sh_res = add_textbox(s15, bx + 0.1, by + 0.08, 6.0, rh15 - 0.16,
                             text=lbl, font_name=FONT_MAIN, font_size=19, bold=True,
                             color=C_GREEN if is_yes else C_DARK_GRAY, align=PP_ALIGN.CENTER,
                             valign=MSO_ANCHOR.MIDDLE)
        if is_yes:
            anim_ids_15.append(sh_res.shape_id)

eq_box = add_textbox(s15, 1.4, 9.45, 31.0, 8.6,
                     bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfeq = eq_box.text_frame
pe0 = tfeq.paragraphs[0]
pe0.alignment = PP_ALIGN.LEFT
add_chem_runs(pe0, 'Các phương trình hoá học xảy ra:', font_size=23, bold=True, color=C_NAVY)

eqs15 = [
    '1.  Ca(NO_{3})_{2} + Na_{2}CO_{3} → CaCO_{3}↓ + 2NaNO_{3}',
    '2.  Ca(NO_{3})_{2} + Na_{2}SO_{4} → CaSO_{4}↓ (ít tan) + 2NaNO_{3}',
    '3.  BaCl_{2} + Na_{2}CO_{3} → BaCO_{3}↓ + 2NaCl',
    '4.  BaCl_{2} + Na_{2}SO_{4} → BaSO_{4}↓ + 2NaCl',
    '5.  2HNO_{3} + Na_{2}CO_{3} → 2NaNO_{3} + CO_{2}↑ + H_{2}O',
]
for eq in eqs15:
    pe = tfeq.add_paragraph()
    pe.alignment = PP_ALIGN.LEFT
    pe.space_before = Pt(8)
    add_chem_runs(pe, eq, font_size=22, bold=True, color=C_RED)

anim_ids_15.append(eq_box.shape_id)
add_click_appear_animations(s15, anim_ids_15)
add_slide_number(s15, 15)

# ==============================================================================
# SLIDE 16: IV. ĐIỀU CHẾ MUỐI
# ==============================================================================
s16 = new_blank_slide(prs)
add_banner(s16, 'IV. ĐIỀU CHẾ MUỐI')

add_textbox(s16, 1.4, 1.7, 31.0, 0.95,
            text='Muối có thể được điều chế bằng một số phương pháp hoá học sau:',
            font_name=FONT_MAIN, font_size=25, bold=True, color=C_NAVY)

t16_sh = s16.shapes.add_table(6, 3, Cm(1.4), Cm(2.85), Cm(31.0), Cm(14.6))
t16 = t16_sh.table
t16.columns[0].width = Cm(2.2)
t16.columns[1].width = Cm(12.3)
t16.columns[2].width = Cm(16.5)

fill_cell(t16.cell(0, 0), 'STT', font_size=22, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t16.cell(0, 1), 'Phương pháp điều chế', font_size=22, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t16.cell(0, 2), 'Phương trình hoá học minh hoạ', font_size=22, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

prep_rows = [
    ('1', 'Dung dịch acid tác dụng với base',          'HCl + NaOH → NaCl + H_{2}O'),
    ('2', 'Dung dịch acid tác dụng với oxide base',    '2HNO_{3} + CuO → Cu(NO_{3})_{2} + H_{2}O'),
    ('3', 'Dung dịch acid tác dụng với muối',          'H_{2}SO_{4} + BaCl_{2} → BaSO_{4}↓ + 2HCl'),
    ('4', 'Oxide acid tác dụng với dung dịch base',    'CO_{2} + 2NaOH → Na_{2}CO_{3} + H_{2}O'),
    ('5', 'Dung dịch muối tác dụng với dung dịch muối','NaCl + AgNO_{3} → AgCl↓ + NaNO_{3}'),
]
for i, row in enumerate(prep_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t16.cell(i+1, 0), row[0], font_size=22, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t16.cell(i+1, 1), row[1], font_size=22, bold=True, color=C_BLACK, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t16.cell(i+1, 2), row[2], font_size=23, bold=True, color=C_RED, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s16, 16)

# ==============================================================================
# SLIDE 17: IV. ĐIỀU CHẾ MUỐI (Infographic Sản xuất muối ăn)
# ==============================================================================
s17 = new_blank_slide(prs)
add_banner(s17, 'IV. ĐIỀU CHẾ MUỐI – EM CÓ BIẾT?')

inf_sx = os.path.join(ASSETS_DIR, 'infographic_san_xuat_muoi.jpg')
if os.path.exists(inf_sx):
    s17.shapes.add_picture(inf_sx, Cm(1.9), Cm(1.65), height=Cm(16.9))
add_slide_number(s17, 17)

# ==============================================================================
# SLIDE 18: V. MỐI QUAN HỆ GIỮA CÁC HỢP CHẤT VÔ CƠ (Sơ đồ Hình 11.2)
# ==============================================================================
s18 = new_blank_slide(prs)
add_banner(s18, 'V. MỐI QUAN HỆ GIỮA CÁC HỢP CHẤT VÔ CƠ')

add_textbox(s18, 1.4, 1.6, 31.0, 0.95,
            text='Tính chất hoá học của các hợp chất vô cơ được tóm tắt bằng sơ đồ Hình 11.2:',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

add_textbox(s18, 1.4, 2.65, 31.0, 12.7,
            bg=RGBColor(0xF9, 0xFB, 0xFD), border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True)

def add_node(slide, x, y, w, h, label, bg=C_TEAL_BOX, border=C_TEAL_DARK, txt_col=C_NAVY):
    return add_textbox(slide, x, y, w, h, text=label, font_name=FONT_SANS, font_size=24,
                       bold=True, color=txt_col, align=PP_ALIGN.CENTER,
                       bg=bg, border_color=border, border_pt=2.2, rounded=True,
                       valign=MSO_ANCHOR.MIDDLE)

add_node(s18, 3.0,  3.4, 6.4, 1.8, 'OXIDE BASE', bg=RGBColor(0xD6, 0xEE, 0xE8), border=C_TEAL_DARK)
add_node(s18, 24.4, 3.4, 6.4, 1.8, 'OXIDE ACID', bg=RGBColor(0xD6, 0xEE, 0xE8), border=C_TEAL_DARK)
add_node(s18, 13.7, 6.7, 6.4, 2.0, 'MUỐI',       bg=RGBColor(0xFF, 0xEC, 0xB3), border=C_ORANGE, txt_col=C_RED)
add_node(s18, 3.0, 12.0, 6.4, 1.8, 'BASE',       bg=RGBColor(0xD6, 0xEE, 0xE8), border=C_TEAL_DARK)
add_node(s18, 24.4,12.0, 6.4, 1.8, 'ACID',       bg=RGBColor(0xD6, 0xEE, 0xE8), border=C_TEAL_DARK)

add_arrow_line(s18, 9.4, 4.8, 13.6, 7.0, color=C_NAVY, width_pt=2.6)
add_textbox(s18, 10.1, 4.6, 3.8, 0.9, text='+ Acid', font_name=FONT_SANS, font_size=20, bold=True, color=C_RED, align=PP_ALIGN.CENTER)

add_arrow_line(s18, 24.4, 4.8, 20.2, 7.0, color=C_NAVY, width_pt=2.6)
add_textbox(s18, 20.0, 4.6, 3.8, 0.9, text='+ Base', font_name=FONT_SANS, font_size=20, bold=True, color=C_RED, align=PP_ALIGN.CENTER)

add_arrow_line(s18, 13.6, 8.1, 9.3, 11.6, color=C_ACCENT_BLUE, width_pt=2.5)
add_textbox(s18, 7.8, 8.5, 4.2, 0.9, text='+ Base', font_name=FONT_SANS, font_size=20, bold=True, color=C_ACCENT_BLUE, align=PP_ALIGN.CENTER)

add_arrow_line(s18, 9.7, 12.1, 14.0, 8.8, color=C_GREEN, width_pt=2.5)
add_textbox(s18, 10.6, 11.1, 5.2, 2.7, text='+ Acid\n+ Oxide acid\n+ Muối', font_name=FONT_SANS, font_size=19, bold=True, color=C_GREEN, align=PP_ALIGN.LEFT)

add_arrow_line(s18, 20.2, 8.1, 24.5, 11.6, color=C_ACCENT_BLUE, width_pt=2.5)
add_textbox(s18, 21.8, 8.5, 4.2, 0.9, text='+ Acid', font_name=FONT_SANS, font_size=20, bold=True, color=C_ACCENT_BLUE, align=PP_ALIGN.CENTER)

add_arrow_line(s18, 24.1, 12.1, 19.8, 8.8, color=C_GREEN, width_pt=2.5)
add_textbox(s18, 18.2, 10.7, 5.4, 3.3, text='+ Kim loại\n+ Base\n+ Oxide base\n+ Muối', font_name=FONT_SANS, font_size=19, bold=True, color=C_GREEN, align=PP_ALIGN.LEFT)

add_textbox(s18, 1.4, 15.8, 31.0, 2.3,
            text='Câu hỏi thảo luận: Dựa vào sơ đồ Hình 11.2, hãy nêu tính chất hoá học của oxide, acid, base và viết các phương trình hoá học minh hoạ.',
            font_name=FONT_MAIN, font_size=22, bold=True, color=C_RED,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s18, 18)

# ==============================================================================
# SLIDE 19: V. MỐI QUAN HỆ (Tổng hợp tính chất & PTHH minh họa)
# ==============================================================================
s19 = new_blank_slide(prs)
add_banner(s19, 'V. MỐI QUAN HỆ GIỮA CÁC HỢP CHẤT VÔ CƠ')

add_textbox(s19, 1.2, 1.6, 31.4, 0.95,
            text='Tổng hợp tính chất hoá học của Oxide, Acid, Base và phương trình hoá học minh hoạ:',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

row_h_19 = [1.5, 2.4, 2.4, 4.35, 4.35]
t19_sh = s19.shapes.add_table(5, 3, Cm(1.0), Cm(2.75), Cm(31.8), Cm(sum(row_h_19)))
t19 = t19_sh.table
t19.columns[0].width = Cm(5.0)
t19.columns[1].width = Cm(11.0)
t19.columns[2].width = Cm(15.8)
for r_i, rh in enumerate(row_h_19):
    t19.rows[r_i].height = Cm(rh)

for j, h in enumerate(['Hợp chất', 'Tính chất hoá học chính', 'Phương trình hoá học minh hoạ']):
    fill_cell(t19.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

rel_rows = [
    ('Oxide base', 'Tác dụng với dung dịch acid tạo thành muối và nước.',
     'CuO + 2HCl → CuCl_{2} + H_{2}O'),
    ('Oxide acid', 'Tác dụng với dung dịch base tạo thành muối và nước.',
     'CO_{2} + Ca(OH)_{2} → CaCO_{3}↓ + H_{2}O'),
    ('Base', 'Tác dụng với acid, oxide acid, dung dịch muối → tạo thành muối.',
     'NaOH + HCl → NaCl + H_{2}O\n2NaOH + SO_{2} → Na_{2}SO_{3} + H_{2}O\n2NaOH + CuSO_{4} → Cu(OH)_{2}↓ + Na_{2}SO_{4}'),
    ('Acid', 'Tác dụng với kim loại, base, oxide base, muối → tạo thành muối.',
     'Zn + 2HCl → ZnCl_{2} + H_{2}↑\nH_{2}SO_{4} + FeO → FeSO_{4} + H_{2}O\n2HCl + CaCO_{3} → CaCl_{2} + CO_{2}↑ + H_{2}O'),
]

anim_ids_19 = []
y_acc = 2.75 + row_h_19[0]
for i, row in enumerate(rel_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = row_h_19[i + 1]
    fill_cell(t19.cell(i+1, 0), row[0], font_size=22, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t19.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t19.cell(i+1, 2), '', bg=bg)
    b_eq = add_textbox(s19, 17.15, y_acc + 0.08, 15.5, rh - 0.16,
                       text=row[2], font_name=FONT_MAIN, font_size=19, bold=True,
                       color=C_RED, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
    anim_ids_19.append(b_eq.shape_id)
    y_acc += rh

add_click_appear_animations(s19, anim_ids_19)
add_slide_number(s19, 19)

# ==============================================================================
# SLIDE 20: TỔNG KẾT BÀI 11: MUỐI (Sơ đồ tư duy – chuẩn Slide 23 mẫu!)
# ==============================================================================
s20 = new_blank_slide(prs)
add_textbox(s20, 1.5, 0.55, 11.4, 2.55,
            text='Tổng kết bài 11 :\nMUỐI',
            font_name=FONT_SANS, font_size=28, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_WHITE, border_color=C_TITLE_BLUE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.08)

add_textbox(s20, 14.0, 0.65, 18.4, 2.35,
            text='Em có thể: Phân biệt được các loại hợp chất vô cơ (oxide, acid, base, muối) nhờ các tính chất hoá học đặc trưng.',
            font_name=FONT_MAIN, font_size=19.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=RGBColor(0xFD, 0xEE, 0xF4), border_color=RGBColor(0xB0, 0x4A, 0x8C),
            border_pt=1.8, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

mm_img = os.path.join(ASSETS_DIR, 'so_do_tu_duy_bai11_muoi.png')
if os.path.exists(mm_img):
    s20.shapes.add_picture(mm_img, Cm(1.0), Cm(3.45), width=Cm(31.8))

add_slide_number(s20, 20)

# ===== SAVE PRESENTATION =====
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
prs.save(OUT_PATH)
print(f'Successfully generated {OUT_PATH} with {len(prs.slides)} slides ({os.path.getsize(OUT_PATH):,} bytes)')
