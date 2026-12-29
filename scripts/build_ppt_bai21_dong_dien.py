# -*- coding: utf-8 -*-
"""
Script tạo bài giảng PowerPoint chi tiết:
KHTN 8 (Kết nối tri thức) - Bài 21: DÒNG ĐIỆN, NGUỒN ĐIỆN (18 slide)
Thiết kế chuẩn theo phong cách mẫu KHTN8-HOAHOC-9-Base_Thang_Ph.pptx
"""
import os
import re
from lxml import etree
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn, nsdecls
from pptx.oxml import parse_xml

# ===== PATHS =====
ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai21_DongDien\assets'
COVER_DIR  = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai11_Muoi\assets\cover_from_sample'
OUT_PATH   = r'c:\Antigravity_Thanh\San_Pham\KHTN8-VATLI-21-DongDien_NguonDien.pptx'

# ===== COLOR PALETTE (Exact match to teacher's sample deck) =====
C_BANNER_BG   = RGBColor(0xE2, 0xEF, 0xDA)  # Soft sage green top banner
C_RED         = RGBColor(0xFF, 0x00, 0x00)  # Section header & key conclusions
C_DARK_RED    = RGBColor(0xC0, 0x00, 0x00)  # Highlight / warning
C_NAVY        = RGBColor(0x1F, 0x49, 0x7D)  # Guiding questions & headers
C_TITLE_BLUE  = RGBColor(0x44, 0x72, 0xC4)  # Cover title & table header blue
C_ACCENT_BLUE = RGBColor(0x00, 0x70, 0xC0)  # Emphasis
C_GREEN       = RGBColor(0x2E, 0x7D, 0x32)  # Conductor / correct answer green
C_ORANGE      = RGBColor(0xD8, 0x6A, 0x00)  # Physics highlight orange
C_BLACK       = RGBColor(0x00, 0x00, 0x00)
C_DARK_GRAY   = RGBColor(0x33, 0x33, 0x33)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_ROW_ODD     = RGBColor(0xD9, 0xE1, 0xF2)
C_ROW_EVEN    = RGBColor(0xED, 0xF2, 0xF8)
C_CALLOUT_BG  = RGBColor(0xF2, 0xF7, 0xFC)
C_YELLOW_BG   = RGBColor(0xFF, 0xF9, 0xE6)
C_GREEN_BG    = RGBColor(0xE8, 0xF5, 0xE9)
C_PINK_BG     = RGBColor(0xFD, 0xEE, 0xF4)

FONT_MAIN = 'Times New Roman'
FONT_SANS = 'Calibri'

# ===== HELPERS =====
def set_run_baseline(run, baseline_val):
    rPr = run._r.get_or_add_rPr()
    rPr.set('baseline', str(baseline_val))

def add_rich_runs(p, text, font_name=FONT_MAIN, font_size=22, bold=False, italic=False, color=C_BLACK):
    pattern = re.compile(r'(_\{[^}]+\}|\^\{[^}]+\})')
    for part in pattern.split(text):
        if not part:
            continue
        r = p.add_run()
        r.font.name = font_name
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
        if part.startswith('_{') and part.endswith('}'):
            r.text = part[2:-1]
            set_run_baseline(r, -25000)
        elif part.startswith('^{') and part.endswith('}'):
            r.text = part[2:-1]
            set_run_baseline(r, 30000)
        else:
            r.text = part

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

def fill_cell(cell, text, font_size=20, bold=False, italic=False, color=C_BLACK,
              align=PP_ALIGN.CENTER, font_name=FONT_MAIN, bg=None, border_hex='FFFFFF',
              margin_tb=0.06, margin_lr=0.18, line_spacing=1.10):
    if bg is not None:
        set_cell_fill(cell, bg)
    set_cell_border(cell, border_hex, 1.0)
    cell.margin_left = Cm(margin_lr)
    cell.margin_right = Cm(margin_lr)
    cell.margin_top = Cm(margin_tb)
    cell.margin_bottom = Cm(margin_tb)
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
        add_rich_runs(p, line, font_name=font_name, font_size=font_size,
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
    slide._element.append(etree.fromstring(timing_xml))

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
    add_rich_runs(p, title, font_name=FONT_MAIN, font_size=28, bold=True, color=C_RED)
    return rect

def add_textbox(slide, left, top, width, height, text='', font_name=FONT_MAIN, font_size=22,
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
    tf.margin_top = Cm(0.16 if (bg or border_color) else 0.05)
    tf.margin_bottom = Cm(0.14 if (bg or border_color) else 0.05)
    if text:
        lines = text.split('\n')
        for idx, line in enumerate(lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            p.space_after = Pt(4 if idx < len(lines) - 1 else 0)
            add_rich_runs(p, line, font_name=font_name, font_size=font_size,
                          bold=bold, italic=italic, color=color)
    else:
        tf.paragraphs[0].alignment = align
    return sh

def add_slide_number(slide, num):
    sh = slide.shapes.add_textbox(Cm(32.1), Cm(18.25), Cm(1.5), Cm(0.65))
    p = sh.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    add_rich_runs(p, str(num), font_name=FONT_SANS, font_size=13, bold=True, color=RGBColor(0x88, 0x99, 0xAA))


# ===== BUILD PRESENTATION =====
prs = Presentation()
prs.slide_width = Cm(33.867)
prs.slide_height = Cm(19.05)

# ==============================================================================
# SLIDE 1: BÌA BÀI HỌC (Đồng bộ hoàn toàn bộ KHTN 8 của thầy)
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

tb1 = add_textbox(s1, 4.0, 4.4, 25.8, 6.0, align=PP_ALIGN.CENTER)
tf = tb1.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_rich_runs(p0, 'KHOA HỌC TỰ NHIÊN 8 – PHÂN MÔN VẬT LÍ', font_name=FONT_SANS, font_size=22, bold=True, color=C_RED)

p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(16)
add_rich_runs(p1, 'BÀI 21:', font_name=FONT_MAIN, font_size=46, bold=True, color=C_TITLE_BLUE)

p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.CENTER
p2.space_before = Pt(6)
add_rich_runs(p2, 'DÒNG ĐIỆN, NGUỒN ĐIỆN', font_name=FONT_MAIN, font_size=50, bold=True, color=C_TITLE_BLUE)

# ==============================================================================
# SLIDE 2: MỤC TIÊU BÀI HỌC & TIẾN TRÌNH TIẾT HỌC
# ==============================================================================
s2 = new_blank_slide(prs)
add_banner(s2, 'MỤC TIÊU VÀ NỘI DUNG BÀI HỌC')

add_textbox(s2, 1.5, 1.85, 15.0, 0.9, text='1. Mục tiêu cần đạt (SGK trang 88)',
            font_name=FONT_MAIN, font_size=25, bold=True, color=C_NAVY)

mt_box = add_textbox(s2, 1.5, 2.85, 30.8, 5.2,
                     bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf2 = mt_box.text_frame
p = tf2.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
p.line_spacing = 1.25
add_rich_runs(p, '• Nêu được định nghĩa ', font_size=23, color=C_BLACK)
add_rich_runs(p, 'dòng điện là dòng chuyển dời có hướng của các hạt mang điện', font_size=23, bold=True, color=C_RED)
add_rich_runs(p, '; phân loại được ', font_size=23, color=C_BLACK)
add_rich_runs(p, 'vật dẫn điện, vật không dẫn điện.', font_size=23, bold=True, color=C_NAVY)

p2 = tf2.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(14)
p2.line_spacing = 1.25
add_rich_runs(p2, '• Nêu được ', font_size=23, color=C_BLACK)
add_rich_runs(p2, 'nguồn điện có khả năng cung cấp năng lượng điện', font_size=23, bold=True, color=C_RED)
add_rich_runs(p2, ' và liệt kê được một số nguồn điện thông dụng trong đời sống.', font_size=23, color=C_BLACK)

add_textbox(s2, 1.5, 8.75, 18.0, 0.9, text='2. Tiến trình các hoạt động học tập',
            font_name=FONT_MAIN, font_size=25, bold=True, color=C_NAVY)

steps = [
    ('HOẠT ĐỘNG 1', 'Khởi động', 'Thí nghiệm hai điện nghiệm A & B', C_ORANGE, C_YELLOW_BG),
    ('HOẠT ĐỘNG 2', 'I. Dòng điện &\nNguồn điện', 'Định nghĩa dòng điện, nguồn điện & hai cực', C_TITLE_BLUE, C_CALLOUT_BG),
    ('HOẠT ĐỘNG 3', 'II. Vật dẫn &\nCách điện', 'Thí nghiệm Hình 21.1 – 21.2 & phân loại', C_GREEN, C_GREEN_BG),
    ('HOẠT ĐỘNG 4', 'Pin Von-ta &\nLuyện tập', 'Pin chanh, trắc nghiệm & sơ đồ tư duy', RGBColor(0x7B, 0x1F, 0xA2), C_PINK_BG),
]
for idx, (tag, title, desc, border_c, fill_c) in enumerate(steps):
    x = 1.5 + idx * 7.85
    # Pill header
    add_textbox(s2, x + 0.6, 10.0, 6.1, 1.0, text=tag, font_name=FONT_SANS, font_size=18,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=border_c, rounded=True,
                valign=MSO_ANCHOR.MIDDLE)
    # Card
    card = add_textbox(s2, x, 11.2, 7.3, 6.4, bg=fill_c, border_color=border_c, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    tfc = card.text_frame
    pc1 = tfc.paragraphs[0]
    pc1.alignment = PP_ALIGN.CENTER
    add_rich_runs(pc1, title, font_name=FONT_SANS, font_size=22, bold=True, color=border_c)
    pc2 = tfc.add_paragraph()
    pc2.alignment = PP_ALIGN.CENTER
    pc2.space_before = Pt(12)
    add_rich_runs(pc2, desc, font_name=FONT_MAIN, font_size=19, color=C_DARK_GRAY)

add_slide_number(s2, 2)

# ==============================================================================
# SLIDE 3: KHỞI ĐỘNG – THÍ NGHIỆM HAI ĐIỆN NGHIỆM A VÀ B (Trang 88)
# ==============================================================================
s3 = new_blank_slide(prs)
add_banner(s3, 'KHỞI ĐỘNG – THÍ NGHIỆM TẠO DÒNG ĐIỆN')

# Left: crisp electroscope diagram
img_dn = os.path.join(ASSETS_DIR, 'thi_nghiem_dien_nghiem.jpg')
if os.path.exists(img_dn):
    s3.shapes.add_picture(img_dn, Cm(1.0), Cm(2.0), width=Cm(17.4))

# Right top: Experiment description box
desc3 = add_textbox(s3, 18.8, 1.8, 14.1, 7.1,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfd = desc3.text_frame
pd0 = tfd.paragraphs[0]
pd0.alignment = PP_ALIGN.LEFT
add_rich_runs(pd0, 'Mô tả thí nghiệm:', font_size=21, bold=True, color=C_NAVY)

pd1 = tfd.add_paragraph()
pd1.alignment = PP_ALIGN.LEFT
pd1.space_before = Pt(6)
pd1.line_spacing = 1.15
add_rich_runs(pd1, '• Hình a: Điện nghiệm A được tích điện nên hai lá kim loại xoè ra; điện nghiệm B không tích điện nên hai lá kim loại cụp lại.', font_size=18, color=C_BLACK)

pd2 = tfd.add_paragraph()
pd2.alignment = PP_ALIGN.LEFT
pd2.space_before = Pt(6)
pd2.line_spacing = 1.15
add_rich_runs(pd2, '• Hình b: Nối hai quả cầu của hai điện nghiệm bằng thanh kim loại → hai lá kim loại của A giảm độ xoè, hai lá kim loại của B xoè ra.', font_size=18, color=C_BLACK)

# Right middle: Guiding question
add_textbox(s3, 18.8, 9.2, 14.1, 1.9,
            text='Câu hỏi: Kết quả thí nghiệm trên chứng tỏ điều gì?',
            font_name=FONT_SANS, font_size=19.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

# Right bottom: Animated answer
ans3 = add_textbox(s3, 18.8, 11.4, 14.1, 6.5,
                   bg=C_WHITE, border_color=C_RED, border_pt=2.0, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfa3 = ans3.text_frame
pa0 = tfa3.paragraphs[0]
pa0.alignment = PP_ALIGN.LEFT
pa0.line_spacing = 1.15
add_rich_runs(pa0, '→ Nhận xét & giải thích:', font_size=19.5, bold=True, color=C_RED)
pa1 = tfa3.add_paragraph()
pa1.alignment = PP_ALIGN.LEFT
pa1.space_before = Pt(6)
pa1.line_spacing = 1.15
add_rich_runs(pa1, 'Các hạt mang điện từ điện nghiệm A đã chuyển dịch có hướng qua thanh kim loại sang điện nghiệm B (làm điện tích ở A giảm, ở B tăng).', font_size=18, bold=True, color=C_DARK_RED)
pa2 = tfa3.add_paragraph()
pa2.alignment = PP_ALIGN.LEFT
pa2.space_before = Pt(6)
add_rich_runs(pa2, '⇒ Ta nói: qua thanh kim loại đã có dòng điện!', font_size=18.5, bold=True, color=C_NAVY)

add_click_appear_animations(s3, [ans3.shape_id])
add_slide_number(s3, 3)

# ==============================================================================
# SLIDE 4: I. DÒNG ĐIỆN VÀ NGUỒN ĐIỆN – 1. DÒNG ĐIỆN
# ==============================================================================
s4 = new_blank_slide(prs)
add_banner(s4, 'I. DÒNG ĐIỆN VÀ NGUỒN ĐIỆN')

add_textbox(s4, 1.4, 1.52, 12.0, 0.85, text='1. Dòng điện',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

# Definition box
b_dd = add_textbox(s4, 1.4, 2.65, 31.0, 4.2,
                   bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf4 = b_dd.text_frame
p40 = tf4.paragraphs[0]
p40.alignment = PP_ALIGN.LEFT
add_rich_runs(p40, '• Định nghĩa:   ', font_size=22, bold=True, color=C_NAVY)
add_rich_runs(p40, 'Dòng điện là dòng chuyển dời có hướng của các hạt mang điện.', font_size=23, bold=True, color=C_RED)

p41 = tf4.add_paragraph()
p41.alignment = PP_ALIGN.LEFT
p41.space_before = Pt(8)
p41.line_spacing = 1.15
add_rich_runs(p41, '• Mở rộng dễ hiểu: ', font_size=19.5, bold=True, color=C_NAVY)
add_rich_runs(p41, 'Trong kim loại, các hạt mang điện dịch chuyển có hướng tạo thành dòng điện là các electron tự do. Các thiết bị điện (bóng đèn, quạt, tivi...) chỉ hoạt động khi có dòng điện chạy qua.', font_size=19.5, color=C_BLACK)

# Analogy table: Water flow vs Electric current
add_textbox(s4, 1.4, 7.1, 31.0, 0.9,
            text='Liên hệ trực quan: Sự tương tự giữa dòng nước và dòng điện',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY)

rh4 = [1.35, 1.85, 1.85, 1.85, 1.85]
t4_sh = s4.shapes.add_table(5, 3, Cm(1.4), Cm(8.1), Cm(31.0), Cm(sum(rh4)))
t4 = t4_sh.table
t4.columns[0].width = Cm(7.2)
t4.columns[1].width = Cm(11.9)
t4.columns[2].width = Cm(11.9)
for i, h in enumerate(rh4):
    t4.rows[i].height = Cm(h)

fill_cell(t4.cell(0, 0), 'Thành phần', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t4.cell(0, 1), 'Hệ thống dòng nước', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t4.cell(0, 2), 'Mạch điện có dòng điện', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

analogy = [
    ('Hạt chuyển động', 'Các phân tử nước chảy có hướng thành dòng nước', 'Các hạt mang điện dịch chuyển có hướng thành dòng điện'),
    ('Đường dẫn',       'Ống dẫn nước',                                   'Dây dẫn điện (làm bằng kim loại như đồng, nhôm)'),
    ('Bộ phận duy trì', 'Máy bơm nước (duy trì nước chảy liên tục)',      'Nguồn điện – pin, acquy (duy trì dòng điện liên tục)'),
    ('Thiết bị sử dụng','Cánh quạt / tuabin nước quay',                   'Bóng đèn phát sáng, quạt điện quay, loa phát âm thanh'),
]
for i, row in enumerate(analogy):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t4.cell(i+1, 0), row[0], font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t4.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t4.cell(i+1, 2), row[2], font_size=19, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s4, 4)

# ==============================================================================
# SLIDE 5: I. DÒNG ĐIỆN VÀ NGUỒN ĐIỆN – 2. NGUỒN ĐIỆN & HAI CỰC
# ==============================================================================
s5 = new_blank_slide(prs)
add_banner(s5, 'I. DÒNG ĐIỆN VÀ NGUỒN ĐIỆN')

add_textbox(s5, 1.4, 1.52, 15.0, 0.85, text='2. Nguồn điện',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

b_nd = add_textbox(s5, 1.4, 2.65, 31.0, 5.05,
                   bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf5 = b_nd.text_frame
p50 = tf5.paragraphs[0]
p50.alignment = PP_ALIGN.LEFT
add_rich_runs(p50, '• Vai trò: ', font_size=20.5, bold=True, color=C_NAVY)
add_rich_runs(p50, 'Muốn duy trì dòng điện trong các thiết bị tiêu thụ điện phải có nguồn điện.', font_size=20.5, color=C_BLACK)

p51 = tf5.add_paragraph()
p51.alignment = PP_ALIGN.LEFT
p51.space_before = Pt(8)
add_rich_runs(p51, '• Chức năng: ', font_size=20.5, bold=True, color=C_NAVY)
add_rich_runs(p51, 'Nguồn điện có khả năng cung cấp năng lượng điện để các dụng cụ điện hoạt động.', font_size=20.5, bold=True, color=C_RED)

p52 = tf5.add_paragraph()
p52.alignment = PP_ALIGN.LEFT
p52.space_before = Pt(8)
add_rich_runs(p52, '• Cấu tạo cực: ', font_size=20.5, bold=True, color=C_NAVY)
add_rich_runs(p52, 'Những nguồn điện thường dùng là pin, acquy,... ', font_size=20.5, color=C_BLACK)
add_rich_runs(p52, 'Pin, acquy có hai cực: cực dương (+) và cực âm (−).', font_size=20.5, bold=True, color=C_RED)

# Table: How to identify (+) and (-) poles on common batteries
add_textbox(s5, 1.4, 7.95, 31.0, 0.9,
            text='Cách nhận biết cực dương (+) và cực âm (−) của một số pin, acquy thường gặp:',
            font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY)

rh5 = [1.3, 1.9, 1.9, 1.9, 1.9]
t5_sh = s5.shapes.add_table(5, 3, Cm(1.4), Cm(8.95), Cm(31.0), Cm(sum(rh5)))
t5 = t5_sh.table
t5.columns[0].width = Cm(7.4)
t5.columns[1].width = Cm(11.8)
t5.columns[2].width = Cm(11.8)
for i, h in enumerate(rh5):
    t5.rows[i].height = Cm(h)

fill_cell(t5.cell(0, 0), 'Loại nguồn điện', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t5.cell(0, 1), 'Cực dương (kí hiệu +)', font_size=21, bold=True, color=C_WHITE, bg=C_DARK_RED)
fill_cell(t5.cell(0, 2), 'Cực âm (kí hiệu −)', font_size=21, bold=True, color=C_WHITE, bg=C_NAVY)

poles_data = [
    ('Pin tròn (AA, AAA, pin đại)', 'Đầu có núm kim loại nhô lên ở giữa (có dấu +)', 'Đáy bằng phẳng làm bằng kim loại (có dấu −)'),
    ('Pin cúc áo (đồng hồ)',        'Mặt phẳng lớn hơn ở phía vỏ ngoài (in dấu +)',  'Mặt nhỏ hơn có vòng nhựa cách điện ở viền'),
    ('Pin vuông 9 V',               'Đầu cúc bấm hình tròn nhỏ (có kí hiệu +)',      'Đầu cúc bấm hình lục giác lớn hơn (có kí hiệu −)'),
    ('Bình acquy (12 V)',           'Cọc chì có sơn/nắp màu ĐỎ, khắc dấu (+)',       'Cọc chì có sơn/nắp màu ĐEN/XANH, khắc dấu (−)'),
]
for i, row in enumerate(poles_data):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t5.cell(i+1, 0), row[0], font_size=19.5, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t5.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t5.cell(i+1, 2), row[2], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s5, 5)

# ==============================================================================
# SLIDE 6: I. DÒNG ĐIỆN VÀ NGUỒN ĐIỆN – CÁC NGUỒN ĐIỆN THÔNG DỤNG (Câu hỏi trang 88)
# ==============================================================================
s6 = new_blank_slide(prs)
add_banner(s6, 'I. DÒNG ĐIỆN VÀ NGUỒN ĐIỆN – MỞ RỘNG')

add_textbox(s6, 1.2, 1.55, 31.4, 0.85,
            text='Câu hỏi (SGK trang 88): Hãy kể tên các nguồn điện khác trong đời sống mà em biết?',
            font_name=FONT_SANS, font_size=21, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

inf_nd = os.path.join(ASSETS_DIR, 'infographic_nguon_dien.png')
if os.path.exists(inf_nd):
    s6.shapes.add_picture(inf_nd, Cm(2.7), Cm(2.45), height=Cm(16.0))
add_slide_number(s6, 6)

# ==============================================================================
# SLIDE 7: II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN – CHUẨN BỊ THÍ NGHIỆM (HÌNH 21.1)
# ==============================================================================
s7 = new_blank_slide(prs)
add_banner(s7, 'II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN')

# Left: Preparation table
rh7 = [1.5, 13.8]
t7_sh = s7.shapes.add_table(2, 1, Cm(0.9), Cm(1.9), Cm(12.2), Cm(sum(rh7)))
t7 = t7_sh.table
t7.columns[0].width = Cm(12.2)
t7.rows[0].height = Cm(rh7[0])
t7.rows[1].height = Cm(rh7[1])

fill_cell(t7.cell(0, 0), 'THÍ NGHIỆM: CHUẨN BỊ DỤNG CỤ', font_size=19.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(
    t7.cell(1, 0),
    'Dụng cụ gồm (Hình 21.1):\n\n'
    '1. Nguồn điện 3 V (hộp lắp 2 pin 1,5 V).\n\n'
    '2. Bóng đèn pin 2,5 V gắn trên đế.\n\n'
    '3. Các dây nối có vỏ bọc cách điện.\n\n'
    '4. Một công tắc điện.\n\n'
    '5. Hai chiếc kẹp bằng kim loại dùng để kẹp nối vào hai đầu của vật cần nghiên cứu.\n\n'
    '6. Ba vật mẫu: lá đồng, lá nhôm, lá nhựa.',
    font_size=18, align=PP_ALIGN.LEFT, bg=C_ROW_ODD, line_spacing=1.12
)

# Right: Clean Hình 21.1 diagram
img_21_1 = os.path.join(ASSETS_DIR, 'dung_cu_thi_nghiem_21_1.png')
if os.path.exists(img_21_1):
    s7.shapes.add_picture(img_21_1, Cm(13.9), Cm(1.75), width=Cm(18.6))

add_textbox(s7, 13.6, 13.45, 19.4, 4.3,
            text='Lưu ý an toàn khi làm thí nghiệm:\n• Chỉ dùng nguồn pin 3 V (điện áp nhỏ, an toàn cho học sinh).\n• Khi lắp mạch điện, luôn để công tắc ở trạng thái NGẮT (mở); chỉ đóng công tắc khi kiểm tra mạch xong.',
            font_name=FONT_SANS, font_size=17.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.6,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
add_slide_number(s7, 7)

# ==============================================================================
# SLIDE 8: II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN – TIẾN HÀNH THÍ NGHIỆM (HÌNH 21.2)
# ==============================================================================
s8 = new_blank_slide(prs)
add_banner(s8, 'II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN')

# Left: Steps & prediction question
rh8 = [1.4, 8.8]
t8_sh = s8.shapes.add_table(2, 1, Cm(0.9), Cm(1.9), Cm(12.2), Cm(sum(rh8)))
t8 = t8_sh.table
t8.columns[0].width = Cm(12.2)
t8.rows[0].height = Cm(rh8[0])
t8.rows[1].height = Cm(rh8[1])

fill_cell(t8.cell(0, 0), 'CÁCH TIẾN HÀNH THÍ NGHIỆM', font_size=19.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(
    t8.cell(1, 0),
    '• Bước 1: Bố trí mạch điện như Hình 21.2, kẹp hai kẹp kim loại vào hai đầu của lá đồng.\n\n'
    '• Bước 2: Đóng công tắc, quan sát trạng thái của bóng đèn (sáng hay không sáng).\n\n'
    '• Bước 3: Ngắt công tắc, lần lượt thay lá đồng bằng lá nhôm rồi lá nhựa. Đóng công tắc và quan sát hiện tượng.',
    font_size=18, align=PP_ALIGN.LEFT, bg=C_ROW_ODD, line_spacing=1.18
)

add_textbox(s8, 0.9, 12.35, 12.2, 5.55,
            text='Nhiệm vụ thảo luận:\n• Ghi lại hiện tượng xảy ra với bóng đèn ở từng lần thử (lá đồng, lá nhôm, lá nhựa).\n• Từ kết quả thí nghiệm, rút ra nhận xét về khả năng dẫn điện của mỗi vật.',
            font_name=FONT_SANS, font_size=17.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.16)

# Right: Crisp Hình 21.2 circuit diagram
img_21_2 = os.path.join(ASSETS_DIR, 'mach_thi_nghiem_21_2.jpg')
if os.path.exists(img_21_2):
    s8.shapes.add_picture(img_21_2, Cm(13.6), Cm(2.2), width=Cm(19.4))

add_textbox(s8, 13.6, 13.6, 19.4, 1.0,
            text='Hình 21.2. Mạch điện thí nghiệm kiểm tra sự dẫn điện của vật',
            font_name=FONT_MAIN, font_size=20, bold=True, italic=True, color=C_RED, align=PP_ALIGN.CENTER)

add_textbox(s8, 13.6, 14.9, 19.4, 2.9,
            text='Gợi ý nhận biết: Nếu bóng đèn PHÁT SÁNG → có dòng điện chạy qua vật thử (vật dẫn điện). Nếu bóng đèn KHÔNG SÁNG → không có dòng điện chạy qua (vật không dẫn điện).',
            font_name=FONT_MAIN, font_size=19, bold=True, color=C_GREEN,
            align=PP_ALIGN.LEFT, bg=C_GREEN_BG, border_color=C_GREEN, border_pt=1.6,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
add_slide_number(s8, 8)

# ==============================================================================
# SLIDE 9: II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN – KẾT QUẢ & ĐỊNH NGHĨA
# ==============================================================================
s9 = new_blank_slide(prs)
add_banner(s9, 'II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN')

add_textbox(s9, 1.4, 1.6, 31.0, 0.85,
            text='1. Bảng kết quả thí nghiệm kiểm tra khả năng dẫn điện:',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

rh9 = [1.3, 1.65, 1.65, 1.65]
t9_sh = s9.shapes.add_table(4, 4, Cm(1.4), Cm(2.55), Cm(31.0), Cm(sum(rh9)))
t9 = t9_sh.table
t9.columns[0].width = Cm(6.0)
t9.columns[1].width = Cm(7.5)
t9.columns[2].width = Cm(9.5)
t9.columns[3].width = Cm(8.0)
for i, h in enumerate(rh9):
    t9.rows[i].height = Cm(h)

for j, h in enumerate(['Vật cần thử', 'Trạng thái bóng đèn', 'Dòng điện chạy qua vật?', 'Kết luận phân loại']):
    fill_cell(t9.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

res9 = [
    ('Lá đồng',  'Bóng đèn sáng',       'Có dòng điện chạy qua',       'Vật dẫn điện',       C_GREEN),
    ('Lá nhôm',  'Bóng đèn sáng',       'Có dòng điện chạy qua',       'Vật dẫn điện',       C_GREEN),
    ('Lá nhựa',  'Bóng đèn không sáng', 'Không có dòng điện chạy qua', 'Vật không dẫn điện', C_DARK_RED),
]
anim_9 = []
y_cur = 2.55 + rh9[0]
for i, row in enumerate(res9):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh9[i+1]
    fill_cell(t9.cell(i+1, 0), row[0], font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t9.cell(i+1, 1), '', bg=bg)
    fill_cell(t9.cell(i+1, 2), '', bg=bg)
    fill_cell(t9.cell(i+1, 3), '', bg=bg)
    b1 = add_textbox(s9, 7.5,  y_cur + 0.08, 7.3, rh - 0.16, text=row[1], font_size=20, bold=True, color=row[4], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s9, 15.0, y_cur + 0.08, 9.3, rh - 0.16, text=row[2], font_size=19.5, color=C_BLACK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    b3 = add_textbox(s9, 24.5, y_cur + 0.08, 7.8, rh - 0.16, text=row[3], font_size=20, bold=True, color=row[4], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    anim_9.extend([b1.shape_id, b2.shape_id, b3.shape_id])
    y_cur += rh

# Conclusion cards
add_textbox(s9, 1.4, 9.2, 31.0, 0.85,
            text='2. Kết luận (Ghi nhớ trọng tâm):',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

c9_1 = add_textbox(s9, 1.4, 10.2, 15.1, 7.4,
                   bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfc1 = c9_1.text_frame
p = tfc1.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'VẬT DẪN ĐIỆN', font_name=FONT_SANS, font_size=24, bold=True, color=C_GREEN)
p2 = tfc1.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
p2.line_spacing = 1.2
add_rich_runs(p2, '• Là vật cho dòng điện chạy qua.', font_size=22, bold=True, color=C_RED)
p3 = tfc1.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(10)
p3.line_spacing = 1.2
add_rich_runs(p3, '• Ví dụ: Các vật làm bằng kim loại (đồng, nhôm, sắt, bạc, vàng...), ruột bút chì (than chì), nước thường...', font_size=20, color=C_BLACK)

c9_2 = add_textbox(s9, 17.3, 10.2, 15.1, 7.4,
                   bg=C_PINK_BG, border_color=C_DARK_RED, border_pt=2.2, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfc2 = c9_2.text_frame
p = tfc2.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'VẬT KHÔNG DẪN ĐIỆN (VẬT CÁCH ĐIỆN)', font_name=FONT_SANS, font_size=22, bold=True, color=C_DARK_RED)
p2 = tfc2.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(10)
p2.line_spacing = 1.2
add_rich_runs(p2, '• Là vật không cho dòng điện chạy qua.', font_size=22, bold=True, color=C_RED)
p3 = tfc2.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(10)
p3.line_spacing = 1.2
add_rich_runs(p3, '• Ví dụ: Các vật làm bằng nhựa, gỗ khô, thuỷ tinh, sứ, cao su, không khí khô...', font_size=20, color=C_BLACK)

anim_9.extend([c9_1.shape_id, c9_2.shape_id])
add_click_appear_animations(s9, anim_9)
add_slide_number(s9, 9)

# ==============================================================================
# SLIDE 10: II. ỨNG DỤNG VẬT DẪN ĐIỆN & CÁCH ĐIỆN TRONG THIẾT BỊ ĐIỆN
# ==============================================================================
s10 = new_blank_slide(prs)
add_banner(s10, 'II. VẬT DẪN ĐIỆN VÀ CÁCH ĐIỆN TRONG ĐỜI SỐNG')

add_textbox(s10, 1.4, 1.6, 31.0, 0.9,
            text='Phân tích bộ phận dẫn điện và bộ phận cách điện ở một số dụng cụ điện quen thuộc:',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY)

rh10 = [1.4, 2.55, 2.55, 2.55, 2.55]
t10_sh = s10.shapes.add_table(5, 3, Cm(1.4), Cm(2.65), Cm(31.0), Cm(sum(rh10)))
t10 = t10_sh.table
t10.columns[0].width = Cm(6.4)
t10.columns[1].width = Cm(12.3)
t10.columns[2].width = Cm(12.3)
for i, h in enumerate(rh10):
    t10.rows[i].height = Cm(h)

fill_cell(t10.cell(0, 0), 'Thiết bị điện', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t10.cell(0, 1), 'Bộ phận dẫn điện (cho dòng điện đi qua)', font_size=20, bold=True, color=C_WHITE, bg=C_GREEN)
fill_cell(t10.cell(0, 2), 'Bộ phận cách điện (bảo vệ an toàn)', font_size=20, bold=True, color=C_WHITE, bg=C_DARK_RED)

dev_rows = [
    ('Dây dẫn điện',      'Lõi dây làm bằng đồng hoặc nhôm.',                         'Lớp vỏ bọc bên ngoài làm bằng nhựa PVC hoặc cao su.'),
    ('Phích cắm điện',    'Hai chốt cắm làm bằng đồng hoặc hợp kim đồng.',            'Phần chuôi cầm và thân phích cắm làm bằng nhựa cứng/cao su.'),
    ('Bóng đèn sợi đốt',  'Dây tóc (vonfram), hai đầu tiếp xúc, hai dây trục kim loại.','Bóng thuỷ tinh, trụ thuỷ tinh, lớp thuỷ tinh đen ở đui đèn.'),
    ('Ấm đun siêu tốc',   'Mâm nhiệt kim loại, chân tiếp điện bằng đồng.',            'Tay cầm, nắp ấm và vỏ bọc ngoài làm bằng nhựa chịu nhiệt.'),
]
for i, row in enumerate(dev_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t10.cell(i+1, 0), row[0], font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t10.cell(i+1, 1), row[1], font_size=19.5, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t10.cell(i+1, 2), row[2], font_size=19.5, align=PP_ALIGN.LEFT, bg=bg)

add_textbox(s10, 1.4, 14.8, 31.0, 3.1,
            text='Quy tắc an toàn điện: Không sử dụng dây điện bị nứt, hở vỏ bọc cách điện; không chạm tay ướt vào ổ cắm hoặc công tắc vì nước sinh hoạt có chứa chất khoáng hòa tan nên dẫn được điện!',
            font_name=FONT_SANS, font_size=20, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
add_slide_number(s10, 10)

# ==============================================================================
# SLIDE 11: II. LUYỆN TẬP 1 (Câu hỏi 1 SGK trang 90)
# ==============================================================================
s11 = new_blank_slide(prs)
add_banner(s11, 'II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN – LUYỆN TẬP')

add_textbox(s11, 1.4, 1.55, 31.0, 1.7,
            text='Bài tập 1 (SGK trang 90): Trong những vật sau đây: thanh gỗ khô, ruột bút chì, dây nhựa, thanh thuỷ tinh, đoạn dây nhôm. Vật nào là vật dẫn điện, vật nào là vật cách điện?',
            font_name=FONT_MAIN, font_size=19.5, bold=True, color=C_NAVY, line_spacing=1.12)

rh11 = [1.2, 1.55, 1.55, 1.55, 1.55, 1.55]
t11_sh = s11.shapes.add_table(6, 3, Cm(1.4), Cm(3.35), Cm(31.0), Cm(sum(rh11)))
t11 = t11_sh.table
t11.columns[0].width = Cm(7.5)
t11.columns[1].width = Cm(8.5)
t11.columns[2].width = Cm(15.0)
for i, h in enumerate(rh11):
    t11.rows[i].height = Cm(h)

for j, h in enumerate(['Tên vật', 'Phân loại', 'Giải thích']):
    fill_cell(t11.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

ex11 = [
    ('Thanh gỗ khô',    'Vật cách điện', C_DARK_RED, 'Làm bằng gỗ khô, không cho dòng điện chạy qua.'),
    ('Ruột bút chì',    'Vật dẫn điện',  C_GREEN,    'Làm từ than chì (graphite) – phi kim dẫn điện tốt!'),
    ('Dây nhựa',        'Vật cách điện', C_DARK_RED, 'Làm bằng nhựa, không cho dòng điện chạy qua.'),
    ('Thanh thuỷ tinh', 'Vật cách điện', C_DARK_RED, 'Làm bằng thuỷ tinh, không cho dòng điện chạy qua.'),
    ('Đoạn dây nhôm',   'Vật dẫn điện',  C_GREEN,    'Làm bằng kim loại nhôm, dẫn điện tốt.'),
]
anim_11 = []
yc = 3.35 + rh11[0]
for i, (name, cls, col, exp) in enumerate(ex11):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh11[i+1]
    fill_cell(t11.cell(i+1, 0), name, font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t11.cell(i+1, 1), '', bg=bg)
    fill_cell(t11.cell(i+1, 2), '', bg=bg)
    b1 = add_textbox(s11, 9.0,  yc + 0.08, 8.3, rh - 0.16, text=cls, font_size=21, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s11, 17.5, yc + 0.08, 14.8, rh - 0.16, text=exp, font_size=19, color=C_BLACK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_11.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_textbox(s11, 1.4, 13.0, 31.0, 4.6,
            text='Điểm dễ nhầm cần nhớ:\n• Ruột bút chì KHÔNG phải kim loại nhưng vẫn DẪN ĐIỆN vì làm từ than chì (graphite).\n• Gỗ KHÔ là vật cách điện, nhưng gỗ ƯỚT (thấm nước) lại có thể dẫn điện và gây nguy hiểm!',
            font_name=FONT_SANS, font_size=20, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

add_click_appear_animations(s11, anim_11)
add_slide_number(s11, 11)

# ==============================================================================
# SLIDE 12: II. LUYỆN TẬP 2 (Câu hỏi 2 SGK trang 90)
# ==============================================================================
s12 = new_blank_slide(prs)
add_banner(s12, 'II. VẬT DẪN ĐIỆN VÀ VẬT KHÔNG DẪN ĐIỆN – LUYỆN TẬP')

add_textbox(s12, 1.4, 1.6, 31.0, 0.9,
            text='Bài tập 2 (SGK trang 90): Kể tên những vật liệu cách điện trong các dụng cụ và thiết bị điện thường dùng.',
            font_name=FONT_MAIN, font_size=18.5, bold=True, color=C_NAVY)

rh12 = [1.3, 2.05, 2.05, 2.05, 2.05, 2.05, 2.05]
t12_sh = s12.shapes.add_table(7, 3, Cm(1.4), Cm(2.7), Cm(31.0), Cm(sum(rh12)))
t12 = t12_sh.table
t12.columns[0].width = Cm(8.0)
t12.columns[1].width = Cm(8.5)
t12.columns[2].width = Cm(14.5)
for i, h in enumerate(rh12):
    t12.rows[i].height = Cm(h)

for j, h in enumerate(['Dụng cụ / Thiết bị điện', 'Vật liệu cách điện', 'Vị trí & Tác dụng']):
    fill_cell(t12.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

ins_rows = [
    ('Dây dẫn điện',             'Nhựa PVC, cao su',       'Bọc bên ngoài lõi đồng/nhôm ngăn rò điện, chống giật.'),
    ('Phích cắm, ổ cắm, công tắc','Nhựa cứng, sứ cách điện','Làm thân vỏ và nắp che giúp người dùng thao tác an toàn.'),
    ('Kìm điện, tua-vít thử điện','Cao su, nhựa cách điện', 'Bọc tay cầm giúp thợ điện cầm nắm an toàn khi sửa chữa.'),
    ('Bóng đèn điện',            'Thuỷ tinh, nhựa/sứ',     'Làm vỏ bóng đèn và đui đèn ngăn tiếp xúc với phần mang điện.'),
    ('Bàn là, ấm siêu tốc',      'Nhựa chịu nhiệt',        'Làm tay cầm và vỏ ngoài vừa cách điện vừa cách nhiệt.'),
    ('Đường dây điện cao thế',   'Sứ cách điện, thuỷ tinh','Làm các bát sứ đỡ dây dẫn điện trên cột điện cao thế.'),
]
anim_12 = []
yc = 2.7 + rh12[0]
for i, (dev, mat, role) in enumerate(ins_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh12[i+1]
    fill_cell(t12.cell(i+1, 0), dev, font_size=20, bold=True, color=C_NAVY, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t12.cell(i+1, 1), '', bg=bg)
    fill_cell(t12.cell(i+1, 2), '', bg=bg)
    b1 = add_textbox(s12, 9.5,  yc + 0.08, 8.3, rh - 0.16, text=mat, font_size=20, bold=True, color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s12, 18.0, yc + 0.08, 14.3, rh - 0.16, text=role, font_size=19, color=C_BLACK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_12.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_click_appear_animations(s12, anim_12)
add_slide_number(s12, 12)

# ==============================================================================
# SLIDE 13: EM CÓ BIẾT? – PIN VON-TA (HÌNH 21.3, trang 90)
# ==============================================================================
s13 = new_blank_slide(prs)
add_banner(s13, 'EM CÓ BIẾT? – PIN VON-TA (ALESSANDRO VOLTA)')

# Left: Historical & structural explanation cards
c13_1 = add_textbox(s13, 1.2, 1.75, 17.6, 5.45,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf13 = c13_1.text_frame
p = tf13.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '1. Lịch sử phát minh (Năm 1800)', font_size=21, bold=True, color=C_NAVY)
p2 = tf13.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(6)
p2.line_spacing = 1.15
add_rich_runs(p2, '• Nhà bác học người Ý ', font_size=18.5, color=C_BLACK)
add_rich_runs(p2, 'Alessandro Volta (Von-ta)', font_size=18.5, bold=True, color=C_RED)
add_rich_runs(p2, ' chế tạo thành công pin điện đầu tiên trên thế giới (gọi là pin Von-ta).', font_size=18.5, color=C_BLACK)
p3 = tf13.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(6)
p3.line_spacing = 1.15
add_rich_runs(p3, '• Pin Von-ta tạo ra dòng điện một chiều ổn định, đặt nền móng cho nghiên cứu và ứng dụng điện học hiện đại.', font_size=18.5, color=C_BLACK)

c13_2 = add_textbox(s13, 1.2, 7.55, 17.6, 10.45,
                    bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf13b = c13_2.text_frame
p = tf13b.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '2. Cấu tạo và nguyên lí hoạt động (Hình 21.3)', font_size=21, bold=True, color=C_NAVY)

bullets13 = [
    ('• Cấu tạo: ', 'Gồm hai bản kim loại ', 'đồng (Cu) và kẽm (Zn)', ' nhúng trong bình đựng ', 'dung dịch acid loãng.'),
    ('• Cực dương (+): ', 'Do tác dụng của dung dịch acid với hai bản kim loại, ', 'bản đồng (Cu) trở thành cực dương (+).', '', ''),
    ('• Cực âm (−): ', 'Tương ứng, ', 'bản kẽm (Zn) trở thành cực âm (−).', '', ''),
    ('• Tạo dòng điện: ', 'Khi nối hai cực bằng dây dẫn tạo mạch kín, ', 'trong dây dẫn có dòng điện một chiều.', '', ''),
]
for b0, b1, b2, b3, b4 in bullets13:
    pb = tf13b.add_paragraph()
    pb.alignment = PP_ALIGN.LEFT
    pb.space_before = Pt(7)
    pb.line_spacing = 1.15
    add_rich_runs(pb, b0, font_size=18.5, bold=True, color=C_NAVY)
    add_rich_runs(pb, b1, font_size=18.5, color=C_BLACK)
    add_rich_runs(pb, b2, font_size=18.5, bold=True, color=C_RED)
    if b3:
        add_rich_runs(pb, b3, font_size=18.5, color=C_BLACK)
    if b4:
        add_rich_runs(pb, b4, font_size=18.5, bold=True, color=C_NAVY)

# Right: Crisp Voltaic cell diagram
img_vt = os.path.join(ASSETS_DIR, 'cau_tao_pin_vonta.png')
if os.path.exists(img_vt):
    s13.shapes.add_picture(img_vt, Cm(19.3), Cm(2.3), width=Cm(13.8))
add_slide_number(s13, 13)

# ==============================================================================
# SLIDE 14: EM CÓ THỂ – THỰC HÀNH CHẾ TẠO PIN CHANH (Infographic chuẩn Slide 19!)
# ==============================================================================
s14 = new_blank_slide(prs)
add_banner(s14, 'EM CÓ THỂ – THỰC HÀNH CHẾ TẠO PIN VON-TA TỪ QUẢ CHANH')

inf_pc = os.path.join(ASSETS_DIR, 'infographic_pin_chanh.jpg')
if os.path.exists(inf_pc):
    s14.shapes.add_picture(inf_pc, Cm(1.9), Cm(1.65), height=Cm(16.9))
add_slide_number(s14, 14)

# ==============================================================================
# SLIDE 15: LUYỆN TẬP CỦNG CỐ (Câu 1 & Câu 2 – Trắc nghiệm nhanh)
# ==============================================================================
def add_mcq_card(slide, top, q_num, q_text, options, ans_text):
    card = add_textbox(slide, 1.4, top, 31.0, 5.2,
                       bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                       valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tf = card.text_frame
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.LEFT
    p0.line_spacing = 1.18
    add_rich_runs(p0, f'Câu {q_num}. ', font_size=22, bold=True, color=C_RED)
    add_rich_runs(p0, q_text, font_size=22, bold=True, color=C_NAVY)

    # 2 rows x 2 options (compact font if any option is long)
    opt_fs = 18.5 if max(len(o) for o in options) > 38 else 20.5
    p1 = tf.add_paragraph()
    p1.alignment = PP_ALIGN.LEFT
    p1.space_before = Pt(8)
    add_rich_runs(p1, f'    A. {options[0]}        B. {options[1]}', font_size=opt_fs, color=C_BLACK)

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(6)
    add_rich_runs(p2, f'    C. {options[2]}        D. {options[3]}', font_size=opt_fs, color=C_BLACK)

    ans_box = add_textbox(slide, 1.4, top + 5.35, 31.0, 2.0,
                          text=ans_text, font_name=FONT_SANS, font_size=19.5, bold=True, color=C_RED,
                          align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.6,
                          rounded=True, valign=MSO_ANCHOR.MIDDLE)
    return ans_box

s15 = new_blank_slide(prs)
add_banner(s15, 'LUYỆN TẬP CỦNG CỐ – TRẮC NGHIỆM NHANH')

a15_1 = add_mcq_card(
    s15, 1.8, 1,
    'Dòng điện được định nghĩa là gì?',
    ['Dòng chuyển dời hỗn loạn của các nguyên tử.', 'Dòng chuyển dời có hướng của các hạt mang điện.',
     'Dòng chuyển động của các phân tử không khí.', 'Sự đứng yên của các hạt mang điện trên vật.'],
    '→ Đáp án đúng: B. Dòng điện là dòng chuyển dời có hướng của các hạt mang điện.'
)
a15_2 = add_mcq_card(
    s15, 9.9, 2,
    'Vật nào dưới đây là nguồn điện?',
    ['Bóng đèn pin đang sáng.', 'Quạt điện đang quay.',
     'Chiếc pin con ó (1,5 V).', 'Đoạn dây đồng dẫn điện.'],
    '→ Đáp án đúng: C. Pin (1,5 V) là nguồn điện cung cấp năng lượng điện; đèn và quạt là thiết bị tiêu thụ điện.'
)
add_click_appear_animations(s15, [a15_1.shape_id, a15_2.shape_id])
add_slide_number(s15, 15)

# ==============================================================================
# SLIDE 16: LUYỆN TẬP CỦNG CỐ (Câu 3 & Câu 4 – Vật dẫn & Vật cách điện)
# ==============================================================================
s16 = new_blank_slide(prs)
add_banner(s16, 'LUYỆN TẬP CỦNG CỐ – TRẮC NGHIỆM NHANH')

a16_1 = add_mcq_card(
    s16, 1.8, 3,
    'Nhóm vật nào sau đây gồm toàn các vật dẫn điện?',
    ['Lá đồng, đoạn dây nhôm, ruột bút chì.', 'Thanh nhựa, thanh thuỷ tinh, lá đồng.',
     'Lá nhôm, thanh gỗ khô, dây cao su.', 'Sứ cách điện, nước cất, dây nhựa.'],
    '→ Đáp án đúng: A. Đồng, nhôm là kim loại dẫn điện tốt; ruột bút chì (than chì) cũng dẫn điện.'
)
a16_2 = add_mcq_card(
    s16, 9.9, 4,
    'Vì sao phần tay cầm của kìm điện và vỏ dây điện thường được bọc bằng nhựa hoặc cao su?',
    ['Để kìm điện nhẹ hơn và đẹp hơn.', 'Để tăng cường độ dòng điện đi qua dây.',
     'Vì nhựa và cao su là vật cách điện, tránh bị điện giật.', 'Vì nhựa và cao su dẫn điện tốt hơn kim loại.'],
    '→ Đáp án đúng: C. Nhựa và cao su là vật cách điện, ngăn dòng điện truyền qua cơ thể người.'
)
add_click_appear_animations(s16, [a16_1.shape_id, a16_2.shape_id])
add_slide_number(s16, 16)

# ==============================================================================
# SLIDE 17: LUYỆN TẬP CỦNG CỐ (Câu 5 Pin Von-ta & Câu 6 Vận dụng thực tế)
# ==============================================================================
s17 = new_blank_slide(prs)
add_banner(s17, 'LUYỆN TẬP CỦNG CỐ – VẬN DỤNG THỰC TẾ')

a17_1 = add_mcq_card(
    s17, 1.8, 5,
    'Trong cấu tạo của pin Von-ta (nhúng bản đồng và bản kẽm vào dung dịch acid loãng), cực dương và cực âm lần lượt là:',
    ['Cực dương: kẽm (Zn); cực âm: đồng (Cu).', 'Cực dương: đồng (Cu); cực âm: kẽm (Zn).',
     'Cả hai bản đều là cực dương (+).', 'Dung dịch acid là cực dương (+).'],
    '→ Đáp án đúng: B. Trong pin Von-ta, bản đồng (Cu) trở thành cực dương (+) và bản kẽm (Zn) trở thành cực âm (−).'
)

# Real-world safety problem (Câu 6)
q6_card = add_textbox(s17, 1.4, 9.9, 31.0, 3.3,
                      bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                      valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfq6 = q6_card.text_frame
p = tfq6.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
p.line_spacing = 1.2
add_rich_runs(p, 'Câu 6 (Vận dụng thực tế): ', font_size=22, bold=True, color=C_RED)
add_rich_runs(p, 'Tại sao không được dùng tay ướt chạm vào công tắc, ổ cắm điện và không phơi quần áo ướt lên dây dẫn điện?', font_size=22, bold=True, color=C_NAVY)

a17_2 = add_textbox(s17, 1.4, 13.5, 31.0, 4.3,
                    text='→ Giải đáp:\n• Nước sinh hoạt thông thường có chứa các muối khoáng hòa tan nên là chất dẫn điện.\n• Nếu tay ướt hoặc quần áo ướt tiếp xúc với phần hở của công tắc, ổ cắm hay dây điện, dòng điện có thể truyền qua lớp nước vào cơ thể người gây điện giật cực kỳ nguy hiểm!',
                    font_name=FONT_SANS, font_size=19.5, bold=True, color=C_DARK_RED,
                    align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
                    rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

add_click_appear_animations(s17, [a17_1.shape_id, a17_2.shape_id])
add_slide_number(s17, 17)

# ==============================================================================
# SLIDE 18: TỔNG KẾT BÀI 21: DÒNG ĐIỆN, NGUỒN ĐIỆN (Sơ đồ tư duy – chuẩn Slide 23!)
# ==============================================================================
s18 = new_blank_slide(prs)
add_textbox(s18, 1.4, 0.5, 12.2, 2.6,
            text='Tổng kết bài 21 :\nDÒNG ĐIỆN, NGUỒN ĐIỆN',
            font_name=FONT_SANS, font_size=24, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_WHITE, border_color=C_TITLE_BLUE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)

add_textbox(s18, 14.2, 0.5, 18.4, 2.6,
            text='Em có thể: • Nhận biết các nguồn điện đơn giản (pin, acquy).\n• Làm pin Von-ta đơn giản từ nửa quả chanh, thanh đồng và thanh kẽm.\n• Lựa chọn đúng vật dẫn điện và vật cách điện an toàn.',
            font_name=FONT_MAIN, font_size=15.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=C_PINK_BG, border_color=RGBColor(0xB0, 0x4A, 0x8C),
            border_pt=1.8, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)

mm_img = os.path.join(ASSETS_DIR, 'so_do_tu_duy_bai21_dong_dien.png')
if os.path.exists(mm_img):
    s18.shapes.add_picture(mm_img, Cm(1.0), Cm(3.45), width=Cm(31.8))

add_slide_number(s18, 18)

# ===== SAVE =====
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
prs.save(OUT_PATH)
print(f'Successfully generated {OUT_PATH} with {len(prs.slides)} slides ({os.path.getsize(OUT_PATH):,} bytes)')
