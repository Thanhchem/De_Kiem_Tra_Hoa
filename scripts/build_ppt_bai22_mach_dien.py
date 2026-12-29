# -*- coding: utf-8 -*-
"""
Script tạo bài giảng PowerPoint chi tiết:
KHTN 8 (Kết nối tri thức) - Bài 22: MẠCH ĐIỆN ĐƠN GIẢN (19 slide)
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
ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai22_MachDien\assets'
SYM_DIR    = os.path.join(ASSETS_DIR, 'symbols')
COVER_DIR  = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai11_Muoi\assets\cover_from_sample'
OUT_PATH   = r'c:\Antigravity_Thanh\San_Pham\KHTN8-VATLI-22-MachDienDonGian.pptx'

# ===== COLOR PALETTE =====
C_BANNER_BG   = RGBColor(0xE2, 0xEF, 0xDA)
C_RED         = RGBColor(0xFF, 0x00, 0x00)
C_DARK_RED    = RGBColor(0xC0, 0x00, 0x00)
C_NAVY        = RGBColor(0x1F, 0x49, 0x7D)
C_TITLE_BLUE  = RGBColor(0x44, 0x72, 0xC4)
C_ACCENT_BLUE = RGBColor(0x00, 0x70, 0xC0)
C_GREEN       = RGBColor(0x2E, 0x7D, 0x32)
C_ORANGE      = RGBColor(0xD8, 0x6A, 0x00)
C_PURPLE      = RGBColor(0x7B, 0x1F, 0xA2)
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
    add_rich_runs(p, title, font_name=FONT_MAIN, font_size=26, bold=True, color=C_RED)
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

def add_mcq_card(slide, top, q_num, q_text, options, ans_text):
    card = add_textbox(slide, 1.4, top, 31.0, 5.2,
                       bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                       valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tf = card.text_frame
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.LEFT
    p0.line_spacing = 1.15
    add_rich_runs(p0, f'Câu {q_num}. ', font_size=21, bold=True, color=C_RED)
    add_rich_runs(p0, q_text, font_size=21, bold=True, color=C_NAVY)

    opt_fs = 18.5 if max(len(o) for o in options) > 36 else 20.5
    p1 = tf.add_paragraph()
    p1.alignment = PP_ALIGN.LEFT
    p1.space_before = Pt(8)
    add_rich_runs(p1, f'    A. {options[0]}        B. {options[1]}', font_size=opt_fs, color=C_BLACK)

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(6)
    add_rich_runs(p2, f'    C. {options[2]}        D. {options[3]}', font_size=opt_fs, color=C_BLACK)

    ans_box = add_textbox(slide, 1.4, top + 5.35, 31.0, 2.0,
                          text=ans_text, font_name=FONT_SANS, font_size=19, bold=True, color=C_RED,
                          align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.6,
                          rounded=True, valign=MSO_ANCHOR.MIDDLE)
    return ans_box

# ===== BUILD PRESENTATION =====
prs = Presentation()
prs.slide_width = Cm(33.867)
prs.slide_height = Cm(19.05)

# ==============================================================================
# SLIDE 1: BÌA BÀI HỌC
# ==============================================================================
s1 = new_blank_slide(prs)
bg_img = os.path.join(COVER_DIR, 'image1.png')
if os.path.exists(bg_img):
    s1.shapes.add_picture(bg_img, Cm(0), Cm(0), width=Cm(33.867), height=Cm(19.05))
for fname, lx, ty, wd in [
    ('image2.png', 5.5, 11.7, 4.5), ('image3.png', 9.5, 11.7, 2.6),
    ('image4.wmf', 22.0, 14.8, 6.8), ('image5.GIF', 23.1, 11.5, 4.8)
]:
    fp = os.path.join(COVER_DIR, fname)
    if os.path.exists(fp):
        s1.shapes.add_picture(fp, Cm(lx), Cm(ty), width=Cm(wd))

tb1 = add_textbox(s1, 3.5, 4.3, 26.8, 6.2, align=PP_ALIGN.CENTER)
tf = tb1.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_rich_runs(p0, 'KHOA HỌC TỰ NHIÊN 8 – PHÂN MÔN VẬT LÍ', font_name=FONT_SANS, font_size=22, bold=True, color=C_RED)
p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(16)
add_rich_runs(p1, 'BÀI 22:', font_name=FONT_MAIN, font_size=46, bold=True, color=C_TITLE_BLUE)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.CENTER
p2.space_before = Pt(6)
add_rich_runs(p2, 'MẠCH ĐIỆN ĐƠN GIẢN', font_name=FONT_MAIN, font_size=50, bold=True, color=C_TITLE_BLUE)

# ==============================================================================
# SLIDE 2: MỤC TIÊU & TIẾN TRÌNH BÀI HỌC
# ==============================================================================
s2 = new_blank_slide(prs)
add_banner(s2, 'MỤC TIÊU VÀ NỘI DUNG BÀI HỌC')

add_textbox(s2, 1.5, 1.65, 18.0, 0.85, text='1. Mục tiêu cần đạt (SGK trang 91)',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

mt_box = add_textbox(s2, 1.5, 2.6, 30.8, 5.8,
                     bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf2 = mt_box.text_frame
goals = [
    ('• Vẽ được sơ đồ mạch điện ', 'với các kí hiệu mô tả: điện trở, biến trở, chuông điện, ampe kế, vôn kế, điốt và điốt phát quang.'),
    ('• Mắc được mạch điện đơn giản ', 'với: pin, công tắc, dây nối, bóng đèn và xác định chiều dòng điện quy ước.'),
    ('• Mô tả được sơ lược công dụng ', 'của cầu chì, rơle, cầu dao tự động, chuông điện trong mạch điện.'),
]
for idx, (g1, g2) in enumerate(goals):
    p = tf2.paragraphs[0] if idx == 0 else tf2.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    p.space_before = Pt(10 if idx > 0 else 0)
    p.line_spacing = 1.18
    add_rich_runs(p, g1, font_size=21, bold=True, color=C_RED)
    add_rich_runs(p, g2, font_size=21, color=C_BLACK)

add_textbox(s2, 1.5, 8.85, 18.0, 0.85, text='2. Tiến trình các hoạt động học tập',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

steps = [
    ('HOẠT ĐỘNG 1', 'I. Mạch điện &\nBộ phận', 'Hình 22.1 & 11 kí hiệu chuẩn Bảng 22.1', C_ORANGE, C_YELLOW_BG),
    ('HOẠT ĐỘNG 2', 'Thực hành &\nChiều dòng điện', 'Vẽ sơ đồ Hình 22.1–22.3 & mắc mạch kín', C_TITLE_BLUE, C_CALLOUT_BG),
    ('HOẠT ĐỘNG 3', 'II. Thiết bị\nbảo vệ mạch', 'Cầu chì, cầu dao tự động, rơle, chuông điện', C_GREEN, C_GREEN_BG),
    ('HOẠT ĐỘNG 4', 'Vận dụng &\nTổng kết', 'Sơ đồ đèn pin, trắc nghiệm & sơ đồ tư duy', C_PURPLE, C_PINK_BG),
]
for idx, (tag, title, desc, bc, fc) in enumerate(steps):
    x = 1.5 + idx * 7.85
    add_textbox(s2, x + 0.6, 9.95, 6.1, 1.0, text=tag, font_name=FONT_SANS, font_size=18,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=bc, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    card = add_textbox(s2, x, 11.15, 7.3, 6.5, bg=fc, border_color=bc, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, title, font_name=FONT_SANS, font_size=22, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(12)
    add_rich_runs(p2, desc, font_name=FONT_MAIN, font_size=18.5, color=C_DARK_GRAY)
add_slide_number(s2, 2)

# ==============================================================================
# SLIDE 3: KHỞI ĐỘNG & I. MẠCH ĐIỆN VÀ CÁC BỘ PHẬN (Hình 22.1)
# ==============================================================================
s3 = new_blank_slide(prs)
add_banner(s3, 'I. MẠCH ĐIỆN VÀ CÁC BỘ PHẬN CỦA MẠCH ĐIỆN')

# Left top: Khởi động question
add_textbox(s3, 1.2, 1.8, 16.5, 3.0,
            text='Khởi động: Có một pin, một bóng đèn pin, một công tắc và các đoạn dây nối. Làm cách nào để bóng đèn pin phát sáng?',
            font_name=FONT_MAIN, font_size=20.5, bold=True, italic=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

# Left bottom: Core theory box (animated on click)
c3 = add_textbox(s3, 1.2, 5.2, 16.5, 12.6,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf3 = c3.text_frame
items3 = [
    ('• Để bóng đèn phát sáng: ', 'Nối pin, bóng đèn, công tắc và dây nối lại với nhau thành một ', 'mạch kín (Hình 22.1)', ' và đóng công tắc — gọi là ', 'mạch điện.'),
    ('• Các bộ phận của mạch điện: ', 'Bất cứ mạch điện nào cũng gồm: ', 'nguồn điện, dây nối và các thiết bị tiêu thụ năng lượng điện', ' (bóng đèn, động cơ điện, bếp điện, quạt điện, ti vi,...).', ''),
    ('• Sơ đồ mạch điện: ', 'Để mô tả đơn giản và lắp mạch điện đúng yêu cầu, người ta dùng ', 'các kí hiệu (Bảng 22.1)', ' để vẽ sơ đồ mạch điện.', ''),
]
for idx, (a, b, c, d_t, e) in enumerate(items3):
    p = tf3.paragraphs[0] if idx == 0 else tf3.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    p.space_before = Pt(12 if idx > 0 else 0)
    p.line_spacing = 1.18
    add_rich_runs(p, a, font_size=19.5, bold=True, color=C_NAVY)
    add_rich_runs(p, b, font_size=19.5, color=C_BLACK)
    add_rich_runs(p, c, font_size=19.5, bold=True, color=C_RED)
    if d_t: add_rich_runs(p, d_t, font_size=19.5, color=C_BLACK)
    if e:   add_rich_runs(p, e, font_size=19.5, bold=True, color=C_RED)

# Right: Crisp Hình 22.1 diagram
img_22_1 = os.path.join(ASSETS_DIR, 'hinh_22_1_mach_dien.png')
if os.path.exists(img_22_1):
    s3.shapes.add_picture(img_22_1, Cm(18.2), Cm(3.5), width=Cm(14.8))

add_click_appear_animations(s3, [c3.shape_id])
add_slide_number(s3, 3)

# ==============================================================================
# SLIDE 4: BẢNG 22.1 – KÍ HIỆU CÁC BỘ PHẬN MẠCH ĐIỆN (Phần 1: STT 1–6)
# ==============================================================================
s4 = new_blank_slide(prs)
add_banner(s4, 'I. KÍ HIỆU CÁC BỘ PHẬN CỦA MẠCH ĐIỆN (BẢNG 22.1)')

add_textbox(s4, 1.4, 1.55, 31.0, 0.85,
            text='Bảng 22.1 (Phần 1): Kí hiệu của các bộ phận cơ bản (1 → 6)',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

rh4 = [1.2, 2.35, 2.35, 2.35, 2.35, 2.35, 2.35]
t4_sh = s4.shapes.add_table(7, 4, Cm(1.4), Cm(2.5), Cm(31.0), Cm(sum(rh4)))
t4 = t4_sh.table
t4.columns[0].width = Cm(2.2)
t4.columns[1].width = Cm(7.6)
t4.columns[2].width = Cm(11.6)
t4.columns[3].width = Cm(9.6)
for i, h in enumerate(rh4):
    t4.rows[i].height = Cm(h)

for j, h in enumerate(['STT', 'Thiết bị điện', 'Công dụng / Ghi chú', 'Kí hiệu chuẩn']):
    fill_cell(t4.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

sym_rows_1 = [
    ('1', 'Nguồn điện (pin, acquy,...)', 'Cung cấp năng lượng điện; nét dài cực (+), nét ngắn dày cực (−).', 'sym_01_nguon.png', 2.0),
    ('2', 'Bóng đèn',                    'Thiết bị tiêu thụ điện, chuyển điện năng thành quang năng.',       'sym_02_den.png',   2.0),
    ('3', 'Dây nối',                     'Nối các bộ phận trong mạch điện thành vòng kín.',                   'sym_03_daynoi.png',2.0),
    ('4', 'Công tắc',                    'Đóng (mạch kín) hoặc mở (ngắt mạch điện) theo ý muốn.',             'sym_04_congtac.png',2.05),
    ('5', 'Điện trở',                    'Cản trở dòng điện, điều chỉnh cường độ dòng điện trong mạch.',      'sym_05_dientro.png',2.0),
    ('6', 'Chuông điện',                 'Phát ra âm thanh cảnh báo khi có dòng điện chạy qua.',              'sym_06_chuong.png', 2.0),
]

yc = 2.5 + rh4[0]
for i, (stt, name, desc, sfile, sh_cm) in enumerate(sym_rows_1):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh4[i+1]
    fill_cell(t4.cell(i+1, 0), stt, font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t4.cell(i+1, 1), name, font_size=20, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t4.cell(i+1, 2), desc, font_size=18.5, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t4.cell(i+1, 3), '', bg=C_WHITE, border_hex='CBD5E1')
    sp = os.path.join(SYM_DIR, sfile)
    if os.path.exists(sp):
        pic = s4.shapes.add_picture(sp, Cm(23.5), Cm(yc + (rh - sh_cm)/2), height=Cm(sh_cm))
        # Center horizontally in col 3 (x from 22.8 to 32.4 -> center 27.6)
        pic.left = int(Cm(27.6) - pic.width / 2)
    yc += rh
add_slide_number(s4, 4)

# ==============================================================================
# SLIDE 5: BẢNG 22.1 – KÍ HIỆU CÁC BỘ PHẬN MẠCH ĐIỆN (Phần 2: STT 7–11)
# ==============================================================================
s5 = new_blank_slide(prs)
add_banner(s5, 'I. KÍ HIỆU CÁC BỘ PHẬN CỦA MẠCH ĐIỆN (BẢNG 22.1)')

add_textbox(s5, 1.4, 1.55, 31.0, 0.85,
            text='Bảng 22.1 (Phần 2): Kí hiệu linh kiện điện tử và dụng cụ đo điện (7 → 11)',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

rh5 = [1.2, 2.4, 2.4, 2.4, 2.4, 2.4]
t5_sh = s5.shapes.add_table(6, 4, Cm(1.4), Cm(2.5), Cm(31.0), Cm(sum(rh5)))
t5 = t5_sh.table
t5.columns[0].width = Cm(2.2)
t5.columns[1].width = Cm(7.6)
t5.columns[2].width = Cm(11.6)
t5.columns[3].width = Cm(9.6)
for i, h in enumerate(rh5):
    t5.rows[i].height = Cm(h)

for j, h in enumerate(['STT', 'Thiết bị điện', 'Công dụng / Đặc điểm nhận biết', 'Kí hiệu chuẩn']):
    fill_cell(t5.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

sym_rows_2 = [
    ('7',  'Điốt',                  'Chỉ cho dòng điện đi qua theo một chiều nhất định (chiều mũi tên).', 'sym_07_diot.png',    2.05),
    ('8',  'Điốt phát quang (LED)', 'Cho dòng điện qua theo một chiều và phát sáng (có 2 mũi tên tia sáng).','sym_08_led.png',   2.05),
    ('9',  'Biến trở',              'Điện trở có thể thay đổi trị số để điều chỉnh dòng điện (mũi tên chéo).','sym_09_bientro.png',2.05),
    ('10', 'Ampe kế',               'Dụng cụ đo cường độ dòng điện (chữ A trong vòng tròn, có cực + và −).', 'sym_10_ampeke.png', 2.05),
    ('11', 'Vôn kế',                'Dụng cụ đo hiệu điện thế (chữ V trong vòng tròn, có cực + và −).',      'sym_11_vonke.png',  2.05),
]

yc = 2.5 + rh5[0]
for i, (stt, name, desc, sfile, sh_cm) in enumerate(sym_rows_2):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh5[i+1]
    fill_cell(t5.cell(i+1, 0), stt, font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t5.cell(i+1, 1), name, font_size=20, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t5.cell(i+1, 2), desc, font_size=18.5, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t5.cell(i+1, 3), '', bg=C_WHITE, border_hex='CBD5E1')
    sp = os.path.join(SYM_DIR, sfile)
    if os.path.exists(sp):
        pic = s5.shapes.add_picture(sp, Cm(23.5), Cm(yc + (rh - sh_cm)/2), height=Cm(sh_cm))
        pic.left = int(Cm(27.6) - pic.width / 2)
    yc += rh

add_textbox(s5, 1.4, 16.0, 31.0, 2.0,
            text='Mẹo nhớ nhanh: LED = Điốt + 2 mũi tên ánh sáng  •  Biến trở = Điện trở + mũi tên xuyên chéo  •  Ampe kế (A) đo dòng điện, Vôn kế (V) đo hiệu điện thế.',
            font_name=FONT_SANS, font_size=18.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.6,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s5, 5)

# ==============================================================================
# SLIDE 6: THỰC HÀNH 1 & 2 (Trang 92 – Vẽ sơ đồ Hình 22.1 & Gọi tên Hình 22.2)
# ==============================================================================
s6 = new_blank_slide(prs)
add_banner(s6, 'I. THỰC HÀNH VẼ VÀ ĐỌC SƠ ĐỒ MẠCH ĐIỆN (TRANG 92)')

# Left column: Bài 1 (Vẽ sơ đồ Hình 22.1)
add_textbox(s6, 1.1, 1.6, 15.2, 1.75,
            text='Bài 1: Vẽ sơ đồ của mạch điện đơn giản trong Hình 22.1 (gồm 1 pin, 1 công tắc đóng, 1 bóng đèn, dây nối).',
            font_name=FONT_MAIN, font_size=17, bold=True, color=C_NAVY,
            bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.6, rounded=True, valign=MSO_ANCHOR.MIDDLE)

# Animated schematic answer for Bài 1
ans6_bg = add_textbox(s6, 1.1, 3.55, 15.2, 14.35,
                      bg=C_WHITE, border_color=C_GREEN, border_pt=2.0, rounded=True)
add_textbox(s6, 1.5, 3.7, 14.4, 0.85, text='Đáp án sơ đồ mạch điện Hình 22.1:',
            font_name=FONT_SANS, font_size=19.5, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)

sd1 = os.path.join(ASSETS_DIR, 'so_do_hinh_22_1_dapan.png')
pic6_1 = s6.shapes.add_picture(sd1, Cm(1.95), Cm(4.65), width=Cm(13.5))

note6_1 = add_textbox(s6, 1.5, 13.65, 14.4, 3.9,
                      text='Lưu ý khi vẽ sơ đồ mạch điện:\n• Dùng thước kẻ vẽ dây nối thành hình chữ nhật vuông góc gọn gàng.\n• Vẽ đúng kí hiệu cực dương (+) nét dài, cực âm (−) nét ngắn dày.',
                      font_name=FONT_SANS, font_size=16, color=C_DARK_GRAY,
                      align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.4,
                      rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.15)

# Right column: Bài 2 (Gọi tên thiết bị Hình 22.2)
add_textbox(s6, 17.2, 1.6, 15.6, 1.75,
            text='Bài 2: Gọi tên các thiết bị được đánh số từ (1) đến (4) ở sơ đồ mạch điện Hình 22.2:',
            font_name=FONT_MAIN, font_size=17, bold=True, color=C_NAVY,
            bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.6, rounded=True, valign=MSO_ANCHOR.MIDDLE)

img_22_2 = os.path.join(ASSETS_DIR, 'hinh_22_2_so_do.png')
if os.path.exists(img_22_2):
    s6.shapes.add_picture(img_22_2, Cm(18.9), Cm(3.55), width=Cm(12.2))

# Answer table for (1) -> (4)
rh6 = [1.0, 1.32, 1.32, 1.32, 1.32]
t6_sh = s6.shapes.add_table(5, 2, Cm(17.2), Cm(11.45), Cm(15.6), Cm(sum(rh6)))
t6 = t6_sh.table
t6.columns[0].width = Cm(3.6)
t6.columns[1].width = Cm(12.0)
for i, h in enumerate(rh6):
    t6.rows[i].height = Cm(h)

fill_cell(t6.cell(0, 0), 'Số thứ tự', font_size=18.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t6.cell(0, 1), 'Tên thiết bị điện', font_size=18.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

ans_22_2 = [
    ('(1)', 'Nguồn điện (pin / acquy)'),
    ('(2)', 'Công tắc mở'),
    ('(3)', 'Bóng đèn'),
    ('(4)', 'Điện trở'),
]
anim_6 = [pic6_1.shape_id]
yc = 11.45 + rh6[0]
for i, (num, nm) in enumerate(ans_22_2):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh6[i+1]
    fill_cell(t6.cell(i+1, 0), num, font_size=19, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t6.cell(i+1, 1), '', bg=bg)
    b = add_textbox(s6, 20.9, yc + 0.05, 11.8, rh - 0.1, text=nm, font_size=19.5, bold=True,
                    color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    anim_6.append(b.shape_id)
    yc += rh

add_click_appear_animations(s6, anim_6)
add_slide_number(s6, 6)

# ==============================================================================
# SLIDE 7: THỰC HÀNH 3 (Trang 92 – Mắc mạch điện & Tìm nguyên nhân đèn không sáng)
# ==============================================================================
s7 = new_blank_slide(prs)
add_banner(s7, 'I. THỰC HÀNH MẮC MẠCH ĐIỆN ĐƠN GIẢN (CÂU 3 – TRANG 92)')

add_textbox(s7, 1.4, 1.55, 31.0, 1.55,
            text='Bài 3: Mắc mạch điện gồm pin, bóng đèn, công tắc, dây nối. Tiến hành kiểm tra và đóng công tắc để đảm bảo mạch kín và đèn sáng. Nếu đèn không sáng, hãy tìm nguyên nhân!',
            font_name=FONT_MAIN, font_size=17.5, bold=True, color=C_NAVY,
            bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.6, rounded=True, valign=MSO_ANCHOR.MIDDLE)

# 4 steps to wire circuit safely
add_textbox(s7, 1.4, 3.15, 31.0, 0.7, text='Quy trình 4 bước mắc mạch điện đơn giản:',
            font_name=FONT_MAIN, font_size=19, bold=True, color=C_NAVY)

wire_steps = [
    ('B1. Kiểm tra dụng cụ', 'Kiểm tra pin còn điện, dây tóc đèn không đứt, dây nối tốt.'),
    ('B2. Ngắt công tắc',    'Luôn để công tắc ở trạng thái MỞ trước khi nối dây.'),
    ('B3. Nối mạch theo sơ đồ','Nối nối tiếp: Cực (+) pin → Công tắc → Bóng đèn → Cực (−) pin.'),
    ('B4. Đóng công tắc',    'Kiểm tra lại các chốt nối rồi đóng công tắc, quan sát đèn sáng.'),
]
for idx, (st, sd) in enumerate(wire_steps):
    x = 1.4 + idx * 7.85
    box = add_textbox(s7, x, 4.08, 7.45, 3.25, bg=C_GREEN_BG, border_color=C_GREEN, border_pt=1.6,
                      rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfw = box.text_frame
    p = tfw.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, st, font_name=FONT_SANS, font_size=16.5, bold=True, color=C_GREEN)
    p2 = tfw.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(5)
    p2.line_spacing = 1.12
    add_rich_runs(p2, sd, font_name=FONT_MAIN, font_size=16, color=C_BLACK)

# Troubleshooting table: Why bulb doesn't light up
add_textbox(s7, 1.4, 7.5, 31.0, 0.8, text='Nếu đóng công tắc mà đèn KHÔNG sáng — Các nguyên nhân & cách khắc phục:',
            font_name=FONT_MAIN, font_size=21, bold=True, color=C_DARK_RED)

rh7 = [1.2, 2.0, 2.0, 2.0, 2.0]
t7_sh = s7.shapes.add_table(5, 3, Cm(1.4), Cm(8.35), Cm(31.0), Cm(sum(rh7)))
t7 = t7_sh.table
t7.columns[0].width = Cm(2.0)
t7.columns[1].width = Cm(14.5)
t7.columns[2].width = Cm(14.5)
for i, h in enumerate(rh7):
    t7.rows[i].height = Cm(h)

for j, h in enumerate(['TT', 'Nguyên nhân có thể gặp', 'Cách kiểm tra và khắc phục']):
    fill_cell(t7.cell(0, j), h, font_size=19.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

trouble = [
    ('1', 'Dây tóc bóng đèn bị đứt hoặc vặn bóng vào đui bị lỏng.',       'Thay bóng đèn mới hoặc vặn chặt lại bóng đèn vào đui.'),
    ('2', 'Pin đã hết điện hoặc lắp sai cực (nếu dùng bộ 2 pin).',        'Thay pin mới; lắp đúng cực dương (+) nối với cực âm (−).'),
    ('3', 'Các đầu dây nối lỏng, tiếp xúc kém hoặc dây bị đứt ngầm.',     'Vặn chặt các chốt nối, kẹp chắc kẹp nối hoặc thay dây nối khác.'),
    ('4', 'Công tắc bị hỏng, lá đồng tiếp xúc chưa chạm khít.',           'Kiểm tra chốt công tắc, chỉnh lá đồng tiếp xúc hoặc thay công tắc.'),
]
anim_7 = []
yc = 8.35 + rh7[0]
for i, (tt, cause, fix) in enumerate(trouble):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh7[i+1]
    fill_cell(t7.cell(i+1, 0), tt, font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t7.cell(i+1, 1), '', bg=bg)
    fill_cell(t7.cell(i+1, 2), '', bg=bg)
    b1 = add_textbox(s7, 3.5,  yc + 0.06, 14.3, rh - 0.12, text=cause, font_size=18.5, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s7, 18.0, yc + 0.06, 14.3, rh - 0.12, text=fix,   font_size=18.5, color=C_BLACK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_7.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_click_appear_animations(s7, anim_7)
add_slide_number(s7, 7)

# ==============================================================================
# SLIDE 8: I. QUY ƯỚC CHIỀU DÒNG ĐIỆN MỘT CHIỀU (Trang 93)
# ==============================================================================
s8 = new_blank_slide(prs)
add_banner(s8, 'I. QUY ƯỚC CHIỀU DÒNG ĐIỆN TRONG MẠCH ĐIỆN')

b8 = add_textbox(s8, 1.4, 1.8, 31.0, 5.4,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf8 = b8.text_frame
p80 = tf8.paragraphs[0]
p80.alignment = PP_ALIGN.LEFT
p80.line_spacing = 1.2
add_rich_runs(p80, '• Dòng điện một chiều: ', font_size=22, bold=True, color=C_NAVY)
add_rich_runs(p80, 'Dòng điện cung cấp bởi pin hoặc acquy có chiều không đổi gọi là ', font_size=22, color=C_BLACK)
add_rich_runs(p80, 'dòng điện một chiều.', font_size=22, bold=True, color=C_RED)

p81 = tf8.add_paragraph()
p81.alignment = PP_ALIGN.LEFT
p81.space_before = Pt(12)
p81.line_spacing = 1.22
add_rich_runs(p81, '• Quy ước chiều dòng điện: ', font_size=22, bold=True, color=C_NAVY)
add_rich_runs(p81, 'Chiều dòng điện trong mạch điện là chiều từ cực dương (+) của nguồn điện qua dây nối và các dụng cụ tiêu thụ điện tới cực âm (−) của nguồn điện.', font_size=22, bold=True, color=C_RED)

# Crisp diagram showing red arrows
img_qu = os.path.join(ASSETS_DIR, 'quy_uoc_chieu_dong_dien.png')
if os.path.exists(img_qu):
    s8.shapes.add_picture(img_qu, Cm(8.7), Cm(7.4), width=Cm(16.5))

add_textbox(s8, 2.2, 16.1, 29.4, 1.8,
            text='Ghi nhớ ngắn gọn:   Cực DƯƠNG (+)   →   Dây nối & Thiết bị tiêu thụ   →   Cực ÂM (−)',
            font_name=FONT_SANS, font_size=19.5, bold=True, color=C_RED,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s8, 8)

# ==============================================================================
# SLIDE 9: LUYỆN TẬP CÂU 4 – VẼ CHIỀU DÒNG ĐIỆN HÌNH 22.3 (Trang 93)
# ==============================================================================
s9 = new_blank_slide(prs)
add_banner(s9, 'I. LUYỆN TẬP – XÁC ĐỊNH CHIỀU DÒNG ĐIỆN (HÌNH 22.3)')

add_textbox(s9, 1.4, 1.6, 31.0, 0.9,
            text='Bài 4 (SGK trang 93): Vẽ mũi tên chỉ chiều dòng điện trong các sơ đồ mạch điện kín ở Hình 22.3:',
            font_name=FONT_MAIN, font_size=21, bold=True, color=C_NAVY)

# Top: Question diagrams (without arrows)
add_textbox(s9, 1.4, 2.55, 10.0, 0.75, text='Đề bài (Hình 22.3):', font_name=FONT_SANS, font_size=19, bold=True, color=C_NAVY)
img_de = os.path.join(ASSETS_DIR, 'hinh_22_3_de.png')
if os.path.exists(img_de):
    s9.shapes.add_picture(img_de, Cm(2.4), Cm(3.35), width=Cm(29.0))

# Bottom: Animated Answer diagrams (with bold red arrows!)
ans_lbl9 = add_textbox(s9, 1.4, 10.1, 31.0, 0.75,
                       text='Đáp án (Chiều dòng điện đi ra từ cực dương (+) và đi về cực âm (−)):',
                       font_name=FONT_SANS, font_size=19.5, bold=True, color=C_RED)
img_da = os.path.join(ASSETS_DIR, 'hinh_22_3_dapan.png')
pic_da9 = s9.shapes.add_picture(img_da, Cm(2.4), Cm(10.9), width=Cm(29.0))

add_click_appear_animations(s9, [ans_lbl9.shape_id, pic_da9.shape_id])
add_slide_number(s9, 9)

# ==============================================================================
# SLIDE 10: II. CÔNG DỤNG CẦU CHÌ, CẦU DAO TỰ ĐỘNG, RƠLE, CHUÔNG ĐIỆN (Infographic)
# ==============================================================================
s10 = new_blank_slide(prs)
add_banner(s10, 'II. CÔNG DỤNG CỦA CẦU CHÌ, CẦU DAO TỰ ĐỘNG, RƠLE, CHUÔNG ĐIỆN')

inf_bv = os.path.join(ASSETS_DIR, 'infographic_thiet_bi_bao_ve.png')
if os.path.exists(inf_bv):
    s10.shapes.add_picture(inf_bv, Cm(1.9), Cm(1.65), height=Cm(16.9))
add_slide_number(s10, 10)

# ==============================================================================
# SLIDE 11: II. CHI TIẾT CẦU CHÌ (HÌNH 22.4) & CẦU DAO TỰ ĐỘNG (HÌNH 22.5)
# ==============================================================================
s11 = new_blank_slide(prs)
add_banner(s11, 'II. CÔNG DỤNG CỦA CẦU CHÌ, CẦU DAO TỰ ĐỘNG, RƠLE, CHUÔNG ĐIỆN')

c11_1 = add_textbox(s11, 1.4, 1.75, 31.0, 8.15,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c11_1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '1. Cầu chì (Hình 22.4)', font_size=22, bold=True, color=C_RED)
for b1, b2, col2 in [
    ('• Cấu tạo: ', 'Là một đoạn dây chì nóng chảy ở nhiệt độ thấp so với các kim loại khác (mắc nối tiếp trong mạch).', C_BLACK),
    ('• Công dụng: ', 'Bảo vệ các thiết bị điện khác trong mạch điện không bị hỏng khi dòng điện đột ngột tăng quá mức.', C_NAVY),
    ('• Cơ chế hoạt động: ', 'Khi dòng điện tăng quá mức → dây chì nóng chảy (bị đứt) → mạch điện bị ngắt an toàn.', C_DARK_RED),
    ('• Lưu ý: ', 'Sau khi dây chì bị đứt, cần tìm sửa sự cố và thay dây chì / ống cầu chì mới đúng thông số.', C_BLACK),
]:
    pb = tf.add_paragraph()
    pb.alignment = PP_ALIGN.LEFT
    pb.space_before = Pt(5)
    pb.line_spacing = 1.13
    add_rich_runs(pb, b1, font_size=18, bold=True, color=C_NAVY)
    add_rich_runs(pb, b2, font_size=18, bold=(col2 != C_BLACK), color=col2)

c11_2 = add_textbox(s11, 1.4, 10.2, 31.0, 7.65,
                    bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c11_2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '2. Cầu dao tự động – Aptomat (Hình 22.5)', font_size=22, bold=True, color=C_GREEN)
for b1, b2, col2 in [
    ('• Công dụng: ', 'Được mắc trong mạch điện có tác dụng tự động ngắt mạch như cầu chì để bảo vệ thiết bị điện.', C_BLACK),
    ('• Cơ chế hoạt động: ', 'Khi dòng điện trong mạch đột ngột tăng quá mức → cầu dao tự động nhảy (ngắt mạch điện).', C_DARK_RED),
    ('• Ưu điểm nổi bật: ', 'Sau khi kiểm tra, sửa chữa xong sự cố chỉ cần gạt đóng lại cầu dao để mạch điện hoạt động trở lại (tái sử dụng nhiều lần, không cần thay thế như cầu chì).', C_NAVY),
]:
    pb = tf.add_paragraph()
    pb.alignment = PP_ALIGN.LEFT
    pb.space_before = Pt(7)
    pb.line_spacing = 1.15
    add_rich_runs(pb, b1, font_size=18.5, bold=True, color=C_NAVY)
    add_rich_runs(pb, b2, font_size=18.5, bold=(col2 != C_BLACK), color=col2)
add_slide_number(s11, 11)

# ==============================================================================
# SLIDE 12: II. CHI TIẾT RƠLE (HÌNH 22.6) & CHUÔNG ĐIỆN (HÌNH 22.7)
# ==============================================================================
s12 = new_blank_slide(prs)
add_banner(s12, 'II. CÔNG DỤNG CỦA CẦU CHÌ, CẦU DAO TỰ ĐỘNG, RƠLE, CHUÔNG ĐIỆN')

c12_1 = add_textbox(s12, 1.4, 1.9, 31.0, 7.8,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c12_1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '3. Rơle (Hình 22.6)', font_size=25, bold=True, color=C_RED)
for b1, b2, col2 in [
    ('• Công dụng: ', 'Dụng cụ mắc trong mạch điện có tác dụng điều khiển đóng, ngắt mạch điện tự động.', C_NAVY),
    ('• Điểm khác biệt: ', 'Khác công tắc thường cần con người tác động trực tiếp, rơle hoạt động tự động trong các mạch điều khiển.', C_BLACK),
    ('• Ứng dụng thực tế: ', 'Chuyên dùng đóng, ngắt những dòng điện lớn mà hệ thống mạch điều khiển không thể trực tiếp can thiệp (ví dụ: rơle nhiệt ở bàn là, nồi cơm điện, bình nóng lạnh; rơle phao máy bơm nước; hệ thống điện công nghiệp).', C_DARK_RED),
]:
    pb = tf.add_paragraph()
    pb.alignment = PP_ALIGN.LEFT
    pb.space_before = Pt(8)
    pb.line_spacing = 1.18
    add_rich_runs(pb, b1, font_size=20, bold=True, color=C_NAVY)
    add_rich_runs(pb, b2, font_size=20, bold=(col2 != C_BLACK), color=col2)

c12_2 = add_textbox(s12, 1.4, 10.2, 31.0, 7.6,
                    bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c12_2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '4. Chuông điện (Hình 22.7)', font_size=25, bold=True, color=C_ORANGE)
for b1, b2, col2 in [
    ('• Nguyên lí: ', 'Là thiết bị điện ứng dụng hoạt động của nam châm điện.', C_NAVY),
    ('• Công dụng: ', 'Phát ra tín hiệu bằng âm thanh khi có dòng điện chạy qua.', C_RED),
    ('• Ứng dụng thực tế: ', 'Làm chuông cửa gia đình, chuông báo giờ ra chơi ở trường học, chuông báo cháy / báo trộm, còi cảnh báo sự cố trong nhà máy.', C_BLACK),
]:
    pb = tf.add_paragraph()
    pb.alignment = PP_ALIGN.LEFT
    pb.space_before = Pt(10)
    pb.line_spacing = 1.18
    add_rich_runs(pb, b1, font_size=20, bold=True, color=C_NAVY)
    add_rich_runs(pb, b2, font_size=20, bold=(col2 != C_BLACK), color=col2)
add_slide_number(s12, 12)

# ==============================================================================
# SLIDE 13: THẢO LUẬN CÂU 1 (Trang 94 – Mạng điện gia đình)
# ==============================================================================
s13 = new_blank_slide(prs)
add_banner(s13, 'II. THẢO LUẬN – THIẾT BỊ TRONG MẠNG ĐIỆN GIA ĐÌNH')

add_textbox(s13, 1.4, 1.55, 31.0, 1.65,
            text='Thảo luận 1 (SGK trang 94): Trong mạng điện của gia đình có sử dụng những thiết bị nào sau đây: cầu chì, cầu dao tự động, rơle, chuông điện? Hãy nêu công dụng của chúng.',
            font_name=FONT_MAIN, font_size=17.5, bold=True, color=C_NAVY,
            bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.6, rounded=True, valign=MSO_ANCHOR.MIDDLE)

rh13 = [1.2, 3.05, 3.05, 3.05, 3.05]
t13_sh = s13.shapes.add_table(5, 3, Cm(1.4), Cm(3.4), Cm(31.0), Cm(sum(rh13)))
t13 = t13_sh.table
t13.columns[0].width = Cm(6.2)
t13.columns[1].width = Cm(10.0)
t13.columns[2].width = Cm(14.8)
for i, h in enumerate(rh13):
    t13.rows[i].height = Cm(h)

for j, h in enumerate(['Thiết bị điện', 'Vị trí sử dụng trong gia đình', 'Công dụng cụ thể']):
    fill_cell(t13.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

home_devs = [
    ('Cầu dao tự động\n(Aptomat)', 'Lắp ở bảng điện tổng, từng tầng, bình nóng lạnh, điều hoà.', 'Tự động ngắt điện khi quá tải hoặc chập mạch để chống cháy nổ, bảo vệ thiết bị.'),
    ('Cầu chì', 'Lắp trong ổ cắm điện, bảng điện cũ hoặc bên trong tivi, bếp từ, lò vi sóng.', 'Tự nóng chảy ngắt mạch khi dòng điện tăng đột ngột, bảo vệ mạch điện tử.'),
    ('Rơle', 'Lắp bên trong nồi cơm điện, bàn là, tủ lạnh, bình nóng lạnh, máy bơm nước.', 'Tự động đóng, ngắt mạch theo nhiệt độ hoặc mực nước (ví dụ: cơm chín tự bật nút giữ ấm).'),
    ('Chuông điện', 'Lắp trước cổng nhà, cửa ra vào hoặc hệ thống báo cháy.', 'Phát tín hiệu âm thanh báo có khách đến hoặc cảnh báo sự cố khẩn cấp.'),
]
anim_13 = []
yc = 3.4 + rh13[0]
for i, (nm, loc, use) in enumerate(home_devs):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh13[i+1]
    fill_cell(t13.cell(i+1, 0), nm, font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t13.cell(i+1, 1), '', bg=bg)
    fill_cell(t13.cell(i+1, 2), '', bg=bg)
    b1 = add_textbox(s13, 7.7,  yc + 0.08, 9.8,  rh - 0.16, text=loc, font_size=18.5, color=C_BLACK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s13, 17.7, yc + 0.08, 14.6, rh - 0.16, text=use, font_size=18.5, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_13.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_click_appear_animations(s13, anim_13)
add_slide_number(s13, 13)

# ==============================================================================
# SLIDE 14: THẢO LUẬN CÂU 2 (Trang 94 – So sánh Cầu chì, Cầu dao tự động, Rơle)
# ==============================================================================
s14 = new_blank_slide(prs)
add_banner(s14, 'II. THẢO LUẬN – SO SÁNH CẦU CHÌ, CẦU DAO TỰ ĐỘNG VÀ RƠLE')

add_textbox(s14, 1.4, 1.6, 31.0, 0.9,
            text='Thảo luận 2 (SGK trang 94): Nêu sự giống nhau và khác nhau giữa cầu chì, cầu dao tự động và rơle.',
            font_name=FONT_MAIN, font_size=18.5, bold=True, color=C_NAVY)

# Box: Giống nhau
same_box = add_textbox(s14, 1.4, 2.6, 31.0, 2.4,
                       text='• Giống nhau: Cả ba thiết bị đều được mắc trong mạch điện để đóng/ngắt mạch, góp phần bảo vệ an toàn cho mạch điện và các thiết bị tiêu thụ điện.',
                       font_name=FONT_MAIN, font_size=20, bold=True, color=C_GREEN,
                       align=PP_ALIGN.LEFT, bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE)

# Table: Khác nhau
add_textbox(s14, 1.4, 5.25, 31.0, 0.8, text='• Khác nhau:', font_name=FONT_MAIN, font_size=21, bold=True, color=C_DARK_RED)

rh14 = [1.25, 2.8, 2.8, 2.8, 2.2]
t14_sh = s14.shapes.add_table(5, 4, Cm(1.4), Cm(6.15), Cm(31.0), Cm(sum(rh14)))
t14 = t14_sh.table
t14.columns[0].width = Cm(5.2)
t14.columns[1].width = Cm(8.6)
t14.columns[2].width = Cm(8.6)
t14.columns[3].width = Cm(8.6)
for i, h in enumerate(rh14):
    t14.rows[i].height = Cm(h)

for j, h in enumerate(['Tiêu chí', 'Cầu chì', 'Cầu dao tự động', 'Rơle']):
    fill_cell(t14.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

cmp_rows = [
    ('Cơ chế\nhoạt động',
     'Dây chì tự nóng chảy và đứt khi dòng điện tăng quá mức.',
     'Tự động bật ngắt mạch điện khi dòng điện tăng đột ngột.',
     'Tự động đóng hoặc ngắt mạch điện theo tín hiệu điều khiển.'),
    ('Tái sử dụng\nsau khi ngắt',
     'KHÔNG tái sử dụng (phải thay dây chì/ống cầu chì mới).',
     'CÓ tái sử dụng (sửa xong chỉ cần gạt đóng lại).',
     'CÓ tái sử dụng, đóng/ngắt tự động liên tục nhiều chu kì.'),
    ('Chức năng\nchính',
     'Bảo vệ thiết bị khỏi quá tải, ngắn mạch.',
     'Bảo vệ mạch điện khỏi quá tải, ngắn mạch & đóng ngắt thủ công.',
     'Điều khiển đóng, ngắt tự động các mạch có dòng điện lớn.'),
    ('Giá thành', 'Rẻ, cấu tạo đơn giản.', 'Trung bình, bền, tiện lợi.', 'Đa dạng theo mạch điều khiển.'),
]
anim_14 = [same_box.shape_id]
yc = 6.15 + rh14[0]
for i, row in enumerate(cmp_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh14[i+1]
    fill_cell(t14.cell(i+1, 0), row[0], font_size=19, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t14.cell(i+1, 1), row[1], font_size=18, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t14.cell(i+1, 2), row[2], font_size=18, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t14.cell(i+1, 3), row[3], font_size=18, align=PP_ALIGN.LEFT, bg=bg)

add_click_appear_animations(s14, anim_14)
add_slide_number(s14, 14)

# ==============================================================================
# SLIDE 15: EM CÓ THỂ – CẤU TẠO & SƠ ĐỒ MẠCH ĐIỆN CHIẾC ĐÈN PIN (Trang 94)
# ==============================================================================
s15 = new_blank_slide(prs)
add_banner(s15, 'EM CÓ THỂ – CẤU TẠO VÀ SƠ ĐỒ MẠCH ĐIỆN CHIẾC ĐÈN PIN')

img_dp = os.path.join(ASSETS_DIR, 'so_do_den_pin.png')
if os.path.exists(img_dp):
    s15.shapes.add_picture(img_dp, Cm(2.4), Cm(1.65), width=Cm(29.0))

exp15 = add_textbox(s15, 1.4, 13.3, 31.0, 4.8,
                    bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf15 = exp15.text_frame
p = tf15.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'Nguyên lí hoạt động của chiếc đèn pin:', font_size=19.5, bold=True, color=C_NAVY)
p2 = tf15.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
p2.space_before = Pt(5)
p2.line_spacing = 1.14
add_rich_runs(p2, '• Nguồn điện gồm 2 pin lắp nối tiếp (cực dương pin 1 chạm cực âm pin 2) giúp tăng năng lượng điện cho bóng đèn sáng mạnh.', font_size=18, color=C_BLACK)
p3 = tf15.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
p3.space_before = Pt(5)
p3.line_spacing = 1.14
add_rich_runs(p3, '• Khi gạt công tắc sang vị trí đóng, mạch điện kín qua lò xo, thanh dẫn và bóng đèn → dòng điện chạy từ cực (+) qua đèn về cực (−) làm đèn phát sáng.', font_size=18, bold=True, color=C_DARK_RED)
add_slide_number(s15, 15)

# ==============================================================================
# SLIDE 16: LUYỆN TẬP CỦNG CỐ (Câu 1 & Câu 2)
# ==============================================================================
s16 = new_blank_slide(prs)
add_banner(s16, 'LUYỆN TẬP CỦNG CỐ – TRẮC NGHIỆM NHANH')

a16_1 = add_mcq_card(
    s16, 1.8, 1,
    'Một mạch điện đơn giản cơ bản gồm các bộ phận nào sau đây?',
    ['Chỉ cần dây nối và bóng đèn.', 'Nguồn điện, dây nối và thiết bị tiêu thụ điện.',
     'Chỉ cần nguồn điện và công tắc.', 'Cầu chì, chuông điện và ampe kế.'],
    '→ Đáp án đúng: B. Mọi mạch điện đều gồm nguồn điện, dây nối và thiết bị tiêu thụ năng lượng điện.'
)
a16_2 = add_mcq_card(
    s16, 9.9, 2,
    'Kí hiệu vòng tròn có chữ V bên trong kèm hai dấu (+) và (−) hai bên là của thiết bị nào?',
    ['Ampe kế.', 'Biến trở.', 'Vôn kế.', 'Điốt phát quang (LED).'],
    '→ Đáp án đúng: C. Vòng tròn chữ V là Vôn kế (đo hiệu điện thế); vòng tròn chữ A là Ampe kế.'
)
add_click_appear_animations(s16, [a16_1.shape_id, a16_2.shape_id])
add_slide_number(s16, 16)

# ==============================================================================
# SLIDE 17: LUYỆN TẬP CỦNG CỐ (Câu 3 & Câu 4)
# ==============================================================================
s17 = new_blank_slide(prs)
add_banner(s17, 'LUYỆN TẬP CỦNG CỐ – TRẮC NGHIỆM NHANH')

a17_1 = add_mcq_card(
    s17, 1.8, 3,
    'Theo quy ước, chiều dòng điện trong mạch điện kín có nguồn là pin hoặc acquy là chiều:',
    ['Từ cực âm qua dây nối và dụng cụ điện tới cực dương.', 'Từ cực dương qua dây nối và dụng cụ điện tới cực âm.',
     'Chạy từ bóng đèn đi về cả hai cực của pin.', 'Thay đổi liên tục không theo một chiều xác định.'],
    '→ Đáp án đúng: B. Quy ước chiều dòng điện đi từ cực dương (+) qua mạch ngoài về cực âm (−).'
)
a17_2 = add_mcq_card(
    s17, 9.9, 4,
    'Thiết bị điện nào sau đây có ưu điểm tự động ngắt mạch khi quá tải và chỉ cần gạt đóng lại sau khi sửa chữa?',
    ['Cầu chì.', 'Công tắc thường.', 'Cầu dao tự động (Aptomat).', 'Bóng đèn sợi đốt.'],
    '→ Đáp án đúng: C. Cầu dao tự động ngắt khi dòng tăng quá mức và có thể gạt đóng lại để tái sử dụng.'
)
add_click_appear_animations(s17, [a17_1.shape_id, a17_2.shape_id])
add_slide_number(s17, 17)

# ==============================================================================
# SLIDE 18: LUYỆN TẬP CỦNG CỐ (Câu 5 & Tình huống thực tế Câu 6)
# ==============================================================================
s18 = new_blank_slide(prs)
add_banner(s18, 'LUYỆN TẬP CỦNG CỐ – VẬN DỤNG THỰC TẾ')

a18_1 = add_mcq_card(
    s18, 1.8, 5,
    'Thiết bị nào ứng dụng hoạt động của nam châm điện để phát ra tín hiệu âm thanh khi có dòng điện chạy qua?',
    ['Cầu chì.', 'Điện trở.', 'Chuông điện.', 'Điốt phát quang.'],
    '→ Đáp án đúng: C. Chuông điện ứng dụng nam châm điện phát âm thanh cảnh báo khi có dòng điện.'
)

q6_card = add_textbox(s18, 1.4, 9.9, 31.0, 3.1,
                      bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                      valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfq = q6_card.text_frame
p = tfq.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
p.line_spacing = 1.18
add_rich_runs(p, 'Câu 6 (Vận dụng an toàn điện): ', font_size=21, bold=True, color=C_RED)
add_rich_runs(p, 'Khi dây chì trong cầu chì bị đứt, có nên dùng một sợi dây đồng to để thay thế tạm thời không? Vì sao?', font_size=21, bold=True, color=C_NAVY)

a18_2 = add_textbox(s18, 1.4, 13.15, 31.0, 4.8,
                    text='→ Giải đáp:\n• TUYỆT ĐỐI KHÔNG được thay dây chì bằng dây đồng to!\n• Vì đồng có nhiệt độ nóng chảy rất cao (1085 °C, gấp >3 lần chì: 327 °C). Khi xảy ra chập mạch hay quá tải, dây đồng không kịp nóng chảy để ngắt mạch → gây hỏng toàn bộ thiết bị điện và rất dễ dẫn đến cháy nổ nhà ở!',
                    font_name=FONT_SANS, font_size=17.5, bold=True, color=C_DARK_RED,
                    align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
                    rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.16)

add_click_appear_animations(s18, [a18_1.shape_id, a18_2.shape_id])
add_slide_number(s18, 18)

# ==============================================================================
# SLIDE 19: TỔNG KẾT BÀI 22: MẠCH ĐIỆN ĐƠN GIẢN (Sơ đồ tư duy)
# ==============================================================================
s19 = new_blank_slide(prs)
add_textbox(s19, 1.4, 0.5, 12.2, 2.6,
            text='Tổng kết bài 22 :\nMẠCH ĐIỆN ĐƠN GIẢN',
            font_name=FONT_SANS, font_size=24, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_WHITE, border_color=C_TITLE_BLUE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)

add_textbox(s19, 14.2, 0.45, 18.4, 2.7,
            text='Em có thể: • Nhận biết các thiết bị bảo vệ mạng điện trong gia đình.\n• Tìm hiểu cấu tạo và vẽ sơ đồ mạch điện của chiếc đèn pin thường dùng.\n• Mắc được mạch điện đơn giản để trang trí (pin, dây nối, bóng đèn, công tắc).',
            font_name=FONT_MAIN, font_size=14.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=C_PINK_BG, border_color=RGBColor(0xB0, 0x4A, 0x8C),
            border_pt=1.8, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.10)

mm_img = os.path.join(ASSETS_DIR, 'so_do_tu_duy_bai22_mach_dien.png')
if os.path.exists(mm_img):
    s19.shapes.add_picture(mm_img, Cm(1.0), Cm(3.45), width=Cm(31.8))

add_slide_number(s19, 19)

# ===== SAVE =====
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
prs.save(OUT_PATH)
print(f'Successfully generated {OUT_PATH} with {len(prs.slides)} slides ({os.path.getsize(OUT_PATH):,} bytes)')
