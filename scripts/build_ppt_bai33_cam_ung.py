# -*- coding: utf-8 -*-
"""
Script tạo bài giảng PowerPoint 40 SLIDE (gồm 8 bài trắc nghiệm):
KHTN 7 (Kết nối tri thức) - Chương VIII - Bài 33:
CẢM ỨNG Ở SINH VẬT VÀ TẬP TÍNH Ở ĐỘNG VẬT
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
ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai33_CamUng\assets'
COVER_DIR  = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai11_Muoi\assets\cover_from_sample'
OUT_PATH   = r'c:\Antigravity_Thanh\San_Pham\KHTN7-SINHHOC-33-CamUngVaTapTinh_40Slide.pptx'

# ===== COLOR PALETTE =====
C_BANNER_BG   = RGBColor(0xE2, 0xEF, 0xDA)
C_RED         = RGBColor(0xFF, 0x00, 0x00)
C_DARK_RED    = RGBColor(0xC0, 0x00, 0x00)
C_NAVY        = RGBColor(0x1F, 0x49, 0x7D)
C_TITLE_BLUE  = RGBColor(0x44, 0x72, 0xC4)
C_TEAL        = RGBColor(0x00, 0x79, 0x6B)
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
C_TEAL_BG     = RGBColor(0xE0, 0xF2, 0xF1)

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
              margin_tb=0.07, margin_lr=0.18, line_spacing=1.12):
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

def new_slide(prs):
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
                bg=None, border_color=None, border_pt=1.8, rounded=False,
                line_spacing=1.18, valign=MSO_ANCHOR.TOP):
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
    tf.margin_left = Cm(0.35 if (bg or border_color) else 0.1)
    tf.margin_right = Cm(0.35 if (bg or border_color) else 0.1)
    tf.margin_top = Cm(0.18 if (bg or border_color) else 0.05)
    tf.margin_bottom = Cm(0.16 if (bg or border_color) else 0.05)
    if text:
        lines = text.split('\n')
        for idx, line in enumerate(lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            p.space_after = Pt(5 if idx < len(lines) - 1 else 0)
            add_rich_runs(p, line, font_name=font_name, font_size=font_size,
                          bold=bold, italic=italic, color=color)
    else:
        tf.paragraphs[0].alignment = align
    return sh

def add_slide_number(slide, num):
    sh = slide.shapes.add_textbox(Cm(31.6), Cm(18.25), Cm(2.0), Cm(0.65))
    p = sh.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    add_rich_runs(p, f'{num} / 40', font_name=FONT_SANS, font_size=13, bold=True, color=RGBColor(0x88, 0x99, 0xAA))

def add_section_divider(prs, num, section_label, main_title, subtitle, accent_col=C_TEAL, bg_col=C_TEAL_BG):
    s = new_slide(prs)
    add_banner(s, section_label)
    box = add_textbox(s, 3.0, 4.4, 27.8, 10.0, bg=bg_col, border_color=accent_col,
                      border_pt=2.6, rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    tf = box.text_frame
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    add_rich_runs(p0, section_label, font_name=FONT_SANS, font_size=24, bold=True, color=accent_col)
    p1 = tf.add_paragraph()
    p1.alignment = PP_ALIGN.CENTER
    p1.space_before = Pt(18)
    add_rich_runs(p1, main_title, font_name=FONT_MAIN, font_size=36, bold=True, color=C_RED)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(18)
    add_rich_runs(p2, subtitle, font_name=FONT_MAIN, font_size=22, italic=True, color=C_NAVY)
    add_slide_number(s, num)
    return s

def add_mcq_slide(prs, slide_num, q_idx, level_tag, q_text, options, correct_letter, explanation):
    s = new_slide(prs)
    add_banner(s, f'LUYỆN TẬP TRẮC NGHIỆM – BÀI {q_idx} / 8')

    add_textbox(s, 1.5, 1.75, 9.8, 1.05, text=f'CÂU HỎI TRẮC NGHIỆM {q_idx}',
                font_name=FONT_SANS, font_size=17.5, bold=True, color=C_WHITE,
                align=PP_ALIGN.CENTER, bg=C_NAVY, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s, 24.4, 1.75, 8.0, 1.05, text=f'Mức độ: {level_tag}',
                font_name=FONT_SANS, font_size=17.5, bold=True, color=C_TEAL,
                align=PP_ALIGN.CENTER, bg=C_TEAL_BG, border_color=C_TEAL, border_pt=1.5,
                rounded=True, valign=MSO_ANCHOR.MIDDLE)

    add_textbox(s, 1.5, 3.05, 30.9, 3.05,
                text=f'Câu {q_idx}: {q_text}',
                font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY,
                align=PP_ALIGN.LEFT, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0,
                rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

    letters = ['A', 'B', 'C', 'D']
    coords = [(1.5, 6.5), (17.2, 6.5), (1.5, 10.0), (17.2, 10.0)]
    for idx, (lx, ty) in enumerate(coords):
        opt_card = add_textbox(s, lx, ty, 15.2, 3.15,
                               bg=C_WHITE, border_color=C_TITLE_BLUE, border_pt=1.6,
                               rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
        tfo = opt_card.text_frame
        po = tfo.paragraphs[0]
        po.alignment = PP_ALIGN.LEFT
        po.line_spacing = 1.14
        opt_fs = 18.5 if len(options[idx]) > 72 else 20
        add_rich_runs(po, f'{letters[idx]}. ', font_name=FONT_SANS, font_size=21, bold=True, color=C_RED)
        add_rich_runs(po, options[idx], font_name=FONT_MAIN, font_size=opt_fs, color=C_BLACK)

    ans_box = add_textbox(s, 1.5, 13.7, 30.9, 4.1,
                          bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
                          rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfa = ans_box.text_frame
    pa0 = tfa.paragraphs[0]
    pa0.alignment = PP_ALIGN.LEFT
    add_rich_runs(pa0, f'→ Đáp án đúng: {correct_letter}', font_name=FONT_SANS, font_size=22.5, bold=True, color=C_RED)
    pa1 = tfa.add_paragraph()
    pa1.alignment = PP_ALIGN.LEFT
    pa1.space_before = Pt(7)
    pa1.line_spacing = 1.16
    add_rich_runs(pa1, f'Giải thích: {explanation}', font_name=FONT_MAIN, font_size=19.5, color=C_BLACK)

    add_click_appear_animations(s, [ans_box.shape_id])
    add_slide_number(s, slide_num)
    return s


# ===== BUILD 40-SLIDE PRESENTATION =====
prs = Presentation()
prs.slide_width = Cm(33.867)
prs.slide_height = Cm(19.05)

# ==============================================================================
# SLIDE 1: BÌA BÀI HỌC
# ==============================================================================
s1 = new_slide(prs)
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

tb1 = add_textbox(s1, 2.5, 3.6, 28.8, 7.6, align=PP_ALIGN.CENTER)
tf = tb1.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_rich_runs(p0, 'KHOA HỌC TỰ NHIÊN 7 – PHÂN MÔN SINH HỌC', font_name=FONT_SANS, font_size=22, bold=True, color=C_RED)
p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(14)
add_rich_runs(p1, 'BÀI 33:', font_name=FONT_MAIN, font_size=44, bold=True, color=C_TITLE_BLUE)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.CENTER
p2.space_before = Pt(6)
add_rich_runs(p2, 'CẢM ỨNG Ở SINH VẬT\nVÀ TẬP TÍNH Ở ĐỘNG VẬT', font_name=FONT_MAIN, font_size=42, bold=True, color=C_TITLE_BLUE)

# ==============================================================================
# SLIDE 2: MỤC TIÊU CẦN ĐẠT (3 mục tiêu SGK trang 138)
# ==============================================================================
s2 = new_slide(prs)
add_banner(s2, 'MỤC TIÊU BÀI HỌC (SGK TRANG 138)')

goals = [
    ('Mục tiêu 1', 'Phát biểu được khái niệm cảm ứng ở sinh vật. Lấy được ví dụ về các hiện tượng cảm ứng ở sinh vật (ở thực vật và động vật).', C_GREEN, C_GREEN_BG),
    ('Mục tiêu 2', 'Phát biểu được khái niệm tập tính ở động vật. Lấy được ví dụ minh hoạ về tập tính bẩm sinh và tập tính học được.', C_TITLE_BLUE, C_CALLOUT_BG),
    ('Mục tiêu 3', 'Nêu được vai trò của cảm ứng đối với sinh vật và vai trò của tập tính đối với đời sống động vật.', C_ORANGE, C_YELLOW_BG),
]
for idx, (tag, txt, bc, fc) in enumerate(goals):
    y = 2.4 + idx * 5.0
    add_textbox(s2, 1.5, y + 0.7, 4.8, 2.4, text=tag, font_name=FONT_SANS, font_size=23,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=bc, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s2, 6.8, y, 25.6, 3.9, text=txt, font_name=FONT_MAIN, font_size=23,
                bold=True, color=C_NAVY, align=PP_ALIGN.LEFT, bg=fc, border_color=bc,
                border_pt=2.2, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)
add_slide_number(s2, 2)

# ==============================================================================
# SLIDE 3: TIẾN TRÌNH 4 HOẠT ĐỘNG HỌC TẬP
# ==============================================================================
s3 = new_slide(prs)
add_banner(s3, 'TIẾN TRÌNH CÁC HOẠT ĐỘNG HỌC TẬP')

acts = [
    ('HOẠT ĐỘNG 1', 'Khởi động\nCây trinh nữ', 'Khám phá hiện tượng lá cây xấu hổ cụp lại khi chạm tay vào.', C_ORANGE, C_YELLOW_BG),
    ('HOẠT ĐỘNG 2', 'I. Cảm ứng\nở sinh vật', 'Khái niệm, Hình 33.1, Bảng 33.1 & vai trò của cảm ứng.', C_GREEN, C_GREEN_BG),
    ('HOẠT ĐỘNG 3', 'II. Tập tính\nở động vật', 'Bẩm sinh – Học được, Hình 33.2, Bảng 33.2 & Chim tu hú.', C_TITLE_BLUE, C_CALLOUT_BG),
    ('HOẠT ĐỘNG 4', '8 Bài trắc nghiệm\n& Vận dụng', '8 câu trắc nghiệm củng cố, thói quen tốt & sơ đồ tư duy.', C_PURPLE, C_PINK_BG),
]
for idx, (tag, title, desc, bc, fc) in enumerate(acts):
    x = 1.4 + idx * 7.85
    add_textbox(s3, x + 0.5, 2.5, 6.4, 1.3, text=tag, font_name=FONT_SANS, font_size=20,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=bc, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    card = add_textbox(s3, x, 4.2, 7.4, 12.2, bg=fc, border_color=bc, border_pt=2.2,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, title, font_name=FONT_SANS, font_size=25, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(20)
    p2.line_spacing = 1.25
    add_rich_runs(p2, desc, font_name=FONT_MAIN, font_size=20, color=C_DARK_GRAY)
add_slide_number(s3, 3)

# ==============================================================================
# SLIDE 4: KHỞI ĐỘNG – LÁ CÂY TRINH NỮ CỤP LẠI (SGK trang 138)
# ==============================================================================
s4 = new_slide(prs)
add_banner(s4, 'KHỞI ĐỘNG – HIỆN TƯỢNG KÌ THÚ Ở CÂY TRINH NỮ')

img_tn = os.path.join(ASSETS_DIR, 'hinh_cay_trinh_nu.jpg')
if os.path.exists(img_tn):
    s4.shapes.add_picture(img_tn, Cm(1.2), Cm(2.2), width=Cm(15.2))

add_textbox(s4, 17.0, 1.85, 15.6, 5.1,
            text='Câu hỏi mở đầu (SGK trang 138):\nKhi ta chạm tay vào lá cây trinh nữ (cây xấu hổ), lá cây sẽ cụp lại.\nĐây là hiện tượng gì? Hiện tượng này có ý nghĩa như thế nào đối với sinh vật?',
            font_name=FONT_MAIN, font_size=18.5, bold=True, italic=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

a4 = add_textbox(s4, 17.0, 7.3, 15.6, 10.2,
                 bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf4 = a4.text_frame
p = tf4.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Gợi ý giải đáp:', font_size=22, bold=True, color=C_RED)
for ln, is_b, col in [
    ('• Hiện tượng: Đây là hiện tượng CẢM ỨNG ở thực vật (phản ứng trước kích thích cơ học/va chạm từ môi trường).', True, C_NAVY),
    ('• Ý nghĩa tự vệ: Khi gió bão mạnh hoặc động vật ăn cỏ chạm vào, lá cụp xuống trông như héo rũ giúp cây tránh bị dập nát lá, tránh bị động vật ăn và hạn chế thoát hơi nước!', False, C_BLACK),
]:
    pl = tf4.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.2
    add_rich_runs(pl, ln, font_size=19.5, bold=is_b, color=col)

add_click_appear_animations(s4, [a4.shape_id])
add_slide_number(s4, 4)

# ==============================================================================
# SLIDE 5: CHUYỂN MỤC I – CẢM ỨNG VÀ VAI TRÒ CỦA CẢM ỨNG Ở SINH VẬT
# ==============================================================================
add_section_divider(
    prs, 5,
    'I. CẢM ỨNG VÀ VAI TRÒ CỦA CẢM ỨNG Ở SINH VẬT',
    '1. Cảm ứng ở sinh vật là gì?',
    'Khám phá cách thực vật và động vật tiếp nhận kích thích và phản ứng trước môi trường xung quanh',
    accent_col=C_GREEN, bg_col=C_GREEN_BG
)

# ==============================================================================
# SLIDE 6: KHÁI NIỆM CẢM ỨNG Ở SINH VẬT
# ==============================================================================
s6 = new_slide(prs)
add_banner(s6, 'I. CẢM ỨNG VÀ VAI TRÒ CỦA CẢM ỨNG Ở SINH VẬT')

add_textbox(s6, 1.5, 1.75, 20.0, 0.9, text='1. Khái niệm cảm ứng ở sinh vật',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

b6 = add_textbox(s6, 1.5, 2.85, 30.8, 3.6,
                 bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.4, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
p = b6.text_frame.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Cảm ứng là phản ứng của sinh vật đối với các kích thích đến từ môi trường.',
              font_size=27, bold=True, color=C_RED)

# 2 components of response
c6_1 = add_textbox(s6, 1.5, 7.2, 14.9, 10.2,
                   bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c6_1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, '1. Tác nhân kích thích (từ môi trường)', font_name=FONT_SANS, font_size=22, bold=True, color=C_NAVY)
for ln in [
    '• Kích thích vô sinh: ánh sáng, nhiệt độ, nước, độ ẩm, trọng lực, hoá chất, lực va chạm (tiếp xúc)...',
    '• Kích thích hữu sinh: âm thanh, mùi vị, sự xuất hiện của con mồi, kẻ thù, đồng loại...',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, ln, font_size=20.5, color=C_BLACK)

c6_2 = add_textbox(s6, 17.4, 7.2, 14.9, 10.2,
                   bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0, rounded=True,
                   valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = c6_2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, '2. Phản ứng trả lời của sinh vật', font_name=FONT_SANS, font_size=22, bold=True, color=C_ORANGE)
for ln in [
    '• Ở thực vật: thay đổi hướng sinh trưởng (uốn cong thân/rễ, leo bám) hoặc đóng/mở lá, cánh hoa.',
    '• Ở động vật: di chuyển lại gần hoặc tránh xa, thay đổi trạng thái cơ thể (run rẩy, đổ mồ hôi, rụt tay...).',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, ln, font_size=20.5, color=C_BLACK)
add_slide_number(s6, 6)

# ==============================================================================
# SLIDE 7: QUAN SÁT HÌNH 33.1 (a, b, e) – CẢM ỨNG Ở THỰC VẬT
# ==============================================================================
s7 = new_slide(prs)
add_banner(s7, 'I. QUAN SÁT HÌNH 33.1 (a, b, e) – CẢM ỨNG Ở THỰC VẬT')

img_tv = os.path.join(ASSETS_DIR, 'hinh_33_1_thuc_vat.jpg')
if os.path.exists(img_tv):
    s7.shapes.add_picture(img_tv, Cm(2.4), Cm(1.65), height=Cm(14.0))

add_textbox(s7, 1.5, 15.85, 30.8, 2.2,
            text='Quan sát Hình 33.1a, b, e: Em hãy xác định tác nhân kích thích và phản ứng tương ứng của cây xanh trong mỗi hình!',
            font_name=FONT_MAIN, font_size=20.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_GREEN_BG, border_color=C_GREEN, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s7, 7)

# ==============================================================================
# SLIDE 8: QUAN SÁT HÌNH 33.1 (c, d) – CẢM ỨNG Ở ĐỘNG VẬT & CON NGƯỜI
# ==============================================================================
s8 = new_slide(prs)
add_banner(s8, 'I. QUAN SÁT HÌNH 33.1 (c, d) – CẢM ỨNG Ở ĐỘNG VẬT & NGƯỜI')

img_dv = os.path.join(ASSETS_DIR, 'hinh_33_1_dong_vat.jpg')
if os.path.exists(img_dv):
    s8.shapes.add_picture(img_dv, Cm(2.4), Cm(1.65), height=Cm(14.0))

add_textbox(s8, 1.5, 15.85, 30.8, 2.2,
            text='Quan sát Hình 33.1c, d: Cơ thể người phản ứng thế nào khi trời nóng/lạnh? Đàn gà con phản ứng ra sao khi nghe tiếng gà mẹ gọi?',
            font_name=FONT_MAIN, font_size=20.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s8, 8)

# ==============================================================================
# SLIDE 9: HOÀN THÀNH BẢNG 33.1 (SGK TRANG 139)
# ==============================================================================
s9 = new_slide(prs)
add_banner(s9, 'I. THẢO LUẬN – HOÀN THÀNH BẢNG 33.1 (TRANG 139)')

add_textbox(s9, 1.4, 1.6, 31.0, 0.9,
            text='Câu 1 (SGK trang 139): Quan sát Hình 33.1 (a, b, c, d, e) và hoàn thành Bảng 33.1:',
            font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY)

rh9 = [1.3, 2.55, 2.55, 2.85, 2.55, 2.55]
t9_sh = s9.shapes.add_table(6, 3, Cm(1.4), Cm(2.65), Cm(31.0), Cm(sum(rh9)))
t9 = t9_sh.table
t9.columns[0].width = Cm(3.2)
t9.columns[1].width = Cm(8.6)
t9.columns[2].width = Cm(19.2)
for i, h in enumerate(rh9):
    t9.rows[i].height = Cm(h)

for j, h in enumerate(['Hình', 'Tác nhân kích thích', 'Phản ứng của sinh vật']):
    fill_cell(t9.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

b33_1 = [
    ('a', 'Ánh sáng',                    'Ngọn cây hướng về phía có ánh sáng (hướng sáng).'),
    ('b', 'Nước (nguồn nước)',           'Rễ cây mọc uốn cong hướng về phía nguồn nước (hướng nước).'),
    ('c', 'Nhiệt độ môi trường',         'Trời lạnh: cơ thể run rẩy, co mạch; Trời nóng: cơ thể toát mồ hôi.'),
    ('d', 'Âm thanh (tiếng kêu gà mẹ)',  'Đàn gà con chạy lại gần phía gà mẹ.'),
    ('e', 'Sự tiếp xúc (giá thể)',       'Thân cây trầu bà quấn quanh và bám leo lên giá thể (hướng tiếp xúc).'),
]
anim_9 = []
yc = 2.65 + rh9[0]
for i, (h_l, kt, pu) in enumerate(b33_1):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh9[i+1]
    fill_cell(t9.cell(i+1, 0), h_l, font_size=22, bold=True, color=C_NAVY, bg=bg)
    if i == 0:
        fill_cell(t9.cell(i+1, 1), kt, font_size=20, bold=True, color=C_NAVY, bg=bg)
        fill_cell(t9.cell(i+1, 2), pu, font_size=20, align=PP_ALIGN.LEFT, bg=bg)
    else:
        fill_cell(t9.cell(i+1, 1), '', bg=bg)
        fill_cell(t9.cell(i+1, 2), '', bg=bg)
        b1 = add_textbox(s9, 4.7,  yc + 0.08, 8.4,  rh - 0.16, text=kt, font_size=19.5, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        b2 = add_textbox(s9, 13.3, yc + 0.08, 19.0, rh - 0.16, text=pu, font_size=19.5, bold=True, color=C_RED,  align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
        anim_9.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_click_appear_animations(s9, anim_9)
add_slide_number(s9, 9)

# ==============================================================================
# SLIDE 10: THẢO LUẬN CÂU 2 (TRANG 139) – VÍ DỤ THÊM CẢM ỨNG Ở THỰC VẬT
# ==============================================================================
s10 = new_slide(prs)
add_banner(s10, 'I. THẢO LUẬN – THÊM VÍ DỤ CẢM ỨNG Ở THỰC VẬT')

add_textbox(s10, 1.4, 1.65, 31.0, 0.9,
            text='Câu 2 (Trang 139): Nêu thêm một số ví dụ về hiện tượng cảm ứng ở THỰC VẬT (chỉ rõ kích thích & phản ứng):',
            font_name=FONT_MAIN, font_size=19, bold=True, color=C_NAVY)

rh10 = [1.3, 3.0, 3.0, 3.0, 3.0]
t10_sh = s10.shapes.add_table(5, 3, Cm(1.4), Cm(2.7), Cm(31.0), Cm(sum(rh10)))
t10 = t10_sh.table
t10.columns[0].width = Cm(7.6)
t10.columns[1].width = Cm(8.4)
t10.columns[2].width = Cm(15.0)
for i, h in enumerate(rh10):
    t10.rows[i].height = Cm(h)

for j, h in enumerate(['Ví dụ ở thực vật', 'Tác nhân kích thích', 'Phản ứng của thực vật']):
    fill_cell(t10.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_GREEN)

ex_tv = [
    ('Cây hoa hướng dương', 'Ánh sáng Mặt Trời', 'Ngọn và bông hoa luôn quay hướng về phía Mặt Trời mọc.'),
    ('Cây hoa mười giờ', 'Ánh sáng và nhiệt độ', 'Cánh hoa nở rộ vào khoảng 9–10 giờ sáng và khép lại vào buổi chiều.'),
    ('Tua cuốn cây mướp, bầu, nho', 'Sự tiếp xúc (giàn leo)', 'Tua cuốn chạm vào cọc/giàn sẽ quấn chặt quanh giá thể giúp cây leo lên.'),
    ('Cây bắt ruồi (cây nắp ấm)', 'Va chạm cơ học (côn trùng)', 'Hai mảnh lá kẹp nhanh lại ngay khi côn trùng đậu chạm vào lông cảm giác.'),
]
for i, row in enumerate(ex_tv):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t10.cell(i+1, 0), row[0], font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t10.cell(i+1, 1), row[1], font_size=19.5, bold=True, color=C_GREEN, bg=bg)
    fill_cell(t10.cell(i+1, 2), row[2], font_size=19.5, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s10, 10)

# ==============================================================================
# SLIDE 11: THẢO LUẬN CÂU 2 (TIẾP) – VÍ DỤ THÊM CẢM ỨNG Ở ĐỘNG VẬT
# ==============================================================================
s11 = new_slide(prs)
add_banner(s11, 'I. THẢO LUẬN – THÊM VÍ DỤ CẢM ỨNG Ở ĐỘNG VẬT')

add_textbox(s11, 1.4, 1.65, 31.0, 0.9,
            text='Câu 2 (tiếp): Nêu thêm một số ví dụ về hiện tượng cảm ứng ở ĐỘNG VẬT & CON NGƯỜI:',
            font_name=FONT_MAIN, font_size=21, bold=True, color=C_NAVY)

rh11 = [1.3, 3.0, 3.0, 3.0, 3.0]
t11_sh = s11.shapes.add_table(5, 3, Cm(1.4), Cm(2.7), Cm(31.0), Cm(sum(rh11)))
t11 = t11_sh.table
t11.columns[0].width = Cm(7.6)
t11.columns[1].width = Cm(8.4)
t11.columns[2].width = Cm(15.0)
for i, h in enumerate(rh11):
    t11.rows[i].height = Cm(h)

for j, h in enumerate(['Ví dụ ở động vật / người', 'Tác nhân kích thích', 'Phản ứng của sinh vật']):
    fill_cell(t11.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

ex_dv = [
    ('Con người chạm vật nóng', 'Nhiệt độ cao', 'Bàn tay lập tức rụt mạnh lại để tránh bị bỏng da.'),
    ('Con ốc sên', 'Va chạm cơ học', 'Lập tức thụt toàn bộ thân mềm vào sâu bên trong vỏ cứng để tự vệ.'),
    ('Mắt mèo ngoài trời nắng', 'Ánh sáng mạnh', 'Đồng tử (con ngươi) mắt mèo co nhỏ lại thành khe hẹp giảm bớt ánh sáng.'),
    ('Con chó khi thấy chủ về', 'Hình ảnh, mùi, giọng nói', 'Chạy ra đón, vẫy đuôi rối rít và sủa mừng.'),
]
for i, row in enumerate(ex_dv):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t11.cell(i+1, 0), row[0], font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t11.cell(i+1, 1), row[1], font_size=19.5, bold=True, color=C_ORANGE, bg=bg)
    fill_cell(t11.cell(i+1, 2), row[2], font_size=19.5, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s11, 11)

# ==============================================================================
# SLIDE 12: SO SÁNH ĐẶC ĐIỂM CẢM ỨNG Ở THỰC VẬT VÀ ĐỘNG VẬT
# ==============================================================================
s12 = new_slide(prs)
add_banner(s12, 'I. SO SÁNH CẢM ỨNG Ở THỰC VẬT VÀ ĐỘNG VẬT')

rh12 = [1.4, 3.2, 3.2, 3.2, 3.2]
t12_sh = s12.shapes.add_table(5, 3, Cm(1.4), Cm(2.15), Cm(31.0), Cm(sum(rh12)))
t12 = t12_sh.table
t12.columns[0].width = Cm(6.0)
t12.columns[1].width = Cm(12.5)
t12.columns[2].width = Cm(12.5)
for i, h in enumerate(rh12):
    t12.rows[i].height = Cm(h)

fill_cell(t12.cell(0, 0), 'Tiêu chí', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t12.cell(0, 1), 'CẢM ỨNG Ở THỰC VẬT', font_size=21, bold=True, color=C_WHITE, bg=C_GREEN)
fill_cell(t12.cell(0, 2), 'CẢM ỨNG Ở ĐỘNG VẬT', font_size=21, bold=True, color=C_WHITE, bg=C_ORANGE)

cmp12 = [
    ('Tốc độ phản ứng', 'Thường diễn ra CHẬM, khó nhận thấy ngay (trừ cây trinh nữ, cây bắt ruồi).', 'Diễn ra NHANH, dễ quan sát (nhờ có hệ thần kinh ở động vật bậc cao).'),
    ('Hình thức\nbiểu hiện', 'Ít đa dạng: chủ yếu là vận động hướng động (hướng sáng, hướng nước, tiếp xúc) hoặc ứng động.', 'Rất ĐA DẠNG và chính xác: di chuyển, co cơ, kêu, trốn chạy, săn mồi...'),
    ('Cơ quan\nthực hiện', 'Chưa có hệ thần kinh; thực hiện qua sự thay đổi sinh trưởng tế bào hoặc sức trương nước.', 'Động vật có hệ thần kinh & các giác quan (mắt, tai, mũi, da...) tiếp nhận kích thích.'),
    ('Điểm giống nhau', 'Đều là phản ứng trả lời kích thích môi trường giúp sinh vật tồn tại và phát triển.', 'Đều là phản ứng trả lời kích thích môi trường giúp sinh vật tồn tại và phát triển.'),
]
for i, row in enumerate(cmp12):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t12.cell(i+1, 0), row[0], font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t12.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t12.cell(i+1, 2), row[2], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s12, 12)

# ==============================================================================
# SLIDE 13: 2. VAI TRÒ CỦA CẢM ỨNG Ở SINH VẬT (SGK TRANG 139)
# ==============================================================================
s13 = new_slide(prs)
add_banner(s13, 'I.2. VAI TRÒ CỦA CẢM ỨNG Ở SINH VẬT')

add_textbox(s13, 1.5, 1.85, 30.8, 3.0,
            text='Câu hỏi (SGK trang 139): Nếu các sinh vật không có phản ứng đối với các kích thích đến từ môi trường (ví dụ: cây ở Hình 33.1a không hướng về phía ánh sáng) thì điều gì sẽ xảy ra? Từ đó cho biết vai trò của cảm ứng.',
            font_name=FONT_MAIN, font_size=21, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

a13_1 = add_textbox(s13, 1.5, 5.4, 30.8, 6.2,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = a13_1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Điều gì sẽ xảy ra nếu sinh vật KHÔNG có cảm ứng?', font_size=22, bold=True, color=C_NAVY)
for ln in [
    '• Cây ở Hình 33.1a nếu không hướng về ánh sáng sẽ không thu nhận đủ ánh sáng để quang hợp → cây còi cọc, vàng úa rồi chết.',
    '• Rễ cây không hướng về nguồn nước sẽ bị khô héo; động vật không chạy trốn kẻ thù hay không tìm thức ăn sẽ không thể sống sót!',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(10)
    pl.line_spacing = 1.2
    add_rich_runs(pl, ln, font_size=20.5, color=C_BLACK)

a13_2 = add_textbox(s13, 1.5, 12.3, 30.8, 4.8,
                    bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.4, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
tf2 = a13_2.text_frame
p0 = tf2.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_rich_runs(p0, 'VAI TRÒ CỦA CẢM ỨNG (Ghi nhớ trọng tâm):', font_name=FONT_SANS, font_size=23, bold=True, color=C_GREEN)
p1 = tf2.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(10)
add_rich_runs(p1, 'Cảm ứng giúp sinh vật thích ứng với những thay đổi của môi trường để tồn tại và phát triển.',
              font_size=25, bold=True, color=C_RED)

add_click_appear_animations(s13, [a13_1.shape_id, a13_2.shape_id])
add_slide_number(s13, 13)

# ==============================================================================
# SLIDE 14: 3 LỢI ÍCH CỤ THỂ CỦA CẢM ỨNG TRONG TỰ NHIÊN
# ==============================================================================
s14 = new_slide(prs)
add_banner(s14, 'I.2. PHÂN TÍCH 3 Ý NGHĨA SỐNG CÒN CỦA CẢM ỨNG')

benefits = [
    ('1. Tìm kiếm nguồn sống', '• Thực vật hướng ngọn về ánh sáng để quang hợp, hướng rễ về nước và muối khoáng.\n• Động vật nhận biết mùi, âm thanh để tìm nguồn thức ăn và nước uống.', C_GREEN, C_GREEN_BG),
    ('2. Tự vệ & tránh nguy hiểm', '• Lá trinh nữ cụp lại khi va chạm mạnh; ốc sên thụt vào vỏ.\n• Con người rụt tay khỏi vật nóng; động vật bỏ chạy khi nghe tiếng kẻ thù.', C_ORANGE, C_YELLOW_BG),
    ('3. Thích nghi môi trường', '• Cơ thể người run rẩy sinh nhiệt khi lạnh, toát mồ hôi hạ nhiệt khi nóng.\n• Cây rụng lá vào mùa đông khô hạn để giảm thoát hơi nước.', C_TITLE_BLUE, C_CALLOUT_BG),
]
for idx, (bt, bd, bc, fc) in enumerate(benefits):
    x = 1.5 + idx * 10.5
    add_textbox(s14, x + 0.4, 2.3, 9.0, 1.3, text=bt, font_name=FONT_SANS, font_size=20.5,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=bc, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s14, x, 4.0, 9.8, 13.0, text=bd, font_name=FONT_MAIN, font_size=20.5,
                color=C_BLACK, align=PP_ALIGN.LEFT, bg=fc, border_color=bc, border_pt=2.2,
                rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.28)
add_slide_number(s14, 14)

# ==============================================================================
# SLIDE 15: CHUYỂN MỤC II – TẬP TÍNH Ở ĐỘNG VẬT
# ==============================================================================
add_section_divider(
    prs, 15,
    'II. TẬP TÍNH Ở ĐỘNG VẬT',
    '1. Tập tính là gì?',
    'Khám phá thế giới hành vi phong phú ở động vật: từ bản năng bẩm sinh đến các thói quen học được',
    accent_col=C_TITLE_BLUE, bg_col=C_CALLOUT_BG
)

# ==============================================================================
# SLIDE 16: KHÁI NIỆM TẬP TÍNH Ở ĐỘNG VẬT
# ==============================================================================
s16 = new_slide(prs)
add_banner(s16, 'II. TẬP TÍNH Ở ĐỘNG VẬT')

add_textbox(s16, 1.5, 1.75, 18.0, 0.9, text='1. Khái niệm tập tính ở động vật',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

b16 = add_textbox(s16, 1.5, 2.85, 30.8, 4.4,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.4, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
p = b16.text_frame.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
p.line_spacing = 1.24
add_rich_runs(p, '• Tập tính ', font_size=26, bold=True, color=C_RED)
add_rich_runs(p, 'là một chuỗi những phản ứng trả lời các kích thích đến từ môi trường bên trong hoặc bên ngoài cơ thể, đảm bảo cho động vật tồn tại và phát triển.',
              font_size=25, bold=True, color=C_DARK_RED)

# Internal vs External stimuli
k1 = add_textbox(s16, 1.5, 8.0, 14.9, 9.4,
                 bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = k1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Kích thích từ môi trường BÊN TRONG', font_name=FONT_SANS, font_size=21, bold=True, color=C_ORANGE)
for ln in [
    '• Cảm giác đói bụng → kích thích động vật đi kiếm ăn, săn mồi.',
    '• Cảm giác khát nước → kích thích động vật tìm nguồn nước uống.',
    '• Sự thay đổi hoocmôn sinh dục → kích thích tập tính ve vãn, làm tổ, sinh sản.',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.22
    add_rich_runs(pl, ln, font_size=19.5, color=C_BLACK)

k2 = add_textbox(s16, 17.4, 8.0, 14.9, 9.4,
                 bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = k2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Kích thích từ môi trường BÊN NGOÀI', font_name=FONT_SANS, font_size=21, bold=True, color=C_GREEN)
for ln in [
    '• Nhiệt độ giảm lạnh vào cuối thu → kích thích chim én bay di cư về phương nam.',
    '• Sự xuất hiện của kẻ thù ăn thịt → đàn trâu rừng quây tròn bảo vệ con non.',
    '• Đèn giao thông chuyển đỏ → người đi đường dừng xe đúng vạch quy định.',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.22
    add_rich_runs(pl, ln, font_size=19.5, color=C_BLACK)
add_slide_number(s16, 16)

# ==============================================================================
# SLIDE 17: PHÂN LOẠI – TẬP TÍNH BẨM SINH VS TẬP TÍNH HỌC ĐƯỢC
# ==============================================================================
s17 = new_slide(prs)
add_banner(s17, 'II. PHÂN LOẠI: TẬP TÍNH BẨM SINH & TẬP TÍNH HỌC ĐƯỢC')

rh17 = [1.4, 3.1, 3.1, 3.1, 3.7]
t17_sh = s17.shapes.add_table(5, 3, Cm(1.4), Cm(2.0), Cm(31.0), Cm(sum(rh17)))
t17 = t17_sh.table
t17.columns[0].width = Cm(5.8)
t17.columns[1].width = Cm(12.6)
t17.columns[2].width = Cm(12.6)
for i, h in enumerate(rh17):
    t17.rows[i].height = Cm(h)

fill_cell(t17.cell(0, 0), 'Tiêu chí', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t17.cell(0, 1), 'TẬP TÍNH BẨM SINH', font_size=21, bold=True, color=C_WHITE, bg=C_GREEN)
fill_cell(t17.cell(0, 2), 'TẬP TÍNH HỌC ĐƯỢC', font_size=21, bold=True, color=C_WHITE, bg=C_ORANGE)

tt_cmp = [
    ('Khái niệm\n(SGK tr.139)',
     'Là loại tập tính SINH RA ĐÃ CÓ, đặc trưng cho loài.',
     'Là loại tập tính được hình thành trong quá trình sống của cá thể, thông qua HỌC TẬP và RÚT KINH NGHIỆM.'),
    ('Tính di truyền',
     'Được di truyền từ bố mẹ sang con cái.',
     'Không di truyền trực tiếp (mỗi cá thể phải tự học tập).'),
    ('Tính ổn định',
     'Rất bền vững, ít thay đổi trong suốt đời sống.',
     'Có thể thay đổi, hoàn thiện hoặc mất đi nếu không rèn luyện thường xuyên.'),
    ('Ví dụ\nminh hoạ',
     'Nhện giăng tơ, chim làm tổ, ve sầu kêu mùa hè, ếch đực kêu gọi bạn tình, trẻ sơ sinh khóc & bú mẹ.',
     'Khỉ đi xe đạp, chó làm xiếc, cá bơi lại khi nghe tiếng kẻng, con người dừng xe trước đèn đỏ, đọc viết.'),
]
for i, row in enumerate(tt_cmp):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t17.cell(i+1, 0), row[0], font_size=19.5, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t17.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t17.cell(i+1, 2), row[2], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s17, 17)

# ==============================================================================
# SLIDE 18: QUAN SÁT HÌNH 33.2 – MỘT SỐ TẬP TÍNH Ở ĐỘNG VẬT
# ==============================================================================
s18 = new_slide(prs)
add_banner(s18, 'II. QUAN SÁT HÌNH 33.2 – MỘT SỐ TẬP TÍNH Ở ĐỘNG VẬT')

img_tt = os.path.join(ASSETS_DIR, 'hinh_33_2_tap_tinh.jpg')
if os.path.exists(img_tt):
    s18.shapes.add_picture(img_tt, Cm(2.4), Cm(1.65), height=Cm(14.0))

add_textbox(s18, 1.5, 15.85, 30.8, 2.2,
            text='Câu hỏi (SGK trang 139): Quan sát Hình 33.2a, b, c, d — Em hãy đặt tên tập tính của các loài động vật trong từng hình!',
            font_name=FONT_MAIN, font_size=21, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s18, 18)

# ==============================================================================
# SLIDE 19: THẢO LUẬN CÂU 1 (TRANG 139) – ĐẶT TÊN TẬP TÍNH HÌNH 33.2
# ==============================================================================
s19 = new_slide(prs)
add_banner(s19, 'II. THẢO LUẬN – ĐẶT TÊN TẬP TÍNH Ở HÌNH 33.2 (TRANG 139)')

rh19 = [1.4, 3.3, 3.3, 3.3, 3.3]
t19_sh = s19.shapes.add_table(5, 4, Cm(1.2), Cm(2.1), Cm(31.4), Cm(sum(rh19)))
t19 = t19_sh.table
t19.columns[0].width = Cm(3.0)
t19.columns[1].width = Cm(8.6)
t19.columns[2].width = Cm(9.8)
t19.columns[3].width = Cm(10.0)
for i, h in enumerate(rh19):
    t19.rows[i].height = Cm(h)

for j, h in enumerate(['Hình', 'Hình ảnh quan sát', 'Tên tập tính', 'Nhóm tập tính & Ý nghĩa']):
    fill_cell(t19.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

h33_2 = [
    ('a', 'Đàn chim bay theo đội hình chữ V trên bầu trời.', 'Tập tính di cư', 'Bẩm sinh: tránh rét mùa đông, tìm nơi có nhiều thức ăn.'),
    ('b', 'Đàn trâu rừng tụ tập sống quây quần bên nhau.', 'Tập tính sống theo đàn\n(tập tính xã hội)', 'Bẩm sinh: hỗ trợ kiếm ăn, bảo vệ con non, chống thú dữ.'),
    ('c', 'Con mèo cúi thấp mình rình bắt con chuột.', 'Tập tính kiếm ăn\n(săn mồi)', 'Kết hợp bẩm sinh & học được: săn mồi nuôi sống cơ thể.'),
    ('d', 'Chim mẹ đậu bên tổ mớm mồi cho chim non.', 'Tập tính chăm sóc\ncon non (sinh sản)', 'Bẩm sinh: bảo vệ, nuôi dưỡng chim non lớn lên, duy trì loài.'),
]
anim_19 = []
yc = 2.1 + rh19[0]
for i, (hl, obs, nm, mean) in enumerate(h33_2):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh19[i+1]
    fill_cell(t19.cell(i+1, 0), hl, font_size=22, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t19.cell(i+1, 1), obs, font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t19.cell(i+1, 2), '', bg=bg)
    fill_cell(t19.cell(i+1, 3), '', bg=bg)
    b1 = add_textbox(s19, 12.9, yc + 0.08, 9.6, rh - 0.16, text=nm, font_size=20, bold=True, color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s19, 22.7, yc + 0.08, 9.8, rh - 0.16, text=mean, font_size=18.5, color=C_BLACK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_19.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_click_appear_animations(s19, anim_19)
add_slide_number(s19, 19)

# ==============================================================================
# SLIDE 20: CÁC NHÓM TẬP TÍNH PHỔ BIẾN Ở ĐỘNG VẬT
# ==============================================================================
s20 = new_slide(prs)
add_banner(s20, 'II. CÁC TẬP TÍNH THƯỜNG GẶP Ở ĐỘNG VẬT')

groups6 = [
    ('1. Tập tính kiếm ăn', 'Săn mồi, rình mồi, giăng tơ bắt sâu (mèo, hổ, nhện, đại bàng...).', C_ORANGE, C_YELLOW_BG),
    ('2. Bảo vệ lãnh thổ', 'Đánh dấu vùng sống bằng mùi/tiếng kêu, xua đuổi kẻ xâm phạm (chó sói, hổ, sư tử...).', C_DARK_RED, C_PINK_BG),
    ('3. Tập tính sinh sản', 'Khoe mẽ, múa, kêu gọi bạn tình, giao phối, làm tổ đẻ trứng (chim công, ếch, cá...).', C_PURPLE, C_PINK_BG),
    ('4. Chăm sóc con non', 'Ấp trứng, mớm mồi, cho con bú, dạy con săn mồi (chim, mèo, voi, chuột túi...).', C_GREEN, C_GREEN_BG),
    ('5. Tập tính di cư', 'Di chuyển theo mùa tránh rét/tìm nơi sinh sản (chim én, sếu, cá hồi, rùa biển...).', C_TITLE_BLUE, C_CALLOUT_BG),
    ('6. Tập tính sống theo đàn', 'Sống tập trung thành bầy đàn có phân công nhiệm vụ (ong, kiến, trâu rừng, cá voi...).', C_TEAL, C_TEAL_BG),
]
for idx, (gt, gd, bc, fc) in enumerate(groups6):
    r, c = divmod(idx, 3)
    x = 1.5 + c * 10.5
    y = 2.0 + r * 8.1
    card = add_textbox(s20, x, y, 9.8, 7.3, bg=fc, border_color=bc, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, gt, font_name=FONT_SANS, font_size=21, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(12)
    p2.line_spacing = 1.24
    add_rich_runs(p2, gd, font_name=FONT_MAIN, font_size=19.5, color=C_BLACK)
add_slide_number(s20, 20)

# ==============================================================================
# SLIDE 21: THẢO LUẬN CÂU 2 (TRANG 139) – TẬP TÍNH Ở NGƯỜI & ĐỘNG VẬT
# ==============================================================================
s21 = new_slide(prs)
add_banner(s21, 'II. THẢO LUẬN – VÍ DỤ TẬP TÍNH Ở NGƯỜI VÀ ĐỘNG VẬT')

add_textbox(s21, 1.5, 1.65, 30.8, 0.9,
            text='Câu 2 (Trang 139): Lấy thêm ví dụ về tập tính ở con người và ở các loài động vật khác:',
            font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY)

h_left = add_textbox(s21, 1.5, 2.8, 14.9, 14.7,
                     bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = h_left.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Tập tính ở CON NGƯỜI', font_name=FONT_SANS, font_size=24, bold=True, color=C_NAVY)
for k, v in [
    ('• Tập tính bẩm sinh: ', 'Trẻ sơ sinh cất tiếng khóc khi chào đời, phản xạ bú mẹ, giật mình khi nghe tiếng động lớn, nheo mắt khi chói nắng.'),
    ('• Tập tính học được (rất phong phú): ', 'Tập đi, tập nói, đọc – viết chữ, đi xe đạp, dừng lại khi gặp đèn đỏ, đánh răng trước khi ngủ, lễ phép chào hỏi người lớn, tự giác học bài mỗi tối.'),
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, k, font_size=20.5, bold=True, color=C_RED)
    add_rich_runs(pl, v, font_size=20, color=C_BLACK)

h_right = add_textbox(s21, 17.4, 2.8, 14.9, 14.7,
                      bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                      valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = h_right.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Tập tính ở ĐỘNG VẬT KHÁC', font_name=FONT_SANS, font_size=24, bold=True, color=C_GREEN)
for k, v in [
    ('• Tập tính bẩm sinh: ', 'Ong xây tổ hình lục giác và đi hút mật; tằm nhả tơ kéo kén; gấu Bắc Cực ngủ đông; cá hồi ngược dòng về nơi sinh ra để đẻ trứng.'),
    ('• Tập tính học được: ', 'Cá heo nhảy qua vòng tròn biểu diễn xiếc; chó nghiệp vụ đánh hơi tìm đồ; gà chạy ùa về khi nghe tiếng gọi của người nuôi; vẹt học nói tiếng người.'),
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, k, font_size=20.5, bold=True, color=C_NAVY)
    add_rich_runs(pl, v, font_size=20, color=C_BLACK)
add_slide_number(s21, 21)

# ==============================================================================
# SLIDE 22: 2. VAI TRÒ CỦA TẬP TÍNH (SGK TRANG 140)
# ==============================================================================
s22 = new_slide(prs)
add_banner(s22, 'II.2. VAI TRÒ CỦA TẬP TÍNH ĐỐI VỚI ĐỘNG VẬT')

b22 = add_textbox(s22, 1.5, 2.0, 30.8, 5.0,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.4, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
tf = b22.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_rich_runs(p0, 'VAI TRÒ CHUNG CỦA TẬP TÍNH (SGK trang 140):', font_name=FONT_SANS, font_size=21, bold=True, color=C_NAVY)
p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(10)
p1.line_spacing = 1.2
add_rich_runs(p1, 'Tập tính có vai trò quan trọng đối với đời sống động vật.\nNhờ có tập tính, động vật có thể thích ứng với môi trường, đảm bảo cho chúng tồn tại và phát triển.',
              font_size=21.5, bold=True, color=C_RED)

roles22 = [
    ('Duy trì sự sống', 'Tập tính kiếm ăn, di cư, ngủ đông giúp động vật có đủ thức ăn và vượt qua điều kiện thời tiết khắc nghiệt.', C_GREEN, C_GREEN_BG),
    ('Tự vệ & Bảo vệ loài', 'Tập tính sống theo đàn, bảo vệ lãnh thổ giúp chống lại thú dữ và giữ nguồn sống ổn định.', C_ORANGE, C_YELLOW_BG),
    ('Duy trì nòi giống', 'Tập tính ve vãn sinh sản, làm tổ, chăm sóc con non đảm bảo thế hệ sau sinh ra khoẻ mạnh, tỉ lệ sống cao.', C_PURPLE, C_PINK_BG),
]
for idx, (rt, rd, bc, fc) in enumerate(roles22):
    x = 1.5 + idx * 10.5
    card = add_textbox(s22, x, 7.7, 9.8, 9.6, bg=fc, border_color=bc, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, rt, font_name=FONT_SANS, font_size=23, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(14)
    p2.line_spacing = 1.25
    add_rich_runs(p2, rd, font_name=FONT_MAIN, font_size=20.5, color=C_BLACK)
add_slide_number(s22, 22)

# ==============================================================================
# SLIDE 23: HOÀN THÀNH BẢNG 33.2 (SGK TRANG 140)
# ==============================================================================
s23 = new_slide(prs)
add_banner(s23, 'II.2. THẢO LUẬN – HOÀN THÀNH BẢNG 33.2 (TRANG 140)')

add_textbox(s23, 1.4, 1.6, 31.0, 0.85,
            text='Hoàn thành Bảng 33.2: Nêu tác dụng của các tập tính sau đối với đời sống động vật:',
            font_name=FONT_MAIN, font_size=21.5, bold=True, color=C_NAVY)

rh23 = [1.25, 2.75, 2.95, 2.75, 2.75, 2.75]
t23_sh = s23.shapes.add_table(6, 2, Cm(1.4), Cm(2.6), Cm(31.0), Cm(sum(rh23)))
t23 = t23_sh.table
t23.columns[0].width = Cm(13.6)
t23.columns[1].width = Cm(17.4)
for i, h in enumerate(rh23):
    t23.rows[i].height = Cm(h)

fill_cell(t23.cell(0, 0), 'Tập tính ở động vật', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t23.cell(0, 1), 'Tác dụng đối với động vật', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

b33_2 = [
    ('Mèo bắt chuột thường rình mồi, vồ mồi, vờn mồi',
     'Giúp mèo săn bắt con mồi hiệu quả để có nguồn thức ăn duy trì sự sống (tập tính kiếm ăn).'),
    ('Chim công đực thường múa, khoe bộ lông sặc sỡ để quyến rũ chim công cái vào mùa sinh sản',
     'Thu hút bạn tình để giao phối, sinh sản và duy trì nòi giống (tập tính sinh sản).'),
    ('Chim én di cư về phương nam vào cuối mùa thu',
     'Tránh mùa đông giá rét và tìm nơi có khí hậu ấm áp, nguồn thức ăn dồi dào (tập tính di cư).'),
    ('Chó sói thường đánh dấu lãnh thổ bằng nước tiểu',
     'Xác định vùng sống, xua đuổi kẻ xâm phạm để bảo vệ nguồn thức ăn và nơi ở (bảo vệ lãnh thổ).'),
    ('Trâu rừng thường sống theo đàn',
     'Hỗ trợ nhau tìm kiếm thức ăn, bảo vệ con non và tăng sức mạnh chống lại kẻ thù ăn thịt.'),
]
anim_23 = []
yc = 2.6 + rh23[0]
for i, (tt, td) in enumerate(b33_2):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh23[i+1]
    fill_cell(t23.cell(i+1, 0), tt, font_size=18.5, bold=True, color=C_NAVY, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t23.cell(i+1, 1), '', bg=bg)
    b = add_textbox(s23, 15.1, yc + 0.06, 17.2, rh - 0.12, text=td, font_size=18.5, bold=True, color=C_RED, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_23.append(b.shape_id)
    yc += rh

add_click_appear_animations(s23, anim_23)
add_slide_number(s23, 23)

# ==============================================================================
# SLIDE 24: EM CÓ BIẾT? – CHIM TU HÚ (HÌNH 33.3, TRANG 140)
# ==============================================================================
s24 = new_slide(prs)
add_banner(s24, 'EM CÓ BIẾT? – TẬP TÍNH ĐẺ NHỜ KÌ LẠ CỦA CHIM TU HÚ')

# Left: Text card
c24 = add_textbox(s24, 1.2, 1.9, 17.4, 15.8,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf24 = c24.text_frame
p = tf24.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'Chim tu hú – Loài chim “có một không hai” trong tự nhiên:', font_size=22, bold=True, color=C_RED)
for k, v, col in [
    ('• Không tự làm tổ & ấp trứng: ', 'Chim tu hú mẹ không làm tổ hay chăm sóc con mà tìm cách đẻ trộm trứng vào tổ loài chim khác (thường là chim chích).', C_BLACK),
    ('• Ngụy trang hoàn hảo: ', 'Trứng chim tu hú có kích thước gần bằng và hoa văn rất giống trứng chim chích nên chim chích bố mẹ không nhận ra, vẫn ấp nở bình thường.', C_NAVY),
    ('• Tập tính bẩm sinh của con non: ', 'Trứng tu hú nở trước; chim tu hú non lập tức đẩy hết các chim chích non và trứng chưa nở ra khỏi tổ để độc chiếm toàn bộ nguồn thức ăn từ bố mẹ nuôi!', C_DARK_RED),
    ('• Bản chất: ', 'Đây là tập tính sinh sản BẨM SINH giúp loài chim tu hú bảo toàn nòi giống trong tự nhiên.', C_GREEN),
]:
    pl = tf24.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(11)
    pl.line_spacing = 1.18
    add_rich_runs(pl, k, font_size=19, bold=True, color=C_NAVY)
    add_rich_runs(pl, v, font_size=19, bold=(col != C_BLACK), color=col)

img_th = os.path.join(ASSETS_DIR, 'hinh_33_3_chim_tu_hu.png')
if os.path.exists(img_th):
    s24.shapes.add_picture(img_th, Cm(19.0), Cm(2.4), width=Cm(14.0))
add_slide_number(s24, 24)

# ==============================================================================
# SLIDE 25: EM CÓ THỂ – INFOGRAPHIC 4 THÓI QUEN TỐT
# ==============================================================================
s25 = new_slide(prs)
add_banner(s25, 'EM CÓ THỂ – HÌNH THÀNH CÁC THÓI QUEN TỐT')

inf_tq = os.path.join(ASSETS_DIR, 'infographic_thoi_quen_tot.png')
if os.path.exists(inf_tq):
    s25.shapes.add_picture(inf_tq, Cm(1.9), Cm(1.65), height=Cm(16.9))
add_slide_number(s25, 25)

# ==============================================================================
# SLIDE 26: HƯỚNG DẪN LẬP KẾ HOẠCH HÌNH THÀNH THÓI QUEN TỐT (TẬP TÍNH HỌC ĐƯỢC)
# ==============================================================================
s26 = new_slide(prs)
add_banner(s26, 'EM CÓ THỂ – LẬP KẾ HOẠCH RÈN LUYỆN THÓI QUEN TỐT')

add_textbox(s26, 1.4, 1.6, 31.0, 0.9,
            text='Mẫu kế hoạch vận dụng kiến thức cảm ứng & tập tính học được để hình thành thói quen tốt:',
            font_name=FONT_MAIN, font_size=21, bold=True, color=C_NAVY)

rh26 = [1.2, 2.75, 2.75, 2.75, 2.75]
t26_sh = s26.shapes.add_table(5, 4, Cm(1.4), Cm(2.6), Cm(31.0), Cm(sum(rh26)))
t26 = t26_sh.table
t26.columns[0].width = Cm(6.4)
t26.columns[1].width = Cm(8.2)
t26.columns[2].width = Cm(8.4)
t26.columns[3].width = Cm(8.0)
for i, h in enumerate(rh26):
    t26.rows[i].height = Cm(h)

for j, h in enumerate(['Thói quen mục tiêu', 'Tác nhân kích thích (Gợi nhắc)', 'Hành động lặp lại mỗi ngày', 'Kết quả sau 21 ngày']):
    fill_cell(t26.cell(0, j), h, font_size=19.5, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

plan_rows = [
    ('Dậy sớm lúc 6h00', 'Đặt đồng hồ báo thức xa giường lúc 6h00 sáng.', 'Nghe chuông là ngồi dậy ngay, mở cửa sổ và uống 1 cốc nước.', 'Cơ thể tự tỉnh giấc đúng 6h00, tinh thần sảng khoái.'),
    ('Tự học 19h30 – 21h00', 'Chuông nhắc giờ học & cất điện thoại sang phòng khác.', 'Ngồi vào bàn ôn bài, làm bài tập đúng khung giờ cố định.', 'Hình thành phản xạ tự giác ngồi vào bàn học mỗi tối.'),
    ('Chấp hành luật giao thông', 'Gặp đèn đỏ, vạch kẻ đường hoặc khi chuẩn bị đi xe.', 'Luôn dừng trước vạch khi đèn đỏ, tự giác đội mũ bảo hiểm.', 'Bảo vệ an toàn bản thân và xây dựng văn hoá giao thông.'),
    ('Đi ngủ đúng 22h00', 'Tắt thiết bị điện tử lúc 21h45, tắt đèn phòng ngủ.', 'Vệ sinh cá nhân, nằm nghỉ đúng 22h00 không lướt điện thoại.', 'Ngủ sâu giấc, tăng trưởng chiều cao & sức khoẻ tốt.'),
]
for i, row in enumerate(plan_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t26.cell(i+1, 0), row[0], font_size=19, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t26.cell(i+1, 1), row[1], font_size=18, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t26.cell(i+1, 2), row[2], font_size=18, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t26.cell(i+1, 3), row[3], font_size=18, bold=True, color=C_GREEN, align=PP_ALIGN.LEFT, bg=bg)

add_textbox(s26, 1.4, 16.0, 31.0, 1.85,
            text='Bí quyết khoa học: Thói quen tốt là một tập tính học được — cần lặp đi lặp lại đều đặn hằng ngày để củng cố đường liên hệ thần kinh bền vững!',
            font_name=FONT_SANS, font_size=18.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s26, 26)

# ==============================================================================
# SLIDE 27: MỞ MÀN PHẦN LUYỆN TẬP – 8 BÀI TRẮC NGHIỆM
# ==============================================================================
add_section_divider(
    prs, 27,
    'III. LUYỆN TẬP CỦNG CỐ – 8 BÀI TRẮC NGHIỆM',
    'THỬ THÁCH: KHÁM PHÁ THẾ GIỚI SINH VẬT',
    'Gồm 8 câu hỏi trắc nghiệm bao phủ toàn bộ Bài 33 (Nhận biết – Thông hiểu – Vận dụng)\nĐọc kĩ đề bài, chọn 1 đáp án đúng A, B, C hoặc D và kiểm tra lời giải chi tiết!',
    accent_col=C_ORANGE, bg_col=C_YELLOW_BG
)

# ==============================================================================
# SLIDES 28–35: 8 BÀI TRẮC NGHIỆM (Cân bằng đáp án: A:2, B:2, C:2, D:2)
# ==============================================================================
# Bài 1 -> C
add_mcq_slide(
    prs, 28, 1, 'Nhận biết',
    'Cảm ứng ở sinh vật được định nghĩa là gì?',
    [
        'Sự tăng lên về kích thước và khối lượng của cơ thể sinh vật.',
        'Quá trình trao đổi khí giữa cơ thể sinh vật với môi trường ngoài.',
        'Phản ứng của sinh vật đối với các kích thích đến từ môi trường.',
        'Quá trình sinh sản tạo ra các cá thể mới giống bố mẹ.',
    ],
    'C',
    'Theo SGK trang 138, cảm ứng là phản ứng của sinh vật đối với các kích thích đến từ môi trường.'
)

# Bài 2 -> A
add_mcq_slide(
    prs, 29, 2, 'Thông hiểu',
    'Hiện tượng rễ cây mọc uốn cong về phía nguồn nước và thân cây trầu bà quấn quanh giá thể lần lượt trả lời các tác nhân kích thích nào?',
    [
        'Nước và sự tiếp xúc (giá thể).',
        'Ánh sáng và nhiệt độ môi trường.',
        'Âm thanh và ánh sáng Mặt Trời.',
        'Nhiệt độ và sự tiếp xúc (giá thể).',
    ],
    'A',
    'Rễ cây hướng về nguồn nước do kích thích của nước (hướng nước); thân cây trầu bà bám leo vào cọc do kích thích của sự tiếp xúc (hướng tiếp xúc).'
)

# Bài 3 -> D
add_mcq_slide(
    prs, 30, 3, 'Nhận biết',
    'Vai trò quan trọng nhất của cảm ứng đối với sinh vật là gì?',
    [
        'Chỉ giúp thực vật nở hoa đẹp hơn vào mùa xuân.',
        'Làm giảm tốc độ sinh trưởng của cơ thể sinh vật.',
        'Giúp sinh vật hoàn toàn tách biệt khỏi môi trường sống.',
        'Giúp sinh vật thích ứng với những thay đổi của môi trường để tồn tại và phát triển.',
    ],
    'D',
    'Nhờ cảm ứng, sinh vật kịp thời tìm nguồn sống và tránh các điều kiện bất lợi, từ đó thích ứng với môi trường để tồn tại và phát triển.'
)

# Bài 4 -> B
add_mcq_slide(
    prs, 31, 4, 'Nhận biết',
    'Tập tính ở động vật là gì?',
    [
        'Phản ứng đơn lẻ của thực vật trước ánh sáng Mặt Trời.',
        'Một chuỗi những phản ứng trả lời các kích thích đến từ môi trường bên trong hoặc bên ngoài cơ thể, đảm bảo cho động vật tồn tại và phát triển.',
        'Sự lớn lên về chiều cao và cân nặng của động vật từ khi mới sinh.',
        'Quá trình tiêu hoá thức ăn diễn ra bên trong dạ dày của động vật.',
    ],
    'B',
    'Tập tính là chuỗi phản ứng trả lời các kích thích từ môi trường bên trong hoặc bên ngoài cơ thể giúp động vật tồn tại và phát triển.'
)

# Bài 5 -> A
add_mcq_slide(
    prs, 32, 5, 'Thông hiểu',
    'Ví dụ nào sau đây thuộc loại TẬP TÍNH HỌC ĐƯỢC ở động vật và con người?',
    [
        'Người đi đường dừng xe khi thấy đèn tín hiệu giao thông chuyển sang màu đỏ.',
        'Nhện giăng tơ bẫy côn trùng ngay từ khi mới lớn.',
        'Trẻ sơ sinh vừa chào đời đã biết khóc và bú mẹ.',
        'Chim én bay di cư về phương nam khi mùa thu kết thúc.',
    ],
    'A',
    'Dừng xe khi gặp đèn đỏ được hình thành qua quá trình học tập luật giao thông và rèn luyện hằng ngày → tập tính học được. Các đáp án B, C, D là tập tính bẩm sinh.'
)

# Bài 6 -> C
add_mcq_slide(
    prs, 33, 6, 'Thông hiểu',
    'Hành động chim công đực múa, xòe bộ lông sặc sỡ vào mùa xuân và chó sói dùng nước tiểu đánh dấu vùng sống lần lượt thuộc loại tập tính nào?',
    [
        'Tập tính di cư và tập tính chăm sóc con non.',
        'Tập tính kiếm ăn và tập tính sống theo đàn.',
        'Tập tính sinh sản và tập tính bảo vệ lãnh thổ.',
        'Tập tính học được và tập tính kiếm ăn.',
    ],
    'C',
    'Chim công đực múa khoe lông để thu hút bạn tình (tập tính sinh sản); chó sói đánh dấu bằng nước tiểu để cảnh báo kẻ xâm phạm (tập tính bảo vệ lãnh thổ).'
)

# Bài 7 -> D
add_mcq_slide(
    prs, 34, 7, 'Thông hiểu',
    'Tập tính sống theo đàn của trâu rừng (Hình 33.2b) mang lại lợi ích nào sau đây?',
    [
        'Giúp trâu rừng bay di cư sang vùng đất khác khi trời lạnh.',
        'Làm giảm khả năng tìm kiếm đồng cỏ và nguồn nước uống.',
        'Giúp mỗi cá thể trâu rừng tách biệt hoàn toàn khỏi bầy đàn.',
        'Hỗ trợ nhau tìm thức ăn, bảo vệ con non và tăng sức mạnh chống lại thú dữ ăn thịt.',
    ],
    'D',
    'Sống theo đàn giúp trâu rừng phối hợp cảnh giới, quây tròn bảo vệ con non và chống lại sư tử, hổ, báo hiệu quả hơn rất nhiều so với sống đơn lẻ.'
)

# Bài 8 -> B
add_mcq_slide(
    prs, 35, 8, 'Vận dụng',
    'Tập tính chim tu hú mẹ đẻ trứng vào tổ chim chích và chim tu hú non vừa nở đã biết đẩy các trứng khác ra khỏi tổ (Hình 33.3) thuộc loại tập tính nào?',
    [
        'Tập tính học được do chim tu hú non quan sát chim chích làm mẫu.',
        'Tập tính bẩm sinh (đặc trưng cho loài, sinh ra đã có giúp duy trì nòi giống).',
        'Hiện tượng cảm ứng hướng sáng ở thực vật.',
        'Thói quen ngẫu nhiên chỉ xảy ra ở một vài cá thể chim tu hú.',
    ],
    'B',
    'Chim tu hú non không hề gặp bố mẹ đẻ nhưng vừa nở đã tự biết đẩy trứng/chim chích non ra khỏi tổ để độc chiếm thức ăn → đây là tập tính bẩm sinh di truyền đặc trưng của loài.'
)

# ==============================================================================
# SLIDE 36: VẬN DỤNG THỰC TẾ 1 – TRỒNG TRỌT & NÔNG NGHIỆP
# ==============================================================================
s36 = new_slide(prs)
add_banner(s36, 'IV. VẬN DỤNG THỰC TẾ – NÔNG NGHIỆP & TRỒNG TRỌT')

add_textbox(s36, 1.5, 1.8, 30.8, 3.1,
            text='Tình huống 1: Trong nông nghiệp, người nông dân thường làm giàn cho cây mướp, bầu, bí leo và thắp bẫy đèn ngoài đồng ruộng vào ban đêm. Những việc làm này vận dụng kiến thức khoa học nào?',
            font_name=FONT_MAIN, font_size=20.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

a36 = add_textbox(s36, 1.5, 5.3, 30.8, 12.1,
                  bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf36 = a36.text_frame
p = tf36.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Giải thích vận dụng kiến thức Cảm ứng & Tập tính:', font_size=23, bold=True, color=C_RED)
for ln, is_b, col in [
    ('1. Làm giàn cho bầu, bí, mướp, đậu cô-ve leo: Vận dụng tính HƯỚNG TIẾP XÚC (cảm ứng với giá thể) của tua cuốn và thân leo → giúp cây bám leo vươn cao, đón nhiều ánh sáng quang hợp và sai quả.', True, C_NAVY),
    ('2. Thắp bẫy đèn bắt sâu bọ hại lúa vào ban đêm: Vận dụng tập tính HƯỚNG SÁNG BẨM SINH của nhiều loài côn trùng trưởng thành (bướm sâu đục thân, rầy nâu...) → thu hút chúng bay vào bẫy đèn để tiêu diệt, hạn chế thuốc trừ sâu hoá học!', True, C_DARK_RED),
    ('3. Bón phân ở rãnh xung quanh tán cây (không bón sát gốc): Vận dụng tính HƯỚNG HOÁ của rễ cây giúp rễ lan rộng, hút phân bón tối ưu.', False, C_BLACK),
]:
    pl = tf36.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.2
    add_rich_runs(pl, ln, font_size=20, bold=is_b, color=col)

add_click_appear_animations(s36, [a36.shape_id])
add_slide_number(s36, 36)

# ==============================================================================
# SLIDE 37: VẬN DỤNG THỰC TẾ 2 – CHĂN NUÔI & BỎ THÓI QUEN XẤU
# ==============================================================================
s37 = new_slide(prs)
add_banner(s37, 'IV. VẬN DỤNG THỰC TẾ – CHĂN NUÔI & ĐỜI SỐNG')

add_textbox(s37, 1.5, 1.8, 30.8, 3.1,
            text='Tình huống 2: a) Tại sao người nuôi cá, nuôi gà thường gõ kẻng hoặc gọi lớn trước mỗi lần cho ăn?\nb) Vận dụng kiến thức tập tính học được, làm thế nào để bỏ thói quen xấu (thức khuya chơi điện thoại)?',
            font_name=FONT_MAIN, font_size=20, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

a37 = add_textbox(s37, 1.5, 5.3, 30.8, 12.1,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf37 = a37.text_frame
p = tf37.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Giải đáp vận dụng:', font_size=23, bold=True, color=C_RED)
for ln, is_b, col in [
    ('a) Trong chăn nuôi: Lặp đi lặp lại tiếng kẻng/tiếng gọi gắn với việc rải thức ăn giúp hình thành TẬP TÍNH HỌC ĐƯỢC ở cá và gà. Về sau chỉ cần gõ kẻng, đàn vật nuôi tự tập trung lại một chỗ giúp dễ cho ăn, kiểm tra sức khoẻ và thu hoạch.', True, C_NAVY),
    ('b) Cách bỏ thói quen xấu (thức khuya chơi điện thoại): Vì thói quen xấu là tập tính học được nên hoàn toàn CÓ THỂ XOÁ BỎ bằng cách:', True, C_DARK_RED),
    ('   • Loại bỏ tác nhân kích thích: không để điện thoại cạnh giường ngủ sau 21h30.', False, C_BLACK),
    ('   • Thay thế bằng thói quen tốt mới: đọc sách giấy 15 phút, tắt đèn đi ngủ đúng 22h00 kiên trì liên tục nhiều tuần!', False, C_GREEN),
]:
    pl = tf37.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(11)
    pl.line_spacing = 1.2
    add_rich_runs(pl, ln, font_size=19.5, bold=is_b, color=col)

add_click_appear_animations(s37, [a37.shape_id])
add_slide_number(s37, 37)

# ==============================================================================
# SLIDE 38: EM ĐÃ HỌC – 4 KIẾN THỨC CỐT LÕI (SGK TRANG 140)
# ==============================================================================
s38 = new_slide(prs)
add_banner(s38, 'TỔNG KẾT – EM ĐÃ HỌC (SGK TRANG 140)')

core4 = [
    ('1. Cảm ứng', 'Cảm ứng là phản ứng của sinh vật đối với kích thích từ môi trường.', C_GREEN, C_GREEN_BG),
    ('2. Vai trò cảm ứng', 'Cảm ứng giúp sinh vật thích ứng với sự thay đổi của môi trường để tồn tại và phát triển.', C_TEAL, C_TEAL_BG),
    ('3. Tập tính', 'Tập tính là một chuỗi những phản ứng của động vật trả lời kích thích từ môi trường, đảm bảo cho động vật tồn tại và phát triển.', C_TITLE_BLUE, C_CALLOUT_BG),
    ('4. Vai trò tập tính', 'Tập tính giúp động vật thích ứng với môi trường sống để tồn tại và phát triển.', C_ORANGE, C_YELLOW_BG),
]
for idx, (hd, txt, bc, fc) in enumerate(core4):
    y = 1.9 + idx * 4.0
    add_textbox(s38, 1.5, y + 0.5, 5.4, 2.2, text=hd, font_name=FONT_SANS, font_size=21,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=bc, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s38, 7.3, y + 0.1, 25.1, 3.1, text=txt, font_name=FONT_MAIN, font_size=21.5,
                bold=True, color=C_NAVY, align=PP_ALIGN.LEFT, bg=fc, border_color=bc,
                border_pt=2.0, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
add_slide_number(s38, 38)

# ==============================================================================
# SLIDE 39: TỔNG KẾT BÀI 33 BẰNG SƠ ĐỒ TƯ DUY (Chuẩn Slide 23 mẫu!)
# ==============================================================================
s39 = new_slide(prs)
add_textbox(s39, 1.3, 0.45, 13.0, 2.7,
            text='Tổng kết bài 33 :\nCẢM ỨNG & TẬP TÍNH',
            font_name=FONT_SANS, font_size=23, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_WHITE, border_color=C_TITLE_BLUE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)

add_textbox(s39, 14.8, 0.45, 17.8, 2.75,
            text='Em có thể: • Hình thành các thói quen tốt cho bản thân.\n• Vận dụng kiến thức về cảm ứng, lập và thực hiện kế hoạch rèn thói quen tốt (thức dậy & đi ngủ đúng giờ, chấp hành an toàn giao thông...).',
            font_name=FONT_MAIN, font_size=15.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=C_PINK_BG, border_color=RGBColor(0xB0, 0x4A, 0x8C),
            border_pt=1.8, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.14)

mm_img = os.path.join(ASSETS_DIR, 'so_do_tu_duy_bai33.png')
if os.path.exists(mm_img):
    s39.shapes.add_picture(mm_img, Cm(1.0), Cm(3.45), width=Cm(31.8))
add_slide_number(s39, 39)

# ==============================================================================
# SLIDE 40: HƯỚNG DẪN HỌC Ở NHÀ & KẾT THÚC TIẾT HỌC
# ==============================================================================
s40 = new_slide(prs)
add_banner(s40, 'HƯỚNG DẪN HỌC TẬP Ở NHÀ')

hw = add_textbox(s40, 1.6, 2.1, 30.6, 9.6,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf40 = hw.text_frame
p = tf40.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'Nhiệm vụ về nhà cho học sinh:', font_size=25, bold=True, color=C_RED)
for item in [
    '1. Học thuộc khái niệm, vai trò của cảm ứng và tập tính; phân biệt rõ tập tính bẩm sinh và tập tính học được; vẽ lại Sơ đồ tư duy Bài 33 vào vở.',
    '2. Thực hành “Em có thể”: Tự lập bảng kế hoạch rèn luyện 1 thói quen tốt (ví dụ: dậy sớm 6h00 hoặc tự học 19h30) và đánh dấu theo dõi trong 2 tuần.',
    '3. Đọc và chuẩn bị trước Bài 34: Vận dụng hiện tượng cảm ứng ở sinh vật vào thực tiễn.',
]:
    pi = tf40.add_paragraph()
    pi.alignment = PP_ALIGN.LEFT
    pi.space_before = Pt(14)
    pi.line_spacing = 1.24
    add_rich_runs(pi, item, font_size=21, color=C_BLACK)

thanks = add_textbox(s40, 5.4, 12.6, 23.0, 4.6,
                     bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.4, rounded=True,
                     valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
tft = thanks.text_frame
pt0 = tft.paragraphs[0]
pt0.alignment = PP_ALIGN.CENTER
add_rich_runs(pt0, 'CẢM ƠN CÁC EM ĐÃ CHÚ Ý LẮNG NGHE!', font_name=FONT_SANS, font_size=30, bold=True, color=C_GREEN)
pt1 = tft.add_paragraph()
pt1.alignment = PP_ALIGN.CENTER
pt1.space_before = Pt(10)
add_rich_runs(pt1, 'Chúc các em học tốt môn Khoa học tự nhiên 7!', font_name=FONT_MAIN, font_size=23, italic=True, color=C_NAVY)
add_slide_number(s40, 40)

# ===== VERIFY EXACTLY 40 SLIDES & SAVE =====
assert len(prs.slides) == 40, f'Expected 40 slides, got {len(prs.slides)}'
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
prs.save(OUT_PATH)
print(f'Successfully generated {OUT_PATH} with EXACTLY {len(prs.slides)} slides ({os.path.getsize(OUT_PATH):,} bytes)')
