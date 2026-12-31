# -*- coding: utf-8 -*-
"""
Script tạo bài giảng PowerPoint 40 SLIDE (gồm 8 bài trắc nghiệm):
KHTN 7 (Kết nối tri thức) - Chương IX - Bài 36:
KHÁI QUÁT VỀ SINH TRƯỞNG VÀ PHÁT TRIỂN Ở SINH VẬT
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
ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai36_SinhTruong\assets'
COVER_DIR  = r'c:\Antigravity_Thanh\San_Pham\PPT_Bai11_Muoi\assets\cover_from_sample'
OUT_PATH   = r'c:\Antigravity_Thanh\San_Pham\KHTN7-SINHHOC-36-SinhTruongVaPhatTrien_40Slide.pptx'

# ===== COLOR PALETTE =====
C_BANNER_BG   = RGBColor(0xE2, 0xEF, 0xDA)  # Soft sage green top banner
C_RED         = RGBColor(0xFF, 0x00, 0x00)
C_DARK_RED    = RGBColor(0xC0, 0x00, 0x00)
C_NAVY        = RGBColor(0x1F, 0x49, 0x7D)
C_TITLE_BLUE  = RGBColor(0x44, 0x72, 0xC4)
C_TEAL        = RGBColor(0x00, 0x79, 0x6B)  # Biology accent teal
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
              margin_tb=0.08, margin_lr=0.20, line_spacing=1.12):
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
    add_rich_runs(p1, main_title, font_name=FONT_MAIN, font_size=38, bold=True, color=C_RED)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(18)
    add_rich_runs(p2, subtitle, font_name=FONT_MAIN, font_size=23, italic=True, color=C_NAVY)
    add_slide_number(s, num)
    return s

def add_mcq_slide(prs, slide_num, q_idx, level_tag, q_text, options, correct_letter, explanation):
    """Dedicated single-question MCQ slide: big readable 24pt font + click-to-reveal answer box."""
    s = new_slide(prs)
    add_banner(s, f'LUYỆN TẬP TRẮC NGHIỆM – BÀI {q_idx} / 8')

    # Badge top left & right of slide body
    add_textbox(s, 1.5, 1.75, 9.8, 1.05, text=f'CÂU HỎI TRẮC NGHIỆM {q_idx}',
                font_name=FONT_SANS, font_size=17.5, bold=True, color=C_WHITE,
                align=PP_ALIGN.CENTER, bg=C_NAVY, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s, 24.4, 1.75, 8.0, 1.05, text=f'Mức độ: {level_tag}',
                font_name=FONT_SANS, font_size=17.5, bold=True, color=C_TEAL,
                align=PP_ALIGN.CENTER, bg=C_TEAL_BG, border_color=C_TEAL, border_pt=1.5,
                rounded=True, valign=MSO_ANCHOR.MIDDLE)

    # Question box
    add_textbox(s, 1.5, 3.05, 30.9, 3.05,
                text=f'Câu {q_idx}: {q_text}',
                font_name=FONT_MAIN, font_size=22.5, bold=True, color=C_NAVY,
                align=PP_ALIGN.LEFT, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0,
                rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

    # 4 Option cards in 2x2 grid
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
        opt_fs = 18.5 if len(options[idx]) > 75 else 20
        add_rich_runs(po, f'{letters[idx]}. ', font_name=FONT_SANS, font_size=21, bold=True, color=C_RED)
        add_rich_runs(po, options[idx], font_name=FONT_MAIN, font_size=opt_fs, color=C_BLACK)

    # Animated Answer & Explanation box at bottom
    ans_box = add_textbox(s, 1.5, 13.7, 30.9, 4.1,
                          bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
                          rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfa = ans_box.text_frame
    pa0 = tfa.paragraphs[0]
    pa0.alignment = PP_ALIGN.LEFT
    add_rich_runs(pa0, f'→ Đáp án đúng: {correct_letter}', font_name=FONT_SANS, font_size=23, bold=True, color=C_RED)
    pa1 = tfa.add_paragraph()
    pa1.alignment = PP_ALIGN.LEFT
    pa1.space_before = Pt(8)
    pa1.line_spacing = 1.18
    add_rich_runs(pa1, f'Giải thích: {explanation}', font_name=FONT_MAIN, font_size=20, bold=False, color=C_BLACK)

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

tb1 = add_textbox(s1, 2.2, 3.6, 29.4, 7.6, align=PP_ALIGN.CENTER)
tf = tb1.text_frame
p0 = tf.paragraphs[0]
p0.alignment = PP_ALIGN.CENTER
add_rich_runs(p0, 'KHOA HỌC TỰ NHIÊN 7 – PHÂN MÔN SINH HỌC', font_name=FONT_SANS, font_size=22, bold=True, color=C_RED)
p1 = tf.add_paragraph()
p1.alignment = PP_ALIGN.CENTER
p1.space_before = Pt(14)
add_rich_runs(p1, 'BÀI 36:', font_name=FONT_MAIN, font_size=44, bold=True, color=C_TITLE_BLUE)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.CENTER
p2.space_before = Pt(6)
add_rich_runs(p2, 'KHÁI QUÁT VỀ SINH TRƯỞNG\nVÀ PHÁT TRIỂN Ở SINH VẬT', font_name=FONT_MAIN, font_size=42, bold=True, color=C_TITLE_BLUE)

# ==============================================================================
# SLIDE 2: MỤC TIÊU CẦN ĐẠT (4 mục tiêu SGK trang 148)
# ==============================================================================
s2 = new_slide(prs)
add_banner(s2, 'MỤC TIÊU BÀI HỌC (SGK TRANG 148)')

goals = [
    ('Mục tiêu 1', 'Phát biểu được khái niệm sinh trưởng và phát triển ở sinh vật.', C_GREEN, C_GREEN_BG),
    ('Mục tiêu 2', 'Nêu được mối quan hệ mật thiết giữa sinh trưởng và phát triển.', C_TITLE_BLUE, C_CALLOUT_BG),
    ('Mục tiêu 3', 'Chỉ ra được mô phân sinh trên sơ đồ cắt ngang thân cây hai lá mầm và trình bày được chức năng của mô phân sinh làm cây lớn lên.', C_ORANGE, C_YELLOW_BG),
    ('Mục tiêu 4', 'Dựa vào hình vẽ vòng đời của một sinh vật, trình bày được các giai đoạn sinh trưởng và phát triển của sinh vật đó.', C_PURPLE, C_PINK_BG),
]
for idx, (tag, txt, bc, fc) in enumerate(goals):
    y = 2.0 + idx * 3.9
    add_textbox(s2, 1.5, y + 0.55, 4.6, 2.1, text=tag, font_name=FONT_SANS, font_size=22,
                bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, bg=bc, rounded=True, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s2, 6.6, y + 0.15, 25.8, 3.0, text=txt, font_name=FONT_MAIN, font_size=22,
                bold=True, color=C_NAVY, align=PP_ALIGN.LEFT, bg=fc, border_color=bc,
                border_pt=2.0, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
add_slide_number(s2, 2)

# ==============================================================================
# SLIDE 3: TIẾN TRÌNH 4 HOẠT ĐỘNG HỌC TẬP
# ==============================================================================
s3 = new_slide(prs)
add_banner(s3, 'TIẾN TRÌNH CÁC HOẠT ĐỘNG HỌC TẬP')

acts = [
    ('HOẠT ĐỘNG 1', 'Khởi động &\nĐặt vấn đề', 'Quan sát sự lớn lên và biến đổi của sinh vật quanh em.', C_ORANGE, C_YELLOW_BG),
    ('HOẠT ĐỘNG 2', 'I. Sinh trưởng &\nPhát triển', 'Khái niệm, vòng đời cây cam & ếch, mối quan hệ ST – PT.', C_GREEN, C_GREEN_BG),
    ('HOẠT ĐỘNG 3', 'II. Mô phân sinh\nở thực vật', 'Mô phân sinh đỉnh, bên, lóng & chức năng làm cây lớn lên.', C_TITLE_BLUE, C_CALLOUT_BG),
    ('HOẠT ĐỘNG 4', '8 Bài trắc nghiệm\n& Vận dụng', 'Thử thách 8 câu trắc nghiệm, vận dụng thực tế & sơ đồ tư duy.', C_PURPLE, C_PINK_BG),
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
# SLIDE 4: KHỞI ĐỘNG – TÌNH HUỐNG MỞ ĐẦU (SGK trang 148)
# ==============================================================================
s4 = new_slide(prs)
add_banner(s4, 'KHỞI ĐỘNG – QUAN SÁT THẾ GIỚI SỐNG')

add_textbox(s4, 1.6, 1.9, 30.6, 4.4,
            text='Mỗi sinh vật từ khi hình thành, sinh ra và lớn lên đều trải qua quá trình sinh trưởng và phát triển.\nVậy quá trình sinh trưởng và phát triển là gì? Các quá trình này diễn ra như thế nào?',
            font_name=FONT_MAIN, font_size=21.5, bold=True, italic=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

# 3 everyday examples
ex4 = [
    ('Ví dụ 1: Hạt đậu nảy mầm', 'Từ một hạt đậu nhỏ bé, sau khi gieo xuống đất ẩm sẽ nảy mầm thành cây non, lớn dần, ra hoa và tạo quả đậu mới.', C_GREEN, C_GREEN_BG),
    ('Ví dụ 2: Gà con lớn lên', 'Từ quả trứng nở ra gà con nhỏ nhẹ, sau vài tháng tăng cân nặng, mọc lông vũ, trổ mào trở thành gà trống / gà mái trưởng thành.', C_ORANGE, C_YELLOW_BG),
    ('Ví dụ 3: Nòng nọc thành ếch', 'Trứng ếch nở thành nòng nọc bơi dưới nước bằng đuôi, sau đó mọc 4 chân, tiêu biến đuôi và lên cạn sống như ếch trưởng thành.', C_TITLE_BLUE, C_CALLOUT_BG),
]
for idx, (t, d_t, bc, fc) in enumerate(ex4):
    x = 1.6 + idx * 10.4
    card = add_textbox(s4, x, 7.1, 9.8, 10.2, bg=fc, border_color=bc, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, t, font_name=FONT_SANS, font_size=22, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(14)
    p2.line_spacing = 1.25
    add_rich_runs(p2, d_t, font_name=FONT_MAIN, font_size=20.5, color=C_BLACK)
add_slide_number(s4, 4)

# ==============================================================================
# SLIDE 5: CHUYỂN MỤC I – SINH TRƯỞNG VÀ PHÁT TRIỂN Ở SINH VẬT
# ==============================================================================
add_section_divider(
    prs, 5,
    'I. SINH TRƯỞNG VÀ PHÁT TRIỂN Ở SINH VẬT',
    '1. Sinh trưởng, phát triển là gì?',
    'Khám phá bản chất tế bào của sự lớn lên và biến đổi hình thái ở thực vật và động vật',
    accent_col=C_GREEN, bg_col=C_GREEN_BG
)

# ==============================================================================
# SLIDE 6: KHÁI NIỆM SINH TRƯỞNG
# ==============================================================================
s6 = new_slide(prs)
add_banner(s6, 'I. SINH TRƯỞNG VÀ PHÁT TRIỂN Ở SINH VẬT')

add_textbox(s6, 1.5, 1.75, 18.0, 0.9, text='a) Khái niệm Sinh trưởng',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

b6 = add_textbox(s6, 1.5, 2.85, 30.8, 4.4,
                 bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.4, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf6 = b6.text_frame
p = tf6.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
p.line_spacing = 1.25
add_rich_runs(p, '• Sinh trưởng ', font_size=26, bold=True, color=C_RED)
add_rich_runs(p, 'là sự tăng về kích thước và khối lượng của cơ thể do sự tăng lên về số lượng và kích thước tế bào, nhờ đó cơ thể lớn lên.', font_size=25, bold=True, color=C_DARK_RED)

# 2 key mechanisms + examples
m6 = add_textbox(s6, 1.5, 7.9, 14.9, 9.6,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfm = m6.text_frame
pm0 = tfm.paragraphs[0]
pm0.alignment = PP_ALIGN.LEFT
add_rich_runs(pm0, 'Cơ sở của sự sinh trưởng:', font_size=23, bold=True, color=C_NAVY)
for line in [
    '1. Sự phân chia tế bào (nguyên phân) → làm tăng số lượng tế bào.',
    '2. Sự lớn lên của từng tế bào → làm tăng kích thước và khối lượng tế bào.',
    '⇒ Kết quả: Cơ thể sinh vật tăng chiều cao, chiều dài, đường kính và cân nặng.',
]:
    pm = tfm.add_paragraph()
    pm.alignment = PP_ALIGN.LEFT
    pm.space_before = Pt(12)
    pm.line_spacing = 1.22
    add_rich_runs(pm, line, font_size=20.5, bold=line.startswith('⇒'), color=C_RED if line.startswith('⇒') else C_BLACK)

e6 = add_textbox(s6, 17.4, 7.9, 14.9, 9.6,
                 bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=1.8, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tfe = e6.text_frame
pe0 = tfe.paragraphs[0]
pe0.alignment = PP_ALIGN.LEFT
add_rich_runs(pe0, 'Ví dụ về sinh trưởng:', font_size=23, bold=True, color=C_ORANGE)
for line in [
    '• Cây cam cao thêm từ 20 cm lên 2 m, thân cây to dần ra, tán lá rộng thêm.',
    '• Trẻ em tăng chiều cao và cân nặng từ lúc sơ sinh đến tuổi thiếu niên.',
    '• Con lợn tăng khối lượng từ 2 kg lúc mới sinh lên 80 kg sau vài tháng nuôi.',
]:
    pe = tfe.add_paragraph()
    pe.alignment = PP_ALIGN.LEFT
    pe.space_before = Pt(12)
    pe.line_spacing = 1.22
    add_rich_runs(pe, line, font_size=20.5, color=C_BLACK)
add_slide_number(s6, 6)

# ==============================================================================
# SLIDE 7: KHÁI NIỆM PHÁT TRIỂN
# ==============================================================================
s7 = new_slide(prs)
add_banner(s7, 'I. SINH TRƯỞNG VÀ PHÁT TRIỂN Ở SINH VẬT')

add_textbox(s7, 1.5, 1.75, 18.0, 0.9, text='b) Khái niệm Phát triển',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY)

b7 = add_textbox(s7, 1.5, 2.85, 30.8, 3.8,
                 bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.4, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf7 = b7.text_frame
p = tf7.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
p.line_spacing = 1.25
add_rich_runs(p, '• Phát triển ', font_size=26, bold=True, color=C_RED)
add_rich_runs(p, 'bao gồm sinh trưởng, phân hoá tế bào, phát sinh hình thái cơ quan và cơ thể.', font_size=26, bold=True, color=C_DARK_RED)

# 3 pillars of development
pillars = [
    ('1. Sinh trưởng', 'Tăng số lượng và kích thước tế bào giúp cơ thể và các cơ quan lớn lên về kích thước, khối lượng.', C_GREEN, C_GREEN_BG),
    ('2. Phân hoá tế bào', 'Các tế bào biến đổi về cấu trúc và chức năng để tạo thành các mô chuyên hoá (mô dẫn, mô cơ, mô thần kinh...).', C_TITLE_BLUE, C_CALLOUT_BG),
    ('3. Phát sinh hình thái', 'Hình thành nên các cơ quan mới (rễ, thân, lá, hoa, quả ở cây; chân, phổi ở ếch...) tạo nên hình dạng đặc trưng của cơ thể.', C_ORANGE, C_YELLOW_BG),
]
for idx, (pt, pd, bc, fc) in enumerate(pillars):
    x = 1.5 + idx * 10.5
    card = add_textbox(s7, x, 7.4, 9.8, 10.0, bg=fc, border_color=bc, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    pc0 = tfc.paragraphs[0]
    pc0.alignment = PP_ALIGN.CENTER
    add_rich_runs(pc0, pt, font_name=FONT_SANS, font_size=23, bold=True, color=bc)
    pc1 = tfc.add_paragraph()
    pc1.alignment = PP_ALIGN.LEFT
    pc1.space_before = Pt(16)
    pc1.line_spacing = 1.25
    add_rich_runs(pc1, pd, font_name=FONT_MAIN, font_size=20.5, color=C_BLACK)
add_slide_number(s7, 7)

# ==============================================================================
# SLIDE 8: SO SÁNH PHÂN BIỆT SINH TRƯỞNG VÀ PHÁT TRIỂN
# ==============================================================================
s8 = new_slide(prs)
add_banner(s8, 'I. SINH TRƯỞNG VÀ PHÁT TRIỂN Ở SINH VẬT')

add_textbox(s8, 1.4, 1.65, 31.0, 0.9,
            text='So sánh điểm khác nhau cơ bản giữa Sinh trưởng và Phát triển:',
            font_name=FONT_MAIN, font_size=24, bold=True, color=C_NAVY)

rh8 = [1.4, 3.1, 3.1, 3.5, 3.5]
t8_sh = s8.shapes.add_table(5, 3, Cm(1.4), Cm(2.7), Cm(31.0), Cm(sum(rh8)))
t8 = t8_sh.table
t8.columns[0].width = Cm(6.0)
t8.columns[1].width = Cm(12.5)
t8.columns[2].width = Cm(12.5)
for i, h in enumerate(rh8):
    t8.rows[i].height = Cm(h)

fill_cell(t8.cell(0, 0), 'Tiêu chí', font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)
fill_cell(t8.cell(0, 1), 'SINH TRƯỞNG', font_size=21, bold=True, color=C_WHITE, bg=C_GREEN)
fill_cell(t8.cell(0, 2), 'PHÁT TRIỂN', font_size=21, bold=True, color=C_WHITE, bg=C_ORANGE)

cmp8 = [
    ('Bản chất',
     'Thay đổi về LƯỢNG: tăng kích thước và khối lượng của cơ thể.',
     'Thay đổi toàn diện cả LƯỢNG và CHẤT: sinh trưởng + phân hoá tế bào + phát sinh hình thái.'),
    ('Biểu hiện\nbên ngoài',
     'Cơ thể dài ra, cao lên, to hơn, nặng thêm.',
     'Xuất hiện cơ quan mới, biến đổi hình thái và hoàn thiện chức năng sinh lí (ra hoa, kết quả, mọc chân...).'),
    ('Ví dụ ở\nthực vật',
     'Cây cam tăng chiều cao thân, tăng đường kính gốc, kích thước lá to dần.',
     'Hạt nảy mầm tạo rễ/thân/lá → cây trưởng thành ra hoa, kết quả và tạo hạt.'),
    ('Ví dụ ở\nđộng vật',
     'Nòng nọc to dần lên; ếch con tăng kích thước và khối lượng cơ thể.',
     'Trứng nở thành nòng nọc → mọc 4 chân, tiêu biến đuôi, hình thành phổi thành ếch trưởng thành.'),
]
for i, row in enumerate(cmp8):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t8.cell(i+1, 0), row[0], font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t8.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t8.cell(i+1, 2), row[2], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s8, 8)

# ==============================================================================
# SLIDE 9: QUAN SÁT HÌNH 36.1a – VÒNG ĐỜI CỦA CÂY CAM
# ==============================================================================
s9 = new_slide(prs)
add_banner(s9, 'I. QUAN SÁT HÌNH 36.1a – VÒNG ĐỜI CỦA CÂY CAM')

img_cam = os.path.join(ASSETS_DIR, 'hinh_36_1a_cay_cam.jpg')
if os.path.exists(img_cam):
    s9.shapes.add_picture(img_cam, Cm(1.0), Cm(1.7), height=Cm(16.2))

c9 = add_textbox(s9, 23.0, 2.0, 9.8, 15.6,
                 bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0, rounded=True,
                 valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf9 = c9.text_frame
p = tf9.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, '5 MỐC TRONG VÒNG ĐỜI CÂY CAM', font_name=FONT_SANS, font_size=20, bold=True, color=C_GREEN)
for step in [
    '1. Hạt cam (chứa phôi)',
    '2. Hạt nảy mầm (mọc rễ mầm & chồi mầm)',
    '3. Cây con (có rễ, thân, lá non)',
    '4. Cây trưởng thành (tán lá xum xuê, rễ sâu)',
    '5. Ra hoa, kết quả (tạo quả cam chứa hạt mới)',
]:
    ps = tf9.add_paragraph()
    ps.alignment = PP_ALIGN.LEFT
    ps.space_before = Pt(14)
    ps.line_spacing = 1.2
    add_rich_runs(ps, step, font_size=19, bold=True, color=C_NAVY)
add_slide_number(s9, 9)

# ==============================================================================
# SLIDE 10: QUAN SÁT HÌNH 36.1b – VÒNG ĐỜI CỦA ẾCH
# ==============================================================================
s10 = new_slide(prs)
add_banner(s10, 'I. QUAN SÁT HÌNH 36.1b – VÒNG ĐỜI CỦA ẾCH')

img_ech = os.path.join(ASSETS_DIR, 'hinh_36_1b_vong_doi_ech.jpg')
if os.path.exists(img_ech):
    s10.shapes.add_picture(img_ech, Cm(1.0), Cm(1.7), height=Cm(16.2))

c10 = add_textbox(s10, 23.0, 2.0, 9.8, 15.6,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.0, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf10 = c10.text_frame
p = tf10.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, '5 MỐC TRONG VÒNG ĐỜI CỦA ẾCH', font_name=FONT_SANS, font_size=20, bold=True, color=C_NAVY)
for step in [
    '1. Trứng đã thụ tinh (đẻ thành đám dưới nước)',
    '2. Ấu trùng – Nòng nọc (bơi bằng đuôi, thở mang)',
    '3. Nòng nọc mọc 2 chân sau, kích thước lớn dần',
    '4. Ếch con (đủ 4 chân, đuôi ngắn dần, thở phổi)',
    '5. Ếch trưởng thành (rụng hẳn đuôi, sinh sản)',
]:
    ps = tf10.add_paragraph()
    ps.alignment = PP_ALIGN.LEFT
    ps.space_before = Pt(14)
    ps.line_spacing = 1.2
    add_rich_runs(ps, step, font_size=19, bold=True, color=C_NAVY)
add_slide_number(s10, 10)

# ==============================================================================
# SLIDE 11: THẢO LUẬN (Trang 149) – DẤU HIỆU SINH TRƯỞNG Ở CÂY CAM & ẾCH
# ==============================================================================
s11 = new_slide(prs)
add_banner(s11, 'I. THẢO LUẬN – NHẬN BIẾT DẤU HIỆU SINH TRƯỞNG')

add_textbox(s11, 1.5, 1.8, 30.8, 2.2,
            text='Câu hỏi (SGK trang 149): Quan sát Hình 36.1, hãy mô tả các dấu hiệu thể hiện sự SINH TRƯỞNG ở cây cam và ở ếch?',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

a11_1 = add_textbox(s11, 1.5, 4.6, 14.9, 12.6,
                    bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = a11_1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Dấu hiệu SINH TRƯỞNG ở cây cam', font_name=FONT_SANS, font_size=23, bold=True, color=C_GREEN)
for ln in [
    '• Kích thước và chiều dài rễ tăng lên, rễ ăn sâu và lan rộng.',
    '• Thân cây cao lên và đường kính thân ngày càng to ra.',
    '• Số lượng cành, lá ngày càng nhiều; diện tích lá tăng lên.',
    '• Quả cam từ nhỏ lớn dần về kích thước và khối lượng cho đến khi chín.',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.22
    add_rich_runs(pl, ln, font_size=20.5, bold=True, color=C_DARK_RED)

a11_2 = add_textbox(s11, 17.4, 4.6, 14.9, 12.6,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = a11_2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Dấu hiệu SINH TRƯỞNG ở ếch', font_name=FONT_SANS, font_size=23, bold=True, color=C_NAVY)
for ln in [
    '• Phôi phát triển trong trứng lớn dần lên thành nòng nọc.',
    '• Nòng nọc tăng dần về chiều dài cơ thể và khối lượng.',
    '• Ếch con lớn dần lên về kích thước cơ thể, chân dài và khỏe hơn.',
    '• Khối lượng cơ thể tăng mạnh từ ếch con thành ếch trưởng thành.',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.22
    add_rich_runs(pl, ln, font_size=20.5, bold=True, color=C_DARK_RED)

add_click_appear_animations(s11, [a11_1.shape_id, a11_2.shape_id])
add_slide_number(s11, 11)

# ==============================================================================
# SLIDE 12: THẢO LUẬN (Trang 149) – BIẾN ĐỔI THỂ HIỆN SỰ PHÁT TRIỂN
# ==============================================================================
s12 = new_slide(prs)
add_banner(s12, 'I. THẢO LUẬN – NHẬN BIẾT BIỂU HIỆN PHÁT TRIỂN')

add_textbox(s12, 1.5, 1.8, 30.8, 2.2,
            text='Câu hỏi (SGK trang 149): Những biến đổi nào diễn ra trong đời sống của cây cam và ếch thể hiện sự PHÁT TRIỂN?',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

a12_1 = add_textbox(s12, 1.5, 4.6, 14.9, 12.6,
                    bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = a12_1.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Biểu hiện PHÁT TRIỂN ở cây cam', font_name=FONT_SANS, font_size=23, bold=True, color=C_GREEN)
for ln in [
    '• Hạt nảy mầm phát sinh rễ mầm, thân mầm và lá mầm (cơ quan mới).',
    '• Phân hoá tế bào tạo đầy đủ hệ rễ, thân, cành, lá hoàn chỉnh.',
    '• Đến giai đoạn trưởng thành, cây xuất hiện cơ quan sinh sản: ra hoa, thụ phấn, kết quả và tạo hạt mới.',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, ln, font_size=20.5, bold=True, color=C_DARK_RED)

a12_2 = add_textbox(s12, 17.4, 4.6, 14.9, 12.6,
                    bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                    valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = a12_2.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
add_rich_runs(p, 'Biểu hiện PHÁT TRIỂN ở ếch', font_name=FONT_SANS, font_size=23, bold=True, color=C_NAVY)
for ln in [
    '• Trứng thụ tinh phân chia và biến đổi hình thái thành nòng nọc.',
    '• Nòng nọc biến thái: mọc 2 chân sau → mọc 2 chân trước → đuôi ngắn dần rồi tiêu biến hoàn toàn.',
    '• Chuyển từ hô hấp bằng mang dưới nước sang hô hấp bằng phổi và da trên cạn; trưởng thành có khả năng sinh sản.',
]:
    pl = tf.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, ln, font_size=20.5, bold=True, color=C_DARK_RED)

add_click_appear_animations(s12, [a12_1.shape_id, a12_2.shape_id])
add_slide_number(s12, 12)

# ==============================================================================
# SLIDE 13: 2. CÁC GIAI ĐOẠN SINH TRƯỞNG & PHÁT TRIỂN – CÂY CAM
# ==============================================================================
s13 = new_slide(prs)
add_banner(s13, 'I.2. CÁC GIAI ĐOẠN SINH TRƯỞNG VÀ PHÁT TRIỂN – CÂY CAM')

add_textbox(s13, 1.4, 1.6, 31.0, 0.9,
            text='Phân tích chi tiết 5 giai đoạn sinh trưởng và phát triển trong vòng đời cây cam:',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY)

rh13 = [1.3, 2.7, 2.7, 2.7, 2.7, 2.7]
t13_sh = s13.shapes.add_table(6, 3, Cm(1.4), Cm(2.65), Cm(31.0), Cm(sum(rh13)))
t13 = t13_sh.table
t13.columns[0].width = Cm(6.4)
t13.columns[1].width = Cm(12.3)
t13.columns[2].width = Cm(12.3)
for i, h in enumerate(rh13):
    t13.rows[i].height = Cm(h)

for j, h in enumerate(['Giai đoạn', 'Đặc điểm hình thái & sinh lí', 'Biểu hiện Sinh trưởng / Phát triển']):
    fill_cell(t13.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_GREEN)

cam_stages = [
    ('1. Hạt', 'Hạt khô chứa phôi nghỉ, vỏ hạt bảo vệ phôi và chất dự trữ.', 'Chuẩn bị điều kiện (nước, nhiệt độ, O_{2}) để bắt đầu vòng đời.'),
    ('2. Hạt nảy mầm', 'Vỏ hạt nứt, rễ mầm mọc hướng xuống đất, chồi mầm vươn lên.', 'Phân chia tế bào mạnh, phát sinh cơ quan sinh dưỡng đầu tiên.'),
    ('3. Cây con', 'Hình thành thân non, vài lá thật màu xanh bắt đầu quang hợp.', 'Sinh trưởng nhanh về chiều dài rễ, chiều cao thân và số lá.'),
    ('4. Cây trưởng thành', 'Bộ rễ ăn sâu, thân gỗ chắc, tán cành lá phát triển xum xuê.', 'Tích luỹ chất dinh dưỡng mạnh, tăng mạnh kích thước & khối lượng.'),
    ('5. Ra hoa, kết quả', 'Cây nở hoa trắng, thụ phấn – thụ tinh tạo quả cam và hạt mới.', 'Phát triển cơ quan sinh sản hoàn chỉnh, khép kín vòng đời.'),
]
for i, row in enumerate(cam_stages):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t13.cell(i+1, 0), row[0], font_size=20, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t13.cell(i+1, 1), row[1], font_size=18.5, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t13.cell(i+1, 2), row[2], font_size=18.5, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s13, 13)

# ==============================================================================
# SLIDE 14: 2. CÁC GIAI ĐOẠN SINH TRƯỞNG & PHÁT TRIỂN – ẾCH
# ==============================================================================
s14 = new_slide(prs)
add_banner(s14, 'I.2. CÁC GIAI ĐOẠN SINH TRƯỞNG VÀ PHÁT TRIỂN – ẾCH')

add_textbox(s14, 1.4, 1.6, 31.0, 0.9,
            text='Phân tích chi tiết 5 giai đoạn sinh trưởng và phát triển trong vòng đời của ếch:',
            font_name=FONT_MAIN, font_size=23, bold=True, color=C_NAVY)

rh14 = [1.3, 2.7, 2.7, 2.7, 2.7, 2.7]
t14_sh = s14.shapes.add_table(6, 3, Cm(1.4), Cm(2.65), Cm(31.0), Cm(sum(rh14)))
t14 = t14_sh.table
t14.columns[0].width = Cm(6.6)
t14.columns[1].width = Cm(12.2)
t14.columns[2].width = Cm(12.2)
for i, h in enumerate(rh14):
    t14.rows[i].height = Cm(h)

for j, h in enumerate(['Giai đoạn', 'Đặc điểm hình thái & môi trường sống', 'Biểu hiện Sinh trưởng / Phát triển']):
    fill_cell(t14.cell(0, j), h, font_size=20, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

ech_stages = [
    ('1. Trứng thụ tinh', 'Đẻ thành chùm trong nước, có lớp màng nhầy bảo vệ.', 'Hợp tử phân chia liên tiếp tạo thành phôi.'),
    ('2. Nòng nọc\n(chưa có chân)', 'Sống hoàn toàn trong nước, có đuôi dài để bơi, thở bằng mang.', 'Tăng nhanh kích thước và khối lượng cơ thể.'),
    ('3. Nòng nọc\nmọc chân', 'Mọc dần 2 chân sau rồi 2 chân trước, đuôi vẫn còn dài.', 'Phân hoá tế bào, phát sinh cơ quan vận động mới (chân).'),
    ('4. Ếch con', 'Đủ 4 chân, đuôi tiêu biến dần, chuyển sang thở bằng phổi.', 'Biến đổi mạnh về hình thái và cấu tạo để thích nghi lên cạn.'),
    ('5. Ếch trưởng thành', 'Rụng hẳn đuôi, sống vừa ở nước vừa trên cạn, có khả năng sinh sản.', 'Hoàn thiện cơ quan sinh sản, đẻ trứng tạo thế hệ tiếp theo.'),
]
for i, row in enumerate(ech_stages):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t14.cell(i+1, 0), row[0], font_size=19.5, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t14.cell(i+1, 1), row[1], font_size=18.5, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t14.cell(i+1, 2), row[2], font_size=18.5, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s14, 14)

# ==============================================================================
# SLIDE 15: MỐI QUAN HỆ GIỮA SINH TRƯỞNG VÀ PHÁT TRIỂN
# ==============================================================================
s15 = new_slide(prs)
add_banner(s15, 'I.2. MỐI QUAN HỆ GIỮA SINH TRƯỞNG VÀ PHÁT TRIỂN')

img_mqh = os.path.join(ASSETS_DIR, 'moi_quan_he_st_pt.png')
if os.path.exists(img_mqh):
    s15.shapes.add_picture(img_mqh, Cm(3.4), Cm(1.75), width=Cm(27.0))

b15 = add_textbox(s15, 1.5, 12.1, 30.8, 5.7,
                  bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf15 = b15.text_frame
p = tf15.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'Kết luận trọng tâm (SGK trang 149):', font_size=22, bold=True, color=C_NAVY)
for ln, is_red in [
    ('• Trong vòng đời của sinh vật, các giai đoạn sinh trưởng và phát triển diễn ra đan xen với nhau.', False),
    ('• Sinh trưởng gắn với phát triển và phát triển dựa trên cơ sở của sinh trưởng.', True),
    ('• Do đó, nếu không có sinh trưởng sẽ không có phát triển và ngược lại!', True),
]:
    pl = tf15.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(8)
    pl.line_spacing = 1.18
    add_rich_runs(pl, ln, font_size=20.5, bold=is_red, color=C_RED if is_red else C_BLACK)
add_slide_number(s15, 15)

# ==============================================================================
# SLIDE 16: MỞ RỘNG – ĐẶC TRƯNG VÒNG ĐỜI Ở CÁC LOÀI SINH VẬT KHÁC
# ==============================================================================
s16 = new_slide(prs)
add_banner(s16, 'I.2. MỞ RỘNG – TÍNH ĐẶC TRƯNG THEO LOÀI CỦA VÒNG ĐỜI')

add_textbox(s16, 1.5, 1.65, 30.8, 1.9,
            text='Mỗi loài sinh vật từ khi sinh ra cho đến khi trưởng thành đều trải qua những giai đoạn sinh trưởng và phát triển nhất định, có hình thái và kích thước khác nhau, ĐẶC TRƯNG CHO TỪNG LOÀI:',
            font_name=FONT_MAIN, font_size=19, bold=True, color=C_NAVY, line_spacing=1.15)

sp_cards = [
    ('1. Vòng đời của Bướm\n(Biến thái hoàn toàn)', 'Trứng → Sâu bướm (ấu trùng ăn lá, lớn nhanh) → Nhộng (trong kén, biến đổi cơ thể) → Bướm trưởng thành (có cánh, bay đi hút mật và đẻ trứng).', C_PURPLE, C_PINK_BG),
    ('2. Vòng đời của Gà\n(Không qua biến thái)', 'Trứng đã thụ tinh → Phôi trong trứng → Gà con (hình thái giống gà lớn, chỉ nhỏ hơn) → Gà choai → Gà trưởng thành (đẻ trứng / đạp mái).', C_ORANGE, C_YELLOW_BG),
    ('3. Vòng đời của Con người\n(Động vật có vú)', 'Hợp tử → Phôi thai → Trẻ sơ sinh → Nhi đồng → Thiếu niên (dậy thì) → Trưởng thành → Tuổi già. Chiều cao & cân nặng tăng mạnh nhất lúc nhỏ và tuổi dậy thì.', C_TITLE_BLUE, C_CALLOUT_BG),
]
for idx, (t, d_t, bc, fc) in enumerate(sp_cards):
    x = 1.5 + idx * 10.5
    card = add_textbox(s16, x, 3.8, 9.8, 13.6, bg=fc, border_color=bc, border_pt=2.2,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, t, font_name=FONT_SANS, font_size=22, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(18)
    p2.line_spacing = 1.25
    add_rich_runs(p2, d_t, font_name=FONT_MAIN, font_size=20.5, color=C_BLACK)
add_slide_number(s16, 16)

# ==============================================================================
# SLIDE 17: CHUYỂN MỤC II – MÔ PHÂN SINH VÀ CHỨC NĂNG CỦA MÔ PHÂN SINH
# ==============================================================================
add_section_divider(
    prs, 17,
    'II. MÔ PHÂN SINH VÀ CHỨC NĂNG CỦA MÔ PHÂN SINH',
    'Mô phân sinh là gì?',
    'Thực vật sinh trưởng nhờ hoạt động của mô phân sinh – nhóm tế bào chưa phân hoá nên còn duy trì được khả năng phân chia liên tục!',
    accent_col=C_TITLE_BLUE, bg_col=C_CALLOUT_BG
)

# ==============================================================================
# SLIDE 18: QUAN SÁT HÌNH 36.2 – VỊ TRÍ CÁC MÔ PHÂN SINH TRÊN CƠ THỂ THỰC VẬT
# ==============================================================================
s18 = new_slide(prs)
add_banner(s18, 'II. VỊ TRÍ CÁC MÔ PHÂN SINH TRÊN CƠ THỂ THỰC VẬT (HÌNH 36.2)')

img_mps = os.path.join(ASSETS_DIR, 'hinh_36_2_mo_phan_sinh.jpg')
if os.path.exists(img_mps):
    s18.shapes.add_picture(img_mps, Cm(2.4), Cm(1.65), height=Cm(14.0))

add_textbox(s18, 1.5, 15.85, 30.8, 2.2,
            text='Hình 36.2: Ở cây hai lá mầm có hai loại mô phân sinh chính: Mô phân sinh đỉnh (chồi đỉnh, chồi nách, đỉnh rễ) và Mô phân sinh bên (nằm giữa mạch gỗ và mạch rây trên lát cắt ngang thân).',
            font_name=FONT_MAIN, font_size=19.5, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_GREEN_BG, border_color=C_GREEN, border_pt=1.8,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)
add_slide_number(s18, 18)

# ==============================================================================
# SLIDE 19: CHI TIẾT MÔ PHÂN SINH ĐỈNH
# ==============================================================================
s19 = new_slide(prs)
add_banner(s19, 'II. MÔ PHÂN SINH VÀ CHỨC NĂNG CỦA MÔ PHÂN SINH')

add_textbox(s19, 1.5, 1.8, 18.0, 0.9, text='1. Mô phân sinh đỉnh',
            font_name=FONT_MAIN, font_size=28, bold=True, color=C_GREEN)

b19 = add_textbox(s19, 1.5, 2.95, 30.8, 7.6,
                  bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = b19.text_frame
for idx, (k, v, col) in enumerate([
    ('• Khái niệm: ', 'Là nhóm tế bào chưa phân hoá, có khả năng phân chia liên tục nằm ở các vị trí đỉnh sinh trưởng của cây.', C_BLACK),
    ('• Vị trí: ', 'Có ở đỉnh rễ và các chồi thân (gồm chồi ngọn hay còn gọi là chồi đỉnh và chồi nách).', C_RED),
    ('• Chức năng: ', 'Giúp thân, cành và rễ tăng lên về chiều dài (sinh trưởng sơ cấp).', C_RED),
]):
    p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    p.space_before = Pt(14 if idx > 0 else 0)
    p.line_spacing = 1.22
    add_rich_runs(p, k, font_size=23, bold=True, color=C_NAVY)
    add_rich_runs(p, v, font_size=23, bold=(col != C_BLACK), color=col)

# 3 sub-locations cards
locs = [
    ('Chồi đỉnh (chồi ngọn)', 'Giúp thân chính vươn cao lên phía trên để đón ánh sáng mặt trời.'),
    ('Chồi nách', 'Phát triển thành các cành bên, tạo tán lá xum xuê cho cây.'),
    ('Đỉnh rễ', 'Giúp hệ rễ đâm sâu và lan rộng trong đất để hút nước, muối khoáng.'),
]
for idx, (lt, ld) in enumerate(locs):
    x = 1.5 + idx * 10.5
    card = add_textbox(s19, x, 11.3, 9.8, 6.2, bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=1.8,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, lt, font_name=FONT_SANS, font_size=21, bold=True, color=C_NAVY)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(10)
    p2.line_spacing = 1.2
    add_rich_runs(p2, ld, font_name=FONT_MAIN, font_size=19.5, color=C_BLACK)
add_slide_number(s19, 19)

# ==============================================================================
# SLIDE 20: CHI TIẾT MÔ PHÂN SINH BÊN (LÁT CẮT NGANG THÂN CÂY HAI LÁ MẦM)
# ==============================================================================
s20 = new_slide(prs)
add_banner(s20, 'II. MÔ PHÂN SINH VÀ CHỨC NĂNG CỦA MÔ PHÂN SINH')

add_textbox(s20, 1.5, 1.8, 22.0, 0.9, text='2. Mô phân sinh bên (ở thực vật hai lá mầm)',
            font_name=FONT_MAIN, font_size=28, bold=True, color=C_ORANGE)

b20 = add_textbox(s20, 1.5, 2.95, 30.8, 7.6,
                  bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf = b20.text_frame
for idx, (k, v, col) in enumerate([
    ('• Đối tượng có: ', 'Chủ yếu có ở thực vật hai lá mầm (cây cam, bưởi, xoài, phượng, xà cừ, đậu...).', C_BLACK),
    ('• Vị trí trên lát cắt ngang thân: ', 'Phân bố theo hình vòng tròn (hình trụ) nằm ở phần vỏ/trụ của thân, cành và rễ — nằm giữa mạch gỗ (bên trong) và mạch rây (bên ngoài).', C_RED),
    ('• Chức năng: ', 'Phân chia tế bào sang hai phía tạo thêm mạch gỗ và mạch rây mới → giúp thân, cành và rễ tăng về chiều ngang (đường kính to lên).', C_RED),
]):
    p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    p.space_before = Pt(12 if idx > 0 else 0)
    p.line_spacing = 1.2
    add_rich_runs(p, k, font_size=22, bold=True, color=C_NAVY)
    add_rich_runs(p, v, font_size=22, bold=(col != C_BLACK), color=col)

# Cross-section layer order visual bar
add_textbox(s20, 1.5, 11.2, 30.8, 0.9, text='Thứ tự các lớp mô trên lát cắt ngang thân cây hai lá mầm (từ trong ra ngoài):',
            font_name=FONT_MAIN, font_size=22, bold=True, color=C_NAVY)

layers = [
    ('Mạch gỗ\n(bên trong)', 'Vận chuyển nước & muối khoáng', C_ORANGE, C_YELLOW_BG),
    ('Mô phân sinh bên\n(nằm ở giữa)', 'Phân chia làm thân to ra về chiều ngang', C_GREEN, C_GREEN_BG),
    ('Mạch rây\n(bên ngoài)', 'Vận chuyển chất hữu cơ nuôi cây', C_TITLE_BLUE, C_CALLOUT_BG),
]
for idx, (lt, ld, bc, fc) in enumerate(layers):
    x = 1.5 + idx * 10.5
    card = add_textbox(s20, x, 12.3, 9.8, 5.2, bg=fc, border_color=bc, border_pt=2.0,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, lt, font_name=FONT_SANS, font_size=21, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(10)
    add_rich_runs(p2, ld, font_name=FONT_MAIN, font_size=18.5, color=C_BLACK)
add_slide_number(s20, 20)

# ==============================================================================
# SLIDE 21: HOÀN THÀNH BẢNG 36.1 (SGK TRANG 150)
# ==============================================================================
s21 = new_slide(prs)
add_banner(s21, 'II. THẢO LUẬN – HOÀN THÀNH BẢNG 36.1 (TRANG 150)')

add_textbox(s21, 1.4, 1.7, 31.0, 1.0,
            text='Câu 1 (Trang 150): Quan sát Hình 36.2 và đọc thông tin mục II để hoàn thành Bảng 36.1:',
            font_name=FONT_MAIN, font_size=20.5, bold=True, color=C_NAVY)

rh21 = [1.5, 4.8, 4.8]
t21_sh = s21.shapes.add_table(3, 3, Cm(1.4), Cm(3.1), Cm(31.0), Cm(sum(rh21)))
t21 = t21_sh.table
t21.columns[0].width = Cm(7.6)
t21.columns[1].width = Cm(12.2)
t21.columns[2].width = Cm(11.2)
for i, h in enumerate(rh21):
    t21.rows[i].height = Cm(h)

for j, h in enumerate(['Loại mô phân sinh', 'Vị trí', 'Vai trò']):
    fill_cell(t21.cell(0, j), h, font_size=23, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

b36_rows = [
    ('Mô phân sinh đỉnh',
     'Nằm ở đỉnh rễ và các chồi thân (gồm chồi đỉnh / chồi ngọn và chồi nách).',
     'Giúp thân, cành và rễ tăng lên về CHIỀU DÀI.'),
    ('Mô phân sinh bên',
     'Nằm theo hình vòng ở phần thân, cành và rễ cây hai lá mầm (giữa mạch gỗ và mạch rây).',
     'Giúp thân, cành và rễ tăng lên về CHIỀU NGANG (đường kính to ra).'),
]
anim_21 = []
yc = 3.1 + rh21[0]
for i, (nm, loc, role) in enumerate(b36_rows):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    rh = rh21[i+1]
    fill_cell(t21.cell(i+1, 0), nm, font_size=23, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t21.cell(i+1, 1), '', bg=bg)
    fill_cell(t21.cell(i+1, 2), '', bg=bg)
    b1 = add_textbox(s21, 9.1,  yc + 0.1, 12.0, rh - 0.2, text=loc,  font_size=21, bold=True, color=C_BLACK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    b2 = add_textbox(s21, 21.3, yc + 0.1, 11.0, rh - 0.2, text=role, font_size=21, bold=True, color=C_RED,   align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
    anim_21.extend([b1.shape_id, b2.shape_id])
    yc += rh

add_textbox(s21, 1.4, 14.9, 31.0, 2.5,
            text='Ghi nhớ: Mô phân sinh ĐỈNH → tăng chiều DÀI  |  Mô phân sinh BÊN → tăng chiều NGANG!',
            font_name=FONT_SANS, font_size=23, bold=True, color=C_GREEN,
            align=PP_ALIGN.CENTER, bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

add_click_appear_animations(s21, anim_21)
add_slide_number(s21, 21)

# ==============================================================================
# SLIDE 22: THẢO LUẬN CÂU 2 (TRANG 150)
# ==============================================================================
s22 = new_slide(prs)
add_banner(s22, 'II. THẢO LUẬN – GIẢI THÍCH SỰ LỚN LÊN SUỐT ĐỜI CỦA THỰC VẬT')

add_textbox(s22, 1.5, 2.0, 30.8, 2.5,
            text='Câu 2 (SGK trang 150): Tại sao nhiều loài thực vật không ngừng dài ra và to lên?',
            font_name=FONT_MAIN, font_size=26, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

a22 = add_textbox(s22, 1.5, 5.2, 30.8, 11.8,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf22 = a22.text_frame
p = tf22.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Lời giải thích khoa học:', font_size=24, bold=True, color=C_RED)
for ln, is_bold, col in [
    ('• Ở thực vật, các mô phân sinh là nhóm tế bào chưa phân hoá, luôn duy trì được khả năng phân chia nguyên phân trong suốt đời sống của cây.', True, C_NAVY),
    ('• Mô phân sinh đỉnh ở đỉnh rễ và các chồi thân liên tục phân chia tạo tế bào mới → giúp cây không ngừng DÀI RA (cao lên, rễ ăn sâu).', False, C_BLACK),
    ('• Mô phân sinh bên ở thân, cành, rễ cây hai lá mầm liên tục phân chia → giúp thân và rễ không ngừng TO LÊN về đường kính.', False, C_BLACK),
    ('• Điểm thú vị: Khác với đa số động vật (chỉ lớn đến một giới hạn kích thước nhất định khi trưởng thành), nhiều cây gỗ lâu năm có thể tiếp tục lớn lên hàng chục, hàng trăm năm!', True, C_GREEN),
]:
    pl = tf22.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.22
    add_rich_runs(pl, ln, font_size=21, bold=is_bold, color=col)

add_click_appear_animations(s22, [a22.shape_id])
add_slide_number(s22, 22)

# ==============================================================================
# SLIDE 23: EM CÓ BIẾT? – MÔ PHÂN SINH LÓNG (HÌNH 36.3, TRANG 150)
# ==============================================================================
s23 = new_slide(prs)
add_banner(s23, 'EM CÓ BIẾT? – MÔ PHÂN SINH LÓNG Ở THỰC VẬT MỘT LÁ MẦM')

# Left: Text card
c23 = add_textbox(s23, 1.2, 1.9, 17.4, 15.8,
                  bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.0, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf23 = c23.text_frame
p = tf23.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'Vì sao cây tre, mía, lúa vươn cao cực nhanh?', font_size=23, bold=True, color=C_RED)
for k, v, col in [
    ('• Đặc điểm cây một lá mầm: ', 'Thực vật một lá mầm (tre, trúc, lúa, ngô, mía...) KHÔNG có mô phân sinh bên nên đường kính thân không tăng nhiều như cây hai lá mầm.', C_BLACK),
    ('• Mô phân sinh lóng: ', 'Ngoài mô phân sinh ngọn, cây một lá mầm còn có mô phân sinh lóng nằm ở vị trí các MẮT CỦA THÂN (Hình 36.3).', C_NAVY),
    ('• Chức năng: ', 'Các tế bào ở mô phân sinh lóng phân chia đồng thời làm TĂNG CHIỀU DÀI CỦA TỪNG LÓNG → giúp chiều cao cây tăng lên cực kỳ nhanh chóng!', C_DARK_RED),
    ('• Kì thú: ', 'Măng tre trong mùa mưa có thể mọc cao thêm vài chục xăng-ti-mét chỉ trong một ngày nhờ hàng chục lóng cùng dài ra một lúc!', C_GREEN),
]:
    pl = tf23.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.18
    add_rich_runs(pl, k, font_size=19.5, bold=True, color=C_NAVY)
    add_rich_runs(pl, v, font_size=19.5, bold=(col != C_BLACK), color=col)

# Right: Crisp Hình 36.3 bamboo diagram
img_tre = os.path.join(ASSETS_DIR, 'hinh_36_3_mo_phan_sinh_long.png')
if os.path.exists(img_tre):
    s23.shapes.add_picture(img_tre, Cm(19.0), Cm(2.4), width=Cm(14.0))
add_slide_number(s23, 23)

# ==============================================================================
# SLIDE 24: EM CÓ BIẾT? (TIẾP) – SINH TRƯỞNG THỨ CẤP PHÂN TÁN (DỪA, CAU)
# ==============================================================================
s24 = new_slide(prs)
add_banner(s24, 'EM CÓ BIẾT? – SINH TRƯỞNG Ở CÂY MỘT LÁ MẦM LÂU NĂM')

add_textbox(s24, 1.5, 1.9, 30.8, 2.2,
            text='Câu hỏi thú vị: Cây dừa, cây cau là thực vật một lá mầm (không có mô phân sinh bên), nhưng tại sao thân chúng vẫn khá to và vững chắc?',
            font_name=FONT_MAIN, font_size=23, bold=True, italic=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE)

b24 = add_textbox(s24, 1.5, 4.8, 30.8, 12.6,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf24 = b24.text_frame
p = tf24.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, 'Giải mã: Sinh trưởng thứ cấp phân tán (SGK trang 150)', font_size=25, bold=True, color=C_RED)
for ln, is_b, col in [
    ('• Những cây một lá mầm lâu năm như cây dừa, cây cau, cây cọ có một vòng mô phân sinh thứ cấp nằm ngay dưới các mầm lá.', True, C_NAVY),
    ('• Vòng mô phân sinh này phân chia tạo nên những dãy tế bào mô mềm ở phía ngoài làm cho đường kính thân cây tăng lên.', False, C_BLACK),
    ('• Kiểu sinh trưởng đặc biệt này được gọi là SINH TRƯỞNG THỨ CẤP PHÂN TÁN.', True, C_RED),
    ('• Tuy nhiên, đường kính thân cây dừa, cây cau thường chỉ tăng đến một kích thước ổn định (thân thẳng đều từ gốc lên ngọn), không phình to khổng lồ như cây đa, cây xà cừ (cây hai lá mầm có mô phân sinh bên).', False, C_DARK_GRAY),
]:
    pl = tf24.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, ln, font_size=21, bold=is_b, color=col)
add_slide_number(s24, 24)

# ==============================================================================
# SLIDE 25: BẢNG TỔNG HỢP SO SÁNH 3 LOẠI MÔ PHÂN SINH Ở THỰC VẬT
# ==============================================================================
s25 = new_slide(prs)
add_banner(s25, 'II. TỔNG HỢP SO SÁNH 3 LOẠI MÔ PHÂN SINH Ở THỰC VẬT')

rh25 = [1.4, 4.4, 4.4, 4.4]
t25_sh = s25.shapes.add_table(4, 4, Cm(1.2), Cm(2.2), Cm(31.4), Cm(sum(rh25)))
t25 = t25_sh.table
t25.columns[0].width = Cm(6.4)
t25.columns[1].width = Cm(6.8)
t25.columns[2].width = Cm(9.2)
t25.columns[3].width = Cm(9.0)
for i, h in enumerate(rh25):
    t25.rows[i].height = Cm(h)

for j, h in enumerate(['Loại mô phân sinh', 'Nhóm thực vật', 'Vị trí trên cây', 'Chức năng chính']):
    fill_cell(t25.cell(0, j), h, font_size=21, bold=True, color=C_WHITE, bg=C_TITLE_BLUE)

mps3 = [
    ('Mô phân sinh đỉnh', 'Cả thực vật một lá mầm và hai lá mầm', 'Ở đỉnh rễ, chồi đỉnh (chồi ngọn) và chồi nách.', 'Làm tăng CHIỀU DÀI của thân, cành và rễ.'),
    ('Mô phân sinh bên', 'Thực vật hai lá mầm (cam, xoài, bưởi, đậu...)', 'Nằm theo hình trụ dọc thân, rễ (giữa mạch gỗ và mạch rây).', 'Làm tăng CHIỀU NGANG (đường kính) của thân, cành và rễ.'),
    ('Mô phân sinh lóng', 'Thực vật một lá mầm (tre, trúc, lúa, mía, ngô...)', 'Nằm ở vị trí các mắt (đốt) của thân cây.', 'Làm tăng nhanh CHIỀU DÀI CỦA LÓNG giúp cây cao nhanh.'),
]
for i, row in enumerate(mps3):
    bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVEN
    fill_cell(t25.cell(i+1, 0), row[0], font_size=21, bold=True, color=C_NAVY, bg=bg)
    fill_cell(t25.cell(i+1, 1), row[1], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t25.cell(i+1, 2), row[2], font_size=19, align=PP_ALIGN.LEFT, bg=bg)
    fill_cell(t25.cell(i+1, 3), row[3], font_size=19.5, bold=True, color=C_DARK_RED, align=PP_ALIGN.LEFT, bg=bg)
add_slide_number(s25, 25)

# ==============================================================================
# SLIDE 26: EM CÓ THỂ – INFOGRAPHIC 4 ỨNG DỤNG NÂNG CAO NĂNG SUẤT
# ==============================================================================
s26 = new_slide(prs)
add_banner(s26, 'EM CÓ THỂ – VẬN DỤNG NÂNG CAO NĂNG SUẤT')

inf_ud = os.path.join(ASSETS_DIR, 'infographic_ung_dung_nang_suat.png')
if os.path.exists(inf_ud):
    s26.shapes.add_picture(inf_ud, Cm(1.9), Cm(1.65), height=Cm(16.9))
add_slide_number(s26, 26)

# ==============================================================================
# SLIDE 27: MỞ MÀN PHẦN LUYỆN TẬP – 8 BÀI TRẮC NGHIỆM
# ==============================================================================
add_section_divider(
    prs, 27,
    'III. LUYỆN TẬP CỦNG CỐ – 8 BÀI TRẮC NGHIỆM',
    'THỬ THÁCH: NHÀ SINH HỌC TÀI BA',
    'Gồm 8 câu hỏi trắc nghiệm bao phủ toàn bộ Bài 36 (Biết – Hiểu – Vận dụng)\nĐọc kĩ câu hỏi, chọn đáp án A, B, C hoặc D và kiểm tra lời giải thích chi tiết!',
    accent_col=C_ORANGE, bg_col=C_YELLOW_BG
)

# ==============================================================================
# SLIDES 28–35: 8 BÀI TRẮC NGHIỆM (Đáp án cân bằng đều A:2, B:2, C:2, D:2)
# ==============================================================================
# Bài 1 -> B
add_mcq_slide(
    prs, 28, 1, 'Nhận biết',
    'Sinh trưởng ở sinh vật là quá trình nào sau đây?',
    [
        'Sự biến đổi cấu trúc tế bào để tạo thành cơ quan sinh sản.',
        'Sự tăng về kích thước và khối lượng của cơ thể do tăng số lượng và kích thước tế bào.',
        'Sự thay đổi môi trường sống từ dưới nước lên trên cạn.',
        'Sự tạo ra thế hệ con cháu mới từ cơ thể bố mẹ.',
    ],
    'B',
    'Sinh trưởng là sự tăng về kích thước và khối lượng cơ thể nhờ sự tăng lên về số lượng tế bào (phân chia) và kích thước tế bào.'
)

# Bài 2 -> D
add_mcq_slide(
    prs, 29, 2, 'Nhận biết',
    'Quá trình phát triển ở sinh vật bao gồm những nội dung nào sau đây?',
    [
        'Chỉ bao gồm sự tăng lên về kích thước và khối lượng cơ thể.',
        'Chỉ bao gồm sự phân chia tế bào ở rễ và thân.',
        'Chỉ bao gồm quá trình ra hoa và kết quả ở thực vật.',
        'Bao gồm sinh trưởng, phân hoá tế bào, phát sinh hình thái cơ quan và cơ thể.',
    ],
    'D',
    'Phát triển là quá trình biến đổi toàn diện, gồm 3 nội dung gắn bó: sinh trưởng, phân hoá tế bào và phát sinh hình thái cơ quan, cơ thể.'
)

# Bài 3 -> A
add_mcq_slide(
    prs, 30, 3, 'Thông hiểu',
    'Hiện tượng nào dưới đây là biểu hiện đặc trưng của quá trình SINH TRƯỞNG ở thực vật?',
    [
        'Thân cây cam cao thêm 30 cm và đường kính gốc tăng thêm 2 cm sau một năm.',
        'Hạt đậu nảy mầm xuất hiện rễ mầm và lá mầm đầu tiên.',
        'Cây cam bắt đầu nở hoa trắng vào mùa xuân.',
        'Hoa cam sau khi thụ phấn biến đổi thành quả cam non.',
    ],
    'A',
    'Tăng chiều cao thân và tăng đường kính gốc là sự tăng về kích thước → biểu hiện của sinh trưởng. Các đáp án B, C, D là phát sinh cơ quan mới (phát triển).'
)

# Bài 4 -> C
add_mcq_slide(
    prs, 31, 4, 'Thông hiểu',
    'Trình tự đúng các giai đoạn trong vòng đời của ếch (Hình 36.1b) là:',
    [
        'Trứng thụ tinh → Ếch con → Nòng nọc → Ếch trưởng thành.',
        'Nòng nọc → Trứng thụ tinh → Ếch con → Ếch trưởng thành.',
        'Trứng thụ tinh → Nòng nọc (ấu trùng) → Nòng nọc mọc chân / Ếch con → Ếch trưởng thành.',
        'Trứng thụ tinh → Ếch trưởng thành → Nòng nọc mọc chân → Ếch con.',
    ],
    'C',
    'Vòng đời của ếch trải qua biến thái: Trứng đã thụ tinh nở thành ấu trùng (nòng nọc) → mọc chân sau & chân trước, tiêu biến đuôi (ếch con) → ếch trưởng thành.'
)

# Bài 5 -> B
add_mcq_slide(
    prs, 32, 5, 'Thông hiểu',
    'Phát biểu nào sau đây đúng khi nói về mối quan hệ giữa sinh trưởng và phát triển ở sinh vật?',
    [
        'Sinh trưởng và phát triển là hai quá trình hoàn toàn độc lập, không liên quan nhau.',
        'Sinh trưởng và phát triển diễn ra đan xen, gắn bó; không có sinh trưởng sẽ không có phát triển và ngược lại.',
        'Sinh vật chỉ cần phát triển mà không cần trải qua giai đoạn sinh trưởng.',
        'Sinh trưởng chỉ xảy ra ở thực vật còn phát triển chỉ xảy ra ở động vật.',
    ],
    'B',
    'Trong vòng đời sinh vật, sinh trưởng gắn liền với phát triển và phát triển dựa trên cơ sở của sinh trưởng nên chúng không thể tách rời.'
)

# Bài 6 -> A
add_mcq_slide(
    prs, 33, 6, 'Nhận biết',
    'Mô phân sinh đỉnh phân bố ở đâu và có vai trò gì đối với cơ thể thực vật?',
    [
        'Ở đỉnh rễ, chồi đỉnh và chồi nách; giúp thân, cành và rễ tăng về chiều dài.',
        'Nằm giữa mạch gỗ và mạch rây; giúp thân cây tăng về chiều ngang.',
        'Ở các mắt của thân cây một lá mầm; chỉ làm tăng chiều dài của lá.',
        'Chỉ có ở hạt cam; giúp hạt biến đổi thành quả chín.',
    ],
    'A',
    'Mô phân sinh đỉnh nằm tại đỉnh rễ và các chồi thân (chồi đỉnh, chồi nách), duy trì khả năng phân chia tế bào giúp thân, cành và rễ dài ra.'
)

# Bài 7 -> C
add_mcq_slide(
    prs, 34, 7, 'Thông hiểu',
    'Trên sơ đồ cắt ngang thân cây hai lá mầm (Hình 36.2), mô phân sinh bên nằm ở vị trí nào và có chức năng gì?',
    [
        'Nằm ở ngoài cùng vỏ cây; bảo vệ cây khỏi sâu bệnh.',
        'Nằm ở chính giữa lõi thân; dự trữ tinh bột cho cây.',
        'Nằm giữa mạch gỗ (bên trong) và mạch rây (bên ngoài); giúp thân, cành, rễ to ra về chiều ngang.',
        'Nằm trên bề mặt phiến lá; giúp lá quang hợp tạo chất hữu cơ.',
    ],
    'C',
    'Ở cây hai lá mầm, mô phân sinh bên xếp thành vòng giữa mạch gỗ và mạch rây, phân chia tế bào làm tăng đường kính (chiều ngang) của thân và rễ.'
)

# Bài 8 -> D
add_mcq_slide(
    prs, 35, 8, 'Vận dụng',
    'Vì sao các cây một lá mầm như tre, trúc, lúa, mía có thể tăng chiều cao rất nhanh dù không có mô phân sinh bên?',
    [
        'Vì chúng có hệ rễ cọc ăn sâu hàng chục mét dưới lòng đất.',
        'Vì tế bào ở phần vỏ ngoài của thân tre tự phình to gấp 100 lần.',
        'Vì cây một lá mầm có vòng mạch gỗ rất dày ở trung tâm thân.',
        'Vì ngoài mô phân sinh ngọn, chúng còn có mô phân sinh lóng nằm ở các mắt thân làm tăng nhanh chiều dài các lóng.',
    ],
    'D',
    'Mô phân sinh lóng nằm ở vị trí các mắt thân hoạt động đồng thời làm tất cả các lóng cùng dài ra, giúp tre, trúc, mía, lúa vươn cao cực nhanh.'
)

# ==============================================================================
# SLIDE 36: VẬN DỤNG THỰC TẾ 1 – BẤM NGỌN CÂY CHÈ, CÀ PHÊ, HOA CÚC
# ==============================================================================
s36 = new_slide(prs)
add_banner(s36, 'IV. VẬN DỤNG THỰC TẾ – TÌNH HUỐNG 1')

add_textbox(s36, 1.5, 1.8, 30.8, 3.15,
            text='Tình huống 1: Trong trồng trọt, vì sao người nông dân thường bấm ngọn (cắt bỏ chồi đỉnh) ở cây chè, cây cà phê, cây hoa cúc hoặc cây đậu khi cây đạt chiều cao thích hợp?',
            font_name=FONT_MAIN, font_size=20, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

a36 = add_textbox(s36, 1.5, 5.3, 30.8, 12.1,
                  bg=C_GREEN_BG, border_color=C_GREEN, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf36 = a36.text_frame
p = tf36.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Giải thích vận dụng kiến thức Mô phân sinh đỉnh:', font_size=24, bold=True, color=C_RED)
for ln, is_b, col in [
    ('• Chồi đỉnh chứa mô phân sinh đỉnh giúp cây vươn cao mạnh và thường ức chế sự phát triển của các chồi nách ở phía dưới.', False, C_BLACK),
    ('• Khi bấm ngọn (loại bỏ chồi đỉnh), thân chính ngừng mọc cao vống lên, đồng thời chất dinh dưỡng tập trung kích thích các CHỒI NÁCH phân chia và phát triển mạnh mẽ.', True, C_NAVY),
    ('• Kết quả: Cây phân nhiều cành ngang, tán xòe rộng, thấp vừa tầm thu hoạch → tạo ra rất nhiều búp non (chè), nhiều hoa (hoa cúc) và nhiều quả (cà phê, đậu), tăng vượt trội năng suất nông sản!', True, C_DARK_RED),
]:
    pl = tf36.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(14)
    pl.line_spacing = 1.24
    add_rich_runs(pl, ln, font_size=21, bold=is_b, color=col)

add_click_appear_animations(s36, [a36.shape_id])
add_slide_number(s36, 36)

# ==============================================================================
# SLIDE 37: VẬN DỤNG THỰC TẾ 2 – VÒNG NĂM Ở CÂY THÂN GỖ LÂU NĂM
# ==============================================================================
s37 = new_slide(prs)
add_banner(s37, 'IV. VẬN DỤNG THỰC TẾ – TÌNH HUỐNG 2')

add_textbox(s37, 1.5, 1.8, 30.8, 3.15,
            text='Tình huống 2: Khi cưa ngang thân một cây gỗ lâu năm (cây hai lá mầm), ta thấy nhiều vòng gỗ đồng tâm xen kẽ sáng – tối (gọi là vòng năm). Các vòng này hình thành do đâu và giúp ích gì?',
            font_name=FONT_MAIN, font_size=20, bold=True, color=C_NAVY,
            align=PP_ALIGN.LEFT, bg=C_YELLOW_BG, border_color=C_ORANGE, border_pt=2.2,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

a37 = add_textbox(s37, 1.5, 5.3, 30.8, 12.1,
                  bg=C_CALLOUT_BG, border_color=C_TITLE_BLUE, border_pt=2.2, rounded=True,
                  valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
tf37 = a37.text_frame
p = tf37.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
add_rich_runs(p, '→ Giải thích vận dụng kiến thức Mô phân sinh bên:', font_size=24, bold=True, color=C_RED)
for ln, is_b, col in [
    ('• Các vòng gỗ đồng tâm được tạo thành nhờ hoạt động phân chia định kì theo mùa của MÔ PHÂN SINH BÊN ở thân cây hai lá mầm.', True, C_NAVY),
    ('• Mùa mưa / mùa xuân (ấm áp, đủ nước): mô phân sinh bên phân chia nhanh tạo tế bào gỗ lớn, vách mỏng → tạo thành vòng gỗ SÁNG MÀU, rộng.', False, C_BLACK),
    ('• Mùa khô / mùa đông (lạnh, ít nước): mô phân sinh bên phân chia chậm tạo tế bào gỗ nhỏ, vách dày → tạo thành vòng gỗ SẪM MÀU, hẹp.', False, C_BLACK),
    ('• Ứng dụng: Mỗi năm cây tạo thêm 1 cặp vòng sáng – tối → đếm số vòng năm giúp các nhà khoa học xác định tuổi cây và nghiên cứu lịch sử khí hậu từng năm!', True, C_DARK_RED),
]:
    pl = tf37.add_paragraph()
    pl.alignment = PP_ALIGN.LEFT
    pl.space_before = Pt(12)
    pl.line_spacing = 1.22
    add_rich_runs(pl, ln, font_size=20.5, bold=is_b, color=col)

add_click_appear_animations(s37, [a37.shape_id])
add_slide_number(s37, 37)

# ==============================================================================
# SLIDE 38: EM ĐÃ HỌC – 3 KIẾN THỨC CỐT LÕI (SGK TRANG 150)
# ==============================================================================
s38 = new_slide(prs)
add_banner(s38, 'TỔNG KẾT – EM ĐÃ HỌC (SGK TRANG 150)')

core3 = [
    ('1. KHÁI NIỆM SINH TRƯỞNG',
     'Sinh trưởng là sự tăng về kích thước và khối lượng của cơ thể do sự tăng lên về số lượng và kích thước tế bào, nhờ đó cơ thể lớn lên.',
     C_GREEN, C_GREEN_BG),
    ('2. KHÁI NIỆM PHÁT TRIỂN',
     'Phát triển bao gồm sinh trưởng, phân hoá tế bào, phát sinh hình thái cơ quan và cơ thể. Sinh trưởng và phát triển diễn ra đan xen, gắn bó chặt chẽ với nhau.',
     C_TITLE_BLUE, C_CALLOUT_BG),
    ('3. MÔ PHÂN SINH Ở THỰC VẬT',
     'Thực vật sinh trưởng nhờ các mô phân sinh. Mô phân sinh đỉnh có ở đỉnh của rễ và đỉnh chồi giúp thân, cành và rễ tăng lên về chiều dài. Mô phân sinh bên giúp thân, cành và rễ tăng lên về chiều ngang.',
     C_ORANGE, C_YELLOW_BG),
]
for idx, (hd, txt, bc, fc) in enumerate(core3):
    y = 2.0 + idx * 5.25
    card = add_textbox(s38, 1.5, y, 30.8, 4.75, bg=fc, border_color=bc, border_pt=2.2,
                       rounded=True, valign=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    tfc = card.text_frame
    p = tfc.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    add_rich_runs(p, hd, font_name=FONT_SANS, font_size=22, bold=True, color=bc)
    p2 = tfc.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    p2.space_before = Pt(8)
    p2.line_spacing = 1.2
    add_rich_runs(p2, txt, font_name=FONT_MAIN, font_size=21, bold=True, color=C_BLACK)
add_slide_number(s38, 38)

# ==============================================================================
# SLIDE 39: TỔNG KẾT BÀI 36 BẰNG SƠ ĐỒ TƯ DUY (Đúng chuẩn Slide 23 mẫu!)
# ==============================================================================
s39 = new_slide(prs)
add_textbox(s39, 1.3, 0.45, 13.0, 2.7,
            text='Tổng kết bài 36 :\nSINH TRƯỞNG & PHÁT TRIỂN',
            font_name=FONT_SANS, font_size=23, bold=True, color=C_NAVY,
            align=PP_ALIGN.CENTER, bg=C_WHITE, border_color=C_TITLE_BLUE, border_pt=2.0,
            rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)

add_textbox(s39, 14.8, 0.45, 17.8, 2.75,
            text='Em có thể: Vận dụng các kiến thức về sinh trưởng và phát triển ở sinh vật (bấm ngọn, bón phân, điều tiết ánh sáng, chăm sóc theo giai đoạn...) nhằm nâng cao năng suất của vật nuôi và cây trồng.',
            font_name=FONT_MAIN, font_size=15.5, bold=True, color=C_DARK_RED,
            align=PP_ALIGN.LEFT, bg=C_PINK_BG, border_color=RGBColor(0xB0, 0x4A, 0x8C),
            border_pt=1.8, rounded=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.14)

mm_img = os.path.join(ASSETS_DIR, 'so_do_tu_duy_bai36.png')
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
    '1. Ôn tập lại khái niệm sinh trưởng, phát triển, mối quan hệ giữa chúng và 3 loại mô phân sinh ở thực vật; vẽ lại Sơ đồ tư duy Bài 36 vào vở.',
    '2. Thực hành mini tại nhà: Gieo 5 hạt đậu xanh lên bông ẩm trong cốc nhựa; quan sát trong 7 ngày, đo chiều cao thân và đếm số lá mỗi ngày để nhận diện dấu hiệu sinh trưởng và phát triển.',
    '3. Chuẩn bị trước Bài 37: Ứng dụng sinh trưởng và phát triển ở sinh vật vào thực tiễn (tìm hiểu các nhân tố ảnh hưởng đến sinh trưởng và phát triển).',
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
