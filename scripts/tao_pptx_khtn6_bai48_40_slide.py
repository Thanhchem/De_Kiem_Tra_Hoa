# -*- coding: utf-8 -*-
"""
Tạo bài giảng PowerPoint chi tiết 40 slide:
KHTN 6 (Kết nối tri thức với cuộc sống) - Chương IX: Năng lượng
BÀI 48: SỰ CHUYỂN HOÁ NĂNG LƯỢNG (Trang 168 - 170)
Gồm đúng 40 slide, trong đó có đúng 5 slide trắc nghiệm nhiều lựa chọn (Slide 34 - 38)
kèm hiệu ứng bấm chuột hiện đáp án + lời giải và Speaker Notes cho giáo viên.
"""
import os
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image, ImageChops

# ==============================================================================
# PATHS & ASSETS
# ==============================================================================
ASSETS   = r"c:\Antigravity_Thanh\San_Pham\PPT_KHTN6_Bai48\assets"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN6_Bai48_Su_Chuyen_Hoa_Nang_Luong_40_Slide.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

# Trim extra top whitespace on hinh_48_1b_sodo.png if present
p_1b = os.path.join(ASSETS, "hinh_48_1b_sodo.png")
p_1b_trim = os.path.join(ASSETS, "hinh_48_1b_sodo_trim.png")
if os.path.exists(p_1b):
    im_1b = Image.open(p_1b).convert("RGB")
    bg = Image.new("RGB", im_1b.size, (255, 255, 255))
    diff = ImageChops.difference(im_1b, bg)
    bbox = diff.getbbox()
    if bbox:
        pad = 10
        x0 = max(0, bbox[0] - pad)
        y0 = max(0, bbox[1] - pad)
        x1 = min(im_1b.size[0], bbox[2] + pad)
        y1 = min(im_1b.size[1], bbox[3] + pad)
        im_1b.crop((x0, y0, x1, y1)).save(p_1b_trim)
    else:
        im_1b.save(p_1b_trim)

IMG_COVER    = os.path.join(ASSETS, "diagram_cover_b48.png")
IMG_FLOW     = os.path.join(ASSETS, "diagram_dong_nang_luong.png")
IMG_DEN_PIN  = os.path.join(ASSETS, "diagram_den_pin.png")
IMG_MAY_SAY  = os.path.join(ASSETS, "diagram_may_say.png")
IMG_HOANANG  = os.path.join(ASSETS, "diagram_hoanang_5nhanh.png")
IMG_BUDGET   = os.path.join(ASSETS, "diagram_baotoan_bongnay.png")
IMG_MINDMAP  = os.path.join(ASSETS, "diagram_tongket_bai48.png")
IMG_48_1     = os.path.join(ASSETS, "hinh_48_1_bong_ro.png")
IMG_48_1A    = os.path.join(ASSETS, "hinh_48_1a_quy_dao.png")
IMG_48_1B    = p_1b_trim if os.path.exists(p_1b_trim) else p_1b
IMG_48_2     = os.path.join(ASSETS, "hinh_48_2_den_pin.png")
IMG_48_3     = os.path.join(ASSETS, "hinh_48_3_may_say.png")
IMG_48_4     = os.path.join(ASSETS, "hinh_48_4_ong_chi.png")
IMG_48_5     = os.path.join(ASSETS, "hinh_48_5_con_lac.png")
IMG_48_6     = os.path.join(ASSETS, "hinh_48_6_xich_du.png")
IMG_48_7     = os.path.join(ASSETS, "hinh_48_7_bong_nay.png")

for _p in [IMG_COVER, IMG_FLOW, IMG_DEN_PIN, IMG_MAY_SAY, IMG_HOANANG, IMG_BUDGET, IMG_MINDMAP,
           IMG_48_1, IMG_48_1A, IMG_48_1B, IMG_48_2, IMG_48_3, IMG_48_4, IMG_48_5, IMG_48_6, IMG_48_7]:
    assert os.path.exists(_p), f"Missing required asset: {_p}"

# ==============================================================================
# COLOR PALETTE — KINETIC TEAL-INDIGO & SOLAR GOLD (7-ENERGY CONSISTENT)
# ==============================================================================
DEEP         = RGBColor(15, 41, 66)     # #0F2942
DEEP_CARD    = RGBColor(23, 61, 94)     # #173D5E
TEAL         = RGBColor(15, 118, 110)   # #0F766E
TEAL_BRIGHT  = RGBColor(45, 212, 191)   # #2DD4BF
GOLD         = RGBColor(217, 119, 6)    # #D97706
GOLD_BRIGHT  = RGBColor(245, 158, 11)   # #F59E0B
GOLD_SOFT    = RGBColor(254, 243, 199)  # #FEF3C7
SOLAR        = RGBColor(234, 88, 12)    # #EA580C
SOLAR_SOFT   = RGBColor(255, 237, 213)  # #FFEDD5

# 7 Consistent Energy Colors
C_DONG       = RGBColor(5, 150, 105)    # Động năng - Emerald
C_DONG_SOFT  = RGBColor(236, 253, 245)
C_THE        = RGBColor(2, 132, 199)    # Thế năng - Sky Blue
C_THE_SOFT   = RGBColor(224, 242, 254)
C_HOA        = RGBColor(124, 58, 237)   # Hoá năng - Violet
C_HOA_SOFT   = RGBColor(245, 243, 255)
C_DIEN       = RGBColor(37, 99, 235)    # Điện năng - Royal Blue
C_DIEN_SOFT  = RGBColor(219, 234, 254)
C_QUANG      = RGBColor(217, 119, 6)    # Quang năng - Amber Gold
C_QUANG_SOFT = RGBColor(254, 243, 199)
C_AM         = RGBColor(13, 148, 136)   # Năng lượng âm - Teal
C_AM_SOFT    = RGBColor(204, 251, 241)
C_NHIET      = RGBColor(225, 29, 72)    # Nhiệt năng - Rose Red
C_NHIET_SOFT = RGBColor(255, 241, 242)

LIGHT_BG     = RGBColor(245, 250, 251)  # #F5FAFB
WHITE        = RGBColor(255, 255, 255)
SLATE_DARK   = RGBColor(30, 41, 59)
SLATE_MED    = RGBColor(71, 85, 105)
SLATE_MUTED  = RGBColor(100, 116, 139)
BORDER_LIGHT = RGBColor(203, 213, 225)

FONT = "Segoe UI"
TOTAL_SLIDES = 40

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================
def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def set_notes(slide, text):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text

def set_shape_border(shape, color, pt=1.0):
    if color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = color
        shape.line.width = Pt(pt)

def add_rect(slide, x, y, w, h, fill=None, border=None, border_pt=1.0, rounded=False, radius=0.06):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = radius
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    set_shape_border(sh, border, border_pt)
    sh.shadow.inherit = False
    return sh

def add_oval(slide, x, y, w, h, fill, border=None, border_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    set_shape_border(sh, border, border_pt)
    sh.shadow.inherit = False
    return sh

def add_arrow_right(slide, x, y, w, h, fill=GOLD_BRIGHT):
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh

def add_text(slide, x, y, w, h, text, size=15, bold=False, italic=False, color=SLATE_DARK,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.20):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    return tb

def add_rich_paragraphs(slide, x, y, w, h, items, size=14.5, color=SLATE_DARK,
                        line_spacing=1.22, space_after=6, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        if isinstance(item, str):
            r = p.add_run()
            r.text = item
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.color.rgb = color
        else:
            for seg in item:
                txt = seg[0]
                b = seg[1] if len(seg) > 1 else False
                it = seg[2] if len(seg) > 2 else False
                c = seg[3] if len(seg) > 3 and seg[3] is not None else color
                r = p.add_run()
                r.text = txt
                r.font.name = FONT
                r.font.size = Pt(size)
                r.font.bold = b
                r.font.italic = it
                r.font.color.rgb = c
    return tb

def add_badge(slide, x, y, w, h, text, bg=TEAL, fg=WHITE, size=11, bold=True, radius=0.45):
    sh = add_rect(slide, x, y, w, h, fill=bg, border=None, rounded=True, radius=radius)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = fg
    return sh

def add_picture_fit(slide, img_path, x, y, max_w, max_h, center=True):
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    box_ratio = max_w / max_h
    if ratio > box_ratio:
        w = max_w
        h = max_w / ratio
    else:
        h = max_h
        w = max_h * ratio
    px = x + (max_w - w) / 2 if center else x
    py = y + (max_h - h) / 2 if center else y
    return slide.shapes.add_picture(img_path, Inches(px), Inches(py), width=Inches(w), height=Inches(h))

def add_chrome(slide, section_label, title, page_num, badge_bg=TEAL):
    set_bg(slide, LIGHT_BG)
    add_rect(slide, 0, 0, 10.2, 0.08, fill=DEEP)
    add_rect(slide, 10.2, 0, 3.133, 0.08, fill=GOLD_BRIGHT)
    badge_w = max(2.4, min(5.8, len(section_label) * 0.112 + 0.65))
    add_badge(slide, 0.55, 0.20, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    add_text(slide, 0.55, 0.54, 12.23, 0.48, title, size=23.0, bold=True, color=DEEP)
    add_rect(slide, 0.55, 1.05, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.8, 0.30,
             "KHTN 6 (Kết nối tri thức)  •  Chương IX: Năng lượng  •  Bài 48: Sự chuyển hoá năng lượng",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.68, 7.08, 1.10, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=C_THE_SOFT, fg=DEEP, size=10, bold=True)

def add_divider(slide, badge_text, main_title, subtitle, pills, badge_bg=GOLD, page_num=None):
    set_bg(slide, DEEP)
    add_oval(slide, -1.5, -1.5, 4.2, 4.2, fill=DEEP_CARD)
    add_oval(slide, 10.6, 4.6, 4.0, 4.0, fill=DEEP_CARD)
    add_rect(slide, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)
    bw = max(3.6, min(6.2, len(badge_text) * 0.13 + 0.9))
    two_line = ("\n" in main_title)
    add_badge(slide, (13.333 - bw) / 2, 1.38 if two_line else 1.50, bw, 0.44, badge_text, bg=badge_bg, fg=WHITE, size=12.5)
    add_text(slide, 0.8, 2.02 if two_line else 2.22, 11.733, 1.65 if two_line else 1.15, main_title, size=38, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, line_spacing=1.18)
    add_rect(slide, 5.4, 3.88 if two_line else 3.55, 2.53, 0.06, fill=TEAL_BRIGHT)
    add_text(slide, 1.4, 4.16 if two_line else 3.88, 10.533, 0.95, subtitle, size=17.5, color=C_THE_SOFT,
             align=PP_ALIGN.CENTER, line_spacing=1.35)
    n = len(pills)
    if n > 0:
        gap = 0.24
        pw = min(2.75, (12.1 - (n - 1) * gap) / n)
        total_w = n * pw + (n - 1) * gap
        sx = (13.333 - total_w) / 2
        for i, pt_txt in enumerate(pills):
            add_badge(slide, sx + i * (pw + gap), 5.30, pw, 0.54, pt_txt,
                      bg=DEEP_CARD, fg=GOLD_BRIGHT, size=11.8, radius=0.32)
    if page_num is not None:
        add_badge(slide, 11.68, 7.04, 1.10, 0.28, f"{page_num} / {TOTAL_SLIDES}",
                  bg=DEEP_CARD, fg=TEAL_BRIGHT, size=10, bold=True)

def add_click_appear_group(slide, shape_ids):
    """Reveal all shape_ids together on a single mouse click during Slide Show."""
    if not shape_ids:
        return
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    inner_blocks = []
    cid = 5
    for idx, spid in enumerate(shape_ids):
        ntype = "clickEffect" if idx == 0 else "withEffect"
        inner_blocks.append(f'''
        <p:par>
          <p:cTn id="{cid}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="{ntype}">
            <p:stCondLst><p:cond delay="0"/></p:stCondLst>
            <p:childTnLst>
              <p:set>
                <p:cBhvr>
                  <p:cTn id="{cid+1}" dur="1" fill="hold">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  </p:cTn>
                  <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                  <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                </p:cBhvr>
                <p:to><p:strVal val="visible"/></p:to>
              </p:set>
            </p:childTnLst>
          </p:cTn>
        </p:par>''')
        cid += 2

    timing_xml = f'''
    <p:timing xmlns:p="{p_ns}">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="3" fill="hold">
                        <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                        <p:childTnLst>
                          <p:par>
                            <p:cTn id="4" fill="hold">
                              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                              <p:childTnLst>
                                {''.join(inner_blocks)}
                              </p:childTnLst>
                            </p:cTn>
                          </p:par>
                        </p:childTnLst>
                      </p:cTn>
                    </p:par>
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


# ==============================================================================
# SLIDE 1: TRANG BÌA (COVER)
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, DEEP)
add_oval(s1, -1.2, 5.1, 3.8, 3.8, fill=DEEP_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=DEEP_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s1, 0.72, 0.84, 3.95, 0.38, "KHOA HỌC TỰ NHIÊN 6  •  CHƯƠNG IX", bg=TEAL, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.42, 6.8, 0.44, "CHỦ ĐỀ: NĂNG LƯỢNG", size=17, bold=True, color=TEAL_BRIGHT)
add_text(s1, 0.72, 1.98, 7.1, 0.60, "BÀI 48", size=28, bold=True, color=GOLD_BRIGHT)
add_text(s1, 0.72, 2.62, 7.1, 1.95, "SỰ CHUYỂN HOÁ\nNĂNG LƯỢNG", size=42, bold=True, color=WHITE, line_spacing=1.14)
add_rect(s1, 0.72, 4.74, 2.3, 0.06, fill=GOLD_BRIGHT)
add_text(s1, 0.72, 5.00, 6.9, 0.90,
         "Khám phá sự chuyển hoá năng lượng, sơ đồ dòng năng lượng,\nthực hành ống chỉ – con lắc – bóng nảy và Định luật bảo toàn năng lượng.",
         size=15, color=C_THE_SOFT, line_spacing=1.32)

add_rect(s1, 0.72, 6.16, 6.45, 0.64, fill=DEEP_CARD, border=TEAL_BRIGHT, border_pt=1.2, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.30, 6.05, 0.38, "SGK Kết nối tri thức với cuộc sống  |  Trang 168 – 170  |  40 Slide",
         size=13, bold=True, color=WHITE)

add_rect(s1, 8.02, 0.76, 4.72, 5.96, fill=WHITE, border=GOLD_BRIGHT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER, 8.14, 0.88, 4.48, 5.18)
add_text(s1, 8.15, 6.16, 4.46, 0.42, "Vòng chuyển hoá & Định luật bảo toàn năng lượng",
         size=11.5, bold=True, color=DEEP, align=PP_ALIGN.CENTER)
set_notes(s1, "Slide 1 - Trang bìa Bài 48: Sự chuyển hoá năng lượng (KHTN 6 - KNTT, tr. 168-170). Giới thiệu chủ đề tiết học.")


# ==============================================================================
# SLIDE 2: MỤC TIÊU BÀI HỌC & LỘ TRÌNH KHÁM PHÁ
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU BÀI HỌC (TR. 168)", "Mục tiêu cần đạt & Tiến trình 4 chặng khám phá Bài 48", 2, badge_bg=GOLD)

objs = [
    ("MỤC TIÊU 01", "Chuyển hoá & Truyền năng lượng", C_DONG, C_DONG_SOFT,
     "Lấy được ví dụ chứng tỏ: Năng lượng có thể chuyển từ dạng này sang dạng khác, từ vật này sang vật khác."),
    ("MỤC TIÊU 02", "Định luật bảo toàn năng lượng", C_HOA, C_HOA_SOFT,
     "Nêu được định luật bảo toàn năng lượng và lấy được ví dụ minh hoạ trong thí nghiệm và đời sống."),
]
for i, (tag, hd, col, soft, desc) in enumerate(objs):
    ox = 0.55 + i * 6.28
    add_rect(s2, ox, 1.28, 5.95, 2.30, fill=WHITE, border=col, border_pt=1.8, rounded=True, radius=0.06)
    add_rect(s2, ox + 0.16, 1.44, 5.63, 0.48, fill=col, rounded=True, radius=0.20)
    add_text(s2, ox + 0.26, 1.50, 5.43, 0.36, f"{tag}  •  {hd.upper()}", size=13.5, bold=True, color=WHITE)
    add_text(s2, ox + 0.24, 2.08, 5.47, 1.35, desc, size=15.5, color=SLATE_DARK, line_spacing=1.30)

add_badge(s2, 0.55, 3.84, 3.65, 0.36, "LỘ TRÌNH 4 CHẶNG KHÁM PHÁ", bg=DEEP, fg=WHITE, size=11)

road = [
    ("CHẶNG 1", "Khởi động", SOLAR, SOLAR_SOFT, "Ôn 7 dạng năng lượng\nTrải nghiệm xoa tay\nvà vỗ hai bàn tay"),
    ("CHẶNG 2", "Chuyển hoá NL", C_DONG, C_DONG_SOFT, "Quả bóng rổ, Đèn pin,\nMáy sấy tóc, Hoá năng,\nỐng chỉ biết lăn"),
    ("CHẶNG 3", "Định luật bảo toàn", C_THE, C_THE_SOFT, "Thí nghiệm 2 con lắc,\nEm bé chơi xích đu,\nThí nghiệm bóng nảy"),
    ("CHẶNG 4", "Luyện tập & STEM", C_HOA, C_HOA_SOFT, "5 câu trắc nghiệm,\nSơ đồ tư duy tổng kết\nvà dự án STEM tại nhà"),
]
for i, (ch, tt, col, soft, txt) in enumerate(road):
    rx = 0.55 + i * 3.12
    add_rect(s2, rx, 4.34, 2.86, 2.48, fill=soft, border=col, border_pt=1.5, rounded=True, radius=0.08)
    add_badge(s2, rx + 0.16, 4.50, 1.15, 0.32, ch, bg=col, fg=WHITE, size=10.5)
    add_text(s2, rx + 0.16, 4.92, 2.54, 0.40, tt, size=16, bold=True, color=DEEP)
    add_text(s2, rx + 0.16, 5.36, 2.54, 1.32, txt, size=13.2, color=SLATE_DARK, line_spacing=1.28)
    if i < 3:
        add_arrow_right(s2, rx + 2.90, 5.42, 0.18, 0.28, fill=GOLD_BRIGHT)
set_notes(s2, "Slide 2 - Giáo viên giới thiệu 2 mục tiêu chuẩn SGK tr. 168 và 4 chặng học tập của bài 48.")


# ==============================================================================
# SLIDE 3: ÔN TẬP KIẾN THỨC NỀN (KẾT NỐI BÀI 47)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "ÔN TẬP KIẾN THỨC NỀN  •  KẾT NỐI BÀI 47", "Nhắc lại nhanh 7 dạng năng lượng quen thuộc đã học", 3, badge_bg=TEAL)

energies = [
    ("1. ĐỘNG NĂNG", C_DONG, C_DONG_SOFT, "Năng lượng vật có được do đang chuyển động.\nVD: Xe đang chạy, cánh quạt quay, quả bóng đang bay."),
    ("2. THẾ NĂNG", C_THE, C_THE_SOFT, "Gồm thế năng hấp dẫn (vật ở trên cao) và thế năng đàn hồi (lò xo, dây cao su bị biến dạng)."),
    ("3. HOÁ NĂNG", C_HOA, C_HOA_SOFT, "Năng lượng dự trữ trong liên kết hoá học của thức ăn, pin, xăng dầu, than đá, củi, que diêm."),
    ("4. ĐIỆN NĂNG", C_DIEN, C_DIEN_SOFT, "Năng lượng do dòng điện cung cấp cho các thiết bị điện như đèn, quạt, máy sấy, ti vi..."),
    ("5. QUANG NĂNG", C_QUANG, C_QUANG_SOFT, "Năng lượng ánh sáng phát ra từ Mặt Trời, bóng đèn đang sáng, ngọn lửa nến, que diêm cháy."),
    ("6. NHIỆT NĂNG", C_NHIET, C_NHIET_SOFT, "Năng lượng gắn với nhiệt độ của vật: bếp lửa, dây nung máy sấy, bàn tay nóng khi cọ xát."),
    ("7. NĂNG LƯỢNG ÂM", C_AM, C_AM_SOFT, "Năng lượng truyền dưới dạng sóng âm: tiếng vỗ tay, tiếng bóng chạm sàn, tiếng nhạc, tiếng quạt."),
]
# Top row: 4 cards
for i in range(4):
    name, col, soft, desc = energies[i]
    cx = 0.55 + i * 3.10
    add_rect(s3, cx, 1.28, 2.92, 2.58, fill=soft, border=col, border_pt=1.5, rounded=True, radius=0.07)
    add_rect(s3, cx + 0.14, 1.42, 2.64, 0.44, fill=col, rounded=True, radius=0.22)
    add_text(s3, cx + 0.18, 1.48, 2.56, 0.32, name, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s3, cx + 0.18, 1.98, 2.56, 1.76, desc, size=13.2, color=SLATE_DARK, line_spacing=1.28)

# Bottom row: 3 cards centered cleanly
for j in range(3):
    name, col, soft, desc = energies[4 + j]
    cx = 0.55 + j * 4.16
    add_rect(s3, cx, 4.12, 3.92, 2.64, fill=soft, border=col, border_pt=1.5, rounded=True, radius=0.07)
    add_rect(s3, cx + 0.16, 4.26, 3.60, 0.44, fill=col, rounded=True, radius=0.22)
    add_text(s3, cx + 0.22, 4.32, 3.48, 0.32, name, size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s3, cx + 0.22, 4.84, 3.48, 1.78, desc, size=13.8, color=SLATE_DARK, line_spacing=1.28)
set_notes(s3, "Slide 3 - Nhắc lại kiến thức Bài 47 về 7 dạng năng lượng. Bảng màu 7 dạng năng lượng này sẽ giữ nhất quán suốt 40 slide.")


# ==============================================================================
# SLIDE 4: KHỞI ĐỘNG 1 — XOA HAI BÀN TAY KHI TRỜI LẠNH (TR. 168)
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "KHỞI ĐỘNG 1  •  TRẢI NGHIỆM TẠI LỚP (TR. 168)", "Thử nghiệm 1: Xoa hai bàn tay vào nhau khi trời lạnh", 4, badge_bg=SOLAR)

# Left: Challenge + Action
add_rect(s4, 0.55, 1.30, 5.80, 5.48, fill=GOLD_SOFT, border=GOLD, border_pt=1.8, rounded=True, radius=0.06)
add_badge(s4, 0.80, 1.50, 3.30, 0.38, "CÙNG LÀM NGAY TẠI CHỖ (10 GIÂY)", bg=SOLAR, fg=WHITE, size=11)
add_text(s4, 0.80, 2.08, 5.30, 1.55,
         "“Khi trời lạnh, ta thường xoa hai bàn tay vào nhau và thấy tay nóng lên. Tại sao?”",
         size=20, bold=True, italic=True, color=DEEP, line_spacing=1.32)
add_rect(s4, 0.80, 3.84, 5.30, 2.66, fill=WHITE, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s4, 1.00, 3.98, 4.90, 2.40, [
    [("Hướng dẫn quan sát:", True, False, SOLAR)],
    [("1. Áp chặt hai lòng bàn tay vào nhau rồi chà xát thật nhanh trong 10 giây.", False, False, SLATE_DARK)],
    [("2. Áp hai lòng bàn tay vừa xoa lên hai bên má để cảm nhận sự thay đổi nhiệt độ.", False, False, SLATE_DARK)],
    [("3. Nêu dạng năng lượng lúc tay đang chuyển động và dạng năng lượng xuất hiện sau đó!", True, False, DEEP)],
], size=14.2, line_spacing=1.28, space_after=8)

# Right: Analysis & Conversion Diagram
add_rect(s4, 6.62, 1.30, 6.16, 5.48, fill=WHITE, border=C_NHIET, border_pt=1.8, rounded=True, radius=0.06)
add_rect(s4, 6.80, 1.48, 5.80, 0.48, fill=C_NHIET, rounded=True, radius=0.20)
add_text(s4, 6.90, 1.54, 5.60, 0.36, "PHÂN TÍCH SỰ CHUYỂN HOÁ NĂNG LƯỢNG", size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Visual flow boxes
add_rect(s4, 6.92, 2.26, 2.30, 1.25, fill=C_DONG_SOFT, border=C_DONG, border_pt=2.0, rounded=True, radius=0.12)
add_text(s4, 7.00, 2.40, 2.14, 0.98, "ĐỘNG NĂNG\n(Hai bàn tay chuyển động cọ xát)", size=13.5, bold=True, color=C_DONG, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

add_arrow_right(s4, 9.36, 2.70, 0.68, 0.38, fill=GOLD_BRIGHT)

add_rect(s4, 10.18, 2.26, 2.30, 1.25, fill=C_NHIET_SOFT, border=C_NHIET, border_pt=2.0, rounded=True, radius=0.12)
add_text(s4, 10.26, 2.40, 2.14, 0.98, "NHIỆT NĂNG\n(Hai lòng bàn tay ấm nóng lên)", size=13.5, bold=True, color=C_NHIET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

add_rect(s4, 6.92, 3.84, 5.56, 2.66, fill=C_NHIET_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s4, 7.12, 3.98, 5.18, 2.40, [
    [("Giải thích khoa học:", True, False, C_NHIET)],
    [("• Khi ta xoa hai bàn tay vào nhau, hai tay đang chuyển động nên mang ", False, False, SLATE_DARK),
     ("động năng", True, False, C_DONG), (".", False, False, SLATE_DARK)],
    [("• Lực ma sát khi cọ xát làm ", False, False, SLATE_DARK),
     ("động năng chuyển hoá thành nhiệt năng", True, False, C_NHIET),
     (", khiến nhiệt độ bề mặt tay tăng lên và ta cảm thấy ấm áp hơn!", False, False, SLATE_DARK)],
], size=14.5, line_spacing=1.30, space_after=10)
set_notes(s4, "Slide 4 - Cho cả lớp thực hành xoa tay 10 giây, gọi 1-2 HS trả lời rồi chốt sơ đồ Động năng -> Nhiệt năng.")


# ==============================================================================
# SLIDE 5: KHỞI ĐỘNG 2 — VỖ HAI TAY VÀO NHAU (TR. 168)
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "KHỞI ĐỘNG 2  •  TRẢI NGHIỆM TẠI LỚP (TR. 168)", "Thử nghiệm 2: Vỗ hai tay vào nhau & Dẫn nhập vào Bài 48", 5, badge_bg=C_AM)

# Left: Prompt
add_rect(s5, 0.55, 1.30, 5.80, 5.48, fill=C_AM_SOFT, border=C_AM, border_pt=1.8, rounded=True, radius=0.06)
add_badge(s5, 0.80, 1.50, 2.85, 0.38, "THỬ NGHIỆM VỖ TAY", bg=C_AM, fg=WHITE, size=11)
add_text(s5, 0.80, 2.08, 5.30, 1.55,
         "“Khi vỗ hai tay vào nhau, ta nghe được tiếng vỗ tay. Trong hoạt động này đã có sự chuyển hoá năng lượng nào?”",
         size=19.5, bold=True, italic=True, color=DEEP, line_spacing=1.32)
add_rect(s5, 0.80, 3.84, 5.30, 2.66, fill=WHITE, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 1.00, 3.98, 4.90, 2.40, [
    [("Gợi ý suy luận nhanh:", True, False, C_AM)],
    [("• Trước khi hai bàn tay chạm vào nhau, hai tay đang chuyển động nhanh về phía nhau → có dạng năng lượng nào?", False, False, SLATE_DARK)],
    [("• Ngay khi va chạm, tai ta nghe tiếng “bốp” và lòng bàn tay cũng hơi nóng nhẹ → xuất hiện những dạng năng lượng nào?", False, False, SLATE_DARK)],
], size=14.2, line_spacing=1.28, space_after=8)

# Right: Analysis
add_rect(s5, 6.62, 1.30, 6.16, 3.68, fill=WHITE, border=C_AM, border_pt=1.8, rounded=True, radius=0.06)
add_rect(s5, 6.80, 1.48, 5.80, 0.46, fill=C_AM, rounded=True, radius=0.20)
add_text(s5, 6.90, 1.54, 5.60, 0.34, "CHUYỂN HOÁ NĂNG LƯỢNG KHI VỖ TAY", size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s5, 6.92, 2.42, 2.05, 1.30, fill=C_DONG_SOFT, border=C_DONG, border_pt=1.8, rounded=True, radius=0.12)
add_text(s5, 6.98, 2.58, 1.93, 1.00, "ĐỘNG NĂNG\n(Hai bàn tay chuyển động)", size=13, bold=True, color=C_DONG, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

add_arrow_right(s5, 9.08, 2.88, 0.56, 0.34, fill=GOLD_BRIGHT)

add_rect(s5, 9.76, 2.12, 2.74, 0.88, fill=C_AM_SOFT, border=C_AM, border_pt=1.8, rounded=True, radius=0.12)
add_text(s5, 9.84, 2.20, 2.58, 0.72, "NĂNG LƯỢNG ÂM\n(Tiếng vỗ tay vang lên)", size=12.8, bold=True, color=C_AM, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

add_rect(s5, 9.76, 3.16, 2.74, 0.88, fill=C_NHIET_SOFT, border=C_NHIET, border_pt=1.8, rounded=True, radius=0.12)
add_text(s5, 9.84, 3.24, 2.58, 0.72, "NHIỆT NĂNG (một phần)\n(Lòng bàn tay hơi ấm lên)", size=12.8, bold=True, color=C_NHIET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

add_text(s5, 6.92, 4.22, 5.56, 0.64,
         "→ Kết luận: Động năng của hai bàn tay chuyển hoá thành Năng lượng âm (chủ yếu) và một phần Nhiệt năng.",
         size=13.5, bold=True, color=DEEP, line_spacing=1.22)

# Bottom bridge card
add_rect(s5, 6.62, 5.18, 6.16, 1.60, fill=DEEP, border=GOLD_BRIGHT, border_pt=1.8, rounded=True, radius=0.08)
add_badge(s5, 6.86, 5.34, 2.50, 0.32, "ĐẶT VẤN ĐỀ BÀI HỌC", bg=GOLD_BRIGHT, fg=DEEP, size=10.5)
add_text(s5, 6.86, 5.74, 5.68, 0.90,
         "Năng lượng luôn biến đổi từ dạng này sang dạng khác quanh ta. Quá trình ấy tuân theo quy luật gì? Hãy cùng tìm hiểu trong Bài 48!",
         size=14, bold=True, color=WHITE, line_spacing=1.26)
set_notes(s5, "Slide 5 - Chốt hoạt động khởi động 2 (vỗ tay) và dẫn dắt tự nhiên sang Phần I: Chuyển hoá năng lượng.")


# ==============================================================================
# SLIDE 6: SECTION DIVIDER — PHẦN I: CHUYỂN HOÁ NĂNG LƯỢNG
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_divider(
    s6,
    "PHẦN I  •  SGK TRANG 168 – 169",
    "CHUYỂN HOÁ NĂNG LƯỢNG",
    "Phân tích quỹ đạo quả bóng rổ, vẽ sơ đồ dòng năng lượng cho các thiết bị quen thuộc\nvà chế tạo đồ chơi STEM “Ống chỉ biết lăn”.",
    ["1. Quả bóng rổ", "2. Đèn pin & Máy sấy", "3. Hoá năng & Câu 4", "4. Ống chỉ biết lăn"],
    badge_bg=C_DONG,
    page_num=6
)
set_notes(s6, "Slide 6 - Trang chuyển mục bước vào Phần I: Chuyển hoá năng lượng.")


# ==============================================================================
# SLIDE 7: QUAN SÁT HÌNH 48.1a — QUỸ ĐẠO CHUYỂN ĐỘNG QUẢ BÓNG RỔ (TR. 168)
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "PHẦN I  •  HÌNH 48.1a (TR. 168)", "Quan sát chuyển động của quả bóng rổ được ném lên cao", 7, badge_bg=C_DONG)

# Left: Authentic Hinh 48.1a
add_rect(s7, 0.55, 1.26, 5.10, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.4, rounded=True, radius=0.05)
add_picture_fit(s7, IMG_48_1A, 0.75, 1.40, 4.70, 4.60)
add_badge(s7, 1.05, 6.18, 4.10, 0.36, "Hình 48.1a. Chuyển động của quả bóng rổ", bg=DEEP, fg=WHITE, size=10.8)

# Right: 4 Positions Analysis
add_rect(s7, 5.90, 1.26, 6.88, 0.92, fill=C_THE_SOFT, border=C_THE, border_pt=1.3, rounded=True, radius=0.08)
add_rich_paragraphs(s7, 6.10, 1.36, 6.48, 0.74, [
    [("Mô tả hiện tượng (SGK tr. 168): ", True, False, C_THE),
     ("Một quả bóng rổ được ném lên cao, sau khi đạt đến điểm cao nhất, nó rơi xuống mặt đất, rồi nảy lên.", False, False, SLATE_DARK)]
], size=14, line_spacing=1.24)

pos_items = [
    ("Vị trí 1: Ngay khi rời tay ném lên", C_DONG, C_DONG_SOFT,
     "Quả bóng chuyển động với tốc độ lớn nhất → Động năng lớn, độ cao đang tăng dần."),
    ("Vị trí 2: Tại điểm cao nhất (đỉnh quỹ đạo)", C_THE, C_THE_SOFT,
     "Độ cao đạt cực đại → Thế năng hấp dẫn lớn nhất; tốc độ đi lên giảm về nhỏ nhất."),
    ("Vị trí 3: Đang rơi từ đỉnh xuống mặt đất", C_DONG, C_DONG_SOFT,
     "Độ cao giảm dần (Thế năng giảm), tốc độ rơi tăng dần (Động năng tăng mạnh)."),
    ("Vị trí 4: Va chạm mặt đất & nảy lên", C_NHIET, C_NHIET_SOFT,
     "Bóng biến dạng nhẹ, phát ra tiếng “bụp” và mặt tiếp xúc hơi ấm lên trước khi nảy ngược trở lại."),
]
for i, (pt_hd, col, soft, pdesc) in enumerate(pos_items):
    py = 2.34 + i * 1.14
    add_rect(s7, 5.90, py, 6.88, 1.00, fill=soft, border=col, border_pt=1.3, rounded=True, radius=0.08)
    add_text(s7, 6.10, py + 0.08, 6.48, 0.30, pt_hd, size=13.8, bold=True, color=col)
    add_text(s7, 6.10, py + 0.40, 6.48, 0.54, pdesc, size=13.0, color=SLATE_DARK, line_spacing=1.18)
set_notes(s7, "Slide 7 - Phân tích trực quan từng vị trí trên quỹ đạo ném bóng rổ Hình 48.1a để học sinh tự nhận thấy độ cao và tốc độ thay đổi ngược nhau.")


# ==============================================================================
# SLIDE 8: PHÂN TÍCH 3 GIAI ĐOẠN CHUYỂN HOÁ NĂNG LƯỢNG QUẢ BÓNG RỔ
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "PHẦN I  •  CHUYỂN HOÁ NĂNG LƯỢNG", "Phân tích 3 giai đoạn chuyển hoá năng lượng của quả bóng rổ", 8, badge_bg=C_DONG)

stages3 = [
    ("GIAI ĐOẠN 1", "BÓNG BAY LÊN CAO", C_THE, C_THE_SOFT,
     "Động năng  →  Thế năng",
     "• Quả bóng càng lên cao thì tốc độ càng giảm dần (động năng giảm).\n• Đồng thời độ cao so với mặt đất tăng dần (thế năng hấp dẫn tăng).\n• Kết luận: Động năng đã chuyển hoá thành thế năng."),
    ("GIAI ĐOẠN 2", "BÓNG RƠI XUỐNG ĐẤT", C_DONG, C_DONG_SOFT,
     "Thế năng  →  Động năng",
     "• Từ điểm cao nhất rơi xuống, độ cao giảm dần (thế năng giảm).\n• Quả bóng rơi càng lúc càng nhanh (động năng tăng).\n• Kết luận: Thế năng chuyển hoá ngược lại thành động năng."),
    ("GIAI ĐOẠN 3", "BÓNG CHẠM MẶT ĐẤT", C_NHIET, C_NHIET_SOFT,
     "Động năng  →  Nhiệt năng + Âm",
     "• Khi va chạm mạnh vào mặt đất, quả bóng nảy lên nhưng không cao bằng ban đầu.\n• Phát ra tiếng động “bụp” (năng lượng âm) và vị trí va chạm nóng lên (nhiệt năng).\n• Kết luận: Một phần năng lượng chuyển sang nhiệt năng và năng lượng âm."),
]
for i, (st_no, st_title, col, soft, eq, detail) in enumerate(stages3):
    sx = 0.55 + i * 4.16
    add_rect(s8, sx, 1.30, 3.92, 5.48, fill=WHITE, border=col, border_pt=1.8, rounded=True, radius=0.06)
    add_rect(s8, sx + 0.16, 1.46, 3.60, 0.72, fill=col, rounded=True, radius=0.18)
    add_text(s8, sx + 0.22, 1.50, 3.48, 0.28, st_no, size=11, bold=True, color=GOLD_SOFT, align=PP_ALIGN.CENTER)
    add_text(s8, sx + 0.22, 1.78, 3.48, 0.34, st_title, size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_rect(s8, sx + 0.16, 2.34, 3.60, 0.64, fill=soft, border=col, border_pt=1.2, rounded=True, radius=0.12)
    add_text(s8, sx + 0.20, 2.44, 3.52, 0.44, eq, size=14.5, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s8, sx + 0.20, 3.16, 3.52, 3.42, detail, size=13.8, color=SLATE_DARK, line_spacing=1.34)
    if i < 2:
        add_arrow_right(s8, sx + 3.96, 3.85, 0.16, 0.30, fill=GOLD_BRIGHT)
set_notes(s8, "Slide 8 - Làm rõ 3 giai đoạn chuyển hoá năng lượng theo đúng diễn đạt SGK tr. 168.")


# ==============================================================================
# SLIDE 9: SƠ ĐỒ DÒNG NĂNG LƯỢNG (HÌNH 48.1b) & QUY ƯỚC VẼ SƠ ĐỒ
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_chrome(s9, "PHẦN I  •  SƠ ĐỒ DÒNG NĂNG LƯỢNG (HÌNH 48.1b)", "Đọc hiểu Hình 48.1b & Quy ước vẽ Sơ đồ dòng năng lượng", 9, badge_bg=C_THE)

# Left: Hinh 48.1b + Full 48.1 comparison
add_rect(s9, 0.55, 1.28, 5.65, 5.50, fill=WHITE, border=C_THE, border_pt=1.6, rounded=True, radius=0.06)
add_badge(s9, 0.80, 1.44, 4.10, 0.36, "SƠ ĐỒ CHUYỂN HOÁ QUẢ BÓNG (HÌNH 48.1b)", bg=C_THE, fg=WHITE, size=10.5)
add_picture_fit(s9, IMG_48_1B, 0.85, 1.98, 5.05, 3.15)
add_rect(s9, 0.80, 5.30, 5.15, 1.26, fill=C_THE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s9, 0.96, 5.38, 4.84, 1.12, [
    [("Điểm đặc biệt của Hình 48.1b:", True, False, DEEP)],
    [("• Mũi tên ", False, False, SLATE_DARK), ("hai chiều (↔)", True, False, C_THE),
     (" giữa Động năng và Thế năng cho thấy chúng chuyển hoá qua lại liên tục khi bóng đi lên và rơi xuống!", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.24, space_after=3)

# Right: How to draw an energy flow diagram
add_rect(s9, 6.45, 1.28, 6.33, 5.50, fill=WHITE, border=DEEP, border_pt=1.6, rounded=True, radius=0.06)
add_rect(s9, 6.62, 1.44, 5.99, 0.48, fill=DEEP, rounded=True, radius=0.18)
add_text(s9, 6.72, 1.50, 5.79, 0.36, "QUY ƯỚC VẼ SƠ ĐỒ DÒNG NĂNG LƯỢNG", size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

rules = [
    ("1. Ô chữ nhật (Hộp năng lượng)", C_HOA, C_HOA_SOFT,
     "Ghi tên từng dạng năng lượng xuất hiện trong quá trình (Động năng, Thế năng, Điện năng, Quang năng, Nhiệt năng...)."),
    ("2. Mũi tên một chiều (→)", C_DONG, C_DONG_SOFT,
     "Biểu diễn chiều chuyển hoá từ dạng năng lượng ban đầu sang dạng năng lượng tạo thành sau đó."),
    ("3. Mũi tên phân nhánh (⇶)", C_NHIET, C_NHIET_SOFT,
     "Dùng khi một dạng năng lượng đồng thời chuyển hoá thành nhiều dạng năng lượng khác nhau (VD: nhiệt + âm)."),
    ("4. Mũi tên hai chiều (↔)", C_THE, C_THE_SOFT,
     "Dùng khi hai dạng năng lượng có thể chuyển hoá qua lại lẫn nhau (VD: Động năng ↔ Thế năng)."),
]
for i, (rt, col, soft, rd) in enumerate(rules):
    ry = 2.08 + i * 1.15
    add_rect(s9, 6.64, ry, 5.95, 1.02, fill=soft, border=col, border_pt=1.2, rounded=True, radius=0.08)
    add_text(s9, 6.82, ry + 0.08, 5.60, 0.30, rt, size=13.5, bold=True, color=col)
    add_text(s9, 6.82, ry + 0.40, 5.60, 0.56, rd, size=12.6, color=SLATE_DARK, line_spacing=1.18)
set_notes(s9, "Slide 9 - Hướng dẫn học sinh nắm kỹ quy ước vẽ 'sơ đồ dòng năng lượng' trước khi thực hành Câu 1 và Câu 2 SGK tr. 168.")


# ==============================================================================
# SLIDE 10: HOẠT ĐỘNG CÂU HỎI 1 — ĐÈN PIN BẬT SÁNG (HÌNH 48.2, TR. 168)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "HOẠT ĐỘNG NHÓM  •  CÂU HỎI 1 (TR. 168)", "Khám phá cấu tạo & Các dạng năng lượng của Đèn pin bật sáng", 10, badge_bg=C_HOA)

# Top Question Banner
add_rect(s10, 0.55, 1.24, 12.23, 1.06, fill=GOLD_SOFT, border=GOLD, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s10, 0.78, 1.59, 1.75, 0.36, "CÂU HỎI 1", bg=GOLD, fg=WHITE, size=11)
add_text(s10, 2.70, 1.34, 9.88, 0.86,
         "Gọi tên các dạng năng lượng xuất hiện khi đèn pin được bật sáng (Hình 48.2).\nVẽ sơ đồ chỉ ra sự chuyển hoá năng lượng (còn gọi là sơ đồ dòng năng lượng) của đèn pin.",
         size=15, bold=True, color=DEEP, line_spacing=1.26, valign=MSO_ANCHOR.MIDDLE)

# Left: Hinh 48.2
add_rect(s10, 0.55, 2.50, 5.95, 4.30, fill=WHITE, border=C_HOA, border_pt=1.5, rounded=True, radius=0.06)
add_picture_fit(s10, IMG_48_2, 0.75, 2.76, 5.55, 3.05)
add_badge(s10, 1.85, 6.08, 3.35, 0.36, "Hình 48.2. Đèn pin bật sáng", bg=C_HOA, fg=WHITE, size=11)

# Right: 3-Part Guided Inquiry
parts_pin = [
    ("BỘ PHẬN 1: PIN (2 cục pin nối tiếp)", C_HOA, C_HOA_SOFT,
     "Bên trong pin chứa các hoá chất dự trữ sẵn năng lượng → Đây là dạng năng lượng gì?",
     "Gợi ý: Năng lượng dự trữ trong chất hoá học → HOÁ NĂNG."),
    ("BỘ PHẬN 2: DÂY DẪN & CÔNG TẮC", C_DIEN, C_DIEN_SOFT,
     "Khi bật công tắc, mạch điện kín xuất hiện dòng điện chạy qua dây dẫn → Dạng năng lượng gì?",
     "Gợi ý: Năng lượng của dòng điện → ĐIỆN NĂNG."),
    ("BỘ PHẬN 3: BÓNG ĐÈN PHÁT SÁNG", C_QUANG, C_QUANG_SOFT,
     "Bóng đèn toả ánh sáng chiếu rõ vật, sờ vỏ đèn sau một lúc thấy ấm nóng → Có những dạng nào?",
     "Gợi ý: Ánh sáng (QUANG NĂNG) + Toả ấm (NHIỆT NĂNG)."),
]
for i, (bp, col, soft, q_hint, ans_hint) in enumerate(parts_pin):
    py = 2.50 + i * 1.48
    add_rect(s10, 6.75, py, 6.03, 1.34, fill=soft, border=col, border_pt=1.4, rounded=True, radius=0.08)
    add_text(s10, 6.95, py + 0.08, 5.65, 0.30, bp, size=13.5, bold=True, color=col)
    add_text(s10, 6.95, py + 0.40, 5.65, 0.48, q_hint, size=12.6, color=SLATE_DARK, line_spacing=1.18)
    add_text(s10, 6.95, py + 0.92, 5.65, 0.34, ans_hint, size=12.4, bold=True, color=DEEP)
set_notes(s10, "Slide 10 - Tổ chức cho HS thảo luận theo cặp/nhóm 2 phút để xác định các dạng năng lượng tại 3 bộ phận của đèn pin Hình 48.2.")


# ==============================================================================
# SLIDE 11: ĐÁP ÁN CÂU HỎI 1 — SƠ ĐỒ DÒNG NĂNG LƯỢNG ĐÈN PIN
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_chrome(s11, "CHỮA BÀI  •  CÂU HỎI 1 (TR. 168)", "Đáp án: Sơ đồ dòng năng lượng của Đèn pin bật sáng", 11, badge_bg=C_HOA)

# Top large crisp TikZ diagram
add_rect(s11, 0.55, 1.24, 12.23, 3.65, fill=WHITE, border=C_HOA, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s11, IMG_DEN_PIN, 0.80, 1.34, 11.73, 3.45)

# Bottom 2 explanation cards
add_rect(s11, 0.55, 5.08, 6.45, 1.74, fill=C_HOA_SOFT, border=C_HOA, border_pt=1.4, rounded=True, radius=0.08)
add_rich_paragraphs(s11, 0.76, 5.18, 6.04, 1.54, [
    [("4 dạng năng lượng xuất hiện khi đèn pin sáng:", True, False, C_HOA)],
    [("1. ", True, False, DEEP), ("Hoá năng", True, False, C_HOA), (" (dự trữ sẵn trong pin).", False, False, SLATE_DARK)],
    [("2. ", True, False, DEEP), ("Điện năng", True, False, C_DIEN), (" (dòng điện truyền qua dây dẫn tới bóng đèn).", False, False, SLATE_DARK)],
    [("3. ", True, False, DEEP), ("Quang năng", True, False, C_QUANG), (" (ánh sáng có ích) và ", False, False, SLATE_DARK),
     ("4. Nhiệt năng", True, False, C_NHIET), (" (làm bóng đèn ấm lên).", False, False, SLATE_DARK)],
], size=13.4, line_spacing=1.22, space_after=4)

add_rect(s11, 7.22, 5.08, 5.56, 1.74, fill=GOLD_SOFT, border=GOLD, border_pt=1.4, rounded=True, radius=0.08)
add_rich_paragraphs(s11, 7.42, 5.18, 5.16, 1.54, [
    [("Lưu ý ghi điểm khi vẽ sơ đồ:", True, False, SOLAR)],
    [("• Không bỏ sót ", False, False, SLATE_DARK), ("Nhiệt năng", True, False, C_NHIET),
     (" vì bất kỳ bóng đèn nào (kể cả đèn LED) khi sáng đều toả ra một phần nhiệt.", False, False, SLATE_DARK)],
    [("• So với đèn sợi đốt, đèn pin LED chuyển nhiều điện năng thành quang năng hơn và ít nhiệt năng hơn → tiết kiệm pin!", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.22, space_after=4)
set_notes(s11, "Slide 11 - Chốt sơ đồ dòng năng lượng chuẩn của đèn pin. Lưu ý học sinh không quên nhánh nhiệt năng bên cạnh quang năng.")


# ==============================================================================
# SLIDE 12: HOẠT ĐỘNG CÂU HỎI 2a — MÁY SẤY TÓC (HÌNH 48.3, TR. 168)
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
add_chrome(s12, "HOẠT ĐỘNG NHÓM  •  CÂU HỎI 2a (TR. 168)", "Khám phá sự chuyển hoá năng lượng của Máy sấy tóc (Hình 48.3)", 12, badge_bg=C_DIEN)

# Left: Hinh 48.3
add_rect(s12, 0.55, 1.26, 5.45, 5.54, fill=WHITE, border=C_DIEN, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s12, IMG_48_3, 0.78, 1.44, 5.00, 4.55)
add_badge(s12, 1.25, 6.16, 4.05, 0.36, "Hình 48.3. Máy sấy tóc đang hoạt động", bg=C_DIEN, fg=WHITE, size=11)

# Right: Question 2a + Clues
add_rect(s12, 6.24, 1.26, 6.54, 1.56, fill=C_DIEN_SOFT, border=C_DIEN, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s12, 6.46, 1.42, 1.95, 0.32, "CÂU HỎI 2a", bg=C_DIEN, fg=WHITE, size=10.5)
add_text(s12, 6.46, 1.82, 6.10, 0.88,
         "Hình 48.3 mô tả một máy sấy tóc đang hoạt động. Mũi tên trên sơ đồ dòng năng lượng cho thấy sự chuyển hoá điện năng thành ba dạng năng lượng khác. Tên ba dạng năng lượng đó là gì?",
         size=14.2, bold=True, color=DEEP, line_spacing=1.24)

clues_dryer = [
    ("Dấu hiệu (1): Cánh quạt bên trong quay rất nhanh", C_DONG, C_DONG_SOFT,
     "Quạt quay tạo luồng gió mạnh thổi ra khỏi miệng máy sấy → Tạo ra dạng năng lượng nào?  [ ? ]"),
    ("Dấu hiệu (2): Dây nung nóng đỏ làm nóng luồng gió", C_NHIET, C_NHIET_SOFT,
     "Luồng khí thổi ra rất ấm/nóng giúp tóc khô nhanh → Tạo ra dạng năng lượng nào?  [ ? ]"),
    ("Dấu hiệu (3): Tiếng động cơ & tiếng gió ù ù khi bật máy", C_AM, C_AM_SOFT,
     "Tai ta nghe rõ tiếng ồn phát ra trong suốt lúc máy chạy → Tạo ra dạng năng lượng nào?  [ ? ]"),
]
for i, (ct, col, soft, cd) in enumerate(clues_dryer):
    cy = 3.04 + i * 1.28
    add_rect(s12, 6.24, cy, 6.54, 1.14, fill=soft, border=col, border_pt=1.3, rounded=True, radius=0.08)
    add_text(s12, 6.44, cy + 0.10, 6.14, 0.32, ct, size=13.8, bold=True, color=col)
    add_text(s12, 6.44, cy + 0.46, 6.14, 0.58, cd, size=13.2, color=SLATE_DARK, line_spacing=1.20)
set_notes(s12, "Slide 12 - Cho học sinh quan sát Hình 48.3 và dựa vào 3 dấu hiệu thực tế khi dùng máy sấy tóc để điền 3 ô dấu ?.")


# ==============================================================================
# SLIDE 13: ĐÁP ÁN CÂU HỎI 2a & MỞ RỘNG CÂU HỎI 2b (THIẾT BỊ ĐIỆN)
# ==============================================================================
s13 = prs.slides.add_slide(BLANK)
add_chrome(s13, "CHỮA BÀI  •  CÂU HỎI 2a & 2b (TR. 168)", "Đáp án Máy sấy tóc & Mở rộng các thiết bị điện gia dụng", 13, badge_bg=C_DIEN)

# Top: Razor-sharp TikZ diagram of Dryer
add_rect(s13, 0.55, 1.20, 12.23, 3.05, fill=WHITE, border=C_DIEN, border_pt=1.5, rounded=True, radius=0.06)
add_picture_fit(s13, IMG_MAY_SAY, 0.80, 1.28, 11.73, 2.88)

# Bottom: Q2b — 6 household electrical devices
add_badge(s13, 0.55, 4.38, 6.10, 0.34, "CÂU 2b: THÊM CÁC THIẾT BỊ ĐIỆN BIẾN ĐỔI ĐIỆN NĂNG KHÁC", bg=DEEP, fg=WHITE, size=10.8)

devices = [
    ("Ti vi (Tivi)", C_QUANG, C_QUANG_SOFT, "Điện năng → Quang năng (hình ảnh) + Năng lượng âm (tiếng) + Nhiệt năng."),
    ("Quạt điện", C_DONG, C_DONG_SOFT, "Điện năng → Động năng (cánh quạt quay) + Nhiệt năng + Năng lượng âm."),
    ("Bàn là / Ấm siêu tốc", C_NHIET, C_NHIET_SOFT, "Điện năng → Nhiệt năng (làm phẳng áo, đun sôi nước) + ít Quang năng (đèn báo)."),
    ("Máy giặt", C_THE, C_THE_SOFT, "Điện năng → Động năng (lồng giặt quay) + Nhiệt năng + Năng lượng âm."),
    ("Loa phát thanh", C_AM, C_AM_SOFT, "Điện năng → Năng lượng âm (âm thanh phát ra) + một phần nhỏ Nhiệt năng."),
    ("Bóng đèn LED", C_HOA, C_HOA_SOFT, "Điện năng → Quang năng (chiếu sáng chủ yếu) + rất ít Nhiệt năng."),
]
for idx, (dname, col, soft, dflow) in enumerate(devices):
    r, c = divmod(idx, 3)
    dx = 0.55 + c * 4.14
    dy = 4.82 + r * 1.06
    add_rect(s13, dx, dy, 3.94, 0.96, fill=soft, border=col, border_pt=1.2, rounded=True, radius=0.08)
    add_text(s13, dx + 0.14, dy + 0.06, 3.66, 0.28, dname, size=12.8, bold=True, color=col)
    add_text(s13, dx + 0.14, dy + 0.34, 3.66, 0.56, dflow, size=11.4, color=SLATE_DARK, line_spacing=1.15)
set_notes(s13, "Slide 13 - Chốt đáp án 2a (Động năng, Nhiệt năng, Năng lượng âm) và mở rộng 6 thiết bị điện cho câu 2b.")


# ==============================================================================
# SLIDE 14: CÂU HỎI 3 — HOÁ NĂNG CHUYỂN HOÁ THÀNH CÁC DẠNG NÀO? (TR. 168)
# ==============================================================================
s14 = prs.slides.add_slide(BLANK)
add_chrome(s14, "KHÁM PHÁ  •  CÂU HỎI 3 (TR. 168)", "Hoá năng có thể chuyển hoá thành những dạng năng lượng nào?", 14, badge_bg=C_HOA)

# Top large crisp 5-branch diagram
add_rect(s14, 0.55, 1.24, 12.23, 4.46, fill=WHITE, border=C_HOA, border_pt=1.5, rounded=True, radius=0.06)
add_picture_fit(s14, IMG_HOANANG, 0.72, 1.32, 11.88, 4.30)

# Bottom takeaway strip
add_rect(s14, 0.55, 5.86, 12.23, 0.98, fill=C_HOA_SOFT, border=C_HOA, border_pt=1.4, rounded=True, radius=0.10)
add_rich_paragraphs(s14, 0.78, 5.94, 11.78, 0.82, [
    [("Kết luận Câu 3: ", True, False, C_HOA),
     ("Hoá năng là nguồn năng lượng dự trữ cực kỳ linh hoạt — có thể chuyển hoá thành ", False, False, SLATE_DARK),
     ("Động năng, Thế năng, Nhiệt năng, Quang năng, Điện năng và Năng lượng âm", True, False, DEEP),
     (" tuỳ vào thiết bị và quá trình sử dụng!", False, False, SLATE_DARK)]
], size=14.2, line_spacing=1.24)
set_notes(s14, "Slide 14 - Trả lời đầy đủ Câu 3 SGK tr. 168 qua sơ đồ 5 nhánh chuyển hoá từ Hoá năng kèm ví dụ gần gũi với học sinh lớp 6.")


# ==============================================================================
# SLIDE 15: PHIẾU HỌC TẬP CÂU HỎI 4 — ĐIỀN TỪ (1) → (6) (TR. 169)
# ==============================================================================
s15 = prs.slides.add_slide(BLANK)
add_chrome(s15, "LUYỆN TẬP  •  CÂU HỎI 4 (TR. 169)", "Phiếu học tập: Điền từ thích hợp vào chỗ trống (1) → (6)", 15, badge_bg=GOLD)

# Word Bank Top Bar
add_rect(s15, 0.55, 1.24, 12.23, 0.82, fill=GOLD_SOFT, border=GOLD, border_pt=1.5, rounded=True, radius=0.12)
add_text(s15, 0.76, 1.46, 2.25, 0.36, "KHUNG TỪ CHO SẴN:", size=13, bold=True, color=SOLAR)
words4 = ["động năng", "thế năng", "điện năng", "nhiệt năng", "năng lượng ánh sáng"]
wx_cur = 3.08
for wtxt in words4:
    ww = 2.45 if len(wtxt) > 12 else 1.62
    add_badge(s15, wx_cur, 1.42, ww, 0.44, wtxt, bg=SOLAR, fg=WHITE, size=11.5)
    wx_cur += ww + 0.16

# 3 Fill-in-the-blank prompt cards
q4_prompts = [
    ("a)", C_DONG, C_DONG_SOFT,
     "Hoá năng lưu trữ trong thực phẩm, khi ta ăn, được chuyển hoá thành   ________(1)________   giúp ta đạp xe."),
    ("b)", C_NHIET, C_NHIET_SOFT,
     "Hoá năng lưu trữ trong que diêm, khi cọ xát với vỏ bao diêm, được chuyển hoá thành   ________(2)________   và   ________(3)________ ."),
    ("c)", C_THE, C_THE_SOFT,
     "Hoá năng trong nhiên liệu (xăng, dầu) khi đốt cháy được chuyển hoá thành   ________(4)________ ,   ________(5)________   và   ________(6)________   của máy bay, tàu hoả."),
]
for i, (lbl, col, soft, txt) in enumerate(q4_prompts):
    qy = 2.28 + i * 1.46
    add_rect(s15, 0.55, qy, 12.23, 1.30, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.08)
    add_oval(s15, 0.78, qy + 0.32, 0.66, 0.66, fill=col)
    add_text(s15, 0.78, qy + 0.42, 0.66, 0.46, lbl, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s15, 1.66, qy + 0.18, 10.86, 0.94, txt, size=16.5, bold=False, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.34)

add_text(s15, 0.55, 6.66, 12.23, 0.30,
         "Thảo luận nhóm 2 phút — Ghi nhanh các từ (1) đến (6) vào vở hoặc Phiếu học tập!",
         size=12.5, bold=True, italic=True, color=TEAL, align=PP_ALIGN.CENTER)
set_notes(s15, "Slide 15 - Chiếu nguyên văn Câu 4 SGK tr. 169 để HS tự điền vào phiếu học tập trước khi giáo viên chuyển sang Slide 16 chữa bài.")


# ==============================================================================
# SLIDE 16: CHỮA BÀI CÂU HỎI 4 — ĐÁP ÁN CHI TIẾT (1) → (6) (TR. 169)
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
add_chrome(s16, "CHỮA BÀI  •  CÂU HỎI 4 (TR. 169)", "Đáp án hoàn chỉnh & Giải thích từng chỗ trống (1) → (6)", 16, badge_bg=C_DONG)

# Card a
add_rect(s16, 0.55, 1.26, 12.23, 1.48, fill=C_DONG_SOFT, border=C_DONG, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s16, 0.78, 1.42, 1.20, 0.34, "CÂU 4a", bg=C_DONG, fg=WHITE, size=11)
add_rich_paragraphs(s16, 2.15, 1.38, 10.42, 1.24, [
    [("Hoá năng lưu trữ trong thực phẩm, khi ta ăn, được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(1) động năng", True, False, C_DONG), (" giúp ta đạp xe.", False, False, SLATE_DARK)],
    [("→ Giải thích: ", True, False, DEEP), ("Cơ thể chuyển hoá chất dinh dưỡng trong thức ăn giúp cơ bắp co duỗi, tạo chuyển động quay bàn đạp (động năng).", False, True, SLATE_MED)]
], size=14.6, line_spacing=1.26, space_after=6)

# Card b
add_rect(s16, 0.55, 2.94, 12.23, 1.56, fill=C_NHIET_SOFT, border=C_NHIET, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s16, 0.78, 3.10, 1.20, 0.34, "CÂU 4b", bg=C_NHIET, fg=WHITE, size=11)
add_rich_paragraphs(s16, 2.15, 3.06, 10.42, 1.32, [
    [("Hoá năng lưu trữ trong que diêm, khi cọ xát với vỏ bao diêm, được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(2) nhiệt năng", True, False, C_NHIET), (" và ", False, False, SLATE_DARK),
     ("(3) năng lượng ánh sáng", True, False, C_QUANG), (".", False, False, SLATE_DARK)],
    [("→ Giải thích: ", True, False, DEEP), ("Que diêm bốc cháy toả hơi nóng (nhiệt năng) và phát sáng rực rỡ (năng lượng ánh sáng). Có thể đảo thứ tự (2) và (3).", False, True, SLATE_MED)]
], size=14.6, line_spacing=1.26, space_after=6)

# Card c
add_rect(s16, 0.55, 4.70, 12.23, 2.10, fill=C_THE_SOFT, border=C_THE, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s16, 0.78, 4.86, 1.20, 0.34, "CÂU 4c", bg=C_THE, fg=WHITE, size=11)
add_rich_paragraphs(s16, 2.15, 4.82, 10.42, 1.88, [
    [("Hoá năng trong nhiên liệu (xăng, dầu) khi đốt cháy được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(4) động năng", True, False, C_DONG), (", ", False, False, SLATE_DARK),
     ("(5) thế năng", True, False, C_THE), (" (hoặc ", False, False, SLATE_DARK),
     ("điện năng", True, False, C_DIEN), (") và ", False, False, SLATE_DARK),
     ("(6) nhiệt năng", True, False, C_NHIET), (" của máy bay, tàu hoả.", False, False, SLATE_DARK)],
    [("→ Giải thích sâu: ", True, False, DEEP),
     ("• Động cơ đẩy máy bay, tàu hoả chạy nhanh (động năng) và đưa máy bay bay lên độ cao lớn (thế năng).\n"
      "• Quá trình đốt nhiên liệu làm động cơ rất nóng (nhiệt năng), đồng thời chạy máy phát tạo điện năng cho khoang hành khách.", False, True, SLATE_MED)]
], size=14.2, line_spacing=1.26, space_after=6)
set_notes(s16, "Slide 16 - Chốt đáp án chuẩn Câu 4 (1->6). Lưu ý công nhận cả phương án (5) thế năng hoặc điện năng cho máy bay/tàu hoả.")


# ==============================================================================
# SLIDE 17: THỰC HÀNH STEM — ỐNG CHỈ BIẾT LĂN (HÌNH 48.4, TR. 169)
# ==============================================================================
s17 = prs.slides.add_slide(BLANK)
add_chrome(s17, "THỰC HÀNH STEM  •  HÌNH 48.4 (TR. 169)", "Chế tạo đồ chơi “Ống chỉ biết lăn” — Dụng cụ & 5 bước lắp ráp", 17, badge_bg=TEAL)

# Left: Hinh 48.4 + Materials
add_rect(s17, 0.55, 1.26, 5.45, 5.54, fill=WHITE, border=TEAL, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s17, IMG_48_4, 0.75, 1.48, 5.05, 2.55)
add_badge(s17, 1.45, 4.16, 3.65, 0.34, "Hình 48.4. Cách làm đồ chơi ống chỉ lăn", bg=TEAL, fg=WHITE, size=10.8)

add_rect(s17, 0.78, 4.66, 4.99, 1.94, fill=C_THE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s17, 0.96, 4.76, 4.64, 1.74, [
    [("Chuẩn bị 6 vật liệu đơn giản:", True, False, DEEP)],
    [("• 1 lõi ống chỉ rỗng        • 1 sợi dây cao su (dây chun)", False, False, SLATE_DARK)],
    [("• 1 que tăm nhỏ            • 1 đoạn băng dính", False, False, SLATE_DARK)],
    [("• 1 vòng đệm (long đen / nắp đục lỗ)   • 1 chiếc bút chì", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.28, space_after=4)

# Right: 5 Step Cards
steps_spool = [
    ("Bước 1", "Quấn một sợi dây cao su xung quanh que tăm rồi luồn dây xuyên qua lõi ống chỉ như Hình 48.4."),
    ("Bước 2", "Dùng băng dính dán chặt để giữ cố định que tăm vào một đầu của ống chỉ."),
    ("Bước 3", "Ở đầu còn lại, luồn vòng dây cao su qua vòng đệm (giảm ma sát) rồi quấn vòng dây quanh chiếc bút chì."),
    ("Bước 4", "Dùng tay vặn chiếc bút chì quay nhiều vòng để xoắn căng sợi dây cao su bên trong lõi ống chỉ."),
    ("Bước 5", "Đặt ống chỉ lên mặt bàn hoặc sàn nhà phẳng, mịn rồi thả tay giữ bút chì ra và quan sát!"),
]
for i, (st, sdesc) in enumerate(steps_spool):
    sy = 1.26 + i * 1.13
    add_rect(s17, 6.24, sy, 6.54, 1.00, fill=WHITE, border=TEAL, border_pt=1.3, rounded=True, radius=0.08)
    add_badge(s17, 6.42, sy + 0.28, 1.12, 0.44, st, bg=TEAL, fg=WHITE, size=12)
    add_text(s17, 7.70, sy + 0.10, 4.92, 0.80, sdesc, size=13.6, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.20)
set_notes(s17, "Slide 17 - Hướng dẫn học sinh cách lắp ráp đồ chơi STEM 'Ống chỉ biết lăn' theo 5 bước Hình 48.4 SGK tr. 169.")


# ==============================================================================
# SLIDE 18: GIẢI MÃ KHOA HỌC "ỐNG CHỈ BIẾT LĂN" (CÂU a & b, TR. 169)
# ==============================================================================
s18 = prs.slides.add_slide(BLANK)
add_chrome(s18, "THỰC HÀNH STEM  •  GIẢI THÍCH HIỆN TƯỢNG", "Giải mã khoa học: Tại sao ống chỉ lăn được & Làm sao lăn xa hơn?", 18, badge_bg=TEAL)

# Top Flow Diagram Banner
add_rect(s18, 0.55, 1.24, 12.23, 1.38, fill=DEEP, border=GOLD_BRIGHT, border_pt=1.8, rounded=True, radius=0.08)
add_badge(s18, 0.80, 1.38, 3.60, 0.30, "CHUỖI CHUYỂN HOÁ NĂNG LƯỢNG", bg=GOLD_BRIGHT, fg=DEEP, size=10.5)

flow_sp = [
    ("HOÁ NĂNG / CƠ TAY\n(Vặn bút chì)", C_HOA),
    ("THẾ NĂNG ĐÀN HỒI\n(Dây cao su bị xoắn)", C_THE),
    ("ĐỘNG NĂNG\n(Ống chỉ tự lăn đi)", C_DONG),
    ("NHIỆT NĂNG\n(Ma sát → dừng lại)", C_NHIET),
]
for i, (ft, fcol) in enumerate(flow_sp):
    fx = 0.80 + i * 3.04
    add_rect(s18, fx, 1.76, 2.58, 0.72, fill=fcol, rounded=True, radius=0.18)
    add_text(s18, fx + 0.08, 1.80, 2.42, 0.64, ft, size=11.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    if i < 3:
        add_arrow_right(s18, fx + 2.66, 1.98, 0.30, 0.28, fill=GOLD_BRIGHT)

# Bottom Left: Câu a
add_rect(s18, 0.55, 2.84, 5.95, 3.96, fill=C_THE_SOFT, border=C_THE, border_pt=1.6, rounded=True, radius=0.07)
add_rect(s18, 0.72, 3.00, 5.61, 0.48, fill=C_THE, rounded=True, radius=0.18)
add_text(s18, 0.82, 3.06, 5.41, 0.36, "CÂU a: TẠI SAO ỐNG CHỈ LĂN ĐƯỢC?", size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rich_paragraphs(s18, 0.80, 3.64, 5.45, 3.00, [
    [("1. Khi vặn bút chì: ", True, False, DEEP),
     ("Sợi dây cao su bên trong bị xoắn chặt lại và tích trữ ", False, False, SLATE_DARK),
     ("thế năng đàn hồi", True, False, C_THE), (".", False, False, SLATE_DARK)],
    [("2. Khi thả tay giữ bút chì: ", True, False, DEEP),
     ("Bút chì bị mặt sàn cản không quay được, nên dây cao su tự tháo xoắn làm quay thân ống chỉ.", False, False, SLATE_DARK)],
    [("3. Kết luận: ", True, False, C_DONG),
     ("Thế năng đàn hồi của dây cao su đã chuyển hoá thành ", False, False, SLATE_DARK),
     ("động năng", True, False, C_DONG), (" giúp ống chỉ tự lăn về phía trước!", False, False, SLATE_DARK)],
], size=14.2, line_spacing=1.28, space_after=10)

# Bottom Right: Câu b
add_rect(s18, 6.83, 2.84, 5.95, 3.96, fill=C_DONG_SOFT, border=C_DONG, border_pt=1.6, rounded=True, radius=0.07)
add_rect(s18, 7.00, 3.00, 5.61, 0.48, fill=C_DONG, rounded=True, radius=0.18)
add_text(s18, 7.10, 3.06, 5.41, 0.36, "CÂU b: LÀM THẾ NÀO ĐỂ ỐNG CHỈ LĂN XA HƠN?", size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rich_paragraphs(s18, 7.08, 3.64, 5.45, 3.00, [
    [("• Cách 1 (Tăng năng lượng dự trữ): ", True, False, C_DONG),
     ("Vặn bút chì nhiều vòng hơn (trong giới hạn bền của dây) để dây cao su xoắn chặt hơn → dự trữ nhiều thế năng đàn hồi hơn.", False, False, SLATE_DARK)],
    [("• Cách 2 (Chọn dây đàn hồi tốt): ", True, False, C_THE),
     ("Dùng dây cao su có độ đàn hồi tốt (hoặc chập đôi dây nếu ống chỉ nặng).", False, False, SLATE_DARK)],
    [("• Cách 3 (Giảm hao phí do ma sát): ", True, False, SOLAR),
     ("Thả trên mặt sàn phẳng, nhẵn, khô ráo và nhớ lót vòng đệm trơn giữa ống chỉ với bút chì.", False, False, SLATE_DARK)],
], size=13.8, line_spacing=1.26, space_after=9)
set_notes(s18, "Slide 18 - Chốt câu trả lời a) và b) của hoạt động Ống chỉ biết lăn. Nhấn mạnh vai trò vòng đệm giúp giảm ma sát.")


# ==============================================================================
# SLIDE 19: MỞ RỘNG & TỔNG KẾT PHẦN I — 6 QUÁ TRÌNH CHUYỂN HOÁ ĐIỂN HÌNH
# ==============================================================================
s19 = prs.slides.add_slide(BLANK)
add_chrome(s19, "TỔNG KẾT PHẦN I  •  MỞ RỘNG THỰC TIỄN", "Các quá trình chuyển hoá năng lượng tiêu biểu quanh ta", 19, badge_bg=DEEP)

cases6 = [
    ("1. QUANG HỢP Ở CÂY XANH", C_DONG, C_DONG_SOFT,
     "Quang năng (Ánh sáng Mặt Trời)\n→ Hoá năng (Chất hữu cơ trong cây)",
     "Cây xanh hấp thụ ánh sáng Mặt Trời để tổng hợp tinh bột, tạo nguồn thức ăn nuôi sống sinh vật."),
    ("2. NHÀ MÁY THUỶ ĐIỆN", C_THE, C_THE_SOFT,
     "Thế năng nước trên cao → Động năng\n→ Điện năng (Máy phát điện)",
     "Nước từ hồ chứa trên cao đổ xuống làm quay tua-bin phát ra dòng điện cung cấp cho cả đất nước."),
    ("3. TẤM PIN MẶT TRỜI", C_QUANG, C_QUANG_SOFT,
     "Quang năng (Ánh sáng Mặt Trời)\n→ Điện năng",
     "Biến đổi trực tiếp ánh sáng Mặt Trời thành điện năng sạch dùng cho đèn đường, hộ gia đình, vệ tinh."),
    ("4. ĐỘNG CƠ Ô TÔ, XE MÁY", C_NHIET, C_NHIET_SOFT,
     "Hoá năng (Xăng, dầu)\n→ Động năng + Nhiệt năng + Âm",
     "Đốt cháy nhiên liệu làm pít-tông chuyển động quay bánh xe và toả nhiệt làm nóng động cơ."),
    ("5. CƠ THỂ NGƯỜI VẬN ĐỘNG", C_HOA, C_HOA_SOFT,
     "Hoá năng (Thức ăn)\n→ Động năng + Nhiệt năng",
     "Thức ăn giúp ta chạy nhảy, học tập (động năng) và duy trì thân nhiệt ổn định 37 °C (nhiệt năng)."),
    ("6. PHANH XE KHI DỪNG LẠI", C_AM, C_AM_SOFT,
     "Động năng (Xe đang chạy)\n→ Nhiệt năng (Má phanh nóng lên)",
     "Khi bóp phanh, lực ma sát lớn làm xe chậm dần và chuyển động năng thành nhiệt năng tại má phanh."),
]
for idx, (ct, col, soft, cflow, cdesc) in enumerate(cases6):
    r, c = divmod(idx, 3)
    cx = 0.55 + c * 4.14
    cy = 1.26 + r * 2.82
    add_rect(s19, cx, cy, 3.94, 2.62, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.07)
    add_rect(s19, cx + 0.14, cy + 0.12, 3.66, 0.40, fill=col, rounded=True, radius=0.20)
    add_text(s19, cx + 0.18, cy + 0.16, 3.58, 0.32, ct, size=12.4, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(s19, cx + 0.14, cy + 0.62, 3.66, 0.72, fill=soft, rounded=True, radius=0.10)
    add_text(s19, cx + 0.18, cy + 0.66, 3.58, 0.64, cflow, size=12.0, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s19, cx + 0.18, cy + 1.44, 3.58, 1.08, cdesc, size=12.2, color=SLATE_DARK, line_spacing=1.22)
set_notes(s19, "Slide 19 - Mở rộng và hệ thống hoá Phần I bằng 6 ví dụ đời sống – khoa học quen thuộc, giúp HS thấy sự chuyển hoá năng lượng diễn ra khắp nơi.")


# ==============================================================================
# SLIDE 20: SECTION DIVIDER — PHẦN II: ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG
# ==============================================================================
s20 = prs.slides.add_slide(BLANK)
add_divider(
    s20,
    "PHẦN II  •  SGK TRANG 169 – 170",
    "ĐỊNH LUẬT BẢO TOÀN\nNĂNG LƯỢNG",
    "Tiến hành thí nghiệm hai con lắc, phân tích em bé chơi xích đu, thực hành thả bóng tennis\nvà khẳng định quy luật bất biến của tự nhiên.",
    ["1. Thí nghiệm 2 con lắc", "2. Định luật bảo toàn", "3. Em bé chơi xích đu", "4. Thí nghiệm bóng nảy"],
    badge_bg=SOLAR,
    page_num=20
)
set_notes(s20, "Slide 20 - Trang chuyển mục sang Phần II: Định luật bảo toàn năng lượng (SGK tr. 169 - 170).")


# ==============================================================================
# SLIDE 21: THÍ NGHIỆM HAI CON LẮC — CHUẨN BỊ & TIẾN HÀNH (HÌNH 48.5, TR. 169)
# ==============================================================================
s21 = prs.slides.add_slide(BLANK)
add_chrome(s21, "PHẦN II  •  THÍ NGHIỆM HÌNH 48.5 (TR. 169)", "Thí nghiệm về sự bảo toàn năng lượng: Dụng cụ & Cách tiến hành", 21, badge_bg=DEEP)

# Left: Hinh 48.5
add_rect(s21, 0.55, 1.26, 4.95, 5.54, fill=WHITE, border=DEEP, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s21, IMG_48_5, 0.78, 1.44, 4.50, 4.45)
add_badge(s21, 0.96, 6.12, 4.12, 0.36, "Hình 48.5. Thí nghiệm về sự bảo toàn năng lượng", bg=DEEP, fg=WHITE, size=10.5)

# Right: Preparation & Steps
add_rect(s21, 5.75, 1.26, 7.03, 1.88, fill=C_THE_SOFT, border=C_THE, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s21, 5.96, 1.42, 2.35, 0.34, "1. CHUẨN BỊ DỤNG CỤ", bg=C_THE, fg=WHITE, size=11)
add_rich_paragraphs(s21, 5.96, 1.84, 6.60, 1.18, [
    [("• Hai con lắc: ", True, False, DEEP), ("Gồm 2 quả cầu giống hệt nhau, treo bằng 2 sợi dây nhẹ dài bằng nhau, đặt sát chạm nhẹ nhau ở vị trí cân bằng.", False, False, SLATE_DARK)],
    [("• Giá treo cố định, thước mét, tấm bìa ", True, False, DEEP), ("đánh dấu sẵn hai điểm A và B có cùng độ cao so với mặt bàn.", False, False, SLATE_DARK)],
], size=13.8, line_spacing=1.24, space_after=6)

add_rect(s21, 5.75, 3.34, 7.03, 2.16, fill=WHITE, border=TEAL, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s21, 5.96, 3.50, 2.35, 0.34, "2. TIẾN HÀNH THÍ NGHIỆM", bg=TEAL, fg=WHITE, size=11)
add_rich_paragraphs(s21, 5.96, 3.92, 6.60, 1.46, [
    [("Bước 1: ", True, False, TEAL), ("Kéo quả cầu (2) lệch sang vị trí điểm B (nằm trong mặt phẳng của tấm bìa) rồi buông nhẹ tay không đẩy.", False, False, SLATE_DARK)],
    [("Bước 2: ", True, False, TEAL), ("Quan sát quả cầu (2) chuyển động về vị trí ban đầu, va chạm trực diện vào quả cầu (1) làm quả cầu (1) văng lên phía điểm A.", False, False, SLATE_DARK)],
], size=13.8, line_spacing=1.26, space_after=8)

add_rect(s21, 5.75, 5.70, 7.03, 1.10, fill=GOLD_SOFT, border=GOLD, border_pt=1.5, rounded=True, radius=0.08)
add_rich_paragraphs(s21, 5.96, 5.82, 6.60, 0.88, [
    [("Câu hỏi quan sát (SGK tr. 169): ", True, False, SOLAR),
     ("Quả cầu (1) có lên đến điểm A, cùng độ cao với điểm B không? Thí nghiệm trên chứng tỏ điều gì?", True, True, DEEP)]
], size=14.4, line_spacing=1.24)
set_notes(s21, "Slide 21 - Mô tả rõ cách bố trí thí nghiệm 2 con lắc Hình 48.5. Nếu có bộ thí nghiệm thật hoặc mô phỏng, biểu diễn ngay trước lớp.")


# ==============================================================================
# SLIDE 22: PHÂN TÍCH DIỄN BIẾN THÍ NGHIỆM HAI CON LẮC
# ==============================================================================
s22 = prs.slides.add_slide(BLANK)
add_chrome(s22, "PHẦN II  •  PHÂN TÍCH THÍ NGHIỆM HÌNH 48.5", "Diễn biến chuyển hoá & Truyền năng lượng giữa hai quả cầu", 22, badge_bg=C_THE)

pend_steps = [
    ("BƯỚC 1: TẠI ĐIỂM B", C_THE, C_THE_SOFT,
     "Quả cầu (2) ở độ cao B",
     "Khi kéo lên đến B, quả cầu (2) dự trữ một lượng THẾ NĂNG hấp dẫn."),
    ("BƯỚC 2: RƠI VỀ ĐÁY", C_DONG, C_DONG_SOFT,
     "Thế năng → Động năng",
     "Quả cầu (2) chuyển động nhanh dần về vị trí thấp nhất: Thế năng chuyển hoá thành ĐỘNG NĂNG."),
    ("BƯỚC 3: VA CHẠM", SOLAR, SOLAR_SOFT,
     "Truyền năng lượng (2) → (1)",
     "Quả cầu (2) va chạm rồi dừng lại, TRUYỀN năng lượng của nó sang cho quả cầu (1)!"),
    ("BƯỚC 4: LÊN ĐIỂM A", C_HOA, C_HOA_SOFT,
     "Động năng → Thế năng",
     "Quả cầu (1) nhận động năng, văng lên đến vị trí A gần bằng độ cao B: Động năng → THẾ NĂNG."),
]
for i, (st, col, soft, shd, sdesc) in enumerate(pend_steps):
    px = 0.55 + i * 3.12
    add_rect(s22, px, 1.30, 2.86, 3.38, fill=soft, border=col, border_pt=1.6, rounded=True, radius=0.08)
    add_rect(s22, px + 0.14, 1.44, 2.58, 0.44, fill=col, rounded=True, radius=0.20)
    add_text(s22, px + 0.18, 1.50, 2.50, 0.32, st, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s22, px + 0.16, 2.02, 2.54, 0.52, shd, size=14.2, bold=True, color=DEEP, align=PP_ALIGN.CENTER)
    add_text(s22, px + 0.16, 2.66, 2.54, 1.88, sdesc, size=13.4, color=SLATE_DARK, line_spacing=1.28)
    if i < 3:
        add_arrow_right(s22, px + 2.90, 2.85, 0.18, 0.30, fill=GOLD_BRIGHT)

# Bottom Conclusion Card
add_rect(s22, 0.55, 4.92, 12.23, 1.88, fill=DEEP, border=GOLD_BRIGHT, border_pt=1.8, rounded=True, radius=0.08)
add_badge(s22, 0.80, 5.10, 3.70, 0.34, "TRẢ LỜI THẢO LUẬN (SGK TR. 169)", bg=GOLD_BRIGHT, fg=DEEP, size=11)
add_rich_paragraphs(s22, 0.80, 5.54, 11.72, 1.12, [
    [("• Kết quả quan sát: ", True, False, TEAL_BRIGHT),
     ("Quả cầu (1) văng lên đến độ cao xấp xỉ đúng bằng điểm A (cùng độ cao với điểm B ban đầu).", False, False, WHITE)],
    [("• Thí nghiệm chứng tỏ: ", True, False, GOLD_BRIGHT),
     ("Năng lượng đã vừa chuyển hoá qua lại giữa Thế năng ↔ Động năng, vừa truyền từ quả cầu (2) sang quả cầu (1) mà tổng năng lượng được bảo toàn!", True, False, WHITE)],
], size=14.5, line_spacing=1.28, space_after=6)
set_notes(s22, "Slide 22 - Tách rõ hai quá trình trong thí nghiệm con lắc: chuyển hoá dạng (Thế <-> Động) và truyền giữa hai vật (quả cầu 2 -> quả cầu 1).")


# ==============================================================================
# SLIDE 23: PHÁT BIỂU ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG (TR. 169)
# ==============================================================================
s23 = prs.slides.add_slide(BLANK)
add_chrome(s23, "KIẾN THỨC TRỌNG TÂM  •  SGK TRANG 169", "Định luật bảo toàn năng lượng — Quy luật cơ bản của tự nhiên", 23, badge_bg=DEEP)

# Hero Law Box
add_rect(s23, 0.55, 1.28, 12.23, 2.55, fill=DEEP, border=GOLD_BRIGHT, border_pt=2.8, rounded=True, radius=0.07)
add_badge(s23, 4.10, 1.48, 5.13, 0.42, "ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG", bg=GOLD_BRIGHT, fg=DEEP, size=13)
add_text(s23, 1.00, 2.08, 11.33, 1.55,
         "“Năng lượng không tự sinh ra hoặc tự mất đi\nmà chỉ chuyển hoá từ dạng này sang dạng khác\nhoặc truyền từ vật này sang vật khác.”",
         size=24.5, bold=True, italic=True, color=WHITE, align=PP_ALIGN.CENTER, line_spacing=1.30)

# Two Analytical Pillar Cards Below
pillars = [
    ("VẾ 1: TÍNH BẢO TOÀN TUYỆT ĐỐI", C_NHIET, C_NHIET_SOFT,
     "Không tự sinh ra  •  Không tự mất đi",
     "• Mọi thiết bị hoạt động đều cần được cung cấp một nguồn năng lượng đầu vào (không thể có “động cơ vĩnh cửu” tự sinh năng lượng).\n"
     "• Khi một vật dừng lại hay tắt sáng, năng lượng của nó KHÔNG biến mất khỏi vũ trụ, mà chỉ đổi sang dạng khác!"),
    ("VẾ 2: HAI CON ĐƯỜNG BIẾN ĐỔI", C_DONG, C_DONG_SOFT,
     "Chuyển hoá dạng  •  Truyền sang vật khác",
     "• Chuyển hoá từ dạng này sang dạng khác: VD điện năng → quang năng + nhiệt năng (bóng đèn); thế năng → động năng (bóng rơi).\n"
     "• Truyền từ vật này sang vật khác: VD quả cầu (2) truyền cho quả cầu (1); bếp lửa truyền nhiệt cho nồi nước; mẹ đẩy xích đu."),
]
for i, (pt, col, soft, psub, pbody) in enumerate(pillars):
    px = 0.55 + i * 6.28
    add_rect(s23, px, 4.08, 5.95, 2.74, fill=soft, border=col, border_pt=1.6, rounded=True, radius=0.07)
    add_rect(s23, px + 0.16, 4.22, 5.63, 0.44, fill=col, rounded=True, radius=0.20)
    add_text(s23, px + 0.24, 4.28, 5.47, 0.32, pt, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s23, px + 0.24, 4.76, 5.47, 0.36, psub, size=14.2, bold=True, color=col, align=PP_ALIGN.CENTER)
    add_text(s23, px + 0.24, 5.18, 5.47, 1.54, pbody, size=13.2, color=SLATE_DARK, line_spacing=1.24)
set_notes(s23, "Slide 23 - Cho cả lớp đọc đồng thanh phát biểu Định luật bảo toàn năng lượng, sau đó phân tích kỹ 2 vế để học sinh ghi nhớ bản chất thay vì học vẹt.")


# ==============================================================================
# SLIDE 24: MỤC "EM CÓ BIẾT?" — QUẢ CẦU (1) THỰC TẾ KHÔNG LÊN ĐÚNG A (TR. 169)
# ==============================================================================
s24 = prs.slides.add_slide(BLANK)
add_chrome(s24, "EM CÓ BIẾT?  •  SGK TRANG 169", "Thực tế quả cầu (1) không hoàn toàn lên đúng vị trí A. Tại sao?", 24, badge_bg=GOLD)

# Left: Question + Hinh 48.5 inset
add_rect(s24, 0.55, 1.28, 4.85, 5.52, fill=GOLD_SOFT, border=GOLD, border_pt=1.8, rounded=True, radius=0.06)
add_badge(s24, 0.80, 1.46, 2.35, 0.36, "EM CÓ BIẾT? (TR. 169)", bg=GOLD, fg=WHITE, size=11)
add_text(s24, 0.80, 1.98, 4.35, 1.05,
         "“Thực ra quả cầu (1) không hoàn toàn lên đúng vị trí A. Tại sao?”",
         size=18.5, bold=True, italic=True, color=DEEP, line_spacing=1.30)
add_rect(s24, 0.80, 3.20, 4.35, 3.38, fill=WHITE, border=BORDER_LIGHT, rounded=True, radius=0.06)
add_picture_fit(s24, IMG_48_5, 0.96, 3.32, 4.02, 3.14)

# Right: 3 Reasons + Conservation Confirmation
reasons_a = [
    ("1. Lực cản của không khí", C_THE, C_THE_SOFT,
     "Khi quả cầu (2) và (1) chuyển động trong không khí, không khí cản trở chuyển động và làm một phần cơ năng chuyển thành nhiệt năng."),
    ("2. Ma sát tại điểm treo dây", C_NHIET, C_NHIET_SOFT,
     "Tại chốt treo của hai sợi dây luôn có lực ma sát nhỏ, chuyển hoá một phần nhỏ năng lượng thành nhiệt năng."),
    ("3. Tiếng va chạm giữa hai quả cầu", C_AM, C_AM_SOFT,
     "Khi hai quả cầu chạm vào nhau phát ra tiếng “cạch” → một phần năng lượng đã chuyển hoá thành năng lượng âm và nhiệt năng tại chỗ tiếp xúc."),
]
for i, (rt, col, soft, rd) in enumerate(reasons_a):
    ry = 1.28 + i * 1.29
    add_rect(s24, 5.65, ry, 7.13, 1.16, fill=soft, border=col, border_pt=1.4, rounded=True, radius=0.08)
    add_text(s24, 5.86, ry + 0.08, 6.72, 0.30, rt, size=13.8, bold=True, color=col)
    add_text(s24, 5.86, ry + 0.40, 6.72, 0.68, rd, size=12.8, color=SLATE_DARK, line_spacing=1.18)

add_rect(s24, 5.65, 5.18, 7.13, 1.62, fill=DEEP, border=TEAL_BRIGHT, border_pt=1.8, rounded=True, radius=0.08)
add_rich_paragraphs(s24, 5.86, 5.30, 6.72, 1.40, [
    [("KẾT LUẬN QUAN TRỌNG:", True, False, GOLD_BRIGHT)],
    [("Thế năng ban đầu (ở B)  =  Thế năng mới (của quả cầu 1)  +  Nhiệt năng  +  Năng lượng âm.", True, False, WHITE)],
    [("→ Tổng năng lượng toàn phần VẪN LUÔN ĐƯỢC BẢO TOÀN!", True, False, TEAL_BRIGHT)],
], size=13.5, line_spacing=1.24, space_after=5)
set_notes(s24, "Slide 24 - Giải đáp triệt để mục 'Em có biết?' tr. 169, kết nối tự nhiên với câu chuyện xích đu và quả bóng nảy ở trang 170.")


# ==============================================================================
# SLIDE 25: VẬN DỤNG HÌNH 48.6 — EM BÉ CHƠI XÍCH ĐU (TR. 170)
# ==============================================================================
s25 = prs.slides.add_slide(BLANK)
add_chrome(s25, "VẬN DỤNG THỰC TIỄN  •  HÌNH 48.6 (TR. 170)", "Tình huống: Em bé chơi xích đu trong sân", 25, badge_bg=C_DONG)

# Left: Hinh 48.6
add_rect(s25, 0.55, 1.26, 6.10, 5.54, fill=WHITE, border=C_DONG, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s25, IMG_48_6, 0.78, 1.48, 5.64, 4.40)
add_badge(s25, 1.20, 6.14, 4.80, 0.36, "Hình 48.6. Ví dụ về chuyển hoá và bảo toàn năng lượng", bg=DEEP, fg=WHITE, size=10.8)

# Right: Problem Statement + Observation Prompts
add_rect(s25, 6.90, 1.26, 5.88, 2.02, fill=GOLD_SOFT, border=GOLD, border_pt=1.6, rounded=True, radius=0.08)
add_badge(s25, 7.12, 1.44, 2.65, 0.34, "CÂU HỎI SGK TRANG 170", bg=GOLD, fg=WHITE, size=11)
add_text(s25, 7.12, 1.88, 5.44, 1.26,
         "“Một em bé đang chơi xích đu trong sân. Muốn cho xích đu luôn lên tới độ cao ban đầu, thỉnh thoảng người mẹ phải đẩy vào xích đu (Hình 48.6). Tại sao cần làm như thế?”",
         size=15.5, bold=True, italic=True, color=DEEP, line_spacing=1.28)

add_rect(s25, 6.90, 3.52, 5.88, 3.28, fill=WHITE, border=C_THE, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s25, 7.12, 3.70, 3.10, 0.34, "GỢI Ý THẢO LUẬN NHÓM ĐÔI", bg=C_THE, fg=WHITE, size=11)
add_rich_paragraphs(s25, 7.12, 4.16, 5.44, 2.48, [
    [("1. ", True, False, C_THE), ("Khi xích đu đung đưa qua lại, hai dạng năng lượng nào đang chuyển hoá liên tục cho nhau?", False, False, SLATE_DARK)],
    [("2. ", True, False, C_NHIET), ("Nếu người mẹ ngừng đẩy hoàn toàn, xích đu sẽ lên cao mãi hay lên thấp dần rồi dừng lại? Vì sao?", False, False, SLATE_DARK)],
    [("3. ", True, False, C_DONG), ("Mỗi lần người mẹ đẩy vào xích đu đã thực hiện vai trò gì về mặt năng lượng?", False, False, SLATE_DARK)],
], size=14.0, line_spacing=1.28, space_after=10)
set_notes(s25, "Slide 25 - Đưa tình huống Hình 48.6 và 3 câu hỏi dẫn dắt để học sinh tự xây dựng lập luận giải thích trước khi xem đáp án ở Slide 26.")


# ==============================================================================
# SLIDE 26: GIẢI THÍCH CHI TIẾT HIỆN TƯỢNG EM BÉ CHƠI XÍCH ĐU
# ==============================================================================
s26 = prs.slides.add_slide(BLANK)
add_chrome(s26, "GIẢI THÍCH KHOA HỌC  •  HÌNH 48.6 (TR. 170)", "Lời giải chi tiết: Vai trò truyền năng lượng của người mẹ", 26, badge_bg=C_DONG)

swing_cards = [
    ("BƯỚC 1: CHUYỂN HOÁ QUA LẠI", C_THE, C_THE_SOFT,
     "Thế năng  ↔  Động năng",
     "Khi em bé đu từ điểm cao nhất xuống vị trí thấp nhất, thế năng chuyển hoá thành động năng; khi đu lên phía đối diện, động năng lại chuyển hoá thành thế năng."),
    ("BƯỚC 2: HAO HỤT CƠ NĂNG", C_NHIET, C_NHIET_SOFT,
     "Một phần cơ năng  →  Nhiệt năng",
     "Do lực cản của không khí và lực ma sát tại trục treo xích đu, một phần cơ năng bị chuyển hoá thành nhiệt năng toả ra môi trường → xích đu lên thấp dần nếu không được đẩy."),
    ("BƯỚC 3: BÙ ĐẮP NĂNG LƯỢNG", C_DONG, C_DONG_SOFT,
     "Người mẹ  →  Truyền năng lượng",
     "Thỉnh thoảng người mẹ đẩy nhẹ vào xích đu để TRUYỀN THÊM NĂNG LƯỢNG cho hệ, bù đúng phần năng lượng đã chuyển hoá thành nhiệt năng → xích đu luôn đạt lại độ cao ban đầu!"),
]
for i, (st, col, soft, seq, sdesc) in enumerate(swing_cards):
    sx = 0.55 + i * 4.16
    add_rect(s26, sx, 1.28, 3.92, 4.30, fill=WHITE, border=col, border_pt=1.7, rounded=True, radius=0.07)
    add_rect(s26, sx + 0.14, 1.44, 3.64, 0.46, fill=col, rounded=True, radius=0.18)
    add_text(s26, sx + 0.18, 1.50, 3.56, 0.34, st, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_rect(s26, sx + 0.14, 2.04, 3.64, 0.58, fill=soft, border=col, border_pt=1.2, rounded=True, radius=0.10)
    add_text(s26, sx + 0.18, 2.12, 3.56, 0.42, seq, size=13.5, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s26, sx + 0.18, 2.78, 3.56, 2.66, sdesc, size=13.8, color=SLATE_DARK, line_spacing=1.30)
    if i < 2:
        add_arrow_right(s26, sx + 3.96, 3.30, 0.16, 0.30, fill=GOLD_BRIGHT)

# Bottom concise exam answer box
add_rect(s26, 0.55, 5.76, 12.23, 1.08, fill=DEEP, border=GOLD_BRIGHT, border_pt=1.6, rounded=True, radius=0.08)
add_rich_paragraphs(s26, 0.78, 5.86, 11.78, 0.88, [
    [("Câu trả lời chuẩn ghi vở: ", True, False, GOLD_BRIGHT),
     ("Trong quá trình đung đưa, một phần năng lượng của xích đu bị chuyển hoá thành nhiệt năng (do lực cản không khí và ma sát ở trục treo). Người mẹ phải thỉnh thoảng đẩy để truyền thêm năng lượng, bù lại phần năng lượng hao hụt đó giúp xích đu luôn lên tới độ cao ban đầu.", False, False, WHITE)]
], size=13.6, line_spacing=1.24)
set_notes(s26, "Slide 26 - Chốt 3 ý lập luận mạch lạc và cung cấp câu trả lời mẫu ngắn gọn, chính xác để học sinh ghi vở.")


# ==============================================================================
# SLIDE 27: THỰC HÀNH THÍ NGHIỆM "QUẢ BÓNG NẢY" (HÌNH 48.7, TR. 170)
# ==============================================================================
s27 = prs.slides.add_slide(BLANK)
add_chrome(s27, "THỰC HÀNH NHÓM  •  HÌNH 48.7 (TR. 170)", "Thí nghiệm “Quả bóng nảy” — Dụng cụ, Quy trình & Bảng đo", 27, badge_bg=TEAL)

# Left: Hinh 48.7
add_rect(s27, 0.55, 1.26, 4.45, 5.54, fill=WHITE, border=TEAL, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s27, IMG_48_7, 0.78, 1.42, 4.00, 4.55)
add_badge(s27, 0.96, 6.14, 3.62, 0.36, "Hình 48.7. Thí nghiệm về quả bóng nảy", bg=DEEP, fg=WHITE, size=10.8)

# Right Top: Preparation & Steps
add_rect(s27, 5.25, 1.26, 7.53, 2.66, fill=C_THE_SOFT, border=C_THE, border_pt=1.4, rounded=True, radius=0.08)
add_badge(s27, 5.46, 1.38, 3.15, 0.32, "CHUẨN BỊ & TIẾN HÀNH (SGK TR. 170)", bg=C_THE, fg=WHITE, size=10.6)
add_rich_paragraphs(s27, 5.46, 1.76, 7.12, 2.08, [
    [("• Chuẩn bị: ", True, False, DEEP), ("1 quả bóng tennis (hoặc bóng cao su), thước cuộn, 1 sợi dây dài hơn 1 m.", False, False, SLATE_DARK)],
    [("• Bước 1: ", True, False, TEAL), ("Đo độ cao 1 m so với sàn nhà và căng ngang sợi dây ở độ cao 1 m làm mốc chuẩn.", False, False, SLATE_DARK)],
    [("• Bước 2: ", True, False, TEAL), ("Giữ đáy bóng ngang mốc 1 m rồi thả rơi tự do (không ném xuống).", False, False, SLATE_DARK)],
    [("• Bước 3: ", True, False, TEAL), ("Quan sát ngang tầm mắt, đo độ cao bóng đạt được sau lần nảy đầu tiên (lặp lại 3 lần).", False, False, SLATE_DARK)],
], size=12.6, line_spacing=1.18, space_after=4)

# Right Bottom: Sample Group Recording Table (using clean shapes, consistent visual style)
add_rect(s27, 5.25, 4.08, 7.53, 2.72, fill=WHITE, border=TEAL, border_pt=1.5, rounded=True, radius=0.08)
add_badge(s27, 5.46, 4.20, 3.60, 0.32, "BẢNG MẪU GHI CHÉP KẾT QUẢ NHÓM", bg=TEAL, fg=WHITE, size=10.6)

# Clean visual grid for 4 columns x 4 rows
cols_x = [5.46, 7.06, 8.96, 10.96]
cols_w = [1.56, 1.86, 1.96, 1.62]
headers_t = ["Lần đo", "Độ cao thả (m)", "Độ cao nảy 1 (m)", "So sánh với 1 m"]
for c_i, htxt in enumerate(headers_t):
    add_rect(s27, cols_x[c_i], 4.62, cols_w[c_i], 0.44, fill=DEEP, rounded=False)
    add_text(s27, cols_x[c_i], 4.68, cols_w[c_i], 0.32, htxt, size=11.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

sample_rows = [
    ("Lần 1", "1,00 m", "≈ 0,58 m", "Thấp hơn 1 m"),
    ("Lần 2", "1,00 m", "≈ 0,60 m", "Thấp hơn 1 m"),
    ("Lần 3", "1,00 m", "≈ 0,59 m", "Thấp hơn 1 m"),
]
for r_i, rvals in enumerate(sample_rows):
    ry = 5.10 + r_i * 0.50
    rbg = C_DONG_SOFT if r_i % 2 == 0 else LIGHT_BG
    for c_i, val in enumerate(rvals):
        add_rect(s27, cols_x[c_i], ry, cols_w[c_i], 0.46, fill=rbg, border=BORDER_LIGHT, border_pt=0.8)
        add_text(s27, cols_x[c_i], ry + 0.08, cols_w[c_i], 0.30, val, size=12.4,
                 bold=(c_i in (0, 3)), color=C_NHIET if c_i == 3 else SLATE_DARK, align=PP_ALIGN.CENTER)
set_notes(s27, "Slide 27 - Hướng dẫn quy trình thí nghiệm thả bóng tennis từ mốc 1 m và bảng số liệu tham khảo (thực tế bóng tennis đạt khoảng 0,55 - 0,62 m).")


# ==============================================================================
# SLIDE 28: THẢO LUẬN THÍ NGHIỆM QUẢ BÓNG NẢY (2 CÂU HỎI TR. 170)
# ==============================================================================
s28 = prs.slides.add_slide(BLANK)
add_chrome(s28, "THẢO LUẬN THÍ NGHIỆM  •  SGK TRANG 170", "Giải đáp 2 câu hỏi thảo luận từ thí nghiệm Quả bóng nảy", 28, badge_bg=SOLAR)

# Card 1: Thảo luận 1
add_rect(s28, 0.55, 1.28, 12.23, 2.58, fill=WHITE, border=C_NHIET, border_pt=1.8, rounded=True, radius=0.07)
add_rect(s28, 0.72, 1.44, 11.89, 0.52, fill=C_NHIET, rounded=True, radius=0.18)
add_text(s28, 0.88, 1.50, 11.58, 0.40, "THẢO LUẬN 1: Nêu nhận xét về kết quả đo được. Giải thích tại sao?", size=15.5, bold=True, color=WHITE)

add_rich_paragraphs(s28, 0.84, 2.10, 11.64, 1.62, [
    [("• Nhận xét kết quả đo: ", True, False, DEEP),
     ("Độ cao quả bóng đạt được sau lần nảy đầu tiên LUÔN THẤP HƠN độ cao ban đầu (1 m) — thường chỉ đạt khoảng 0,55 m – 0,65 m.", True, False, C_NHIET)],
    [("• Giải thích khoa học: ", True, False, DEEP),
     ("Trong khi rơi xuống và đặc biệt lúc va chạm biến dạng vào sàn nhà, không phải toàn bộ động năng biến trở lại thành thế năng. Một phần năng lượng đã chuyển hoá thành ", False, False, SLATE_DARK),
     ("nhiệt năng", True, False, C_NHIET), (" (làm bóng và sàn hơi ấm lên) và ", False, False, SLATE_DARK),
     ("năng lượng âm", True, False, C_AM), (" (tiếng bóng đập xuống sàn).", False, False, SLATE_DARK)],
], size=14.6, line_spacing=1.28, space_after=8)

# Card 2: Thảo luận 2
add_rect(s28, 0.55, 4.10, 12.23, 2.70, fill=C_DONG_SOFT, border=C_DONG, border_pt=1.8, rounded=True, radius=0.07)
add_rect(s28, 0.72, 4.26, 11.89, 0.52, fill=C_DONG, rounded=True, radius=0.18)
add_text(s28, 0.88, 4.32, 11.58, 0.40, "THẢO LUẬN 2: Có phải trong trường hợp này Định luật bảo toàn năng lượng không còn đúng?", size=15.5, bold=True, color=WHITE)

add_rich_paragraphs(s28, 0.84, 4.94, 11.64, 1.72, [
    [("→ KHẲNG ĐỊNH: KHÔNG PHẢI! Định luật bảo toàn năng lượng VẪN HOÀN TOÀN ĐÚNG!", True, False, C_DONG)],
    [("• Cơ năng (thế năng mới) của quả bóng tuy giảm đi so với lúc thả, nhưng phần giảm đi đó KHÔNG tự biến mất mà đã chuyển hoá sang ", False, False, SLATE_DARK),
     ("nhiệt năng", True, False, C_NHIET), (" và ", False, False, SLATE_DARK),
     ("năng lượng âm", True, False, C_AM), (" toả ra môi trường.", False, False, SLATE_DARK)],
    [("• Nếu cộng tất cả các dạng năng lượng lại:  ", False, False, SLATE_DARK),
     ("Thế năng ban đầu (1 m)  =  Thế năng mới  +  Nhiệt năng  +  Năng lượng âm.", True, False, DEEP)],
], size=14.6, line_spacing=1.28, space_after=7)
set_notes(s28, "Slide 28 - Nhấn mạnh sai lầm phổ biến của học sinh (tưởng bóng nảy thấp hơn là năng lượng bị mất đi). Khẳng định tổng năng lượng luôn bảo toàn.")


# ==============================================================================
# SLIDE 29: MINH HOẠ TRỰC QUAN "NGÂN SÁCH BẢO TOÀN NĂNG LƯỢNG"
# ==============================================================================
s29 = prs.slides.add_slide(BLANK)
add_chrome(s29, "TRỰC QUAN HOÁ  •  BẢO TOÀN NĂNG LƯỢNG", "Biểu đồ “Ngân sách năng lượng” của quả bóng tennis khi nảy", 29, badge_bg=DEEP)

# Top crisp TikZ stacked bar chart
add_rect(s29, 0.55, 1.24, 12.23, 4.62, fill=WHITE, border=DEEP, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s29, IMG_BUDGET, 0.72, 1.32, 11.88, 4.46)

# Bottom key insight
add_rect(s29, 0.55, 6.00, 12.23, 0.86, fill=GOLD_SOFT, border=GOLD, border_pt=1.4, rounded=True, radius=0.10)
add_rich_paragraphs(s29, 0.78, 6.10, 11.78, 0.68, [
    [("Ghi nhớ hình ảnh “Ngân sách 100%”: ", True, False, SOLAR),
     ("Dù qua nhiều lần nảy (thế năng giảm dần 100% → 60% → 36% → ... → 0% khi bóng đứng yên), tổng toàn bộ năng lượng chuyển thành nhiệt + âm luôn đúng bằng 100% năng lượng ban đầu!", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.22)
set_notes(s29, "Slide 29 - Sử dụng biểu đồ cột 100% giúp học sinh lớp 6 hình dung trực quan khái niệm 'bảo toàn năng lượng toàn phần'.")


# ==============================================================================
# SLIDE 30: PHIẾU HỌC TẬP ĐIỀN TỪ (1) → (10) (SGK TR. 170)
# ==============================================================================
s30 = prs.slides.add_slide(BLANK)
add_chrome(s30, "LUYỆN TẬP  •  PHIẾU HỌC TẬP (TR. 170)", "Hoàn thành các câu sau bằng từ/cụm từ trong khung (1) → (10)", 30, badge_bg=SOLAR)

# Top 7 Word Bank Chips
add_rect(s30, 0.55, 1.22, 12.23, 0.72, fill=GOLD_SOFT, border=GOLD, border_pt=1.4, rounded=True, radius=0.14)
w10_list = ["động năng", "thế năng", "nhiệt năng", "chuyển hoá", "bảo toàn", "tự mất đi", "năng lượng âm"]
for i, wt in enumerate(w10_list):
    add_badge(s30, 0.72 + i * 1.71, 1.38, 1.58, 0.40, wt, bg=SOLAR, fg=WHITE, size=10.8)

# Main Blank Worksheet Card
add_rect(s30, 0.55, 2.08, 12.23, 4.74, fill=WHITE, border=BORDER_LIGHT, border_pt=1.4, rounded=True, radius=0.06)
add_rich_paragraphs(s30, 0.82, 2.24, 11.70, 4.44, [
    [("Ví dụ mẫu (SGK):  ", True, False, TEAL), ("(1) – thế năng.", True, True, C_THE)],
    [("a) ", True, False, DEEP),
     ("Khi quả bóng được giữ yên ở trên cao, nó đang có  ____(1)____ . Khi quả bóng được thả rơi,  ____(2)____  của nó được chuyển hoá thành  ____(3)____ .", False, False, SLATE_DARK)],
    [("b) ", True, False, DEEP),
     ("Quả bóng không thể nảy trở lại độ cao ban đầu, nơi nó được thả rơi, bởi vì không phải tất cả  ____(4)____  của nó biến thành  ____(5)____ . Thực tế, luôn có một phần năng lượng của nó được chuyển hoá thành  ____(6)____  và  ____(7)____  trong khi va chạm.", False, False, SLATE_DARK)],
    [("c) ", True, False, DEEP),
     ("Trong quá trình chuyển động của quả bóng, luôn có sự  ____(8)____  từ dạng năng lượng này sang dạng năng lượng khác. Năng lượng toàn phần của quả bóng luôn được  ____(9)____ , không bao giờ  ____(10)____  hoặc được tạo ra thêm.", False, False, SLATE_DARK)],
], size=15.4, line_spacing=1.38, space_after=12)
set_notes(s30, "Slide 30 - Chiếu Phiếu học tập điền từ (1)->(10) SGK tr. 170 cho học sinh làm cá nhân/nhóm trong 3 phút rồi chữa ở Slide 31.")


# ==============================================================================
# SLIDE 31: CHỮA BÀI CHI TIẾT PHIẾU HỌC TẬP (1) → (10) (TR. 170)
# ==============================================================================
s31 = prs.slides.add_slide(BLANK)
add_chrome(s31, "CHỮA BÀI  •  PHIẾU HỌC TẬP (TR. 170)", "Đáp án chi tiết 10 vị trí điền từ (1) → (10)", 31, badge_bg=C_DONG)

# Filled sentences card
add_rect(s31, 0.55, 1.24, 12.23, 4.18, fill=WHITE, border=C_DONG, border_pt=1.5, rounded=True, radius=0.06)
add_rich_paragraphs(s31, 0.80, 1.40, 11.74, 3.88, [
    [("a) ", True, False, DEEP),
     ("Khi quả bóng được giữ yên ở trên cao, nó đang có ", False, False, SLATE_DARK),
     ("(1) thế năng", True, False, C_THE),
     (". Khi quả bóng được thả rơi, ", False, False, SLATE_DARK),
     ("(2) thế năng", True, False, C_THE),
     (" của nó được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(3) động năng", True, False, C_DONG), (".", False, False, SLATE_DARK)],
    [("b) ", True, False, DEEP),
     ("Quả bóng không thể nảy trở lại độ cao ban đầu, nơi nó được thả rơi, bởi vì không phải tất cả ", False, False, SLATE_DARK),
     ("(4) động năng", True, False, C_DONG),
     (" của nó biến thành ", False, False, SLATE_DARK),
     ("(5) thế năng", True, False, C_THE),
     (". Thực tế, luôn có một phần năng lượng của nó được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(6) nhiệt năng", True, False, C_NHIET),
     (" và ", False, False, SLATE_DARK),
     ("(7) năng lượng âm", True, False, C_AM),
     (" trong khi va chạm.", False, False, SLATE_DARK)],
    [("c) ", True, False, DEEP),
     ("Trong quá trình chuyển động của quả bóng, luôn có sự ", False, False, SLATE_DARK),
     ("(8) chuyển hoá", True, False, C_HOA),
     (" từ dạng năng lượng này sang dạng năng lượng khác. Năng lượng toàn phần của quả bóng luôn được ", False, False, SLATE_DARK),
     ("(9) bảo toàn", True, False, C_DONG),
     (", không bao giờ ", False, False, SLATE_DARK),
     ("(10) tự mất đi", True, False, C_NHIET),
     (" hoặc được tạo ra thêm.", False, False, SLATE_DARK)],
], size=15.0, line_spacing=1.34, space_after=11)

# Bottom quick-check answer key chips (2 rows x 5 chips)
add_rect(s31, 0.55, 5.58, 12.23, 1.26, fill=C_THE_SOFT, border=C_THE, border_pt=1.3, rounded=True, radius=0.08)
ans10 = [
    ("(1) thế năng", C_THE), ("(2) thế năng", C_THE), ("(3) động năng", C_DONG),
    ("(4) động năng", C_DONG), ("(5) thế năng", C_THE),
    ("(6) nhiệt năng", C_NHIET), ("(7) năng lượng âm", C_AM), ("(8) chuyển hoá", C_HOA),
    ("(9) bảo toàn", C_DONG), ("(10) tự mất đi", C_NHIET),
]
for idx, (atxt, acol) in enumerate(ans10):
    r, c = divmod(idx, 5)
    add_badge(s31, 0.72 + c * 2.40, 5.72 + r * 0.52, 2.26, 0.40, atxt, bg=acol, fg=WHITE, size=10.8)
set_notes(s31, "Slide 31 - Chốt đáp án (1)->(10). Chú ý mục (6) và (7) học sinh có thể đổi chỗ 'nhiệt năng' và 'năng lượng âm' đều đúng.")


# ==============================================================================
# SLIDE 32: VẬN DỤNG MỞ RỘNG "EM CÓ THỂ" (SGK TR. 170)
# ==============================================================================
s32 = prs.slides.add_slide(BLANK)
add_chrome(s32, "EM CÓ THỂ  •  VẬN DỤNG ĐỜI SỐNG (TR. 170)", "Vận dụng chuyển hoá & bảo toàn năng lượng giải thích 4 hiện tượng", 32, badge_bg=SOLAR)

apps4 = [
    ("HIỆN TƯỢNG 1: ĐẠP XE XUỐNG DỐC", C_DONG, C_DONG_SOFT,
     "Vì sao đi xe đạp từ đỉnh dốc xuống không cần đạp mà xe vẫn chạy ngày càng nhanh?",
     "→ Ở đỉnh dốc, xe và người có thế năng hấp dẫn lớn. Khi xuống dốc, thế năng chuyển hoá thành động năng làm xe tăng tốc nhanh!"),
    ("HIỆN TƯỢNG 2: ĐẬP THUỶ ĐIỆN XÂY THẬT CAO", C_THE, C_THE_SOFT,
     "Vì sao các nhà máy thuỷ điện (như Hoà Bình, Sơn La) luôn xây đập tích nước ở vị trí rất cao?",
     "→ Để nước trong hồ chứa có thế năng hấp dẫn càng lớn → khi xả xuống làm quay tua-bin sẽ chuyển hoá thành lượng điện năng càng nhiều!"),
    ("HIỆN TƯỢNG 3: PHANH XE NÓNG RÁT SAU KHI ĐỔ ĐÈO", C_NHIET, C_NHIET_SOFT,
     "Vì sao xe ô tô tải đổ đèo liên tục rà phanh thì má phanh nóng bỏng, thậm chí bốc khói?",
     "→ Toàn bộ động năng lớn của xe bị lực ma sát ở má phanh chuyển hoá thành nhiệt năng cực lớn → cần tưới nước làm mát và về số thấp!"),
    ("HIỆN TƯỢNG 4: NỒI CƠM ĐIỆN & ẤM ĐUN SIÊU TỐC", C_DIEN, C_DIEN_SOFT,
     "Trong nồi cơm điện hay ấm siêu tốc diễn ra quá trình chuyển hoá và truyền năng lượng nào?",
     "→ Điện năng chuyển hoá thành nhiệt năng ở mâm nhiệt; sau đó nhiệt năng truyền từ mâm nhiệt sang lòng nồi, nước và gạo làm chín cơm."),
]
for idx, (at, col, soft, aq, aa) in enumerate(apps4):
    r, c = divmod(idx, 2)
    ax = 0.55 + c * 6.28
    ay = 1.28 + r * 2.84
    add_rect(s32, ax, ay, 5.95, 2.64, fill=WHITE, border=col, border_pt=1.6, rounded=True, radius=0.07)
    add_rect(s32, ax + 0.14, ay + 0.12, 5.67, 0.44, fill=col, rounded=True, radius=0.20)
    add_text(s32, ax + 0.22, ay + 0.18, 5.51, 0.32, at, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(s32, ax + 0.14, ay + 0.66, 5.67, 0.80, fill=soft, rounded=True, radius=0.08)
    add_text(s32, ax + 0.22, ay + 0.72, 5.51, 0.68, aq, size=13.0, bold=True, italic=True, color=DEEP, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
    add_text(s32, ax + 0.22, ay + 1.54, 5.51, 1.00, aa, size=13.0, color=SLATE_DARK, line_spacing=1.22)
set_notes(s32, "Slide 32 - Mở rộng mục 'Em có thể' SGK tr. 170 bằng 4 tình huống thực tiễn gắn liền với an toàn giao thông và năng lượng Việt Nam.")


# ==============================================================================
# SLIDE 33: SECTION DIVIDER — LUYỆN TẬP TRẮC NGHIỆM (5 SLIDE)
# ==============================================================================
s33 = prs.slides.add_slide(BLANK)
add_divider(
    s33,
    "PHẦN III  •  LUYỆN TẬP TRẮC NGHIỆM NHIỀU LỰA CHỌN",
    "THỬ TÀI CHINH PHỤC\n5 CÂU HỎI NĂNG LƯỢNG",
    "5 câu hỏi trắc nghiệm khách quan (4 phương án A, B, C, D) phủ đủ 3 mức độ:\nNhận biết – Thông hiểu – Vận dụng. Bấm chuột trên mỗi slide để hiện đáp án & lời giải!",
    ["Câu 1: Định luật", "Câu 2: Xoa tay", "Câu 3: Đèn pin", "Câu 4: Máy sấy", "Câu 5: Bóng nảy"],
    badge_bg=GOLD,
    page_num=33
)
set_notes(s33, "Slide 33 - Bắt đầu phần Trắc nghiệm củng cố gồm đúng 5 slide (Slide 34 đến Slide 38). Ở chế độ trình chiếu F5, bấm chuột 1 lần trên mỗi slide câu hỏi để hiện đáp án đúng và giải thích.")


# ==============================================================================
# SLIDES 34 – 38: ĐÚNG 5 SLIDE TRẮC NGHIỆM NHIỀU LỰA CHỌN (CÓ HIỆU ỨNG BẤM CHUỘT)
# ==============================================================================
quiz_5 = [
    (34, "CÂU HỎI 1 / 5", "MỨC ĐỘ: NHẬN BIẾT",
     "Phát biểu nào sau đây đúng với nội dung của Định luật bảo toàn năng lượng?",
     [("A", "Năng lượng có thể tự sinh ra nhưng không bao giờ tự mất đi."),
      ("B", "Năng lượng sẽ tự mất đi hoàn toàn khi vật chuyển động dừng lại."),
      ("C", "Năng lượng không tự sinh ra hoặc tự mất đi mà chỉ chuyển hoá từ dạng này sang dạng khác hoặc truyền từ vật này sang vật khác."),
      ("D", "Năng lượng chỉ truyền giữa các vật mà không thể chuyển hoá sang dạng khác.")],
     2,
     "Đáp án C — Theo đúng phát biểu Định luật bảo toàn năng lượng (SGK tr. 169): Năng lượng không tự sinh ra hoặc tự mất đi mà chỉ chuyển hoá dạng hoặc truyền từ vật này sang vật khác."),
    (35, "CÂU HỎI 2 / 5", "MỨC ĐỘ: THÔNG HIỂU",
     "Vào mùa đông, khi ta xoa hai bàn tay vào nhau nhiều lần thấy tay nóng ấm lên. Trong hoạt động này đã có sự chuyển hoá năng lượng chủ yếu nào?",
     [("A", "Động năng chuyển hoá thành nhiệt năng."),
      ("B", "Nhiệt năng chuyển hoá thành quang năng."),
      ("C", "Điện năng chuyển hoá thành động năng."),
      ("D", "Thế năng hấp dẫn chuyển hoá thành hoá năng.")],
     0,
     "Đáp án A — Chuyển động cọ xát của hai bàn tay (động năng) chuyển hoá trực tiếp thành nhiệt năng làm nhiệt độ hai lòng bàn tay tăng lên."),
    (36, "CÂU HỎI 3 / 5", "MỨC ĐỘ: THÔNG HIỂU",
     "Sơ đồ dòng năng lượng nào sau đây mô tả đúng sự chuyển hoá năng lượng khi bật sáng một chiếc đèn pin dùng pin (Hình 48.2)?",
     [("A", "Điện năng → Hoá năng → Quang năng và Nhiệt năng."),
      ("B", "Hoá năng → Điện năng → Quang năng và Nhiệt năng."),
      ("C", "Quang năng → Điện năng → Hoá năng và Nhiệt năng."),
      ("D", "Nhiệt năng → Động năng → Quang năng và Điện năng.")],
     1,
     "Đáp án B — Pin dự trữ hoá năng → tạo ra điện năng chạy trong dây dẫn → bóng đèn chuyển hoá thành quang năng (phát sáng) và nhiệt năng (ấm lên)."),
    (37, "CÂU HỎI 4 / 5", "MỨC ĐỘ: THÔNG HIỂU",
     "Khi một chiếc máy sấy tóc đang hoạt động (Hình 48.3), điện năng từ nguồn điện được chuyển hoá thành ba dạng năng lượng nào sau đây?",
     [("A", "Hoá năng, quang năng và thế năng hấp dẫn."),
      ("B", "Thế năng đàn hồi, hoá năng và điện năng."),
      ("C", "Chỉ chuyển hoá duy nhất thành quang năng và hoá năng."),
      ("D", "Động năng (quạt quay), nhiệt năng (dây nung) và năng lượng âm (tiếng ồn).")],
     3,
     "Đáp án D — Máy sấy tóc biến đổi điện năng thành động năng (quạt quay thổi gió), nhiệt năng (dây nung toả nhiệt) và năng lượng âm (tiếng máy chạy)."),
    (38, "CÂU HỎI 5 / 5", "MỨC ĐỘ: VẬN DỤNG",
     "Thả rơi một quả bóng tennis từ độ cao 1 m xuống sàn nhà, lần nảy đầu tiên bóng chỉ lên cao khoảng 0,6 m. Kết luận nào sau đây là ĐÚNG?",
     [("A", "Định luật bảo toàn năng lượng không còn đúng đối với thí nghiệm này."),
      ("B", "Định luật vẫn đúng vì một phần cơ năng đã chuyển hoá thành nhiệt năng và năng lượng âm."),
      ("C", "Một phần năng lượng của quả bóng đã tự biến mất hoàn toàn vào không gian."),
      ("D", "Quả bóng không có thế năng khi được giữ yên ở độ cao 1 m ban đầu.")],
     1,
     "Đáp án B — Tổng năng lượng toàn phần luôn được bảo toàn: phần thế năng giảm đi chính bằng phần năng lượng đã chuyển hoá thành nhiệt năng và năng lượng âm khi rơi và va chạm."),
]

for pnum, qtag, qlevel, qtext, opts, correct_idx, explain in quiz_5:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"TRẮC NGHIỆM  •  {qtag}  •  {qlevel}", "Luyện tập trắc nghiệm nhiều lựa chọn", pnum, badge_bg=GOLD)

    # Question Banner
    add_rect(sq, 0.55, 1.24, 12.23, 1.48, fill=DEEP, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=GOLD_BRIGHT, fg=DEEP, size=11)
    add_badge(sq, 2.78, 1.38, 2.35, 0.32, qlevel, bg=TEAL, fg=WHITE, size=10.5)
    add_text(sq, 0.80, 1.76, 11.75, 0.88, qtext, size=17.0, bold=True, color=WHITE,
             line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE)

    # 4 Options Grid (2x2) — Base neutral cards
    ow, oh = 5.95, 1.44
    ogx, ogy = 0.33, 0.24
    reveal_ids = []
    for idx, (ltr, otxt) in enumerate(opts):
        r, c = divmod(idx, 2)
        ox = 0.55 + c * (ow + ogx)
        oy = 2.92 + r * (oh + ogy)
        add_rect(sq, ox, oy, ow, oh, fill=WHITE, border=BORDER_LIGHT, border_pt=1.4, rounded=True, radius=0.08)
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=TEAL)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        fsize = 13.6 if len(otxt) > 85 else 15.0
        add_text(sq, ox + 1.02, oy + 0.16, ow - 1.24, oh - 0.30, otxt, size=fsize, bold=False,
                 color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

        # Highlight overlay for correct option (appears on 1 click in Slide Show)
        if idx == correct_idx:
            ov_card = add_rect(sq, ox, oy, ow, oh, fill=C_DONG_SOFT, border=C_DONG, border_pt=2.8, rounded=True, radius=0.08)
            ov_circ = add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=C_DONG)
            ov_ltr  = add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
            ov_txt  = add_text(sq, ox + 1.02, oy + 0.28, ow - 1.24, oh - 0.40, otxt, size=fsize, bold=True,
                               color=DEEP, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
            ov_bdg  = add_badge(sq, ox + ow - 1.68, oy + 0.08, 1.54, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=C_DONG, fg=WHITE, size=9.5)
            reveal_ids.extend([ov_card.shape_id, ov_circ.shape_id, ov_ltr.shape_id, ov_txt.shape_id, ov_bdg.shape_id])

    # Explanation bar (appears together on the same click)
    exp_box = add_rect(sq, 0.55, 6.24, 12.23, 0.68, fill=GOLD_SOFT, border=GOLD, border_pt=1.4, rounded=True, radius=0.14)
    exp_txt = add_rich_paragraphs(sq, 0.78, 6.32, 11.78, 0.52, [
        [("Giải thích nhanh:  ", True, False, SOLAR), (explain, False, False, SLATE_DARK)]
    ], size=12.4, line_spacing=1.16)
    reveal_ids.extend([exp_box.shape_id, exp_txt.shape_id])

    add_click_appear_group(sq, reveal_ids)
    set_notes(sq, f"Slide {pnum} - {qtag} ({qlevel}). Bấm chuột 1 lần để hiển thị đáp án đúng và giải thích. {explain}")


# ==============================================================================
# SLIDE 39: TỔNG KẾT TOÀN BÀI 48 — SƠ ĐỒ TƯ DUY & EM ĐÃ HỌC (TR. 170)
# ==============================================================================
s39 = prs.slides.add_slide(BLANK)
add_chrome(s39, "TỔNG KẾT BÀI HỌC  •  SGK TRANG 170", "Sơ đồ tư duy hệ thống hoá toàn Bài 48: Sự chuyển hoá năng lượng", 39, badge_bg=DEEP)

# Crisp Full-Lesson Mind Map
add_rect(s39, 0.55, 1.22, 12.23, 4.74, fill=WHITE, border=TEAL, border_pt=1.6, rounded=True, radius=0.06)
add_picture_fit(s39, IMG_MINDMAP, 0.72, 1.30, 11.88, 4.58)

# Bottom 3 Golden Takeaways
gold3 = [
    ("1. Chuyển hoá liên tục", C_DONG, "Năng lượng chuyển từ dạng này sang dạng khác, từ vật này sang vật khác."),
    ("2. Luôn được bảo toàn", SOLAR, "Không tự sinh ra, không tự mất đi — tổng năng lượng luôn không đổi."),
    ("3. Vận dụng thực tế", C_THE, "Giải thích chính xác đèn pin, máy sấy, xích đu, con lắc, bóng nảy..."),
]
for i, (gt, gcol, gdesc) in enumerate(gold3):
    gx = 0.55 + i * 4.14
    add_rect(s39, gx, 6.08, 3.94, 0.82, fill=WHITE, border=gcol, border_pt=1.4, rounded=True, radius=0.10)
    add_text(s39, gx + 0.14, 6.13, 3.66, 0.28, gt, size=12.0, bold=True, color=gcol)
    add_text(s39, gx + 0.14, 6.39, 3.66, 0.46, gdesc, size=10.8, color=SLATE_DARK, line_spacing=1.14)
set_notes(s39, "Slide 39 - Hệ thống hoá toàn bộ kiến thức Bài 48 qua sơ đồ tư duy 2 nhánh (Phần I & Phần II) và 3 thông điệp ghi nhớ.")


# ==============================================================================
# SLIDE 40: HƯỚNG DẪN TỰ HỌC Ở NHÀ, DỰ ÁN STEM & KẾT THÚC
# ==============================================================================
s40 = prs.slides.add_slide(BLANK)
set_bg(s40, DEEP)
add_oval(s40, -1.0, 5.1, 3.6, 3.6, fill=DEEP_CARD)
add_oval(s40, 10.6, -1.2, 3.6, 3.6, fill=DEEP_CARD)
add_rect(s40, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s40, 0.72, 0.66, 3.65, 0.38, "HƯỚNG DẪN TỰ HỌC & DỰ ÁN STEM", bg=TEAL, fg=WHITE, size=11.5)
add_text(s40, 0.72, 1.16, 7.0, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws = [
    ("01", "Học thuộc Định luật & Vẽ sơ đồ dòng năng lượng",
     "Học thuộc Định luật bảo toàn năng lượng (SGK tr. 170) và vẽ lại vào vở 3 sơ đồ: quả bóng rổ, đèn pin bật sáng, máy sấy tóc."),
    ("02", "Thực hành dự án STEM mini tại nhà",
     "Tự chế tạo đồ chơi “Ống chỉ biết lăn” (Hình 48.4) hoặc làm thí nghiệm thả bóng tennis từ mốc 1 m, quay clip ngắn nộp nhóm lớp."),
    ("03", "Chuẩn bị bài mới — Bài 49: Năng lượng hao phí",
     "Đọc trước Bài 49: tìm hiểu cách phân biệt năng lượng có ích và năng lượng hao phí, đề xuất biện pháp tiết kiệm năng lượng ở gia đình."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws):
    hy = 1.94 + i * 1.60
    add_rect(s40, 0.72, hy, 7.08, 1.40, fill=DEEP_CARD, border=TEAL_BRIGHT, border_pt=1.3, rounded=True, radius=0.08)
    add_oval(s40, 0.94, hy + 0.36, 0.66, 0.66, fill=GOLD_BRIGHT)
    add_text(s40, 0.94, hy + 0.46, 0.66, 0.46, num, size=18, bold=True, color=DEEP, align=PP_ALIGN.CENTER)
    add_text(s40, 1.78, hy + 0.16, 5.82, 0.36, title_hw, size=15.5, bold=True, color=TEAL_BRIGHT)
    add_text(s40, 1.78, hy + 0.56, 5.82, 0.74, desc_hw, size=13.0, color=WHITE, line_spacing=1.24)

add_rect(s40, 8.15, 1.18, 4.46, 5.56, fill=WHITE, border=GOLD_BRIGHT, border_pt=2.4, rounded=True, radius=0.06)
add_picture_fit(s40, IMG_COVER, 8.35, 1.36, 4.06, 3.35)
add_rect(s40, 9.65, 4.86, 1.46, 0.05, fill=GOLD_BRIGHT)
add_text(s40, 8.35, 5.06, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=DEEP, align=PP_ALIGN.CENTER)
add_text(s40, 8.35, 5.62, 4.06, 0.92,
         "Chúc các em học tốt môn KHTN 6\nvà vận dụng sáng tạo kiến thức năng lượng\nvào cuộc sống hằng ngày!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.28)
add_badge(s40, 11.68, 7.04, 1.10, 0.28, f"40 / {TOTAL_SLIDES}", bg=DEEP_CARD, fg=TEAL_BRIGHT, size=10, bold=True)
set_notes(s40, "Slide 40 - Giao nhiệm vụ về nhà, dặn dò dự án STEM và chuẩn bị Bài 49: Năng lượng hao phí.")

# ==============================================================================
# SAVE & SELF-VERIFICATION
# ==============================================================================
prs.save(OUT_PPTX)
assert len(prs.slides) == 40, f"Expected 40 slides, got {len(prs.slides)}"
print("SUCCESSFULLY GENERATED:", OUT_PPTX)
print("TOTAL SLIDES:", len(prs.slides))
