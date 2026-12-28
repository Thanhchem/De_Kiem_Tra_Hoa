import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image, ImageDraw

ASSETS = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145\scratch\assets_b47"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN6_Bai47_Mot_So_Dang_Nang_Luong.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

# Clean tiny stray text pixels in top-left of b47_the_nang.png and bottom border of b47_hoa_nang.png
tn_path = os.path.join(ASSETS, "b47_the_nang.png")
im_tn = Image.open(tn_path)
draw = ImageDraw.Draw(im_tn)
draw.rectangle((0, 0, 145, 16), fill=(255, 255, 255))
im_tn.save(tn_path)

hn_path = os.path.join(ASSETS, "b47_hoa_nang.png")
im_hn = Image.open(hn_path)
hw_i, hh_i = im_hn.size
im_hn.crop((0, 0, hw_i, hh_i - 14)).save(hn_path)

IMG_COVER    = os.path.join(ASSETS, "diagram_cover_b47.png")
IMG_DIEN_EM  = os.path.join(ASSETS, "diagram_dien_nang_emcothe.png")
IMG_PHAO_HOA = os.path.join(ASSETS, "b47_phao_hoa.png")
IMG_TIA_SET  = os.path.join(ASSETS, "b47_tia_set.png")
IMG_DONG     = os.path.join(ASSETS, "b47_dong_nang.png")
IMG_THE      = os.path.join(ASSETS, "b47_the_nang.png")
IMG_HOA      = os.path.join(ASSETS, "b47_hoa_nang.png")
IMG_DIEN     = os.path.join(ASSETS, "b47_dien_nang.png")
IMG_QUANG    = os.path.join(ASSETS, "b47_quang_nang.png")
IMG_AM       = os.path.join(ASSETS, "b47_am_thanh.png")
IMG_NHIET    = os.path.join(ASSETS, "b47_nhiet_nang.png")
IMG_Q1_A     = os.path.join(ASSETS, "b47_q1_a.png")
IMG_Q1_B     = os.path.join(ASSETS, "b47_q1_b.png")
IMG_Q1_C     = os.path.join(ASSETS, "b47_q1_c.png")

# Palette — Prism Spectrum & Deep Berry (KHTN 6 Bài 47)
BERRY        = RGBColor(74, 4, 78)      # #4A044E (Cover, dividers, primary)
BERRY_CARD   = RGBColor(112, 26, 117)   # #701A75
MAGENTA      = RGBColor(162, 28, 175)   # #A21CAF (SGK signature magenta-purple)
MAGENTA_SOFT = RGBColor(250, 232, 255)  # #FAE8FF

# 7 Energy Signature Colors
C_DONG       = RGBColor(5, 150, 105)    # Emerald
C_DONG_SOFT  = RGBColor(236, 253, 245)
C_THE        = RGBColor(2, 132, 199)    # Sky Blue
C_THE_SOFT   = RGBColor(224, 242, 254)
C_HOA        = RGBColor(124, 58, 237)   # Violet
C_HOA_SOFT   = RGBColor(245, 243, 255)
C_DIEN       = RGBColor(37, 99, 235)    # Electric Blue
C_DIEN_SOFT  = RGBColor(219, 234, 254)
C_QUANG      = RGBColor(217, 119, 6)    # Amber
C_QUANG_SOFT = RGBColor(254, 243, 199)
C_AM         = RGBColor(13, 148, 136)   # Teal
C_AM_SOFT    = RGBColor(204, 251, 241)
C_NHIET      = RGBColor(225, 29, 72)    # Crimson
C_NHIET_SOFT = RGBColor(255, 241, 242)

GOLD_BRIGHT  = RGBColor(245, 158, 11)   # #F59E0B
LIGHT_BG     = RGBColor(253, 250, 254)  # #FDFAFE
WHITE        = RGBColor(255, 255, 255)
SLATE_DARK   = RGBColor(30, 41, 59)
SLATE_MED    = RGBColor(71, 85, 105)
SLATE_MUTED  = RGBColor(100, 116, 139)
BORDER_LIGHT = RGBColor(226, 208, 232)

FONT = "Segoe UI"
TOTAL_SLIDES = 16

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

# ---------------- Helpers ----------------
def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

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

def add_text(slide, x, y, w, h, text, size=15, bold=False, italic=False, color=SLATE_DARK,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.18):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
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

def add_rich_paragraphs(slide, x, y, w, h, items, size=14, color=SLATE_DARK,
                        line_spacing=1.18, space_after=5, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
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

def add_badge(slide, x, y, w, h, text, bg=MAGENTA, fg=WHITE, size=11, bold=True, radius=0.45):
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

def add_chrome(slide, section_label, title, page_num, badge_bg=MAGENTA):
    set_bg(slide, LIGHT_BG)
    # 7-spectrum inspired sleek top bar
    add_rect(slide, 0, 0, 10.2, 0.08, fill=MAGENTA)
    add_rect(slide, 10.2, 0, 3.133, 0.08, fill=GOLD_BRIGHT)
    badge_w = max(2.2, min(4.8, len(section_label) * 0.115 + 0.55))
    add_badge(slide, 0.55, 0.20, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    add_text(slide, 0.55, 0.54, 12.23, 0.48, title, size=23.5, bold=True, color=BERRY)
    add_rect(slide, 0.55, 1.05, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.8, 0.30,
             "KHTN 6 (Kết nối tri thức)  •  Chương IX: Năng lượng  •  Bài 47: Một số dạng năng lượng",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.78, 7.08, 1.00, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=MAGENTA_SOFT, fg=BERRY, size=10, bold=True)

def set_cell_border(cell, color_hex="D8C8DF", sz="6"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", str(int(sz) * 1270))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", color_hex)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)

def style_cell(cell, text, size=13, bold=False, color=SLATE_DARK, bg=WHITE,
               align=PP_ALIGN.LEFT, border_hex="D8C8DF"):
    cell.fill.solid()
    cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.10)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.05)
    cell.margin_bottom = Inches(0.05)
    tf = cell.text_frame
    tf.word_wrap = True
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = 1.15
        r = p.add_run()
        r.text = line
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    set_cell_border(cell, border_hex)


# ==============================================================================
# SLIDE 1: TRANG BÌA (COVER)
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, BERRY)
add_oval(s1, -1.2, 5.1, 3.8, 3.8, fill=BERRY_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=BERRY_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s1, 0.72, 0.88, 3.85, 0.38, "KHOA HỌC TỰ NHIÊN 6  •  CHƯƠNG IX", bg=MAGENTA, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.48, 6.8, 0.44, "CHỦ ĐỀ NĂNG LƯỢNG", size=17, bold=True, color=GOLD_BRIGHT)
add_text(s1, 0.72, 2.02, 7.1, 0.60, "BÀI 47", size=28, bold=True, color=GOLD_BRIGHT)
add_text(s1, 0.72, 2.66, 7.1, 1.95, "MỘT SỐ DẠNG\nNĂNG LƯỢNG", size=42, bold=True, color=WHITE, line_spacing=1.14)
add_rect(s1, 0.72, 4.78, 2.2, 0.06, fill=GOLD_BRIGHT)
add_text(s1, 0.72, 5.05, 6.8, 0.85,
         "Nhận biết năng lượng qua biểu hiện và khám phá 7 dạng năng lượng\nthường gặp trong tự nhiên và đời sống hằng ngày.",
         size=15.5, color=MAGENTA_SOFT, line_spacing=1.30)

add_rect(s1, 0.72, 6.18, 6.2, 0.62, fill=BERRY_CARD, border=GOLD_BRIGHT, border_pt=1.2, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.32, 5.8, 0.36, "Bộ sách: Kết nối tri thức với cuộc sống   |   Trang 165 – 167",
         size=13, bold=True, color=WHITE)

add_rect(s1, 8.02, 0.78, 4.72, 5.92, fill=WHITE, border=GOLD_BRIGHT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER, 8.14, 0.90, 4.48, 5.15)
add_text(s1, 8.15, 6.14, 4.46, 0.42, "7 dạng năng lượng cốt lõi trong Bảng 47.1",
         size=11.8, bold=True, color=BERRY, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 2: MỤC TIÊU & KHỞI ĐỘNG (PHÁO HOA & TIA SÉT — TR. 165)
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU & KHỞI ĐỘNG (TR. 165)", "Chỉ ra các dạng năng lượng trong pháo hoa & sấm sét", 2, badge_bg=C_QUANG)

# Top Goal Strip
add_rect(s2, 0.55, 1.20, 12.23, 0.62, fill=MAGENTA_SOFT, border=MAGENTA, border_pt=1.4, rounded=True, radius=0.14)
add_rich_paragraphs(s2, 0.80, 1.32, 11.75, 0.40, [
    [("MỤC TIÊU BÀI HỌC:  ", True, False, BERRY),
     ("Phân loại được năng lượng theo tiêu chí (nguồn phát ra năng lượng) và nhận diện đúng các dạng năng lượng trong thực tiễn.", False, False, SLATE_DARK)]
], size=14.2)

# Left Card: Fireworks
add_rect(s2, 0.55, 2.00, 5.95, 4.82, fill=WHITE, border=C_HOA, border_pt=1.5, rounded=True, radius=0.05)
add_picture_fit(s2, IMG_PHAO_HOA, 0.75, 2.15, 5.55, 2.75)
add_badge(s2, 2.05, 5.02, 2.95, 0.34, "Hình 1: Bắn pháo hoa đêm giao thừa", bg=C_HOA, fg=WHITE, size=11)
add_rect(s2, 0.75, 5.48, 5.55, 1.16, fill=C_HOA_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s2, 0.90, 5.56, 5.25, 1.00, [
    [("Các dạng năng lượng xuất hiện:", True, False, C_HOA)],
    [("• Hoá năng (thuốc pháo) → Quang năng (ánh sáng rực rỡ), Nhiệt năng (nóng), Năng lượng âm (tiếng nổ), Động năng (pháo bay lên).", False, False, SLATE_DARK)]
], size=12.6, line_spacing=1.22, space_after=2)

# Right Card: Lightning
add_rect(s2, 6.83, 2.00, 5.95, 4.82, fill=WHITE, border=C_DIEN, border_pt=1.5, rounded=True, radius=0.05)
add_picture_fit(s2, IMG_TIA_SET, 7.03, 2.15, 5.55, 2.75)
add_badge(s2, 8.33, 5.02, 2.95, 0.34, "Hình 2: Sấm sét lúc trời mưa dông", bg=C_DIEN, fg=WHITE, size=11)
add_rect(s2, 7.03, 5.48, 5.55, 1.16, fill=C_DIEN_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s2, 7.18, 5.56, 5.25, 1.00, [
    [("Các dạng năng lượng xuất hiện:", True, False, C_DIEN)],
    [("• Điện năng (phóng tia lửa điện) → Quang năng (chớp sáng loá), Nhiệt năng (nhiệt độ cực cao), Năng lượng âm (tiếng sấm rền).", False, False, SLATE_DARK)]
], size=12.6, line_spacing=1.22, space_after=2)


# ==============================================================================
# SLIDE 3: PHẦN I — NHẬN BIẾT NĂNG LƯỢNG & KHÁM PHÁ PHÒNG HỌC (TR. 165)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "PHẦN I • NHẬN BIẾT NĂNG LƯỢNG", "Nhận biết năng lượng qua các biểu hiện quanh ta", 3, badge_bg=MAGENTA)

# Left: 3 textbook examples
add_rect(s3, 0.55, 1.24, 6.10, 5.58, fill=WHITE, border=MAGENTA, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s3, 0.70, 1.38, 5.80, 0.48, fill=MAGENTA, rounded=True, radius=0.18)
add_text(s3, 0.80, 1.44, 5.60, 0.34, "NHẬN RA NĂNG LƯỢNG NHỜ BIỂU HIỆN CỦA NÓ", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

rec_ex = [
    ("1. Điện năng (ổ cắm → máy tính)", C_DIEN, C_DIEN_SOFT,
     "Nhận biết qua các biểu hiện: ánh sáng màn hình, âm thanh phát ra và sức nóng (nhiệt) từ máy tính."),
    ("2. Hoá năng (thức ăn → cơ thể)", C_HOA, C_HOA_SOFT,
     "Nhận biết qua sự ấm lên của cơ thể và qua các hoạt động hằng ngày: đi bộ, chạy nhảy, đi xe đạp, chơi bóng..."),
    ("3. Năng lượng âm (từ loa phát thanh / tivi)", C_AM, C_AM_SOFT,
     "Nhận biết qua sự rung nhẹ của bàn tay áp vào màng loa, hay mặt nước trong cốc thuỷ tinh đặt gần loa bị rung động."),
]
for i, (rt, col, soft, rd) in enumerate(rec_ex):
    ry = 2.04 + i * 1.56
    add_rect(s3, 0.76, ry, 5.68, 1.40, fill=soft, border=col, border_pt=1.2, rounded=True, radius=0.08)
    add_text(s3, 0.92, ry + 0.10, 5.36, 0.32, rt, size=13.5, bold=True, color=col)
    add_text(s3, 0.92, ry + 0.46, 5.36, 0.86, rd, size=12.8, color=SLATE_DARK, line_spacing=1.22)

# Right: Classroom Exploration Activity Table (p. 165)
add_rect(s3, 6.88, 1.24, 5.90, 5.58, fill=WHITE, border=C_QUANG, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s3, 7.02, 1.38, 5.62, 0.48, fill=C_QUANG, rounded=True, radius=0.18)
add_text(s3, 7.12, 1.44, 5.42, 0.34, "HOẠT ĐỘNG: QUAN SÁT PHÒNG HỌC (TR. 165)", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s3, 7.08, 1.96, 5.50, 0.56,
         "Tìm các vật trong lớp đang sử dụng năng lượng (điện, nhiệt, âm thanh, ánh sáng) và nêu hiện tượng xảy ra:",
         size=12.5, italic=True, color=SLATE_MED)

t3 = s3.shapes.add_table(5, 3, Inches(7.06), Inches(2.60), Inches(5.54), Inches(4.02)).table
t3.columns[0].width = Inches(1.48)
t3.columns[1].width = Inches(1.46)
t3.columns[2].width = Inches(2.60)
style_cell(t3.cell(0, 0), "Vật trong lớp", 12, True, WHITE, BERRY, PP_ALIGN.CENTER)
style_cell(t3.cell(0, 1), "Năng lượng", 12, True, WHITE, BERRY, PP_ALIGN.CENTER)
style_cell(t3.cell(0, 2), "Hiện tượng đang xảy ra", 12, True, WHITE, BERRY, PP_ALIGN.CENTER)
cls_rows = [
    ("Bóng đèn điện", "Điện → Ánh sáng, nhiệt", "Đèn phát sáng khắp lớp và toả nhiệt nhẹ."),
    ("Quạt trần / Máy chiếu", "Điện năng", "Cánh quạt quay tạo gió mát; máy chiếu phát sáng chiếu bài."),
    ("Loa lớp / Chuông báo", "Điện → Âm thanh", "Màng loa, chuông rung phát ra tiếng nói / tiếng chuông."),
    ("Cửa sổ đón nắng", "Ánh sáng & Nhiệt", "Ánh nắng rọi sáng bàn ghế và làm ấm không khí."),
]
for idx, (a, b, c) in enumerate(cls_rows, start=1):
    bg_r = WHITE if idx % 2 == 1 else LIGHT_BG
    style_cell(t3.cell(idx, 0), a, 12, True, BERRY, bg_r)
    style_cell(t3.cell(idx, 1), b, 11.8, True, C_DIEN if idx <= 3 else C_QUANG, bg_r, PP_ALIGN.CENTER)
    style_cell(t3.cell(idx, 2), c, 11.8, False, SLATE_DARK, bg_r)


# ==============================================================================
# SLIDE 4: PHẦN II — TIÊU CHÍ PHÂN LOẠI CÁC DẠNG NĂNG LƯỢNG (TR. 165)
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "PHẦN II • CÁC DẠNG NĂNG LƯỢNG", "Phân loại năng lượng dựa vào nguồn phát ra nó", 4, badge_bg=C_HOA)

# Top criterion banner
add_rect(s4, 0.55, 1.24, 12.23, 0.96, fill=C_HOA_SOFT, border=C_HOA, border_pt=1.6, rounded=True, radius=0.08)
add_rect(s4, 0.55, 1.24, 0.14, 0.96, fill=C_HOA)
add_rich_paragraphs(s4, 0.85, 1.36, 11.75, 0.74, [
    [("TIÊU CHÍ PHÂN LOẠI:  ", True, False, BERRY),
     ("Người ta phân loại năng lượng ", False, False, SLATE_DARK),
     ("dựa vào nguồn phát ra nó", True, False, C_HOA),
     (" (vật chuyển động, vật ở trên cao, phản ứng hoá học, dòng điện, nguồn sáng, nguồn âm, nguồn nhiệt...).", False, False, SLATE_DARK)]
], size=15.5, line_spacing=1.24)

# 3 Intuitive Preview Pillars from p. 165
previews = [
    ("VẬT ĐANG CHUYỂN ĐỘNG", C_DONG, C_DONG_SOFT, "→ ĐỘNG NĂNG",
     "Bất kì vật nào chuyển động đều có năng lượng: cánh quạt đang quay, gió thổi, quả bóng lăn, ô tô đang chạy..."),
    ("VẬT ĐỨNG YÊN TRÊN CAO", C_THE, C_THE_SOFT, "→ THẾ NĂNG HẤP DẪN",
     "Những vật đứng yên ở trên cao so với mặt đất cũng dự trữ năng lượng: lọ hoa đặt trên bàn, đồng hồ treo tường, nước trên hồ cao..."),
    ("DỰ TRỮ TRONG VẬT CHẤT", C_HOA, C_HOA_SOFT, "→ HOÁ NĂNG",
     "Năng lượng được dự trữ sẵn bên trong xăng, dầu, than đá, thực phẩm, que diêm, pháo hoa, pin..."),
]
pw = 3.82
pgap = 0.38
for i, (pt, col, soft, arrow_t, pd) in enumerate(previews):
    px = 0.55 + i * (pw + pgap)
    add_rect(s4, px, 2.45, pw, 3.15, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.06)
    add_rect(s4, px + 0.14, 2.59, pw - 0.28, 0.44, fill=col, rounded=True, radius=0.20)
    add_text(s4, px + 0.20, 2.66, pw - 0.40, 0.30, pt, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_badge(s4, px + 0.56, 3.22, pw - 1.12, 0.42, arrow_t, bg=soft, fg=col, size=13)
    add_text(s4, px + 0.22, 3.84, pw - 0.44, 1.60, pd, size=13.8, color=SLATE_DARK, line_spacing=1.28)

# Bottom 7-form preview strip
add_rect(s4, 0.55, 5.82, 12.23, 1.02, fill=BERRY, rounded=True, radius=0.10)
add_text(s4, 0.78, 5.90, 11.75, 0.34, "7 DẠNG NĂNG LƯỢNG THƯỜNG GẶP TRONG BẢNG 47.1:",
         size=12, bold=True, color=GOLD_BRIGHT, align=PP_ALIGN.CENTER)
seven = [("Động năng", C_DONG), ("Thế năng", C_THE), ("Hoá năng", C_HOA), ("Điện năng", C_DIEN),
         ("Quang năng", C_QUANG), ("Năng lượng âm", C_AM), ("Nhiệt năng", C_NHIET)]
for i, (sname, scol) in enumerate(seven):
    add_badge(s4, 0.72 + i * 1.71, 6.32, 1.58, 0.36, sname, bg=scol, fg=WHITE, size=10.5)


# ==============================================================================
# SLIDE 5: BẢNG 47.1 (NHÓM 1) — ĐỘNG NĂNG & THẾ NĂNG HẤP DẪN
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "BẢNG 47.1 • NHÓM CƠ NĂNG", "1. Động năng   &   2. Thế năng hấp dẫn", 5, badge_bg=C_DONG)

# Left: Dong nang
add_rect(s5, 0.55, 1.24, 5.95, 5.58, fill=WHITE, border=C_DONG, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s5, 0.70, 1.38, 5.65, 0.52, fill=C_DONG, rounded=True, radius=0.18)
add_text(s5, 0.80, 1.46, 5.45, 0.36, "1. ĐỘNG NĂNG", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s5, 0.76, 2.06, 5.53, 1.06, fill=C_DONG_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 0.92, 2.14, 5.22, 0.90, [
    [("• Nguồn phát: ", True, False, C_DONG), ("Do sự chuyển động của vật.", True, False, SLATE_DARK)],
    [("• Đặc điểm: ", True, False, BERRY), ("Mọi vật đang chuyển động đều có động năng (chạy càng nhanh, động năng càng lớn).", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.22, space_after=4)
add_picture_fit(s5, IMG_DONG, 0.78, 3.26, 5.49, 1.85)
add_rect(s5, 0.76, 5.26, 5.53, 1.36, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 0.92, 5.36, 5.22, 1.18, [
    [("Ví dụ SGK (Bảng 47.1):", True, False, C_DONG)],
    [("Cánh quạt cối xay gió đang quay, ô tô đang di chuyển trên đường, quả bóng đang lăn trên sân cỏ...", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.26, space_after=4)

# Right: The nang hap dan
add_rect(s5, 6.83, 1.24, 5.95, 5.58, fill=WHITE, border=C_THE, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s5, 6.98, 1.38, 5.65, 0.52, fill=C_THE, rounded=True, radius=0.18)
add_text(s5, 7.08, 1.46, 5.45, 0.36, "2. THẾ NĂNG HẤP DẪN", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s5, 7.04, 2.06, 5.53, 1.06, fill=C_THE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 7.20, 2.14, 5.22, 0.90, [
    [("• Nguồn phát: ", True, False, C_THE), ("Do vật ở trên cao so với mặt đất.", True, False, SLATE_DARK)],
    [("• Lưu ý: ", True, False, BERRY), ("Ngay cả khi vật đứng yên không chuyển động, miễn ở trên cao đều dự trữ thế năng hấp dẫn.", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.22, space_after=4)
add_picture_fit(s5, IMG_THE, 7.06, 3.26, 5.49, 1.85)
add_rect(s5, 7.04, 5.26, 5.53, 1.36, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 7.20, 5.36, 5.22, 1.18, [
    [("Ví dụ SGK (Bảng 47.1):", True, False, C_THE)],
    [("Nước chứa trong hồ thuỷ điện trên cao, cánh diều bay trên bầu trời, quả búa máy đang treo trên cao, đồng hồ treo tường...", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.26, space_after=4)


# ==============================================================================
# SLIDE 6: BẢNG 47.1 (NHÓM 2) — HOÁ NĂNG & ĐIỆN NĂNG
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_chrome(s6, "BẢNG 47.1 • HOÁ NĂNG & ĐIỆN NĂNG", "3. Năng lượng hoá học   &   4. Năng lượng điện", 6, badge_bg=C_HOA)

# Left: Hoa nang
add_rect(s6, 0.55, 1.24, 5.95, 5.58, fill=WHITE, border=C_HOA, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s6, 0.70, 1.38, 5.65, 0.52, fill=C_HOA, rounded=True, radius=0.18)
add_text(s6, 0.80, 1.46, 5.45, 0.36, "3. NĂNG LƯỢNG HOÁ HỌC (HOÁ NĂNG)", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s6, 0.76, 2.06, 5.53, 1.12, fill=C_HOA_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s6, 0.92, 2.14, 5.22, 0.96, [
    [("• Nguồn phát: ", True, False, C_HOA), ("Sinh ra do phản ứng hoá học của các hoá chất.", True, False, SLATE_DARK)],
    [("• Cơ chế: ", True, False, BERRY), ("Được lưu trữ sẵn trong các chất và giải phóng ra khi có phản ứng hoá học xảy ra.", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.22, space_after=4)
add_picture_fit(s6, IMG_HOA, 0.78, 3.32, 5.49, 1.82)
add_rect(s6, 0.76, 5.28, 5.53, 1.34, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s6, 0.92, 5.38, 5.22, 1.14, [
    [("Ví dụ SGK (Bảng 47.1):", True, False, C_HOA)],
    [("Năng lượng lưu trữ trong que diêm, pháo hoa, thực phẩm, pin, acquy, xăng dầu, than đá...", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.26, space_after=4)

# Right: Dien nang
add_rect(s6, 6.83, 1.24, 5.95, 5.58, fill=WHITE, border=C_DIEN, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s6, 6.98, 1.38, 5.65, 0.52, fill=C_DIEN, rounded=True, radius=0.18)
add_text(s6, 7.08, 1.46, 5.45, 0.36, "4. NĂNG LƯỢNG ĐIỆN (ĐIỆN NĂNG)", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s6, 7.04, 2.06, 5.53, 1.24, fill=C_DIEN_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s6, 7.20, 2.13, 5.22, 1.12, [
    [("• Nguồn phát: ", True, False, C_DIEN), ("Tạo ra bởi dòng điện (máy phát điện, pin, acquy, pin mặt trời...).", True, False, SLATE_DARK)],
    [("• Vai trò: ", True, False, BERRY), ("Vận hành hầu hết các máy móc, thiết bị điện hiện đại.", False, False, SLATE_DARK)],
], size=12.8, line_spacing=1.20, space_after=3)
add_picture_fit(s6, IMG_DIEN, 7.06, 3.40, 5.49, 1.74)
add_rect(s6, 7.04, 5.28, 5.53, 1.34, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s6, 7.20, 5.38, 5.22, 1.14, [
    [("Ví dụ SGK (Bảng 47.1):", True, False, C_DIEN)],
    [("Đèn pin, tivi, tủ lạnh, quạt điện, máy tính, điều hoà không khí, tàu điện...", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.26, space_after=4)


# ==============================================================================
# SLIDE 7: BẢNG 47.1 (NHÓM 3) — QUANG NĂNG, NĂNG LƯỢNG ÂM & NHIỆT NĂNG
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "BẢNG 47.1 • ÁNH SÁNG – ÂM – NHIỆT", "5. Quang năng  •  6. Năng lượng âm  •  7. Nhiệt năng", 7, badge_bg=C_NHIET)

g3 = [
    ("5. QUANG NĂNG", "(Năng lượng ánh sáng)", C_QUANG, C_QUANG_SOFT, IMG_QUANG,
     "Phát ra từ các nguồn sáng tự nhiên hoặc nhân tạo.",
     "Mặt Trời chiếu qua rừng cây, đèn dầu, bóng đèn điện, đom đóm..."),
    ("6. NĂNG LƯỢNG ÂM", "(Âm thanh)", C_AM, C_AM_SOFT, IMG_AM,
     "Lan truyền từ các nguồn âm khi chúng rung động.",
     "Tiếng chuông ngân, loa phát nhạc, tiếng nói (điện thoại cốc giấy), dây đàn..."),
    ("7. NHIỆT NĂNG", "(Năng lượng nhiệt)", C_NHIET, C_NHIET_SOFT, IMG_NHIET,
     "Sinh ra từ các nguồn nhiệt tự nhiên hoặc nhân tạo.",
     "Mặt Trời, bếp gas đun nước, bóng đèn sợi đốt, nhiên liệu (gỗ, xăng, than) cháy..."),
]
tw = 3.86
tgap = 0.32
for i, (gt, gsub, col, soft, imgp, src, ex) in enumerate(g3):
    tx = 0.55 + i * (tw + tgap)
    add_rect(s7, tx, 1.24, tw, 5.58, fill=WHITE, border=col, border_pt=1.6, rounded=True, radius=0.05)
    add_rect(s7, tx + 0.12, 1.38, tw - 0.24, 0.70, fill=col, rounded=True, radius=0.16)
    add_text(s7, tx + 0.18, 1.42, tw - 0.36, 0.34, gt, size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s7, tx + 0.18, 1.74, tw - 0.36, 0.28, gsub, size=11.5, italic=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_picture_fit(s7, imgp, tx + 0.18, 2.22, tw - 0.36, 1.65)

    add_rect(s7, tx + 0.16, 4.00, tw - 0.32, 1.15, fill=soft, border=BORDER_LIGHT, rounded=True, radius=0.08)
    add_rich_paragraphs(s7, tx + 0.26, 4.08, tw - 0.52, 1.00, [
        [("Nguồn phát:", True, False, col)],
        [(src, False, False, SLATE_DARK)]
    ], size=12.6, line_spacing=1.20, space_after=2)

    add_rect(s7, tx + 0.16, 5.28, tw - 0.32, 1.36, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
    add_rich_paragraphs(s7, tx + 0.26, 5.36, tw - 0.52, 1.20, [
        [("Ví dụ SGK:", True, False, BERRY)],
        [(ex, False, False, SLATE_DARK)]
    ], size=12.6, line_spacing=1.20, space_after=2)


# ==============================================================================
# SLIDE 8: LUYỆN TẬP CÂU 1 (TR. 167) — GỌI TÊN DẠNG NĂNG LƯỢNG CHÍNH
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "LUYỆN TẬP • CÂU 1 (TR. 167)", "Gọi tên dạng năng lượng chính trong mỗi tình huống", 8, badge_bg=C_DONG)

q1_data = [
    ("a) Đọc sách ở sân trường", IMG_Q1_A, C_QUANG, C_QUANG_SOFT,
     "QUANG NĂNG (Ánh sáng)",
     "Sử dụng năng lượng ánh sáng từ Mặt Trời giúp mắt nhìn rõ chữ trên trang sách (kèm hoá năng từ thức ăn)."),
    ("b) Chơi cầu trượt", IMG_Q1_B, C_THE, C_THE_SOFT,
     "THẾ NĂNG HẤP DẪN & ĐỘNG NĂNG",
     "Ở trên đỉnh cầu trượt bạn nhỏ có thế năng hấp dẫn; khi trượt xuống có động năng (chuyển động)."),
    ("c) Bật máy vi tính", IMG_Q1_C, C_DIEN, C_DIEN_SOFT,
     "ĐIỆN NĂNG (Năng lượng điện)",
     "Máy vi tính sử dụng năng lượng điện để hoạt động (chuyển hoá thành ánh sáng màn hình, âm thanh, nhiệt)."),
]
qw = 3.86
qgap = 0.32
for i, (qt, imgp, col, soft, ans, expl) in enumerate(q1_data):
    qx = 0.55 + i * (qw + qgap)
    add_rect(s8, qx, 1.26, qw, 5.56, fill=WHITE, border=col, border_pt=1.6, rounded=True, radius=0.05)
    add_rect(s8, qx + 0.14, 1.40, qw - 0.28, 0.44, fill=col, rounded=True, radius=0.20)
    add_text(s8, qx + 0.20, 1.46, qw - 0.40, 0.32, qt, size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_picture_fit(s8, imgp, qx + 0.22, 1.98, qw - 0.44, 2.38)

    add_badge(s8, qx + 0.22, 4.52, qw - 0.44, 0.48, ans, bg=soft, fg=col, size=12)
    add_text(s8, qx + 0.22, 5.12, qw - 0.44, 1.54, expl, size=13, color=SLATE_DARK, line_spacing=1.25)


# ==============================================================================
# SLIDE 9: LUYỆN TẬP CÂU 2 (TR. 167) — GHÉP NỐI CỘT A – CỘT B
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_chrome(s9, "LUYỆN TẬP • CÂU 2 (TR. 167)", "Chọn tên dạng năng lượng (Cột A) phù hợp mô tả (Cột B)", 9, badge_bg=C_HOA)

t9 = s9.shapes.add_table(6, 3, Inches(0.55), Inches(1.26), Inches(12.23), Inches(4.56)).table
t9.columns[0].width = Inches(2.55)
t9.columns[1].width = Inches(1.48)
t9.columns[2].width = Inches(8.20)

style_cell(t9.cell(0, 0), "Dạng năng lượng (Cột A)", 13.5, True, WHITE, BERRY, PP_ALIGN.CENTER)
style_cell(t9.cell(0, 1), "Ghép nối", 13.5, True, WHITE, MAGENTA, PP_ALIGN.CENTER)
style_cell(t9.cell(0, 2), "Mô tả tương ứng (Cột B)", 13.5, True, WHITE, BERRY, PP_ALIGN.CENTER)

match_rows = [
    ("1. Hoá năng", "1  –  d", "d) lưu trữ trong các hoá chất tạo thành vật (trong thực phẩm, pin, nến, diêm, pháo hoa,...).", C_HOA, C_HOA_SOFT),
    ("2. Nhiệt năng", "2  –  a", "a) toả ra từ Mặt Trời, ngọn lửa, bóng đèn sợi đốt,...", C_NHIET, C_NHIET_SOFT),
    ("3. Năng lượng âm", "3  –  e", "e) được lan truyền từ một nguồn phát âm (dây đàn, mặt trống, màng loa,...).", C_AM, C_AM_SOFT),
    ("4. Điện năng", "4  –  b", "b) tạo ra từ pin, acquy, máy phát điện, pin mặt trời, thuỷ điện, sét,...", C_DIEN, C_DIEN_SOFT),
    ("5. Quang năng", "5  –  c", "c) phát ra từ Mặt Trời, từ các phản ứng hoá học, từ một số loài động vật (đom đóm, sứa biển),...", C_QUANG, C_QUANG_SOFT),
]
for idx, (c0, c1, c2, col, soft) in enumerate(match_rows, start=1):
    style_cell(t9.cell(idx, 0), c0, 13.5, True, col, soft)
    style_cell(t9.cell(idx, 1), c1, 14, True, WHITE, col, PP_ALIGN.CENTER)
    style_cell(t9.cell(idx, 2), c2, 13.2, False, SLATE_DARK, WHITE if idx % 2 == 1 else LIGHT_BG)

# Bottom summary bar
add_rect(s9, 0.55, 6.02, 12.23, 0.80, fill=BERRY, rounded=True, radius=0.14)
add_text(s9, 0.80, 6.18, 11.73, 0.48,
         "ĐÁP ÁN CHUẨN:     1 – d (Hoá năng)     •     2 – a (Nhiệt năng)     •     3 – e (Âm)     •     4 – b (Điện năng)     •     5 – c (Quang năng)",
         size=14, bold=True, color=GOLD_BRIGHT, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 10: TỔNG KẾT — EM ĐÃ HỌC & EM CÓ THỂ (TR. 167)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "TỔNG KẾT BÀI HỌC", "Em đã học & Em có thể vận dụng (SGK tr. 167)", 10, badge_bg=BERRY)

# Left: EM DA HOC
add_rect(s10, 0.55, 1.26, 5.45, 5.56, fill=WHITE, border=MAGENTA, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s10, 0.70, 1.40, 5.15, 0.52, fill=MAGENTA, rounded=True, radius=0.18)
add_text(s10, 0.80, 1.48, 4.95, 0.36, "EM ĐÃ HỌC", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s10, 0.78, 2.08, 4.98, 0.76,
         "Ta nhận biết năng lượng nhờ biểu hiện và phân loại dựa vào nguồn phát. Một số dạng năng lượng thường gặp gồm:",
         size=13.5, bold=True, color=SLATE_DARK, line_spacing=1.24)

recap7 = [
    ("1. Động năng", C_DONG, C_DONG_SOFT),
    ("2. Thế năng hấp dẫn", C_THE, C_THE_SOFT),
    ("3. Năng lượng hoá học (Hoá năng)", C_HOA, C_HOA_SOFT),
    ("4. Năng lượng điện (Điện năng)", C_DIEN, C_DIEN_SOFT),
    ("5. Năng lượng ánh sáng (Quang năng)", C_QUANG, C_QUANG_SOFT),
    ("6. Năng lượng nhiệt (Nhiệt năng)", C_NHIET, C_NHIET_SOFT),
    ("7. Năng lượng âm (Âm thanh)", C_AM, C_AM_SOFT),
]
for i, (rtxt, col, soft) in enumerate(recap7):
    ry = 2.94 + i * 0.52
    add_rect(s10, 0.78, ry, 4.98, 0.44, fill=soft, border=col, border_pt=1.0, rounded=True, radius=0.22)
    add_text(s10, 0.98, ry + 0.06, 4.60, 0.32, rtxt, size=13, bold=True, color=col)

# Right: EM CO THE (Điện năng — most versatile energy!)
add_rect(s10, 6.25, 1.26, 6.53, 5.56, fill=WHITE, border=C_DIEN, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s10, 6.40, 1.40, 6.23, 0.52, fill=C_DIEN, rounded=True, radius=0.18)
add_text(s10, 6.50, 1.48, 6.03, 0.36, "EM CÓ THỂ: DẠNG NĂNG LƯỢNG TIỆN LỢI NHẤT", size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s10, 6.46, 2.04, 6.10, 0.76,
         "Câu hỏi (tr. 167): Trình bày ý kiến về dạng năng lượng dễ vận chuyển, dễ sử dụng và dễ chuyển hoá thành các dạng năng lượng khác → Gợi ý: ĐIỆN NĂNG!",
         size=13, bold=True, color=BERRY, line_spacing=1.22)

add_picture_fit(s10, IMG_DIEN_EM, 6.44, 2.86, 6.14, 3.82)


# ==============================================================================
# SLIDE 11: SECTION DIVIDER — LUYỆN TẬP & CỦNG CỐ
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
set_bg(s11, BERRY)
add_oval(s11, -1.5, -1.5, 4.2, 4.2, fill=BERRY_CARD)
add_oval(s11, 10.6, 4.6, 4.0, 4.0, fill=BERRY_CARD)
add_rect(s11, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s11, 4.75, 1.65, 3.83, 0.44, "LUYỆN TẬP  •  CỦNG CỐ KIẾN THỨC", bg=MAGENTA, fg=WHITE, size=12.5)
add_text(s11, 1.0, 2.35, 11.333, 1.15, "THỬ TÀI PHÂN LOẠI NĂNG LƯỢNG", size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s11, 5.4, 3.65, 2.53, 0.06, fill=GOLD_BRIGHT)
add_text(s11, 1.8, 3.95, 9.733, 0.85,
         "Chinh phục nhanh 4 câu hỏi trắc nghiệm vui để kiểm tra độ chính xác\nkhi gọi tên và phân loại các dạng năng lượng!",
         size=18, color=MAGENTA_SOFT, align=PP_ALIGN.CENTER, line_spacing=1.35)

q_tags47 = ["Thế năng hấp dẫn", "Động năng", "Hoá năng", "Điện năng & Âm"]
for i, qt in enumerate(q_tags47):
    add_badge(s11, 1.32 + i * 2.75, 5.35, 2.45, 0.48, qt, bg=BERRY_CARD, fg=GOLD_BRIGHT, size=12.5, radius=0.35)


# ==============================================================================
# SLIDES 12 – 15: 4 CÂU HỎI TRẮC NGHIỆM CỦNG CỐ
# ==============================================================================
quiz47 = [
    (12, "CÂU HỎI 1 / 4",
     "Vật nào dưới đây đang dự trữ THẾ NĂNG HẤP DẪN?",
     [("A", "Quả bóng đang lăn trên mặt sân phẳng."),
      ("B", "Nước được tích trữ trong hồ chứa của nhà máy thuỷ điện trên cao."),
      ("C", "Chiếc quạt điện đang đặt dưới sàn nhà và tắt điện."),
      ("D", "Viên pin đang nằm yên trên mặt đất.")],
     1,
     "Mọi vật ở trên cao so với mặt đất đều dự trữ thế năng hấp dẫn (nước trong hồ thuỷ điện, cánh diều trên trời, đồng hồ treo tường...)."),
    (13, "CÂU HỎI 2 / 4",
     "Động năng là dạng năng lượng mà vật có được do nguyên nhân nào sau đây?",
     [("A", "Do vật ở trên cao so với mặt đất."),
      ("B", "Do phản ứng hoá học xảy ra bên trong vật."),
      ("C", "Do sự chuyển động của vật."),
      ("D", "Do vật phát ra ánh sáng.")],
     2,
     "Mọi vật đang chuyển động đều có động năng (như cánh quạt đang quay, ô tô chạy trên đường, gió thổi, quả bóng lăn...)."),
    (14, "CÂU HỎI 3 / 4",
     "Năng lượng dự trữ bên trong thực phẩm, que diêm, pháo hoa và xăng dầu thuộc dạng năng lượng nào?",
     [("A", "Năng lượng hoá học (Hoá năng)."),
      ("B", "Năng lượng âm."),
      ("C", "Thế năng hấp dẫn."),
      ("D", "Năng lượng ánh sáng (Quang năng).")],
     0,
     "Hoá năng được lưu trữ trong các hoá chất (thực phẩm, xăng dầu, pin, que diêm, pháo hoa) và giải phóng khi xảy ra phản ứng hoá học."),
    (15, "CÂU HỎI 4 / 4",
     "Dạng năng lượng nào dễ dàng vận chuyển đi rất xa qua đường dây, dễ sử dụng và dễ chuyển hoá thành hầu hết các dạng năng lượng khác?",
     [("A", "Năng lượng âm."),
      ("B", "Thế năng hấp dẫn."),
      ("C", "Năng lượng nhiệt."),
      ("D", "Năng lượng điện (Điện năng).")],
     3,
     "Điện năng truyền tải nhanh qua lưới điện, bật/tắt an toàn và dễ chuyển hoá sang quang năng, nhiệt năng, động năng, năng lượng âm."),
]

for pnum, qtag, qtext, opts, correct_idx, explain in quiz47:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"LUYỆN TẬP  •  {qtag}", "Trắc nghiệm củng cố kiến thức", pnum, badge_bg=C_QUANG)

    add_rect(sq, 0.55, 1.24, 12.23, 1.44, fill=BERRY, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=GOLD_BRIGHT, fg=BERRY, size=11)
    add_text(sq, 0.80, 1.76, 11.75, 0.84, qtext, size=17.2, bold=True, color=WHITE, line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE)

    ow, oh = 5.95, 1.44
    ogx, ogy = 0.33, 0.24
    for idx, (ltr, otxt) in enumerate(opts):
        r, c = divmod(idx, 2)
        ox = 0.55 + c * (ow + ogx)
        oy = 2.90 + r * (oh + ogy)
        is_ans = (idx == correct_idx)
        bg_c = C_DONG_SOFT if is_ans else WHITE
        bd_c = C_DONG if is_ans else BORDER_LIGHT
        bd_pt = 2.5 if is_ans else 1.2
        add_rect(sq, ox, oy, ow, oh, fill=bg_c, border=bd_c, border_pt=bd_pt, rounded=True, radius=0.08)
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=C_DONG if is_ans else MAGENTA)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        ty_off = 0.28 if is_ans else 0.18
        add_text(sq, ox + 1.02, oy + ty_off, ow - 1.25, oh - ty_off - 0.14, otxt, size=15.0, bold=is_ans,
                 color=BERRY if is_ans else SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if is_ans:
            add_badge(sq, ox + ow - 1.65, oy + 0.10, 1.50, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=C_DONG, fg=WHITE, size=9.5)

    add_rect(sq, 0.55, 6.24, 12.23, 0.64, fill=C_QUANG_SOFT, border=C_QUANG, border_pt=1.2, rounded=True, radius=0.14)
    add_rich_paragraphs(sq, 0.78, 6.34, 11.78, 0.46, [
        [("Giải thích nhanh:  ", True, False, C_QUANG), (explain, False, False, SLATE_DARK)]
    ], size=12.8, line_spacing=1.15)


# ==============================================================================
# SLIDE 16: HƯỚNG DẪN TỰ HỌC Ở NHÀ & KẾT THÚC
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
set_bg(s16, BERRY)
add_oval(s16, -1.0, 5.1, 3.6, 3.6, fill=BERRY_CARD)
add_oval(s16, 10.6, -1.2, 3.6, 3.6, fill=BERRY_CARD)
add_rect(s16, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s16, 0.72, 0.72, 3.25, 0.38, "HƯỚNG DẪN TỰ HỌC Ở NHÀ", bg=MAGENTA, fg=WHITE, size=11.5)
add_text(s16, 0.72, 1.24, 6.8, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws47 = [
    ("01", "Ôn tập 7 dạng năng lượng",
     "Học thuộc Bảng 47.1 (SGK tr. 166): ghi nhớ tên gọi, nguồn phát và lấy được ít nhất 2 ví dụ thực tế cho mỗi dạng năng lượng."),
    ("02", "Khảo sát năng lượng tại nhà",
     "Liệt kê 5 đồ dùng quen thuộc trong gia đình (bếp gas, đèn học, quạt, tivi, đồng hồ treo tường...) và chỉ rõ dạng năng lượng tương ứng."),
    ("03", "Chuẩn bị bài mới",
     "Đọc trước Bài 48: Sự chuyển hoá năng lượng — tìm hiểu năng lượng biến đổi từ dạng này sang dạng khác như thế nào."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws47):
    hy = 2.02 + i * 1.56
    add_rect(s16, 0.72, hy, 7.05, 1.36, fill=BERRY_CARD, border=GOLD_BRIGHT, border_pt=1.2, rounded=True, radius=0.08)
    add_oval(s16, 0.94, hy + 0.34, 0.66, 0.66, fill=GOLD_BRIGHT)
    add_text(s16, 0.94, hy + 0.44, 0.66, 0.46, num, size=18, bold=True, color=BERRY, align=PP_ALIGN.CENTER)
    add_text(s16, 1.78, hy + 0.16, 5.75, 0.36, title_hw, size=16, bold=True, color=GOLD_BRIGHT)
    add_text(s16, 1.78, hy + 0.54, 5.75, 0.72, desc_hw, size=13.2, color=WHITE, line_spacing=1.24)

add_rect(s16, 8.15, 1.24, 4.46, 5.38, fill=WHITE, border=GOLD_BRIGHT, border_pt=2.2, rounded=True, radius=0.06)
add_picture_fit(s16, IMG_COVER, 8.35, 1.42, 4.06, 3.25)
add_rect(s16, 9.65, 4.82, 1.46, 0.05, fill=GOLD_BRIGHT)
add_text(s16, 8.35, 5.02, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=BERRY, align=PP_ALIGN.CENTER)
add_text(s16, 8.35, 5.56, 4.06, 0.85,
         "Chúc các em học tốt môn KHTN 6\nvà sử dụng các dạng năng lượng thật thông minh!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.3)

prs.save(OUT_PPTX)
print("Successfully generated:", OUT_PPTX)
print("Total slides:", len(prs.slides))
