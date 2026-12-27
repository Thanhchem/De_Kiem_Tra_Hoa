import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

ASSETS = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145\scratch\assets_b39"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN8_Bai39_Da_Va_Dieu_Hoa_Than_Nhiet_O_Nguoi.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

IMG_COVER     = os.path.join(ASSETS, "diagram_cover_b39.png")
IMG_HINH_39_1 = os.path.join(ASSETS, "hinh_39_1_cau_tao_da.png")
IMG_HINH_39_2 = os.path.join(ASSETS, "hinh_39_2_benh_ve_da.png")
IMG_HINH_39_3 = os.path.join(ASSETS, "hinh_39_3_dieu_hoa_than_nhiet.png")
IMG_SKIN_BAR  = os.path.join(ASSETS, "chart_da_sach_ban.png")
IMG_TEMP_BAR  = os.path.join(ASSETS, "chart_than_nhiet.png")

# Palette — Biomedical Navy, Clinical Teal & Thermic Coral
NAVY         = RGBColor(15, 41, 66)     # #0F2942 (Cover, dividers, primary)
NAVY_CARD    = RGBColor(25, 62, 96)     # #193E60
TEAL         = RGBColor(14, 116, 144)   # #0E7490 (Clinical accent)
TEAL_BRIGHT  = RGBColor(56, 189, 248)   # #38BDF8
BLUE         = RGBColor(2, 132, 199)    # #0284C7 (Cold / cooling)
CRIMSON      = RGBColor(225, 29, 72)    # #E11D48 (Hot / warning)
ORANGE       = RGBColor(234, 88, 12)    # #EA580C (Skin warmth / heat)
AMBER        = RGBColor(217, 119, 6)    # #D97706 (Questions / highlights)
AMBER_BRIGHT = RGBColor(245, 158, 11)   # #F59E0B
EMERALD      = RGBColor(5, 150, 105)    # #059669 (Healthy / correct)
PURPLE       = RGBColor(124, 58, 237)   # #7C3AED (Nervous system / skills)

LIGHT_BG     = RGBColor(246, 249, 252)  # #F6F9FC
WHITE        = RGBColor(255, 255, 255)
SKY_SOFT     = RGBColor(224, 242, 254)  # #E0F2FE
TEAL_SOFT    = RGBColor(207, 250, 254)  # #CFFAFE
MINT_SOFT    = RGBColor(236, 253, 245)  # #ECFDF5
MINT_MED     = RGBColor(209, 250, 229)  # #D1FAE5
AMBER_SOFT   = RGBColor(254, 243, 199)  # #FEF3C7
ROSE_SOFT    = RGBColor(255, 241, 242)  # #FFF1F2
PURPLE_SOFT  = RGBColor(245, 243, 255)  # #F5F3FF
SLATE_DARK   = RGBColor(30, 41, 59)
SLATE_MED    = RGBColor(71, 85, 105)
SLATE_MUTED  = RGBColor(100, 116, 139)
BORDER_LIGHT = RGBColor(203, 213, 225)  # #CBD5E1

FONT = "Segoe UI"
TOTAL_SLIDES = 23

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

def add_badge(slide, x, y, w, h, text, bg=NAVY, fg=WHITE, size=11, bold=True, radius=0.45):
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
    add_rect(slide, 0, 0, 10.6, 0.08, fill=NAVY)
    add_rect(slide, 10.6, 0, 2.733, 0.08, fill=CRIMSON)
    badge_w = max(2.2, min(4.8, len(section_label) * 0.115 + 0.55))
    add_badge(slide, 0.55, 0.20, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    add_text(slide, 0.55, 0.54, 12.23, 0.48, title, size=23.5, bold=True, color=NAVY)
    add_rect(slide, 0.55, 1.05, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.8, 0.30,
             "KHTN 8 (Kết nối tri thức)  •  Chương VII: Cơ thể người  •  Bài 39: Da và điều hoà thân nhiệt ở người",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.78, 7.08, 1.00, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=SKY_SOFT, fg=NAVY, size=10, bold=True)

def set_cell_border(cell, color_hex="CBD5E1", sz="6"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", str(int(sz) * 1270))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement(f"a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", color_hex)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)

def style_cell(cell, text, size=13, bold=False, color=SLATE_DARK, bg=WHITE,
               align=PP_ALIGN.LEFT, border_hex="CBD5E1"):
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
set_bg(s1, NAVY)
add_oval(s1, -1.2, 5.1, 3.8, 3.8, fill=NAVY_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=NAVY_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=CRIMSON)

add_badge(s1, 0.72, 0.88, 3.85, 0.38, "KHOA HỌC TỰ NHIÊN 8  •  CHƯƠNG VII", bg=TEAL, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.48, 6.8, 0.44, "SINH HỌC CƠ THỂ NGƯỜI", size=17, bold=True, color=TEAL_BRIGHT)
add_text(s1, 0.72, 2.02, 7.1, 0.60, "BÀI 39", size=28, bold=True, color=AMBER_BRIGHT)
add_text(s1, 0.72, 2.66, 7.1, 1.95, "DA VÀ ĐIỀU HOÀ\nTHÂN NHIỆT Ở NGƯỜI", size=40, bold=True, color=WHITE, line_spacing=1.12)
add_rect(s1, 0.72, 4.78, 2.2, 0.06, fill=CRIMSON)
add_text(s1, 0.72, 5.05, 6.8, 0.85,
         "Tìm hiểu cấu tạo – chức năng – chăm sóc da an toàn,\ncơ chế điều hoà thân nhiệt và phòng chống cảm nóng, cảm lạnh.",
         size=15.5, color=SKY_SOFT, line_spacing=1.30)

add_rect(s1, 0.72, 6.18, 6.2, 0.62, fill=NAVY_CARD, border=TEAL, border_pt=1.0, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.32, 5.8, 0.36, "Bộ sách: Kết nối tri thức với cuộc sống   |   Trang 160 – 164",
         size=13, bold=True, color=WHITE)

add_rect(s1, 8.02, 0.78, 4.72, 5.92, fill=WHITE, border=TEAL_BRIGHT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER, 8.14, 0.90, 4.48, 5.15)
add_text(s1, 8.15, 6.14, 4.46, 0.42, "Cấu tạo da & Cơ chế giữ ổn định thân nhiệt 37 °C",
         size=11.8, bold=True, color=NAVY, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 2: MỤC TIÊU BÀI HỌC (6 MỤC TIÊU SGK TR. 160)
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU BÀI HỌC", "6 mục tiêu trọng tâm của Bài 39 (SGK tr. 160)", 2, badge_bg=NAVY)

# Left pillar: PHAN I (3 goals)
add_rect(s2, 0.55, 1.28, 5.95, 5.52, fill=WHITE, border=TEAL, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s2, 0.70, 1.42, 5.65, 0.54, fill=TEAL, rounded=True, radius=0.18)
add_text(s2, 0.85, 1.50, 5.35, 0.38, "PHẦN I: DA Ở NGƯỜI & BẢO VỆ DA", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

g_left = [
    ("01", "Nêu được cấu tạo sơ lược và các chức năng quan trọng của da."),
    ("02", "Trình bày được một số bệnh về da và các biện pháp chăm sóc, bảo vệ, làm đẹp da, trang điểm an toàn."),
    ("03", "Tìm hiểu được một số thành tựu ghép da trong y học và khảo sát các bệnh về da tại trường học / khu dân cư."),
]
for i, (num, txt) in enumerate(g_left):
    gy = 2.15 + i * 1.48
    add_rect(s2, 0.78, gy, 5.48, 1.30, fill=SKY_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.10)
    add_oval(s2, 0.96, gy + 0.35, 0.58, 0.58, fill=TEAL)
    add_text(s2, 0.96, gy + 0.44, 0.58, 0.40, num, size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s2, 1.68, gy + 0.14, 4.44, 1.02, txt, size=14, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.24)

# Right pillar: PHAN II (3 goals)
add_rect(s2, 6.83, 1.28, 5.95, 5.52, fill=WHITE, border=CRIMSON, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s2, 6.98, 1.42, 5.65, 0.54, fill=CRIMSON, rounded=True, radius=0.18)
add_text(s2, 7.13, 1.50, 5.35, 0.38, "PHẦN II: ĐIỀU HOÀ THÂN NHIỆT & SƠ CỨU", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

g_right = [
    ("04", "Nêu được khái niệm thân nhiệt; thực hành đo thân nhiệt bằng nhiệt kế điện tử và nêu ý nghĩa của việc đo thân nhiệt."),
    ("05", "Nêu được vai trò, cơ chế duy trì thân nhiệt ổn định; vai trò của da và hệ thần kinh trong điều hoà thân nhiệt."),
    ("06", "Trình bày phương pháp chống nóng, lạnh; phòng chống cảm nóng, cảm lạnh và thực hiện sơ cứu giả định."),
]
for i, (num, txt) in enumerate(g_right):
    gy = 2.15 + i * 1.48
    add_rect(s2, 7.06, gy, 5.48, 1.30, fill=ROSE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.10)
    add_oval(s2, 7.24, gy + 0.35, 0.58, 0.58, fill=CRIMSON)
    add_text(s2, 7.24, gy + 0.44, 0.58, 0.40, num, size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s2, 7.96, gy + 0.14, 4.44, 1.02, txt, size=14, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.24)


# ==============================================================================
# SLIDE 3: KHỞI ĐỘNG (WARM-UP)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "HOẠT ĐỘNG KHỞI ĐỘNG", "Vì sao cơ thể luôn giữ thân nhiệt ổn định quanh 37 °C?", 3, badge_bg=AMBER)

# Top visual teaser: 3 temperature state cards
states = [
    ("< 35 °C", "HẠ THÂN NHIỆT", BLUE, SKY_SOFT, "Cơ thể lạnh run, tím tái, rối loạn hoạt động sống"),
    ("~ 37 °C", "THÂN NHIỆT BÌNH THƯỜNG", EMERALD, MINT_SOFT, "Cơ thể khoẻ mạnh, mọi hoạt động sống ổn định"),
    ("> 38 °C", "SỐT CAO / CẢM NÓNG", CRIMSON, ROSE_SOFT, "Mệt mỏi, tim đập nhanh, có thể rối loạn thần kinh"),
]
sw = 3.82
sgap = 0.38
for i, (val, st, col, soft, desc) in enumerate(states):
    sx = 0.55 + i * (sw + sgap)
    add_rect(s3, sx, 1.30, sw, 2.30, fill=soft, border=col, border_pt=1.6, rounded=True, radius=0.06)
    add_badge(s3, sx + 0.24, 1.48, 1.45, 0.40, val, bg=col, fg=WHITE, size=14)
    add_text(s3, sx + 0.24, 2.00, sw - 0.48, 0.38, st, size=15, bold=True, color=col)
    add_text(s3, sx + 0.24, 2.42, sw - 0.48, 0.98, desc, size=13.5, color=SLATE_DARK, line_spacing=1.25)

# Opening SGK prompt box
add_rect(s3, 0.55, 3.88, 12.23, 1.38, fill=AMBER_SOFT, border=AMBER, border_pt=1.6, rounded=True, radius=0.08)
add_badge(s3, 0.80, 4.06, 2.55, 0.32, "TÌNH HUỐNG MỞ ĐẦU (TR. 160)", bg=AMBER, fg=WHITE, size=10.5)
add_text(s3, 0.80, 4.46, 11.73, 0.68,
         "“Nhiệt độ cơ thể tăng cao hoặc hạ thấp quá mức đều là bất thường. Nhiệt độ cơ thể ổn định có vai trò gì và yếu tố nào tham gia duy trì sự ổn định đó?”",
         size=16, bold=True, italic=True, color=NAVY, line_spacing=1.25)

# Two driving question chips
add_rect(s3, 0.55, 5.52, 5.95, 1.24, fill=WHITE, border=TEAL, border_pt=1.4, rounded=True, radius=0.10)
add_oval(s3, 0.78, 5.84, 0.58, 0.58, fill=TEAL)
add_text(s3, 0.78, 5.93, 0.58, 0.40, "?", size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s3, 1.50, 5.66, 4.82, 0.96, "Da có cấu tạo như thế nào để vừa bảo vệ cơ thể, vừa tham gia điều hoà thân nhiệt?",
         size=14.5, bold=True, color=NAVY, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

add_rect(s3, 6.83, 5.52, 5.95, 1.24, fill=WHITE, border=CRIMSON, border_pt=1.4, rounded=True, radius=0.10)
add_oval(s3, 7.06, 5.84, 0.58, 0.58, fill=CRIMSON)
add_text(s3, 7.06, 5.93, 0.58, 0.40, "?", size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s3, 7.78, 5.66, 4.82, 0.96, "Làm thế nào để chăm sóc da an toàn và phòng chống cảm nóng, cảm lạnh hiệu quả?",
         size=14.5, bold=True, color=NAVY, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)


# ==============================================================================
# SLIDE 4: I.1a CẤU TẠO CỦA DA (HÌNH 39.1 & CÂU HỎI 1 TR. 161)
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "PHẦN I • DA Ở NGƯỜI", "1a. Cấu tạo của da (Hình 39.1)", 4, badge_bg=TEAL)

# Left: Large crisp Hinh 39.1
add_rect(s4, 0.55, 1.26, 6.75, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_text(s4, 0.78, 1.38, 6.30, 0.50,
         "Da là lớp vỏ bọc bên ngoài cơ thể, gồm 3 lớp chính từ ngoài vào trong:",
         size=14.5, bold=True, color=NAVY)
add_picture_fit(s4, IMG_HINH_39_1, 0.68, 1.94, 6.48, 4.25)
add_badge(s4, 2.22, 6.32, 3.40, 0.34, "Hình 39.1. Cấu tạo của da người (SGK)", bg=NAVY, fg=WHITE, size=11)

# Right: 3 Layer breakdown cards (Answering Q1 p. 161)
layers = [
    ("1. LỚP BIỂU BÌ (Ngoài cùng)", ORANGE, AMBER_SOFT,
     "• Gồm tầng sừng (các tế bào chết đã hoá sừng, dễ bong ra) và tầng tế bào sống (có khả năng phân chia tạo tế bào mới, chứa sắc tố tạo màu da)."),
    ("2. LỚP BÌ (Ở giữa – Dày nhất)", CRIMSON, ROSE_SOFT,
     "• Chứa các bộ phận quan trọng: thụ quan (cảm giác), tuyến nhờn, cơ co chân lông, lông và bao lông, tuyến mồ hôi, dây thần kinh và hệ mạch máu."),
    ("3. LỚP MỠ DƯỚI DA (Trong cùng)", TEAL, SKY_SOFT,
     "• Gồm các tế bào chứa mỡ dự trữ, đóng vai trò là lớp đệm cơ học chống va đập và lớp cách nhiệt giữ ấm cho cơ thể."),
]
for i, (lt, col, soft, ldesc) in enumerate(layers):
    ly = 1.26 + i * 1.90
    add_rect(s4, 7.52, ly, 5.26, 1.74, fill=soft, border=col, border_pt=1.5, rounded=True, radius=0.06)
    add_rect(s4, 7.66, ly + 0.14, 4.98, 0.38, fill=col, rounded=True, radius=0.22)
    add_text(s4, 7.80, ly + 0.18, 4.70, 0.30, lt, size=13, bold=True, color=WHITE)
    add_text(s4, 7.68, ly + 0.60, 4.94, 1.04, ldesc, size=13, color=SLATE_DARK, line_spacing=1.22)


# ==============================================================================
# SLIDE 5: I.1b CHỨC NĂNG CỦA DA & CÁC THÀNH PHẦN (TR. 161)
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "PHẦN I • DA Ở NGƯỜI", "1b. Chức năng của da và các thành phần cấu tạo", 5, badge_bg=TEAL)

# Top row: 4 main function cards
funcs = [
    ("1. BẢO VỆ", NAVY, SKY_SOFT, "Chống va đập, ngăn vi khuẩn xâm nhập, chống thấm và mất nước."),
    ("2. ĐIỀU HOÀ THÂN NHIỆT", CRIMSON, ROSE_SOFT, "Nhờ tuyến mồ hôi, co dãn mạch máu dưới da, co dãn cơ chân lông."),
    ("3. CẢM GIÁC", PURPLE, PURPLE_SOFT, "Nhận biết các kích thích nóng, lạnh, đau, áp lực... nhờ thụ quan."),
    ("4. BÀI TIẾT", EMERALD, MINT_SOFT, "Đào thải một phần nước, muối khoáng và chất thải qua tuyến mồ hôi."),
]
fw = 2.88
fgap = 0.23
for i, (ft, col, soft, fd) in enumerate(funcs):
    fx = 0.55 + i * (fw + fgap)
    add_rect(s5, fx, 1.22, fw, 1.78, fill=soft, border=col, border_pt=1.4, rounded=True, radius=0.08)
    add_badge(s5, fx + 0.14, 1.34, fw - 0.28, 0.34, ft, bg=col, fg=WHITE, size=11)
    add_text(s5, fx + 0.16, 1.78, fw - 0.32, 1.12, fd, size=12.8, color=SLATE_DARK, line_spacing=1.22)

# Bottom: Clean reference table answering Q2 p.161
add_badge(s5, 0.55, 3.16, 5.2, 0.32, "CÂU HỎI 2 (TR. 161): CHỨC NĂNG TỪNG THÀNH PHẦN CỦA DA", bg=AMBER, fg=WHITE, size=10.5)
t5 = s5.shapes.add_table(6, 3, Inches(0.55), Inches(3.56), Inches(12.23), Inches(3.32)).table
t5.columns[0].width = Inches(2.55)
t5.columns[1].width = Inches(2.25)
t5.columns[2].width = Inches(7.43)

style_cell(t5.cell(0, 0), "Thành phần của da", 13, True, WHITE, NAVY, PP_ALIGN.CENTER)
style_cell(t5.cell(0, 1), "Thuộc lớp", 13, True, WHITE, NAVY, PP_ALIGN.CENTER)
style_cell(t5.cell(0, 2), "Chức năng chính", 13, True, WHITE, NAVY, PP_ALIGN.CENTER)

comp_rows = [
    ("Tầng sừng & Tầng tế bào sống", "Lớp biểu bì", "Ngăn vi khuẩn, hoá chất, chống thấm nước; phân chia tái tạo tế bào mới & tạo sắc tố da."),
    ("Tuyến nhờn & Lông / Bao lông", "Lớp bì", "Tiết chất nhờn làm mềm da, hạn chế mất nước; lông giúp bảo vệ, cản bụi và giữ nhiệt."),
    ("Tuyến mồ hôi & Mạch máu", "Lớp bì", "Bài tiết mồ hôi, nuôi dưỡng da; co/dãn mạch máu & tiết mồ hôi để điều hoà thân nhiệt."),
    ("Thụ quan & Dây thần kinh", "Lớp bì", "Tiếp nhận các kích thích từ môi trường ngoài (nóng, lạnh, đau, xúc giác) và dẫn truyền về não."),
    ("Lớp mỡ dưới da", "Lớp mỡ dưới da", "Chống va đập cơ học, dự trữ năng lượng và cách nhiệt giúp giữ ấm cơ thể."),
]
for idx, (c0, c1, c2) in enumerate(comp_rows, start=1):
    bg_row = WHITE if idx % 2 == 1 else LIGHT_BG
    style_cell(t5.cell(idx, 0), c0, 12.5, True, NAVY, bg_row)
    style_cell(t5.cell(idx, 1), c1, 12.5, True, TEAL, bg_row, PP_ALIGN.CENTER)
    style_cell(t5.cell(idx, 2), c2, 12.5, False, SLATE_DARK, bg_row)


# ==============================================================================
# SLIDE 6: I.2a MỘT SỐ BỆNH VỀ DA (HÌNH 39.2, TR. 161)
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_chrome(s6, "PHẦN I • BỆNH VỀ DA", "2a. Một số bệnh thường gặp về da (Hình 39.2)", 6, badge_bg=CRIMSON)

# Top wide visual frame for Hinh 39.2
add_rect(s6, 0.55, 1.22, 12.23, 2.38, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s6, IMG_HINH_39_2, 1.30, 1.32, 10.70, 2.18)

# 3 Clinical Disease Cards below
diseases = [
    ("a) BỆNH HẮC LÀO", CRIMSON, ROSE_SOFT,
     "Do nấm gây ra",
     "Môi trường nóng, ẩm thuận lợi cho nấm phát triển.",
     "Vùng da tổn thương có dạng hình tròn, đóng vảy; gây ngứa nhiều ở vùng mông, bẹn, nách."),
    ("b) BỆNH LANG BEN", AMBER, AMBER_SOFT,
     "Do nấm gây ra",
     "Môi trường nóng, ẩm; vệ sinh cơ thể kém hoặc dùng chung đồ.",
     "Gây ra các vùng da lốm đốm màu trắng nhạt hơn bình thường, dễ lan rộng khi ra mồ hôi."),
    ("c) MỤN TRỨNG CÁ", PURPLE, PURPLE_SOFT,
     "Bít tắc nang lông & vi khuẩn",
     "Tế bào chết hoặc chất nhờn tiết quá nhiều; phổ biến ở tuổi dậy thì.",
     "Viêm nhiễm tạo nhiều dạng: mụn sẩn, mụn mủ, mụn đầu trắng, mụn đầu đen..."),
]
dw = 3.86
dgap = 0.32
for i, (dt, col, soft, cause, cond, symp) in enumerate(diseases):
    dx = 0.55 + i * (dw + dgap)
    add_rect(s6, dx, 3.78, dw, 3.06, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.05)
    add_rect(s6, dx + 0.12, 3.90, dw - 0.24, 0.44, fill=col, rounded=True, radius=0.20)
    add_text(s6, dx + 0.18, 3.96, dw - 0.36, 0.32, dt, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s6, dx + 0.18, 4.46, dw - 0.36, 2.26, [
        [("• Nguyên nhân: ", True, False, col), (cause, True, False, SLATE_DARK)],
        [("• Điều kiện: ", True, False, NAVY), (cond, False, False, SLATE_DARK)],
        [("• Biểu hiện: ", True, False, NAVY), (symp, False, False, SLATE_DARK)],
    ], size=12.8, line_spacing=1.22, space_after=5)


# ==============================================================================
# SLIDE 7: I.2b CHĂM SÓC, BẢO VỆ VÀ LÀM ĐẸP DA AN TOÀN (TR. 161)
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "PHẦN I • BẢO VỆ DA", "2b. Chăm sóc, bảo vệ và trang điểm da an toàn", 7, badge_bg=EMERALD)

# Left top: 85% vs 5% TikZ bar chart
add_rect(s7, 0.55, 1.24, 6.20, 3.05, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s7, IMG_SKIN_BAR, 0.70, 1.36, 5.90, 2.82)

# Left bottom: Answer Q1 p. 161 (Ve sinh moi truong)
add_rect(s7, 0.55, 4.46, 6.20, 2.38, fill=AMBER_SOFT, border=AMBER, border_pt=1.4, rounded=True, radius=0.06)
add_badge(s7, 0.76, 4.62, 5.78, 0.34, "CÂU 1 (TR. 161): VÌ SAO VỆ SINH MÔI TRƯỜNG CŨNG LÀ BẢO VỆ DA?", bg=AMBER, fg=WHITE, size=10.5)
add_text(s7, 0.76, 5.06, 5.78, 1.66,
         "Vì da tiếp xúc trực tiếp với không khí, nước và các vật dụng xung quanh. Môi trường ô nhiễm, ẩm thấp, nhiều bụi bẩn tạo điều kiện cho nấm và vi khuẩn phát triển, dễ bám lên da và xâm nhập qua vết xây xát gây bệnh ngoài da (hắc lào, lang ben, viêm da...).",
         size=13.5, color=SLATE_DARK, line_spacing=1.26)

# Right: 5 Golden Rules for Skin Care & Safe Makeup (Answering Q2 p.161)
add_rect(s7, 7.00, 1.24, 5.78, 5.60, fill=WHITE, border=EMERALD, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s7, 7.14, 1.38, 5.50, 0.50, fill=EMERALD, rounded=True, radius=0.18)
add_text(s7, 7.25, 1.46, 5.28, 0.34, "5 NGUYÊN TẮC CHĂM SÓC & LÀM ĐẸP DA AN TOÀN", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

rules = [
    ("1", "Vệ sinh cơ thể hằng ngày", "Tắm rửa sạch sẽ, rửa mặt đúng cách, giữ quần áo & đồ dùng cá nhân khô thoáng."),
    ("2", "Tránh làm tổn thương da", "Hạn chế trầy xước, xây xát; sát trùng ngay khi có vết thương hở để ngăn vi khuẩn."),
    ("3", "Chống nắng đúng cách", "Đội mũ, mặc áo chống nắng, dùng kem chống nắng phù hợp; tránh nắng gay gắt."),
    ("4", "Trang điểm an toàn, không lạm dụng", "Không dùng mĩ phẩm không rõ nguồn gốc/chứa nhiều dầu gây bít tắc lỗ chân lông."),
    ("5", "Tẩy trang & làm sạch sau trang điểm", "Luôn tẩy trang kĩ và rửa sạch mặt sau khi trang điểm; không nặn mụn bằng tay bẩn."),
]
for i, (num, rt, rd) in enumerate(rules):
    ry = 2.02 + i * 0.94
    add_rect(s7, 7.20, ry, 5.38, 0.84, fill=MINT_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.10)
    add_oval(s7, 7.34, ry + 0.19, 0.46, 0.46, fill=EMERALD)
    add_text(s7, 7.34, ry + 0.25, 0.46, 0.34, num, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s7, 7.90, ry + 0.06, 4.58, 0.74, [
        [(rt, True, False, NAVY)],
        [(rd, False, False, SLATE_DARK)]
    ], size=12, line_spacing=1.15, space_after=1)


# ==============================================================================
# SLIDE 8: KHẢO SÁT BẢNG 39.1 & I.3 THÀNH TỰU GHÉP DA TRONG Y HỌC (TR. 162, 164)
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "PHẦN I • KHẢO SÁT & Y HỌC HIỆN ĐẠI", "Khảo sát bệnh về da (Bảng 39.1) & Thành tựu ghép da", 8, badge_bg=PURPLE)

# Left: Bang 39.1 survey template + sample
add_rect(s8, 0.55, 1.24, 5.95, 5.58, fill=WHITE, border=TEAL, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s8, 0.70, 1.38, 5.65, 0.48, fill=TEAL, rounded=True, radius=0.18)
add_text(s8, 0.80, 1.44, 5.45, 0.34, "HOẠT ĐỘNG: BẢNG 39.1 – BỆNH VỀ DA (TR. 162)", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s8, 0.75, 1.96, 5.55, 0.52,
         "Khảo sát một số bệnh về da trong trường học hoặc khu dân cư và hoàn thành bảng mẫu sau:",
         size=12.8, italic=True, color=SLATE_MED)

t8 = s8.shapes.add_table(5, 3, Inches(0.75), Inches(2.58), Inches(5.55), Inches(3.22)).table
t8.columns[0].width = Inches(1.50)
t8.columns[1].width = Inches(1.25)
t8.columns[2].width = Inches(2.80)
style_cell(t8.cell(0, 0), "Tên bệnh", 12.5, True, WHITE, NAVY, PP_ALIGN.CENTER)
style_cell(t8.cell(0, 1), "Số người\nmắc", 12, True, WHITE, NAVY, PP_ALIGN.CENTER)
style_cell(t8.cell(0, 2), "Biện pháp phòng chống", 12.5, True, WHITE, NAVY, PP_ALIGN.CENTER)
b39_rows = [
    ("Mụn trứng cá", "(Khảo sát)", "Rửa mặt sạch, không nặn mụn, ăn uống điều độ."),
    ("Lang ben", "(Khảo sát)", "Tắm sạch, mặc đồ thoáng, không dùng chung khăn."),
    ("Hắc lào", "(Khảo sát)", "Giữ da khô ráo, vệ sinh quần áo, khám bác sĩ."),
    ("Viêm da dị ứng", "(Khảo sát)", "Tránh tác nhân dị ứng, vệ sinh nhà cửa sạch sẽ."),
]
for idx, (a, b, c) in enumerate(b39_rows, start=1):
    bg_r = WHITE if idx % 2 == 1 else LIGHT_BG
    style_cell(t8.cell(idx, 0), a, 12, True, NAVY, bg_r)
    style_cell(t8.cell(idx, 1), b, 11.5, False, SLATE_MUTED, bg_r, PP_ALIGN.CENTER)
    style_cell(t8.cell(idx, 2), c, 11.8, False, SLATE_DARK, bg_r)

add_text(s8, 0.75, 5.95, 5.55, 0.72,
         "Gợi ý tổ chức: Chia 4 nhóm khảo sát trong lớp / tổ dân phố và trình bày số liệu thực tế kèm khuyến nghị phòng bệnh.",
         size=12, color=TEAL, bold=True, line_spacing=1.22)

# Right: 3. Thanh tuu ghep da + Em co biet (p. 162 & 164)
add_rect(s8, 6.75, 1.24, 6.03, 5.58, fill=WHITE, border=PURPLE, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s8, 6.90, 1.38, 5.73, 0.48, fill=PURPLE, rounded=True, radius=0.18)
add_text(s8, 7.00, 1.44, 5.53, 0.34, "3. THÀNH TỰU GHÉP DA TRONG Y HỌC", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s8, 6.95, 2.00, 5.63, 1.05, fill=PURPLE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s8, 7.10, 2.08, 5.34, 0.90, [
    [("Khái niệm ghép da: ", True, False, PURPLE),
     ("Lấy một phần da trên cơ thể và di chuyển hoặc cấy ghép đến vùng khác cần che phủ → cứu chữa tổn thương nặng do bỏng, nhiễm trùng da...", False, False, SLATE_DARK)]
], size=12.8, line_spacing=1.2)

add_rect(s8, 6.95, 3.20, 5.63, 1.72, fill=MINT_SOFT, border=EMERALD, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s8, 7.10, 3.28, 5.34, 1.58, [
    [("Thành tựu tại Việt Nam (Bệnh viện Bỏng Quốc gia):", True, False, EMERALD)],
    [("• Nghiên cứu dùng da ếch tươi / đông khô tiệt trùng tia Gamma và trung bì da lợn đông khô độ lạnh sâu để che phủ, điều trị bỏng.", False, False, SLATE_DARK)],
    [("• Ứng dụng công nghệ nuôi cấy nguyên bào sợi (chuyển giao từ Nga, Singapore) nâng cao hiệu quả phục hồi da.", False, False, SLATE_DARK)],
], size=12.3, line_spacing=1.18, space_after=3)

add_rect(s8, 6.95, 5.06, 5.63, 1.56, fill=SKY_SOFT, border=BLUE, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s8, 7.10, 5.14, 5.34, 1.42, [
    [("Cột mốc Nobel Y học 1960 – Peter Medawar:", True, False, BLUE)],
    [("• Chứng minh thải mảnh ghép là hiện tượng miễn dịch chủ động (mảnh ghép như kháng nguyên lạ kích hoạt miễn dịch).", False, False, SLATE_DARK)],
    [("• Đặt nền móng cho phẫu thuật ghép tạng & liệu pháp chống thải ghép hiện đại.", False, False, SLATE_DARK)],
], size=12.3, line_spacing=1.18, space_after=3)


# ==============================================================================
# SLIDE 9: SECTION DIVIDER — PHẦN II: ĐIỀU HOÀ THÂN NHIỆT Ở NGƯỜI
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
set_bg(s9, NAVY)
add_oval(s9, -1.4, -1.4, 4.0, 4.0, fill=NAVY_CARD)
add_oval(s9, 10.6, 4.6, 4.0, 4.0, fill=NAVY_CARD)
add_rect(s9, 0, 0, 13.333, 0.10, fill=CRIMSON)

add_badge(s9, 5.00, 1.65, 3.33, 0.42, "PHẦN II  •  TRANG 162 – 164", bg=CRIMSON, fg=WHITE, size=12)
add_text(s9, 1.0, 2.32, 11.333, 1.15, "ĐIỀU HOÀ THÂN NHIỆT Ở NGƯỜI", size=42, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s9, 5.4, 3.60, 2.53, 0.06, fill=TEAL_BRIGHT)
add_text(s9, 1.8, 3.92, 9.733, 0.85,
         "Khám phá thân nhiệt, cách đo nhiệt kế điện tử, cơ chế điều hoà thân nhiệt\nvà kĩ năng phòng chống, sơ cứu cảm nóng – cảm lạnh.",
         size=17.5, color=SKY_SOFT, align=PP_ALIGN.CENTER, line_spacing=1.35)

p2_topics = ["1. Khái niệm & Đo thân nhiệt", "2. Cơ chế điều hoà thân nhiệt", "3. Chống nóng, lạnh & Sơ cứu"]
for i, pt in enumerate(p2_topics):
    add_badge(s9, 1.45 + i * 3.55, 5.30, 3.30, 0.50, pt, bg=NAVY_CARD, fg=TEAL_BRIGHT, size=13, radius=0.35)


# ==============================================================================
# SLIDE 10: II.1 KHÁI NIỆM THÂN NHIỆT & THANG ĐO SINH LÍ (TR. 162)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "PHẦN II • ĐIỀU HOÀ THÂN NHIỆT", "1. Khái niệm thân nhiệt ở người", 10, badge_bg=CRIMSON)

# Top definition
add_rect(s10, 0.55, 1.22, 12.23, 0.92, fill=SKY_SOFT, border=TEAL, border_pt=1.5, rounded=True, radius=0.08)
add_rect(s10, 0.55, 1.22, 0.14, 0.92, fill=TEAL)
add_rich_paragraphs(s10, 0.85, 1.38, 11.75, 0.65, [
    [("KHÁI NIỆM:  ", True, False, NAVY),
     ("Thân nhiệt ", True, False, CRIMSON),
     ("là nhiệt độ của cơ thể. Ở người bình thường, thân nhiệt duy trì khoảng ", False, False, SLATE_DARK),
     ("37\u00a0°C", True, False, EMERALD),
     (" và dao động không quá ", False, False, SLATE_DARK),
     ("0,5\u00a0°C", True, False, EMERALD), (".", False, False, SLATE_DARK)]
], size=15.0, line_spacing=1.22)

# Left: Crisp TikZ thermal spectrum & organ gradient
add_rect(s10, 0.55, 2.32, 7.65, 4.50, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s10, IMG_TEMP_BAR, 0.72, 2.46, 7.30, 4.22)

# Right: 3 Concise Clinical Insights
facts = [
    ("Phân bố nhiệt độ cơ thể", TEAL, SKY_SOFT,
     "Mỗi vùng cơ thể có nhiệt độ khác nhau: cao nhất ở GAN (nơi trao đổi chất mạnh nhất), rồi đến MÁU và thấp nhất ở DA."),
    ("Mức bình thường (~37 °C)", EMERALD, MINT_SOFT,
     "Ổn định trong khoảng 36,5 °C – 37,5 °C bất kể thời tiết ngoài trời nóng hay lạnh, giúp các enzyme hoạt động tối ưu."),
    ("Cảnh báo bất thường", CRIMSON, ROSE_SOFT,
     "Thân nhiệt dưới 35 °C (hạ thân nhiệt) hoặc trên 38 °C (sốt) có thể làm rối loạn tim, hệ thần kinh và nhiều cơ quan."),
]
for i, (ft, col, soft, fd) in enumerate(facts):
    fy = 2.32 + i * 1.54
    add_rect(s10, 8.42, fy, 4.36, 1.40, fill=soft, border=col, border_pt=1.3, rounded=True, radius=0.08)
    add_text(s10, 8.58, fy + 0.10, 4.04, 0.34, ft, size=13.5, bold=True, color=col)
    add_text(s10, 8.58, fy + 0.44, 4.04, 0.88, fd, size=12.5, color=SLATE_DARK, line_spacing=1.2)


# ==============================================================================
# SLIDE 11: THỰC HÀNH ĐO THÂN NHIỆT BẰNG NHIỆT KẾ ĐIỆN TỬ (TR. 162)
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_chrome(s11, "THỰC HÀNH • TRANG 162", "Đo thân nhiệt bằng nhiệt kế điện tử", 11, badge_bg=EMERALD)

# Preparation strip
add_rect(s11, 0.55, 1.22, 12.23, 0.62, fill=MINT_SOFT, border=EMERALD, border_pt=1.3, rounded=True, radius=0.14)
add_rich_paragraphs(s11, 0.80, 1.34, 11.75, 0.40, [
    [("CHUẨN BỊ DỤNG CỤ:  ", True, False, EMERALD),
     ("Nhiệt kế điện tử (đo trán hoặc đo tai / nách)   •   Bông y tế sạch (kèm cồn sát khuẩn nhẹ nếu có).", False, False, SLATE_DARK)]
], size=14.5)

# 4-Step Horizontal Process Cards
steps = [
    ("BƯỚC 1", "Vệ sinh & Khởi động", TEAL,
     "Dùng bông y tế lau sạch đầu nhiệt kế để đảm bảo vệ sinh, sau đó ấn nút bật nhiệt kế."),
    ("BƯỚC 2", "Đặt vào vị trí đo", BLUE,
     "Đưa đầu nhiệt kế vào đúng vị trí cần đo (trán, tai...) rồi ấn nút bật đo một lần nữa."),
    ("BƯỚC 3", "Chờ & Đọc kết quả", AMBER,
     "Đợi từ 3 đến 5 giây cho đến khi có tiếng bíp báo hiệu, đọc giá trị thân nhiệt trên màn hình."),
    ("BƯỚC 4", "Tắt & Bảo quản", EMERALD,
     "Tắt nhiệt kế, dùng bông y tế lau sạch đầu đo và cất thiết bị vào đúng nơi quy định."),
]
stw = 2.86
stgap = 0.26
for i, (st_lbl, st_title, col, st_desc) in enumerate(steps):
    sx = 0.55 + i * (stw + stgap)
    add_rect(s11, sx, 2.04, stw, 2.70, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.06)
    add_rect(s11, sx + 0.14, 2.18, stw - 0.28, 0.44, fill=col, rounded=True, radius=0.22)
    add_text(s11, sx + 0.18, 2.24, stw - 0.36, 0.32, st_lbl, size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s11, sx + 0.18, 2.74, stw - 0.36, 0.42, st_title, size=14, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    add_text(s11, sx + 0.18, 3.22, stw - 0.36, 1.38, st_desc, size=13, color=SLATE_DARK, line_spacing=1.24)

# Bottom dual card answering practice questions
add_rect(s11, 0.55, 4.96, 5.95, 1.88, fill=SKY_SOFT, border=BLUE, border_pt=1.3, rounded=True, radius=0.08)
add_rich_paragraphs(s11, 0.78, 5.08, 5.50, 1.66, [
    [("1. Nhận xét giá trị đo thân nhiệt bản thân:", True, False, BLUE)],
    [("• Nếu kết quả trong khoảng 36,5 °C – 37,5 °C → Thân nhiệt bình thường, sức khoẻ ổn định.", False, False, SLATE_DARK)],
    [("• Nếu > 37,5 °C (sốt nhẹ / sốt cao) hoặc < 36 °C (nhiễm lạnh) → Cần theo dõi và thông báo cho người lớn / y tế.", False, False, SLATE_DARK)],
], size=13, line_spacing=1.22, space_after=4)

add_rect(s11, 6.83, 4.96, 5.95, 1.88, fill=AMBER_SOFT, border=AMBER, border_pt=1.3, rounded=True, radius=0.08)
add_rich_paragraphs(s11, 7.06, 5.08, 5.50, 1.66, [
    [("2. Ý nghĩa của việc đo thân nhiệt:", True, False, AMBER)],
    [("• Giúp đánh giá nhanh tình trạng sức khoẻ của cơ thể.", False, False, SLATE_DARK)],
    [("• Phát hiện sớm dấu hiệu bất thường (sốt, nhiễm trùng, hạ thân nhiệt) để có biện pháp chăm sóc, điều trị kịp thời.", False, False, SLATE_DARK)],
], size=13, line_spacing=1.22, space_after=4)


# ==============================================================================
# SLIDE 12: II.2 VAI TRÒ & HÌNH 39.3 DA ĐIỀU HOÀ THÂN NHIỆT (TR. 162–163)
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
add_chrome(s12, "PHẦN II • ĐIỀU HOÀ THÂN NHIỆT", "2. Vai trò & Cơ chế da tham gia điều hoà thân nhiệt", 12, badge_bg=CRIMSON)

# Top role strip
add_rect(s12, 0.55, 1.20, 12.23, 0.94, fill=ROSE_SOFT, border=CRIMSON, border_pt=1.4, rounded=True, radius=0.08)
add_rich_paragraphs(s12, 0.80, 1.28, 11.75, 0.78, [
    [("VAI TRÒ DUY TRÌ THÂN NHIỆT ỔN ĐỊNH:  ", True, False, CRIMSON),
     ("Giúp các quá trình sống trong cơ thể diễn ra bình thường ngay cả khi nhiệt độ môi trường thay đổi. Nếu thân nhiệt ", False, False, SLATE_DARK),
     ("< 35 °C hoặc > 38 °C", True, False, CRIMSON),
     (", tim, hệ thần kinh và các cơ quan khác có thể bị rối loạn.", False, False, SLATE_DARK)]
], size=14.5, line_spacing=1.24)

# Center crisp Hinh 39.3
add_rect(s12, 0.55, 2.30, 12.23, 3.62, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s12, IMG_HINH_39_3, 1.15, 2.40, 11.00, 3.05)
add_badge(s12, 4.05, 5.50, 5.23, 0.32, "Hình 39.3. Da tham gia điều hoà thân nhiệt (SGK tr. 163)", bg=NAVY, fg=WHITE, size=11)

# Bottom quick contrast strip
add_rect(s12, 0.55, 6.08, 5.95, 0.78, fill=ROSE_SOFT, border=CRIMSON, border_pt=1.2, rounded=True, radius=0.12)
add_text(s12, 0.75, 6.16, 5.55, 0.62,
         "a) TRỜI NÓNG: Mao mạch dãn + Tuyến mồ hôi tăng tiết + Cơ chân lông dãn → TĂNG TOẢ NHIỆT",
         size=12.8, bold=True, color=CRIMSON, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

add_rect(s12, 6.83, 6.08, 5.95, 0.78, fill=SKY_SOFT, border=BLUE, border_pt=1.2, rounded=True, radius=0.12)
add_text(s12, 7.03, 6.16, 5.55, 0.62,
         "b) TRỜI LẠNH: Mao mạch co + Không tiết mồ hôi + Cơ chân lông co + Run → GIẢM TOẢ, TĂNG SINH NHIỆT",
         size=12.8, bold=True, color=BLUE, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)


# ==============================================================================
# SLIDE 13: SO SÁNH CƠ CHẾ & VAI TRÒ CỦA DA – HỆ THẦN KINH (CÂU HỎI TR. 163)
# ==============================================================================
s13 = prs.slides.add_slide(BLANK)
add_chrome(s13, "PHẦN II • PHÂN TÍCH CƠ CHẾ (TR. 163)", "Vai trò của Da và Hệ thần kinh trong điều hoà thân nhiệt", 13, badge_bg=PURPLE)

# Comparison table
t13 = s13.shapes.add_table(6, 3, Inches(0.55), Inches(1.24), Inches(12.23), Inches(3.75)).table
t13.columns[0].width = Inches(2.73)
t13.columns[1].width = Inches(4.75)
t13.columns[2].width = Inches(4.75)

style_cell(t13.cell(0, 0), "Bộ phận / Phản ứng", 13.5, True, WHITE, NAVY, PP_ALIGN.CENTER)
style_cell(t13.cell(0, 1), "Khi trời NÓNG / Thân nhiệt tăng", 13.5, True, WHITE, CRIMSON, PP_ALIGN.CENTER)
style_cell(t13.cell(0, 2), "Khi trời LẠNH / Thân nhiệt giảm", 13.5, True, WHITE, BLUE, PP_ALIGN.CENTER)

mech_rows = [
    ("Mao mạch dưới da", "Dãn rộng → tăng lưu lượng máu tới da, da ửng hồng.", "Co lại → giảm lưu lượng máu qua da, hạn chế mất nhiệt."),
    ("Tuyến mồ hôi", "Tăng tiết mồ hôi → mồ hôi bay hơi mang theo nhiệt.", "Không tiết (hoặc giảm tối đa) tiết mồ hôi."),
    ("Cơ co chân lông", "Dãn ra → lông nằm sát mặt da, dễ thoát nhiệt.", "Co lại → dựng chân lông (sởn gai ốc), giữ lớp khí ấm."),
    ("Hoạt động cơ bắp", "Hạn chế sinh nhiệt thừa.", "Cơ co dãn liên tục gây phản xạ RUN → tăng phân giải chất tạo nhiệt."),
    ("Kết quả điều hoà", "TĂNG TOẢ NHIỆT → Hạ thân nhiệt về mức 37 °C.", "GIẢM TOẢ NHIỆT & TĂNG SINH NHIỆT → Giữ ấm ở mức 37 °C."),
]
for idx, (m0, m1, m2) in enumerate(mech_rows, start=1):
    is_last = (idx == 5)
    style_cell(t13.cell(idx, 0), m0, 12.8, True, NAVY, LIGHT_BG if not is_last else AMBER_SOFT)
    style_cell(t13.cell(idx, 1), m1, 12.8, is_last, CRIMSON if is_last else SLATE_DARK, WHITE if idx % 2 == 1 else ROSE_SOFT)
    style_cell(t13.cell(idx, 2), m2, 12.8, is_last, BLUE if is_last else SLATE_DARK, WHITE if idx % 2 == 1 else SKY_SOFT)

# Bottom two role cards: Da vs He than kinh
add_rect(s13, 0.55, 5.20, 5.95, 1.64, fill=MINT_SOFT, border=EMERALD, border_pt=1.5, rounded=True, radius=0.08)
add_rich_paragraphs(s13, 0.78, 5.30, 5.50, 1.44, [
    [("VAI TRÒ CỦA DA — Quan trọng nhất trong thực hiện điều hoà:", True, False, EMERALD)],
    [("Da là cơ quan trực tiếp thực hiện toả nhiệt hoặc giữ nhiệt thông qua 3 cơ chế phối hợp: co/dãn mao mạch dưới da, tiết mồ hôi và co/dãn cơ chân lông.", False, False, SLATE_DARK)]
], size=13.2, line_spacing=1.22, space_after=4)

add_rect(s13, 6.83, 5.20, 5.95, 1.64, fill=PURPLE_SOFT, border=PURPLE, border_pt=1.5, rounded=True, radius=0.08)
add_rich_paragraphs(s13, 7.06, 5.30, 5.50, 1.44, [
    [("VAI TRÒ CỦA HỆ THẦN KINH — Giữ vai trò CHỦ ĐẠO:", True, False, PURPLE)],
    [("Mọi đáp ứng (run, co/dãn mạch máu, tăng/giảm tiết mồ hôi, co/dãn cơ chân lông) đều là các phản xạ do não bộ tiếp nhận tín hiệu và điều khiển.", False, False, SLATE_DARK)]
], size=13.2, line_spacing=1.22, space_after=4)


# ==============================================================================
# SLIDE 14: II.3a PHƯƠNG PHÁP PHÒNG CHỐNG NÓNG, LẠNH (TR. 163)
# ==============================================================================
s14 = prs.slides.add_slide(BLANK)
add_chrome(s14, "PHẦN II • CHỐNG NÓNG, LẠNH", "3a. Phương pháp phòng chống nóng, lạnh cho cơ thể", 14, badge_bg=TEAL)

# Left top: Chong nong
add_rect(s14, 0.55, 1.24, 6.20, 2.15, fill=ROSE_SOFT, border=CRIMSON, border_pt=1.4, rounded=True, radius=0.06)
add_badge(s14, 0.76, 1.38, 2.70, 0.34, "KHI TRỜI NẮNG NÓNG", bg=CRIMSON, fg=WHITE, size=11)
add_rich_paragraphs(s14, 0.76, 1.80, 5.78, 1.50, [
    [("• Giữ cơ thể mát mẻ; đội mũ, nón khi làm việc ngoài trời; không chơi thể thao dưới ánh nắng trực tiếp.", False, False, SLATE_DARK)],
    [("• Lưu ý quan trọng: ", True, False, CRIMSON),
     ("Sau khi vận động mạnh, ra nhiều mồ hôi KHÔNG NÊN tắm ngay hay ngồi trước quạt / nơi gió mạnh (dễ gây đột ngột co mạch, cảm lạnh).", False, False, SLATE_DARK)],
], size=13, line_spacing=1.2, space_after=4)

# Left middle: Chong lanh
add_rect(s14, 0.55, 3.55, 6.20, 1.75, fill=SKY_SOFT, border=BLUE, border_pt=1.4, rounded=True, radius=0.06)
add_badge(s14, 0.76, 3.69, 2.70, 0.34, "KHI TRỜI LẠNH", bg=BLUE, fg=WHITE, size=11)
add_rich_paragraphs(s14, 0.76, 4.10, 5.78, 1.12, [
    [("• Mặc đủ ấm, giữ ấm cơ thể đặc biệt là các vùng dễ mất nhiệt: ", False, False, SLATE_DARK),
     ("ngực, cổ, chân, tay", True, False, BLUE), (".", False, False, SLATE_DARK)],
    [("• Tránh ở lâu ngoài gió lạnh, ăn uống đủ chất và dùng nước ấm.", False, False, SLATE_DARK)],
], size=13, line_spacing=1.2, space_after=4)

# Left bottom: Tap the duc
add_rect(s14, 0.55, 5.46, 6.20, 1.36, fill=MINT_SOFT, border=EMERALD, border_pt=1.4, rounded=True, radius=0.06)
add_rich_paragraphs(s14, 0.76, 5.58, 5.78, 1.14, [
    [("RÈN LUYỆN THỂ DỤC THỂ THAO THƯỜNG XUYÊN:", True, False, EMERALD)],
    [("Giúp tăng cường tuần hoàn máu, nâng cao sức đề kháng và khả năng thích nghi chống nóng, chống lạnh của cơ thể.", False, False, SLATE_DARK)],
], size=13, line_spacing=1.22, space_after=3)

# Right panel: Answering SGK classification question p.163
add_rect(s14, 7.00, 1.24, 5.78, 5.58, fill=WHITE, border=AMBER, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s14, 7.14, 1.38, 5.50, 0.50, fill=AMBER, rounded=True, radius=0.18)
add_text(s14, 7.24, 1.46, 5.30, 0.34, "THẢO LUẬN (TR. 163): PHÂN LOẠI CÁC HOẠT ĐỘNG", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s14, 7.22, 1.98, 5.34, 0.72,
         "Xếp 6 hoạt động: trồng cây xanh, chống nóng cho nhà ở, sử dụng quạt, mặc áo ấm, luyện tập thể dục thể thao, dùng điều hoà hai chiều:",
         size=12.5, italic=True, color=SLATE_MED, line_spacing=1.2)

cls_cards = [
    ("VAI TRÒ CHỐNG NÓNG", CRIMSON, ROSE_SOFT,
     "• Trồng cây xanh (tạo bóng mát, giảm bức xạ nhiệt)\n• Chống nóng cho nhà ở   • Sử dụng quạt"),
    ("VAI TRÒ CHỐNG LẠNH", BLUE, SKY_SOFT,
     "• Mặc áo ấm (giữ nhiệt, hạn chế toả nhiệt ra môi trường)"),
    ("VAI TRÒ CẢ CHỐNG NÓNG & CHỐNG LẠNH", EMERALD, MINT_SOFT,
     "• Luyện tập thể dục, thể thao (nâng cao khả năng điều hoà thân nhiệt)\n• Sử dụng điều hoà hai chiều (làm mát mùa hè, sưởi ấm mùa đông)"),
]
cy_cur = 2.82
for title_c, col, soft, body_c in cls_cards:
    ch_box = 1.24 if "Mặc áo ấm" not in body_c else 0.96
    add_rect(s14, 7.20, cy_cur, 5.38, ch_box, fill=soft, border=col, border_pt=1.2, rounded=True, radius=0.08)
    add_text(s14, 7.36, cy_cur + 0.08, 5.06, 0.30, title_c, size=12.2, bold=True, color=col)
    add_text(s14, 7.36, cy_cur + 0.38, 5.06, ch_box - 0.44, body_c, size=12.5, color=SLATE_DARK, line_spacing=1.2)
    cy_cur += ch_box + 0.16


# ==============================================================================
# SLIDE 15: II.3b PHÒNG CHỐNG CẢM NÓNG & CẢM LẠNH (TR. 164)
# ==============================================================================
s15 = prs.slides.add_slide(BLANK)
add_chrome(s15, "PHẦN II • PHÒNG BỆNH", "3b. Phòng chống cảm nóng và cảm lạnh", 15, badge_bg=CRIMSON)

# Left: CAM NONG (Say nang)
add_rect(s15, 0.55, 1.26, 5.95, 5.56, fill=WHITE, border=CRIMSON, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s15, 0.70, 1.40, 5.65, 0.54, fill=CRIMSON, rounded=True, radius=0.18)
add_text(s15, 0.80, 1.48, 5.45, 0.38, "CẢM NÓNG (SAY NẮNG)", size=16.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s15, 0.78, 2.12, 5.48, 1.56, fill=ROSE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s15, 0.94, 2.20, 5.16, 1.40, [
    [("NGUYÊN NHÂN:", True, False, CRIMSON)],
    [("Khi ở ngoài trời nắng quá lâu, ", False, False, SLATE_DARK),
     ("trung tâm điều hoà thân nhiệt (ở vùng gáy)", True, False, CRIMSON),
     (" bị tác động mạnh gây rối loạn điều hoà thân nhiệt, dẫn đến say nắng / cảm nóng.", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.24, space_after=4)

add_rect(s15, 0.78, 3.86, 5.48, 2.74, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s15, 0.94, 3.96, 5.16, 2.54, [
    [("BIỆN PHÁP PHÒNG CHỐNG:", True, False, NAVY)],
    [("• Che nắng cẩn thận (mũ rộng vành, áo chống nắng, ô...).", False, False, SLATE_DARK)],
    [("• Tránh để ánh nắng chiếu trực tiếp vào vùng sau gáy.", True, False, CRIMSON)],
    [("• Uống đủ nước (nước lọc, nước điện giải) bù lượng mồ hôi mất đi.", False, False, SLATE_DARK)],
    [("• Hạn chế ra ngoài trời vào khung giờ nắng gắt (11h – 15h).", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.24, space_after=5)

# Right: CAM LANH
add_rect(s15, 6.83, 1.26, 5.95, 5.56, fill=WHITE, border=BLUE, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s15, 6.98, 1.40, 5.65, 0.54, fill=BLUE, rounded=True, radius=0.18)
add_text(s15, 7.08, 1.48, 5.45, 0.38, "CẢM LẠNH", size=16.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s15, 7.06, 2.12, 5.48, 1.56, fill=SKY_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s15, 7.22, 2.20, 5.16, 1.40, [
    [("NGUYÊN NHÂN:", True, False, BLUE)],
    [("Xảy ra khi trời mưa, lạnh hoặc thời tiết thay đổi đột ngột khiến sức đề kháng giảm. Tác nhân gây bệnh trực tiếp là ", False, False, SLATE_DARK),
     ("virus gây bệnh ở đường hô hấp", True, False, BLUE), (".", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.24, space_after=4)

add_rect(s15, 7.06, 3.86, 5.48, 2.74, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s15, 7.22, 3.96, 5.16, 2.54, [
    [("BIỆN PHÁP PHÒNG CHỐNG:", True, False, NAVY)],
    [("• Vệ sinh mũi, miệng sạch sẽ hằng ngày; rửa tay bằng xà phòng.", False, False, SLATE_DARK)],
    [("• Súc họng bằng nước muối sinh lí 2 đến 4 lần/ngày.", True, False, BLUE)],
    [("• Uống nước ấm, giữ ấm cơ thể (cổ, ngực, bàn chân, bàn tay).", False, False, SLATE_DARK)],
    [("• Tránh dầm mưa, tránh gió lùa; bổ sung dinh dưỡng & vitamin\u00a0C.", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.24, space_after=5)


# ==============================================================================
# SLIDE 16: THẢO LUẬN NHÓM — SƠ CỨU KHI BỊ CẢM NÓNG / CẢM LẠNH (TR. 164)
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
add_chrome(s16, "THẢO LUẬN NHÓM • KĨ NĂNG SƠ CỨU (TR. 164)", "Xử lí tình huống khi gặp người bị say nắng và cảm lạnh", 16, badge_bg=AMBER)

# Left: So cuu SAY NANG (Cam nong)
add_rect(s16, 0.55, 1.24, 5.95, 5.05, fill=WHITE, border=CRIMSON, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s16, 0.70, 1.38, 5.65, 0.48, fill=CRIMSON, rounded=True, radius=0.18)
add_text(s16, 0.80, 1.44, 5.45, 0.34, "TÌNH HUỐNG 1: SƠ CỨU NGƯỜI BỊ SAY NẮNG", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

fa_hot = [
    ("B1", "Đưa ngay nạn nhân vào chỗ râm mát, thoáng gió; nới lỏng hoặc cởi bớt quần áo chật."),
    ("B2", "Hạ thân nhiệt từ từ: quạt mát, chườm khăn mát / lau nước mát ở trán, gáy, nách, bẹn."),
    ("B3", "Nếu nạn nhân tỉnh táo: cho uống từ từ nước mát pha oresol hoặc nước chanh muối."),
    ("B4", "Nếu có dấu hiệu nặng (sốt > 39 °C, li bì, co giật, ngất): gọi cấp cứu 115 / đưa tới cơ sở y tế ngay."),
]
for i, (st, tx) in enumerate(fa_hot):
    y = 2.02 + i * 1.04
    add_rect(s16, 0.78, y, 5.48, 0.92, fill=ROSE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.10)
    add_badge(s16, 0.92, y + 0.24, 0.62, 0.42, st, bg=CRIMSON, fg=WHITE, size=12)
    add_text(s16, 1.66, y + 0.08, 4.48, 0.76, tx, size=12.6, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

# Right: Xu li CAM LANH
add_rect(s16, 6.83, 1.24, 5.95, 5.05, fill=WHITE, border=BLUE, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s16, 6.98, 1.38, 5.65, 0.48, fill=BLUE, rounded=True, radius=0.18)
add_text(s16, 7.08, 1.44, 5.45, 0.34, "TÌNH HUỐNG 2: XỬ LÍ NGƯỜI BỊ CẢM LẠNH", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

fa_cold = [
    ("B1", "Đưa vào phòng kín gió, ấm áp; thay ngay quần áo ẩm ướt, đắp chăn giữ ấm cơ thể."),
    ("B2", "Cho uống nước ấm (trà gừng mật ong, nước ấm), ăn cháo nóng dễ tiêu hoá."),
    ("B3", "Nhỏ mũi, súc họng bằng nước muối sinh lí; theo dõi thân nhiệt thường xuyên bằng nhiệt kế."),
    ("B4", "Nghỉ ngơi đầy đủ; nếu sốt cao kéo dài, khó thở hoặc ho nặng cần đến bác sĩ thăm khám."),
]
for i, (st, tx) in enumerate(fa_cold):
    y = 2.02 + i * 1.04
    add_rect(s16, 7.06, y, 5.48, 0.92, fill=SKY_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.10)
    add_badge(s16, 7.20, y + 0.24, 0.62, 0.42, st, bg=BLUE, fg=WHITE, size=12)
    add_text(s16, 7.94, y + 0.08, 4.48, 0.76, tx, size=12.6, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

# Bottom safety reminder
add_rect(s16, 0.55, 6.44, 12.23, 0.44, fill=AMBER_SOFT, border=AMBER, border_pt=1.2, rounded=True, radius=0.25)
add_text(s16, 0.80, 6.50, 11.73, 0.32,
         "Lưu ý an toàn: Không dùng nước quá lạnh (đá cục trực tiếp) khi hạ sốt/say nắng và không tự ý dùng thuốc kháng sinh khi bị cảm lạnh do virus.",
         size=12.2, bold=True, color=NAVY, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 17: TỔNG KẾT BÀI HỌC (EM ĐÃ HỌC & EM CÓ THỂ — TR. 164)
# ==============================================================================
s17 = prs.slides.add_slide(BLANK)
add_chrome(s17, "TỔNG KẾT BÀI HỌC", "Em đã học & Em có thể vận dụng (SGK tr. 164)", 17, badge_bg=NAVY)

# Left: EM DA HOC
add_rect(s17, 0.55, 1.28, 6.65, 5.52, fill=WHITE, border=TEAL, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s17, 0.70, 1.42, 6.35, 0.54, fill=TEAL, rounded=True, radius=0.18)
add_text(s17, 0.80, 1.50, 6.15, 0.38, "EM ĐÃ HỌC", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

learned39 = [
    ("1", "Cấu tạo & Chức năng của da",
     "Da gồm lớp biểu bì (tầng sừng, tầng tế bào sống) giúp bảo vệ; lớp bì thực hiện cảm giác, bài tiết, điều hoà thân nhiệt; trong cùng là lớp mỡ dưới da."),
    ("2", "Bảo vệ da & Phòng bệnh",
     "Cần giữ vệ sinh cơ thể, tránh để xây xát da, giữ gìn vệ sinh nơi ở để bảo vệ cơ thể không mắc các bệnh về da và bệnh do vi sinh vật xâm nhập."),
    ("3", "Điều hoà thân nhiệt ổn định",
     "Thân nhiệt của người được duy trì ổn định nhờ các cơ chế điều hoà thân nhiệt, trong đó da và hệ thần kinh giữ vai trò quan trọng."),
]
for i, (num, hdr, body) in enumerate(learned39):
    ly = 2.12 + i * 1.52
    add_rect(s17, 0.78, ly, 6.18, 1.38, fill=SKY_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
    add_oval(s17, 0.94, ly + 0.40, 0.56, 0.56, fill=TEAL)
    add_text(s17, 0.94, ly + 0.48, 0.56, 0.38, num, size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s17, 1.64, ly + 0.10, 5.18, 1.20, [
        [(hdr, True, False, NAVY)],
        [(body, False, False, SLATE_DARK)]
    ], size=12.8, line_spacing=1.18, space_after=2)

# Right: EM CO THE
add_rect(s17, 7.45, 1.28, 5.33, 5.52, fill=WHITE, border=CRIMSON, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s17, 7.60, 1.42, 5.03, 0.54, fill=CRIMSON, rounded=True, radius=0.18)
add_text(s17, 7.70, 1.50, 4.83, 0.38, "EM CÓ THỂ", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

can39 = [
    ("01", "Chăm sóc & Làm đẹp da an toàn",
     "Thực hiện các việc làm hằng ngày để bảo vệ, chăm sóc, làm đẹp cho da và trang điểm an toàn, khoa học."),
    ("02", "Phòng chống nóng lạnh & cảm",
     "Thực hiện được một số phương pháp chống nóng, chống lạnh cho cơ thể; phòng chống và xử lí ban đầu khi bị cảm nóng, cảm lạnh."),
]
for i, (num, hdr, body) in enumerate(can39):
    cy = 2.22 + i * 2.15
    add_rect(s17, 7.68, cy, 4.86, 1.92, fill=ROSE_SOFT, border=CRIMSON, border_pt=1.1, rounded=True, radius=0.10)
    add_badge(s17, 7.86, cy + 0.18, 0.70, 0.34, num, bg=CRIMSON, fg=WHITE, size=12)
    add_text(s17, 8.68, cy + 0.18, 3.74, 0.36, hdr, size=14, bold=True, color=CRIMSON)
    add_text(s17, 7.86, cy + 0.68, 4.50, 1.10, body, size=13.5, color=SLATE_DARK, line_spacing=1.28)


# ==============================================================================
# SLIDE 18: SECTION DIVIDER — LUYỆN TẬP & CỦNG CỐ
# ==============================================================================
s18 = prs.slides.add_slide(BLANK)
set_bg(s18, NAVY)
add_oval(s18, -1.5, -1.5, 4.2, 4.2, fill=NAVY_CARD)
add_oval(s18, 10.6, 4.6, 4.0, 4.0, fill=NAVY_CARD)
add_rect(s18, 0, 0, 13.333, 0.10, fill=AMBER_BRIGHT)

add_badge(s18, 4.75, 1.65, 3.83, 0.44, "LUYỆN TẬP  •  CỦNG CỐ KIẾN THỨC", bg=AMBER, fg=WHITE, size=12.5)
add_text(s18, 1.0, 2.35, 11.333, 1.15, "THỬ TÀI BÁC SĨ NHÍ", size=44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s18, 5.4, 3.65, 2.53, 0.06, fill=TEAL_BRIGHT)
add_text(s18, 1.8, 3.95, 9.733, 0.85,
         "Trả lời nhanh 4 câu hỏi trắc nghiệm để kiểm tra kiến thức trọng tâm\nBài 39: Da và điều hoà thân nhiệt ở người!",
         size=18, color=SKY_SOFT, align=PP_ALIGN.CENTER, line_spacing=1.35)

q_pills = ["Cấu tạo 3 lớp da", "Bảo vệ & Bệnh về da", "Điều hoà thân nhiệt", "Cảm nóng – Cảm lạnh"]
for i, qp in enumerate(q_pills):
    add_badge(s18, 1.32 + i * 2.75, 5.35, 2.45, 0.48, qp, bg=NAVY_CARD, fg=TEAL_BRIGHT, size=12.5, radius=0.35)


# ==============================================================================
# SLIDES 19 – 22: 4 CÂU HỎI TRẮC NGHIỆM CỦNG CỐ
# ==============================================================================
quiz39 = [
    (19, "CÂU HỎI 1 / 4",
     "Tuyến mồ hôi, tuyến nhờn, thụ quan và hệ thống mao mạch máu tập trung chủ yếu ở lớp nào của da?",
     [("A", "Tầng sừng của lớp biểu bì."),
      ("B", "Lớp bì."),
      ("C", "Lớp mỡ dưới da."),
      ("D", "Tầng tế bào sống.")],
     1,
     "Lớp bì (nằm giữa) chứa thụ quan, tuyến nhờn, tuyến mồ hôi, cơ co chân lông, bao lông, dây thần kinh và mạch máu."),
    (20, "CÂU HỎI 2 / 4",
     "Theo SGK, da sạch có khả năng diệt đến khoảng bao nhiêu phần trăm vi khuẩn bám trên da?",
     [("A", "Khoảng 5%."),
      ("B", "Khoảng 25%."),
      ("C", "Khoảng 50%."),
      ("D", "Khoảng 85%.")],
     3,
     "Da sạch diệt đến 85% vi khuẩn bám trên da, trong khi da bẩn chỉ diệt được khoảng 5% → vệ sinh da sạch sẽ cực kì quan trọng."),
    (21, "CÂU HỎI 3 / 4",
     "Khi trời lạnh, cơ thể người có phản ứng điều hoà thân nhiệt nào sau đây để hạn chế toả nhiệt?",
     [("A", "Mao mạch dưới da dãn, tăng tiết mồ hôi."),
      ("B", "Mao mạch dưới da co, không tiết mồ hôi, cơ chân lông co."),
      ("C", "Cơ chân lông dãn, tăng toả nhiệt qua da."),
      ("D", "Giảm hoàn toàn quá trình phân giải chất ở tế bào.")],
     1,
     "Khi trời lạnh: mao mạch dưới da co, không tiết mồ hôi, cơ chân lông co để giảm toả nhiệt; kèm phản xạ run tăng sinh nhiệt."),
    (22, "CÂU HỎI 4 / 4",
     "Phát biểu nào sau đây ĐÚNG về nguyên nhân gây cảm nóng (say nắng) và cảm lạnh?",
     [("A", "Cả cảm nóng và cảm lạnh đều do nấm kí sinh trên da gây ra."),
      ("B", "Cảm lạnh xảy ra do trung tâm điều hoà ở vùng gáy bị nắng chiếu trực tiếp."),
      ("C", "Cảm nóng do nắng tác động vào vùng gáy; cảm lạnh do virus đường hô hấp."),
      ("D", "Thân nhiệt cao nhất ở da và thấp nhất ở gan.")],
     2,
     "Cảm nóng do nắng tác động vào trung tâm điều hoà ở vùng gáy; cảm lạnh do virus đường hô hấp khi trời lạnh đột ngột."),
]

for pnum, qtag, qtext, opts, correct_idx, explain in quiz39:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"LUYỆN TẬP  •  {qtag}", "Trắc nghiệm củng cố kiến thức", pnum, badge_bg=AMBER)

    add_rect(sq, 0.55, 1.24, 12.23, 1.44, fill=NAVY, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=AMBER_BRIGHT, fg=SLATE_DARK, size=11)
    add_text(sq, 0.80, 1.76, 11.75, 0.84, qtext, size=17.5, bold=True, color=WHITE, line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE)

    ow, oh = 5.95, 1.44
    ogx, ogy = 0.33, 0.24
    for idx, (ltr, otxt) in enumerate(opts):
        r, c = divmod(idx, 2)
        ox = 0.55 + c * (ow + ogx)
        oy = 2.90 + r * (oh + ogy)
        is_ans = (idx == correct_idx)
        bg_c = MINT_SOFT if is_ans else WHITE
        bd_c = EMERALD if is_ans else BORDER_LIGHT
        bd_pt = 2.5 if is_ans else 1.2
        add_rect(sq, ox, oy, ow, oh, fill=bg_c, border=bd_c, border_pt=bd_pt, rounded=True, radius=0.08)
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=EMERALD if is_ans else TEAL)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        ty_off = 0.28 if is_ans else 0.18
        add_text(sq, ox + 1.02, oy + ty_off, ow - 1.25, oh - ty_off - 0.14, otxt, size=15.2, bold=is_ans,
                 color=NAVY if is_ans else SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if is_ans:
            add_badge(sq, ox + ow - 1.65, oy + 0.10, 1.50, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=EMERALD, fg=WHITE, size=9.5)

    add_rect(sq, 0.55, 6.24, 12.23, 0.64, fill=AMBER_SOFT, border=AMBER, border_pt=1.2, rounded=True, radius=0.14)
    add_rich_paragraphs(sq, 0.78, 6.32, 11.78, 0.50, [
        [("Giải thích nhanh:  ", True, False, AMBER), (explain, False, False, SLATE_DARK)]
    ], size=13.2, line_spacing=1.15)


# ==============================================================================
# SLIDE 23: DẶN DÒ VỀ NHÀ & KẾT THÚC
# ==============================================================================
s23 = prs.slides.add_slide(BLANK)
set_bg(s23, NAVY)
add_oval(s23, -1.0, 5.1, 3.6, 3.6, fill=NAVY_CARD)
add_oval(s23, 10.6, -1.2, 3.6, 3.6, fill=NAVY_CARD)
add_rect(s23, 0, 0, 13.333, 0.10, fill=CRIMSON)

add_badge(s23, 0.72, 0.72, 3.25, 0.38, "HƯỚNG DẪN TỰ HỌC Ở NHÀ", bg=CRIMSON, fg=WHITE, size=11.5)
add_text(s23, 0.72, 1.24, 6.8, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws39 = [
    ("01", "Ôn tập kiến thức trọng tâm",
     "Học thuộc mục Em đã học (SGK tr. 164); vẽ sơ đồ tư duy về cấu tạo 3 lớp da và cơ chế điều hoà thân nhiệt khi trời nóng / lạnh."),
    ("02", "Thực hành tại gia đình",
     "Thực hành đo thân nhiệt cho người thân bằng nhiệt kế điện tử; hoàn thành Bảng 39.1 khảo sát bệnh về da tại lớp / khu dân cư."),
    ("03", "Chuẩn bị bài mới",
     "Đọc trước Bài 40: Sinh sản ở người — tìm hiểu cấu tạo cơ quan sinh dục và bảo vệ sức khoẻ sinh sản vị thành niên."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws39):
    hy = 2.02 + i * 1.56
    add_rect(s23, 0.72, hy, 7.05, 1.36, fill=NAVY_CARD, border=TEAL, border_pt=1.2, rounded=True, radius=0.08)
    add_oval(s23, 0.94, hy + 0.34, 0.66, 0.66, fill=AMBER_BRIGHT)
    add_text(s23, 0.94, hy + 0.44, 0.66, 0.46, num, size=18, bold=True, color=SLATE_DARK, align=PP_ALIGN.CENTER)
    add_text(s23, 1.78, hy + 0.16, 5.75, 0.36, title_hw, size=16, bold=True, color=TEAL_BRIGHT)
    add_text(s23, 1.78, hy + 0.54, 5.75, 0.72, desc_hw, size=13.2, color=WHITE, line_spacing=1.24)

add_rect(s23, 8.15, 1.24, 4.46, 5.38, fill=WHITE, border=TEAL_BRIGHT, border_pt=2.2, rounded=True, radius=0.06)
add_picture_fit(s23, IMG_COVER, 8.35, 1.42, 4.06, 3.25)
add_rect(s23, 9.65, 4.82, 1.46, 0.05, fill=CRIMSON)
add_text(s23, 8.35, 5.02, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
add_text(s23, 8.35, 5.56, 4.06, 0.85,
         "Chúc các em luôn chăm sóc tốt làn da,\ngiữ gìn sức khoẻ và học giỏi môn KHTN!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.3)

prs.save(OUT_PPTX)
print("Successfully generated:", OUT_PPTX)
print("Total slides:", len(prs.slides))
