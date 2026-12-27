import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

# Paths
ASSETS = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145\scratch\assets"
BRAIN = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN8_Bai41_Moi_Truong_Va_Cac_Nhan_To_Sinh_Thai.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

IMG_COVER_ECO   = os.path.join(ASSETS, "diagram_cover_eco.png")
IMG_HINH_41_1   = os.path.join(ASSETS, "hinh_41_1.png")
IMG_HINH_41_2_1 = os.path.join(ASSETS, "hinh_41_2_dat.png")
IMG_HINH_41_2_2 = os.path.join(ASSETS, "hinh_41_2_sinhvat.png")
IMG_HINH_41_2_3 = os.path.join(ASSETS, "hinh_41_2_can.png")
IMG_HINH_41_2_4 = os.path.join(ASSETS, "hinh_41_2_nuoc.png")
IMG_HINH_41_3   = os.path.join(ASSETS, "hinh_41_3_ca_ro_phi.png")
IMG_HINH_41_4   = os.path.join(ASSETS, "hinh_41_4_ba_loai_ca.png")
IMG_LIGHT_AI    = os.path.join(BRAIN,  "abiotic_light_1798380437457.jpg")
IMG_LIGHT_DIAG  = os.path.join(ASSETS, "diagram_light_plants.png")

# Palette — Eco-Modern Botanical Science
DARK_BG      = RGBColor(15, 61, 46)     # #0F3D2E
DARK_CARD    = RGBColor(23, 84, 64)     # #175440
DARK_ACCENT  = RGBColor(52, 211, 153)   # #34D399
LIGHT_BG     = RGBColor(246, 250, 247)  # #F6FAF7
WHITE        = RGBColor(255, 255, 255)
FOREST       = RGBColor(20, 83, 45)     # #14532D
TEAL         = RGBColor(15, 118, 110)   # #0F766E
EMERALD      = RGBColor(22, 163, 74)    # #16A34A
BLUE         = RGBColor(2, 132, 199)    # #0284C7
AMBER        = RGBColor(217, 119, 6)    # #D97706
AMBER_BRIGHT = RGBColor(245, 158, 11)   # #F59E0B
ROSE         = RGBColor(190, 18, 60)    # #BE123C
PURPLE       = RGBColor(126, 34, 206)   # #7E22CE
BROWN        = RGBColor(146, 64, 14)    # #92400E

MINT_SOFT    = RGBColor(236, 253, 245)  # #ECFDF5
MINT_MED     = RGBColor(209, 250, 229)  # #D1FAE5
SKY_SOFT     = RGBColor(224, 242, 254)  # #E0F2FE
AMBER_SOFT   = RGBColor(254, 243, 199)  # #FEF3C7
ROSE_SOFT    = RGBColor(255, 241, 242)  # #FFF1F2
PURPLE_SOFT  = RGBColor(243, 232, 255)  # #F3E8FF
BROWN_SOFT   = RGBColor(254, 243, 230)
SLATE_DARK   = RGBColor(30, 41, 59)     # #1E293B
SLATE_MED    = RGBColor(71, 85, 105)    # #475569
SLATE_MUTED  = RGBColor(100, 116, 139)  # #64748B
BORDER_LIGHT = RGBColor(203, 224, 212)  # #CBE0D4

FONT = "Segoe UI"
TOTAL_SLIDES = 20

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
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        run.font.name = FONT
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return tb

def add_rich_paragraphs(slide, x, y, w, h, items, size=14.5, color=SLATE_DARK,
                        line_spacing=1.18, space_after=6, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    """
    items: list of either str or list of (text, bold, italic, color_or_None)
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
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

def add_badge(slide, x, y, w, h, text, bg=FOREST, fg=WHITE, size=11, bold=True, radius=0.45):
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
    # Top accent bar
    add_rect(slide, 0, 0, 10.6, 0.08, fill=FOREST)
    add_rect(slide, 10.6, 0, 2.733, 0.08, fill=AMBER_BRIGHT)
    # Section pill
    badge_w = max(2.2, min(4.5, len(section_label) * 0.115 + 0.55))
    add_badge(slide, 0.55, 0.22, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    # Title
    add_text(slide, 0.55, 0.55, 12.2, 0.50, title, size=24, bold=True, color=FOREST)
    # Subtle divider line under header
    add_rect(slide, 0.55, 1.07, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.6, 0.30,
             "KHTN 8 (Kết nối tri thức)  •  Chương VIII: Sinh vật và Môi trường  •  Bài 41: Môi trường và các nhân tố sinh thái",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.78, 7.08, 1.00, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=MINT_MED, fg=FOREST, size=10, bold=True)

def set_cell_border(cell, color_hex="CBD5E1", sz="6"):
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

def style_cell(cell, text, size=13.5, bold=False, color=SLATE_DARK, bg=WHITE,
               align=PP_ALIGN.LEFT, border_hex="CBE0D4"):
    cell.fill.solid()
    cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.12)
    cell.margin_right = Inches(0.10)
    cell.margin_top = Inches(0.06)
    cell.margin_bottom = Inches(0.06)
    tf = cell.text_frame
    tf.word_wrap = True
    lines = text.split("\n")
    for idx, line in enumerate(lines):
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
# SLIDE 1: TRANG BÌA (COVER SLIDE)
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, DARK_BG)
# Decorative geometric accents
add_oval(s1, -1.2, 5.2, 3.8, 3.8, fill=DARK_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=DARK_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=AMBER_BRIGHT)

# Left typography
add_badge(s1, 0.72, 0.88, 3.85, 0.38, "KHOA HỌC TỰ NHIÊN 8  •  CHƯƠNG VIII", bg=TEAL, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.48, 6.8, 0.45, "SINH VẬT VÀ MÔI TRƯỜNG", size=17, bold=True, color=DARK_ACCENT)
add_text(s1, 0.72, 2.02, 7.1, 0.65, "BÀI 41", size=28, bold=True, color=AMBER_BRIGHT)
add_text(s1, 0.72, 2.66, 7.1, 1.95, "MÔI TRƯỜNG VÀ\nCÁC NHÂN TỐ SINH THÁI", size=40, bold=True, color=WHITE, line_spacing=1.12)
add_rect(s1, 0.72, 4.78, 2.2, 0.06, fill=AMBER_BRIGHT)
add_text(s1, 0.72, 5.05, 6.7, 0.80,
         "Khám phá môi trường sống, nhân tố vô sinh – hữu sinh\nvà giới hạn sinh thái của sinh vật trong tự nhiên.",
         size=16, color=RGBColor(209, 250, 229), line_spacing=1.30)

# Bottom meta pill
add_rect(s1, 0.72, 6.18, 6.2, 0.62, fill=DARK_CARD, border=TEAL, border_pt=1.0, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.32, 5.8, 0.36, "Bộ sách: Kết nối tri thức với cuộc sống   |   Trang 170 – 173",
         size=13, bold=True, color=WHITE)

# Right framed vector ecosystem art
add_rect(s1, 8.02, 0.78, 4.72, 5.92, fill=WHITE, border=DARK_ACCENT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER_ECO, 8.14, 0.90, 4.48, 5.15)
add_text(s1, 8.15, 6.14, 4.46, 0.42, "Hệ sinh thái & các môi trường sống chủ yếu",
         size=12, bold=True, color=FOREST, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 2: MỤC TIÊU BÀI HỌC
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU BÀI HỌC", "Sau bài học này, em sẽ đạt được gì?", 2, badge_bg=FOREST)

obj_data = [
    ("01", "MÔI TRƯỜNG SỐNG", TEAL, MINT_SOFT,
     "Nêu được khái niệm môi trường sống của sinh vật; phân biệt được bốn loại môi trường sống chủ yếu và lấy được ví dụ minh hoạ."),
    ("02", "NHÂN TỐ SINH THÁI", EMERALD, SKY_SOFT,
     "Nêu được khái niệm nhân tố sinh thái; phân biệt được nhân tố vô sinh và hữu sinh; lấy được ví dụ minh hoạ các nhân tố sinh thái và ảnh hưởng của chúng lên đời sống sinh vật."),
    ("03", "GIỚI HẠN SINH THÁI", AMBER, AMBER_SOFT,
     "Trình bày được khái niệm và lấy được ví dụ về giới hạn sinh thái; bước đầu vận dụng vào việc chăm sóc và nhập nội vật nuôi, cây trồng."),
]

card_w = 3.82
gap = 0.38
start_x = 0.55
for i, (num, label, accent, soft_bg, desc) in enumerate(obj_data):
    cx = start_x + i * (card_w + gap)
    cy = 1.48
    ch = 4.95
    add_rect(s2, cx, cy, card_w, ch, fill=WHITE, border=BORDER_LIGHT, border_pt=1.2, rounded=True, radius=0.05)
    # Top color header band
    add_rect(s2, cx, cy, card_w, 0.16, fill=accent)
    # Number circle
    c = add_oval(s2, cx + 0.28, cy + 0.42, 0.86, 0.86, fill=soft_bg, border=accent, border_pt=2.0)
    add_text(s2, cx + 0.28, cy + 0.56, 0.86, 0.55, num, size=24, bold=True, color=accent, align=PP_ALIGN.CENTER)
    # Tag
    add_text(s2, cx + 0.28, cy + 1.48, card_w - 0.56, 0.40, label, size=16, bold=True, color=FOREST)
    add_rect(s2, cx + 0.28, cy + 1.92, 1.1, 0.04, fill=accent)
    # Description
    add_text(s2, cx + 0.28, cy + 2.15, card_w - 0.56, 2.55, desc, size=15, color=SLATE_DARK, line_spacing=1.35)

# Bottom motivational strip
add_rect(s2, 0.55, 6.55, 12.23, 0.38, fill=MINT_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.35)
add_text(s2, 0.75, 6.60, 11.8, 0.30,
         "Trọng tâm tiết học: Quan sát thực tế – Phân loại khoa học – Đọc sơ đồ giới hạn sinh thái – Vận dụng vào đời sống.",
         size=12.5, bold=True, color=TEAL, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 3: KHỞI ĐỘNG (WARM-UP)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "HOẠT ĐỘNG KHỞI ĐỘNG", "Khám phá ngôi nhà chung của sinh vật", 3, badge_bg=AMBER)

# Left rich visual (AI generated forest ecosystem!)
add_rect(s3, 0.55, 1.32, 6.15, 5.45, fill=WHITE, border=BORDER_LIGHT, border_pt=1.2, rounded=True, radius=0.04)
add_picture_fit(s3, IMG_LIGHT_AI, 0.70, 1.48, 5.85, 3.85)
# 3 mini tags below image
pill_labels = ["Hồ nước", "Rừng cây", "Thân cây"]
for idx, lbl in enumerate(pill_labels):
    add_badge(s3, 0.78 + idx * 1.95, 5.55, 1.75, 0.42, lbl, bg=MINT_MED, fg=FOREST, size=13)
add_text(s3, 0.75, 6.12, 5.75, 0.50,
         "Mỗi không gian trong tự nhiên đều có thể là mái nhà của hàng nghìn loài sinh vật khác nhau!",
         size=12.5, italic=True, color=SLATE_MED, align=PP_ALIGN.CENTER)

# Right prompt & 3 driving questions
add_rect(s3, 6.95, 1.32, 5.83, 2.12, fill=AMBER_SOFT, border=AMBER, border_pt=1.5, rounded=True, radius=0.06)
add_badge(s3, 7.20, 1.50, 2.35, 0.34, "TÌNH HUỐNG MỞ ĐẦU", bg=AMBER, fg=WHITE, size=11)
add_text(s3, 7.20, 1.95, 5.33, 1.35,
         "“Một hồ nước, một rừng cây, thậm chí một thân cây cũng được coi là môi trường sống của sinh vật.”",
         size=16.5, bold=True, italic=True, color=SLATE_DARK, line_spacing=1.35)

# 3 Driving questions stacked cleanly
qs = [
    ("1", "Môi trường sống là gì?"),
    ("2", "Có những loại môi trường sống chủ yếu nào?"),
    ("3", "Những nhân tố nào tạo nên môi trường sống của sinh vật?"),
]
for idx, (n, qtxt) in enumerate(qs):
    qy = 3.70 + idx * 1.05
    add_rect(s3, 6.95, qy, 5.83, 0.88, fill=WHITE, border=BORDER_LIGHT, border_pt=1.2, rounded=True, radius=0.14)
    add_oval(s3, 7.15, qy + 0.17, 0.54, 0.54, fill=FOREST)
    add_text(s3, 7.15, qy + 0.25, 0.54, 0.40, n, size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s3, 7.85, qy + 0.16, 4.75, 0.58, qtxt, size=15.5, bold=True, color=FOREST, valign=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# SLIDE 4: I. MÔI TRƯỜNG SỐNG — 1. KHÁI NIỆM & HÌNH 41.1
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "PHẦN I • MÔI TRƯỜNG SỐNG", "1. Khái niệm môi trường sống", 4, badge_bg=FOREST)

# Top definition callout
add_rect(s4, 0.55, 1.24, 12.23, 1.15, fill=MINT_SOFT, border=EMERALD, border_pt=1.8, rounded=True, radius=0.08)
add_rect(s4, 0.55, 1.24, 0.14, 1.15, fill=EMERALD)
add_rich_paragraphs(s4, 0.85, 1.35, 11.75, 0.95, [
    [("KHÁI NIỆM:  ", True, False, FOREST),
     ("Môi trường sống ", True, False, TEAL),
     ("là nơi sống của sinh vật, bao gồm các nhân tố xung quanh sinh vật, có ảnh hưởng trực tiếp hoặc gián tiếp đến sự tồn tại và phát triển của chúng.", False, False, SLATE_DARK)]
], size=16.5, line_spacing=1.28)

# Left card: Authentic Hinh 41.1
add_rect(s4, 0.55, 2.58, 6.45, 4.28, fill=WHITE, border=BORDER_LIGHT, border_pt=1.2, rounded=True, radius=0.05)
add_picture_fit(s4, IMG_HINH_41_1, 0.72, 2.75, 6.10, 3.45)
add_badge(s4, 2.35, 6.32, 2.85, 0.36, "Hình 41.1. Môi trường sống (SGK)", bg=TEAL, fg=WHITE, size=11.5)

# Right card: Activity & Structured Answer
add_rect(s4, 7.22, 2.58, 5.56, 4.28, fill=WHITE, border=AMBER, border_pt=1.4, rounded=True, radius=0.05)
add_rect(s4, 7.22, 2.58, 5.56, 0.58, fill=AMBER_SOFT)
add_text(s4, 7.42, 2.68, 5.16, 0.40, "HOẠT ĐỘNG KHÁM PHÁ (SGK tr. 170)", size=13, bold=True, color=AMBER)

add_text(s4, 7.42, 3.28, 5.16, 0.65,
         "Quan sát Hình 41.1, em hãy kể tên các nhân tố trong môi trường sống của cây xanh.",
         size=15, bold=True, color=FOREST, line_spacing=1.22)

add_rect(s4, 7.42, 4.02, 5.16, 2.62, fill=LIGHT_BG, border=BORDER_LIGHT, rounded=True, radius=0.06)
add_rich_paragraphs(s4, 7.58, 4.12, 4.86, 2.45, [
    [("Gợi ý trả lời – Các nhân tố quanh cây xanh:", True, False, TEAL)],
    [("• Yếu tố tự nhiên không sống: ", True, False, SLATE_DARK),
     ("Ánh sáng Mặt Trời, nhiệt độ (36 – 40 °C), gió nhẹ, độ ẩm (82%), mây/nước, khí O₂, khí CO₂, đất.", False, False, SLATE_DARK)],
    [("• Yếu tố sinh vật & con người: ", True, False, SLATE_DARK),
     ("Đàn bò, cỏ, châu chấu (côn trùng ăn lá), người nông dân, nhà máy công nghiệp, xe bồn vận chuyển.", False, False, SLATE_DARK)],
], size=14, line_spacing=1.25, space_after=6)


# ==============================================================================
# SLIDE 5: I.2 CÁC LOẠI MÔI TRƯỜNG SỐNG CHỦ YẾU (4-CARD OVERVIEW)
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "PHẦN I • MÔI TRƯỜNG SỐNG", "2. Các loại môi trường sống chủ yếu", 5, badge_bg=FOREST)

add_text(s5, 0.55, 1.18, 12.23, 0.42,
         "Mỗi loài sinh vật có một môi trường sống đặc trưng, gồm 4 loại môi trường sống chủ yếu sau:",
         size=15.5, bold=True, color=SLATE_MED)

habitats = [
    ("01", "MÔI TRƯỜNG\nTRÊN CẠN", EMERALD, MINT_SOFT,
     "Bao gồm mặt đất và lớp khí quyển.",
     "Bò, hổ, chim, hươu, cây phượng, cây lúa, con người..."),
    ("02", "MÔI TRƯỜNG\nNƯỚC", BLUE, SKY_SOFT,
     "Gồm những vùng nước ngọt, nước mặn, nước lợ.",
     "Cá, tôm, cua, san hô, rong biển, bèo tây, cá heo..."),
    ("03", "MÔI TRƯỜNG\nTRONG ĐẤT", BROWN, BROWN_SOFT,
     "Gồm các lớp đất ở các độ sâu khác nhau.",
     "Giun đất, dế trũi, chuột chũi, ấu trùng sâu bọ, vi sinh vật đất..."),
    ("04", "MÔI TRƯỜNG\nSINH VẬT", PURPLE, PURPLE_SOFT,
     "Là cơ thể của động vật, thực vật, con người...",
     "Vi khuẩn đường ruột, giun sán kí sinh, rận, dây tơ hồng, tầm gửi..."),
]

hw = 2.86
hgap = 0.26
for i, (num, name, col, soft, defn, ex) in enumerate(habitats):
    hx = 0.55 + i * (hw + hgap)
    hy = 1.72
    hh = 5.05
    add_rect(s5, hx, hy, hw, hh, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.05)
    # Inset rounded header block (zero corner poke)
    add_rect(s5, hx + 0.12, hy + 0.12, hw - 0.24, 1.18, fill=col, rounded=True, radius=0.10)
    add_oval(s5, hx + 0.24, hy + 0.22, 0.40, 0.40, fill=WHITE)
    add_text(s5, hx + 0.24, hy + 0.26, 0.40, 0.32, num, size=12.5, bold=True, color=col, align=PP_ALIGN.CENTER)
    add_text(s5, hx + 0.24, hy + 0.66, hw - 0.48, 0.58, name, size=15, bold=True, color=WHITE, line_spacing=1.08)

    # Definition box
    add_text(s5, hx + 0.18, hy + 1.50, hw - 0.36, 0.30, "ĐẶC ĐIỂM", size=10.5, bold=True, color=col)
    add_text(s5, hx + 0.18, hy + 1.80, hw - 0.36, 1.15, defn, size=14.5, color=SLATE_DARK, line_spacing=1.25)

    # Example box
    add_rect(s5, hx + 0.16, hy + 3.12, hw - 0.32, 1.72, fill=soft, border=None, rounded=True, radius=0.08)
    add_text(s5, hx + 0.28, hy + 3.22, hw - 0.56, 0.28, "VÍ DỤ SINH VẬT", size=10.5, bold=True, color=col)
    add_text(s5, hx + 0.28, hy + 3.54, hw - 0.56, 1.22, ex, size=13.5, color=SLATE_DARK, line_spacing=1.25)


# ==============================================================================
# SLIDE 6: THỰC HÀNH HÌNH 41.2 — XÁC ĐỊNH MÔI TRƯỜNG SỐNG
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_chrome(s6, "LUYỆN TẬP NHANH • HÌNH 41.2", "Xác định các loại môi trường sống trong Hình 41.2", 6, badge_bg=AMBER)

grid_items = [
    (IMG_HINH_41_2_1, "Hình 1", "MÔI TRƯỜNG TRONG ĐẤT", "Giun đất, ấu trùng sâu bọ sống trong các lớp đất", BROWN, BROWN_SOFT),
    (IMG_HINH_41_2_2, "Hình 2", "MÔI TRƯỜNG SINH VẬT",  "Vi khuẩn cộng sinh/kí sinh sống trong đường ruột người", PURPLE, PURPLE_SOFT),
    (IMG_HINH_41_2_3, "Hình 3", "MÔI TRƯỜNG TRÊN CẠN",  "Đàn bò, thảm cỏ sống trên mặt đất và trong khí quyển", EMERALD, MINT_SOFT),
    (IMG_HINH_41_2_4, "Hình 4", "MÔI TRƯỜNG NƯỚC",      "Đàn cá, rạn san hô sống trong môi trường nước mặn", BLUE, SKY_SOFT),
]

cw, ch = 5.95, 2.72
gx, gy = 0.33, 0.24
for idx, (imgp, tag, ans, desc, col, soft) in enumerate(grid_items):
    r, c = divmod(idx, 2)
    x = 0.55 + c * (cw + gx)
    y = 1.24 + r * (ch + gy)
    add_rect(s6, x, y, cw, ch, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
    # Image on left of card
    add_picture_fit(s6, imgp, x + 0.16, y + 0.18, 2.95, 2.36)
    # Info on right of card
    rx = x + 3.25
    rw = cw - 3.42
    add_badge(s6, rx, y + 0.24, 0.95, 0.32, tag, bg=SLATE_DARK, fg=WHITE, size=11)
    add_rect(s6, rx, y + 0.72, rw, 0.72, fill=soft, border=col, border_pt=1.4, rounded=True, radius=0.14)
    add_text(s6, rx + 0.10, y + 0.76, rw - 0.20, 0.64, ans, size=13.5, bold=True, color=col,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s6, rx, y + 1.56, rw, 0.95, desc, size=13, color=SLATE_MED, line_spacing=1.25)


# ==============================================================================
# SLIDE 7: II. NHÂN TỐ SINH THÁI — 1. KHÁI NIỆM & PHÂN LOẠI
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "PHẦN II • NHÂN TỐ SINH THÁI", "1. Khái niệm và phân loại nhân tố sinh thái", 7, badge_bg=TEAL)

# Top definition banner
add_rect(s7, 0.55, 1.26, 12.23, 1.05, fill=MINT_SOFT, border=TEAL, border_pt=1.6, rounded=True, radius=0.08)
add_rect(s7, 0.55, 1.26, 0.14, 1.05, fill=TEAL)
add_rich_paragraphs(s7, 0.85, 1.38, 11.75, 0.82, [
    [("KHÁI NIỆM:  ", True, False, FOREST),
     ("Các nhân tố trong môi trường ảnh hưởng đến sự tồn tại và phát triển của sinh vật được gọi là ", False, False, SLATE_DARK),
     ("các nhân tố sinh thái", True, False, TEAL),
     (". Được xếp thành 2 nhóm chính:", False, False, SLATE_DARK)]
], size=16, line_spacing=1.25)

# Left panel: Nhan to VO SINH
add_rect(s7, 0.55, 2.55, 5.92, 4.28, fill=WHITE, border=BLUE, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s7, 0.70, 2.70, 5.62, 0.58, fill=BLUE, rounded=True, radius=0.18)
add_text(s7, 0.85, 2.78, 5.32, 0.42, "NHÂN TỐ SINH THÁI VÔ SINH", size=16.5, bold=True, color=WHITE)
add_text(s7, 0.78, 3.44, 5.45, 0.65,
         "Là các yếu tố KHÔNG SỐNG của môi trường (vật lí, hoá học, địa lí...) tác động lên sinh vật.",
         size=15, bold=True, color=SLATE_DARK, line_spacing=1.25)

abiotic_chips = ["Ánh sáng", "Nhiệt độ", "Độ ẩm", "Nước", "Gió & Không khí", "Đất, khoáng chất", "Khí O₂, CO₂", "Địa hình"]
for i, ch_txt in enumerate(abiotic_chips):
    r, c = divmod(i, 2)
    add_badge(s7, 0.80 + c * 2.75, 4.30 + r * 0.58, 2.55, 0.44, ch_txt, bg=SKY_SOFT, fg=BLUE, size=13.5, radius=0.25)

# Right panel: Nhan to HUU SINH
add_rect(s7, 6.86, 2.55, 5.92, 4.28, fill=WHITE, border=EMERALD, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s7, 7.01, 2.70, 5.62, 0.58, fill=EMERALD, rounded=True, radius=0.18)
add_text(s7, 7.16, 2.78, 5.32, 0.42, "NHÂN TỐ SINH THÁI HỮU SINH", size=16.5, bold=True, color=WHITE)
add_text(s7, 7.08, 3.44, 5.45, 0.65,
         "Là các yếu tố SỐNG của môi trường, bao gồm các sinh vật khác và nhân tố con người.",
         size=15, bold=True, color=SLATE_DARK, line_spacing=1.25)

# Two sub-cards inside Biotic
add_rect(s7, 7.10, 4.28, 5.44, 1.08, fill=MINT_SOFT, border=EMERALD, border_pt=1.2, rounded=True, radius=0.10)
add_rich_paragraphs(s7, 7.28, 4.36, 5.10, 0.92, [
    [("1. Các sinh vật khác (cùng loài & khác loài)", True, False, FOREST)],
    [("Thực vật, động vật, nấm, vi khuẩn... tương tác trực tiếp hoặc gián tiếp (hỗ trợ, cạnh tranh, ăn thịt...).", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.2, space_after=3)

add_rect(s7, 7.10, 5.52, 5.44, 1.08, fill=AMBER_SOFT, border=AMBER, border_pt=1.4, rounded=True, radius=0.10)
add_rich_paragraphs(s7, 7.28, 5.60, 5.10, 0.92, [
    [("2. Nhân tố Con người (tách thành nhóm đặc biệt)", True, False, AMBER)],
    [("Con người có tư duy, lao động và công cụ nên tác động rất mạnh mẽ, làm biến đổi sâu sắc tự nhiên.", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.2, space_after=3)


# ==============================================================================
# SLIDE 8: THỰC HÀNH PHÂN LOẠI HÌNH 41.1 & VAI TRÒ CON NGƯỜI (TR. 172)
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "THẢO LUẬN • CÂU HỎI TRANG 172", "Phân loại Hình 41.1 & Vai trò đặc biệt của Con người", 8, badge_bg=AMBER)

# Left side: Classification Table for Question 1
add_badge(s8, 0.55, 1.24, 6.75, 0.36, "CÂU 1: PHÂN LOẠI CÁC NHÂN TỐ QUANH CÂY XANH Ở HÌNH 41.1", bg=FOREST, fg=WHITE, size=11)

tbl_shape = s8.shapes.add_table(5, 2, Inches(0.55), Inches(1.72), Inches(6.75), Inches(5.05))
tbl = tbl_shape.table
tbl.columns[0].width = Inches(3.38)
tbl.columns[1].width = Inches(3.37)

style_cell(tbl.cell(0, 0), "NHÂN TỐ VÔ SINH\n(Yếu tố không sống)", size=14, bold=True, color=WHITE, bg=BLUE, align=PP_ALIGN.CENTER)
style_cell(tbl.cell(0, 1), "NHÂN TỐ HỮU SINH\n(Yếu tố sống)", size=14, bold=True, color=WHITE, bg=EMERALD, align=PP_ALIGN.CENTER)

rows_data = [
    ("Ánh sáng Mặt Trời", "Đàn bò (động vật ăn thực vật)"),
    ("Nhiệt độ không khí (36 – 40 °C)", "Châu chấu (côn trùng ăn lá)"),
    ("Gió nhẹ, độ ẩm (82%), mây / nước", "Thảm cỏ và các cây xanh xung quanh"),
    ("Khí O₂, khí CO₂, đất, khói bụi từ nhà máy – xe cộ", "Con người (người nông dân chăm sóc, hoạt động sản xuất công nghiệp)"),
]
for idx, (left_t, right_t) in enumerate(rows_data, start=1):
    bg_l = WHITE if idx % 2 == 1 else SKY_SOFT
    bg_r = WHITE if idx % 2 == 1 else MINT_SOFT
    style_cell(tbl.cell(idx, 0), left_t, size=13.5, color=SLATE_DARK, bg=bg_l)
    style_cell(tbl.cell(idx, 1), right_t, size=13.5, color=SLATE_DARK, bg=bg_r)

# Right side: Question 2 Spotlight
add_rect(s8, 7.55, 1.24, 5.23, 5.53, fill=WHITE, border=AMBER, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s8, 7.70, 1.38, 4.93, 0.84, fill=AMBER_SOFT, rounded=True, radius=0.14)
add_text(s8, 7.84, 1.44, 4.66, 0.74,
         "CÂU 2: Tại sao con người là nhân tố hữu sinh có ảnh hưởng lớn nhất tới đời sống nhiều loài sinh vật?",
         size=13.2, bold=True, color=FOREST, line_spacing=1.18)

add_text(s8, 7.75, 2.34, 4.85, 0.82,
         "Vì con người có trí tuệ, khoa học kĩ thuật và khả năng lao động, có thể cải tạo hoặc làm biến đổi môi trường trên quy mô toàn cầu theo cả hai chiều hướng:",
         size=13.2, color=SLATE_DARK, line_spacing=1.22)

# Positive card
add_rect(s8, 7.75, 3.28, 4.83, 1.54, fill=MINT_SOFT, border=EMERALD, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s8, 7.90, 3.35, 4.54, 1.42, [
    [("+ Tác động tích cực:", True, False, EMERALD)],
    [("• Trồng rừng, bảo vệ nguồn nước, lập khu bảo tồn thiên nhiên.", False, False, SLATE_DARK)],
    [("• Lai tạo giống mới năng suất cao, phục hồi loài quý hiếm.", False, False, SLATE_DARK)],
], size=12.6, line_spacing=1.16, space_after=3)

# Negative card
add_rect(s8, 7.75, 4.98, 4.83, 1.60, fill=ROSE_SOFT, border=ROSE, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s8, 7.90, 5.05, 4.54, 1.48, [
    [("– Tác động tiêu cực:", True, False, ROSE)],
    [("• Phá rừng, săn bắt bừa bãi thu hẹp nơi ở, gây tuyệt chủng.", False, False, SLATE_DARK)],
    [("• Rác thải, khí thải gây ô nhiễm và biến đổi khí hậu.", False, False, SLATE_DARK)],
], size=12.6, line_spacing=1.16, space_after=3)


# ==============================================================================
# SLIDE 9: II.2a ẢNH HƯỞNG CỦA CÁC NHÂN TỐ VÔ SINH
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_chrome(s9, "PHẦN II • NHÂN TỐ SINH THÁI", "2a. Ảnh hưởng của các nhân tố vô sinh đến sinh vật", 9, badge_bg=BLUE)

# Left visual panel: AI forest sunlight vs shade
add_rect(s9, 0.55, 1.26, 5.75, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s9, IMG_LIGHT_AI, 0.72, 1.42, 5.41, 3.45)
# Contrast captions under image
add_rect(s9, 0.72, 5.02, 2.60, 1.58, fill=AMBER_SOFT, border=AMBER, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s9, 0.84, 5.10, 2.38, 1.42, [
    [("CÂY ƯA SÁNG", True, False, AMBER)],
    [("Sống nơi quang đãng, cần nhiều ánh sáng trực tiếp.\nVD: Phượng vĩ, phi lao, lúa, ngô...", False, False, SLATE_DARK)]
], size=12.5, line_spacing=1.22, space_after=4)

add_rect(s9, 3.53, 5.02, 2.60, 1.58, fill=MINT_SOFT, border=EMERALD, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s9, 3.65, 5.10, 2.38, 1.42, [
    [("CÂY ƯA BÓNG", True, False, FOREST)],
    [("Sống dưới tán cây, nơi ánh sáng yếu/tán xạ.\nVD: Lá lốt, dương xỉ, gừng, trầu không...", False, False, SLATE_DARK)]
], size=12.5, line_spacing=1.22, space_after=4)

# Right side: Two stacked thematic cards (Light & Temperature)
# Card 1: Anh sang
add_rect(s9, 6.55, 1.26, 6.23, 2.75, fill=WHITE, border=AMBER, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s9, 6.55, 1.26, 0.16, 2.75, fill=AMBER)
add_badge(s9, 6.90, 1.42, 2.65, 0.34, "1. NHÂN TỐ ÁNH SÁNG", bg=AMBER, fg=WHITE, size=11.5)
add_rich_paragraphs(s9, 6.90, 1.88, 5.68, 2.02, [
    [("• Đối với Thực vật: ", True, False, FOREST),
     ("Thực vật thích nghi khác nhau với điều kiện chiếu sáng, chia làm 2 nhóm chủ yếu là ", False, False, SLATE_DARK),
     ("cây ưa sáng", True, False, AMBER), (" và ", False, False, SLATE_DARK),
     ("cây ưa bóng", True, False, FOREST), (".", False, False, SLATE_DARK)],
    [("• Đối với Động vật: ", True, False, FOREST),
     ("Ánh sáng giúp động vật ", False, False, SLATE_DARK),
     ("nhận biết các vật và định hướng di chuyển", True, False, TEAL),
     (" trong không gian (VD: chim di cư theo hướng mặt trời, ong định hướng tìm mật, động vật hoạt động ngày/đêm).", False, False, SLATE_DARK)]
], size=14, line_spacing=1.24, space_after=8)

# Card 2: Nhiet do
add_rect(s9, 6.55, 4.22, 6.23, 2.58, fill=WHITE, border=BLUE, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s9, 6.55, 4.22, 0.16, 2.58, fill=BLUE)
add_badge(s9, 6.90, 4.38, 2.65, 0.34, "2. NHÂN TỐ NHIỆT ĐỘ", bg=BLUE, fg=WHITE, size=11.5)
add_rich_paragraphs(s9, 6.90, 4.84, 5.68, 1.85, [
    [("• Ảnh hưởng đến hình thái: ", True, False, BLUE),
     ("Động vật xứ lạnh (gấu Bắc Cực) có bộ lông dày, lớp mỡ dày và kích thước cơ thể lớn hơn động vật xứ nóng; cây vùng khô nóng lá biến thành gai (xương rồng).", False, False, SLATE_DARK)],
    [("• Ảnh hưởng đến hoạt động sinh lí: ", True, False, BLUE),
     ("Chi phối tốc độ quang hợp, hô hấp, sinh trưởng và tập tính (ngủ đông ở gấu, di cư tránh rét ở chim én...).", False, False, SLATE_DARK)]
], size=14, line_spacing=1.24, space_after=8)


# ==============================================================================
# SLIDE 10: II.2b ẢNH HƯỞNG CỦA CÁC NHÂN TỐ HỮU SINH
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "PHẦN II • NHÂN TỐ SINH THÁI", "2b. Ảnh hưởng của các nhân tố hữu sinh đến sinh vật", 10, badge_bg=EMERALD)

# Top core concept bar
add_rect(s10, 0.55, 1.24, 12.23, 0.92, fill=MINT_SOFT, border=EMERALD, border_pt=1.5, rounded=True, radius=0.08)
add_text(s10, 0.80, 1.35, 11.75, 0.72,
         "Mỗi sinh vật sống trong môi trường đều trực tiếp hoặc gián tiếp ảnh hưởng tới các sinh vật sống xung quanh.\nThông qua các mối quan hệ cùng loài hoặc khác loài, các sinh vật có thể hỗ trợ hoặc cạnh tranh lẫn nhau.",
         size=15.5, bold=True, color=FOREST, align=PP_ALIGN.CENTER, line_spacing=1.25)

# Left branch: QUAN HE CUNG LOAI
add_rect(s10, 0.55, 2.38, 5.92, 4.44, fill=WHITE, border=TEAL, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s10, 0.70, 2.52, 5.62, 0.52, fill=TEAL, rounded=True, radius=0.18)
add_text(s10, 0.75, 2.59, 5.52, 0.38, "QUAN HỆ CÙNG LOÀI", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s10, 0.80, 3.20, 5.42, 1.64, fill=MINT_SOFT, border=EMERALD, border_pt=1.1, rounded=True, radius=0.08)
add_rich_paragraphs(s10, 0.96, 3.27, 5.10, 1.50, [
    [("HỖ TRỢ CÙNG LOÀI", True, False, EMERALD)],
    [("• Giúp sinh vật kiếm ăn hiệu quả, tự vệ và chống chọi bất lợi.", False, False, SLATE_DARK)],
    [("• Ví dụ: ", True, False, FOREST), ("Bầy trâu bảo vệ con non; đàn sói hợp sức săn mồi; cây thông mọc gần có hiện tượng liền rễ chống gió bão.", False, False, SLATE_DARK)]
], size=13, line_spacing=1.18, space_after=3)

add_rect(s10, 0.80, 5.00, 5.42, 1.64, fill=ROSE_SOFT, border=ROSE, border_pt=1.1, rounded=True, radius=0.08)
add_rich_paragraphs(s10, 0.96, 5.07, 5.10, 1.50, [
    [("CẠNH TRANH CÙNG LOÀI", True, False, ROSE)],
    [("• Xảy ra khi mật độ cao, thiếu thức ăn, ánh sáng hoặc nơi ở.", False, False, SLATE_DARK)],
    [("• Ví dụ: ", True, False, ROSE), ("Cây trong rừng mọc dày tự tỉa cành để đón ánh sáng; hươu đực húc nhau tranh giành bạn tình.", False, False, SLATE_DARK)]
], size=13, line_spacing=1.18, space_after=3)

# Right branch: QUAN HE KHAC LOAI
add_rect(s10, 6.86, 2.38, 5.92, 4.44, fill=WHITE, border=AMBER, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s10, 7.01, 2.52, 5.62, 0.52, fill=AMBER, rounded=True, radius=0.18)
add_text(s10, 7.06, 2.59, 5.52, 0.38, "QUAN HỆ KHÁC LOÀI", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s10, 7.11, 3.20, 5.42, 1.64, fill=MINT_SOFT, border=EMERALD, border_pt=1.1, rounded=True, radius=0.08)
add_rich_paragraphs(s10, 7.27, 3.27, 5.10, 1.50, [
    [("HỖ TRỢ (Cộng sinh, Hội sinh...)", True, False, EMERALD)],
    [("• Các loài cùng có lợi hoặc một loài có lợi, loài kia không bị hại.", False, False, SLATE_DARK)],
    [("• Ví dụ: ", True, False, FOREST), ("Vi khuẩn cố định đạm trong nốt sần rễ cây họ Đậu; ong hút mật giúp hoa thụ phấn; cá ép bám cá lớn.", False, False, SLATE_DARK)]
], size=13, line_spacing=1.18, space_after=3)

add_rect(s10, 7.11, 5.00, 5.42, 1.64, fill=ROSE_SOFT, border=ROSE, border_pt=1.1, rounded=True, radius=0.08)
add_rich_paragraphs(s10, 7.27, 5.07, 5.10, 1.50, [
    [("ĐỐI ĐỊCH (Cạnh tranh, Kí sinh, Ăn sinh vật)", True, False, ROSE)],
    [("• Một bên có lợi – bên kia bị hại, hoặc cả hai kìm hãm nhau.", False, False, SLATE_DARK)],
    [("• Ví dụ: ", True, False, ROSE), ("Cỏ dại cạnh tranh dinh dưỡng với lúa; dây tơ hồng kí sinh trên cây bụi; chim ăn sâu, hổ săn hươu.", False, False, SLATE_DARK)]
], size=13, line_spacing=1.18, space_after=3)


# ==============================================================================
# SLIDE 11: III. GIỚI HẠN SINH THÁI & SƠ ĐỒ CÁ RÔ PHI (HÌNH 41.3)
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_chrome(s11, "PHẦN III • GIỚI HẠN SINH THÁI", "Khái niệm giới hạn sinh thái & Ví dụ cá rô phi", 11, badge_bg=FOREST)

# Top definition
add_rect(s11, 0.55, 1.20, 12.23, 0.94, fill=MINT_SOFT, border=FOREST, border_pt=1.6, rounded=True, radius=0.08)
add_rect(s11, 0.55, 1.20, 0.14, 0.94, fill=FOREST)
add_rich_paragraphs(s11, 0.85, 1.30, 11.75, 0.78, [
    [("KHÁI NIỆM:  ", True, False, FOREST),
     ("Giới hạn sinh thái ", True, False, TEAL),
     ("là khoảng giá trị của một nhân tố sinh thái mà trong khoảng đó, sinh vật có thể tồn tại và phát triển ổn định theo thời gian.", False, False, SLATE_DARK)]
], size=15.5, line_spacing=1.24)

# Left: Crisp 300-DPI TikZ chart Hinh 41.3
add_rect(s11, 0.55, 2.30, 7.65, 4.55, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s11, IMG_HINH_41_3, 0.68, 2.40, 7.38, 3.92)
add_badge(s11, 1.70, 6.40, 5.35, 0.34, "Hình 41.3. Sơ đồ giới hạn sinh thái về nhiệt độ của cá rô phi Việt Nam",
          bg=FOREST, fg=WHITE, size=11)

# Right: 4 Key decoded terms
terms = [
    ("Giới hạn chịu đựng", "5,6 °C  →  42 °C", TEAL, MINT_SOFT,
     "Khoảng nhiệt độ cá rô phi có thể tồn tại và phát triển."),
    ("Giới hạn dưới & trên", "< 5,6 °C  hoặc  > 42 °C", ROSE, ROSE_SOFT,
     "Ngoài hai điểm gây chết này, cá rô phi sẽ chết."),
    ("Khoảng thuận lợi", "Vùng xanh giữa đồ thị", EMERALD, MINT_SOFT,
     "Khoảng nhiệt độ sinh vật sinh trưởng, phát triển tốt nhất."),
    ("Điểm cực thuận", "30 °C", AMBER, AMBER_SOFT,
     "Mức nhiệt độ tối ưu nhất cho sự phát triển của cá rô phi."),
]
for i, (t_name, t_val, col, soft, t_desc) in enumerate(terms):
    ty = 2.30 + i * 1.16
    add_rect(s11, 8.42, ty, 4.36, 1.04, fill=soft, border=col, border_pt=1.3, rounded=True, radius=0.10)
    add_text(s11, 8.58, ty + 0.08, 2.15, 0.32, t_name, size=13, bold=True, color=col)
    add_badge(s11, 10.72, ty + 0.08, 1.92, 0.30, t_val, bg=col, fg=WHITE, size=10.5)
    add_text(s11, 8.58, ty + 0.44, 4.06, 0.54, t_desc, size=12.5, color=SLATE_DARK, line_spacing=1.18)


# ==============================================================================
# SLIDE 12: VẬN DỤNG 1 — NHẬP NỘI 3 LOÀI CÁ A, B, C (HÌNH 41.4, TR. 173)
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
add_chrome(s12, "VẬN DỤNG 1 • HÌNH 41.4 (TR. 173)", "Bài toán thực tiễn: Chọn loài cá nhập nội phù hợp", 12, badge_bg=AMBER)

# Left: Crisp TikZ Hinh 41.4
add_rect(s12, 0.55, 1.26, 7.35, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_text(s12, 0.78, 1.40, 6.90, 0.82,
         "Đề bài: Một địa phương có nhiệt độ trung bình trong năm dao động từ 15 °C đến 30 °C. Dựa vào Hình 41.4, nên nhập loài cá nào (A, B hay C) về nuôi? Giải thích.",
         size=13.5, bold=True, color=FOREST, line_spacing=1.22)
add_picture_fit(s12, IMG_HINH_41_4, 0.70, 2.32, 7.05, 3.88)
add_badge(s12, 1.55, 6.32, 5.35, 0.34, "Hình 41.4. Giới hạn sinh thái về nhiệt độ của ba loài cá (A, B, C)",
          bg=TEAL, fg=WHITE, size=11)

# Right: Step-by-step analysis & conclusion
add_rect(s12, 8.12, 1.26, 4.66, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_badge(s12, 8.34, 1.42, 4.22, 0.36, "PHÂN TÍCH & GIẢI THÍCH", bg=FOREST, fg=WHITE, size=12)

species_eval = [
    ("Loài cá A  (0 °C – 14 °C)", "KHÔNG NÊN NHẬP", ROSE, ROSE_SOFT,
     "Nhiệt độ địa phương (15 – 30 °C) vượt quá giới hạn trên (14 °C) → cá A sẽ chết nóng."),
    ("Loài cá B  (5 °C – 38 °C)", "NÊN NHẬP NUÔI ✓", EMERALD, MINT_SOFT,
     "Giới hạn 5 – 38 °C bao trùm hoàn toàn mức 15 – 30 °C và trùng đúng khoảng thuận lợi → sinh trưởng tốt."),
    ("Loài cá C  (34 °C – 45 °C)", "KHÔNG NÊN NHẬP", ROSE, ROSE_SOFT,
     "Nhiệt độ địa phương (15 – 30 °C) thấp hơn giới hạn dưới (34 °C) → cá C sẽ chết rét."),
]
for idx, (sp, verdict, col, soft, reason) in enumerate(species_eval):
    sy = 1.94 + idx * 1.26
    add_rect(s12, 8.32, sy, 4.26, 1.14, fill=soft, border=col, border_pt=1.3, rounded=True, radius=0.08)
    add_text(s12, 8.46, sy + 0.08, 2.40, 0.32, sp, size=12.5, bold=True, color=SLATE_DARK)
    add_badge(s12, 10.88, sy + 0.08, 1.58, 0.28, verdict, bg=col, fg=WHITE, size=9.5)
    add_text(s12, 8.46, sy + 0.42, 4.00, 0.66, reason, size=12, color=SLATE_DARK, line_spacing=1.18)

# Conclusion banner
add_rect(s12, 8.32, 5.76, 4.26, 0.86, fill=FOREST, rounded=True, radius=0.12)
add_text(s12, 8.46, 5.84, 3.98, 0.72,
         "KẾT LUẬN: Chọn nhập nội LOÀI CÁ B\nđể đạt tỉ lệ sống và năng suất cao nhất!",
         size=13.5, bold=True, color=AMBER_BRIGHT, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# SLIDE 13: VẬN DỤNG 2 & EM CÓ BIẾT (TRANG 173)
# ==============================================================================
s13 = prs.slides.add_slide(BLANK)
add_chrome(s13, "VẬN DỤNG 2 & MỞ RỘNG (TR. 173)", "Trồng cây dưới tán rừng & Nhân tố tác động nhiều thế hệ", 13, badge_bg=TEAL)

# Left panel: Van dung 2 (Cay duoi tan rung)
add_rect(s13, 0.55, 1.26, 6.20, 5.54, fill=WHITE, border=EMERALD, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s13, 0.70, 1.40, 5.90, 0.48, fill=EMERALD, rounded=True, radius=0.18)
add_text(s13, 0.85, 1.46, 5.60, 0.36, "VẬN DỤNG 2: CÂY TRỒNG DƯỚI TÁN RỪNG", size=14, bold=True, color=WHITE)

add_text(s13, 0.75, 1.98, 5.80, 0.58,
         "Tại sao một số loài cây nếu được trồng dưới tán rừng thì cho năng suất cao hơn khi trồng ở nơi trống trải?",
         size=13.8, bold=True, color=FOREST, line_spacing=1.18)

add_picture_fit(s13, IMG_LIGHT_DIAG, 0.75, 2.60, 5.80, 2.24)

add_rect(s13, 0.75, 4.96, 5.80, 1.66, fill=MINT_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s13, 0.92, 5.04, 5.48, 1.50, [
    [("Giải thích: ", True, False, FOREST),
     ("Đó là các loài ", False, False, SLATE_DARK), ("cây ưa bóng", True, False, EMERALD),
     (" (sâm Ngọc Linh, thảo quả, gừng, nghệ, lá lốt...). Dưới tán rừng có cường độ ánh sáng yếu/tán xạ và độ ẩm phù hợp giới hạn sinh thái của chúng.", False, False, SLATE_DARK)],
    [("→ Nếu trồng nơi trống trải nắng gắt, lá dễ bị cháy nắng, mất nước mạnh, quang hợp kém → năng suất giảm.", True, False, TEAL)]
], size=12.8, line_spacing=1.2, space_after=4)

# Right panel: Em co biet (Multi-generational impact)
add_rect(s13, 7.00, 1.26, 5.78, 5.54, fill=WHITE, border=ROSE, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s13, 7.15, 1.40, 5.48, 0.48, fill=ROSE, rounded=True, radius=0.18)
add_text(s13, 7.30, 1.46, 5.18, 0.36, "EM CÓ BIẾT?  •  TÁC ĐỘNG QUA NHIỀU THẾ HỆ", size=14, bold=True, color=WHITE)

add_rect(s13, 7.22, 1.98, 5.34, 1.30, fill=SKY_SOFT, border=BLUE, border_pt=1.1, rounded=True, radius=0.08)
add_rich_paragraphs(s13, 7.40, 2.08, 4.98, 1.12, [
    [("Tác động trong 1 đời cá thể:", True, False, BLUE)],
    [("Phần lớn nhân tố sinh thái thông thường (nhiệt độ, ánh sáng, chất dinh dưỡng...) chỉ tác động trực tiếp trong một đời cá thể.", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.24, space_after=4)

add_rect(s13, 7.22, 3.46, 5.34, 1.85, fill=ROSE_SOFT, border=ROSE, border_pt=1.3, rounded=True, radius=0.08)
add_rich_paragraphs(s13, 7.40, 3.56, 4.98, 1.68, [
    [("Tác động kéo dài qua NHIỀU THẾ HỆ:", True, False, ROSE)],
    [("Một số nhân tố đặc biệt nguy hại như ", False, False, SLATE_DARK),
     ("vũ khí hạt nhân (phóng xạ), chất độc màu da cam (dioxin)...", True, False, ROSE),
     (" có thể làm biến đổi vật chất di truyền, khiến nhiều thế hệ con người và sinh vật bị dị dạng, dị tật bẩm sinh.", False, False, SLATE_DARK)]
], size=13.5, line_spacing=1.24, space_after=4)

add_rect(s13, 7.22, 5.50, 5.34, 1.12, fill=AMBER_SOFT, border=AMBER, border_pt=1.2, rounded=True, radius=0.08)
add_text(s13, 7.40, 5.60, 4.98, 0.92,
         "Thông điệp: Bảo vệ môi trường sống trong lành và chung tay vì hoà bình chính là bảo vệ tương lai của muôn loài và các thế hệ mai sau.",
         size=13, bold=True, italic=True, color=FOREST, line_spacing=1.25)


# ==============================================================================
# SLIDE 14: TỔNG KẾT BÀI HỌC (EM ĐÃ HỌC & EM CÓ THỂ — TR. 173)
# ==============================================================================
s14 = prs.slides.add_slide(BLANK)
add_chrome(s14, "TỔNG KẾT BÀI HỌC", "Em đã học & Em có thể vận dụng", 14, badge_bg=FOREST)

# Left panel: EM DA HOC
add_rect(s14, 0.55, 1.30, 6.45, 5.48, fill=WHITE, border=TEAL, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s14, 0.70, 1.44, 6.15, 0.56, fill=TEAL, rounded=True, radius=0.18)
add_text(s14, 0.78, 1.52, 6.00, 0.40, "EM ĐÃ HỌC", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

learned = [
    ("1", "Môi trường sống",
     "Môi trường sống của sinh vật bao gồm các nhân tố xung quanh sinh vật, có ảnh hưởng trực tiếp hoặc gián tiếp đến sự tồn tại và phát triển của chúng."),
    ("2", "Nhân tố sinh thái",
     "Các nhân tố trong môi trường ảnh hưởng đến sự tồn tại và phát triển của sinh vật được gọi là các nhân tố sinh thái (gồm nhân tố vô sinh và nhân tố hữu sinh)."),
    ("3", "Giới hạn sinh thái",
     "Giới hạn sinh thái là khoảng giá trị của một nhân tố sinh thái mà trong khoảng đó, sinh vật có thể tồn tại và phát triển."),
]
for i, (num, hdr, body) in enumerate(learned):
    ly = 2.18 + i * 1.48
    add_rect(s14, 0.80, ly, 5.95, 1.32, fill=MINT_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
    add_oval(s14, 0.98, ly + 0.36, 0.58, 0.58, fill=TEAL)
    add_text(s14, 0.98, ly + 0.45, 0.58, 0.40, num, size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s14, 1.70, ly + 0.12, 4.92, 1.12, [
        [(hdr, True, False, FOREST)],
        [(body, False, False, SLATE_DARK)]
    ], size=13.5, line_spacing=1.2, space_after=2)

# Right panel: EM CO THE
add_rect(s14, 7.25, 1.30, 5.53, 5.48, fill=WHITE, border=PURPLE, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s14, 7.40, 1.44, 5.23, 0.56, fill=PURPLE, rounded=True, radius=0.18)
add_text(s14, 7.48, 1.52, 5.08, 0.40, "EM CÓ THỂ", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

can_do = [
    ("01", "Chăm sóc sức khoẻ & sinh vật",
     "Trên cơ sở kiến thức về môi trường sống, có thể tự bảo vệ, chăm sóc sức khoẻ bản thân và chăm sóc tốt vật nuôi, cây trồng."),
    ("02", "Đánh giá nhập nội giống mới",
     "Vận dụng kiến thức về giới hạn sinh thái vào việc chăm sóc và đánh giá khả năng nhập nội vật nuôi, cây trồng phù hợp khí hậu địa phương."),
]
for i, (num, hdr, body) in enumerate(can_do):
    cy = 2.22 + i * 2.10
    add_rect(s14, 7.50, cy, 5.03, 1.88, fill=PURPLE_SOFT, border=PURPLE, border_pt=1.1, rounded=True, radius=0.10)
    add_badge(s14, 7.72, cy + 0.18, 0.72, 0.34, num, bg=PURPLE, fg=WHITE, size=12)
    add_text(s14, 8.56, cy + 0.18, 3.80, 0.36, hdr, size=14.5, bold=True, color=PURPLE)
    add_text(s14, 7.72, cy + 0.66, 4.60, 1.08, body, size=14, color=SLATE_DARK, line_spacing=1.28)


# ==============================================================================
# SLIDE 15: SECTION DIVIDER — LUYỆN TẬP & CỦNG CỐ
# ==============================================================================
s15 = prs.slides.add_slide(BLANK)
set_bg(s15, DARK_BG)
add_oval(s15, -1.5, -1.5, 4.2, 4.2, fill=DARK_CARD)
add_oval(s15, 10.6, 4.6, 4.0, 4.0, fill=DARK_CARD)
add_rect(s15, 0, 0, 13.333, 0.10, fill=AMBER_BRIGHT)

add_badge(s15, 4.75, 1.65, 3.83, 0.44, "LUYỆN TẬP  •  CỦNG CỐ KIẾN THỨC", bg=AMBER, fg=WHITE, size=12.5)
add_text(s15, 1.0, 2.35, 11.333, 1.15, "THỬ TÀI NHÀ SINH THÁI HỌC", size=44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s15, 5.4, 3.65, 2.53, 0.06, fill=DARK_ACCENT)
add_text(s15, 1.8, 3.95, 9.733, 0.85,
         "Cùng chinh phục 4 câu hỏi trắc nghiệm nhanh để kiểm tra mức độ nắm vững\nkiến thức Bài 41: Môi trường và các nhân tố sinh thái!",
         size=18, color=MINT_MED, align=PP_ALIGN.CENTER, line_spacing=1.35)

topics = ["4 Loại môi trường", "Vô sinh & Hữu sinh", "Cây ưa sáng – ưa bóng", "Giới hạn sinh thái"]
for i, t in enumerate(topics):
    add_badge(s15, 1.32 + i * 2.75, 5.35, 2.45, 0.48, t, bg=DARK_CARD, fg=DARK_ACCENT, size=12.5, radius=0.35)


# ==============================================================================
# SLIDES 16 – 19: 4 CÂU HỎI TRẮC NGHIỆM CỦNG CỐ
# ==============================================================================
quiz_list = [
    (16, "CÂU HỎI 1 / 4",
     "Giun đũa kí sinh trong ruột non của con người thuộc loại môi trường sống nào sau đây?",
     [("A", "Môi trường trên cạn."),
      ("B", "Môi trường trong đất."),
      ("C", "Môi trường sinh vật."),
      ("D", "Môi trường nước.")],
     2,
     "Cơ thể động vật, thực vật và con người là môi trường sống của nhiều loài sinh vật kí sinh, cộng sinh → Môi trường sinh vật."),
    (17, "CÂU HỎI 2 / 4",
     "Nhóm nào sau đây CHỈ gồm các nhân tố sinh thái vô sinh?",
     [("A", "Ánh sáng, nhiệt độ, độ ẩm, gió."),
      ("B", "Nước, đất, giun đất, vi khuẩn."),
      ("C", "Ánh sáng, khí O₂, cây xanh, nhiệt độ."),
      ("D", "Con người, độ ẩm, gió, đàn bò.")],
     0,
     "Ánh sáng, nhiệt độ, độ ẩm, gió đều là các yếu tố không sống của môi trường (nhân tố vô sinh). Các đáp án khác đều có yếu tố sống."),
    (18, "CÂU HỎI 3 / 4",
     "Nhóm thực vật nào sau đây gồm các loài CÂY ƯA BÓNG, thường phát triển tốt dưới tán rừng hoặc nơi ít ánh sáng?",
     [("A", "Cây phượng vĩ, cây lúa, cây ngô."),
      ("B", "Cây lá lốt, cây dương xỉ, cây vạn niên thanh."),
      ("C", "Cây phi lao, cây bạch đàn, cây hướng dương."),
      ("D", "Cây dừa, cây xoài, cây xà cừ.")],
     1,
     "Cây lá lốt, dương xỉ, vạn niên thanh thích nghi với cường độ ánh sáng yếu/tán xạ và độ ẩm cao dưới tán cây."),
    (19, "CÂU HỎI 4 / 4",
     "Cá rô phi ở Việt Nam có giới hạn sinh thái về nhiệt độ từ 5,6 °C đến 42 °C và điểm cực thuận là 30 °C. Phát biểu nào sau đây ĐÚNG?",
     [("A", "Cá rô phi sinh trưởng tốt nhất ở nhiệt độ 5,6 °C."),
      ("B", "Ở nhiệt độ 45 °C, cá rô phi vẫn phát triển bình thường."),
      ("C", "Nhiệt độ 30 °C là mức nhiệt độ tối ưu cho cá rô phi sinh trưởng."),
      ("D", "Giới hạn dưới về nhiệt độ của cá rô phi là 42 °C.")],
     2,
     "30 °C là điểm cực thuận (sinh trưởng tối đa). Dưới 5,6 °C (giới hạn dưới) hoặc trên 42 °C (giới hạn trên), cá rô phi sẽ chết."),
]

for pnum, qtag, qtext, opts, correct_idx, explain in quiz_list:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"LUYỆN TẬP  •  {qtag}", "Trắc nghiệm củng cố kiến thức", pnum, badge_bg=AMBER)

    # Question banner
    add_rect(sq, 0.55, 1.24, 12.23, 1.44, fill=FOREST, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=AMBER_BRIGHT, fg=SLATE_DARK, size=11)
    add_text(sq, 0.80, 1.76, 11.75, 0.84, qtext, size=17.5, bold=True, color=WHITE, line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE)

    # 2x2 Options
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
        # Letter badge
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=EMERALD if is_ans else TEAL)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        # Text
        ty_off = 0.28 if is_ans else 0.18
        add_text(sq, ox + 1.02, oy + ty_off, ow - 1.25, oh - ty_off - 0.14, otxt, size=15.5, bold=is_ans,
                 color=FOREST if is_ans else SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if is_ans:
            add_badge(sq, ox + ow - 1.65, oy + 0.10, 1.50, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=EMERALD, fg=WHITE, size=9.5)

    # Explanation bar at bottom
    add_rect(sq, 0.55, 6.24, 12.23, 0.64, fill=AMBER_SOFT, border=AMBER, border_pt=1.2, rounded=True, radius=0.14)
    add_rich_paragraphs(sq, 0.78, 6.32, 11.78, 0.50, [
        [("Giải thích nhanh:  ", True, False, AMBER), (explain, False, False, SLATE_DARK)]
    ], size=13.5, line_spacing=1.15)


# ==============================================================================
# SLIDE 20: DẶN DÒ VỀ NHÀ & KẾT THÚC
# ==============================================================================
s20 = prs.slides.add_slide(BLANK)
set_bg(s20, DARK_BG)
add_oval(s20, -1.0, 5.1, 3.6, 3.6, fill=DARK_CARD)
add_oval(s20, 10.6, -1.2, 3.6, 3.6, fill=DARK_CARD)
add_rect(s20, 0, 0, 13.333, 0.10, fill=AMBER_BRIGHT)

# Left: Homework cards
add_badge(s20, 0.72, 0.72, 3.25, 0.38, "HƯỚNG DẪN TỰ HỌC Ở NHÀ", bg=AMBER, fg=WHITE, size=11.5)
add_text(s20, 0.72, 1.24, 6.8, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws = [
    ("01", "Ôn tập trọng tâm",
     "Học thuộc mục Em đã học (SGK tr. 173) và vẽ sơ đồ tư duy tóm tắt 3 nội dung chính của Bài 41."),
    ("02", "Khảo sát thực tế quanh em",
     "Chọn 3 loài sinh vật quanh nhà (cây trồng hoặc vật nuôi), xác định môi trường sống và kể tên 4 nhân tố sinh thái ảnh hưởng đến chúng."),
    ("03", "Chuẩn bị bài mới",
     "Đọc trước Bài 42: Quần thể sinh vật — tìm hiểu khái niệm quần thể và các đặc trưng cơ bản của quần thể."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws):
    hy = 2.02 + i * 1.56
    add_rect(s20, 0.72, hy, 7.05, 1.36, fill=DARK_CARD, border=TEAL, border_pt=1.2, rounded=True, radius=0.08)
    add_oval(s20, 0.94, hy + 0.34, 0.66, 0.66, fill=AMBER_BRIGHT)
    add_text(s20, 0.94, hy + 0.44, 0.66, 0.46, num, size=18, bold=True, color=SLATE_DARK, align=PP_ALIGN.CENTER)
    add_text(s20, 1.78, hy + 0.16, 5.75, 0.36, title_hw, size=16, bold=True, color=DARK_ACCENT)
    add_text(s20, 1.78, hy + 0.54, 5.75, 0.72, desc_hw, size=13.5, color=WHITE, line_spacing=1.25)

# Right: Warm Closing Panel
add_rect(s20, 8.15, 1.24, 4.46, 5.38, fill=WHITE, border=DARK_ACCENT, border_pt=2.2, rounded=True, radius=0.06)
add_picture_fit(s20, IMG_COVER_ECO, 8.35, 1.42, 4.06, 3.25)
add_rect(s20, 9.65, 4.82, 1.46, 0.05, fill=AMBER_BRIGHT)
add_text(s20, 8.35, 5.02, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=FOREST, align=PP_ALIGN.CENTER)
add_text(s20, 8.35, 5.56, 4.06, 0.85,
         "Chúc các em học tốt môn Khoa học tự nhiên\nvà luôn yêu thiên nhiên, bảo vệ môi trường!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.3)

# Save presentation
prs.save(OUT_PPTX)
print("Successfully generated:", OUT_PPTX)
print("Total slides:", len(prs.slides))
