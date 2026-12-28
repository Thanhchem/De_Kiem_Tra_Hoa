import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

ASSETS = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145\scratch\assets_b46"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN6_Bai46_Nang_Luong_Va_Su_Truyen_Nang_Luong.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

IMG_COVER     = os.path.join(ASSETS, "diagram_cover_b46.png")
IMG_MO_DAU    = os.path.join(ASSETS, "hinh_mo_dau_nang_luong.png")
IMG_HINH_46_1 = os.path.join(ASSETS, "hinh_46_1_tac_dong_gio.png")
IMG_HINH_46_2 = os.path.join(ASSETS, "hinh_46_2_thoi_xe.png")
IMG_JOULE     = os.path.join(ASSETS, "diagram_joule_scale.png")
IMG_TRUYEN    = os.path.join(ASSETS, "diagram_truyen_nang_luong.png")

# Palette — Solar Violet & Radiant Orange (KHTN 6 Chương IX: Năng lượng)
PLUM         = RGBColor(59, 7, 100)     # #3B0764 (Cover, dividers, primary)
PLUM_CARD    = RGBColor(88, 28, 135)    # #581C87
VIOLET       = RGBColor(126, 34, 206)   # #7E22CE (Signature SGK purple)
VIOLET_SOFT  = RGBColor(243, 232, 255)  # #F3E8FF
SOLAR        = RGBColor(234, 88, 12)    # #EA580C (Signature SGK orange)
SOLAR_BRIGHT = RGBColor(249, 115, 22)   # #F97316
SOLAR_SOFT   = RGBColor(255, 237, 213)  # #FFEDD5
AMBER        = RGBColor(217, 119, 6)    # #D97706
AMBER_BRIGHT = RGBColor(245, 158, 11)   # #F59E0B
AMBER_SOFT   = RGBColor(254, 243, 199)  # #FEF3C7
SKY          = RGBColor(2, 132, 199)    # #0284C7
SKY_SOFT     = RGBColor(224, 242, 254)  # #E0F2FE
EMERALD      = RGBColor(5, 150, 105)    # #059669
MINT_SOFT    = RGBColor(236, 253, 245)  # #ECFDF5
CRIMSON      = RGBColor(225, 29, 72)    # #E11D48
ROSE_SOFT    = RGBColor(255, 241, 242)  # #FFF1F2

LIGHT_BG     = RGBColor(251, 249, 253)  # #FBF9FD
WHITE        = RGBColor(255, 255, 255)
SLATE_DARK   = RGBColor(30, 41, 59)
SLATE_MED    = RGBColor(71, 85, 105)
SLATE_MUTED  = RGBColor(100, 116, 139)
BORDER_LIGHT = RGBColor(216, 205, 230)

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

def add_badge(slide, x, y, w, h, text, bg=VIOLET, fg=WHITE, size=11, bold=True, radius=0.45):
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

def add_chrome(slide, section_label, title, page_num, badge_bg=VIOLET):
    set_bg(slide, LIGHT_BG)
    add_rect(slide, 0, 0, 10.2, 0.08, fill=VIOLET)
    add_rect(slide, 10.2, 0, 3.133, 0.08, fill=SOLAR_BRIGHT)
    badge_w = max(2.2, min(4.8, len(section_label) * 0.115 + 0.55))
    add_badge(slide, 0.55, 0.20, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    add_text(slide, 0.55, 0.54, 12.23, 0.48, title, size=23.5, bold=True, color=PLUM)
    add_rect(slide, 0.55, 1.05, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.8, 0.30,
             "KHTN 6 (Kết nối tri thức)  •  Chương IX: Năng lượng  •  Bài 46: Năng lượng và sự truyền năng lượng",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.78, 7.08, 1.00, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=VIOLET_SOFT, fg=PLUM, size=10, bold=True)


# ==============================================================================
# SLIDE 1: TRANG BÌA (COVER)
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, PLUM)
add_oval(s1, -1.2, 5.1, 3.8, 3.8, fill=PLUM_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=PLUM_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=SOLAR_BRIGHT)

add_badge(s1, 0.72, 0.88, 3.85, 0.38, "KHOA HỌC TỰ NHIÊN 6  •  CHƯƠNG IX", bg=SOLAR, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.48, 6.8, 0.44, "CHỦ ĐỀ NĂNG LƯỢNG", size=17, bold=True, color=AMBER_BRIGHT)
add_text(s1, 0.72, 2.02, 7.1, 0.60, "BÀI 46", size=28, bold=True, color=SOLAR_BRIGHT)
add_text(s1, 0.72, 2.66, 7.1, 1.95, "NĂNG LƯỢNG VÀ\nSỰ TRUYỀN NĂNG LƯỢNG", size=38, bold=True, color=WHITE, line_spacing=1.14)
add_rect(s1, 0.72, 4.78, 2.2, 0.06, fill=AMBER_BRIGHT)
add_text(s1, 0.72, 5.05, 6.8, 0.85,
         "Khám phá năng lượng quanh ta, mối liên hệ giữa năng lượng – tác dụng lực,\nkhái niệm nhiên liệu, đơn vị Jun (J) và các cách truyền năng lượng.",
         size=15, color=SOLAR_SOFT, line_spacing=1.30)

add_rect(s1, 0.72, 6.18, 6.2, 0.62, fill=PLUM_CARD, border=SOLAR_BRIGHT, border_pt=1.2, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.32, 5.8, 0.36, "Bộ sách: Kết nối tri thức với cuộc sống   |   Trang 162 – 164",
         size=13, bold=True, color=WHITE)

add_rect(s1, 8.02, 0.78, 4.72, 5.92, fill=WHITE, border=AMBER_BRIGHT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER, 8.14, 0.90, 4.48, 5.15)
add_text(s1, 8.15, 6.14, 4.46, 0.42, "Năng lượng, đơn vị đo & các cách truyền năng lượng",
         size=11.5, bold=True, color=PLUM, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 2: MỤC TIÊU BÀI HỌC (TR. 162)
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU BÀI HỌC", "Sau bài học này, em sẽ nắm vững 3 mục tiêu sau (SGK tr. 162)", 2, badge_bg=VIOLET)

goals46 = [
    ("01", "NĂNG LƯỢNG & TÁC DỤNG LỰC", SKY, SKY_SOFT,
     "Từ tranh ảnh (hình vẽ, học liệu điện tử), hiện tượng trong khoa học hoặc thực tế, lấy được ví dụ để chứng tỏ năng lượng đặc trưng cho khả năng tác dụng lực."),
    ("02", "KHÁI NIỆM NHIÊN LIỆU", SOLAR, SOLAR_SOFT,
     "Nêu được: Vật liệu giải phóng năng lượng, tạo ra nhiệt và ánh sáng khi bị đốt cháy gọi là nhiên liệu (than, gỗ, xăng, dầu, khí đốt...)."),
    ("03", "SỰ TRUYỀN NĂNG LƯỢNG", EMERALD, MINT_SOFT,
     "Nêu được sự truyền năng lượng từ vật này sang vật khác trong một số trường hợp đơn giản trong thực tiễn (qua tác dụng lực và qua truyền nhiệt)."),
]
gw = 3.82
ggap = 0.38
for i, (num, gt, col, soft, gd) in enumerate(goals46):
    gx = 0.55 + i * (gw + ggap)
    add_rect(s2, gx, 1.44, gw, 4.98, fill=WHITE, border=col, border_pt=1.6, rounded=True, radius=0.06)
    add_rect(s2, gx + 0.14, 1.58, gw - 0.28, 0.48, fill=col, rounded=True, radius=0.20)
    add_text(s2, gx + 0.20, 1.66, gw - 0.40, 0.34, f"MỤC TIÊU {num}", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_oval(s2, gx + 1.48, 2.26, 0.86, 0.86, fill=soft, border=col, border_pt=2.0)
    add_text(s2, gx + 1.48, 2.40, 0.86, 0.55, num, size=24, bold=True, color=col, align=PP_ALIGN.CENTER)
    add_text(s2, gx + 0.24, 3.28, gw - 0.48, 0.50, gt, size=14.5, bold=True, color=PLUM, align=PP_ALIGN.CENTER)
    add_text(s2, gx + 0.26, 3.92, gw - 0.52, 2.30, gd, size=14.2, color=SLATE_DARK, line_spacing=1.32)

add_rect(s2, 0.55, 6.56, 12.23, 0.38, fill=VIOLET_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.35)
add_text(s2, 0.75, 6.61, 11.8, 0.28,
         "Hành trình khám phá: Quan sát tranh năng lượng → Thực hành thổi xe đồ chơi → Tìm hiểu đơn vị Jun (J) → Truyền năng lượng!",
         size=12.2, bold=True, color=VIOLET, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 3: KHỞI ĐỘNG — BỨC TRANH NĂNG LƯỢNG QUANH TA (TR. 162)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "HOẠT ĐỘNG KHỞI ĐỘNG (TR. 162)", "Trong hình dưới đây có những dạng năng lượng nào em đã biết?", 3, badge_bg=SOLAR)

# Left: Panoramic SGK scene
add_rect(s3, 0.55, 1.24, 7.55, 5.56, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s3, IMG_MO_DAU, 0.70, 1.42, 7.25, 4.55)
add_badge(s3, 2.05, 6.18, 4.55, 0.36, "Tranh mở đầu Chương IX – Năng lượng (SGK tr. 162)", bg=PLUM, fg=WHITE, size=11)

# Right: Answer key discovering 6 energy types in the scene
add_rect(s3, 8.32, 1.24, 4.46, 5.56, fill=WHITE, border=SOLAR, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s3, 8.46, 1.38, 4.18, 0.48, fill=SOLAR, rounded=True, radius=0.18)
add_text(s3, 8.56, 1.45, 3.98, 0.34, "KHÁM PHÁ 6 NĂNG LƯỢNG TRONG TRANH", size=12.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

found_e = [
    ("1. Năng lượng Mặt Trời", "Ánh sáng & nhiệt Mặt Trời, pin mặt trời trên mái nhà.", AMBER, AMBER_SOFT),
    ("2. Năng lượng gió", "Làm quay các cánh quạt của tua-bin gió trên đồi.", SKY, SKY_SOFT),
    ("3. Năng lượng nước chảy", "Dòng nước từ đập thuỷ điện làm quay máy phát điện.", SKY, SKY_SOFT),
    ("4. Năng lượng điện", "Đường dây tải điện, chiếu sáng nhà cửa, sạc ô tô điện.", VIOLET, VIOLET_SOFT),
    ("5. Nhiệt năng / Nhiên liệu", "Nhà máy nhiệt điện (đốt than), tàu chạy trên biển.", SOLAR, SOLAR_SOFT),
    ("6. Năng lượng ở cây xanh", "Cây cối hấp thụ ánh sáng Mặt Trời để lớn lên xanh tốt.", EMERALD, MINT_SOFT),
]
for i, (et, ed, col, soft) in enumerate(found_e):
    ey = 1.98 + i * 0.79
    add_rect(s3, 8.48, ey, 4.14, 0.71, fill=soft, border=col, border_pt=1.0, rounded=True, radius=0.12)
    add_rich_paragraphs(s3, 8.60, ey + 0.04, 3.90, 0.63, [
        [(et, True, False, col)],
        [(ed, False, False, SLATE_DARK)]
    ], size=11.2, line_spacing=1.12, space_after=1)


# ==============================================================================
# SLIDE 4: PHẦN I — NĂNG LƯỢNG (TR. 162)
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "PHẦN I • NĂNG LƯỢNG", "Nhận biết năng lượng qua tác dụng của nó", 4, badge_bg=VIOLET)

# Top core insight
add_rect(s4, 0.55, 1.22, 12.23, 0.88, fill=VIOLET_SOFT, border=VIOLET, border_pt=1.6, rounded=True, radius=0.08)
add_rect(s4, 0.55, 1.22, 0.14, 0.88, fill=VIOLET)
add_text(s4, 0.88, 1.38, 11.70, 0.56,
         "Chúng ta KHÔNG NHÌN THẤY năng lượng, nhưng có thể CẢM NHẬN ĐƯỢC TÁC DỤNG của nó trong mọi hoạt động!",
         size=16, bold=True, color=PLUM, valign=MSO_ANCHOR.MIDDLE)

# 3 Vivid Example Cards
ex_cards = [
    ("01", "CON NGƯỜI HOẠT ĐỘNG", SOLAR, SOLAR_SOFT,
     "Nguồn năng lượng:\nDự trữ trong THỨC ĂN",
     "Mọi hoạt động hằng ngày của chúng ta (đi lại, học tập, vui chơi, suy nghĩ...) đều cần năng lượng lấy từ thức ăn."),
    ("02", "ĐÈN PIN PHÁT SÁNG", SKY, SKY_SOFT,
     "Nguồn năng lượng:\nDự trữ trong PIN",
     "Khi lắp pin vào đèn pin và bật công tắc, bóng đèn phát sáng nhờ năng lượng dự trữ bên trong viên pin."),
    ("03", "CÂY CỐI SINH TRƯỞNG", EMERALD, MINT_SOFT,
     "Nguồn năng lượng:\nÁNH SÁNG MẶT TRỜI",
     "Cây cối có thể lớn lên, quang hợp, ra hoa và kết trái nhờ hấp thụ năng lượng từ ánh sáng Mặt Trời."),
]
ew = 3.82
egap = 0.38
for i, (num, et, col, soft, src, desc) in enumerate(ex_cards):
    ex = 0.55 + i * (ew + egap)
    add_rect(s4, ex, 2.30, ew, 3.22, fill=WHITE, border=col, border_pt=1.5, rounded=True, radius=0.06)
    add_rect(s4, ex + 0.14, 2.44, ew - 0.28, 0.46, fill=col, rounded=True, radius=0.20)
    add_text(s4, ex + 0.20, 2.51, ew - 0.40, 0.32, f"{num}. {et}", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(s4, ex + 0.18, 3.04, ew - 0.36, 0.78, fill=soft, border=BORDER_LIGHT, rounded=True, radius=0.10)
    add_text(s4, ex + 0.26, 3.10, ew - 0.52, 0.66, src, size=13, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s4, ex + 0.22, 3.96, ew - 0.44, 1.40, desc, size=13.5, color=SLATE_DARK, line_spacing=1.26)

# Bottom Question & Answer box (SGK tr. 162)
add_rect(s4, 0.55, 5.72, 12.23, 1.14, fill=AMBER_SOFT, border=AMBER, border_pt=1.5, rounded=True, radius=0.08)
add_rich_paragraphs(s4, 0.80, 5.82, 11.75, 0.94, [
    [("Câu hỏi (tr. 162): ", True, False, AMBER),
     ("Nếu không có năng lượng của thức ăn, của pin, của ánh sáng Mặt Trời thì các hiện tượng trên có diễn ra được không?", True, True, PLUM)],
    [("→ TRẢ LỜI: KHÔNG THỂ DIỄN RA ĐƯỢC! ", True, False, CRIMSON),
     ("Mọi hoạt động sống và mọi biến đổi trong tự nhiên đều cần phải có năng lượng.", True, False, SLATE_DARK)]
], size=14, line_spacing=1.25, space_after=4)


# ==============================================================================
# SLIDE 5: PHẦN II — NĂNG LƯỢNG VÀ TÁC DỤNG LỰC (HÌNH 46.1, TR. 163)
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "PHẦN II • NĂNG LƯỢNG & TÁC DỤNG LỰC", "Tác động của gió chứng tỏ mối liên hệ giữa năng lượng và lực", 5, badge_bg=SKY)

# Top crisp Hinh 46.1 (3 circles)
add_rect(s5, 0.55, 1.22, 12.23, 2.48, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s5, IMG_HINH_46_1, 1.50, 1.32, 10.30, 1.92)
add_badge(s5, 4.35, 3.30, 4.63, 0.30, "Hình 46.1. Tác động của gió (SGK tr. 163)", bg=PLUM, fg=WHITE, size=10.5)

# 3 Progressive Strength Cards aligned right below the 3 circles
winds = [
    ("1. GIÓ NHẸ", EMERALD, MINT_SOFT, "Năng lượng NHỎ", "Tác dụng lực nhỏ → chỉ đủ làm quay chiếc chong chóng giấy nhẹ."),
    ("2. GIÓ MẠNH", SKY, SKY_SOFT, "Năng lượng LỚN", "Tác dụng lực mạnh → làm quay cánh quạt khổng lồ của tua-bin phát điện."),
    ("3. LỐC XOÁY", CRIMSON, ROSE_SOFT, "Năng lượng CỰC LỚN", "Tác dụng lực cực mạnh → có thể cuốn bay, phá huỷ cả nhà cửa, công trình!"),
]
ww = 3.82
wgap = 0.38
for i, (wt, col, soft, elvl, wdesc) in enumerate(winds):
    wx = 0.55 + i * (ww + wgap)
    add_rect(s5, wx, 3.86, ww, 1.78, fill=soft, border=col, border_pt=1.4, rounded=True, radius=0.08)
    add_badge(s5, wx + 0.16, 3.98, 1.55, 0.32, wt, bg=col, fg=WHITE, size=11)
    add_text(s5, wx + 1.80, 4.00, 1.88, 0.30, elvl, size=11.5, bold=True, color=col, align=PP_ALIGN.RIGHT)
    add_text(s5, wx + 0.18, 4.42, ww - 0.36, 1.12, wdesc, size=13, color=SLATE_DARK, line_spacing=1.22)

# Bottom 2 Key Conclusions from Group Discussion
add_rect(s5, 0.55, 5.82, 5.95, 1.04, fill=PLUM, rounded=True, radius=0.10)
add_text(s5, 0.78, 5.92, 5.50, 0.84,
         "KẾT LUẬN 1: Năng lượng càng nhiều\n→ Lực tác dụng có thể càng MẠNH!",
         size=14.5, bold=True, color=AMBER_BRIGHT, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

add_rect(s5, 6.83, 5.82, 5.95, 1.04, fill=VIOLET, rounded=True, radius=0.10)
add_text(s5, 7.06, 5.92, 5.50, 0.84,
         "KẾT LUẬN 2: Năng lượng càng nhiều\n→ Thời gian tác dụng của lực có thể càng DÀI!",
         size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)


# ==============================================================================
# SLIDE 6: THỰC HÀNH — THỔI XE ĐỒ CHƠI (HÌNH 46.2, TR. 163)
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_chrome(s6, "THỰC HÀNH • HÌNH 46.2 (TR. 163)", "Thí nghiệm 1: Thổi xe đồ chơi & Mở rộng ví dụ", 6, badge_bg=EMERALD)

# Left: Authentic Hinh 46.2 + Prep
add_rect(s6, 0.55, 1.24, 5.75, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s6, IMG_HINH_46_2, 0.72, 1.38, 5.41, 3.05)
add_badge(s6, 1.35, 4.52, 4.15, 0.34, "Hình 46.2. Thí nghiệm liên hệ năng lượng và lực", bg=PLUM, fg=WHITE, size=10.5)

add_rect(s6, 0.75, 4.98, 5.35, 1.66, fill=MINT_SOFT, border=EMERALD, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s6, 0.90, 5.06, 5.06, 1.50, [
    [("Cách tiến hành thí nghiệm:", True, False, EMERALD)],
    [("• Chuẩn bị: Vài chiếc xe đồ chơi giống nhau và một số ống hút.", False, False, SLATE_DARK)],
    [("• Thao tác: Thổi hơi qua ống hút hướng vào đuôi xe để tạo lực đẩy đủ mạnh làm xe đồ chơi chuyển động về phía trước.", False, False, SLATE_DARK)],
], size=12.8, line_spacing=1.22, space_after=4)

# Right: Answers to a), b) & Q2
add_rect(s6, 6.55, 1.24, 6.23, 3.55, fill=WHITE, border=SKY, border_pt=1.5, rounded=True, radius=0.06)
add_rect(s6, 6.70, 1.38, 5.93, 0.46, fill=SKY, rounded=True, radius=0.18)
add_text(s6, 6.82, 1.44, 5.68, 0.34, "THẢO LUẬN THÍ NGHIỆM (CÂU a & b)", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rich_paragraphs(s6, 6.76, 1.96, 5.82, 2.70, [
    [("a) Muốn xe chạy NHANH hơn và XA hơn phải làm thế nào?", True, False, SKY)],
    [("→ Phải thổi hơi MẠNH hơn và thổi liên tục LÂU hơn để truyền nhiều năng lượng hơn cho chiếc xe.", False, False, SLATE_DARK)],
    [("b) Mối quan hệ giữa năng lượng với độ lớn và thời gian lực tác dụng:", True, False, PLUM)],
    [("→ Năng lượng truyền cho vật càng lớn thì độ lớn lực tác dụng càng mạnh và thời gian lực tác dụng càng dài.", False, False, SLATE_DARK)],
    [("★ KẾT LUẬN: Năng lượng đặc trưng cho khả năng tác dụng lực!", True, False, SOLAR)],
], size=13.2, line_spacing=1.22, space_after=5)

add_rect(s6, 6.55, 4.98, 6.23, 1.84, fill=SOLAR_SOFT, border=SOLAR, border_pt=1.4, rounded=True, radius=0.06)
add_rich_paragraphs(s6, 6.76, 5.08, 5.82, 1.66, [
    [("Câu 2 (tr. 163): Thêm ví dụ liên hệ giữa năng lượng và tác dụng lực", True, False, SOLAR)],
    [("• Cầu thủ đá bóng mạnh (nhiều năng lượng) → bóng bay nhanh và xa hơn.", False, False, SLATE_DARK)],
    [("• Nước chảy xiết từ đập cao làm quay tua-bin thuỷ điện rất lớn.", False, False, SLATE_DARK)],
    [("• Búa giáng mạnh hơn → đóng đinh lún sâu vào tấm gỗ hơn.", False, False, SLATE_DARK)],
], size=12.8, line_spacing=1.20, space_after=3)


# ==============================================================================
# SLIDE 7: EM CÓ BIẾT — ĐƠN VỊ NĂNG LƯỢNG (JOULE — J, TR. 163)
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "EM CÓ BIẾT • TRANG 163", "Đơn vị đo năng lượng: Jun (J), Kilôjun (kJ) và Calo (cal)", 7, badge_bg=AMBER)

# Left: Crisp TikZ Joule visual diagram
add_rect(s7, 0.55, 1.24, 6.85, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s7, IMG_JOULE, 0.72, 1.40, 6.51, 5.26)

# Right: Biography + Quick Math Practice
add_rect(s7, 7.62, 1.24, 5.16, 2.48, fill=VIOLET_SOFT, border=VIOLET, border_pt=1.5, rounded=True, radius=0.06)
add_badge(s7, 7.82, 1.40, 3.80, 0.34, "NHÀ BÁC HỌC JAMES PRESCOTT JOULE", bg=VIOLET, fg=WHITE, size=10.5)
add_rich_paragraphs(s7, 7.82, 1.86, 4.76, 1.72, [
    [("• Tên đơn vị năng lượng là ", False, False, SLATE_DARK),
     ("jun (kí hiệu: J)", True, False, PLUM),
     (", đặt theo tên nhà vật lí học người Anh ", False, False, SLATE_DARK),
     ("James Prescott Joule (1818 – 1889)", True, False, VIOLET), (".", False, False, SLATE_DARK)],
    [("• Ông là người có đóng góp to lớn trong việc khám phá bản chất của nhiệt năng và định luật bảo toàn năng lượng.", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.24, space_after=5)

add_rect(s7, 7.62, 3.92, 5.16, 2.90, fill=WHITE, border=SOLAR, border_pt=1.5, rounded=True, radius=0.06)
add_rect(s7, 7.76, 4.06, 4.88, 0.44, fill=SOLAR, rounded=True, radius=0.18)
add_text(s7, 7.88, 4.12, 4.64, 0.32, "VẬN DỤNG ĐỔI ĐƠN VỊ NHANH", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rich_paragraphs(s7, 7.84, 4.64, 4.72, 2.04, [
    [("• 1 kJ  =  1 000 J   ⇒   2,5 kJ  =  2 500 J", True, False, SKY)],
    [("• 1 cal  ≈  4,2 J   ⇒   10 cal  ≈  42 J", True, False, SOLAR)],
    [("• Liên hệ thực tế: ", True, False, EMERALD),
     ("Trên vỏ hộp sữa, gói bánh thường ghi mức năng lượng theo đơn vị ", False, False, SLATE_DARK),
     ("kcal (ki-lô-ca-lo)", True, False, PLUM),
     (" hoặc ", False, False, SLATE_DARK),
     ("kJ", True, False, PLUM),
     (" giúp ta biết lượng năng lượng món ăn cung cấp!", False, False, SLATE_DARK)],
], size=13, line_spacing=1.24, space_after=6)


# ==============================================================================
# SLIDE 8: LUYỆN TẬP ĐIỀN TỪ (1)→(7) & KHÁI NIỆM NHIÊN LIỆU (TR. 164)
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "LUYỆN TẬP • TRANG 164", "Điền từ thích hợp & Tìm hiểu khái niệm Nhiên liệu", 8, badge_bg=SOLAR)

# Top Word Bank strip
add_rect(s8, 0.55, 1.20, 12.23, 0.68, fill=AMBER_SOFT, border=AMBER, border_pt=1.3, rounded=True, radius=0.14)
add_text(s8, 0.78, 1.36, 2.20, 0.36, "TỪ KHOÁ CHO SẴN:", size=12.5, bold=True, color=AMBER)
words = ["ánh sáng", "năng lượng", "nhiệt", "phát triển", "sống"]
for i, wtxt in enumerate(words):
    add_badge(s8, 2.95 + i * 1.92, 1.33, 1.72, 0.40, wtxt, bg=SOLAR, fg=WHITE, size=12.5)

# 3 Filled Sentence Cards (a, b, c)
add_rect(s8, 0.55, 2.06, 12.23, 3.48, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_rich_paragraphs(s8, 0.80, 2.20, 11.73, 3.22, [
    [("a) ", True, False, VIOLET),
     ("Năng lượng ", False, False, SLATE_DARK),
     ("(1) ánh sáng", True, False, SOLAR),
     (" của Mặt Trời chiếu xuống Trái Đất được các loài thực vật hấp thụ để ", False, False, SLATE_DARK),
     ("(2) sống", True, False, EMERALD),
     (" và ", False, False, SLATE_DARK),
     ("(3) phát triển", True, False, EMERALD), (".", False, False, SLATE_DARK)],
    [("b) ", True, False, VIOLET),
     ("(4) Năng lượng", True, False, SKY),
     (" dự trữ trong pin của điện thoại di động giúp điện thoại ghi và phát ra âm thanh, hình ảnh. ", False, False, SLATE_DARK),
     ("(5) Năng lượng", True, False, SKY),
     (" lưu trữ trong xăng, dầu cần cho hoạt động của xe máy, ô tô, máy bay, tàu thuỷ và các phương tiện giao thông khác.", False, False, SLATE_DARK)],
    [("c) ", True, False, VIOLET),
     ("Xăng, dầu và các chất đốt (than, gỗ, rác thải,...) được gọi là ", False, False, SLATE_DARK),
     ("nhiên liệu", True, False, CRIMSON),
     (". Chúng giải phóng ", False, False, SLATE_DARK),
     ("(6) năng lượng", True, False, SOLAR),
     (", tạo ra nhiệt và ", False, False, SLATE_DARK),
     ("(7) ánh sáng", True, False, SOLAR),
     (" khi bị đốt cháy.", False, False, SLATE_DARK)],
], size=15.2, line_spacing=1.32, space_after=12)

# Bottom Fuel Definition Callout (Goal 2!)
add_rect(s8, 0.55, 5.72, 12.23, 1.12, fill=ROSE_SOFT, border=CRIMSON, border_pt=1.8, rounded=True, radius=0.08)
add_rect(s8, 0.55, 5.72, 0.14, 1.12, fill=CRIMSON)
add_rich_paragraphs(s8, 0.85, 5.84, 11.75, 0.90, [
    [("GHI NHỚ – KHÁI NIỆM NHIÊN LIỆU:  ", True, False, CRIMSON),
     ("Vật liệu giải phóng năng lượng, tạo ra ", False, False, SLATE_DARK),
     ("nhiệt và ánh sáng", True, False, SOLAR),
     (" khi bị đốt cháy gọi là ", False, False, SLATE_DARK),
     ("nhiên liệu", True, False, PLUM),
     (" (Ví dụ: than đá, củi gỗ, xăng, dầu hoả, khí gas thiên nhiên...).", False, False, SLATE_DARK)]
], size=15.2, line_spacing=1.24)


# ==============================================================================
# SLIDE 9: PHẦN III — SỰ TRUYỀN NĂNG LƯỢNG (TR. 164)
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_chrome(s9, "PHẦN III • SỰ TRUYỀN NĂNG LƯỢNG", "Năng lượng truyền từ vật này sang vật khác như thế nào?", 9, badge_bg=VIOLET)

# Top core statement
add_rect(s9, 0.55, 1.22, 12.23, 0.82, fill=VIOLET_SOFT, border=VIOLET, border_pt=1.5, rounded=True, radius=0.08)
add_text(s9, 0.80, 1.34, 11.73, 0.58,
         "Năng lượng có thể truyền đi từ vật này sang vật khác, từ nơi này đến nơi khác bằng nhiều cách — phổ biến nhất là 2 cách sau:",
         size=15.2, bold=True, color=PLUM, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

# Centerpiece crisp TikZ 2-way energy transfer diagram
add_rect(s9, 0.55, 2.20, 12.23, 4.62, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s9, IMG_TRUYEN, 0.72, 2.34, 11.88, 4.34)


# ==============================================================================
# SLIDE 10: TỔNG KẾT BÀI HỌC (EM ĐÃ HỌC & EM CÓ THỂ — TR. 164)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "TỔNG KẾT BÀI HỌC", "Em đã học & Em có thể vận dụng (SGK tr. 164)", 10, badge_bg=PLUM)

# Left: EM DA HOC
add_rect(s10, 0.55, 1.28, 6.55, 5.52, fill=WHITE, border=VIOLET, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s10, 0.70, 1.42, 6.25, 0.54, fill=VIOLET, rounded=True, radius=0.18)
add_text(s10, 0.80, 1.50, 6.05, 0.38, "EM ĐÃ HỌC", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

learned46 = [
    ("1", "Mọi biến đổi đều cần năng lượng",
     "Mọi biến đổi trong tự nhiên đều cần năng lượng. Năng lượng đặc trưng cho khả năng tác dụng lực (đơn vị chuẩn là Jun – J)."),
    ("2", "Nhiên liệu là nguồn năng lượng đốt cháy",
     "Vật liệu giải phóng năng lượng, tạo ra nhiệt và ánh sáng khi bị đốt cháy gọi là nhiên liệu (than, gỗ, xăng, dầu...)."),
    ("3", "Sự truyền năng lượng",
     "Năng lượng có thể truyền từ vật này sang vật khác thông qua tác dụng lực và thông qua truyền nhiệt."),
]
for i, (num, hdr, body) in enumerate(learned46):
    ly = 2.12 + i * 1.52
    add_rect(s10, 0.78, ly, 6.08, 1.36, fill=VIOLET_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
    add_oval(s10, 0.94, ly + 0.39, 0.56, 0.56, fill=VIOLET)
    add_text(s10, 0.94, ly + 0.47, 0.56, 0.38, num, size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s10, 1.64, ly + 0.10, 5.08, 1.18, [
        [(hdr, True, False, PLUM)],
        [(body, False, False, SLATE_DARK)]
    ], size=13, line_spacing=1.2, space_after=2)

# Right: EM CO THE
add_rect(s10, 7.35, 1.28, 5.43, 5.52, fill=WHITE, border=SOLAR, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s10, 7.50, 1.42, 5.13, 0.54, fill=SOLAR, rounded=True, radius=0.18)
add_text(s10, 7.60, 1.50, 4.93, 0.38, "EM CÓ THỂ", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

can46 = [
    ("01", "Trình bày việc sử dụng năng lượng",
     "Trình bày được việc sử dụng năng lượng trong các hoạt động hằng ngày của bản thân và gia đình (ăn uống, học tập, chiếu sáng, đi lại...)."),
    ("02", "Nhận biết sự truyền năng lượng",
     "Nhận biết được sự truyền năng lượng qua tác dụng lực và qua truyền nhiệt trong một số tình huống đơn giản thường gặp hằng ngày."),
]
for i, (num, hdr, body) in enumerate(can46):
    cy = 2.22 + i * 2.15
    add_rect(s10, 7.58, cy, 4.96, 1.92, fill=SOLAR_SOFT, border=SOLAR, border_pt=1.1, rounded=True, radius=0.10)
    add_badge(s10, 7.76, cy + 0.18, 0.70, 0.34, num, bg=SOLAR, fg=WHITE, size=12)
    add_text(s10, 8.58, cy + 0.18, 3.84, 0.36, hdr, size=14, bold=True, color=SOLAR)
    add_text(s10, 7.76, cy + 0.68, 4.60, 1.10, body, size=13.5, color=SLATE_DARK, line_spacing=1.28)


# ==============================================================================
# SLIDE 11: SECTION DIVIDER — LUYỆN TẬP & CỦNG CỐ
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
set_bg(s11, PLUM)
add_oval(s11, -1.5, -1.5, 4.2, 4.2, fill=PLUM_CARD)
add_oval(s11, 10.6, 4.6, 4.0, 4.0, fill=PLUM_CARD)
add_rect(s11, 0, 0, 13.333, 0.10, fill=SOLAR_BRIGHT)

add_badge(s11, 4.75, 1.65, 3.83, 0.44, "LUYỆN TẬP  •  CỦNG CỐ KIẾN THỨC", bg=SOLAR, fg=WHITE, size=12.5)
add_text(s11, 1.0, 2.35, 11.333, 1.15, "THỬ TÀI CHUYÊN GIA NĂNG LƯỢNG", size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s11, 5.4, 3.65, 2.53, 0.06, fill=AMBER_BRIGHT)
add_text(s11, 1.8, 3.95, 9.733, 0.85,
         "Cùng trả lời nhanh 4 câu hỏi trắc nghiệm vui để kiểm tra kiến thức\nBài 46: Năng lượng và sự truyền năng lượng!",
         size=18, color=SOLAR_SOFT, align=PP_ALIGN.CENTER, line_spacing=1.35)

q_tags46 = ["Đơn vị Jun (J)", "Năng lượng & Lực", "Khái niệm Nhiên liệu", "Truyền năng lượng"]
for i, qt in enumerate(q_tags46):
    add_badge(s11, 1.32 + i * 2.75, 5.35, 2.45, 0.48, qt, bg=PLUM_CARD, fg=AMBER_BRIGHT, size=12.5, radius=0.35)


# ==============================================================================
# SLIDES 12 – 15: 4 CÂU HỎI TRẮC NGHIỆM CỦNG CỐ
# ==============================================================================
quiz46 = [
    (12, "CÂU HỎI 1 / 4",
     "Đơn vị đo năng lượng là Jun (kí hiệu J). Giá trị nào sau đây đổi đúng sang đơn vị Jun?",
     [("A", "1 kJ = 100 J."),
      ("B", "1 kJ = 1 000 J."),
      ("C", "1 cal ≈ 42 J."),
      ("D", "1 kJ = 10 J.")],
     1,
     "Theo quy ước chuẩn: 1 kJ = 1 000 J và 1 cal ≈ 4,2 J (1 J là năng lượng nâng vật nặng 1 N lên cao 1 m)."),
    (13, "CÂU HỎI 2 / 4",
     "Trong thí nghiệm thổi xe đồ chơi bằng ống hút (Hình 46.2), muốn xe chuyển động nhanh hơn và xa hơn thì cần làm gì?",
     [("A", "Thổi hơi thật nhẹ và ngắn để tiết kiệm sức."),
      ("B", "Đặt ống hút ra thật xa chiếc xe đồ chơi."),
      ("C", "Thổi hơi mạnh hơn và thổi trong thời gian dài hơn."),
      ("D", "Không cần thổi vì xe tự chuyển động không cần năng lượng.")],
     2,
     "Thổi mạnh và lâu hơn truyền nhiều năng lượng hơn → lực đẩy mạnh hơn và thời gian tác dụng dài hơn → xe chạy nhanh và xa hơn."),
    (14, "CÂU HỎI 3 / 4",
     "Nhóm vật liệu nào sau đây gồm các NHIÊN LIỆU (giải phóng năng lượng, tạo nhiệt và ánh sáng khi bị đốt cháy)?",
     [("A", "Nước, cát, sỏi, thuỷ tinh."),
      ("B", "Sắt, đồng, nhôm, đá vôi."),
      ("C", "Không khí, hơi nước, muối ăn."),
      ("D", "Than đá, củi gỗ, xăng, dầu, khí gas.")],
     3,
     "Than đá, củi gỗ, xăng, dầu, khí gas... khi bị đốt cháy đều giải phóng năng lượng, tạo ra nhiệt và ánh sáng nên gọi là nhiên liệu."),
    (15, "CÂU HỎI 4 / 4",
     "Trong các ví dụ sau đây, trường hợp nào năng lượng được truyền chủ yếu QUA TRUYỀN NHIỆT?",
     [("A", "Đun ấm nước trên bếp lửa làm nước trong ấm nóng dần lên."),
      ("B", "Gió thổi làm quay cánh quạt của tua-bin gió."),
      ("C", "Cầu thủ dùng chân đá mạnh làm quả bóng bay về phía khung thành."),
      ("D", "Dòng nước chảy xiết đẩy quay bánh xe nước.")],
     0,
     "Đun ấm nước trên bếp là truyền năng lượng qua truyền nhiệt; 3 trường hợp còn lại (gió, đá bóng, nước chảy) truyền qua tác dụng lực."),
]

for pnum, qtag, qtext, opts, correct_idx, explain in quiz46:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"LUYỆN TẬP  •  {qtag}", "Trắc nghiệm củng cố kiến thức", pnum, badge_bg=SOLAR)

    add_rect(sq, 0.55, 1.24, 12.23, 1.44, fill=PLUM, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=AMBER_BRIGHT, fg=PLUM, size=11)
    add_text(sq, 0.80, 1.76, 11.75, 0.84, qtext, size=17.2, bold=True, color=WHITE, line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE)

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
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=EMERALD if is_ans else VIOLET)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        ty_off = 0.28 if is_ans else 0.18
        add_text(sq, ox + 1.02, oy + ty_off, ow - 1.25, oh - ty_off - 0.14, otxt, size=15.0, bold=is_ans,
                 color=PLUM if is_ans else SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if is_ans:
            add_badge(sq, ox + ow - 1.65, oy + 0.10, 1.50, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=EMERALD, fg=WHITE, size=9.5)

    add_rect(sq, 0.55, 6.24, 12.23, 0.64, fill=AMBER_SOFT, border=AMBER, border_pt=1.2, rounded=True, radius=0.14)
    add_rich_paragraphs(sq, 0.78, 6.34, 11.78, 0.46, [
        [("Giải thích nhanh:  ", True, False, SOLAR), (explain, False, False, SLATE_DARK)]
    ], size=12.8, line_spacing=1.15)


# ==============================================================================
# SLIDE 16: HƯỚNG DẪN TỰ HỌC Ở NHÀ & KẾT THÚC
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
set_bg(s16, PLUM)
add_oval(s16, -1.0, 5.1, 3.6, 3.6, fill=PLUM_CARD)
add_oval(s16, 10.6, -1.2, 3.6, 3.6, fill=PLUM_CARD)
add_rect(s16, 0, 0, 13.333, 0.10, fill=SOLAR_BRIGHT)

add_badge(s16, 0.72, 0.72, 3.25, 0.38, "HƯỚNG DẪN TỰ HỌC Ở NHÀ", bg=SOLAR, fg=WHITE, size=11.5)
add_text(s16, 0.72, 1.24, 6.8, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws46 = [
    ("01", "Ôn tập kiến thức trọng tâm",
     "Học thuộc mục Em đã học (SGK tr. 164), ghi nhớ khái niệm nhiên liệu, đơn vị Jun (J) và 2 cách truyền năng lượng."),
    ("02", "Quan sát năng lượng quanh nhà",
     "Kể tên 4 hoạt động ở gia đình có sử dụng năng lượng và chỉ rõ 2 ví dụ truyền năng lượng (qua lực và qua nhiệt)."),
    ("03", "Chuẩn bị bài mới",
     "Đọc trước Bài 47: Một số dạng năng lượng — tìm hiểu động năng, thế năng, quang năng, nhiệt năng, điện năng..."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws46):
    hy = 2.02 + i * 1.56
    add_rect(s16, 0.72, hy, 7.05, 1.36, fill=PLUM_CARD, border=SOLAR_BRIGHT, border_pt=1.2, rounded=True, radius=0.08)
    add_oval(s16, 0.94, hy + 0.34, 0.66, 0.66, fill=AMBER_BRIGHT)
    add_text(s16, 0.94, hy + 0.44, 0.66, 0.46, num, size=18, bold=True, color=PLUM, align=PP_ALIGN.CENTER)
    add_text(s16, 1.78, hy + 0.16, 5.75, 0.36, title_hw, size=16, bold=True, color=AMBER_BRIGHT)
    add_text(s16, 1.78, hy + 0.54, 5.75, 0.72, desc_hw, size=13.2, color=WHITE, line_spacing=1.24)

add_rect(s16, 8.15, 1.24, 4.46, 5.38, fill=WHITE, border=AMBER_BRIGHT, border_pt=2.2, rounded=True, radius=0.06)
add_picture_fit(s16, IMG_COVER, 8.35, 1.42, 4.06, 3.25)
add_rect(s16, 9.65, 4.82, 1.46, 0.05, fill=SOLAR_BRIGHT)
add_text(s16, 8.35, 5.02, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=PLUM, align=PP_ALIGN.CENTER)
add_text(s16, 8.35, 5.56, 4.06, 0.85,
         "Chúc các em luôn tràn đầy năng lượng tích cực\nvà học thật giỏi môn Khoa học tự nhiên 6!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.3)

prs.save(OUT_PPTX)
print("Successfully generated:", OUT_PPTX)
print("Total slides:", len(prs.slides))
