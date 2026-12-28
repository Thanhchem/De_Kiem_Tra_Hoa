import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image

ASSETS = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145\scratch\assets_b48"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN6_Bai48_Su_Chuyen_Hoa_Nang_Luong.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

IMG_COVER  = os.path.join(ASSETS, "diagram_cover_b48.png")
IMG_FLOW   = os.path.join(ASSETS, "diagram_dong_nang_luong.png")
IMG_48_1   = os.path.join(ASSETS, "hinh_48_1_bong_ro.png")
IMG_48_2   = os.path.join(ASSETS, "hinh_48_2_den_pin.png")
IMG_48_3   = os.path.join(ASSETS, "hinh_48_3_may_say.png")
IMG_48_4   = os.path.join(ASSETS, "hinh_48_4_ong_chi.png")
IMG_48_5   = os.path.join(ASSETS, "hinh_48_5_con_lac.png")
IMG_48_6   = os.path.join(ASSETS, "hinh_48_6_xich_du.png")
IMG_48_7   = os.path.join(ASSETS, "hinh_48_7_bong_nay.png")

# Palette — Kinetic Teal-Indigo & Solar Gold (KHTN 6 Bài 48)
DEEP         = RGBColor(15, 41, 66)     # #0F2942 (Cover, dividers, primary)
DEEP_CARD    = RGBColor(23, 61, 94)     # #173D5E
TEAL         = RGBColor(15, 118, 110)   # #0F766E
TEAL_BRIGHT  = RGBColor(45, 212, 191)   # #2DD4BF
GOLD         = RGBColor(217, 119, 6)    # #D97706
GOLD_BRIGHT  = RGBColor(245, 158, 11)   # #F59E0B
GOLD_SOFT    = RGBColor(254, 243, 199)  # #FEF3C7
SOLAR        = RGBColor(234, 88, 12)    # #EA580C
SOLAR_SOFT   = RGBColor(255, 237, 213)

# Consistent 7-Energy Colors
C_DONG       = RGBColor(5, 150, 105)
C_DONG_SOFT  = RGBColor(236, 253, 245)
C_THE        = RGBColor(2, 132, 199)
C_THE_SOFT   = RGBColor(224, 242, 254)
C_HOA        = RGBColor(124, 58, 237)
C_HOA_SOFT   = RGBColor(245, 243, 255)
C_DIEN       = RGBColor(37, 99, 235)
C_DIEN_SOFT  = RGBColor(219, 234, 254)
C_AM         = RGBColor(13, 148, 136)
C_AM_SOFT    = RGBColor(204, 251, 241)
C_NHIET      = RGBColor(225, 29, 72)
C_NHIET_SOFT = RGBColor(255, 241, 242)

LIGHT_BG     = RGBColor(245, 250, 251)  # #F5FAFB
WHITE        = RGBColor(255, 255, 255)
SLATE_DARK   = RGBColor(30, 41, 59)
SLATE_MED    = RGBColor(71, 85, 105)
SLATE_MUTED  = RGBColor(100, 116, 139)
BORDER_LIGHT = RGBColor(203, 213, 225)

FONT = "Segoe UI"
TOTAL_SLIDES = 17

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
    badge_w = max(2.2, min(4.8, len(section_label) * 0.115 + 0.55))
    add_badge(slide, 0.55, 0.20, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    add_text(slide, 0.55, 0.54, 12.23, 0.48, title, size=23.5, bold=True, color=DEEP)
    add_rect(slide, 0.55, 1.05, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.8, 0.30,
             "KHTN 6 (Kết nối tri thức)  •  Chương IX: Năng lượng  •  Bài 48: Sự chuyển hoá năng lượng",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.78, 7.08, 1.00, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=C_THE_SOFT, fg=DEEP, size=10, bold=True)


# ==============================================================================
# SLIDE 1: TRANG BÌA (COVER)
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, DEEP)
add_oval(s1, -1.2, 5.1, 3.8, 3.8, fill=DEEP_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=DEEP_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s1, 0.72, 0.88, 3.85, 0.38, "KHOA HỌC TỰ NHIÊN 6  •  CHƯƠNG IX", bg=TEAL, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.48, 6.8, 0.44, "CHỦ ĐỀ NĂNG LƯỢNG", size=17, bold=True, color=TEAL_BRIGHT)
add_text(s1, 0.72, 2.02, 7.1, 0.60, "BÀI 48", size=28, bold=True, color=GOLD_BRIGHT)
add_text(s1, 0.72, 2.66, 7.1, 1.95, "SỰ CHUYỂN HOÁ\nNĂNG LƯỢNG", size=42, bold=True, color=WHITE, line_spacing=1.14)
add_rect(s1, 0.72, 4.78, 2.2, 0.06, fill=GOLD_BRIGHT)
add_text(s1, 0.72, 5.05, 6.8, 0.85,
         "Khám phá sơ đồ dòng năng lượng, thí nghiệm ống chỉ – con lắc – bóng nảy\nvà Định luật bảo toàn năng lượng trong tự nhiên.",
         size=15, color=C_THE_SOFT, line_spacing=1.30)

add_rect(s1, 0.72, 6.18, 6.2, 0.62, fill=DEEP_CARD, border=TEAL_BRIGHT, border_pt=1.2, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.32, 5.8, 0.36, "Bộ sách: Kết nối tri thức với cuộc sống   |   Trang 168 – 170",
         size=13, bold=True, color=WHITE)

add_rect(s1, 8.02, 0.78, 4.72, 5.92, fill=WHITE, border=GOLD_BRIGHT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER, 8.14, 0.90, 4.48, 5.15)
add_text(s1, 8.15, 6.14, 4.46, 0.42, "Vòng chuyển hoá & Định luật bảo toàn năng lượng",
         size=11.5, bold=True, color=DEEP, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 2: MỤC TIÊU & KHỞI ĐỘNG (TR. 168)
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU & KHỞI ĐỘNG (TR. 168)", "Mục tiêu bài học & Trải nghiệm khởi động cùng đôi bàn tay", 2, badge_bg=GOLD)

# Top 2 Objectives
objs48 = [
    ("MỤC TIÊU 01", "Chuyển hoá & Truyền năng lượng", C_DONG, C_DONG_SOFT,
     "Lấy được ví dụ chứng tỏ: Năng lượng có thể chuyển hoá từ dạng này sang dạng khác và truyền từ vật này sang vật khác."),
    ("MỤC TIÊU 02", "Định luật bảo toàn năng lượng", C_HOA, C_HOA_SOFT,
     "Nêu được phát biểu Định luật bảo toàn năng lượng và lấy được ví dụ minh hoạ trong khoa học và đời sống hằng ngày."),
]
for i, (tag, hd, col, soft, desc) in enumerate(objs48):
    ox = 0.55 + i * 6.28
    add_rect(s2, ox, 1.26, 5.95, 2.22, fill=WHITE, border=col, border_pt=1.6, rounded=True, radius=0.06)
    add_rect(s2, ox + 0.14, 1.40, 5.67, 0.46, fill=col, rounded=True, radius=0.20)
    add_text(s2, ox + 0.24, 1.46, 5.47, 0.34, f"{tag}  •  {hd.upper()}", size=13, bold=True, color=WHITE)
    add_text(s2, ox + 0.22, 1.98, 5.51, 1.38, desc, size=14.5, color=SLATE_DARK, line_spacing=1.26)

# Bottom 2 Warm-up Challenges
add_badge(s2, 0.55, 3.68, 4.10, 0.36, "HOẠT ĐỘNG KHỞI ĐỘNG – THỬ NGAY TẠI LỚP!", bg=SOLAR, fg=WHITE, size=11)

wu_cards = [
    ("THỬ NGHIỆM 1: XOA HAI BÀN TAY KHI TRỜI LẠNH", C_NHIET, C_NHIET_SOFT,
     "Khi trời lạnh, ta thường xoa hai bàn tay vào nhau và thấy tay nóng lên. Tại sao?",
     "→ Do ĐỘNG NĂNG (chuyển động xoa tay cọ xát) đã chuyển hoá thành NHIỆT NĂNG làm hai lòng bàn tay ấm nóng lên!"),
    ("THỬ NGHIỆM 2: VỖ HAI TAY VÀO NHAU", C_AM, C_AM_SOFT,
     "Khi vỗ hai tay vào nhau, ta nghe được tiếng vỗ tay. Có sự chuyển hoá năng lượng nào?",
     "→ ĐỘNG NĂNG của hai bàn tay đã chuyển hoá thành NĂNG LƯỢNG ÂM (tiếng vỗ tay vang lên) và một phần nhỏ NHIỆT NĂNG."),
]
for i, (wt, col, soft, wq, wa) in enumerate(wu_cards):
    wx = 0.55 + i * 6.28
    add_rect(s2, wx, 4.16, 5.95, 2.66, fill=soft, border=col, border_pt=1.5, rounded=True, radius=0.06)
    add_rect(s2, wx + 0.14, 4.30, 5.67, 0.42, fill=col, rounded=True, radius=0.20)
    add_text(s2, wx + 0.22, 4.35, 5.51, 0.32, wt, size=12.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s2, wx + 0.22, 4.84, 5.51, 1.88, [
        [(wq, True, True, DEEP)],
        [(wa, True, False, col)]
    ], size=13.6, line_spacing=1.26, space_after=8)


# ==============================================================================
# SLIDE 3: PHẦN I — CHUYỂN HOÁ NĂNG LƯỢNG (QUẢ BÓNG RỔ — HÌNH 48.1, TR. 168)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "PHẦN I • CHUYỂN HOÁ NĂNG LƯỢNG", "Phân tích sự chuyển hoá năng lượng của quả bóng rổ (Hình 48.1)", 3, badge_bg=C_DONG)

# Left: Authentic Hinh 48.1
add_rect(s3, 0.55, 1.24, 6.25, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s3, IMG_48_1, 0.72, 1.48, 5.91, 4.35)
add_badge(s3, 1.15, 6.02, 5.05, 0.36, "Hình 48.1. a) Chuyển động quả bóng  •  b) Sơ đồ chuyển hoá", bg=DEEP, fg=WHITE, size=10.5)
add_text(s3, 0.78, 6.44, 5.80, 0.30,
         "Quả bóng được ném lên cao → đạt đỉnh cao nhất → rơi xuống mặt đất → nảy lên.",
         size=11.5, italic=True, color=SLATE_MED, align=PP_ALIGN.CENTER)

# Right: 3-Stage Vertical Flow
stages = [
    ("GIAI ĐOẠN 1: BÓNG BAY LÊN CAO", C_THE, C_THE_SOFT,
     "Động năng  →  Thế năng",
     "Khi quả bóng đi lên, độ cao tăng dần còn tốc độ giảm dần → động năng chuyển hoá thành thế năng hấp dẫn."),
    ("GIAI ĐOẠN 2: BÓNG RƠI XUỐNG ĐẤT", C_DONG, C_DONG_SOFT,
     "Thế năng  →  Động năng",
     "Từ điểm cao nhất rơi xuống, độ cao giảm dần còn tốc độ tăng dần → thế năng chuyển hoá ngược lại thành động năng."),
    ("GIAI ĐOẠN 3: BÓNG CHẠM MẶT ĐẤT", C_NHIET, C_NHIET_SOFT,
     "Một phần → Nhiệt năng + Năng lượng âm",
     "Khi va chạm vào sàn và phát ra tiếng động “bụp”, một phần năng lượng chuyển hoá thành nhiệt năng và năng lượng âm."),
]
for i, (st_t, col, soft, eq, desc) in enumerate(stages):
    sy = 1.24 + i * 1.92
    add_rect(s3, 7.04, sy, 5.74, 1.74, fill=soft, border=col, border_pt=1.5, rounded=True, radius=0.06)
    add_rect(s3, 7.18, sy + 0.14, 5.46, 0.38, fill=col, rounded=True, radius=0.22)
    add_text(s3, 7.28, sy + 0.18, 5.26, 0.30, st_t, size=12.5, bold=True, color=WHITE)
    add_text(s3, 7.22, sy + 0.58, 5.38, 0.34, eq, size=14.2, bold=True, color=col)
    add_text(s3, 7.22, sy + 0.94, 5.38, 0.72, desc, size=12.5, color=SLATE_DARK, line_spacing=1.20)


# ==============================================================================
# SLIDE 4: SƠ ĐỒ DÒNG NĂNG LƯỢNG — ĐÈN PIN & MÁY SẤY TÓC (TR. 168)
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "LUYỆN TẬP • HÌNH 48.2 & 48.3 (TR. 168)", "Sơ đồ dòng năng lượng của Đèn pin, Máy sấy tóc & Hoá năng", 4, badge_bg=C_DIEN)

# Top row: Authentic Hinh 48.2 & Hinh 48.3
add_rect(s4, 0.55, 1.20, 5.95, 2.08, fill=WHITE, border=C_HOA, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s4, IMG_48_2, 0.75, 1.28, 5.55, 1.56)
add_badge(s4, 2.15, 2.90, 2.75, 0.30, "Hình 48.2. Đèn pin bật sáng", bg=C_HOA, fg=WHITE, size=10.5)

add_rect(s4, 6.83, 1.20, 5.95, 2.08, fill=WHITE, border=C_DIEN, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s4, IMG_48_3, 7.03, 1.26, 5.55, 1.62)
add_badge(s4, 8.20, 2.90, 3.20, 0.30, "Hình 48.3. Máy sấy tóc đang hoạt động", bg=C_DIEN, fg=WHITE, size=10.5)

# Middle: Razor-sharp TikZ Energy Flow Diagram (Q1 & Q2a)
add_rect(s4, 0.55, 3.42, 12.23, 2.38, fill=WHITE, border=BORDER_LIGHT, border_pt=1.2, rounded=True, radius=0.05)
add_picture_fit(s4, IMG_FLOW, 0.70, 3.48, 11.93, 2.26)

# Bottom strip: Q2b & Q3
add_rect(s4, 0.55, 5.94, 5.95, 0.94, fill=C_DIEN_SOFT, border=C_DIEN, border_pt=1.2, rounded=True, radius=0.10)
add_rich_paragraphs(s4, 0.74, 6.00, 5.58, 0.82, [
    [("Câu 2b (Thêm thiết bị điện): ", True, False, C_DIEN),
     ("Ti vi (Điện → Quang + Âm + Nhiệt); Quạt điện (Điện → Động + Nhiệt + Âm); Bàn là (Điện → Nhiệt).", False, False, SLATE_DARK)]
], size=12.2, line_spacing=1.18)

add_rect(s4, 6.83, 5.94, 5.95, 0.94, fill=C_HOA_SOFT, border=C_HOA, border_pt=1.2, rounded=True, radius=0.10)
add_rich_paragraphs(s4, 7.02, 6.00, 5.58, 0.82, [
    [("Câu 3 (Hoá năng chuyển hoá thành): ", True, False, C_HOA),
     ("Động năng (xe chạy), Nhiệt năng & Quang năng (đốt củi, diêm), Điện năng (pin), Năng lượng âm (pháo hoa).", False, False, SLATE_DARK)]
], size=12.2, line_spacing=1.18)


# ==============================================================================
# SLIDE 5: CÂU 4 (ĐIỀN TỪ) & ĐỒ CHƠI ỐNG CHỈ BIẾT LĂN (HÌNH 48.4, TR. 169)
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "LUYỆN TẬP & TRẢI NGHIỆM (TR. 169)", "Điền từ Câu 4 (1 → 6) & Chế tạo đồ chơi Ống chỉ biết lăn", 5, badge_bg=SOLAR)

# Left: Q4 Fill-in-the-blank (1 -> 6)
add_rect(s5, 0.55, 1.24, 6.45, 5.58, fill=WHITE, border=GOLD, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s5, 0.70, 1.38, 6.15, 0.46, fill=GOLD, rounded=True, radius=0.18)
add_text(s5, 0.80, 1.44, 5.95, 0.34, "CÂU 4 (TR. 169): ĐIỀN TỪ THÍCH HỢP VÀO CHỖ TRỐNG", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Word chips
w4 = ["động năng", "thế năng", "điện năng", "nhiệt năng", "ánh sáng"]
for i, wt in enumerate(w4):
    add_badge(s5, 0.72 + i * 1.23, 1.98, 1.15, 0.34, wt, bg=GOLD_SOFT, fg=SOLAR, size=10)

add_rich_paragraphs(s5, 0.78, 2.48, 6.00, 4.18, [
    [("a) ", True, False, C_HOA),
     ("Hoá năng lưu trữ trong thực phẩm, khi ta ăn, được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(1) động năng", True, False, C_DONG),
     (" giúp ta đạp xe.", False, False, SLATE_DARK)],
    [("b) ", True, False, C_HOA),
     ("Hoá năng lưu trữ trong que diêm, khi cọ xát với vỏ bao diêm, được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(2) nhiệt năng", True, False, C_NHIET),
     (" và ", False, False, SLATE_DARK),
     ("(3) năng lượng ánh sáng", True, False, GOLD), (".", False, False, SLATE_DARK)],
    [("c) ", True, False, C_HOA),
     ("Hoá năng trong nhiên liệu (xăng, dầu) khi đốt cháy được chuyển hoá thành ", False, False, SLATE_DARK),
     ("(4) động năng", True, False, C_DONG), (", ", False, False, SLATE_DARK),
     ("(5) thế năng", True, False, C_THE), (" (hoặc điện năng) và ", False, False, SLATE_DARK),
     ("(6) nhiệt năng", True, False, C_NHIET),
     (" của máy bay, tàu hoả.", False, False, SLATE_DARK)],
], size=14, line_spacing=1.32, space_after=12)

# Right: Ong chi biet lan (Hinh 48.4)
add_rect(s5, 7.24, 1.24, 5.54, 5.58, fill=WHITE, border=TEAL, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s5, 7.38, 1.38, 5.26, 0.46, fill=TEAL, rounded=True, radius=0.18)
add_text(s5, 7.48, 1.44, 5.06, 0.34, "THỰC HÀNH: ỐNG CHỈ BIẾT LĂN (HÌNH 48.4)", size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_picture_fit(s5, IMG_48_4, 7.42, 1.96, 5.18, 1.72)

add_rect(s5, 7.44, 3.80, 5.14, 1.38, fill=C_THE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 7.58, 3.88, 4.86, 1.22, [
    [("a) Tại sao ống chỉ tự lăn được?", True, False, C_THE)],
    [("→ Khi vặn bút chì, dây cao su bị xoắn dự trữ ", False, False, SLATE_DARK),
     ("thế năng đàn hồi", True, False, C_THE),
     ("; thả tay ra, dây tháo xoắn chuyển hoá thành ", False, False, SLATE_DARK),
     ("động năng", True, False, C_DONG), (" đẩy ống chỉ lăn!", False, False, SLATE_DARK)]
], size=12.6, line_spacing=1.20, space_after=3)

add_rect(s5, 7.44, 5.32, 5.14, 1.32, fill=C_DONG_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s5, 7.58, 5.40, 4.86, 1.16, [
    [("b) Làm thế nào để ống chỉ lăn xa hơn?", True, False, C_DONG)],
    [("→ Vặn bút chì ", False, False, SLATE_DARK),
     ("nhiều vòng hơn", True, False, DEEP),
     (" (xoắn dây cao su chặt hơn để tích trữ nhiều năng lượng hơn) và thả trên mặt sàn phẳng, nhẵn ít ma sát.", False, False, SLATE_DARK)]
], size=12.6, line_spacing=1.20, space_after=3)


# ==============================================================================
# SLIDE 6: PHẦN II — ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG (HÌNH 48.5, TR. 169)
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_chrome(s6, "PHẦN II • ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG", "Thí nghiệm 2 con lắc & Phát biểu Định luật bảo toàn năng lượng", 6, badge_bg=DEEP)

# Left: Hinh 48.5 + Experiment
add_rect(s6, 0.55, 1.24, 5.15, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s6, IMG_48_5, 0.78, 1.38, 4.70, 3.25)
add_badge(s6, 1.12, 4.72, 4.00, 0.34, "Hình 48.5. Thí nghiệm bảo toàn năng lượng", bg=DEEP, fg=WHITE, size=10.5)
add_rect(s6, 0.75, 5.18, 4.75, 1.48, fill=C_THE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s6, 0.90, 5.26, 4.46, 1.32, [
    [("Quan sát thí nghiệm:", True, False, C_THE)],
    [("Kéo quả cầu (2) đến độ cao B rồi thả → va chạm truyền năng lượng cho quả cầu (1) văng lên gần bằng độ cao A (= B).", False, False, SLATE_DARK)]
], size=12.6, line_spacing=1.22, space_after=3)

# Right: Law Banner + Em co biet
add_rect(s6, 5.95, 1.24, 6.83, 2.75, fill=DEEP, border=GOLD_BRIGHT, border_pt=2.5, rounded=True, radius=0.06)
add_badge(s6, 6.22, 1.44, 4.35, 0.38, "ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG (SGK TR. 169)", bg=GOLD_BRIGHT, fg=DEEP, size=11)
add_text(s6, 6.22, 1.98, 6.30, 1.78,
         "“Năng lượng không tự sinh ra hoặc tự mất đi mà chỉ chuyển hoá từ dạng này sang dạng khác hoặc truyền từ vật này sang vật khác.”",
         size=19, bold=True, italic=True, color=WHITE, line_spacing=1.32)

# Em co biet (Why ball 1 doesn't quite reach A)
add_rect(s6, 5.95, 4.22, 6.83, 2.60, fill=GOLD_SOFT, border=GOLD, border_pt=1.5, rounded=True, radius=0.06)
add_badge(s6, 6.20, 4.38, 2.15, 0.34, "EM CÓ BIẾT? (TR. 169)", bg=GOLD, fg=WHITE, size=11)
add_rich_paragraphs(s6, 6.20, 4.82, 6.32, 1.88, [
    [("Thực ra quả cầu (1) không hoàn toàn lên đúng vị trí A. Tại sao?", True, True, DEEP)],
    [("→ Giải thích: ", True, False, C_NHIET),
     ("Trong quá trình chuyển động và va chạm, một phần nhỏ cơ năng đã chuyển hoá thành ", False, False, SLATE_DARK),
     ("nhiệt năng", True, False, C_NHIET),
     (" (do lực cản không khí, ma sát tại điểm treo, va chạm) và ", False, False, SLATE_DARK),
     ("năng lượng âm", True, False, C_AM),
     (" (tiếng va chạm). Tuy nhiên, ", False, False, SLATE_DARK),
     ("tổng năng lượng vẫn luôn được bảo toàn!", True, False, C_DONG)],
], size=13.5, line_spacing=1.24, space_after=6)


# ==============================================================================
# SLIDE 7: VẬN DỤNG — EM BÉ CHƠI XÍCH ĐU (HÌNH 48.6, TR. 170)
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "VẬN DỤNG • HÌNH 48.6 (TR. 170)", "Giải thích hiện tượng em bé chơi xích đu trong sân", 7, badge_bg=C_DONG)

# Left: Authentic Hinh 48.6
add_rect(s7, 0.55, 1.26, 5.85, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s7, IMG_48_6, 0.72, 1.56, 5.51, 4.25)
add_badge(s7, 1.25, 6.08, 4.45, 0.36, "Hình 48.6. Ví dụ về chuyển hoá và bảo toàn năng lượng", bg=DEEP, fg=WHITE, size=10.5)

# Right: Question + Step-by-step Answer
add_rect(s7, 6.65, 1.26, 6.13, 1.48, fill=GOLD_SOFT, border=GOLD, border_pt=1.4, rounded=True, radius=0.06)
add_badge(s7, 6.88, 1.42, 2.30, 0.32, "CÂU HỎI VẬN DỤNG", bg=GOLD, fg=WHITE, size=10.5)
add_text(s7, 6.88, 1.82, 5.68, 0.82,
         "Muốn cho xích đu luôn lên tới độ cao ban đầu, thỉnh thoảng người mẹ phải đẩy vào xích đu. Tại sao cần làm như thế?",
         size=14.5, bold=True, italic=True, color=DEEP, line_spacing=1.22)

steps_swing = [
    ("1. Chuyển hoá liên tục", C_THE, C_THE_SOFT,
     "Khi xích đu đung đưa, thế năng và động năng liên tục chuyển hoá qua lại cho nhau."),
    ("2. Hao hụt cơ năng sang nhiệt", C_NHIET, C_NHIET_SOFT,
     "Do lực cản không khí và ma sát ở trục treo, một phần cơ năng bị chuyển hoá thành nhiệt năng toả ra môi trường → xích đu lên thấp dần rồi dừng lại."),
    ("3. Vai trò lực đẩy của mẹ", C_DONG, C_DONG_SOFT,
     "Mỗi lần người mẹ đẩy là truyền thêm năng lượng cho xích đu, bù đúng phần năng lượng đã chuyển hoá thành nhiệt năng → xích đu duy trì độ cao ban đầu!"),
]
for i, (st, col, soft, sd) in enumerate(steps_swing):
    sy = 2.94 + i * 1.34
    add_rect(s7, 6.65, sy, 6.13, 1.20, fill=soft, border=col, border_pt=1.3, rounded=True, radius=0.08)
    add_text(s7, 6.85, sy + 0.08, 5.75, 0.30, st, size=13.5, bold=True, color=col)
    add_text(s7, 6.85, sy + 0.40, 5.75, 0.74, sd, size=12.6, color=SLATE_DARK, line_spacing=1.20)


# ==============================================================================
# SLIDE 8: THỰC HÀNH — THÍ NGHIỆM QUẢ BÓNG NẢY (HÌNH 48.7, TR. 170)
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "THỰC HÀNH • HÌNH 48.7 (TR. 170)", "Thí nghiệm Quả bóng nảy & Kiểm chứng bảo toàn năng lượng", 8, badge_bg=TEAL)

# Left: Authentic Hinh 48.7
add_rect(s8, 0.55, 1.24, 4.95, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s8, IMG_48_7, 0.80, 1.38, 4.45, 4.45)
add_badge(s8, 1.15, 6.02, 3.75, 0.34, "Hình 48.7. Thí nghiệm về quả bóng nảy", bg=DEEP, fg=WHITE, size=10.5)
add_text(s8, 0.75, 6.42, 4.55, 0.30, "Thả rơi bóng tennis từ độ cao mốc 1 m và đo độ cao lần nảy 1.",
         size=11.5, italic=True, color=SLATE_MED, align=PP_ALIGN.CENTER)

# Right: Procedure + Discussion Q1 & Q2
add_rect(s8, 5.75, 1.24, 7.03, 1.44, fill=C_THE_SOFT, border=C_THE, border_pt=1.3, rounded=True, radius=0.06)
add_rich_paragraphs(s8, 5.95, 1.34, 6.64, 1.26, [
    [("Chuẩn bị & Tiến hành:", True, False, C_THE)],
    [("• Dụng cụ: 1 quả bóng tennis (hoặc bóng cao su), thước cuộn, sợi dây dài hơn 1 m.", False, False, SLATE_DARK)],
    [("• Thao tác: Căng dây ở độ cao 1 m làm mốc, thả rơi bóng không vận tốc đầu và đo độ cao đạt được ở lần nảy đầu tiên.", False, False, SLATE_DARK)],
], size=12.8, line_spacing=1.20, space_after=3)

add_rect(s8, 5.75, 2.86, 7.03, 1.88, fill=C_NHIET_SOFT, border=C_NHIET, border_pt=1.4, rounded=True, radius=0.06)
add_rich_paragraphs(s8, 5.95, 2.96, 6.64, 1.70, [
    [("Thảo luận 1: Nhận xét kết quả đo được và giải thích tại sao?", True, False, C_NHIET)],
    [("• Kết quả: ", True, False, DEEP), ("Độ cao sau lần nảy đầu tiên luôn THẤP HƠN 1 m (không đạt lại mốc ban đầu).", False, False, SLATE_DARK)],
    [("• Giải thích: ", True, False, DEEP), ("Vì khi rơi và va chạm với sàn nhà, một phần năng lượng đã chuyển hoá thành ", False, False, SLATE_DARK),
     ("nhiệt năng", True, False, C_NHIET), (" (làm bóng và sàn hơi nóng lên) và ", False, False, SLATE_DARK),
     ("năng lượng âm", True, False, C_AM), (" (tiếng bóng nảy).", False, False, SLATE_DARK)],
], size=13, line_spacing=1.22, space_after=4)

add_rect(s8, 5.75, 4.92, 7.03, 1.90, fill=C_DONG_SOFT, border=C_DONG, border_pt=1.5, rounded=True, radius=0.06)
add_rich_paragraphs(s8, 5.95, 5.02, 6.64, 1.72, [
    [("Thảo luận 2: Có phải Định luật bảo toàn năng lượng không còn đúng?", True, False, C_DONG)],
    [("→ KHÔNG PHẢI! Định luật bảo toàn năng lượng VẪN HOÀN TOÀN ĐÚNG!", True, False, DEEP)],
    [("Năng lượng của quả bóng KHÔNG tự mất đi, mà tổng năng lượng sau va chạm (Thế năng mới + Nhiệt năng + Năng lượng âm) luôn bằng đúng Thế năng ban đầu ở độ cao 1 m.", False, False, SLATE_DARK)],
], size=13, line_spacing=1.22, space_after=4)


# ==============================================================================
# SLIDE 9: LUYỆN TẬP ĐIỀN TỪ (1) → (10) VỀ QUẢ BÓNG NẢY (TR. 170)
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_chrome(s9, "LUYỆN TẬP • TRANG 170", "Hoàn thành phiếu học tập điền từ (1) → (10)", 9, badge_bg=SOLAR)

# Top 7 Word Bank Chips
add_rect(s9, 0.55, 1.20, 12.23, 0.68, fill=GOLD_SOFT, border=GOLD, border_pt=1.3, rounded=True, radius=0.14)
w10 = ["động năng", "thế năng", "nhiệt năng", "chuyển hoá", "bảo toàn", "tự mất đi", "năng lượng âm"]
for i, wt in enumerate(w10):
    add_badge(s9, 0.72 + i * 1.71, 1.34, 1.58, 0.38, wt, bg=SOLAR, fg=WHITE, size=10.5)

# Main Filled Sentences Card
add_rect(s9, 0.55, 2.04, 12.23, 4.78, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_rich_paragraphs(s9, 0.80, 2.20, 11.73, 4.46, [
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
], size=15.5, line_spacing=1.38, space_after=14)


# ==============================================================================
# SLIDE 10: TỔNG KẾT — EM ĐÃ HỌC & EM CÓ THỂ (TR. 170)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "TỔNG KẾT BÀI HỌC", "Em đã học & Em có thể vận dụng (SGK tr. 170)", 10, badge_bg=DEEP)

# Left: EM DA HOC
add_rect(s10, 0.55, 1.28, 6.75, 5.52, fill=WHITE, border=TEAL, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s10, 0.70, 1.42, 6.45, 0.54, fill=TEAL, rounded=True, radius=0.18)
add_text(s10, 0.80, 1.50, 6.25, 0.38, "EM ĐÃ HỌC", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s10, 0.78, 2.14, 6.28, 1.98, fill=DEEP, rounded=True, radius=0.08)
add_badge(s10, 1.00, 2.30, 3.60, 0.34, "ĐỊNH LUẬT BẢO TOÀN NĂNG LƯỢNG", bg=GOLD_BRIGHT, fg=DEEP, size=10.5)
add_text(s10, 1.00, 2.74, 5.84, 1.22,
         "Năng lượng không tự sinh ra hoặc tự mất đi mà chỉ chuyển hoá từ dạng này sang dạng khác hoặc truyền từ vật này sang vật khác.",
         size=15, bold=True, color=WHITE, line_spacing=1.28)

add_rect(s10, 0.78, 4.30, 6.28, 2.28, fill=C_THE_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_rich_paragraphs(s10, 0.96, 4.40, 5.92, 2.08, [
    [("Các sơ đồ chuyển hoá năng lượng tiêu biểu:", True, False, DEEP)],
    [("• Xoa tay / Phanh xe:  ", True, False, C_NHIET), ("Động năng → Nhiệt năng", False, False, SLATE_DARK)],
    [("• Đèn pin sáng:  ", True, False, C_HOA), ("Hoá năng → Điện năng → Quang năng + Nhiệt năng", False, False, SLATE_DARK)],
    [("• Máy sấy tóc:  ", True, False, C_DIEN), ("Điện năng → Động năng + Nhiệt năng + Năng lượng âm", False, False, SLATE_DARK)],
    [("• Bóng nảy / Xích đu:  ", True, False, C_DONG), ("Thế năng ↔ Động năng (+ một phần Nhiệt & Âm)", False, False, SLATE_DARK)],
], size=12.8, line_spacing=1.24, space_after=4)

# Right: EM CO THE
add_rect(s10, 7.55, 1.28, 5.23, 5.52, fill=WHITE, border=SOLAR, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s10, 7.70, 1.42, 4.93, 0.54, fill=SOLAR, rounded=True, radius=0.18)
add_text(s10, 7.80, 1.50, 4.73, 0.38, "EM CÓ THỂ", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s10, 7.76, 2.18, 4.80, 1.78, fill=SOLAR_SOFT, border=SOLAR, border_pt=1.2, rounded=True, radius=0.10)
add_text(s10, 7.94, 2.32, 4.44, 1.50,
         "Vận dụng sự chuyển hoá và bảo toàn năng lượng để giải thích một số hiện tượng quen thuộc trong đời sống hằng ngày.",
         size=15, bold=True, color=DEEP, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.32)

add_rect(s10, 7.76, 4.18, 4.80, 2.40, fill=C_DONG_SOFT, border=C_DONG, border_pt=1.2, rounded=True, radius=0.10)
add_rich_paragraphs(s10, 7.94, 4.28, 4.44, 2.20, [
    [("Gợi ý hiện tượng tự giải thích:", True, False, C_DONG)],
    [("• Vì sao thả xe đồ chơi trượt từ dốc cao xuống lại chạy nhanh dần rồi dừng lại trên mặt sàn?", False, False, SLATE_DARK)],
    [("• Vì sao nhà máy thuỷ điện cần xây đập ngăn nước thật cao?", False, False, SLATE_DARK)],
    [("• Vì sao khi đạp xe xuống dốc không cần đạp mà xe vẫn chạy nhanh?", False, False, SLATE_DARK)],
], size=12.6, line_spacing=1.22, space_after=4)


# ==============================================================================
# SLIDE 11: SECTION DIVIDER — LUYỆN TẬP & CỦNG CỐ
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
set_bg(s11, DEEP)
add_oval(s11, -1.5, -1.5, 4.2, 4.2, fill=DEEP_CARD)
add_oval(s11, 10.6, 4.6, 4.0, 4.0, fill=DEEP_CARD)
add_rect(s11, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s11, 4.75, 1.65, 3.83, 0.44, "LUYỆN TẬP  •  CỦNG CỐ KIẾN THỨC", bg=GOLD, fg=WHITE, size=12.5)
add_text(s11, 1.0, 2.35, 11.333, 1.15, "THỬ TÀI BẢO TOÀN NĂNG LƯỢNG", size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s11, 5.4, 3.65, 2.53, 0.06, fill=TEAL_BRIGHT)
add_text(s11, 1.8, 3.95, 9.733, 0.85,
         "Chinh phục nhanh 5 câu hỏi trắc nghiệm để nắm chắc kiến thức\nBài 48: Sự chuyển hoá năng lượng!",
         size=18, color=C_THE_SOFT, align=PP_ALIGN.CENTER, line_spacing=1.35)

q_tags48 = ["Định luật bảo toàn", "Xoa tay", "Đèn pin", "Máy sấy tóc", "Quả bóng nảy"]
for i, qt in enumerate(q_tags48):
    add_badge(s11, 0.62 + i * 2.48, 5.35, 2.26, 0.48, qt, bg=DEEP_CARD, fg=GOLD_BRIGHT, size=11.8, radius=0.35)


# ==============================================================================
# SLIDES 12 – 16: 5 CÂU HỎI TRẮC NGHIỆM CỦNG CỐ
# ==============================================================================
quiz48 = [
    (12, "CÂU HỎI 1 / 5",
     "Phát biểu nào sau đây đúng với nội dung của Định luật bảo toàn năng lượng?",
     [("A", "Năng lượng có thể tự sinh ra nhưng không bao giờ mất đi."),
      ("B", "Năng lượng có thể tự mất đi hoàn toàn khi vật dừng lại."),
      ("C", "Năng lượng không tự sinh ra, không tự mất đi mà chỉ chuyển hoá dạng hoặc truyền từ vật này sang vật khác."),
      ("D", "Năng lượng chỉ truyền giữa các vật mà không bao giờ chuyển hoá dạng.")],
     2,
     "Định luật bảo toàn năng lượng: Năng lượng không tự sinh ra hoặc tự mất đi mà chỉ chuyển hoá dạng hoặc truyền từ vật này sang vật khác."),
    (13, "CÂU HỎI 2 / 5",
     "Vào mùa đông, khi ta xoa hai bàn tay vào nhau để làm ấm tay thì đã có sự chuyển hoá năng lượng chủ yếu nào?",
     [("A", "Động năng chuyển hoá thành nhiệt năng."),
      ("B", "Nhiệt năng chuyển hoá thành quang năng."),
      ("C", "Điện năng chuyển hoá thành động năng."),
      ("D", "Thế năng chuyển hoá thành hoá năng.")],
     0,
     "Chuyển động cọ xát của hai bàn tay (động năng) chuyển hoá trực tiếp thành nhiệt năng làm hai bàn tay ấm nóng lên."),
    (14, "CÂU HỎI 3 / 5",
     "Sơ đồ dòng năng lượng nào sau đây mô tả đúng sự chuyển hoá năng lượng khi bật sáng một chiếc đèn pin?",
     [("A", "Điện năng → Hoá năng → Quang năng."),
      ("B", "Hoá năng → Điện năng → Quang năng và Nhiệt năng."),
      ("C", "Quang năng → Điện năng → Hoá năng."),
      ("D", "Nhiệt năng → Động năng → Quang năng.")],
     1,
     "Pin dự trữ hoá năng → tạo ra điện năng chạy qua dây dẫn → bóng đèn chuyển hoá thành quang năng (sáng) và nhiệt năng (ấm)."),
    (15, "CÂU HỎI 4 / 5",
     "Khi máy sấy tóc đang hoạt động (Hình 48.3), điện năng được chuyển hoá thành ba dạng năng lượng nào sau đây?",
     [("A", "Hoá năng, quang năng và thế năng."),
      ("B", "Thế năng, hoá năng và điện năng."),
      ("C", "Động năng, nhiệt năng và năng lượng âm."),
      ("D", "Chỉ chuyển hoá duy nhất thành quang năng.")],
     2,
     "Máy sấy tóc biến đổi điện năng thành động năng (quạt quay thổi gió), nhiệt năng (dây nung nóng) và năng lượng âm (tiếng ồn)."),
    (16, "CÂU HỎI 5 / 5",
     "Thả rơi một quả bóng tennis từ độ cao 1 m, lần nảy đầu tiên bóng chỉ lên cao khoảng 0,6 m. Kết luận nào sau đây ĐÚNG?",
     [("A", "Định luật bảo toàn năng lượng không còn đúng trong thí nghiệm này."),
      ("B", "Một phần năng lượng của quả bóng đã tự biến mất hoàn toàn."),
      ("C", "Quả bóng không có thế năng khi ở độ cao 1 m."),
      ("D", "Định luật vẫn đúng vì một phần năng lượng đã chuyển hoá thành nhiệt năng và năng lượng âm.")],
     3,
     "Năng lượng toàn phần luôn được bảo toàn: phần cơ năng giảm đi chính bằng phần đã chuyển hoá thành nhiệt năng và năng lượng âm."),
]

for pnum, qtag, qtext, opts, correct_idx, explain in quiz48:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"LUYỆN TẬP  •  {qtag}", "Trắc nghiệm củng cố kiến thức", pnum, badge_bg=GOLD)

    add_rect(sq, 0.55, 1.24, 12.23, 1.44, fill=DEEP, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=GOLD_BRIGHT, fg=DEEP, size=11)
    add_text(sq, 0.80, 1.76, 11.75, 0.84, qtext, size=17.0, bold=True, color=WHITE, line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE)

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
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=C_DONG if is_ans else TEAL)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        ty_off = 0.28 if is_ans else 0.18
        fsize = 13.8 if len(otxt) > 85 else 15.0
        add_text(sq, ox + 1.02, oy + ty_off, ow - 1.25, oh - ty_off - 0.14, otxt, size=fsize, bold=is_ans,
                 color=DEEP if is_ans else SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
        if is_ans:
            add_badge(sq, ox + ow - 1.65, oy + 0.10, 1.50, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=C_DONG, fg=WHITE, size=9.5)

    add_rect(sq, 0.55, 6.24, 12.23, 0.64, fill=GOLD_SOFT, border=GOLD, border_pt=1.2, rounded=True, radius=0.14)
    add_rich_paragraphs(sq, 0.78, 6.34, 11.78, 0.46, [
        [("Giải thích nhanh:  ", True, False, SOLAR), (explain, False, False, SLATE_DARK)]
    ], size=12.4, line_spacing=1.15)


# ==============================================================================
# SLIDE 17: HƯỚNG DẪN TỰ HỌC Ở NHÀ & KẾT THÚC
# ==============================================================================
s17 = prs.slides.add_slide(BLANK)
set_bg(s17, DEEP)
add_oval(s17, -1.0, 5.1, 3.6, 3.6, fill=DEEP_CARD)
add_oval(s17, 10.6, -1.2, 3.6, 3.6, fill=DEEP_CARD)
add_rect(s17, 0, 0, 13.333, 0.10, fill=GOLD_BRIGHT)

add_badge(s17, 0.72, 0.72, 3.25, 0.38, "HƯỚNG DẪN TỰ HỌC Ở NHÀ", bg=TEAL, fg=WHITE, size=11.5)
add_text(s17, 0.72, 1.24, 6.8, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws48 = [
    ("01", "Học thuộc Định luật trọng tâm",
     "Học thuộc Định luật bảo toàn năng lượng (SGK tr. 170) và vẽ lại 3 sơ đồ dòng năng lượng (quả bóng, đèn pin, máy sấy tóc)."),
    ("02", "Thực hành chế tạo tại nhà",
     "Tự làm đồ chơi “Ống chỉ biết lăn” (Hình 48.4) hoặc làm thí nghiệm thả bóng tennis từ độ cao 1 m và ghi lại độ cao nảy."),
    ("03", "Chuẩn bị bài mới",
     "Đọc trước Bài 49: Năng lượng hao phí — tìm hiểu phân biệt năng lượng có ích và năng lượng hao phí trong các thiết bị hằng ngày."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws48):
    hy = 2.02 + i * 1.56
    add_rect(s17, 0.72, hy, 7.05, 1.36, fill=DEEP_CARD, border=TEAL_BRIGHT, border_pt=1.2, rounded=True, radius=0.08)
    add_oval(s17, 0.94, hy + 0.34, 0.66, 0.66, fill=GOLD_BRIGHT)
    add_text(s17, 0.94, hy + 0.44, 0.66, 0.46, num, size=18, bold=True, color=DEEP, align=PP_ALIGN.CENTER)
    add_text(s17, 1.78, hy + 0.16, 5.75, 0.36, title_hw, size=16, bold=True, color=TEAL_BRIGHT)
    add_text(s17, 1.78, hy + 0.54, 5.75, 0.72, desc_hw, size=13.2, color=WHITE, line_spacing=1.24)

add_rect(s17, 8.15, 1.24, 4.46, 5.38, fill=WHITE, border=GOLD_BRIGHT, border_pt=2.2, rounded=True, radius=0.06)
add_picture_fit(s17, IMG_COVER, 8.35, 1.42, 4.06, 3.25)
add_rect(s17, 9.65, 4.82, 1.46, 0.05, fill=GOLD_BRIGHT)
add_text(s17, 8.35, 5.02, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=DEEP, align=PP_ALIGN.CENTER)
add_text(s17, 8.35, 5.56, 4.06, 0.85,
         "Chúc các em học tốt môn KHTN 6\nvà ứng dụng sáng tạo kiến thức năng lượng!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.3)

prs.save(OUT_PPTX)
print("Successfully generated:", OUT_PPTX)
print("Total slides:", len(prs.slides))
