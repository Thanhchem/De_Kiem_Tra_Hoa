import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

ASSETS = r"C:\Users\Admin\.gemini\antigravity\brain\79d2bb73-7a0c-4944-a7dd-7e0cdfa93145\scratch\assets_b20"
OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN8_Bai20_Hien_Tuong_Nhiem_Dien_Do_Co_Xat.pptx"
os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)

IMG_COVER     = os.path.join(ASSETS, "diagram_cover_b20.png")
IMG_HINH_20_1 = os.path.join(ASSETS, "hinh_20_1_tn1.png")
IMG_TN2       = os.path.join(ASSETS, "diagram_tn2_tuong_tac.png")
IMG_ATOM      = os.path.join(ASSETS, "diagram_atom_core.png")
IMG_TRANSFER  = os.path.join(ASSETS, "diagram_electron_transfer.png")
IMG_HINH_20_3 = os.path.join(ASSETS, "hinh_20_3_sam_set.png")
IMG_HINH_20_4 = os.path.join(ASSETS, "hinh_20_4_dien_nghiem.png")

# Palette — Electric Volt & Midnight Indigo (Physics / Electricity)
INDIGO       = RGBColor(15, 23, 42)     # #0F172A (Cover, dividers, primary)
INDIGO_CARD  = RGBColor(30, 41, 59)     # #1E293B
VIOLET       = RGBColor(79, 70, 229)    # #4F46E5 (Secondary physics accent)
VIOLET_SOFT  = RGBColor(238, 242, 255)  # #EEF2FF
POS_RED      = RGBColor(225, 29, 72)    # #E11D48 (Positive +)
POS_SOFT     = RGBColor(255, 241, 242)  # #FFF1F2
NEG_BLUE     = RGBColor(2, 132, 199)    # #0284C7 (Negative -)
NEG_BRIGHT   = RGBColor(56, 189, 248)   # #38BDF8
NEG_SOFT     = RGBColor(224, 242, 254)  # #E0F2FE
SPARK        = RGBColor(217, 119, 6)    # #D97706 (Electric spark / questions)
SPARK_BRIGHT = RGBColor(245, 158, 11)   # #F59E0B
SPARK_SOFT   = RGBColor(254, 243, 199)  # #FEF3C7
EMERALD      = RGBColor(5, 150, 105)    # #059669 (Correct / safety)
MINT_SOFT    = RGBColor(236, 253, 245)  # #ECFDF5

LIGHT_BG     = RGBColor(248, 250, 252)  # #F8FAFC
WHITE        = RGBColor(255, 255, 255)
SLATE_DARK   = RGBColor(30, 41, 59)
SLATE_MED    = RGBColor(71, 85, 105)
SLATE_MUTED  = RGBColor(100, 116, 139)
BORDER_LIGHT = RGBColor(203, 213, 225)

FONT = "Segoe UI"
TOTAL_SLIDES = 18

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

def add_badge(slide, x, y, w, h, text, bg=INDIGO, fg=WHITE, size=11, bold=True, radius=0.45):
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
    add_rect(slide, 0, 0, 10.5, 0.08, fill=INDIGO)
    add_rect(slide, 10.5, 0, 2.833, 0.08, fill=SPARK_BRIGHT)
    badge_w = max(2.2, min(4.8, len(section_label) * 0.115 + 0.55))
    add_badge(slide, 0.55, 0.20, badge_w, 0.30, section_label, bg=badge_bg, fg=WHITE, size=10.5)
    add_text(slide, 0.55, 0.54, 12.23, 0.48, title, size=23.5, bold=True, color=INDIGO)
    add_rect(slide, 0.55, 1.05, 12.23, 0.018, fill=BORDER_LIGHT)
    # Footer
    add_rect(slide, 0.55, 7.03, 12.23, 0.014, fill=BORDER_LIGHT)
    add_text(slide, 0.55, 7.08, 9.8, 0.30,
             "KHTN 8 (Kết nối tri thức)  •  Chương V: Điện  •  Bài 20: Hiện tượng nhiễm điện do cọ xát",
             size=10, color=SLATE_MUTED)
    add_badge(slide, 11.78, 7.08, 1.00, 0.28, f"{page_num} / {TOTAL_SLIDES}",
              bg=VIOLET_SOFT, fg=INDIGO, size=10, bold=True)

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
set_bg(s1, INDIGO)
add_oval(s1, -1.2, 5.1, 3.8, 3.8, fill=INDIGO_CARD)
add_oval(s1, 10.8, -1.3, 3.6, 3.6, fill=INDIGO_CARD)
add_rect(s1, 0, 0, 13.333, 0.10, fill=SPARK_BRIGHT)

add_badge(s1, 0.72, 0.88, 3.85, 0.38, "KHOA HỌC TỰ NHIÊN 8  •  CHƯƠNG V", bg=VIOLET, fg=WHITE, size=11.5)
add_text(s1, 0.72, 1.48, 6.8, 0.44, "VẬT LÍ  •  CHỦ ĐỀ ĐIỆN", size=17, bold=True, color=NEG_BRIGHT)
add_text(s1, 0.72, 2.02, 7.1, 0.60, "BÀI 20", size=28, bold=True, color=SPARK_BRIGHT)
add_text(s1, 0.72, 2.66, 7.1, 1.95, "HIỆN TƯỢNG NHIỄM ĐIỆN\nDO CỌ XÁT", size=38, bold=True, color=WHITE, line_spacing=1.14)
add_rect(s1, 0.72, 4.78, 2.2, 0.06, fill=SPARK_BRIGHT)
add_text(s1, 0.72, 5.05, 6.8, 0.85,
         "Khám phá vật nhiễm điện, hai loại điện tích (+ và –),\nsự dịch chuyển electron, hiện tượng sấm sét và điện nghiệm.",
         size=15.5, color=NEG_SOFT, line_spacing=1.30)

add_rect(s1, 0.72, 6.18, 6.2, 0.62, fill=INDIGO_CARD, border=VIOLET, border_pt=1.2, rounded=True, radius=0.18)
add_text(s1, 0.92, 6.32, 5.8, 0.36, "Bộ sách: Kết nối tri thức với cuộc sống   |   Trang 84 – 87",
         size=13, bold=True, color=WHITE)

add_rect(s1, 8.02, 0.78, 4.72, 5.92, fill=WHITE, border=SPARK_BRIGHT, border_pt=2.5, rounded=True, radius=0.05)
add_picture_fit(s1, IMG_COVER, 8.14, 0.90, 4.48, 5.15)
add_text(s1, 8.15, 6.14, 4.46, 0.42, "Cấu tạo nguyên tử & Tương tác giữa các điện tích",
         size=11.8, bold=True, color=INDIGO, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 2: MỤC TIÊU BÀI HỌC & KHỞI ĐỘNG (TR. 84)
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_chrome(s2, "MỤC TIÊU & KHỞI ĐỘNG", "Mục tiêu bài học & Tình huống mở đầu (SGK tr. 84)", 2, badge_bg=SPARK)

# Top 2 Objective cards
objs = [
    ("MỤC TIÊU 01", "Nguyên nhân nhiễm điện", NEG_BLUE, NEG_SOFT,
     "Giải thích được sơ lược nguyên nhân một vật cách điện bị nhiễm điện do cọ xát dựa vào sự dịch chuyển của các electron."),
    ("MỤC TIÊU 02", "Giải thích thực tế", VIOLET, VIOLET_SOFT,
     "Giải thích được một vài hiện tượng thực tế quen thuộc liên quan đến sự nhiễm điện do cọ xát (chải tóc, bụi cánh quạt, sấm sét...)."),
]
for i, (tag, hd, col, soft, desc) in enumerate(objs):
    ox = 0.55 + i * 6.28
    add_rect(s2, ox, 1.28, 5.95, 2.38, fill=WHITE, border=col, border_pt=1.6, rounded=True, radius=0.06)
    add_rect(s2, ox + 0.14, 1.42, 5.67, 0.46, fill=col, rounded=True, radius=0.20)
    add_text(s2, ox + 0.28, 1.48, 5.40, 0.34, f"{tag}  •  {hd.upper()}", size=13, bold=True, color=WHITE)
    add_text(s2, ox + 0.24, 2.02, 5.47, 1.48, desc, size=14.8, color=SLATE_DARK, line_spacing=1.28)

# Bottom Hook Card (Khởi động)
add_rect(s2, 0.55, 3.94, 12.23, 2.86, fill=SPARK_SOFT, border=SPARK, border_pt=1.8, rounded=True, radius=0.06)
add_badge(s2, 0.82, 4.14, 2.85, 0.36, "HOẠT ĐỘNG KHỞI ĐỘNG (TR. 84)", bg=SPARK, fg=WHITE, size=11)
add_text(s2, 0.82, 4.66, 11.68, 0.96,
         "“Vì sao vào những ngày hanh khô, khi chải tóc bằng lược nhựa thì nhiều sợi tóc bị lược nhựa hút kéo thẳng ra?”",
         size=19, bold=True, italic=True, color=INDIGO, line_spacing=1.30)

# 3 Mini curiosity clues
clues = [
    ("Gợi ý 1", "Hiện tượng xảy ra rõ nhất vào ngày hanh khô."),
    ("Gợi ý 2", "Lược nhựa và mái tóc đã cọ xát liên tục vào nhau."),
    ("Gợi ý 3", "Sau bài học hôm nay, em sẽ giải thích thật dễ dàng!"),
]
for i, (cl_t, cl_d) in enumerate(clues):
    cx = 0.82 + i * 3.96
    add_rect(s2, cx, 5.82, 3.76, 0.78, fill=WHITE, border=SPARK_BRIGHT, border_pt=1.0, rounded=True, radius=0.14)
    add_rich_paragraphs(s2, cx + 0.14, 5.88, 3.48, 0.66, [
        [(cl_t + ": ", True, False, SPARK), (cl_d, False, False, SLATE_DARK)]
    ], size=12.5, line_spacing=1.18)


# ==============================================================================
# SLIDE 3: I. VẬT NHIỄM ĐIỆN — THÍ NGHIỆM 1 (HÌNH 20.1, TR. 84)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_chrome(s3, "PHẦN I • VẬT NHIỄM ĐIỆN", "Thí nghiệm 1: Làm vật nhiễm điện bằng cọ xát", 3, badge_bg=NEG_BLUE)

# Left: Authentic Hinh 20.1 + Preparation
add_rect(s3, 0.55, 1.24, 5.05, 4.34, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s3, IMG_HINH_20_1, 0.75, 1.36, 4.65, 2.55)
add_badge(s3, 1.28, 3.98, 3.60, 0.32, "Hình 20.1. Bố trí Thí nghiệm 1 (SGK)", bg=INDIGO, fg=WHITE, size=10.5)
add_rect(s3, 0.72, 4.42, 4.71, 1.02, fill=NEG_SOFT, border=NEG_BLUE, border_pt=1.0, rounded=True, radius=0.08)
add_rich_paragraphs(s3, 0.86, 4.48, 4.45, 0.90, [
    [("Chuẩn bị dụng cụ:", True, False, NEG_BLUE)],
    [("• 1 đũa nhựa, 1 đũa thuỷ tinh, mảnh vải len (dạ), mảnh vải lụa và một số mẩu giấy vụn.", False, False, SLATE_DARK)]
], size=12.2, line_spacing=1.18, space_after=2)

# Right: Procedure & Observation Table
add_rect(s3, 5.82, 1.24, 6.96, 4.34, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_rect(s3, 5.96, 1.38, 6.68, 0.46, fill=NEG_BLUE, rounded=True, radius=0.18)
add_text(s3, 6.08, 1.44, 6.44, 0.34, "TIẾN HÀNH & KẾT QUẢ QUAN SÁT THÍ NGHIỆM 1", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

t3 = s3.shapes.add_table(4, 2, Inches(5.98), Inches(1.98), Inches(6.64), Inches(3.42)).table
t3.columns[0].width = Inches(3.54)
t3.columns[1].width = Inches(3.10)
style_cell(t3.cell(0, 0), "Thao tác thí nghiệm", 13, True, WHITE, INDIGO, PP_ALIGN.CENTER)
style_cell(t3.cell(0, 1), "Hiện tượng quan sát được", 13, True, WHITE, INDIGO, PP_ALIGN.CENTER)
tn1_rows = [
    ("1. Đưa đũa nhựa (chưa cọ xát) lại gần các mẩu giấy vụn.", "Không có hiện tượng gì xảy ra (giấy vụn không bị hút)."),
    ("2. Cọ đũa nhựa vào mảnh vải len (hoặc dạ) rồi đưa lại gần giấy vụn.", "Đũa nhựa HÚT các mẩu giấy vụn lên!"),
    ("3. Cọ đũa thuỷ tinh vào mảnh vải lụa rồi đưa lại gần giấy vụn.", "Đũa thuỷ tinh cũng HÚT các mẩu giấy vụn lên!"),
]
for idx, (op, res) in enumerate(tn1_rows, start=1):
    bg_r = WHITE if idx % 2 == 1 else LIGHT_BG
    style_cell(t3.cell(idx, 0), op, 12.6, False, SLATE_DARK, bg_r)
    style_cell(t3.cell(idx, 1), res, 12.6, idx > 1, EMERALD if idx > 1 else SLATE_MED, bg_r)

# Bottom Conclusion Callout
add_rect(s3, 0.55, 5.76, 12.23, 1.08, fill=MINT_SOFT, border=EMERALD, border_pt=1.8, rounded=True, radius=0.08)
add_rect(s3, 0.55, 5.76, 0.14, 1.08, fill=EMERALD)
add_rich_paragraphs(s3, 0.85, 5.88, 11.75, 0.86, [
    [("KẾT LUẬN:  ", True, False, EMERALD),
     ("Các vật sau khi bị cọ xát có tính chất ", False, False, SLATE_DARK),
     ("hút được các vật khác", True, False, INDIGO),
     (" (như mẩu giấy vụn) được gọi là ", False, False, SLATE_DARK),
     ("vật nhiễm điện", True, False, POS_RED),
     (" hay ", False, False, SLATE_DARK),
     ("vật mang điện tích", True, False, NEG_BLUE), (".", False, False, SLATE_DARK)]
], size=15.5, line_spacing=1.25)


# ==============================================================================
# SLIDE 4: THÍ NGHIỆM 2 — TƯƠNG TÁC GIỮA CÁC VẬT NHIỄM ĐIỆN (HÌNH 20.2, TR. 85)
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_chrome(s4, "PHẦN I • VẬT NHIỄM ĐIỆN", "Thí nghiệm 2: Tương tác giữa các vật nhiễm điện", 4, badge_bg=VIOLET)

# Top large crisp TikZ diagram Hinh 20.2
add_rect(s4, 0.55, 1.22, 12.23, 3.68, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s4, IMG_TN2, 0.72, 1.32, 11.88, 3.48)

# Bottom 2 cards answering Q1 & Q2 p. 85
add_rect(s4, 0.55, 5.06, 5.95, 1.80, fill=POS_SOFT, border=POS_RED, border_pt=1.4, rounded=True, radius=0.08)
add_rich_paragraphs(s4, 0.76, 5.14, 5.54, 1.64, [
    [("Câu 1 (tr. 85): Điện tích trên đũa thuỷ tinh và đũa nhựa có cùng loại không?", True, False, POS_RED)],
    [("→ KHÔNG CÙNG LOẠI.", True, False, INDIGO),
     (" Vì hai đũa nhựa cùng cọ vải len thì đẩy nhau (nhiễm điện như nhau), còn đũa thuỷ tinh cọ vải lụa lại hút đũa nhựa → chúng nhiễm điện khác nhau.", False, False, SLATE_DARK)]
], size=12.8, line_spacing=1.22, space_after=4)

add_rect(s4, 6.83, 5.06, 5.95, 1.80, fill=NEG_SOFT, border=NEG_BLUE, border_pt=1.4, rounded=True, radius=0.08)
add_rich_paragraphs(s4, 7.04, 5.14, 5.54, 1.64, [
    [("Câu 2 (tr. 85): Các điện tích cùng loại và khác loại tác dụng nhau thế nào?", True, False, NEG_BLUE)],
    [("• Hai vật nhiễm điện CÙNG LOẠI (như nhau) thì ĐẨY NHAU.", True, False, POS_RED)],
    [("• Hai vật nhiễm điện KHÁC LOẠI (khác nhau) thì HÚT NHAU.", True, False, NEG_BLUE)],
], size=12.8, line_spacing=1.22, space_after=4)


# ==============================================================================
# SLIDE 5: HAI LOẠI ĐIỆN TÍCH, QUY ƯỚC & GIẢI ĐÁP MỞ ĐẦU (TR. 85)
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_chrome(s5, "PHẦN I • HAI LOẠI ĐIỆN TÍCH", "Quy ước hai loại điện tích & Giải đáp tình huống mở đầu", 5, badge_bg=POS_RED)

# Left: Positive Charge (+)
add_rect(s5, 0.55, 1.24, 5.95, 2.52, fill=POS_SOFT, border=POS_RED, border_pt=1.8, rounded=True, radius=0.06)
add_oval(s5, 0.80, 1.50, 0.86, 0.86, fill=POS_RED)
add_text(s5, 0.80, 1.56, 0.86, 0.72, "+", size=34, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s5, 1.84, 1.50, 4.45, 0.42, "ĐIỆN TÍCH DƯƠNG (+)", size=18, bold=True, color=POS_RED)
add_text(s5, 1.84, 1.96, 4.45, 0.40, "Quy ước theo SGK (tr. 85)", size=12, italic=True, color=SLATE_MED)
add_text(s5, 0.80, 2.52, 5.45, 1.08,
         "Là điện tích xuất hiện ở ĐŨA THUỶ TINH sau khi cọ xát vào mảnh VẢI LỤA.",
         size=15, bold=True, color=SLATE_DARK, line_spacing=1.28)

# Right: Negative Charge (-)
add_rect(s5, 6.83, 1.24, 5.95, 2.52, fill=NEG_SOFT, border=NEG_BLUE, border_pt=1.8, rounded=True, radius=0.06)
add_oval(s5, 7.08, 1.50, 0.86, 0.86, fill=NEG_BLUE)
add_text(s5, 7.08, 1.52, 0.86, 0.72, "–", size=34, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s5, 8.12, 1.50, 4.45, 0.42, "ĐIỆN TÍCH ÂM (–)", size=18, bold=True, color=NEG_BLUE)
add_text(s5, 8.12, 1.96, 4.45, 0.40, "Quy ước theo SGK (tr. 85)", size=12, italic=True, color=SLATE_MED)
add_text(s5, 7.08, 2.52, 5.45, 1.08,
         "Là điện tích xuất hiện ở ĐŨA NHỰA sau khi cọ xát vào mảnh VẢI LEN (hoặc dạ).",
         size=15, bold=True, color=SLATE_DARK, line_spacing=1.28)

# Middle interaction summary strip
add_rect(s5, 0.55, 3.96, 12.23, 0.72, fill=INDIGO, rounded=True, radius=0.18)
add_text(s5, 0.80, 4.10, 11.73, 0.44,
         "QUY LUẬT TƯƠNG TÁC:      (+)  ↔  (+)  ĐẨY NHAU      |      (–)  ↔  (–)  ĐẨY NHAU      |      (+)  → ←  (–)  HÚT NHAU",
         size=14.5, bold=True, color=SPARK_BRIGHT, align=PP_ALIGN.CENTER)

# Bottom: Answer to Warm-up Question (p. 85)
add_rect(s5, 0.55, 4.90, 12.23, 1.94, fill=SPARK_SOFT, border=SPARK, border_pt=1.6, rounded=True, radius=0.06)
add_badge(s5, 0.80, 5.06, 3.40, 0.34, "GIẢI ĐÁP CÂU HỎI MỞ ĐẦU (TR. 85)", bg=SPARK, fg=WHITE, size=11)
add_rich_paragraphs(s5, 0.80, 5.50, 11.73, 1.24, [
    [("Vì sao ngày hanh khô chải tóc bằng lược nhựa, nhiều sợi tóc bị hút kéo thẳng ra?", True, True, INDIGO)],
    [("→ Giải thích: ", True, False, EMERALD),
     ("Khi chải tóc khô, lược nhựa và tóc cọ xát vào nhau nên ", False, False, SLATE_DARK),
     ("cả lược nhựa và tóc đều bị nhiễm điện trái dấu", True, False, POS_RED),
     (" (lược nhựa và tóc hút nhau), đồng thời các sợi tóc nhiễm điện cùng dấu nên đẩy nhau xoè ra → nhiều sợi tóc bị lược nhựa hút kéo thẳng ra.", False, False, SLATE_DARK)]
], size=14, line_spacing=1.25, space_after=4)


# ==============================================================================
# SLIDE 6: II. GIẢI THÍCH SỰ NHIỄM ĐIỆN — ÔN TẬP CẤU TẠO NGUYÊN TỬ (TR. 86)
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_chrome(s6, "PHẦN II • GIẢI THÍCH SỰ NHIỄM ĐIỆN", "Ôn tập cấu tạo nguyên tử & Sự dịch chuyển electron", 6, badge_bg=VIOLET)

# Left: Crisp TikZ Atom Diagram
add_rect(s6, 0.55, 1.24, 5.75, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s6, IMG_ATOM, 0.72, 1.44, 5.41, 4.75)
add_badge(s6, 1.45, 6.32, 3.95, 0.34, "Mô hình sơ lược cấu tạo nguyên tử (KHTN 7)", bg=INDIGO, fg=WHITE, size=11)

# Right: Answers to 2 Discussion Questions p. 86
add_rect(s6, 6.55, 1.24, 6.23, 2.95, fill=WHITE, border=POS_RED, border_pt=1.5, rounded=True, radius=0.06)
add_rect(s6, 6.70, 1.38, 5.93, 0.46, fill=POS_RED, rounded=True, radius=0.18)
add_text(s6, 6.84, 1.44, 5.65, 0.34, "CÂU 1 (TR. 86): NGUYÊN TỬ CÓ CẤU TẠO NHƯ THẾ NÀO?", size=13, bold=True, color=WHITE)
add_rich_paragraphs(s6, 6.76, 1.96, 5.82, 2.10, [
    [("• Hạt nhân ở tâm: ", True, False, POS_RED),
     ("Mang điện tích DƯƠNG (+), gồm hạt proton (+) và neutron (không mang điện).", False, False, SLATE_DARK)],
    [("• Lớp vỏ nguyên tử: ", True, False, NEG_BLUE),
     ("Gồm các hạt electron (e⁻) mang điện tích ÂM (–) chuyển động xung quanh hạt nhân.", False, False, SLATE_DARK)],
    [("• Trạng thái bình thường: ", True, False, INDIGO),
     ("Tổng điện tích dương bằng tổng độ lớn điện tích âm → nguyên tử trung hoà về điện.", False, False, SLATE_DARK)],
], size=13.5, line_spacing=1.24, space_after=5)

add_rect(s6, 6.55, 4.38, 6.23, 2.44, fill=SPARK_SOFT, border=SPARK, border_pt=1.5, rounded=True, radius=0.06)
add_rect(s6, 6.70, 4.52, 5.93, 0.46, fill=SPARK, rounded=True, radius=0.18)
add_text(s6, 6.84, 4.58, 5.65, 0.34, "CÂU 2 (TR. 86): ELECTRON DỊCH CHUYỂN NHƯ THẾ NÀO?", size=13, bold=True, color=WHITE)
add_rich_paragraphs(s6, 6.76, 5.10, 5.82, 1.60, [
    [("• Electron có khối lượng rất nhỏ và nằm ở lớp vỏ ngoài nên có thể ", False, False, SLATE_DARK),
     ("dễ dàng dịch chuyển từ nguyên tử này sang nguyên tử khác, từ vật này sang vật khác", True, False, INDIGO),
     (" khi hai vật cọ xát với nhau.", False, False, SLATE_DARK)],
    [("→ Chính sự dịch chuyển của electron là nguyên nhân làm vật bị nhiễm điện!", True, False, POS_RED)],
], size=13.5, line_spacing=1.24, space_after=5)


# ==============================================================================
# SLIDE 7: GIẢI THÍCH NHIỄM ĐIỆN DƯƠNG & ÂM KHI CỌ XÁT (TR. 86)
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_chrome(s7, "PHẦN II • BẢN CHẤT NHIỄM ĐIỆN", "Giải thích sự nhiễm điện của đũa thuỷ tinh và đũa nhựa", 7, badge_bg=NEG_BLUE)

# Centerpiece crisp TikZ electron transfer infographic
add_rect(s7, 0.55, 1.22, 12.23, 4.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s7, IMG_TRANSFER, 0.72, 1.32, 11.88, 4.38)

# Bottom golden memory rule (2 crisp cards)
add_rect(s7, 0.55, 5.96, 5.95, 0.90, fill=POS_SOFT, border=POS_RED, border_pt=1.5, rounded=True, radius=0.12)
add_text(s7, 0.78, 6.06, 5.50, 0.70,
         "MẸO NHỚ 1: Vật MẤT bớt electron (e⁻)\n→ Thiếu điện tích âm → Nhiễm điện DƯƠNG (+)",
         size=13.5, bold=True, color=POS_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

add_rect(s7, 6.83, 5.96, 5.95, 0.90, fill=NEG_SOFT, border=NEG_BLUE, border_pt=1.5, rounded=True, radius=0.12)
add_text(s7, 7.06, 6.06, 5.50, 0.70,
         "MẸO NHỚ 2: Vật NHẬN thêm electron (e⁻)\n→ Dư điện tích âm → Nhiễm điện ÂM (–)",
         size=13.5, bold=True, color=NEG_BLUE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)


# ==============================================================================
# SLIDE 8: VẬN DỤNG GIẢI THÍCH HIỆN TƯỢNG THỰC TẾ (CÂU 1 & 2 TR. 86)
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_chrome(s8, "VẬN DỤNG THỰC TẾ • TRANG 86", "Giải thích các hiện tượng nhiễm điện trong đời sống", 8, badge_bg=EMERALD)

# Left: Cau 1 - Canh quat bam bui
add_rect(s8, 0.55, 1.26, 5.95, 5.56, fill=WHITE, border=NEG_BLUE, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s8, 0.70, 1.40, 5.65, 0.52, fill=NEG_BLUE, rounded=True, radius=0.18)
add_text(s8, 0.80, 1.48, 5.45, 0.36, "HIỆN TƯỢNG 1: CÁNH QUẠT ĐIỆN BÁM NHIỀU BỤI", size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s8, 0.78, 2.08, 5.48, 1.05, fill=NEG_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_text(s8, 0.94, 2.16, 5.16, 0.88,
         "Câu hỏi 1 (SGK tr. 86): Giải thích tại sao bụi lại bám nhiều ở cánh quạt điện sau một thời gian sử dụng?",
         size=14, bold=True, italic=True, color=INDIGO, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.24)

add_rich_paragraphs(s8, 0.82, 3.32, 5.40, 3.30, [
    [("Giải thích chi tiết:", True, False, NEG_BLUE)],
    [("1. Khi quạt điện hoạt động, cánh quạt quay với tốc độ cao và ", False, False, SLATE_DARK),
     ("cọ xát liên tục với không khí", True, False, INDIGO), (".", False, False, SLATE_DARK)],
    [("2. Do cọ xát mạnh, cánh quạt bị ", False, False, SLATE_DARK),
     ("nhiễm điện", True, False, POS_RED),
     (" (đặc biệt mạnh ở phần mép cánh quạt – nơi tốc độ cọ xát lớn nhất).", False, False, SLATE_DARK)],
    [("3. Cánh quạt nhiễm điện sẽ ", False, False, SLATE_DARK),
     ("hút các hạt bụi nhỏ, nhẹ", True, False, EMERALD),
     (" lơ lửng trong không khí bám chặt vào bề mặt cánh quạt.", False, False, SLATE_DARK)],
], size=13.8, line_spacing=1.26, space_after=8)

# Right: Cau 2 - Lau guong kinh bang khan bong kho
add_rect(s8, 6.83, 1.26, 5.95, 5.56, fill=WHITE, border=VIOLET, border_pt=1.6, rounded=True, radius=0.05)
add_rect(s8, 6.98, 1.40, 5.65, 0.52, fill=VIOLET, rounded=True, radius=0.18)
add_text(s8, 7.08, 1.48, 5.45, 0.36, "HIỆN TƯỢNG 2: LAU GƯƠNG KÍNH BẰNG KHĂN KHÔ", size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s8, 7.06, 2.08, 5.48, 1.25, fill=VIOLET_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_text(s8, 7.22, 2.16, 5.16, 1.08,
         "Câu hỏi 2 (SGK tr. 86): Vì sao vào ngày khô ráo, khi lau gương soi, kính cửa sổ hay màn hình ti vi bằng khăn bông khô vẫn thấy bụi bông bám vào?",
         size=13.5, bold=True, italic=True, color=INDIGO, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

add_rich_paragraphs(s8, 7.10, 3.48, 5.40, 2.30, [
    [("Giải thích chi tiết:", True, False, VIOLET)],
    [("1. Khi dùng khăn bông khô lau chùi, bề mặt gương / kính / màn hình ", False, False, SLATE_DARK),
     ("cọ xát với khăn bông", True, False, INDIGO),
     (" nên bị nhiễm điện.", False, False, SLATE_DARK)],
    [("2. Vật nhiễm điện có tính chất hút các vật nhẹ → ", False, False, SLATE_DARK),
     ("hút các sợi bụi bông li ti", True, False, POS_RED),
     (" từ khăn bám ngược lại vào bề mặt kính.", False, False, SLATE_DARK)],
], size=13.6, line_spacing=1.25, space_after=7)

add_rect(s8, 7.06, 5.88, 5.48, 0.74, fill=MINT_SOFT, border=EMERALD, border_pt=1.2, rounded=True, radius=0.12)
add_text(s8, 7.22, 5.94, 5.16, 0.62,
         "Mẹo hay: Dùng khăn vải sợi mịn hơi ẩm hoặc giấy báo thấm nước lau kính để giảm sự nhiễm điện do cọ xát!",
         size=12.5, bold=True, color=EMERALD, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)


# ==============================================================================
# SLIDE 9: EM CÓ BIẾT 1 — SẤM SÉT & PHÒNG TRÁNH SÉT ĐÁNH (HÌNH 20.3, TR. 86)
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_chrome(s9, "EM CÓ BIẾT • HÌNH 20.3 (TR. 86)", "Hiện tượng Sấm sét & Kĩ năng phòng tránh sét đánh", 9, badge_bg=SPARK)

# Left: Photo + Mechanism
add_rect(s9, 0.55, 1.24, 5.85, 5.58, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s9, IMG_HINH_20_3, 0.72, 1.38, 5.51, 2.65)
add_badge(s9, 1.55, 4.10, 3.85, 0.32, "Hình 20.3. Tia sét lúc trời mưa dông (SGK)", bg=INDIGO, fg=WHITE, size=10.5)

add_rect(s9, 0.75, 4.54, 5.45, 2.12, fill=SPARK_SOFT, border=SPARK, border_pt=1.2, rounded=True, radius=0.08)
add_rich_paragraphs(s9, 0.90, 4.62, 5.16, 1.96, [
    [("Nguyên nhân hình thành Sấm & Sét:", True, False, SPARK)],
    [("• Giọt nước trong luồng khí bốc lên cao cọ xát mạnh → đám mây dông bị nhiễm điện.", False, False, SLATE_DARK)],
    [("• SÉT: ", True, False, POS_RED), ("Hai đám mây tích điện trái dấu lại gần nhau → phóng tia lửa điện phát ánh sáng chói loà.", False, False, SLATE_DARK)],
    [("• SẤM: ", True, False, INDIGO), ("Nhiệt độ cao làm không khí dãn nở đột ngột, phát tiếng nổ lớn.", False, False, SLATE_DARK)],
], size=12.5, line_spacing=1.2, space_after=3)

# Right: Safety Playbook (Indoors vs Outdoors)
add_rect(s9, 6.62, 1.24, 6.16, 2.70, fill=WHITE, border=NEG_BLUE, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s9, 6.76, 1.38, 5.88, 0.46, fill=NEG_BLUE, rounded=True, radius=0.18)
add_text(s9, 6.90, 1.44, 5.60, 0.34, "PHÒNG TRÁNH SÉT KHI Ở TRONG NHÀ", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rich_paragraphs(s9, 6.82, 1.96, 5.76, 1.86, [
    [("• Đứng xa cửa sổ, cửa ra vào và các đồ dùng điện.", False, False, SLATE_DARK)],
    [("• Tránh các chỗ ẩm ướt như buồng tắm, bể nước, vòi nước.", False, False, SLATE_DARK)],
    [("• Không nên dùng điện thoại (đặc biệt điện thoại đang sạc / có dây).", False, False, SLATE_DARK)],
    [("• Nên rút phích cắm các thiết bị điện trước khi cơn dông đến gần.", True, False, NEG_BLUE)],
], size=13.2, line_spacing=1.22, space_after=5)

add_rect(s9, 6.62, 4.12, 6.16, 2.70, fill=WHITE, border=POS_RED, border_pt=1.5, rounded=True, radius=0.05)
add_rect(s9, 6.76, 4.26, 5.88, 0.46, fill=POS_RED, rounded=True, radius=0.18)
add_text(s9, 6.90, 4.32, 5.60, 0.34, "PHÒNG TRÁNH SÉT KHI Ở NGOÀI TRỜI", size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rich_paragraphs(s9, 6.82, 4.84, 5.76, 1.86, [
    [("• TUYỆT ĐỐI KHÔNG trú mưa dưới tán cây cao.", True, False, POS_RED)],
    [("• Tránh các khu vực trống trải, vị trí cao hơn xung quanh (đồi, đỉnh dốc, cánh đồng rộng).", False, False, SLATE_DARK)],
    [("• Tránh xa các vật dụng bằng kim loại như xe đạp, xe máy, hàng rào sắt, cột điện.", False, False, SLATE_DARK)],
    [("• Nhanh chóng tìm nơi trú ẩn an toàn (nhà kiên cố, ô tô đóng kín cửa).", False, False, SLATE_DARK)],
], size=13.2, line_spacing=1.22, space_after=5)


# ==============================================================================
# SLIDE 10: EM CÓ BIẾT 2 — ĐIỆN NGHIỆM (HÌNH 20.4, TR. 87)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_chrome(s10, "EM CÓ BIẾT • HÌNH 20.4 (TR. 87)", "Điện nghiệm — Dụng cụ phát hiện vật nhiễm điện", 10, badge_bg=VIOLET)

# Left: Authentic Hinh 20.4
add_rect(s10, 0.55, 1.26, 5.55, 5.54, fill=WHITE, border=BORDER_LIGHT, border_pt=1.3, rounded=True, radius=0.05)
add_picture_fit(s10, IMG_HINH_20_4, 0.72, 1.50, 5.21, 3.85)
add_badge(s10, 1.50, 5.48, 3.65, 0.34, "Hình 20.4. Cấu tạo & hoạt động của Điện nghiệm", bg=INDIGO, fg=WHITE, size=10.5)
add_text(s10, 0.78, 5.95, 5.09, 0.68,
         "a) Hai lá kim loại cụp lại khi chưa nhiễm điện.\nb) Hai lá kim loại xoè ra khi chạm vật nhiễm điện vào quả cầu B.",
         size=12.5, italic=True, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.25)

# Right: 3 Structured Cards (Công dụng, Cấu tạo, Nguyên tắc)
dn_cards = [
    ("1. CÔNG DỤNG", NEG_BLUE, NEG_SOFT,
     "Điện nghiệm là dụng cụ thí nghiệm dùng để phát hiện xem một vật có bị nhiễm điện hay không, và so sánh mức độ nhiễm điện mạnh hay yếu."),
    ("2. CẤU TẠO (HÌNH 20.4a)", VIOLET, VIOLET_SOFT,
     "• Thanh kim loại A: đầu trên gắn quả cầu kim loại B, đầu dưới gắn 2 lá kim loại rất mỏng có thể xoè ra, cụp vào dễ dàng.\n• Toàn bộ đặt trong hộp kín có mặt kính trong suốt để quan sát và tránh gió."),
    ("3. NGUYÊN TẮC HOẠT ĐỘNG (HÌNH 20.4b)", EMERALD, MINT_SOFT,
     "• Đưa vật cần kiểm tra chạm vào quả cầu B. Nếu vật nhiễm điện → thanh A và hai lá kim loại nhiễm điện CÙNG DẤU → đẩy nhau (XOÈ RA).\n• Góc xoè của hai lá kim loại càng lớn thì vật nhiễm điện càng mạnh!"),
]
dn_y = 1.26
for title_dn, col, soft, body_dn in dn_cards:
    box_h = 1.44 if "CÔNG DỤNG" in title_dn else 1.92
    add_rect(s10, 6.35, dn_y, 6.43, box_h, fill=soft, border=col, border_pt=1.4, rounded=True, radius=0.06)
    add_badge(s10, 6.55, dn_y + 0.14, 3.85, 0.32, title_dn, bg=col, fg=WHITE, size=11)
    add_text(s10, 6.55, dn_y + 0.54, 6.03, box_h - 0.62, body_dn, size=13.2, color=SLATE_DARK, line_spacing=1.24)
    dn_y += box_h + 0.14


# ==============================================================================
# SLIDE 11: TỔNG KẾT BÀI HỌC (EM ĐÃ HỌC & EM CÓ THỂ — TR. 87)
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_chrome(s11, "TỔNG KẾT BÀI HỌC", "Em đã học & Em có thể vận dụng (SGK tr. 87)", 11, badge_bg=INDIGO)

# Left: EM DA HOC
add_rect(s11, 0.55, 1.28, 7.15, 5.52, fill=WHITE, border=NEG_BLUE, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s11, 0.70, 1.42, 6.85, 0.54, fill=NEG_BLUE, rounded=True, radius=0.18)
add_text(s11, 0.80, 1.50, 6.65, 0.38, "EM ĐÃ HỌC", size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

learned20 = [
    ("1", "Nhiễm điện do cọ xát",
     "Có thể làm nhiễm điện nhiều vật cách điện bằng cách cọ xát; vật bị nhiễm điện có khả năng hút các vật khác (vật nhẹ như mẩu giấy vụn, sợi tóc...)."),
    ("2", "Tương tác giữa hai loại điện tích",
     "Có 2 loại điện tích: dương (+) và âm (–). Các vật nhiễm điện cùng loại thì đẩy nhau, khác loại thì hút nhau."),
    ("3", "Giải thích bằng electron (e⁻)",
     "Khi cọ xát, electron dịch chuyển từ vật này sang vật kia: vật mất electron nhiễm điện dương (+), vật nhận thêm electron nhiễm điện âm (–)."),
]
for i, (num, hdr, body) in enumerate(learned20):
    ly = 2.12 + i * 1.52
    add_rect(s11, 0.78, ly, 6.68, 1.36, fill=NEG_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
    add_oval(s11, 0.94, ly + 0.39, 0.56, 0.56, fill=NEG_BLUE)
    add_text(s11, 0.94, ly + 0.47, 0.56, 0.38, num, size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rich_paragraphs(s11, 1.64, ly + 0.10, 5.68, 1.18, [
        [(hdr, True, False, INDIGO)],
        [(body, False, False, SLATE_DARK)]
    ], size=13, line_spacing=1.2, space_after=2)

# Right: EM CO THE + Cheat-sheet card
add_rect(s11, 7.95, 1.28, 4.83, 2.75, fill=WHITE, border=POS_RED, border_pt=1.8, rounded=True, radius=0.05)
add_rect(s11, 8.10, 1.42, 4.53, 0.52, fill=POS_RED, rounded=True, radius=0.18)
add_text(s11, 8.20, 1.49, 4.33, 0.36, "EM CÓ THỂ", size=16.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s11, 8.15, 2.12, 4.43, 1.70, fill=POS_SOFT, border=BORDER_LIGHT, rounded=True, radius=0.08)
add_text(s11, 8.32, 2.28, 4.10, 1.40,
         "Giải thích được một số hiện tượng liên quan đến sự nhiễm điện do cọ xát trong thực tế (chải tóc, bụi bám cánh quạt, lau kính, hiện tượng sấm sét và cách phòng tránh an toàn).",
         size=13.5, bold=True, color=SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.28)

# Quick memory card bottom-right
add_rect(s11, 7.95, 4.24, 4.83, 2.56, fill=INDIGO, rounded=True, radius=0.06)
add_badge(s11, 8.20, 4.42, 4.33, 0.36, "BẢNG TRA CỨU NHANH", bg=SPARK_BRIGHT, fg=INDIGO, size=11.5)
add_rich_paragraphs(s11, 8.20, 4.94, 4.33, 1.72, [
    [("• Thuỷ tinh cọ lụa: ", True, False, POS_SOFT), ("Thuỷ tinh (+), Lụa (–)", True, False, SPARK_BRIGHT)],
    [("• Nhựa cọ vải len: ", True, False, NEG_SOFT), ("Nhựa (–), Len (+)", True, False, NEG_BRIGHT)],
    [("• Mất e⁻ → (+);  Nhận e⁻ → (–)", True, False, WHITE)],
    [("• Cùng dấu ĐẨY;  Trái dấu HÚT", True, False, WHITE)],
], size=13.5, line_spacing=1.30, space_after=5)


# ==============================================================================
# SLIDE 12: SECTION DIVIDER — LUYỆN TẬP & CỦNG CỐ
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
set_bg(s12, INDIGO)
add_oval(s12, -1.5, -1.5, 4.2, 4.2, fill=INDIGO_CARD)
add_oval(s12, 10.6, 4.6, 4.0, 4.0, fill=INDIGO_CARD)
add_rect(s12, 0, 0, 13.333, 0.10, fill=SPARK_BRIGHT)

add_badge(s12, 4.75, 1.65, 3.83, 0.44, "LUYỆN TẬP  •  CỦNG CỐ KIẾN THỨC", bg=SPARK, fg=WHITE, size=12.5)
add_text(s12, 1.0, 2.35, 11.333, 1.15, "THỬ TÀI NHÀ VẬT LÍ TĨNH ĐIỆN", size=42, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_rect(s12, 5.4, 3.65, 2.53, 0.06, fill=NEG_BRIGHT)
add_text(s12, 1.8, 3.95, 9.733, 0.85,
         "Cùng chinh phục 5 câu hỏi trắc nghiệm nhanh để kiểm tra mức độ nắm vững\nkiến thức Bài 20: Hiện tượng nhiễm điện do cọ xát!",
         size=18, color=NEG_SOFT, align=PP_ALIGN.CENTER, line_spacing=1.35)

q_tags = ["Vật nhiễm điện", "Quy ước (+) / (–)", "Tương tác đẩy – hút", "Dịch chuyển e⁻", "Sấm sét & Điện nghiệm"]
for i, qt in enumerate(q_tags):
    add_badge(s12, 0.62 + i * 2.48, 5.35, 2.26, 0.48, qt, bg=INDIGO_CARD, fg=SPARK_BRIGHT, size=11.5, radius=0.35)


# ==============================================================================
# SLIDES 13 – 17: 5 CÂU HỎI TRẮC NGHIỆM CỦNG CỐ
# ==============================================================================
quiz20 = [
    (13, "CÂU HỎI 1 / 5",
     "Vật nào dưới đây sau khi bị cọ xát có khả năng hút được các mẩu giấy vụn nhỏ?",
     [("A", "Chiếc lược nhựa sau khi chải tóc khô."),
      ("B", "Chiếc đũa nhựa chưa cọ xát vào vật gì."),
      ("C", "Chiếc đũa thuỷ tinh để yên trên bàn."),
      ("D", "Mảnh giấy vụn đặt yên trên mặt bàn.")],
     0,
     "Lược nhựa sau khi chải tóc khô bị cọ xát nên nhiễm điện, có tính chất hút các vật nhẹ như mẩu giấy vụn, sợi tóc."),
    (14, "CÂU HỎI 2 / 5",
     "Theo quy ước, sau khi cọ xát đũa thuỷ tinh vào mảnh vải lụa và cọ xát đũa nhựa vào mảnh vải len thì:",
     [("A", "Đũa thuỷ tinh nhiễm điện âm (–); đũa nhựa nhiễm điện dương (+)."),
      ("B", "Đũa thuỷ tinh nhiễm điện dương (+); đũa nhựa nhiễm điện âm (–)."),
      ("C", "Cả đũa thuỷ tinh và đũa nhựa đều nhiễm điện dương (+)."),
      ("D", "Cả đũa thuỷ tinh và đũa nhựa đều nhiễm điện âm (–).")],
     1,
     "Quy ước chuẩn SGK: Đũa thuỷ tinh cọ vải lụa mang điện tích dương (+); đũa nhựa cọ vải len mang điện tích âm (–)."),
    (15, "CÂU HỎI 3 / 5",
     "Đưa hai quả cầu nhẹ A và B đã nhiễm điện lại gần nhau thì thấy chúng ĐẨY NHAU. Biết quả cầu A nhiễm điện dương (+), hỏi quả cầu B mang điện tích gì?",
     [("A", "Quả cầu B nhiễm điện âm (–)."),
      ("B", "Quả cầu B không mang điện tích."),
      ("C", "Quả cầu B nhiễm điện dương (+)."),
      ("D", "Không thể xác định được dấu điện tích của B.")],
     2,
     "Hai vật nhiễm điện đẩy nhau chứng tỏ chúng mang điện tích CÙNG LOẠI → A mang điện dương (+) nên B cũng mang điện dương (+)."),
    (16, "CÂU HỎI 4 / 5",
     "Khi cọ xát đũa nhựa vào mảnh vải len, đũa nhựa bị nhiễm điện âm (–) là do nguyên nhân nào sau đây?",
     [("A", "Các electron dịch chuyển từ đũa nhựa sang mảnh vải len."),
      ("B", "Các hạt nhân nguyên tử dịch chuyển từ vải len sang đũa nhựa."),
      ("C", "Các electron dịch chuyển từ mảnh vải len sang đũa nhựa."),
      ("D", "Đũa nhựa tự sinh ra thêm các hạt mang điện tích âm.")],
     2,
     "Khi cọ xát đũa nhựa vào vải len, electron dịch chuyển từ vải len sang đũa nhựa → đũa nhựa nhận thêm electron nên nhiễm điện âm (–)."),
    (17, "CÂU HỎI 5 / 5",
     "Khi đang ở ngoài trời và gặp cơn mưa dông có sấm sét, hành động nào sau đây là AN TOÀN NHẤT?",
     [("A", "Chạy vào trú mưa dưới tán một cây cổ thụ cao lớn."),
      ("B", "Đứng gần hàng rào sắt hoặc cầm xe đạp bằng kim loại."),
      ("C", "Đứng trên đỉnh đồi cao trống trải để quan sát."),
      ("D", "Tránh xa cây cao, kim loại và nhanh chóng vào nhà kiên cố.")],
     3,
     "Tránh xa cây cao, vị trí cao trống trải và vật dụng kim loại; tìm nơi trú ẩn trong nhà kiên cố là biện pháp phòng tránh sét an toàn nhất."),
]

for pnum, qtag, qtext, opts, correct_idx, explain in quiz20:
    sq = prs.slides.add_slide(BLANK)
    add_chrome(sq, f"LUYỆN TẬP  •  {qtag}", "Trắc nghiệm củng cố kiến thức", pnum, badge_bg=SPARK)

    add_rect(sq, 0.55, 1.24, 12.23, 1.44, fill=INDIGO, rounded=True, radius=0.08)
    add_badge(sq, 0.80, 1.38, 1.85, 0.32, qtag, bg=SPARK_BRIGHT, fg=INDIGO, size=11)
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
        add_oval(sq, ox + 0.22, oy + 0.40, 0.64, 0.64, fill=EMERALD if is_ans else NEG_BLUE)
        add_text(sq, ox + 0.22, oy + 0.50, 0.64, 0.44, ltr, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        ty_off = 0.28 if is_ans else 0.18
        add_text(sq, ox + 1.02, oy + ty_off, ow - 1.25, oh - ty_off - 0.14, otxt, size=15.0, bold=is_ans,
                 color=INDIGO if is_ans else SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if is_ans:
            add_badge(sq, ox + ow - 1.65, oy + 0.10, 1.50, 0.26, "✓ ĐÁP ÁN ĐÚNG", bg=EMERALD, fg=WHITE, size=9.5)

    add_rect(sq, 0.55, 6.24, 12.23, 0.64, fill=SPARK_SOFT, border=SPARK, border_pt=1.2, rounded=True, radius=0.14)
    add_rich_paragraphs(sq, 0.78, 6.34, 11.78, 0.46, [
        [("Giải thích nhanh:  ", True, False, SPARK), (explain, False, False, SLATE_DARK)]
    ], size=12.8, line_spacing=1.15)


# ==============================================================================
# SLIDE 18: HƯỚNG DẪN TỰ HỌC Ở NHÀ & KẾT THÚC
# ==============================================================================
s18 = prs.slides.add_slide(BLANK)
set_bg(s18, INDIGO)
add_oval(s18, -1.0, 5.1, 3.6, 3.6, fill=INDIGO_CARD)
add_oval(s18, 10.6, -1.2, 3.6, 3.6, fill=INDIGO_CARD)
add_rect(s18, 0, 0, 13.333, 0.10, fill=SPARK_BRIGHT)

add_badge(s18, 0.72, 0.72, 3.25, 0.38, "HƯỚNG DẪN TỰ HỌC Ở NHÀ", bg=SPARK, fg=WHITE, size=11.5)
add_text(s18, 0.72, 1.24, 6.8, 0.55, "Nhiệm vụ sau tiết học", size=28, bold=True, color=WHITE)

hws20 = [
    ("01", "Ôn tập kiến thức trọng tâm",
     "Học thuộc mục Em đã học (SGK tr. 87), ghi nhớ quy ước dấu điện tích (+) / (–) và cơ chế dịch chuyển electron khi cọ xát."),
    ("02", "Thí nghiệm vui tại nhà",
     "Dùng thước nhựa (hoặc bóng bay) cọ xát vào áo len rồi đưa gần dòng nước chảy thật mảnh hoặc các mẩu giấy vụn và ghi lại hiện tượng."),
    ("03", "Chuẩn bị bài mới",
     "Đọc trước Bài 21: Dòng điện, nguồn điện — tìm hiểu thế nào là dòng điện, vật dẫn điện và vật cách điện."),
]
for i, (num, title_hw, desc_hw) in enumerate(hws20):
    hy = 2.02 + i * 1.56
    add_rect(s18, 0.72, hy, 7.05, 1.36, fill=INDIGO_CARD, border=VIOLET, border_pt=1.2, rounded=True, radius=0.08)
    add_oval(s18, 0.94, hy + 0.34, 0.66, 0.66, fill=SPARK_BRIGHT)
    add_text(s18, 0.94, hy + 0.44, 0.66, 0.46, num, size=18, bold=True, color=INDIGO, align=PP_ALIGN.CENTER)
    add_text(s18, 1.78, hy + 0.16, 5.75, 0.36, title_hw, size=16, bold=True, color=NEG_BRIGHT)
    add_text(s18, 1.78, hy + 0.54, 5.75, 0.72, desc_hw, size=13.2, color=WHITE, line_spacing=1.24)

add_rect(s18, 8.15, 1.24, 4.46, 5.38, fill=WHITE, border=SPARK_BRIGHT, border_pt=2.2, rounded=True, radius=0.06)
add_picture_fit(s18, IMG_COVER, 8.35, 1.42, 4.06, 3.25)
add_rect(s18, 9.65, 4.82, 1.46, 0.05, fill=SPARK_BRIGHT)
add_text(s18, 8.35, 5.02, 4.06, 0.52, "CẢM ƠN CÁC EM!", size=22, bold=True, color=INDIGO, align=PP_ALIGN.CENTER)
add_text(s18, 8.35, 5.56, 4.06, 0.85,
         "Chúc các em học tốt môn KHTN\nvà khám phá thật nhiều điều thú vị về Điện học!",
         size=13, color=SLATE_MED, align=PP_ALIGN.CENTER, line_spacing=1.3)

prs.save(OUT_PPTX)
print("Successfully generated:", OUT_PPTX)
print("Total slides:", len(prs.slides))
