import os
import shutil
import math
from PIL import Image, ImageDraw, ImageFont

OUT_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN8\assets'
BRAIN_DIR = r'C:\Users\Admin\.gemini\antigravity\brain\3bc9b535-e149-4555-8fac-2643abf84129'
os.makedirs(OUT_DIR, exist_ok=True)

FONT_BOLD = r'C:\Windows\Fonts\arialbd.ttf'
FONT_REG = r'C:\Windows\Fonts\arial.ttf'
FONT_ITAL = r'C:\Windows\Fonts\ariali.ttf'
FONT_SEGOE_B = r'C:\Windows\Fonts\segoeuib.ttf'
FONT_SEGOE = r'C:\Windows\Fonts\segoeui.ttf'

def fnt(path, size):
    return ImageFont.truetype(path if os.path.exists(path) else FONT_REG, size)

# 1. Copy Nano Banana generated images into workspace assets with clean names
COPY_MAP = {
    'endocrine_system_cover_illustration_1798257794753.jpg': 'b38_cover.jpg',
    'human_height_comparison_biology_1798257765486.jpg': 'b38_hook_height.jpg',
    'endocrine_hormone_pathway_1798257755182.jpg': 'b38_hormone_mechanism.jpg',
    'endocrine_system_diagram_1798257761562.jpg': 'b38_endocrine_body.jpg',
    'pituitary_gland_target_organs_1798257762856.jpg': 'b38_pituitary.jpg',
    'thyroid_gland_biology_diagram_1798257776344.jpg': 'b38_thyroid.jpg',
    'pancreas_glucose_feedback_diagram_1798257817897.jpg': 'b38_pancreas.jpg',
    'diabetes_symptoms_illustration_1798257812327.jpg': 'b38_diabetes.jpg',
    'normal_thyroid_vs_goiter_1798257797061.jpg': 'b38_goiter.jpg',
    'ecoli_insulin_genetic_engineering_1798257807019.jpg': 'b38_ecoli_insulin.jpg',
    'human_reproduction_cover_ovum_dna_1798257829734.jpg': 'b40_cover.jpg',
    'male_reproductive_system_schematic_1798257831087.jpg': 'b40_male_repro.jpg',
    'fertilization_implantation_diagram_1798257843600.jpg': 'b40_fertilization.jpg',
}
for src_name, dst_name in COPY_MAP.items():
    src = os.path.join(BRAIN_DIR, src_name)
    dst = os.path.join(OUT_DIR, dst_name)
    if os.path.exists(src):
        shutil.copy2(src, dst)
        print('Copied:', dst_name)

def save_aa(img, filename, scale=2):
    w, h = img.size
    out = img.resize((w // scale, h // scale), Image.LANCZOS)
    out.save(os.path.join(OUT_DIR, filename))
    print('Generated:', filename)

def draw_centered_text(draw, xy, text, font, fill, spacing=8):
    bbox = draw.multiline_textbbox((0, 0), text, font=font, align='center', spacing=spacing)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    draw.multiline_text((xy[0] - tw / 2, xy[1] - th / 2), text, font=font, fill=fill, align='center', spacing=spacing)

def draw_arrow(draw, p1, p2, color, width=8, head=22):
    draw.line([p1, p2], fill=color, width=width)
    ang = math.atan2(p2[1] - p1[1], p2[0] - p1[0])
    p_a = (p2[0] - head * math.cos(ang - 0.5), p2[1] - head * math.sin(ang - 0.5))
    p_b = (p2[0] - head * math.cos(ang + 0.5), p2[1] - head * math.sin(ang + 0.5))
    draw.polygon([p2, p_a, p_b], fill=color)

# 2. Circular Header Icons (transparent PNGs, 400x400 -> 200x200)
def make_icon(filename, bg, border, fn):
    im = Image.new('RGBA', (400, 400), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((14, 14, 386, 386), fill=bg, outline=border, width=16)
    fn(d)
    save_aa(im, filename, scale=2)

# Question Badge (Yellow ? bubble matching Nguyen Sinh Vat)
def make_question_badge():
    im = Image.new('RGBA', (440, 440), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.polygon([(95, 325), (30, 405), (165, 365)], fill='#FFC000', outline='#6B3E00', width=14)
    d.ellipse((28, 20, 412, 396), fill='#FFD54F', outline='#6B3E00', width=16)
    d.ellipse((52, 44, 388, 372), fill='#FFC000')
    draw_centered_text(d, (220, 202), '?', fnt(FONT_BOLD, 250), '#5A2E00')
    save_aa(im, 'icon_question.png', scale=2)

make_question_badge()

def _ic_endo(d):
    pts = [(200, 105), (115, 225), (285, 225), (200, 300)]
    for i in range(len(pts)):
        for j in range(i+1, len(pts)):
            d.line([pts[i], pts[j]], fill='#FFFFFF', width=10)
    cols = ['#FFD54F', '#4FC3F7', '#81C784', '#FF8A65']
    for (x, y), c in zip(pts, cols):
        d.ellipse((x-36, y-36, x+36, y+36), fill=c, outline='#FFFFFF', width=6)

make_icon('icon_endocrine.png', '#1565C0', '#843C0C', _ic_endo)

def _ic_disease(d):
    d.rounded_rectangle((164, 86, 236, 314), radius=14, fill='#FFFFFF')
    d.rounded_rectangle((86, 164, 314, 236), radius=14, fill='#FFFFFF')

make_icon('icon_disease.png', '#C62828', '#843C0C', _ic_disease)

def _ic_bulb(d):
    d.ellipse((118, 84, 282, 248), fill='#FFF176', outline='#F57F17', width=8)
    d.rounded_rectangle((156, 238, 244, 288), radius=10, fill='#FFE082', outline='#F57F17', width=7)
    d.rounded_rectangle((166, 284, 234, 316), radius=8, fill='#90A4AE', outline='#455A64', width=6)
    for ang in [25, 60, 90, 120, 155]:
        r = math.radians(ang)
        d.line([(200+98*math.cos(r), 166-98*math.sin(r)), (200+132*math.cos(r), 166-132*math.sin(r))], fill='#E65100', width=9)

make_icon('icon_bulb.png', '#FFF8E1', '#E65100', _ic_bulb)

def _ic_shield(d):
    poly = [(200, 74), (308, 122), (292, 232), (200, 326), (108, 232), (92, 122)]
    d.polygon(poly, fill='#FFFFFF', outline='#1B5E20', width=8)
    d.line([(146, 200), (186, 244), (262, 156)], fill='#2E7D32', width=20, joint='curve')

make_icon('icon_shield.png', '#2E7D32', '#1B5E20', _ic_shield)

def _ic_quiz(d):
    pts = []
    for k in range(10):
        ang = math.radians(-90 + k * 36)
        r = 122 if k % 2 == 0 else 54
        pts.append((200 + r*math.cos(ang), 205 + r*math.sin(ang)))
    d.polygon(pts, fill='#FFD54F', outline='#FFFFFF', width=7)

make_icon('icon_quiz.png', '#0D47A1', '#F9A825', _ic_quiz)

def _ic_repro(d):
    d.ellipse((104, 104, 296, 296), fill='#FFCC80', outline='#FFFFFF', width=8)
    d.ellipse((156, 156, 244, 244), fill='#EF6C00', outline='#FFF3E0', width=6)
    d.ellipse((62, 82, 110, 114), fill='#FFFFFF')
    d.line([(68, 92), (38, 66)], fill='#FFFFFF', width=8)

make_icon('icon_repro.png', '#AD1457', '#843C0C', _ic_repro)

def _ic_cycle(d):
    d.arc((88, 88, 312, 312), start=200, end=345, fill='#FFFFFF', width=18)
    d.arc((88, 88, 312, 312), start=20, end=165, fill='#FFD54F', width=18)
    d.polygon([(308, 178), (275, 146), (325, 144)], fill='#FFFFFF')
    d.polygon([(92, 222), (125, 254), (75, 256)], fill='#FFD54F')

make_icon('icon_cycle.png', '#00695C', '#843C0C', _ic_cycle)


# 3. Bài 40 Diagram: Female Reproductive System (clean schematic, NO text labels)
def make_b40_female_repro():
    W, H = 1800, 1350
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)
    cx, cy = W // 2, 540

    # Soft medical backdrop frame
    d.rounded_rectangle((90, 70, W - 90, H - 70), radius=48, fill='#FDF8F6', outline='#EAD9D3', width=4)

    # Helper to draw smooth cubic Bezier as polyline
    def bezier(p0, p1, p2, p3, steps=60):
        pts = []
        for i in range(steps + 1):
            t = i / steps
            mt = 1 - t
            x = mt**3*p0[0] + 3*mt**2*t*p1[0] + 3*mt*t**2*p2[0] + t**3*p3[0]
            y = mt**3*p0[1] + 3*mt**2*t*p1[1] + 3*mt*t**2*p2[1] + t**3*p3[1]
            pts.append((x, y))
        return pts

    # Fallopian tubes (left & right symmetrical)
    for s in [-1, 1]:
        pts = bezier((cx + s*140, 390), (cx + s*330, 175), (cx + s*615, 210), (cx + s*640, 495))
        d.line(pts, fill='#C97A76', width=58, joint='curve')
        d.line(pts, fill='#F4B6B0', width=38, joint='curve')
        # Fimbriae fingers at tip
        tx, ty = cx + s*640, 495
        for dx, dy in [(-58, 62), (-22, 86), (18, 82), (55, 52)]:
            d.line([(tx, ty), (tx + s*dx, ty + dy)], fill='#C97A76', width=22)
            d.line([(tx, ty), (tx + s*dx, ty + dy)], fill='#F4B6B0', width=12)
        # Ovarian ligament
        d.line([(cx + s*185, 585), (cx + s*440, 620)], fill='#E6B0AA', width=14)
        # Ovary
        ox, oy = cx + s*510, 635
        d.ellipse((ox - 105, oy - 62, ox + 105, oy + 62), fill='#FDEBD0', outline='#D68910', width=8)
        for fx, fy, fr in [(30, -14, 18), (-34, 8, 15), (4, 22, 13), (54, 10, 22)]:
            d.ellipse((ox + s*fx - fr, oy + fy - fr, ox + s*fx + fr, oy + fy + fr),
                      fill='#F8C471', outline='#B9770E', width=3)

    # Uterus outer wall (smooth pear polygon)
    def pear_poly(scale_x, scale_y, y_off, bottom_y):
        top_l = bezier((cx - 210*scale_x, 380+y_off), (cx - 120*scale_x, 220+y_off),
                       (cx + 120*scale_x, 220+y_off), (cx + 210*scale_x, 380+y_off), 40)
        right = bezier((cx + 210*scale_x, 380+y_off), (cx + 250*scale_x, 560+y_off),
                       (cx + 125*scale_x, 750+y_off), (cx + 102*scale_x, 860), 40)
        bot = [(cx + 115*scale_x, bottom_y), (cx - 115*scale_x, bottom_y)]
        left = bezier((cx - 102*scale_x, 860), (cx - 125*scale_x, 750+y_off),
                      (cx - 250*scale_x, 560+y_off), (cx - 210*scale_x, 380+y_off), 40)
        return top_l + right + bot + left

    # Outer muscular wall
    d.polygon(pear_poly(1.05, 1.0, 0, 1210), fill='#E3928D', outline='#8E2B23', width=8)
    # Inner endometrium layer
    d.polygon(pear_poly(0.74, 0.9, 55, 1210), fill='#F1948A', outline='#B03A2E', width=5)
    # Uterine cavity + vaginal canal
    cav = (
        bezier((cx - 115, 440), (cx - 55, 345), (cx + 55, 345), (cx + 115, 440), 30)
        + bezier((cx + 115, 440), (cx + 110, 580), (cx + 35, 740), (cx + 22, 860), 30)
        + [(cx + 46, 1210), (cx - 46, 1210)]
        + bezier((cx - 22, 860), (cx - 35, 740), (cx - 110, 580), (cx - 115, 440), 30)
    )
    d.polygon(cav, fill='#FDEDEC', outline='#C0392B', width=4)

    # Cervix ring accents
    d.ellipse((cx - 98, 835, cx - 22, 888), fill='#E3928D', outline='#8E2B23', width=5)
    d.ellipse((cx + 22, 835, cx + 98, 888), fill='#E3928D', outline='#8E2B23', width=5)

    save_aa(im, 'b40_female_repro.png', scale=2)

make_b40_female_repro()


# 4. Bài 40 Infographic: 28-Day Menstrual Cycle
def make_b40_menstrual_cycle():
    W, H = 2000, 1380
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)
    cx, cy = W // 2, 600
    R_out, R_in = 375, 235

    def day_deg(day):
        # PIL pieslice/arc: 0 deg is 3 o'clock, increases clockwise!
        # Day 0 at 12 o'clock = -90 deg
        return -90.0 + (day / 28.0) * 360.0

    phases = [
        (0, 5, '#E57373'),
        (5, 13, '#64B5F6'),
        (13, 15.5, '#FFB300'),
        (15.5, 28, '#4DB6AC'),
    ]
    for d0, d1, col in phases:
        d.pieslice((cx - R_out, cy - R_out, cx + R_out, cy + R_out),
                   start=day_deg(d0), end=day_deg(d1), fill=col, outline='#FFFFFF', width=10)
    # Inner white circle
    d.ellipse((cx - R_in, cy - R_in, cx + R_in, cy + R_in), fill='#F8FAFC', outline='#CFD8DC', width=6)

    # Day markers around ring
    for day in [1, 5, 10, 14, 21, 28]:
        ang = math.radians(day_deg(day - 0.5))
        p1 = (cx + (R_out + 6)*math.cos(ang), cy + (R_out + 6)*math.sin(ang))
        p2 = (cx + (R_out + 28)*math.cos(ang), cy + (R_out + 28)*math.sin(ang))
        d.line([p1, p2], fill='#37474F', width=6)
        tx = cx + (R_out + 62)*math.cos(ang)
        ty = cy + (R_out + 62)*math.sin(ang)
        draw_centered_text(d, (tx, ty), f'N{day}', fnt(FONT_BOLD, 34), '#263238')

    # Center text
    draw_centered_text(d, (cx, cy - 68), 'CHU KÌ', fnt(FONT_BOLD, 54), '#002060')
    draw_centered_text(d, (cx, cy + 4), 'KINH NGUYỆT', fnt(FONT_BOLD, 54), '#C62828')
    draw_centered_text(d, (cx, cy + 84), '(Trung bình 28 – 32 ngày)', fnt(FONT_SEGOE, 36), '#455A64')

    # 4 Callout cards cleanly arranged on left/right/bottom
    cards = [
        (1475, 110, 490, 235, '#FFEBEE', '#C62828', 'Ngày 1 – 5: Hành kinh', 'Lớp niêm mạc tử cung bong\nra kèm theo máu kinh.'),
        (1475, 595, 490, 235, '#E3F2FD', '#1565C0', 'Ngày 6 – 13: Trứng chín', 'Nang trứng lớn dần; niêm mạc\ntử cung tái tạo và dày lên.'),
        (640, 1135, 720, 195, '#FFF8E1', '#E65100', 'Khoảng ngày 14: Rụng trứng', 'Trứng chín rụng vào ống dẫn trứng.\nThời điểm dễ thụ thai nhất trong chu kì.'),
        (25, 430, 480, 270, '#E0F2F1', '#00695C', 'Ngày 15 – 28: Hoàng thể', 'Niêm mạc dày xốp chuẩn bị\nđón phôi. Nếu không thụ tinh,\nniêm mạc sẽ bong tạo chu kì mới.'),
    ]
    for x, y, w, h, bg, bd, title, desc in cards:
        d.rounded_rectangle((x, y, x + w, y + h), radius=24, fill=bg, outline=bd, width=6)
        draw_centered_text(d, (x + w/2, y + 54), title, fnt(FONT_BOLD, 36), bd)
        draw_centered_text(d, (x + w/2, y + 54 + (h - 54)/2), desc, fnt(FONT_SEGOE, 31), '#263238', spacing=10)

    save_aa(im, 'b40_menstrual_cycle.png', scale=2)

make_b40_menstrual_cycle()


# 5. Bài 40 Infographic: Sinh đôi cùng trứng vs Sinh đôi khác trứng
def make_b40_twins():
    W, H = 2200, 1120
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Left Card
    d.rounded_rectangle((40, 40, 1070, 1080), radius=34, fill='#E3F2FD', outline='#1565C0', width=8)
    d.rounded_rectangle((70, 70, 1040, 195), radius=20, fill='#1565C0')
    draw_centered_text(d, (555, 132), 'SINH ĐÔI CÙNG TRỨNG', fnt(FONT_BOLD, 48), '#FFFFFF')

    # 1 egg + 1 sperm
    d.ellipse((230, 260, 390, 420), fill='#FFD54F', outline='#E65100', width=7)
    d.ellipse((280, 310, 340, 370), fill='#F57C00')
    draw_centered_text(d, (310, 462), '1 trứng', fnt(FONT_BOLD, 34), '#0D47A1')
    draw_centered_text(d, (490, 340), '+', fnt(FONT_BOLD, 64), '#1565C0')
    d.ellipse((575, 315, 650, 365), fill='#1976D2')
    d.line([(650, 340), (775, 340)], fill='#1976D2', width=9)
    draw_centered_text(d, (675, 462), '1 tinh trùng', fnt(FONT_BOLD, 34), '#0D47A1')

    draw_arrow(d, (555, 495), (555, 615), '#1565C0', width=10, head=28)
    draw_centered_text(d, (775, 555), '1 hợp tử tách\nthành 2 phôi', fnt(FONT_BOLD, 32), '#1565C0')

    for ex in [365, 745]:
        d.ellipse((ex-95, 630, ex+95, 820), fill='#BBDEFB', outline='#1565C0', width=7)
        d.ellipse((ex-46, 679, ex+46, 771), fill='#FFCC80', outline='#E65100', width=5)
    draw_centered_text(d, (555, 955), '• Luôn cùng giới tính, kiểu gene giống hệt nhau\n• Ngoại hình rất giống nhau', fnt(FONT_SEGOE_B, 34), '#1A237E', spacing=14)

    # Right Card
    d.rounded_rectangle((1130, 40, 2160, 1080), radius=34, fill='#FCE4EC', outline='#AD1457', width=8)
    d.rounded_rectangle((1160, 70, 2130, 195), radius=20, fill='#AD1457')
    draw_centered_text(d, (1645, 132), 'SINH ĐÔI KHÁC TRỨNG', fnt(FONT_BOLD, 48), '#FFFFFF')

    for gx, col_e in [(1415, '#FFD54F'), (1875, '#FFE082')]:
        d.ellipse((gx-120, 275, gx+10, 405), fill=col_e, outline='#C2185B', width=7)
        d.ellipse((gx+35, 320, gx+95, 360), fill='#AD1457')
        d.line([(gx+95, 340), (gx+165, 340)], fill='#AD1457', width=8)
        draw_arrow(d, (gx, 495), (gx, 615), '#AD1457', width=10, head=28)
    draw_centered_text(d, (1645, 455), '2 trứng + 2 tinh trùng → 2 hợp tử riêng biệt', fnt(FONT_BOLD, 33), '#880E4F')

    for ex, cfill in [(1415, '#F8BBD0'), (1875, '#C8E6C9')]:
        d.ellipse((ex-95, 630, ex+95, 820), fill=cfill, outline='#AD1457', width=7)
        d.ellipse((ex-46, 679, ex+46, 771), fill='#FFCC80', outline='#880E4F', width=5)
    draw_centered_text(d, (1645, 955), '• Có thể cùng hoặc khác giới tính\n• Giống nhau như anh chị em ruột bình thường', fnt(FONT_SEGOE_B, 34), '#880E4F', spacing=14)

    save_aa(im, 'b40_twins.png', scale=2)

make_b40_twins()


# 6. Bài 40 Infographic: 4 Contraception Methods
def make_b40_contraception():
    W, H = 2100, 1220
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    cards = [
        (40, 40, '#E3F2FD', '#1565C0', '1. BAO CAO SU',
         'Ngăn không cho tinh trùng\ngặp trứng.\n(Phòng cả bệnh STIs!)', 'condom'),
        (1080, 40, '#FFF3E0', '#E65100', '2. THUỐC TRÁNH THAI',
         'Ngăn trứng chín và rụng\nnhờ điều hòa hormone.\nDùng đúng chỉ dẫn y tế.', 'pill'),
        (40, 630, '#E8F5E9', '#2E7D32', '3. ĐẶT VÒNG TRÁNH THAI',
         'Ngăn hợp tử làm tổ ở\nniêm mạc tử cung.\nHiệu quả cao, lâu dài.', 'iud'),
        (1080, 630, '#F3E5F5', '#6A1B9A', '4. TÍNH NGÀY RỤNG TRỨNG',
         'Tránh giao hợp quanh\nngày rụng trứng.\nĐộ an toàn không cao.', 'calendar'),
    ]
    cw, ch = 980, 540
    for x, y, bg, col, title, desc, kind in cards:
        d.rounded_rectangle((x, y, x + cw, y + ch), radius=30, fill=bg, outline=col, width=7)
        ix, iy = x + 175, y + ch // 2
        d.ellipse((ix - 125, iy - 125, ix + 125, iy + 125), fill='#FFFFFF', outline=col, width=7)
        if kind == 'condom':
            d.rounded_rectangle((ix-65, iy-70, ix+65, iy+70), radius=14, fill='#64B5F6', outline='#0D47A1', width=6)
            d.ellipse((ix-38, iy-38, ix+38, iy+38), fill='#FFFFFF', outline='#0D47A1', width=6)
        elif kind == 'pill':
            d.ellipse((ix-76, iy-76, ix+76, iy+76), fill='#FFE0B2', outline='#E65100', width=6)
            for a in range(0, 360, 45):
                r = 46
                px, py = ix + r*math.cos(math.radians(a)), iy + r*math.sin(math.radians(a))
                d.ellipse((px-13, py-13, px+13, py+13), fill='#FFFFFF', outline='#E65100', width=3)
        elif kind == 'iud':
            d.line([(ix-62, iy-52), (ix+62, iy-52)], fill='#2E7D32', width=18)
            d.line([(ix, iy-52), (ix, iy+62)], fill='#2E7D32', width=18)
            d.ellipse((ix-16, iy+58, ix+16, iy+90), outline='#2E7D32', width=6)
        elif kind == 'calendar':
            d.rounded_rectangle((ix-68, iy-58, ix+68, iy+62), radius=12, fill='#FFFFFF', outline='#6A1B9A', width=6)
            d.rectangle((ix-68, iy-58, ix+68, iy-22), fill='#8E24AA')
            d.ellipse((ix-8, iy-2, ix+38, iy+44), fill='#FFCA28', outline='#E65100', width=5)

        d.text((x + 340, y + 95), title, font=fnt(FONT_BOLD, 42), fill=col)
        d.multiline_text((x + 340, y + 185), desc, font=fnt(FONT_SEGOE, 36), fill='#263238', spacing=16)

    save_aa(im, 'b40_contraception.png', scale=2)

make_b40_contraception()


# 7. Bài 40 Microscopy: 3 STI Pathogens (HIV, Lậu, Giang mai)
def make_b40_sti_pathogens():
    W, H = 2300, 940
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)
    cy = 390
    R = 285

    # Circle 1: HIV
    cx1 = 390
    d.ellipse((cx1-R, cy-R, cx1+R, cy+R), fill='#F3E5F5', outline='#6A1B9A', width=12)
    for vx, vy, vr in [(cx1-90, cy-70, 88), (cx1+105, cy+45, 76), (cx1-35, cy+118, 60)]:
        d.ellipse((vx-vr, vy-vr, vx+vr, vy+vr), fill='#8E24AA', outline='#4A148C', width=6)
        d.ellipse((vx-vr*0.5, vy-vr*0.5, vx+vr*0.5, vy+vr*0.5), fill='#CE93D8', outline='#6A1B9A', width=4)
        for a in range(0, 360, 30):
            rad = math.radians(a)
            d.line([(vx+vr*math.cos(rad), vy+vr*math.sin(rad)),
                    (vx+(vr+26)*math.cos(rad), vy+(vr+26)*math.sin(rad))], fill='#4A148C', width=5)
            sx, sy = vx+(vr+28)*math.cos(rad), vy+(vr+28)*math.sin(rad)
            d.ellipse((sx-9, sy-9, sx+9, sy+9), fill='#E91E63')
    draw_centered_text(d, (cx1, 765), 'VIRUS HIV', fnt(FONT_BOLD, 44), '#6A1B9A')
    draw_centered_text(d, (cx1, 838), 'Gây suy giảm miễn dịch (AIDS)', fnt(FONT_SEGOE, 33), '#37474F')

    # Circle 2: Song cầu khuẩn lậu
    cx2 = 1150
    d.ellipse((cx2-R, cy-R, cx2+R, cy+R), fill='#E0F2F1', outline='#00695C', width=12)
    for px, py in [(cx2-115, cy-95), (cx2+95, cy-85), (cx2-10, cy+5), (cx2-105, cy+115), (cx2+110, cy+105)]:
        d.ellipse((px-62, py-36, px-4, py+36), fill='#00897B', outline='#004D40', width=5)
        d.ellipse((px+4, py-36, px+62, py+36), fill='#00897B', outline='#004D40', width=5)
    draw_centered_text(d, (cx2, 765), 'SONG CẦU KHUẨN LẬU', fnt(FONT_BOLD, 44), '#00695C')
    draw_centered_text(d, (cx2, 838), 'Neisseria gonorrhoeae', fnt(FONT_ITAL, 35), '#37474F')

    # Circle 3: Xoắn khuẩn giang mai
    cx3 = 1910
    d.ellipse((cx3-R, cy-R, cx3+R, cy+R), fill='#FFF8E1', outline='#E65100', width=12)
    for sx, sy, ang, L in [(cx3-20, cy-115, -14, 340), (cx3+10, cy+10, 16, 370), (cx3-15, cy+130, -22, 320)]:
        pts = []
        rad = math.radians(ang)
        for k in range(120):
            t = -L/2 + L * k / 119.0
            w = 24 * math.sin(t * 0.115)
            rx = sx + t*math.cos(rad) - w*math.sin(rad)
            ry = sy + t*math.sin(rad) + w*math.cos(rad)
            pts.append((rx, ry))
        d.line(pts, fill='#E65100', width=14, joint='curve')
        d.line(pts, fill='#FFB300', width=6, joint='curve')
    draw_centered_text(d, (cx3, 765), 'XOẮN KHUẨN GIANG MAI', fnt(FONT_BOLD, 44), '#E65100')
    draw_centered_text(d, (cx3, 838), 'Treponema pallidum', fnt(FONT_ITAL, 35), '#37474F')

    save_aa(im, 'b40_sti_pathogens.png', scale=2)

make_b40_sti_pathogens()

print('ALL ASSETS READY IN:', OUT_DIR)
