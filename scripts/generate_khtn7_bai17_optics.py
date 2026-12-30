import os
import math
from PIL import Image, ImageDraw, ImageFont

OUT_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN7\assets'
os.makedirs(OUT_DIR, exist_ok=True)

FONT_BOLD = r'C:\Windows\Fonts\arialbd.ttf'
FONT_REG = r'C:\Windows\Fonts\arial.ttf'
FONT_ITAL = r'C:\Windows\Fonts\ariali.ttf'
FONT_SEGOE_B = r'C:\Windows\Fonts\segoeuib.ttf'
FONT_SEGOE = r'C:\Windows\Fonts\segoeui.ttf'

def fnt(path, size):
    return ImageFont.truetype(path if os.path.exists(path) else FONT_REG, size)

def save_aa(img, filename, scale=2):
    w, h = img.size
    out = img.resize((w // scale, h // scale), Image.LANCZOS)
    out.save(os.path.join(OUT_DIR, filename))
    print('Generated:', filename)

def draw_centered(d, xy, text, font, fill, spacing=8):
    bbox = d.multiline_textbbox((0, 0), text, font=font, align='center', spacing=spacing)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    d.multiline_text((xy[0] - tw / 2, xy[1] - th / 2), text, font=font, fill=fill, align='center', spacing=spacing)

def draw_dashed_line(d, p1, p2, color, width=4, dash=18, gap=12):
    dx, dy = p2[0] - p1[0], p2[1] - p1[1]
    dist = math.hypot(dx, dy)
    if dist < 1:
        return
    ux, uy = dx / dist, dy / dist
    pos = 0.0
    while pos < dist:
        end = min(pos + dash, dist)
        d.line([(p1[0] + ux*pos, p1[1] + uy*pos), (p1[0] + ux*end, p1[1] + uy*end)], fill=color, width=width)
        pos += dash + gap

def draw_arrow(d, p1, p2, color, width=6, head=22, mid_arrow=False):
    d.line([p1, p2], fill=color, width=width)
    ang = math.atan2(p2[1] - p1[1], p2[0] - p1[0])
    tip = ((p1[0] + p2[0]) / 2, (p1[1] + p2[1]) / 2) if mid_arrow else p2
    pa = (tip[0] - head * math.cos(ang - 0.45), tip[1] - head * math.sin(ang - 0.45))
    pb = (tip[0] - head * math.cos(ang + 0.45), tip[1] - head * math.sin(ang + 0.45))
    d.polygon([tip, pa, pb], fill=color)

def draw_double_arrow(d, p1, p2, color, width=5, head=18):
    d.line([p1, p2], fill=color, width=width)
    for a, b in [(p1, p2), (p2, p1)]:
        ang = math.atan2(b[1] - a[1], b[0] - a[0])
        pa = (b[0] - head * math.cos(ang - 0.45), b[1] - head * math.sin(ang - 0.45))
        pb = (b[0] - head * math.cos(ang + 0.45), b[1] - head * math.sin(ang + 0.45))
        d.polygon([b, pa, pb], fill=color)

def draw_mirror(d, p1, p2, hatch_side=1, color='#1565C0', hatch_color='#64B5F6', width=10, hatch_len=24, step=22):
    """Draw physics plane mirror segment from p1 to p2 with standard oblique hatching on back side."""
    d.line([p1, p2], fill=color, width=width)
    dx, dy = p2[0] - p1[0], p2[1] - p1[1]
    L = math.hypot(dx, dy)
    ux, uy = dx / L, dy / L
    # Normal vector pointing to hatch side
    nx, ny = -uy * hatch_side, ux * hatch_side
    # Oblique angle (45 deg along mirror + normal)
    hx = (nx * 0.78 + ux * 0.62) * hatch_len
    hy = (ny * 0.78 + uy * 0.62) * hatch_len
    pos = 8.0
    while pos <= L - 4:
        bx, by = p1[0] + ux*pos, p1[1] + uy*pos
        d.line([(bx, by), (bx + hx, by + hy)], fill=hatch_color, width=4)
        pos += step

def draw_eye(d, cx, cy, angle_deg=0, scale=1.0):
    """Draw clean stylized physics textbook eye icon centered at (cx, cy) looking along angle_deg."""
    rad = math.radians(angle_deg)
    def rot(x, y):
        return (cx + (x*math.cos(rad) - y*math.sin(rad))*scale,
                cy + (x*math.sin(rad) + y*math.cos(rad))*scale)
    # Upper & lower eyelids
    p_back = rot(-36, 0)
    p_top = rot(26, -24)
    p_bot = rot(26, 24)
    d.line([p_back, p_top], fill='#1A237E', width=int(5*scale))
    d.line([p_back, p_bot], fill='#1A237E', width=int(5*scale))
    # Curved cornea arc (approximated)
    pts = [rot(18 + 8*math.cos(a), 20*math.sin(a)) for a in [math.radians(t) for t in range(-65, 66, 10)]]
    d.line(pts, fill='#1A237E', width=int(4*scale))
    # Pupil dot
    px, py = rot(20, 0)
    r = int(7*scale)
    d.ellipse((px-r, py-r, px+r, py+r), fill='#1565C0')

def draw_right_angle(d, hx, hy, sx, sy, size=22, color='#546E7A'):
    """Draw small perpendicular square marker at (hx, hy) facing (sx, sy) along horizontal/vertical."""
    dx = 1 if sx > hx else -1
    dy = 1 if sy > hy else -1
    d.line([(hx + dx*size, hy), (hx + dx*size, hy + dy*size), (hx, hy + dy*size)], fill=color, width=3)

# ==============================================================================
# 1. CIRCULAR THEMATIC HEADER ICONS
# ==============================================================================
def make_icon(filename, bg, border, fn):
    im = Image.new('RGBA', (400, 400), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((14, 14, 386, 386), fill=bg, outline=border, width=16)
    fn(d)
    save_aa(im, filename, scale=2)

# Mirror / Optics icon
def _ic_mirror(d):
    d.line([(200, 82), (200, 318)], fill='#FFFFFF', width=14)
    for y in range(96, 310, 26):
        d.line([(200, y), (226, y+18)], fill='#90CAF9', width=7)
    draw_arrow(d, (86, 128), (194, 200), '#FFD54F', width=10, head=24)
    draw_arrow(d, (194, 200), (86, 272), '#FF8A65', width=10, head=24)
make_icon('icon_mirror.png', '#1565C0', '#843C0C', _ic_mirror)

# Lab / Experiment icon (flask/candle)
def _ic_lab(d):
    d.rounded_rectangle((176, 195, 224, 308), radius=8, fill='#EF9A9A', outline='#FFFFFF', width=6)
    d.polygon([(200, 88), (232, 152), (200, 190), (168, 152)], fill='#FFD54F', outline='#FF6F00', width=6)
    d.ellipse((188, 134, 212, 174), fill='#FFF9C4')
make_icon('icon_lab.png', '#AD1457', '#843C0C', _ic_lab)

# Ruler / Geometry icon
def _ic_ruler(d):
    d.polygon([(102, 294), (102, 102), (294, 294)], fill='#FFF9C4', outline='#FFFFFF', width=8)
    d.polygon([(142, 254), (142, 176), (220, 254)], fill='#00695C', outline='#FFFFFF', width=5)
make_icon('icon_ruler.png', '#00695C', '#843C0C', _ic_ruler)

# Periscope / STEM icon
def _ic_periscope(d):
    d.line([(125, 120), (245, 120), (245, 280), (155, 280)], fill='#FFD54F', width=14, joint='curve')
    d.line([(218, 92), (272, 146)], fill='#FFFFFF', width=12)
    d.line([(218, 254), (272, 308)], fill='#FFFFFF', width=12)
make_icon('icon_periscope.png', '#2E7D32', '#843C0C', _ic_periscope)

# Bulb icon
def _ic_bulb(d):
    d.ellipse((118, 84, 282, 248), fill='#FFF176', outline='#F57F17', width=8)
    d.rounded_rectangle((156, 238, 244, 288), radius=10, fill='#FFE082', outline='#F57F17', width=7)
    d.rounded_rectangle((166, 284, 234, 316), radius=8, fill='#90A4AE', outline='#455A64', width=6)
make_icon('icon_bulb.png', '#FFF8E1', '#E65100', _ic_bulb)

# Quiz icon
def _ic_quiz(d):
    pts = []
    for k in range(10):
        ang = math.radians(-90 + k*36)
        r = 122 if k % 2 == 0 else 54
        pts.append((200 + r*math.cos(ang), 205 + r*math.sin(ang)))
    d.polygon(pts, fill='#FFD54F', outline='#FFFFFF', width=7)
make_icon('icon_quiz.png', '#0D47A1', '#F9A825', _ic_quiz)

# Question Badge
im_q = Image.new('RGBA', (440, 440), (0, 0, 0, 0))
dq = ImageDraw.Draw(im_q)
dq.polygon([(95, 325), (30, 405), (165, 365)], fill='#FFC000', outline='#6B3E00', width=14)
dq.ellipse((28, 20, 412, 396), fill='#FFD54F', outline='#6B3E00', width=16)
dq.ellipse((52, 44, 388, 372), fill='#FFC000')
draw_centered(dq, (220, 202), '?', fnt(FONT_BOLD, 250), '#5A2E00')
save_aa(im_q, 'icon_question.png', scale=2)


# ==============================================================================
# 2. SPECULAR vs DIFFUSE REFLECTION (Slide 6)
# ==============================================================================
def make_specular_vs_diffuse():
    W, H = 2200, 1020
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Left Card: Specular
    d.rounded_rectangle((40, 40, 1070, 980), radius=30, fill='#F4F9FF', outline='#1565C0', width=6)
    d.rounded_rectangle((70, 70, 1040, 175), radius=18, fill='#1565C0')
    draw_centered(d, (555, 122), 'PHẢN XẠ GƯƠNG (Mặt phẳng, nhẵn bóng)', fnt(FONT_BOLD, 36), '#FFFFFF')
    # Smooth mirror horizontal
    draw_mirror(d, (140, 720), (970, 720), hatch_side=-1, width=10)
    # 4 parallel incident rays & parallel reflected rays
    for x_hit in [360, 490, 620, 750]:
        draw_arrow(d, (x_hit - 220, 320), (x_hit, 714), '#E65100', width=6, head=20, mid_arrow=True)
        draw_arrow(d, (x_hit, 714), (x_hit + 220, 320), '#1565C0', width=6, head=20, mid_arrow=True)
    draw_centered(d, (555, 865), 'Chùm tia tới song song → Chùm phản xạ song song\n→ TẠO ẢNH RÕ NÉT CỦA VẬT', fnt(FONT_SEGOE_B, 31), '#0D47A1', spacing=10)

    # Right Card: Diffuse
    d.rounded_rectangle((1130, 40, 2160, 980), radius=30, fill='#FFF8F5', outline='#D84315', width=6)
    d.rounded_rectangle((1160, 70, 2130, 175), radius=18, fill='#D84315')
    draw_centered(d, (1645, 122), 'PHẢN XẠ KHUẾCH TÁN (Mặt gồ ghề)', fnt(FONT_BOLD, 36), '#FFFFFF')
    # Rough surface polyline
    rough_pts = [(1230, 720), (1320, 695), (1410, 735), (1510, 690), (1600, 730),
                 (1710, 685), (1810, 735), (1920, 695), (2040, 725)]
    d.line(rough_pts, fill='#6D4C41', width=10, joint='curve')
    d.polygon(rough_pts + [(2040, 765), (1230, 765)], fill='#D7CCC8')
    hits = [(1400, 725, 1260, 360), (1520, 695, 1550, 320), (1660, 710, 1910, 380), (1800, 725, 2040, 470)]
    for hx, hy, rx, ry in hits:
        draw_arrow(d, (hx - 170, 320), (hx, hy - 6), '#E65100', width=6, head=20, mid_arrow=True)
        draw_arrow(d, (hx, hy - 6), (rx, ry), '#C62828', width=6, head=20, mid_arrow=True)
    draw_centered(d, (1645, 865), 'Chùm tia phản xạ đi theo mọi hướng khác nhau\n→ KHÔNG TẠO ẢNH RÕ NÉT', fnt(FONT_SEGOE_B, 31), '#BF360C', spacing=10)

    save_aa(im, 'b17_specular_vs_diffuse.png', scale=2)
make_specular_vs_diffuse()


# ==============================================================================
# 3. SCREEN TEST EXPERIMENT (Slide 9 - Kiểm tra ảnh ảo)
# ==============================================================================
def make_screen_test():
    W, H = 1900, 1080
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Table surface
    d.polygon([(80, 820), (1820, 820), (1880, 960), (20, 960)], fill='#ECEFF1', outline='#B0BEC5', width=4)

    # Plane mirror in center
    mx = 950
    draw_mirror(d, (mx, 180), (mx, 820), hatch_side=-1, width=12, hatch_len=28, step=26)
    draw_centered(d, (mx, 125), 'GƯƠNG PHẲNG', fnt(FONT_BOLD, 36), '#0D47A1')

    # Lit candle on left
    cx = 430
    d.rounded_rectangle((cx-36, 540, cx+36, 820), radius=10, fill='#EF5350', outline='#B71C1C', width=5)
    d.line([(cx, 540), (cx, 510)], fill='#333333', width=6)
    d.polygon([(cx, 395), (cx+38, 478), (cx, 515), (cx-38, 478)], fill='#FFA000', outline='#E65100', width=4)
    d.ellipse((cx-15, 445, cx+15, 502), fill='#FFF59D')
    draw_centered(d, (cx, 885), 'Vật sáng (Cây nến 1)', fnt(FONT_BOLD, 34), '#B71C1C')

    # Reflected rays bouncing back to left
    draw_arrow(d, (cx+22, 455), (mx-6, 360), '#FF6F00', width=6, head=22, mid_arrow=True)
    draw_arrow(d, (mx-6, 360), (240, 220), '#1565C0', width=6, head=22, mid_arrow=True)
    draw_arrow(d, (cx+22, 455), (mx-6, 570), '#FF6F00', width=6, head=22, mid_arrow=True)
    draw_arrow(d, (mx-6, 570), (240, 710), '#1565C0', width=6, head=22, mid_arrow=True)

    # Dashed extensions to virtual position
    sx_v = 1470
    draw_dashed_line(d, (mx+6, 360), (sx_v, 455), '#78909C', width=5)
    draw_dashed_line(d, (mx+6, 570), (sx_v, 455), '#78909C', width=5)

    # Opaque white screen at sx_v
    d.rounded_rectangle((sx_v - 20, 240, sx_v + 48, 820), radius=8, fill='#FFFDE7', outline='#5D4037', width=6)
    d.line([(sx_v - 60, 820), (sx_v + 90, 820)], fill='#5D4037', width=12)
    draw_centered(d, (sx_v + 14, 185), 'MÀN CHẮN\n(Phía sau gương)', fnt(FONT_BOLD, 32), '#4E342E')

    # Big red X showing NO light reaches screen
    d.ellipse((1160, 405, 1290, 535), fill='#FFEBEE', outline='#C62828', width=6)
    d.line([(1192, 437), (1258, 503)], fill='#C62828', width=12)
    d.line([(1258, 437), (1192, 503)], fill='#C62828', width=12)
    draw_centered(d, (1470, 890), 'KHÔNG thu được ảnh trên màn chắn!', fnt(FONT_BOLD, 34), '#C62828')

    save_aa(im, 'b17_screen_test.png', scale=2)
make_screen_test()


# ==============================================================================
# 4. TOP-VIEW CANDLE MEASUREMENT DIAGRAM (Slide 11)
# ==============================================================================
def make_topview_candle():
    W, H = 1900, 960
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # White paper rectangle
    d.rounded_rectangle((110, 90, 1790, 870), radius=24, fill='#FAFAFA', outline='#90A4AE', width=5)
    # Horizontal ruler bar across middle
    d.rectangle((220, 430, 1680, 530), fill='#FFF9C4', outline='#F57F17', width=4)
    mx = 950
    for x in range(250, 1660, 40):
        tick_h = 36 if (x - mx) % 200 == 0 else 20
        d.line([(x, 430), (x, 430 + tick_h)], fill='#5D4037', width=3)
    draw_centered(d, (mx, 505), '0', fnt(FONT_BOLD, 28), '#BF360C')
    draw_centered(d, (mx - 400, 505), '10 cm', fnt(FONT_BOLD, 26), '#5D4037')
    draw_centered(d, (mx + 400, 505), '10 cm', fnt(FONT_BOLD, 26), '#5D4037')

    # Thin vertical glass plate
    d.rectangle((mx - 10, 140, mx + 10, 820), fill='#B3E5FC', outline='#0277BD', width=4)
    draw_centered(d, (mx, 115), 'Tấm kính mỏng phẳng', fnt(FONT_BOLD, 34), '#0277BD')

    # Candle 1 at left (mx - 400)
    c1x, cy = mx - 400, 480
    d.ellipse((c1x-52, cy-52, c1x+52, cy+52), fill='#EF5350', outline='#B71C1C', width=6)
    d.ellipse((c1x-22, cy-22, c1x+22, cy+22), fill='#FFD54F', outline='#E65100', width=4)
    draw_centered(d, (c1x, 600), 'Cây nến 1\n(Vật thật)', fnt(FONT_BOLD, 34), '#B71C1C')

    # Candle 2 / Image at right (mx + 400)
    c2x = mx + 400
    d.ellipse((c2x-52, cy-52, c2x+52, cy+52), fill='#FFCDD2', outline='#C62828', width=6)
    d.ellipse((c2x-22, cy-22, c2x+22, cy+22), fill='#FFF59D', outline='#F57F17', width=4)
    draw_centered(d, (c2x, 600), 'Cây nến 2 trùng khít\nảnh ảo cây nến 1', fnt(FONT_BOLD, 34), '#1565C0')

    # Dimension arrows d1 and d2
    draw_double_arrow(d, (c1x, 320), (mx - 14, 320), '#C62828', width=6, head=22)
    draw_centered(d, ((c1x + mx)/2, 270), 'd1 (Vật → Kính)', fnt(FONT_BOLD, 34), '#C62828')
    draw_double_arrow(d, (mx + 14, 320), (c2x, 320), '#1565C0', width=6, head=22)
    draw_centered(d, ((c2x + mx)/2, 270), 'd2 (Ảnh → Kính)', fnt(FONT_BOLD, 34), '#1565C0')

    # Bottom equation badge
    d.rounded_rectangle((460, 725, 1440, 825), radius=20, fill='#E8F5E9', outline='#2E7D32', width=5)
    draw_centered(d, (950, 775), 'Kết quả đo:  d1 = d2   và   Độ lớn ảnh = Độ lớn vật', fnt(FONT_BOLD, 36), '#1B5E20')

    save_aa(im, 'b17_topview_candle.png', scale=2)
make_topview_candle()


# ==============================================================================
# 5. AMBULANCE MIRROR REVERSAL DIAGRAM (Slide 13)
# ==============================================================================
def make_ambulance_mirror():
    W, H = 2200, 960
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Render normal "AMBULANCE" onto transparent strip, then mirror horizontally!
    strip = Image.new('RGBA', (820, 180), (0, 0, 0, 0))
    ds = ImageDraw.Draw(strip)
    draw_centered(ds, (410, 90), 'AMBULANCE', fnt(FONT_BOLD, 108), '#1565C0')
    strip_flipped = strip.transpose(Image.FLIP_LEFT_RIGHT)

    # Left card: Front of ambulance
    d.rounded_rectangle((50, 110, 960, 780), radius=28, fill='#FFEBEE', outline='#C62828', width=6)
    draw_centered(d, (505, 185), 'CHỮ IN TRÊN ĐẦU XE CỨU THƯƠNG', fnt(FONT_BOLD, 36), '#B71C1C')
    d.rounded_rectangle((95, 310, 915, 510), radius=18, fill='#FFFFFF', outline='#EF9A9A', width=4)
    im.paste(strip_flipped, (95, 320), strip_flipped)
    draw_centered(d, (505, 650), 'Viết ngược chiều từ phải sang trái\n(đối xứng từng chữ cái)', fnt(FONT_SEGOE_B, 34), '#4E342E', spacing=10)

    # Center Mirror
    mx = 1100
    draw_mirror(d, (mx, 90), (mx, 840), hatch_side=-1, width=12, hatch_len=26, step=24)
    draw_centered(d, (mx, 52), 'GƯƠNG CHIẾU HẬU', fnt(FONT_BOLD, 36), '#0D47A1')

    # Right card: Image seen by driver ahead
    d.rounded_rectangle((1240, 110, 2150, 780), radius=28, fill='#E8F5E9', outline='#2E7D32', width=6)
    draw_centered(d, (1695, 185), 'ẢNH TÀI XẾ XE TRƯỚC NHÌN THẤY', fnt(FONT_BOLD, 36), '#1B5E20')
    d.rounded_rectangle((1285, 310, 2105, 510), radius=18, fill='#FFFFFF', outline='#A5D6A7', width=4)
    im.paste(strip, (1285, 320), strip)
    draw_centered(d, (1695, 650), 'Đọc XUÔI CHIỀU ngay lập tức!\n→ Kịp thời nhường đường cho xe cấp cứu', fnt(FONT_SEGOE_B, 34), '#1B5E20', spacing=10)

    # Symmetry dashed lines
    draw_dashed_line(d, (880, 410), (1320, 410), '#F57F17', width=6, dash=18, gap=10)
    draw_centered(d, (1100, 895), 'Tính chất đối xứng của ảnh qua gương phẳng đảo ngược lại thành chữ đúng!', fnt(FONT_BOLD, 36), '#0D47A1')

    save_aa(im, 'b17_ambulance_mirror.png', scale=2)
make_ambulance_mirror()


# ==============================================================================
# 6. BAN A DISTANCE PROBLEM (Slide 14 - SGK tr.83 Câu 1)
# ==============================================================================
def make_ban_a_distance():
    W, H = 2100, 1080
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    mx = 1050
    # Top Panel: Initial state (4 m + 4 m = 8 m)
    d.rounded_rectangle((40, 35, 2060, 510), radius=24, fill='#F4F9FF', outline='#1565C0', width=5)
    d.text((80, 58), 'TRẠNG THÁI BAN ĐẦU:', font=fnt(FONT_BOLD, 34), fill='#0D47A1')
    draw_mirror(d, (mx, 95), (mx, 465), hatch_side=-1, width=10)
    # Person A at 4m -> 640px left (1m = 160px)
    ax1, ay = mx - 640, 290
    ap1 = mx + 640
    # Stick figure helper
    def draw_person(px, py, col, label, dashed=False):
        d.ellipse((px-28, py-105, px+28, py-49), fill=col if not dashed else '#BBDEFB', outline=col, width=5)
        d.line([(px, py-49), (px, py+35)], fill=col, width=8)
        d.line([(px-35, py-18), (px+35, py-18)], fill=col, width=7)
        d.line([(px, py+35), (px-28, py+95)], fill=col, width=7)
        d.line([(px, py+35), (px+28, py+95)], fill=col, width=7)
        draw_centered(d, (px, py+132), label, fnt(FONT_BOLD, 30), col)
    draw_person(ax1, ay, '#C62828', 'Bạn A')
    draw_person(ap1, ay, '#1565C0', "Ảnh A'", dashed=True)
    draw_double_arrow(d, (ax1+28, 250), (mx-12, 250), '#C62828', width=5)
    draw_centered(d, ((ax1+mx)/2, 205), 'd1 = 4 m', fnt(FONT_BOLD, 32), '#C62828')
    draw_double_arrow(d, (mx+12, 250), (ap1-28, 250), '#1565C0', width=5)
    draw_centered(d, ((mx+ap1)/2, 205), "d1' = 4 m", fnt(FONT_BOLD, 32), '#1565C0')
    draw_double_arrow(d, (ax1, 455), (ap1, 455), '#455A64', width=5)
    draw_centered(d, (mx, 415), 'Khoảng cách ban đầu: 4 + 4 = 8 m', fnt(FONT_BOLD, 31), '#263238')

    # Bottom Panel: Target state (1 m + 1 m = 2 m -> move 3 m closer!)
    d.rounded_rectangle((40, 550, 2060, 1045), radius=24, fill='#F1F8E9', outline='#2E7D32', width=5)
    d.text((80, 575), 'TRẠNG THÁI LÚC SAU (cách ảnh 2 m):', font=fnt(FONT_BOLD, 34), fill='#1B5E20')
    draw_mirror(d, (mx, 620), (mx, 995), hatch_side=-1, width=10)
    ax2, ay2 = mx - 160, 810
    ap2 = mx + 160
    # Ghost old position
    draw_person(ax1, ay2, '#B0BEC5', 'Vị trí cũ')
    draw_person(ax2, ay2, '#2E7D32', 'Bạn A (mới)')
    draw_person(ap2, ay2, '#1565C0', "Ảnh A' (mới)", dashed=True)
    # Green movement arrow (3 m!)
    draw_arrow(d, (ax1 + 45, 765), (ax2 - 45, 765), '#2E7D32', width=12, head=30)
    draw_centered(d, ((ax1+ax2)/2, 710), 'TIẾN LẠI GẦN GƯƠNG 3 m', fnt(FONT_BOLD, 34), '#1B5E20')
    draw_double_arrow(d, (ax2+24, 780), (mx-12, 780), '#2E7D32', width=5)
    draw_centered(d, ((ax2+mx)/2, 695), '1 m', fnt(FONT_BOLD, 30), '#2E7D32')
    draw_double_arrow(d, (mx+12, 780), (ap2-24, 780), '#1565C0', width=5)
    draw_centered(d, ((mx+ap2)/2, 695), '1 m', fnt(FONT_BOLD, 30), '#1565C0')
    draw_double_arrow(d, (ax2, 985), (ap2, 985), '#1B5E20', width=6)
    draw_centered(d, (mx, 1015), '2 m', fnt(FONT_BOLD, 32), '#1B5E20')

    save_aa(im, 'b17_ban_a_distance.png', scale=2)
make_ban_a_distance()


# ==============================================================================
# 7. CHỮ "TÌM" MIRROR SYMMETRY (Slide 15 - SGK tr.83 Câu 2)
# ==============================================================================
def make_tim_mirror():
    W, H = 2200, 1020
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Render crisp "TÌM"
    word = Image.new('RGBA', (420, 200), (0, 0, 0, 0))
    dw = ImageDraw.Draw(word)
    draw_centered(dw, (210, 100), 'TÌM', fnt(FONT_BOLD, 145), '#C62828')
    word_lr = word.transpose(Image.FLIP_LEFT_RIGHT)
    word_tb = word.transpose(Image.FLIP_TOP_BOTTOM)

    # Recolor mirrored copies to blue for visual clarity
    def recolor(src_rgba, rgb):
        out = Image.new('RGBA', src_rgba.size, (0, 0, 0, 0))
        px = src_rgba.load(); op = out.load()
        for y in range(src_rgba.height):
            for x in range(src_rgba.width):
                a = px[x, y][3]
                if a > 0:
                    op[x, y] = (rgb[0], rgb[1], rgb[2], a)
        return out
    word_lr_b = recolor(word_lr, (21, 101, 192))
    word_tb_b = recolor(word_tb, (21, 101, 192))

    # Left Card: Facing mirror (Left-Right reversal)
    d.rounded_rectangle((40, 40, 1070, 980), radius=28, fill='#F4F9FF', outline='#1565C0', width=6)
    d.rounded_rectangle((70, 70, 1040, 165), radius=16, fill='#1565C0')
    draw_centered(d, (555, 118), 'CÁCH 1: ĐẶT TẤM BÌA HƯỚNG MẶT CHỮ VÀO GƯƠNG', fnt(FONT_BOLD, 31), '#FFFFFF')
    draw_mirror(d, (555, 220), (555, 720), hatch_side=-1, width=10)
    im.paste(word, (85, 370), word)
    im.paste(word_lr_b, (605, 370), word_lr_b)
    draw_centered(d, (295, 625), 'Vật (Tấm bìa)', fnt(FONT_BOLD, 32), '#C62828')
    draw_centered(d, (815, 625), 'Ảnh trong gương', fnt(FONT_BOLD, 32), '#1565C0')
    draw_centered(d, (555, 840), '• Chữ T và M tự đối xứng trục dọc; dấu huyền đảo thành dấu sắc\n→ Ảnh của chữ "TÌM" trong gương đọc thành chữ "MÍT"!', fnt(FONT_SEGOE_B, 30), '#1A237E', spacing=10)

    # Right Card: Placed flat/horizontal perpendicular to mirror (Top-Bottom reflection)
    d.rounded_rectangle((1130, 40, 2160, 980), radius=28, fill='#FFF8E1', outline='#E65100', width=6)
    d.rounded_rectangle((1160, 70, 2130, 165), radius=16, fill='#E65100')
    draw_centered(d, (1645, 118), 'CÁCH 2: ĐẶT CHỮ NẰM NGANG TRÊN BÀN TRƯỚC GƯƠNG', fnt(FONT_BOLD, 31), '#FFFFFF')
    draw_mirror(d, (1240, 470), (2050, 470), hatch_side=1, width=10)
    im.paste(word, (1435, 520), word)
    im.paste(word_tb_b, (1435, 220), word_tb_b)
    draw_centered(d, (1645, 745), 'Vật nằm ngang trước gương', fnt(FONT_BOLD, 30), '#C62828')
    draw_centered(d, (1645, 200), 'Ảnh đối xứng qua mặt gương (chữ lộn ngược đầu–chân)', fnt(FONT_BOLD, 29), '#1565C0')
    draw_centered(d, (1645, 865), '→ Tùy tư thế đặt tấm bìa, mọi điểm của chữ luôn\nđối xứng với vật qua mặt phẳng gương!', fnt(FONT_SEGOE_B, 30), '#BF360C', spacing=10)

    save_aa(im, 'b17_tim_mirror.png', scale=2)
make_tim_mirror()


# ==============================================================================
# 8. LAW OF REFLECTION REVIEW (Slide 17)
# ==============================================================================
def make_reflection_law():
    W, H = 1600, 1020
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Horizontal mirror
    my = 760
    draw_mirror(d, (160, my), (1440, my), hatch_side=-1, width=12, hatch_len=28, step=26)
    ix, iy = 800, my
    # Normal IN
    draw_dashed_line(d, (ix, iy), (ix, 160), '#546E7A', width=6, dash=20, gap=14)
    draw_right_angle(d, ix, iy, ix + 100, iy - 100, size=30)
    draw_centered(d, (ix, 120), 'N (Pháp tuyến)', fnt(FONT_BOLD, 36), '#37474F')
    draw_centered(d, (ix, my + 60), 'I (Điểm tới)', fnt(FONT_BOLD, 36), '#0D47A1')

    # Incident ray SI (42 deg from normal) & Reflected ray IR (exact 42 deg!)
    ang = math.radians(42)
    L = 560
    sx, sy = ix - L*math.sin(ang), iy - L*math.cos(ang)
    rx, ry = ix + L*math.sin(ang), iy - L*math.cos(ang)
    draw_arrow(d, (sx, sy), (ix, iy), '#D84315', width=9, head=28, mid_arrow=True)
    draw_arrow(d, (ix, iy), (rx, ry), '#1565C0', width=9, head=28, mid_arrow=True)

    # Angle arcs i and i'
    r_arc = 155
    d.arc((ix - r_arc, iy - r_arc, ix + r_arc, iy + r_arc), start=270-42, end=270, fill='#D84315', width=6)
    d.arc((ix - r_arc - 14, iy - r_arc - 14, ix + r_arc + 14, iy + r_arc + 14), start=270, end=270+42, fill='#1565C0', width=6)

    draw_centered(d, (sx - 35, sy - 20), 'S', fnt(FONT_BOLD, 44), '#D84315')
    draw_centered(d, (rx + 35, ry - 20), 'R', fnt(FONT_BOLD, 44), '#1565C0')
    draw_centered(d, (ix - 66, iy - 195), 'i', fnt(FONT_BOLD, 42), '#D84315')
    draw_centered(d, (ix + 72, iy - 195), "i'", fnt(FONT_BOLD, 42), '#1565C0')
    draw_centered(d, (sx + 40, sy + 185), 'Tia tới SI', fnt(FONT_BOLD, 34), '#D84315')
    draw_centered(d, (rx - 40, ry + 185), 'Tia phản xạ IR', fnt(FONT_BOLD, 34), '#1565C0')

    d.rounded_rectangle((460, 865, 1140, 955), radius=18, fill='#E3F2FD', outline='#1565C0', width=5)
    draw_centered(d, (800, 910), "Định luật phản xạ:  i' = i", fnt(FONT_BOLD, 40), '#0D47A1')

    save_aa(im, 'b17_reflection_law.png', scale=2)
make_reflection_law()


# ==============================================================================
# 9. STEP 1, 2, 3 CONSTRUCTION OF POINT IMAGE S' (Hình 17.3 - Slides 18, 19, 20)
# ==============================================================================
def make_point_steps(step_num, filename):
    W, H = 1900, 1120
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Vertical mirror at mx = 1120
    mx = 1120
    draw_mirror(d, (mx, 140), (mx, 980), hatch_side=-1, width=12, hatch_len=28, step=26)

    # Exact symmetric object S & virtual image S'
    sx, sy = 560, 720
    spx, spy = 2*mx - sx, sy  # 1680, 720

    # Two incidence points on mirror
    i1x, i1y = mx, 590
    i2x, i2y = mx, 420

    # Draw point S
    d.ellipse((sx-14, sy-14, sx+14, sy+14), fill='#D84315', outline='#FFFFFF', width=3)
    draw_centered(d, (sx - 44, sy + 10), 'S', fnt(FONT_BOLD, 46), '#D84315')

    # Step 1+: Incident rays SI1 and SI2
    draw_arrow(d, (sx, sy), (i1x, i1y), '#D84315', width=7, head=24, mid_arrow=True)
    draw_arrow(d, (sx, sy), (i2x, i2y), '#D84315', width=7, head=24, mid_arrow=True)
    d.ellipse((i1x-9, i1y-9, i1x+9, i1y+9), fill='#0D47A1')
    d.ellipse((i2x-9, i2y-9, i2x+9, i2y+9), fill='#0D47A1')
    draw_centered(d, (i1x - 42, i1y + 38), 'I1', fnt(FONT_BOLD, 36), '#0D47A1')
    draw_centered(d, (i2x - 42, i2y - 38), 'I2', fnt(FONT_BOLD, 36), '#0D47A1')

    if step_num >= 2:
        # Horizontal dashed normals at I1 and I2
        draw_dashed_line(d, (i1x, i1y), (i1x - 270, i1y), '#78909C', width=4, dash=14, gap=10)
        draw_dashed_line(d, (i2x, i2y), (i2x - 270, i2y), '#78909C', width=4, dash=14, gap=10)

        # Exact reflected rays: direction from S' through I1 and I2!
        def extend_ray(ax, ay, bx, by, length=740):
            dx, dy = bx - ax, by - ay
            L = math.hypot(dx, dy)
            return (bx + dx/L * length, by + dy/L * length)

        r1x, r1y = extend_ray(spx, spy, i1x, i1y, 760)
        r2x, r2y = extend_ray(spx, spy, i2x, i2y, 760)
        draw_arrow(d, (i1x, i1y), (r1x, r1y), '#1565C0', width=7, head=24, mid_arrow=True)
        draw_arrow(d, (i2x, i2y), (r2x, r2y), '#1565C0', width=7, head=24, mid_arrow=True)
        draw_centered(d, (r1x - 36, r1y - 10), 'R1', fnt(FONT_BOLD, 40), '#1565C0')
        draw_centered(d, (r2x - 36, r2y - 18), 'R2', fnt(FONT_BOLD, 40), '#1565C0')

        # Equal angle arcs at I2
        ang2 = math.degrees(math.atan2(sy - i2y, i2x - sx))
        r_a = 105
        d.arc((i2x-r_a, i2y-r_a, i2x+r_a, i2y+r_a), start=180-ang2, end=180, fill='#D84315', width=4)
        d.arc((i2x-r_a-10, i2y-r_a-10, i2x+r_a+10, i2y+r_a+10), start=180, end=180+ang2, fill='#1565C0', width=4)

    if step_num >= 3:
        # Dashed backward extensions behind mirror meeting EXACTLY at S'
        draw_dashed_line(d, (i1x, i1y), (spx, spy), '#1565C0', width=6, dash=18, gap=12)
        draw_dashed_line(d, (i2x, i2y), (spx, spy), '#1565C0', width=6, dash=18, gap=12)
        d.ellipse((spx-14, spy-14, spx+14, spy+14), fill='#2E7D32', outline='#FFFFFF', width=3)
        draw_centered(d, (spx + 46, spy + 8), "S'", fnt(FONT_BOLD, 48), '#2E7D32')
        draw_centered(d, (spx, spy + 70), '(Ảnh ảo)', fnt(FONT_BOLD, 32), '#2E7D32')
        # Eye receiving reflected cone
        draw_eye(d, 260, 270, angle_deg=26, scale=1.55)
        draw_centered(d, (260, 355), 'Mắt quan sát', fnt(FONT_BOLD, 30), '#1A237E')

    save_aa(im, filename, scale=2)

make_point_steps(1, 'b17_step1_point.png')
make_point_steps(2, 'b17_step2_point.png')
make_point_steps(3, 'b17_step3_point.png')


# ==============================================================================
# 10. SYMMETRY METHOD FOR POINT S (Slide 22 - Cách 2)
# ==============================================================================
def make_symmetry_method():
    W, H = 1800, 960
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    mx = 900
    draw_mirror(d, (mx, 120), (mx, 840), hatch_side=-1, width=12, hatch_len=28, step=26)
    sx, sy = 420, 480
    spx = 2*mx - sx
    # Dashed perpendicular SH -> S'
    draw_dashed_line(d, (sx, sy), (spx, sy), '#455A64', width=6, dash=18, gap=12)
    draw_right_angle(d, mx, sy, sx, sy - 100, size=32)
    # Equal-length tick marks on SH and HS'
    for tx in [(sx+mx)/2, (mx+spx)/2]:
        d.line([(tx - 10, sy - 24), (tx + 10, sy + 24)], fill='#2E7D32', width=6)
        d.line([(tx + 6, sy - 24), (tx + 26, sy + 24)], fill='#2E7D32', width=6)

    d.ellipse((sx-16, sy-16, sx+16, sy+16), fill='#D84315', outline='#FFFFFF', width=4)
    d.ellipse((spx-16, sy-16, spx+16, sy+16), fill='#1565C0', outline='#FFFFFF', width=4)
    d.ellipse((mx-10, sy-10, mx+10, sy+10), fill='#37474F')

    draw_centered(d, (sx, sy - 58), 'S (Vật)', fnt(FONT_BOLD, 42), '#D84315')
    draw_centered(d, (spx, sy - 58), "S' (Ảnh ảo)", fnt(FONT_BOLD, 42), '#1565C0')
    draw_centered(d, (mx - 36, sy + 52), 'H', fnt(FONT_BOLD, 38), '#37474F')

    d.rounded_rectangle((300, 720, 1500, 825), radius=20, fill='#E8F5E9', outline='#2E7D32', width=5)
    draw_centered(d, (900, 772), "SH vuông góc mặt gương   và   SH = S'H", fnt(FONT_BOLD, 38), '#1B5E20')

    save_aa(im, 'b17_symmetry_method.png', scale=2)
make_symmetry_method()


# ==============================================================================
# 11. OBJECT AB VERTICAL CONSTRUCTION (Slide 23 - Hình 17.4)
# ==============================================================================
def make_object_ab_vertical():
    W, H = 1800, 1020
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    mx = 900
    draw_mirror(d, (mx, 110), (mx, 910), hatch_side=-1, width=12, hatch_len=28, step=26)
    ax, ay = 460, 260
    bx, by = 460, 740
    apx, bpx = 2*mx - ax, 2*mx - bx

    # Dashed symmetry lines AA' and BB'
    draw_dashed_line(d, (ax, ay), (apx, ay), '#1976D2', width=5, dash=18, gap=12)
    draw_dashed_line(d, (bx, by), (bpx, by), '#1976D2', width=5, dash=18, gap=12)
    draw_right_angle(d, mx, ay, ax, ay + 100, size=28)
    draw_right_angle(d, mx, by, bx, by - 100, size=28)

    # Tick marks
    for tx in [(ax+mx)/2, (mx+apx)/2]:
        d.line([(tx, ay-18), (tx, ay+18)], fill='#2E7D32', width=5)
    for tx in [(bx+mx)/2, (mx+bpx)/2]:
        d.line([(tx-8, by-18), (tx-8, by+18)], fill='#2E7D32', width=5)
        d.line([(tx+8, by-18), (tx+8, by+18)], fill='#2E7D32', width=5)

    # Solid object arrow AB (from B up to A)
    draw_arrow(d, (bx, by), (ax, ay), '#C62828', width=12, head=34)
    # Dashed virtual image arrow A'B'
    draw_dashed_line(d, (bpx, by), (apx, ay + 24), '#C62828', width=10, dash=22, gap=14)
    # Arrowhead at A'
    d.polygon([(apx, ay), (apx-18, ay+34), (apx+18, ay+34)], fill='#C62828')

    draw_centered(d, (ax - 45, ay), 'A', fnt(FONT_BOLD, 46), '#C62828')
    draw_centered(d, (bx - 45, by), 'B', fnt(FONT_BOLD, 46), '#C62828')
    draw_centered(d, (apx + 52, ay), "A'", fnt(FONT_BOLD, 46), '#1565C0')
    draw_centered(d, (bpx + 52, by), "B'", fnt(FONT_BOLD, 46), '#1565C0')
    draw_centered(d, (ax, 845), 'Vật sáng AB (nét liền)', fnt(FONT_BOLD, 34), '#C62828')
    draw_centered(d, (apx, 845), "Ảnh ảo A'B' (nét đứt)", fnt(FONT_BOLD, 34), '#1565C0')

    save_aa(im, 'b17_object_ab_vertical.png', scale=2)
make_object_ab_vertical()


# ==============================================================================
# 12. OBJECT AB TILTED & PERPENDICULAR (Slide 24)
# ==============================================================================
def make_object_ab_variants():
    W, H = 2200, 1020
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Left Panel: Tilted 45 deg
    d.rounded_rectangle((35, 35, 1075, 985), radius=26, fill='#F4F9FF', outline='#1565C0', width=5)
    d.rounded_rectangle((65, 65, 1045, 155), radius=14, fill='#1565C0')
    draw_centered(d, (555, 110), 'TRƯỜNG HỢP 1: VẬT AB ĐẶT NGHIÊNG', fnt(FONT_BOLD, 33), '#FFFFFF')
    mx1 = 555
    draw_mirror(d, (mx1, 200), (mx1, 860), hatch_side=-1, width=10)
    a1 = (380, 310); b1 = (210, 680)
    a1p = (2*mx1 - a1[0], a1[1]); b1p = (2*mx1 - b1[0], b1[1])
    draw_dashed_line(d, a1, a1p, '#607D8B', width=4)
    draw_dashed_line(d, b1, b1p, '#607D8B', width=4)
    draw_right_angle(d, mx1, a1[1], a1[0], a1[1]+80, size=24)
    draw_right_angle(d, mx1, b1[1], b1[0], b1[1]-80, size=24)
    draw_arrow(d, b1, a1, '#C62828', width=10, head=30)
    # Dashed arrow b1p -> a1p
    draw_dashed_line(d, b1p, a1p, '#C62828', width=9, dash=20, gap=12)
    ang = math.atan2(a1p[1]-b1p[1], a1p[0]-b1p[0])
    d.polygon([a1p, (a1p[0]-28*math.cos(ang-0.45), a1p[1]-28*math.sin(ang-0.45)),
                    (a1p[0]-28*math.cos(ang+0.45), a1p[1]-28*math.sin(ang+0.45))], fill='#C62828')
    draw_centered(d, (a1[0]-36, a1[1]-18), 'A', fnt(FONT_BOLD, 40), '#C62828')
    draw_centered(d, (b1[0]-36, b1[1]+10), 'B', fnt(FONT_BOLD, 40), '#C62828')
    draw_centered(d, (a1p[0]+42, a1p[1]-18), "A'", fnt(FONT_BOLD, 40), '#1565C0')
    draw_centered(d, (b1p[0]+42, b1p[1]+10), "B'", fnt(FONT_BOLD, 40), '#1565C0')
    draw_centered(d, (555, 920), 'Dựng từng điểm A → A\', B → B\' rồi nối A\'B\' bằng nét đứt', fnt(FONT_SEGOE_B, 28), '#0D47A1')

    # Right Panel: Perpendicular to mirror
    d.rounded_rectangle((1125, 35, 2165, 985), radius=26, fill='#FFF8E1', outline='#E65100', width=5)
    d.rounded_rectangle((1155, 65, 2135, 155), radius=14, fill='#E65100')
    draw_centered(d, (1645, 110), 'TRƯỜNG HỢP 2: VẬT AB VUÔNG GÓC GƯƠNG', fnt(FONT_BOLD, 33), '#FFFFFF')
    mx2 = 1645
    draw_mirror(d, (mx2, 200), (mx2, 860), hatch_side=-1, width=10)
    b2 = (1260, 530); a2 = (1510, 530)
    b2p = (2*mx2 - b2[0], 530); a2p = (2*mx2 - a2[0], 530)
    draw_dashed_line(d, a2, a2p, '#607D8B', width=4)
    draw_right_angle(d, mx2, 530, a2[0], 450, size=24)
    draw_arrow(d, b2, a2, '#C62828', width=10, head=30)
    draw_dashed_line(d, b2p, a2p, '#C62828', width=9, dash=20, gap=12)
    d.polygon([a2p, (a2p[0]+28, a2p[1]-15), (a2p[0]+28, a2p[1]+15)], fill='#C62828')
    draw_centered(d, (b2[0], b2[1]-52), 'B', fnt(FONT_BOLD, 40), '#C62828')
    draw_centered(d, (a2[0], a2[1]-52), 'A', fnt(FONT_BOLD, 40), '#C62828')
    draw_centered(d, (a2p[0], a2p[1]-52), "A'", fnt(FONT_BOLD, 40), '#1565C0')
    draw_centered(d, (b2p[0], b2p[1]-52), "B'", fnt(FONT_BOLD, 40), '#1565C0')
    draw_centered(d, (1645, 920), 'Ảnh ngược chiều mũi tên với vật (cùng hướng vào gương)!', fnt(FONT_SEGOE_B, 28), '#BF360C')

    save_aa(im, 'b17_object_ab_variants.png', scale=2)
make_object_ab_variants()


# ==============================================================================
# 13. RAY FROM S REFLECTING INTO EYE M (Slide 25)
# ==============================================================================
def make_ray_to_eye():
    W, H = 1800, 1020
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    my = 640
    draw_mirror(d, (200, my), (1600, my), hatch_side=-1, width=12, hatch_len=28, step=26)

    # Point S and Eye M above mirror
    sx, sy = 460, 260
    spx, spy = sx, 2*my - sy  # 460, 1020? Wait keep within canvas -> my = 560!
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)
    my = 560
    draw_mirror(d, (200, my), (1600, my), hatch_side=-1, width=12, hatch_len=28, step=26)
    sx, sy = 460, 230
    spx, spy = sx, 2*my - sy  # 460, 890
    mx_eye, my_eye = 1380, 290

    # Intersection I of line S'M with horizontal mirror y=my
    t = (my - spy) / (my_eye - spy)
    ix = spx + t * (mx_eye - spx)
    iy = my

    # Step 1: S -> S' symmetry dashed line
    draw_dashed_line(d, (sx, sy), (spx, spy), '#78909C', width=5)
    draw_right_angle(d, sx, my, sx + 80, my - 80, size=28)
    for ty in [(sy+my)/2, (my+spy)/2]:
        d.line([(sx-18, ty), (sx+18, ty)], fill='#2E7D32', width=5)

    # Step 2: S' -> I (dashed) -> M (solid reflected ray)
    draw_dashed_line(d, (spx, spy), (ix, iy), '#1565C0', width=6, dash=18, gap=12)
    draw_arrow(d, (ix, iy), (mx_eye - 32, my_eye + 10), '#1565C0', width=8, head=26, mid_arrow=True)

    # Step 3: S -> I (solid incident ray)
    draw_arrow(d, (sx, sy), (ix, iy), '#D84315', width=8, head=26, mid_arrow=True)

    # Normal at I
    draw_dashed_line(d, (ix, iy), (ix, iy - 220), '#90A4AE', width=4, dash=12, gap=10)

    d.ellipse((sx-14, sy-14, sx+14, sy+14), fill='#D84315', outline='#FFFFFF', width=3)
    d.ellipse((spx-14, spy-14, spx+14, spy+14), fill='#2E7D32', outline='#FFFFFF', width=3)
    d.ellipse((ix-10, iy-10, ix+10, iy+10), fill='#0D47A1')
    draw_eye(d, mx_eye, my_eye, angle_deg=160, scale=1.55)

    draw_centered(d, (sx - 45, sy), 'S', fnt(FONT_BOLD, 46), '#D84315')
    draw_centered(d, (spx - 50, spy), "S'", fnt(FONT_BOLD, 46), '#2E7D32')
    draw_centered(d, (ix, iy + 55), 'I', fnt(FONT_BOLD, 42), '#0D47A1')
    draw_centered(d, (mx_eye + 50, my_eye - 55), 'M (Mắt)', fnt(FONT_BOLD, 38), '#1A237E')
    draw_centered(d, (620, 420), 'Tia tới SI', fnt(FONT_BOLD, 32), '#D84315')
    draw_centered(d, (1240, 445), 'Tia phản xạ IM', fnt(FONT_BOLD, 32), '#1565C0')

    save_aa(im, 'b17_ray_to_eye.png', scale=2)
make_ray_to_eye()


# ==============================================================================
# 14. PERISCOPE 3D BOX (Slide 31 - Hình 16.7a) & 45° RAY PATH (Slide 32 - Hình 16.7b)
# ==============================================================================
def make_periscope_box():
    W, H = 1400, 1250
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # 3D isometric cardboard box
    # Front face: (470, 260) -> (780, 260) -> (780, 1120) -> (470, 1120)
    # Right side face: (780, 260) -> (930, 175) -> (930, 1035) -> (780, 1120)
    # Top face: (470, 260) -> (620, 175) -> (930, 175) -> (780, 260)
    d.polygon([(470, 260), (780, 260), (780, 1120), (470, 1120)], fill='#E6C29F', outline='#6D4C41', width=6)
    d.polygon([(780, 260), (930, 175), (930, 1035), (780, 1120)], fill='#CFA178', outline='#6D4C41', width=6)
    d.polygon([(470, 260), (620, 175), (930, 175), (780, 260)], fill='#F3DAC0', outline='#6D4C41', width=6)

    # Upper cutout window on front face
    d.rectangle((535, 315, 715, 475), fill='#37474F', outline='#4E342E', width=5)
    # Visible 45 deg mirror inside top window
    d.polygon([(545, 325), (705, 325), (705, 465), (545, 465)], fill='#B3E5FC', outline='#0277BD', width=4)
    d.line([(555, 355), (685, 445)], fill='#FFFFFF', width=6)

    # Lower cutout window indicated on opposite back face (dashed outline)
    draw_dashed_line(d, (595, 860), (765, 860), '#5D4037', width=5, dash=14, gap=10)
    draw_dashed_line(d, (595, 1015), (765, 1015), '#5D4037', width=5, dash=14, gap=10)
    draw_dashed_line(d, (595, 860), (595, 1015), '#5D4037', width=5, dash=14, gap=10)
    draw_dashed_line(d, (765, 860), (765, 1015), '#5D4037', width=5, dash=14, gap=10)

    # 45 deg internal mirror slot guides on right side face
    draw_dashed_line(d, (790, 275), (920, 395), '#1565C0', width=6, dash=14, gap=10)
    draw_dashed_line(d, (790, 895), (920, 1015), '#1565C0', width=6, dash=14, gap=10)

    # Labels with clean arrows
    draw_arrow(d, (330, 395), (528, 395), '#C62828', width=6, head=22)
    draw_centered(d, (185, 395), 'Cửa sổ khoét\ntrên (Mặt trước)', fnt(FONT_BOLD, 30), '#C62828')

    draw_arrow(d, (1100, 335), (875, 335), '#1565C0', width=6, head=22)
    draw_centered(d, (1215, 335), 'Rãnh gắn\ngương 45°', fnt(FONT_BOLD, 30), '#1565C0')

    draw_arrow(d, (1100, 955), (875, 955), '#1565C0', width=6, head=22)
    draw_centered(d, (1215, 955), 'Gương 2\nsong song 45°', fnt(FONT_BOLD, 30), '#1565C0')

    draw_arrow(d, (330, 940), (585, 940), '#2E7D32', width=6, head=22)
    draw_centered(d, (185, 940), 'Cửa sổ khoét\ndưới (Mặt sau)', fnt(FONT_BOLD, 30), '#2E7D32')

    draw_centered(d, (700, 80), 'SƠ ĐỒ HỘP GIẤY LÀM KÍNH TIỀM VỌNG (Hình 16.7a)', fnt(FONT_BOLD, 34), '#0D47A1')
    save_aa(im, 'b17_periscope_box.png', scale=2)
make_periscope_box()

def make_periscope_rays():
    W, H = 1600, 1220
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Cross-section walls of periscope tube
    # Left wall: x=620, top window gap y=180..380 -> wall from y=380 to y=1040
    # Right wall: x=980, bottom window gap y=840..1040 -> wall from y=180 to y=840
    # Top cap: (620,180) to (980,180); Bottom cap: (620,1040) to (980,1040)
    wall_c = '#37474F'
    d.line([(620, 180), (980, 180), (980, 840)], fill=wall_c, width=14)
    d.line([(620, 380), (620, 1040), (980, 1040)], fill=wall_c, width=14)

    # Top mirror: reflective face DOWN-LEFT, back hatching UP-RIGHT (hatch_side=-1)
    draw_mirror(d, (680, 180), (980, 480), hatch_side=-1, color='#1565C0', hatch_color='#64B5F6', width=12, hatch_len=24, step=22)
    # Bottom mirror: reflective face UP-RIGHT, back hatching DOWN-LEFT (hatch_side=1)
    draw_mirror(d, (650, 790), (900, 1040), hatch_side=1, color='#1565C0', hatch_color='#64B5F6', width=12, hatch_len=24, step=22)

    # Obstacle wall on left blocking direct line of sight!
    d.rounded_rectangle((330, 450, 445, 1090), radius=10, fill='#BCAAA4', outline='#5D4037', width=5)
    draw_centered(d, (388, 770), 'VẬT\nCẢN', fnt(FONT_BOLD, 34), '#3E2723')

    # Object (Tree/Flower/Flag) at top-left behind obstacle
    d.line([(170, 360), (170, 220)], fill='#2E7D32', width=10)
    d.polygon([(170, 220), (265, 255), (170, 290)], fill='#EF5350', outline='#B71C1C', width=4)
    draw_centered(d, (175, 415), 'Vật cần\nquan sát', fnt(FONT_BOLD, 30), '#B71C1C')

    # Exact optical ray path:
    # (275, 300) -> (800, 300) -> (800, 940) -> (1260, 940)
    draw_arrow(d, (270, 300), (800, 300), '#D50000', width=9, head=28, mid_arrow=True)
    draw_arrow(d, (800, 300), (800, 940), '#D50000', width=9, head=28, mid_arrow=True)
    draw_arrow(d, (800, 940), (1250, 940), '#D50000', width=9, head=28, mid_arrow=True)

    # Normals at both 45 deg mirrors (pointing inward at 45 deg)
    draw_dashed_line(d, (800, 300), (675, 425), '#546E7A', width=5, dash=14, gap=10)
    draw_dashed_line(d, (800, 940), (925, 815), '#546E7A', width=5, dash=14, gap=10)

    # Angle labels 45 deg
    draw_centered(d, (695, 338), '45°', fnt(FONT_BOLD, 32), '#0D47A1')
    draw_centered(d, (760, 418), '45°', fnt(FONT_BOLD, 32), '#0D47A1')
    draw_centered(d, (845, 825), '45°', fnt(FONT_BOLD, 32), '#0D47A1')
    draw_centered(d, (915, 895), '45°', fnt(FONT_BOLD, 32), '#0D47A1')

    # Eye at bottom right
    draw_eye(d, 1345, 940, angle_deg=180, scale=1.65)
    draw_centered(d, (1345, 1025), 'Mắt người\nquan sát', fnt(FONT_BOLD, 32), '#1A237E')

    draw_centered(d, (1120, 290), 'Gương 1\n(Nghiêng 45°)', fnt(FONT_BOLD, 30), '#1565C0')
    draw_centered(d, (800, 80), 'ĐƯỜNG TRUYỀN TIA SÁNG QUA KÍNH TIỀM VỌNG (Hình 16.7b)', fnt(FONT_BOLD, 34), '#0D47A1')

    save_aa(im, 'b17_periscope_rays.png', scale=2)
make_periscope_rays()


# ==============================================================================
# 15. BARBER SHOP & NATURE SYMMETRY ILLUSTRATION (Slides 27 & 28)
# ==============================================================================
def make_barber_mirror():
    W, H = 1900, 980
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Top-down salon layout: Front wall mirror & Back wall mirror
    d.rounded_rectangle((70, 80, 1830, 900), radius=24, fill='#F8FAFC', outline='#B0BEC5', width=5)
    # Front mirror (left) & Back mirror (right)
    draw_mirror(d, (240, 160), (240, 820), hatch_side=1, color='#1565C0', width=12)
    draw_mirror(d, (1660, 160), (1660, 820), hatch_side=-1, color='#1565C0', width=12)
    draw_centered(d, (240, 120), 'Gương phía trước', fnt(FONT_BOLD, 34), '#0D47A1')
    draw_centered(d, (1660, 120), 'Gương phía sau', fnt(FONT_BOLD, 34), '#0D47A1')

    # Customer in center facing left mirror
    cx, cy = 950, 490
    d.ellipse((cx-70, cy-70, cx+70, cy+70), fill='#FFE0B2', outline='#E65100', width=6)
    # Hair on back of head (right side)
    d.chord((cx-70, cy-70, cx+70, cy+70), start=-75, end=75, fill='#4E342E')
    draw_centered(d, (cx, cy + 125), 'Khách hàng (nhìn về gương trước)', fnt(FONT_BOLD, 32), '#BF360C')

    # Ray path from back of head -> back mirror -> front mirror -> customer eyes!
    draw_arrow(d, (cx + 68, cy - 10), (1652, 340), '#D84315', width=7, head=22, mid_arrow=True)
    draw_arrow(d, (1652, 340), (248, 420), '#1565C0', width=7, head=22, mid_arrow=True)
    draw_arrow(d, (248, 420), (cx - 68, cy - 10), '#2E7D32', width=7, head=22, mid_arrow=True)

    draw_centered(d, (1320, 295), '1. Ánh sáng từ gáy\ntới gương sau', fnt(FONT_BOLD, 28), '#D84315')
    draw_centered(d, (950, 295), '2. Phản xạ tới gương trước', fnt(FONT_BOLD, 28), '#1565C0')
    draw_centered(d, (550, 520), '3. Phản xạ vào mắt\n→ Thấy rõ phía sau đầu!', fnt(FONT_BOLD, 28), '#2E7D32')

    save_aa(im, 'b17_barber_mirror.png', scale=2)
make_barber_mirror()

def make_nature_symmetry():
    W, H = 2000, 960
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    # Left: Symmetrical Butterfly
    d.rounded_rectangle((40, 40, 970, 920), radius=26, fill='#FFF8E1', outline='#F57F17', width=5)
    bx, by = 505, 450
    for s in [-1, 1]:
        # Upper wing
        d.polygon([(bx, by-20), (bx+s*290, by-220), (bx+s*330, by-40), (bx+s*220, by+35), (bx, by+25)],
                  fill='#FFB300', outline='#E65100', width=7)
        d.ellipse((bx+s*185-45, by-110-45, bx+s*185+45, by-110+45), fill='#FFF176', outline='#E65100', width=5)
        # Lower wing
        d.polygon([(bx, by+20), (bx+s*225, by+45), (bx+s*195, by+225), (bx+s*75, by+205), (bx, by+75)],
                  fill='#FF8F00', outline='#E65100', width=7)
        d.ellipse((bx+s*120-30, by+130-30, bx+s*120+30, by+130+30), fill='#FFE082', outline='#BF360C', width=4)
        # Antenna
        d.line([(bx, by-115), (bx+s*75, by-220)], fill='#4E342E', width=6)
        d.ellipse((bx+s*75-10, by-220-10, bx+s*75+10, by-220+10), fill='#4E342E')
    # Body
    d.rounded_rectangle((bx-20, by-125, bx+20, by+145), radius=18, fill='#4E342E')
    # Vertical axis of symmetry
    draw_dashed_line(d, (bx, 90), (bx, 740), '#1565C0', width=6, dash=18, gap=12)
    draw_centered(d, (bx, 825), 'ĐỐI XỨNG SINH HỌC\n(Hai cánh bướm đối xứng qua trục giữa)', fnt(FONT_BOLD, 30), '#BF360C', spacing=8)

    # Right: Architectural Reflection on Calm Lake
    d.rounded_rectangle((1030, 40, 1960, 920), radius=26, fill='#E3F2FD', outline='#1565C0', width=5)
    wy = 470
    # Sky & water
    d.rectangle((1065, 80, 1925, wy), fill='#BBDEFB')
    d.rectangle((1065, wy, 1925, 740), fill='#90CAF9')
    # Stylized pagoda/bridge above water + exact vertical reflection below!
    px = 1495
    for sign, alpha_fill, roof_fill in [(-1, '#D84315', '#BF360C'), (1, '#EF9A9A', '#E57373')]:
        # Base & pillars
        d.rectangle((px-160, wy + sign*12 if sign>0 else wy-105, px+160, wy+105 if sign>0 else wy-12), fill=alpha_fill, outline='#5D4037', width=4)
        # Roof triangle
        y_base = wy + sign*105
        y_tip = wy + sign*245
        d.polygon([(px-225, y_base), (px+225, y_base), (px, y_tip)], fill=roof_fill, outline='#4E342E', width=5)
    # Mirror waterline
    d.line([(1065, wy), (1925, wy)], fill='#0D47A1', width=8)
    draw_centered(d, (1495, 825), 'ĐỐI XỨNG PHẢN CHIẾU KIẾN TRÚC\n(Mặt hồ yên lặng như một gương phẳng khổng lồ)', fnt(FONT_BOLD, 30), '#0D47A1', spacing=8)

    save_aa(im, 'b17_nature_symmetry.png', scale=2)
make_nature_symmetry()

print('ALL BAI 17 OPTICS DIAGRAMS GENERATED!')
