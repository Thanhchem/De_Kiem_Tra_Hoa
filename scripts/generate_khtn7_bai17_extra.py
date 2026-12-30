import os
import math
from PIL import Image, ImageDraw, ImageFont

OUT_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN7\assets'
UPLOAD_DIR = r'C:\Users\Admin\.gemini\antigravity\brain\3bc9b535-e149-4555-8fac-2643abf84129\.user_uploaded'
os.makedirs(OUT_DIR, exist_ok=True)

FONT_BOLD = r'C:\Windows\Fonts\arialbd.ttf'
FONT_SEGOE_B = r'C:\Windows\Fonts\segoeuib.ttf'
FONT_SEGOE = r'C:\Windows\Fonts\segoeui.ttf'

def fnt(path, size):
    return ImageFont.truetype(path if os.path.exists(path) else FONT_BOLD, size)

def draw_centered(d, xy, text, font, fill, spacing=8):
    bbox = d.multiline_textbbox((0, 0), text, font=font, align='center', spacing=spacing)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    d.multiline_text((xy[0] - tw / 2, xy[1] - th / 2), text, font=font, fill=fill, align='center', spacing=spacing)

def save_aa(img, filename, scale=2):
    w, h = img.size
    out = img.resize((w // scale, h // scale), Image.LANCZOS)
    out.save(os.path.join(OUT_DIR, filename))
    print('Generated:', filename)

# 1. Clean high-res crops from uploaded SGK pages (zero watermark regions!)
p82 = Image.open(os.path.join(UPLOAD_DIR, 'media_1798650272709_e137bc6c.jpg'))
w82, h82 = p82.size
# Ambulance photo (top-left of page 82)
amb = p82.crop((int(w82*0.092), int(h82*0.264), int(w82*0.365), int(h82*0.453)))
amb.save(os.path.join(OUT_DIR, 'b17_ambulance_photo.jpg'), quality=95)
print('Cropped b17_ambulance_photo.jpg:', amb.size)

# Girl looking in mirror (Hình 17.1 on right of page 82)
girl = p82.crop((int(w82*0.655), int(h82*0.468), int(w82*0.905), int(h82*0.628)))
girl.save(os.path.join(OUT_DIR, 'b17_girl_mirror.jpg'), quality=95)
print('Cropped b17_girl_mirror.jpg:', girl.size)

# Lab candle photo (Hình 17.2 on top-right of page 83)
p83 = Image.open(os.path.join(UPLOAD_DIR, 'media_1798650279978_3db12747.jpg'))
w83, h83 = p83.size
lab = p83.crop((int(w83*0.492), int(h83*0.270), int(w83*0.885), int(h83*0.445)))
lab.save(os.path.join(OUT_DIR, 'b17_candle_lab_photo.jpg'), quality=95)
print('Cropped b17_candle_lab_photo.jpg:', lab.size)


# 2. Custom Luminous Physics Cover Art (seamless #002060 navy background!)
def make_cover():
    W, H = 1600, 1600
    im = Image.new('RGB', (W, H), '#002060')
    d = ImageDraw.Draw(im)

    # Subtle glowing concentric light rings behind mirror
    for r, col in [(620, '#042870'), (500, '#083285'), (380, '#0E3F9C')]:
        d.ellipse((800-r, 800-r, 800+r, 800+r), fill=col)

    # Sleek vertical angled 3D glass plane mirror in center
    mirror_poly = [(760, 240), (880, 190), (880, 1340), (760, 1410)]
    d.polygon(mirror_poly, fill='#1976D2', outline='#90CAF9', width=8)
    # Mirror reflective sheen diagonal strips
    d.polygon([(772, 390), (868, 330), (868, 450), (772, 510)], fill='#42A5F5')
    d.polygon([(772, 660), (868, 600), (868, 670), (772, 730)], fill='#64B5F6')
    d.line([(760, 240), (760, 1410)], fill='#E3F2FD', width=10)

    # Bright golden light source sphere S on left + luminous glow
    sx, sy = 360, 960
    spx, spy = 1160, 960  # Symmetric virtual image S' on right!
    for r, col in [(135, '#3E4A40'), (95, '#B28900'), (64, '#FFD54F'), (38, '#FFF9C4')]:
        d.ellipse((sx-r, sy-r, sx+r, sy+r), fill=col)

    # Virtual translucent cyan sphere S' behind mirror
    for r, col in [(115, '#0D4B7A'), (75, '#1976D2'), (46, '#64B5F6'), (24, '#E1F5FE')]:
        d.ellipse((spx-r, spy-r, spx+r, spy+r), fill=col)

    # Incident golden beams to 2 points on mirror
    hits = [(760, 620), (760, 810)]
    for hx, hy in hits:
        d.line([(sx, sy), (hx, hy)], fill='#FFD54F', width=11)
        # Reflected rays outward upper-left
        dx, dy = hx - spx, hy - spy
        L = math.hypot(dx, dy)
        rx, ry = hx + dx/L*650, hy + dy/L*650
        d.line([(hx, hy), (rx, ry)], fill='#4FC3F7', width=11)
        # Dashed extensions to virtual S'
        pos = 0.0
        dist = math.hypot(spx - hx, spy - hy)
        ux, uy = (spx - hx)/dist, (spy - hy)/dist
        while pos < dist:
            e = min(pos + 24, dist)
            d.line([(hx+ux*pos, hy+uy*pos), (hx+ux*e, hy+uy*e)], fill='#81D4FA', width=7)
            pos += 40
        d.ellipse((hx-14, hy-14, hx+14, hy+14), fill='#FFFFFF')

    # Horizontal symmetry baseline S -- S'
    pos = 0.0
    while pos < (spx - sx):
        e = min(pos + 22, spx - sx)
        d.line([(sx+pos, sy), (sx+e, sy)], fill='#FFD54F', width=5)
        pos += 38

    save_aa(im, 'b17_cover.png', scale=2)
make_cover()


# 3. 2x2 Everyday Reflections Collage (Slide 5)
def make_examples_collage():
    W, H = 2200, 1220
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    cards = [
        (40, 40, '#E3F2FD', '#1565C0', '1. MẶT HỒ NƯỚC YÊN LẶNG', 'Mặt nước phẳng lặng phản chiếu\ncây cối, núi non, bầu trời rõ nét.', 'lake'),
        (1120, 40, '#FFF3E0', '#E65100', '2. GƯƠNG CHIẾU HẬU XE MÁY, Ô TÔ', 'Giúp người lái xe quan sát rõ\nphương tiện di chuyển phía sau.', 'car'),
        (40, 630, '#E8F5E9', '#2E7D32', '3. GƯƠNG SOI – GƯƠNG TRANG ĐIỂM', 'Sử dụng hằng ngày trong gia đình,\ntiệm cắt tóc, cửa hàng thời trang.', 'mirror'),
        (1120, 630, '#F3E5F5', '#6A1B9A', '4. TẤM KÍNH, KIM LOẠI PHẲNG BÓNG', 'Cửa kính tòa nhà, mặt bàn kính,\nthìa inox phẳng bóng tạo ảnh rõ.', 'glass'),
    ]
    cw, ch = 1040, 550
    for x, y, bg, col, title, desc, kind in cards:
        d.rounded_rectangle((x, y, x+cw, y+ch), radius=28, fill=bg, outline=col, width=6)
        ix, iy = x + 215, y + ch // 2
        d.rounded_rectangle((ix-165, iy-165, ix+165, iy+165), radius=24, fill='#FFFFFF', outline=col, width=5)

        if kind == 'lake':
            d.rectangle((ix-145, iy-145, ix+145, iy+10), fill='#BBDEFB')
            d.rectangle((ix-145, iy+10, ix+145, iy+145), fill='#64B5F6')
            d.polygon([(ix-120, iy+10), (ix-25, iy-105), (ix+70, iy+10)], fill='#2E7D32')
            d.polygon([(ix-120, iy+10), (ix-25, iy+120), (ix+70, iy+10)], fill='#66BB6A')
            d.polygon([(ix+15, iy+10), (ix+85, iy-75), (ix+140, iy+10)], fill='#1B5E20')
            d.polygon([(ix+15, iy+10), (ix+85, iy+90), (ix+140, iy+10)], fill='#4CAF50')
            d.line([(ix-145, iy+10), (ix+145, iy+10)], fill='#FFFFFF', width=5)
        elif kind == 'car':
            d.rounded_rectangle((ix-125, iy-80, ix+125, iy+70), radius=34, fill='#37474F', outline='#263238', width=6)
            d.rounded_rectangle((ix-105, iy-60, ix+105, iy+50), radius=24, fill='#B3E5FC')
            # Tiny road & car reflected inside mirror
            d.polygon([(ix-70, iy+50), (ix-18, iy-5), (ix+18, iy-5), (ix+70, iy+50)], fill='#78909C')
            d.rounded_rectangle((ix-32, iy-10, ix+32, iy+24), radius=8, fill='#EF5350')
            d.rectangle((ix-14, iy+70, ix+14, iy+125), fill='#455A64')
        elif kind == 'mirror':
            d.rounded_rectangle((ix-95, iy-130, ix+95, iy+130), radius=20, fill='#E1F5FE', outline='#2E7D32', width=10)
            d.line([(ix-65, iy-85), (ix+45, iy+25)], fill='#FFFFFF', width=14)
            d.line([(ix-45, iy-15), (ix+60, iy+90)], fill='#FFFFFF', width=9)
            d.ellipse((ix-34, iy-68, ix+34, iy), fill='#FFE0B2', outline='#E65100', width=4)
            d.chord((ix-58, iy+6, ix+58, iy+110), start=180, end=360, fill='#66BB6A', outline='#2E7D32', width=4)
        elif kind == 'glass':
            d.rounded_rectangle((ix-115, iy-125, ix+115, iy+125), radius=10, fill='#E1BEE7', outline='#6A1B9A', width=7)
            for rx in [ix-75, ix-20, ix+35]:
                for ry in [iy-90, iy-20, iy+50]:
                    d.rectangle((rx, ry, rx+40, ry+50), fill='#F3E5F5', outline='#8E24AA', width=3)
            d.line([(ix-95, iy-95), (ix+85, iy+85)], fill='#FFFFFF', width=10)

        d.text((x + 415, y + 115), title, font=fnt(FONT_BOLD, 34), fill=col)
        d.multiline_text((x + 415, y + 215), desc, font=fnt(FONT_SEGOE, 34), fill='#263238', spacing=16)

    save_aa(im, 'b17_examples_collage.png', scale=2)
make_examples_collage()


# 4. Left-Right vs Front-Back Axis Inversion Visual (Slide 16 - Em có biết)
def make_left_right_flip():
    W, H = 2000, 960
    im = Image.new('RGB', (W, H), '#FFFFFF')
    d = ImageDraw.Draw(im)

    mx = 1000
    # Center mirror
    d.line([(mx, 90), (mx, 810)], fill='#1565C0', width=12)
    for y in range(105, 800, 26):
        d.line([(mx, y), (mx+24, y+18)], fill='#64B5F6', width=4)
    draw_centered(d, (mx, 52), 'GƯƠNG PHẲNG', fnt(FONT_BOLD, 34), '#0D47A1')

    # Person on left (raising RIGHT hand - facing mirror -> right hand is on viewer's bottom/front side)
    # Draw clean stylized person facing right vs virtual person facing left
    def draw_student(cx, cy, facing_right, col, label):
        s = 1 if facing_right else -1
        # Head
        d.ellipse((cx-60, cy-210, cx+60, cy-90), fill='#FFE0B2', outline=col, width=6)
        # Eye indicating facing direction
        d.ellipse((cx+s*22-8, cy-162, cx+s*22+8, cy-146), fill='#263238')
        # Torso
        d.rounded_rectangle((cx-52, cy-85, cx+52, cy+105), radius=24, fill=col)
        # Raised hand holding a yellow star (both on the SAME side toward the mirror? No, same side in 3D!)
        # Highlight raised arm pointing UP with red wristband!
        d.line([(cx+s*38, cy-45), (cx+s*115, cy-135)], fill='#FFE0B2', width=22)
        d.ellipse((cx+s*115-24, cy-135-24, cx+s*115+24, cy-135+24), fill='#FFD54F', outline='#E65100', width=5)
        draw_centered(d, (cx, cy+175), label, fnt(FONT_BOLD, 32), col)

    draw_student(520, 460, True, '#1565C0', 'NGƯỜI THẬT\n(Giơ tay phải lên)')
    draw_student(1480, 460, False, '#00897B', 'ẢNH TRONG GƯƠNG\n(Giơ tay phía đối diện = "tay trái")')

    # Front-back axis arrow
    d.line([(655, 325), (1345, 325)], fill='#E65100', width=6)
    draw_centered(d, (1000, 275), 'Trục TRƯỚC – SAU bị đảo ngược', fnt(FONT_BOLD, 34), '#E65100')
    draw_centered(d, (1000, 885), 'Gương KHÔNG đảo trên–dưới, cũng KHÔNG tự đảo trái–phải mà đảo trục VUÔNG GÓC mặt gương!', fnt(FONT_SEGOE_B, 31), '#1A237E')

    save_aa(im, 'b17_left_right_flip.png', scale=2)
make_left_right_flip()

print('ALL EXTRA ASSETS READY!')
