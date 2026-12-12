# -*- coding: utf-8 -*-
"""
Tạo logo chính thức cho LỚP HÓA THẦY THẠNH (Thầy Trần Văn Thạnh - TP Huế).
Ghép biểu tượng Chùa Thiên Mụ + Bình tam giác Hóa học + Sách mở với chữ cong chuẩn dấu tiếng Việt.
"""
import math
import os
import unicodedata
import numpy as np
from PIL import Image, ImageDraw, ImageFont

RAW_EMBLEM = r"C:\Users\Admin\.gemini\antigravity\brain\aa0fdb6a-ed2d-4664-bbc1-de54989c91b2\logo_emblem_raw_1797040132659.jpg"
OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\Tieu_De_De_Hoa"
os.makedirs(OUT_DIR, exist_ok=True)


def remove_white_bg_and_crop(img_path, threshold=245):
    img = Image.open(img_path).convert("RGBA")
    arr = np.array(img, dtype=np.uint8)
    # Soft alpha near pure white background
    r, g, b = arr[:, :, 0].astype(int), arr[:, :, 1].astype(int), arr[:, :, 2].astype(int)
    dist = np.sqrt((255 - r) ** 2 + (255 - g) ** 2 + (255 - b) ** 2)
    # Pixels very close to white become transparent (only from outer flood or high luminance)
    # Wait: keep white pages inside the open book! So use flood-fill from image border.
    h, w = r.shape
    is_near_white = (r > threshold) & (g > threshold) & (b > threshold)
    visited = np.zeros((h, w), dtype=bool)
    stack = []
    for x in range(w):
        if is_near_white[0, x]:
            stack.append((0, x)); visited[0, x] = True
        if is_near_white[h - 1, x]:
            stack.append((h - 1, x)); visited[h - 1, x] = True
    for y in range(h):
        if is_near_white[y, 0]:
            stack.append((y, 0)); visited[y, 0] = True
        if is_near_white[y, w - 1]:
            stack.append((y, w - 1)); visited[y, w - 1] = True
    while stack:
        cy, cx = stack.pop()
        for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
            if 0 <= ny < h and 0 <= nx < w and not visited[ny, nx] and is_near_white[ny, nx]:
                visited[ny, nx] = True
                stack.append((ny, nx))
    arr[visited, 3] = 0
    # Crop to non-transparent bounding box
    alpha = arr[:, :, 3]
    ys, xs = np.where(alpha > 10)
    cropped = Image.fromarray(arr[ys.min():ys.max() + 1, xs.min():xs.max() + 1])
    return cropped


def draw_curved_text(canvas, text, cx, cy, radius, font, fill, is_top=True, letter_spacing=4, stroke_width=0, stroke_fill=(255, 255, 255, 255)):
    text = unicodedata.normalize("NFC", text)
    chars = list(text)
    widths = [max(font.getlength(ch), font.size * 0.28) + letter_spacing for ch in chars]
    total_arc = sum(widths)
    total_angle = total_arc / radius  # radians

    if is_top:
        # Centered at -pi/2, sweeping clockwise (increasing angle)
        cur_angle = -math.pi / 2 - total_angle / 2
    else:
        # Centered at +pi/2, sweeping counter-clockwise (decreasing angle)
        cur_angle = math.pi / 2 + total_angle / 2

    pad = int(font.size * 1.6)
    for ch, w in zip(chars, widths):
        half_ang = (w / 2) / radius
        if is_top:
            theta = cur_angle + half_ang
            cur_angle += w / radius
            rot_deg = -math.degrees(theta + math.pi / 2)
        else:
            theta = cur_angle - half_ang
            cur_angle -= w / radius
            rot_deg = math.degrees(math.pi / 2 - theta)

        if ch == " ":
            continue

        # Render single glyph on temporary transparent tile
        tile_size = pad * 2
        tile = Image.new("RGBA", (tile_size, tile_size), (0, 0, 0, 0))
        tdraw = ImageDraw.Draw(tile)
        tdraw.text(
            (tile_size / 2, tile_size / 2),
            ch,
            font=font,
            fill=fill,
            anchor="mm",
            stroke_width=stroke_width,
            stroke_fill=stroke_fill if stroke_width > 0 else None,
        )
        rotated = tile.rotate(rot_deg, resample=Image.BICUBIC, expand=False)
        px = int(round(cx + radius * math.cos(theta) - tile_size / 2))
        py = int(round(cy + radius * math.sin(theta) - tile_size / 2))
        canvas.alpha_composite(rotated, (px, py))


def draw_outlined_text(draw, xy, text, font, fill, stroke_width, stroke_fill, anchor="mm"):
    text = unicodedata.normalize("NFC", text)
    draw.text(xy, text, font=font, fill=fill, anchor=anchor, stroke_width=stroke_width, stroke_fill=stroke_fill)


def build_logo():
    # Work at high resolution (1200x1200) for crisp anti-aliasing
    SIZE = 1200
    cx, cy = SIZE // 2, SIZE // 2
    canvas = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))

    # 1. Paste cropped emblem centered slightly upward so bottom phone & curved text breathe cleanly
    emblem = remove_white_bg_and_crop(RAW_EMBLEM, threshold=242)
    target_w = 720
    scale = target_w / emblem.width
    target_h = int(round(emblem.height * scale))
    emblem = emblem.resize((target_w, target_h), Image.LANCZOS)
    ex = cx - target_w // 2
    ey = cy - target_h // 2 - 42
    canvas.alpha_composite(emblem, (ex, ey))

    # Colors matching emblem palette & sample
    BURGUNDY = (106, 20, 77, 255)      # #6A144D (rich Huế purple-burgundy)
    DEEP_BLUE = (0, 68, 158, 255)      # #00449E
    GOLD = (232, 148, 0, 255)          # #E89400
    WHITE = (255, 255, 255, 255)

    # Fonts
    font_arc_top = ImageFont.truetype(r"C:\Windows\Fonts\arialbd.ttf", 52)
    font_arc_bot = ImageFont.truetype(r"C:\Windows\Fonts\arialbd.ttf", 56)
    font_mon = ImageFont.truetype(r"C:\Windows\Fonts\arialbd.ttf", 54)
    font_hoa = ImageFont.truetype(r"C:\Windows\Fonts\seguibl.ttf", 102)
    font_loc = ImageFont.truetype(r"C:\Windows\Fonts\arialbd.ttf", 38)
    font_phone = ImageFont.truetype(r"C:\Windows\Fonts\seguibl.ttf", 60)

    # 2. Top curved arc text
    draw_curved_text(
        canvas,
        "BỒI DƯỠNG - LUYỆN THI THPT QUỐC GIA",
        cx=cx,
        cy=cy + 10,
        radius=520,
        font=font_arc_top,
        fill=BURGUNDY,
        is_top=True,
        letter_spacing=4,
        stroke_width=3,
        stroke_fill=WHITE,
    )

    # 3. Bottom curved arc text (sits cleanly below the open book)
    draw_curved_text(
        canvas,
        "THẦY TRẦN VĂN THẠNH",
        cx=cx,
        cy=cy - 18,
        radius=528,
        font=font_arc_bot,
        fill=BURGUNDY,
        is_top=False,
        letter_spacing=6,
        stroke_width=3,
        stroke_fill=WHITE,
    )

    draw = ImageDraw.Draw(canvas)

    # 4. Prominent center-lower text overlays (matching the sample layout: "môn" + "HÓA HỌC" + location + phone)
    draw_outlined_text(
        draw, (cx - 175, cy + 54), "môn",
        font=font_mon, fill=BURGUNDY, stroke_width=10, stroke_fill=WHITE, anchor="mm"
    )
    draw_outlined_text(
        draw, (cx + 8, cy + 128), "HÓA HỌC",
        font=font_hoa, fill=GOLD, stroke_width=14, stroke_fill=WHITE, anchor="mm"
    )
    draw_outlined_text(
        draw, (cx + 8, cy + 128), "HÓA HỌC",
        font=font_hoa, fill=GOLD, stroke_width=4, stroke_fill=BURGUNDY, anchor="mm"
    )

    # Location line
    draw_outlined_text(
        draw, (cx, cy + 212), "KIM LONG - THÀNH PHỐ HUẾ",
        font=font_loc, fill=BURGUNDY, stroke_width=8, stroke_fill=WHITE, anchor="mm"
    )

    # Phone number right above the bottom of the open book
    draw_outlined_text(
        draw, (cx, cy + 278), "0777.470.803",
        font=font_phone, fill=DEEP_BLUE, stroke_width=10, stroke_fill=WHITE, anchor="mm"
    )

    # Crop nicely with small square margin and resize to 1000x1000
    bbox = canvas.getbbox()
    cropped = canvas.crop(bbox)
    side = max(cropped.width, cropped.height) + 40
    sq_trans = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    sq_trans.alpha_composite(cropped, ((side - cropped.width) // 2, (side - cropped.height) // 2))
    sq_trans = sq_trans.resize((1000, 1000), Image.LANCZOS)

    out_trans = os.path.join(OUT_DIR, "logo_2_lop_hoa_thay_thanh_transparent.png")
    sq_trans.save(out_trans, dpi=(300, 300))

    sq_white = Image.new("RGB", (1000, 1000), (255, 255, 255))
    sq_white.paste(sq_trans, (0, 0), sq_trans)
    out_white = os.path.join(OUT_DIR, "logo_2_lop_hoa_thay_thanh.png")
    sq_white.save(out_white, dpi=(300, 300))
    print("Saved:", out_white)
    print("Saved:", out_trans)


if __name__ == "__main__":
    build_logo()
