# -*- coding: utf-8 -*-
"""
Xử lý logo chính chủ của Thầy TRẦN VĂN THẠNH (TVT - Huế) từ ảnh gốc:
- Giữ nguyên 100% nét vẽ, màu sắc logo gốc (không tự ý vẽ lại/thêm bớt).
- Làm sạch nhiễu nén JPEG trên nền trắng, căn lề vuông gọn đẹp.
- Xuất 2 bản: nền trắng (logo_lop_hoa_thay_thanh.png) và nền trong suốt (logo_lop_hoa_thay_thanh_transparent.png).
"""
import os
import numpy as np
from PIL import Image, ImageFilter

SRC_LOGO = r"C:\Users\Admin\.gemini\antigravity\brain\aa0fdb6a-ed2d-4664-bbc1-de54989c91b2\.user_uploaded\media_1797041205681_05f0ddd7.jpg"
OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\Tieu_De_De_Hoa"
os.makedirs(OUT_DIR, exist_ok=True)


def process_official_logo():
    img = Image.open(SRC_LOGO).convert("RGBA")
    arr = np.array(img, dtype=np.uint8)
    r, g, b = arr[:, :, 0].astype(np.float32), arr[:, :, 1].astype(np.float32), arr[:, :, 2].astype(np.float32)

    # Làm sạch nền gần trắng (nhiễu JPEG nhẹ quanh viền) thành trắng tinh / trong suốt mượt
    # Khoảng cách màu tới trắng (255, 255, 255)
    dist = np.sqrt((255 - r) ** 2 + (255 - g) ** 2 + (255 - b) ** 2)

    # Alpha mượt: dist <= 18 -> trong suốt hoàn toàn; 18..48 -> chuyển mượt; >= 48 -> đục 100%
    alpha = np.clip((dist - 18.0) / (48.0 - 18.0) * 255.0, 0, 255).astype(np.uint8)
    # Giữ màu trắng bên trong các vòng tròn/lục giác khép kín (chỉ khử trắng vùng nền thông ra ngoài hoặc khử toàn bộ trắng?
    # Với logo trên nền giấy trắng đề thi, khử mượt toàn bộ nền trắng cho bản transparent là đẹp nhất khi đặt lên nền bất kỳ,
    # còn giữ nguyên vùng trắng bên trong lục giác chữ V và vòng tròn cho bản transparent bằng flood-fill từ viền!)
    h, w = r.shape
    is_bg_candidate = dist <= 30.0
    visited = np.zeros((h, w), dtype=bool)
    stack = []
    for x in range(w):
        if is_bg_candidate[0, x]:
            stack.append((0, x)); visited[0, x] = True
        if is_bg_candidate[h - 1, x]:
            stack.append((h - 1, x)); visited[h - 1, x] = True
    for y in range(h):
        if is_bg_candidate[y, 0]:
            stack.append((y, 0)); visited[y, 0] = True
        if is_bg_candidate[y, w - 1]:
            stack.append((y, w - 1)); visited[y, w - 1] = True
    while stack:
        cy, cx = stack.pop()
        for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
            if 0 <= ny < h and 0 <= nx < w and not visited[ny, nx] and is_bg_candidate[ny, nx]:
                visited[ny, nx] = True
                stack.append((ny, nx))

    # Tạo bản transparent: chỉ làm trong suốt vùng nền bên ngoài (giữ trắng bên trong chữ V và các vòng tròn)
    arr_trans = arr.copy()
    arr_trans[visited, 3] = 0
    # Làm sạch nhẹ các pixel trắng bên trong hình (đỡ ố JPEG)
    inner_near_white = (~visited) & (dist <= 22.0)
    arr_trans[inner_near_white, 0] = 255
    arr_trans[inner_near_white, 1] = 255
    arr_trans[inner_near_white, 2] = 255

    # Cắt gọn theo bounding box thực của logo
    ys, xs = np.where(arr_trans[:, :, 3] > 20)
    crop_trans = Image.fromarray(arr_trans[ys.min():ys.max() + 1, xs.min():xs.max() + 1])

    # Đặt vào khung vuông có viền thoáng 4%
    side = int(max(crop_trans.width, crop_trans.height) * 1.08)
    sq_trans = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    sq_trans.alpha_composite(
        crop_trans,
        ((side - crop_trans.width) // 2, (side - crop_trans.height) // 2),
    )

    # Upscale chất lượng cao lên 1000x1000 + làm nét nhẹ
    sq_trans = sq_trans.resize((1000, 1000), Image.LANCZOS)
    r_ch, g_ch, b_ch, a_ch = sq_trans.split()
    rgb_sharp = Image.merge("RGB", (r_ch, g_ch, b_ch)).filter(
        ImageFilter.UnsharpMask(radius=1.2, percent=95, threshold=4)
    )
    sq_trans = Image.merge("RGBA", (*rgb_sharp.split(), a_ch))

    out_trans = os.path.join(OUT_DIR, "logo_lop_hoa_thay_thanh_transparent.png")
    sq_trans.save(out_trans, dpi=(300, 300))

    sq_white = Image.new("RGB", (1000, 1000), (255, 255, 255))
    sq_white.paste(sq_trans, (0, 0), sq_trans)
    out_white = os.path.join(OUT_DIR, "logo_lop_hoa_thay_thanh.png")
    sq_white.save(out_white, dpi=(300, 300))

    print("Saved official logo:", out_white)
    print("Saved official transparent logo:", out_trans)


if __name__ == "__main__":
    process_official_logo()
