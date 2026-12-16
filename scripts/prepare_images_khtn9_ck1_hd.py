# -*- coding: utf-8 -*-
"""
Trích xuất 3 hình SGK từ PDF gốc (làm sạch nền/viền) & dựng hình quang học TikZ 300 DPI cho:
HƯỚNG DẪN ÔN TẬP KIỂM TRA ĐỊNH KÌ CUỐI KÌ I – MÔN KHOA HỌC TỰ NHIÊN – LỚP 9
"""

import os
import sys
import subprocess
import tempfile
import shutil
import pymupdf
from PIL import Image

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

PDF_SRC = r"C:\Users\Admin\.gemini\antigravity\brain\09a19e88-c812-496f-bccd-b82d14128e70\.user_uploaded\media_1797398406148_6e3f9063.pdf"
OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_ck1_hd"
os.makedirs(OUT_DIR, exist_ok=True)


def extract_and_clean(doc, xref, out_name, crop_bottom_ratio=0.0):
    base = doc.extract_image(xref)
    tmp_path = os.path.join(OUT_DIR, "_tmp_" + out_name)
    with open(tmp_path, "wb") as f:
        f.write(base["image"])
    im = Image.open(tmp_path).convert("RGB")
    w, h = im.size
    if crop_bottom_ratio > 0:
        im = im.crop((0, 0, w, int(h * (1.0 - crop_bottom_ratio))))
    # Clean near-white background to pure white
    px = im.load()
    nw, nh = im.size
    for y in range(nh):
        for x in range(nw):
            r, g, b = px[x, y]
            if r >= 242 and g >= 242 and b >= 242:
                px[x, y] = (255, 255, 255)
    out_path = os.path.join(OUT_DIR, out_name)
    im.save(out_path, dpi=(300, 300))
    os.remove(tmp_path)
    print(f"[EXTRACTED] {out_name} ({nw}x{nh})")


def render_tikz_bai2():
    """Dựng ảnh ảo A'B' qua thấu kính hội tụ: f = 10 cm, d = 7,5 cm -> d' = 30 cm (tỉ lệ thu gọn gọn gàng)."""
    # Scale: 1 cm TikZ = 5 cm thực tế -> f = 2.0, d = 1.5, d' = 6.0 (gọn vừa trang!)
    # h = 0.75 -> h' = h * (d'/d) = 0.75 * 4 = 3.0!
    tex_code = r"""\documentclass[tikz,border=4pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath}
\usetikzlibrary{arrows.meta}
\definecolor{myBlue}{RGB}{21,101,192}
\definecolor{myRed}{RGB}{198,40,40}
\definecolor{myGreen}{RGB}{46,125,50}
\begin{document}
\selectlanguage{vietnamese}
\begin{tikzpicture}[scale=1.05]
  % Optical axis
  \draw[thick] (-6.8,0) -- (3.0,0) node[right, font=\small] {$\Delta$};
  % Converging lens at O(0,0)
  \draw[{Stealth[length=2.4mm]}-{Stealth[length=2.4mm]}, very thick, myBlue] (0,-2.0) -- (0,3.2);
  \node[below right, font=\small\bfseries] at (0,0) {$O$};

  % Focal points F(-2,0), F'(2,0)
  \fill (-2,0) circle (1.8pt) node[below=2pt, font=\small\bfseries] {$F$};
  \fill (2,0) circle (1.8pt) node[below=2pt, font=\small\bfseries] {$F'$};

  % Object AB at x = -1.5, height = 0.75
  \draw[-{Stealth[length=2.2mm]}, very thick, black] (-1.5,0) -- (-1.5,0.75);
  \node[below, font=\small\bfseries] at (-1.5,0) {$A$};
  \node[above left, font=\small\bfseries] at (-1.5,0.75) {$B$};

  % Virtual image A'B' at x = -6.0, height = 3.0 (dashed arrow)
  \draw[-{Stealth[length=2.4mm]}, very thick, dashed, myRed] (-6.0,0) -- (-6.0,3.0);
  \node[below, font=\small\bfseries, myRed] at (-6.0,0) {$A'$};
  \node[above, font=\small\bfseries, myRed] at (-6.0,3.0) {$B'$};

  % Ray 1: B(-1.5, 0.75) -> I(0, 0.75) -> through F'(2,0)
  \draw[-{Stealth[length=2mm]}, thick, myGreen] (-1.5,0.75) -- (-0.65,0.75);
  \draw[thick, myGreen] (-0.65,0.75) -- (0,0.75) node[above right, font=\small\bfseries, black] {$I$};
  \draw[-{Stealth[length=2mm]}, thick, myGreen] (0,0.75) -- (2.6,-0.225);
  % Backward extension of Ray 1 from I(0,0.75) to B'(-6,3)
  \draw[dashed, thick, myGreen] (0,0.75) -- (-6.0,3.0);

  % Ray 2: B(-1.5, 0.75) -> O(0,0) -> straight
  \draw[-{Stealth[length=2mm]}, thick, myBlue] (-1.5,0.75) -- (2.2,-1.1);
  % Backward extension of Ray 2 from B(-1.5,0.75) to B'(-6,3)
  \draw[dashed, thick, myBlue] (-1.5,0.75) -- (-6.0,3.0);

  % Dimension annotations
  \node[font=\footnotesize, gray!70!black] at (1.0,-1.55) {$OF = OF' = f = 10\text{ cm}$};
  \node[font=\footnotesize, gray!70!black] at (-3.5,-1.55) {$OA = 7{,}5\text{ cm};\quad OA' = 30\text{ cm}$};
\end{tikzpicture}
\end{document}
"""
    tmp = tempfile.mkdtemp(prefix="tikz_tkht_")
    try:
        tex_p = os.path.join(tmp, "tkht.tex")
        pdf_p = os.path.join(tmp, "tkht.pdf")
        with open(tex_p, "w", encoding="utf-8") as f:
            f.write(tex_code)
        res = subprocess.run(["pdflatex", "-interaction=nonstopmode", "tkht.tex"], cwd=tmp, capture_output=True)
        if not os.path.exists(pdf_p):
            print("[ERROR] TikZ:", res.stdout.decode("latin-1", errors="ignore")[-800:])
            return
        d = pymupdf.open(pdf_p)
        pix = d[0].get_pixmap(dpi=300, alpha=False)
        out_png = os.path.join(OUT_DIR, "bt_bai2_tkht_ao.png")
        pix.save(out_png)
        d.close()
        print(f"[TIKZ OK] bt_bai2_tkht_ao.png ({pix.width}x{pix.height})")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    doc = pymupdf.open(PDF_SRC)
    extract_and_clean(doc, 23, "cau18_tai_ban_dna.png", crop_bottom_ratio=0.0)
    extract_and_clean(doc, 24, "cau19_hinh_dang_nst.png", crop_bottom_ratio=0.0)
    extract_and_clean(doc, 39, "tl_cau1_dich_ma.png", crop_bottom_ratio=0.055)
    doc.close()
    render_tikz_bai2()
