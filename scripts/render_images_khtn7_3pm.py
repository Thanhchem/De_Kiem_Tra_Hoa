# -*- coding: utf-8 -*-
"""
Dựng 4 hình vẽ vector TikZ -> PNG 300 DPI sắc nét cho:
ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I NĂM HỌC 2026–2027
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7 (ĐỦ 3 PHÂN MÔN)
"""

import os
import sys
import subprocess
import tempfile
import shutil
import pymupdf

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn7_3pm"
os.makedirs(OUT_DIR, exist_ok=True)

PREAMBLE = r"""\documentclass[tikz,border=4pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
\usetikzlibrary{arrows.meta}
\definecolor{myBlue}{RGB}{21,101,192}
\definecolor{myRed}{RGB}{198,40,40}
\definecolor{myGreen}{RGB}{46,125,50}
\definecolor{caBg}{RGB}{227,242,253}
\begin{document}
\selectlanguage{vietnamese}
"""

FIGURES = {}

# 1. Ô nguyên tố Calcium (Hóa học - Tự luận Câu 3)
FIGURES["hoa_o_calcium"] = r"""
\begin{tikzpicture}
  \draw[line width=1.4pt, fill=caBg, draw=myBlue!85!black, rounded corners=3pt] (0,0) rectangle (2.6,3.1);
  \node[font=\bfseries\large, myBlue!90!black] at (1.3,2.68) {20};
  \node[font=\bfseries\Huge, myRed] at (1.3,1.72) {Ca};
  \node[font=\bfseries\normalsize] at (1.3,0.92) {Calcium};
  \node[font=\bfseries\large] at (1.3,0.38) {40};
\end{tikzpicture}
"""

# 2. Năng lượng - Trắc nghiệm trả lời ngắn Câu 1: O(0,0)->A(2,24)->B(3,24)->C(5,60)
FIGURES["nl_tln_cau1_dothi"] = r"""
\begin{tikzpicture}[scale=1.0]
  % Grid lines (light)
  \foreach \x in {1,2,3,4,5} {
    \draw[gray!28, thin] (\x,0) -- (\x,3.8);
  }
  \foreach \y in {0.6,1.2,1.8,2.4,3.0,3.6} {
    \draw[gray!28, thin] (0,\y) -- (5.4,\y);
  }
  % Axes
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (5.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,4.2) node[right=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  % Ticks
  \foreach \x in {1,2,3,4,5} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\small] {\x};
  }
  \node[below left, font=\small] at (0,0) {$0$};
  \foreach \y/\lbl in {0.6/10, 1.2/20, 1.8/30, 2.4/40, 3.0/50, 3.6/60} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\small] {\lbl};
  }
  % Dashed guides for A(2,24 -> y=1.44), B(3,24), C(5,60 -> y=3.6)
  \draw[dashed, gray!80] (2,0) -- (2,1.44) -- (0,1.44);
  \draw[dashed, gray!80] (3,0) -- (3,1.44);
  \draw[dashed, gray!80] (5,0) -- (5,3.6) -- (0,3.6);
  % Curve
  \draw[very thick, myBlue] (0,0) -- (2,1.44) -- (3,1.44) -- (5,3.6);
  \fill[myBlue] (0,0) circle (2pt) (2,1.44) circle (2.3pt) (3,1.44) circle (2.3pt) (5,3.6) circle (2.3pt);
  \node[above left, font=\footnotesize\bfseries] at (2.15,1.50) {$A(2\text{h};\, 24\text{km})$};
  \node[below right, font=\footnotesize\bfseries] at (3.0,1.40) {$B(3\text{h};\, 24\text{km})$};
  \node[above left, font=\footnotesize\bfseries] at (5.15,3.65) {$C(5\text{h};\, 60\text{km})$};
\end{tikzpicture}
"""

# 3. Năng lượng - Tự luận Bài 2: Học sinh đi xe đạp (0,0)->(10s, 50m)
FIGURES["nl_tl_bai2_dothi"] = r"""
\begin{tikzpicture}[scale=1.0]
  % Axes
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (5.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (s)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,5.6) node[left=2pt, font=\small\bfseries] {$s\text{ (m)}$};
  % Ticks: 1 unit x = 2 s; 1 unit y = 10 m
  \foreach \x/\lbl in {1/2, 2/4, 3/6, 4/8, 5/10} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\small] {\lbl};
  }
  \node[below left, font=\small] at (0,0) {$O$};
  \foreach \y/\lbl in {1/10, 2/20, 3/30, 4/40, 5/50} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\small] {\lbl};
  }
  % Guide lines
  \foreach \i in {1,2,3,4,5} {
    \draw[dashed, gray!75] (\i,0) -- (\i,\i) -- (0,\i);
  }
  % Line
  \draw[very thick, myBlue] (0,0) -- (5,5);
  \foreach \i in {0,1,2,3,4,5} {
    \fill[myBlue] (\i,\i) circle (2pt);
  }
\end{tikzpicture}
"""

# 4. Năng lượng - Tự luận Bài 3: Ô tô (0,0)->(2h,40km)->(4h,40km)->(6h,120km)
FIGURES["nl_tl_bai3_dothi"] = r"""
\begin{tikzpicture}[scale=1.0]
  % Axes
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (6.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,4.1) node[right=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  % Ticks: 2 units = 2 h; 1.1 unit y = 40 km
  \foreach \x/\lbl in {2/2, 4/4, 6/6} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\small] {\lbl};
  }
  \node[below left, font=\small] at (0,0) {$0$};
  \foreach \y/\lbl in {1.1/40, 2.2/80, 3.3/120} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\small] {\lbl};
  }
  % Guides
  \draw[dashed, gray!75] (2,0) -- (2,1.1) -- (0,1.1);
  \draw[dashed, gray!75] (4,0) -- (4,1.1);
  \draw[dashed, gray!75] (6,0) -- (6,3.3) -- (0,3.3);
  % Curve
  \draw[very thick, myBlue] (0,0) -- (2,1.1) -- (4,1.1) -- (6,3.3);
  \fill[myBlue] (0,0) circle (2.2pt) (2,1.1) circle (2.4pt) (4,1.1) circle (2.4pt) (6,3.3) circle (2.4pt);
\end{tikzpicture}
"""


def compile_figure(name, body):
    tmp = tempfile.mkdtemp(prefix=f"tikz_{name}_")
    try:
        tex_path = os.path.join(tmp, f"{name}.tex")
        pdf_path = os.path.join(tmp, f"{name}.pdf")
        with open(tex_path, "w", encoding="utf-8") as f:
            f.write(PREAMBLE + body + "\n\\end{document}\n")
        res = subprocess.run(
            ["pdflatex", "-interaction=nonstopmode", f"{name}.tex"],
            cwd=tmp, capture_output=True
        )
        if not os.path.exists(pdf_path):
            print(f"[ERROR] {name}:", res.stdout.decode("latin-1", errors="ignore")[-800:])
            return False
        doc = pymupdf.open(pdf_path)
        pix = doc[0].get_pixmap(dpi=300, alpha=False)
        out_png = os.path.join(OUT_DIR, f"{name}.png")
        pix.save(out_png)
        doc.close()
        print(f"[OK] {name}.png ({pix.width}x{pix.height})")
        return True
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    ok = sum(compile_figure(k, v) for k, v in FIGURES.items())
    print(f"Done: {ok}/{len(FIGURES)} figures generated in {OUT_DIR}")
