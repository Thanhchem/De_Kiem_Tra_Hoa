# -*- coding: utf-8 -*-
"""
Render high-DPI clean density bar chart (Câu 11 Phần I) via LaTeX TikZ for:
Đề kiểm tra Cuối kì II - Hóa học 12 - THPT Hai Bà Trưng (TP Huế) - Mã đề 485
"""
import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_hoa12_hbt_485"
os.makedirs(OUT_DIR, exist_ok=True)
WORK_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\7acd8120-e9d9-4f7c-8c7c-333ac442caf4\scratch\tex_figs_hbt485"
os.makedirs(WORK_DIR, exist_ok=True)

TEX_SRC = r"""\documentclass[border=6pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath}
\usepackage{xcolor}
\usepackage{tikz}
\definecolor{barS}{HTML}{1E3A5F}
\definecolor{barD}{HTML}{5C85B5}
\definecolor{gridGray}{HTML}{9E9E9E}
\definecolor{tblHead}{HTML}{F0F4F8}
\begin{document}
\begin{tikzpicture}[xscale=1.05, yscale=0.42, font=\small]
  % Khung ngoài
  \draw[line width=0.6pt, color=gray!60] (-1.9, -2.5) rectangle (11.5, 11.2);

  % Trục tung & đường lưới ngang (0, 2, 4, 6, 8, 10)
  \foreach \y in {2,4,6,8,10} {
    \draw[line width=0.45pt, color=gridGray] (0,\y) -- (11.0,\y);
    \node[left] at (-0.1,\y) {\footnotesize \y};
  }
  \node[above left, inner sep=2pt] at (-0.08, 0.05) {\footnotesize 0};
  \draw[line width=0.75pt] (0,0) -- (0,10.2);
  \draw[line width=0.75pt] (0,0) -- (11.0,0);

  % Nhãn trục tung
  \node[rotate=90, align=center, font=\footnotesize\bfseries] at (-1.25, 5.0) {Khối lượng riêng\\($\mathrm{g/cm^3}$)};

  % Dữ liệu cột (index, tên, giá trị, màu)
  \foreach \i/\el/\val/\col in {
    1/K/0.89/barS,
    2/Ca/1.54/barS,
    3/Sc/3/barD,
    4/Ti/4.5/barD,
    5/V/6/barD,
    6/Cr/7.2/barD,
    7/Mn/7.3/barD,
    8/Fe/7.9/barD,
    9/Co/8.9/barD,
    10/Ni/8.9/barD,
    11/Cu/9/barD%
  } {
    \pgfmathsetmacro{\xleft}{\i - 0.78}
    \pgfmathsetmacro{\xright}{\i - 0.22}
    \pgfmathsetmacro{\xmid}{\i - 0.50}
    \fill[fill=\col] (\xleft, 0) rectangle (\xright, \val);
    \draw[line width=0.4pt, color=black!75] (\xleft, 0) rectangle (\xright, \val);

    % Bảng số liệu phía dưới
    \draw[line width=0.45pt] (\i - 1, 0) rectangle (\i, -1.05);
    \node[font=\footnotesize\bfseries] at (\xmid, -0.525) {\el};
    \draw[line width=0.45pt] (\i - 1, -1.05) rectangle (\i, -2.15);
    \node[font=\footnotesize] at (\xmid, -1.60) {\val};
  }

  % Ô nhãn đơn vị bên trái bảng
  \draw[line width=0.45pt, fill=tblHead] (-1.65, -1.05) rectangle (0, -2.15);
  \node[font=\footnotesize] at (-0.825, -1.60) {($\mathrm{g/cm^3}$)};
  \draw[line width=0.45pt, fill=tblHead] (-1.65, 0) rectangle (0, -1.05);
  \node[font=\footnotesize\bfseries] at (-0.825, -0.525) {Nguyên tố};
\end{tikzpicture}
\end{document}
"""

tex_path = os.path.join(WORK_DIR, "p1_cau11_density.tex")
pdf_path = os.path.join(WORK_DIR, "p1_cau11_density.pdf")
png_path = os.path.join(OUT_DIR, "p1_cau11_density.png")

with open(tex_path, "w", encoding="utf-8") as f:
    f.write(TEX_SRC)

res = subprocess.run(
    ["pdflatex", "-interaction=nonstopmode", "p1_cau11_density.tex"],
    cwd=WORK_DIR,
    capture_output=True,
    text=True,
    encoding="utf-8",
    errors="replace",
)
if res.returncode != 0 or not os.path.exists(pdf_path):
    print(res.stdout[-2000:])
    raise RuntimeError("Failed compiling density chart")

doc = pymupdf.open(pdf_path)
pix = doc[0].get_pixmap(dpi=400, alpha=False)
pix.save(png_path)
doc.close()
print(f"[OK] Rendered {png_path} ({pix.width}x{pix.height})")
