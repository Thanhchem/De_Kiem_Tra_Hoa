# -*- coding: utf-8 -*-
import os
import subprocess
import pymupdf

IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn8"
os.makedirs(IMG_DIR, exist_ok=True)

TEX_PATH = os.path.join(IMG_DIR, "so_do_don_bay_xa_beng.tex")
PDF_PATH = os.path.join(IMG_DIR, "so_do_don_bay_xa_beng.pdf")
PNG_PATH = os.path.join(IMG_DIR, "so_do_don_bay_xa_beng.png")

tikz_code = r"""\documentclass[tikz,border=10pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath,amssymb}
\usepackage{times}
\usetikzlibrary{arrows.meta,patterns,calc}

\begin{document}
\begin{tikzpicture}[
    >=Stealth,
    font=\normalsize,
    force/.style={->, line width=1.6pt, color=#1},
    dim/.style={<->, line width=0.8pt, color=black!75}
]
    % Mặt đất nằm ngang (dưới chân điểm tựa)
    \draw[line width=1.0pt] (-2.2, -2.3) -- (13.6, -2.3);
    \fill[pattern=north east lines, pattern color=gray!60] (-2.2, -2.3) rectangle (13.6, -2.58);

    % Tọa độ O1, O, O2 (thanh dài 12 đơn vị: OO1 = 2.4 -> 0,3 m; OO2 = 9.6 -> 1,2 m)
    \coordinate (O1) at (0, 0);
    \coordinate (O)  at (2.4, 0);
    \coordinate (O2) at (12.0, 0);

    % Điểm tựa O (khối kê tam giác đứng trên mặt đất)
    \draw[fill=gray!22, line width=1.1pt] (O) -- (1.75, -2.3) -- (3.05, -2.3) -- cycle;

    % Thanh xà beng
    \draw[line width=4.2pt, color=blue!55!black, line cap=round] (O1) -- (O2);

    % Các điểm O1, O, O2
    \fill[black] (O1) circle (2.8pt);
    \fill[black] (O)  circle (2.8pt);
    \fill[black] (O2) circle (2.8pt);

    % Nhãn điểm đặt
    \node[above left=4pt] at (O1) {$\mathbf{O_1}$};
    \node[above=5pt] at (O) {$\mathbf{O}$ (Điểm tựa)};
    \node[above right=4pt] at (O2) {$\mathbf{O_2}$};

    % Vectơ lực F1 tại O1 (lực cản / trọng lượng tảng đá hướng xuống)
    \draw[force={red!80!black}] (O1) -- (0, -2.05)
        node[midway, left=5pt, align=right] {$\vec{F}_1$\\[-2pt]{\small($1\,200\text{ N}$)}};

    % Kí hiệu vuông góc tại O1
    \draw[line width=0.7pt] (0, -0.32) -- (0.32, -0.32) -- (0.32, 0);

    % Vectơ lực F2 tại O2 (lực người công nhân tác dụng hướng xuống)
    \draw[force={green!50!black}] (O2) -- (12.0, -1.45)
        node[midway, right=5pt, align=left] {$\vec{F}_2$\\[-2pt]{\small($300\text{ N}$)}};

    % Kí hiệu vuông góc tại O2
    \draw[line width=0.7pt] (12.0, -0.32) -- (11.68, -0.32) -- (11.68, 0);

    % Đường gióng kích thước phía trên
    \draw[dashed, color=gray!80] (0, 0.15) -- (0, 2.25);
    \draw[dashed, color=gray!80] (2.4, 0.80) -- (2.4, 1.50);
    \draw[dashed, color=gray!80] (12.0, 0.15) -- (12.0, 2.25);

    % Kích thước OO1 và OO2
    \draw[dim] (0, 1.25) -- (2.4, 1.25) node[midway, above=2pt] {\small $OO_1 = 0{,}3\text{ m}$};
    \draw[dim] (2.4, 1.25) -- (12.0, 1.25) node[midway, fill=white, inner sep=3pt] {$OO_2 = 1{,}2\text{ m}$};

    % Tổng chiều dài xà beng
    \draw[dim] (0, 2.10) -- (12.0, 2.10) node[midway, fill=white, inner sep=3pt] {$l = O_1O_2 = 1{,}5\text{ m}$};
\end{tikzpicture}
\end{document}
"""

with open(TEX_PATH, "w", encoding="utf-8") as f:
    f.write(tikz_code)

res = subprocess.run(
    ["pdflatex", "-interaction=nonstopmode", "-output-directory", IMG_DIR, TEX_PATH],
    capture_output=True, text=True, encoding="utf-8", errors="replace"
)
if res.returncode != 0:
    print("PDFLATEX ERROR:\n", res.stdout[-2000:], res.stderr)
    raise RuntimeError("pdflatex failed")

# Render PDF to crisp 300 DPI PNG
doc = pymupdf.open(PDF_PATH)
page = doc[0]
pix = page.get_pixmap(dpi=300)
pix.save(PNG_PATH)
doc.close()

# Cleanup aux/log
for ext in (".aux", ".log"):
    p = os.path.join(IMG_DIR, "so_do_don_bay_xa_beng" + ext)
    if os.path.exists(p):
        os.remove(p)

print("Generated diagram successfully:", PNG_PATH)
