# -*- coding: utf-8 -*-
r"""
Vẽ lại hình minh họa Câu 12 (KHTN 2 - Vật lí): "Tháo lắp bu lông bằng cờ lê"
(UBND Phường Kim Long - Trường THCS Kim Long - Hướng dẫn ôn tập CK1 KHTN 8)
Xuất PDF vector + PNG 300 DPI sắc nét vào San_Pham/images_khtn8_ck1_kimlong/
"""

import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn8_ck1_kimlong"
os.makedirs(OUT_DIR, exist_ok=True)

TEX_PATH = os.path.join(OUT_DIR, "cau12_co_le_bu_long.tex")
PDF_PATH = os.path.join(OUT_DIR, "cau12_co_le_bu_long.pdf")
PNG_PATH = os.path.join(OUT_DIR, "cau12_co_le_bu_long.png")

TIKZ_CODE = r"""\documentclass[tikz,border=4pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
\usetikzlibrary{arrows.meta,calc,shapes.geometric}

\begin{document}
\begin{tikzpicture}[>=Stealth, line join=round, line cap=round]

% --- Cờ lê nằm ngang ---
% Phần thân cán cờ lê
\fill[gray!18] (0.5, -0.32) rectangle (6.2, 0.32);
\draw[line width=1.1pt, black] (0.5, 0.32) -- (6.1, 0.32);
\draw[line width=1.1pt, black] (0.5, -0.32) -- (6.1, -0.32);
% Đầu tròn trái của cán
\fill[gray!18] (0.5, 0) circle (0.32);
\draw[line width=1.1pt, black] (0.5, 0.32) arc (90:270:0.32);
% Rãnh lõm giữa cán cờ lê
\draw[line width=0.65pt, gray!75] (1.3, -0.14) rectangle (5.7, 0.14);

% Đầu miệng cờ lê (bên phải)
\begin{scope}[shift={(6.85, 0)}]
  \fill[gray!22]
    (-0.85, 0.32)
    .. controls (-0.6, 0.72) and (0.15, 0.92) .. (0.72, 0.72)
    .. controls (1.02, 0.60) and (1.12, 0.44) .. (0.98, 0.34)
    -- (0.35, 0.34)
    -- (0.05, 0.18)
    -- (0.05, -0.18)
    -- (0.35, -0.34)
    -- (0.98, -0.34)
    .. controls (1.12, -0.44) and (1.02, -0.60) .. (0.72, -0.72)
    .. controls (0.15, -0.92) and (-0.6, -0.72) .. (-0.85, -0.32)
    -- cycle;
  \draw[line width=1.1pt, black]
    (-0.85, 0.32)
    .. controls (-0.6, 0.72) and (0.15, 0.92) .. (0.72, 0.72)
    .. controls (1.02, 0.60) and (1.12, 0.44) .. (0.98, 0.34)
    -- (0.35, 0.34)
    -- (0.05, 0.18)
    -- (0.05, -0.18)
    -- (0.35, -0.34)
    -- (0.98, -0.34)
    .. controls (1.12, -0.44) and (1.02, -0.60) .. (0.72, -0.72)
    .. controls (0.15, -0.92) and (-0.6, -0.72) .. (-0.85, -0.32);

  % Đai ốc / đầu bu lông lục giác nằm trong miệng cờ lê
  \node[regular polygon, regular polygon sides=6, minimum size=0.72cm,
        draw=black, line width=1.0pt, fill=gray!38] (nut) at (0.48, 0) {};
  \draw[line width=0.8pt, black, fill=gray!12] (0.48, 0) circle (0.17);
  \fill[black] (0.48, 0) circle (0.04);
\end{scope}

% --- Bàn tay nắm cán cờ lê (đơn giản, rõ nét kiểu SGK) ---
% Cổ tay kéo dài sang trái
\fill[white] (-0.25, -0.42) rectangle (0.95, 0.44);
\draw[line width=0.95pt, black] (-0.25, 0.44) -- (0.95, 0.44);
\draw[line width=0.95pt, black] (-0.25, -0.42) -- (0.95, -0.42);
% Mu bàn tay và các ngón nắm quanh cán
\fill[white]
  (0.85, 0.44) .. controls (1.25, 0.56) and (2.25, 0.54) .. (2.68, 0.42)
  .. controls (2.82, 0.36) and (2.85, 0.18) .. (2.78, 0.0)
  .. controls (2.85, -0.22) and (2.78, -0.46) .. (2.55, -0.52)
  .. controls (2.15, -0.58) and (1.30, -0.55) .. (0.85, -0.42) -- cycle;
\draw[line width=0.95pt, black]
  (0.85, 0.44) .. controls (1.25, 0.56) and (2.25, 0.54) .. (2.68, 0.42)
  .. controls (2.82, 0.36) and (2.85, 0.18) .. (2.78, 0.0)
  .. controls (2.85, -0.22) and (2.78, -0.46) .. (2.55, -0.52)
  .. controls (2.15, -0.58) and (1.30, -0.55) .. (0.85, -0.42);

% Các đốt ngón tay nắm cán
\draw[line width=0.8pt, black] (1.55, 0.46) .. controls (1.48, 0.15) and (1.50, -0.15) .. (1.58, -0.46);
\draw[line width=0.8pt, black] (1.96, 0.48) .. controls (1.90, 0.15) and (1.92, -0.15) .. (1.98, -0.48);
\draw[line width=0.8pt, black] (2.36, 0.46) .. controls (2.31, 0.15) and (2.33, -0.15) .. (2.38, -0.48);
% Ngón cái vòng trên cán
\draw[line width=0.85pt, black, fill=white]
  (1.05, 0.25) .. controls (1.35, 0.34) and (1.85, 0.28) .. (2.05, 0.14)
  .. controls (2.12, 0.06) and (2.05, -0.06) .. (1.85, -0.06)
  .. controls (1.55, -0.05) and (1.25, 0.0) .. (1.05, 0.06);

% --- Mũi tên lực F hướng lên ---
\draw[line width=1.4pt, dashed, -{Stealth[length=7pt,width=5pt]}, black]
  (2.15, -1.55) -- (2.15, -0.48);
\node[right, font=\fontsize{12}{14}\selectfont] at (2.25, -1.10) {$\vec{F}$};

% Chữ b)
\node[font=\fontsize{12}{14}\selectfont] at (3.95, -0.98) {b)};

% Chú thích bên dưới (như ảnh gốc)
\node[font=\fontsize{11}{13}\selectfont\bfseries] at (3.75, -2.05) {$\blacktriangle$ Tháo lắp bu lông bằng cờ lê};

\end{tikzpicture}
\end{document}
"""

with open(TEX_PATH, "w", encoding="utf-8") as f:
    f.write(TIKZ_CODE)

res = subprocess.run(
    ["pdflatex", "-interaction=nonstopmode", f"-output-directory={OUT_DIR}", TEX_PATH],
    cwd=OUT_DIR, capture_output=True
)
if not os.path.exists(PDF_PATH):
    print("PDFLATEX ERROR:")
    print(res.stdout.decode("latin-1", errors="ignore")[-2000:])
    raise SystemExit(1)

for ext in [".aux", ".log"]:
    p = os.path.join(OUT_DIR, "cau12_co_le_bu_long" + ext)
    if os.path.exists(p):
        os.remove(p)

doc = pymupdf.open(PDF_PATH)
pix = doc[0].get_pixmap(dpi=300, alpha=False)
pix.save(PNG_PATH)
doc.close()
print(f"Rendered OK: {PNG_PATH} ({pix.width}x{pix.height})")
