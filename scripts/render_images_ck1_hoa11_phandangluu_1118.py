# -*- coding: utf-8 -*-
"""
Vẽ hình minh họa sắc nét (300 DPI qua LaTeX TikZ/chemfig + pymupdf) cho:
Đề kiểm tra Cuối kì I - Môn Hóa học 11 - Trường THPT Phan Đăng Lưu - Mã đề 1118
1. cau4_p3_khung_phan_tu_X.png : Công thức khung phân tử của X (propan-1-ol)
2. cau3_p4_pho_ms_acetone.png  : Phổ MS của acetone
3. cau2_p4_ctct_c4h10.png      : Công thức cấu tạo đầy đủ của 2 đồng phân C4H10 (Bản GV)
"""

import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_ck1_hoa11_phandangluu_1118"
WORK_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\fb4908b3-3379-4937-a8e4-5a11443dff92\scratch\tex_figs_pdl1118"
os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(WORK_DIR, exist_ok=True)

TEX_KHUNG_X = r"""\documentclass[border=6pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{chemfig}
\begin{document}
\setchemfig{atom sep=2.2em, bond style={line width=1.0pt}}
\Large\chemfig{-[:-30]-[:30]-[:-30]OH}
\end{document}
"""

TEX_MS_ACETONE = r"""\documentclass[border=6pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath}
\usepackage{tikz}
\begin{document}
\begin{tikzpicture}[xscale=0.18, yscale=0.058, font=\small]
  % Tiêu đề
  \node[font=\bfseries] at (35, 108) {Phổ MS của acetone};

  % Khung đồ thị
  \draw[line width=0.8pt] (10, 0) rectangle (60, 102);

  % Vạch chia nhỏ trục hoành (10 -> 60, bước 1)
  \foreach \x in {10,11,...,60} {
    \draw[line width=0.45pt] (\x, 0) -- (\x, -1.6);
  }
  % Vạch chia chính trục hoành
  \foreach \x in {10,20,30,40,50,60} {
    \draw[line width=0.8pt] (\x, 0) -- (\x, -3.4);
    \node[below, yshift=-3pt] at (\x, -3.4) {\x};
  }
  \node[below, yshift=-18pt] at (35, -3.4) {m/z};

  % Vạch chia nhỏ trục tung (0 -> 100, bước 5)
  \foreach \y in {0,5,...,100} {
    \draw[line width=0.45pt] (10, \y) -- (9.35, \y);
  }
  % Vạch chia chính trục tung
  \draw[line width=0.8pt] (10, 0) -- (8.7, 0);
  \node[left, xshift=-2pt] at (8.7, 0) {0.0};
  \foreach \y in {20,40,60,80,100} {
    \draw[line width=0.8pt] (10, \y) -- (8.7, \y);
    \node[left, xshift=-2pt] at (8.7, \y) {\y};
  }
  % Nhãn trục tung
  \node[rotate=90, anchor=center, yshift=32pt] at (8.7, 50) {Cường độ tương đối (\%)};

  % Các peak phổ MS của acetone (m/z / cường độ %)
  \foreach \mz/\inten in {
    13/1.5, 14/4.0, 15/13.0,
    26/4.8, 27/7.5, 28/2.0, 29/3.5,
    37/1.8, 38/2.4, 39/5.0, 40/1.6, 41/2.6, 42/11.5, 43/100.0, 44/2.6,
    57/1.2, 58/26.5, 59/1.0
  } {
    \draw[line width=0.85pt] (\mz, 0) -- (\mz, \inten);
  }

  % Nhãn các peak chính khớp đề gốc
  \node[above, yshift=2pt] at (15, 13.0) {15};
  \node[above, yshift=2pt] at (27, 7.5) {27};
  \node[above, yshift=2pt] at (41.3, 12.0) {42};
  \node[right, xshift=3pt] at (43, 95.5) {43};
  \node[above, yshift=2pt] at (57.2, 27.0) {58};
\end{tikzpicture}
\end{document}
"""

TEX_CTCT_C4H10 = r"""\documentclass[border=8pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{xcolor}
\usepackage{chemfig}
\definecolor{solBlue}{HTML}{1565C0}
\begin{document}
\setchemfig{atom sep=1.9em, bond style={line width=0.8pt}}
\begin{tabular}{c@{\hspace{1.4cm}}c}
\chemfig{H-C(-[2]H)(-[6]H)-C(-[2]H)(-[6]H)-C(-[2]H)(-[6]H)-C(-[2]H)(-[6]H)-H}
&
\chemfig{H-C(-[2]H)(-[6]H)-[,1.35]C(-[2]H)(-[6,1.75]C(-[4]H)(-[0]H)(-[6]H))-[,1.35]C(-[2]H)(-[6]H)-H}
\\[12pt]
{\small\itshape\color{solBlue}(1) Butane (mạch không nhánh)}
&
{\small\itshape\color{solBlue}(2) Isobutane / 2-methylpropane (mạch nhánh)}
\end{tabular}
\end{document}
"""


def compile_to_png(name: str, tex_code: str, dpi: int = 300):
    tex_path = os.path.join(WORK_DIR, f"{name}.tex")
    pdf_path = os.path.join(WORK_DIR, f"{name}.pdf")
    png_path = os.path.join(OUT_DIR, f"{name}.png")

    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(tex_code)

    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", "-output-directory", WORK_DIR, tex_path],
        capture_output=True, text=True
    )
    if res.returncode != 0 or not os.path.exists(pdf_path):
        print(f"ERROR compiling {name}:")
        print(res.stdout[-1500:])
        raise RuntimeError(f"pdflatex failed for {name}")

    doc = pymupdf.open(pdf_path)
    page = doc[0]
    mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    pix.save(png_path)
    doc.close()
    print(f"OK -> {png_path} ({pix.width}x{pix.height})")


if __name__ == "__main__":
    compile_to_png("cau4_p3_khung_phan_tu_X", TEX_KHUNG_X)
    compile_to_png("cau3_p4_pho_ms_acetone", TEX_MS_ACETONE)
    compile_to_png("cau2_p4_ctct_c4h10", TEX_CTCT_C4H10)
