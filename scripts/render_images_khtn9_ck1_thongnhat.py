# -*- coding: utf-8 -*-
r"""
Vẽ 3 hình minh hoạ vector sắc nét (TikZ + pdflatex + PyMuPDF 300 DPI)
cho Hướng dẫn ôn tập CK1 KHTN 9 – THCS Thống Nhất:
1. so_do_truyen_dat_ttdt.png    : Sơ đồ truyền đạt thông tin di truyền (Câu 12 Sinh học)
2. ba_loai_rna.png              : Minh hoạ 3 loại RNA (a) mRNA, b) tRNA, c) rRNA (Bài 38)
3. ma_di_truyen_polypeptide.png : Sơ đồ mRNA -> chuỗi polypeptide (Bài 40)
"""

import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_ck1_thongnhat"
os.makedirs(OUT_DIR, exist_ok=True)


def compile_tikz_to_png(name, tikz_body, dpi=300):
    tex = r"""\documentclass[border=6pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{times}
\usepackage{tikz}
\usetikzlibrary{arrows.meta, positioning, shapes.geometric, decorations.pathmorphing}
\definecolor{cBlue}{RGB}{21,101,192}
\definecolor{cBlueBg}{RGB}{227,242,253}
\definecolor{cGreen}{RGB}{46,125,50}
\definecolor{cGreenBg}{RGB}{232,245,233}
\definecolor{cOrange}{RGB}{230,81,0}
\definecolor{cOrangeBg}{RGB}{255,243,224}
\definecolor{cPurple}{RGB}{106,27,154}
\definecolor{cPurpleBg}{RGB}{243,229,245}
\definecolor{cRed}{RGB}{198,40,40}
\definecolor{cNavy}{RGB}{27,54,93}
\begin{document}
""" + tikz_body + "\n\\end{document}\n"

    tex_path = os.path.join(OUT_DIR, name + ".tex")
    pdf_path = os.path.join(OUT_DIR, name + ".pdf")
    png_path = os.path.join(OUT_DIR, name + ".png")
    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(tex)

    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", f"-output-directory={OUT_DIR}", tex_path],
        cwd=OUT_DIR, capture_output=True,
    )
    if not os.path.exists(pdf_path):
        raise RuntimeError(f"TikZ compile error for {name}:\n" + res.stdout.decode("latin-1", errors="ignore")[-1500:])

    doc = pymupdf.open(pdf_path)
    pix = doc[0].get_pixmap(dpi=dpi, alpha=False)
    pix.save(png_path)
    doc.close()

    for ext in [".aux", ".log", ".pdf", ".tex"]:
        p = os.path.join(OUT_DIR, name + ext)
        if os.path.exists(p):
            os.remove(p)
    return png_path


TIKZ_CENTRAL_DOGMA = r"""
\begin{tikzpicture}[
  box/.style 2 args={draw=#1, fill=#2, rounded corners=4pt, line width=1.4pt,
              minimum width=2.0cm, minimum height=0.95cm, font=\bfseries\large},
  arr/.style={-{Stealth[length=7pt,width=5pt]}, line width=1.4pt, color=cNavy}
]
  \node[box={cBlue}{cBlueBg}, text=cBlue] (dna) at (0,0) {DNA};
  \node[box={cGreen}{cGreenBg}, text=cGreen] (rna) at (4.2,0) {RNA};
  \node[box={cOrange}{cOrangeBg}, text=cOrange] (pro) at (8.4,0) {Protein};

  % Vòng tròn (1) tái bản DNA bên trái
  \draw[arr] ([yshift=-4pt]dna.west) arc[start angle=-25, end angle=-335, radius=0.9cm];
  \node[font=\bfseries\large, text=cRed] at (-3.15, 0) {(1)};

  % (2) DNA -> RNA
  \draw[arr] ([yshift=5pt]dna.east) -- ([yshift=5pt]rna.west)
        node[midway, above=3pt, font=\bfseries\large, text=cRed] {(2)};
  % (3) RNA -> DNA
  \draw[arr] ([yshift=-5pt]rna.west) -- ([yshift=-5pt]dna.east)
        node[midway, below=3pt, font=\bfseries\large, text=cRed] {(3)};
  % (4) RNA -> Protein
  \draw[arr] (rna.east) -- (pro.west)
        node[midway, above=3pt, font=\bfseries\large, text=cRed] {(4)};
\end{tikzpicture}
"""

TIKZ_THREE_RNAS = r"""
\begin{tikzpicture}[line cap=round]
  % a) mRNA
  \begin{scope}[xshift=0cm]
    \draw[cBlue, line width=2pt] (0,0.6) -- (0,3.8);
    \foreach \y in {0.8,1.05,...,3.65} {
      \draw[cBlue, line width=1.2pt] (0,\y) -- (0.55,\y);
    }
    \node[font=\bfseries] at (0.25, 0.05) {a) mRNA};
  \end{scope}

  % b) tRNA (hình chạc ba)
  \begin{scope}[xshift=4.2cm]
    \draw[cGreen, line width=1.6pt] (-0.25,2.5) -- (-0.25,3.7);
    \draw[cGreen, line width=1.6pt] (0.25,2.5) -- (0.25,3.45);
    \foreach \y in {2.7,2.95,3.2,3.45} {
      \draw[cGreen!65, line width=0.9pt] (-0.25,\y) -- (0.25,\y);
    }
    \filldraw[fill=cRed!15, draw=cRed, line width=1pt] (-0.25,3.88) circle (0.17);
    % 3 thùy
    \draw[cGreen, line width=1.6pt] (-0.25,2.5) -- (-0.65,2.2) arc[start angle=30, end angle=330, radius=0.46] -- (-0.25,1.45);
    \draw[cGreen, line width=1.6pt] (0.25,2.5) -- (0.65,2.2) arc[start angle=150, end angle=-150, radius=0.46] -- (0.25,1.45);
    \draw[cGreen, line width=1.6pt] (-0.25,1.45) arc[start angle=125, end angle=415, radius=0.46];
    \node[font=\bfseries] at (0, 0.05) {b) tRNA};
  \end{scope}

  % c) rRNA (mạch đơn xoắn cục bộ)
  \begin{scope}[xshift=8.6cm]
    \draw[cPurple, line width=1.6pt]
      (-1.0,2.8) arc[start angle=210, end angle=30, radius=0.55]
      -- (0.95,2.45) arc[start angle=100, end angle=-90, radius=0.45]
      -- (-0.1,1.55) arc[start angle=70, end angle=-220, radius=0.52];
    \foreach \t in {0.0,0.22,0.44,0.66} {
      \draw[cPurple!60, line width=0.9pt] (-0.05+\t*1.1, 3.05-\t*0.6) -- (-0.25+\t*1.1, 2.35-\t*0.6);
    }
    \node[font=\bfseries] at (0, 0.05) {c) rRNA};
  \end{scope}
\end{tikzpicture}
"""

TIKZ_CODON_POLY = r"""
\begin{tikzpicture}[
  aa/.style 2 args={draw=#1, fill=#2, rounded corners=4pt, line width=1.2pt,
             minimum width=2.1cm, minimum height=0.72cm, font=\bfseries\normalsize, text=#1},
  arr/.style={-{Stealth[length=6pt,width=4.5pt]}, line width=1.1pt, color=black!65}
]
  \node[font=\bfseries, text=cBlue] at (0.3, 2.65) {mRNA};
  \node[font=\bfseries] at (-0.3, 2.2) {5'};
  \node[font=\bfseries] at (11.5, 2.2) {3'};
  \draw[cBlue, line width=2.2pt] (0,2.2) -- (11.2,2.2);

  \foreach \x/\bA/\bB/\bC/\aaname/\col/\bg in {
    1.4/A/A/A/Lysine/cBlue/cBlueBg,
    4.2/U/A/U/Tyrosine/cGreen/cGreenBg,
    7.0/G/G/U/Glycine/cOrange/cOrangeBg,
    9.8/C/G/U/Arginine/cPurple/cPurpleBg%
  } {
    \draw[\col, line width=1.3pt] (\x-0.55, 2.2) -- (\x-0.55, 1.72) node[below=-1pt, font=\bfseries\small, text=black] {\bA};
    \draw[\col, line width=1.3pt] (\x,      2.2) -- (\x,      1.72) node[below=-1pt, font=\bfseries\small, text=black] {\bB};
    \draw[\col, line width=1.3pt] (\x+0.55, 2.2) -- (\x+0.55, 1.72) node[below=-1pt, font=\bfseries\small, text=black] {\bC};
    \draw[arr] (\x, 1.25) -- (\x, 0.52);
    \node[aa={\col}{\bg}] at (\x, 0.1) {\aaname};
  }

  % Liên kết peptide
  \draw[cRed, line width=1.6pt, dashed] (2.5, 0.1) -- (3.1, 0.1);
  \draw[cRed, line width=1.6pt, dashed] (5.3, 0.1) -- (5.9, 0.1);
  \draw[cRed, line width=1.6pt, dashed] (8.1, 0.1) -- (8.7, 0.1);

  \node[font=\itshape\small] at (5.6, -0.68)
    {Mã di truyền trên mRNA quy định trình tự các amino acid trên chuỗi polypeptide (nét đứt: liên kết peptide)};
\end{tikzpicture}
"""


if __name__ == "__main__":
    print("[OK]", compile_tikz_to_png("so_do_truyen_dat_ttdt", TIKZ_CENTRAL_DOGMA))
    print("[OK]", compile_tikz_to_png("ba_loai_rna", TIKZ_THREE_RNAS))
    print("[OK]", compile_tikz_to_png("ma_di_truyen_polypeptide", TIKZ_CODON_POLY))
