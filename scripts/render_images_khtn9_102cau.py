# -*- coding: utf-8 -*-
"""
Dựng 5 hình vẽ quang học vector TikZ -> PNG 300 DPI sắc nét cho:
ĐỀ CƯƠNG ÔN TẬP CUỐI KÌ I – KHTN 9 – NĂM HỌC 2026–2027 (102 CÂU)
1. cau93_de_dung_tk.png: Hình đề bài Câu 93 (vật AB và ảnh ảo A'B' cùng chiều, lớn hơn)
2. tl_cau91_tkht.png:    Lời giải Câu 91 (TKHT f=12, d=18 -> ảnh thật d'=36, h'=8)
3. tl_cau92_tkpk.png:    Lời giải Câu 92 & Câu 99 (TKPK f=15, d=30 -> ảnh ảo d'=10)
4. tl_cau93_giai_dung_tk.png: Lời giải Câu 93 (dựng lại TKHT, O, F, F')
5. tl_cau98_tkht_ab.png: Lời giải Câu 98 (TKHT f=24: trường hợp a d=36 & b d=12)
"""

import os
import sys
import subprocess
import tempfile
import shutil
import pymupdf

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_102cau"
os.makedirs(OUT_DIR, exist_ok=True)

PREAMBLE = r"""\documentclass[tikz,border=4pt]{standalone}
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
"""

FIGURES = {}

# 1. Hình đề bài Câu 93
FIGURES["cau93_de_dung_tk"] = r"""
\begin{tikzpicture}[scale=1.0]
  \draw[thick] (-5.2,0) -- (3.0,0);
  % Image A'B' dashed on left
  \draw[-{Stealth[length=2.2mm]}, very thick, dashed] (-3.2,0) -- (-3.2,2.1);
  \node[below, font=\small\bfseries] at (-3.2,0) {$A'$};
  \node[above, font=\small\bfseries] at (-3.2,2.1) {$B'$};
  % Object AB solid on right
  \draw[-{Stealth[length=2.2mm]}, very thick] (-0.8,0) -- (-0.8,1.05);
  \node[below, font=\small\bfseries] at (-0.8,0) {$A$};
  \node[above, font=\small\bfseries] at (-0.8,1.05) {$B$};
\end{tikzpicture}
"""

# 2. Lời giải Câu 91: TKHT f=12, d=18 -> d'=36, h=4 -> h'=8 (scale: 1 unit = 6 cm -> f=2, d=3, d'=6; h=0.8 -> h'=1.6)
FIGURES["tl_cau91_tkht"] = r"""
\begin{tikzpicture}[scale=0.95]
  \draw[thick] (-4.0,0) -- (7.0,0) node[right, font=\small] {$\Delta$};
  \draw[{Stealth[length=2.3mm]}-{Stealth[length=2.3mm]}, very thick, myBlue] (0,-2.1) -- (0,1.6);
  \node[below left, font=\small\bfseries] at (0,0) {$O$};
  \fill (-2,0) circle (1.8pt) node[below=2pt, font=\small\bfseries] {$F$};
  \fill (2,0) circle (1.8pt) node[above=2pt, font=\small\bfseries] {$F'$};

  % Object AB at x=-3, h=0.85
  \draw[-{Stealth[length=2.2mm]}, very thick, black] (-3,0) -- (-3,0.85);
  \node[below, font=\small\bfseries] at (-3,0) {$A$};
  \node[above, font=\small\bfseries] at (-3,0.85) {$B$};

  % Real image A'B' at x=6, h'=-1.70
  \draw[-{Stealth[length=2.2mm]}, very thick, myRed] (6,0) -- (6,-1.70);
  \node[above, font=\small\bfseries, myRed] at (6,0) {$A'$};
  \node[below, font=\small\bfseries, myRed] at (6,-1.70) {$B'$};

  % Ray 1: B -> I(0,0.85) -> F'(2,0) -> B'(6,-1.70)
  \draw[-{Stealth[length=1.9mm]}, thick, myGreen] (-3,0.85) -- (-1.4,0.85);
  \draw[thick, myGreen] (-1.4,0.85) -- (0,0.85) node[above right, font=\small\bfseries, black] {$I$};
  \draw[-{Stealth[length=1.9mm]}, thick, myGreen] (0,0.85) -- (6,-1.70);

  % Ray 2: B -> O -> B'
  \draw[-{Stealth[length=1.9mm]}, thick, myBlue] (-3,0.85) -- (6,-1.70);
\end{tikzpicture}
"""

# 3. Lời giải Câu 92 & Câu 99: TKPK f=15, d=30 -> d'=10, h'=h/3 (scale: 1 unit = 10 cm -> f=1.5, d=3, d'=1; h=1.8 -> h'=0.6)
FIGURES["tl_cau92_tkpk"] = r"""
\begin{tikzpicture}[scale=1.05]
  \draw[thick] (-4.0,0) -- (3.0,0) node[right, font=\small] {$\Delta$};
  % Diverging lens arrows (standard V-inward pointing toward center O)
  \draw[very thick, myBlue] (0,-1.2) -- (0,2.2);
  \draw[very thick, myBlue] (-0.20,2.35) -- (0,2.15) -- (0.20,2.35);
  \draw[very thick, myBlue] (-0.20,-1.35) -- (0,-1.15) -- (0.20,-1.35);
  \node[below right, font=\small\bfseries] at (0,0) {$O$};

  \fill (-1.5,0) circle (1.8pt) node[below=2pt, font=\small\bfseries] {$F$};
  \fill (1.5,0) circle (1.8pt) node[below=2pt, font=\small\bfseries] {$F'$};

  % Object AB at x=-3, h=1.5
  \draw[-{Stealth[length=2.2mm]}, very thick, black] (-3,0) -- (-3,1.5);
  \node[below, font=\small\bfseries] at (-3,0) {$A$};
  \node[above, font=\small\bfseries] at (-3,1.5) {$B$};

  % Virtual image A'B' at x=-1, h'=0.5
  \draw[-{Stealth[length=2mm]}, very thick, dashed, myRed] (-1,0) -- (-1,0.5);
  \node[below, font=\small\bfseries, myRed] at (-1,0) {$A'$};
  \node[above=1pt, font=\small\bfseries, myRed] at (-1,0.52) {$B'$};

  % Ray 1: B -> I(0,1.5) -> diverges from F(-1.5,0)
  \draw[-{Stealth[length=1.9mm]}, thick, myGreen] (-3,1.5) -- (-1.4,1.5);
  \draw[thick, myGreen] (-1.4,1.5) -- (0,1.5) node[above left, font=\small\bfseries, black] {$I$};
  \draw[-{Stealth[length=1.9mm]}, thick, myGreen] (0,1.5) -- (1.0,2.5);
  \draw[dashed, thick, myGreen] (-1.5,0) -- (0,1.5);

  % Ray 2: B -> O -> straight
  \draw[-{Stealth[length=1.9mm]}, thick, myBlue] (-3,1.5) -- (2.0,-1.0);
\end{tikzpicture}
"""

# 4. Lời giải Câu 93: Dựng lại TKHT, O, F, F'
# A'(-3.2, 0), B'(-3.2, 2.1); A(-0.8, 0), B(-0.8, 1.05) -> B'B line: y = -0.4375 x + 0.7 -> x_O = 1.6!
# I at (1.6, 1.05). Line B'(-3.2,2.1) to I(1.6,1.05): slope = -1.05/4.8 = -0.21875 -> crosses y=0 at x_F' = 1.6 + 4.8 = 6.4! (Wait scale down slightly so compact)
# Better compact coords: A'(-3.0,0), B'(-3.0,2.0); A(-1.5,0), B(-1.5,1.0) -> line B'B hits axis at O(0,0)!
# Then I(0,1.0), line B'(-3,2) -> I(0,1) hits axis at F'(3,0) and F(-3,0)! SUPER CLEAN!!
FIGURES["tl_cau93_giai_dung_tk"] = r"""
\begin{tikzpicture}[scale=1.0]
  \draw[thick] (-4.0,0) -- (4.2,0) node[right, font=\small] {$\Delta$};
  % Reconstructed converging lens at O(0,0)
  \draw[{Stealth[length=2.3mm]}-{Stealth[length=2.3mm]}, very thick, myBlue] (0,-1.4) -- (0,2.2);
  \node[below right, font=\small\bfseries] at (0,0) {$O$};
  \fill (-3,0) circle (1.8pt) node[below left=2pt, font=\small\bfseries, myBlue] {$F$};
  \fill (3,0) circle (1.8pt) node[below=2pt, font=\small\bfseries, myBlue] {$F'$};

  % Virtual image A'B' at x=-3, h'=2.0
  \draw[-{Stealth[length=2.2mm]}, very thick, dashed, myRed] (-3,0) -- (-3,2.0);
  \node[below right, font=\small\bfseries, myRed] at (-3,0) {$A'$};
  \node[above, font=\small\bfseries, myRed] at (-3,2.0) {$B'$};

  % Object AB at x=-1.5, h=1.0
  \draw[-{Stealth[length=2.2mm]}, very thick, black] (-1.5,0) -- (-1.5,1.0);
  \node[below, font=\small\bfseries] at (-1.5,0) {$A$};
  \node[above left, font=\small\bfseries] at (-1.5,1.0) {$B$};

  % Construction rays
  \draw[dashed, thick, myBlue] (-3,2.0) -- (-1.5,1.0);
  \draw[-{Stealth[length=1.9mm]}, thick, myBlue] (-1.5,1.0) -- (2.1,-1.4);

  \draw[-{Stealth[length=1.9mm]}, thick, myGreen] (-1.5,1.0) -- (-0.6,1.0);
  \draw[thick, myGreen] (-0.6,1.0) -- (0,1.0) node[above right, font=\small\bfseries, black] {$I$};
  \draw[-{Stealth[length=1.9mm]}, thick, myGreen] (0,1.0) -- (3.6,-0.2);
  \draw[dashed, thick, myGreen] (-3,2.0) -- (0,1.0);
\end{tikzpicture}
"""

# 5. Lời giải Câu 98: Hai trường hợp TKHT f = 24 cm (a: d = 36 cm; b: d = 12 cm)
FIGURES["tl_cau98_tkht_ab"] = r"""
\begin{tikzpicture}[scale=0.82]
  % --- Panel a: d = 36 cm, f = 24 cm -> d' = 72 cm (scale 1 unit = 18 cm -> f=1.333, d=2, d'=4) ---
  \begin{scope}[shift={(0,0)}]
    \node[font=\small\bfseries, myBlue] at (1.0,2.55) {a) $OA = 36\text{ cm} > f$ (ảnh thật)};
    \draw[thick] (-2.8,0) -- (4.8,0);
    \draw[{Stealth[length=2mm]}-{Stealth[length=2mm]}, very thick, myBlue] (0,-1.9) -- (0,1.5);
    \node[below left, font=\footnotesize\bfseries] at (0,0) {$O$};
    \fill (-1.333,0) circle (1.6pt) node[below, font=\footnotesize\bfseries] {$F$};
    \fill (1.333,0) circle (1.6pt) node[above, font=\footnotesize\bfseries] {$F'$};
    \draw[-{Stealth[length=2mm]}, very thick] (-2,0) -- (-2,0.8);
    \node[below, font=\footnotesize\bfseries] at (-2,0) {$A$};
    \node[above, font=\footnotesize\bfseries] at (-2,0.8) {$B$};
    \draw[-{Stealth[length=2mm]}, very thick, myRed] (4,0) -- (4,-1.6);
    \node[above, font=\footnotesize\bfseries, myRed] at (4,0) {$A'$};
    \node[below, font=\footnotesize\bfseries, myRed] at (4,-1.6) {$B'$};
    \draw[thick, myGreen] (-2,0.8) -- (0,0.8) -- (4,-1.6);
    \draw[thick, myBlue] (-2,0.8) -- (4,-1.6);
  \end{scope}

  % --- Panel b: d = 12 cm, f = 24 cm -> d' = 24 cm (scale 1 unit = 12 cm -> f=2, d=1, d'=2) ---
  \begin{scope}[shift={(8.2,0)}]
    \node[font=\small\bfseries, myBlue] at (0.0,2.55) {b) $OA = 12\text{ cm} < f$ (ảnh ảo)};
    \draw[thick] (-2.8,0) -- (2.8,0);
    \draw[{Stealth[length=2mm]}-{Stealth[length=2mm]}, very thick, myBlue] (0,-1.4) -- (0,1.8);
    \node[below right, font=\footnotesize\bfseries] at (0,0) {$O$};
    \fill (-2,0) circle (1.6pt) node[below left, font=\footnotesize\bfseries] {$F$};
    \fill (2,0) circle (1.6pt) node[below, font=\footnotesize\bfseries] {$F'$};
    \draw[-{Stealth[length=2mm]}, very thick] (-1,0) -- (-1,0.85);
    \node[below, font=\footnotesize\bfseries] at (-1,0) {$A$};
    \node[above left, font=\footnotesize\bfseries] at (-1,0.85) {$B$};
    \draw[-{Stealth[length=2mm]}, very thick, dashed, myRed] (-2,0) -- (-2,1.7);
    \node[below right, font=\footnotesize\bfseries, myRed] at (-2,0) {$A'$};
    \node[above, font=\footnotesize\bfseries, myRed] at (-2,1.7) {$B'$};
    \draw[thick, myGreen] (-1,0.85) -- (0,0.85) -- (2.4,-0.17);
    \draw[dashed, thick, myGreen] (-2,1.7) -- (0,0.85);
    \draw[thick, myBlue] (-1,0.85) -- (1.4,-1.19);
    \draw[dashed, thick, myBlue] (-2,1.7) -- (-1,0.85);
  \end{scope}
\end{tikzpicture}
"""


def compile_figure(name, body):
    tmp = tempfile.mkdtemp(prefix=f"tikz_{name}_")
    try:
        tex_p = os.path.join(tmp, f"{name}.tex")
        pdf_p = os.path.join(tmp, f"{name}.pdf")
        with open(tex_p, "w", encoding="utf-8") as f:
            f.write(PREAMBLE + body + "\n\\end{document}\n")
        res = subprocess.run(["pdflatex", "-interaction=nonstopmode", f"{name}.tex"], cwd=tmp, capture_output=True)
        if not os.path.exists(pdf_p):
            print(f"[ERROR] {name}:", res.stdout.decode("latin-1", errors="ignore")[-800:])
            return False
        doc = pymupdf.open(pdf_p)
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
