# -*- coding: utf-8 -*-
"""
Dựng 12 hình vẽ vector TikZ -> PNG 300 DPI sắc nét cho
ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I – MÔN KHTN 7
TRƯỜNG THCS NGUYỄN THỊ MINH KHAI – NĂM HỌC 2026 - 2027
"""

import os
import sys
import subprocess
import tempfile
import shutil
import pymupdf

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn7_ntmk"
os.makedirs(OUT_DIR, exist_ok=True)

PREAMBLE = r"""\documentclass[tikz,border=4pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
\usepackage[version=4]{mhchem}
\usetikzlibrary{arrows.meta,positioning,calc,shapes.geometric,decorations.markings}
\definecolor{myBlue}{RGB}{21,101,192}
\definecolor{myRed}{RGB}{198,40,40}
\definecolor{myGreen}{RGB}{46,125,50}
\definecolor{leafLight}{RGB}{200,230,201}
\definecolor{leafMid}{RGB}{129,199,132}
\definecolor{leafDark}{RGB}{46,125,50}
\definecolor{signBlue}{RGB}{25,85,155}
\definecolor{signLight}{RGB}{236,244,252}
\begin{document}
\selectlanguage{vietnamese}
"""

FIGURES = {}

# 1. Câu 6: Đồ thị quãng đường - thời gian ô tô (0,0) -> (2,100) -> (4,200)
FIGURES["cau6_dothi_oto"] = r"""
\begin{tikzpicture}[scale=1.05]
  % Axes
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (5.0,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,4.6) node[left=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  % Grid/ticks
  \foreach \x in {1,2,3,4} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\small] {\x};
  }
  \node[below left, font=\small] at (0,0) {$0$};
  \foreach \y/\lbl in {1/50, 2/100, 3/150, 4/200} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\small] {\lbl};
  }
  % Dashed guide lines
  \draw[dashed, gray!80] (2,0) -- (2,2) -- (0,2);
  \draw[dashed, gray!80] (4,0) -- (4,4) -- (0,4);
  % Line
  \draw[very thick, myBlue] (0,0) -- (4,4);
  \fill[myBlue] (0,0) circle (2pt) (2,2) circle (2.2pt) (4,4) circle (2.2pt);
\end{tikzpicture}
"""

# 2. Câu 7: Đồ thị quãng đường - thời gian người đi xe đạp
FIGURES["cau7_dothi_xedap"] = r"""
\begin{tikzpicture}[scale=1.05]
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (5.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,5.6) node[left=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  \foreach \x/\lbl in {1/0{,}5, 2/1{,}0, 3/1{,}5, 4/2{,}0, 5/2{,}5} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\small] {$\lbl$};
  }
  \node[below left, font=\small] at (0,0) {$0$};
  \foreach \y/\lbl in {1/5, 2/10, 3/15, 4/20, 5/25} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\small] {\lbl};
  }
  \draw[dashed, gray!80] (2,0) -- (2,3) -- (0,3);
  \draw[dashed, gray!80] (3,0) -- (3,3);
  \draw[dashed, gray!80] (5,0) -- (5,5) -- (0,5);
  \draw[very thick, myBlue] (0,0) -- (2,3) -- (3,3) -- (5,5);
  \fill[myBlue] (0,0) circle (2pt) (2,3) circle (2.2pt) (3,3) circle (2.2pt) (5,5) circle (2.2pt);
\end{tikzpicture}
"""

# 3. Câu 9: Bảng quy định tốc độ tối đa cho phép (sạch đẹp, dễ đọc)
FIGURES["cau9_bang_toc_do"] = r"""
\begin{tikzpicture}[font=\sffamily]
  % Outer border (wider: 12.8 cm)
  \fill[signBlue] (0,4.75) rectangle (12.8,6.05);
  \node[white, align=center, font=\bfseries\footnotesize] at (6.4,5.4)
    {TỐC ĐỘ TỐI ĐA CHO PHÉP XE CƠ GIỚI THAM GIA GIAO THÔNG TRÊN ĐƯỜNG BỘ\\
     KHÔNG CÓ DẢI PHÂN CÁCH CỨNG, NGOÀI KHU VỰC ĐÔNG DÂN CƯ};

  % Column headers
  \fill[signBlue!80] (0,3.95) rectangle (9.6,4.75);
  \fill[signBlue!80] (9.6,3.95) rectangle (12.8,4.75);
  \node[white, font=\bfseries\footnotesize] at (4.8,4.35) {LOẠI XE CƠ GIỚI ĐƯỜNG BỘ};
  \node[white, font=\bfseries\footnotesize, align=center] at (11.2,4.35) {TỐC ĐỘ TỐI ĐA\\(km/h)};

  % Row 1: 80
  \fill[signLight] (0,2.95) rectangle (12.8,3.95);
  \node[anchor=west, align=left, font=\footnotesize, text width=9.1cm] at (0.25,3.45)
    {\textbf{1.} Ô tô con, ô tô chở người đến 30 chỗ (trừ xe buýt);\\
     ô tô tải có trọng tải $\le$ 3,5 tấn.};
  \draw[myRed, line width=2pt, fill=white] (11.2,3.45) circle (0.40);
  \node[font=\bfseries\large] at (11.2,3.45) {80};

  % Row 2: 70
  \fill[white] (0,1.95) rectangle (12.8,2.95);
  \node[anchor=west, align=left, font=\footnotesize, text width=9.1cm] at (0.25,2.45)
    {\textbf{2.} Ô tô chở người trên 30 chỗ (trừ xe buýt);\\
     ô tô tải có trọng tải $>$ 3,5 tấn (trừ ô tô xi téc).};
  \draw[myRed, line width=2pt, fill=white] (11.2,2.45) circle (0.40);
  \node[font=\bfseries\large] at (11.2,2.45) {70};

  % Row 3: 60
  \fill[signLight] (0,0.95) rectangle (12.8,1.95);
  \node[anchor=west, align=left, font=\footnotesize, text width=9.1cm] at (0.25,1.45)
    {\textbf{3.} \textbf{Ô tô buýt}, ô tô đầu kéo kéo sơ mi rơ moóc,\\
     xe mô tô, ô tô chuyên dùng (trừ ô tô trộn vữa, trộn bê tông).};
  \draw[myRed, line width=2pt, fill=white] (11.2,1.45) circle (0.40);
  \node[font=\bfseries\large] at (11.2,1.45) {60};

  % Row 4: 50
  \fill[white] (0,0) rectangle (12.8,0.95);
  \node[anchor=west, align=left, font=\footnotesize, text width=9.1cm] at (0.25,0.47)
    {\textbf{4.} Ô tô kéo rơ moóc, ô tô kéo xe khác, ô tô trộn vữa,\\
     ô tô trộn bê tông, ô tô xi téc.};
  \draw[myRed, line width=2pt, fill=white] (11.2,0.47) circle (0.40);
  \node[font=\bfseries\large] at (11.2,0.47) {50};

  % Grid lines
  \draw[signBlue, thick] (0,0) rectangle (12.8,6.05);
  \draw[signBlue] (9.6,0) -- (9.6,4.75);
  \foreach \y in {0.95, 1.95, 2.95, 3.95, 4.75} {
    \draw[signBlue!60] (0,\y) -- (12.8,\y);
  }
\end{tikzpicture}
"""

# 4. Câu 20: Đồ thị O-A-B-C-D (sửa rõ mốc 10, 15 bị mất chữ số trong bản scan)
FIGURES["cau20_dothi_ABCD"] = r"""
\begin{tikzpicture}[scale=1.05]
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (4.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (s)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,3.8) node[left=2pt, font=\small\bfseries] {$s\text{ (m)}$};
  \foreach \x/\lbl in {1/2, 2/4, 3/6, 4/8} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\small] {\lbl};
  }
  \node[below left, font=\small] at (0,0) {$O$};
  \foreach \y/\lbl in {1/5, 2/10, 3/15} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\small] {\lbl};
  }
  \draw[dashed, gray!80] (1,0) -- (1,1) -- (0,1);
  \draw[dashed, gray!80] (2,0) -- (2,2) -- (0,2);
  \draw[dashed, gray!80] (3,0) -- (3,2);
  \draw[dashed, gray!80] (4,0) -- (4,3) -- (0,3);

  \draw[very thick, myBlue] (0,0) -- (2,2) -- (3,2) -- (4,3);
  \fill[myBlue] (0,0) circle (2pt) (1,1) circle (2pt) (2,2) circle (2pt) (3,2) circle (2pt) (4,3) circle (2pt);
  \node[above left, font=\small\bfseries] at (1,1) {$A$};
  \node[above, font=\small\bfseries] at (2,2.05) {$B$};
  \node[above, font=\small\bfseries] at (3,2.05) {$C$};
  \node[above, font=\small\bfseries] at (4,3.05) {$D$};
\end{tikzpicture}
"""

# 5. Câu 43: Hình 1 - Cấu tạo khí khổng ở biểu bì lá (4 chú thích 1, 2, 3, 4)
FIGURES["cau43_hinh1_khi_khong"] = r"""
\begin{tikzpicture}[scale=1.1]
  % Epidermal frame
  \draw[thick, fill=leafLight!25] (-2.2,-1.8) rectangle (2.2,1.8);
  % Surrounding epidermal cell wall dividers
  \draw[gray!70, thick] (-0.65,1.8) -- (-0.4,1.15);
  \draw[gray!70, thick] (0.65,1.8) -- (0.4,1.15);
  \draw[gray!70, thick] (-0.65,-1.8) -- (-0.4,-1.15);
  \draw[gray!70, thick] (0.65,-1.8) -- (0.4,-1.15);
  \draw[gray!70, thick] (-2.2,0.15) -- (-1.02,0.15);
  \draw[gray!70, thick] (2.2,-0.15) -- (1.02,-0.15);

  % Left guard cell (kidney shape)
  \draw[fill=leafLight, draw=leafDark, line width=1pt]
    (0,1.25) .. controls (-0.85,1.25) and (-1.05,0.55) .. (-1.05,0)
    .. controls (-1.05,-0.55) and (-0.85,-1.25) .. (0,-1.25)
    .. controls (-0.28,-0.85) and (-0.30,-0.45) .. (-0.30,0)
    .. controls (-0.30,0.45) and (-0.28,0.85) .. (0,1.25);

  % Right guard cell (kidney shape)
  \draw[fill=leafLight, draw=leafDark, line width=1pt]
    (0,1.25) .. controls (0.85,1.25) and (1.05,0.55) .. (1.05,0)
    .. controls (1.05,-0.55) and (0.85,-1.25) .. (0,-1.25)
    .. controls (0.28,-0.85) and (0.30,-0.45) .. (0.30,0)
    .. controls (0.30,0.45) and (0.28,0.85) .. (0,1.25);

  % Thick inner cell walls lining the pore
  \draw[leafDark, line width=2.8pt]
    (-0.02,0.95) .. controls (-0.27,0.65) and (-0.30,0.35) .. (-0.30,0)
    .. controls (-0.30,-0.35) and (-0.27,-0.65) .. (-0.02,-0.95);
  \draw[leafDark, line width=2.8pt]
    (0.02,0.95) .. controls (0.27,0.65) and (0.30,0.35) .. (0.30,0)
    .. controls (0.30,-0.35) and (0.27,-0.65) .. (0.02,-0.95);

  % Pore (white opening)
  \fill[white]
    (0,0.92) .. controls (-0.23,0.62) and (-0.25,0.32) .. (-0.25,0)
    .. controls (-0.25,-0.32) and (-0.23,-0.62) .. (0,-0.92)
    .. controls (0.23,-0.62) and (0.25,-0.32) .. (0.25,0)
    .. controls (0.25,0.32) and (0.23,0.62) .. (0,0.92);

  % Chloroplasts (small dark green ellipses) & nuclei
  \foreach \x/\y in {-0.68/0.65, -0.78/0.25, -0.75/-0.35, -0.58/-0.78, 0.68/0.65, 0.78/0.25, 0.75/-0.35, 0.58/-0.78} {
    \fill[leafDark] (\x,\y) ellipse (0.11 and 0.065);
  }
  \draw[fill=leafMid!80, draw=leafDark] (-0.65,-0.05) circle (0.14);
  \draw[fill=leafMid!80, draw=leafDark] (0.65,-0.05) circle (0.14);

  % Pointer lines matching original (1), (2), (3), (4)
  % (1) thành ngoài mỏng
  \draw[-{Circle[length=3pt]}, thick] (2.65,0.95) node[right, font=\small\bfseries] {(1)} -- (0.93,0.58);
  % (2) tế bào khí khổng / lục lạp
  \draw[-{Circle[length=3pt]}, thick] (-2.65,0.65) node[left, font=\small\bfseries] {(2)} -- (-0.75,0.28);
  % (3) khe khí khổng (chính giữa)
  \draw[-{Circle[length=3pt]}, thick] (2.65,-0.35) node[right, font=\small\bfseries] {(3)} -- (0.0,0.0);
  % (4) thành trong dày
  \draw[-{Circle[length=3pt]}, thick] (-2.65,-1.05) node[left, font=\small\bfseries] {(4)} -- (-0.24,-0.55);
\end{tikzpicture}
"""

# 6. Câu 46: Hình 2 - Trao đổi khí qua khí khổng ở lá cây bàng (9h sáng & 22h đêm)
FIGURES["cau46_hinh2_trao_doi_khi"] = r"""
\begin{tikzpicture}[scale=0.95]
  % ===== PANEL A: 9h sang =====
  \begin{scope}[shift={(0,0)}]
    % Sun icon
    \draw[orange!85!black, thick, fill=yellow!50] (-1.6,2.8) circle (0.28);
    \foreach \ang in {0,45,...,315} {
      \draw[orange!85!black, thick] (-1.6,2.8) ++(\ang:0.35) -- ++(\ang:0.18);
    }
    \node[font=\itshape\small] at (0.3,2.3) {Bên trong lá};
    % Epidermal layer
    \draw[thick, fill=leafLight!30] (-2.5,0.6) rectangle (-0.7,1.25);
    \draw[thick, fill=leafLight!30] (0.7,0.6) rectangle (2.5,1.25);
    % Guard cells cross-section
    \draw[thick, fill=leafMid!60] (-0.45,0.92) ellipse (0.26 and 0.34);
    \draw[thick, fill=leafMid!60] (0.45,0.92) ellipse (0.26 and 0.34);
    % Arrow (1) IN (solid)
    \draw[-{Stealth[length=2.4mm]}, very thick, myBlue] (-1.8,0.15) -- (-0.45,0.15) .. controls (-0.12,0.15) and (-0.12,0.45) .. (-0.12,0.85) -- (-0.12,1.95);
    \node[left, font=\small\bfseries, myBlue] at (-1.8,0.15) {(1)};
    % Arrow (2) OUT (dashed)
    \draw[-{Stealth[length=2.4mm]}, very thick, dashed, myRed] (0.12,1.95) -- (0.12,0.85) .. controls (0.12,0.45) and (0.12,0.15) .. (0.45,0.15) -- (1.8,0.15);
    \node[right, font=\small\bfseries, myRed] at (1.8,0.15) {(2)};
    % Label khi khong
    \draw[gray!80, thin] (0.62,0.68) -- (1.2,0.38);
    \node[right, font=\footnotesize] at (1.15,0.38) {khí khổng};
    \node[font=\itshape\small] at (0,-0.45) {Môi trường ngoài};
    \node[font=\small\bfseries] at (0,-1.05) {a) 9 giờ sáng, trời nắng};
  \end{scope}

  % ===== PANEL B: 22h dem =====
  \begin{scope}[shift={(6.8,0)}]
    % Crescent moon icon
    \fill[blue!60!black] (-1.65,2.8) circle (0.27);
    \fill[white] (-1.53,2.87) circle (0.24);
    \node[font=\itshape\small] at (0.3,2.3) {Bên trong lá};
    % Epidermal layer
    \draw[thick, fill=leafLight!30] (-2.5,0.6) rectangle (-0.7,1.25);
    \draw[thick, fill=leafLight!30] (0.7,0.6) rectangle (2.5,1.25);
    % Guard cells cross-section
    \draw[thick, fill=leafMid!60] (-0.45,0.92) ellipse (0.26 and 0.34);
    \draw[thick, fill=leafMid!60] (0.45,0.92) ellipse (0.26 and 0.34);
    % Arrow (3) IN (solid)
    \draw[-{Stealth[length=2.4mm]}, very thick, myBlue] (-1.8,0.15) -- (-0.45,0.15) .. controls (-0.12,0.15) and (-0.12,0.45) .. (-0.12,0.85) -- (-0.12,1.95);
    \node[left, font=\small\bfseries, myBlue] at (-1.8,0.15) {(3)};
    % Arrow (4) OUT (dashed)
    \draw[-{Stealth[length=2.4mm]}, very thick, dashed, myRed] (0.12,1.95) -- (0.12,0.85) .. controls (0.12,0.45) and (0.12,0.15) .. (0.45,0.15) -- (1.8,0.15);
    \node[right, font=\small\bfseries, myRed] at (1.8,0.15) {(4)};
    % Label khi khong
    \draw[gray!80, thin] (0.62,0.68) -- (1.2,0.38);
    \node[right, font=\footnotesize] at (1.15,0.38) {khí khổng};
    \node[font=\itshape\small] at (0,-0.45) {Môi trường ngoài};
    \node[font=\small\bfseries] at (0,-1.05) {b) 22 giờ đêm};
  \end{scope}
\end{tikzpicture}
"""

# 7. Câu 53: Hình 1 (Hình 28.1) - Cấu tạo khí khổng và trao đổi khí Quang hợp / Hô hấp
FIGURES["cau53_hinh1_qh_hh"] = r"""
\begin{tikzpicture}[scale=1.05]
  % Surrounding epidermal cells circle
  \draw[thick, fill=leafLight!20] (0,0) circle (1.75);
  \foreach \ang in {30,90,150,210,270,330} {
    \draw[gray!65, thick] (\ang:1.05) -- (\ang:1.75);
  }
  % Left guard cell
  \draw[fill=leafLight, draw=leafDark, line width=1pt]
    (0,1.08) .. controls (-0.78,1.08) and (-0.98,0.48) .. (-0.98,0)
    .. controls (-0.98,-0.48) and (-0.78,-1.08) .. (0,-1.08)
    .. controls (-0.25,-0.72) and (-0.28,-0.38) .. (-0.28,0)
    .. controls (-0.28,0.38) and (-0.25,0.72) .. (0,1.08);
  % Right guard cell
  \draw[fill=leafLight, draw=leafDark, line width=1pt]
    (0,1.08) .. controls (0.78,1.08) and (0.98,0.48) .. (0.98,0)
    .. controls (0.98,-0.48) and (0.78,-1.08) .. (0,-1.08)
    .. controls (0.25,-0.72) and (0.28,-0.38) .. (0.28,0)
    .. controls (0.28,0.38) and (0.25,0.72) .. (0,1.08);

  % Thick inner walls
  \draw[leafDark, line width=2.6pt]
    (-0.02,0.82) .. controls (-0.24,0.55) and (-0.27,0.3) .. (-0.27,0)
    .. controls (-0.27,-0.3) and (-0.24,-0.55) .. (-0.02,-0.82);
  \draw[leafDark, line width=2.6pt]
    (0.02,0.82) .. controls (0.24,0.55) and (0.27,0.3) .. (0.27,0)
    .. controls (0.27,-0.3) and (0.24,-0.55) .. (0.02,-0.82);

  % Pore
  \fill[white]
    (0,0.80) .. controls (-0.21,0.52) and (-0.23,0.28) .. (-0.23,0)
    .. controls (-0.23,-0.28) and (-0.21,-0.52) .. (0,-0.80)
    .. controls (0.21,-0.52) and (0.23,-0.28) .. (0.23,0)
    .. controls (0.23,0.28) and (0.21,0.52) .. (0,0.80);

  % Chloroplasts
  \foreach \x/\y in {-0.62/0.55, -0.72/0.12, -0.68/-0.35, -0.48/-0.68, 0.62/0.55, 0.72/0.12, 0.68/-0.35, 0.48/-0.68} {
    \fill[leafDark] (\x,\y) ellipse (0.095 and 0.055);
  }

  % Top: Quang hop (CO2 vao, O2 ra)
  \node[font=\small\bfseries, myGreen] at (0,2.28) {Quang hợp};
  \draw[-{Stealth[length=2.4mm]}, very thick, myGreen] (-1.55,1.88) .. controls (-0.65,1.72) and (-0.18,1.15) .. (-0.06,0.30);
  \node[above left, font=\small\bfseries, myGreen] at (-1.45,1.85) {\ce{CO2}};
  \draw[-{Stealth[length=2.4mm]}, very thick, myGreen] (0.06,0.30) .. controls (0.18,1.15) and (0.65,1.72) .. (1.55,1.88);
  \node[above right, font=\small\bfseries, myGreen] at (1.45,1.85) {\ce{O2}};

  % Bottom: Ho hap (O2 vao, CO2 ra)
  \node[font=\small\bfseries, myRed] at (0,-2.28) {Hô hấp};
  \draw[-{Stealth[length=2.4mm]}, very thick, myRed] (-1.55,-1.88) .. controls (-0.65,-1.72) and (-0.18,-1.15) .. (-0.06,-0.30);
  \node[below left, font=\small\bfseries, myRed] at (-1.45,-1.85) {\ce{O2}};
  \draw[-{Stealth[length=2.4mm]}, very thick, myRed] (0.06,-0.30) .. controls (0.18,-1.15) and (0.65,-1.72) .. (1.55,-1.88);
  \node[below right, font=\small\bfseries, myRed] at (1.45,-1.85) {\ce{CO2}};

  % Label Te bao khi khong
  \draw[-{Circle[length=3pt]}, thick] (2.25,-0.55) node[right, font=\footnotesize\bfseries] {Tế bào khí khổng} -- (0.72,-0.25);
\end{tikzpicture}
"""

# 8. Phần III Câu 27: Hình 3 - Mô hình phân tử nước
FIGURES["p3_cau27_phan_tu_nuoc"] = r"""
\begin{tikzpicture}[scale=1.1]
  % H atoms
  \draw[thick, fill=blue!12] (-0.95,-0.65) circle (0.45);
  \node[font=\bfseries\normalsize] at (-0.95,-0.65) {H};
  \draw[thick, fill=blue!12] (0.95,-0.65) circle (0.45);
  \node[font=\bfseries\normalsize] at (0.95,-0.65) {H};
  % O atom on top
  \draw[thick, fill=red!18] (0,0.22) circle (0.72);
  \node[font=\bfseries\large] at (0,0.22) {O};
  % Partial charges
  \node[myRed, font=\bfseries\normalsize] at (0,1.22) {$\delta^-$};
  \node[myBlue, font=\bfseries\normalsize] at (-1.68,-0.92) {$\delta^+$};
  \node[myBlue, font=\bfseries\normalsize] at (1.68,-0.92) {$\delta^+$};
\end{tikzpicture}
"""

# 9. Lời giải Tự luận Câu 1: Đồ thị xe tải (0,0)->(1.5,90)->(2.0,90)->(3.5,165)
FIGURES["tl_cau1_dothi_xetai"] = r"""
\begin{tikzpicture}[scale=1.0]
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (7.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,4.5) node[left=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  % x: 1 unit = 0.5 h -> 3.5 h = 7.0
  \foreach \x/\lbl in {1/0{,}5, 2/1{,}0, 3/1{,}5, 4/2{,}0, 5/2{,}5, 6/3{,}0, 7/3{,}5} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\footnotesize] {$\lbl$};
  }
  \node[below left, font=\footnotesize] at (0,0) {$0$};
  % y: 1 unit = 45 km -> 90 = 2.0, 165 = 3.67, 60 = 1.33
  \foreach \y/\lbl in {0.667/30, 1.333/60, 2.0/90, 2.667/120, 3.333/150, 3.667/165} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\footnotesize] {\lbl};
  }
  \draw[dashed, gray!75] (2,0) -- (2,1.333) -- (0,1.333);
  \draw[dashed, gray!75] (3,0) -- (3,2.0) -- (0,2.0);
  \draw[dashed, gray!75] (4,0) -- (4,2.0);
  \draw[dashed, gray!75] (7,0) -- (7,3.667) -- (0,3.667);

  \draw[very thick, myBlue] (0,0) -- (3,2.0) -- (4,2.0) -- (7,3.667);
  \fill[myBlue] (0,0) circle (2pt) (2,1.333) circle (2pt) (3,2.0) circle (2.2pt) (4,2.0) circle (2.2pt) (7,3.667) circle (2.2pt);
  \node[above left, font=\footnotesize\bfseries] at (3,2.05) {$A(1{,}5;\,90)$};
  \node[below right, font=\footnotesize\bfseries] at (4,1.95) {$B(2{,}0;\,90)$};
  \node[above, font=\footnotesize\bfseries] at (7,3.72) {$C(3{,}5;\,165)$};
\end{tikzpicture}
"""

# 10. Lời giải Tự luận Câu 2: Đồ thị ô tô O(0,0)->A(1.5,90)->B(2.0,90)->C(3.0,150)
FIGURES["tl_cau2_dothi_oto"] = r"""
\begin{tikzpicture}[scale=1.0]
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (6.8,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,4.2) node[left=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  \foreach \x/\lbl in {1/0{,}5, 2/1{,}0, 3/1{,}5, 4/2{,}0, 5/2{,}5, 6/3{,}0} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\footnotesize] {$\lbl$};
  }
  \node[below left, font=\footnotesize] at (0,0) {$O$};
  \foreach \y/\lbl in {0.7/30, 1.4/60, 2.1/90, 2.8/120, 3.5/150} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\footnotesize] {\lbl};
  }
  \draw[dashed, gray!75] (3,0) -- (3,2.1) -- (0,2.1);
  \draw[dashed, gray!75] (4,0) -- (4,2.1);
  \draw[dashed, gray!75] (6,0) -- (6,3.5) -- (0,3.5);

  \draw[very thick, myBlue] (0,0) -- (3,2.1) -- (4,2.1) -- (6,3.5);
  \fill[myBlue] (0,0) circle (2pt) (3,2.1) circle (2.2pt) (4,2.1) circle (2.2pt) (6,3.5) circle (2.2pt);
  \node[above left, font=\footnotesize\bfseries] at (3,2.15) {$A(1{,}5;\,90)$};
  \node[below right, font=\footnotesize\bfseries] at (4,2.05) {$B(2{,}0;\,90)$};
  \node[above, font=\footnotesize\bfseries] at (6,3.55) {$C(3{,}0;\,150)$};
\end{tikzpicture}
"""

# 11. Lời giải Tự luận Câu 3: Đồ thị học sinh đạp xe (0,0)->(0.25,3)->(0.5,6)
FIGURES["tl_cau3_dothi_xedap"] = r"""
\begin{tikzpicture}[scale=1.0]
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (5.0,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,3.8) node[left=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  \foreach \x/\lbl in {2/0{,}25, 4/0{,}50} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\footnotesize] {$\lbl$};
  }
  \node[below left, font=\footnotesize] at (0,0) {$0$};
  \foreach \y/\lbl in {1.5/3, 3.0/6} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\footnotesize] {\lbl};
  }
  \draw[dashed, gray!75] (2,0) -- (2,1.5) -- (0,1.5);
  \draw[dashed, gray!75] (4,0) -- (4,3.0) -- (0,3.0);
  \draw[very thick, myGreen] (0,0) -- (4,3.0);
  \fill[myGreen] (0,0) circle (2pt) (2,1.5) circle (2.2pt) (4,3.0) circle (2.2pt);
  \node[above left, font=\footnotesize\bfseries] at (2,1.55) {$(0{,}25;\,3)$};
  \node[above left, font=\footnotesize\bfseries] at (4,3.05) {$(0{,}50;\,6)$};
\end{tikzpicture}
"""

# 12. Lời giải Tự luận Câu 4: Đồ thị ô tô v = 60 km/h (0..2.0 h, 0..120 km)
FIGURES["tl_cau4_dothi_60kmh"] = r"""
\begin{tikzpicture}[scale=1.0]
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (5.0,0) node[below=2pt, font=\small\bfseries] {$t\text{ (h)}$};
  \draw[-{Stealth[length=2.5mm]}, thick] (0,0) -- (0,4.5) node[left=2pt, font=\small\bfseries] {$s\text{ (km)}$};
  \foreach \x/\lbl in {1/0{,}5, 2/1{,}0, 3/1{,}5, 4/2{,}0} {
    \draw (\x,0) -- (\x,-0.1) node[below, font=\footnotesize] {$\lbl$};
  }
  \node[below left, font=\footnotesize] at (0,0) {$0$};
  \foreach \y/\lbl in {1/30, 2/60, 3/90, 4/120} {
    \draw (0,\y) -- (-0.1,\y) node[left, font=\footnotesize] {\lbl};
  }
  \foreach \i in {1,2,3,4} {
    \draw[dashed, gray!75] (\i,0) -- (\i,\i) -- (0,\i);
  }
  \draw[very thick, myBlue] (0,0) -- (4,4);
  \foreach \i in {0,1,2,3,4} {
    \fill[myBlue] (\i,\i) circle (2.2pt);
  }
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
    ok_cnt = 0
    for k, v in FIGURES.items():
        if compile_figure(k, v):
            ok_cnt += 1
    print(f"Done: {ok_cnt}/{len(FIGURES)} figures generated in {OUT_DIR}")
