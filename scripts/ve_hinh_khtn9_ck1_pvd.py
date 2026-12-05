# -*- coding: utf-8 -*-
"""
Vẽ các hình minh họa Vật lí (Lý thuyết Ánh sáng + 3 bài dựng ảnh Thấu kính)
bằng LaTeX TikZ -> PDF -> PNG 300 DPI. (Bản tinh chỉnh không chồng chữ, không tràn khung).
"""
import os
import subprocess
import shutil

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_ck1_pvd"
WORK_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_ck1_pvd\_tex_tmp"
os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(WORK_DIR, exist_ok=True)

PREAMBLE = r"""\documentclass[tikz,border=8pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[T5]{fontenc}
\usepackage{amsmath,amssymb}
\usepackage{tikz}
\usetikzlibrary{arrows.meta,calc,angles,quotes,positioning,shapes.geometric}
\tikzset{
  >=Stealth,
  ray/.style={thick, blue!75!black},
  rayred/.style={thick, red!75!black},
  dashedray/.style={thick, blue!75!black, dashed},
  normal/.style={dashed, gray!70!black, line width=0.6pt},
  axis/.style={thick, black},
  lens/.style={line width=1.4pt, teal!70!black}
}
\begin{document}
"""

# 1. Sơ đồ tóm tắt: Khúc xạ ánh sáng & Phản xạ toàn phần
TEX_KHUC_XA_PXTP = PREAMBLE + r"""
\begin{tikzpicture}[font=\small]
  % --- Khung 1: KHÚC XẠ ÁNH SÁNG ---
  \draw[rounded corners=8pt, thick, teal!60!black, fill=teal!3] (0,0) rectangle (8.0,5.7);
  \node[fill=teal!75!black, text=white, font=\bfseries\small, rounded corners=3pt, inner xsep=9pt, inner ysep=3pt] at (4.0,5.7) {KHÚC XẠ ÁNH SÁNG};

  % Hình khúc xạ bên trái
  \fill[cyan!12] (0.4,1.25) rectangle (3.7,3.15);
  \draw[thick] (0.4,3.15) -- (3.7,3.15);
  \draw[normal] (2.15,4.85) -- (2.15,1.05);
  \node[above, font=\scriptsize] at (2.15,4.85) {$N$};
  \node[below, font=\scriptsize] at (2.15,1.05) {$N'$};
  \node[left, font=\scriptsize] at (0.4,3.15) {$P$};
  \node[right, font=\scriptsize] at (3.7,3.15) {$Q$};
  \node[font=\scriptsize, anchor=west] at (0.45,3.45) {Không khí};
  \node[font=\scriptsize, anchor=west] at (0.45,2.82) {Nước};
  \node[font=\scriptsize, anchor=east] at (3.65,3.45) {($n_1$)};
  \node[font=\scriptsize, anchor=east] at (3.65,2.82) {($n_2$)};

  % Tia tới và tia khúc xạ
  \coordinate (S) at (0.95,4.65);
  \coordinate (I) at (2.15,3.15);
  \coordinate (R) at (2.90,1.45);
  \coordinate (Nup) at (2.15,4.85);
  \coordinate (Ndn) at (2.15,1.05);
  \draw[ray, ->] (S) -- ($(S)!0.55!(I)$);
  \draw[ray] ($(S)!0.55!(I)$) -- (I);
  \draw[ray, ->] (I) -- ($(I)!0.55!(R)$);
  \draw[ray] ($(I)!0.55!(R)$) -- (R);
  \node[above left, font=\scriptsize] at (S) {$S$};
  \node[below left, font=\scriptsize, xshift=-1pt, yshift=1pt] at (I) {$I$};
  \node[below right, font=\scriptsize] at (R) {$R$};

  \pic[draw=red!75!black, angle radius=0.6cm, angle eccentricity=1.35, "$i$"{font=\scriptsize, text=red!75!black}] {angle=Nup--I--S};
  \pic[draw=red!75!black, angle radius=0.65cm, angle eccentricity=1.35, "$r$"{font=\scriptsize, text=red!75!black}] {angle=Ndn--I--R};

  % Công thức bên phải khung 1
  \node[anchor=north west, text width=3.55cm, align=left, font=\footnotesize] at (4.25,5.15) {
    \textbf{Chiết suất:} $n = \dfrac{c}{v}$\\[5pt]
    \textbf{Định luật khúc xạ:}\\
    -- Tia khúc xạ nằm trong \textbf{mặt phẳng tới} và ở \textbf{bên kia} pháp tuyến.\\[4pt]
    -- $\dfrac{\sin i}{\sin r} = \dfrac{n_2}{n_1}$\\[5pt]
    \textbf{Lưu ý:}\\
    $\bullet\; n_1 < n_2 \Rightarrow i > r$\\
    $\bullet\; n_1 > n_2 \Rightarrow i < r$
  };

  % --- Khung 2: PHẢN XẠ TOÀN PHẦN ---
  \draw[rounded corners=8pt, thick, blue!60!black, fill=blue!3] (8.4,0) rectangle (16.4,5.7);
  \node[fill=blue!75!black, text=white, font=\bfseries\small, rounded corners=3pt, inner xsep=9pt, inner ysep=3pt] at (12.4,5.7) {PHẢN XẠ TOÀN PHẦN};

  % Hình PXTP bên trái khung 2
  \fill[cyan!12] (8.75,3.15) rectangle (12.15,4.85);
  \draw[thick] (8.75,3.15) -- (12.15,3.15);
  \draw[normal] (10.45,4.85) -- (10.45,1.25);
  \node[above, font=\scriptsize] at (10.45,4.85) {$N$};
  \node[below, font=\scriptsize] at (10.45,1.25) {$N'$};
  \node[font=\scriptsize, anchor=west] at (8.78,3.42) {Thủy tinh};
  \node[font=\scriptsize, anchor=east] at (12.12,3.42) {($n_1$)};
  \node[font=\scriptsize, anchor=west] at (8.78,2.82) {Không khí};
  \node[font=\scriptsize, anchor=east] at (12.12,2.82) {($n_2$)};

  \coordinate (S2) at (9.05,4.55);
  \coordinate (I2) at (10.45,3.15);
  \coordinate (R2) at (11.85,4.55);
  \coordinate (N2up) at (10.45,4.85);
  \draw[ray, ->] (S2) -- ($(S2)!0.52!(I2)$);
  \draw[ray] ($(S2)!0.52!(I2)$) -- (I2);
  \draw[rayred, ->] (I2) -- ($(I2)!0.52!(R2)$);
  \draw[rayred] ($(I2)!0.52!(R2)$) -- (R2);
  \node[above left, font=\scriptsize] at (S2) {$S$};
  \node[below left, font=\scriptsize, xshift=-1pt, yshift=1pt] at (I2) {$I$};
  \node[above right, font=\scriptsize] at (R2) {$R$};
  \pic[draw=blue!75!black, angle radius=0.58cm, angle eccentricity=1.35, "$i$"{font=\scriptsize}] {angle=N2up--I2--S2};
  \pic[draw=red!75!black, angle radius=0.58cm, angle eccentricity=1.35, "$i'$"{font=\scriptsize, text=red!75!black}] {angle=R2--I2--N2up};

  % Điều kiện bên phải khung 2
  \node[anchor=north west, text width=3.6cm, align=left, font=\footnotesize] at (12.45,5.1) {
    \textbf{Điều kiện xảy ra:}\\[5pt]
    1. Ánh sáng truyền từ môi trường chiết suất lớn sang môi trường chiết suất nhỏ hơn:\\[3pt]
    \hspace*{0.7cm}$n_1 > n_2$\\[6pt]
    2. Góc tới lớn hơn hoặc bằng góc tới hạn:\\[3pt]
    \hspace*{0.7cm}$i \ge i_{\text{th}}$\\[5pt]
    với $\sin i_{\text{th}} = \dfrac{n_2}{n_1}$.
  };
\end{tikzpicture}
\end{document}
"""

# 2. Sơ đồ tóm tắt: Tán sắc ánh sáng & Thấu kính
TEX_TAN_SAC_THAU_KINH = PREAMBLE + r"""
\begin{tikzpicture}[font=\small]
  % --- Khung 1: TÁN SẮC ÁNH SÁNG ---
  \draw[rounded corners=8pt, thick, orange!70!black, fill=orange!3] (0,0) rectangle (8.0,6.4);
  \node[fill=orange!80!black, text=white, font=\bfseries\small, rounded corners=3pt, inner xsep=9pt, inner ysep=3pt] at (4.0,6.4) {TÁN SẮC ÁNH SÁNG};

  % Lăng kính
  \coordinate (A) at (2.45,5.55);
  \coordinate (B) at (1.25,3.35);
  \coordinate (C) at (3.65,3.35);
  \fill[cyan!12] (A) -- (B) -- (C) -- cycle;
  \draw[thick] (A) -- (B) -- (C) -- cycle;
  \node[above, font=\scriptsize] at (A) {$A$};
  \node[below left, font=\scriptsize] at (B) {$B$};
  \node[below right, font=\scriptsize] at (C) {$C$};

  % Tia sáng trắng tới
  \draw[line width=1.4pt, black, ->] (0.3,4.25) -- (1.85,4.45);
  \node[above, font=\scriptsize] at (0.92,4.45) {AS trắng};
  % Chùm tán sắc
  \draw[thick, red] (1.85,4.45) -- (3.08,4.38) -- (4.75,3.95);
  \draw[thick, orange] (1.85,4.45) -- (3.14,4.29) -- (4.75,3.73);
  \draw[thick, yellow!80!black] (1.85,4.45) -- (3.20,4.20) -- (4.75,3.51);
  \draw[thick, green!65!black] (1.85,4.45) -- (3.26,4.11) -- (4.75,3.29);
  \draw[thick, blue] (1.85,4.45) -- (3.32,4.02) -- (4.75,3.07);
  \draw[thick, violet] (1.85,4.45) -- (3.38,3.93) -- (4.75,2.85);

  \node[right, font=\scriptsize, text=red!80!black] at (4.78,3.97) {Đỏ (lệch ít nhất)};
  \node[right, font=\scriptsize, text=violet!85!black] at (4.78,2.85) {Tím (lệch nhiều nhất)};

  % Chú thích tán sắc (nằm gọn trong khung)
  \node[anchor=north west, text width=7.3cm, align=left, font=\footnotesize] at (0.35,2.45) {
    $\bullet$ Tia sáng qua lăng kính luôn \textbf{lệch về phía đáy}.\\[3pt]
    $\bullet$ Chiết suất của môi trường với các ánh sáng đơn sắc khác nhau có giá trị khác nhau ($n_{\text{đỏ}} < \dots < n_{\text{tím}}$).\\[3pt]
    $\bullet$ \textbf{Màu sắc của vật:} Vật màu nào phản xạ mạnh ánh sáng màu đó và hấp thụ hầu hết các ánh sáng màu còn lại.
  };

  % --- Khung 2: THẤU KÍNH ---
  \draw[rounded corners=8pt, thick, purple!70!black, fill=purple!3] (8.4,0) rectangle (16.4,6.4);
  \node[fill=purple!75!black, text=white, font=\bfseries\small, rounded corners=3pt, inner xsep=9pt, inner ysep=3pt] at (12.4,6.4) {THẤU KÍNH};

  % TKHT sơ đồ khoảng đặt vật
  \draw[axis] (8.75,4.15) -- (16.05,4.15);
  \draw[lens, <->] (15.55,3.05) -- (15.55,5.35);
  \node[right, font=\scriptsize] at (15.62,4.35) {$O$};
  \node[below, font=\scriptsize] at (15.55,3.05) {TKHT};

  \fill (13.75,4.15) circle (1.6pt) node[below=2pt, font=\scriptsize] {$F$};
  \fill (11.75,4.15) circle (1.6pt) node[below=2pt, font=\scriptsize] {$2F$};

  % Nhãn tính chất ảnh TKHT
  \node[font=\scriptsize, align=center] at (10.15,4.9) {\textbf{Ảnh thật}\\ngược chiều\\nhỏ hơn vật};
  \node[font=\scriptsize, align=center, draw, rounded corners=2pt, fill=white, inner sep=2.5pt] at (11.75,3.35) {bằng vật};
  \node[font=\scriptsize, align=center] at (12.75,4.9) {\textbf{Ảnh thật}\\ngược chiều\\lớn hơn vật};
  \node[font=\scriptsize, draw, rounded corners=2pt, fill=white, inner sep=2pt] at (13.75,3.35) {$\infty$};
  \node[font=\scriptsize, align=center, text=red!75!black] at (14.65,4.9) {\textbf{Ảnh ảo}\\cùng chiều\\lớn hơn vật};

  % Đường phân cách nhẹ giữa TKHT và TKPK
  \draw[dashed, purple!35] (8.75,2.55) -- (16.05,2.55);

  % TKPK
  \draw[axis] (8.75,1.35) -- (16.05,1.35);
  \draw[lens] (15.55,0.6) -- (15.55,2.1);
  \draw[lens] (15.37,2.28) -- (15.55,2.1) -- (15.73,2.28);
  \draw[lens] (15.37,0.42) -- (15.55,0.6) -- (15.73,0.42);
  \node[right, font=\scriptsize] at (15.62,1.55) {$O$};
  \node[below, font=\scriptsize] at (15.55,0.42) {TKPK};

  \node[font=\footnotesize, align=center, text=blue!75!black, text width=6.1cm] at (11.9,1.82) {Mọi vị trí đặt vật trước TKPK luôn cho:};
  \node[font=\footnotesize, align=center, text=red!75!black, text width=6.1cm] at (11.9,0.85) {\textbf{Ảnh ảo, cùng chiều, nhỏ hơn vật}\\(nằm trong khoảng tiêu cự $OF$)};
\end{tikzpicture}
\end{document}
"""

# 3. Hình vẽ Tự luận Vật lí Câu 1
TEX_TL_CAU1 = PREAMBLE + r"""
\begin{tikzpicture}[scale=1.0, font=\small]
  \draw[axis] (-7.0,0) -- (5.0,0) node[right] {$\Delta$};
  \draw[lens, <->] (0,-2.4) -- (0,2.6);
  \node[below left] at (0,-0.05) {$O$};

  \fill (-2,0) circle (1.8pt) node[below] {$F$};
  \fill (2,0) circle (1.8pt) node[below] {$F'$};

  \draw[line width=1.4pt, black, ->] (-6,0) -- (-6,2);
  \node[below] at (-6,0) {$A$};
  \node[above] at (-6,2) {$B$};

  \draw[line width=1.4pt, red!75!black, ->] (3,0) -- (3,-1);
  \node[above] at (3,0) {$A'$};
  \node[below, text=red!75!black] at (3,-1) {$B'$};

  \draw[ray, ->] (-6,2) -- (-3,2);
  \draw[ray] (-3,2) -- (0,2);
  \node[above right] at (0,2) {$I$};
  \draw[ray, ->] (0,2) -- (1.5,0.5);
  \draw[ray] (1.5,0.5) -- (4.2,-2.2);

  \draw[ray, ->] (-6,2) -- (-3,1);
  \draw[ray] (-3,1) -- (0,0);
  \draw[ray, ->] (0,0) -- (1.8,-0.6);
  \draw[ray] (1.8,-0.6) -- (4.5,-1.5);

  \draw (-6,0.2) -- (-5.8,0.2) -- (-5.8,0);
  \draw (3,-0.2) -- (2.8,-0.2) -- (2.8,0);

  \node[font=\footnotesize, gray!60!black] at (-1,-2.85) {Tỉ lệ: $OF = OF' = 20\text{ cm},\; OA = 60\text{ cm},\; OA' = 30\text{ cm}$};
\end{tikzpicture}
\end{document}
"""

# 4. Hình vẽ Tự luận Vật lí Câu 2
TEX_TL_CAU2 = PREAMBLE + r"""
\begin{tikzpicture}[scale=1.0, font=\small]
  \draw[axis] (-6.8,0) -- (4.0,0) node[right] {$\Delta$};
  \draw[lens, <->] (0,-1.8) -- (0,3.5);
  \node[below right] at (0.05,-0.05) {$O$};

  \fill (-2,0) circle (1.8pt) node[below] {$F$};
  \fill (2,0) circle (1.8pt) node[below] {$F'$};

  \draw[line width=1.4pt, black, ->] (-1.5,0) -- (-1.5,0.85);
  \node[below] at (-1.5,0) {$A$};
  \node[above right, xshift=-2pt] at (-1.5,0.85) {$B$};

  \draw[line width=1.4pt, red!75!black, dashed, ->] (-6,0) -- (-6,3.4);
  \node[below, text=red!75!black] at (-6,0) {$A'$};
  \node[above, text=red!75!black] at (-6,3.4) {$B'$};

  \draw[ray, ->] (-1.5,0.85) -- (-0.65,0.85);
  \draw[ray] (-0.65,0.85) -- (0,0.85);
  \node[above right] at (0,0.85) {$I$};
  \draw[ray, ->] (0,0.85) -- (1.4,0.255);
  \draw[ray] (1.4,0.255) -- (3.4,-0.595);
  \draw[dashedray] (0,0.85) -- (-6,3.4);

  \draw[ray, ->] (-1.5,0.85) -- (-0.7,0.397);
  \draw[ray] (-0.7,0.397) -- (0,0);
  \draw[ray, ->] (0,0) -- (1.6,-0.907);
  \draw[ray] (1.6,-0.907) -- (2.8,-1.587);
  \draw[dashedray] (-1.5,0.85) -- (-6,3.4);

  \draw (-1.5,0.2) -- (-1.3,0.2) -- (-1.3,0);
  \draw (-6,0.2) -- (-5.8,0.2) -- (-5.8,0);

  \node[font=\footnotesize, gray!60!black] at (-1.4,-2.25) {Tỉ lệ: $OF = OF' = 20\text{ cm},\; OA = 15\text{ cm},\; OA' = 60\text{ cm}$};
\end{tikzpicture}
\end{document}
"""

# 5. Hình vẽ Tự luận Vật lí Câu 3
TEX_TL_CAU3 = PREAMBLE + r"""
\begin{tikzpicture}[scale=1.0, font=\small]
  \draw[axis] (-7.0,0) -- (4.0,0) node[right] {$\Delta$};
  \draw[lens] (0,-1.8) -- (0,2.8);
  \draw[lens] (-0.22,3.02) -- (0,2.8) -- (0.22,3.02);
  \draw[lens] (-0.22,-2.02) -- (0,-1.8) -- (0.22,-2.02);
  \node[below right] at (0.05,-0.05) {$O$};

  \fill (-2,0) circle (1.8pt) node[below] {$F$};
  \fill (2,0) circle (1.8pt) node[below] {$F'$};

  \draw[line width=1.4pt, black, ->] (-6,0) -- (-6,2.4);
  \node[below] at (-6,0) {$A$};
  \node[above] at (-6,2.4) {$B$};

  \draw[line width=1.4pt, red!75!black, dashed, ->] (-1.5,0) -- (-1.5,0.6);
  \node[below, text=red!75!black] at (-1.5,0) {$A'$};
  \node[above left, text=red!75!black, xshift=3pt] at (-1.5,0.6) {$B'$};

  \draw[ray, ->] (-6,2.4) -- (-3,2.4);
  \draw[ray] (-3,2.4) -- (0,2.4);
  \node[above left] at (0,2.4) {$I$};
  \draw[dashedray] (-2,0) -- (0,2.4);
  \draw[ray, ->] (0,2.4) -- (0.65,3.18);
  \draw[ray] (0.65,3.18) -- (1.1,3.72);

  \draw[ray, ->] (-6,2.4) -- (-3.6,1.44);
  \draw[ray] (-3.6,1.44) -- (0,0);
  \draw[ray, ->] (0,0) -- (1.8,-0.72);
  \draw[ray] (1.8,-0.72) -- (3.2,-1.28);

  \draw (-6,0.2) -- (-5.8,0.2) -- (-5.8,0);
  \draw (-1.5,0.18) -- (-1.32,0.18) -- (-1.32,0);

  \node[font=\footnotesize, gray!60!black] at (-1.5,-2.45) {Tỉ lệ: $OF = OF' = 12\text{ cm},\; OA = 36\text{ cm},\; OA' = 9\text{ cm}$};
\end{tikzpicture}
\end{document}
"""

diagrams = [
    ("so_do_khuc_xa_pxtp", TEX_KHUC_XA_PXTP),
    ("so_do_tan_sac_thau_kinh", TEX_TAN_SAC_THAU_KINH),
    ("tl_vatli_cau1_tkht", TEX_TL_CAU1),
    ("tl_vatli_cau2_tkht", TEX_TL_CAU2),
    ("tl_vatli_cau3_tkpk", TEX_TL_CAU3),
]

for name, tex_src in diagrams:
    tex_path = os.path.join(WORK_DIR, f"{name}.tex")
    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(tex_src)
    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", f"{name}.tex"],
        cwd=WORK_DIR,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace"
    )
    pdf_path = os.path.join(WORK_DIR, f"{name}.pdf")
    if not os.path.exists(pdf_path):
        print(f"[ERROR] Failed to compile {name}.tex")
        print(res.stdout[-1500:])
        continue
    out_prefix = os.path.join(OUT_DIR, name)
    subprocess.run(
        ["pdftoppm", "-png", "-r", "300", "-singlefile", pdf_path, out_prefix],
        check=True
    )
    print(f"[OK] Generated {out_prefix}.png")

shutil.rmtree(WORK_DIR, ignore_errors=True)
print("Done all diagrams!")
