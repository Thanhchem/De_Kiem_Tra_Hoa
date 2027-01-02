# -*- coding: utf-8 -*-
"""
Vẽ hình minh họa sắc nét (300 DPI qua LaTeX TikZ + pymupdf) cho:
Đề kiểm tra Đánh giá Cuối kì I - Hóa học 12 - Trường THPT Bùi Thị Xuân (TP Huế)
Năm học 2026 - 2027 - Mã đề 1201
Hình: pin_galvani_zn_cu.png (Phần II - Câu 2, trung thực với đề gốc, không lộ đáp án)
"""

import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_ck1_hoa12_buithixuan_1201"
WORK_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\f9c1be70-6c29-4381-a701-eefd05abb6fb\scratch\tex_figs_btx1201"
os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(WORK_DIR, exist_ok=True)

TEX_CODE = r"""\documentclass[border=5pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath}
\usepackage{xcolor}
\usepackage{tikz}

\definecolor{znSol}{HTML}{ECEFF1}
\definecolor{cuSol}{HTML}{B3E5FC}
\definecolor{znMetal}{HTML}{B0BEC5}
\definecolor{cuMetal}{HTML}{D87A4A}
\definecolor{saltBridge}{HTML}{FFF9C4}
\definecolor{wireCol}{HTML}{263238}

\begin{document}
\begin{tikzpicture}[scale=0.92, font=\small]
  % ===== CỐC TRÁI: Zn / ZnSO4 =====
  \fill[znSol] (0.05, 0.05) rectangle (2.95, 2.20);
  \draw[line width=0.9pt] (0, 2.85) -- (0, 0) -- (3.0, 0) -- (3.0, 2.85);
  \draw[line width=0.5pt, color=gray] (0.05, 2.20) -- (2.95, 2.20);
  % Thanh Zn
  \fill[znMetal] (0.65, 0.55) rectangle (1.15, 3.20);
  \draw[line width=0.8pt] (0.65, 0.55) rectangle (1.15, 3.20);
  \node[font=\footnotesize\bfseries] at (0.90, 2.68) {Zn};
  \node[font=\footnotesize] at (1.50, 0.28) {dd $\mathrm{ZnSO_4}$};

  % ===== CỐC PHẢI: Cu / CuSO4 =====
  \fill[cuSol] (5.05, 0.05) rectangle (7.95, 2.20);
  \draw[line width=0.9pt] (5.0, 2.85) -- (5.0, 0) -- (8.0, 0) -- (8.0, 2.85);
  \draw[line width=0.5pt, color=blue!50!gray] (5.05, 2.20) -- (7.95, 2.20);
  % Thanh Cu
  \fill[cuMetal] (6.85, 0.55) rectangle (7.35, 3.20);
  \draw[line width=0.8pt] (6.85, 0.55) rectangle (7.35, 3.20);
  \node[font=\footnotesize\bfseries, text=white] at (7.10, 2.68) {Cu};
  \node[font=\footnotesize] at (6.50, 0.28) {dd $\mathrm{CuSO_4}$};

  % ===== CẦU MUỐI (ỐNG CHỮ U) =====
  \fill[saltBridge]
    (2.10, 1.00) -- (2.10, 3.00) arc[start angle=180, end angle=90, radius=0.45]
    -- (5.45, 3.45) arc[start angle=90, end angle=0, radius=0.45]
    -- (5.90, 1.00) -- (5.50, 1.00) -- (5.50, 2.90)
    arc[start angle=0, end angle=90, radius=0.15] -- (2.65, 3.05)
    arc[start angle=90, end angle=180, radius=0.15] -- (2.50, 1.00) -- cycle;

  \draw[line width=0.8pt]
    (2.10, 1.00) -- (2.10, 3.00) arc[start angle=180, end angle=90, radius=0.45]
    -- (5.45, 3.45) arc[start angle=90, end angle=0, radius=0.45]
    -- (5.90, 1.00);
  \draw[line width=0.8pt]
    (2.50, 1.00) -- (2.50, 2.90) arc[start angle=180, end angle=90, radius=0.15]
    -- (5.35, 3.05) arc[start angle=90, end angle=0, radius=0.15]
    -- (5.50, 1.00);
  \draw[line width=0.6pt, densely dotted] (2.10, 1.00) -- (2.50, 1.00);
  \draw[line width=0.6pt, densely dotted] (5.50, 1.00) -- (5.90, 1.00);

  \node[font=\footnotesize\bfseries] at (4.0, 3.25) {Cầu muối (KCl)};

  % ===== DÂY DẪN & VÔN KẾ =====
  \draw[line width=1.0pt, wireCol] (0.90, 3.20) -- (0.90, 4.35) -- (3.55, 4.35);
  \draw[line width=1.0pt, wireCol] (4.45, 4.35) -- (7.10, 4.35) -- (7.10, 3.20);

  \fill[white] (4.0, 4.35) circle (0.45);
  \draw[line width=1.0pt] (4.0, 4.35) circle (0.45);
  \node[font=\normalsize\bfseries] at (4.0, 4.35) {V};
\end{tikzpicture}
\end{document}
"""


def render_fig():
    tex_path = os.path.join(WORK_DIR, "pin_galvani_zn_cu.tex")
    pdf_path = os.path.join(WORK_DIR, "pin_galvani_zn_cu.pdf")
    png_path = os.path.join(OUT_DIR, "pin_galvani_zn_cu.png")
    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(TEX_CODE)

    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", "-output-directory", WORK_DIR, tex_path],
        capture_output=True, text=True
    )
    if res.returncode != 0 or not os.path.exists(pdf_path):
        print(res.stdout[-1500:])
        raise RuntimeError("pdflatex failed")

    doc = pymupdf.open(pdf_path)
    pix = doc[0].get_pixmap(dpi=300, alpha=False)
    pix.save(png_path)
    doc.close()
    print(f"[OK] Rendered {png_path} ({pix.width}x{pix.height})")


def verify_all_math():
    m_cell = 1000 * 0.81
    n_cell = m_cell / 162.0
    m_etoh = n_cell * 2 * 46 * 0.50
    assert abs(m_etoh - 230.0) < 1e-9
    print(f"[CHECK P1-C10] m_ethanol = {m_etoh:.1f} kg")

    pct_N = (14.0 / (3 * 12 + 3 + 14)) * 100.0
    assert abs(pct_N - 26.4150943) < 1e-4
    print(f"[CHECK P2-C1d] %N in nitron = {pct_N:.2f}% (de cho 27,4% -> Sai)")

    E_zncu = 0.34 - (-0.76)
    assert abs(E_zncu - 1.10) < 1e-9
    print(f"[CHECK P2-C2a] E0(Zn-Cu) = {E_zncu:.2f} V")

    n_cu2 = 0.1 * 0.2
    n_e = 9.65 * 200 / 96500.0
    assert n_e < 2 * n_cu2
    m_cu = (n_e / 2) * 64
    assert abs(m_cu - 0.64) < 1e-9
    print(f"[CHECK P3-C1] n_e = {n_e:.4f}, m_Cu = {m_cu:.2f} g")

    E_alcu = 0.34 - (-1.66)
    assert abs(E_alcu - 2.00) < 1e-9
    print(f"[CHECK P3-C2] E0(Al-Cu) = {E_alcu:.2f} V")

    n_ag = 0.5 * 0.2
    n_e2 = 1.93 * 2500 / 96500.0
    assert n_e2 < n_ag
    n_o2 = n_e2 / 4.0
    V_o2 = n_o2 * 24.79
    print(f"[CHECK TL-C2] n_Ag+ = {n_ag}, n_e = {n_e2:.4f}, n_O2 = {n_o2:.4f} mol, V_O2 (dkc) = {V_o2:.6f} L (~{V_o2:.3f} L)")

    target = {"Gly-Ala", "Gly-Gly", "Ala-Val", "Val-Gly"}
    for seq in (["Gly", "Gly", "Ala", "Val", "Gly"], ["Gly", "Ala", "Val", "Gly", "Gly"]):
        dips = {f"{seq[i]}-{seq[i+1]}" for i in range(4)}
        assert dips == target
        print(f"[CHECK TL-C3] Valid pentapeptide: {'-'.join(seq)} -> dipeptides = {sorted(dips)}")


if __name__ == "__main__":
    render_fig()
    verify_all_math()
