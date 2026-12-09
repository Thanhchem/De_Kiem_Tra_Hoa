# -*- coding: utf-8 -*-
"""
Render high-DPI clean chemical structure images and MS spectrum (via LaTeX chemfig + TikZ) for:
Đề kiểm tra Cuối học kỳ I - Hóa học 11 - THPT Hương Vinh (TP Huế) - Mã đề 1002
"""
import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_hoa11_hv_1002"
os.makedirs(OUT_DIR, exist_ok=True)
WORK_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\7acd8120-e9d9-4f7c-8c7c-333ac442caf4\scratch\tex_figs_hv1002"
os.makedirs(WORK_DIR, exist_ok=True)

TEX_HEADER = r"""\documentclass[border=6pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath}
\usepackage{xcolor}
\usepackage{tikz}
\usepackage{chemfig}
\renewcommand*\printatom[1]{\ensuremath{\mathrm{#1}}}
\setchemfig{atom sep=1.8em, bond style={line width=0.9pt}, double bond sep=2.2pt}
\begin{document}
"""
TEX_FOOTER = r"""
\end{document}
"""

FIGURES = {
    "p1_cau8_1234": r"""
\setchemfig{atom sep=2.2em, bond style={line width=0.85pt}, double bond sep=2.0pt}
\begin{tabular}{cccc}
$\mathrm{CH_3CH_2CH_2OH}$ &
\hspace{0.9cm}\chemfig{CH_3-[,1.2]C(=[:-90,0.8]O)-[,0.95]OH} &
\hspace{0.9cm}$\mathrm{NH_2CH_2CH_2NH_2}$ &
\hspace{0.9cm}\chemfig{CH_3-[,1.2]CH(-[:-90,0.8]CH_3)-[,0.95]OH} \\[8pt]
\textbf{(1)} & \hspace{0.9cm}\textbf{(2)} & \hspace{0.9cm}\textbf{(3)} & \hspace{0.9cm}\textbf{(4)}
\end{tabular}
""",
    "p1_cau12_abcd_hs": r"""
\begin{tabular}{ll}
\textbf{A.}\; $K_C = \dfrac{[\mathrm{NH_3}]^2}{[\mathrm{N_2}][\mathrm{H_2}]^3}$. &
\hspace{2.2cm}\textbf{B.}\; $K_C = \dfrac{[\mathrm{NH_3}]}{[\mathrm{N_2}][\mathrm{H_2}]}$. \\[18pt]
\textbf{C.}\; $K_C = \dfrac{[\mathrm{N_2}][\mathrm{H_2}]}{[\mathrm{NH_3}]}$. &
\hspace{2.2cm}\textbf{D.}\; $K_C = \dfrac{[\mathrm{N_2}][\mathrm{H_2}]^3}{[\mathrm{NH_3}]^2}$.
\end{tabular}
""",
    "p1_cau12_abcd_gv": r"""
\definecolor{ansRed}{HTML}{C62828}
\begin{tabular}{ll}
{\color{ansRed}\textbf{A.}\; $\boldsymbol{K_C = \dfrac{[\mathrm{NH_3}]^2}{[\mathrm{N_2}][\mathrm{H_2}]^3}}$.} &
\hspace{2.2cm}\textbf{B.}\; $K_C = \dfrac{[\mathrm{NH_3}]}{[\mathrm{N_2}][\mathrm{H_2}]}$. \\[18pt]
\textbf{C.}\; $K_C = \dfrac{[\mathrm{N_2}][\mathrm{H_2}]}{[\mathrm{NH_3}]}$. &
\hspace{2.2cm}\textbf{D.}\; $K_C = \dfrac{[\mathrm{N_2}][\mathrm{H_2}]^3}{[\mathrm{NH_3}]^2}$.
\end{tabular}
""",
    "p4_cau1_abcd": r"""
\setchemfig{atom sep=2.1em, bond style={line width=1.0pt}, double bond sep=2.5pt}
\begin{tabular}{ll}
\textbf{a.}\quad \chemfig{=[:30]-[:-30]-[:30]OH} &
\hspace{2.2cm}\textbf{b.}\quad \chemfig{-[:-30](-[:-90])-[:30]=[:-30]O} \\[46pt]
\textbf{c.}\quad \chemfig{-[:30]-[:-30]-[:30](=[:90]O)-[:-30]OH} &
\hspace{2.2cm}\textbf{d.}\quad \chemfig{-[:30](=[:90]O)-[:-30]O-[:30]-[:-30]}
\end{tabular}
""",
    "p4_cau3_ms": r"""
\begin{tikzpicture}[xscale=0.10, yscale=1.65, font=\footnotesize]
  % Trục tọa độ (m/z từ 48 đến 170; cường độ từ 0 đến 3.15)
  \draw[line width=0.8pt] (48,0) -- (170,0);
  \draw[line width=0.8pt] (48,0) -- (48,3.15);

  % Nhãn trục tung
  \node[above] at (48,3.18) {$\times 10^4$};
  \foreach \y/\lbl in {0/0, 1/1.0, 2/2.0, 3/3.0} {
    \draw[line width=0.6pt] (48,\y) -- (46.5,\y) node[left] {\lbl};
  }
  \foreach \y in {0.2,0.4,0.6,0.8,1.2,1.4,1.6,1.8,2.2,2.4,2.6,2.8} {
    \draw[line width=0.45pt] (48,\y) -- (47.2,\y);
  }

  % Nhãn trục hoành
  \foreach \x in {60,70,80,90,100,110,120,130,140,150,160} {
    \draw[line width=0.6pt] (\x,0) -- (\x,-0.08) node[below] {\x};
  }
  \foreach \x in {50,52,...,168} {
    \draw[line width=0.4pt] (\x,0) -- (\x,-0.035);
  }
  \node[below] at (109,-0.32) {\small m/z};

  % Các peak phổ MS (m/z, chiều cao)
  \foreach \mz/\h in {
    55/0.36,
    77/0.25, 78/0.08, 79/0.14, 81/0.06,
    91/0.20, 93/0.30,
    103/0.48, 104/1.24, 105/0.18, 107/0.10, 109/0.06,
    121/1.15,
    131/1.25, 132/0.52, 133/0.85, 135/0.06, 137/0.08,
    147/0.25, 149/2.88,
    163/0.14, 164/1.62
  } {
    \draw[line width=0.85pt] (\mz,0) -- (\mz,\h);
  }

  % Dấu chấm tròn đen đánh dấu peak ion phân tử M+ (m/z = 164)
  \fill (164,1.70) circle[x radius=0.65, y radius=0.042];

  % Ghi số m/z trên các đỉnh
  \node[above] at (55,0.36) {55};
  \node[above] at (77,0.25) {77};
  \node[above] at (81,0.08) {\scriptsize 81};
  \node[above] at (93,0.30) {93};
  \node[above] at (104,1.24) {104};
  \node[above] at (121,1.15) {121};
  \node[above] at (131,1.25) {131};
  \node[above] at (134.5,0.85) {133};
  \node[above] at (138.2,0.09) {\scriptsize 137};
  \node[above] at (149,2.88) {149};
  \node[above] at (164,1.76) {\textbf{164}};
\end{tikzpicture}
""",
}

for name, body in FIGURES.items():
    tex_path = os.path.join(WORK_DIR, f"{name}.tex")
    pdf_path = os.path.join(WORK_DIR, f"{name}.pdf")
    png_path = os.path.join(OUT_DIR, f"{name}.png")
    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(TEX_HEADER + body + TEX_FOOTER)
    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", f"{name}.tex"],
        cwd=WORK_DIR,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if res.returncode != 0 or not os.path.exists(pdf_path):
        print(f"[ERROR] {name}:")
        print(res.stdout[-1500:])
        raise RuntimeError(f"Failed compiling {name}")
    doc = pymupdf.open(pdf_path)
    pix = doc[0].get_pixmap(dpi=400, alpha=False)
    pix.save(png_path)
    doc.close()
    print(f"[OK] Rendered {png_path} ({pix.width}x{pix.height})")
