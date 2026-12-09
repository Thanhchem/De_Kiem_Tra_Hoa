# -*- coding: utf-8 -*-
"""
Render high-DPI clean chemical structure images for:
Đề kiểm tra Cuối học kỳ II - Hóa học 11 - THPT Nguyễn Trường Tộ (Huế) - Mã đề 114
"""
import os
import subprocess
import pymupdf

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham\images_hoa11_ntt_114"
os.makedirs(OUT_DIR, exist_ok=True)
WORK_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\7acd8120-e9d9-4f7c-8c7c-333ac442caf4\scratch\tex_figs"
os.makedirs(WORK_DIR, exist_ok=True)

TEX_HEADER = r"""\documentclass[border=6pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath}
\usepackage{xcolor}
\usepackage{chemfig}
\definecolor{ansRed}{HTML}{C62828}
\renewcommand*\printatom[1]{\ensuremath{\mathsf{#1}}}
\setchemfig{atom sep=1.7em, bond style={line width=0.85pt}, double bond sep=2.2pt}
\begin{document}
"""

TEX_FOOTER = r"""
\end{document}
"""

FIGURES = {
    # Câu 3 - Bản học sinh (4 công thức hàng ngang)
    "cau3_abcd_hs": r"""
\begin{tabular}{cccc}
\textbf{A.}\;\chemfig{*6(=-=(-[:30]OH)-(-[:90]OH)=-)} &
\hspace{1.2cm}\textbf{B.}\;\chemfig{*6(=-=-(-[:90]CH_2OH)=-)} &
\hspace{1.2cm}\textbf{C.}\;\chemfig{*6((-[:210]HO)=(-[:270]OH)-=-(-[:90]OH)=-)} &
\hspace{1.2cm}\textbf{D.}\;\chemfig{*6((-[:210]HO)=(-[:270]CH_3)-=-(-[:90]CH_3)=-)}
\end{tabular}
""",
    # Câu 3 - Bản giáo viên (Phương án B tô đỏ nổi bật)
    "cau3_abcd_gv": r"""
\begin{tabular}{cccc}
\textbf{A.}\;\chemfig{*6(=-=(-[:30]OH)-(-[:90]OH)=-)} &
\hspace{1.2cm}{\color{ansRed}\textbf{B.}\;\setchemfig{bond style={line width=0.95pt, color=ansRed}}\chemfig{*6(=-=-(-[:90]CH_2OH)=-)} } &
\hspace{1.2cm}\textbf{C.}\;\chemfig{*6((-[:210]HO)=(-[:270]OH)-=-(-[:90]OH)=-)} &
\hspace{1.2cm}\textbf{D.}\;\chemfig{*6((-[:210]HO)=(-[:270]CH_3)-=-(-[:90]CH_3)=-)}
\end{tabular}
""",
    # Câu 14 - 4 chất (1), (2), (3), (4)
    "cau14_1234": r"""
\begin{tabular}{cccc}
\chemfig{*6(=-(-[:-30]Cl)=-(-[:90]CH_3)=-)} &
\hspace{1.0cm}\chemfig{*6((-[:210]Cl)=-=(-[:30]CH_3)-=-)} &
\hspace{1.0cm}\chemfig{*6(=-=-(-[:90]CH_2Cl)=-)} &
\hspace{1.0cm}\chemfig{*6(=-=(-[:30]Cl)-(-[:90]CH_3)=-)} \\[6pt]
\textbf{(1)} & \hspace{1.0cm}\textbf{(2)} & \hspace{1.0cm}\textbf{(3)} & \hspace{1.0cm}\textbf{(4)}
\end{tabular}
""",
    # Phần II Câu 1 - Carveol (clean skeletal formula)
    "p2_cau1_carveol": r"""
\setchemfig{atom sep=2.2em, bond style={line width=1.15pt}, double bond sep=2.8pt}
\chemfig{*6((-[:210])=--(-[:30](=[:90])-[:-30])--(-[:150]HO)-)}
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
    )
    if res.returncode != 0 or not os.path.exists(pdf_path):
        print(f"[ERROR] {name}:")
        print(res.stdout[-1500:])
        print(res.stderr[-1000:])
        raise RuntimeError(f"Failed compiling {name}")
    doc = pymupdf.open(pdf_path)
    page = doc[0]
    pix = page.get_pixmap(dpi=400, alpha=False)
    pix.save(png_path)
    doc.close()
    print(f"[OK] Rendered {png_path} ({pix.width}x{pix.height})")
