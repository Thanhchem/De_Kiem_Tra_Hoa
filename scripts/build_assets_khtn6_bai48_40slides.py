# -*- coding: utf-8 -*-
import os
import subprocess
from PIL import Image

ASSETS = r"c:\Antigravity_Thanh\San_Pham\PPT_KHTN6_Bai48\assets"
os.makedirs(ASSETS, exist_ok=True)

# 1. Split hinh_48_1_bong_ro.png into 48.1a and 48.1b
src_48_1 = os.path.join(ASSETS, "hinh_48_1_bong_ro.png")
if os.path.exists(src_48_1):
    im = Image.open(src_48_1)
    w, h = im.size
    # Left 52% is (a), right 49% is (b)
    im.crop((0, 0, int(w * 0.52), h)).save(os.path.join(ASSETS, "hinh_48_1a_quy_dao.png"))
    im.crop((int(w * 0.51), 0, w, h)).save(os.path.join(ASSETS, "hinh_48_1b_sodo.png"))
    print("Split hinh_48_1 into 1a and 1b.")

HEADER = r"""\documentclass[tikz,border=10pt]{standalone}
\usepackage[utf8]{inputenc}
\usepackage[T5]{fontenc}
\usepackage{helvet}
\renewcommand{\familydefault}{\sfdefault}
\usepackage{tikz}
\usetikzlibrary{arrows.meta,positioning}

\definecolor{deepbg}{HTML}{0F2942}
\definecolor{tealc}{HTML}{0F766E}
\definecolor{goldc}{HTML}{D97706}
\definecolor{solarc}{HTML}{EA580C}
\definecolor{c1}{HTML}{059669}
\definecolor{c2}{HTML}{0284C7}
\definecolor{c3}{HTML}{7C3AED}
\definecolor{c4}{HTML}{2563EB}
\definecolor{c5}{HTML}{D97706}
\definecolor{c6}{HTML}{0D9488}
\definecolor{c7}{HTML}{E11D48}
\definecolor{slatec}{HTML}{334155}
\definecolor{bgsoft}{HTML}{F8FAFC}
"""

DIAGRAMS = {
    "diagram_den_pin": HEADER + r"""
\begin{document}
\begin{tikzpicture}[scale=1.15, >=Stealth]
  \fill[c3!5, rounded corners=12pt] (0,0) rectangle (10.8,4.0);
  \draw[c3, line width=1.6pt, rounded corners=12pt] (0,0) rectangle (10.8,4.0);
  \node[fill=c3, text=white, font=\bfseries\small, rounded corners=6pt, inner sep=5pt] at (5.4,3.48) {SƠ ĐỒ DÒNG NĂNG LƯỢNG CỦA ĐÈN PIN BẬT SÁNG};

  \node[fill=c3!18, draw=c3, line width=1.4pt, rounded corners=8pt, text=c3, font=\bfseries\footnotesize, align=center, minimum width=2.3cm, minimum height=1.25cm] (p1) at (1.55,1.65) {HOÁ NĂNG\\{\scriptsize\color{slatec}(Trong pin)}};
  \node[fill=c4!18, draw=c4, line width=1.4pt, rounded corners=8pt, text=c4, font=\bfseries\footnotesize, align=center, minimum width=2.3cm, minimum height=1.25cm] (p2) at (5.05,1.65) {ĐIỆN NĂNG\\{\scriptsize\color{slatec}(Trong dây dẫn)}};
  \node[fill=c5!20, draw=c5, line width=1.4pt, rounded corners=8pt, text=c5, font=\bfseries\footnotesize, align=center, minimum width=2.85cm, minimum height=0.95cm] (p3a) at (8.95,2.35) {QUANG NĂNG\\{\scriptsize\color{slatec}(Ánh sáng phát ra)}};
  \node[fill=c7!18, draw=c7, line width=1.4pt, rounded corners=8pt, text=c7, font=\bfseries\footnotesize, align=center, minimum width=2.85cm, minimum height=0.95cm] (p3b) at (8.95,0.95) {NHIỆT NĂNG\\{\scriptsize\color{slatec}(Bóng đèn nóng lên)}};

  \draw[deepbg, line width=2.2pt, ->] (p1.east) -- (p2.west);
  \draw[c5, line width=2.2pt, ->] (p2.east) -- (p3a.west);
  \draw[c7, line width=2.2pt, ->] (p2.east) -- (p3b.west);
\end{tikzpicture}
\end{document}
""",
    "diagram_may_say": HEADER + r"""
\begin{document}
\begin{tikzpicture}[scale=1.15, >=Stealth]
  \fill[c4!5, rounded corners=12pt] (0,0) rectangle (10.8,4.3);
  \draw[c4, line width=1.6pt, rounded corners=12pt] (0,0) rectangle (10.8,4.3);
  \node[fill=c4, text=white, font=\bfseries\small, rounded corners=6pt, inner sep=5pt] at (5.4,3.78) {SƠ ĐỒ DÒNG NĂNG LƯỢNG CỦA MÁY SẤY TÓC};

  \node[fill=c4!18, draw=c4, line width=1.5pt, rounded corners=8pt, text=c4, font=\bfseries\footnotesize, align=center, minimum width=2.6cm, minimum height=1.35cm] (m1) at (1.9,1.85) {ĐIỆN NĂNG\\{\scriptsize\color{slatec}(Nguồn điện)}};

  \node[fill=c1!18, draw=c1, line width=1.4pt, rounded corners=8pt, text=c1, font=\bfseries\footnotesize, align=left, minimum width=5.4cm, minimum height=0.80cm, anchor=west] (m2a) at (4.85,2.85) {(1) ĐỘNG NĂNG \quad{\scriptsize\color{slatec}(Quạt quay thổi gió)}};
  \node[fill=c7!18, draw=c7, line width=1.4pt, rounded corners=8pt, text=c7, font=\bfseries\footnotesize, align=left, minimum width=5.4cm, minimum height=0.80cm, anchor=west] (m2b) at (4.85,1.85) {(2) NHIỆT NĂNG \quad{\scriptsize\color{slatec}(Dây nung toả nhiệt)}};
  \node[fill=c6!18, draw=c6, line width=1.4pt, rounded corners=8pt, text=c6, font=\bfseries\footnotesize, align=left, minimum width=5.4cm, minimum height=0.80cm, anchor=west] (m2c) at (4.85,0.85) {(3) NĂNG LƯỢNG ÂM {\scriptsize\color{slatec}(Tiếng quạt, tiếng ồn)}};

  \draw[c1, line width=2.2pt, ->] (m1.east) -- (m2a.west);
  \draw[c7, line width=2.2pt, ->] (m1.east) -- (m2b.west);
  \draw[c6, line width=2.2pt, ->] (m1.east) -- (m2c.west);
\end{tikzpicture}
\end{document}
""",
    "diagram_hoanang_5nhanh": HEADER + r"""
\begin{document}
\begin{tikzpicture}[scale=1.08, >=Stealth]
  \fill[bgsoft, rounded corners=12pt] (0,0) rectangle (13.3,5.8);
  \draw[c3, line width=1.6pt, rounded corners=12pt] (0,0) rectangle (13.3,5.8);

  \node[fill=c3, draw=deepbg, line width=1.5pt, rounded corners=10pt, text=white, font=\bfseries\normalsize, align=center, minimum width=3.1cm, minimum height=1.65cm] (center) at (2.05,2.9) {HOÁ NĂNG\\{\scriptsize(Thực phẩm, pin,}\\{\scriptsize xăng dầu, củi...)}};

  \node[fill=c1!16, draw=c1, line width=1.3pt, rounded corners=7pt, text=c1, font=\bfseries\footnotesize, align=left, text width=7.55cm, minimum height=0.80cm, inner sep=6pt, anchor=west] (b1) at (4.95,4.95) {1. ĐỘNG NĂNG: {\scriptsize\color{slatec}Ăn thức ăn $\to$ đạp xe; đốt xăng $\to$ xe chạy}};
  \node[fill=c7!16, draw=c7, line width=1.3pt, rounded corners=7pt, text=c7, font=\bfseries\footnotesize, align=left, text width=7.55cm, minimum height=0.80cm, inner sep=6pt, anchor=west] (b2) at (4.95,3.92) {2. NHIỆT NĂNG: {\scriptsize\color{slatec}Đốt củi, than, gas đun nấu; quẹt que diêm}};
  \node[fill=c5!18, draw=c5, line width=1.3pt, rounded corners=7pt, text=c5, font=\bfseries\footnotesize, align=left, text width=7.55cm, minimum height=0.80cm, inner sep=6pt, anchor=west] (b3) at (4.95,2.90) {3. QUANG NĂNG: {\scriptsize\color{slatec}Ngọn lửa nến, que diêm cháy, đèn dầu sáng}};
  \node[fill=c4!16, draw=c4, line width=1.3pt, rounded corners=7pt, text=c4, font=\bfseries\footnotesize, align=left, text width=7.55cm, minimum height=0.80cm, inner sep=6pt, anchor=west] (b4) at (4.95,1.88) {4. ĐIỆN NĂNG: {\scriptsize\color{slatec}Pin, ắc quy tạo dòng điện chạy thiết bị điện}};
  \node[fill=c6!16, draw=c6, line width=1.3pt, rounded corners=7pt, text=c6, font=\bfseries\footnotesize, align=left, text width=7.55cm, minimum height=0.80cm, inner sep=6pt, anchor=west] (b5) at (4.95,0.85) {5. NĂNG LƯỢNG ÂM: {\scriptsize\color{slatec}Pháo hoa nổ, động cơ nổ phát âm thanh}};

  \draw[c1, line width=2.0pt, ->] (center.east) -- (b1.west);
  \draw[c7, line width=2.0pt, ->] (center.east) -- (b2.west);
  \draw[c5, line width=2.0pt, ->] (center.east) -- (b3.west);
  \draw[c4, line width=2.0pt, ->] (center.east) -- (b4.west);
  \draw[c6, line width=2.0pt, ->] (center.east) -- (b5.west);
\end{tikzpicture}
\end{document}
""",
    "diagram_baotoan_bongnay": HEADER + r"""
\begin{document}
\begin{tikzpicture}[scale=1.06, >=Stealth]
  \fill[bgsoft, rounded corners=12pt] (0,0) rectangle (13.2,5.8);
  \draw[deepbg, line width=1.6pt, rounded corners=12pt] (0,0) rectangle (13.2,5.8);

  \node[fill=deepbg, text=white, font=\bfseries\small, rounded corners=6pt, inner sep=5.5pt] at (6.6,5.25) {MINH HOẠ “NGÂN SÁCH NĂNG LƯỢNG” CỦA QUẢ BÓNG TENNIS (ĐỘ CAO 1 m)};

  % Bar 1: Ban dau
  \node[font=\bfseries\footnotesize, text=deepbg, align=center] at (1.85,4.42) {1. Trước khi thả\\(Độ cao 1,0 m)};
  \fill[c2, rounded corners=4pt] (0.95,0.72) rectangle (2.75,3.82);
  \node[text=white, font=\bfseries\footnotesize, align=center] at (1.85,2.27) {THẾ NĂNG\\BAN ĐẦU\\100\%};

  \draw[goldc, line width=2.2pt, ->] (2.92,2.27) -- (3.72,2.27);

  % Bar 2: Ngay truoc cham san
  \node[font=\bfseries\footnotesize, text=deepbg, align=center] at (4.80,4.42) {2. Rơi sát mặt sàn\\(Độ cao 0 m)};
  \fill[c1, rounded corners=3pt] (3.90,0.72) rectangle (5.70,3.60);
  \fill[c7, rounded corners=2pt] (3.90,3.60) rectangle (5.70,3.82);
  \node[text=white, font=\bfseries\footnotesize, align=center] at (4.80,2.16) {ĐỘNG NĂNG\\$\approx$ 93\%};
  \node[text=c7, font=\bfseries\tiny, align=center] at (6.30,3.42) {Nhiệt\\(cản KK)};

  \draw[goldc, line width=2.2pt, ->] (5.88,2.27) -- (6.72,2.27);

  % Bar 3: Sau lan nay 1
  \node[font=\bfseries\footnotesize, text=deepbg, align=center] at (7.80,4.42) {3. Đỉnh lần nảy 1\\(Độ cao $\approx$ 0,6 m)};
  \fill[c2, rounded corners=2pt] (6.90,0.72) rectangle (8.70,2.58);
  \fill[c7, rounded corners=2pt] (6.90,2.58) rectangle (8.70,3.62);
  \fill[c6, rounded corners=2pt] (6.90,3.62) rectangle (8.70,3.82);
  \node[text=white, font=\bfseries\scriptsize, align=center] at (7.80,1.65) {THẾ NĂNG\\MỚI $\approx$ 60\%};
  \node[text=white, font=\bfseries\scriptsize, align=center] at (7.80,3.10) {NHIỆT NĂNG\\$\approx$ 35\%};

  % Reference dashed line 100%
  \draw[deepbg, dashed, line width=1.2pt] (0.70,3.82) -- (12.75,3.82);
  \node[fill=goldc, text=white, font=\bfseries\scriptsize, rounded corners=4pt, inner sep=4pt] at (10.95,3.82) {TỔNG = 100\%};

  % Legend right (fits comfortably inside 13.2)
  \node[fill=c6!20, draw=c6, rounded corners=5pt, text=c6, font=\bfseries\scriptsize, text width=3.45cm, anchor=west, inner sep=4.5pt] at (9.10,3.20) {Năng lượng âm ($\approx$ 5\%)};
  \node[fill=c7!15, draw=c7, rounded corners=5pt, text=c7, font=\bfseries\scriptsize, text width=3.45cm, anchor=west, inner sep=4.5pt] at (9.10,2.48) {Nhiệt năng va chạm ($\approx$ 35\%)};
  \node[fill=c2!15, draw=c2, rounded corners=5pt, text=c2, font=\bfseries\scriptsize, text width=3.45cm, anchor=west, inner sep=4.5pt] at (9.10,1.76) {Thế năng mới ($\approx$ 60\%)};
  \node[fill=c1!15, draw=c1, rounded corners=5pt, text=deepbg, font=\bfseries\scriptsize, text width=3.45cm, anchor=west, align=left, inner sep=4.5pt] at (9.10,0.96) {60\% + 35\% + 5\% = 100\%\\{\color{c1}Bảo toàn tuyệt đối!}};

  \draw[slatec, line width=1.2pt] (0.70,0.72) -- (8.85,0.72);
\end{tikzpicture}
\end{document}
""",
    "diagram_tongket_bai48": HEADER + r"""
\begin{document}
\begin{tikzpicture}[scale=1.04, >=Stealth]
  \fill[bgsoft, rounded corners=12pt] (0,0) rectangle (13.6,7.0);
  \draw[tealc, line width=1.6pt, rounded corners=12pt] (0,0) rectangle (13.6,7.0);

  % Center Node
  \node[fill=deepbg, draw=goldc, line width=2pt, rounded corners=10pt, text=white, font=\bfseries\small, align=center, minimum width=3.1cm, minimum height=1.65cm] (c) at (6.8,3.45) {BÀI 48\\SỰ CHUYỂN HOÁ\\NĂNG LƯỢNG};

  % Left Branch (width consistent: 4.15cm centered at x=2.45)
  \node[fill=c1, text=white, font=\bfseries\footnotesize, rounded corners=7pt, align=center, minimum width=4.35cm, minimum height=0.68cm] (l0) at (2.45,6.25) {I. CHUYỂN HOÁ NĂNG LƯỢNG};
  \node[fill=c1!14, draw=c1, line width=1.2pt, rounded corners=6pt, text=deepbg, font=\scriptsize, align=left, text width=4.05cm, inner sep=5pt] (l1) at (2.45,4.90) {\textbf{1. Chuyển dạng \& truyền vật:}\\Năng lượng chuyển từ dạng này sang dạng khác, từ vật này sang vật khác.};
  \node[fill=c4!14, draw=c4, line width=1.2pt, rounded corners=6pt, text=deepbg, font=\scriptsize, align=left, text width=4.05cm, inner sep=5pt] (l2) at (2.45,2.78) {\textbf{2. Sơ đồ dòng năng lượng:}\\• Bóng rổ: Động $\leftrightarrow$ Thế (+ Nhiệt, Âm)\\• Đèn pin: Hoá $\to$ Điện $\to$ Quang + Nhiệt\\• Máy sấy: Điện $\to$ Động + Nhiệt + Âm};
  \node[fill=c3!14, draw=c3, line width=1.2pt, rounded corners=6pt, text=deepbg, font=\scriptsize, align=left, text width=4.05cm, inner sep=5pt] (l3) at (2.45,0.88) {\textbf{3. Thực hành STEM:}\\Ống chỉ lăn: Thế năng đàn hồi $\to$ Động năng.};

  % Right Branch (width consistent: 4.15cm centered at x=11.15)
  \node[fill=solarc, text=white, font=\bfseries\footnotesize, rounded corners=7pt, align=center, minimum width=4.35cm, minimum height=0.68cm] (r0) at (11.15,6.25) {II. ĐỊNH LUẬT BẢO TOÀN};
  \node[fill=c5!18, draw=c5, line width=1.2pt, rounded corners=6pt, text=deepbg, font=\scriptsize, align=left, text width=4.05cm, inner sep=5pt] (r1) at (11.15,4.90) {\textbf{1. Nội dung Định luật:}\\Không tự sinh ra, không tự mất đi; chỉ chuyển hoá dạng hoặc truyền vật khác.};
  \node[fill=c7!14, draw=c7, line width=1.2pt, rounded corners=6pt, text=deepbg, font=\scriptsize, align=left, text width=4.05cm, inner sep=5pt] (r2) at (11.15,2.78) {\textbf{2. Thí nghiệm kiểm chứng:}\\• Hai con lắc giống nhau (Hình 48.5)\\• Em bé chơi xích đu (Hình 48.6)\\• Quả bóng tennis nảy 1 m (Hình 48.7)};
  \node[fill=c6!14, draw=c6, line width=1.2pt, rounded corners=6pt, text=deepbg, font=\scriptsize, align=left, text width=4.05cm, inner sep=5pt] (r3) at (11.15,0.88) {\textbf{3. Lưu ý thực tế:}\\Cơ năng giảm do chuyển sang Nhiệt \& Âm, nhưng TỔNG năng lượng luôn bảo toàn!};

  \draw[c1, line width=2pt, ->] (c.west) -- ++(-0.32,0) |- (l0.east);
  \draw[c1, line width=1.4pt, ->] (c.west) -- ++(-0.32,0) |- (l1.east);
  \draw[c4, line width=1.4pt, ->] (c.west) -- ++(-0.32,0) |- (l2.east);
  \draw[c3, line width=1.4pt, ->] (c.west) -- ++(-0.32,0) |- (l3.east);

  \draw[solarc, line width=2pt, ->] (c.east) -- ++(0.32,0) |- (r0.west);
  \draw[c5, line width=1.4pt, ->] (c.east) -- ++(0.32,0) |- (r1.west);
  \draw[c7, line width=1.4pt, ->] (c.east) -- ++(0.32,0) |- (r2.west);
  \draw[c6, line width=1.4pt, ->] (c.east) -- ++(0.32,0) |- (r3.west);
\end{tikzpicture}
\end{document}
"""
}

for name, tex_src in DIAGRAMS.items():
    tex_path = os.path.join(ASSETS, f"{name}.tex")
    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(tex_src.strip() + "\n")
    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", f"{name}.tex"],
        cwd=ASSETS, capture_output=True, text=True
    )
    if res.returncode != 0:
        print(f"ERROR compiling {name}:\n", res.stdout[-1200:], res.stderr[-500:])
        raise RuntimeError(f"pdflatex failed for {name}")
    pdf_path = os.path.join(ASSETS, f"{name}.pdf")
    out_prefix = os.path.join(ASSETS, name)
    subprocess.run(
        ["pdftoppm", "-png", "-r", "300", "-singlefile", pdf_path, out_prefix],
        cwd=ASSETS, check=True
    )
    # Clean auxiliary files
    for ext in (".aux", ".log", ".pdf", ".tex"):
        p = os.path.join(ASSETS, f"{name}{ext}")
        if os.path.exists(p):
            os.remove(p)
    im = Image.open(f"{out_prefix}.png")
    print(f"Rendered {name}.png: {im.size}")

print("ALL ASSETS READY!")
