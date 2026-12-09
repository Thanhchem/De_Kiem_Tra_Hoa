# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I NĂM HỌC 2026 – 2027
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7 (BÀI 1 & ĐỦ 3 PHÂN MÔN)
Thầy TRẦN VĂN THẠNH - 0777.470.803

Chuẩn 100% Mục 5 GEMINI.md:
- paperwidth=29.7cm, paperheight=16.706cm (16:9 tràn viền không viền đen)
- top=1.0cm, bottom=1.0cm, left=1.2cm, right=1.2cm
- headheight=0pt, headsep=0pt, footskip=0pt, \pagestyle{empty}
- Nền trắng tinh (#FFFFFF), chữ đen tuyền (#000000), font Times New Roman, KHÔNG KHUNG
"""

import os
import re
import sys
import subprocess
import pymupdf

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from data_khtn7_3pm import (
    HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
    NL_MCQ, NL_SHORT, NL_ESSAY,
    VS_MCQ, VS_TF, VS_SHORT, VS_ESSAY
)

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_khtn7_3pm").replace("\\", "/")

BASE_NAME = "De_Cuong_On_Tap_CK1_KHTN_7_3PhanMon_TrinhChieu_Tivi_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")


def md_to_tex(text):
    s = text.replace("\\", r"\textbackslash ")
    s = s.replace("%", r"\%").replace("&", r"\&").replace("#", r"\#")
    s = s.replace("→", r"$\rightarrow$")
    s = s.replace("↔", r"$\leftrightarrow$")
    s = s.replace("≤", r"$\le$")
    s = s.replace("≥", r"$\ge$")
    s = s.replace("×", r"$\times$")
    s = s.replace("≈", r"$\approx$")
    s = s.replace("Δ", r"$\Delta$")
    s = s.replace("°C", r"$^\circ\text{C}$")
    s = s.replace("“", "``").replace("”", "''")
    s = s.replace("–", "--")
    s = re.sub(r'\*\*([^*]+)\*\*', r'\\textbf{\1}', s)
    s = re.sub(r'_([^_]+)_', r'\\textit{\1}', s)
    s = re.sub(r'~([^~]+)~', r'\\textsubscript{\1}', s)
    s = re.sub(r'\^([^\^]+)\^', r'\\textsuperscript{\1}', s)
    return s


def clean_len(text):
    return len(re.sub(r'(\*\*|[_~^])', '', text))


def format_multiline_prompt(label, q_text, line_gap="3pt"):
    parts = q_text.split("\n")
    out = [f"\\textbf{{{label}}} {md_to_tex(parts[0])}"]
    for ln in parts[1:]:
        out.append(f"\\\\[{line_gap}]\\hspace*{{0.4cm}}{md_to_tex(ln)}")
    return "\n".join(out)


def format_mcq_opts_tex(opts, compact=False):
    max_l = max(clean_len(o) for o in opts)
    parsed = []
    for o in opts:
        m = re.match(r'^([A-D])\.\s*(.*)$', o.strip())
        if m:
            parsed.append((m.group(1), md_to_tex(m.group(2))))
        else:
            parsed.append(("", md_to_tex(o)))
    row_gap = "4pt" if compact else "7pt"
    if max_l <= 16:
        return (
            "\\begin{tabularx}{\\linewidth}{@{}X X X X@{}}\n"
            f"\\textbf{{{parsed[0][0]}.}} {parsed[0][1]} & "
            f"\\textbf{{{parsed[1][0]}.}} {parsed[1][1]} & "
            f"\\textbf{{{parsed[2][0]}.}} {parsed[2][1]} & "
            f"\\textbf{{{parsed[3][0]}.}} {parsed[3][1]}\n"
            "\\end{tabularx}"
        )
    elif max_l <= 42:
        return (
            "\\begin{tabularx}{\\linewidth}{@{}X X@{}}\n"
            f"\\textbf{{{parsed[0][0]}.}} {parsed[0][1]} & "
            f"\\textbf{{{parsed[1][0]}.}} {parsed[1][1]}\\\\[{row_gap}]\n"
            f"\\textbf{{{parsed[2][0]}.}} {parsed[2][1]} & "
            f"\\textbf{{{parsed[3][0]}.}} {parsed[3][1]}\n"
            "\\end{tabularx}"
        )
    else:
        lines = []
        for idx, (ltr, body) in enumerate(parsed):
            sep = f"\\\\[{row_gap}]" if idx < 3 else ""
            lines.append(f"\\textbf{{{ltr}.}} {body}{sep}")
        return "\n".join(lines)


def estimate_mcq_lines(item):
    q = item["q"]
    q_lines = sum(max(1, (clean_len(ln) + 65) // 66) for ln in q.split("\n"))
    max_o = max(clean_len(o) for o in item["opts"])
    if max_o <= 16:
        o_lines = 1
    elif max_o <= 42:
        o_lines = 2
    else:
        o_lines = sum(max(1, (clean_len(o) + 68) // 69) for o in item["opts"])
    return q_lines + o_lines


def emit_mcq_slides(slides, section_title, mcq_list):
    i = 0
    first = True
    while i < len(mcq_list):
        it1 = mcq_list[i]
        l1 = estimate_mcq_lines(it1)
        can_pair = False
        if "\n" not in it1["q"] and l1 <= 6 and i + 1 < len(mcq_list):
            it2 = mcq_list[i + 1]
            l2 = estimate_mcq_lines(it2)
            if "\n" not in it2["q"] and l2 <= 6 and (l1 + l2) <= 10:
                can_pair = True

        hdr = f"\\textbf{{\\color{{brandRed}}{section_title}}}\n\\vspace{{6pt}}\n\n" if first else ""
        first = False

        if can_pair:
            it2 = mcq_list[i + 1]
            tot = l1 + l2 + (1 if hdr else 0)
            fs = "26}{35" if tot <= 6 else ("22}{29" if tot <= 8 else "19.5}{26")
            lbl1 = f"Câu {it1['num']}."
            lbl2 = f"Câu {it2['num']}."
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                f"\\vspace{{6pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=(tot >= 9))}\n"
                f"\\vspace*{{\\fill}}\n\n"
                f"{format_multiline_prompt(lbl2, it2['q'])}\n"
                f"\\vspace{{6pt}}\n\n"
                f"{format_mcq_opts_tex(it2['opts'], compact=(tot >= 9))}\n"
                f"\\vspace*{{\\fill}}"
            )
            i += 2
        else:
            fs = "19}{25" if "\n" in it1["q"] else ("21}{28" if l1 >= 7 else "23}{31")
            lbl1 = f"Câu {it1['num']}."
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl1, it1['q'], line_gap='3pt')}\n"
                f"\\vspace{{10pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=False)}\n"
                f"\\vspace*{{\\fill}}"
            )
            i += 1


def build_slides():
    slides = []

    # ------------------------------------------------------------------
    # SLIDE 1: TRANG TIÊU ĐỀ
    # ------------------------------------------------------------------
    slides.append(r"""\begin{center}
\vspace*{0.55cm}
{\fontsize{23}{29}\selectfont \textbf{TỔ KHOA HỌC TỰ NHIÊN -- NĂM HỌC 2026 -- 2027}}\\[0.55cm]
{\fontsize{38}{46}\selectfont \textbf{\color{brandGreen}ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I}}\\[0.35cm]
{\fontsize{29}{37}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 7}}\\[0.5cm]
{\fontsize{19}{25}\selectfont \textit{Bài 1 \quad | \quad Chất \& Sự biến đổi chất \quad | \quad Năng lượng \quad | \quad Vật sống}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{18}{24}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}""")

    # ------------------------------------------------------------------
    # PHÂN MÔN 1: KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT
    # ------------------------------------------------------------------
    emit_mcq_slides(slides, "KHTN -- CHẤT VÀ SỰ BIẾN ĐỔI CHẤT | PHẦN 1: TRẮC NGHIỆM", HOA_MCQ)

    # Hóa Phần 2: Đúng - Sai
    for idx, it in enumerate(HOA_TF):
        hdr = "\\textbf{\\color{brandGreen}HÓA HỌC -- PHẦN 2: TRẮC NGHIỆM ĐÚNG -- SAI}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        stmts = []
        for s_i, (st, _) in enumerate(it["items"]):
            m = re.match(r'^([a-d]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[7pt]" if s_i < len(it["items"]) - 1 else ""))
        slides.append(
            "\\fontsize{20}{27}\\selectfont\n"
            f"{hdr}"
            f"\\textbf{{Câu {it['num']}.}} {md_to_tex(it['q'])}\n"
            "\\vspace{8pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )

    # Hóa Phần 3: Trả lời ngắn
    for idx, it in enumerate(HOA_SHORT):
        hdr = "\\textbf{\\color{brandGreen}HÓA HỌC -- PHẦN 3: TRẮC NGHIỆM TRẢ LỜI NGẮN}\n\\vspace{10pt}\n\n" if idx == 0 else ""
        fs = "24}{32" if clean_len(it["q"]) > 200 else "27}{36"
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"\\textbf{{Câu {it['num']}.}} {md_to_tex(it['q'])}\n"
            "\\vspace{22pt}\n\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\vspace*{\\fill}"
        )

    # Hóa Phần 4: Tự luận
    for idx, it in enumerate(HOA_ESSAY):
        hdr = "\\textbf{\\color{brandBlue}HÓA HỌC -- PHẦN 4: TỰ LUẬN}\n\\vspace{10pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        if it.get("img"):
            img_path = f"{IMG_DIR}/{it['img']}"
            slides.append(
                "\\fontsize{25}{34}\\selectfont\n"
                f"{hdr}"
                "\\begin{minipage}[c]{0.68\\linewidth}\n"
                f"{format_multiline_prompt(lbl, it['q'])}\n"
                "\\end{minipage}\\hfill\n"
                "\\begin{minipage}[c]{0.27\\linewidth}\n"
                "\\centering\n"
                f"\\includegraphics[width=5.4cm]{{{img_path}}}\n"
                "\\end{minipage}\n"
                "\\vspace*{\\fill}"
            )
        else:
            slides.append(
                "\\fontsize{25}{34}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'], line_gap='8pt')}\n"
                "\\vspace*{\\fill}"
            )

    # ------------------------------------------------------------------
    # PHÂN MÔN 2: KHTN – NĂNG LƯỢNG
    # ------------------------------------------------------------------
    emit_mcq_slides(slides, "KHTN -- NĂNG LƯỢNG | TRẮC NGHIỆM NHIỀU LỰA CHỌN", NL_MCQ)

    # Năng lượng Trả lời ngắn (1 câu kèm đồ thị bên phải)
    for it in NL_SHORT:
        img_path = f"{IMG_DIR}/{it['img']}"
        lbl = f"Câu {it['num']}."
        slides.append(
            "\\fontsize{17.5}{23.5}\\selectfont\n"
            "\\textbf{\\color{brandGreen}KHTN -- NĂNG LƯỢNG | TRẮC NGHIỆM TRẢ LỜI NGẮN}\n"
            "\\vspace{6pt}\n\n"
            "\\begin{minipage}[t]{0.57\\linewidth}\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n\n"
            "\\vspace{8pt}\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\end{minipage}\\hfill\n"
            "\\begin{minipage}[t]{0.40\\linewidth}\n"
            "\\centering\\vspace{0.3cm}\n"
            f"\\includegraphics[width=10.5cm]{{{img_path}}}\n"
            "\\end{minipage}\n"
            "\\vspace*{\\fill}"
        )

    # Năng lượng Tự luận (Bài 1, 2, 3)
    for idx, it in enumerate(NL_ESSAY):
        hdr = "\\textbf{\\color{brandBlue}KHTN -- NĂNG LƯỢNG | TỰ LUẬN}\n\\vspace{8pt}\n\n" if idx == 0 else ""
        lbl = f"Bài {it['num']}."
        if it.get("img"):
            img_path = f"{IMG_DIR}/{it['img']}"
            fs = "20}{27" if it["num"] == 3 else "22}{30"
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                "\\begin{minipage}[t]{0.56\\linewidth}\n"
                f"{format_multiline_prompt(lbl, it['q'], line_gap='6pt')}\n"
                "\\end{minipage}\\hfill\n"
                "\\begin{minipage}[t]{0.41\\linewidth}\n"
                "\\centering\\vspace{0.2cm}\n"
                f"\\includegraphics[width=10.6cm,height=11.5cm,keepaspectratio]{{{img_path}}}\n"
                "\\end{minipage}\n"
                "\\vspace*{\\fill}"
            )
        else:
            slides.append(
                "\\fontsize{28}{38}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'])}\n"
                "\\vspace*{\\fill}"
            )

    # ------------------------------------------------------------------
    # PHÂN MÔN 3: KHTN – VẬT SỐNG
    # ------------------------------------------------------------------
    emit_mcq_slides(slides, "KHTN -- VẬT SỐNG | 1. TRẮC NGHIỆM NHIỀU LỰA CHỌN", VS_MCQ)

    # Vật sống Đúng - Sai (6 ý a-f)
    for it in VS_TF:
        stmts = []
        for s_i, (st, _) in enumerate(it["items"]):
            m = re.match(r'^([a-f]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[5pt]" if s_i < len(it["items"]) - 1 else ""))
        slides.append(
            "\\fontsize{16.5}{22}\\selectfont\n"
            "\\textbf{\\color{brandGreen}KHTN -- VẬT SỐNG | 2. TRẮC NGHIỆM ĐÚNG -- SAI}\n"
            "\\vspace{5pt}\n\n"
            f"\\textit{{{md_to_tex(it['q'])}}}\n"
            "\\vspace{6pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )

    # Vật sống Trả lời ngắn
    for it in VS_SHORT:
        lbl = f"Câu {it['num']}."
        slides.append(
            "\\fontsize{18.5}{25}\\selectfont\n"
            "\\textbf{\\color{brandGreen}KHTN -- VẬT SỐNG | 3. TRẮC NGHIỆM TRẢ LỜI NGẮN}\n"
            "\\vspace{6pt}\n\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            "\\vspace{10pt}\n\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\vspace*{\\fill}"
        )

    # Vật sống Tự luận (Câu 1, 2, 3)
    for idx, it in enumerate(VS_ESSAY):
        hdr = "\\textbf{\\color{brandBlue}KHTN -- VẬT SỐNG | 4. TỰ LUẬN}\n\\vspace{12pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        slides.append(
            "\\fontsize{28}{38}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'])}\n"
            "\\vspace*{\\fill}"
        )

    # ------------------------------------------------------------------
    # SLIDE CUỐI: BẢNG ĐÁP ÁN TỔNG HỢP (3 PHÂN MÔN)
    # ------------------------------------------------------------------
    hoa_mcq_h = " & ".join(f"\\textbf{{{c['num']}}}" for c in HOA_MCQ)
    hoa_mcq_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in HOA_MCQ)

    nl_mcq_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in NL_MCQ)
    nl_mcq_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in NL_MCQ)

    vs_mcq_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in VS_MCQ)
    vs_mcq_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in VS_MCQ)

    slides.append(
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- ĐỀ CƯƠNG ÔN TẬP CK1 KHTN 7 (3 PHÂN MÔN)}\n"
        "\\vspace{6pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.22}\n"
        "\\fontsize{15}{19.5}\\selectfont\n"
        "\\textbf{\\color{brandRed}1. KHTN -- CHẤT VÀ SỰ BIẾN ĐỔI CHẤT:}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|l|*{10}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        f"\\textbf{{TNKQ}} & {hoa_mcq_h} \\\\\n\\hline\n"
        f"\\textbf{{Đáp án}} & {hoa_mcq_a} \\\\\n\\hline\n"
        "\\end{tabularx}\\\\[4pt]\n"
        "\\textbf{Đúng -- Sai:} Câu 1: \\textbf{\\color{brandRed}Đ -- S -- Đ -- Đ} \\quad | \\quad Câu 2: \\textbf{\\color{brandRed}Đ -- Đ -- Đ -- S}\\\\[2pt]\n"
        "\\textbf{Trả lời ngắn:} Câu 1: \\textbf{\\color{brandRed}11} \\quad | \\quad Câu 2: \\textbf{\\color{brandRed}4} \\quad | \\quad Câu 3: \\textbf{\\color{brandRed}Chu kì 4, nhóm IA} \\quad | \\quad Câu 4: \\textbf{\\color{brandRed}3}\\\\[8pt]\n"
        "\\textbf{\\color{brandRed}2. KHTN -- NĂNG LƯỢNG:}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|l|*{5}{>{\\centering\\arraybackslash}X|}|>{\\centering\\arraybackslash}X|}\n"
        "\\hline\n"
        f"\\textbf{{TNKQ}} & {nl_mcq_h} & \\textbf{{TL ngắn (C1)}} \\\\\n\\hline\n"
        f"\\textbf{{Đáp án}} & {nl_mcq_a} & \\textbf{{\\color{{brandRed}}1 (ý a)}} \\\\\n\\hline\n"
        "\\end{tabularx}\\\\[8pt]\n"
        "\\textbf{\\color{brandRed}3. KHTN -- VẬT SỐNG:}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|l|*{7}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        f"\\textbf{{TNKQ}} & {vs_mcq_h} \\\\\n\\hline\n"
        f"\\textbf{{Đáp án}} & {vs_mcq_a} \\\\\n\\hline\n"
        "\\end{tabularx}\\\\[4pt]\n"
        "\\textbf{Đúng -- Sai (a $\\rightarrow$ f):} \\textbf{\\color{brandRed}Đ -- Đ -- S -- S -- Đ -- S} \\qquad | \\qquad \\textbf{Trả lời ngắn:} \\textbf{\\color{brandRed}1, 3, 4 (134)}\n"
        "\\vspace*{\\fill}"
    )

    return slides


def compile_pdf():
    slides = build_slides()
    preamble = r"""\documentclass{article}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
\usepackage[version=4]{mhchem}
\usepackage{tabularx}
\usepackage{array}
\usepackage{graphicx}
\usepackage{xcolor}
\usepackage[
  paperwidth=29.7cm,
  paperheight=16.706cm,
  top=1.0cm,
  bottom=1.0cm,
  left=1.2cm,
  right=1.2cm,
  footskip=0pt,
  headheight=0pt,
  headsep=0pt
]{geometry}

\pagestyle{empty}
\setlength{\parindent}{0pt}
\setlength{\parskip}{0pt}

\definecolor{brandGreen}{RGB}{46, 125, 50}
\definecolor{brandRed}{RGB}{211, 47, 47}
\definecolor{brandBlue}{RGB}{21, 101, 192}

\begin{document}
\selectlanguage{vietnamese}
"""
    tex_content = preamble + "\n\n\\newpage\n\n".join(slides) + "\n\\end{document}\n"
    with open(TEX_PATH, "w", encoding="utf-8") as f:
        f.write(tex_content)

    print(f"Expected slides: {len(slides)}")
    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", f"-output-directory={OUT_DIR}", TEX_PATH],
        cwd=OUT_DIR, capture_output=True
    )
    if not os.path.exists(PDF_PATH):
        print("PDFLATEX ERROR:\n", res.stdout.decode("latin-1", errors="ignore")[-1500:])
        sys.exit(1)

    for ext in [".aux", ".log", ".out"]:
        p = os.path.join(OUT_DIR, BASE_NAME + ext)
        if os.path.exists(p):
            os.remove(p)

    doc = pymupdf.open(PDF_PATH)
    actual = len(doc)
    doc.close()
    print(f"PDF compiled: {PDF_PATH}")
    print(f"Expected slides = {len(slides)} | Actual PDF pages = {actual}")
    if actual != len(slides):
        print("[WARNING] Page count mismatch!")
    else:
        print("[PERFECT] Zero overflow — every slide fits cleanly on exactly 1 page!")


if __name__ == "__main__":
    compile_pdf()
