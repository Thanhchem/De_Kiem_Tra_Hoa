# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
UBND PHƯỜNG KIM LONG – TRƯỜNG THCS KIM LONG
HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – MÔN: KHOA HỌC TỰ NHIÊN LỚP 8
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
from data_khtn8_ck1_kimlong import (
    KHTN1_THEORY, KHTN1_MCQ, KHTN1_TF, KHTN1_SHORT, KHTN1_ESSAY,
    KHTN2_MCQ, KHTN2_SHORT, KHTN2_ESSAY,
    KHTN3_MCQ, KHTN3_TF, KHTN3_SHORT, KHTN3_ESSAY,
)

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")

BASE_NAME = "Huong_Dan_On_Tap_CK1_KHTN_8_KimLong_TrinhChieu_Tivi_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")


def md_to_tex(text):
    s = text.replace("\\", r"\textbackslash ")
    s = s.replace("%", r"\%").replace("&", r"\&").replace("#", r"\#")
    s = s.replace("→", r"$\rightarrow$")
    s = s.replace("↓", r"$\downarrow$")
    s = s.replace("↑", r"$\uparrow$")
    s = s.replace("↔", r"$\leftrightarrow$")
    s = s.replace("≤", r"$\le$")
    s = s.replace("≥", r"$\ge$")
    s = s.replace("×", r"$\times$")
    s = s.replace("≈", r"$\approx$")
    s = s.replace("•", r"$\bullet$")
    s = s.replace("°C", r"$^\circ\text{C}$")
    s = s.replace("°", r"$^\circ$")
    s = s.replace("“", "``").replace("”", "''")
    s = s.replace("–", "--")

    s = re.sub(r'\*\*([^*]+)\*\*', r'\\textbf{\1}', s)
    s = re.sub(r'_([^_]+)_', r'\\textit{\1}', s)
    s = re.sub(r'~([^~]+)~', r'\\textsubscript{\1}', s)
    s = re.sub(r'\^([^\^]+)\^', r'\\textsuperscript{\1}', s)
    return s


def clean_len(text):
    return len(re.sub(r'(\*\*|[_~^])', '', text))


def format_multiline_prompt(label, q_text, line_gap="4pt"):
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
    row_gap = "4pt" if compact else "8pt"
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
    q_lines = sum(max(1, (clean_len(ln) + 52) // 53) for ln in q.split("\n"))
    max_o = max(clean_len(o) for o in item["opts"])
    if max_o <= 16:
        o_lines = 1
    elif max_o <= 42:
        o_lines = 2
    else:
        o_lines = sum(max(1, (clean_len(o) + 55) // 56) for o in item["opts"])
    return q_lines + o_lines


def add_mcq_slides(slides, mcq_list, section_title):
    i = 0
    first = True
    while i < len(mcq_list):
        it1 = mcq_list[i]
        l1 = estimate_mcq_lines(it1)
        can_pair = False
        if "\n" not in it1["q"] and l1 <= 4 and i + 1 < len(mcq_list):
            it2 = mcq_list[i + 1]
            l2 = estimate_mcq_lines(it2)
            if "\n" not in it2["q"] and l2 <= 4 and (l1 + l2) <= 8:
                can_pair = True

        hdr = (
            f"{{\\fontsize{{20}}{{26}}\\selectfont\\textbf{{\\color{{brandGreen}}{section_title}}}}}\n\\vspace{{8pt}}\n\n"
            if first else ""
        )
        first = False

        if can_pair:
            it2 = mcq_list[i + 1]
            tot = l1 + l2 + (1 if hdr else 0)
            fs = "28}{36" if tot <= 6 else ("24}{32" if tot <= 8 else "21}{28")
            lbl1 = f"Câu {it1['num']}."
            lbl2 = f"Câu {it2['num']}."
            slides.append(
                f"{hdr}"
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                "\\vspace{6pt}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=(tot >= 8))}\n"
                "\\vspace*{\\fill}\n\n"
                f"{format_multiline_prompt(lbl2, it2['q'])}\n"
                "\\vspace{6pt}\n\n"
                f"{format_mcq_opts_tex(it2['opts'], compact=(tot >= 8))}\n"
                "\\vspace*{\\fill}"
            )
            i += 2
        else:
            tot_c = clean_len(it1["q"]) + sum(clean_len(o) for o in it1["opts"])
            if tot_c > 360 or len(it1["q"].split("\n")) >= 4:
                fs = "23}{30"
                comp = True
            else:
                fs = "26}{34"
                comp = False
            lbl1 = f"Câu {it1['num']}."
            slides.append(
                f"{hdr}"
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{format_multiline_prompt(lbl1, it1['q'], line_gap='4pt')}\n"
                "\\vspace{10pt}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=comp)}\n"
                "\\vspace*{\\fill}"
            )
            i += 1


def add_tf_slides(slides, tf_list, section_title):
    for idx, it in enumerate(tf_list):
        hdr = (
            f"{{\\fontsize{{20}}{{26}}\\selectfont\\textbf{{\\color{{brandGreen}}{section_title}}}}}\n\\vspace{{8pt}}\n\n"
            if idx == 0 else ""
        )
        stmts = []
        tot_c = clean_len(it["q"]) + sum(clean_len(st) for st, _ in it["items"])
        fs = "22}{30" if tot_c > 380 else "25}{33"
        for s_i, (st, _) in enumerate(it["items"]):
            m = re.match(r'^([a-d]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[7pt]" if s_i < 3 else ""))
        lbl = f"Câu {it['num']}."
        slides.append(
            f"{hdr}"
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            "\\vspace{10pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )


def add_short_slides(slides, short_list, section_title):
    for idx, it in enumerate(short_list):
        hdr = (
            f"{{\\fontsize{{20}}{{26}}\\selectfont\\textbf{{\\color{{brandGreen}}{section_title}}}}}\n\\vspace{{10pt}}\n\n"
            if idx == 0 else ""
        )
        q_len = clean_len(it["q"])
        n_lines = len(it["q"].split("\n"))
        if n_lines >= 5:
            fs = "21}{28"
            sp = "14pt"
        elif q_len > 220:
            fs = "25}{34"
            sp = "20pt"
        else:
            fs = "30}{40"
            sp = "26pt"
        lbl = f"Câu {it['num']}."
        slides.append(
            f"{hdr}"
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            f"\\vspace{{{sp}}}\n\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\vspace*{\\fill}"
        )


def add_essay_slides(slides, essay_list, section_title):
    for idx, it in enumerate(essay_list):
        hdr = (
            f"{{\\fontsize{{20}}{{26}}\\selectfont\\textbf{{\\color{{brandRed}}{section_title}}}}}\n\\vspace{{8pt}}\n\n"
            if idx == 0 else ""
        )
        q_len = clean_len(it["q"])
        n_lines = len(it["q"].split("\n"))
        img_block = ""
        if it.get("img") and os.path.exists(it["img"]):
            rel_img = it["img"].replace("\\", "/")
            img_block = f"\n\\vspace{{8pt}}\n\\begin{{center}}\n\\includegraphics[width=12.0cm]{{{rel_img}}}\n\\end{{center}}"
            fs = "21}{28"
        elif q_len > 250 or n_lines >= 4:
            fs = "22}{30"
        else:
            fs = "26}{35"
        lbl = f"Câu {it['num']}."
        slides.append(
            f"{hdr}"
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='5pt')}"
            f"{img_block}\n"
            "\\vspace*{\\fill}"
        )


def build_slides():
    slides = []

    # Slide 1: Tiêu đề
    slides.append(r"""\begin{center}
\vspace*{0.55cm}
{\fontsize{21}{27}\selectfont \textbf{UBND PHƯỜNG KIM LONG -- TRƯỜNG THCS KIM LONG}}\\[0.55cm]
{\fontsize{36}{44}\selectfont \textbf{\color{brandGreen}HƯỚNG DẪN ÔN TẬP CUỐI KÌ I}}\\[0.4cm]
{\fontsize{28}{36}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 8}}\\[0.5cm]
{\fontsize{18}{24}\selectfont \textit{KHTN 1 (Hóa học) \quad | \quad KHTN 2 (Vật lí) \quad | \quad KHTN 3 (Sinh học)}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{18}{24}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}""")

    # Slide 2: Lý thuyết KHTN 1
    th_lines = "\n".join(f"$\\bullet$ {md_to_tex(ln)}\\\\[6pt]" for ln in KHTN1_THEORY)
    slides.append(
        "{\\fontsize{22}{28}\\selectfont\\textbf{\\color{brandRed}KHTN 1 (HOÁ HỌC) -- A/ LÝ THUYẾT (Bài 1 -- Bài 7)}}\n"
        "\\vspace{12pt}\n\n"
        "\\fontsize{22}{30}\\selectfont\n"
        f"{th_lines}\n"
        "\\vspace*{\\fill}"
    )

    # KHTN 1
    add_mcq_slides(slides, KHTN1_MCQ, "KHTN 1 -- I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 12)")
    add_tf_slides(slides, KHTN1_TF, "KHTN 1 -- II. TRẮC NGHIỆM ĐÚNG/SAI (Câu 13 -- Câu 15)")
    add_short_slides(slides, KHTN1_SHORT, "KHTN 1 -- III. TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 16 -- Câu 18)")
    add_essay_slides(slides, KHTN1_ESSAY, "KHTN 1 -- IV. TỰ LUẬN (Câu 19 -- Câu 22)")

    # KHTN 2
    add_mcq_slides(slides, KHTN2_MCQ, "KHTN 2 (VẬT LÍ) -- TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 7)")
    add_short_slides(slides, KHTN2_SHORT, "KHTN 2 (VẬT LÍ) -- TRẢ LỜI NGẮN / TÍNH TOÁN (Câu 8 -- Câu 11)")
    add_essay_slides(slides, KHTN2_ESSAY, "KHTN 2 (VẬT LÍ) -- TỰ LUẬN VẬN DỤNG (Câu 12 -- Câu 13)")

    # KHTN 3
    add_mcq_slides(slides, KHTN3_MCQ, "KHTN 3 (SINH HỌC) -- PHẦN I. TRẮC NGHIỆM (Câu 1 -- Câu 7)")
    add_tf_slides(slides, KHTN3_TF, "KHTN 3 (SINH HỌC) -- PHẦN II. ĐÚNG / SAI (Câu 1 -- Câu 2)")
    add_short_slides(slides, KHTN3_SHORT, "KHTN 3 (SINH HỌC) -- PHẦN III. TRẢ LỜI NGẮN (Câu 1 -- Câu 5)")
    add_essay_slides(slides, KHTN3_ESSAY, "KHTN 3 (SINH HỌC) -- PHẦN IV. TỰ LUẬN (Câu 1 -- Câu 4)")

    # Slide Bảng đáp án tổng hợp 1: KHTN 1
    h1 = " & ".join(f"\\textbf{{{c['num']}}}" for c in KHTN1_MCQ)
    a1 = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in KHTN1_MCQ)
    tf1_rows = []
    for c in KHTN1_TF:
        seq = " -- ".join("Đ" if a == "Đúng" else "S" for _, a in c["items"])
        tf1_rows.append(f"\\textbf{{Câu {c['num']}}} & \\textbf{{\\color{{brandRed}}{seq}}}")
    sh1_cells_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in KHTN1_SHORT)
    sh1_cells_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in KHTN1_SHORT)

    slides.append(
        "\\fontsize{20}{26}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- KHTN 1 (PHÂN MÔN HOÁ HỌC)}\n"
        "\\vspace{10pt}\n\n"
        "\\textbf{\\color{brandBlue}I. Trắc nghiệm nhiều lựa chọn (Câu 1 -- Câu 12):}\n\\vspace{4pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.35}\n"
        "\\fontsize{17}{22}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{12}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{h1} \\\\\n\\hline\n{a1} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{12pt}\n\n"
        "\\fontsize{19}{25}\\selectfont\\textbf{\\color{brandBlue}II. Đúng / Sai (a -- b -- c -- d):}\n\\vspace{4pt}\n\n"
        "\\fontsize{17}{22}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{2.3cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.3cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.3cm}|>{\\centering\\arraybackslash}X|}\n\\hline\n"
        + " & ".join(tf1_rows) + " \\\\\n\\hline\n\\end{tabularx}\n\\vspace{12pt}\n\n"
        "\\fontsize{19}{25}\\selectfont\\textbf{\\color{brandBlue}III. Trả lời ngắn (Câu 16 -- Câu 18):}\n\\vspace{4pt}\n\n"
        "\\fontsize{17}{22}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{3}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{sh1_cells_h} \\\\\n\\hline\n{sh1_cells_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace*{\\fill}"
    )

    # Slide Bảng đáp án tổng hợp 2: KHTN 2 & KHTN 3
    h2 = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in KHTN2_MCQ)
    a2 = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in KHTN2_MCQ)
    sh2_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in KHTN2_SHORT)
    sh2_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in KHTN2_SHORT)

    h3 = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in KHTN3_MCQ)
    a3 = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in KHTN3_MCQ)
    tf3_c1 = " -- ".join("Đ" if a == "Đúng" else "S" for _, a in KHTN3_TF[0]["items"])
    tf3_c2 = " -- ".join("Đ" if a == "Đúng" else "S" for _, a in KHTN3_TF[1]["items"])
    sh3_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in KHTN3_SHORT)
    sh3_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in KHTN3_SHORT)

    slides.append(
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- KHTN 2 (VẬT LÍ) \\& KHTN 3 (SINH HỌC)}\n"
        "\\vspace{6pt}\n\n"
        "\\textbf{\\color{brandBlue}KHTN 2 -- Câu 1 -- 7 (TNKQ) \\& Câu 8 -- 11 (Trả lời ngắn):}\n\\vspace{3pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.25}\n"
        "\\fontsize{15}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{7}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{h2} \\\\\n\\hline\n{a2} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{4pt}\n\n"
        "\\begin{tabularx}{\\linewidth}{|*{4}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{sh2_h} \\\\\n\\hline\n{sh2_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{10pt}\n\n"
        "\\fontsize{18}{24}\\selectfont\\textbf{\\color{brandBlue}KHTN 3 -- Phần I (TNKQ), Phần II (Đúng/Sai), Phần III (Trả lời ngắn):}\n\\vspace{3pt}\n\n"
        "\\fontsize{15}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{7}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{h3} \\\\\n\\hline\n{a3} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{4pt}\n\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{2.5cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.5cm}|>{\\centering\\arraybackslash}X|}\n\\hline\n"
        f"\\textbf{{Câu 1 (Đ/S)}} & \\textbf{{\\color{{brandRed}}{tf3_c1}}} & \\textbf{{Câu 2 (Đ/S)}} & \\textbf{{\\color{{brandRed}}{tf3_c2}}} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{4pt}\n\n"
        "\\begin{tabularx}{\\linewidth}{|*{5}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{sh3_h} \\\\\n\\hline\n{sh3_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace*{\\fill}"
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
        print("PDFLATEX ERROR:\n", res.stdout.decode("latin-1", errors="ignore")[-2000:])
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
        print("[PERFECT] Zero overflow -- every slide fits cleanly on exactly 1 page!")


if __name__ == "__main__":
    compile_pdf()
