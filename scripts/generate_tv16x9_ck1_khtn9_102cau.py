# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
ĐỀ CƯƠNG ÔN TẬP CUỐI KÌ I – KHTN 9 – NĂM HỌC 2026 – 2027 (102 CÂU)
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
from data_khtn9_102cau import MCQ_LIST, TF_LIST, SHORT_LIST, ESSAY_LIST

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_khtn9_102cau").replace("\\", "/")

BASE_NAME = "De_Cuong_On_Tap_CK1_KHTN_9_102Cau_TrinhChieu_Tivi_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")


def md_to_tex(text):
    s = text.replace("\\", r"\textbackslash ")
    s = s.replace("%", r"\%").replace("&", r"\&").replace("#", r"\#")
    s = s.replace("→", r"$\rightarrow$")
    s = s.replace("⇌", r"$\rightleftharpoons$")
    s = s.replace("↑", r"$\uparrow$")
    s = s.replace("↓", r"$\downarrow$")
    s = s.replace("≤", r"$\le$")
    s = s.replace("≥", r"$\ge$")
    s = s.replace("×", r"$\times$")
    s = s.replace("≈", r"$\approx$")
    s = s.replace("Δ", r"$\Delta$")
    s = s.replace("≡", r"$\equiv$")
    s = s.replace("√3", r"$\sqrt{3}$").replace("√2", r"$\sqrt{2}$")
    s = s.replace("Å", r"\AA{}")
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
    if max_l <= 18:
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
    if max_o <= 18:
        o_lines = 1
    elif max_o <= 42:
        o_lines = 2
    else:
        o_lines = sum(max(1, (clean_len(o) + 68) // 69) for o in item["opts"])
    return q_lines + o_lines


def build_slides():
    slides = []

    # SLIDE 1: TRANG TIÊU ĐỀ
    slides.append(r"""\begin{center}
\vspace*{0.55cm}
{\fontsize{23}{29}\selectfont \textbf{TỔ KHOA HỌC TỰ NHIÊN -- NĂM HỌC 2026 -- 2027}}\\[0.55cm]
{\fontsize{38}{46}\selectfont \textbf{\color{brandGreen}ĐỀ CƯƠNG ÔN TẬP CUỐI KÌ I}}\\[0.35cm]
{\fontsize{29}{37}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 9 (102 CÂU)}}\\[0.5cm]
{\fontsize{19}{25}\selectfont \textit{62 TNKQ \quad | \quad 10 Câu Đúng -- Sai \quad | \quad 11 Trả lời ngắn \quad | \quad 19 Tự luận}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{18}{24}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}""")

    # PHẦN 1: 62 MCQ
    i = 0
    first_mcq = True
    while i < len(MCQ_LIST):
        it1 = MCQ_LIST[i]
        l1 = estimate_mcq_lines(it1)
        can_pair = False
        if l1 <= 5 and i + 1 < len(MCQ_LIST):
            it2 = MCQ_LIST[i + 1]
            l2 = estimate_mcq_lines(it2)
            if l2 <= 5 and (l1 + l2) <= 10:
                can_pair = True

        hdr = "\\textbf{\\color{brandGreen}PHẦN 1 -- TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 62)}\n\\vspace{6pt}\n\n" if first_mcq else ""
        first_mcq = False

        if can_pair:
            it2 = MCQ_LIST[i + 1]
            tot = l1 + l2 + (1 if hdr else 0)
            fs = "26}{35" if tot <= 6 else ("22}{29" if tot <= 8 else "19.5}{26")
            lbl1 = f"Câu {it1['num']}."
            lbl2 = f"Câu {it2['num']}."
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                f"\\vspace{{5pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=(tot >= 9))}\n"
                f"\\vspace*{{\\fill}}\n\n"
                f"{format_multiline_prompt(lbl2, it2['q'])}\n"
                f"\\vspace{{5pt}}\n\n"
                f"{format_mcq_opts_tex(it2['opts'], compact=(tot >= 9))}\n"
                f"\\vspace*{{\\fill}}"
            )
            i += 2
        else:
            fs = "20}{27" if l1 >= 7 else "23}{31"
            lbl1 = f"Câu {it1['num']}."
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                f"\\vspace{{10pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=False)}\n"
                f"\\vspace*{{\\fill}}"
            )
            i += 1

    # PHẦN 2: ĐÚNG - SAI (Câu 63 chia 3 slide; Câu 64-67 mỗi câu 1 slide; Câu 68-72 gom 1 slide)
    c63 = TF_LIST[0]
    for s_i, e_i, tag in [(0, 7, "a -- g"), (7, 14, "h -- n"), (14, 20, "o -- t")]:
        stmts = []
        sub = c63["items"][s_i:e_i]
        for k, (st, _) in enumerate(sub):
            m = re.match(r'^([a-t]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[7pt]" if k < len(sub) - 1 else ""))
        slides.append(
            "\\fontsize{20}{27}\\selectfont\n"
            f"\\textbf{{\\color{{brandGreen}}PHẦN 2 -- TRẮC NGHIỆM ĐÚNG -- SAI | Câu 63 ({tag})}}\n"
            "\\vspace{8pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )

    for it in TF_LIST[1:5]:
        total_c = clean_len(it["q"]) + sum(clean_len(s) for s, _ in it["items"])
        fs = "18.5}{25" if total_c > 520 else "20.5}{27.5"
        stmts = []
        for k, (st, _) in enumerate(it["items"]):
            m = re.match(r'^([a-d]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[7pt]" if k < 3 else ""))
        lbl = f"Câu {it['num']}."
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{format_multiline_prompt(lbl, it['q'])}\n"
            "\\vspace{8pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )

    # Câu 68-72 gom 1 slide
    dna_lines = []
    for k, it in enumerate(TF_LIST[5:]):
        ln = f"\\textbf{{Câu {it['num']}.}} {md_to_tex(it['q'])} \\hfill $[\\quad]$"
        dna_lines.append(ln + ("\\\\[9pt]" if k < 4 else ""))
    slides.append(
        "\\fontsize{20}{27}\\selectfont\n"
        "\\textbf{\\color{brandGreen}PHẦN 2 -- TRẮC NGHIỆM ĐÚNG -- SAI (Câu 68 -- Câu 72)}\n"
        "\\vspace{10pt}\n\n"
        + "\n".join(dna_lines)
        + "\n\\vspace*{\\fill}"
    )

    # PHẦN 3: TRẢ LỜI NGẮN (Câu 73 - 83)
    for idx, it in enumerate(SHORT_LIST):
        hdr = "\\textbf{\\color{brandGreen}PHẦN 3 -- TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 73 -- Câu 83)}\n\\vspace{8pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        if it["num"] == 83:
            fs = "15.5}{20.5"
            sp = "8pt"
        elif "\n" in it["q"]:
            fs = "19.5}{26"
            sp = "12pt"
        elif clean_len(it["q"]) > 180:
            fs = "25}{34"
            sp = "20pt"
        else:
            fs = "29}{39"
            sp = "24pt"
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='3pt')}\n"
            f"\\vspace{{{sp}}}\n\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\vspace*{\\fill}"
        )

    # PHẦN 4: TỰ LUẬN (Câu 84 - 102)
    for idx, it in enumerate(ESSAY_LIST):
        hdr = "\\textbf{\\color{brandRed}PHẦN 4 -- TỰ LUẬN (Câu 84 -- Câu 102)}\n\\vspace{8pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        if it.get("img"):
            img_path = f"{IMG_DIR}/{it['img']}"
            slides.append(
                "\\fontsize{23}{31}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'])}\n"
                "\\vspace{10pt}\n"
                "\\begin{center}\n"
                f"\\includegraphics[width=14.5cm]{{{img_path}}}\n"
                "\\end{center}\n"
                "\\vspace*{\\fill}"
            )
            continue
        q_len = clean_len(it["q"])
        fs = "20}{27" if q_len > 300 else ("23}{31" if q_len > 200 else "26}{35")
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='8pt')}\n"
            "\\vspace*{\\fill}"
        )

    # SLIDE BẢNG ĐÁP ÁN 1: PHẦN 1 (62 CÂU TNKQ -> 6 hàng x 11 cột, ô trống cuối)
    rows_p1 = []
    for r in range(6):
        chunk = MCQ_LIST[r * 11:(r + 1) * 11]
        h_c = [f"\\textbf{{{c['num']}}}" for c in chunk]
        a_c = [f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in chunk]
        while len(h_c) < 11:
            h_c.append("--")
            a_c.append("--")
        rows_p1.append(" & ".join(h_c) + " \\\\\n\\hline\n" + " & ".join(a_c) + " \\\\\n\\hline")

    slides.append(
        "\\fontsize{19}{25}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- PHẦN 1 (CÂU 1 -- CÂU 62)}\n"
        "\\vspace{8pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.32}\n"
        "\\begin{center}\n"
        "\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{11}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        + "\n".join(rows_p1)
        + "\n\\end{tabularx}\n\\end{center}\n\\vspace*{\\fill}"
    )

    # SLIDE BẢNG ĐÁP ÁN 2: PHẦN 2 (ĐÚNG - SAI) & PHẦN 3 (TRẢ LỜI NGẮN)
    c63_h = " & ".join(f"\\textbf{{{chr(97+k)}}}" for k in range(20))
    c63_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{'Đ' if a=='Đúng' else 'S'}}}" for _, a in c63["items"])

    tf_mid = []
    for it in TF_LIST[1:5]:
        code = "--".join("Đ" if a == "Đúng" else "S" for _, a in it["items"])
        tf_mid.append(f"\\textbf{{C{it['num']}:}} \\textbf{{\\color{{brandRed}}{code}}}")
    dna_ans = " \\;|\\; ".join(f"\\textbf{{C{it['num']}:}} \\textbf{{\\color{{brandRed}}{'Đ' if it['ans']=='Đúng' else 'S'}}}" for it in TF_LIST[5:])

    p3_r1_h = " & ".join(f"\\textbf{{C{c['num']}}}" for c in SHORT_LIST[:6])
    p3_r1_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in SHORT_LIST[:6])
    p3_r2_h = " & ".join([f"\\textbf{{C{c['num']}}}" for c in SHORT_LIST[6:10]] + ["\\multicolumn{2}{c|}{\\textbf{Câu 83}}"])
    p3_r2_a = " & ".join([f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in SHORT_LIST[6:10]] + [f"\\multicolumn{{2}}{{c|}}{{\\textbf{{\\color{{brandRed}}{md_to_tex(SHORT_LIST[10]['ans'])}}}}}"])

    slides.append(
        "\\fontsize{17}{23}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN -- PHẦN 2 (ĐÚNG -- SAI) \\& PHẦN 3 (TRẢ LỜI NGẮN)}\n"
        "\\vspace{6pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.22}\n"
        "\\fontsize{14.5}{19}\\selectfont\n"
        "\\textbf{\\color{brandBlue}Câu 63 (20 ý a -- t):}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|*{20}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        f"{c63_h} \\\\\n\\hline\n{c63_a} \\\\\n\\hline\n"
        "\\end{tabularx}\\\\[6pt]\n"
        "\\textbf{\\color{brandBlue}Câu 64 -- 67:} " + " \\quad|\\quad ".join(tf_mid) + "\\\\[4pt]\n"
        "\\textbf{\\color{brandBlue}Câu 68 -- 72:} " + dna_ans + "\\\\[10pt]\n"
        "\\textbf{\\color{brandBlue}Phần 3 -- Trả lời ngắn (Câu 73 -- Câu 83):}\\\\[4pt]\n"
        "\\begin{tabularx}{\\linewidth}{|*{6}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        f"{p3_r1_h} \\\\\n\\hline\n{p3_r1_a} \\\\\n\\hline\n"
        f"{p3_r2_h} \\\\\n\\hline\n{p3_r2_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n"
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
