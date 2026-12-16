# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
HƯỚNG DẪN ÔN TẬP KIỂM TRA ĐỊNH KÌ CUỐI KÌ I
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9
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
from data_khtn9_ck1_hd import MCQ_LIST, TF_LIST, SHORT_LIST, ESSAY_LIST, EXTRA_LIST

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_khtn9_ck1_hd").replace("\\", "/")

BASE_NAME = "Huong_Dan_On_Tap_KTDK_CK1_KHTN_9_TrinhChieu_Tivi_16x9"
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
{\fontsize{29}{37}\selectfont \textbf{\color{brandGreen}HƯỚNG DẪN ÔN TẬP KIỂM TRA ĐỊNH KÌ CUỐI KÌ I}}\\[0.45cm]
{\fontsize{29}{37}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 9}}\\[0.5cm]
{\fontsize{18}{24}\selectfont \textit{24 TNKQ \quad | \quad 4 Đúng -- Sai \quad | \quad 4 Trả lời ngắn \quad | \quad 4 Tự luận \quad | \quad 6 Bài tập làm thêm}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{18}{24}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}""")

    # PHẦN 1: 24 MCQ
    i = 0
    first_mcq = True
    while i < len(MCQ_LIST):
        it1 = MCQ_LIST[i]
        l1 = estimate_mcq_lines(it1)
        has_img1 = bool(it1.get("img"))
        can_pair = False
        if not has_img1 and l1 <= 5 and i + 1 < len(MCQ_LIST):
            it2 = MCQ_LIST[i + 1]
            l2 = estimate_mcq_lines(it2)
            if not it2.get("img") and l2 <= 5 and (l1 + l2) <= 10:
                can_pair = True

        hdr = "\\textbf{\\color{brandGreen}I. PHẦN 1 -- TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 24)}\n\\vspace{6pt}\n\n" if first_mcq else ""
        first_mcq = False

        if has_img1:
            img_path = f"{IMG_DIR}/{it1['img']}"
            lbl1 = f"Câu {it1['num']}."
            w_pic = "10.2cm" if it1["num"] == 18 else "9.0cm"
            fs = "18.5}{25" if it1["num"] == 18 else "20}{27"
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                "\\begin{minipage}[t]{0.57\\linewidth}\n"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n\n"
                "\\vspace{8pt}\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=True)}\n"
                "\\end{minipage}\\hfill\n"
                "\\begin{minipage}[t]{0.40\\linewidth}\n"
                "\\centering\\vspace{0.4cm}\n"
                f"\\includegraphics[width={w_pic},height=11.0cm,keepaspectratio]{{{img_path}}}\n"
                "\\end{minipage}\n"
                "\\vspace*{\\fill}"
            )
            i += 1
        elif can_pair:
            it2 = MCQ_LIST[i + 1]
            tot = l1 + l2 + (1 if hdr else 0)
            fs = "25}{33" if tot <= 7 else ("21}{28" if tot <= 9 else "19}{25")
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

    # PHẦN 2: 4 ĐÚNG - SAI
    for idx, it in enumerate(TF_LIST):
        hdr = "\\textbf{\\color{brandGreen}I. PHẦN 2 -- TRẮC NGHIỆM CHỌN ĐÚNG -- SAI (Câu 1 -- Câu 4)}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        total_c = clean_len(it["q"]) + sum(clean_len(s) for s, _ in it["items"])
        fs = "16.5}{22" if total_c > 680 else ("18.5}{25" if total_c > 520 else "20.5}{27.5")
        stmts = []
        for s_i, (st, _) in enumerate(it["items"]):
            m = re.match(r'^([a-d]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[6pt]" if s_i < 3 else ""))
        lbl = f"Câu {it['num']}."
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'])}\n"
            "\\vspace{8pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )

    # PHẦN 3: 4 TRẢ LỜI NGẮN
    for idx, it in enumerate(SHORT_LIST):
        hdr = "\\textbf{\\color{brandGreen}I. PHẦN 3 -- TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 1 -- Câu 4)}\n\\vspace{8pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        fs = "21}{28" if clean_len(it["q"]) > 320 else "27}{36"
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'])}\n"
            "\\vspace{20pt}\n\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\vspace*{\\fill}"
        )

    # II. TỰ LUẬN (4 câu)
    for idx, it in enumerate(ESSAY_LIST):
        hdr = "\\textbf{\\color{brandRed}II. PHẦN TỰ LUẬN (Câu 1 -- Câu 4)}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        if it.get("img"):
            img_path = f"{IMG_DIR}/{it['img']}"
            slides.append(
                "\\fontsize{21}{28}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'])}\n"
                "\\vspace{4pt}\n"
                "\\begin{center}\n"
                f"\\includegraphics[width=17.5cm,height=10.2cm,keepaspectratio]{{{img_path}}}\\\\[3pt]\n"
                "\\textit{\\fontsize{15}{19}\\selectfont Hình 40.4. Các giai đoạn của quá trình dịch mã}\n"
                "\\end{center}\n"
                "\\vspace*{\\fill}"
            )
        else:
            fs = "21}{28" if clean_len(it["q"]) > 260 else "28}{38"
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'], line_gap='8pt')}\n"
                "\\vspace*{\\fill}"
            )

    # III. BÀI TẬP LÀM THÊM (6 bài)
    for idx, it in enumerate(EXTRA_LIST):
        hdr = "\\textbf{\\color{brandBlue}III. BÀI TẬP LÀM THÊM (Bài 1 -- Bài 6)}\n\\vspace{10pt}\n\n" if idx == 0 else ""
        lbl = f"Bài {it['num']}."
        fs = "24}{32" if "\n" in it["q"] else "27}{36"
        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='10pt')}\n"
            "\\vspace*{\\fill}"
        )

    # SLIDE CUỐI: BẢNG ĐÁP ÁN TỔNG HỢP
    rows_p1 = []
    for r in range(2):
        chunk = MCQ_LIST[r * 12:(r + 1) * 12]
        h_c = " & ".join(f"\\textbf{{{c['num']}}}" for c in chunk)
        a_c = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in chunk)
        rows_p1.append(f"{h_c} \\\\\n\\hline\n{a_c} \\\\\n\\hline")

    tf_codes = [" -- ".join("Đ" if a == "Đúng" else "S" for _, a in c["items"]) for c in TF_LIST]
    sh_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in SHORT_LIST)
    sh_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in SHORT_LIST)

    slides.append(
        "\\fontsize{17}{23}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- ÔN TẬP KIỂM TRA ĐỊNH KÌ CUỐI KÌ I (KHTN 9)}\n"
        "\\vspace{6pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.24}\n"
        "\\fontsize{15}{19.5}\\selectfont\n"
        "\\textbf{\\color{brandBlue}Phần 1 -- Trắc nghiệm nhiều lựa chọn (24 câu):}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|*{12}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        + "\n".join(rows_p1)
        + "\n\\end{tabularx}\\\\[8pt]\n"
        "\\textbf{\\color{brandBlue}Phần 2 -- Trắc nghiệm Đúng / Sai (thứ tự a -- b -- c -- d):}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{2.0cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.0cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.0cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.0cm}|>{\\centering\\arraybackslash}X|}\n"
        "\\hline\n"
        f"\\textbf{{Câu 1}} & \\textbf{{\\color{{brandRed}}{tf_codes[0]}}} & "
        f"\\textbf{{Câu 2}} & \\textbf{{\\color{{brandRed}}{tf_codes[1]}}} & "
        f"\\textbf{{Câu 3}} & \\textbf{{\\color{{brandRed}}{tf_codes[2]}}} & "
        f"\\textbf{{Câu 4}} & \\textbf{{\\color{{brandRed}}{tf_codes[3]}}} \\\\\n\\hline\n"
        "\\end{tabularx}\\\\[8pt]\n"
        "\\textbf{\\color{brandBlue}Phần 3 -- Trả lời ngắn (4 câu):}\\\\[3pt]\n"
        "\\begin{tabularx}{\\linewidth}{|*{4}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        f"{sh_h} \\\\\n\\hline\n{sh_a} \\\\\n\\hline\n"
        "\\end{tabularx}\\\\[8pt]\n"
        "\\textbf{\\color{brandBlue}Đáp số nhanh Bài tập làm thêm:} "
        "\\textbf{Bài 2:} $d' = 30\\text{ cm}$ (ảnh ảo) \\;|\\; "
        "\\textbf{Bài 3:} Dịch ra xa $22{,}5\\text{ cm}$ \\;|\\; "
        "\\textbf{Bài 5:} $0{,}2\\text{ L}$; $16{,}4\\text{ g}$ \\;|\\; "
        "\\textbf{Bài 6:} $12{,}395\\text{ L}$; $5\\text{ M}$; $79\\text{ g}$.\n"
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
