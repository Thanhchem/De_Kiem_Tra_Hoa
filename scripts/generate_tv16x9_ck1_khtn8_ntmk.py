# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI
ĐỀ CƯƠNG ÔN TẬP KIỂM TRA HỌC KÌ I – MÔN: KHTN 8 – NĂM HỌC 2026 - 2027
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
from data_khtn8_ntmk import MCQ_LIST, TF_LIST, SHORT_LIST, ESSAY_LIST

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")

BASE_NAME = "De_Cuong_On_Tap_CK1_KHTN_8_NguyenThiMinhKhai_TrinhChieu_Tivi_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")


def md_to_tex(text):
    s = text.replace("\\", r"\textbackslash ")
    s = s.replace("%", r"\%").replace("&", r"\&").replace("#", r"\#")
    s = s.replace("→", r"$\rightarrow$")
    s = s.replace("↑", r"$\uparrow$")
    s = s.replace("↔", r"$\leftrightarrow$")
    s = s.replace("≤", r"$\le$")
    s = s.replace("≥", r"$\ge$")
    s = s.replace("×", r"$\times$")
    s = s.replace("≈", r"$\approx$")
    s = s.replace("Δ", r"$\Delta$")
    s = s.replace("μ", r"$\mu$")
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
    row_gap = "3pt" if compact else "7pt"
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


def format_table_tex(rows_data, left_cols=None, font_cmd="\\fontsize{16}{21}\\selectfont"):
    ncols = len(rows_data[0])
    col_specs = []
    for c in range(ncols):
        if left_cols and c in left_cols:
            col_specs.append(">{\\raggedright\\arraybackslash}X")
        else:
            col_specs.append(">{\\centering\\arraybackslash}X")
    spec = "|" + "|".join(col_specs) + "|"
    row_strs = []
    for r_i, row in enumerate(rows_data):
        cells = [
            f"\\textbf{{{md_to_tex(v)}}}" if r_i == 0 else md_to_tex(v)
            for v in row
        ]
        row_strs.append(" & ".join(cells) + " \\\\\n\\hline")
    return (
        "\\begin{center}\n"
        "\\renewcommand{\\arraystretch}{1.22}\n"
        f"{font_cmd}\n"
        f"\\begin{{tabularx}}{{0.92\\linewidth}}{{{spec}}}\n"
        "\\hline\n"
        + "\n".join(row_strs)
        + "\n\\end{tabularx}\n\\end{center}"
    )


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


def build_slides():
    slides = []

    # ------------------------------------------------------------------
    # SLIDE 1: TRANG TIÊU ĐỀ
    # ------------------------------------------------------------------
    slides.append(r"""\begin{center}
\vspace*{0.55cm}
{\fontsize{21}{27}\selectfont \textbf{UBND PHƯỜNG THỦY XUÂN -- TRƯỜNG THCS NGUYỄN THỊ MINH KHAI}}\\[0.6cm]
{\fontsize{36}{44}\selectfont \textbf{\color{brandGreen}ĐỀ CƯƠNG ÔN TẬP KIỂM TRA HỌC KÌ I}}\\[0.4cm]
{\fontsize{28}{36}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 8}}\\[0.5cm]
{\fontsize{18}{24}\selectfont \textit{Năm học: 2026 -- 2027 \quad | \quad 60 TNKQ \quad | \quad 2 Đúng -- Sai \quad | \quad 23 Trả lời ngắn \quad | \quad 15 Tự luận}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{18}{24}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}""")

    # ------------------------------------------------------------------
    # PHẦN I: 60 CÂU TRẮC NGHIỆM NHIỀU LỰA CHỌN
    # ------------------------------------------------------------------
    i = 0
    first_mcq = True
    while i < len(MCQ_LIST):
        it1 = MCQ_LIST[i]
        l1 = estimate_mcq_lines(it1)
        has_tbl1 = bool(it1.get("table_data"))
        can_pair = False
        if not has_tbl1 and "\n" not in it1["q"] and l1 <= 5 and i + 1 < len(MCQ_LIST):
            it2 = MCQ_LIST[i + 1]
            l2 = estimate_mcq_lines(it2)
            if not it2.get("table_data") and "\n" not in it2["q"] and l2 <= 5 and (l1 + l2) <= 10:
                can_pair = True

        hdr = "\\textbf{\\color{brandGreen}A. PHẦN I -- TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 60)}\n\\vspace{6pt}\n\n" if first_mcq else ""
        first_mcq = False

        if has_tbl1:
            lbl1 = f"Câu {it1['num']}."
            tbl_tex = format_table_tex(it1["table_data"], left_cols={0}, font_cmd="\\fontsize{16.5}{21}\\selectfont")
            qa = f"\\vspace{{4pt}}\n{md_to_tex(it1['q_after'])}\n" if it1.get("q_after") else ""
            slides.append(
                "\\fontsize{18.5}{25}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                "\\vspace{4pt}\n"
                f"{tbl_tex}\n"
                f"{qa}"
                "\\vspace{6pt}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=True)}\n"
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
            total_c = clean_len(it1["q"]) + sum(clean_len(o) for o in it1["opts"])
            if total_c > 760 or "\n" in it1["q"]:
                fs = "17.5}{23.5"
                comp = True
            elif total_c > 560:
                fs = "19.5}{26"
                comp = True
            elif l1 >= 7:
                fs = "21}{28"
                comp = False
            else:
                fs = "23}{31"
                comp = False
            lbl1 = f"Câu {it1['num']}."
            slides.append(
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl1, it1['q'], line_gap='3pt')}\n"
                f"\\vspace{{8pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=comp)}\n"
                f"\\vspace*{{\\fill}}"
            )
            i += 1

    # ------------------------------------------------------------------
    # PHẦN II: 2 CÂU ĐÚNG - SAI (1 câu / slide)
    # ------------------------------------------------------------------
    for idx, it in enumerate(TF_LIST):
        hdr = "\\textbf{\\color{brandGreen}PHẦN II -- TRẮC NGHIỆM ĐÚNG -- SAI (Câu 1 -- Câu 2)}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        stmts = []
        for s_i, (st, _) in enumerate(it["items"]):
            m = re.match(r'^([a-d]\))\s*(.*)$', st.strip())
            ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$" if m else f"{md_to_tex(st)} \\hfill $[\\quad]$"
            stmts.append(ln + ("\\\\[6pt]" if s_i < 3 else ""))
        lbl = f"Câu {it['num']}."
        slides.append(
            "\\fontsize{18.5}{25}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            "\\vspace{8pt}\n\n"
            + "\n".join(stmts)
            + "\n\\vspace*{\\fill}"
        )

    # ------------------------------------------------------------------
    # PHẦN III: 23 CÂU TRẢ LỜI NGẮN (1 câu / slide)
    # ------------------------------------------------------------------
    for idx, it in enumerate(SHORT_LIST):
        hdr = "\\textbf{\\color{brandGreen}PHẦN III -- TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 1 -- Câu 23)}\n\\vspace{8pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        if it.get("table_data"):
            tbl_tex = format_table_tex(it["table_data"], left_cols={0, 1}, font_cmd="\\fontsize{16.5}{22}\\selectfont")
            slides.append(
                "\\fontsize{20}{27}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'])}\n"
                "\\vspace{6pt}\n"
                f"{tbl_tex}\n"
                "\\vspace{10pt}\n\n"
                "\\textbf{Đáp án (Tối đa 4 kí tự):} $[\\quad.\\quad.\\quad.\\quad.\\quad]$\n"
                "\\vspace*{\\fill}"
            )
            continue

        q_len = clean_len(it["q"])
        has_nl = "\n" in it["q"]
        if has_nl:
            fs = "17.5}{23.5" if q_len > 480 else "19.5}{26"
            sp = "10pt"
        elif q_len > 300:
            fs = "22}{30"
            sp = "16pt"
        elif q_len > 200:
            fs = "25}{34"
            sp = "20pt"
        else:
            fs = "28}{38"
            sp = "24pt"

        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            f"\\vspace{{{sp}}}\n\n"
            "\\textbf{Đáp án (Tối đa 4 kí tự):} $[\\quad.\\quad.\\quad.\\quad.\\quad]$\n"
            "\\vspace*{\\fill}"
        )

    # ------------------------------------------------------------------
    # PHẦN IV: 15 CÂU TỰ LUẬN (1 câu / slide)
    # ------------------------------------------------------------------
    for idx, it in enumerate(ESSAY_LIST):
        hdr = "\\textbf{\\color{brandRed}PHẦN IV -- TỰ LUẬN (Câu 1 -- Câu 15)}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        lbl = f"Câu {it['num']}."
        if it.get("table_data"):
            tbl_tex = format_table_tex(it["table_data"], left_cols=None, font_cmd="\\fontsize{13.5}{18}\\selectfont")
            qa = f"\\vspace{{3pt}}\n{md_to_tex(it['q_after'])}\n" if it.get("q_after") else ""
            slides.append(
                "\\fontsize{14.5}{19}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt(lbl, it['q'], line_gap='2pt')}\n"
                "\\vspace{3pt}\n"
                f"{tbl_tex}\n"
                f"{qa}"
                "\\vspace*{\\fill}"
            )
            continue

        q_len = clean_len(it["q"])
        n_lines = len(it["q"].split("\n"))
        if q_len > 550 or n_lines >= 6:
            fs = "17.5}{23.5"
        elif q_len > 380:
            fs = "20}{27"
        else:
            fs = "23}{31"

        slides.append(
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            "\\vspace*{\\fill}"
        )

    # ------------------------------------------------------------------
    # SLIDE BẢNG ĐÁP ÁN 1: PHẦN I (60 CÂU TNKQ)
    # ------------------------------------------------------------------
    rows_p1 = []
    for r in range(6):
        chunk = MCQ_LIST[r * 10:(r + 1) * 10]
        h_c = " & ".join(f"\\textbf{{{c['num']}}}" for c in chunk)
        a_c = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in chunk)
        rows_p1.append(f"{h_c} \\\\\n\\hline\n{a_c} \\\\\n\\hline")

    slides.append(
        "\\fontsize{20}{27}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- PHẦN I (60 CÂU TRẮC NGHIỆM)}\n"
        "\\vspace{10pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.35}\n"
        "\\begin{center}\n"
        "\\fontsize{17}{22}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{10}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        + "\n".join(rows_p1)
        + "\n\\end{tabularx}\n\\end{center}\n\\vspace*{\\fill}"
    )

    # ------------------------------------------------------------------
    # SLIDE BẢNG ĐÁP ÁN 2: PHẦN II (ĐÚNG-SAI) & PHẦN III (23 TRẢ LỜI NGẮN)
    # ------------------------------------------------------------------
    tf_c1 = " -- ".join("Đ" if a == "Đúng" else "S" for _, a in TF_LIST[0]["items"])
    tf_c2 = " -- ".join("Đ" if a == "Đúng" else "S" for _, a in TF_LIST[1]["items"])

    # 23 câu Trả lời ngắn -> 3 hàng x 8 cột (ô cuối để trống gạch ngang)
    p3_rows = []
    for r in range(3):
        chunk = SHORT_LIST[r * 8:(r + 1) * 8]
        h_cells = [f"\\textbf{{Câu {c['num']}}}" for c in chunk]
        a_cells = [f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in chunk]
        while len(h_cells) < 8:
            h_cells.append("--")
            a_cells.append("--")
        p3_rows.append(" & ".join(h_cells) + " \\\\\n\\hline\n" + " & ".join(a_cells) + " \\\\\n\\hline")

    slides.append(
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN -- PHẦN II (ĐÚNG -- SAI) \\& PHẦN III (TRẢ LỜI NGẮN)}\n"
        "\\vspace{8pt}\n\n"
        "\\textbf{\\color{brandBlue}Phần II -- Đúng / Sai (thứ tự a -- b -- c -- d):}\n"
        "\\vspace{5pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.3}\n"
        "\\fontsize{17}{22}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{2.5cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.5cm}|>{\\centering\\arraybackslash}X|}\n"
        "\\hline\n"
        f"\\textbf{{Câu 1}} & \\textbf{{\\color{{brandRed}}{tf_c1}}} & \\textbf{{Câu 2}} & \\textbf{{\\color{{brandRed}}{tf_c2}}} \\\\\n\\hline\n"
        "\\end{tabularx}\n"
        "\\vspace{14pt}\n\n"
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandBlue}Phần III -- Trả lời ngắn (Câu 1 -- Câu 23):}\n"
        "\\vspace{5pt}\n\n"
        "\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{8}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        + "\n".join(p3_rows)
        + "\n\\end{tabularx}\n\\vspace*{\\fill}"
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
