# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI
ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I – MÔN: KHTN 7 – NĂM HỌC 2026 - 2027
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
from data_khtn7_ntmk import MCQ_LIST, TF_LIST, SHORT_LIST, ESSAY_LIST

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_khtn7_ntmk").replace("\\", "/")

BASE_NAME = "De_Cuong_On_Tap_CK1_KHTN_7_NguyenThiMinhKhai_TrinhChieu_Tivi_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")


def md_to_tex(text):
    """Chuyển đổi chuỗi inline (**bold**, _italic_, ~sub~, ^sup^, ký tự đặc biệt) sang LaTeX an toàn."""
    # Escape LaTeX specials first (except our markdown markers)
    s = text.replace("\\", r"\textbackslash ")
    s = s.replace("%", r"\%").replace("&", r"\&").replace("#", r"\#")
    # Convert Unicode math/arrows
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
    s = s.replace("δ^-^", r"$\delta^-$").replace("δ^+^", r"$\delta^+$")

    # Convert **bold**
    s = re.sub(r'\*\*([^*]+)\*\*', r'\\textbf{\1}', s)
    # Convert _italic_
    s = re.sub(r'_([^_]+)_', r'\\textit{\1}', s)
    # Convert ~sub~ (avoid double math mode)
    s = re.sub(r'~([^~]+)~', r'\\textsubscript{\1}', s)
    # Convert ^sup^
    s = re.sub(r'\^([^\^]+)\^', r'\\textsuperscript{\1}', s)
    return s


def clean_len(text):
    return len(re.sub(r'(\*\*|[_~^])', '', text))


def format_mcq_opts_tex(opts, compact=False, force_2col=False):
    max_l = max(clean_len(o) for o in opts)
    parsed = []
    for o in opts:
        m = re.match(r'^([A-D])\.\s*(.*)$', o.strip())
        if m:
            parsed.append((m.group(1), md_to_tex(m.group(2))))
        else:
            parsed.append(("", md_to_tex(o)))

    row_gap = "4pt" if compact else "7pt"
    if max_l <= 16 and not force_2col:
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


def format_multiline_prompt(label, q_text, line_gap="3pt"):
    parts = q_text.split("\n")
    out = [f"\\textbf{{{label}}} {md_to_tex(parts[0])}"]
    for ln in parts[1:]:
        out.append(f"\\\\[{line_gap}]\\hspace*{{0.5cm}}{md_to_tex(ln)}")
    return "\n".join(out)


def estimate_mcq_lines(item):
    """Ước lượng số dòng hiển thị của 1 câu MCQ để quyết định ghép 2 câu hay tách 1 câu."""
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
{\fontsize{33}{41}\selectfont \textbf{\color{brandGreen}ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I}}\\[0.4cm]
{\fontsize{28}{36}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 7}}\\[0.5cm]
{\fontsize{18}{24}\selectfont \textit{Năm học: 2026 -- 2027 \quad | \quad 60 TNKQ \quad | \quad 6 Đúng -- Sai \quad | \quad 28 Trả lời ngắn \quad | \quad 12 Tự luận}}\\[1.0cm]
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
        has_img1 = bool(it1.get("img"))
        l1 = estimate_mcq_lines(it1)

        # Kiểm tra có ghép cặp it1 + it2 được không
        can_pair = False
        if not has_img1 and "\n" not in it1["q"] and l1 <= 6 and i + 1 < len(MCQ_LIST):
            it2 = MCQ_LIST[i + 1]
            l2 = estimate_mcq_lines(it2)
            if not it2.get("img") and "\n" not in it2["q"] and l2 <= 6 and (l1 + l2) <= 11:
                can_pair = True

        header = ""
        if first_mcq:
            header = "\\textbf{\\color{brandGreen}A. PHẦN I -- TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 60)}\n\\vspace{6pt}\n\n"
            first_mcq = False

        if has_img1:
            num = it1["num"]
            img_path = f"{IMG_DIR}/{it1['img']}"
            cap = f"\\\\[2pt]\\textit{{\\fontsize{{15}}{{19}}\\selectfont {md_to_tex(it1['img_caption'])}}}" if it1.get("img_caption") else ""
            if num in (9, 46):
                # Ảnh ngang rộng: xếp trên - dưới
                fs = "19}{25" if num == 46 else "20}{26"
                w_img = "15.2cm" if num == 9 else "16.0cm"
                body = (
                    f"\\fontsize{{{fs}}}\\selectfont\n"
                    f"{header}"
                    f"{format_multiline_prompt(f'Câu {num}.', it1['q'])}\n"
                    f"\\vspace{{4pt}}\n"
                    f"\\begin{{center}}\n"
                    f"\\includegraphics[width={w_img}]{{{img_path}}}{cap}\n"
                    f"\\end{{center}}\n"
                    f"\\vspace{{4pt}}\n"
                    f"{format_mcq_opts_tex(it1['opts'], compact=True)}\n"
                    f"\\vspace*{{\\fill}}"
                )
            else:
                # Ảnh vuông/đứng (Câu 6, 7, 20, 43, 53): xếp 2 cột minipage siêu đẹp
                fs = "20}{27" if l1 >= 5 else "23}{31"
                w_left = "0.60" if num in (43, 53) else "0.58"
                w_right = "0.37" if num in (43, 53) else "0.39"
                w_pic = "9.5cm" if num in (6, 7, 20) else "9.0cm"
                body = (
                    f"\\fontsize{{{fs}}}\\selectfont\n"
                    f"{header}"
                    f"\\begin{{minipage}}[t]{{{w_left}\\linewidth}}\n"
                    f"{format_multiline_prompt(f'Câu {num}.', it1['q'])}\n\n"
                    f"\\vspace{{10pt}}\n"
                    f"{format_mcq_opts_tex(it1['opts'], compact=(l1 >= 5), force_2col=True)}\n"
                    f"\\end{{minipage}}\\hfill\n"
                    f"\\begin{{minipage}}[t]{{{w_right}\\linewidth}}\n"
                    f"\\centering\\vspace{{0pt}}\n"
                    f"\\includegraphics[width={w_pic},height=11.5cm,keepaspectratio]{{{img_path}}}{cap}\n"
                    f"\\end{{minipage}}\n"
                    f"\\vspace*{{\\fill}}"
                )
            slides.append(body)
            i += 1
        elif can_pair:
            it2 = MCQ_LIST[i + 1]
            tot = l1 + l2 + (1 if header else 0)
            if tot <= 7:
                fs = "25}{33"
            elif tot <= 9:
                fs = "21}{28"
            else:
                fs = "19}{25"
            lbl1 = f"Câu {it1['num']}."
            lbl2 = f"Câu {it2['num']}."
            body = (
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{header}"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                f"\\vspace{{5pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=(tot >= 9))}\n"
                f"\\vspace*{{\\fill}}\n\n"
                f"{format_multiline_prompt(lbl2, it2['q'])}\n"
                f"\\vspace{{5pt}}\n\n"
                f"{format_mcq_opts_tex(it2['opts'], compact=(tot >= 9))}\n"
                f"\\vspace*{{\\fill}}"
            )
            slides.append(body)
            i += 2
        else:
            # 1 câu riêng trên 1 slide
            fs = "20}{27" if (l1 >= 8 or "\n" in it1["q"]) else "23}{31"
            if clean_len(it1["q"]) > 290:
                fs = "19}{25"
            lbl1 = f"Câu {it1['num']}."
            body = (
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{header}"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                f"\\vspace{{10pt}}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=False)}\n"
                f"\\vspace*{{\\fill}}"
            )
            slides.append(body)
            i += 1

    # ------------------------------------------------------------------
    # PHẦN II: 6 CÂU TRẮC NGHIỆM ĐÚNG - SAI (1 câu / slide)
    # ------------------------------------------------------------------
    for idx, it in enumerate(TF_LIST):
        hdr = "\\textbf{\\color{brandGreen}PHẦN II -- TRẮC NGHIỆM ĐÚNG -- SAI (Câu 1 -- Câu 6)}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        total_chars = clean_len(it["q"]) + sum(clean_len(s) for s, _ in it["items"])
        if total_chars > 900:
            fs = "16.5}{22"
            gap = "4pt"
        elif total_chars > 650:
            fs = "18.5}{25"
            gap = "6pt"
        elif total_chars > 460:
            fs = "20}{27"
            gap = "7pt"
        else:
            fs = "22}{30"
            gap = "8pt"

        stmts_tex = []
        for s_idx, (stmt, _) in enumerate(it["items"]):
            m = re.match(r'^([a-d]\))\s*(.*)$', stmt.strip())
            if m:
                ln = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))} \\hfill $[\\quad]$"
            else:
                ln = f"{md_to_tex(stmt)} \\hfill $[\\quad]$"
            if s_idx < 3:
                ln += f"\\\\[{gap}]"
            stmts_tex.append(ln)

        body = (
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"\\textbf{{Câu {it['num']}.}} {md_to_tex(it['q'])}\n"
            f"\\vspace{{8pt}}\n\n"
            + "\n".join(stmts_tex)
            + "\n\\vspace*{\\fill}"
        )
        slides.append(body)

    # ------------------------------------------------------------------
    # PHẦN III: 28 CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN (1 câu / slide)
    # ------------------------------------------------------------------
    for idx, it in enumerate(SHORT_LIST):
        hdr = "\\textbf{\\color{brandGreen}PHẦN III -- TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 1 -- Câu 28)}\n\\vspace{8pt}\n\n" if idx == 0 else ""
        q_len = clean_len(it["q"])
        has_nl = "\n" in it["q"]

        if it.get("img"):
            # Câu 27 (Hình 3 phân tử nước + 5 nhận định)
            img_path = f"{IMG_DIR}/{it['img']}"
            lbl = f"Câu {it['num']}."
            body = (
                "\\fontsize{16.5}{22}\\selectfont\n"
                f"\\begin{{minipage}}[t]{{0.74\\linewidth}}\n"
                f"{format_multiline_prompt(lbl, it['q'], line_gap='3pt')}\n\n"
                f"\\vspace{{8pt}}\n"
                f"\\textbf{{Trả lời:}} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
                f"\\end{{minipage}}\\hfill\n"
                f"\\begin{{minipage}}[t]{{0.23\\linewidth}}\n"
                f"\\centering\\vspace{{1.0cm}}\n"
                f"\\includegraphics[width=5.8cm]{{{img_path}}}\\\\[4pt]\n"
                f"\\textit{{\\fontsize{{14}}{{18}}\\selectfont Hình 3. Mô hình phân tử nước}}\n"
                f"\\end{{minipage}}\n"
                f"\\vspace*{{\\fill}}"
            )
            slides.append(body)
            continue

        if has_nl:
            fs = "19}{25" if q_len > 420 else "21}{28"
            sp_ans = "12pt"
        elif q_len > 280:
            fs = "24}{32"
            sp_ans = "18pt"
        elif q_len > 180:
            fs = "27}{36"
            sp_ans = "22pt"
        else:
            fs = "30}{40"
            sp_ans = "26pt"

        lbl = f"Câu {it['num']}."
        body = (
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            f"\\vspace{{{sp_ans}}}\n\n"
            f"\\textbf{{Trả lời:}} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            f"\\vspace*{{\\fill}}"
        )
        slides.append(body)

    # ------------------------------------------------------------------
    # B. PHẦN TỰ LUẬN (12 câu - 1 câu / slide)
    # ------------------------------------------------------------------
    for idx, it in enumerate(ESSAY_LIST):
        hdr = "\\textbf{\\color{brandRed}B. PHẦN TỰ LUẬN (Câu 1 -- Câu 12)}\n\\vspace{6pt}\n\n" if idx == 0 else ""
        if it.get("has_table_c1"):
            # Câu 1 có bảng quy định khoảng cách an toàn -> trình bày gọn 16pt
            body = (
                "\\fontsize{15.5}{20.5}\\selectfont\n"
                f"{hdr}"
                f"{format_multiline_prompt('Câu 1.', it['q'], line_gap='2pt')}\n"
                "\\vspace{4pt}\n"
                "\\begin{center}\n"
                "\\begin{tabular}{|c|c|}\n"
                "\\hline\n"
                "\\textbf{Tốc độ lưu hành $v$ (km/h)} & \\textbf{Khoảng cách an toàn tối thiểu (m)} \\\\\n"
                "\\hline\n"
                "$v = 60$ & $35$ \\\\\n"
                "\\hline\n"
                "$60 < v < 80$ & $55$ \\\\\n"
                "\\hline\n"
                "$80 < v \\le 100$ & $70$ \\\\\n"
                "\\hline\n"
                "$100 < v \\le 120$ & $100$ \\\\\n"
                "\\hline\n"
                "\\end{tabular}\n"
                "\\end{center}\n"
                "\\vspace{4pt}\n"
                f"{md_to_tex(it['q_after_table'])}\n"
                "\\vspace*{\\fill}"
            )
            slides.append(body)
            continue

        q_len = clean_len(it["q"])
        n_lines = len(it["q"].split("\n"))
        if q_len > 550 or n_lines >= 6:
            fs = "18.5}{24.5"
        elif q_len > 420:
            fs = "20}{26.5"
        else:
            fs = "22}{29"

        lbl = f"Câu {it['num']}."
        body = (
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{hdr}"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='4pt')}\n"
            f"\\vspace*{{\\fill}}"
        )
        slides.append(body)

    # ------------------------------------------------------------------
    # SLIDE BẢNG ĐÁP ÁN TỔNG HỢP 1: PHẦN I (60 CÂU TNKQ)
    # ------------------------------------------------------------------
    # 6 hàng x 10 cột
    rows_p1 = []
    for r in range(6):
        start = r * 10
        chunk = MCQ_LIST[start:start + 10]
        hdr_cells = " & ".join(f"\\textbf{{{c['num']}}}" for c in chunk)
        ans_cells = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in chunk)
        rows_p1.append(f"{hdr_cells} \\\\\n\\hline\n{ans_cells} \\\\\n\\hline")

    ans_slide_1 = (
        "\\fontsize{20}{27}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- PHẦN I (TRẮC NGHIỆM NHIỀU LỰA CHỌN)}\n"
        "\\vspace{10pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.35}\n"
        "\\begin{center}\n"
        "\\fontsize{17}{22}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{10}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        + "\n".join(rows_p1)
        + "\n\\end{tabularx}\n"
        "\\end{center}\n"
        "\\vspace*{\\fill}"
    )
    slides.append(ans_slide_1)

    # ------------------------------------------------------------------
    # SLIDE BẢNG ĐÁP ÁN TỔNG HỢP 2: PHẦN II (ĐÚNG-SAI) & PHẦN III (TRẢ LỜI NGẮN)
    # ------------------------------------------------------------------
    tf_rows = []
    for c in TF_LIST:
        code = " -- ".join("Đ" if a == "Đúng" else "S" for _, a in c["items"])
        tf_rows.append(f"\\textbf{{Câu {c['num']}}} & \\textbf{{\\color{{brandRed}}{code}}}")
    tf_tbl = (
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{2.2cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.2cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.2cm}|>{\\centering\\arraybackslash}X|}\n"
        "\\hline\n"
        f"{tf_rows[0]} & {tf_rows[1]} & {tf_rows[2]} \\\\\n\\hline\n"
        f"{tf_rows[3]} & {tf_rows[4]} & {tf_rows[5]} \\\\\n\\hline\n"
        "\\end{tabularx}"
    )

    # Phần III: 28 câu -> 4 hàng x 7 cột
    p3_rows = []
    for r in range(4):
        chunk = SHORT_LIST[r * 7:(r + 1) * 7]
        h_cells = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in chunk)
        a_cells = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in chunk)
        p3_rows.append(f"{h_cells} \\\\\n\\hline\n{a_cells} \\\\\n\\hline")

    ans_slide_2 = (
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN -- PHẦN II (ĐÚNG -- SAI) \\& PHẦN III (TRẢ LỜI NGẮN)}\n"
        "\\vspace{8pt}\n\n"
        "\\textbf{\\color{brandBlue}Phần II -- Đúng / Sai (thứ tự a -- b -- c -- d):}\n"
        "\\vspace{4pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.28}\n"
        "\\fontsize{16}{21}\\selectfont\n"
        f"{tf_tbl}\n"
        "\\vspace{12pt}\n\n"
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandBlue}Phần III -- Trả lời ngắn (Câu 1 -- Câu 28):}\n"
        "\\vspace{4pt}\n\n"
        "\\fontsize{15.5}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{7}{>{\\centering\\arraybackslash}X|}}\n"
        "\\hline\n"
        + "\n".join(p3_rows)
        + "\n\\end{tabularx}\n"
        "\\vspace*{\\fill}"
    )
    slides.append(ans_slide_2)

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

    # Clean aux/log/out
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
        print("[WARNING] Page count mismatch! Some slide(s) overflowed onto an extra page.")
    else:
        print("[PERFECT] Zero overflow — every slide fits cleanly on exactly 1 page!")


if __name__ == "__main__":
    compile_pdf()
