# -*- coding: utf-8 -*-
r"""
BIÊN DỊCH FILE PDF DẠY TRÊN MÁY TÍNH / TIVI 16:9 WIDESCREEN
TRƯỜNG THCS THỐNG NHẤT – HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I – KHTN LỚP 9
Thầy TRẦN VĂN THẠNH - 0777.470.803

Chuẩn 100% Mục 5 GEMINI.md:
- Tỉ lệ 16:9 tràn viền: paperwidth=29.7cm, paperheight=16.706cm
- Lề: top=1.0cm, bottom=1.0cm, left=1.2cm, right=1.2cm
- Loại bỏ Header/Footer: \pagestyle{empty}
- Nền trắng tinh (#FFFFFF), chữ đen tuyền (#000000), Times New Roman, KHÔNG KHUNG
- Kiểm tra Zero-Overflow: Expected slides == Actual PDF pages

Xuất file:
  c:\Antigravity_Thanh\San_Pham\Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_DayTrenMayTinh_16x9.pdf
"""

import os
import re
import sys
import subprocess
import pymupdf

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from data_khtn9_ck1_thongnhat import (
    IMG_CENTRAL_DOGMA,
    HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
    LY_MCQ, LY_TF, LY_SHORT, LY_ESSAY,
    SINH_MCQ, SINH_TF, SINH_SHORT, SINH_ESSAY,
)

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
BASE_NAME = "Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_DayTrenMayTinh_16x9"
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
    s = s.replace("≡", r"$\equiv$")
    s = s.replace("×", r"$\times$")
    s = s.replace("≈", r"$\approx$")
    s = s.replace("•", r"$\bullet$")
    s = s.replace("√", r"$\sqrt{}$")
    s = s.replace("°C", r"$^\circ\text{C}$")
    s = s.replace("°", r"$^\circ$")
    s = s.replace("“", "``").replace("”", "''")
    s = s.replace('"', "''")
    s = s.replace("–", "--")
    s = re.sub(r"\*\*([^*]+)\*\*", r"\\textbf{\1}", s)
    s = re.sub(r"_([^_]+)_", r"\\textit{\1}", s)
    s = re.sub(r"~([^~]+)~", r"\\textsubscript{\1}", s)
    s = re.sub(r"\^([^\^]+)\^", r"\\textsuperscript{\1}", s)
    return s


def clean_len(text):
    return len(re.sub(r"(\*\*|[_~^])", "", text))


def format_multiline_prompt(label, q_text, line_gap="4pt"):
    parts = q_text.split("\n")
    out = [f"\\textbf{{{label}}} {md_to_tex(parts[0])}"]
    for ln in parts[1:]:
        out.append(f"\\\\[{line_gap}]\\hspace*{{0.35cm}}{md_to_tex(ln)}")
    return "\n".join(out)


def format_mcq_opts_tex(opts, compact=False):
    max_l = max(clean_len(o) for o in opts)
    parsed = []
    for o in opts:
        m = re.match(r"^([A-D])\.\s*(.*)$", o.strip())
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
    elif max_l <= 40:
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
    elif max_o <= 40:
        o_lines = 2
    else:
        o_lines = sum(max(1, (clean_len(o) + 55) // 56) for o in item["opts"])
    return q_lines + o_lines


def add_section_cover(slides, domain_num, domain_name, subtitle):
    slides.append(
        "\\vspace*{\\fill}\n"
        "\\begin{center}\n"
        f"{{\\fontsize{{22}}{{28}}\\selectfont\\textbf{{\\color{{brandRed}}{domain_num}}}}}\\\\[12pt]\n"
        f"{{\\fontsize{{34}}{{44}}\\selectfont\\textbf{{\\color{{brandGreen}}{domain_name}}}}}\\\\[14pt]\n"
        f"{{\\fontsize{{22}}{{30}}\\selectfont\\textit{{\\color{{brandBlue}}{subtitle}}}}}\n"
        "\\end{center}\n"
        "\\vspace*{\\fill}"
    )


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
            if "\n" not in it2["q"] and l2 <= 4 and (l1 + l2) <= 7:
                can_pair = True

        hdr = (
            f"{{\\fontsize{{19}}{{25}}\\selectfont\\textbf{{\\color{{brandGreen}}{section_title}}}}}\n\\vspace{{8pt}}\n\n"
            if first else ""
        )
        first = False

        if can_pair:
            it2 = mcq_list[i + 1]
            tot = l1 + l2 + (1 if hdr else 0)
            fs = "28}{36" if tot <= 6 else ("24}{31" if tot <= 8 else "21}{28")
            lbl1 = f"Câu {it1['num']}."
            lbl2 = f"Câu {it2['num']}."
            slides.append(
                f"{hdr}"
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{format_multiline_prompt(lbl1, it1['q'])}\n"
                "\\vspace{6pt}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=(tot >= 7))}\n"
                "\\vspace*{\\fill}\n\n"
                f"{format_multiline_prompt(lbl2, it2['q'])}\n"
                "\\vspace{6pt}\n\n"
                f"{format_mcq_opts_tex(it2['opts'], compact=(tot >= 7))}\n"
                "\\vspace*{\\fill}"
            )
            i += 2
        else:
            tot = l1 + (1 if hdr else 0)
            if "\n" in it1["q"] and len(it1["q"].split("\n")) >= 5:
                fs = "19}{25"
            elif tot >= 7:
                fs = "22}{29"
            elif tot >= 5:
                fs = "25}{33"
            else:
                fs = "28}{37"
            lbl1 = f"Câu {it1['num']}."
            slides.append(
                f"{hdr}"
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"{format_multiline_prompt(lbl1, it1['q'], line_gap='3pt')}\n"
                "\\vspace{8pt}\n\n"
                f"{format_mcq_opts_tex(it1['opts'], compact=(tot >= 6))}\n"
                "\\vspace*{\\fill}"
            )
            i += 1


def add_tf_slides(slides, tf_list, section_title):
    for idx, it in enumerate(tf_list):
        hdr = (
            f"{{\\fontsize{{19}}{{25}}\\selectfont\\textbf{{\\color{{brandGreen}}{section_title}}}}}\n\\vspace{{6pt}}\n\n"
            if idx == 0 else ""
        )
        items = it["items"]
        img_block = ""
        if it.get("img") and os.path.exists(it["img"]):
            img_tex = it["img"].replace("\\", "/")
            img_block = f"\\begin{{center}}\\includegraphics[height=2.6cm]{{{img_tex}}}\\end{{center}}\n\\vspace{{2pt}}\n"

        # Nếu câu có > 4 ý (như Câu 15 Sinh học có 7 ý a..g) thì tách làm 2 slide (a–d và e–g) để chữ luôn to rõ!
        chunks = [items[:4], items[4:]] if len(items) > 4 else [items]
        for c_i, chunk in enumerate(chunks):
            cur_hdr = hdr if c_i == 0 else ""
            cont_tag = " (tiếp theo)" if c_i > 0 else ""
            tot_chars = clean_len(it["q"]) + sum(clean_len(s) for s, _ in chunk)
            if img_block and c_i == 0:
                fs = "20}{26"
                gap = "4pt"
            elif tot_chars > 520:
                fs = "19}{25"
                gap = "4pt"
            elif tot_chars > 380:
                fs = "22}{28"
                gap = "6pt"
            else:
                fs = "24}{32"
                gap = "8pt"

            rows = []
            for stmt, _ in chunk:
                m = re.match(r"^([a-g]\))\s*(.*)$", stmt.strip())
                if m:
                    st_tex = f"\\textbf{{{m.group(1)}}} {md_to_tex(m.group(2))}"
                else:
                    st_tex = md_to_tex(stmt)
                rows.append(f"{st_tex} & $[\\quad]$\\\\[{gap}]")

            cur_img = img_block if c_i == 0 else ""
            slides.append(
                f"{cur_hdr}"
                f"\\fontsize{{{fs}}}\\selectfont\n"
                f"\\textbf{{Câu {it['num']}{cont_tag}.}} {md_to_tex(it['q'])}\n"
                "\\vspace{5pt}\n\n"
                f"{cur_img}"
                "\\begin{tabularx}{\\linewidth}{@{}X r@{}}\n"
                + "\n".join(rows) + "\n"
                "\\end{tabularx}\n"
                "\\vspace*{\\fill}"
            )


def add_short_slides(slides, short_list, section_title):
    for idx, it in enumerate(short_list):
        hdr = (
            f"{{\\fontsize{{19}}{{25}}\\selectfont\\textbf{{\\color{{brandGreen}}{section_title}}}}}\n\\vspace{{10pt}}\n\n"
            if idx == 0 else ""
        )
        n_chars = clean_len(it["q"])
        n_lines = len(it["q"].split("\n"))
        if n_lines >= 4 or n_chars > 260:
            fs = "23}{31"
        elif n_chars > 170:
            fs = "27}{36"
        else:
            fs = "31}{41"
        lbl = f"Câu {it['num']}."
        slides.append(
            f"{hdr}"
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='6pt')}\n"
            "\\vspace{18pt}\n\n"
            "\\textbf{Trả lời:} $\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots\\dots$\n"
            "\\vspace*{\\fill}"
        )


def add_essay_slides(slides, essay_list, section_title):
    for idx, it in enumerate(essay_list):
        hdr = (
            f"{{\\fontsize{{19}}{{25}}\\selectfont\\textbf{{\\color{{brandBlue}}{section_title}}}}}\n\\vspace{{8pt}}\n\n"
            if idx == 0 else ""
        )
        n_chars = clean_len(it["q"])
        n_lines = len(it["q"].split("\n"))
        if n_chars > 380 or n_lines >= 4:
            fs = "21}{28"
        elif n_chars > 240:
            fs = "24}{32"
        else:
            fs = "28}{37"
        lbl = f"Câu {it['num']}."
        slides.append(
            f"{hdr}"
            f"\\fontsize{{{fs}}}\\selectfont\n"
            f"{format_multiline_prompt(lbl, it['q'], line_gap='5pt')}\n"
            "\\vspace*{\\fill}"
        )


def add_answer_summary_slides(slides):
    def _tf_str(it):
        return " -- ".join("Đ" if a.startswith("Đ") else "S" for _, a in it["items"])

    # Slide đáp án Chủ đề 1 (Hoá học)
    h1 = " & ".join(f"\\textbf{{{c['num']}}}" for c in HOA_MCQ)
    a1 = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in HOA_MCQ)
    sh1_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in HOA_SHORT)
    sh1_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in HOA_SHORT)
    slides.append(
        "\\fontsize{20}{26}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN -- CHỦ ĐỀ 1: HOÁ HỌC}\n\\vspace{8pt}\n\n"
        "\\textbf{\\color{brandBlue}Dạng 1 (TNKQ -- Câu 1 đến Câu 11):}\n\\vspace{4pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.35}\n\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{11}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{h1} \\\\\n\\hline\n{a1} \\\\\n\\hline\n\\end{{tabularx}}\n\\vspace{{10pt}}\n\n"
        "\\fontsize{18}{24}\\selectfont\\textbf{\\color{brandBlue}Dạng 2 (Đúng/Sai -- Câu 12, 13):}\n\\vspace{4pt}\n\n"
        "\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{3.2cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{3.2cm}|>{\\centering\\arraybackslash}X|}\n\\hline\n"
        f"\\textbf{{Câu 12}} & \\textbf{{\\color{{brandRed}}{_tf_str(HOA_TF[0])}}} & \\textbf{{Câu 13}} & \\textbf{{\\color{{brandRed}}{_tf_str(HOA_TF[1])}}} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{10pt}\n\n"
        "\\fontsize{18}{24}\\selectfont\\textbf{\\color{brandBlue}Dạng 3 (Trả lời ngắn -- Câu 14 đến Câu 16):}\n\\vspace{4pt}\n\n"
        "\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{3}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{sh1_h} \\\\\n\\hline\n{sh1_a} \\\\\n\\hline\n\\end{{tabularx}}\n\\vspace*{{\\fill}}"
    )

    # Slide đáp án Chủ đề 2 (Vật lí)
    h2 = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in LY_MCQ)
    a2 = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in LY_MCQ)
    sh2_h = " & ".join(f"\\textbf{{C{c['num']}}}" for c in LY_SHORT)
    sh2_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in LY_SHORT)
    slides.append(
        "\\fontsize{20}{26}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN -- CHỦ ĐỀ 2: VẬT LÍ}\n\\vspace{8pt}\n\n"
        "\\textbf{\\color{brandBlue}Dạng 1 (TNKQ -- Câu 1 đến Câu 6):}\n\\vspace{4pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.35}\n\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{6}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{h2} \\\\\n\\hline\n{a2} \\\\\n\\hline\n\\end{{tabularx}}\n\\vspace{{10pt}}\n\n"
        "\\fontsize{18}{24}\\selectfont\\textbf{\\color{brandBlue}Dạng 2 (Đúng/Sai -- Câu 7, 8, 9):}\n\\vspace{4pt}\n\n"
        "\\fontsize{15}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{3}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        "\\textbf{Câu 7} & \\textbf{Câu 8} & \\textbf{Câu 9} \\\\\n\\hline\n"
        f"\\textbf{{\\color{{brandRed}}{_tf_str(LY_TF[0])}}} & \\textbf{{\\color{{brandRed}}{_tf_str(LY_TF[1])}}} & \\textbf{{\\color{{brandRed}}{_tf_str(LY_TF[2])}}} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{10pt}\n\n"
        "\\fontsize{18}{24}\\selectfont\\textbf{\\color{brandBlue}Dạng 3 (Trả lời ngắn -- Câu 10 đến Câu 18):}\n\\vspace{4pt}\n\n"
        "\\fontsize{15}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{9}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{sh2_h} \\\\\n\\hline\n{sh2_a} \\\\\n\\hline\n\\end{{tabularx}}\n\\vspace*{{\\fill}}"
    )

    # Slide đáp án Chủ đề 3 (Sinh học)
    h3 = " & ".join(f"\\textbf{{{c['num']}}}" for c in SINH_MCQ)
    a3 = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in SINH_MCQ)
    sh3_h = " & ".join(f"\\textbf{{Câu {c['num']}}}" for c in SINH_SHORT)
    sh3_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in SINH_SHORT)
    slides.append(
        "\\fontsize{20}{26}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN -- CHỦ ĐỀ 3: SINH HỌC}\n\\vspace{6pt}\n\n"
        "\\textbf{\\color{brandBlue}Dạng 1 (TNKQ -- Câu 1 đến Câu 11):}\n\\vspace{3pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.28}\n\\fontsize{15}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{11}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{h3} \\\\\n\\hline\n{a3} \\\\\n\\hline\n\\end{{tabularx}}\n\\vspace{{8pt}}\n\n"
        "\\fontsize{17}{22}\\selectfont\\textbf{\\color{brandBlue}Dạng 2 (Đúng/Sai -- Câu 12 đến Câu 15):}\n\\vspace{3pt}\n\n"
        "\\fontsize{14}{19}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{2.2cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{2.2cm}|>{\\centering\\arraybackslash}X|}\n\\hline\n"
        f"\\textbf{{Câu 12}} & \\textbf{{\\color{{brandRed}}{_tf_str(SINH_TF[0])}}} & \\textbf{{Câu 13}} & \\textbf{{\\color{{brandRed}}{_tf_str(SINH_TF[1])}}} \\\\\n\\hline\n"
        f"\\textbf{{Câu 14}} & \\textbf{{\\color{{brandRed}}{_tf_str(SINH_TF[2])}}} & \\textbf{{Câu 15 (a--g)}} & \\textbf{{\\color{{brandRed}}{_tf_str(SINH_TF[3])}}} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{8pt}\n\n"
        "\\fontsize{17}{22}\\selectfont\\textbf{\\color{brandBlue}Dạng 3 (Trả lời ngắn -- Câu 16 đến Câu 18):}\n\\vspace{3pt}\n\n"
        "\\fontsize{15}{20}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{3}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{sh3_h} \\\\\n\\hline\n{sh3_a} \\\\\n\\hline\n\\end{{tabularx}}\n\\vspace*{{\\fill}}"
    )


def build_slides():
    slides = []

    # Slide 1: Bìa
    slides.append(
        "\\vspace*{\\fill}\n"
        "\\begin{center}\n"
        "{\\fontsize{22}{28}\\selectfont\\textbf{TRƯỜNG THCS THỐNG NHẤT -- TỔ: KHOA HỌC TỰ NHIÊN}}\\\\[14pt]\n"
        "{\\fontsize{36}{46}\\selectfont\\textbf{\\color{brandGreen}HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I}}\\\\[12pt]\n"
        "{\\fontsize{28}{36}\\selectfont\\textbf{\\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 9}}\\\\[10pt]\n"
        "{\\fontsize{20}{26}\\selectfont\\textit{Chủ đề 1: Hoá học \\quad | \\quad Chủ đề 2: Vật lí \\quad | \\quad Chủ đề 3: Sinh học}}\\\\[24pt]\n"
        "{\\fontsize{22}{28}\\selectfont\\textbf{\\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\\\[6pt]\n"
        "{\\fontsize{16}{22}\\selectfont\\textit{CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \\quad | \\quad CS2: 24 Đặng Thái Thân, TP Huế}}\n"
        "\\end{center}\n"
        "\\vspace*{\\fill}"
    )

    # Chủ đề 1: Hoá học
    add_section_cover(slides, "CHỦ ĐỀ 1 -- PHÂN MÔN HOÁ HỌC",
                      "CHẤT VÀ SỰ BIẾN ĐỔI CHẤT",
                      "Chương VI (Bài 18 -- 21) \\& Chương VII (Bài 22 -- 23)")
    add_mcq_slides(slides, HOA_MCQ, "HOÁ HỌC -- DẠNG 1: TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- 11)")
    add_tf_slides(slides, HOA_TF, "HOÁ HỌC -- DẠNG 2: TRẮC NGHIỆM ĐÚNG/SAI (Câu 12 -- 13)")
    add_short_slides(slides, HOA_SHORT, "HOÁ HỌC -- DẠNG 3: TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 14 -- 16)")
    add_essay_slides(slides, HOA_ESSAY, "HOÁ HỌC -- PHẦN II: TỰ LUẬN (Câu 1 -- 4)")

    # Chủ đề 2: Vật lí
    add_section_cover(slides, "CHỦ ĐỀ 2 -- PHÂN MÔN VẬT LÍ",
                      "NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI",
                      "Bài 2 -- Bài 8, Bài 16 \\& Bài 17")
    add_mcq_slides(slides, LY_MCQ, "VẬT LÍ -- DẠNG 1: TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- 6)")
    add_tf_slides(slides, LY_TF, "VẬT LÍ -- DẠNG 2: TRẮC NGHIỆM ĐÚNG/SAI (Câu 7 -- 9)")
    add_short_slides(slides, LY_SHORT, "VẬT LÍ -- DẠNG 3: TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 10 -- 18)")
    add_essay_slides(slides, LY_ESSAY, "VẬT LÍ -- PHẦN II: TỰ LUẬN (Câu 1 -- 5)")

    # Chủ đề 3: Sinh học
    add_section_cover(slides, "CHỦ ĐỀ 3 -- PHÂN MÔN SINH HỌC",
                      "VẬT SỐNG",
                      "Bài 36 -- Bài 41 (Di truyền học, DNA, RNA, Đột biến gene)")
    add_mcq_slides(slides, SINH_MCQ, "SINH HỌC -- DẠNG 1: TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- 11)")
    add_tf_slides(slides, SINH_TF, "SINH HỌC -- DẠNG 2: TRẮC NGHIỆM ĐÚNG/SAI (Câu 12 -- 15)")
    add_short_slides(slides, SINH_SHORT, "SINH HỌC -- DẠNG 3: TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 16 -- 18)")
    add_essay_slides(slides, SINH_ESSAY, "SINH HỌC -- PHẦN II: TỰ LUẬN (Câu 1 -- 5)")

    # Bảng đáp án tổng hợp cuối bộ slide
    add_answer_summary_slides(slides)

    return slides


def compile_pdf():
    slides = build_slides()
    preamble = r"""\documentclass{article}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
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
        cwd=OUT_DIR, capture_output=True,
    )
    if not os.path.exists(PDF_PATH):
        print("PDFLATEX ERROR:\n", res.stdout.decode("latin-1", errors="ignore")[-2500:])
        sys.exit(1)

    # Dọn file rác sau biên dịch (xoá luôn .tex tạm nếu chỉ cần giữ 1 file PDF sạch? Giữ .tex theo GEMINI.md Mục 3, xoá .aux/.log/.out)
    for ext in [".aux", ".log", ".out"]:
        p = os.path.join(OUT_DIR, BASE_NAME + ext)
        if os.path.exists(p):
            os.remove(p)

    doc = pymupdf.open(PDF_PATH)
    actual = len(doc)
    doc.close()
    print(f"[OK] PDF 16:9: {PDF_PATH}")
    print(f"     Expected slides = {len(slides)} | Actual PDF pages = {actual}")
    if actual != len(slides):
        print("[WARNING] Page count mismatch! Need to tighten font size on overflowing slides.")
        # Tìm slide nào bị tràn bằng cách kiểm tra nội dung từng trang
        doc = pymupdf.open(PDF_PATH)
        for idx in range(len(doc)):
            txt = doc[idx].get_text().strip().replace("\n", " ")[:90]
            print(f"  Page {idx+1:02d}: {txt}")
        doc.close()
    else:
        print("[PERFECT] Zero overflow -- every slide fits cleanly on exactly 1 page!")


if __name__ == "__main__":
    compile_pdf()
