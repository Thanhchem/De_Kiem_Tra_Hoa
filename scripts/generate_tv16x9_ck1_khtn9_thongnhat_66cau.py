# -*- coding: utf-8 -*-
r"""
BIÊN DỊCH FILE PDF DẠY TRÊN MÁY TÍNH / TIVI 16:9 (ĐÁNH SỐ LIÊN TỤC CÂU 1 – CÂU 66)
TRƯỜNG THCS THỐNG NHẤT – HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I – KHTN LỚP 9
Khớp 100% thứ tự câu trong bản Học sinh 6 trang (Câu 1 -> Câu 66).

Xuất file:
  c:\Antigravity_Thanh\San_Pham\Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_66Cau_DayTrenMayTinh_16x9.pdf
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
    HOA_MCQ, HOA_TF, HOA_SHORT, HOA_ESSAY,
    LY_MCQ, LY_TF, LY_SHORT, LY_ESSAY,
    SINH_MCQ, SINH_TF, SINH_SHORT, SINH_ESSAY,
)
from generate_tv16x9_ck1_khtn9_thongnhat import (
    md_to_tex, add_mcq_slides, add_tf_slides, add_short_slides, add_essay_slides,
)

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
BASE_NAME = "Huong_Dan_On_Tap_CK1_KHTN_9_ThongNhat_66Cau_DayTrenMayTinh_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")


def build_ordered_66():
    p1 = [{**it, "num": i + 1} for i, it in enumerate(HOA_MCQ + LY_MCQ + SINH_MCQ)]
    # Chỉnh tham chiếu ở Câu 28 từ "Câu 10" -> "Câu 27" cho chuẩn khớp đề 66 câu
    p1[27]["q"] = p1[27]["q"].replace("ở Câu 10", "ở Câu 27")
    p2 = [{**it, "num": 29 + i} for i, it in enumerate(HOA_TF + LY_TF + SINH_TF)]
    p3 = [{**it, "num": 38 + i} for i, it in enumerate(HOA_SHORT + LY_SHORT + SINH_SHORT)]
    p4 = [{**it, "num": 53 + i} for i, it in enumerate(HOA_ESSAY + LY_ESSAY + SINH_ESSAY)]
    return p1, p2, p3, p4


def add_answer_slides_66(slides, p1, p2, p3):
    def _tf_str(it):
        return " -- ".join("Đ" if a.startswith("Đ") else "S" for _, a in it["items"])

    # Slide đáp án Phần I (Câu 1–28) & Dạng 2 (Câu 29–37)
    r1_h = " & ".join(f"\\textbf{{{c['num']}}}" for c in p1[:14])
    r1_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in p1[:14])
    r2_h = " & ".join(f"\\textbf{{{c['num']}}}" for c in p1[14:])
    r2_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{c['ans']}}}" for c in p1[14:])

    tf_rows = []
    for k in range(0, 8, 2):
        cA, cB = p2[k], p2[k + 1]
        tf_rows.append(
            f"\\textbf{{Câu {cA['num']}}} & \\textbf{{\\color{{brandRed}}{_tf_str(cA)}}} & "
            f"\\textbf{{Câu {cB['num']}}} & \\textbf{{\\color{{brandRed}}{_tf_str(cB)}}} \\\\\n\\hline"
        )
    c_last = p2[8]
    tf_rows.append(
        f"\\textbf{{Câu {c_last['num']} (a--g)}} & \\multicolumn{{3}}{{c|}}{{\\textbf{{\\color{{brandRed}}{_tf_str(c_last)}}}}} \\\\\n\\hline"
    )

    slides.append(
        "\\fontsize{18}{24}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- PHẦN I (CÂU 1 -- 28) \\& DẠNG 2 (CÂU 29 -- 37)}\n\\vspace{6pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.22}\n\\fontsize{14}{18}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{14}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{r1_h} \\\\\n\\hline\n{r1_a} \\\\\n\\hline\n"
        f"{r2_h} \\\\\n\\hline\n{r2_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{8pt}\n\n"
        "\\fontsize{14}{18}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|>{\\centering\\arraybackslash}p{3.0cm}|>{\\centering\\arraybackslash}X|>{\\centering\\arraybackslash}p{3.0cm}|>{\\centering\\arraybackslash}X|}\n\\hline\n"
        + "\n".join(tf_rows) + "\n"
        "\\end{tabularx}\n\\vspace*{\\fill}"
    )

    # Slide đáp án Dạng 3 (Câu 38–52)
    s1_h = " & ".join(f"\\textbf{{C{c['num']}}}" for c in p3[:8])
    s1_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in p3[:8])
    s2_h = " & ".join(f"\\textbf{{C{c['num']}}}" for c in p3[8:])
    s2_a = " & ".join(f"\\textbf{{\\color{{brandRed}}{md_to_tex(c['ans'])}}}" for c in p3[8:])

    slides.append(
        "\\fontsize{20}{26}\\selectfont\n"
        "\\textbf{\\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- DẠNG 3: TRẢ LỜI NGẮN (CÂU 38 -- 52)}\n\\vspace{12pt}\n\n"
        "\\renewcommand{\\arraystretch}{1.5}\n\\fontsize{16}{21}\\selectfont\n"
        "\\begin{tabularx}{\\linewidth}{|*{8}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{s1_h} \\\\\n\\hline\n{s1_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace{14pt}\n\n"
        "\\begin{tabularx}{\\linewidth}{|*{7}{>{\\centering\\arraybackslash}X|}}\n\\hline\n"
        f"{s2_h} \\\\\n\\hline\n{s2_a} \\\\\n\\hline\n"
        "\\end{tabularx}\n\\vspace*{\\fill}"
    )


def compile_pdf():
    p1, p2, p3, p4 = build_ordered_66()
    slides = []

    # Slide 1: Bìa
    slides.append(
        "\\vspace*{\\fill}\n"
        "\\begin{center}\n"
        "{\\fontsize{22}{28}\\selectfont\\textbf{TRƯỜNG THCS THỐNG NHẤT -- TỔ: KHOA HỌC TỰ NHIÊN}}\\\\[14pt]\n"
        "{\\fontsize{36}{46}\\selectfont\\textbf{\\color{brandGreen}HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I}}\\\\[12pt]\n"
        "{\\fontsize{28}{36}\\selectfont\\textbf{\\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 9}}\\\\[10pt]\n"
        "{\\fontsize{20}{26}\\selectfont\\textit{Trọn bộ 66 câu (Câu 1 -- Câu 66): TNKQ • Đúng/Sai • Trả lời ngắn • Tự luận}}\\\\[24pt]\n"
        "{\\fontsize{22}{28}\\selectfont\\textbf{\\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\\\[6pt]\n"
        "{\\fontsize{16}{22}\\selectfont\\textit{CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \\quad | \\quad CS2: 24 Đặng Thái Thân, TP Huế}}\n"
        "\\end{center}\n"
        "\\vspace*{\\fill}"
    )

    add_mcq_slides(slides, p1, "I. TRẮC NGHIỆM NHIỀU LỰA CHỌN (Câu 1 -- Câu 28)")
    add_tf_slides(slides, p2, "DẠNG 2: TRẮC NGHIỆM ĐÚNG/SAI (Câu 29 -- Câu 37)")
    add_short_slides(slides, p3, "DẠNG 3: TRẮC NGHIỆM TRẢ LỜI NGẮN (Câu 38 -- Câu 52)")
    add_essay_slides(slides, p4, "II. TỰ LUẬN (Câu 53 -- Câu 66)")
    add_answer_slides_66(slides, p1, p2, p3)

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

    for ext in [".aux", ".log", ".out"]:
        p = os.path.join(OUT_DIR, BASE_NAME + ext)
        if os.path.exists(p):
            os.remove(p)

    doc = pymupdf.open(PDF_PATH)
    actual = len(doc)
    doc.close()
    print(f"[OK] PDF 16:9 (66 cau): {PDF_PATH}")
    print(f"     Expected slides = {len(slides)} | Actual PDF pages = {actual}")
    if actual != len(slides):
        print("[WARNING] Page count mismatch!")
    else:
        print("[PERFECT] Zero overflow -- every slide fits cleanly on exactly 1 page!")


if __name__ == "__main__":
    compile_pdf()
