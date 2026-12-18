# -*- coding: utf-8 -*-
"""
SINH 6 FILE LATEX (.tex) VÀ BIÊN DỊCH 6 FILE PDF (.pdf) CHO 3 ĐỀ KIỂM TRA CUỐI HỌC KÌ 1
MÔN HÓA HỌC 11 - NĂM HỌC 2026 - 2027 (Mã đề 111, 112, 113).
Chuẩn Form Đề Kiểm Tra (ex_test + mhchem + fancyhdr, màu hfRed #D32F2F & hfGreen #8BC390).
"""

import glob
import os
import re
import subprocess
import sys

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, r'c:\Antigravity_Thanh\scripts')
from data_3_de_ck1_hoa11_2026_2027 import ALL_EXAMS, verify_matrix

SAN_PHAM = r"c:\Antigravity_Thanh\San_Pham"

PREAMBLE = r"""\documentclass[11pt,a4paper]{article}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese]{babel}
\usepackage{amsmath,amssymb}
\usepackage[version=4]{mhchem}
\usepackage{geometry}
\geometry{top=1.5cm,bottom=1.2cm,left=1.4cm,right=1.4cm,headheight=28pt,headsep=12pt,footskip=18pt}
\usepackage{graphicx}
\usepackage{xcolor}
\usepackage{tabularx}
\usepackage{array}
\usepackage{colortbl}
\usepackage{fancyhdr}
\usepackage{enumitem}
\usepackage{multido}
\usepackage{tcolorbox}

\definecolor{hfRed}{HTML}{D32F2F}
\definecolor{hfGreen}{HTML}{8BC390}
\definecolor{mainGreen}{HTML}{2E7D32}
\definecolor{solBlue}{HTML}{1565C0}
\definecolor{tableGreen}{HTML}{E8F5E9}

\usepackage[EX_TEST_OPT]{ex_test}

\pagestyle{fancy}
\fancyhf{}
\renewcommand{\headrulewidth}{0.75pt}
\renewcommand{\headrule}{\hbox to\headwidth{\color{hfGreen}\leaders\hrule height \headrulewidth\hfill}}
\renewcommand{\footrulewidth}{0.75pt}
\renewcommand{\footrule}{\hbox to\headwidth{\color{hfGreen}\leaders\hrule height \footrulewidth\hfill}}

\fancyhead[L]{\small\itshape\color{hfRed}Tài liệu lưu hành nội bộ}
\fancyhead[R]{\small\color{hfRed}Thầy \textbf{TRẦN VĂN THẠNH} - 0777.470.803}

\fancyfoot[L]{\footnotesize\itshape\color{hfRed}CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad|\quad CS2: 24 Đặng Thái Thân, TP Huế}
\fancyfoot[R]{\small\textbf{\color{hfRed}Trang \thepage}}

\setlength{\parindent}{0pt}
\setlength{\parskip}{2pt}

\begin{document}
"""


def rich_to_tex(text: str) -> str:
    """Chuyển cú pháp rich text (~sub~, ^sup^, Unicode hóa học) sang LaTeX an toàn với pdflatex."""
    s = text.strip()
    # Escape LaTeX specials first
    s = s.replace("\\", r"\textbackslash{}")
    s = s.replace("%", r"\%")
    s = s.replace("&", r"\&")
    s = s.replace("#", r"\#")
    s = s.replace("_", r"\_")

    # Convert special reaction arrows with conditions: —(t^o^)→ , —(ánh sáng)→ , ⇌(V~2~O~5~, 450 ^o^C)
    # Handle ~sub~ and ^sup^ first into LaTeX textsubscript/textsuperscript
    def sub_repl(m):
        inner = m.group(1)
        inner = inner.replace("–", "-")
        return r"\textsubscript{" + inner + "}"

    def sup_repl(m):
        inner = m.group(1)
        if inner == "o":
            return r"$^\circ$"
        inner = inner.replace("–", "-")
        return r"\textsuperscript{" + inner + "}"

    s = re.sub(r"~([^~]+)~", sub_repl, s)
    s = re.sub(r"\^([^\^]+)\^", sup_repl, s)

    # Unicode replacements
    replacements = [
        ("ø", r"\o "),
        ("Ø", r"\O "),
        ("Δ", r"$\Delta$"),
        ("σ", r"$\sigma$"),
        ("π", r"$\pi$"),
        ("·", r"$\cdot$"),
        ("⇌", r"$\rightleftharpoons$"),
        ("→", r"$\to$"),
        ("⇒", r"$\Rightarrow$"),
        ("↑", r"$\uparrow$"),
        ("↓", r"$\downarrow$"),
        ("≥", r"$\ge$"),
        ("≤", r"$\le$"),
        ("≡", r"$\equiv$"),
        ("≈", r"$\approx$"),
        ("×", r"$\times$"),
        ("°", r"$^\circ$"),
        ("—", "---"),
        ("–", "--"),
        ("…", r"\ldots "),
        ("►", r"$\blacktriangleright$"),
    ]
    for u, lx in replacements:
        s = s.replace(u, lx)
    return s


def format_multiline_tex(text: str) -> str:
    lines = [ln.rstrip() for ln in text.strip().split("\n")]
    out = []
    for ln in lines:
        stripped = ln.lstrip()
        tex_ln = rich_to_tex(stripped)
        if ln.startswith("  ") and not stripped.startswith("-"):
            out.append(r"\hspace*{12pt}" + tex_ln)
        else:
            out.append(tex_ln)
    return "\\\\\n".join(out)


def clean_option_tex(opt_str: str):
    """Tách nhãn A./B./C./D. và cờ đáp án đúng từ chuỗi option."""
    s = opt_str.strip()
    is_correct = False
    if s.startswith("*") and s.endswith("*"):
        is_correct = True
        s = s[1:-1].strip()
    s = re.sub(r"^[A-D]\.\s*", "", s)
    s = s.rstrip(".")
    return rich_to_tex(s), is_correct


def build_header_block(exam, is_teacher: bool) -> str:
    num = exam["exam_num"]
    code = exam["exam_code"]
    masses = rich_to_tex(exam["atomic_masses"])
    gv_banner = (
        "\n\\vspace{3pt}\n\\begin{center}\n"
        "\\textbf{\\color{hfRed}(BẢN GIÁO VIÊN -- CÓ LỜI GIẢI CHI TIẾT)}\n"
        "\\end{center}\n"
    ) if is_teacher else ""

    return rf"""\begin{{minipage}}[t]{{0.44\textwidth}}
\textbf{{SỞ GD\&ĐT THÀNH PHỐ HUẾ}}\\
\textbf{{ĐỀ KIỂM TRA ĐỊNH KỲ}}\\
\textit{{ĐỀ CHÍNH THỨC}}\\
\textit{{(Đề thi gồm 04 phần -- 21 câu)}}
\end{{minipage}}
\hfill
\begin{{minipage}}[t]{{0.54\textwidth}}
\raggedleft
\textbf{{\color{{hfRed}}ĐỀ KIỂM TRA CUỐI HỌC KÌ I (ĐỀ SỐ {num})}}\\
\textbf{{NĂM HỌC 2026 -- 2027}}\\
\textbf{{MÔN: HÓA HỌC -- LỚP 11}}\\
{{\small\textit{{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}}}\\
\textbf{{MÃ ĐỀ THI: {code}}}
\end{{minipage}}
{gv_banner}
\vspace{{4pt}}
\noindent
\textit{{Họ, tên thí sinh:}} \dotfill \textit{{Lớp:}} \dotfill \textit{{Số báo danh:}} \dotfill

\vspace{{3pt}}
\noindent
\textit{{\footnotesize (Cho biết nguyên tử khối: {masses}).}}

\vspace{{3pt}}
{{\color{{hfGreen}}\hrule height 0.6pt}}
"""


def build_teacher_summary(exam) -> str:
    code = exam["exam_code"]
    num = exam["exam_num"]

    p1_ans = " & ".join(
        rf"\textbf{{\color{{hfRed}}{q['correct']}}}" for q in exam["p1"]
    )
    p2_rows = []
    for q in exam["p2"]:
        vals = " & ".join(
            (r"\textbf{\color{hfRed}Đ}" if it[2] == "Đúng" else r"\textbf{\color{gray}S}")
            for it in q["items"]
        )
        p2_rows.append(
            rf"\textbf{{Câu {q['num']}}} & {rich_to_tex(q['title'])} & {vals} \\ \hline"
        )
    p2_rows_str = "\n".join(p2_rows)

    p3_hdrs = " & ".join(rf"\textbf{{Câu {q['num']}}}" for q in exam["p3"])
    p3_vals = " & ".join(rf"\textbf{{\color{{hfRed}}{rich_to_tex(q['answer'])}}}" for q in exam["p3"])

    p4_rows = []
    for q in exam["p4"]:
        p4_rows.append(
            rf"\textbf{{Câu {q['num']}}} & 1,0 đ & {rich_to_tex(q['summary_ans'])} \\ \hline"
        )
    p4_rows_str = "\n".join(p4_rows)

    return rf"""
\newpage
\begin{{center}}
{{\large\textbf{{\color{{hfRed}}BẢNG ĐÁP ÁN \& BIỂU ĐIỂM TỔNG HỢP (ĐỀ SỐ {num} -- MÃ ĐỀ {code})}}}}
\end{{center}}

\vspace{{3pt}}
\noindent
\textbf{{\color{{mainGreen}}1. Phần I: Trắc nghiệm nhiều phương án lựa chọn (3,0 điểm -- 0,25 đ/câu)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.25}}
\setlength{{\tabcolsep}}{{6pt}}
\begin{{tabular}}{{|c|c|c|c|c|c|c|c|c|c|c|c|c|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{1}} & \textbf{{2}} & \textbf{{3}} & \textbf{{4}} & \textbf{{5}} & \textbf{{6}} & \textbf{{7}} & \textbf{{8}} & \textbf{{9}} & \textbf{{10}} & \textbf{{11}} & \textbf{{12}} \\
\hline
\textbf{{Đ/A}} & {p1_ans} \\
\hline
\end{{tabular}}
\end{{center}}

\vspace{{4pt}}
\noindent
\textbf{{\color{{mainGreen}}2. Phần II: Trắc nghiệm Đúng / Sai (2,0 điểm -- 0,25 đ/ý)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.25}}
\begin{{tabular}}{{|c|p{{7.8cm}}|c|c|c|c|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{Chủ đề}} & \textbf{{Ý a)}} & \textbf{{Ý b)}} & \textbf{{Ý c)}} & \textbf{{Ý d)}} \\
\hline
{p2_rows_str}
\end{{tabular}}
\end{{center}}

\vspace{{4pt}}
\noindent
\textbf{{\color{{mainGreen}}3. Phần III: Trắc nghiệm Trả lời ngắn (2,0 điểm -- 0,5 đ/câu)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.25}}
\setlength{{\tabcolsep}}{{10pt}}
\begin{{tabular}}{{|c|c|c|c|c|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & {p3_hdrs} \\
\hline
\textbf{{Đáp án}} & {p3_vals} \\
\hline
\end{{tabular}}
\end{{center}}

\vspace{{4pt}}
\noindent
\textbf{{\color{{mainGreen}}4. Phần IV: Tóm tắt đáp số Tự luận (3,0 điểm -- 1,0 đ/câu)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.25}}
\begin{{tabular}}{{|c|c|p{{12.2cm}}|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{Điểm}} & \textbf{{Nội dung yêu cầu \& Đáp số cốt lõi}} \\
\hline
{p4_rows_str}
\end{{tabular}}
\end{{center}}
"""


def build_tex_for_exam(exam, is_teacher: bool) -> str:
    ext_opt = "solcolor" if is_teacher else "dethi"
    parts = [PREAMBLE.replace("EX_TEST_OPT", ext_opt), build_header_block(exam, is_teacher)]

    # PHẦN I
    parts.append(r"""
\vspace{5pt}
\noindent
{\color{mainGreen}\textbf{PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).}}\\
\textit{\small Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án (0,25 điểm/câu).}
\vspace{2pt}
""")
    for q in exam["p1"]:
        stem_tex = rich_to_tex(q["stem"])
        opt_blocks = []
        for o in q["opts"]:
            txt, is_c = clean_option_tex(o)
            if is_teacher and is_c:
                opt_blocks.append(r"{\True " + txt + "}")
            else:
                opt_blocks.append("{" + txt + "}")
        lg = ""
        if is_teacher:
            sol_tex = format_multiline_tex(q["solution"])
            lg = "\n\\loigiai{\n" + sol_tex + r"\\" + "\n\\textbf{Chọn " + q["correct"] + ".}\n}"
        parts.append(
            "\n\\begin{ex}\n"
            + stem_tex + "\n\\choice\n"
            + "\n".join(opt_blocks)
            + lg + "\n\\end{ex}\n"
        )

    # PHẦN II
    parts.append(r"""
\vspace{6pt}
\noindent
{\color{mainGreen}\textbf{PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).}}\\
\textit{\small Thí sinh trả lời từ câu 13 đến câu 14. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai (0,25 điểm/ý).}
\vspace{2pt}
""")
    for q in exam["p2"]:
        stem_tex = rich_to_tex(q["stem"])
        item_blocks = []
        for lbl, txt, ans, _, _ in q["items"]:
            tx = rich_to_tex(txt.rstrip("."))
            if is_teacher and ans == "Đúng":
                item_blocks.append(r"{\True " + tx + "}")
            else:
                item_blocks.append("{" + tx + "}")
        lg = ""
        if is_teacher:
            sol_tex = format_multiline_tex(q["solution"])
            lg = "\n\\loigiai{\n" + sol_tex + "\n}"
        parts.append(
            "\n\\begin{ex}\n"
            + stem_tex + "\n\\choiceTF\n"
            + "\n".join(item_blocks)
            + lg + "\n\\end{ex}\n"
        )

    # PHẦN III
    parts.append(r"""
\vspace{6pt}
\noindent
{\color{mainGreen}\textbf{PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (2,0 điểm).}}\\
\textit{\small Thí sinh trả lời từ câu 15 đến câu 18. Mỗi câu trả lời đúng được 0,5 điểm.}
\vspace{2pt}
""")
    for q in exam["p3"]:
        stem_tex = format_multiline_tex(q["stem"])
        ans_line = (
            "" if is_teacher else "\n\\hfill \\textbf{Trả lời:} \\underline{\\hspace{2.8cm}}"
        )
        lg = ""
        if is_teacher:
            sol_tex = format_multiline_tex(q["solution"])
            lg = (
                "\n\\loigiai{\n" + sol_tex + r"\\" + "\n"
                + r"\textbf{\color{hfRed}Đáp số chuẩn: " + rich_to_tex(q["answer"]) + "}\n}"
            )
        parts.append(
            "\n\\begin{ex}\n"
            + stem_tex + ans_line + lg + "\n\\end{ex}\n"
        )

    # PHẦN IV
    parts.append(r"""
\vspace{6pt}
\noindent
{\color{mainGreen}\textbf{PHẦN IV. Tự luận (3,0 điểm).}}\\
\textit{\small Thí sinh trình bày lời giải chi tiết từ câu 19 đến câu 21 (1,0 điểm/câu).}
\vspace{3pt}
""")
    for q in exam["p4"]:
        stem_tex = format_multiline_tex(q["stem"])
        parts.append(
            f"\n\\noindent\\textbf{{Câu {q['num']} ({q['points']}).}} {stem_tex}\n"
        )
        if not is_teacher:
            dot_lines = "".join("\\noindent\\makebox[\\linewidth]{\\dotfill}\\\\[6pt]\n" for _ in range(5))
            parts.append(
                "\n\\vspace{2pt}\n\\noindent\\textit{Bài làm:}\\\\[4pt]\n"
                + dot_lines
            )
        else:
            sol_tex = format_multiline_tex(q["solution"])
            parts.append(
                "\n\\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]\n"
                "\\textbf{\\color{solBlue}Lời giải chi tiết:}\\\\[2pt]\n"
                + sol_tex
                + "\n\\end{tcolorbox}\n"
            )

    parts.append(r"""
\vspace{6pt}
\begin{center}
\rule[0.5ex]{2.2cm}{0.6pt}\;\;\textbf{HẾT}\;\;\rule[0.5ex]{2.2cm}{0.6pt}
\end{center}
""")

    if is_teacher:
        parts.append(build_teacher_summary(exam))

    parts.append("\n\\end{document}\n")
    return "".join(parts)


def compile_tex(tex_filename: str):
    for run in range(2):
        res = subprocess.run(
            ["pdflatex", "-interaction=nonstopmode", tex_filename],
            cwd=SAN_PHAM,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if res.returncode != 0:
            print(f"[ERROR] pdflatex failed on {tex_filename} (pass {run+1}):")
            print(res.stdout[-2500:])
            raise RuntimeError(f"pdflatex failed on {tex_filename}")
    print(f"  [PDF]  {tex_filename[:-4]}.pdf")


def cleanup_aux(prefix: str):
    patterns = [f"{prefix}*.aux", f"{prefix}*.log", f"{prefix}*.thm", f"{prefix}*.out", "ans-*.tex"]
    removed = 0
    for pat in patterns:
        for f in glob.glob(os.path.join(SAN_PHAM, pat)):
            try:
                os.remove(f)
                removed += 1
            except OSError:
                pass
    print(f"  [CLEAN] Da don {removed} file tam.")


def main():
    verify_matrix()
    prefix = "De_Kiem_Tra_CK1_Hoa_11_2026_2027"
    for ex in ALL_EXAMS:
        base = f"{prefix}_De{ex['exam_num']}_Ma{ex['exam_code']}"
        for is_teacher, suffix in [(False, "HocSinh"), (True, "GiaoVien")]:
            tex_name = f"{base}_{suffix}.tex"
            tex_path = os.path.join(SAN_PHAM, tex_name)
            with open(tex_path, "w", encoding="utf-8") as f:
                f.write(build_tex_for_exam(ex, is_teacher=is_teacher))
            print(f"  [TEX]  {tex_name}")
            compile_tex(tex_name)
    cleanup_aux(prefix)
    print("HOAN THANH BIEN DICH 6 FILE PDF & DON SACH FILE RAC!")


if __name__ == "__main__":
    main()
