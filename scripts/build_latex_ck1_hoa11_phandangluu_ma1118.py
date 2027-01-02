# -*- coding: utf-8 -*-
"""
Sinh 2 file LaTeX (.tex) chuẩn Form Đề Kiểm Tra (ex_test + mhchem + fancyhdr + chemfig)
từ bộ dữ liệu chuẩn (data_pdl1118_part1, data_pdl1118_part2), biên dịch ra 2 file PDF
(HocSinh & GiaoVien) bằng pdflatex và dọn sạch file rác.
"""

import glob
import os
import re
import subprocess
import sys

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from data_pdl1118_part1 import P1_QUESTIONS, P2_QUESTIONS
from data_pdl1118_part2 import P3_QUESTIONS, P4_QUESTIONS

SAN_PHAM = r"c:\Antigravity_Thanh\San_Pham"
IMG_DIR_TEX = "C:/Antigravity_Thanh/San_Pham/images_ck1_hoa11_phandangluu_1118"
BASE = "De_Kiem_Tra_CK1_Hoa_11_PhanDangLuu_Ma1118"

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
\usepackage{tikz}
\usepackage{chemfig}
\usepackage{fancyhdr}
\usepackage{enumitem}
\usepackage{tcolorbox}

\definecolor{hfRed}{HTML}{D32F2F}
\definecolor{hfGreen}{HTML}{8BC390}
\definecolor{mainGreen}{HTML}{2E7D32}
\definecolor{solBlue}{HTML}{1565C0}
\definecolor{tableGreen}{HTML}{E8F5E9}

\usepackage[EX_OPT]{ex_test}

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

HEADER_BLOCK = r"""\begin{minipage}[t]{0.42\textwidth}
\textbf{SỞ GD\&ĐT THÀNH PHỐ HUẾ}\\
\textbf{TRƯỜNG THPT PHAN ĐĂNG LƯU}\\
\textit{ĐỀ CHÍNH THỨC}\\
\textit{(Đề kiểm tra có 03 trang)}
\end{minipage}
\hfill
\begin{minipage}[t]{0.56\textwidth}
\raggedleft
\textbf{\color{hfRed}ĐỀ KIỂM TRA CUỐI KÌ I}\\
\textbf{MÔN: HOÁ HỌC -- LỚP 11}\\
{\small\textit{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}\\
\textbf{MÃ ĐỀ: 1118}
\end{minipage}

\vspace{4pt}
\noindent
\textit{Họ, tên thí sinh:} \dotfill \textit{Lớp:} \dotfill \textit{Số báo danh:} \dotfill

\vspace{3pt}
\noindent
\textit{\footnotesize (Cho biết nguyên tử khối của các nguyên tố: $\ce{H}=1;\ \ce{C}=12;\ \ce{N}=14;\ \ce{O}=16;\ \ce{S}=32$).}

\vspace{3pt}
{\color{hfGreen}\hrule height 0.6pt}
"""


def md_to_tex(text: str) -> str:
    """Chuyển đổi chuỗi định dạng chuẩn (~sub~, ^sup^, *bold*, _italic_, !red!) sang LaTeX."""
    s = text.replace("%", r"\%").replace("&", r"\&")
    # 1. Bảo vệ biểu thức đặc biệt Δ~r~H°~298~
    s = s.replace("Δ~r~H°~298~", "@@DELTAH@@")
    # 2. Xử lý _italic_, !red!, *bold* trước khi tạo _ hoặc ^ của LaTeX
    s = re.sub(r'_([^_]+)_', lambda m: f"\\textit{{{m.group(1)}}}", s)
    s = re.sub(r'!([^!]+)!', lambda m: f"\\textbf{{\\color{{hfRed}}{m.group(1)}}}", s)
    s = re.sub(r'\*([^\*]+)\*', lambda m: f"\\textbf{{{m.group(1)}}}", s)
    # 3. Xử lý chỉ số dưới ~...~ và trên ^...^ trước khi thay ký tự ° -> $^\circ$
    s = re.sub(r'~([^~]+)~', lambda m: f"$_{{\\mathrm{{{m.group(1)}}}}}$", s)
    s = re.sub(r'\^([^\^]+)\^', lambda m: f"$^{{\\mathrm{{{m.group(1)}}}}}$", s)
    # 4. Thay ký hiệu hóa học / toán học Unicode
    s = s.replace("@@DELTAH@@", r"$\Delta_{\mathrm{r}}H^\circ_{298}$")
    s = s.replace("⇌", r"$\rightleftharpoons$")
    s = s.replace("→", r"$\to$")
    s = s.replace("⇒", r"$\Rightarrow$")
    s = s.replace("↑", r"$\uparrow$")
    s = s.replace("×", r"$\times$")
    s = s.replace("≈", r"$\approx$")
    s = s.replace("−", "$-$")
    s = s.replace("°", r"$^\circ$")
    s = s.replace("–", "--")
    return s


def build_teacher_summary() -> str:
    ans_letters = ["A", "B", "C", "D"]
    p1_cells = " & ".join(rf"\textbf{{\color{{hfRed}}{ans_letters[q['ans']]}}}" for q in P1_QUESTIONS)
    p2_rows = []
    p2_titles = [
        r"Khí \ce{SO2} (sulfur dioxide) và môi trường",
        r"Quá trình chưng cất rượu gạo thủ công",
    ]
    for idx, q in enumerate(P2_QUESTIONS):
        cells = " & ".join(
            r"\textbf{\color{hfRed}Đ}" if ans == "Đúng" else r"\textbf{\color{gray}S}"
            for _, _, ans in q["stmts"]
        )
        p2_rows.append(rf"\textbf{{Câu {q['num']}}} & {p2_titles[idx]} & {cells} \\ \hline")
    p3_cells = " & ".join(rf"\textbf{{\color{{hfRed}}{q['ans']}}}" for q in P3_QUESTIONS)

    return rf"""
\vspace{{5pt}}
\begin{{center}}
{{\large\textbf{{\color{{hfRed}}BẢNG ĐÁP ÁN RÚT GỌN (BẢN GIÁO VIÊN -- MÃ ĐỀ 1118)}}}}
\end{{center}}

\noindent\textbf{{\color{{mainGreen}}1. Phần I: Trắc nghiệm nhiều phương án lựa chọn (3,0 điểm)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.2}}
\setlength{{\tabcolsep}}{{6pt}}
\begin{{tabular}}{{|c|c|c|c|c|c|c|c|c|c|c|c|c|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{1}} & \textbf{{2}} & \textbf{{3}} & \textbf{{4}} & \textbf{{5}} & \textbf{{6}} & \textbf{{7}} & \textbf{{8}} & \textbf{{9}} & \textbf{{10}} & \textbf{{11}} & \textbf{{12}} \\
\hline
\textbf{{Đ/A}} & {p1_cells} \\
\hline
\end{{tabular}}
\end{{center}}

\noindent\textbf{{\color{{mainGreen}}2. Phần II: Trắc nghiệm Đúng / Sai (2,0 điểm)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.2}}
\begin{{tabular}}{{|c|p{{7.8cm}}|c|c|c|c|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{Nội dung câu hỏi}} & \textbf{{Ý a)}} & \textbf{{Ý b)}} & \textbf{{Ý c)}} & \textbf{{Ý d)}} \\
\hline
{"".join(p2_rows)}
\end{{tabular}}
\end{{center}}

\noindent\textbf{{\color{{mainGreen}}3. Phần III: Trắc nghiệm Trả lời ngắn (2,0 điểm)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.2}}
\setlength{{\tabcolsep}}{{12pt}}
\begin{{tabular}}{{|c|c|c|c|c|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{Câu 1}} & \textbf{{Câu 2}} & \textbf{{Câu 3}} & \textbf{{Câu 4}} \\
\hline
\textbf{{Đáp án}} & {p3_cells} \\
\hline
\end{{tabular}}
\end{{center}}

\noindent\textbf{{\color{{mainGreen}}4. Tóm tắt đáp số Phần IV -- Tự luận (3,0 điểm)}}
\begin{{center}}
\renewcommand{{\arraystretch}}{{1.2}}
\begin{{tabular}}{{|c|c|p{{12.4cm}}|}}
\hline
\rowcolor{{tableGreen}}
\textbf{{Câu}} & \textbf{{Điểm}} & \textbf{{Đáp số cốt lõi}} \\
\hline
\textbf{{Câu 1}} & 1,0 đ & Chất bị oxi hóa bởi \ce{{H2SO4}} đặc, nóng: \textbf{{\ce{{Cu}}, \ce{{Fe(OH)2}}, \ce{{S}}}} (kèm 3 PTHH). \\
\hline
\textbf{{Câu 2}} & 1,0 đ & 2 đồng phân \ce{{C4H10}}: \ce{{CH3-CH2-CH2-CH3}} (butane) và \ce{{CH3-CH(CH3)-CH3}} (isobutane). \\
\hline
\textbf{{Câu 3}} & 1,0 đ & a) $M = 58 \Rightarrow$ CTPT: \textbf{{\ce{{C3H6O}}}}. \quad b) Nhóm chức carbonyl (\ce{{C=O}}, ketone \ce{{-CO-}}). \\
\hline
\end{{tabular}}
\end{{center}}
\vspace{{4pt}}
"""


def build_p1_tex() -> str:
    out = [
        r"\vspace{4pt}",
        r"\noindent\textbf{\color{mainGreen}PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.}",
        r"\\\textit{Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án. (12 Câu; 3,0 điểm)}",
        r"\setcounter{ex}{0}",
    ]
    for q in P1_QUESTIONS:
        prompt_tex = md_to_tex(q["prompt"]).replace("\n", r"\\ ")
        choice_cmd = r"\choice"
        if q.get("layout") == "1row":
            choice_cmd = r"\choice"
        elif q.get("layout") == "2rows":
            choice_cmd = r"\choice[2]"
        elif q.get("layout") == "4rows":
            choice_cmd = r"\choice[1]"

        opts_lines = []
        for idx, (_, body) in enumerate(q["opts"]):
            prefix = r"\True " if idx == q["ans"] else ""
            clean_body = body.rstrip(".")
            opts_lines.append("{" + prefix + md_to_tex(clean_body) + "}")

        sol_tex = r"\\ ".join(md_to_tex(line) for line in q["sol"])
        out.append(
            f"\\begin{{ex}}\n{prompt_tex}\n{choice_cmd}\n"
            + "\n".join(opts_lines)
            + f"\n\\loigiai{{{sol_tex}}}\n\\end{{ex}}\n"
        )
    return "\n".join(out)


def build_p2_tex() -> str:
    out = [
        r"\vspace{4pt}",
        r"\noindent\textbf{\color{mainGreen}PHẦN II. Câu trắc nghiệm đúng sai.}",
        r"\\\textit{Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai. (2 Câu; 2,0 điểm)}",
        r"\setcounter{ex}{0}",
    ]
    for q in P2_QUESTIONS:
        prompt_tex = md_to_tex(q["prompt"]).replace("\n", r"\\ ")
        stmt_lines = []
        for _, body, ans in q["stmts"]:
            prefix = r"\True " if ans == "Đúng" else ""
            clean_body = body.rstrip(".")
            stmt_lines.append("{" + prefix + md_to_tex(clean_body) + "}")
        sol_tex = r"\\ ".join(md_to_tex(line) for line in q["sol"])
        out.append(
            f"\\begin{{ex}}\n{prompt_tex}\n\\choiceTF[t]\n"
            + "\n".join(stmt_lines)
            + f"\n\\loigiai{{{sol_tex}}}\n\\end{{ex}}\n"
        )
    return "\n".join(out)


def build_p3_tex() -> str:
    out = [
        r"\vspace{4pt}",
        r"\noindent\textbf{\color{mainGreen}PHẦN III. Câu trắc nghiệm trả lời ngắn.}",
        r"\\\textit{Thí sinh trả lời từ câu 1 đến câu 4. (4 Câu; 2,0 điểm)}",
        r"\setcounter{ex}{0}",
    ]
    for q in P3_QUESTIONS:
        prompt_tex = md_to_tex(q["prompt"]).replace("\n", r"\\ ")
        img_tex = ""
        if q.get("img"):
            fname = os.path.basename(q["img"])
            img_tex = f"\n\\begin{{center}}\\includegraphics[width={q['img_w']}cm]{{{IMG_DIR_TEX}/{fname}}}\\end{{center}}\n"
        after_tex = md_to_tex(q["prompt_after"]) if q.get("prompt_after") else ""
        sol_tex = r"\\ ".join(md_to_tex(line) for line in q["sol"])
        out.append(
            f"\\begin{{ex}}\n{prompt_tex}{img_tex}{after_tex}\n"
            f"\\shortans{{{q['ans']}}}\n"
            f"\\loigiai{{{sol_tex}}}\n\\end{{ex}}\n"
        )
    return "\n".join(out)


def build_p4_tex(is_teacher: bool) -> str:
    out = [
        r"\vspace{5pt}",
        r"\noindent\textbf{\color{mainGreen}PHẦN IV. Tự luận.}\\",
        r"\textit{Thí sinh trả lời từ câu 1 đến câu 3. (3 Câu; 3,0 điểm)}\par",
    ]
    for q in P4_QUESTIONS:
        prompt_tex = md_to_tex(q["prompt"])
        out.append(rf"\vspace{{4pt}}\noindent\textbf{{Câu {q['num']} ({q['score']}).}} {prompt_tex}")
        for item in q.get("sub_items", []):
            out.append(r"\\ \hspace*{0.4cm}" + md_to_tex(item))
        if q.get("img"):
            fname = os.path.basename(q["img"])
            img_w = 9.0 if not is_teacher else q["img_w"]
            out.append(f"\n\\begin{{center}}\\includegraphics[width={img_w}cm]{{{IMG_DIR_TEX}/{fname}}}\\end{{center}}")

        if is_teacher:
            sol_lines = r"\\ ".join(md_to_tex(line) for line in q["sol"])
            sol_img_tex = ""
            if q.get("sol_img"):
                fname = os.path.basename(q["sol_img"])
                sol_img_tex = f"\n\\begin{{center}}\\includegraphics[width={q['sol_img_w']}cm]{{{IMG_DIR_TEX}/{fname}}}\\end{{center}}"
            out.append(
                "\n\\begin{tcolorbox}[colback=blue!3!white,colframe=solBlue,title=\\textbf{Lời giải chi tiết},fonttitle=\\small,boxrule=0.6pt,left=6pt,right=6pt,top=4pt,bottom=4pt]\n"
                + sol_lines + sol_img_tex + "\n\\end{tcolorbox}\n"
            )
        else:
            n_lines = 2 if q["num"] in (1, 2) else 0
            if n_lines > 0:
                out.append("\n\\vspace{2pt}")
                for _ in range(n_lines):
                    out.append(r"\noindent\dotfill\par\vspace{2pt}")
            else:
                out.append(r"\par")
    return "\n".join(out)


def build_tex_content(is_teacher: bool) -> str:
    ex_opt = "solcolor" if is_teacher else "dethi"
    parts = [PREAMBLE.replace("EX_OPT", ex_opt), HEADER_BLOCK]
    if is_teacher:
        parts.append(build_teacher_summary())
    parts.extend([
        build_p1_tex(),
        build_p2_tex(),
        build_p3_tex(),
        build_p4_tex(is_teacher=is_teacher),
        r"""
\vspace{6pt}
\begin{center}
\rule[0.5ex]{2.0cm}{0.6pt}\ \textbf{HẾT}\ \rule[0.5ex]{2.0cm}{0.6pt}\\[2pt]
\textit{\textbf{Học sinh không được sử dụng tài liệu; Giáo viên không được giải thích gì thêm}}
\end{center}
\end{document}
""",
    ])
    return "\n".join(parts)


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
    print(f"[OK] Compiled PDF: {tex_filename.replace('.tex', '.pdf')}")


def cleanup_aux():
    patterns = [f"{BASE}*.aux", f"{BASE}*.log", f"{BASE}*.thm", f"{BASE}*.out", "ans-*.tex"]
    removed = 0
    for pat in patterns:
        for f in glob.glob(os.path.join(SAN_PHAM, pat)):
            try:
                os.remove(f)
                removed += 1
            except OSError:
                pass
    print(f"[OK] Cleaned up {removed} temporary files.")


if __name__ == "__main__":
    hs_tex = f"{BASE}_HocSinh.tex"
    gv_tex = f"{BASE}_GiaoVien.tex"

    with open(os.path.join(SAN_PHAM, hs_tex), "w", encoding="utf-8") as f:
        f.write(build_tex_content(is_teacher=False))
    with open(os.path.join(SAN_PHAM, gv_tex), "w", encoding="utf-8") as f:
        f.write(build_tex_content(is_teacher=True))

    compile_tex(hs_tex)
    compile_tex(gv_tex)
    cleanup_aux()
