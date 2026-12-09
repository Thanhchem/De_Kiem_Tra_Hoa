# -*- coding: utf-8 -*-
"""
Sinh 2 file LaTeX (.tex) chuẩn Form Đề Kiểm Tra (ex_test + mhchem + fancyhdr)
và biên dịch bằng pdflatex ra 2 file PDF (HocSinh & GiaoVien), dọn sạch file rác.
Đề kiểm tra Cuối Học Kỳ II - Môn Hóa học 11 - THPT Nguyễn Trường Tộ (TP Huế) - Mã đề 114
"""

import glob
import os
import subprocess

SAN_PHAM = r"c:\Antigravity_Thanh\San_Pham"
IMG_DIR = "C:/Antigravity_Thanh/San_Pham/images_hoa11_ntt_114"
BASE = "De_Kiem_Tra_CK2_Hoa_11_NguyenTruongTo_Ma114"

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
\usepackage{multido}
\usepackage{tcolorbox}

\definecolor{hfRed}{HTML}{D32F2F}
\definecolor{hfGreen}{HTML}{8BC390}
\definecolor{mainGreen}{HTML}{2E7D32}
\definecolor{solBlue}{HTML}{1565C0}
\definecolor{tableGreen}{HTML}{E8F5E9}

\usepackage{ex_test}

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

HEADER_BLOCK = r"""\begin{minipage}[t]{0.45\textwidth}
\textbf{SỞ GD\&ĐT THÀNH PHỐ HUẾ}\\
\textbf{TRƯỜNG THPT NGUYỄN TRƯỜNG TỘ}\\
\textit{ĐỀ CHÍNH THỨC}\\
\textit{(Đề thi có 03 trang)}
\end{minipage}
\hfill
\begin{minipage}[t]{0.53\textwidth}
\raggedleft
\textbf{\color{hfRed}KIỂM TRA CUỐI HỌC KỲ II}\\
\textbf{NĂM HỌC 2025 -- 2026}\\
\textbf{MÔN: HÓA HỌC 11}\\
{\small\textit{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}\\
\textbf{MÃ ĐỀ: 114}
\end{minipage}

\vspace{4pt}
\noindent
\textit{Họ, tên thí sinh:} \dotfill \textit{Lớp:} \dotfill \textit{Số báo danh:} \dotfill

\vspace{3pt}
\noindent
\textit{\footnotesize (Cho nguyên tử khối: $\ce{C}=12;\ \ce{O}=16;\ \ce{H}=1;\ \ce{Ca}=40;\ \ce{Ag}=108;\ \ce{Cu}=64;\ \ce{Na}=23;\ \ce{S}=32;\ \ce{N}=14$)}

\vspace{3pt}
{\color{hfGreen}\hrule height 0.6pt}
"""

TEACHER_SUMMARY = r"""
\vspace{6pt}
\begin{center}
{\large\textbf{\color{hfRed}BẢNG ĐÁP ÁN RÚT GỌN (BẢN GIÁO VIÊN -- MÃ ĐỀ 114)}}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}1. Phần I: Câu trắc nghiệm nhiều phương án lựa chọn (4,0 điểm -- 0,25 đ/câu)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\setlength{\tabcolsep}{4pt}
\begin{tabular}{|c|c|c|c|c|c|c|c|c|c|c|c|c|c|c|c|c|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} & \textbf{8} & \textbf{9} & \textbf{10} & \textbf{11} & \textbf{12} & \textbf{13} & \textbf{14} & \textbf{15} & \textbf{16} \\
\hline
\textbf{Đ/A} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}C*} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}A} \\
\hline
\end{tabular}
\end{center}
\noindent{\footnotesize\textit{*Lưu ý Câu 6: Xét đầy đủ bản chất hóa học, ethanol (\ce{CH3CH2OH}) có nhóm \ce{CH3-CH(OH)-{}} cũng phản ứng với \ce{I2/NaOH} tạo kết tủa vàng \ce{CHI3} nên đáp án đúng khoa học là \textbf{C (4 chất)}; nếu giới hạn chỉ xét nhóm carbonyl trong SGK Hóa 11 đại trà (bỏ qua ethanol) thì là B (3 chất).}}

\vspace{3pt}
\noindent
\textbf{\color{mainGreen}2. Phần II: Trắc nghiệm Đúng / Sai (2,0 điểm)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\begin{tabular}{|c|p{7.8cm}|c|c|c|c|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Nội dung câu hỏi} & \textbf{Ý a)} & \textbf{Ý b)} & \textbf{Ý c)} & \textbf{Ý d)} \\
\hline
\textbf{Câu 1} & Cấu trúc và tính chất của Carveol & \textbf{\color{gray}S} & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} \\
\hline
\textbf{Câu 2} & Tính chất hóa học của hợp chất carbonyl & \textbf{\color{gray}S} & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} & \textbf{\color{gray}S} \\
\hline
\end{tabular}
\end{center}

\vspace{3pt}
\noindent
\textbf{\color{mainGreen}3. Phần III: Trắc nghiệm Trả lời ngắn (1,0 điểm -- 0,25 đ/câu)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\setlength{\tabcolsep}{10pt}
\begin{tabular}{|c|c|c|c|c|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Câu 1} & \textbf{Câu 2} & \textbf{Câu 3} & \textbf{Câu 4} \\
\hline
\textbf{Đáp án} & \textbf{\color{hfRed}78,3} & \textbf{\color{hfRed}136} & \textbf{\color{hfRed}120} & \textbf{\color{hfRed}150} \\
\hline
\end{tabular}
\end{center}

\vspace{3pt}
\noindent
\textbf{\color{mainGreen}4. Tóm tắt đáp số Phần B: Tự luận (3,0 điểm)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\begin{tabular}{|c|c|p{12.2cm}|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Điểm} & \textbf{Đáp số cốt lõi} \\
\hline
\textbf{Câu 1} & 1,0 đ & 2 đồng phân \ce{C3H7Cl}: \ce{CH3-CH2-CH2-Cl} (\textit{1-chloropropane}) và \ce{CH3-CH(Cl)-CH3} (\textit{2-chloropropane}). \\
\hline
\textbf{Câu 2} & 1,0 đ & a) Mất màu nước bromine: $\ce{CH3CHO + Br2 + H2O -> CH3COOH + 2HBr}$.\newline b) Lớp bạc sáng bám thành ống nghiệm: $\ce{CH3CHO + 2[Ag(NH3)2]OH ->[t^\circ] CH3COONH4 + 2Ag v + 3NH3 + H2O}$. \\
\hline
\textbf{Câu 3} & 1,0 đ & $m_{\text{tinh bột}} = 750\text{ kg} \Rightarrow m_{\ce{C2H5OH}} = 298,148\text{ kg} \Rightarrow V_{\ce{C2H5OH}} = 377,881\text{ L} \Rightarrow V_{\text{xăng E5}} \approx \mathbf{7\,557,62\text{ L}}$ (làm tròn: \textbf{7\,558 L}). \\
\hline
\end{tabular}
\end{center}

\vspace{4pt}
{\color{hfGreen}\hrule height 0.6pt}
"""


def build_tex_content(is_teacher: bool) -> str:
    def T(s):
        return r"\True " + s if is_teacher else s

    def LG(body):
        return ("\n\\loigiai{\n" + body + "\n}\n") if is_teacher else "\n"

    cau3_img = f"{IMG_DIR}/cau3_abcd_gv.png" if is_teacher else f"{IMG_DIR}/cau3_abcd_hs.png"

    parts = [PREAMBLE, HEADER_BLOCK]
    if is_teacher:
        parts.append(TEACHER_SUMMARY)

    body = rf"""
\vspace{{5pt}}
\noindent
{{\color{{mainGreen}}\textbf{{\large A. TRẮC NGHIỆM KHÁCH QUAN (7,0 điểm)}}}}

\vspace{{3pt}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (4,0 điểm).}}}}\\
\textit{{\small Học sinh trả lời từ câu 1 đến câu 16. Mỗi câu hỏi Học sinh chỉ chọn một phương án.}}
\vspace{{2pt}}

\begin{{ex}}
Cho phản ứng hóa học sau:
\[\ce{{CH3-CH(OH)-CH2-CH3 ->[\ce{{H2SO4}}\text{{ đặc, }} 170^\circ\text{{C}}]}}\]
Sản phẩm chính theo quy tắc Zaisev trong phản ứng trên là
\choice
{{but-2-yne}}
{{but-1-ene}}
{{but-1-yne}}
{{{T("but-2-ene")}}}
{LG(r"""Phản ứng tách nước của butan-2-ol (\ce{CH3-CH(OH)-CH2-CH3}) xúc tác \ce{H2SO4} đặc ở $170^\circ\text{C}$ tuân theo quy tắc Zaitsev: nhóm \ce{-OH} ưu tiên tách cùng nguyên tử H ở nguyên tử carbon bậc cao hơn bên cạnh tạo alkene nhiều nhóm thế hơn.\\
PTHH: $\ce{CH3-CH(OH)-CH2-CH3 ->[\ce{H2SO4}\text{ đặc, } 170^\circ\text{C}] CH3-CH=CH-CH3}\text{ (but-2-ene, sp chính)} + \ce{H2O}$.\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Chất nào sau đây là alcohol bậc II?
\choice
{{propan-1-ol}}
{{{T("propan-2-ol")}}}
{{2-methylpropan-2-ol}}
{{2-methylpropan-1-ol}}
{LG(r"""Bậc của alcohol bằng bậc của nguyên tử carbon liên kết trực tiếp với nhóm \ce{-OH}:
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item propan-1-ol (\ce{CH3-CH2-CH2-OH}): alcohol bậc I.
\item propan-2-ol (\ce{CH3-CH(OH)-CH3}): nhóm \ce{-OH} gắn với C bậc II $\Rightarrow$ \textbf{alcohol bậc II}.
\item 2-methylpropan-2-ol (\ce{(CH3)3C-OH}): alcohol bậc III.
\item 2-methylpropan-1-ol (\ce{(CH3)2CH-CH2-OH}): alcohol bậc I.
\end{itemize}
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Hợp chất nào sau đây \textbf{{không}} phải là phenol?
\begin{{center}}
\includegraphics[width=15.5cm]{{{cau3_img}}}
\end{{center}}
{LG(r"""Phenol là những hợp chất hữu cơ trong phân tử có nhóm \ce{-OH} liên kết \textbf{trực tiếp} với nguyên tử carbon của vòng benzene.
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item Các chất A (benzene-1,2-diol), C (benzene-1,2,4-triol) và D (2,5-dimethylphenol) đều có nhóm \ce{-OH} gắn trực tiếp vào vòng benzene $\Rightarrow$ đều là phenol.
\item Chất B (\ce{C6H5-CH2OH}, benzyl alcohol) có nhóm \ce{-OH} gắn vào nguyên tử C no ở mạch nhánh ngoài vòng benzene $\Rightarrow$ là \textbf{alcohol thơm}, không phải là phenol.
\end{itemize}
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Alkene nào sau đây có đồng phân hình học?
\choice
{{\ce{{CH3-C(CH3)=CH-CH3}}}}
{{\ce{{(CH3)2CH-CH=CH2}}}}
{{\ce{{CH2=CH-CH2-CH2-CH3}}}}
{{{T(r"\ce{CH3-CH2-CH=CH-CH3}")}}}
{LG(r"""Điều kiện để alkene $\ce{R1R2C=CR3R4}$ có đồng phân hình học (\textit{cis--trans}) là $\ce{R1} \neq \ce{R2}$ và $\ce{R3} \neq \ce{R4}$.
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item A sai vì nguyên tử C nối đôi bên trái gắn 2 nhóm \ce{-CH3} giống nhau.
\item B và C sai vì nguyên tử C nối đôi đầu mạch gắn 2 nguyên tử H giống nhau (\ce{=CH2}).
\item D đúng: \ce{CH3-CH2-CH=CH-CH3} (pent-2-ene) có $\ce{H} \neq \ce{C2H5}$ và $\ce{H} \neq \ce{CH3}$ nên có đồng phân \textit{cis--trans}.
\end{itemize}
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Phát biểu nào sau đây \textbf{{không}} phù hợp với tính chất vật lí của dẫn xuất halogen?
\choice
{{Nhiệt độ sôi của các dẫn xuất halogen tăng dần theo chiều tăng khối lượng phân tử}}
{{Các dẫn xuất halogen có khối lượng phân tử nhỏ thường là chất khí ở điều kiện thường}}
{{{T("Dẫn xuất halogen không tan trong nước và các dung môi hữu cơ")}}}
{{Trong điều kiện thường, dẫn xuất halogen tồn tại ở 3 thể rắn, lỏng hoặc khí}}
{LG(r"""Dẫn xuất halogen hầu như không tan trong nước nhưng \textbf{tan tốt trong các dung môi hữu cơ} như hydrocarbon, ether, alcohol... Do đó phát biểu C không đúng.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Cho các chất: \ce{{CH3CH2CHO}}, \ce{{CH3COCH3}}, \ce{{CH3CH2OH}}, \ce{{CH3CHO}}, \ce{{HCHO}}, \ce{{CH3COCH2CH3}}. Có bao nhiêu hợp chất tác dụng được với \ce{{I2/NaOH}} tạo hợp chất iodoform?
\choice
{{2}}
{{3}}
{{{T("4")}}}
{{5}}
{LG(r"""Các hợp chất hữu cơ có nhóm \ce{CH3-CO-{}} (acetaldehyde, methyl ketone) hoặc nhóm \ce{CH3-CH(OH)-{}} (ethanol, alcohol bậc II dạng \ce{CH3-CH(OH)-R}) đều tác dụng với \ce{I2/NaOH} tạo kết tủa vàng iodoform (\ce{CHI3 v}):
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item 4 chất thỏa mãn: \textbf{\ce{CH3COCH3}}, \textbf{\ce{CH3CH2OH}}, \textbf{\ce{CH3CHO}}, \textbf{\ce{CH3COCH2CH3}}.
\item PTHH minh họa với ethanol: $\ce{CH3CH2OH + 4I2 + 6NaOH -> CHI3 v + HCOONa + 5NaI + 5H2O}$.
\item 2 chất không phản ứng: \ce{CH3CH2CHO}, \ce{HCHO}.
\end{itemize}
\textit{Lưu ý sư phạm:} Nếu chỉ giới hạn trong phạm vi hợp chất carbonyl (nhóm \ce{CH3-CO-{}}) theo SGK Hóa 11 đại trà thì có 3 chất (phương án B); xét đầy đủ bản chất hóa học thì có 4 chất (phương án C).\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Cho các alcohol: \ce{{C2H5OH}}, \ce{{HOCH2-CH2OH}}, \ce{{HOCH2-CH2-CH2OH}}, \ce{{CH3-CH(OH)-CH2OH}},\\ \ce{{CH2OH-CHOH-CH2OH}}, \ce{{CH3OH}}. Số alcohol phản ứng được với \ce{{Cu(OH)2}} ở nhiệt độ thường là
\choice
{{5}}
{{{T("3")}}}
{{2}}
{{4}}
{LG(r"""Polyalcohol có ít nhất 2 nhóm \ce{-OH} gắn ở 2 nguyên tử carbon liền kề nhau phản ứng được với \ce{Cu(OH)2} ở nhiệt độ thường tạo dung dịch phức màu xanh lam đậm.\\
Có \textbf{3} chất thỏa mãn: \ce{HOCH2-CH2OH} (ethylene glycol), \ce{CH3-CH(OH)-CH2OH} (propane-1,2-diol), \ce{CH2OH-CHOH-CH2OH} (glycerol).\\
Các chất còn lại là alcohol đơn chức (\ce{C2H5OH}, \ce{CH3OH}) hoặc có 2 nhóm \ce{-OH} cách nhau (\ce{HOCH2-CH2-CH2OH}) nên không phản ứng.\\
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Alkyne là những hydrocarbon có đặc điểm
\choice
{{{T(r"không no, mạch hở, có một liên kết ba \ce{C#C}")}}}
{{không no, mạch vòng, có một liên kết ba \ce{{C#C}}}}
{{không no, mạch hở, có một liên kết đôi \ce{{C=C}}}}
{{no, mạch hở, chỉ chứa liên kết đơn}}
{LG(r"""Alkyne là các hydrocarbon không no, mạch hở, phân tử chứa một liên kết ba $\ce{C#C}$, công thức chung $\ce{C_nH_{2n-2}}\ (n \ge 2)$.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Trong những cặp chất sau đây, cặp chất nào thuộc loại hợp chất carbonyl?
\choice
{{\ce{{CH3OH}}, \ce{{C2H5OH}}}}
{{\ce{{C6H5OH}}, \ce{{C6H5CH2OH}}}}
{{{T(r"\ce{CH3CHO}, \ce{CH3COCH3}")}}}
{{\ce{{CH3CHO}}, \ce{{CH3OCH3}}}}
{LG(r"""Hợp chất carbonyl gồm aldehyde (\ce{R-CHO}) và ketone (\ce{R-CO-R'}). Cặp chất \ce{CH3CHO} (acetaldehyde) và \ce{CH3COCH3} (acetone) đều là hợp chất carbonyl.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Hợp chất thuộc loại dẫn xuất halogen của hydrocarbon là
\choice
{{{T(r"\ce{CH2BrCl}")}}}
{{\ce{{C3H3N}}}}
{{\ce{{HIO4}}}}
{{\ce{{C6H6O}}}}
{LG(r"""Dẫn xuất halogen của hydrocarbon được tạo thành khi thay thế nguyên tử H trong phân tử hydrocarbon bằng nguyên tử halogen (F, Cl, Br, I) $\Rightarrow$ \ce{CH2BrCl} (dẫn xuất của \ce{CH4}).\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Hợp chất carbonyl nào sau đây ở trạng thái khí trong điều kiện thường?
\choice
{{Butanal}}
{{Acetone}}
{{{T("Methanal")}}}
{{Propanal}}
{LG(r"""Ở điều kiện thường, methanal (\ce{HCHO}, $t_s = -19^\circ\text{C}$) là chất khí; các chất propanal, acetone, butanal đều ở trạng thái lỏng.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Alcohol no, đơn chức, mạch hở có công thức tổng quát là
\choice
{{\ce{{C_nH_{{2n}}O2}} ($n \ge 2$)}}
{{\ce{{C_nH_{{2n-1}}OH}} ($n \ge 2$)}}
{{\ce{{C_nH_{{2n}}O}} ($n \ge 1$)}}
{{{T(r"\ce{C_nH_{2n+1}OH} ($n \ge 1$)")}}}
{LG(r"""Alcohol no, đơn chức, mạch hở có 1 nhóm \ce{-OH} gắn vào gốc alkyl no \ce{C_nH_{2n+1}-{}} nên công thức tổng quát là \ce{C_nH_{2n+1}OH} ($n \ge 1$).\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Phát biểu nào sau đây là \textbf{{không}} đúng?
\choice
{{{T("Các chất trong phân tử có vòng benzene được gọi là hydrocarbon thơm")}}}
{{Hydrocarbon thơm là những hydrocarbon trong phân tử có vòng benzene}}
{{Những hydrocarbon trong phân tử có vòng benzene được gọi là hydrocarbon thơm}}
{{Dãy đồng đẳng của benzene có công thức tổng quát \ce{{C_nH_{{2n-6}}}} ($n \ge 6$)}}
{LG(r"""Phát biểu A không đúng vì nhiều hợp chất chứa vòng benzene nhưng có thêm nguyên tố khác ngoài C và H (như phenol \ce{C6H5OH}, aniline \ce{C6H5NH2}, chlorobenzene \ce{C6H5Cl}...) không phải là hydrocarbon nên không gọi là hydrocarbon thơm.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Cho các chất có công thức sau:
\begin{{center}}
\includegraphics[width=13.5cm]{{{IMG_DIR}/cau14_1234.png}}
\end{{center}}
Trong các chất trên, những chất là sản phẩm chính khi cho toluene tác dụng với chlorine trong điều kiện đun nóng và có mặt \ce{{FeCl3}} là
\choice
{{(1) và (4)}}
{{(1) và (2)}}
{{(3)}}
{{{T("(2) và (4)")}}}
{LG(r"""Khi cho toluene (\ce{C6H5-CH3}) tác dụng với \ce{Cl2} đun nóng có xúc tác \ce{FeCl3}, phản ứng thế xảy ra trên \textbf{vòng benzene}. Nhóm \ce{-CH3} định hướng thế ưu tiên vào vị trí \textit{ortho} và \textit{para}, tạo hỗn hợp sản phẩm chính là \textit{p}-chlorotoluene (2) và \textit{o}-chlorotoluene (4).\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Phát biểu nào sau đây \textbf{{không}} đúng khi nói về phenol?
\choice
{{Phenol có tính acid mạnh hơn ethanol}}
{{Phenol gây bỏng khi tiếp xúc với da, gây ngộ độc qua đường miệng}}
{{{T("Phenol không tan trong nước nhưng tan trong ethanol")}}}
{{Phenol là chất rắn không màu hoặc màu hồng nhạt}}
{LG(r"""Phát biểu C không đúng vì phenol \textbf{ít tan trong nước lạnh} và \textbf{tan vô hạn trong nước nóng} (trên $66^\circ\text{C}$), không phải ``không tan trong nước''.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Trong số các phát biểu sau về phenol (\ce{{C6H5OH}}):
\begin{{enumerate}}[label=(\alph*),leftmargin=22pt,itemsep=1pt]
\item Phenol tan ít trong nước nhưng tan nhiều trong dung dịch \ce{{HCl}}.
\item Phenol có tính acid, làm quỳ tím hoá đỏ.
\item Phenol dùng để sản xuất keo dán, chất diệt nấm mốc.
\item Phenol tham gia phản ứng thế bromine và thế nitro dễ hơn benzene.
\end{{enumerate}}
Số phát biểu đúng là
\choice
{{{T("2")}}}
{{3}}
{{4}}
{{1}}
{LG(r"""Phân tích từng phát biểu:
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item (a) \textbf{Sai}: Phenol có tính acid yếu, không phản ứng với \ce{HCl}; phenol tan nhiều trong dung dịch kiềm (\ce{NaOH}) tạo \ce{C6H5ONa}.
\item (b) \textbf{Sai}: Tính acid của phenol rất yếu (yếu hơn \ce{H2CO3}) nên không làm đổi màu quỳ tím.
\item (c) \textbf{Đúng}: Phenol dùng sản xuất keo dán (nhựa phenol-formaldehyde), chất diệt nấm mốc, phẩm nhuộm, dược phẩm...
\item (d) \textbf{Đúng}: Nhóm \ce{-OH} đẩy electron làm giàu mật độ electron ở các vị trí \textit{o, p} trên vòng benzene nên phenol dễ tham gia phản ứng thế hơn benzene.
\end{itemize}
$\Rightarrow$ Có 2 phát biểu đúng là (c) và (d).\\
\textbf{Chọn A.}""")}
\end{{ex}}

\vspace{{6pt}}
\setcounter{{ex}}{{0}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).}}}}\\
\textit{{\small Học sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, học sinh chọn đúng hoặc sai.}}
\vspace{{2pt}}

\begin{{ex}}
Carveol được chiết xuất từ lá ngải cứu tự nhiên có cấu trúc như sau:
\begin{{center}}
\includegraphics[width=4.6cm]{{{IMG_DIR}/p2_cau1_carveol.png}}
\end{{center}}
\choiceTF
{{Carveol là một alcohol thơm}}
{{1 mol carveol phản ứng vừa đủ với 2 mol sodium}}
{{{T(r"Công thức phân tử của carveol là \ce{C10H16O}")}}}
{{{T("Carveol làm mất màu nước bromine")}}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{SAI}: Vòng 6 cạnh trong carveol là vòng cyclohexene (chỉ có 1 liên kết đôi \ce{C=C}), không phải vòng benzene nên carveol không phải là alcohol thơm.
\item b) \textbf{SAI}: Carveol chỉ có 1 nhóm \ce{-OH} (alcohol đơn chức) nên 1 mol carveol chỉ phản ứng vừa đủ với \textbf{1 mol Na}.
\item c) \textbf{ĐÚNG}: Phân tử có 10 nguyên tử C, 1 nguyên tử O, độ bất bão hòa $k = 1\text{ (vòng)} + 2\text{ (liên kết đôi \ce{C=C})} = 3 \Rightarrow$ số H $= 2\cdot 10 + 2 - 2\cdot 3 = 16 \Rightarrow$ CTPT là \ce{C10H16O}.
\item d) \textbf{ĐÚNG}: Phân tử có 2 liên kết đôi \ce{C=C} nên tham gia phản ứng cộng với \ce{Br2}, làm mất màu nước bromine.
\end{itemize}""")}
\end{{ex}}

\begin{{ex}}
Cho các phát biểu về hợp chất carbonyl:
\choiceTF
{{Ketone có phản ứng tạo iodoform còn aldehyde thì không}}
{{Aldehyde và ketone đều bị oxi hóa bởi \ce{{LiAlH4}}}}
{{{T(r"Aldehyde và ketone đều có phản ứng cộng với \ce{HCN}")}}}
{{Aldehyde và ketone đều làm mất màu nước bromine}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{SAI}: Không phải mọi ketone đều tạo iodoform (chỉ methyl ketone có nhóm \ce{CH3-CO-{}}), đồng thời aldehyde \ce{CH3CHO} cũng có nhóm \ce{CH3-CO-{}} nên có phản ứng tạo iodoform.
\item b) \textbf{SAI}: \ce{LiAlH4} là chất \textbf{khử} mạnh; aldehyde và ketone bị \textbf{khử} bởi \ce{LiAlH4} tạo alcohol tương ứng.
\item c) \textbf{ĐÚNG}: Cả aldehyde và ketone đều chứa nhóm \ce{>C=O} phân cực nên đều tham gia phản ứng cộng \ce{HCN} tạo cyanohydrin.
\item d) \textbf{SAI}: Chỉ aldehyde (nhóm \ce{-CHO}) bị oxi hóa làm mất màu nước bromine; ketone no đơn chức không phản ứng với nước bromine.
\end{itemize}""")}
\end{{ex}}

\vspace{{6pt}}
\setcounter{{ex}}{{0}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN III. Câu hỏi trắc nghiệm yêu cầu trả lời ngắn (1,0 điểm).}}}}\\
\textit{{\small Học sinh trả lời từ câu 1 đến câu 4.}}
\vspace{{2pt}}

\begin{{ex}}
Cho các chất: \ce{{CH3CHO}}, \ce{{C2H6}}, \ce{{C2H5OH}} và các giá trị nhiệt độ sôi (không theo thứ tự) là $-88^\circ\text{{C}}$; $78,3^\circ\text{{C}}$; $20,2^\circ\text{{C}}$. Nhiệt độ sôi của ethanol (\ce{{C2H5OH}}) có giá trị là bao nhiêu?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Ethanol (\ce{C2H5OH}, $M = 46$) tạo được liên kết hydrogen liên phân tử nên có nhiệt độ sôi cao nhất: $\mathbf{78,3^\circ\text{C}}$ (\ce{CH3CHO}: $20,2^\circ\text{C}$; \ce{C2H6}: $-88^\circ\text{C}$).\\
\textbf{Đáp án: 78,3}""")}
\end{{ex}}

\begin{{ex}}
Nghiên cứu phản ứng của acetaldehyde với \ce{{Cu(OH)2/OH^-}} trong phòng thí nghiệm tiến hành theo các bước sau:\\
\textit{{Bước 1:}} Cho vào ống nghiệm khoảng 2 đến 3 giọt dung dịch \ce{{CuSO4}} 5\%.\\
\textit{{Bước 2:}} Thêm tiếp 5 mL dung dịch \ce{{NaOH}} loãng 10\% vào và lắc đều cho đến khi lượng kết tủa không tăng thêm.\\
\textit{{Bước 3:}} Cho khoảng 3 mL dung dịch acetaldehyde 10\% lắc đều, sau đó đun nóng hỗn hợp.
\begin{{enumerate}}[label=(\arabic*),leftmargin=22pt,itemsep=1pt]
\item Sau bước 2, trong ống nghiệm thu được kết tủa màu xanh.
\item Sau bước 3, trong ống nghiệm có kết tủa màu vàng.
\item Phản ứng xảy ra trong ống nghiệm ở bước 3, chứng tỏ acetaldehyde có nhóm chức \ce{{-CHO}}.
\item Phản ứng xảy ra trong ống nghiệm ở bước 3, chứng tỏ acetaldehyde có tính oxi hóa.
\item Nếu thay acetaldehyde bằng glycerol thì hiện tượng xảy ra tương tự.
\item Nếu thay acetaldehyde bằng acetone thì không có hiện tượng xảy ra.
\end{{enumerate}}
Hãy liệt kê theo thứ tự tăng dần các phát biểu đúng? \textit{{(ví dụ 123, 234,...)}}
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item (1) \textbf{Đúng}: $\ce{CuSO4 + 2NaOH -> Cu(OH)2 v\text{ (xanh lam)} + Na2SO4}$.
\item (2) \textbf{Sai}: Ở bước 3 thu được kết tủa \textbf{đỏ gạch} \ce{Cu2O}: $\ce{CH3CHO + 2Cu(OH)2 + NaOH ->[t^\circ] CH3COONa + Cu2O v + 3H2O}$.
\item (3) \textbf{Đúng}: Phản ứng với \ce{Cu(OH)2/OH^-} đun nóng tạo \ce{Cu2O v} đỏ gạch là đặc trưng của nhóm chức \ce{-CHO}.
\item (4) \textbf{Sai}: Acetaldehyde đóng vai trò \textbf{chất khử} (thể hiện tính khử), không phải tính oxi hóa.
\item (5) \textbf{Sai}: Glycerol hòa tan \ce{Cu(OH)2} ở nhiệt độ thường tạo dung dịch phức màu xanh lam thẫm, không tạo kết tủa đỏ gạch \ce{Cu2O}.
\item (6) \textbf{Đúng}: Acetone là ketone, không phản ứng với \ce{Cu(OH)2/OH^-} nên không có hiện tượng xảy ra.
\end{itemize}
$\Rightarrow$ Các phát biểu đúng theo thứ tự tăng dần là (1), (3), (6).\\
\textbf{Đáp án: 136}""")}
\end{{ex}}

\begin{{ex}}
Một trong những ứng dụng quan trọng của acetylene là để hàn, cắt kim loại. Muốn điều chế $37,185$ lít khí acetylene (đkc) để hàn cắt kim loại, cần $m$ gam đất đèn (chứa 80\% \ce{{CaC2}}). Giả sử các phản ứng xảy ra hoàn toàn. Tính giá trị của $m$? \textit{{(Làm tròn kết quả cuối cùng đến hàng đơn vị)}}
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Số mol khí acetylene (đkc, $V_m = 24,79\text{ L/mol}$): $n_{\ce{C2H2}} = \dfrac{37,185}{24,79} = 1,5\text{ mol}$.\\
PTHH: $\ce{CaC2 + 2H2O -> Ca(OH)2 + C2H2 ^}$.\\
Theo PTHH: $n_{\ce{CaC2}} = n_{\ce{C2H2}} = 1,5\text{ mol} \Rightarrow m_{\ce{CaC2}} = 1,5 \times 64 = 96\text{ g}$.\\
Vì đất đèn chứa 80\% \ce{CaC2} nên khối lượng đất đèn cần dùng: $m = \dfrac{96 \times 100}{80} = \mathbf{120\text{ g}}$.\\
\textbf{Đáp án: 120}""")}
\end{{ex}}

\begin{{ex}}
Cho hỗn hợp X gồm $0,01\text{{ mol}}$ ethanol và $0,03\text{{ mol}}$ phenol phản ứng vừa đủ với $V\text{{ mL}}$ dung dịch \ce{{NaOH}} $0,2\text{{M}}$. Tìm giá trị của $V$? \textit{{(Làm tròn kết quả cuối cùng đến hàng đơn vị)}}
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Trong hỗn hợp X, chỉ có phenol phản ứng với dung dịch \ce{NaOH} (ethanol không phản ứng):\\
$\ce{C6H5OH + NaOH -> C6H5ONa + H2O}$.\\
$n_{\ce{NaOH}} = n_{\ce{C6H5OH}} = 0,03\text{ mol} \Rightarrow V = \dfrac{0,03}{0,2} = 0,15\text{ L} = \mathbf{150\text{ mL}}$.\\
\textbf{Đáp án: 150}""")}
\end{{ex}}

\vspace{{6pt}}
\noindent
{{\color{{mainGreen}}\textbf{{\large B. TỰ LUẬN (3,0 điểm)}}}}
\vspace{{3pt}}
"""

    if is_teacher:
        essay = r"""
\textbf{Câu 1 (1,0 điểm).} \ce{C3H7Cl} là các dẫn xuất halogen được ứng dụng rộng rãi làm chất trung gian trong tổng hợp hữu cơ, đặc biệt để sản xuất dược phẩm, hóa chất nông nghiệp và là dung môi trong phòng thí nghiệm. Viết công thức cấu tạo của các chất có công thức phân tử \ce{C3H7Cl} và gọi tên chúng theo danh pháp thay thế.

\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{\color{solBlue}Lời giải chi tiết:}\\
Công thức phân tử \ce{C3H7Cl} có 2 đồng phân cấu tạo:
\begin{enumerate}[leftmargin=18pt,itemsep=2pt]
\item \ce{CH3-CH2-CH2-Cl}: \textbf{1-chloropropane}
\item \ce{CH3-CH(Cl)-CH3}: \textbf{2-chloropropane}
\end{enumerate}
\end{tcolorbox}

\textbf{Câu 2 (1,0 điểm).} Nêu hiện tượng và viết phương trình hóa học của phản ứng xảy ra trong mỗi thí nghiệm sau:\\
a) Nhỏ dung dịch acetaldehyde (\ce{CH3CHO}) vào ống nghiệm chứa nước bromine.\\
b) Cho dung dịch acetaldehyde (\ce{CH3CHO}) vào ống nghiệm chứa dung dịch \ce{[Ag(NH3)2]OH}, đun nóng.

\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{\color{solBlue}Lời giải chi tiết:}\\
\textbf{a) Acetaldehyde tác dụng với nước bromine:}
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item \textit{Hiện tượng:} Nước bromine (màu vàng nâu/da cam) bị \textbf{mất màu} (nhạt dần đến không màu).
\item \textit{PTHH:} $\ce{CH3CHO + Br2 + H2O -> CH3COOH + 2HBr}$.
\end{itemize}
\textbf{b) Acetaldehyde tác dụng với thuốc thử Tollens (\ce{[Ag(NH3)2]OH}), đun nóng:}
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item \textit{Hiện tượng:} Xuất hiện lớp kim loại \textbf{bạc (\ce{Ag}) sáng bóng} bám lên thành ống nghiệm (phản ứng tráng bạc).
\item \textit{PTHH:} $\ce{CH3CHO + 2[Ag(NH3)2]OH ->[t^\circ] CH3COONH4 + 2Ag v + 3NH3 + H2O}$.
\end{itemize}
\end{tcolorbox}

\textbf{Câu 3 (1,0 điểm).} Từ $1$ tấn tinh bột ngô có thể sản xuất được bao nhiêu lít xăng E5 (chứa 5\% ethanol về thể tích), biết tinh bột ngô chứa 75\% tinh bột, hiệu suất chung của cả quá trình điều chế ethanol là 70\%, khối lượng riêng của ethanol là $0,789\text{ g/mL}$.

\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{\color{solBlue}Lời giải chi tiết:}
\begin{itemize}[leftmargin=15pt,itemsep=2pt]
\item Đổi đơn vị: $1\text{ tấn} = 1\,000\text{ kg}$; $D_{\ce{C2H5OH}} = 0,789\text{ g/mL} = 0,789\text{ kg/L}$.
\item Khối lượng tinh bột nguyên chất trong $1$ tấn tinh bột ngô:
\[m_{\text{tinh bột}} = 1\,000 \times 75\% = 750\text{ kg}.\]
\item Sơ đồ phản ứng điều chế ethanol từ tinh bột:
\[\ce{(C6H10O5)_n + nH2O ->[\text{enzyme}] nC6H12O6 ->[\text{enzyme}] 2nC2H5OH + 2nCO2 ^}\]
Cứ $162\text{ kg}$ tinh bột điều chế được tối đa $2 \times 46 = 92\text{ kg}$ ethanol.
\item Với hiệu suất chung $H = 70\%$, khối lượng ethanol thực tế thu được là:
\[m_{\ce{C2H5OH}} = \frac{750 \times 92}{162} \times 70\% \approx 298,148\text{ kg}.\]
\item Thể tích ethanol nguyên chất thu được:
\[V_{\ce{C2H5OH}} = \frac{m}{D} = \frac{298,148}{0,789} \approx 377,881\text{ lít}.\]
\item Vì xăng E5 chứa 5\% ethanol về thể tích, thể tích xăng E5 sản xuất được là:
\[V_{\text{xăng E5}} = \frac{377,881}{5\%} = 377,881 \times 20 \approx \mathbf{7\,557,62\text{ lít}}\text{ (làm tròn hàng đơn vị: }\mathbf{7\,558\text{ lít}}\text{)}.\]
\end{itemize}
\end{tcolorbox}
"""
    else:
        essay = r"""
\textbf{Câu 1 (1,0 điểm).} \ce{C3H7Cl} là các dẫn xuất halogen được ứng dụng rộng rãi làm chất trung gian trong tổng hợp hữu cơ, đặc biệt để sản xuất dược phẩm, hóa chất nông nghiệp và là dung môi trong phòng thí nghiệm. Viết công thức cấu tạo của các chất có công thức phân tử \ce{C3H7Cl} và gọi tên chúng theo danh pháp thay thế.

\vspace{2pt}
\textbf{Câu 2 (1,0 điểm).} Nêu hiện tượng và viết phương trình hóa học của phản ứng xảy ra trong mỗi thí nghiệm sau:\\
a) Nhỏ dung dịch acetaldehyde (\ce{CH3CHO}) vào ống nghiệm chứa nước bromine.\\
b) Cho dung dịch acetaldehyde (\ce{CH3CHO}) vào ống nghiệm chứa dung dịch \ce{[Ag(NH3)2]OH}, đun nóng.

\vspace{2pt}
\textbf{Câu 3 (1,0 điểm).} Từ $1$ tấn tinh bột ngô có thể sản xuất được bao nhiêu lít xăng E5 (chứa 5\% ethanol về thể tích), biết tinh bột ngô chứa 75\% tinh bột, hiệu suất chung của cả quá trình điều chế ethanol là 70\%, khối lượng riêng của ethanol là $0,789\text{ g/mL}$.
"""

    ending = r"""
\vspace{8pt}
\begin{center}
\textbf{---------- HẾT ----------}
\end{center}
\end{document}
"""
    parts.extend([body, essay, ending])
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
    print(f"[OK] Compiled PDF for {tex_filename}")


def cleanup_aux():
    patterns = [
        f"{BASE}*.aux",
        f"{BASE}*.log",
        f"{BASE}*.thm",
        f"{BASE}*.out",
        "ans-*.tex",
    ]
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
