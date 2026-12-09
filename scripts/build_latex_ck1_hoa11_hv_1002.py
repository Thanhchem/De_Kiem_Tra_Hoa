# -*- coding: utf-8 -*-
"""
Sinh 2 file LaTeX (.tex) chuẩn Form Đề Kiểm Tra (ex_test + mhchem + fancyhdr)
và biên dịch bằng pdflatex ra 2 file PDF (HocSinh & GiaoVien), dọn sạch file rác.
Đề kiểm tra Cuối Học Kỳ I - Môn Hóa học 11 - THPT Hương Vinh (TP Huế) - Mã đề 1002
"""

import glob
import os
import subprocess

SAN_PHAM = r"c:\Antigravity_Thanh\San_Pham"
IMG_DIR = "C:/Antigravity_Thanh/San_Pham/images_hoa11_hv_1002"
BASE = "De_Kiem_Tra_CK1_Hoa_11_HuongVinh_Ma1002"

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
\textbf{TRƯỜNG THPT HƯƠNG VINH}\\
\textit{ĐỀ CHÍNH THỨC}\\
\textit{(Đề thi có 03 trang)}
\end{minipage}
\hfill
\begin{minipage}[t]{0.53\textwidth}
\raggedleft
\textbf{\color{hfRed}KIỂM TRA CUỐI HỌC KỲ I}\\
\textbf{NĂM HỌC 2025 -- 2026}\\
\textbf{MÔN: HÓA HỌC 11}\\
{\small\textit{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}\\
\textbf{MÃ ĐỀ: 1002}
\end{minipage}

\vspace{4pt}
\noindent
\textit{Họ, tên thí sinh:} \dotfill \textit{Lớp:} \dotfill \textit{Số báo danh:} \dotfill

\vspace{3pt}
\noindent
\textit{\footnotesize (Cho biết nguyên tử khối của các nguyên tố: $\ce{H}=1;\ \ce{C}=12;\ \ce{N}=14;\ \ce{O}=16;\ \ce{S}=32$)}

\vspace{3pt}
{\color{hfGreen}\hrule height 0.6pt}
"""

TEACHER_SUMMARY = r"""
\vspace{6pt}
\begin{center}
{\large\textbf{\color{hfRed}BẢNG ĐÁP ÁN RÚT GỌN (BẢN GIÁO VIÊN -- MÃ ĐỀ 1002)}}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}1. Phần I: Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm -- 0,25 đ/câu)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\setlength{\tabcolsep}{6pt}
\begin{tabular}{|c|c|c|c|c|c|c|c|c|c|c|c|c|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} & \textbf{8} & \textbf{9} & \textbf{10} & \textbf{11} & \textbf{12} \\
\hline
\textbf{Đ/A} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}A} \\
\hline
\end{tabular}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}2. Phần II: Trắc nghiệm Đúng / Sai (2,0 điểm)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\begin{tabular}{|c|p{7.8cm}|c|c|c|c|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Nội dung câu hỏi} & \textbf{Ý a)} & \textbf{Ý b)} & \textbf{Ý c)} & \textbf{Ý d)} \\
\hline
\textbf{Câu 1} & Tính chất hóa học của \ce{H2SO4} đặc & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} \\
\hline
\textbf{Câu 2} & Phương pháp tách và tinh chế các chất & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} \\
\hline
\end{tabular}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}3. Phần III: Trắc nghiệm Trả lời ngắn (2,0 điểm -- 0,5 đ/câu)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\setlength{\tabcolsep}{10pt}
\begin{tabular}{|c|c|c|c|c|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Câu 1} & \textbf{Câu 2} & \textbf{Câu 3} & \textbf{Câu 4} \\
\hline
\textbf{Đáp án} & \textbf{\color{hfRed}125} & \textbf{\color{hfRed}1} & \textbf{\color{hfRed}1345} & \textbf{\color{hfRed}3} \\
\hline
\end{tabular}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}4. Tóm tắt đáp số Phần IV: Tự luận (3,0 điểm)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\begin{tabular}{|c|c|p{12.2cm}|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Điểm} & \textbf{Đáp số cốt lõi} \\
\hline
\textbf{Câu 1} & 1,0 đ & a) \ce{CH2=CH-CH2-OH};\quad b) \ce{(CH3)2CH-CHO};\newline c) \ce{CH3-CH2-CH2-COOH};\quad d) \ce{CH3-COO-CH2-CH3}. \\
\hline
\textbf{Câu 2} & 1,0 đ & a) $n_{\ce{S}} = 625\text{ mol} \Rightarrow V_{\ce{SO2}} = \mathbf{15\,493,75\text{ lít}}$ ($15,49375\text{ m}^3$).\newline b) $n_{\ce{H2SO4}} = 125\text{ mol} \Rightarrow V_{\text{nước mưa}} = \mathbf{10\,000\,000\text{ lít}} = \mathbf{10\,000\text{ m}^3}$. \\
\hline
\textbf{Câu 3} & 1,0 đ & Từ phổ MS $\Rightarrow M_X = 164 \Rightarrow x = 10;\ y = 12;\ z = 2 \Rightarrow$ CTPT: \textbf{\ce{C10H12O2}}. \\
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

    parts = [PREAMBLE, HEADER_BLOCK]
    if is_teacher:
        parts.append(TEACHER_SUMMARY)

    body = rf"""
\vspace{{5pt}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).}}}}\\
\textit{{\small Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án.}}
\vspace{{2pt}}

\begin{{ex}}
Chất lỏng cần tách được chuyển sang pha hơi, rồi làm lạnh cho hơi ngưng tụ, thu lấy chất lỏng ở khoảng nhiệt độ thích hợp. Đây là cách tiến hành của phương pháp nào sau đây?
\choice
{{Sắc kí cột}}
{{{T("Phương pháp chưng cất")}}}
{{Phương pháp chiết}}
{{Phương pháp kết tinh}}
{LG(r"""Chưng cất là phương pháp tách chất lỏng dựa trên sự khác nhau về nhiệt độ sôi: đun cho chất lỏng hóa hơi rồi làm lạnh ngưng tụ hơi thu lấy chất lỏng ở khoảng nhiệt độ thích hợp.\\
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Chất nào sau đây khi nhiệt phân tạo ra khí \ce{{N2}}?
\choice
{{\ce{{NH4Cl}}}}
{{\ce{{NH4HCO3}}}}
{{{T(r"\ce{NH4NO2}")}}}
{{\ce{{NaHCO3}}}}
{LG(r"""Nhiệt phân ammonium nitrite tạo ra khí \ce{N2}: $\ce{NH4NO2 ->[t^\circ] N2 ^ + 2H2O}$.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Phát biểu nào sau đây \textbf{{sai}}?
\choice
{{Sulfur tác dụng với thủy ngân (mercury) ngay ở nhiệt độ thường}}
{{Ở điều kiện thường, sulfur ở thể rắn}}
{{Sulfur vừa có tính oxi hóa, vừa có tính khử}}
{{{T("Sulfur dễ tan trong nước")}}}
{LG(r"""Sulfur hầu như \textbf{không tan trong nước}, tan ít trong alcohol và tan tốt trong \ce{CS2}, benzene. Do đó phát biểu D sai.\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Phú dưỡng là hiện tượng xảy ra do sự gia tăng hàm lượng của nguyên tố nào trong nước?
\choice
{{{T("N, P")}}}
{{Ca, Mg}}
{{Fe, Mn}}
{{Cl, F}}
{LG(r"""Hiện tượng phú dưỡng xảy ra do sự dư thừa các hợp chất chứa \textbf{nitrogen (N)} và \textbf{phosphorus (P)} (như \ce{NH4^+}, \ce{NO3^-}, \ce{PO4^{3-}}) trong nước ao, hồ.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Ở nhiệt độ thường, nitrogen khá trơ về mặt hoạt động hóa học là do
\choice
{{nitrogen có bán kính nguyên tử nhỏ}}
{{nitrogen có độ âm điện lớn nhất}}
{{{T("phân tử nitrogen có liên kết ba bền vững")}}}
{{phân tử nitrogen không phân cực}}
{LG(r"""Phân tử \ce{N2} ($\ce{N#N}$) có liên kết ba rất bền vững ($E_b = 945\text{ kJ/mol}$), khó bị phá vỡ ở nhiệt độ thường nên nitrogen khá trơ về mặt hóa học.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Phát biểu nào sau đây đúng khi nói về sự điện li?
\choice
{{{T("Sự điện li là quá trình phân li một chất trong nước thành ion")}}}
{{Sự điện li thực chất là quá trình oxi hóa -- khử}}
{{Sự điện li là quá trình phân li một chất dưới tác dụng của dòng điện}}
{{Sự điện li là quá trình hòa tan một chất vào nước tạo thành dung dịch}}
{LG(r"""Sự điện li là quá trình phân li các chất khi tan trong nước (hoặc nóng chảy) thành các ion.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Cặp chất nào dưới đây là đồng đẳng của nhau?
\choice
{{\ce{{CH3COOH}} và \ce{{CH3COOCH3}}}}
{{{T(r"\ce{CH3OH} và \ce{CH3CH2CH2CH2OH}")}}}
{{\ce{{CH3CH2OH}} và \ce{{HOCH2CH2OH}}}}
{{\ce{{CH3CH2CHO}} và \ce{{CH3COCH2CH3}}}}
{LG(r"""\ce{CH3OH} và \ce{CH3CH2CH2CH2OH} đều là alcohol no, đơn chức, mạch hở, có tính chất hóa học tương tự nhau và thành phần phân tử hơn kém nhau 3 nhóm \ce{-CH2-{}} nên là đồng đẳng của nhau.\\
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Chọn phát biểu \textbf{{đúng}} về 4 chất đều có phân tử khối là 60 sau đây:
\begin{{center}}
\includegraphics[width=14.8cm]{{{IMG_DIR}/p1_cau8_1234.png}}
\end{{center}}
\choice
{{Chất (1), (2) và (4) là đồng phân của nhau}}
{{Chất (1) và (2) là đồng phân của nhau}}
{{{T("Chất (1) và (4) là đồng phân của nhau")}}}
{{Cả 4 chất là đồng phân của nhau}}
{LG(r"""Công thức phân tử của từng chất: (1) \textbf{\ce{C3H8O}}; (2) \ce{C2H4O2}; (3) \ce{C2H8N2}; (4) \textbf{\ce{C3H8O}}.\\
Chỉ chất (1) và (4) có cùng CTPT (\ce{C3H8O}) nhưng khác nhau về công thức cấu tạo nên chúng là đồng phân của nhau.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Kim loại iron \textbf{{không}} phản ứng được với dung dịch nào sau đây?
\choice
{{\ce{{H2SO4}} loãng}}
{{\ce{{HNO3}} loãng}}
{{{T(r"\ce{HNO3} đặc, nguội")}}}
{{\ce{{H2SO4}} đặc, nóng}}
{LG(r"""Kim loại Al, Fe, Cr bị thụ động hóa trong dung dịch \ce{HNO3} đặc, nguội và \ce{H2SO4} đặc, nguội nên không phản ứng.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Từ phổ MS của benzene, người ta xác định được ion phân tử $[\ce{{M^+}}]$ có giá trị $m/z$ bằng 78. Vậy, phân tử khối của benzene là
\choice
{{76}}
{{77}}
{{79}}
{{{T("78")}}}
{LG(r"""Giá trị $m/z$ của peak ion phân tử $[\ce{M^+}]$ bằng đúng phân tử khối của chất $\Rightarrow M_{\text{benzene}} = 78$.\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Cho các hợp chất sau: \ce{{CH3OH}}, \ce{{C2H5O2N}}, \ce{{CH4}}, \ce{{CCl4}}, \ce{{C2H4}}, \ce{{C6H5Br}}, \ce{{C2H2}}. Số hợp chất thuộc loại hydrocarbon là
\choice
{{{T("3")}}}
{{2}}
{{1}}
{{4}}
{LG(r"""Hydrocarbon là hợp chất hữu cơ chỉ chứa 2 nguyên tố C và H $\Rightarrow$ có \textbf{3} chất: \ce{CH4}, \ce{C2H4}, \ce{C2H2}.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Xét cân bằng: $\ce{{N2(g) + 3H2(g) <=> 2NH3(g)}}$. Biểu thức tính hằng số cân bằng của phản ứng là
\choice
{{{T(r"$K_C = \dfrac{[\ce{NH3}]^2}{[\ce{N2}][\ce{H2}]^3}$")}}}
{{$K_C = \dfrac{{[\ce{{NH3}}]}}{{[\ce{{N2}}][\ce{{H2}}]}}$}}
{{$K_C = \dfrac{{[\ce{{N2}}][\ce{{H2}}]}}{{[\ce{{NH3}}]}}$}}
{{$K_C = \dfrac{{[\ce{{N2}}][\ce{{H2}}]^3}}{{[\ce{{NH3}}]^2}}$}}
{LG(r"""Biểu thức hằng số cân bằng nồng độ: $K_C = \dfrac{[\ce{NH3}]^2}{[\ce{N2}][\ce{H2}]^3}$.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\vspace{{6pt}}
\setcounter{{ex}}{{0}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).}}}}\\
\textit{{\small Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.}}
\vspace{{2pt}}

\begin{{ex}}
Xét tính chất hóa học của \ce{{H2SO4}} đặc.
\choiceTF
{{Tất cả các kim loại đều có thể tan được trong dung dịch \ce{{H2SO4}} đặc nóng}}
{{{T(r"\ce{H2SO4} đặc ngoài có tính chất của acid mạnh còn có tính oxi hóa mạnh")}}}
{{{T(r"Al, Fe, Cr không tan trong dung dịch \ce{H2SO4} đặc, nguội do bị thụ động hóa")}}}
{{{T(r"Khi cho \ce{H2SO4} đặc vào cốc saccharose thì thấy chất rắn chuyển dần sang màu đen và trào lên khỏi miệng cốc")}}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{SAI}: \ce{H2SO4} đặc nóng oxi hóa được hầu hết các kim loại \textbf{trừ Au và Pt}.
\item b) \textbf{ĐÚNG}: \ce{H2SO4} đặc vừa có tính acid mạnh, vừa có tính oxi hóa mạnh (do $\overset{+6}{\ce{S}}$) và tính háo nước.
\item c) \textbf{ĐÚNG}: Al, Fe, Cr bị thụ động hóa trong \ce{H2SO4} đặc, nguội.
\item d) \textbf{ĐÚNG}: \ce{H2SO4} đặc than hóa saccharose thành C (màu đen), sau đó oxi hóa một phần C sinh khí \ce{CO2}, \ce{SO2} đẩy khối than xốp trào lên khỏi miệng cốc.
\end{itemize}""")}
\end{{ex}}

\begin{{ex}}
Xét các phát biểu về phương pháp tách và tinh chế các chất:
\choiceTF
{{{T("Sử dụng phương pháp kết tinh để làm đường cát, đường phèn từ nước mía")}}}
{{{T("Mật ong để lâu thường có những hạt rắn xuất hiện ở đáy chai do có sự kết tinh đường")}}}
{{Nấu rượu uống thuộc phương pháp kết tinh}}
{{{T("Để thu được tinh dầu sả người ta dùng phương pháp chưng cất lôi cuốn hơi nước")}}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{ĐÚNG}: Cô đặc nước mía rồi làm nguội để đường tách ra dạng tinh thể là phương pháp kết tinh.
\item b) \textbf{ĐÚNG}: Mật ong chứa dung dịch đường quá bão hòa, để lâu glucose kết tinh lắng xuống đáy chai.
\item c) \textbf{SAI}: Nấu rượu uống tách ethanol khỏi dịch lên men dựa trên sự khác nhau về nhiệt độ sôi nên thuộc \textbf{phương pháp chưng cất}.
\item d) \textbf{ĐÚNG}: Tinh dầu sả ít tan trong nước và bay hơi cùng hơi nước nên tách bằng chưng cất lôi cuốn hơi nước.
\end{itemize}""")}
\end{{ex}}

\vspace{{6pt}}
\setcounter{{ex}}{{0}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (2,0 điểm).}}}}\\
\textit{{\small Thí sinh trả lời từ câu 1 đến câu 4.}}
\vspace{{2pt}}

\begin{{ex}}
Cho \ce{{SO2}} tác dụng với các chất: (1) \ce{{H2O}}, (2) \ce{{CaO}}, (3) \ce{{H2S}}, (4) \ce{{Mg}}, (5) \ce{{NaOH}}, (6) \ce{{O2}}, (7) \ce{{NO2}}. Hãy sắp xếp các phản ứng chứng tỏ \ce{{SO2}} là một acidic oxide thành bộ số theo số thứ tự tăng dần \textit{{(ví dụ 12, 134, ...)}}
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Các phản ứng chứng tỏ \ce{SO2} là acidic oxide (tác dụng với nước, basic oxide, dung dịch kiềm tạo acid/muối, không thay đổi số oxi hóa của S):\\
(1) $\ce{SO2 + H2O <=> H2SO3}$;\quad (2) $\ce{SO2 + CaO -> CaSO3}$;\quad (5) $\ce{SO2 + 2NaOH -> Na2SO3 + H2O}$.\\
(Các phản ứng (3), (4) thể hiện tính oxi hóa; (6), (7) thể hiện tính khử của \ce{SO2}).\\
\textbf{Đáp án: 125}""")}
\end{{ex}}

\begin{{ex}}
Cho \ce{{Ag}}, \ce{{Pt}}, \ce{{CuO}}, \ce{{Fe(OH)3}}, \ce{{CaCO3}}, \ce{{NaCl}} lần lượt tác dụng với \ce{{HNO3}} loãng.
\begin{{enumerate}}[label=\alph*),leftmargin=20pt,itemsep=1pt]
\item Có một chất tan ra và xuất hiện khí không màu.
\item Có hai chất tan ra tạo dung dịch màu xanh lam.
\item Có một chất tan ra tạo dung dịch màu vàng nâu.
\item Có hai chất không tan.
\end{{enumerate}}
Có bao nhiêu phát biểu đúng?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Xét phản ứng của từng chất với \ce{HNO3} loãng: \ce{Ag} tan tạo khí không màu \ce{NO}; \ce{Pt} không tan; \ce{CuO} tan tạo dung dịch màu xanh lam \ce{Cu(NO3)2}; \ce{Fe(OH)3} tan tạo dung dịch màu vàng nâu \ce{Fe(NO3)3}; \ce{CaCO3} tan tạo khí không màu \ce{CO2}; \ce{NaCl} tan hoàn toàn trong nước (không phản ứng hóa học với \ce{HNO3} loãng).
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{Sai}: Có \textbf{hai} chất tan ra và xuất hiện khí không màu (\ce{Ag} và \ce{CaCO3}).
\item b) \textbf{Sai}: Chỉ có \textbf{một} chất tạo dung dịch màu xanh lam (\ce{CuO}).
\item c) \textbf{Đúng}: Có \textbf{một} chất tạo dung dịch màu vàng nâu (\ce{Fe(OH)3}).
\item d) \textbf{Sai}: Chỉ có \textbf{một} chất không tan là \ce{Pt} (\ce{NaCl} là muối tan tốt trong nước).
\end{itemize}
$\Rightarrow$ Chỉ có 1 phát biểu đúng là c).\\
\textbf{Đáp án: 1}""")}
\end{{ex}}

\begin{{ex}}
Cho các chất (phân tử và ion): (1) \ce{{NaOH}}, (2) \ce{{H2S}}, (3) \ce{{NH3}}, (4) \ce{{CO3^{{2-}}}}, (5) \ce{{S^{{2-}}}}, (6) \ce{{NH4^+}}, (7) \ce{{HSO4^-}}. Hãy sắp xếp các chất là base theo quan điểm của Bronsted -- Lowry theo số thứ tự tăng dần \textit{{(ví dụ 12, 123, ...)}}
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Theo thuyết Br\o nsted -- Lowry, base là chất (phân tử hoặc ion) nhận proton (\ce{H^+}):\\
(1) \textbf{\ce{NaOH}} (phân li tạo \ce{OH^-} nhận \ce{H^+}); (3) \textbf{\ce{NH3}}; (4) \textbf{\ce{CO3^{2-}}}; (5) \textbf{\ce{S^{2-}}}.\\
Các chất còn lại (2) \ce{H2S}, (6) \ce{NH4^+}, (7) \ce{HSO4^-} là acid (cho \ce{H^+}).\\
\textbf{Đáp án: 1345}""")}
\end{{ex}}

\begin{{ex}}
Số đồng phân cấu tạo mạch hở có cùng công thức \ce{{C5H12}} là bao nhiêu?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""\ce{C5H12} là alkane ($k = 0$), có \textbf{3} đồng phân cấu tạo mạch hở: pentane (\ce{CH3-CH2-CH2-CH2-CH3}), 2-methylbutane (\ce{CH3-CH(CH3)-CH2-CH3}) và 2,2-dimethylpropane (\ce{C(CH3)4}).\\
\textbf{Đáp án: 3}""")}
\end{{ex}}

\vspace{{6pt}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN IV. Tự luận (3,0 điểm).}}}}
\vspace{{3pt}}
"""

    if is_teacher:
        essay = rf"""
\textbf{{Câu 1 (1,0 điểm).}} Viết công thức cấu tạo thu gọn của những hợp chất sau:
\begin{{center}}
\includegraphics[width=10.0cm]{{{IMG_DIR}/p4_cau1_abcd.png}}
\end{{center}}

\begin{{tcolorbox}}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{{\color{{solBlue}}Lời giải chi tiết:}}
\begin{{itemize}}[leftmargin=15pt,itemsep=2pt]
\item \textbf{{a)}} $\ce{{CH2=CH-CH2-OH}}$ \textit{{(prop-2-en-1-ol)}}.
\item \textbf{{b)}} $\ce{{(CH3)2CH-CHO}}$ \textit{{(hoặc $\ce{{CH3-CH(CH3)-CHO}}$, 2-methylpropanal)}}.
\item \textbf{{c)}} $\ce{{CH3-CH2-CH2-COOH}}$ \textit{{(butanoic acid)}}.
\item \textbf{{d)}} $\ce{{CH3-COO-CH2-CH3}}$ \textit{{(hoặc $\ce{{CH3COOC2H5}}$, ethyl acetate)}}.
\end{{itemize}}
\end{{tcolorbox}}

\textbf{{Câu 2 (1,0 điểm).}} Tại nhiều làng nghề thủ công mĩ nghệ, sulfur dioxide được dùng là chất chống mốc cho các sản phẩm mây tre đan. Trong một ngày, một làng nghề đốt cháy $20\text{{ kg}}$ sulfur (lưu huỳnh) để tạo thành sulfur dioxide.\\
a) Tính thể tích khí \ce{{SO2}} (đkc) tối đa tạo ra?\\
b) Giả thiết có 20\% lượng khí \ce{{SO2}} trên bay vào khí quyển và chuyển hóa hết thành \ce{{H2SO4}} trong nước mưa theo sơ đồ:
\[\ce{{SO2 ->[+\ce{{O2}}][\text{{xt}}] SO3 ->[+\ce{{H2O}}] H2SO4}}\]
Tính thể tích nước mưa bị nhiễm acid nếu nồng độ \ce{{H2SO4}} trong nước mưa là $1,25\cdot 10^{{-5}}\text{{ M}}$.

\begin{{tcolorbox}}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{{\color{{solBlue}}Lời giải chi tiết:}}\\
\textbf{{a) Tính thể tích khí \ce{{SO2}} (đkc) tối đa tạo ra:}}
\begin{{itemize}}[leftmargin=15pt,itemsep=2pt]
\item Đổi đơn vị: $20\text{{ kg}} = 20\,000\text{{ g}} \Rightarrow n_{{\ce{{S}}}} = \dfrac{{20\,000}}{{32}} = 625\text{{ mol}}$.
\item PTHH: $\ce{{S + O2 ->[t^\circ] SO2}}$.
\item Theo PTHH: $n_{{\ce{{SO2}}}} = n_{{\ce{{S}}}} = 625\text{{ mol}}$.
\item Thể tích khí \ce{{SO2}} (đkc, $V_m = 24,79\text{{ L/mol}}$):
\[V_{{\ce{{SO2}}}} = 625 \times 24,79 = \mathbf{{15\,493,75\text{{ lít}}}}\text{{ (hay }}\mathbf{{15,49375\text{{ m}}^3}}\text{{).}}\]
\end{{itemize}}
\textbf{{b) Tính thể tích nước mưa bị nhiễm acid:}}
\begin{{itemize}}[leftmargin=15pt,itemsep=2pt]
\item Số mol \ce{{SO2}} bay vào khí quyển: $n_{{\ce{{SO2}}\text{{ bay}}}} = 625 \times 20\% = 125\text{{ mol}}$.
\item Theo sơ đồ (bảo toàn nguyên tố S): $\ce{{SO2 -> SO3 -> H2SO4}} \Rightarrow n_{{\ce{{H2SO4}}}} = 125\text{{ mol}}$.
\item Thể tích nước mưa bị nhiễm acid ($C_M = 1,25\cdot 10^{{-5}}\text{{ M}}$):
\[V_{{\text{{nước mưa}}}} = \frac{{125}}{{1,25\cdot 10^{{-5}}}} = \mathbf{{10\,000\,000\text{{ lít}}}} = \mathbf{{10^7\text{{ lít}}}} = \mathbf{{10\,000\text{{ m}}^3}}.\]
\end{{itemize}}
\end{{tcolorbox}}

\textbf{{Câu 3 (1,0 điểm).}} Chưng cất lôi cuốn hơi nước cây Hương nhu thu được hỗn hợp tinh dầu với nước. Cho hỗn hợp này tác dụng với dung dịch \ce{{NaOH}} dư, loại bỏ phần không tan, sau đó acid hóa dung dịch bằng acid \ce{{HCl}} thu được hỗn hợp chứa chất lỏng X nặng hơn nước. Loại bỏ nước để lấy X là chất có mùi thơm dịu, được sử dụng nhiều trong y học. Kết quả phân tích nguyên tố trong phân tử X như sau: $\%\text{{C}} = 73,17\%$; $\%\text{{H}} = 7,32\%$ và $\%\text{{O}} = 19,51\%$ về khối lượng.\\
Dưới đây là phổ khối lượng (MS) của chất X:
\begin{{center}}
\includegraphics[width=10.8cm]{{{IMG_DIR}/p4_cau3_ms.png}}
\end{{center}}
Xác định công thức phân tử của X.

\begin{{tcolorbox}}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{{\color{{solBlue}}Lời giải chi tiết:}}
\begin{{itemize}}[leftmargin=15pt,itemsep=2pt]
\item Từ phổ khối lượng (MS), peak ion phân tử $[\ce{{M^+}}]$ có giá trị $m/z$ lớn nhất là \textbf{{164}} $\Rightarrow M_X = 164$.
\item Gọi công thức phân tử của X là $\ce{{C_xH_yO_z}}$ ($x, y, z \in \mathbb{{N}}^*$):
\[x = \frac{{73,17 \times 164}}{{100 \times 12}} \approx 10;\qquad y = \frac{{7,32 \times 164}}{{100 \times 1}} \approx 12;\qquad z = \frac{{19,51 \times 164}}{{100 \times 16}} \approx 2.\]
\item Kiểm tra: $M_{{\ce{{C10H12O2}}}} = 10\times 12 + 12\times 1 + 2\times 16 = 164$ (thỏa mãn).
\item Vậy công thức phân tử của X là \textbf{{\ce{{C10H12O2}}}} \textit{{(eugenol)}}.
\end{{itemize}}
\end{{tcolorbox}}
"""
    else:
        essay = rf"""
\textbf{{Câu 1 (1,0 điểm).}} Viết công thức cấu tạo thu gọn của những hợp chất sau:
\begin{{center}}
\includegraphics[width=11.0cm]{{{IMG_DIR}/p4_cau1_abcd.png}}
\end{{center}}

\vspace{{2pt}}
\textbf{{Câu 2 (1,0 điểm).}} Tại nhiều làng nghề thủ công mĩ nghệ, sulfur dioxide được dùng là chất chống mốc cho các sản phẩm mây tre đan. Trong một ngày, một làng nghề đốt cháy $20\text{{ kg}}$ sulfur (lưu huỳnh) để tạo thành sulfur dioxide.\\
a) Tính thể tích khí \ce{{SO2}} (đkc) tối đa tạo ra?\\
b) Giả thiết có 20\% lượng khí \ce{{SO2}} trên bay vào khí quyển và chuyển hóa hết thành \ce{{H2SO4}} trong nước mưa theo sơ đồ:
\[\ce{{SO2 ->[+\ce{{O2}}][\text{{xt}}] SO3 ->[+\ce{{H2O}}] H2SO4}}\]
Tính thể tích nước mưa bị nhiễm acid nếu nồng độ \ce{{H2SO4}} trong nước mưa là $1,25\cdot 10^{{-5}}\text{{ M}}$.

\vspace{{2pt}}
\textbf{{Câu 3 (1,0 điểm).}} Chưng cất lôi cuốn hơi nước cây Hương nhu thu được hỗn hợp tinh dầu với nước. Cho hỗn hợp này tác dụng với dung dịch \ce{{NaOH}} dư, loại bỏ phần không tan, sau đó acid hóa dung dịch bằng acid \ce{{HCl}} thu được hỗn hợp chứa chất lỏng X nặng hơn nước. Loại bỏ nước để lấy X là chất có mùi thơm dịu, được sử dụng nhiều trong y học. Kết quả phân tích nguyên tố trong phân tử X như sau: $\%\text{{C}} = 73,17\%$; $\%\text{{H}} = 7,32\%$ và $\%\text{{O}} = 19,51\%$ về khối lượng.\\
Dưới đây là phổ khối lượng (MS) của chất X:
\begin{{center}}
\includegraphics[width=10.8cm]{{{IMG_DIR}/p4_cau3_ms.png}}
\end{{center}}
Xác định công thức phân tử của X.
"""

    ending = r"""
\vspace{3pt}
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
