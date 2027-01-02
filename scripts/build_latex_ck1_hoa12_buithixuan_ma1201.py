# -*- coding: utf-8 -*-
"""
Sinh 2 file LaTeX (.tex) chuẩn Form Đề Kiểm Tra (ex_test + mhchem + fancyhdr)
và biên dịch bằng pdflatex ra 2 file PDF (HocSinh & GiaoVien), dọn sạch file rác.
Đề kiểm tra Đánh giá Cuối kì I - Môn Hóa học 12
Trường THPT Bùi Thị Xuân (TP Huế) - Năm học 2026 - 2027 - Mã đề 1201
"""

import glob
import os
import subprocess

SAN_PHAM = r"c:\Antigravity_Thanh\San_Pham"
IMG_DIR = "C:/Antigravity_Thanh/San_Pham/images_ck1_hoa12_buithixuan_1201"
BASE = "De_Kiem_Tra_CK1_Hoa_12_BuiThiXuan_Ma1201"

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
\textbf{TRƯỜNG THPT BÙI THỊ XUÂN}\\
\textit{ĐỀ CHÍNH THỨC}\\
\textit{(Đề thi có 03 trang)}
\end{minipage}
\hfill
\begin{minipage}[t]{0.56\textwidth}
\raggedleft
\textbf{\color{hfRed}KIỂM TRA ĐÁNH GIÁ CUỐI KÌ}\\
\textbf{HỌC KÌ I, NĂM HỌC 2026 -- 2027}\\
\textbf{MÔN: HOÁ HỌC -- LỚP 12}\\
{\small\textit{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}\\
\textbf{MÃ ĐỀ: 1201}
\end{minipage}

\vspace{4pt}
\noindent
\textit{Họ, tên thí sinh:} \dotfill \textit{Lớp:} \dotfill \textit{Số báo danh:} \dotfill

\vspace{3pt}
\noindent
\textit{\footnotesize (Cho biết nguyên tử khối của các nguyên tố: $\ce{H}=1,\ \ce{O}=16,\ \ce{C}=12,\ \ce{N}=14,\ \ce{Na}=23,\ \ce{Mg}=24,\ \ce{Cu}=64,\ \ce{Zn}=65,\ \ce{Cl}=35,5,\ \ce{Ag}=108,\ \ce{Fe}=56,\ \ce{Al}=27$).}

\vspace{3pt}
{\color{hfGreen}\hrule height 0.6pt}
"""

TEACHER_SUMMARY = r"""
\vspace{6pt}
\begin{center}
{\large\textbf{\color{hfRed}BẢNG ĐÁP ÁN RÚT GỌN (BẢN GIÁO VIÊN -- MÃ ĐỀ 1201)}}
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
\textbf{Đ/A} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}A} \\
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
\textbf{Câu 1} & Vật liệu polymer (PVC, cao su buna-S, tơ nitron) & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{gray}S} \\
\hline
\textbf{Câu 2} & Pin Galvani \ce{Zn-Cu} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{gray}S} \\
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
\textbf{Đáp án} & \textbf{\color{hfRed}0,64} & \textbf{\color{hfRed}2} & \textbf{\color{hfRed}3} & \textbf{\color{hfRed}23} \\
\hline
\end{tabular}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}4. Tóm tắt đáp số Phần Tự luận (3,0 điểm)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\begin{tabular}{|c|c|p{12.2cm}|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Điểm} & \textbf{Đáp số cốt lõi} \\
\hline
\textbf{Câu 1} & 1,0 đ & a) Trùng hợp ethylene $\to$ PE; trùng hợp methyl methacrylate $\to$ PMMA.\newline b) Ô nhiễm đất, nước, sinh vật biển; vi nhựa và phụ gia ảnh hưởng sức khỏe. \\
\hline
\textbf{Câu 2} & 1,0 đ & a) $4\ce{AgNO3} + 2\ce{H2O} \xrightarrow{\text{đpdd}} 4\ce{Ag} + \ce{O2}\uparrow + 4\ce{HNO3}$.\newline b) $n_e = 0,05\text{ mol} \Rightarrow n_{\ce{O2}} = 0,0125\text{ mol} \Rightarrow V_{\ce{O2}}\text{ (đkc)} = \mathbf{0,309875\text{ L}} \approx \mathbf{0,31\text{ L}}$. \\
\hline
\textbf{Câu 3} & 1,0 đ & a) \textbf{Gly--Gly--Ala--Val--Gly} hoặc \textbf{Gly--Ala--Val--Gly--Gly}.\newline b) Thủy phân hoàn toàn trong \ce{HCl} dư (+ $4\ce{H2O} + 5\ce{HCl}$) tạo muối ammonium của 3 Gly, 1 Ala, 1 Val. \\
\hline
\end{tabular}
\end{center}
\vspace{4pt}
"""


def build_tex_content(is_teacher: bool) -> str:
    ex_opt = "solcolor" if is_teacher else "dethi"
    parts = [PREAMBLE.replace("EX_OPT", ex_opt)]

    parts.append(HEADER_BLOCK)
    if is_teacher:
        parts.append(TEACHER_SUMMARY)

    body = rf"""
\vspace{{4pt}}
\noindent\textbf{{\color{{mainGreen}}A. PHẦN TRẮC NGHIỆM (7,0 điểm)}}

\vspace{{2pt}}
\noindent\textbf{{\color{{mainGreen}}PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).}}\\
\textit{{Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án.}}

\setcounter{{ex}}{{0}}

\begin{{ex}}
Thành phần chủ yếu của xà phòng thường là
\choice
{{muối sodium alkylbenzenesulfonate}}
{{\True muối sodium hoặc potassium của các acid béo (như palmitic acid, stearic acid)}}
{{muối calcium của các acid béo}}
{{ester của glycerol với các acid béo}}
\loigiai{{Xà phòng là hỗn hợp muối sodium hoặc potassium của các acid béo (palmitic acid, stearic acid, oleic acid,...) và phụ gia. Phương án A là chất giặt rửa tổng hợp; C là kết tủa gặp nước cứng; D là chất béo. \textbf{{Chọn B.}}}}
\end{{ex}}

\begin{{ex}}
Chất nào sau đây thuộc loại monosaccharide?
\choice
{{Saccharose}}
{{\True Glucose}}
{{Cellulose}}
{{Maltose}}
\loigiai{{Glucose (\ce{{C6H12O6}}) là monosaccharide. Saccharose và maltose là disaccharide; cellulose là polysaccharide. \textbf{{Chọn B.}}}}
\end{{ex}}

\begin{{ex}}
Điện phân \ce{{CaCl2}} nóng chảy (điện cực trơ), ở cathode xảy ra quá trình nào sau đây?
\choice
{{Oxi hóa ion \ce{{Ca^2+}}}}
{{\True Khử ion \ce{{Ca^2+}}}}
{{Khử ion \ce{{Cl^-}}}}
{{Oxi hóa ion \ce{{Cl^-}}}}
\loigiai{{Ở cathode (cực âm) xảy ra quá trình khử cation \ce{{Ca^2+}}: $\ce{{Ca^2+ + 2e -> Ca}}$. (Ở anode xảy ra quá trình oxi hóa \ce{{Cl^-}}). \textbf{{Chọn B.}}}}
\end{{ex}}

\begin{{ex}}
Polymer là những hợp chất có phân tử khối lớn do nhiều đơn vị nhỏ liên kết với nhau tạo thành. Các đơn vị nhỏ này được gọi là
\choice
{{\True mắt xích}}
{{monomer}}
{{hệ số trùng hợp}}
{{hệ số polymer hóa}}
\loigiai{{Theo SGK Hóa học 12, các đơn vị nhỏ liên kết với nhau tạo nên phân tử polymer được gọi là \textbf{{mắt xích}} (còn monomer là phân tử nhỏ ban đầu tham gia phản ứng tạo polymer). \textbf{{Chọn A.}}}}
\end{{ex}}

\begin{{ex}}
Amine nào sau đây là amine bậc hai?
\choice
{{\ce{{(CH3)3N}}}}
{{\ce{{CH3CH2CH2NH2}}}}
{{\True \ce{{CH3NHCH2CH3}}}}
{{\ce{{CH3CH(NH2)CH3}}}}
\loigiai{{\ce{{CH3NHCH2CH3}} có hai gốc hydrocarbon liên kết trực tiếp với nguyên tử nitrogen (nhóm \ce{{-NH-}}) nên là amine bậc hai. \textbf{{Chọn C.}}}}
\end{{ex}}

\begin{{ex}}
Trong số các loại tơ sau: tơ tằm, tơ visco, tơ nylon-6,6, tơ cellulose acetate, tơ capron, tơ nitron, những tơ nào thuộc loại tơ bán tổng hợp?
\choice
{{Tơ nylon-6,6 và tơ capron}}
{{Tơ visco và tơ nylon-6,6}}
{{\True Tơ visco và tơ cellulose acetate}}
{{Tơ tằm và tơ nitron}}
\loigiai{{Tơ bán tổng hợp (tơ nhân tạo) được chế biến từ polymer thiên nhiên (cellulose), gồm \textbf{{tơ visco}} và \textbf{{tơ cellulose acetate}}. \textbf{{Chọn C.}}}}
\end{{ex}}

\begin{{ex}}
Công thức của ethyl acetate là
\choice
{{\ce{{CH3COOCH3}}}}
{{\ce{{HCOOCH3}}}}
{{\ce{{HCOOC2H5}}}}
{{\True \ce{{CH3COOC2H5}}}}
\loigiai{{Ethyl acetate tạo bởi gốc ethyl (\ce{{-C2H5}}) và gốc acetate (\ce{{CH3COO-}}) nên có công thức là \ce{{CH3COOC2H5}}. \textbf{{Chọn D.}}}}
\end{{ex}}

\begin{{ex}}
Polymer X là chất rắn trong suốt, cho ánh sáng truyền qua tốt nên được dùng chế tạo thủy tinh hữu cơ. Monomer tạo thành X có công thức cấu tạo là \ce{{CH2=C(CH3)COOCH3}}. Tên gọi của X là
\choice
{{polybuta-1,3-diene}}
{{\True poly(methyl methacrylate)}}
{{polyisoprene}}
{{polyacrylonitrile}}
\loigiai{{Monomer \ce{{CH2=C(CH3)COOCH3}} là methyl methacrylate $\Rightarrow$ polymer thu được là \textbf{{poly(methyl methacrylate)}} (PMMA -- thủy tinh hữu cơ). \textbf{{Chọn B.}}}}
\end{{ex}}

\begin{{ex}}
Nhận xét nào sau đây \textbf{{không đúng}} về tính chất vật lí của polymer?
\choice
{{\True Các polymer có nhiệt độ nóng chảy xác định}}
{{Đa số polymer không tan trong các dung môi thông thường}}
{{Polymer có tính đàn hồi được dùng để chế tạo cao su}}
{{Hầu hết polymer là chất rắn, không bay hơi}}
\loigiai{{Polymer là hỗn hợp các đại phân tử có hệ số polymer hóa $n$ khác nhau nên \textbf{{không có nhiệt độ nóng chảy xác định}} mà nóng chảy trong một khoảng nhiệt độ rộng. \textbf{{Chọn A.}}}}
\end{{ex}}

\begin{{ex}}
Từ 1 tấn mùn cưa chứa 81\% cellulose, người ta thủy phân rồi lên men glucose thu được để sản xuất ethanol, hiệu suất chung của cả quá trình là 50\%. Khối lượng ethanol thu được là
\choice
{{460 kg}}
{{184 kg}}
{{\True 230 kg}}
{{115 kg}}
\loigiai{{$m_{{\text{{cellulose}}}} = 1000 \times 81\% = 810\text{{ kg}} \Rightarrow n_{{\text{{mắt xích}}}} = \dfrac{{810}}{{162}} = 5\text{{ kmol}}$.\\
Sơ đồ: $\ce{{C6H10O5 -> C6H12O6 -> 2C2H5OH}}$.\\
Với $H = 50\%$: $m_{{\ce{{C2H5OH}}}} = 5 \times 2 \times 46 \times 50\% = \mathbf{{230\text{{ kg}}}}$. \textbf{{Chọn C.}}}}
\end{{ex}}

\begin{{ex}}
Phát biểu nào sau đây \textbf{{đúng}}?
\choice
{{\True Sợi bông, tơ tằm đều thuộc loại tơ thiên nhiên}}
{{Tơ nitron được điều chế bằng phản ứng trùng ngưng}}
{{Tơ nylon-6,6 được điều chế bằng phản ứng trùng hợp}}
{{Cao su lưu hóa có cấu trúc mạch không phân nhánh}}
\loigiai{{Sợi bông và tơ tằm đều là tơ thiên nhiên (A đúng). B sai (trùng hợp); C sai (trùng ngưng); D sai (cấu trúc mạng không gian). \textbf{{Chọn A.}}}}
\end{{ex}}

\begin{{ex}}
Công thức cấu tạo của glycine là
\choice
{{\True \ce{{H2NCH2COOH}}}}
{{\ce{{HOOC[CH2]2CH(NH2)COOH}}}}
{{\ce{{H2NCH(CH3)COOH}}}}
{{\ce{{H2N[CH2]4CH(NH2)COOH}}}}
\loigiai{{Glycine (aminoacetic acid) có công thức \ce{{H2NCH2COOH}}. (B là glutamic acid; C là alanine; D là lysine). \textbf{{Chọn A.}}}}
\end{{ex}}

\vspace{{4pt}}
\noindent\textbf{{\color{{mainGreen}}PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).}}\\
\textit{{Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.}}

\setcounter{{ex}}{{0}}

\begin{{ex}}
Một số vật liệu polymer được ứng dụng phổ biến trong đời sống như: ống dẫn nước làm từ poly(vinyl chloride) (PVC), lốp xe làm từ cao su buna-S, vải dệt từ tơ nitron (olon)...
\choiceTF
{{Phản ứng thủy phân tinh bột trong môi trường acid thuộc loại phản ứng giữ nguyên mạch polymer}}
{{\True Cao su buna-S được điều chế bằng phản ứng đồng trùng hợp buta-1,3-diene với styrene}}
{{\True PVC là một loại chất dẻo, được điều chế bằng phản ứng trùng hợp vinyl chloride}}
{{Phần trăm khối lượng nguyên tố nitrogen trong một mắt xích của tơ nitron là 27,4\%}}
\loigiai{{
\begin{{itemize}}[leftmargin=14pt,itemsep=1pt]
\item \textbf{{a) Sai:}} Thủy phân tinh bột trong môi trường acid thuộc loại phản ứng \textbf{{cắt mạch polymer}}.
\item \textbf{{b) Đúng:}} Cao su buna-S được tổng hợp bằng phản ứng đồng trùng hợp buta-1,3-diene và styrene.
\item \textbf{{c) Đúng:}} PVC là chất dẻo điều chế từ phản ứng trùng hợp vinyl chloride (\ce{{CH2=CHCl}}).
\item \textbf{{d) Sai:}} Mắt xích tơ nitron là \ce{{-CH2-CH(CN)-}} (\ce{{C3H3N}}, $M = 53$) $\Rightarrow \%\ce{{N}} = \dfrac{{14}}{{53}} \times 100\% \approx \mathbf{{26,4\%}} \ne 27,4\%$.
\end{{itemize}}
}}
\end{{ex}}

\begin{{ex}}
Cho pin Galvani \ce{{Zn-Cu}} gồm điện cực kẽm và điện cực đồng được nối với nhau bởi cầu muối (thường chứa dung dịch \ce{{KCl}} bão hòa) như hình sau:
\begin{{center}}
\includegraphics[width=7.4cm]{{{IMG_DIR}/pin_galvani_zn_cu.png}}
\end{{center}}
\choiceTF
{{\True Cho $E^\circ_{{\ce{{Cu^2+/Cu}}}} = +0,34\text{{ V}}$, $E^\circ_{{\ce{{Zn^2+/Zn}}}} = -0,76\text{{ V}}$; sức điện động của pin Galvani \ce{{Zn-Cu}} có giá trị bằng $1,10$ (V)}}
{{\True Phản ứng oxi hóa -- khử xảy ra trong pin là: $\ce{{Zn + Cu^2+ -> Zn^2+ + Cu}}$}}
{{\True Electron chuyển từ thanh \ce{{Zn}} qua dây dẫn đến thanh \ce{{Cu}}. Cầu muối đóng vai trò khép kín mạch và trung hòa điện tích của dung dịch ở hai điện cực}}
{{Điện cực âm xảy ra quá trình khử \ce{{Zn}}, điện cực dương xảy ra quá trình oxi hóa ion \ce{{Cu^2+}}}}
\loigiai{{
\begin{{itemize}}[leftmargin=14pt,itemsep=1pt]
\item \textbf{{a) Đúng:}} $E^\circ_{{\text{{pin}}}} = E^\circ_{{\ce{{Cu^2+/Cu}}}} - E^\circ_{{\ce{{Zn^2+/Zn}}}} = 0,34 - (-0,76) = \mathbf{{1,10\text{{ V}}}}$.
\item \textbf{{b) Đúng:}} Phản ứng oxi hóa -- khử xảy ra trong pin là $\ce{{Zn + Cu^2+ -> Zn^2+ + Cu}}$.
\item \textbf{{c) Đúng:}} Electron di chuyển từ anode (\ce{{Zn}}) qua dây dẫn sang cathode (\ce{{Cu}}); cầu muối \ce{{KCl}} khép kín mạch và trung hòa điện tích dung dịch ở hai bán pin.
\item \textbf{{d) Sai:}} Ở cực âm (anode) xảy ra quá trình \textbf{{oxi hóa}} \ce{{Zn}} ($\ce{{Zn -> Zn^2+ + 2e}}$); ở cực dương (cathode) xảy ra quá trình \textbf{{khử}} ion \ce{{Cu^2+}} ($\ce{{Cu^2+ + 2e -> Cu}}$).
\end{{itemize}}
}}
\end{{ex}}

\vspace{{4pt}}
\noindent\textbf{{\color{{mainGreen}}PHẦN III. Câu trắc nghiệm trả lời ngắn (2,0 điểm).}}\\
\textit{{Thí sinh trả lời từ câu 1 đến câu 4.}}

\setcounter{{ex}}{{0}}

\begin{{ex}}
Điện phân 100 mL dung dịch \ce{{CuSO4}} 0,2 M (điện cực trơ) với cường độ dòng điện không đổi 9,65 A trong 200 giây. Giả sử hiệu suất điện phân là 100\%. Khối lượng \ce{{Cu}} bám trên cathode là bao nhiêu gam? Cho $q = I\cdot t = n_e\cdot F$, $F = 96\,500\text{{ C/mol}}$. \textit{{(Làm tròn kết quả đến hàng phần trăm).}}
\shortans{{0,64}}
\loigiai{{$n_{{\ce{{Cu^2+}}}} = 0,1 \times 0,2 = 0,02\text{{ mol}}$; \quad $n_e = \dfrac{{I\cdot t}}{{F}} = \dfrac{{9,65 \times 200}}{{96\,500}} = 0,02\text{{ mol}}$.\\
Tại cathode: $\ce{{Cu^2+ + 2e -> Cu}}$. Vì $n_e = 0,02 < 2n_{{\ce{{Cu^2+}}}} = 0,04$ nên \ce{{Cu^2+}} dư:\\
$n_{{\ce{{Cu}}}} = \dfrac{{n_e}}{{2}} = 0,01\text{{ mol}} \Rightarrow m_{{\ce{{Cu}}}} = 0,01 \times 64 = \mathbf{{0,64\text{{ g}}}}$.}}
\end{{ex}}

\begin{{ex}}
Cho pin điện hóa \ce{{Al-Cu}}. Biết $E^\circ_{{\ce{{Al^3+/Al}}}} = -1,66\text{{ V}}$ và $E^\circ_{{\ce{{Cu^2+/Cu}}}} = 0,34\text{{ V}}$. Tính sức điện động chuẩn của pin \ce{{Al-Cu}} (đơn vị V).
\shortans{{2}}
\loigiai{{$E^\circ_{{\text{{pin}}}} = E^\circ_{{\ce{{Cu^2+/Cu}}}} - E^\circ_{{\ce{{Al^3+/Al}}}} = 0,34 - (-1,66) = \mathbf{{2,00\text{{ V}}}}$ (điền \textbf{{2}}).}}
\end{{ex}}

\begin{{ex}}
Cho các carbohydrate: glucose, fructose, saccharose, maltose, tinh bột. Có bao nhiêu chất bị thủy phân khi đun nóng với dung dịch acid loãng?
\shortans{{3}}
\loigiai{{Glucose và fructose (monosaccharide) không bị thủy phân. Có \textbf{{3}} chất bị thủy phân là: \textbf{{saccharose, maltose, tinh bột}}.}}
\end{{ex}}

\begin{{ex}}
Cho các polymer: (1) polyethylene, (2) nylon-6,6, (3) poly(phenol formaldehyde), (4) polystyrene, (5) poly(vinyl chloride). Hãy sắp xếp theo số thứ tự tăng dần các polymer được điều chế bằng phản ứng trùng ngưng.
\shortans{{23}}
\loigiai{{Các polymer điều chế bằng phản ứng trùng ngưng gồm: \textbf{{(2) nylon-6,6}} và \textbf{{(3) poly(phenol formaldehyde)}}. (Các chất (1), (4), (5) điều chế bằng phản ứng trùng hợp). Sắp xếp tăng dần: \textbf{{23}}.}}
\end{{ex}}

\vspace{{4pt}}
\noindent\textbf{{\color{{mainGreen}}B. PHẦN TỰ LUẬN (3,0 điểm).}}
"""

    if is_teacher:
        essay = r"""
\textbf{Câu 1 (1,0 điểm).}\\
a) Viết phương trình hóa học của phản ứng trùng hợp ethylene (\ce{CH2=CH2}),\\
methyl methacrylate (\ce{CH2=C(CH3)-COOCH3}). Gọi tên các polymer tạo thành.\\
b) Nêu hai tác động tiêu cực của việc lạm dụng chất dẻo đối với môi trường và sức khỏe con người.
\begin{tcolorbox}[colback=blue!3!white,colframe=solBlue,title=\textbf{Lời giải chi tiết -- Câu 1},boxrule=0.6pt,top=3pt,bottom=3pt,left=6pt,right=6pt]
\textbf{a) Phương trình hóa học và tên polymer:}
\begin{itemize}[leftmargin=15pt,itemsep=2pt]
\item Trùng hợp ethylene: $n\ce{CH2=CH2 ->[t^\circ,\ p,\ \text{xt}] (-CH2-CH2-)_n}$ \quad $\Rightarrow$ Tên gọi: \textbf{polyethylene (PE)}.
\item Trùng hợp methyl methacrylate:
\[n\ce{CH2=C(CH3)COOCH3 ->[t^\circ,\ p,\ \text{xt}] (-CH2-C(CH3)(COOCH3)-)_n}\]
$\Rightarrow$ Tên gọi: \textbf{poly(methyl methacrylate) (PMMA)}.
\end{itemize}
\textbf{b) Hai tác động tiêu cực của việc lạm dụng chất dẻo:}
\begin{itemize}[leftmargin=15pt,itemsep=2pt]
\item \textbf{Đối với môi trường:} Chất dẻo rất khó phân hủy sinh học, tồn tại hàng trăm năm gây ô nhiễm đất, nước, đại dương và đe dọa sinh vật biển; đốt rác thải nhựa sinh khí độc gây ô nhiễm không khí và hiệu ứng nhà kính.
\item \textbf{Đối với sức khỏe con người:} Rác thải nhựa phân rã thành hạt vi nhựa (microplastic) xâm nhập chuỗi thức ăn và cơ thể; một số phụ gia, chất hóa dẻo thôi nhiễm vào thực phẩm (nhất là đồ nóng) gây ảnh hưởng xấu tới sức khỏe lâu dài.
\end{itemize}
\end{tcolorbox}

\textbf{Câu 2 (1,0 điểm).} Điện phân 500 mL dung dịch \ce{AgNO3} 0,2 M (điện cực trơ) bằng dòng điện có cường độ 1,93 A trong 2500 giây. Cho $q = I\cdot t = n_e\cdot F$, $F = 96\,500\text{ C/mol}$.\\
a) Viết quá trình xảy ra ở mỗi điện cực và phương trình hóa học của phản ứng điện phân.\\
b) Tính thể tích khí thoát ra ở anode (đkc).
\begin{tcolorbox}[colback=blue!3!white,colframe=solBlue,title=\textbf{Lời giải chi tiết -- Câu 2},boxrule=0.6pt,top=3pt,bottom=3pt,left=6pt,right=6pt]
\begin{itemize}[leftmargin=15pt,itemsep=2pt]
\item $n_{\ce{AgNO3}} = n_{\ce{Ag^+}} = 0,5 \times 0,2 = 0,1\text{ mol}$; \quad $n_e = \dfrac{I\cdot t}{F} = \dfrac{1,93 \times 2500}{96\,500} = 0,05\text{ mol}$.
\item Vì $n_e = 0,05 < n_{\ce{Ag^+}} = 0,1$ nên \ce{Ag^+} chưa điện phân hết (tại cathode chỉ khử \ce{Ag^+}).
\item \textbf{a) Quá trình điện cực và PTHH:}
  \begin{itemize}[leftmargin=14pt,itemsep=1pt]
  \item Tại cathode ($-$): $\ce{Ag^+ + 1e -> Ag}$.
  \item Tại anode ($+$): $\ce{2H2O -> O2\uparrow + 4H^+ + 4e}$.
  \item Phương trình hóa học: $\ce{4AgNO3 + 2H2O ->[\text{đpdd}] 4Ag + O2\uparrow + 4HNO3}$.
  \end{itemize}
\item \textbf{b) Thể tích khí \ce{O2} thoát ra ở anode (đkc, $24,79\text{ L/mol}$):}
\[n_{\ce{O2}} = \frac{n_e}{4} = \frac{0,05}{4} = 0,0125\text{ mol} \Rightarrow V_{\ce{O2}} = 0,0125 \times 24,79 = \mathbf{0,309875\text{ L}} \approx \mathbf{0,31\text{ L}}\ (\text{hay } 309,88\text{ mL}).\]
\end{itemize}
\end{tcolorbox}

\textbf{Câu 3 (1,0 điểm).} Collagen peptide được sử dụng trong một số sản phẩm chăm sóc da. Để xác định trình tự các gốc amino acid trong một pentapeptide Y, người ta tiến hành các thí nghiệm sau:\\
-- Thủy phân hoàn toàn Y thu được glycine (Gly), alanine (Ala) và valine (Val) theo tỉ lệ mol tương ứng là $3 : 1 : 1$.\\
-- Thủy phân không hoàn toàn Y thu được các dipeptide: Gly--Ala, Gly--Gly, Ala--Val và Val--Gly.\\
a) Xác định trình tự các gốc amino acid trong Y (viết từ đầu N đến đầu C).\\
b) Viết phương trình hóa học của phản ứng thủy phân hoàn toàn Y trong dung dịch \ce{HCl} dư.
\begin{tcolorbox}[colback=blue!3!white,colframe=solBlue,title=\textbf{Lời giải chi tiết -- Câu 3},boxrule=0.6pt,top=3pt,bottom=3pt,left=6pt,right=6pt]
\begin{itemize}[leftmargin=15pt,itemsep=2pt]
\item \textbf{a) Trình tự các gốc amino acid trong pentapeptide Y:}
  \begin{itemize}[leftmargin=14pt,itemsep=1pt]
  \item Y là pentapeptide gồm 3 gốc Gly, 1 gốc Ala và 1 gốc Val (tỉ lệ mol $3 : 1 : 1$).
  \item Ghép các dipeptide Gly--Ala, Ala--Val, Val--Gly thu được đoạn mạch 4 gốc: \text{Gly--Ala--Val--Gly}.
  \item Do còn có dipeptide Gly--Gly nên gốc Gly thứ 3 đứng liền kề với một trong hai gốc Gly ở hai đầu. Có \textbf{2 trình tự} thỏa mãn hoàn toàn đề bài: \textbf{Gly--Gly--Ala--Val--Gly} hoặc \textbf{Gly--Ala--Val--Gly--Gly}.
  \end{itemize}
\item \textbf{b) Phương trình thủy phân hoàn toàn Y trong dung dịch \ce{HCl} dư:}
\[\begin{aligned}
\text{Gly--Gly--Ala--Val--Gly} + \ce{4H2O + 5HCl} &\xrightarrow{t^\circ} \ce{3ClH3NCH2COOH} + \ce{ClH3NCH(CH3)COOH}\\
&\qquad + \ce{ClH3NCH[CH(CH3)2]COOH}
\end{aligned}\]
\textit{(Trường hợp Y là Gly--Ala--Val--Gly--Gly viết phương trình và thu sản phẩm hoàn toàn tương tự).}
\end{itemize}
\end{tcolorbox}
"""
    else:
        essay = r"""
\textbf{Câu 1 (1,0 điểm).}\\
a) Viết phương trình hóa học của phản ứng trùng hợp ethylene (\ce{CH2=CH2}),\\
methyl methacrylate (\ce{CH2=C(CH3)-COOCH3}). Gọi tên các polymer tạo thành.\\
b) Nêu hai tác động tiêu cực của việc lạm dụng chất dẻo đối với môi trường và sức khỏe con người.

\vspace{4pt}
\textbf{Câu 2 (1,0 điểm).} Điện phân 500 mL dung dịch \ce{AgNO3} 0,2 M (điện cực trơ) bằng dòng điện có cường độ 1,93 A trong 2500 giây. Cho $q = I\cdot t = n_e\cdot F$, $F = 96\,500\text{ C/mol}$.\\
a) Viết quá trình xảy ra ở mỗi điện cực và phương trình hóa học của phản ứng điện phân.\\
b) Tính thể tích khí thoát ra ở anode (đkc).

\vspace{4pt}
\textbf{Câu 3 (1,0 điểm).} Collagen peptide được sử dụng trong một số sản phẩm chăm sóc da. Để xác định trình tự các gốc amino acid trong một pentapeptide Y, người ta tiến hành các thí nghiệm sau:\\
-- Thủy phân hoàn toàn Y thu được glycine (Gly), alanine (Ala) và valine (Val) theo tỉ lệ mol tương ứng là $3 : 1 : 1$.\\
-- Thủy phân không hoàn toàn Y thu được các dipeptide: Gly--Ala, Gly--Gly, Ala--Val và Val--Gly.\\
a) Xác định trình tự các gốc amino acid trong Y (viết từ đầu N đến đầu C).\\
b) Viết phương trình hóa học của phản ứng thủy phân hoàn toàn Y trong dung dịch \ce{HCl} dư.
"""

    ending = r"""
\vspace{6pt}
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
