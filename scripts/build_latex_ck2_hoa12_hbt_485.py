# -*- coding: utf-8 -*-
"""
Sinh 2 file LaTeX (.tex) chuẩn Form Đề Kiểm Tra (ex_test + mhchem + fancyhdr)
và biên dịch bằng pdflatex ra 2 file PDF (HocSinh & GiaoVien), dọn sạch file rác.
Đề kiểm tra Cuối Kì II - Môn Hóa học 12 - THPT Hai Bà Trưng (TP Huế) - Mã đề 485
"""

import glob
import os
import subprocess

SAN_PHAM = r"c:\Antigravity_Thanh\San_Pham"
IMG_DIR = "C:/Antigravity_Thanh/San_Pham/images_hoa12_hbt_485"
BASE = "De_Kiem_Tra_CK2_Hoa_12_HaiBaTrung_Ma485"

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
\textbf{SỞ GIÁO DỤC \& ĐÀO TẠO TP HUẾ}\\
\textbf{TRƯỜNG THPT HAI BÀ TRƯNG}\\
\textit{ĐỀ CHÍNH THỨC}\\
\textit{(Đề thi có 03 trang)}
\end{minipage}
\hfill
\begin{minipage}[t]{0.53\textwidth}
\raggedleft
\textbf{\color{hfRed}ĐỀ KIỂM TRA CUỐI KÌ II}\\
\textbf{NĂM HỌC 2025 -- 2026}\\
\textbf{MÔN: HÓA HỌC -- LỚP 12}\\
{\small\textit{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}\\
\textbf{MÃ ĐỀ THI: 485}
\end{minipage}

\vspace{4pt}
\noindent
\textit{Họ, tên học sinh:} \dotfill \textit{Lớp:} \dotfill \textit{Số báo danh:} \dotfill

\vspace{3pt}
\noindent
\textit{\footnotesize (Cho NTK: $\ce{Na}=23;\ \ce{Mg}=24;\ \ce{Ca}=40;\ \ce{Ba}=137;\ \ce{Cu}=64;\ \ce{Fe}=56;\ \ce{H}=1;\ \ce{O}=16;\ \ce{C}=12;\ \ce{S}=32$)}

\vspace{3pt}
{\color{hfGreen}\hrule height 0.6pt}
"""

TEACHER_SUMMARY = r"""
\vspace{5pt}
\begin{center}
{\large\textbf{\color{hfRed}BẢNG ĐÁP ÁN RÚT GỌN (BẢN GIÁO VIÊN -- MÃ ĐỀ 485)}}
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
\textbf{Đ/A} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}A} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}C} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}D} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}B} & \textbf{\color{hfRed}C} \\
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
\textbf{Câu 1} & Sắt, gang, thép và luyện gang lò cao & \textbf{\color{gray}S} & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} \\
\hline
\textbf{Câu 2} & Kim loại nhóm IA, IIA và hợp chất & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} & \textbf{\color{gray}S} \\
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
\textbf{Đáp án} & \textbf{\color{hfRed}3} & \textbf{\color{hfRed}8,5} & \textbf{\color{hfRed}2} & \textbf{\color{hfRed}2} \\
\hline
\end{tabular}
\end{center}

\vspace{2pt}
\noindent
\textbf{\color{mainGreen}4. Tóm tắt đáp số Phần B: Tự luận (3,0 điểm)}
\begin{center}
\renewcommand{\arraystretch}{1.2}
\begin{tabular}{|c|c|p{12.2cm}|}
\hline
\rowcolor{tableGreen}
\textbf{Câu} & \textbf{Điểm} & \textbf{Đáp số cốt lõi} \\
\hline
\textbf{Câu 1} & 1,0 đ & Phương pháp thử màu ngọn lửa: \ce{LiCl} (\textit{đỏ tía}); \ce{NaCl} (\textit{vàng}); \ce{KCl} (\textit{tím nhạt}). \\
\hline
\textbf{Câu 2} & 1,0 đ & $n_{\ce{CO2}} = 0,15\text{ mol};\ n_{\ce{NaOH}} = 0,20\text{ mol} \Rightarrow 0,05\text{ mol }\ce{Na2CO3} + 0,10\text{ mol }\ce{NaHCO3} \Rightarrow m_{\text{muối}} = \mathbf{13,7\text{ g}}$. \\
\hline
\textbf{Câu 3} & 1,0 đ & $n_{\ce{KMnO4}} = 1,76\cdot 10^{-4}\text{ mol} \Rightarrow n_{\ce{FeSO4}\text{ (ban đầu)}} = 4,4\cdot 10^{-3}\text{ mol} \Rightarrow a = \mathbf{0,88\text{ mol/L}}$. \\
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
{{\color{{mainGreen}}\textbf{{\large A. PHẦN TRẮC NGHIỆM (7,0 điểm)}}}}

\vspace{{3pt}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm).}}}}\\
\textit{{\small Thí sinh trả lời từ câu 1 đến câu 12. Mỗi câu hỏi thí sinh chỉ chọn một đáp án.}}
\vspace{{2pt}}

\begin{{ex}}
Thép ``304'' là một loại thép không gỉ được dùng phổ biến trong đời sống. Các kim loại chủ yếu tạo nên loại thép này bao gồm:
\choice
{{Fe, Ag, Cr}}
{{Fe, Cu, Cr}}
{{{T("Fe, Cr, Ni")}}}
{{Fe, C, Cr}}
{LG(r"""Thép không gỉ (inox 304) có các \textbf{kim loại} chủ yếu là Fe, Cr ($\approx 18\%$) và Ni ($\approx 8$--$10\%$). Lưu ý C là phi kim, không phải kim loại.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Nguyên tử Manganese có số oxi hóa $+4$ trong hợp chất nào sau đây?
\choice
{{{T(r"\ce{MnO2}")}}}
{{\ce{{KMnO4}}}}
{{\ce{{K2MnO4}}}}
{{\ce{{MnSO4}}}}
{LG(r"""Số oxi hóa của Mn lần lượt là: \ce{MnO2} ($+4$); \ce{KMnO4} ($+7$); \ce{K2MnO4} ($+6$); \ce{MnSO4} ($+2$).\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Liên kết trong mạng tinh thể kim loại là loại liên kết
\choice
{{cộng hóa trị}}
{{ion}}
{{Van der Waals}}
{{{T("kim loại")}}}
{LG(r"""Liên kết giữa các cation kim loại ở nút mạng với các electron tự do trong tinh thể kim loại là \textbf{liên kết kim loại}.\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Có thể nhận biết dung dịch \ce{{CaCl2}} bằng dung dịch chất nào sau đây?
\choice
{{{T(r"\ce{Na2CO3}")}}}
{{\ce{{NaCl}}}}
{{\ce{{NaOH}}}}
{{\ce{{NaNO3}}}}
{LG(r"""Dung dịch \ce{Na2CO3} tác dụng với \ce{CaCl2} tạo kết tủa trắng \ce{CaCO3}: $\ce{CaCl2 + Na2CO3 -> CaCO3 v + 2NaCl}$.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Kim loại nào sau đây tan hết trong nước dư ở nhiệt độ thường?
\choice
{{{T("Na")}}}
{{Al}}
{{Mg}}
{{Ag}}
{LG(r"""Na là kim loại kiềm nên phản ứng mạnh và tan hết trong nước dư ở nhiệt độ thường: $\ce{2Na + 2H2O -> 2NaOH + H2 ^}$.\\
\textbf{Chọn A.}""")}
\end{{ex}}

\begin{{ex}}
Nước cứng gây nhiều tác hại trong đời sống và sản xuất như đóng cặn đường ống dẫn nước, làm cho xà phòng có ít bọt khi giặt quần áo, làm giảm mùi vị thực phẩm khi nấu ăn. Nước có chứa các ion nào sau đây với hàm lượng vượt mức cho phép thì được gọi là nước cứng?
\choice
{{\ce{{Na^+}} và \ce{{K^+}}}}
{{{T(r"\ce{Ca^{2+}} và \ce{Mg^{2+}}")}}}
{{\ce{{Cl^-}} và \ce{{SO4^{{2-}}}}}}
{{\ce{{HCO3^-}} và \ce{{Cl^-}}}}
{LG(r"""Nước cứng là nước chứa nhiều các ion \ce{Ca^{2+}} và \ce{Mg^{2+}} vượt mức cho phép.\\
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Trong tự nhiên, quặng bauxite là nguyên liệu chính để sản xuất nhôm trong công nghiệp. Thành phần chính của quặng bauxite là
\choice
{{\ce{{Na3AlF6}}}}
{{\ce{{KAl(SO4)2.12H2O}}}}
{{{T(r"\ce{Al2O3.2H2O}")}}}
{{\ce{{K2O.Al2O3.6SiO2}}}}
{LG(r"""Thành phần chính của quặng bauxite là \ce{Al2O3.2H2O}.\\
\textbf{Chọn C.}""")}
\end{{ex}}

\begin{{ex}}
Khử hoàn toàn $4,8\text{{ gam}}$ \ce{{Fe2O3}} bằng \ce{{CO}} dư ở nhiệt độ cao. Khối lượng \ce{{Fe}} thu được sau phản ứng là
\choice
{{$1,44$ gam}}
{{$2,52$ gam}}
{{$1,68$ gam}}
{{{T(r"$3,36$ gam")}}}
{LG(r"""$n_{\ce{Fe2O3}} = \dfrac{4,8}{160} = 0,03\text{ mol}$. PTHH: $\ce{Fe2O3 + 3CO ->[t^\circ] 2Fe + 3CO2}$.\\
$n_{\ce{Fe}} = 2 \times 0,03 = 0,06\text{ mol} \Rightarrow m_{\ce{Fe}} = 0,06 \times 56 = \mathbf{3,36\text{ gam}}$.\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Nguyên tử Cr có cấu hình electron ở trạng thái cơ bản là $[\text{{Ar}}]3\text{{d}}^5 4\text{{s}}^1$. Trong phản ứng hóa học, khi nguyên tử Cr nhường đi 3 electron để tạo thành ion \ce{{Cr^{{3+}}}}, số electron còn lại trên phân lớp $3\text{{d}}$ của ion \ce{{Cr^{{3+}}}} là
\choice
{{5}}
{{4}}
{{2}}
{{{T("3")}}}
{LG(r"""Khi tạo ion \ce{Cr^{3+}}, nguyên tử Cr ($[\text{Ar}]3\text{d}^5 4\text{s}^1$) nhường 1 electron ở phân lớp $4\text{s}$ trước rồi nhường 2 electron ở phân lớp $3\text{d}$ $\Rightarrow$ cấu hình \ce{Cr^{3+}} là $[\text{Ar}]3\text{d}^3$ $\Rightarrow$ còn lại \textbf{3} electron trên phân lớp $3\text{d}$.\\
\textbf{Chọn D.}""")}
\end{{ex}}

\begin{{ex}}
Có thể dát mỏng, kéo sợi kim loại vàng (Au) là do kim loại vàng có
\choice
{{độ cứng cao}}
{{{T("tính dẻo cao")}}}
{{tính dẫn điện tốt}}
{{nhiệt độ nóng chảy cao}}
{LG(r"""Vàng (Au) là kim loại có \textbf{tính dẻo cao nhất} trong các kim loại nên rất dễ dát mỏng và kéo sợi.\\
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Đồ thị khối lượng riêng của các nguyên tố kim loại chu kì 4 (từ nhóm IA đến IB):
\begin{{center}}
\includegraphics[width=14.4cm]{{{IMG_DIR}/p1_cau11_density.png}}
\end{{center}}
Dựa vào đồ thị, nhận định nào \textbf{{đúng}} trong các nhận định sau:
\choice
{{Khối lượng riêng tăng dần theo chiều tăng của bán kính nguyên tử}}
{{{T("Kim loại họ s có khối lượng riêng bé hơn kim loại chuyển tiếp")}}}
{{Kim loại họ s có khối lượng riêng lớn hơn kim loại chuyển tiếp}}
{{Kim loại họ s có khối lượng riêng gần bằng kim loại chuyển tiếp}}
{LG(r"""Từ đồ thị, kim loại họ s ở chu kì 4 là K ($0,89\text{ g/cm}^3$) và Ca ($1,54\text{ g/cm}^3$) có khối lượng riêng \textbf{bé hơn hẳn} so với các kim loại chuyển tiếp từ Sc đến Cu ($3 \to 9\text{ g/cm}^3$).\\
\textbf{Chọn B.}""")}
\end{{ex}}

\begin{{ex}}
Cho dãy các kim loại: Cs, Cr, Rb, K. Ở điều kiện thường, kim loại cứng nhất trong dãy là
\choice
{{Rb}}
{{K}}
{{{T("Cr")}}}
{{Cs}}
{LG(r"""Chromium (Cr) là kim loại cứng nhất trong tất cả các kim loại (độ cứng Mohs $\approx 9$).\\
\textbf{Chọn C.}""")}
\end{{ex}}

\vspace{{6pt}}
\setcounter{{ex}}{{0}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm).}}}}\\
\textit{{\small Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng (Đ) hoặc sai (S).}}
\vspace{{2pt}}

\begin{{ex}}
Sắt là kim loại phổ biến trong vỏ Trái Đất, là thành phần chính tạo nên gang và thép có ứng dụng rộng rãi trong xây dựng, chế tạo máy và đời sống.
\choiceTF
{{Trong quá trình luyện gang từ quặng chứa 80\% \ce{{Fe2O3}}, ban đầu không khí nóng được nén vào lò cao, đốt cháy hoàn toàn than cốc kèm theo tỏa nhiệt mạnh: $\ce{{C + O2 ->[t^\circ] CO2}}$ (1). Khí \ce{{CO2}} đi lên phía trên, gặp các lớp than cốc và bị khử thành \ce{{CO}}: $\ce{{CO2 + C ->[t^\circ] 2CO}}$ (2). Tiếp đó, khí \ce{{CO}} khử \ce{{Fe2O3}} thành \ce{{Fe}} theo sơ đồ phản ứng tổng quát: $\ce{{Fe2O3 + 3CO ->[t^\circ] 2Fe + 3CO2}}$ (3). Để sản xuất được $56$ tấn gang (chứa 95\% \ce{{Fe}}) với hiệu suất quá trình điều chế là 90\% thì cần dùng $100$ tấn quặng trên}}
{{Sắt tinh khiết thường có độ dẫn điện, dẫn nhiệt kém hơn gang và thép}}
{{{T(r"Trong tự nhiên, sắt tồn tại chủ yếu dưới dạng hợp chất. Một trong số các quặng có thành phần chính \ce{Fe2O3} là quặng hematite")}}}
{{{T("Hàm lượng C trong gang chiếm khoảng từ 2\% -- 5\%, trong thép dưới 2\% về khối lượng")}}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{SAI}: $m_{\ce{Fe}} = 56 \times 95\% = 53,2\text{ tấn} \Rightarrow m_{\ce{Fe2O3}\text{ (lí thuyết)}} = 53,2 \times \dfrac{160}{112} = 76\text{ tấn}$.\\
Với $H = 90\%$ và quặng chứa 80\% \ce{Fe2O3}: $m_{\text{quặng}} = \dfrac{76}{0,90 \times 0,80} \approx \mathbf{105,56\text{ tấn}} \neq 100\text{ tấn}$.
\item b) \textbf{SAI}: Hợp kim (gang, thép) dẫn điện, dẫn nhiệt \textbf{kém hơn} kim loại nguyên chất (sắt tinh khiết dẫn điện, dẫn nhiệt tốt hơn gang và thép).
\item c) \textbf{ĐÚNG}: Trong tự nhiên sắt chủ yếu ở dạng hợp chất; quặng hematite có thành phần chính là \ce{Fe2O3}.
\item d) \textbf{ĐÚNG}: Gang chứa 2\%--5\% C; thép chứa dưới 2\% C.
\end{itemize}""")}
\end{{ex}}

\begin{{ex}}
Nguyên tố nhóm IA và IIA trong bảng tuần hoàn là những kim loại có tính khử mạnh. Hợp chất của các kim loại này có nhiều ứng dụng trong thực tiễn.
\choiceTF
{{{T("Kim loại nhóm IA có bán kính nguyên tử lớn, cấu trúc mạng tinh thể kém đặc khít nên khối lượng riêng nhỏ")}}}
{{{T("Nhiệt độ nóng chảy, khối lượng riêng và độ cứng của kim loại nhóm IIA cao hơn so với kim loại nhóm IA cùng chu kì")}}}
{{{T(r"Hợp chất sodium hydrogencarbonate (\ce{NaHCO3}) được sử dụng làm bột nở do dễ phân hủy thành khí và hơi tạo ra các lỗ xốp trong bánh")}}}
{{Ion \ce{{Ba^{{2+}}}} trong dung dịch thường được nhận biết bằng ion \ce{{SO4^{{2-}}}}. Dung dịch X chứa $0,25\text{{ mol}}$ \ce{{BaCl2}} tác dụng hoàn toàn với $200\text{{ mL}}$ dung dịch \ce{{H2SO4}} $1\text{{M}}$ tạo ra $58,25\text{{g}}$ kết tủa}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item a) \textbf{ĐÚNG}: Kim loại kiềm nhóm IA có bán kính nguyên tử lớn nhất chu kì, mạng lập phương tâm khối kém đặc khít (68\%) nên khối lượng riêng nhỏ.
\item b) \textbf{ĐÚNG}: So với nhóm IA cùng chu kì, kim loại nhóm IIA có bán kính nhỏ hơn và 2 electron hóa trị nên liên kết kim loại bền hơn $\Rightarrow$ $t_{\text{nc}}$, khối lượng riêng và độ cứng đều cao hơn.
\item c) \textbf{ĐÚNG}: $\ce{2NaHCO3 ->[t^\circ] Na2CO3 + CO2 ^ + H2O ^}$ tạo khí và hơi làm bánh nở xốp.
\item d) \textbf{SAI}: $n_{\ce{Ba^{2+}}} = 0,25\text{ mol}$; $n_{\ce{SO4^{2-}}} = 0,2 \times 1 = 0,20\text{ mol} \Rightarrow$ \ce{SO4^{2-}} hết, $n_{\ce{BaSO4}} = 0,20\text{ mol} \Rightarrow m_{\ce{BaSO4}} = 0,20 \times 233 = \mathbf{46,6\text{ g}} \neq 58,25\text{ g}$.
\end{itemize}""")}
\end{{ex}}

\vspace{{6pt}}
\setcounter{{ex}}{{0}}
\noindent
{{\color{{mainGreen}}\textbf{{PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (2,0 điểm).}}}}\\
\textit{{\small Thí sinh trả lời từ câu 1 đến câu 4.}}
\vspace{{2pt}}

\begin{{ex}}
Kim loại chuyển tiếp dãy thứ nhất gồm các nguyên tố từ Sc (Scandium) đến Cu (Copper) có đặc điểm:
\begin{{enumerate}}[label=(\arabic*),leftmargin=22pt,itemsep=1pt]
\item Cấu hình electron nguyên tử có dạng $[\text{{Ar}}]3\text{{d}}^{{1\to 5}}4\text{{s}}^{{1\to 2}}$.
\item Đa số các kim loại dãy này có nhiều trạng thái oxi hóa khác nhau.
\item Các kim loại chuyển tiếp dãy thứ nhất có nhiệt độ nóng chảy, khối lượng riêng, độ cứng cao hơn kim loại nhóm IA và nhóm IIA trong cùng chu kì.
\item Trong dung dịch, ion kim loại chuyển tiếp dãy thứ nhất thường có màu.
\end{{enumerate}}
Có bao nhiêu phát biểu đúng?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Phát biểu (1) \textbf{sai} vì cấu hình electron nguyên tử kim loại chuyển tiếp dãy thứ nhất có dạng $[\text{Ar}]3\text{d}^{1\to 10}4\text{s}^{1\to 2}$. Các phát biểu (2), (3), (4) đều \textbf{đúng}.\\
\textbf{Đáp án: 3}""")}
\end{{ex}}

\begin{{ex}}
Nhỏ từ từ $V$ lít dung dịch \ce{{NaOH}} $0,01\text{{M}}$ vào dung dịch A chứa $0,02\text{{ mol}}$ \ce{{CuCl2}} và $0,015\text{{ mol}}$ \ce{{FeCl3}}. Khi phản ứng kết thúc thu được kết tủa B gồm \ce{{Cu(OH)2}} và \ce{{Fe(OH)3}}. Tính giá trị của $V$ cần dùng để thu được lượng kết tủa B lớn nhất?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""$\ce{Cu^{2+} + 2OH^- -> Cu(OH)2 v}$;\quad $\ce{Fe^{3+} + 3OH^- -> Fe(OH)3 v}$.\\
Tổng $n_{\ce{NaOH}} = n_{\ce{OH^-}} = 2 \times 0,02 + 3 \times 0,015 = 0,085\text{ mol} \Rightarrow V = \dfrac{0,085}{0,01} = \mathbf{8,5\text{ lít}}$.\\
\textbf{Đáp án: 8,5}""")}
\end{{ex}}

\begin{{ex}}
Cho giá trị thế điện cực chuẩn của một số cặp oxi hóa -- khử:
$E^\circ_{{\ce{{Fe^{{2+}}/Fe}}}} = -0,44\text{{V}}$;\quad $E^\circ_{{\ce{{Zn^{{2+}}/Zn}}}} = -0,76\text{{V}}$;\quad $E^\circ_{{\ce{{Cu^{{2+}}/Cu}}}} = 0,34\text{{V}}$;\quad $E^\circ_{{\ce{{Ag^+/Ag}}}} = 0,80\text{{V}}$.
Dung dịch X chứa các ion sau: \ce{{Zn^{{2+}}}}; \ce{{Cu^{{2+}}}}; \ce{{Ag^+}}; \ce{{NO3^-}}. Có bao nhiêu ion có thể oxi hóa được kim loại \ce{{Fe}}?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""Các ion kim loại có $E^\circ > E^\circ_{\ce{Fe^{2+}/Fe}} = -0,44\text{ V}$ mới oxi hóa được Fe, gồm \textbf{\ce{Cu^{2+}}} ($+0,34\text{ V}$) và \textbf{\ce{Ag^+}} ($+0,80\text{ V}$).\\
Ion \ce{Zn^{2+}} ($-0,76\text{ V} < -0,44\text{ V}$) và ion \ce{NO3^-} (trong môi trường trung tính không có \ce{H^+}) đều không oxi hóa được Fe $\Rightarrow$ Có \textbf{2} ion.\\
\textbf{Đáp án: 2}""")}
\end{{ex}}

\begin{{ex}}
Lượng muối \ce{{NaCl}} tiêu thụ hàng năm trong công nghiệp chiếm hơn 80\% sản lượng muối trên toàn thế giới, tương đương lên đến khoảng 200 triệu tấn. Trong công nghiệp, \ce{{NaCl}} là nguyên liệu ban đầu để sản xuất chlorine và xút, sử dụng trong nhiều ngành công nghiệp bằng cách điện phân dung dịch \ce{{NaCl}} bão hòa có màng ngăn với hiệu điện thế khoảng $3,5\text{{ V}}$. Có các phát biểu sau:
\begin{{enumerate}}[label=(\arabic*),leftmargin=22pt,itemsep=1pt]
\item Ở cathode xảy ra quá trình oxi hóa: $\ce{{2Cl^- -> Cl2 + 2e}}$.
\item Ở anode xảy ra quá trình khử: $\ce{{2H2O + 2e -> H2 + 2OH^-}}$.
\item Phương trình điện phân: $\ce{{2NaCl + 2H2O ->[\text{{đpdd(mn)}}] 2NaOH + H2 + Cl2}}$.
\item Màng ngăn có tác dụng ngăn cực âm và cực dương, do vậy không xảy ra phản ứng giữa \ce{{Cl2}} và \ce{{NaOH}}.
\end{{enumerate}}
Có bao nhiêu phát biểu đúng trong số các phát biểu trên?
\hfill \textbf{{Trả lời:}} \underline{{\hspace{{2.5cm}}}}
{LG(r"""\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item (1) \textbf{Sai}: Ở cathode (cực âm) xảy ra quá trình \textbf{khử} nước: $\ce{2H2O + 2e -> H2 + 2OH^-}$.
\item (2) \textbf{Sai}: Ở anode (cực dương) xảy ra quá trình \textbf{oxi hóa} \ce{Cl^-}: $\ce{2Cl^- -> Cl2 + 2e}$.
\item (3) \textbf{Đúng} và (4) \textbf{Đúng}.
\end{itemize}
$\Rightarrow$ Có 2 phát biểu đúng là (3) và (4).\\
\textbf{Đáp án: 2}""")}
\end{{ex}}

\vspace{{6pt}}
\noindent
{{\color{{mainGreen}}\textbf{{\large B. PHẦN TỰ LUẬN (3,0 điểm)}}}}
\vspace{{3pt}}
"""

    if is_teacher:
        essay = r"""
\textbf{Câu 1 (1,0 điểm).} Có ba dung dịch \ce{NaCl}, \ce{LiCl}, \ce{KCl} đựng trong các lọ bị mất nhãn. Hãy trình bày phương pháp nhận biết các dung dịch trên.

\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{\color{solBlue}Lời giải chi tiết:}\\
Dùng \textbf{phương pháp thử màu ngọn lửa}: nhúng dây platinum sạch lần lượt vào từng mẫu thử rồi đưa lên ngọn lửa đèn khí không màu:
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item Ngọn lửa có màu \textbf{đỏ tía} $\Rightarrow$ dung dịch \textbf{\ce{LiCl}}.
\item Ngọn lửa có màu \textbf{vàng} $\Rightarrow$ dung dịch \textbf{\ce{NaCl}}.
\item Ngọn lửa có màu \textbf{tím nhạt} (tím hoa cà) $\Rightarrow$ dung dịch \textbf{\ce{KCl}}.
\end{itemize}
\end{tcolorbox}

\textbf{Câu 2 (1,0 điểm).} Nung $13,4\text{ gam}$ hỗn hợp 2 muối carbonate của 2 kim loại thuộc nhóm IIA thu được $6,8\text{ gam}$ chất rắn và một chất khí X. Cho toàn bộ X hấp thụ hết vào $200\text{ mL}$ dung dịch \ce{NaOH} $1,0\text{ M}$ thu được dung dịch Y. Tính khối lượng muối trong dung dịch Y?

\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{\color{solBlue}Lời giải chi tiết:}
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item Gọi công thức chung của 2 muối carbonate là \ce{MCO3}. PTHH: $\ce{MCO3 ->[t^\circ] MO + CO2 ^}$ (khí X là \ce{CO2}).
\item Bảo toàn khối lượng: $m_{\ce{CO2}} = 13,4 - 6,8 = 6,6\text{ g} \Rightarrow n_{\ce{CO2}} = \dfrac{6,6}{44} = 0,15\text{ mol}$.
\item $n_{\ce{NaOH}} = 0,2 \times 1,0 = 0,20\text{ mol} \Rightarrow T = \dfrac{n_{\ce{NaOH}}}{n_{\ce{CO2}}} = \dfrac{0,20}{0,15} \approx 1,33 \in (1; 2) \Rightarrow$ tạo 2 muối \ce{Na2CO3} ($x\text{ mol}$) và \ce{NaHCO3} ($y\text{ mol}$):
\[\ce{CO2 + 2NaOH -> Na2CO3 + H2O};\qquad \ce{CO2 + NaOH -> NaHCO3}\]
\item Giải hệ: $\begin{cases} x + y = 0,15 \\ 2x + y = 0,20 \end{cases} \Rightarrow \begin{cases} x = 0,05\text{ mol} \\ y = 0,10\text{ mol} \end{cases}$
\item Khối lượng muối trong dung dịch Y: $m_{\text{muối}} = 0,05 \times 106 + 0,10 \times 84 = \mathbf{13,7\text{ gam}}$.
\end{itemize}
\end{tcolorbox}

\textbf{Câu 3 (1,0 điểm).} Tiến hành thí nghiệm theo các bước sau:\\
\textit{Bước 1:} Dùng pipette hút chính xác $5\text{ mL}$ dung dịch \ce{FeSO4} nồng độ $a\text{ mol/L}$ cho vào bình định mức loại $50\text{ mL}$. Thêm tiếp nước cất và định mức đến vạch, thu được $50\text{ mL}$ dung dịch Y.\\
\textit{Bước 2:} Chuẩn độ $10\text{ mL}$ dung dịch Y trong môi trường \ce{H2SO4} loãng cần vừa đủ $8,8\text{ mL}$ dung dịch \ce{KMnO4} $0,02\text{M}$. Tính giá trị của $a$?

\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]
\textbf{\color{solBlue}Lời giải chi tiết:}
\begin{itemize}[leftmargin=15pt,itemsep=1pt]
\item PTHH: $\ce{10FeSO4 + 2KMnO4 + 8H2SO4 -> 5Fe2(SO4)3 + K2SO4 + 2MnSO4 + 8H2O}$.
\item Số mol \ce{KMnO4} dùng chuẩn độ $10\text{ mL}$ dung dịch Y: $n_{\ce{KMnO4}} = 0,0088 \times 0,02 = 1,76\cdot 10^{-4}\text{ mol}$.
\item Theo PTHH: $n_{\ce{FeSO4}\text{ (trong 10 mL Y)}} = 5\,n_{\ce{KMnO4}} = 8,8\cdot 10^{-4}\text{ mol}$.
\item Số mol \ce{FeSO4} trong $50\text{ mL}$ dung dịch Y (bằng trong $5\text{ mL}$ ban đầu): $n_{\ce{FeSO4}} = 8,8\cdot 10^{-4} \times 5 = 4,4\cdot 10^{-3}\text{ mol}$.
\item Nồng độ ban đầu: $a = \dfrac{4,4\cdot 10^{-3}}{0,005} = \mathbf{0,88\text{ mol/L}}$.
\end{itemize}
\end{tcolorbox}
"""
    else:
        essay = r"""
\textbf{Câu 1 (1,0 điểm).} Có ba dung dịch \ce{NaCl}, \ce{LiCl}, \ce{KCl} đựng trong các lọ bị mất nhãn. Hãy trình bày phương pháp nhận biết các dung dịch trên.

\vspace{2pt}
\textbf{Câu 2 (1,0 điểm).} Nung $13,4\text{ gam}$ hỗn hợp 2 muối carbonate của 2 kim loại thuộc nhóm IIA thu được $6,8\text{ gam}$ chất rắn và một chất khí X. Cho toàn bộ X hấp thụ hết vào $200\text{ mL}$ dung dịch \ce{NaOH} $1,0\text{ M}$ thu được dung dịch Y. Tính khối lượng muối trong dung dịch Y?

\vspace{2pt}
\textbf{Câu 3 (1,0 điểm).} Tiến hành thí nghiệm theo các bước sau:\\
\textit{Bước 1:} Dùng pipette hút chính xác $5\text{ mL}$ dung dịch \ce{FeSO4} nồng độ $a\text{ mol/L}$ cho vào bình định mức loại $50\text{ mL}$. Thêm tiếp nước cất và định mức đến vạch, thu được $50\text{ mL}$ dung dịch Y.\\
\textit{Bước 2:} Chuẩn độ $10\text{ mL}$ dung dịch Y trong môi trường \ce{H2SO4} loãng cần vừa đủ $8,8\text{ mL}$ dung dịch \ce{KMnO4} $0,02\text{M}$. Tính giá trị của $a$?
"""

    ending = r"""
\vspace{4pt}
\begin{center}
\textbf{---------- HẾT ----------}
\end{center}
\noindent{\small\textit{-- Thí sinh không được sử dụng tài liệu. \qquad -- Cán bộ coi kiểm tra không giải thích gì thêm.}}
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
