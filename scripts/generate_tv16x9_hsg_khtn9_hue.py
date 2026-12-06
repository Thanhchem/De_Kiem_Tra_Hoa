# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
KỲ THI CHỌN HỌC SINH GIỎI THÀNH PHỐ THCS - TP HUẾ 2025 - 2026
Môn: KHOA HỌC TỰ NHIÊN - Mã đề thi: 1203
Thầy TRẦN VĂN THẠNH - 0777.470.803

Chuẩn 100% Mục 5 trong GEMINI.md:
- Tỉ lệ 16:9 Widescreen: paperwidth=29.7cm, paperheight=16.706cm
- Căn lề: top=1.0cm, bottom=1.0cm, left=1.2cm, right=1.2cm
- Loại bỏ Header/Footer: headheight=0pt, headsep=0pt, footskip=0pt, \pagestyle{empty}
- Nền trắng tinh (#FFFFFF), chữ đen tuyền (#000000), font Times New Roman
- TUYỆT ĐỐI KHÔNG DÙNG KHUNG (no tcolorbox / no boxes)
"""

import os
import sys
import subprocess

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_khtn9_hue").replace("\\", "/")

BASE_NAME = "De_Thi_HSG_KHTN9_TPHue_2025_2026_TrinhChieu_Tivi_16x9"
TEX_PATH = os.path.join(OUT_DIR, BASE_NAME + ".tex")
PDF_PATH = os.path.join(OUT_DIR, BASE_NAME + ".pdf")

latex_code = r"""\documentclass{article}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
\usepackage[version=4]{mhchem}
\usepackage{tabularx}
\usepackage{array}
\usepackage{booktabs}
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

% Bảng màu chuẩn
\definecolor{brandGreen}{RGB}{46, 125, 50}
\definecolor{brandRed}{RGB}{211, 47, 47}
\definecolor{brandBlue}{RGB}{21, 101, 192}

\begin{document}
\selectlanguage{vietnamese}

% ==============================================================================
% SLIDE 1: TRANG TIÊU ĐỀ
% ==============================================================================
\begin{center}
\vspace*{0.5cm}
{\fontsize{22}{28}\selectfont \textbf{UBND THÀNH PHỐ HUẾ -- SỞ GIÁO DỤC VÀ ĐÀO TẠO}}\\[0.5cm]
{\fontsize{36}{44}\selectfont \textbf{\color{brandGreen}KỲ THI CHỌN HỌC SINH GIỎI THÀNH PHỐ}}\\[0.35cm]
{\fontsize{28}{36}\selectfont \textbf{TRUNG HỌC CƠ SỞ -- NĂM HỌC 2025 -- 2026}}\\[0.55cm]
{\fontsize{26}{34}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN} \quad | \quad \textbf{MÃ ĐỀ: 1203}}\\[0.35cm]
{\fontsize{22}{28}\selectfont \textit{Thời gian làm bài: 120 phút (không kể thời gian giao đề)}}\\[0.95cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{19}{25}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}
\newpage

% ==============================================================================
% SLIDE 2: PHẦN I - CÂU 1
% ==============================================================================
\fontsize{22}{29}\selectfont
\textbf{\color{brandGreen}I. PHẦN CHUNG -- PHẦN I. Trắc nghiệm nhiều phương án lựa chọn}
\vspace{8pt}

\textbf{Câu 1.} Cho các phát biểu sau:\\[5pt]
(a) Trong công nghiệp, aluminium được điều chế bằng cách nhiệt phân aluminium oxide.\\[3pt]
(b) Nước vôi trong là dung dịch calcium hydroxide.\\[3pt]
(c) Sodium hydrogencarbonate (\ce{NaHCO3}) được dùng làm bột nở, thuốc giảm đau dạ dày.\\[3pt]
(d) Trong dãy các kim loại aluminium, copper, gold (\ce{Au}) thì copper là kim loại có tính dẫn điện tốt nhất.\\[6pt]
Số phát biểu đúng là
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $4$. & \textbf{B.} $1$. & \textbf{C.} $3$. & \textbf{D.} $2$.
\end{tabularx}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 3: PHẦN I - CÂU 2
% ==============================================================================
\fontsize{25}{33}\selectfont
\textbf{Câu 2.} Cho các phát biểu sau:\\[8pt]
(a) Khí methane có trong thành phần của khí bùn ao, khí mỏ dầu, khí thiên nhiên.\\[5pt]
(b) Thủy phân hoàn toàn tinh bột và saccharose trong môi trường acid chỉ sinh ra glucose.\\[5pt]
(c) Trong thành phần của xăng sinh học E5 có ethanol.\\[5pt]
(d) Chất béo là triester của glycerol với các acid.\\[10pt]
Số phát biểu đúng là
\vspace{12pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $3$. & \textbf{B.} $2$. & \textbf{C.} $4$. & \textbf{D.} $1$.
\end{tabularx}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 4: PHẦN I - CÂU 3 (2 cột: chữ trái, đồ thị phải)
% ==============================================================================
\fontsize{24}{32}\selectfont
\begin{minipage}[t]{0.64\linewidth}
\textbf{Câu 3.} Chuyển động của một vật trên trục $Ox$ được mô tả bằng đồ thị phụ thuộc quãng đường $s$ theo thời gian $t$ như hình vẽ bên. Trong những khoảng thời gian nào, vật chuyển động thẳng đều?\\[12pt]
\textbf{A.} Trong khoảng thời gian từ $0$ đến $t_1$ và từ $t_1$ đến $t_2$.\\[8pt]
\textbf{B.} Trong khoảng thời gian từ $t_1$ đến $t_3$.\\[8pt]
\textbf{C.} Trong khoảng thời gian từ $0$ đến $t_1$ và từ $t_2$ đến $t_3$.\\[8pt]
\textbf{D.} Trong khoảng thời gian từ $t_1$ đến $t_2$.
\end{minipage}\hfill
\begin{minipage}[t]{0.33\linewidth}
\vspace{0.8cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau3_dothi_st.png}
\end{minipage}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 5: PHẦN I - CÂU 4
% ==============================================================================
\fontsize{28}{37}\selectfont
\textbf{Câu 4.} Dạng đột biến gene nào sau đây khi xảy ra có thể làm thay đổi số liên kết hydrogen nhưng không làm thay đổi số lượng nucleotide của gene?
\vspace{18pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Đảo vị trí một số cặp nucleotide. & \textbf{B.} Thêm một cặp nucleotide.\\[14pt]
\textbf{C.} Mất một cặp nucleotide. & \textbf{D.} Thay thế một cặp nucleotide khác.
\end{tabularx}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 6: PHẦN I - CÂU 5 (2 cột: chữ trái, hình phải)
% ==============================================================================
\fontsize{23}{31}\selectfont
\begin{minipage}[t]{0.65\linewidth}
\textbf{Câu 5.} Nam và Tuấn chơi trò ``điện thoại dây'' bằng hai ống nghe nối với nhau bởi một sợi chỉ bông dài $268\text{ m}$. Khi Tuấn nói một từ, Nam nghe được âm thanh đó hai lần: lần thứ nhất do âm truyền qua sợi chỉ, và một lúc sau nghe lại lần thứ hai do âm truyền qua không khí. Biết rằng tốc độ truyền âm trong không khí là $340\text{ m/s}$ và tốc độ truyền âm trong sợi chỉ là $2\,680\text{ m/s}$. Khoảng thời gian giữa hai lần Nam nghe được từ đó là bao nhiêu?
\end{minipage}\hfill
\begin{minipage}[t]{0.32\linewidth}
\vspace{0.6cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau5_dienthoai.png}
\end{minipage}
\vspace{16pt}

\fontsize{26}{34}\selectfont
\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $1{,}11\text{ s}$. & \textbf{B.} $0{,}79\text{ s}$. & \textbf{C.} $0{,}69\text{ s}$. & \textbf{D.} $1{,}50\text{ s}$.
\end{tabularx}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 7: PHẦN I - CÂU 6 (2 cột: chữ trái, hình NST phải)
% ==============================================================================
\fontsize{25}{33}\selectfont
\begin{minipage}[t]{0.58\linewidth}
\textbf{Câu 6.} Hình bên mô tả số lượng NST ở các tế bào sinh dưỡng A và B của hai cơ thể thuộc một loài sinh vật lưỡng bội. Nếu tế bào A là tế bào của cơ thể bình thường, thì tế bào B thuộc thể đột biến nào sau đây?
\end{minipage}\hfill
\begin{minipage}[t]{0.38\linewidth}
\vspace{0.2cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau6_nst.png}
\end{minipage}
\vspace{20pt}

\fontsize{26}{34}\selectfont
\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Thể ba nhiễm. & \textbf{B.} Thể đa bội.\\[12pt]
\textbf{C.} Thể tam bội. & \textbf{D.} Thể một nhiễm.
\end{tabularx}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 8: PHẦN II - CÂU 1 (Bàn là điện - chia 2 cột hợp lý)
% ==============================================================================
\fontsize{18}{24}\selectfont
\textbf{\color{brandGreen}PHẦN II. Câu trắc nghiệm đúng sai} \quad \textit{(Chọn Đúng hoặc Sai cho mỗi ý a, b, c, d)}
\vspace{6pt}

\begin{minipage}[t]{0.69\linewidth}
\textbf{Câu 1.} Sơ đồ mạch điện hệ thống điều chỉnh nhiệt của bàn là điện như hình bên. Các chốt (1), (2), (3), (4) là tiếp điểm nối thanh dẫn có điện trở không đáng kể. Các chế độ thiết lập như sau:\\[3pt]
+ Vải lụa: nối tắt (3) với (4).\\
+ Vải len: nối tắt (1) với (2), đồng thời nối chung (3) với (4).\\
+ Vải bông: nối tắt (1) với (4) và (1) với (3).\\
+ Vải dày: nối tắt (2) với (4) và (1) với (3).\\[4pt]
Khi cắm vào nguồn $U = 220\text{ V}$, công suất tiêu thụ của bàn là:
\end{minipage}\hfill
\begin{minipage}[t]{0.28\linewidth}
\vspace{0pt}
\centering
\includegraphics[width=0.95\linewidth]{__IMG_DIR__/cau1_p2_mach_ban_la.png}
\end{minipage}
\vspace{8pt}

\fontsize{20}{27}\selectfont
\textbf{a)} Ở chế độ là vải lụa, công suất tiêu thụ của bàn là là $403{,}3\text{ W}$. \hfill $[\quad]$\\[5pt]
\textbf{b)} Ở chế độ là vải len, công suất tiêu thụ của bàn là là $1\,210\text{ W}$. \hfill $[\quad]$\\[5pt]
\textbf{c)} Ở chế độ là vải bông, công suất tiêu thụ của bàn là là $605\text{ W}$. \hfill $[\quad]$\\[5pt]
\textbf{d)} Ở chế độ là vải dày, công suất tiêu thụ của bàn là là $1\,815\text{ W}$. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 9: PHẦN II - CÂU 2
% ==============================================================================
\fontsize{25}{33}\selectfont
\textbf{Câu 2.} Cho ester X có công thức: \ce{CH3COOC2H5}.
\vspace{14pt}

\textbf{a)} Nhiệt độ sôi của X cao hơn so với butane. \hfill $[\quad]$\\[10pt]
\textbf{b)} Phần trăm khối lượng nguyên tố oxygen trong X là $54{,}55\%$. \hfill $[\quad]$\\[10pt]
\textbf{c)} Thủy phân hoàn toàn X trong môi trường acid thu được hai chất Y và Z ($M_Y < M_Z$), từ Y có thể điều chế trực tiếp được Z. \hfill $[\quad]$\\[10pt]
\textbf{d)} Thủy phân hoàn toàn $m$ gam X bằng dung dịch sodium hydroxide, đun nóng thu được $28{,}70$ gam muối. Giá trị của $m$ là $30{,}8$ gam. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 10: PHẦN II - CÂU 3
% ==============================================================================
\fontsize{24}{32}\selectfont
\textbf{Câu 3.} Ở thực vật, xét hai cặp gene A, a và B, b quy định hai tính trạng khác nhau, các allele trội hoàn toàn, các gene phân li độc lập. Khi giao phấn giữa hai cây dị hợp hai cặp gene (P) thu được $\text{F}_1$.
\vspace{14pt}

\textbf{a)} Khi (P) giao phấn thì $\text{F}_1$ có $8$ loại kiểu gene. \hfill $[\quad]$\\[10pt]
\textbf{b)} Các cây chứa hai tính trạng trội ở $\text{F}_1$ có tỉ lệ tối đa là $50\%$. \hfill $[\quad]$\\[10pt]
\textbf{c)} Tỉ lệ kiểu gene dị hợp ở $\text{F}_1$ có tỉ lệ $75\%$. \hfill $[\quad]$\\[10pt]
\textbf{d)} Cho các cây trội hai tính trạng ở $\text{F}_1$ giao phấn ngẫu nhiên có thể thu được $\text{F}_2$ mang hai tính trạng lặn là $1/81$. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 11: PHẦN III - CÂU 1
% ==============================================================================
\fontsize{23}{30}\selectfont
\textbf{\color{brandGreen}PHẦN III. Câu trắc nghiệm trả lời ngắn}
\vspace{8pt}

\textbf{Câu 1.} Một phân tử nucleic acid mạch kép có tỉ lệ từng loại nucleotide của từng mạch được thể hiện ở bảng sau (dấu ``--'' thể hiện chưa xác định số liệu). Biết rằng tổng tỉ lệ $4$ loại nucleotide trên mỗi mạch đơn là $1{,}00$.
\vspace{10pt}

\begin{center}
\begin{tabular}{|c|>{\centering\arraybackslash}p{2.6cm}|>{\centering\arraybackslash}p{2.6cm}|>{\centering\arraybackslash}p{2.6cm}|>{\centering\arraybackslash}p{2.6cm}|}
\hline
 & \textbf{A} & \textbf{T} & \textbf{G} & \textbf{C} \\[4pt]
\hline
\textbf{Mạch 1} & $0{,}28$ & $0{,}12$ & -- & -- \\[4pt]
\hline
\textbf{Mạch 2} & -- & -- & $0{,}38$ & -- \\[4pt]
\hline
\end{tabular}
\end{center}
\vspace{8pt}

Theo lí thuyết, cytosine (C) ở mạch 2 chiếm tỉ lệ bao nhiêu? \textit{(làm tròn đến chữ số hàng phần trăm)}\\[12pt]
\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 12: PHẦN III - CÂU 2
% ==============================================================================
\fontsize{29}{38}\selectfont
\textbf{Câu 2.} Cho dung dịch barium hydroxide đến dư lần lượt vào các dung dịch sau: \ce{NaHCO3}, \ce{AlCl3}, \ce{NaHSO4}, \ce{NH4Cl}, \ce{FeCl3}, \ce{Na2SO4} và \ce{Na3PO4}. Có bao nhiêu trường hợp thu được kết tủa sau khi kết thúc thí nghiệm?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 13: PHẦN III - CÂU 3
% ==============================================================================
\fontsize{29}{38}\selectfont
\textbf{Câu 3.} Đun nóng $54{,}0$ gam dung dịch glucose nồng độ $a\%$ với lượng dư dung dịch silver nitrate trong dung dịch ammonia. Sau khi phản ứng xảy ra hoàn toàn thu được $6{,}48$ gam silver (\ce{Ag}). Giá trị của $a$ là bao nhiêu?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 14: PHẦN III - CÂU 4 (2 cột: chữ trái, hình phải)
% ==============================================================================
\fontsize{22}{30}\selectfont
\begin{minipage}[t]{0.62\linewidth}
\textbf{Câu 4.} Một vật bắt đầu trượt không ma sát từ đầu đỉnh một máng nghiêng. Chọn mốc thế năng tại chân máng nghiêng $B$, bỏ qua mọi lực cản. Tại vị trí thế năng bằng $2$ lần động năng của vật trên máng nghiêng, tốc độ của vật là $240\text{ cm/s}$. Khi vật đến chân của máng nghiêng, vật ngay lập tức đi vào một đoạn đường tròn bán kính $R = 40\text{ cm}$ nằm trong mặt phẳng thẳng đứng và trượt lên trên như hình vẽ bên. Tốc độ của vật tại vị trí $M$ trên đoạn đường tròn khi $\alpha = 30^\circ$ bằng bao nhiêu $\text{m/s}$? \textit{(làm tròn đến chữ số hàng phần trăm)}
\end{minipage}\hfill
\begin{minipage}[t]{0.35\linewidth}
\vspace{0.6cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau4_p3_mang_nghieng.png}
\end{minipage}
\vspace{18pt}

\fontsize{26}{34}\selectfont
\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 15: PHẦN III - CÂU 5 (2 cột: chữ trái, hình phải)
% ==============================================================================
\fontsize{24}{32}\selectfont
\begin{minipage}[t]{0.60\linewidth}
\textbf{Câu 5.} Hình bên là của tế bào một loài động vật đang phân bào bình thường. Một nhóm gồm $10$ tế bào sinh dục sơ khai loài trên tiến hành nguyên phân $4$ lần, các tế bào con tạo ra đều qua vùng chín giảm phân. Tổng số NST môi trường cung cấp cho nhóm tế bào sinh dục sơ khai thực hiện quá trình tạo giao tử là bao nhiêu?
\end{minipage}\hfill
\begin{minipage}[t]{0.36\linewidth}
\vspace{0.3cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau5_p3_te_bao.png}
\end{minipage}
\vspace{20pt}

\fontsize{26}{34}\selectfont
\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 16: PHẦN III - CÂU 6
% ==============================================================================
\fontsize{28}{37}\selectfont
\textbf{Câu 6.} Một hộ gia đình sử dụng $8$ bóng đèn loại $220\text{ V} - 40\text{ W}$. Vào buổi tối, do sụt áp nên hiệu điện thế của mạng điện gia đình chỉ còn $193{,}6\text{ V}$. Năng lượng điện năng mà hộ gia đình này tiêu thụ trong mỗi buổi tối hoạt động liên tục $240$ phút bằng bao nhiêu $\text{kWh}$? \textit{(làm tròn đến chữ số hàng phần trăm)}
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 17: PHẦN II TỰ LUẬN - CÂU 1 (1/2: Đề bài & câu 1.1)
% ==============================================================================
\fontsize{20}{27}\selectfont
\textbf{\color{brandGreen}II. PHẦN NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI (14,0 điểm)}
\vspace{6pt}

\textbf{Câu 1. (2,5 điểm)} Trong giải chạy bán Marathon $21\text{ km}$ do thành phố Huế tổ chức, ban kỹ thuật phân tích mô hình chiến thuật tốc độ của hai vận động viên $A$ và $B$:\\[4pt]
-- \textbf{VĐV $A$} (giảm tốc theo thời gian):\\
\quad + Trong $1/3$ thời gian đầu, chạy với tốc độ $v_A$ (không đổi).\\
\quad + Trong $1/3$ thời gian tiếp theo, tốc độ giảm còn $96\%$ so với ban đầu.\\
\quad + Trong $1/3$ thời gian cuối, tốc độ bé hơn khoảng thời gian trước đó $4\%$.\\[4pt]
-- \textbf{VĐV $B$} (tăng tốc theo quãng đường):\\
\quad + Trên $1/3$ quãng đường đầu, chạy với tốc độ $v_B$ (không đổi).\\
\quad + Trên $1/3$ quãng đường tiếp theo, tốc độ lớn hơn $4\%$ so với $v_B$.\\
\quad + Trên $1/3$ quãng đường cuối, tốc độ lớn hơn $1/3$ quãng đường trước đó $4\%$.\\[4pt]
Hai vận động viên cùng xuất phát và về đích cùng lúc.\\[6pt]
\textbf{1.1.} Tính tỉ số $\dfrac{v_A}{v_B}$.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 18: PHẦN II TỰ LUẬN - CÂU 1 (2/2: Câu 1.2)
% ==============================================================================
\fontsize{26}{35}\selectfont
\textbf{Câu 1 (tiếp theo).}\\[10pt]
\textbf{1.2.} Thực tế, lúc sắp về đích vận động viên $B$ có dừng lại $07$ phút để giúp sơ cứu một vận động viên khác bị thương, nhưng cuối cùng vận động viên $B$ vẫn về đích cùng lúc với vận động viên $A$. Biết tốc độ ban đầu của $A$ là $11{,}75\text{ km/h}$.\\[14pt]
\quad \textbf{a)} Tính $v_B$.\\[12pt]
\quad \textbf{b)} Lúc vận động viên $B$ chạy được một nửa chặng đường, tính khoảng cách của hai vận động viên lúc này.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 19: PHẦN II TỰ LUẬN - CÂU 2 (2 cột: chữ trái, hình + đồ thị phải)
% ==============================================================================
\fontsize{20}{27}\selectfont
\begin{minipage}[t]{0.56\linewidth}
\textbf{Câu 2. (2,5 điểm)} Trong một cốc hình trụ đặt thẳng đứng, hai vật $m_1$ và $m_2$ có dạng hình hộp chữ nhật và có cùng khối lượng riêng được treo bằng các sợi chỉ vào lực kế gắn trên giá đỡ cố định. Ban đầu cốc chưa chứa chất lỏng. Sau đó, rót từ từ chất lỏng vào cốc làm mực chất lỏng tăng dần theo độ cao $h$. Lực kế đo lực căng $T_1$ của sợi chỉ treo vật $m_1$ phụ thuộc vào $h$ như đồ thị hình bên.\\[10pt]
\textbf{a)} Xác định độ cao mực nước trong cốc khi vật $m_2$ vừa ngập trong chất lỏng và vật $m_1$ vừa ngập trong chất lỏng.\\[8pt]
\textbf{b)} Xác định lực căng dây $T_2$ của sợi chỉ treo $m_2$ tại thời điểm chất lỏng vừa ngập vật $m_2$.
\end{minipage}\hfill
\begin{minipage}[t]{0.42\linewidth}
\vspace{0.8cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau2_tl_luc_ke_dothi.png}
\end{minipage}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 20: PHẦN II TỰ LUẬN - CÂU 3
% ==============================================================================
\fontsize{19.5}{26}\selectfont
\textbf{Câu 3. (2,5 điểm)} Làn đường thoát hiểm dài $200\text{ m}$ nằm bên phải đường cao tốc xuống dốc có độ dốc $i = 6\%$. Chọn mốc thế năng tại mặt đường cao tốc ngay trước làn đường thoát hiểm, biết độ dốc $i\ (\%)$ có công thức:
$$i = \frac{h}{d} \times 100\ (\%)$$
trong đó $h$ là chênh lệch độ cao giữa điểm đầu và cuối đoạn đường ($\text{m}$), $d$ là chiều dài đoạn đường theo phương nằm ngang ($\text{m}$).\\[6pt]
Một tài xế có khối lượng $50\text{ kg}$ lái xe ô tô $04$ chỗ khối lượng $1\,450\text{ kg}$ đang xuống dốc thì mất phanh, tài xế rẽ vào làn đường thoát hiểm trên.\\[8pt]
\textbf{a)} Nêu sự chuyển hóa năng lượng khi xe chuyển động từ mặt đường cao tốc lên làn đường thoát hiểm.\\[5pt]
\textbf{b)} Tính cơ năng của ô tô khi bắt đầu chuyển động vào làn đường thoát hiểm với tốc độ $72\text{ km/h}$.\\[5pt]
\textbf{c)} Giả sử xe dừng lại tại làn đường thoát hiểm cách đỉnh làn $50\text{ m}$, hãy tính phần năng lượng chuyển hóa do ma sát trên đoạn đường thoát hiểm.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 21: PHẦN II TỰ LUẬN - CÂU 4.1 (Lăng kính - 2 cột thoáng đẹp!)
% ==============================================================================
\fontsize{25}{34}\selectfont
\begin{minipage}[t]{0.68\linewidth}
\textbf{Câu 4. (2,5 điểm)}\\[10pt]
\textbf{4.1.} Cho lăng kính làm bằng chất có chiết suất $1{,}74$ đặt trong không khí, có tiết diện thẳng là tam giác $ABC$ cân tại $A$, góc chiết quang $A = 36^\circ$.\\[10pt]
Chiếu chùm tia sáng hẹp $SI$ đến mặt bên $AB$ của lăng kính theo phương vuông góc với $AB$ như hình vẽ bên. Hãy vẽ đường truyền của tia sáng qua lăng kính và giải thích cách vẽ.
\end{minipage}\hfill
\begin{minipage}[t]{0.28\linewidth}
\vspace{0.8cm}
\centering
\includegraphics[width=0.95\linewidth]{__IMG_DIR__/cau41_tl_lang_kinh.png}
\end{minipage}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 22: PHẦN II TỰ LUẬN - CÂU 4.2 (Thấu kính)
% ==============================================================================
\fontsize{22}{30}\selectfont
\textbf{Câu 4 (tiếp theo).}\\[6pt]
\textbf{4.2.} Theo thứ tự có $3$ điểm $A, B, C$ nằm trên quang trục chính $xy$ của một thấu kính, biết $AB = 15\text{ cm}$, $AC = 45\text{ cm}$.\\[4pt]
-- Khi đặt điểm sáng tại $A$ thì ta thu được ảnh thật của nó tạo bởi thấu kính ở tại $C$.\\
-- Khi đặt điểm sáng tại $B$ thì ta thu được ảnh ảo của nó tạo bởi thấu kính cũng ở tại $C$.\\[8pt]
\textbf{a)} Đây là thấu kính gì? Hãy xác định vị trí đặt thấu kính, giải thích.\\[6pt]
\textbf{b)} Tính khoảng cách từ thấu kính đến điểm $A$ và tiêu cự của thấu kính.\\[10pt]
\textit{\fontsize{19}{25}\selectfont Cho công thức thấu kính: $\dfrac{1}{f} = \dfrac{1}{d} + \dfrac{1}{d'}$; trong đó $f$ là tiêu cự; $d, d'$ là khoảng cách từ thấu kính đến vật và ảnh ($d' > 0$: ảnh thật, $d' < 0$: ảnh ảo).}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 23: PHẦN II TỰ LUẬN - CÂU 5 (Mạch điện - 2 cột)
% ==============================================================================
\fontsize{20}{27}\selectfont
\begin{minipage}[t]{0.58\linewidth}
\textbf{Câu 5. (3,0 điểm)} Cho mạch điện như hình vẽ bên. Điện trở $R = 50\ \Omega$, ampe kế lí tưởng. Nguồn điện có hiệu điện thế $U_{AB}$ thay đổi được. Các chốt (1) và (2) dùng để cắm dây nối vào mạch. Bỏ qua điện trở các dây dẫn.\\[8pt]
\textbf{a)} Điều chỉnh $U_{AB} = U_1 = 220\text{ V}$: nối một bóng đèn dây tóc có ghi $200\text{ V} - 80\text{ W}$ vào giữa (1) và (2). Tính số chỉ ampe kế; nhận xét độ sáng của bóng đèn lúc này.
\end{minipage}\hfill
\begin{minipage}[t]{0.40\linewidth}
\vspace{0.3cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/cau5_tl_mach_dien.png}
\end{minipage}
\vspace{10pt}

\textbf{b)} Thay bóng đèn ở câu 5a) bằng một hộp $X$ chứa $n$ bóng đèn giống hệt nhau mắc song song. Mỗi bóng ghi $220\text{ V} - 20\text{ W}$. Điều chỉnh nguồn đến $U_{AB} = U_2$ thì các đèn trong hộp $X$ đều sáng bình thường, khi đó công suất tiêu thụ toàn mạch là $460\text{ W}$. Tính giá trị của $U_2$ và $n$.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 24: PHẦN II TỰ LUẬN - CÂU 6 (Phương án thực hành)
% ==============================================================================
\fontsize{26}{35}\selectfont
\textbf{Câu 6. (1,0 điểm)} Cho các dụng cụ: $01$ thước dài tiết diện đều có vạch chia nhỏ nhất đến milimet, $01$ giá đỡ, dây treo nhẹ, $01$ cốc nước đã biết khối lượng riêng $D_n$, $01$ cốc có chất lỏng cần xác định khối lượng riêng $D_x$, $02$ vật rắn khối lượng $m_1, m_2$ khác nhau có thể chìm trong nước và chất lỏng nói trên.\\[18pt]
Hãy trình bày phương án xác định khối lượng riêng của chất lỏng trên.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 25: BẢNG ĐÁP ÁN TỔNG HỢP (PHẦN CHUNG)
% ==============================================================================
\fontsize{21}{27}\selectfont
\begin{center}
\textbf{\color{brandGreen}BẢNG ĐÁP ÁN PHẦN CHUNG (6,0 ĐIỂM)}
\end{center}
\vspace{6pt}

\begin{minipage}[t]{0.48\linewidth}
\textbf{\color{brandBlue}1. PHẦN I (Nhiều lựa chọn):}\\[6pt]
\centering
\renewcommand{\arraystretch}{1.25}
\begin{tabular}{|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} \\
\hline
\textbf{ĐA} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}D} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}A} \\
\hline
\end{tabular}
\end{minipage}\hfill
\begin{minipage}[t]{0.48\linewidth}
\textbf{\color{brandBlue}3. PHẦN III (Trả lời ngắn):}\\[6pt]
\centering
\renewcommand{\arraystretch}{1.25}
\begin{tabular}{|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} \\
\hline
\textbf{ĐS} & \textbf{\color{brandRed}0,22} & \textbf{\color{brandRed}5} & \textbf{\color{brandRed}10} & \textbf{\color{brandRed}4,03} & \textbf{\color{brandRed}1\,860} & \textbf{\color{brandRed}0,99} \\
\hline
\end{tabular}
\end{minipage}

\vspace{18pt}

\textbf{\color{brandBlue}2. PHẦN II (Trắc nghiệm Đúng / Sai):}\\[6pt]
\begin{center}
\renewcommand{\arraystretch}{1.25}
\begin{tabular}{|>{\centering\arraybackslash}p{3.2cm}|>{\centering\arraybackslash}p{3.2cm}|>{\centering\arraybackslash}p{3.2cm}|>{\centering\arraybackslash}p{3.2cm}|>{\centering\arraybackslash}p{3.2cm}|}
\hline
\textbf{Câu} & \textbf{a)} & \textbf{b)} & \textbf{c)} & \textbf{d)} \\
\hline
\textbf{Câu 1} & \textbf{\color{brandRed}Đúng} & Sai & Sai & \textbf{\color{brandRed}Đúng} \\
\hline
\textbf{Câu 2} & \textbf{\color{brandRed}Đúng} & Sai & \textbf{\color{brandRed}Đúng} & \textbf{\color{brandRed}Đúng} \\
\hline
\textbf{Câu 3} & Sai & Sai & \textbf{\color{brandRed}Đúng} & \textbf{\color{brandRed}Đúng} \\
\hline
\end{tabular}
\end{center}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 26: BẢNG ĐÁP ÁN TỔNG HỢP (PHẦN TỰ LUẬN)
% ==============================================================================
\fontsize{19}{26}\selectfont
\begin{center}
\textbf{\color{brandGreen}TÓM TẮT ĐÁP SỐ PHẦN NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI (14,0 ĐIỂM)}
\end{center}
\vspace{6pt}

\textbf{Câu 1 (2,5 đ):} \textbf{1.1)} $\dfrac{v_A}{v_B} \approx \mathbf{1{,}082}$. \quad \textbf{1.2)} a) $v_B \approx \mathbf{11{,}58\text{ km/h}}$; \quad b) $d = \mathbf{115\text{ m}}$.\\[8pt]
\textbf{Câu 2 (2,5 đ):} \textbf{a)} $m_2$ ngập tại $\mathbf{h = 2\text{ cm}}$, $m_1$ ngập tại $\mathbf{h = 4\text{ cm}}$. \quad \textbf{b)} $\mathbf{T_2 = 2\text{ N}}$ ($P_1=4\text{ N}, P_2=8\text{ N}$).\\[8pt]
\textbf{Câu 3 (2,5 đ):} \textbf{a)} Động năng $\to$ Thế năng + Nhiệt năng. \quad \textbf{b)} $\mathbf{W_0 = 300\text{ kJ}}$.\\
\hspace*{3.1cm}\textbf{c)} $\mathbf{\Delta E_{\text{ms}} \approx 165{,}24\text{ kJ}}$ (xấp xỉ góc nhỏ: $\mathbf{165\text{ kJ}}$).\\[8pt]
\textbf{Câu 4 (2,5 đ):} \textbf{4.1)} $i_{\text{gh}} \approx 35{,}08^\circ$, tia ló vuông góc mặt $AC$ (hoặc đáy $BC$ nếu $AI < 0{,}309\,AB$).\\
\hspace*{3.1cm}\textbf{4.2)} Thấu kính hội tụ, $O$ nằm giữa $A$ và $B$, $\mathbf{d_A = 9\text{ cm}}$, $\mathbf{f = 7{,}2\text{ cm}}$.\\[8pt]
\textbf{Câu 5 (3,0 đ):} \textbf{a)} $\mathbf{I_A = 0{,}4\text{ A}}$, đèn sáng bình thường. \quad \textbf{b)} $\mathbf{n = 17}$ bóng, $\mathbf{U_2 = \dfrac{3\,270}{11} \approx 297{,}27\text{ V}}$.\\[8pt]
\textbf{Câu 6 (1,0 đ):} Cân bằng đòn bẩy quanh trọng tâm $O$ kết hợp lực đẩy Ác-si-mét: $\mathbf{D_x = D_n \cdot \dfrac{l_1 - l_1''}{l_1 - l_1'}}$.
\vspace*{\fill}

\end{document}
"""

latex_code = latex_code.replace("__IMG_DIR__", IMG_DIR)
with open(TEX_PATH, "w", encoding="utf-8") as f:
    f.write(latex_code)
print(f"[OK] Wrote LaTeX: {TEX_PATH}")

for run_idx in range(2):
    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", "-output-directory", OUT_DIR, TEX_PATH],
        capture_output=True
    )
    if res.returncode != 0:
        print(f"[ERR] pdflatex pass {run_idx+1} failed!")
        print(res.stdout.decode("latin-1")[-2000:])
        sys.exit(1)

# Dọn file rác (.aux, .log, .out)
for ext in [".aux", ".log", ".out", ".toc"]:
    p = os.path.join(OUT_DIR, BASE_NAME + ext)
    if os.path.exists(p):
        os.remove(p)

print(f"[OK] Compiled PDF successfully: {PDF_PATH}")
