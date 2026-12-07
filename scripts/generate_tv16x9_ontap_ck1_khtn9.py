# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – KHTN 9 (ĐỦ 3 PHÂN MÔN: HÓA HỌC – VẬT LÍ – SINH HỌC)
Thầy TRẦN VĂN THẠNH - 0777.470.803

Chuẩn 100% Mục 5 GEMINI.md:
- paperwidth=29.7cm, paperheight=16.706cm (16:9 widescreen tràn viền)
- top=1.0cm, bottom=1.0cm, left=1.2cm, right=1.2cm
- headheight=0pt, headsep=0pt, footskip=0pt, \pagestyle{empty}
- Nền trắng tinh (#FFFFFF), chữ đen tuyền (#000000), Times New Roman, KHÔNG DÙNG KHUNG
"""

import os
import sys
import subprocess

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
BASE_NAME = "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_9_TrinhChieu_Tivi_16x9"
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

% ==============================================================================
% SLIDE 1: TRANG TIÊU ĐỀ
% ==============================================================================
\begin{center}
\vspace*{0.6cm}
{\fontsize{24}{30}\selectfont \textbf{TỔ KHOA HỌC TỰ NHIÊN -- NĂM HỌC 2026 -- 2027}}\\[0.55cm]
{\fontsize{38}{46}\selectfont \textbf{\color{brandGreen}HƯỚNG DẪN ÔN TẬP CUỐI HỌC KÌ I}}\\[0.35cm]
{\fontsize{30}{38}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 9}}\\[0.55cm]
{\fontsize{23}{30}\selectfont \textit{Phân môn: Hóa học (Chất và sự biến đổi chất) \quad | \quad Vật lí (Năng lượng) \quad | \quad Sinh học (Vật sống)}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{19}{25}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}
\newpage

% ==============================================================================
% PHẦN A: HÓA HỌC (SLIDE 2 - SLIDE 13)
% ==============================================================================

% SLIDE 2: HÓA CÂU 1 & CÂU 2
\fontsize{23}{30}\selectfont
\textbf{\color{brandGreen}A. KHTN -- CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)}
\vspace{10pt}

\textbf{Câu 1.} Điện kế trong thí nghiệm điện từ dùng để làm gì?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Đo hiệu điện thế. & \textbf{B.} Phát hiện dòng điện.\\[6pt]
\textbf{C.} Đo cường độ ánh sáng. & \textbf{D.} Đo nhiệt độ.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 2.} Kim loại có những tính chất vật lí chung nào sau đây?
\vspace{6pt}

\textbf{A.} Tính dẻo, tính dẫn điện, nhiệt độ nóng chảy cao.\\[4pt]
\textbf{B.} Tính dẻo, tính dẫn nhiệt, rất cứng.\\[4pt]
\textbf{C.} Tính dẻo, tính dẫn điện, tính dẫn nhiệt và tính ánh kim.\\[4pt]
\textbf{D.} Tính dẻo, có ánh kim, dẫn điện kém.
\vspace*{\fill}
\newpage

% SLIDE 3: HÓA CÂU 3 & CÂU 4
\fontsize{23}{30}\selectfont
\textbf{Câu 3.} Cho dây sắt (iron) quấn hình lò xo (đã được nung nóng đỏ) vào lọ đựng khí chlorine. Hiện tượng xảy ra là
\vspace{6pt}

\textbf{A.} Sắt cháy tạo thành khói trắng dày đặc bám vào thành bình.\\[4pt]
\textbf{B.} Không thấy hiện tượng phản ứng.\\[4pt]
\textbf{C.} Sắt cháy sáng tạo thành khói màu nâu đỏ.\\[4pt]
\textbf{D.} Sắt cháy sáng tạo thành khói màu đen.

\vspace*{\fill}

\textbf{Câu 4.} Dãy kim loại nào sau đây được sắp xếp theo chiều hoạt động hóa học tăng dần?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} \ce{K, Mg, Cu, Al, Zn}. & \textbf{B.} \ce{Fe, Cu, K, Mg, Al}.\\[6pt]
\textbf{C.} \ce{Ag, Cu, Fe, Al, K}. & \textbf{D.} \ce{Fe, K, Mg, Cu, Na}.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 4: HÓA CÂU 5 & CÂU 6
\fontsize{28}{37}\selectfont
\textbf{Câu 5.} Kim loại nào sau đây dùng làm sạch dung dịch \ce{Cu(NO3)2} có lẫn \ce{AgNO3}?
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} \ce{Fe}. & \textbf{B.} \ce{Cu}. & \textbf{C.} \ce{K}. & \textbf{D.} \ce{Ag}.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 6.} Gang và thép là hợp kim của
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} nhôm với đồng. & \textbf{B.} sắt với carbon.\\[10pt]
\textbf{C.} carbon với silicon. & \textbf{D.} sắt với nhôm.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 5: HÓA CÂU 7 & CÂU 8
\fontsize{28}{37}\selectfont
\textbf{Câu 7.} Kim loại nào sau đây được điều chế bằng phương pháp điện phân nóng chảy?
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} \ce{Cu} và \ce{Fe}. & \textbf{B.} \ce{Ag} và \ce{Hg}. & \textbf{C.} \ce{Na} và \ce{Al}. & \textbf{D.} \ce{Fe} và \ce{K}.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 8.} Loại than nào sau đây có tính hấp phụ cao, được dùng để khử mùi?
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Than hoạt tính. & \textbf{B.} Than cốc.\\[10pt]
\textbf{C.} Than chì. & \textbf{D.} Than đá.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 6: HÓA CÂU 9 & CÂU 10
\fontsize{26}{34}\selectfont
\textbf{Câu 9.} Dãy các hợp chất nào sau đây là hợp chất hữu cơ?
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} \ce{CH4, C2H6, CO}. & \textbf{B.} \ce{C6H6, CH4, C2H5OH}.\\[8pt]
\textbf{C.} \ce{CH4, C2H2, CO2}. & \textbf{D.} \ce{C2H2, C2H6O, BaCO3}.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 10.} Cho các công thức phân tử sau: \ce{CH4}, \ce{C2H2}, \ce{C3H8}, \ce{C2H5OH}, \ce{C4H10}, \ce{C5H8}. Có bao nhiêu chất là alkane?
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $2$. & \textbf{B.} $3$. & \textbf{C.} $4$. & \textbf{D.} $5$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 7: HÓA CÂU 11 & CÂU 12
\fontsize{28}{37}\selectfont
\textbf{Câu 11.} Số công thức cấu tạo của \ce{C4H10} là:
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $1$. & \textbf{B.} $2$. & \textbf{C.} $3$. & \textbf{D.} $4$.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 12.} Alkane \ce{CH3-CH2-CH2-CH3} có tên gọi là
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} methane. & \textbf{B.} ethane. & \textbf{C.} propane. & \textbf{D.} butane.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 8: HÓA CÂU 13 (ĐÚNG - SAI)
\fontsize{25}{34}\selectfont
\textbf{\color{brandGreen}Phần 2: Trắc nghiệm khách quan ``Đúng -- Sai''}
\vspace{10pt}

\textbf{Câu 13.} Cho các nhận định sau, hãy xác định các nhận định đúng/sai:
\vspace{12pt}

\textbf{a.} \ce{Fe} tác dụng với nước ở nhiệt độ thường giải phóng khí hydrogen. \hfill $[\quad]$\\[10pt]
\textbf{b.} Kim loại \ce{Mg} hoạt động hóa học mạnh hơn \ce{Na}. \hfill $[\quad]$\\[10pt]
\textbf{c.} Kim loại \ce{Au, Zn, Ag} không tan trong dung dịch \ce{HCl}. \hfill $[\quad]$\\[10pt]
\textbf{d.} Kim loại \ce{Al} hoạt động hóa học mạnh hơn \ce{Cu} nên có thể đẩy \ce{Cu} ra khỏi dung dịch muối. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 9: HÓA CÂU 14 (TRẢ LỜI NGẮN)
\fontsize{29}{38}\selectfont
\textbf{\color{brandGreen}Phần 3: Trắc nghiệm khách quan ``Trả lời ngắn''}
\vspace{14pt}

\textbf{Câu 14.} Cho các cặp chất sau: \ce{Cu} và \ce{HCl}; \ce{Fe} và \ce{AgNO3}; \ce{Zn} và \ce{Pb(NO3)2}; \ce{Fe} và \ce{MgSO4}; \ce{Al} và \ce{HCl}. Có bao nhiêu cặp chất xảy ra phản ứng?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 10: HÓA CÂU 15 (TRẢ LỜI NGẮN)
\fontsize{29}{38}\selectfont
\textbf{Câu 15.} Cho các chất sau: \ce{CH4}, \ce{C2H5OH}, \ce{CH3COOH}, \ce{CO2}, \ce{NaHCO3}, \ce{NaCN}, \ce{C6H12O6}, \ce{CCl4}. Số chất thuộc dẫn xuất hydrocarbon là bao nhiêu?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 11: HÓA CÂU 16 (TỰ LUẬN)
\fontsize{29}{38}\selectfont
\textbf{\color{brandGreen}Phần 4: Tự luận (Hóa học)}
\vspace{14pt}

\textbf{Câu 16.} Hãy viết tất cả công thức cấu tạo thu gọn của các chất có công thức phân tử sau:
\vspace{16pt}
\begin{center}
\ce{C5H12}, \qquad \ce{C2H4}, \qquad \ce{C2H6O}.
\end{center}
\vspace*{\fill}
\newpage

% SLIDE 12: HÓA CÂU 17 (TỰ LUẬN)
\fontsize{29}{38}\selectfont
\textbf{Câu 17.} Đốt cháy hoàn toàn $12{,}395$ lít khí methane. Thể tích khí carbon dioxide tạo thành là bao nhiêu? \textit{(Biết thể tích các khí đều được đo ở điều kiện chuẩn).}
\vspace*{\fill}
\newpage

% SLIDE 13: HÓA CÂU 18 (TỰ LUẬN)
\fontsize{28}{37}\selectfont
\textbf{Câu 18.} Phân tử hợp chất hữu cơ A có hai nguyên tố. Khi đốt cháy $3$ gam chất A thu được $5{,}4$ gam \ce{H2O}. Hãy xác định công thức phân tử và công thức cấu tạo của A, biết khối lượng mol của A là $30\text{ g/mol}$ ($\text{C}=12$; $\text{H}=1$; $\text{O}=16$).
\vspace*{\fill}
\newpage

% ==============================================================================
% PHẦN B: VẬT LÍ (SLIDE 14 - SLIDE 23)
% ==============================================================================

% SLIDE 14: VẬT LÍ CÂU 1 & CÂU 2
\fontsize{24}{32}\selectfont
\textbf{\color{brandGreen}B. KHTN -- NĂNG LƯỢNG (VẬT LÍ)}
\vspace{10pt}

\textbf{Câu 1.} Một vật có khối lượng $m$ đang chuyển động với vận tốc $v$ thì động năng của nó là
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $W_{\text{đ}} = mv^2$ & \textbf{B.} $W_{\text{đ}} = vm^2$ & \textbf{C.} $W_{\text{đ}} = \dfrac{1}{2}mv^2$ & \textbf{D.} $W_{\text{đ}} = \dfrac{1}{2}vm^2$
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 2.} Một học sinh thả rơi hòn đá nặng $500\text{ g}$ từ sân thượng của tòa nhà cao $4{,}5\text{ m}$. Chọn mốc tính thế năng tại mặt đất thì thế năng trọng trường của hòn đá là
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $22{,}5\text{ J}$. & \textbf{B.} $225\text{ J}$. & \textbf{C.} $9\text{ J}$. & \textbf{D.} $0{,}9\text{ J}$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 15: VẬT LÍ CÂU 3 & CÂU 4
\fontsize{24}{32}\selectfont
\textbf{Câu 3.} Một thùng hàng được kéo trượt trên mặt sàn bằng phẳng bởi một lực kéo $F$ có phương nằm ngang và độ lớn không đổi $20\text{ N}$. Khi thùng hàng dịch chuyển một đoạn $3{,}5\text{ m}$ thì công thực hiện bởi lực kéo $F$ có độ lớn là
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $7\text{ J}$. & \textbf{B.} $0{,}7\text{ J}$. & \textbf{C.} $70\text{ J}$. & \textbf{D.} $0{,}375\text{ J}$.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 4.} Khi tia sáng truyền từ môi trường (1) có chiết suất $n_1$ sang môi trường (2) có chiết suất $n_2$ với góc tới $i$ thì góc khúc xạ là $r$. Chọn biểu thức đúng
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $n_1\sin r = n_2\sin i$. & \textbf{B.} $n_1\sin i = n_2\sin r$. & \textbf{C.} $n_1\cos r = n_2\cos i$. & \textbf{D.} $n_1\tan r = n_2\tan i$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 16: VẬT LÍ CÂU 5
\fontsize{25}{33}\selectfont
\textbf{Câu 5.} Trường hợp nào sau đây có công cơ học? Chọn đáp án đúng nhất.
\vspace{12pt}

\textbf{A.} Khi có lực tác dụng vào vật.\\[8pt]
\textbf{B.} Khi có lực tác dụng vào vật và vật chuyển động theo phương vuông góc với phương của lực.\\[8pt]
\textbf{C.} Khi có lực tác dụng vào vật và vật chuyển động theo phương không vuông góc với phương của lực.\\[8pt]
\textbf{D.} Khi có lực tác dụng vào vật nhưng vật vẫn đứng yên.
\vspace*{\fill}
\newpage

% SLIDE 17: VẬT LÍ CÂU 6 & CÂU 7
\fontsize{22}{29}\selectfont
\textbf{Câu 6.} Phát biểu nào sau đây là nội dung của định luật khúc xạ ánh sáng?
\vspace{6pt}

\textbf{A.} Tia khúc xạ nằm trong mặt phẳng tới và ở bên kia pháp tuyến so với tia sáng tới.\\[3pt]
\textbf{B.} Góc khúc xạ bao giờ cũng khác $0$.\\[3pt]
\textbf{C.} Góc tới tăng bao nhiêu lần thì góc khúc xạ tăng bấy nhiêu lần.\\[3pt]
\textbf{D.} Góc tới luôn luôn lớn hơn góc khúc xạ.

\vspace*{\fill}

\textbf{Câu 7.} Một tia sáng truyền từ không khí đến bề mặt của một khối chất rắn trong suốt dưới góc tới $50^\circ$ thì tia khúc xạ bị lệch $18^\circ$ so với tia tới. Tính chiết suất của khối chất rắn.
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $1{,}45$. & \textbf{B.} $1{,}32$. & \textbf{C.} $1{,}33$. & \textbf{D.} $1{,}55$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 18: VẬT LÍ PHẦN B (ĐÚNG - SAI)
\fontsize{22}{30}\selectfont
\textbf{\color{brandGreen}B. Câu trắc nghiệm đúng sai (Vật lí)}
\vspace{8pt}

\textbf{Câu 1.} Một bạn học sinh quan sát được cầu vồng sau cơn mưa giông và có các phát biểu sau:
\vspace{10pt}

\textbf{a)} Cầu vồng là hiện tượng tán sắc của ánh sáng từ Mặt Trời khi ánh sáng Mặt Trời khúc xạ và phản xạ qua các giọt nước mưa. \hfill $[\quad]$\\[8pt]
\textbf{b)} Các giọt nước mưa trong không khí đóng vai trò như lăng kính, phân tích ánh sáng Mặt Trời. \hfill $[\quad]$\\[8pt]
\textbf{c)} Ánh sáng Mặt Trời là ánh sáng màu, có nhiều màu sắc sặc sỡ do vậy có thể nhìn thấy cầu vồng nhiều màu sắc. \hfill $[\quad]$\\[8pt]
\textbf{d)} Vì bầu trời có màu xanh đặc biệt vào ban ngày nên ta mới có thể quan sát được cầu vồng. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 19: VẬT LÍ PHẦN C (TRẢ LỜI NGẮN)
\fontsize{30}{40}\selectfont
\textbf{\color{brandGreen}C. Câu trắc nghiệm trả lời ngắn (Vật lí)}
\vspace{16pt}

\textbf{Câu 1.} Tính góc tới hạn phản xạ toàn phần khi ánh sáng truyền từ nước sang không khí. Biết chiết suất của nước là $4/3$ \textit{(làm tròn đến hàng đơn vị)}.
\vspace{26pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 20: VẬT LÍ TỰ LUẬN CÂU 1
\fontsize{26}{35}\selectfont
\textbf{\color{brandGreen}D. Câu hỏi tự luận (Vật lí)}
\vspace{12pt}

\textbf{Câu 1.}\\[8pt]
\textbf{a)} Điều kiện xảy ra phản xạ toàn phần?\\[10pt]
\textbf{b)} Tia sáng đi từ thủy tinh có chiết suất $1{,}5$ đến mặt phân cách của nước có chiết suất $4/3$. Hãy tìm điều kiện của góc tới để không có tia khúc xạ vào trong nước.
\vspace*{\fill}
\newpage

% SLIDE 21: VẬT LÍ TỰ LUẬN CÂU 2
\fontsize{26}{35}\selectfont
\textbf{Câu 2.} Một chất lỏng có chiết suất $1{,}36$.\\[12pt]
\textbf{a)} Xác định tốc độ lan truyền ánh sáng trong chất lỏng này.\\[10pt]
\textbf{b)} Một tia sáng truyền từ không khí tới bề mặt phẳng lặng của chất lỏng này dưới góc tới $40^\circ$. Xác định góc lệch giữa tia khúc xạ trong chất lỏng này và tia tới.
\vspace*{\fill}
\newpage

% SLIDE 22: VẬT LÍ TỰ LUẬN CÂU 3
\fontsize{25}{34}\selectfont
\textbf{Câu 3.} Một thấu kính phân kì có tiêu cự $20\text{ cm}$. Một vật sáng $AB$ có độ cao $8\text{ cm}$ được đặt trước thấu kính, vuông góc với trục chính, $A$ nằm trên trục chính, cách thấu kính một đoạn $20\text{ cm}$, với tỉ lệ tùy chọn, vẽ ảnh $A'B'$ của $AB$ được tạo bởi thấu kính. Từ sơ đồ tỉ lệ xác định:\\[10pt]
\quad \textbf{a)} khoảng cách từ ảnh đến thấu kính.\\[8pt]
\quad \textbf{b)} độ cao của ảnh.
\vspace*{\fill}
\newpage

% SLIDE 23: VẬT LÍ TỰ LUẬN CÂU 4
\fontsize{25}{34}\selectfont
\textbf{Câu 4.} Một thấu kính hội tụ có tiêu cự $5\text{ cm}$. Một vật sáng $AB$ có độ cao $2\text{ cm}$ được đặt trước thấu kính, vuông góc với trục chính, $A$ nằm trên trục chính, cách thấu kính một đoạn $4\text{ cm}$, với tỉ lệ tùy chọn, vẽ ảnh $A'B'$ của $AB$ được tạo bởi thấu kính. Từ sơ đồ tỉ lệ xác định:\\[10pt]
\quad \textbf{a)} khoảng cách từ ảnh đến thấu kính.\\[8pt]
\quad \textbf{b)} độ cao của ảnh.
\vspace*{\fill}
\newpage

% ==============================================================================
% PHẦN C: SINH HỌC (SLIDE 24 - SLIDE 28)
% ==============================================================================

% SLIDE 24: SINH CÂU 1 & CÂU 2
\fontsize{26}{35}\selectfont
\textbf{\color{brandGreen}C. KHTN -- VẬT SỐNG (SINH HỌC)}
\vspace{12pt}

\textbf{Câu 1.} Tên gọi đầy đủ của phân tử DNA là
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} deoxyribonucleic acid. & \textbf{B.} ribonucleic acid.\\[8pt]
\textbf{C.} nucleotide. & \textbf{D.} nucleic acid.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 2.} Loại nucleotide nào chỉ có trong phân tử RNA mà không có trong phân tử DNA?
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} Adenine & \textbf{B.} Guanine & \textbf{C.} Uracil & \textbf{D.} Thymine
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 25: SINH CÂU 3 & CÂU 4
\fontsize{27}{36}\selectfont
\textbf{Câu 3.} Bốn loại đơn phân cấu tạo DNA có kí hiệu là
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} A, U, G, C. & \textbf{B.} A, T, G, C. & \textbf{C.} A, D, R, T. & \textbf{D.} U, R, D, C.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 4.} Sự thay đổi một hoặc một số cặp nucleotide của cấu trúc gene gọi là
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} phiên mã. & \textbf{B.} đột biến gene.\\[10pt]
\textbf{C.} đột biến nhiễm sắc thể. & \textbf{D.} tái bản DNA.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 26: SINH CÂU 5 (TỰ LUẬN)
\fontsize{27}{36}\selectfont
\textbf{Câu 5.} Một gene có trình tự các nucleotide như sau:\\[12pt]
\hspace*{1.2cm}\texttt{5'- ATGGCTAGCCGGAAATTG -3'}\\[6pt]
\hspace*{1.2cm}\texttt{3'- TACCGATCGGCCTTTAAC -5'}\\[14pt]
Hãy xác định trình tự nucleotide của phân tử mRNA được sinh ra từ gene trên biết chiều phiên mã là chiều $3' \to 5'$.
\vspace*{\fill}
\newpage

% SLIDE 27: SINH CÂU 6 (ĐÚNG - SAI)
\fontsize{24}{32}\selectfont
\textbf{Câu 6.} Khi nói về khái niệm và đặc điểm của quá trình dịch mã, mỗi nhận định sau đây là Đúng hay Sai?
\vspace{14pt}

\textbf{a)} Dịch mã là quá trình tổng hợp chuỗi polipeptide dựa trên trình tự nucleotide của mRNA. \hfill $[\quad]$\\[10pt]
\textbf{b)} Ở sinh vật nhân thực, quá trình dịch mã chỉ diễn ra trong nhân tế bào. \hfill $[\quad]$\\[10pt]
\textbf{c)} Ribosome trượt trên phân tử mRNA theo chiều $5' \to 3'$. \hfill $[\quad]$\\[10pt]
\textbf{d)} Nhiều ribosome cùng trượt trên một phân tử mRNA (polysome) giúp tăng hiệu suất tổng hợp protein. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 28: SINH CÂU 7 (ĐÚNG - SAI)
\fontsize{22}{30}\selectfont
\textbf{Câu 7.} Xét các nhận định sau Đúng hay Sai về quá trình phiên mã:
\vspace{10pt}

\textbf{a)} Phiên mã là quá trình tổng hợp phân tử RNA dựa trên trình tự nucleotide của gene. \hfill $[\quad]$\\[8pt]
\textbf{b)} Cả hai mạch đơn của phân tử DNA đều được dùng làm khuôn trong quá trình phiên mã. \hfill $[\quad]$\\[8pt]
\textbf{c)} Enzyme RNA polymerase tham gia xúc tác quá trình phiên mã. \hfill $[\quad]$\\[8pt]
\textbf{d)} Trong quá trình phiên mã, nucleotide loại G của môi trường liên kết bổ sung với A trên mạch khuôn của DNA. \hfill $[\quad]$\\[8pt]
\textbf{e)} Phiên mã là quá trình tổng hợp trực tiếp chuỗi polypeptide. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 29: BẢNG ĐÁP ÁN TỔNG HỢP (HÓA HỌC & VẬT LÍ)
% ==============================================================================
\fontsize{17.5}{23}\selectfont
\begin{center}
\textbf{\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- ÔN TẬP CUỐI KÌ I KHTN 9 (1/2)}
\end{center}
\vspace{2pt}

\textbf{\color{brandBlue}A. PHÂN MÔN HÓA HỌC (Chất và sự biến đổi chất):}\\[3pt]
\begin{center}
\renewcommand{\arraystretch}{1.15}
\begin{tabular}{|c|c|c|c|c|c|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} & \textbf{8} & \textbf{9} & \textbf{10} & \textbf{11} & \textbf{12} \\
\hline
\textbf{ĐA} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}D} \\
\hline
\end{tabular}
\end{center}
\vspace{2pt}
-- \textbf{Câu 13 (Đ/S):} a) Sai \quad b) Sai \quad c) Sai \quad d) \textbf{\color{brandRed}Đúng}. \qquad \textbf{Trả lời ngắn:} Câu 14: \textbf{\color{brandRed}3}; \quad Câu 15: \textbf{\color{brandRed}4}.\\
-- \textbf{Tự luận:} Câu 16: \ce{C5H12} (3 CTCT), \ce{C2H4} (1), \ce{C2H6O} (2); \quad Câu 17: $\mathbf{12{,}395\text{ lít }\ce{CO2}}$; \quad Câu 18: \textbf{\color{brandRed}\ce{C2H6}} (\ce{CH3-CH3}).

\vspace{8pt}

\textbf{\color{brandBlue}B. PHÂN MÔN VẬT LÍ (Năng lượng):}\\[3pt]
\begin{center}
\renewcommand{\arraystretch}{1.15}
\begin{tabular}{|c|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} \\
\hline
\textbf{ĐA} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}A} \\
\hline
\end{tabular}
\end{center}
\vspace{2pt}
-- \textbf{Phần B (Đ/S):} a) \textbf{\color{brandRed}Đúng} \quad b) \textbf{\color{brandRed}Đúng} \quad c) Sai \quad d) Sai. \qquad \textbf{Phần C (Trả lời ngắn):} \textbf{\color{brandRed}$49^\circ$}.\\
-- \textbf{Tự luận:} Câu 1b: $\mathbf{i \ge 62{,}73^\circ}$; \quad Câu 2: $v \approx \mathbf{2{,}206\times 10^8\text{ m/s}}$, $D \approx \mathbf{11{,}79^\circ}$;\\
\hspace*{2.1cm}Câu 3 (TKPK): $\mathbf{OA'=10\text{ cm},\ A'B'=4\text{ cm}}$; \quad Câu 4 (TKHT): $\mathbf{OA'=20\text{ cm},\ A'B'=10\text{ cm}}$.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 30: BẢNG ĐÁP ÁN TỔNG HỢP (SINH HỌC)
% ==============================================================================
\fontsize{20}{26}\selectfont
\begin{center}
\textbf{\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- PHÂN MÔN SINH HỌC (2/2)}
\end{center}
\vspace{4pt}

\textbf{\color{brandBlue}1. Trắc nghiệm nhiều lựa chọn (Câu 1 -- Câu 4):}\\[4pt]
\begin{center}
\renewcommand{\arraystretch}{1.18}
\begin{tabular}{|>{\centering\arraybackslash}p{2.8cm}|>{\centering\arraybackslash}p{2.2cm}|>{\centering\arraybackslash}p{2.2cm}|>{\centering\arraybackslash}p{2.2cm}|>{\centering\arraybackslash}p{2.2cm}|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} \\
\hline
\textbf{Đáp án} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} \\
\hline
\end{tabular}
\end{center}
\vspace{8pt}

\textbf{\color{brandBlue}2. Câu 5 (Trình tự mRNA tạo thành):} \quad \textbf{\color{brandRed}\texttt{5'- AUGGCUAGCCGGAAAUUG -3'}}
\vspace{10pt}

\textbf{\color{brandBlue}3. Trắc nghiệm Đúng / Sai (Câu 6 -- Câu 7):}\\[4pt]
\begin{center}
\renewcommand{\arraystretch}{1.18}
\begin{tabular}{|>{\centering\arraybackslash}p{2.6cm}|>{\centering\arraybackslash}p{2.4cm}|>{\centering\arraybackslash}p{2.4cm}|>{\centering\arraybackslash}p{2.4cm}|>{\centering\arraybackslash}p{2.4cm}|>{\centering\arraybackslash}p{2.4cm}|}
\hline
\textbf{Câu} & \textbf{a)} & \textbf{b)} & \textbf{c)} & \textbf{d)} & \textbf{e)} \\
\hline
\textbf{Câu 6} & \textbf{\color{brandRed}Đúng} & Sai & \textbf{\color{brandRed}Đúng} & \textbf{\color{brandRed}Đúng} & -- \\
\hline
\textbf{Câu 7} & \textbf{\color{brandRed}Đúng} & Sai & \textbf{\color{brandRed}Đúng} & Sai & Sai \\
\hline
\end{tabular}
\end{center}
\vspace*{\fill}

\end{document}
"""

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

for ext in [".aux", ".log", ".out", ".toc"]:
    p = os.path.join(OUT_DIR, BASE_NAME + ext)
    if os.path.exists(p):
        os.remove(p)

print(f"[OK] Compiled PDF successfully: {PDF_PATH}")
