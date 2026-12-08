# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
HƯỚNG DẪN ÔN TẬP CUỐI HỌC KÌ 1 – NĂM HỌC 2026 – 2027
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 8 (Phần Mở đầu & 3 Phân môn)
Thầy TRẦN VĂN THẠNH - 0777.470.803

Chuẩn 100% Mục 5 GEMINI.md:
- paperwidth=29.7cm, paperheight=16.706cm (16:9 tràn viền không viền đen)
- top=1.0cm, bottom=1.0cm, left=1.2cm, right=1.2cm
- headheight=0pt, headsep=0pt, footskip=0pt, \pagestyle{empty}
- Nền trắng tinh (#FFFFFF), chữ đen tuyền (#000000), font Times New Roman, KHÔNG KHUNG
"""

import os
import sys
import subprocess

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

ROOT_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(ROOT_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_khtn8_ontap_ck1").replace("\\", "/")

BASE_NAME = "Huong_Dan_On_Tap_Cuoi_Ki_1_KHTN_8_TrinhChieu_Tivi_16x9"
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
\vspace*{0.55cm}
{\fontsize{24}{30}\selectfont \textbf{TỔ KHOA HỌC TỰ NHIÊN -- NĂM HỌC 2026 -- 2027}}\\[0.55cm]
{\fontsize{38}{46}\selectfont \textbf{\color{brandGreen}HƯỚNG DẪN ÔN TẬP CUỐI HỌC KÌ I}}\\[0.35cm]
{\fontsize{30}{38}\selectfont \textbf{\color{brandBlue}MÔN: KHOA HỌC TỰ NHIÊN -- LỚP 8}}\\[0.55cm]
{\fontsize{22}{29}\selectfont \textit{Phần Mở đầu \quad | \quad KHTN 1 (Hóa học) \quad | \quad KHTN 2 (Vật lí) \quad | \quad KHTN 3 (Sinh học)}}\\[1.0cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.25cm]
{\fontsize{19}{25}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}
\newpage

% ==============================================================================
% PHẦN MỞ ĐẦU (SLIDE 2 - SLIDE 4)
% ==============================================================================

% SLIDE 2: MỞ ĐẦU CÂU 1 & CÂU 2
\fontsize{24}{32}\selectfont
\textbf{\color{brandGreen}PHẦN MỞ ĐẦU -- BÀI 1: HÓA CHẤT, THIẾT BỊ PHÒNG THÍ NGHIỆM}
\vspace{10pt}

\textbf{Câu 1.} Kí hiệu cảnh báo nào sau đây dùng để chỉ các chất ăn mòn?
\vspace{4pt}
\begin{center}
\includegraphics[width=21.5cm]{__IMG_DIR__/cau1_canh_bao_ABCD.png}
\end{center}

\vspace*{\fill}

\textbf{Câu 2.} Một thí nghiệm cần bộ nguồn điện có hiệu điện thế là $6\text{ V}$ thì có thể sử dụng bao nhiêu pin $2\text{ V}$?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $2$. & \textbf{B.} $3$. & \textbf{C.} $4$. & \textbf{D.} $1$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 3: MỞ ĐẦU CÂU 3 & CÂU 4
\fontsize{25}{34}\selectfont
\textbf{Câu 3.} Ampe kế dùng để làm gì?
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Đo hiệu điện thế. & \textbf{B.} Đo cường độ dòng điện.\\[8pt]
\textbf{C.} Đo chiều dòng điện. & \textbf{D.} Kiểm tra có điện hay không.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 4.} Khi đun nóng hóa chất trong ống nghiệm cần kẹp ống nghiệm bằng kẹp ở khoảng bao nhiêu so với ống nghiệm tính từ miệng ống?
\vspace{10pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $1/2$. & \textbf{B.} $1/4$. & \textbf{C.} $1/6$. & \textbf{D.} $1/3$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 4: MỞ ĐẦU CÂU 5 & CÂU 6
\fontsize{22}{29}\selectfont
\textbf{Câu 5.} Joulemeter là gì?
\vspace{4pt}

\textbf{A.} Thiết bị đo dòng điện, điện áp, công suất và năng lượng điện cung cấp cho mạch điện.\\[3pt]
\textbf{B.} Thiết bị đo điện áp.\\[3pt]
\textbf{C.} Thiết bị đo dòng điện.\\[3pt]
\textbf{D.} Thiết bị đo công suất và năng lượng điện cung cấp cho mạch điện.

\vspace*{\fill}

\begin{minipage}[c]{0.72\linewidth}
\textbf{Câu 6.} Dụng cụ bên phải có tên gọi là gì?\\[8pt]
\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Cốc thủy tinh. & \textbf{B.} Bình nón.\\[6pt]
\textbf{C.} Đèn cồn. & \textbf{D.} Ống đong.
\end{tabularx}
\end{minipage}\hfill
\begin{minipage}[c]{0.22\linewidth}
\centering
\includegraphics[width=3.2cm]{__IMG_DIR__/cau6_coc_thuy_tinh.png}
\end{minipage}
\vspace*{\fill}
\newpage

% ==============================================================================
% PHÂN MÔN KHTN 1: HÓA HỌC (SLIDE 5 - SLIDE 18)
% ==============================================================================

% SLIDE 5: HÓA CÂU 1 & CÂU 2
\fontsize{24}{32}\selectfont
\textbf{\color{brandGreen}PHÂN MÔN KHTN 1: CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)}
\vspace{10pt}

\textbf{Câu 1.} Cho $50\text{ gam}$ \ce{NaOH} khan vào $350\text{ gam}$ dung dịch \ce{NaOH} $20\%$ thu được dung dịch \ce{NaOH} có nồng độ $x\%$. Giá trị $x$ là:
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $10$. & \textbf{B.} $20$. & \textbf{C.} $30$. & \textbf{D.} $40$.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 2.} Trộn $250\text{ mL}$ dung dịch \ce{Ba(OH)2} $2\text{ M}$ với $90\text{ mL}$ dung dịch \ce{Ba(OH)2} $5\text{ M}$. Tính $C_M$ của dung dịch thu được.
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $2{,}09\text{ M}$. & \textbf{B.} $2{,}79\text{ M}$. & \textbf{C.} $3{,}01\text{ M}$. & \textbf{D.} $3{,}12\text{ M}$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 6: HÓA CÂU 3 & CÂU 4
\fontsize{26}{35}\selectfont
\textbf{Câu 3.} Biết tỉ khối của khí A so với khí oxygen là $0{,}5$. Khối lượng mol của khí A là:
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $14$. & \textbf{B.} $26$. & \textbf{C.} $16$. & \textbf{D.} $8$.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 4.} Định luật bảo toàn khối lượng do những nhà khoa học nào tìm ra?
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Lomonosov và Mendeleev. & \textbf{B.} Mendeleev và Lavoisier.\\[8pt]
\textbf{C.} Pasteur và Mendeleev. & \textbf{D.} Lomonosov và Lavoisier.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 7: HÓA CÂU 5
\fontsize{20}{28}\selectfont
\textbf{Câu 5.} Cho sơ đồ phản ứng hóa học dạng chữ:\\[6pt]
\hspace*{0.8cm}Acetic acid $+$ Sodium hydrogencarbonate $\longrightarrow$ Sodium acetate $+$ Carbon dioxide (khí) $+$ Nước\\[8pt]
Áp dụng định luật bảo toàn khối lượng cho sơ đồ trên:
\vspace{10pt}

\textbf{A.} $m_{\text{Acetic acid}} + m_{\text{Sodium hydrogencarbonate}} = m_{\text{Sodium acetate}} - m_{\text{Carbon dioxide}} - m_{\text{Nước}}$\\[8pt]
\textbf{B.} $m_{\text{Acetic acid}} + m_{\text{Sodium hydrogencarbonate}} = m_{\text{Sodium acetate}} - m_{\text{Carbon dioxide}} + m_{\text{Nước}}$\\[8pt]
\textbf{C.} $m_{\text{Acetic acid}} + m_{\text{Sodium hydrogencarbonate}} = m_{\text{Sodium acetate}} + m_{\text{Carbon dioxide}} - m_{\text{Nước}}$\\[8pt]
\textbf{D.} $m_{\text{Acetic acid}} + m_{\text{Sodium hydrogencarbonate}} = m_{\text{Sodium acetate}} + m_{\text{Carbon dioxide}} + m_{\text{Nước}}$
\vspace*{\fill}
\newpage

% SLIDE 8: HÓA CÂU 6
\fontsize{28}{38}\selectfont
\textbf{Câu 6.} Cho biết tỉ lệ giữa các chất tham gia phản ứng trong phương trình sau:\\[12pt]
\begin{center}
\ce{Ba(OH)2 + CuSO4 -> Cu(OH)2 + BaSO4}
\end{center}
\vspace{16pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $1 : 1$. & \textbf{B.} $1 : 2$. & \textbf{C.} $2 : 1$. & \textbf{D.} $2 : 3$.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 9: HÓA CÂU 7 (ĐÚNG - SAI)
\fontsize{23}{31}\selectfont
\textbf{\color{brandGreen}2) Trắc nghiệm khách quan Đúng -- Sai (Hóa học)}
\vspace{8pt}

\textbf{Câu 7.} Nếu cho $15\text{ gam}$ muối A vào cốc chứa $150\text{ gam}$ nước ở $20^\circ\text{C}$ dùng đũa khuấy đều cho đến khi muối A tan hết và thu được dung dịch bão hòa.
\vspace{10pt}

\textbf{a)} Khối lượng nước muối thu được trong cốc là $200\text{ gam}$. \hfill $[\quad]$\\[8pt]
\textbf{b)} Độ tan của muối A ở $20^\circ\text{C}$ là $10\text{ gam}$. \hfill $[\quad]$\\[8pt]
\textbf{c)} Nồng độ phần trăm của dung dịch muối A bão hòa là $14\%$. \hfill $[\quad]$\\[8pt]
\textbf{d)} Khối lượng muối A cần cho vào $120\text{ gam}$ nước ở $20^\circ\text{C}$ để đạt dung dịch bão hòa là $12\text{ gam}$. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 10: HÓA CÂU 8 (ĐÚNG - SAI)
\fontsize{21}{28}\selectfont
\textbf{Câu 8.} Cốc (1) chứa dung dịch sulfuric acid loãng, cốc (2) chứa một viên zinc (kẽm). Cân cả hai cốc thu được khối lượng $a\text{ gam}$. Đổ hết dung dịch cốc (1) vào cốc (2), zinc tác dụng tạo thành zinc sulfate và khí hydrogen. Sau một thời gian đem cân cả hai cốc thu được khối lượng $b\text{ gam}$.
\vspace{10pt}

\textbf{a)} Phương trình dạng chữ: Sulfuric acid $+$ Zinc $\to$ Zinc sulfate $+$ Hydrogen. \hfill $[\quad]$\\[8pt]
\textbf{b)} Mối liên hệ giữa $a$ và $b$ là $a = b$. \hfill $[\quad]$\\[8pt]
\textbf{c)} Phương trình bảo toàn khối lượng: $m_{\text{sulfuric acid}} + m_{\text{zinc}} = m_{\text{zinc sulfate}} + m_{\text{hydrogen}}$. \hfill $[\quad]$\\[8pt]
\textbf{d)} Ta so sánh được giá trị của $a$ nhỏ hơn giá trị của $b$. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 11: HÓA CÂU 9 (TRẢ LỜI NGẮN)
\fontsize{27}{36}\selectfont
\textbf{\color{brandGreen}3) Trắc nghiệm khách quan Trả lời ngắn (Hóa học)}
\vspace{12pt}

\textbf{Câu 9.} Cho phản ứng hóa học giữa \ce{BaCl2} và \ce{Na2SO4}, kết thúc phản ứng tạo ra \ce{BaSO4} và \ce{NaCl}. Biết khối lượng của \ce{BaCl2} và \ce{Na2SO4} đã tham gia phản ứng lần lượt là $20{,}8\text{ gam}$ và $14{,}2\text{ gam}$; khối lượng \ce{BaSO4} tạo thành là $23{,}3\text{ gam}$. Khối lượng \ce{NaCl} tạo thành là bao nhiêu gam?
\vspace{20pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 12: HÓA CÂU 10 (TỰ LUẬN)
\fontsize{26}{35}\selectfont
\textbf{\color{brandGreen}4) Câu hỏi tự luận (Hóa học)}
\vspace{12pt}

\textbf{Câu 10.} Mô tả thí nghiệm kiểm chứng định luật bảo toàn khối lượng:\\[10pt]
\quad + Nêu hóa chất, dụng cụ cần thiết, các bước tiến hành.\\[8pt]
\quad + Nêu hiện tượng, kết quả thí nghiệm và rút ra kết luận về định luật bảo toàn khối lượng.
\vspace*{\fill}
\newpage

% SLIDE 13: HÓA CÂU 11 & CÂU 12 (TỰ LUẬN)
\fontsize{27}{36}\selectfont
\textbf{Câu 11.} Tỉ khối của khí X đối với khí hydrogen bằng $16$. Khí X có khối lượng mol là bao nhiêu $\text{g/mol}$?
\vspace*{\fill}

\textbf{Câu 12.} Cho dãy các chất khí sau đây: \ce{H2S}, \ce{N2}, \ce{H2S}, \ce{H2}, \ce{CO2}. Hỏi có bao nhiêu chất nhẹ hơn không khí?
\vspace*{\fill}
\newpage

% SLIDE 14: HÓA CÂU 13 (TỰ LUẬN)
\fontsize{26}{35}\selectfont
\textbf{Câu 13.}\\[10pt]
\textbf{a/} Viết công thức tính $C\%$. Vận dụng: Tính khối lượng \ce{CuSO4} có trong $30\text{ g}$ dung dịch nồng độ $3\%$.\\[14pt]
\textbf{b/} Viết công thức tính $C_M$. Vận dụng: Tính khối lượng \ce{NaOH} có trong $300\text{ mL}$ dung dịch nồng độ $0{,}15\text{ M}$.
\vspace*{\fill}
\newpage

% SLIDE 15: HÓA CÂU 14 (TỰ LUẬN)
\fontsize{27}{36}\selectfont
\textbf{Câu 14.} Hãy cho biết trong $6{,}022 \times 10^{23}$ phân tử \ce{SO2}:\\[12pt]
\quad \textbf{a/} Có bao nhiêu mol phân tử \ce{SO2}?\\[10pt]
\quad \textbf{b/} Có bao nhiêu gam phân tử \ce{SO2}?\\[10pt]
\quad \textbf{c/} Có bao nhiêu lít phân tử \ce{SO2} ở đkc (ở $25^\circ\text{C}$ và $1\text{ bar}$)?
\vspace*{\fill}
\newpage

% SLIDE 16: HÓA CÂU 15 (TỰ LUẬN)
\fontsize{28}{38}\selectfont
\textbf{Câu 15.} Trình bày cách pha chế $350\text{ mL}$ dung dịch \ce{Na2CO3} $0{,}2\text{ M}$ với các dụng cụ và hóa chất có sẵn.
\vspace*{\fill}
\newpage

% SLIDE 17: HÓA CÂU 16 (CÂN BẰNG PTHH)
\fontsize{24}{33}\selectfont
\textbf{Câu 16.} Cân bằng các phương trình hóa học sau:
\vspace{16pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
1) \ce{Fe(OH)3 -> Fe2O3 + H2O} & 2) \ce{FeS + O2 -> Fe2O3 + SO2}\\[18pt]
3) \ce{C2H5OH + O2 -> CO2 + H2O} & 4) \ce{C2H2 + O2 -> CO2 + H2O}\\[18pt]
5) \ce{Al(OH)3 + HCl -> AlCl3 + H2O} & 6) \ce{NaOH + H2SO4 -> Na2SO4 + H2O}
\end{tabularx}
\vspace*{\fill}
\newpage

% ==============================================================================
% PHÂN MÔN KHTN 2: VẬT LÍ (SLIDE 18 - SLIDE 24)
% ==============================================================================

% SLIDE 18: VẬT LÍ CÂU 1 & CÂU 2
\fontsize{24}{32}\selectfont
\textbf{\color{brandGreen}PHÂN MÔN KHTN 2: NĂNG LƯỢNG (VẬT LÍ)}
\vspace{10pt}

\textbf{Câu 1.} Một vật rắn được làm từ kim loại có khối lượng $m = 540\text{ g}$ và thể tích $V = 200\text{ cm}^3$. Khối lượng riêng của kim loại làm nên vật là:
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $2{,}7\text{ g/cm}^3$. & \textbf{B.} $0{,}37\text{ g/cm}^3$. & \textbf{C.} $108\text{ g/cm}^3$. & \textbf{D.} $740\text{ g/cm}^3$.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 2.} Một vật càng ở sâu trong lòng chất lỏng thì:
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Áp suất chất lỏng tác dụng lên vật càng nhỏ. & \textbf{B.} Áp suất chất lỏng không thay đổi.\\[6pt]
\textbf{C.} Áp suất chất lỏng tác dụng lên vật càng lớn. & \textbf{D.} Không chịu áp suất chất lỏng.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 19: VẬT LÍ CÂU 3 & CÂU 4
\fontsize{24}{32}\selectfont
\textbf{Câu 3.} Phát biểu nào sau đây đúng khi nói về sự truyền áp suất trong chất lỏng?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Áp suất chỉ truyền theo phương thẳng đứng. & \textbf{B.} Áp suất truyền nguyên vẹn theo mọi hướng.\\[6pt]
\textbf{C.} Áp suất truyền giảm dần theo chiều sâu. & \textbf{D.} Áp suất chỉ truyền theo một hướng xác định.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 4.} Áp suất khí quyển là áp suất do:
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Nước trong khí quyển gây ra. & \textbf{B.} Không khí bao quanh Trái Đất tác dụng lên mọi vật.\\[6pt]
\textbf{C.} Trái Đất tác dụng lên không khí. & \textbf{D.} Gió tạo ra.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 20: VẬT LÍ CÂU 5 & CÂU 6
\fontsize{25}{34}\selectfont
\textbf{Câu 5.} Khi đi máy bay, lúc máy bay cất cánh hoặc hạ cánh ta thường thấy ù tai vì:
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Tai bị nhiễm lạnh. & \textbf{B.} Do tiếng động của động cơ.\\[6pt]
\textbf{C.} Áp suất không khí thay đổi đột ngột. & \textbf{D.} Do rung lắc của máy bay.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 6.} Một vật ở trong lòng chất lỏng chịu tác dụng của những lực nào?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Lực đẩy Archimedes. & \textbf{B.} Lực đẩy Archimedes và lực ma sát.\\[6pt]
\textbf{C.} Trọng lực. & \textbf{D.} Trọng lực và lực đẩy Archimedes.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 21: VẬT LÍ CÂU 7 & CÂU 8
\fontsize{26}{35}\selectfont
\textbf{Câu 7.} Công thức tính lực đẩy Archimedes là:
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X X X@{}}
\textbf{A.} $F_A = DV$. & \textbf{B.} $F_A = P_{\text{vật}}$. & \textbf{C.} $F_A = dV$. & \textbf{D.} $F_A = dh$.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 8.} Lực đẩy Archimedes có hướng:
\vspace{8pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Nằm ngang, từ trái sang phải. & \textbf{B.} Thẳng đứng, chiều từ trên xuống.\\[8pt]
\textbf{C.} Thẳng đứng, chiều từ dưới lên. & \textbf{D.} Nằm ngang, từ phải sang trái.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 22: VẬT LÍ CÂU 9 & CÂU 10
\fontsize{24}{33}\selectfont
\textbf{Câu 9.} Moment lực đặc trưng cho:
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Tác dụng làm biến dạng của lực. & \textbf{B.} Tác dụng làm chuyển động thẳng của lực.\\[6pt]
\textbf{C.} Tác dụng làm quay của lực. & \textbf{D.} Trọng lượng của vật.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 10.} Trong các trường hợp sau, trường hợp nào tạo ra moment lực lớn nhất đối với cùng một trục quay?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Lực nhỏ, tác dụng gần trục quay. & \textbf{B.} Lực lớn, tác dụng gần trục quay.\\[6pt]
\textbf{C.} Lực nhỏ, tác dụng xa trục quay. & \textbf{D.} Lực lớn, tác dụng xa trục quay.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 23: VẬT LÍ CÂU 11 (TRẢ LỜI NGẮN)
\fontsize{28}{38}\selectfont
\textbf{Câu 11.} Một bình kín chứa đầy chất lỏng được gắn hai pít-tông. Khi tác dụng một lực lên pít-tông nhỏ gây ra một độ tăng áp suất là $500\text{ Pa}$. Theo nguyên lí Pascal, độ tăng áp suất truyền tới pít-tông lớn bằng bao nhiêu $\text{Pa}$?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 24: VẬT LÍ CÂU 12 (TRẢ LỜI NGẮN)
\fontsize{24}{32}\selectfont
\textbf{Câu 12.} Cho các phát biểu sau:\\[8pt]
(1) Áp suất tác dụng vào chất lỏng được truyền đi nguyên vẹn theo mọi hướng.\\[5pt]
(2) Áp suất chất lỏng chỉ tác dụng lên đáy bình chứa.\\[5pt]
(3) Tiếng ``lục cục'' trong tai khi đi thang máy cao tầng lên xuống nhanh là do áp suất không khí thay đổi đột ngột.\\[5pt]
(4) Áp suất khí quyển chỉ tác dụng theo phương thẳng đứng từ trên xuống.\\[10pt]
Có bao nhiêu phát biểu đúng?
\vspace{14pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% PHÂN MÔN KHTN 3: SINH HỌC (SLIDE 25 - SLIDE 30)
% ==============================================================================

% SLIDE 25: SINH CÂU 1 & CÂU 2
\fontsize{21}{28}\selectfont
\textbf{\color{brandGreen}PHÂN MÔN KHTN 3: VẬT SỐNG (SINH HỌC)}
\vspace{6pt}

\textbf{Câu 1.} Việc xác định chính xác nhóm máu của người cho và người nhận trước khi truyền máu có vai trò quan trọng nhất là gì?\\[3pt]
\textbf{A.} Đảm bảo lượng máu truyền vào cơ thể người nhận đạt tốc độ nhanh nhất.\\
\textbf{B.} Tránh hiện tượng hồng cầu người cho bị kết dính bởi kháng thể trong huyết tương người nhận.\\
\textbf{C.} Giúp cơ thể người nhận tăng cường sản sinh thêm nhiều tế bào bạch cầu.\\
\textbf{D.} Giảm chi phí xét nghiệm và bảo quản máu tại các cơ sở y tế.

\vspace*{\fill}

\textbf{Câu 2.} Để bảo vệ phổi và tăng hiệu quả hô hấp, chúng ta cần lưu ý điều nào sau đây?\\[3pt]
\textbf{A.} Đeo khẩu trang khi tiếp xúc với khói bụi hay môi trường có nhiều hóa chất độc hại.\\
\textbf{B.} Thường xuyên luyện tập thể dục thể thao, bao gồm cả luyện thở.\\
\textbf{C.} Nói không với thuốc lá. \qquad \textbf{D.} Tất cả các phương án còn lại.
\vspace*{\fill}
\newpage

% SLIDE 26: SINH CÂU 3 & CÂU 4
\fontsize{22}{29}\selectfont
\textbf{Câu 3.} Cấu tạo của hệ bài tiết nước tiểu bao gồm:\\[4pt]
\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Thận và ống đái. & \textbf{B.} Thận, ống dẫn nước tiểu, bóng đái.\\[4pt]
\textbf{C.} Thận, ống dẫn nước tiểu, bóng đái, ống đái. & \textbf{D.} Thận, ống dẫn nước tiểu, bóng đái, ống đái, phổi, da.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 4.} Kết quả xét nghiệm máu lúc đói của một người cho thấy nồng độ Glucose là $8{,}4\text{ mmol/L}$ (bình thường: $3{,}9 - 6{,}4\text{ mmol/L}$) và Uric acid là $320\ \mu\text{mol/L}$ (bình thường: $210 - 420\ \mu\text{mol/L}$). Nhận định nào sau đây đúng?\\[4pt]
\textbf{A.} Người này có nguy cơ cao mắc bệnh Gout.\\
\textbf{B.} Người này có dấu hiệu mắc bệnh tiểu đường (đái tháo đường).\\
\textbf{C.} Người này đang bị hạ đường huyết nghiêm trọng.\\
\textbf{D.} Các chỉ số sinh hóa máu của người này đều bình thường.
\vspace*{\fill}
\newpage

% SLIDE 27: SINH CÂU 5 (kèm Sơ đồ truyền máu minh họa ôn nhanh)
\fontsize{25}{34}\selectfont
\begin{minipage}[t]{0.60\linewidth}
\textbf{Câu 5.} Cấu tạo bộ phận thần kinh trung ương ở người gồm:\\[12pt]
\textbf{A.} Não bộ và dây thần kinh.\\[10pt]
\textbf{B.} Não bộ và tủy sống.\\[10pt]
\textbf{C.} Não bộ và hạch thần kinh.\\[10pt]
\textbf{D.} Dây thần kinh và hạch thần kinh.
\end{minipage}\hfill
\begin{minipage}[t]{0.36\linewidth}
\vspace{0.3cm}
\centering
\includegraphics[width=\linewidth]{__IMG_DIR__/so_do_truyen_mau.png}
\end{minipage}
\vspace*{\fill}
\newpage

% SLIDE 28: SINH ĐÚNG - SAI
\fontsize{22}{30}\selectfont
\textbf{\color{brandGreen}2. Trắc nghiệm khách quan Đúng -- Sai (Sinh học)}
\vspace{8pt}

Trong các phát biểu sau đây, phát biểu nào đúng, phát biểu nào sai về hệ thần kinh và các giác quan ở người?
\vspace{10pt}

\textbf{a.} Bộ phận trung ương của hệ thần kinh gồm não bộ và dây thần kinh. \hfill $[\quad]$\\[8pt]
\textbf{b.} Môi trường trong suốt của cầu mắt bao gồm thủy dịch, thể thủy tinh và dịch thủy tinh. \hfill $[\quad]$\\[8pt]
\textbf{c.} Tai ngoài gồm vành tai và ống tai ngoài, có chức năng hứng sóng âm và hướng sóng âm truyền tới màng nhĩ. \hfill $[\quad]$\\[8pt]
\textbf{d.} Người bị tật cận thị chỉ nhìn rõ các vật ở xa, không nhìn rõ các vật ở gần và cần đeo kính hội tụ để khắc phục. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 29: SINH TỰ LUẬN
\fontsize{26}{36}\selectfont
\textbf{\color{brandGreen}3. Trả lời câu hỏi (Tự luận Sinh học)}
\vspace{14pt}

\textbf{a.} Bằng kiến thức về cơ quan thị giác, em hãy giải thích nguyên nhân gây cận thị khi ngồi học cúi sát mắt vào vở trong thời gian dài?\\[16pt]
\textbf{b.} Đề xuất $4$ biện pháp cụ thể để phòng tránh cận thị học đường.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 30: BẢNG ĐÁP ÁN TỔNG HỢP (1/2 - MỞ ĐẦU & HÓA HỌC)
% ==============================================================================
\fontsize{18}{24}\selectfont
\begin{center}
\textbf{\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- ÔN TẬP CUỐI KÌ I KHTN 8 (1/2)}
\end{center}
\vspace{4pt}

\begin{minipage}[t]{0.47\linewidth}
\textbf{\color{brandBlue}1. PHẦN MỞ ĐẦU (Câu 1 -- 6):}\\[4pt]
\centering
\renewcommand{\arraystretch}{1.18}
\begin{tabular}{|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} \\
\hline
\textbf{ĐA} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}D} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}A} \\
\hline
\end{tabular}
\end{minipage}\hfill
\begin{minipage}[t]{0.49\linewidth}
\textbf{\color{brandBlue}2. HÓA HỌC -- TN nhiều lựa chọn (1 -- 6):}\\[4pt]
\centering
\renewcommand{\arraystretch}{1.18}
\begin{tabular}{|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} \\
\hline
\textbf{ĐA} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}D} & \textbf{\color{brandRed}D} & \textbf{\color{brandRed}A} \\
\hline
\end{tabular}
\end{minipage}
\vspace{10pt}

\textbf{\color{brandBlue}3. HÓA HỌC -- Đúng/Sai, Trả lời ngắn \& Tự luận:}\\[4pt]
-- \textbf{Câu 7 (Đ/S):} a) Sai \quad b) \textbf{\color{brandRed}Đúng} \quad c) Sai \quad d) \textbf{\color{brandRed}Đúng}. \qquad \textbf{Câu 8 (Đ/S):} a) \textbf{\color{brandRed}Đúng} \quad b) Sai \quad c) \textbf{\color{brandRed}Đúng} \quad d) Sai.\\[4pt]
-- \textbf{Câu 9 (Trả lời ngắn):} $\mathbf{11{,}7\text{ gam }\ce{NaCl}}$. \qquad \textbf{Câu 11:} $M_X = \mathbf{32\text{ g/mol}}$. \qquad \textbf{Câu 12:} \textbf{\color{brandRed}2 khí} (\ce{N2, H2}).\\[4pt]
-- \textbf{Câu 13:} a) $\mathbf{0{,}9\text{ g }\ce{CuSO4}}$; \quad b) $\mathbf{1{,}8\text{ g }\ce{NaOH}}$. \qquad \textbf{Câu 14:} $\mathbf{1\text{ mol}}$ / $\mathbf{64\text{ g}}$ / $\mathbf{24{,}79\text{ lít}}$. \qquad \textbf{Câu 15:} Cân $\mathbf{7{,}42\text{ g }\ce{Na2CO3}}$.\\[4pt]
-- \textbf{Câu 16 (Hệ số cân bằng):} (1) $2,1,3$; \quad (2) $4,7,2,4$; \quad (3) $1,3,2,3$; \quad (4) $2,5,4,2$; \quad (5) $1,3,1,3$; \quad (6) $2,1,1,2$.
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 31: BẢNG ĐÁP ÁN TỔNG HỢP (2/2 - VẬT LÍ & SINH HỌC)
% ==============================================================================
\fontsize{19}{25}\selectfont
\begin{center}
\textbf{\color{brandGreen}BẢNG ĐÁP ÁN TỔNG HỢP -- ÔN TẬP CUỐI KÌ I KHTN 8 (2/2)}
\end{center}
\vspace{4pt}

\textbf{\color{brandBlue}4. PHÂN MÔN KHTN 2 -- VẬT LÍ (Câu 1 -- Câu 12):}\\[4pt]
\begin{center}
\renewcommand{\arraystretch}{1.18}
\begin{tabular}{|c|c|c|c|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} & \textbf{8} & \textbf{9} & \textbf{10} \\
\hline
\textbf{ĐA} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}D} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}D} \\
\hline
\end{tabular}
\end{center}
\vspace{3pt}
-- \textbf{Trả lời ngắn:} Câu 11: \textbf{\color{brandRed}$500\text{ Pa}$}; \qquad Câu 12: \textbf{\color{brandRed}$2$ phát biểu đúng} (ý 1 và ý 3).

\vspace{12pt}

\textbf{\color{brandBlue}5. PHÂN MÔN KHTN 3 -- SINH HỌC:}\\[4pt]
\begin{center}
\renewcommand{\arraystretch}{1.18}
\begin{tabular}{|c|c|c|c|c|c|}
\hline
\textbf{Câu (TN)} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} \\
\hline
\textbf{Đáp án} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}D} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} \\
\hline
\end{tabular}
\qquad
\begin{tabular}{|c|c|c|c|c|}
\hline
\textbf{Đúng / Sai} & \textbf{a.} & \textbf{b.} & \textbf{c.} & \textbf{d.} \\
\hline
\textbf{Đáp án} & Sai & \textbf{\color{brandRed}Đúng} & \textbf{\color{brandRed}Đúng} & Sai \\
\hline
\end{tabular}
\end{center}
\vspace{4pt}
-- \textbf{Tự luận:} a) Thể thủy tinh phồng quá mức mất đàn hồi $\Rightarrow$ ảnh vật ở xa hội tụ \textbf{trước màng lưới}; b) Ngồi thẳng cách $30\text{--}35\text{ cm}$, đủ sáng, nghỉ mắt 20--20--20, bổ sung vitamin A \& khám mắt định kì.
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

for ext in [".aux", ".log", ".out", ".toc"]:
    p = os.path.join(OUT_DIR, BASE_NAME + ext)
    if os.path.exists(p):
        os.remove(p)

print(f"[OK] Compiled PDF successfully: {PDF_PATH}")
