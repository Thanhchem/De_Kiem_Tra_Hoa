# -*- coding: utf-8 -*-
r"""
Script biên dịch file PDF TRÌNH CHIẾU TIVI 65 INCH (16:9 Widescreen)
TRƯỜNG THCS KIM LONG - TỔ KHOA HỌC TỰ NHIÊN
ĐỀ ÔN TẬP MÔN KHTN 2 (LỚP 8) - Chủ đề: Tác dụng làm quay của lực. Đòn bẩy
Thầy TRẦN VĂN THẠNH - 0777.470.803

Tuân thủ 100% QUY CHUẨN MỤC 5 TRONG GEMINI.MD:
- paperwidth=29.7cm, paperheight=16.706cm (16:9 widescreen tràn viền 100%)
- Căn lề: top=1.0cm, bottom=1.0cm, left=1.2cm, right=1.2cm
- Không Header/Footer: headheight=0pt, headsep=0pt, footskip=0pt, \pagestyle{empty}
- Nền trắng tinh, chữ đen tuyền, font Times New Roman, KHÔNG DÙNG KHUNG
- Slide bảng đáp án & hướng dẫn tự luận (kèm hình sơ đồ Câu 3a) ở cuối
"""

import os
import sys
import subprocess

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
BASE_NAME = "De_On_Tap_KHTN8_KimLong_TacDungLamQuay_DonBay"
TEX_PATH = os.path.join(OUT_DIR, f"{BASE_NAME}_TrinhChieu_Tivi_16x9.tex")
PDF_PATH = os.path.join(OUT_DIR, f"{BASE_NAME}_TrinhChieu_Tivi_16x9.pdf")

latex_code = r"""\documentclass{article}
\usepackage[utf8]{inputenc}
\usepackage[vietnamese,english]{babel}
\usepackage{times}
\usepackage{amsmath,amssymb}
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

\definecolor{brandGreen}{RGB}{46, 125, 50}
\definecolor{brandRed}{RGB}{198, 40, 40}
\definecolor{brandBlue}{RGB}{21, 101, 192}

\begin{document}
\selectlanguage{vietnamese}

% ==============================================================================
% SLIDE 1: TRANG TIÊU ĐỀ
% ==============================================================================
\begin{center}
\vspace*{0.8cm}
{\fontsize{24}{30}\selectfont \textbf{TRƯỜNG THCS KIM LONG -- TỔ KHOA HỌC TỰ NHIÊN}}\\[0.7cm]
{\fontsize{36}{44}\selectfont \textbf{\color{brandGreen}ĐỀ ÔN TẬP MÔN KHTN 2 (LỚP 8)}}\\[0.5cm]
{\fontsize{28}{36}\selectfont \textit{Chủ đề: Tác dụng làm quay của lực. Đòn bẩy}}\\[1.1cm]
{\fontsize{22}{28}\selectfont Phần I: Trắc nghiệm nhiều lựa chọn (10 câu) \quad | \quad Phần II: Đúng/Sai (5 câu)}\\[0.25cm]
{\fontsize{22}{28}\selectfont Phần III: Trả lời ngắn (5 câu) \quad | \quad Phần IV: Tự luận (3 câu)}\\[1.3cm]
{\fontsize{24}{30}\selectfont \textbf{\color{brandRed}Thầy TRẦN VĂN THẠNH -- 0777.470.803}}\\[0.3cm]
{\fontsize{19}{25}\selectfont CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad | \quad CS2: 24 Đặng Thái Thân, TP Huế}
\end{center}
\newpage

% ==============================================================================
% PHẦN I: TRẮC NGHIỆM KHÁCH QUAN NHIỀU LỰA CHỌN (2 CÂU / SLIDE)
% ==============================================================================

% SLIDE 2: CÂU 1 & CÂU 2
\fontsize{26}{34}\selectfont
\textbf{Câu 1.} Tác dụng làm quay của lực lên một vật rắn quanh một trục cố định phụ thuộc vào những yếu tố nào?
\vspace{6pt}

\textbf{A.} Độ lớn của lực và khối lượng của vật.\\
\textbf{B.} Độ lớn của lực và khoảng cách từ trục quay đến giá của lực.\\
\textbf{C.} Phương của lực và hình dạng của vật.\\
\textbf{D.} Điểm đặt của lực và vật liệu làm vật.

\vspace*{\fill}

\textbf{Câu 2.} Đại lượng đặc trưng cho tác dụng làm quay của lực được gọi là gì?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Áp suất. & \textbf{B.} Khối lượng riêng.\\[8pt]
\textbf{C.} Moment lực. & \textbf{D.} Lực đẩy Archimedes.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 3: CÂU 3 & CÂU 4
\fontsize{25}{32}\selectfont
\textbf{Câu 3.} Khi mở cánh cửa bản lề, nếu tác dụng một lực có độ lớn không đổi thì trường hợp nào sau đây làm cánh cửa dễ quay nhất?
\vspace{6pt}

\textbf{A.} Đẩy vào vị trí sát bản lề theo phương vuông góc với mặt cửa.\\
\textbf{B.} Đẩy vào tay nắm cửa (xa bản lề nhất) theo phương vuông góc với mặt cửa.\\
\textbf{C.} Đẩy vào giữa cánh cửa theo phương song song với mặt cửa.\\
\textbf{D.} Đẩy vào tay nắm cửa theo phương hướng thẳng vào trục bản lề.

\vspace*{\fill}

\textbf{Câu 4.} Trong các dụng cụ sau đây, dụng cụ nào hoạt động dựa trên nguyên tắc của đòn bẩy?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Nhiệt kế thủy ngân. & \textbf{B.} Cái kéo cắt giấy.\\[8pt]
\textbf{C.} Bình thông nhau. & \textbf{D.} Nam châm điện.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 4: CÂU 5 & CÂU 6
\fontsize{22}{28}\selectfont
\textbf{Câu 5.} Cấu tạo của một đòn bẩy bất kì luôn gồm những bộ phận cơ bản nào?
\vspace{4pt}

\textbf{A.} Điểm tựa $O$, lực tác dụng $F_1$ và trọng lượng $P$.\\
\textbf{B.} Điểm tựa $O$, điểm đặt $O_1$ của lực $F_1$ và điểm đặt $O_2$ của lực $F_2$.\\
\textbf{C.} Trục quay $O$, ròng rọc cố định và dây kéo.\\
\textbf{D.} Mặt phẳng nghiêng, điểm tựa $O$ và vật nặng.

\vspace*{\fill}

\textbf{Câu 6.} Dùng đòn bẩy sẽ được lợi về lực khi nào?
\vspace{4pt}

\textbf{A.} Khoảng cách từ điểm tựa tới điểm tác dụng của lực người lớn hơn khoảng cách từ điểm tựa tới điểm tác dụng của vật ($OO_2 > OO_1$).\\
\textbf{B.} Khoảng cách từ điểm tựa tới điểm tác dụng của lực người nhỏ hơn khoảng cách từ điểm tựa tới điểm tác dụng của vật ($OO_2 < OO_1$).\\
\textbf{C.} Khoảng cách từ điểm tựa tới hai điểm tác dụng lực bằng nhau ($OO_2 = OO_1$).\\
\textbf{D.} Điểm tựa nằm trùng với điểm tác dụng của lực nâng vật.
\vspace*{\fill}
\newpage

% SLIDE 5: CÂU 7 & CÂU 8
\fontsize{25}{32}\selectfont
\textbf{Câu 7.} Dụng cụ nào sau đây là đòn bẩy cho lợi về đường đi nhưng thiệt về lực?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Xà beng bẩy đá. & \textbf{B.} Kìm cộng lực cắt sắt.\\[8pt]
\textbf{C.} Đũa gắp thức ăn. & \textbf{D.} Xe rùa chở cát.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 8.} Một người thợ dùng cờ-lê để vặn một con ốc bị gỉ sét. Để tăng tác dụng làm quay của lực giúp tháo ốc dễ dàng hơn, người thợ thường lồng thêm một đoạn ống tuýp sắt vào cán cờ-lê. Việc làm này nhằm mục đích gì?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}X X@{}}
\textbf{A.} Tăng độ lớn của lực tay tác dụng. & \textbf{B.} Tăng khoảng cách từ trục quay (con ốc) đến giá của lực.\\[8pt]
\textbf{C.} Giảm ma sát giữa con ốc và ren. & \textbf{D.} Đổi chiều quay của con ốc.
\end{tabularx}
\vspace*{\fill}
\newpage

% SLIDE 6: CÂU 9 & CÂU 10
\fontsize{24}{31}\selectfont
\textbf{Câu 9.} Trên cơ thể người, bộ phận nào hoạt động giống như một chiếc đòn bẩy khi ta nâng một vật trên lòng bàn tay?
\vspace{6pt}

\begin{tabularx}{\linewidth}{@{}p{0.34\linewidth} X@{}}
\textbf{A.} Xương sọ. & \textbf{B.} Cánh tay (với khớp khuỷu tay là điểm tựa).\\[8pt]
\textbf{C.} Lồng ngực. & \textbf{D.} Xương bàn chân khi đứng yên.
\end{tabularx}

\vspace*{\fill}

\textbf{Câu 10.} Biển báo cấm màu đỏ có gạch chéo trên hình vẽ minh họa bàn tay đặt gần bản lề cửa tự động nhằm cảnh báo điều gì liên quan đến tác dụng làm quay của lực?
\vspace{6pt}

\textbf{A.} Khu vực gần bản lề có khoảng cách đến trục quay rất nhỏ nên lực kẹp sinh ra rất lớn, dễ gây kẹt tay.\\
\textbf{B.} Khu vực gần bản lề cửa quay với tốc độ góc lớn nhất.\\
\textbf{C.} Cửa không thể đóng lại nếu đặt tay ở vị trí gần bản lề.\\
\textbf{D.} Bản lề cửa được làm bằng vật liệu dẫn điện nguy hiểm.
\vspace*{\fill}
\newpage

% ==============================================================================
% PHẦN II: TRẮC NGHIỆM ĐÚNG SAI (1 CÂU / SLIDE - CỠ CHỮ 26PT)
% ==============================================================================

% SLIDE 7: PHẦN II - CÂU 1
\fontsize{26}{34}\selectfont
\textbf{Câu 1 (Phần II).} Khi xét về moment lực và tác dụng làm quay của lực lên một vật có trục quay cố định:
\vspace{16pt}

\textbf{a)} Lực có giá đi qua trục quay thì không có tác dụng làm quay vật. \hfill $[\quad]$\\[12pt]
\textbf{b)} Khi khoảng cách từ trục quay đến giá của lực không đổi, lực càng lớn thì moment lực càng lớn. \hfill $[\quad]$\\[12pt]
\textbf{c)} Cánh tay đòn càng ngắn thì lực càng dễ làm vật quay quanh trục. \hfill $[\quad]$\\[12pt]
\textbf{d)} Lực tác dụng có giá song song với trục quay vẫn có thể làm vật quay quanh trục đó. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 8: PHẦN II - CÂU 2
\fontsize{26}{34}\selectfont
\textbf{Câu 2 (Phần II).} Một học sinh thực hiện thí nghiệm mở nắp hộp sơn bằng một chiếc thìa kim loại cứng (coi như một đòn bẩy):
\vspace{16pt}

\textbf{a)} Mép thành hộp sơn đóng vai trò là điểm tựa $O$ của đòn bẩy. \hfill $[\quad]$\\[12pt]
\textbf{b)} Đầu thìa luồn dưới nắp hộp chịu lực cản của nắp hộp. \hfill $[\quad]$\\[12pt]
\textbf{c)} Cầm càng sát đầu thìa (gần điểm tựa $O$) thì bật nắp hộp càng nhẹ nhàng. \hfill $[\quad]$\\[12pt]
\textbf{d)} Trong thao tác này, đòn bẩy cho ta lợi về lực nhưng thiệt về đường đi. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 9: PHẦN II - CÂU 3
\fontsize{26}{34}\selectfont
\textbf{Câu 3 (Phần II).} Xét các loại đòn bẩy thường gặp trong đời sống hằng ngày:
\vspace{16pt}

\textbf{a)} Kéo cắt kim loại có lưỡi kéo ngắn, tay cầm dài để được lợi về lực. \hfill $[\quad]$\\[12pt]
\textbf{b)} Kéo cắt tóc có lưỡi kéo dài, tay cầm ngắn để được lợi về đường đi (cắt nhanh, đường cắt thẳng). \hfill $[\quad]$\\[12pt]
\textbf{c)} Cái kẹp gắp than (hoặc nhíp) có điểm tựa nằm ở giữa hai đầu. \hfill $[\quad]$\\[12pt]
\textbf{d)} Bập bênh ở công viên là một ứng dụng của đòn bẩy có điểm tựa nằm ở khoảng giữa. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 10: PHẦN II - CÂU 4
\fontsize{24}{32}\selectfont
\textbf{Câu 4 (Phần II).} Hai bạn An và Bình cùng chơi trò bập bênh. Thanh bập bênh đồng chất, tiết diện đều và có trục quay $O$ ở chính giữa. Bạn An nặng $35\text{ kg}$, bạn Bình nặng $45\text{ kg}$:
\vspace{14pt}

\textbf{a)} Nếu hai bạn ngồi cách đều trục quay $O$ một khoảng bằng nhau thì thanh bập bênh nằm cân bằng ngang. \hfill $[\quad]$\\[10pt]
\textbf{b)} Để thanh bập bênh cân bằng, bạn Bình (nặng hơn) phải ngồi gần trục quay $O$ hơn bạn An. \hfill $[\quad]$\\[10pt]
\textbf{c)} Tác dụng làm quay của trọng lực bạn An và trọng lực bạn Bình làm thanh bập bênh quay theo hai chiều ngược nhau. \hfill $[\quad]$\\[10pt]
\textbf{d)} Nếu bạn Bình dịch chuyển ra xa trục quay $O$ hơn nữa thì đầu phía bạn An sẽ bị nâng bổng lên. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% SLIDE 11: PHẦN II - CÂU 5
\fontsize{26}{34}\selectfont
\textbf{Câu 5 (Phần II).} Khi dùng xe rùa để chở vật liệu xây dựng trong công trường:
\vspace{16pt}

\textbf{a)} Trục bánh xe đóng vai trò là điểm tựa $O$ của đòn bẩy. \hfill $[\quad]$\\[12pt]
\textbf{b)} Trọng lực của đống vật liệu đặt trên thùng xe tác dụng vào điểm nằm ở phía ngoài tay cầm. \hfill $[\quad]$\\[12pt]
\textbf{c)} Khoảng cách từ trục bánh xe đến tay cầm lớn hơn khoảng cách từ trục bánh xe đến trọng tâm đống vật liệu. \hfill $[\quad]$\\[12pt]
\textbf{d)} Nhờ cấu tạo đòn bẩy, người công nhân nâng được khối vật liệu nặng với lực nâng nhỏ hơn trọng lượng của vật liệu. \hfill $[\quad]$
\vspace*{\fill}
\newpage

% ==============================================================================
% PHẦN III: TRẮC NGHIỆM TRẢ LỜI NGẮN (1 CÂU / SLIDE - CỠ CHỮ 30-32PT)
% ==============================================================================

% SLIDE 12: PHẦN III - CÂU 1
\fontsize{30}{40}\selectfont
\textbf{Câu 1 (Phần III).} Một người tác dụng một lực vuông góc vào tay nắm cửa cách bản lề $0{,}8\text{ m}$. Nếu người đó dịch chuyển vị trí đặt lực vào giữa cánh cửa cách bản lề $0{,}4\text{ m}$ và giữ nguyên phương của lực thì phải tăng độ lớn của lực lên bao nhiêu lần để tác dụng làm quay cánh cửa không đổi?
\vspace{20pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 13: PHẦN III - CÂU 2
\fontsize{32}{42}\selectfont
\textbf{Câu 2 (Phần III).} Khi sử dụng kìm để cắt một đoạn dây thép cứng, ta nên đặt đoạn dây thép ở vị trí gần hay xa trục quay của kìm để lực bấm của tay là nhỏ nhất?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 14: PHẦN III - CÂU 3
\fontsize{32}{42}\selectfont
\textbf{Câu 3 (Phần III).} Trong chiếc bập bênh đang đứng yên nằm ngang, điểm tựa $O$ nằm ở vị trí nào so với hai điểm đặt lực tác dụng của hai người ngồi ở hai đầu?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 15: PHẦN III - CÂU 4
\fontsize{30}{40}\selectfont
\textbf{Câu 4 (Phần III).} Một đòn bẩy có điểm tựa $O$, khoảng cách từ điểm tựa $O$ đến điểm đặt vật nặng là $OO_1 = 20\text{ cm}$, khoảng cách từ điểm tựa $O$ đến điểm đặt lực kéo của người là $OO_2 = 100\text{ cm}$. Đòn bẩy này giúp người kéo được lợi bao nhiêu lần về lực (bỏ qua trọng lượng đòn bẩy và ma sát)?
\vspace{20pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% SLIDE 16: PHẦN III - CÂU 5
\fontsize{32}{42}\selectfont
\textbf{Câu 5 (Phần III).} Khi lái xe đạp, bộ phận nào trên xe hoạt động như một đòn bẩy giúp người lái điều khiển hướng đi của bánh trước một cách dễ dàng?
\vspace{24pt}

\textbf{Trả lời:} $\dots\dots\dots\dots\dots\dots\dots\dots\dots\dots$
\vspace*{\fill}
\newpage

% ==============================================================================
% PHẦN IV: TỰ LUẬN (1 CÂU / SLIDE - CHỪA KHOẢNG TRỐNG GIẢNG BÀI)
% ==============================================================================

% SLIDE 17: PHẦN IV - CÂU 1
\fontsize{30}{40}\selectfont
\textbf{Câu 1 (Tự luận).} Giải thích tại sao khi đẩy một cánh cửa nặng, nếu ta đẩy ở vị trí gần mép ngoài (xa bản lề) thì cửa mở ra dễ dàng, còn nếu đẩy ở vị trí sát bản lề thì cửa mở ra rất khó khăn (thậm chí không mở được)?
\vspace*{\fill}
\newpage

% SLIDE 18: PHẦN IV - CÂU 2
\fontsize{28}{38}\selectfont
\textbf{Câu 2 (Tự luận).} Phân loại các dụng cụ sau đây thành 2 nhóm (Nhóm 1: Đòn bẩy cho lợi về lực; Nhóm 2: Đòn bẩy cho lợi về đường đi) và chỉ rõ vị trí điểm tựa $O$ của mỗi dụng cụ: cái xà beng, đôi đũa gắp thức ăn, cái kìm cắt dây, chiếc cần câu cá khi đang giật cá.
\vspace*{\fill}
\newpage

% SLIDE 19: PHẦN IV - CÂU 3
\fontsize{26}{34}\selectfont
\textbf{Câu 3 (Tự luận).} Một người công nhân dùng một thanh xà beng dài $1{,}5\text{ m}$ để bẩy một tảng đá nặng có trọng lượng $P = 1\,200\text{ N}$. Điểm tựa $O$ được đặt cách đầu tiếp xúc với tảng đá một khoảng $OO_1 = 0{,}3\text{ m}$.
\vspace{12pt}

\textbf{a)} Vẽ sơ đồ mô tả nguyên tắc hoạt động của đòn bẩy trong trường hợp này (ghi rõ điểm tựa $O$, điểm đặt lực $O_1$, $O_2$ và các vectơ lực $\vec{F}_1$, $\vec{F}_2$).\\[8pt]
\textbf{b)} Tính độ lớn lực tối thiểu $F_2$ mà người công nhân cần tác dụng vuông góc vào đầu kia của xà beng để bẩy được tảng đá lên (bỏ qua trọng lượng của xà beng và ma sát).
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 20: BẢNG ĐÁP ÁN PHẦN I, II, III
% ==============================================================================
\begin{center}
{\fontsize{26}{32}\selectfont \textbf{\color{brandGreen}BẢNG ĐÁP ÁN ĐỀ ÔN TẬP -- PHẦN I, II, III}}
\end{center}
\vspace{8pt}

{\fontsize{20}{26}\selectfont \textbf{\color{brandBlue}PHẦN I. Trắc nghiệm nhiều lựa chọn (10 câu):}}
\vspace{6pt}

\begin{center}
\fontsize{20}{26}\selectfont
\renewcommand{\arraystretch}{1.35}
\begin{tabular}{|c|c|c|c|c|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} & \textbf{8} & \textbf{9} & \textbf{10} \\
\hline
\textbf{Đáp án} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}A} & \textbf{\color{brandRed}C} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}B} & \textbf{\color{brandRed}A} \\
\hline
\end{tabular}
\end{center}
\vspace{10pt}

{\fontsize{20}{26}\selectfont \textbf{\color{brandBlue}PHẦN II. Trắc nghiệm Đúng / Sai (5 câu):}}
\vspace{6pt}

\begin{center}
\fontsize{20}{26}\selectfont
\renewcommand{\arraystretch}{1.3}
\begin{tabular}{|c|c|c|c|c|c|}
\hline
\textbf{Câu} & \textbf{Câu 1} & \textbf{Câu 2} & \textbf{Câu 3} & \textbf{Câu 4} & \textbf{Câu 5} \\
\hline
\textbf{a -- b -- c -- d} & \textbf{\color{brandRed}Đ -- Đ -- S -- S} & \textbf{\color{brandRed}Đ -- Đ -- S -- Đ} & \textbf{\color{brandRed}Đ -- Đ -- S -- Đ} & \textbf{\color{brandRed}S -- Đ -- Đ -- Đ} & \textbf{\color{brandRed}Đ -- S -- Đ -- Đ} \\
\hline
\end{tabular}
\end{center}
\vspace{10pt}

{\fontsize{20}{26}\selectfont \textbf{\color{brandBlue}PHẦN III. Trắc nghiệm Trả lời ngắn (5 câu):}}
\vspace{6pt}

\fontsize{20}{26}\selectfont
\textbf{Câu 1:} \textbf{\color{brandRed}2 lần} \quad | \quad
\textbf{Câu 2:} \textbf{\color{brandRed}Gần trục quay} \quad | \quad
\textbf{Câu 3:} \textbf{\color{brandRed}Ở giữa}\\[4pt]
\textbf{Câu 4:} \textbf{\color{brandRed}5 lần} \quad | \quad
\textbf{Câu 5:} \textbf{\color{brandRed}Tay lái (ghi-đông)}
\vspace*{\fill}
\newpage

% ==============================================================================
% SLIDE 21: HƯỚNG DẪN ĐÁP ÁN PHẦN IV (TỰ LUẬN - CÂU 3)
% ==============================================================================
\begin{center}
{\fontsize{24}{30}\selectfont \textbf{\color{brandGreen}HƯỚNG DẪN ĐÁP ÁN PHẦN IV -- CÂU 3}}
\end{center}
\vspace{4pt}

\begin{center}
\includegraphics[width=17.5cm]{images_khtn8/so_do_don_bay_xa_beng.png}
\end{center}
\vspace{6pt}

\fontsize{21}{28}\selectfont
\textbf{b) Tính độ lớn lực tối thiểu $F_2$:}
\begin{itemize}
\setlength{\itemsep}{4pt}
\item Khoảng cách từ điểm tựa $O$ đến $O_2$: $OO_2 = l - OO_1 = 1{,}5 - 0{,}3 = 1{,}2\text{ (m)}$.
\item Áp dụng quy tắc cân bằng đòn bẩy (với $F_1 = P = 1\,200\text{ N}$):
\[
F_1 \cdot OO_1 = F_2 \cdot OO_2 \implies F_2 = \frac{F_1 \cdot OO_1}{OO_2} = \frac{1\,200 \times 0{,}3}{1{,}2} = \mathbf{\color{brandRed}300\text{ N}}.
\]
\end{itemize}
\vspace*{\fill}

\end{document}
"""

with open(TEX_PATH, "w", encoding="utf-8") as f:
    f.write(latex_code)

print("Compiling LaTeX 16:9 TV PDF...")
for run_idx in range(2):
    res = subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", "-output-directory", OUT_DIR, TEX_PATH],
        cwd=OUT_DIR,
        capture_output=True, text=True, encoding="utf-8", errors="replace"
    )
    if res.returncode != 0:
        print("PDFLATEX ERROR:\n", res.stdout[-2500:], res.stderr)
        raise RuntimeError("pdflatex failed on run " + str(run_idx + 1))

# Clean up auxiliary files (.aux, .log, .out)
for ext in (".aux", ".log", ".out"):
    p = os.path.join(OUT_DIR, f"{BASE_NAME}_TrinhChieu_Tivi_16x9{ext}")
    if os.path.exists(p):
        os.remove(p)

print("Compiled PDF successfully:", PDF_PATH)
