# -*- coding: utf-8 -*-
"""
Soạn trọn bộ 3 Đề Kiểm Tra Cuối Kỳ I - Hóa Học 12 - Năm học 2026 - 2027
(Đề 01 - Mã đề 101, Đề 02 - Mã đề 102, Đề 03 - Mã đề 103)
Bám sát 100% Ma trận Đề kiểm tra Cuối kỳ I năm học 2026 - 2027:
- Thời gian làm bài: 45 phút (không kể thời gian phát đề).
- Cấu trúc 4 phần (tổng 10,0 điểm: Biết 40% - Hiểu 30% - Vận dụng 30%):
  + Phần I: 12 câu Trắc nghiệm nhiều lựa chọn (3,0 điểm: 8 Biết, 4 Hiểu)
  + Phần II: 2 câu Trắc nghiệm Đúng - Sai / 8 ý (2,0 điểm: 4 ý Biết, 4 ý Hiểu)
  + Phần III: 4 câu Trắc nghiệm Trả lời ngắn (2,0 điểm: 2 Biết, 2 Hiểu)
  + Phần IV: 3 câu Tự luận (3,0 điểm: 3 Vận dụng)
- Xuất đầy đủ:
  1. 3 file Bản Học sinh (.docx) chuẩn FORM ĐỀ KIỂM TRA (không dùng bảng trong nội dung).
  2. 3 file Bản Giáo viên có đáp án & lời giải chi tiết (.docx) chuẩn FORM ĐỀ KIỂM TRA.
  3. 1 file Word Hướng dẫn chấm & Biểu điểm chi tiết cả 3 đề (kể cả phần Tự luận):
     Huong_Dan_Cham_CK1_Hoa_12_3_De.docx
  4. 1 file Excel Bảng chấm điểm tự động cả 3 đề (kể cả phần Tự luận):
     Bang_Cham_Diem_CK1_Hoa_12_3_De.xlsx
"""

import os
import re
import sys
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import xlsxwriter

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
os.makedirs(OUT_DIR, exist_ok=True)

# Bảng màu chuẩn FORM ĐỀ KIỂM TRA
COLOR_HF_RED = RGBColor(211, 47, 47)      # #D32F2F Coral Red
COLOR_PRIMARY = RGBColor(46, 125, 50)     # #2E7D32 Dark Green
COLOR_CORRECT = RGBColor(198, 40, 40)     # #C62828 Red
COLOR_SOLUTION = RGBColor(21, 101, 192)   # #1565C0 Blue
COLOR_TAG = RGBColor(0, 105, 92)          # #00695C Teal
COLOR_GRAY = RGBColor(97, 97, 97)         # #616161 Gray


# ==============================================================================
# DỮ LIỆU 3 ĐỀ KIỂM TRA CUỐI KỲ I HÓA 12 (2026 - 2027) — 0% TRÙNG LẶP
# Cú pháp công thức: ~sub~ cho chỉ số dưới, ^sup^ cho chỉ số trên
# ==============================================================================

EXAMS = [
    # ==========================================================================
    # ĐỀ 01 — MÃ ĐỀ 101
    # ==========================================================================
    {
        "de_num": 1,
        "ma_de": "101",
        "atomic_masses": "H = 1; C = 12; N = 14; O = 16; Na = 23; Cl = 35,5; Cu = 64; Zn = 65; F = 96500 C/mol; V~mol khí (đkc)~ = 24,79 L/mol",
        "p1": [
            {
                "num": 1, "lesson": "Bài 2: Xà phòng và chất giặt rửa", "level": "NB",
                "stem": "Thành phần chính của xà phòng là muối sodium hoặc potassium của",
                "opts": ["acid béo.", "acetic acid.", "acid vô cơ.", "amino acid."],
                "ans": "A",
                "sol": "Xà phòng là hỗn hợp muối sodium hoặc potassium của các acid béo (như C~17~H~35~COONa, C~15~H~31~COONa, C~17~H~33~COOK,...) và một số chất phụ gia. Chọn A."
            },
            {
                "num": 2, "lesson": "Bài 5: Saccharose và maltose", "level": "NB",
                "stem": "Công thức phân tử của saccharose là",
                "opts": ["C~6~H~12~O~6~.", "C~12~H~22~O~11~.", "(C~6~H~10~O~5~)~n~.", "C~6~H~10~O~5~."],
                "ans": "B",
                "sol": "Saccharose là một disaccharide có công thức phân tử là C~12~H~22~O~11~ (cấu tạo từ 1 đơn vị α-glucose và 1 đơn vị β-fructose qua liên kết α-1,2-glycoside). Chọn B."
            },
            {
                "num": 3, "lesson": "Bài 6: Tinh bột và cellulose", "level": "TH",
                "stem": "Con người có thể tiêu hóa được tinh bột nhưng không tiêu hóa được cellulose. Nguyên nhân chính của sự khác biệt này là do",
                "opts": [
                    "cellulose có phân tử khối lớn hơn tinh bột rất nhiều.",
                    "cellulose không tan trong nước còn tinh bột tan tốt trong nước lạnh.",
                    "cơ thể người có enzyme thủy phân liên kết α-1,4-glycoside nhưng không có enzyme thủy phân liên kết β-1,4-glycoside.",
                    "tinh bột cấu tạo từ glucose còn cellulose cấu tạo từ fructose."
                ],
                "ans": "C",
                "sol": "Tinh bột gồm các đơn vị α-glucose liên kết qua liên kết α-1,4-glycoside (và α-1,6-glycoside ở amylopectin), trong khi cellulose gồm các đơn vị β-glucose liên kết qua liên kết β-1,4-glycoside. Hệ tiêu hóa người chỉ có enzyme amylase thủy phân liên kết α-glycoside, không có enzyme cellulase thủy phân liên kết β-1,4-glycoside. Chọn C."
            },
            {
                "num": 4, "lesson": "Bài 8: Amine", "level": "NB",
                "stem": "Chất nào sau đây là amine bậc hai?",
                "opts": ["CH~3~NH~2~.", "C~6~H~5~NH~2~.", "(CH~3~)~3~N.", "CH~3~NHCH~3~."],
                "ans": "D",
                "sol": "Bậc của amine bằng số nguyên tử H trong phân tử NH~3~ bị thay thế bởi gốc hydrocarbon. CH~3~NHCH~3~ (dimethylamine) có 2 nguyên tử H bị thay thế nên là amine bậc hai. (CH~3~NH~2~, C~6~H~5~NH~2~ là bậc một; (CH~3~)~3~N là bậc ba). Chọn D."
            },
            {
                "num": 5, "lesson": "Bài 8: Amine", "level": "TH",
                "stem": "Mùi tanh của cá chủ yếu do các amine như trimethylamine gây ra. Để khử mùi tanh của cá trước khi chế biến, người nội trợ thường dùng giấm ăn (chứa acetic acid) hoặc nước cốt chanh là do",
                "opts": [
                    "acid trong giấm ăn, chanh phản ứng với amine có tính base tạo muối dễ tan, không có mùi tanh.",
                    "acid trong giấm ăn, chanh oxi hóa hoàn toàn amine thành khí N~2~ bay hơi.",
                    "acid trong giấm ăn, chanh làm đông tụ protein giúp che lấp mùi tanh.",
                    "amine tan tốt hơn trong môi trường trung tính của nước chanh."
                ],
                "ans": "A",
                "sol": "Các amine có tính base yếu nên tác dụng với acid hữu cơ (như CH~3~COOH trong giấm hoặc citric acid trong chanh) tạo thành muối ammonium tan tốt trong nước và không bay hơi, nhờ đó khử được mùi tanh của cá. Chọn A."
            },
            {
                "num": 6, "lesson": "Bài 10: Protein và enzyme", "level": "NB",
                "stem": "Thủy phân hoàn toàn protein đơn giản nhờ xúc tác acid, base hoặc enzyme thu được sản phẩm cuối cùng là các",
                "opts": ["β-amino acid.", "α-amino acid.", "monosaccharide.", "acid béo."],
                "ans": "B",
                "sol": "Protein đơn giản được tạo thành từ các chuỗi polypeptide gồm nhiều đơn vị α-amino acid liên kết với nhau bằng liên kết peptide. Khi thủy phân hoàn toàn thu được hỗn hợp các α-amino acid. Chọn B."
            },
            {
                "num": 7, "lesson": "Bài 12: Đại cương về polymer", "level": "NB",
                "stem": "Polymer có công thức cấu tạo (–CH~2~–CH~2~–)~n~ có tên gọi là",
                "opts": ["poly(vinyl chloride).", "polystyrene.", "polyethylene.", "polypropylene."],
                "ans": "C",
                "sol": "Polymer (–CH~2~–CH~2~–)~n~ được điều chế từ phản ứng trùng hợp ethylene (CH~2~=CH~2~), có tên gọi là polyethylene (PE). Chọn C."
            },
            {
                "num": 8, "lesson": "Bài 12: Đại cương về polymer", "level": "TH",
                "stem": "Quá trình đun nóng tinh bột trong dung dịch H~2~SO~4~ loãng tạo thành glucose thuộc loại phản ứng nào của polymer?",
                "opts": [
                    "Phản ứng tăng mạch polymer.",
                    "Phản ứng giữ nguyên mạch polymer.",
                    "Phản ứng khâu mạch polymer.",
                    "Phản ứng cắt mạch polymer."
                ],
                "ans": "D",
                "sol": "Phản ứng thủy phân tinh bột (C~6~H~10~O~5~)~n~ + nH~2~O → nC~6~H~12~O~6~ cắt đứt các liên kết glycoside làm giảm chiều dài mạch carbon thành các phân tử nhỏ, thuộc loại phản ứng cắt mạch polymer. Chọn D."
            },
            {
                "num": 9, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Trong kí hiệu cặp oxi hóa – khử dạng M^n+^/M, dạng oxi hóa là",
                "opts": ["ion kim loại M^n+^.", "nguyên tử kim loại M.", "electron tự do.", "dung dịch muối của M."],
                "ans": "A",
                "sol": "Theo quy ước IUPAC, cặp oxi hóa – khử được viết theo dạng: Dạng oxi hóa / Dạng khử (M^n+^/M). Do đó dạng oxi hóa là ion kim loại M^n+^ và dạng khử là nguyên tử kim loại M. Chọn A."
            },
            {
                "num": 10, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Giá trị thế điện cực chuẩn của điện cực hydrogen chuẩn (cặp 2H^+^/H~2~) được quy ước bằng",
                "opts": ["+1,00 V.", "0,00 V.", "–1,00 V.", "+0,34 V."],
                "ans": "B",
                "sol": "Theo quy ước quốc tế, thế điện cực chuẩn của điện cực hydrogen chuẩn (ở 25 ^o^C, áp suất H~2~ = 1 bar, [H^+^] = 1 M) bằng 0,00 V: E^o^(2H^+^/H~2~) = 0 V. Chọn B."
            },
            {
                "num": 11, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Cặp oxi hóa – khử nào sau đây có giá trị thế điện cực chuẩn lớn hơn 0?",
                "opts": ["Mg^2+^/Mg.", "Zn^2+^/Zn.", "Cu^2+^/Cu.", "Fe^2+^/Fe."],
                "ans": "C",
                "sol": "Các kim loại đứng sau H trong dãy điện hóa có E^o^ > 0: E^o^(Cu^2+^/Cu) = +0,340 V > 0. Các cặp Mg^2+^/Mg (–2,356 V), Zn^2+^/Zn (–0,762 V), Fe^2+^/Fe (–0,440 V) đều có E^o^ < 0. Chọn C."
            },
            {
                "num": 12, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "TH",
                "stem": "Cho giá trị thế điện cực chuẩn: E^o^(Fe^2+^/Fe) = –0,440 V; E^o^(Cu^2+^/Cu) = +0,340 V; E^o^(Ag^+^/Ag) = +0,799 V. Ở điều kiện chuẩn, phản ứng hóa học nào sau đây KHÔNG tự xảy ra?",
                "opts": [
                    "Fe(s) + Cu^2+^(aq) → Fe^2+^(aq) + Cu(s).",
                    "Cu(s) + 2Ag^+^(aq) → Cu^2+^(aq) + 2Ag(s).",
                    "Fe(s) + 2Ag^+^(aq) → Fe^2+^(aq) + 2Ag(s).",
                    "Cu(s) + Fe^2+^(aq) → Cu^2+^(aq) + Fe(s)."
                ],
                "ans": "D",
                "sol": "Vì E^o^(Fe^2+^/Fe) < E^o^(Cu^2+^/Cu) < E^o^(Ag^+^/Ag) nên tính khử giảm dần: Fe > Cu > Ag; tính oxi hóa tăng dần: Fe^2+^ < Cu^2+^ < Ag^+^. Cu có tính khử yếu hơn Fe nên không khử được Fe^2+^ thành Fe. Phản ứng D không tự xảy ra. Chọn D."
            },
        ],
        "p2": [
            {
                "num": 1,
                "topic": "Chủ đề 4: Polymer (a, b: Bài 13 - Biết; c, d: Bài 12 - Hiểu)",
                "stem": "Poly(vinyl chloride) (PVC) và polypropylene (PP) là hai loại chất dẻo nhiệt dẻo phổ biến trong đời sống, được sử dụng làm ống dẫn nước, vỏ bọc dây điện, hộp đựng thực phẩm và đồ gia dụng.",
                "items": [
                    ("a", "Vật liệu chất dẻo được tạo nên từ polymer có tính dẻo, gồm các polymer như PE, PP, PVC, PS.", True, "Bài 13 - NB",
                     "Đúng. Chất dẻo là vật liệu polymer có tính dẻo, phổ biến nhất gồm PE, PP, PVC, PS, PMMA..."),
                    ("b", "Để giảm thiểu rác thải nhựa, cần hạn chế sử dụng đồ nhựa dùng một lần và tăng cường phân loại, tái chế rác thải nhựa.", True, "Bài 13 - NB",
                     "Đúng. Phân loại, tái chế và hạn chế đồ nhựa dùng một lần là các biện pháp trọng tâm để giảm thiểu ô nhiễm rác thải nhựa."),
                    ("c", "Cả PVC và PP đều được điều chế bằng phản ứng trùng ngưng từ các monomer tương ứng.", False, "Bài 12 - TH",
                     "Sai. PVC (từ CH~2~=CHCl) và PP (từ CH~2~=CH–CH~3~) đều được điều chế bằng phản ứng trùng hợp, không phải trùng ngưng."),
                    ("d", "Một đoạn mạch PVC có phân tử khối trung bình bằng 62500 amu thì hệ số polymer hóa (n) của đoạn mạch đó là 1000.", True, "Bài 12 - TH",
                     "Đúng. Phân tử khối một mắt xích –CH~2~–CHCl– là 62,5 amu ⇒ n = 62500 / 62,5 = 1000.")
                ]
            },
            {
                "num": 2,
                "topic": "Chủ đề 5: Pin điện và điện phân (a, b: Bài 15 - Biết; c, d: Bài 16 - Hiểu)",
                "stem": "Pin điện hóa và bình điện phân đều là các hệ điện hóa quan trọng, thực hiện sự chuyển hóa qua lại giữa hóa năng và điện năng. Cho biết E^o^(Zn^2+^/Zn) = –0,762 V và E^o^(Cu^2+^/Cu) = +0,340 V.",
                "items": [
                    ("a", "Trong pin Galvani Zn – Cu, điện cực kẽm (Zn) đóng vai trò là cực âm (anode) và điện cực đồng (Cu) đóng vai trò là cực dương (cathode).", True, "Bài 15 - NB",
                     "Đúng. Vì E^o^(Zn^2+^/Zn) < E^o^(Cu^2+^/Cu), điện cực Zn có thế điện cực nhỏ hơn đóng vai trò cực âm (anode), còn Cu đóng vai trò cực dương (cathode)."),
                    ("b", "Trong pin Galvani đang hoạt động, dòng electron di chuyển ở mạch ngoài từ cực dương (cathode) sang cực âm (anode).", False, "Bài 15 - NB",
                     "Sai. Ở mạch ngoài của pin Galvani, electron sinh ra tại anode (cực âm) di chuyển qua dây dẫn sang cathode (cực dương)."),
                    ("c", "Khi điện phân dung dịch CuSO~4~ bằng điện cực trơ (graphite), tại cathode xảy ra quá trình khử ion Cu^2+^ thành kim loại Cu.", True, "Bài 16 - TH",
                     "Đúng. Tại cathode (cực âm) của bình điện phân, ion Cu^2+^ có tính oxi hóa mạnh hơn H~2~O nên bị khử trước: Cu^2+^ + 2e → Cu."),
                    ("d", "Trong quá trình điện phân dung dịch CuSO~4~ với điện cực trơ, pH của dung dịch tăng dần do có khí O~2~ thoát ra ở anode.", False, "Bài 16 - TH",
                     "Sai. Tại anode xảy ra quá trình oxi hóa nước: 2H~2~O → O~2~ + 4H^+^ + 4e. Lượng ion H^+^ tăng dần làm dung dịch có môi trường acid mạnh hơn nên pH giảm dần.")
                ]
            }
        ],
        "p3": [
            {
                "num": 1, "lesson": "Bài 1: Ester – Lipid", "level": "TH",
                "stem": "Thủy phân hoàn toàn 8,8 gam ethyl acetate (CH~3~COOC~2~H~5~) trong dung dịch NaOH dư, đun nóng. Tính khối lượng muối CH~3~COONa thu được (theo gam).",
                "ans": "8,2",
                "sol": "n(CH~3~COOC~2~H~5~) = 8,8 / 88 = 0,1 mol.\nPhương trình: CH~3~COOC~2~H~5~ + NaOH → CH~3~COONa + C~2~H~5~OH.\n⇒ n(CH~3~COONa) = 0,1 mol ⇒ m(CH~3~COONa) = 0,1 × 82 = 8,2 gam."
            },
            {
                "num": 2, "lesson": "Bài 4: Giới thiệu về carbohydrate. Glucose và fructose", "level": "NB",
                "stem": "Trong phân tử glucose ở dạng mạch hở (CH~2~OH[CHOH]~4~CHO) có bao nhiêu nhóm hydroxy (–OH)?",
                "ans": "5",
                "sol": "Glucose dạng mạch hở có công thức cấu tạo CH~2~OH–(CHOH)~4~–CHO gồm 1 nhóm –CHO và 5 nhóm –OH (polyhydroxy aldehyde). Đáp số: 5."
            },
            {
                "num": 3, "lesson": "Bài 9: Amino acid và peptide", "level": "NB",
                "stem": "Số liên kết peptide (–CO–NH–) có trong một phân tử pentapeptide mạch hở Gly–Ala–Val–Gly–Ala bằng bao nhiêu?",
                "ans": "4",
                "sol": "Một phân tử peptide mạch hở tạo từ n gốc α-amino acid có (n – 1) liên kết peptide. Pentapeptide có 5 gốc α-amino acid nên có 5 – 1 = 4 liên kết peptide. Đáp số: 4."
            },
            {
                "num": 4, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "TH",
                "stem": "Ở điều kiện chuẩn, pin điện hóa Zn – Fe có sức điện động chuẩn là 0,322 V và pin điện hóa Fe – Ag có sức điện động chuẩn là 1,239 V. Tính sức điện động chuẩn (theo V) của pin điện hóa Zn – Ag (làm tròn kết quả đến hàng phần trăm).",
                "ans": "1,56",
                "sol": "Ta có: E^o^(pin Zn–Fe) = E^o^(Fe^2+^/Fe) – E^o^(Zn^2+^/Zn) = 0,322 V.\nE^o^(pin Fe–Ag) = E^o^(Ag^+^/Ag) – E^o^(Fe^2+^/Fe) = 1,239 V.\nCộng hai vế: E^o^(pin Zn–Ag) = E^o^(Ag^+^/Ag) – E^o^(Zn^2+^/Zn) = 0,322 + 1,239 = 1,561 V ≈ 1,56 V."
            }
        ],
        "p4": [
            {
                "num": 1, "lesson": "Bài 13: Vật liệu polymer", "level": "VD", "points": 1.0,
                "stem": "Trong công nghiệp, nhựa poly(vinyl chloride) (PVC) được tổng hợp từ khí ethylene theo sơ đồ: CH~2~=CH~2~ → CH~2~Cl–CH~2~Cl → CH~2~=CHCl → PVC.\na) Viết phương trình hóa học của phản ứng trùng hợp vinyl chloride tạo thành PVC và nêu 2 biện pháp thiết thực để hạn chế ô nhiễm môi trường do rác thải nhựa.\nb) Từ 123,95 m^3^ khí ethylene (đo ở điều kiện chuẩn: 1 bar, 25 ^o^C) có thể sản xuất được bao nhiêu kilôgam PVC nếu hiệu suất của toàn bộ quá trình đạt 80%?",
                "rubric": [
                    ("1a.1", "Viết đúng PTHH trùng hợp: nCH~2~=CHCl → (–CH~2~–CHCl–)~n~ (ghi rõ điều kiện t^o^, p, xt).", 0.25),
                    ("1a.2", "Nêu đúng 2 biện pháp hạn chế ô nhiễm rác thải nhựa (VD: giảm sử dụng đồ nhựa 1 lần; phân loại, tái sử dụng và tái chế nhựa; thay thế bằng vật liệu phân hủy sinh học...).", 0.25),
                    ("1b.1", "Tính đúng số mol ethylene: n(C~2~H~4~) = 123,95 × 10^3^ / 24,79 = 5000 mol = 5 kmol.", 0.25),
                    ("1b.2", "Tính đúng khối lượng PVC: m(PVC) = 5 × 62,5 × 80% = 250 kg.", 0.25)
                ],
                "sol": "a) Phương trình trùng hợp tạo PVC:\n   nCH~2~=CHCl  —(t^o^, p, xt)→  (–CH~2~–CHCl–)~n~\n   Hai biện pháp hạn chế ô nhiễm rác thải nhựa: (1) Hạn chế tối đa đồ nhựa dùng một lần, thay thế bằng vật liệu thân thiện môi trường hoặc polymer phân hủy sinh học; (2) Phân loại rác thải nhựa tại nguồn để tái sử dụng và tái chế đúng quy cách.\nb) Đổi 123,95 m^3^ = 123950 L.\n   Số mol C~2~H~4~ ban đầu: n(C~2~H~4~) = 123950 / 24,79 = 5000 mol = 5 kmol.\n   Bảo toàn nguyên tố C theo sơ đồ: n(mắt xích PVC lý thuyết) = n(C~2~H~4~) = 5 kmol.\n   Phân tử khối 1 mắt xích –CH~2~–CHCl–: M = 2×12 + 3×1 + 35,5 = 62,5 g/mol.\n   Với hiệu suất toàn quá trình H = 80%, khối lượng PVC thu được:\n   m(PVC) = 5 × 62,5 × (80 / 100) = 250 kg."
            },
            {
                "num": 2, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "VD", "points": 1.0,
                "stem": "Thiết lập một pin Galvani ở điều kiện chuẩn từ hai điện cực Zn^2+^/Zn và Cu^2+^/Cu. Biết E^o^(Zn^2+^/Zn) = –0,762 V và E^o^(Cu^2+^/Cu) = +0,340 V.\na) Xác định cực âm (anode), cực dương (cathode), viết quá trình xảy ra tại mỗi điện cực, phương trình hóa học của phản ứng trong pin và tính sức điện động chuẩn E^o^~pin~.\nb) Khi pin hoạt động một thời gian, khối lượng điện cực kẽm giảm đi 3,25 gam. Tính số mol electron đã chuyển qua dây dẫn và khối lượng kim loại đồng bám thêm vào điện cực đồng.",
                "rubric": [
                    ("2a.1", "Xác định đúng: Anode (cực âm) là Zn; Cathode (cực dương) là Cu. Viết đúng 2 bán phản ứng: Anode: Zn → Zn^2+^ + 2e; Cathode: Cu^2+^ + 2e → Cu.", 0.25),
                    ("2a.2", "Viết đúng PTHH: Zn(s) + Cu^2+^(aq) → Zn^2+^(aq) + Cu(s) và tính đúng E^o^~pin~ = +0,340 – (–0,762) = 1,102 V.", 0.25),
                    ("2b.1", "Tính đúng n(Zn tan) = 3,25 / 65 = 0,05 mol ⇒ số mol electron chuyển qua dây dẫn: n~e~ = 2 × 0,05 = 0,10 mol.", 0.25),
                    ("2b.2", "Tính đúng n(Cu bám) = 0,10 / 2 = 0,05 mol ⇒ m(Cu bám thêm) = 0,05 × 64 = 3,20 gam.", 0.25)
                ],
                "sol": "a) Vì E^o^(Zn^2+^/Zn) = –0,762 V < E^o^(Cu^2+^/Cu) = +0,340 V:\n   - Cực âm (anode): điện cực Zn. Quá trình oxi hóa: Zn(s) → Zn^2+^(aq) + 2e.\n   - Cực dương (cathode): điện cực Cu. Quá trình khử: Cu^2+^(aq) + 2e → Cu(s).\n   - Phương trình phản ứng xảy ra trong pin: Zn(s) + Cu^2+^(aq) → Zn^2+^(aq) + Cu(s).\n   - Sức điện động chuẩn của pin: E^o^~pin~ = E^o^(cathode) – E^o^(anode) = 0,340 – (–0,762) = 1,102 V.\nb) Số mol Zn bị hòa tan: n(Zn) = 3,25 / 65 = 0,05 mol.\n   Số mol electron chuyển qua dây dẫn: n~e~ = 2 × n(Zn) = 2 × 0,05 = 0,10 mol.\n   Tại cathode: n(Cu bám) = n~e~ / 2 = 0,05 mol.\n   Khối lượng Cu bám thêm vào điện cực đồng: m(Cu) = 0,05 × 64 = 3,20 gam."
            },
            {
                "num": 3, "lesson": "Bài 16: Điện phân", "level": "VD", "points": 1.0,
                "stem": "Tiến hành điện phân 200 mL dung dịch CuSO~4~ 0,5 M bằng điện cực trơ (graphite) với cường độ dòng điện không đổi I = 1,93 A trong thời gian t = 5000 giây (hiệu suất dòng điện 100%, coi thể tích dung dịch không đổi).\na) Viết các bán phản ứng xảy ra tại cathode, anode và phương trình hóa học của quá trình điện phân.\nb) Tính khối lượng kim loại Cu bám trên cathode, thể tích khí thoát ra ở anode (ở đkc) và nồng độ mol của H~2~SO~4~ trong dung dịch sau điện phân.",
                "rubric": [
                    ("3a.1", "Viết đúng bán phản ứng tại 2 điện cực: Cathode (–): Cu^2+^ + 2e → Cu; Anode (+): 2H~2~O → O~2~ + 4H^+^ + 4e.", 0.25),
                    ("3a.2", "Viết đúng PTHH điện phân: 2CuSO~4~ + 2H~2~O —(đpdd)→ 2Cu + O~2~↑ + 2H~2~SO~4~.", 0.25),
                    ("3b.1", "Tính đúng n~e~ = I.t / F = 1,93 × 5000 / 96500 = 0,10 mol; so sánh thấy n~e~ < 2n(Cu^2+^) = 0,20 mol ⇒ n(Cu) = 0,05 mol ⇒ m(Cu) = 3,20 gam.", 0.25),
                    ("3b.2", "Tính đúng n(O~2~) = 0,10 / 4 = 0,025 mol ⇒ V(O~2~) = 0,025 × 24,79 = 0,61975 L (≈ 0,62 L) và n(H~2~SO~4~) = 0,05 mol ⇒ C~M~(H~2~SO~4~) = 0,05 / 0,2 = 0,25 M.", 0.25)
                ],
                "sol": "a) Quá trình điện phân dung dịch CuSO~4~ (điện cực trơ):\n   - Tại cathode (cực âm): Cu^2+^ + 2e → Cu.\n   - Tại anode (cực dương): 2H~2~O → O~2~↑ + 4H^+^ + 4e.\n   - Phương trình điện phân: 2CuSO~4~ + 2H~2~O —(đpdd)→ 2Cu + O~2~↑ + 2H~2~SO~4~.\nb) Số mol CuSO~4~ ban đầu: n(CuSO~4~) = 0,2 × 0,5 = 0,10 mol.\n   Số mol electron trao đổi: n~e~ = (I × t) / F = (1,93 × 5000) / 96500 = 0,10 mol.\n   Vì n~e~ = 0,10 mol < 2 × n(Cu^2+^) = 0,20 mol nên Cu^2+^ chưa bị điện phân hết.\n   - Tại cathode: n(Cu) = n~e~ / 2 = 0,05 mol ⇒ m(Cu) = 0,05 × 64 = 3,20 gam.\n   - Tại anode: n(O~2~) = n~e~ / 4 = 0,025 mol ⇒ V(O~2~) = 0,025 × 24,79 = 0,61975 L (≈ 0,62 L).\n   - Theo PTHH: n(H~2~SO~4~) = n(Cu) = 0,05 mol ⇒ C~M~(H~2~SO~4~) = 0,05 / 0,2 = 0,25 M."
            }
        ]
    },

    # ==========================================================================
    # ĐỀ 02 — MÃ ĐỀ 102
    # ==========================================================================
    {
        "de_num": 2,
        "ma_de": "102",
        "atomic_masses": "H = 1; C = 12; N = 14; O = 16; Na = 23; Cl = 35,5; Cu = 64; Ag = 108; F = 96500 C/mol; V~mol khí (đkc)~ = 24,79 L/mol",
        "p1": [
            {
                "num": 1, "lesson": "Bài 2: Xà phòng và chất giặt rửa", "level": "NB",
                "stem": "Hợp chất nào sau đây là thành phần chính của chất giặt rửa tổng hợp?",
                "opts": [
                    "C~17~H~35~COONa.",
                    "CH~3~[CH~2~]~11~–C~6~H~4~–SO~3~Na.",
                    "(C~17~H~35~COO)~2~Ca.",
                    "C~15~H~31~COOK."
                ],
                "ans": "B",
                "sol": "Chất giặt rửa tổng hợp thường là muối sodium alkylsulfate (R–OSO~3~Na) hoặc sodium alkylbenzenesulfonate (CH~3~[CH~2~]~11~–C~6~H~4~–SO~3~Na). C~17~H~35~COONa và C~15~H~31~COOK là xà phòng; (C~17~H~35~COO)~2~Ca là muối kết tủa trong nước cứng. Chọn B."
            },
            {
                "num": 2, "lesson": "Bài 5: Saccharose và maltose", "level": "NB",
                "stem": "Carbohydrate nào sau đây chỉ tồn tại ở dạng mạch vòng (không mở vòng tạo nhóm –CHO trong dung dịch)?",
                "opts": ["Glucose.", "Fructose.", "Saccharose.", "Maltose."],
                "ans": "C",
                "sol": "Phân tử saccharose gồm 1 đơn vị α-glucose liên kết với 1 đơn vị β-fructose qua nguyên tử oxygen giữa C1 của glucose và C2 của fructose nên không còn nhóm –OH hemiacetal hay hemiketal tự do; do đó saccharose không mở vòng được. Chọn C."
            },
            {
                "num": 3, "lesson": "Bài 6: Tinh bột và cellulose", "level": "TH",
                "stem": "Phát biểu nào sau đây KHÔNG đúng khi nói về tinh bột và cellulose?",
                "opts": [
                    "Cả tinh bột và cellulose đều là polysaccharide có công thức chung là (C~6~H~10~O~5~)~n~.",
                    "Khi đun nóng trong dung dịch acid vô cơ loãng, cả hai đều bị thủy phân hoàn toàn tạo glucose.",
                    "Amylopectin trong tinh bột có cấu trúc mạch phân nhánh, còn cellulose có cấu trúc mạch không phân nhánh.",
                    "Tinh bột và cellulose là hai chất đồng phân của nhau."
                ],
                "ans": "D",
                "sol": "Tuy cùng có công thức tổng quát (C~6~H~10~O~5~)~n~, nhưng hệ số polymer hóa n của cellulose lớn hơn rất nhiều so với tinh bột, nên chúng không cùng công thức phân tử và KHÔNG phải là đồng phân của nhau. Chọn D."
            },
            {
                "num": 4, "lesson": "Bài 8: Amine", "level": "NB",
                "stem": "Tên gọi theo danh pháp gốc – chức của amine có công thức CH~3~–CH~2~–NH~2~ là",
                "opts": ["ethylamine.", "methylamine.", "dimethylamine.", "aniline."],
                "ans": "A",
                "sol": "CH~3~–CH~2~–NH~2~ gồm gốc ethyl (C~2~H~5~–) liên kết với nhóm –NH~2~, có tên gốc – chức là ethylamine (tên thay thế là ethanamine). Chọn A."
            },
            {
                "num": 5, "lesson": "Bài 8: Amine", "level": "TH",
                "stem": "Để rửa sạch ống nghiệm dính aniline (C~6~H~5~NH~2~) trong phòng thí nghiệm, người ta thường dùng cách nào sau đây?",
                "opts": [
                    "Tráng bằng nước cất rồi rửa bằng dung dịch NaOH.",
                    "Tráng bằng dung dịch HCl loãng, sau đó rửa sạch lại bằng nước.",
                    "Chỉ cần rửa trực tiếp bằng nước lạnh nhiều lần.",
                    "Ngâm vào dung dịch NaCl bão hòa rồi tráng nước."
                ],
                "ans": "B",
                "sol": "Aniline ít tan trong nước nhưng có tính base yếu nên phản ứng với dung dịch HCl tạo muối phenylammonium chloride (C~6~H~5~NH~3~Cl) tan tốt trong nước, dễ dàng rửa trôi bằng nước sạch. Chọn B."
            },
            {
                "num": 6, "lesson": "Bài 10: Protein và enzyme", "level": "NB",
                "stem": "Khi nhỏ dung dịch Cu(OH)~2~ trong môi trường kiềm vào ống nghiệm chứa lòng trắng trứng (chứa albumin), hiện tượng quan sát được là xuất hiện phức chất có màu",
                "opts": ["vàng tươi.", "xanh lam nhạt.", "tím đặc trưng.", "đỏ gạch."],
                "ans": "C",
                "sol": "Protein (như albumin trong lòng trắng trứng) có nhiều liên kết peptide nên tham gia phản ứng màu biuret với Cu(OH)~2~ trong môi trường kiềm tạo phức chất màu tím đặc trưng. Chọn C."
            },
            {
                "num": 7, "lesson": "Bài 12: Đại cương về polymer", "level": "NB",
                "stem": "Polymer nào sau đây có nguồn gốc thiên nhiên?",
                "opts": ["Polyethylene.", "Nylon-6,6.", "Polystyrene.", "Cellulose."],
                "ans": "D",
                "sol": "Cellulose có sẵn trong tự nhiên (bông, gỗ, đay, gai...) nên là polymer thiên nhiên. Polyethylene, nylon-6,6 và polystyrene đều là polymer tổng hợp. Chọn D."
            },
            {
                "num": 8, "lesson": "Bài 12: Đại cương về polymer", "level": "TH",
                "stem": "Phản ứng giữa cao su thiên nhiên (polyisoprene) với sulfur (lưu huỳnh) khi đun nóng tạo thành cao su lưu hóa có cấu trúc mạng không gian thuộc loại phản ứng nào?",
                "opts": [
                    "Phản ứng tăng mạch (khâu mạch) polymer.",
                    "Phản ứng cắt mạch polymer.",
                    "Phản ứng giữ nguyên mạch polymer.",
                    "Phản ứng thủy phân polymer."
                ],
                "ans": "A",
                "sol": "Khi lưu hóa cao su, các nguyên tử sulfur tạo cầu nối disulfide (–S–S–) liên kết các mạch polyisoprene lại với nhau tạo thành mạng không gian — đây là phản ứng tăng mạch (khâu mạch) polymer. Chọn A."
            },
            {
                "num": 9, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Giá trị thế điện cực chuẩn E^o^(M^n+^/M) càng lớn thì ở điều kiện chuẩn",
                "opts": [
                    "tính khử của kim loại M càng mạnh.",
                    "tính oxi hóa của ion M^n+^ càng mạnh.",
                    "tính oxi hóa của ion M^n+^ càng yếu.",
                    "kim loại M càng dễ phản ứng với nước."
                ],
                "ans": "B",
                "sol": "Trong dãy điện hóa, E^o^(M^n+^/M) càng lớn thì tính oxi hóa của dạng oxi hóa M^n+^ càng mạnh và tính khử của dạng khử M càng yếu. Chọn B."
            },
            {
                "num": 10, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Trong pin điện hóa (pin Galvani), năng lượng được chuyển hóa trực tiếp từ",
                "opts": [
                    "điện năng thành hóa năng.",
                    "nhiệt năng thành điện năng.",
                    "hóa năng thành điện năng.",
                    "quang năng thành hóa năng."
                ],
                "ans": "C",
                "sol": "Pin điện hóa là thiết bị chuyển hóa trực tiếp năng lượng của phản ứng oxi hóa – khử (hóa năng) thành điện năng. Chọn C."
            },
            {
                "num": 11, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Cho bảng giá trị thế điện cực chuẩn: E^o^(Al^3+^/Al) = –1,676 V; E^o^(Fe^2+^/Fe) = –0,440 V; E^o^(Cu^2+^/Cu) = +0,340 V; E^o^(Ag^+^/Ag) = +0,799 V. Kim loại có tính khử mạnh nhất trong 4 kim loại trên là",
                "opts": ["Ag.", "Cu.", "Fe.", "Al."],
                "ans": "D",
                "sol": "Cặp Al^3+^/Al có thế điện cực chuẩn nhỏ nhất (–1,676 V) nên Al có tính khử mạnh nhất trong 4 kim loại đã cho. Chọn D."
            },
            {
                "num": 12, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "TH",
                "stem": "Khi pin Galvani Cu – Ag hoạt động (với E^o^(Cu^2+^/Cu) = +0,340 V; E^o^(Ag^+^/Ag) = +0,799 V), nồng độ các ion trong hai dung dịch điện li biến đổi như thế nào?",
                "opts": [
                    "Nồng độ ion Cu^2+^ tăng lên, nồng độ ion Ag^+^ giảm xuống.",
                    "Nồng độ ion Cu^2+^ giảm xuống, nồng độ ion Ag^+^ tăng lên.",
                    "Nồng độ cả hai ion Cu^2+^ và Ag^+^ đều giảm xuống.",
                    "Nồng độ cả hai ion Cu^2+^ và Ag^+^ đều không thay đổi."
                ],
                "ans": "A",
                "sol": "Trong pin Cu – Ag: Anode (Cu) bị oxi hóa: Cu → Cu^2+^ + 2e (nên [Cu^2+^] tăng); Cathode (Ag) có ion Ag^+^ bị khử: Ag^+^ + e → Ag (nên [Ag^+^] giảm). Chọn A."
            },
        ],
        "p2": [
            {
                "num": 1,
                "topic": "Chủ đề 4: Polymer (a, b: Bài 13 - Biết; c, d: Bài 12 - Hiểu)",
                "stem": "Tơ hóa học (gồm tơ tổng hợp như tơ capron, tơ nylon-6,6, tơ nitron và tơ bán tổng hợp như tơ visco, tơ cellulose acetate) đóng vai trò thiết yếu trong ngành công nghiệp dệt may.",
                "items": [
                    ("a", "Tơ visco và tơ cellulose acetate thuộc loại tơ bán tổng hợp (tơ nhân tạo).", True, "Bài 13 - NB",
                     "Đúng. Tơ visco và tơ cellulose acetate được chế biến hóa học từ polymer thiên nhiên (cellulose) nên là tơ bán tổng hợp."),
                    ("b", "Tơ nylon-6,6 và tơ capron đều thuộc loại tơ polyamide, rất bền trong môi trường acid mạnh và kiềm mạnh.", False, "Bài 13 - NB",
                     "Sai. Tơ polyamide chứa liên kết amide (–CO–NH–) dễ bị thủy phân nên kém bền trong môi trường acid và môi trường kiềm."),
                    ("c", "Tơ nylon-6,6 được tổng hợp bằng phản ứng trùng ngưng giữa hexamethylenediamine và adipic acid.", True, "Bài 12 - TH",
                     "Đúng. Phản ứng giữa H~2~N[CH~2~]~6~NH~2~ và HOOC[CH~2~]~4~COOH giải phóng phân tử nhỏ H~2~O là phản ứng trùng ngưng."),
                    ("d", "Tơ nitron (olon) có công thức (–CH~2~–CH(CN)–)~n~ được tổng hợp bằng phản ứng trùng ngưng từ acrylonitrile.", False, "Bài 12 - TH",
                     "Sai. Tơ nitron được tổng hợp bằng phản ứng trùng hợp từ monomer acrylonitrile (CH~2~=CH–CN), không phải trùng ngưng.")
                ]
            },
            {
                "num": 2,
                "topic": "Chủ đề 5: Pin điện và điện phân (a, b: Bài 15 - Biết; c, d: Bài 16 - Hiểu)",
                "stem": "Trong công nghiệp hóa chất và đời sống, phản ứng oxi hóa – khử có thể được khai thác để tạo nguồn điện (pin Galvani, acquy, pin nhiên liệu) hoặc dùng dòng điện một chiều để sản xuất hóa chất (điện phân dung dịch NaCl).",
                "items": [
                    ("a", "Công thức tính sức điện động chuẩn của pin điện hóa là E^o^~pin~ = E^o^~cathode~ – E^o^~anode~.", True, "Bài 15 - NB",
                     "Đúng. Sức điện động chuẩn của pin bằng hiệu thế điện cực chuẩn của cực dương (cathode) trừ cực âm (anode)."),
                    ("b", "Pin nhiên liệu hydrogen – oxygen thải ra lượng lớn khí CO~2~ gây hiệu ứng nhà kính khi hoạt động.", False, "Bài 15 - NB",
                     "Sai. Sản phẩm duy nhất của phản ứng trong pin nhiên liệu H~2~ – O~2~ là nước (2H~2~ + O~2~ → 2H~2~O), rất thân thiện với môi trường."),
                    ("c", "Khi điện phân dung dịch NaCl bão hòa có màng ngăn xốp (điện cực trơ), khí thu được ở cathode là H~2~ và khí thu được ở anode là Cl~2~.", True, "Bài 16 - TH",
                     "Đúng. Cathode: 2H~2~O + 2e → H~2~↑ + 2OH^-^; Anode: 2Cl^-^ → Cl~2~↑ + 2e."),
                    ("d", "Nếu điện phân dung dịch NaCl không có màng ngăn xốp giữa hai điện cực thì sản phẩm thu được trong dung dịch chủ yếu là nước Javel (chứa NaCl và NaClO).", True, "Bài 16 - TH",
                     "Đúng. Khi không có màng ngăn, Cl~2~ sinh ra ở anode khuếch tán sang tác dụng với NaOH tạo ở cathode: Cl~2~ + 2NaOH → NaCl + NaClO + H~2~O (nước Javel).")
                ]
            }
        ],
        "p3": [
            {
                "num": 1, "lesson": "Bài 1: Ester – Lipid", "level": "TH",
                "stem": "Đun nóng 14,8 gam methyl acetate (CH~3~COOCH~3~) với dung dịch KOH dư đến khi phản ứng xảy ra hoàn toàn. Tính khối lượng alcohol (CH~3~OH) thu được (theo gam).",
                "ans": "6,4",
                "sol": "n(CH~3~COOCH~3~) = 14,8 / 74 = 0,2 mol.\nPhương trình: CH~3~COOCH~3~ + KOH → CH~3~COOK + CH~3~OH.\n⇒ n(CH~3~OH) = 0,2 mol ⇒ m(CH~3~OH) = 0,2 × 32 = 6,4 gam."
            },
            {
                "num": 2, "lesson": "Bài 4: Giới thiệu về carbohydrate. Glucose và fructose", "level": "NB",
                "stem": "Cho dãy các carbohydrate: glucose, fructose, saccharose, maltose, tinh bột, cellulose. Có bao nhiêu chất trong dãy trên thuộc loại monosaccharide?",
                "ans": "2",
                "sol": "Monosaccharide là những carbohydrate đơn giản nhất không bị thủy phân, gồm glucose và fructose (2 chất). Saccharose và maltose là disaccharide; tinh bột và cellulose là polysaccharide. Đáp số: 2."
            },
            {
                "num": 3, "lesson": "Bài 9: Amino acid và peptide", "level": "NB",
                "stem": "Cho các chất: CH~3~NH~2~, H~2~N–CH~2~–COOH, H~2~N–CH(CH~3~)–COOH, H~2~N–CH~2~–CH~2~–COOH, CH~3~COOH. Có bao nhiêu chất trong số các chất trên là α-amino acid?",
                "ans": "2",
                "sol": "α-amino acid có nhóm –NH~2~ gắn vào nguyên tử carbon số 2 (vị trí α so với nhóm –COOH): gồm H~2~N–CH~2~–COOH (glycine) và H~2~N–CH(CH~3~)–COOH (alanine) ⇒ 2 chất. (H~2~N–CH~2~–CH~2~–COOH là β-amino acid). Đáp số: 2."
            },
            {
                "num": 4, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "TH",
                "stem": "Cho thế điện cực chuẩn của các cặp oxi hóa – khử: E^o^(Al^3+^/Al) = –1,676 V; E^o^(Zn^2+^/Zn) = –0,762 V; E^o^(Fe^2+^/Fe) = –0,440 V; E^o^(Cu^2+^/Cu) = +0,340 V. Sức điện động chuẩn lớn nhất (theo V) của một pin điện hóa tạo thành từ hai trong bốn cặp oxi hóa – khử trên bằng bao nhiêu (làm tròn đến hàng phần trăm)?",
                "ans": "2,02",
                "sol": "Pin có sức điện động chuẩn lớn nhất được tạo từ cặp có E^o^ lớn nhất (Cu^2+^/Cu: +0,340 V) và cặp có E^o^ nhỏ nhất (Al^3+^/Al: –1,676 V).\nE^o^~pin (max)~ = 0,340 – (–1,676) = 2,016 V ≈ 2,02 V."
            }
        ],
        "p4": [
            {
                "num": 1, "lesson": "Bài 13: Vật liệu polymer", "level": "VD", "points": 1.0,
                "stem": "Tơ nylon-6,6 là loại tơ tổng hợp có tính dai, bền, mềm mại, óng mượt, được điều chế từ phản ứng trùng ngưng giữa hexamethylenediamine (H~2~N[CH~2~]~6~NH~2~) và adipic acid (HOOC[CH~2~]~4~COOH).\na) Viết phương trình hóa học tổng hợp tơ nylon-6,6 và giải thích vì sao không nên giặt quần áo dệt từ tơ nylon-6,6 bằng xà phòng có độ kiềm cao hoặc ngâm trong nước quá nóng.\nb) Tính khối lượng adipic acid và khối lượng hexamethylenediamine (theo kg) cần dùng để sản xuất 452 kg tơ nylon-6,6 biết hiệu suất phản ứng trùng ngưng đạt 80%.",
                "rubric": [
                    ("1a.1", "Viết đúng PTHH trùng ngưng: nH~2~N[CH~2~]~6~NH~2~ + nHOOC[CH~2~]~4~COOH —(t^o^, xt)→ (–NH[CH~2~]~6~NH–CO[CH~2~]~4~CO–)~n~ + 2nH~2~O.", 0.25),
                    ("1a.2", "Giải thích đúng: Tơ nylon-6,6 chứa liên kết amide (–CO–NH–) dễ bị thủy phân trong môi trường kiềm và nhiệt độ cao làm giảm độ bền, hư hỏng sợi vải.", 0.25),
                    ("1b.1", "Tính đúng M(mắt xích nylon-6,6) = 226 g/mol ⇒ n(mắt xích) = 452 / 226 = 2 kmol ⇒ với H = 80%, n(mỗi monomer cần dùng) = 2 / 0,8 = 2,5 kmol.", 0.25),
                    ("1b.2", "Tính đúng m(adipic acid) = 2,5 × 146 = 365 kg và m(hexamethylenediamine) = 2,5 × 116 = 290 kg.", 0.25)
                ],
                "sol": "a) Phương trình trùng ngưng:\n   nH~2~N[CH~2~]~6~NH~2~ + nHOOC[CH~2~]~4~COOH —(t^o^, xt)→ (–NH[CH~2~]~6~NH–CO[CH~2~]~4~CO–)~n~ + 2nH~2~O.\n   Giải thích: Trong mạch phân tử tơ nylon-6,6 có nhiều liên kết amide (–CO–NH–). Ở nhiệt độ cao hoặc trong môi trường kiềm mạnh, liên kết amide dễ bị thủy phân cắt mạch polymer, đồng thời tơ tổng hợp kém bền nhiệt dễ biến dạng, mất độ bền vải.\nb) Phân tử khối 1 mắt xích nylon-6,6 (C~12~H~22~N~2~O~2~): M = 12×12 + 22 + 28 + 32 = 226 g/mol.\n   Số kmol mắt xích trong 452 kg tơ: n = 452 / 226 = 2 kmol.\n   Vì hiệu suất H = 80%, số kmol mỗi monomer cần dùng:\n   n(adipic acid) = n(hexamethylenediamine) = 2 / 0,80 = 2,5 kmol.\n   - Khối lượng adipic acid (M = 146): m = 2,5 × 146 = 365 kg.\n   - Khối lượng hexamethylenediamine (M = 116): m = 2,5 × 116 = 290 kg."
            },
            {
                "num": 2, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "VD", "points": 1.0,
                "stem": "Cho một pin Galvani ở điều kiện chuẩn được tạo thành từ hai điện cực Cu^2+^/Cu và Ag^+^/Ag. Biết E^o^(Cu^2+^/Cu) = +0,340 V và E^o^(Ag^+^/Ag) = +0,799 V.\na) Xác định cực âm (anode), cực dương (cathode); viết các bán phản ứng tại hai điện cực, phương trình hóa học xảy ra trong pin và tính sức điện động chuẩn của pin.\nb) Sau một thời gian hoạt động, khối lượng thanh bạc tăng thêm 10,8 gam. Tính độ giảm khối lượng của thanh đồng và điện lượng q (theo Coulomb) đã đi qua mạch ngoài.",
                "rubric": [
                    ("2a.1", "Xác định đúng: Anode (–) là Cu; Cathode (+) là Ag. Viết đúng 2 bán phản ứng: Anode: Cu → Cu^2+^ + 2e; Cathode: Ag^+^ + e → Ag.", 0.25),
                    ("2a.2", "Viết đúng PTHH: Cu(s) + 2Ag^+^(aq) → Cu^2+^(aq) + 2Ag(s) và tính đúng E^o^~pin~ = 0,799 – 0,340 = 0,459 V.", 0.25),
                    ("2b.1", "Tính đúng n(Ag bám) = 10,8 / 108 = 0,10 mol ⇒ n~e~ = 0,10 mol ⇒ n(Cu tan) = 0,05 mol ⇒ độ giảm khối lượng thanh Cu = 0,05 × 64 = 3,20 gam.", 0.25),
                    ("2b.2", "Tính đúng điện lượng đi qua mạch ngoài: q = n~e~ × F = 0,10 × 96500 = 9650 C.", 0.25)
                ],
                "sol": "a) Vì E^o^(Cu^2+^/Cu) = +0,340 V < E^o^(Ag^+^/Ag) = +0,799 V:\n   - Anode (cực âm): điện cực Cu. Quá trình oxi hóa: Cu(s) → Cu^2+^(aq) + 2e.\n   - Cathode (cực dương): điện cực Ag. Quá trình khử: Ag^+^(aq) + e → Ag(s).\n   - Phương trình hóa học trong pin: Cu(s) + 2Ag^+^(aq) → Cu^2+^(aq) + 2Ag(s).\n   - Sức điện động chuẩn: E^o^~pin~ = 0,799 – 0,340 = 0,459 V.\nb) Số mol Ag bám thêm: n(Ag) = 10,8 / 108 = 0,10 mol.\n   Số mol electron trao đổi: n~e~ = n(Ag) = 0,10 mol.\n   Số mol Cu bị hòa tan ở anode: n(Cu) = n~e~ / 2 = 0,05 mol.\n   - Độ giảm khối lượng của thanh Cu: Δm(Cu) = 0,05 × 64 = 3,20 gam.\n   - Điện lượng đã đi qua mạch ngoài: q = n~e~ × F = 0,10 × 96500 = 9650 C."
            },
            {
                "num": 3, "lesson": "Bài 16: Điện phân", "level": "VD", "points": 1.0,
                "stem": "Tiến hành điện phân 500 mL dung dịch NaCl 1,0 M (điện cực trơ, có màng ngăn xốp) với cường độ dòng điện không đổi I = 9,65 A trong thời gian t = 2000 giây (hiệu suất dòng điện 100%, coi thể tích dung dịch không đổi).\na) Viết các bán phản ứng tại cathode, anode và phương trình điện phân. Nêu vai trò của màng ngăn xốp.\nb) Tính tổng thể tích khí thu được ở cả hai điện cực (ở đkc) và nồng độ mol của NaOH trong dung dịch sau điện phân.",
                "rubric": [
                    ("3a.1", "Viết đúng bán phản ứng: Cathode (–): 2H~2~O + 2e → H~2~↑ + 2OH^-^; Anode (+): 2Cl^-^ → Cl~2~↑ + 2e.", 0.25),
                    ("3a.2", "Viết đúng PTHH: 2NaCl + 2H~2~O —(đpdd, có màng ngăn)→ 2NaOH + H~2~↑ + Cl~2~↑ và nêu đúng vai trò màng ngăn: ngăn Cl~2~ tiếp xúc, phản ứng với NaOH tạo nước Javel (và ngăn H~2~ trộn lẫn Cl~2~ gây nổ).", 0.25),
                    ("3b.1", "Tính đúng n~e~ = 9,65 × 2000 / 96500 = 0,20 mol < n(NaCl) = 0,50 mol ⇒ n(H~2~) = 0,10 mol; n(Cl~2~) = 0,10 mol ⇒ V(tổng khí) = 0,20 × 24,79 = 4,958 L.", 0.25),
                    ("3b.2", "Tính đúng n(NaOH) = n(OH^-^) = 0,20 mol ⇒ C~M~(NaOH) = 0,20 / 0,5 = 0,40 M.", 0.25)
                ],
                "sol": "a) Quá trình điện phân dung dịch NaCl có màng ngăn:\n   - Tại cathode (cực âm): 2H~2~O + 2e → H~2~↑ + 2OH^-^.\n   - Tại anode (cực dương): 2Cl^-^ → Cl~2~↑ + 2e.\n   - Phương trình điện phân: 2NaCl + 2H~2~O —(đpdd, cmn)→ 2NaOH + H~2~↑ + Cl~2~↑.\n   - Vai trò màng ngăn xốp: Ngăn khí Cl~2~ (sinh ra ở anode) khuếch tán sang phản ứng với dung dịch NaOH (ở cathode) tạo NaClO, đồng thời tách riêng khí H~2~ và Cl~2~ tránh gây nổ.\nb) Số mol NaCl ban đầu: n(NaCl) = 0,5 × 1,0 = 0,50 mol.\n   Số mol electron trao đổi: n~e~ = (9,65 × 2000) / 96500 = 0,20 mol < 0,50 mol (Cl^-^ còn dư).\n   - Tại cathode: n(H~2~) = 0,20 / 2 = 0,10 mol; n(OH^-^) = n(NaOH) = 0,20 mol.\n   - Tại anode: n(Cl~2~) = 0,20 / 2 = 0,10 mol.\n   - Tổng thể tích khí (đkc): V = (0,10 + 0,10) × 24,79 = 4,958 L.\n   - Nồng độ mol của NaOH sau điện phân: C~M~(NaOH) = 0,20 / 0,5 = 0,40 M."
            }
        ]
    },

    # ==========================================================================
    # ĐỀ 03 — MÃ ĐỀ 103
    # ==========================================================================
    {
        "de_num": 3,
        "ma_de": "103",
        "atomic_masses": "H = 1; C = 12; N = 14; O = 16; Al = 27; Fe = 56; Cu = 64; F = 96500 C/mol; V~mol khí (đkc)~ = 24,79 L/mol",
        "p1": [
            {
                "num": 1, "lesson": "Bài 2: Xà phòng và chất giặt rửa", "level": "NB",
                "stem": "Khi giặt quần áo bằng xà phòng trong nước cứng (chứa nhiều ion Ca^2+^, Mg^2+^), tác dụng giặt rửa của xà phòng bị giảm do",
                "opts": [
                    "xà phòng bị thủy phân hoàn toàn thành glycerol.",
                    "ion Ca^2+^, Mg^2+^ tạo muối kết tủa với gốc carboxylate của acid béo.",
                    "xà phòng phản ứng tỏa nhiệt mạnh làm hư hỏng sợi vải.",
                    "xà phòng không tan trong nước ở mọi nhiệt độ."
                ],
                "ans": "B",
                "sol": "Trong nước cứng, các ion Ca^2+^, Mg^2+^ kết hợp với anion RCOO^-^ tạo thành kết tủa (RCOO)~2~Ca, (RCOO)~2~Mg bám lên vải, làm giảm khả năng giặt rửa của xà phòng. Chọn B."
            },
            {
                "num": 2, "lesson": "Bài 5: Saccharose và maltose", "level": "NB",
                "stem": "Chất rắn vị ngọt X có nhiều trong cây mía, củ cải đường và hoa thốt nốt, được dùng rộng rãi trong công nghiệp thực phẩm. Chất X là",
                "opts": ["saccharose.", "maltose.", "cellulose.", "amylose."],
                "ans": "A",
                "sol": "Saccharose là loại đường phổ biến nhất trong tự nhiên, có nhiều trong cây mía, củ cải đường và hoa thốt nốt. Chọn A."
            },
            {
                "num": 3, "lesson": "Bài 6: Tinh bột và cellulose", "level": "TH",
                "stem": "Nhỏ vài giọt dung dịch iodine (I~2~) lên mặt cắt củ khoai lang tươi thấy xuất hiện màu xanh tím. Hiện tượng này xảy ra là do",
                "opts": [
                    "cellulose trong khoai lang phản ứng oxi hóa – khử với iodine.",
                    "glucose trong khoai lang hòa tan iodine tạo dung dịch xanh tím.",
                    "mạch xoắn của amylose trong tinh bột hấp phụ phân tử iodine tạo hợp chất có màu xanh tím.",
                    "tinh bột bị thủy phân ngay lập tức thành maltose khi gặp iodine."
                ],
                "ans": "C",
                "sol": "Phân tử amylose trong tinh bột xoắn lại thành hình lò xo có lỗ rỗng, khi gặp I~2~ sẽ hấp phụ phân tử I~2~ vào trong vòng xoắn tạo hợp chất màu xanh tím đặc trưng. Chọn C."
            },
            {
                "num": 4, "lesson": "Bài 8: Amine", "level": "NB",
                "stem": "Amine nào sau đây là amine bậc ba?",
                "opts": ["C~6~H~5~NH~2~.", "CH~3~NHC~2~H~5~.", "CH~3~CH~2~NH~2~.", "(CH~3~)~3~N."],
                "ans": "D",
                "sol": "(CH~3~)~3~N (trimethylamine) có cả 3 nguyên tử H của NH~3~ đều được thay thế bởi gốc –CH~3~ nên là amine bậc ba. Chọn D."
            },
            {
                "num": 5, "lesson": "Bài 8: Amine", "level": "TH",
                "stem": "Cho dung dịch methylamine (CH~3~NH~2~) tác dụng lần lượt với các chất sau ở điều kiện thường: quỳ tím, dung dịch HCl, dung dịch FeCl~3~, dung dịch NaOH. Số trường hợp xảy ra hiện tượng hóa học là",
                "opts": ["3.", "2.", "1.", "4."],
                "ans": "A",
                "sol": "Dung dịch CH~3~NH~2~ có tính base: (1) làm quỳ tím hóa xanh; (2) phản ứng với HCl tạo muối CH~3~NH~3~Cl; (3) phản ứng với FeCl~3~ tạo kết tủa nâu đỏ Fe(OH)~3~. Không phản ứng với NaOH. Vậy có 3 trường hợp. Chọn A."
            },
            {
                "num": 6, "lesson": "Bài 10: Protein và enzyme", "level": "NB",
                "stem": "Hiện tượng riêu cua nổi lên khi đun nóng nước lọc cua đồng trong nấu ăn là do",
                "opts": [
                    "sự thủy phân chất béo trong cua.",
                    "sự đông tụ protein dưới tác dụng của nhiệt độ.",
                    "phản ứng tráng bạc của carbohydrate.",
                    "sự bay hơi của amine trong thịt cua."
                ],
                "ans": "B",
                "sol": "Trong nước lọc cua đồng có chứa nhiều protein tan được trong nước; khi đun nóng, protein bị đông tụ kết tủa nổi thành mảng riêu cua. Chọn B."
            },
            {
                "num": 7, "lesson": "Bài 12: Đại cương về polymer", "level": "NB",
                "stem": "Monomer dùng để trùng hợp tạo ra polystyrene (PS) có công thức cấu tạo là",
                "opts": [
                    "CH~2~=CH–Cl.",
                    "CH~2~=CH–CN.",
                    "C~6~H~5~–CH=CH~2~.",
                    "CH~2~=CH–CH~3~."
                ],
                "ans": "C",
                "sol": "Polystyrene (PS) được điều chế từ phản ứng trùng hợp styrene có công thức C~6~H~5~–CH=CH~2~. Chọn C."
            },
            {
                "num": 8, "lesson": "Bài 12: Đại cương về polymer", "level": "TH",
                "stem": "Polymer nào sau đây có cấu trúc mạch phân nhánh?",
                "opts": ["Polyethylene.", "Cellulose.", "Poly(vinyl chloride).", "Amylopectin."],
                "ans": "D",
                "sol": "Amylopectin (và glycogen) có cấu trúc mạch phân nhánh. Polyethylene, cellulose, poly(vinyl chloride) có cấu trúc mạch không phân nhánh. Chọn D."
            },
            {
                "num": 9, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Trong pin điện hóa (pin Galvani), tại điện cực âm (anode) luôn xảy ra",
                "opts": [
                    "quá trình oxi hóa.",
                    "quá trình khử.",
                    "sự bám thêm kim loại.",
                    "quá trình trung hòa acid – base."
                ],
                "ans": "A",
                "sol": "Trong cả pin điện hóa lẫn bình điện phân, tại anode luôn xảy ra quá trình oxi hóa (nhường electron), còn tại cathode luôn xảy ra quá trình khử (nhận electron). Chọn A."
            },
            {
                "num": 10, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Vai trò chính của cầu muối (chứa dung dịch KCl hoặc KNO~3~ bão hòa) trong pin Galvani là",
                "opts": [
                    "cung cấp trực tiếp electron cho mạch ngoài.",
                    "khép kín mạch điện và trung hòa điện tích ở hai dung dịch điện cực.",
                    "làm tăng thế điện cực chuẩn của điện cực âm.",
                    "ngăn cản hoàn toàn phản ứng oxi hóa – khử xảy ra trong pin."
                ],
                "ans": "B",
                "sol": "Cầu muối giúp khép kín mạch điện bên trong pin và cho các ion di chuyển qua lại để duy trì sự trung hòa điện tích ở hai dung dịch điện li. Chọn B."
            },
            {
                "num": 11, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "NB",
                "stem": "Ở điều kiện chuẩn, ion kim loại nào sau đây có tính oxi hóa mạnh nhất?",
                "opts": ["Mg^2+^.", "Zn^2+^.", "Ag^+^.", "Fe^2+^."],
                "ans": "C",
                "sol": "Giá trị E^o^ tăng dần: Mg^2+^/Mg (–2,356 V) < Zn^2+^/Zn (–0,762 V) < Fe^2+^/Fe (–0,440 V) < Ag^+^/Ag (+0,799 V). Do đó ion Ag^+^ có tính oxi hóa mạnh nhất. Chọn C."
            },
            {
                "num": 12, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "TH",
                "stem": "Cho pin điện hóa chuẩn tạo bởi hai cặp oxi hóa – khử Ni^2+^/Ni (E^o^ = –0,257 V) và Cu^2+^/Cu (E^o^ = +0,340 V). Phát biểu nào sau đây đúng?",
                "opts": [
                    "Điện cực Cu là cực âm (anode), điện cực Ni là cực dương (cathode).",
                    "Sức điện động chuẩn của pin Ni – Cu bằng 0,083 V.",
                    "Phương trình phản ứng trong pin là Cu + Ni^2+^ → Cu^2+^ + Ni.",
                    "Khi pin hoạt động, khối lượng điện cực Ni giảm dần còn khối lượng điện cực Cu tăng dần."
                ],
                "ans": "D",
                "sol": "Vì E^o^(Ni^2+^/Ni) = –0,257 V < E^o^(Cu^2+^/Cu) = +0,340 V:\n- Anode (cực âm) là Ni: Ni → Ni^2+^ + 2e (thanh Ni bị tan, khối lượng giảm).\n- Cathode (cực dương) là Cu: Cu^2+^ + 2e → Cu (Cu bám thêm, khối lượng tăng).\n- E^o^~pin~ = 0,340 – (–0,257) = 0,597 V. Chọn D."
            },
        ],
        "p2": [
            {
                "num": 1,
                "topic": "Chủ đề 4: Polymer (a, b: Bài 13 - Biết; c, d: Bài 12 - Hiểu)",
                "stem": "Cao su thiên nhiên và các loại cao su tổng hợp (như cao su buna, cao su buna-S, cao su isoprene) cùng vật liệu composite được ứng dụng rộng rãi trong sản xuất săm lốp ô tô, linh kiện kĩ thuật và xây dựng.",
                "items": [
                    ("a", "Cao su là vật liệu polymer có tính đàn hồi — có khả năng biến dạng khi chịu lực tác dụng bên ngoài và trở lại dạng ban đầu khi thôi tác dụng lực.", True, "Bài 13 - NB",
                     "Đúng. Tính đàn hồi là đặc trưng cơ bản của vật liệu cao su."),
                    ("b", "Vật liệu composite được tổ hợp từ ít nhất hai vật liệu khác nhau (thường gồm vật liệu cốt và vật liệu nền) nhằm tạo ra vật liệu mới có tính chất vượt trội hơn các vật liệu thành phần.", True, "Bài 13 - NB",
                     "Đúng. Đây là định nghĩa chuẩn về vật liệu composite."),
                    ("c", "Cao su thiên nhiên là polymer của isoprene, có tất cả các liên kết đôi trong mạch đều mang cấu hình trans.", False, "Bài 12 - TH",
                     "Sai. Trong phân tử cao su thiên nhiên (polyisoprene), các mắt xích isoprene đều có cấu hình cis (cis-1,4-polyisoprene)."),
                    ("d", "Cao su buna được tổng hợp từ phản ứng trùng hợp buta-1,3-diene có xúc tác Na, nhiệt độ và áp suất thích hợp.", True, "Bài 12 - TH",
                     "Đúng. nCH~2~=CH–CH=CH~2~ —(Na, t^o^, p)→ (–CH~2~–CH=CH–CH~2~–)~n~ (cao su buna).")
                ]
            },
            {
                "num": 2,
                "topic": "Chủ đề 5: Pin điện và điện phân (a, b: Bài 15 - Biết; c, d: Bài 16 - Hiểu)",
                "stem": "Trong kĩ thuật điện hóa hiện đại, pin Lithium-ion được sử dụng phổ biến cho điện thoại, xe điện; còn phương pháp điện phân được dùng rộng rãi để điều chế kim loại hoạt động mạnh (Na, Al) và mạ kim loại bảo vệ chống ăn mòn.",
                "items": [
                    ("a", "Pin Lithium-ion và acquy chì đều là các nguồn điện thứ cấp (có thể sạc lại nhiều lần).", True, "Bài 15 - NB",
                     "Đúng. Acquy chì và pin Li-ion đều có thể nạp điện lại sau khi phóng điện."),
                    ("b", "Trong pin Galvani chuẩn, nồng độ dung dịch chất điện li ở mỗi bán pin phải bằng 0,1 M.", False, "Bài 15 - NB",
                     "Sai. Ở điều kiện chuẩn của pin điện hóa, nồng độ ion trong dung dịch điện li là 1 M (áp suất khí 1 bar, nhiệt độ 25 ^o^C)."),
                    ("c", "Để mạ một lớp bạc (Ag) lên bề mặt chiếc thìa bằng đồng (Cu) theo phương pháp điện phân, người ta mắc chiếc thìa đồng làm cathode (cực âm) và thanh bạc làm anode (cực dương) trong dung dịch muối Ag^+^.", True, "Bài 16 - TH",
                     "Đúng. Vật cần mạ (thìa đồng) nối với cực âm (cathode) để ion Ag^+^ bị khử bám đều lên bề mặt; kim loại dùng để mạ (Ag) nối với cực dương (anode tan)."),
                    ("d", "Để điều chế kim loại nhôm (Al) trong công nghiệp, người ta tiến hành điện phân dung dịch AlCl~3~ với điện cực trơ.", False, "Bài 16 - TH",
                     "Sai. Al là kim loại hoạt động mạnh, khi điện phân dung dịch AlCl~3~ thì H~2~O bị khử trước ion Al^3+^ ở cathode nên không thu được Al. Công nghiệp điều chế Al bằng điện phân nóng chảy Al~2~O~3~.")
                ]
            }
        ],
        "p3": [
            {
                "num": 1, "lesson": "Bài 1: Ester – Lipid", "level": "TH",
                "stem": "Cho 44,5 gam tristearin ((C~17~H~35~COO)~3~C~3~H~5~, M = 890 g/mol) tác dụng hoàn toàn với dung dịch NaOH dư, đun nóng. Tính khối lượng glycerol (C~3~H~5~(OH)~3~) thu được (theo gam).",
                "ans": "4,6",
                "sol": "n(tristearin) = 44,5 / 890 = 0,05 mol.\nPhương trình: (C~17~H~35~COO)~3~C~3~H~5~ + 3NaOH → 3C~17~H~35~COONa + C~3~H~5~(OH)~3~.\n⇒ n(glycerol) = 0,05 mol ⇒ m(glycerol) = 0,05 × 92 = 4,6 gam."
            },
            {
                "num": 2, "lesson": "Bài 4: Giới thiệu về carbohydrate. Glucose và fructose", "level": "NB",
                "stem": "Phân tử khối (theo amu) của fructose (C~6~H~12~O~6~) bằng bao nhiêu?",
                "ans": "180",
                "sol": "Fructose có công thức phân tử C~6~H~12~O~6~ ⇒ M = 6×12 + 12×1 + 6×16 = 180 amu. Đáp số: 180."
            },
            {
                "num": 3, "lesson": "Bài 9: Amino acid và peptide", "level": "NB",
                "stem": "Số nguyên tử carbon có trong một phân tử lysine (H~2~N–[CH~2~]~4~–CH(NH~2~)–COOH) bằng bao nhiêu?",
                "ans": "6",
                "sol": "Công thức phân tử của lysine là C~6~H~14~N~2~O~2~ (gồm 4 C trong [CH~2~]~4~, 1 C ở nhóm –CH(NH~2~)– và 1 C ở nhóm –COOH) ⇒ có 6 nguyên tử carbon. Đáp số: 6."
            },
            {
                "num": 4, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "TH",
                "stem": "Cho dãy các kim loại: Mg, Zn, Fe, Cu, Ag và thế điện cực chuẩn: E^o^(Mg^2+^/Mg) = –2,356 V; E^o^(Zn^2+^/Zn) = –0,762 V; E^o^(Fe^2+^/Fe) = –0,440 V; E^o^(2H^+^/H~2~) = 0,000 V; E^o^(Cu^2+^/Cu) = +0,340 V; E^o^(Ag^+^/Ag) = +0,799 V. Ở điều kiện chuẩn, có bao nhiêu kim loại trong dãy trên khử được ion H^+^ trong dung dịch HCl loãng thành khí H~2~?",
                "ans": "3",
                "sol": "Các kim loại có E^o^(M^n+^/M) < E^o^(2H^+^/H~2~) = 0,000 V sẽ khử được H^+^ thành H~2~: gồm Mg, Zn và Fe (3 kim loại). Cu và Ag có E^o^ > 0 nên không phản ứng với dung dịch HCl loãng. Đáp số: 3."
            }
        ],
        "p4": [
            {
                "num": 1, "lesson": "Bài 13: Vật liệu polymer", "level": "VD", "points": 1.0,
                "stem": "Cao su buna-S được tổng hợp bằng phản ứng đồng trùng hợp giữa buta-1,3-diene (CH~2~=CH–CH=CH~2~) và styrene (C~6~H~5~–CH=CH~2~), có tính đàn hồi cao, chống mài mòn tốt nên được dùng chủ yếu để sản xuất lốp xe.\na) Viết phương trình hóa học tổng hợp cao su buna-S (tỉ lệ mol 1 : 1) và giải thích vì sao cao su sau khi lưu hóa có tính đàn hồi, chịu nhiệt và bền cơ học hơn cao su chưa lưu hóa.\nb) Tiến hành đồng trùng hợp 424 kg hỗn hợp gồm buta-1,3-diene và styrene theo đúng tỉ lệ mol 2 : 1 với hiệu suất phản ứng đạt 80%. Tính khối lượng mỗi monomer trong hỗn hợp ban đầu và khối lượng cao su buna-S thu được (theo kg).",
                "rubric": [
                    ("1a.1", "Viết đúng PTHH đồng trùng hợp tạo cao su buna-S: nCH~2~=CH–CH=CH~2~ + nC~6~H~5~–CH=CH~2~ —(Na, t^o^, p)→ (–CH~2~–CH=CH–CH~2~–CH(C~6~H~5~)–CH~2~–)~n~.", 0.25),
                    ("1a.2", "Giải thích đúng: Khi lưu hóa, nguyên tử S tạo các cầu nối disulfide (–S–S–) nối các mạch polymer thành mạng không gian làm hạn chế sự trượt giữa các mạch, tăng độ bền cơ học, độ đàn hồi và chịu nhiệt.", 0.25),
                    ("1b.1", "Đặt số kmol styrene là x ⇒ số kmol buta-1,3-diene là 2x. Giải 2x×54 + x×104 = 424 ⇒ x = 2 kmol ⇒ m(buta-1,3-diene) = 4 × 54 = 216 kg; m(styrene) = 2 × 104 = 208 kg.", 0.25),
                    ("1b.2", "Tính đúng khối lượng cao su buna-S thu được (vì phản ứng đồng trùng hợp bảo toàn khối lượng): m(buna-S) = 424 × 80% = 339,2 kg.", 0.25)
                ],
                "sol": "a) Phương trình đồng trùng hợp tạo cao su buna-S:\n   nCH~2~=CH–CH=CH~2~ + nC~6~H~5~–CH=CH~2~ —(Na, t^o^, p)→ (–CH~2~–CH=CH–CH~2~–CH(C~6~H~5~)–CH~2~–)~n~\n   Giải thích: Khi lưu hóa cao su với lưu huỳnh, các cầu nối –S–S– liên kết các mạch polymer lại với nhau tạo thành cấu trúc mạng không gian. Nhờ đó các mạch phân tử không bị trượt lên nhau khi kéo giãn, giúp cao su lưu hóa đàn hồi hơn, bền cơ học, chịu nhiệt và ít bị hòa tan hơn.\nb) Gọi số kmol styrene là x ⇒ số kmol buta-1,3-diene là 2x.\n   Ta có: 2x × 54 + x × 104 = 424 ⇒ 212x = 424 ⇒ x = 2 kmol.\n   - Khối lượng buta-1,3-diene: m = 4 × 54 = 216 kg.\n   - Khối lượng styrene: m = 2 × 104 = 208 kg.\n   - Vì phản ứng đồng trùng hợp không tách phân tử nhỏ (bảo toàn khối lượng) với H = 80%:\n     m(cao su buna-S) = 424 × 80% = 339,2 kg."
            },
            {
                "num": 2, "lesson": "Bài 15: Thế điện cực và nguồn điện hóa học", "level": "VD", "points": 1.0,
                "stem": "Thiết lập một pin Galvani ở điều kiện chuẩn từ hai điện cực Fe^2+^/Fe và Cu^2+^/Cu (ban đầu thanh Fe và thanh Cu có khối lượng bằng nhau). Biết E^o^(Fe^2+^/Fe) = –0,440 V và E^o^(Cu^2+^/Cu) = +0,340 V.\na) Xác định cực âm (anode), cực dương (cathode); viết các bán phản ứng tại mỗi điện cực, phương trình hóa học trong pin và tính sức điện động chuẩn E^o^~pin~.\nb) Cho pin hoạt động liên tục với cường độ dòng điện không đổi I = 0,965 A trong thời gian t = 10000 giây (hiệu suất dòng điện 100%). Tính độ chênh lệch khối lượng giữa hai thanh điện cực sau thời gian trên.",
                "rubric": [
                    ("2a.1", "Xác định đúng: Anode (–) là Fe; Cathode (+) là Cu. Viết đúng 2 bán phản ứng: Anode: Fe → Fe^2+^ + 2e; Cathode: Cu^2+^ + 2e → Cu.", 0.25),
                    ("2a.2", "Viết đúng PTHH: Fe(s) + Cu^2+^(aq) → Fe^2+^(aq) + Cu(s) và tính đúng E^o^~pin~ = 0,340 – (–0,440) = 0,780 V.", 0.25),
                    ("2b.1", "Tính đúng n~e~ = I.t / F = 0,965 × 10000 / 96500 = 0,10 mol ⇒ n(Fe tan) = n(Cu bám) = 0,05 mol.", 0.25),
                    ("2b.2", "Tính đúng thanh Fe giảm 0,05 × 56 = 2,80 gam; thanh Cu tăng 0,05 × 64 = 3,20 gam ⇒ độ chênh lệch khối lượng giữa hai thanh là 3,20 + 2,80 = 6,00 gam (thanh Cu nặng hơn thanh Fe 6,00 gam).", 0.25)
                ],
                "sol": "a) Vì E^o^(Fe^2+^/Fe) = –0,440 V < E^o^(Cu^2+^/Cu) = +0,340 V:\n   - Anode (cực âm): điện cực Fe. Quá trình oxi hóa: Fe(s) → Fe^2+^(aq) + 2e.\n   - Cathode (cực dương): điện cực Cu. Quá trình khử: Cu^2+^(aq) + 2e → Cu(s).\n   - Phương trình hóa học trong pin: Fe(s) + Cu^2+^(aq) → Fe^2+^(aq) + Cu(s).\n   - Sức điện động chuẩn: E^o^~pin~ = 0,340 – (–0,440) = 0,780 V.\nb) Số mol electron trao đổi trong 10000 giây:\n   n~e~ = (I × t) / F = (0,965 × 10000) / 96500 = 0,10 mol.\n   - Ở anode: n(Fe tan) = 0,10 / 2 = 0,05 mol ⇒ khối lượng thanh Fe giảm: 0,05 × 56 = 2,80 gam.\n   - Ở cathode: n(Cu bám) = 0,10 / 2 = 0,05 mol ⇒ khối lượng thanh Cu tăng: 0,05 × 64 = 3,20 gam.\n   - Ban đầu hai thanh nặng bằng nhau (m~0~), sau khi pin hoạt động:\n     m(Cu) – m(Fe) = (m~0~ + 3,20) – (m~0~ – 2,80) = 6,00 gam.\n   Vậy thanh Cu nặng hơn thanh Fe đúng 6,00 gam."
            },
            {
                "num": 3, "lesson": "Bài 16: Điện phân", "level": "VD", "points": 1.0,
                "stem": "Trong công nghiệp, kim loại nhôm (Al) được sản xuất bằng phương pháp điện phân nóng chảy Al~2~O~3~ có mặt cryolite (Na~3~AlF~6~) với điện cực than chì.\na) Viết các bán phản ứng xảy ra tại cathode, anode và phương trình điện phân Al~2~O~3~ nóng chảy. Nêu 2 vai trò chính của cryolite trong quá trình điện phân.\nb) Một bể điện phân hoạt động liên tục với cường độ dòng điện I = 96500 A trong thời gian 1 giờ (3600 giây), hiệu suất dòng điện đạt 90%. Tính khối lượng nhôm (theo kg) thu được ở cathode.",
                "rubric": [
                    ("3a.1", "Viết đúng bán phản ứng tại 2 điện cực: Cathode (–): Al^3+^ + 3e → Al; Anode (+): 2O^2-^ → O~2~↑ + 4e và PTHH: 2Al~2~O~3~ —(đpnc, cryolite)→ 4Al + 3O~2~↑.", 0.25),
                    ("3a.2", "Nêu đúng 2 vai trò của cryolite (Na~3~AlF~6~): (1) Hạ nhiệt độ nóng chảy của Al~2~O~3~ từ khoảng 2050 ^o^C xuống khoảng 900–950 ^o^C giúp tiết kiệm năng lượng; (2) Tăng độ dẫn điện của hỗn hợp nóng chảy (và tạo lớp màng ngăn Al lỏng bị oxi hóa bởi O~2~ không khí).", 0.25),
                    ("3b.1", "Tính đúng n~e~ = I.t / F = 96500 × 3600 / 96500 = 3600 mol ⇒ n(Al lý thuyết) = 3600 / 3 = 1200 mol = 1,2 kmol ⇒ m(Al lý thuyết) = 1,2 × 27 = 32,4 kg.", 0.25),
                    ("3b.2", "Với hiệu suất dòng điện 90%, tính đúng khối lượng Al thực tế thu được: m(Al) = 32,4 × 90% = 29,16 kg.", 0.25)
                ],
                "sol": "a) Quá trình điện phân nóng chảy Al~2~O~3~:\n   - Tại cathode (cực âm): Al^3+^ + 3e → Al.\n   - Tại anode (cực dương): 2O^2-^ → O~2~↑ + 4e.\n   - Phương trình điện phân: 2Al~2~O~3~ —(đpnc, cryolite)→ 4Al + 3O~2~↑.\n   - Hai vai trò chính của cryolite (Na~3~AlF~6~):\n     (1) Hạ nhiệt độ nóng chảy của Al~2~O~3~ từ khoảng 2050 ^o^C xuống khoảng 900–950 ^o^C, giúp tiết kiệm đáng kể điện năng.\n     (2) Làm tăng độ dẫn điện của hỗn hợp nóng chảy (đồng thời chất lỏng nhẹ nổi lên trên bảo vệ Al nóng chảy khỏi bị oxi hóa bởi O~2~ không khí).\nb) Số mol electron truyền qua bể điện phân trong 1 giờ (3600 giây):\n   n~e~ = (I × t) / F = (96500 × 3600) / 96500 = 3600 mol.\n   Số mol Al thu được theo lý thuyết: n(Al LT) = 3600 / 3 = 1200 mol = 1,2 kmol.\n   Khối lượng Al theo lý thuyết: m(Al LT) = 1,2 × 27 = 32,4 kg.\n   Với hiệu suất dòng điện 90%, khối lượng Al thực tế thu được:\n   m(Al TT) = 32,4 × 90% = 29,16 kg."
            }
        ]
    }
]


# ==============================================================================
# KIỂM CHỨNG MA TRẬN TỰ ĐỘNG
# ==============================================================================

def verify_exams():
    all_stems = set()
    for ex in EXAMS:
        assert len(ex["p1"]) == 12, f"De {ex['de_num']}: P1 must be 12"
        assert len(ex["p2"]) == 2, f"De {ex['de_num']}: P2 must be 2"
        assert len(ex["p3"]) == 4, f"De {ex['de_num']}: P3 must be 4"
        assert len(ex["p4"]) == 3, f"De {ex['de_num']}: P4 must be 3"

        p1_nb = sum(1 for q in ex["p1"] if q["level"] == "NB")
        p1_th = sum(1 for q in ex["p1"] if q["level"] == "TH")
        assert (p1_nb, p1_th) == (8, 4), f"De {ex['de_num']}: P1 levels {(p1_nb, p1_th)}"

        ans_dist = {k: sum(1 for q in ex["p1"] if q["ans"] == k) for k in "ABCD"}
        assert all(v == 3 for v in ans_dist.values()), f"De {ex['de_num']}: uneven ans dist {ans_dist}"

        p2_nb = sum(1 for q in ex["p2"] for it in q["items"] if "NB" in it[3])
        p2_th = sum(1 for q in ex["p2"] for it in q["items"] if "TH" in it[3])
        assert (p2_nb, p2_th) == (4, 4), f"De {ex['de_num']}: P2 levels {(p2_nb, p2_th)}"

        p3_nb = sum(1 for q in ex["p3"] if q["level"] == "NB")
        p3_th = sum(1 for q in ex["p3"] if q["level"] == "TH")
        assert (p3_nb, p3_th) == (2, 2), f"De {ex['de_num']}: P3 levels {(p3_nb, p3_th)}"

        for q in ex["p4"]:
            total_pt = round(sum(r[2] for r in q["rubric"]), 4)
            assert total_pt == 1.0, f"De {ex['de_num']} P4 Q{q['num']}: rubric sum={total_pt}"

        for q in ex["p1"] + ex["p2"] + ex["p3"] + ex["p4"]:
            st = q["stem"].strip()
            assert st not in all_stems, f"Duplicate stem: {st[:60]}"
            all_stems.add(st)
    print("[OK] Matrix verification passed 100% for all 3 exams (0 duplicates, 40/30/30 cognitive ratio, balanced A/B/C/D).")


# ==============================================================================
# HÀM HỖ TRỢ ĐỊNH DẠNG WORD CHUẨN FORM ĐỀ KIỂM TRA
# ==============================================================================

def add_rich_chem_runs(p, text, bold=False, italic=False, underline=False, color=None, size=11.5):
    """Hiển thị văn bản với chỉ số dưới (~...~) và chỉ số trên (^...^)."""
    if not text:
        return
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run()
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r.underline = underline
        if color:
            r.font.color.rgb = color
        if tok.startswith('~') and tok.endswith('~') and len(tok) > 2:
            r.text = tok[1:-1]
            r.font.subscript = True
        elif tok.startswith('^') and tok.endswith('^') and len(tok) > 2:
            r.text = tok[1:-1]
            r.font.superscript = True
        else:
            r.text = tok


def add_p_border_bottom(p, color="CCCCCC", sz="4"):
    pPr = p._element.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/></w:pBdr>'))


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_table_borders(table, color="888888", sz="4"):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    ))


def setup_doc_style(doc):
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(11.5)
    style.paragraph_format.line_spacing = 1.15

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(1.5)
        section.right_margin = Cm(1.5)
        section.header_distance = Cm(0.6)
        section.footer_distance = Cm(0.6)
        section.different_first_page_header_footer = False

        # Header: Bảng 1x2, rộng 18.0 cm, viền dưới #8BC390
        header = section.header
        header.is_linked_to_previous = False
        for p in list(header.paragraphs):
            p._element.getparent().remove(p._element)
        htbl = header.add_table(rows=1, cols=2, width=Cm(18.0))
        htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        htbl._tbl.tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
            f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="4" w:color="8BC390"/>'
            f'</w:tblBorders>'
        ))
        c0, c1 = htbl.cell(0, 0), htbl.cell(0, 1)
        c0.width, c1.width = Cm(8.5), Cm(9.5)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run("Tài liệu lưu hành nội bộ")
        r0.italic = True
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(10)
        r0.font.color.rgb = COLOR_HF_RED

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(2)
        for txt, bld in [("Thầy ", False), ("TRẦN VĂN THẠNH", True), (" - 0777.470.803", False)]:
            rx = p1.add_run(txt)
            rx.bold = bld
            rx.font.name = "Times New Roman"
            rx.font.size = Pt(10)
            rx.font.color.rgb = COLOR_HF_RED

        # Footer: Bảng 1x2, rộng 18.0 cm, viền trên #8BC390
        footer = section.footer
        footer.is_linked_to_previous = False
        for p in list(footer.paragraphs):
            p._element.getparent().remove(p._element)
        ftbl = footer.add_table(rows=1, cols=2, width=Cm(18.0))
        ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        ftbl._tbl.tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="4" w:color="8BC390"/>'
            f'<w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
            f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            f'</w:tblBorders>'
        ))
        fc0, fc1 = ftbl.cell(0, 0), ftbl.cell(0, 1)
        fc0.width, fc1.width = Cm(15.0), Cm(3.0)
        fp0 = fc0.paragraphs[0]
        fp0.paragraph_format.space_before = Pt(2)
        fr0 = fp0.add_run("CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế   |   CS2: 24 Đặng Thái Thân, TP Huế")
        fr0.italic = True
        fr0.font.name = "Times New Roman"
        fr0.font.size = Pt(9.5)
        fr0.font.color.rgb = COLOR_HF_RED

        fp1 = fc1.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fp1.paragraph_format.space_before = Pt(2)
        fr1 = fp1.add_run("Trang ")
        fr1.bold = True
        fr1.font.name = "Times New Roman"
        fr1.font.size = Pt(10)
        fr1.font.color.rgb = COLOR_HF_RED
        r_pg = fp1.add_run()
        r_pg.bold = True
        r_pg.font.name = "Times New Roman"
        r_pg.font.size = Pt(10)
        r_pg.font.color.rgb = COLOR_HF_RED
        r_pg._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
        r_pg._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))
        r_pg._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
        r_pg._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def add_exam_title_block(doc, ex, is_teacher):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    ))
    c0, c1 = tbl.cell(0, 0), tbl.cell(0, 1)
    c0.width, c1.width = Cm(7.2), Cm(10.8)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(1)
    for txt, sz, bld, itl in [
        ("SỞ GIÁO DỤC VÀ ĐÀO TẠO TP HUẾ\n", 10.5, True, False),
        (f"ĐỀ CHÍNH THỨC — ĐỀ SỐ {ex['de_num']:02d}\n", 10.5, True, False),
        ("(Đề kiểm tra có 04 trang)", 9.5, False, True),
    ]:
        r = p0.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld
        r.italic = itl

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(1)
    for txt, sz, bld, itl in [
        ("ĐỀ KIỂM TRA CUỐI KỲ I – NĂM HỌC 2026 – 2027\n", 11, True, False),
        ("MÔN: HOÁ HỌC – LỚP 12\n", 11, True, False),
        (f"Thời gian làm bài: 45 phút (không kể thời gian phát đề)  |  MÃ ĐỀ: {ex['ma_de']}", 9.5, True, True),
    ]:
        r = p1.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld
        r.italic = itl

    if is_teacher:
        pgv = doc.add_paragraph()
        pgv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pgv.paragraph_format.space_before = Pt(3)
        pgv.paragraph_format.space_after = Pt(2)
        rgv = pgv.add_run("(BẢN GIÁO VIÊN – CÓ ĐÁP ÁN, LỜI GIẢI CHI TIẾT VÀ BIỂU ĐIỂM)")
        rgv.font.name = "Times New Roman"
        rgv.font.size = Pt(11)
        rgv.bold = True
        rgv.font.color.rgb = COLOR_CORRECT

    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(2)
    for txt, bld in [
        ("Họ, tên thí sinh: ", True), (".................................................................  ", False),
        ("Lớp: ", True), ("..............  ", False),
        ("Số báo danh: ", True), ("..................", False),
    ]:
        r = p_info.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10.5)
        r.bold = bld

    p_mass = doc.add_paragraph()
    p_mass.paragraph_format.space_before = Pt(0)
    p_mass.paragraph_format.space_after = Pt(4)
    add_rich_chem_runs(p_mass, f"(Cho biết nguyên tử khối và hằng số: {ex['atomic_masses']}).", italic=True, size=10)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color="BDBDBD", sz="4")


def add_section_heading(doc, title, subtitle):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11.5)
    r.bold = True
    r.font.color.rgb = COLOR_PRIMARY

    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(4)
    p2.paragraph_format.keep_with_next = True
    r2 = p2.add_run(subtitle)
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(10.5)
    r2.italic = True


def add_p1_options(doc, opts, ans_letter, is_teacher):
    """Bố trí phương án A, B, C, D bằng Paragraph + Tab Stops (TUYỆT ĐỐI KHÔNG DÙNG TABLE)."""
    labels = ["A", "B", "C", "D"]
    max_len = max(len(o) for o in opts)

    def write_opt(p, idx, prepend_tab=False):
        if prepend_tab:
            p.add_run("\t")
        lbl = labels[idx]
        is_corr = is_teacher and (lbl == ans_letter)
        col = COLOR_CORRECT if is_corr else None
        rl = p.add_run(f"{lbl}. ")
        rl.font.name = "Times New Roman"
        rl.font.size = Pt(11.5)
        rl.bold = True
        rl.underline = is_corr
        if col:
            rl.font.color.rgb = col
        add_rich_chem_runs(p, opts[idx], bold=is_corr, color=col, size=11.5)

    if max_len <= 19:
        # 1 hàng 4 cột (Tab stops: 4.5, 9.0, 13.5 cm)
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Cm(0.3)
        p.paragraph_format.tab_stops.clear_all()
        for pos in (4.5, 9.0, 13.5):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(pos), WD_TAB_ALIGNMENT.LEFT)
        for i in range(4):
            write_opt(p, i, prepend_tab=(i > 0))
    elif max_len <= 42:
        # 2 hàng × 2 cột (Tab stop: 9.0 cm)
        for row_idxs in ((0, 1), (2, 3)):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2 if row_idxs[0] == 0 else 3)
            p.paragraph_format.left_indent = Cm(0.3)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
            write_opt(p, row_idxs[0], prepend_tab=False)
            write_opt(p, row_idxs[1], prepend_tab=True)
    else:
        # 4 hàng dọc (1 cột)
        for i in range(4):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(2 if i < 3 else 3)
            p.paragraph_format.left_indent = Cm(0.5)
            write_opt(p, i, prepend_tab=False)


def add_solution_paragraph(doc, title_label, sol_text):
    """Trình bày lời giải chi tiết dạng Paragraph thụt lề 0.6 cm, không dùng Table."""
    lines = sol_text.split("\n")
    for idx, line in enumerate(lines):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.space_before = Pt(1 if idx == 0 else 0)
        p.paragraph_format.space_after = Pt(4 if idx == len(lines) - 1 else 1)
        if idx == 0:
            rt = p.add_run(f"{title_label}: ")
            rt.font.name = "Times New Roman"
            rt.font.size = Pt(10.5)
            rt.bold = True
            rt.font.color.rgb = COLOR_SOLUTION
        add_rich_chem_runs(p, line, italic=False, size=10.5)


def build_exam_docx(ex, is_teacher):
    doc = docx.Document()
    setup_doc_style(doc)
    add_exam_title_block(doc, ex, is_teacher)

    # ---- PHẦN I ----
    add_section_heading(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm)",
        "Thí sinh trả lời từ Câu 1 đến Câu 12. Mỗi câu hỏi thí sinh chỉ chọn một phương án (0,25 điểm/câu)."
    )
    for q in ex["p1"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        rnum = p.add_run(f"Câu {q['num']}. ")
        rnum.font.name = "Times New Roman"
        rnum.font.size = Pt(11.5)
        rnum.bold = True
        if is_teacher:
            rtag = p.add_run(f"[{q['lesson']} – {q['level']}] ")
            rtag.font.name = "Times New Roman"
            rtag.font.size = Pt(10)
            rtag.bold = True
            rtag.font.color.rgb = COLOR_TAG
        add_rich_chem_runs(p, q["stem"], size=11.5)
        add_p1_options(doc, q["opts"], q["ans"], is_teacher)
        if is_teacher:
            add_solution_paragraph(doc, f"Hướng dẫn giải (Đáp án {q['ans']})", q["sol"])

    # ---- PHẦN II ----
    add_section_heading(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai (2,0 điểm)",
        "Thí sinh trả lời từ Câu 1 đến Câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai."
    )
    for q in ex["p2"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        rnum = p.add_run(f"Câu {q['num']}. ")
        rnum.font.name = "Times New Roman"
        rnum.font.size = Pt(11.5)
        rnum.bold = True
        if is_teacher:
            rtag = p.add_run(f"[{q['topic']}] ")
            rtag.font.name = "Times New Roman"
            rtag.font.size = Pt(10)
            rtag.bold = True
            rtag.font.color.rgb = COLOR_TAG
        add_rich_chem_runs(p, q["stem"], size=11.5)

        for lbl, text, is_true, tag, sol in q["items"]:
            pi = doc.add_paragraph()
            pi.paragraph_format.left_indent = Cm(0.4)
            pi.paragraph_format.space_before = Pt(1)
            pi.paragraph_format.space_after = Pt(1.5)
            rl = pi.add_run(f"{lbl}) ")
            rl.font.name = "Times New Roman"
            rl.font.size = Pt(11.5)
            rl.bold = True
            if is_teacher:
                ra = pi.add_run(f"[{'ĐÚNG' if is_true else 'SAI'} | {tag}] ")
                ra.font.name = "Times New Roman"
                ra.font.size = Pt(10)
                ra.bold = True
                ra.font.color.rgb = COLOR_CORRECT if is_true else COLOR_TAG
            add_rich_chem_runs(pi, text, size=11.5)
            if is_teacher:
                add_solution_paragraph(doc, f"Giải thích ý {lbl})", sol)

    # ---- PHẦN III ----
    add_section_heading(
        doc,
        "PHẦN III. Câu trắc nghiệm trả lời ngắn (2,0 điểm)",
        "Thí sinh trả lời từ Câu 1 đến Câu 4 (0,5 điểm/câu)."
    )
    for q in ex["p3"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(2)
        rnum = p.add_run(f"Câu {q['num']}. ")
        rnum.font.name = "Times New Roman"
        rnum.font.size = Pt(11.5)
        rnum.bold = True
        if is_teacher:
            rtag = p.add_run(f"[{q['lesson']} – {q['level']}] ")
            rtag.font.name = "Times New Roman"
            rtag.font.size = Pt(10)
            rtag.bold = True
            rtag.font.color.rgb = COLOR_TAG
        add_rich_chem_runs(p, q["stem"], size=11.5)

        if is_teacher:
            pa = doc.add_paragraph()
            pa.paragraph_format.left_indent = Cm(0.6)
            pa.paragraph_format.space_before = Pt(1)
            pa.paragraph_format.space_after = Pt(1)
            r1 = pa.add_run("Đáp số: ")
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(11)
            r1.bold = True
            r1.font.color.rgb = COLOR_CORRECT
            r2 = pa.add_run(q["ans"])
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(11)
            r2.bold = True
            r2.font.color.rgb = COLOR_CORRECT
            add_solution_paragraph(doc, "Lời giải chi tiết", q["sol"])
        else:
            pans = doc.add_paragraph()
            pans.paragraph_format.left_indent = Cm(0.5)
            pans.paragraph_format.space_before = Pt(1)
            pans.paragraph_format.space_after = Pt(3)
            ra = pans.add_run("Đáp số: ..............................")
            ra.font.name = "Times New Roman"
            ra.font.size = Pt(11)
            ra.italic = True

    # ---- PHẦN IV: TỰ LUẬN ----
    add_section_heading(
        doc,
        "PHẦN IV. Tự luận (3,0 điểm)",
        "Thí sinh trình bày lời giải chi tiết từ Câu 1 đến Câu 3 (1,0 điểm/câu)."
    )
    for q in ex["p4"]:
        lines = q["stem"].split("\n")
        for idx, ln in enumerate(lines):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3 if idx == 0 else 1)
            p.paragraph_format.space_after = Pt(1.5)
            if idx == 0:
                rnum = p.add_run(f"Câu {q['num']} ({q['points']:.1f} điểm). ".replace(".", ","))
                rnum.font.name = "Times New Roman"
                rnum.font.size = Pt(11.5)
                rnum.bold = True
                if is_teacher:
                    rtag = p.add_run(f"[{q['lesson']} – {q['level']}] ")
                    rtag.font.name = "Times New Roman"
                    rtag.font.size = Pt(10)
                    rtag.bold = True
                    rtag.font.color.rgb = COLOR_TAG
            else:
                p.paragraph_format.left_indent = Cm(0.4)
            add_rich_chem_runs(p, ln, size=11.5)

        if is_teacher:
            add_solution_paragraph(doc, "Lời giải chi tiết", q["sol"])
            # Biểu điểm chi tiết (dạng đoạn văn bản thụt lề, KHÔNG dùng table theo Rule 1.7)
            pr = doc.add_paragraph()
            pr.paragraph_format.left_indent = Cm(0.6)
            pr.paragraph_format.space_before = Pt(2)
            pr.paragraph_format.space_after = Pt(1)
            rr = pr.add_run("Biểu điểm chấm chi tiết (1,0 điểm):")
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(10.5)
            rr.bold = True
            rr.font.color.rgb = COLOR_CORRECT
            for code, desc, pt in q["rubric"]:
                pri = doc.add_paragraph()
                pri.paragraph_format.left_indent = Cm(0.9)
                pri.paragraph_format.space_before = Pt(0)
                pri.paragraph_format.space_after = Pt(1.5)
                pt_str = f"{pt:.2f}".replace(".", ",")
                r_pt = pri.add_run(f"• [{code} — {pt_str} điểm]: ")
                r_pt.font.name = "Times New Roman"
                r_pt.font.size = Pt(10.5)
                r_pt.bold = True
                r_pt.font.color.rgb = COLOR_TAG
                add_rich_chem_runs(pri, desc, size=10.5)
        else:
            # Dòng chấm làm bài cho Bản Học sinh
            for _ in range(5):
                pd = doc.add_paragraph()
                pd.paragraph_format.space_before = Pt(2)
                pd.paragraph_format.space_after = Pt(2)
                rd = pd.add_run("...........................................................................................................................................................................")
                rd.font.name = "Times New Roman"
                rd.font.size = Pt(10.5)
                rd.font.color.rgb = COLOR_GRAY

    # Dòng kết thúc đề
    pend = doc.add_paragraph()
    pend.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pend.paragraph_format.space_before = Pt(8)
    rend = pend.add_run("---------- HẾT ----------")
    rend.font.name = "Times New Roman"
    rend.font.size = Pt(11)
    rend.bold = True

    if not is_teacher:
        pnote = doc.add_paragraph()
        pnote.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pnote.paragraph_format.space_before = Pt(2)
        rnote = pnote.add_run("(Thí sinh không được sử dụng tài liệu. Giám thị không giải thích gì thêm.)")
        rnote.font.name = "Times New Roman"
        rnote.font.size = Pt(10)
        rnote.italic = True

    suffix = "GiaoVien" if is_teacher else "HocSinh"
    fname = f"De_Kiem_Tra_CK1_Hoa_12_De{ex['de_num']:02d}_Ma{ex['ma_de']}_{suffix}.docx"
    fpath = os.path.join(OUT_DIR, fname)
    doc.save(fpath)
    return fpath


# ==============================================================================
# FILE WORD HƯỚNG DẪN CHẤM & BIỂU ĐIỂM CHI TIẾT CẢ 3 ĐỀ (KỂ CẢ TỰ LUẬN)
# ==============================================================================

def build_grading_rubric_docx():
    doc = docx.Document()
    setup_doc_style(doc)

    # Tiêu đề chung
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_after = Pt(2)
    for txt, sz, bld, col in [
        ("SỞ GIÁO DỤC VÀ ĐÀO TẠO TP HUẾ\n", 11, True, None),
        ("HƯỚNG DẪN CHẤM VÀ BIỂU ĐIỂM CHI TIẾT\n", 13.5, True, COLOR_CORRECT),
        ("BỘ 03 ĐỀ KIỂM TRA CUỐI KỲ I – MÔN HOÁ HỌC 12 (NĂM HỌC 2026 – 2027)\n", 11.5, True, COLOR_PRIMARY),
        ("(Bao gồm đáp án Phần I, II, III và Biểu điểm chi tiết từng bước 0,25 điểm cho Phần IV Tự luận)", 10.5, False, COLOR_GRAY),
    ]:
        r = p_top.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld
        r.italic = (not bld)
        if col:
            r.font.color.rgb = col

    # Quy tắc chấm chung
    p_rule_h = doc.add_paragraph()
    p_rule_h.paragraph_format.space_before = Pt(6)
    p_rule_h.paragraph_format.space_after = Pt(2)
    rr = p_rule_h.add_run("QUY ĐỊNH CHẤM ĐIỂM CHUNG (THANG ĐIỂM 10,0):")
    rr.font.name = "Times New Roman"
    rr.font.size = Pt(11)
    rr.bold = True
    rr.font.color.rgb = COLOR_SOLUTION

    rules = [
        "• Phần I (3,0 điểm): Gồm 12 câu trắc nghiệm nhiều lựa chọn. Mỗi câu trả lời đúng được 0,25 điểm.",
        "• Phần II (2,0 điểm): Gồm 2 câu trắc nghiệm Đúng – Sai (mỗi câu 4 ý, tối đa 1,0 điểm/câu). Thang điểm chuẩn Bộ GD&ĐT cho mỗi câu: Đúng 1 ý được 0,10 điểm; Đúng 2 ý được 0,25 điểm; Đúng 3 ý được 0,50 điểm; Đúng cả 4 ý được 1,00 điểm.",
        "• Phần III (2,0 điểm): Gồm 4 câu trắc nghiệm trả lời ngắn. Mỗi câu trả lời đúng đáp số được 0,50 điểm.",
        "• Phần IV – Tự luận (3,0 điểm): Gồm 3 câu (mỗi câu 1,00 điểm, chia làm 4 bước chấm × 0,25 điểm). Thí sinh giải theo cách khác đúng bản chất hóa học và cho kết quả chính xác vẫn hưởng trọn số điểm; viết thiếu cân bằng phương trình hoặc thiếu điều kiện phản ứng trừ 0,125 điểm/phương trình.",
    ]
    for rl in rules:
        pr = doc.add_paragraph()
        pr.paragraph_format.left_indent = Cm(0.4)
        pr.paragraph_format.space_before = Pt(0.5)
        pr.paragraph_format.space_after = Pt(1.5)
        add_rich_chem_runs(pr, rl, size=10.5)

    for idx_ex, ex in enumerate(EXAMS):
        if idx_ex > 0:
            doc.add_page_break()

        p_ex = doc.add_paragraph()
        p_ex.paragraph_format.space_before = Pt(6)
        p_ex.paragraph_format.space_after = Pt(4)
        rex = p_ex.add_run(f"ĐỀ SỐ {ex['de_num']:02d} — MÃ ĐỀ {ex['ma_de']}")
        rex.font.name = "Times New Roman"
        rex.font.size = Pt(12.5)
        rex.bold = True
        rex.font.color.rgb = COLOR_CORRECT
        add_p_border_bottom(p_ex, color="8BC390", sz="6")

        # 1. Bảng đáp án Phần I (12 câu)
        p1h = doc.add_paragraph()
        p1h.paragraph_format.space_before = Pt(4)
        p1h.paragraph_format.space_after = Pt(2)
        r1h = p1h.add_run("I. PHẦN TRẮC NGHIỆM NHIỀU LỰA CHỌN (3,0 điểm — 0,25 điểm/câu)")
        r1h.font.name = "Times New Roman"
        r1h.font.size = Pt(11)
        r1h.bold = True
        r1h.font.color.rgb = COLOR_PRIMARY

        t1 = doc.add_table(rows=2, cols=13)
        t1.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t1, color="777777", sz="4")
        t1.cell(0, 0).paragraphs[0].add_run("Câu").bold = True
        t1.cell(1, 0).paragraphs[0].add_run("Đáp án").bold = True
        set_cell_shading(t1.cell(0, 0), "E8F5E9")
        set_cell_shading(t1.cell(1, 0), "F5F5F5")
        for i, q in enumerate(ex["p1"], start=1):
            c_top = t1.cell(0, i)
            c_bot = t1.cell(1, i)
            set_cell_shading(c_top, "E8F5E9")
            pt = c_top.paragraphs[0]
            pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rt = pt.add_run(str(q["num"]))
            rt.font.name = "Times New Roman"; rt.font.size = Pt(10.5); rt.bold = True

            pb = c_bot.paragraphs[0]
            pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rb = pb.add_run(q["ans"])
            rb.font.name = "Times New Roman"; rb.font.size = Pt(10.5); rb.bold = True
            rb.font.color.rgb = COLOR_CORRECT
        for row in t1.rows:
            row.cells[0].width = Cm(1.8)
            row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in row.cells[0].paragraphs[0].runs:
                r.font.name = "Times New Roman"; r.font.size = Pt(10)
            for j in range(1, 13):
                row.cells[j].width = Cm(1.35)

        # 2. Bảng đáp án Phần II (2 câu Đúng/Sai)
        p2h = doc.add_paragraph()
        p2h.paragraph_format.space_before = Pt(6)
        p2h.paragraph_format.space_after = Pt(2)
        r2h = p2h.add_run("II. PHẦN TRẮC NGHIỆM ĐÚNG – SAI (2,0 điểm — 1,0 điểm/câu)")
        r2h.font.name = "Times New Roman"
        r2h.font.size = Pt(11)
        r2h.bold = True
        r2h.font.color.rgb = COLOR_PRIMARY

        t2 = doc.add_table(rows=3, cols=6)
        t2.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t2, color="777777", sz="4")
        headers2 = ["Câu", "Ý a)", "Ý b)", "Ý c)", "Ý d)", "Cách tính điểm"]
        widths2 = [Cm(1.8), Cm(2.0), Cm(2.0), Cm(2.0), Cm(2.0), Cm(8.2)]
        for j, h in enumerate(headers2):
            c = t2.cell(0, j)
            c.width = widths2[j]
            set_cell_shading(c, "E8F5E9")
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(h)
            r.font.name = "Times New Roman"; r.font.size = Pt(10.5); r.bold = True
        for i, q in enumerate(ex["p2"], start=1):
            t2.cell(i, 0).width = widths2[0]
            p0 = t2.cell(i, 0).paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r0 = p0.add_run(f"Câu {q['num']}")
            r0.font.name = "Times New Roman"; r0.font.size = Pt(10.5); r0.bold = True
            for j, (lbl, _, is_t, _, _) in enumerate(q["items"], start=1):
                t2.cell(i, j).width = widths2[j]
                pj = t2.cell(i, j).paragraphs[0]
                pj.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rj = pj.add_run("Đúng" if is_t else "Sai")
                rj.font.name = "Times New Roman"; rj.font.size = Pt(10.5); rj.bold = True
                rj.font.color.rgb = COLOR_CORRECT if is_t else COLOR_SOLUTION
            t2.cell(i, 5).width = widths2[5]
            p5 = t2.cell(i, 5).paragraphs[0]
            r5 = p5.add_run("1 ý: 0,10đ | 2 ý: 0,25đ | 3 ý: 0,50đ | 4 ý: 1,00đ")
            r5.font.name = "Times New Roman"; r5.font.size = Pt(9.5)

        # 3. Bảng đáp án Phần III (4 câu Trả lời ngắn)
        p3h = doc.add_paragraph()
        p3h.paragraph_format.space_before = Pt(6)
        p3h.paragraph_format.space_after = Pt(2)
        r3h = p3h.add_run("III. PHẦN TRẮC NGHIỆM TRẢ LỜI NGẮN (2,0 điểm — 0,5 điểm/câu)")
        r3h.font.name = "Times New Roman"
        r3h.font.size = Pt(11)
        r3h.bold = True
        r3h.font.color.rgb = COLOR_PRIMARY

        t3 = doc.add_table(rows=2, cols=5)
        t3.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t3, color="777777", sz="4")
        t3.cell(0, 0).width = Cm(2.4); t3.cell(1, 0).width = Cm(2.4)
        set_cell_shading(t3.cell(0, 0), "E8F5E9"); set_cell_shading(t3.cell(1, 0), "F5F5F5")
        for r_idx, lbl in [(0, "Câu"), (1, "Đáp số")]:
            p = t3.cell(r_idx, 0).paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(lbl); r.font.name = "Times New Roman"; r.font.size = Pt(10.5); r.bold = True
        for i, q in enumerate(ex["p3"], start=1):
            t3.cell(0, i).width = Cm(3.9); t3.cell(1, i).width = Cm(3.9)
            set_cell_shading(t3.cell(0, i), "E8F5E9")
            pt = t3.cell(0, i).paragraphs[0]; pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rt = pt.add_run(f"Câu {q['num']} (0,5đ)"); rt.font.name = "Times New Roman"; rt.font.size = Pt(10.5); rt.bold = True
            pb = t3.cell(1, i).paragraphs[0]; pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rb = pb.add_run(q["ans"]); rb.font.name = "Times New Roman"; rb.font.size = Pt(11); rb.bold = True
            rb.font.color.rgb = COLOR_CORRECT

        # 4. Bảng Hướng dẫn chấm chi tiết Phần IV Tự luận (3 câu × 4 bước = 12 mục)
        p4h = doc.add_paragraph()
        p4h.paragraph_format.space_before = Pt(6)
        p4h.paragraph_format.space_after = Pt(2)
        r4h = p4h.add_run("IV. HƯỚNG DẪN CHẤM CHI TIẾT PHẦN TỰ LUẬN (3,0 điểm — 1,0 điểm/câu)")
        r4h.font.name = "Times New Roman"
        r4h.font.size = Pt(11)
        r4h.bold = True
        r4h.font.color.rgb = COLOR_PRIMARY

        total_rows = 1 + sum(len(q["rubric"]) for q in ex["p4"])
        t4 = doc.add_table(rows=total_rows, cols=4)
        t4.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t4, color="777777", sz="4")
        w4 = [Cm(2.2), Cm(1.6), Cm(12.2), Cm(2.0)]
        h4 = ["Câu / Chủ đề", "Ý chấm", "Nội dung hướng dẫn chấm chi tiết", "Điểm"]
        for j, h in enumerate(h4):
            c = t4.cell(0, j)
            c.width = w4[j]
            set_cell_shading(c, "E8F5E9")
            p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(h); r.font.name = "Times New Roman"; r.font.size = Pt(10.5); r.bold = True

        row_ptr = 1
        for q in ex["p4"]:
            start_r = row_ptr
            for code, desc, pt in q["rubric"]:
                for j in range(4):
                    t4.cell(row_ptr, j).width = w4[j]
                    t4.cell(row_ptr, j).vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                p_code = t4.cell(row_ptr, 1).paragraphs[0]
                p_code.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rc = p_code.add_run(code)
                rc.font.name = "Times New Roman"; rc.font.size = Pt(10); rc.bold = True; rc.font.color.rgb = COLOR_TAG

                p_desc = t4.cell(row_ptr, 2).paragraphs[0]
                p_desc.paragraph_format.space_before = Pt(2)
                p_desc.paragraph_format.space_after = Pt(2)
                add_rich_chem_runs(p_desc, desc, size=10.5)

                p_pt = t4.cell(row_ptr, 3).paragraphs[0]
                p_pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rpt = p_pt.add_run(f"{pt:.2f}".replace(".", ","))
                rpt.font.name = "Times New Roman"; rpt.font.size = Pt(10.5); rpt.bold = True
                rpt.font.color.rgb = COLOR_CORRECT

                row_ptr += 1

            # Gộp ô cột Câu cho cả 4 bước của cùng 1 câu
            end_r = row_ptr - 1
            merged = t4.cell(start_r, 0).merge(t4.cell(end_r, 0))
            merged.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(merged, "FAFAFA")
            pm = merged.paragraphs[0]
            pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rm1 = pm.add_run(f"Câu {q['num']}\n")
            rm1.font.name = "Times New Roman"; rm1.font.size = Pt(10.5); rm1.bold = True
            rm2 = pm.add_run("(1,00 điểm)\n")
            rm2.font.name = "Times New Roman"; rm2.font.size = Pt(9.5); rm2.bold = True; rm2.font.color.rgb = COLOR_CORRECT
            rm3 = pm.add_run(q["lesson"].split(": ", 1)[-1])
            rm3.font.name = "Times New Roman"; rm3.font.size = Pt(9); rm3.italic = True

    fpath = os.path.join(OUT_DIR, "Huong_Dan_Cham_CK1_Hoa_12_3_De.docx")
    doc.save(fpath)
    return fpath


# ==============================================================================
# FILE EXCEL CHẤM ĐIỂM TỰ ĐỘNG CẢ 3 ĐỀ (TRẮC NGHIỆM + TỰ LUẬN CHI TIẾT)
# ==============================================================================

def build_excel_grader():
    fpath = os.path.join(OUT_DIR, "Bang_Cham_Diem_CK1_Hoa_12_3_De.xlsx")
    wb = xlsxwriter.Workbook(fpath)

    # Formats
    f_title = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 14, "align": "center", "valign": "vcenter", "font_color": "#B71C1C"})
    f_sub = wb.add_format({"italic": True, "font_name": "Times New Roman", "font_size": 11, "align": "center", "valign": "vcenter", "font_color": "#1B5E20"})
    f_hdr_main = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "bg_color": "#2E7D32", "font_color": "#FFFFFF", "border": 1, "text_wrap": True})
    f_hdr_p1 = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10, "align": "center", "valign": "vcenter", "bg_color": "#1565C0", "font_color": "#FFFFFF", "border": 1, "text_wrap": True})
    f_hdr_p2 = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10, "align": "center", "valign": "vcenter", "bg_color": "#00695C", "font_color": "#FFFFFF", "border": 1, "text_wrap": True})
    f_hdr_p3 = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10, "align": "center", "valign": "vcenter", "bg_color": "#6A1B9A", "font_color": "#FFFFFF", "border": 1, "text_wrap": True})
    f_hdr_p4 = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10, "align": "center", "valign": "vcenter", "bg_color": "#E65100", "font_color": "#FFFFFF", "border": 1, "text_wrap": True})
    f_hdr_tot = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10, "align": "center", "valign": "vcenter", "bg_color": "#B71C1C", "font_color": "#FFFFFF", "border": 1, "text_wrap": True})

    f_key = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "bg_color": "#FFF9C4", "font_color": "#C62828", "border": 1})
    f_key_lbl = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "bg_color": "#FFF9C4", "font_color": "#1B5E20", "border": 1})
    f_inp = wb.add_format({"font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#FFFFFF"})
    f_inp_left = wb.add_format({"font_name": "Times New Roman", "font_size": 10.5, "align": "left", "valign": "vcenter", "border": 1, "bg_color": "#FFFFFF"})
    f_inp_num = wb.add_format({"font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#FFF8E1", "num_format": "0.00"})
    f_score = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#E8F5E9", "num_format": "0.00"})
    f_total = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 11, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#FFEBEE", "font_color": "#B71C1C", "num_format": "0.00"})
    f_rank = wb.add_format({"bold": True, "font_name": "Times New Roman", "font_size": 10.5, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#E3F2FD"})
    f_note = wb.add_format({"italic": True, "font_name": "Times New Roman", "font_size": 10, "align": "left", "valign": "vcenter", "text_wrap": True})
    f_cell_txt = wb.add_format({"font_name": "Times New Roman", "font_size": 10.5, "align": "left", "valign": "vcenter", "border": 1, "text_wrap": True})

    # ---- SHEET 1: TỔNG HỢP ĐÁP ÁN & HƯỚNG DẪN SỬ DỤNG ----
    ws0 = wb.add_worksheet("Tong_Hop_Dap_An")
    ws0.set_column("A:A", 14)
    ws0.set_column("B:B", 12)
    ws0.set_column("C:C", 55)
    ws0.set_column("D:D", 14)
    ws0.set_column("E:E", 14)
    ws0.set_column("F:F", 14)
    ws0.merge_range("A1:F1", "BẢNG TỔNG HỢP ĐÁP ÁN & BIỂU ĐIỂM CHẤM — 3 ĐỀ KIỂM TRA CUỐI KỲ I HÓA 12 (2026–2027)", f_title)
    ws0.merge_range("A2:F2", "Thầy TRẦN VĂN THẠNH (0777.470.803) — Nhập bài làm học sinh tại các sheet Cham_De_01, Cham_De_02, Cham_De_03", f_sub)
    ws0.set_row(0, 26)
    ws0.set_row(1, 20)

    ws0.write_row(3, 0, ["Phần thi", "Câu / Ý", "Mô tả thang điểm", "Đề 01 (101)", "Đề 02 (102)", "Đề 03 (103)"], f_hdr_main)
    r = 4
    for i in range(12):
        ws0.write(r, 0, "Phần I (TN)", f_inp)
        ws0.write(r, 1, f"Câu {i+1}", f_inp)
        ws0.write(r, 2, "0,25 điểm / câu đúng", f_cell_txt)
        for j, ex in enumerate(EXAMS):
            ws0.write(r, 3 + j, ex["p1"][i]["ans"], f_key)
        r += 1
    for q_idx in range(2):
        for it_idx, lbl in enumerate("abcd"):
            ws0.write(r, 0, "Phần II (Đ/S)", f_inp)
            ws0.write(r, 1, f"Câu {q_idx+1}{lbl}", f_inp)
            ws0.write(r, 2, "Thang Bộ GD&ĐT: 1ý=0,1 | 2ý=0,25 | 3ý=0,5 | 4ý=1,0đ", f_cell_txt)
            for j, ex in enumerate(EXAMS):
                val = "D" if ex["p2"][q_idx]["items"][it_idx][2] else "S"
                ws0.write(r, 3 + j, val, f_key)
            r += 1
    for i in range(4):
        ws0.write(r, 0, "Phần III (TLN)", f_inp)
        ws0.write(r, 1, f"Câu {i+1}", f_inp)
        ws0.write(r, 2, "0,50 điểm / câu đúng đáp số", f_cell_txt)
        for j, ex in enumerate(EXAMS):
            ws0.write(r, 3 + j, ex["p3"][i]["ans"], f_key)
        r += 1
    for q_idx in range(3):
        for s_idx in range(4):
            ws0.write(r, 0, "Phần IV (TL)", f_inp)
            ws0.write(r, 1, f"Câu {q_idx+1} - Ý {s_idx+1}", f_inp)
            ws0.write(r, 2, "Tối đa 0,25 điểm / ý (Xem chi tiết tại Huong_Dan_Cham_CK1_Hoa_12_3_De.docx)", f_cell_txt)
            for j, ex in enumerate(EXAMS):
                ws0.write(r, 3 + j, ex["p4"][q_idx]["rubric"][s_idx][2], f_inp_num)
            r += 1

    # ---- SHEETS 2, 3, 4: BẢNG CHẤM ĐIỂM TỰ ĐỘNG CHO TỪNG ĐỀ ----
    # Layout columns (0-indexed):
    # A(0): STT | B(1): Họ và tên | C(2): Lớp
    # D..O (3..14): Phần I (Câu 1..12) | P(15): Điểm P1
    # Q..T (16..19): P2 Câu 1 (a,b,c,d) | U(20): Điểm P2.1
    # V..Y (21..24): P2 Câu 2 (a,b,c,d) | Z(25): Điểm P2.2
    # AA..AD (26..29): Phần III (Câu 1..4) | AE(30): Điểm P3
    # AF..AI (31..34): P4 Câu 1 (4 ý × 0,25) | AJ(35): Điểm TL C1
    # AK..AN (36..39): P4 Câu 2 (4 ý × 0,25) | AO(40): Điểm TL C2
    # AP..AS (41..44): P4 Câu 3 (4 ý × 0,25) | AT(45): Điểm TL C3
    # AU(46): Tổng điểm Tự luận (P4) | AV(47): TỔNG ĐIỂM (10) | AW(48): Xếp loại

    def col_letter(idx):
        s = ""
        n = idx + 1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            s = chr(65 + rem) + s
        return s

    for ex in EXAMS:
        ws = wb.add_worksheet(f"Cham_De_{ex['de_num']:02d}")
        ws.freeze_panes(6, 3)

        ws.merge_range("A1:AW1", f"BẢNG CHẤM ĐIỂM TỰ ĐỘNG (TRẮC NGHIỆM + TỰ LUẬN) — ĐỀ {ex['de_num']:02d} (MÃ ĐỀ {ex['ma_de']}) — HÓA HỌC 12 CK1 (2026–2027)", f_title)
        ws.merge_range("A2:AW2", "Hướng dẫn: Nhập đáp án Phần I (A/B/C/D), Phần II (D hoặc S), Phần III (đáp số) và điểm từng ý Phần IV Tự luận (0 đến 0,25). Excel tự tính toàn bộ điểm!", f_sub)
        ws.set_row(0, 26)
        ws.set_row(1, 20)
        ws.set_row(3, 24)
        ws.set_row(4, 24)
        ws.set_row(5, 22)

        # Group headers row 3 (0-indexed row 3 = Excel row 4)
        ws.merge_range(3, 0, 4, 0, "STT", f_hdr_main)
        ws.merge_range(3, 1, 4, 1, "Họ và tên học sinh", f_hdr_main)
        ws.merge_range(3, 2, 4, 2, "Lớp", f_hdr_main)
        ws.merge_range(3, 3, 3, 15, "PHẦN I: TRẮC NGHIỆM NHIỀU LỰA CHỌN (3,0đ)", f_hdr_p1)
        ws.merge_range(3, 16, 3, 25, "PHẦN II: ĐÚNG - SAI (2,0đ — Nhập D hoặc S)", f_hdr_p2)
        ws.merge_range(3, 26, 3, 30, "PHẦN III: TRẢ LỜI NGẮN (2,0đ)", f_hdr_p3)
        ws.merge_range(3, 31, 3, 46, "PHẦN IV: TỰ LUẬN — CHẤM CHI TIẾT TỪNG Ý (3,0đ — Nhập điểm 0 → 0,25/ý)", f_hdr_p4)
        ws.merge_range(3, 47, 4, 47, "TỔNG ĐIỂM\n(10,0)", f_hdr_tot)
        ws.merge_range(3, 48, 4, 48, "Xếp loại", f_hdr_tot)

        # Sub-headers row 4 (Excel row 5)
        for i in range(12):
            ws.write(4, 3 + i, f"C{i+1}", f_hdr_p1)
        ws.write(4, 15, "Điểm P1", f_hdr_p1)

        for idx_lbl, lbl in enumerate("abcd"):
            ws.write(4, 16 + idx_lbl, f"1{lbl}", f_hdr_p2)
        ws.write(4, 20, "Đ.C1", f_hdr_p2)
        for idx_lbl, lbl in enumerate("abcd"):
            ws.write(4, 21 + idx_lbl, f"2{lbl}", f_hdr_p2)
        ws.write(4, 25, "Đ.C2", f_hdr_p2)

        for i in range(4):
            ws.write(4, 26 + i, f"C{i+1}", f_hdr_p3)
        ws.write(4, 30, "Điểm P3", f_hdr_p3)

        for q_idx in range(3):
            base_c = 31 + q_idx * 5
            for s_idx in range(4):
                code = ex["p4"][q_idx]["rubric"][s_idx][0]
                ws.write(4, base_c + s_idx, code, f_hdr_p4)
            ws.write(4, base_c + 4, f"Đ.TL{q_idx+1}", f_hdr_p4)
        ws.write(4, 46, "Tổng TL", f_hdr_p4)

        # Answer Key / Max Point row 5 (Excel row 6)
        ws.merge_range(5, 0, 5, 2, "ĐÁP ÁN CHUẨN / ĐIỂM TỐI ĐA", f_key_lbl)
        for i, q in enumerate(ex["p1"]):
            ws.write(5, 3 + i, q["ans"], f_key)
        ws.write(5, 15, 3.00, f_key)

        for it_idx, it in enumerate(ex["p2"][0]["items"]):
            ws.write(5, 16 + it_idx, "D" if it[2] else "S", f_key)
        ws.write(5, 20, 1.00, f_key)
        for it_idx, it in enumerate(ex["p2"][1]["items"]):
            ws.write(5, 21 + it_idx, "D" if it[2] else "S", f_key)
        ws.write(5, 25, 1.00, f_key)

        for i, q in enumerate(ex["p3"]):
            ws.write_string(5, 26 + i, q["ans"], f_key)
        ws.write(5, 30, 2.00, f_key)

        for q_idx in range(3):
            base_c = 31 + q_idx * 5
            for s_idx in range(4):
                ws.write(5, base_c + s_idx, 0.25, f_key)
            ws.write(5, base_c + 4, 1.00, f_key)
        ws.write(5, 46, 3.00, f_key)
        ws.write(5, 47, 10.00, f_key)
        ws.write(5, 48, "Chuẩn", f_key)

        # 50 student rows (row 6..55 => Excel rows 7..56)
        # Put 1 sample student in row 6 (Excel row 7) so teacher can immediately see live auto-grading formulas working!
        for stu_i in range(50):
            rr = 6 + stu_i
            excel_r = rr + 1
            ws.write(rr, 0, stu_i + 1, f_inp)
            if stu_i == 0:
                ws.write(rr, 1, "Nguyễn Văn Mẫu (Thí sinh mẫu)", f_inp_left)
                ws.write(rr, 2, "12A1", f_inp)
                # Fill sample answers (all correct except 1 P1, 1 P2 item, 0.25 off P4)
                for i, q in enumerate(ex["p1"]):
                    ans_val = q["ans"] if i != 11 else ("A" if q["ans"] != "A" else "B")
                    ws.write(rr, 3 + i, ans_val, f_inp)
                for it_idx, it in enumerate(ex["p2"][0]["items"]):
                    ws.write(rr, 16 + it_idx, "D" if it[2] else "S", f_inp)
                for it_idx, it in enumerate(ex["p2"][1]["items"]):
                    val = "D" if it[2] else "S"
                    if it_idx == 3:
                        val = "S" if val == "D" else "D"
                    ws.write(rr, 21 + it_idx, val, f_inp)
                for i, q in enumerate(ex["p3"]):
                    ws.write_string(rr, 26 + i, q["ans"], f_inp)
                for q_idx in range(3):
                    base_c = 31 + q_idx * 5
                    for s_idx in range(4):
                        sc = 0.25 if not (q_idx == 2 and s_idx == 3) else 0.00
                        ws.write(rr, base_c + s_idx, sc, f_inp_num)
            else:
                ws.write(rr, 1, "", f_inp_left)
                ws.write(rr, 2, "", f_inp)
                for c in range(3, 15):
                    ws.write(rr, c, "", f_inp)
                for c in range(16, 20):
                    ws.write(rr, c, "", f_inp)
                for c in range(21, 25):
                    ws.write(rr, c, "", f_inp)
                for c in range(26, 30):
                    ws.write(rr, c, "", f_inp)
                for q_idx in range(3):
                    base_c = 31 + q_idx * 5
                    for s_idx in range(4):
                        ws.write(rr, base_c + s_idx, "", f_inp_num)

            # Formula P1 (Col P = 15): 0.25 for each matching UPPER(cell) = key
            p1_terms = [f'IF(UPPER(TRIM({col_letter(3+i)}{excel_r}))={col_letter(3+i)}$6,0.25,0)' for i in range(12)]
            ws.write_formula(rr, 15, f'=IF(COUNTA(D{excel_r}:O{excel_r})=0,"",{"+".join(p1_terms)})', f_score)

            # Formula P2 Câu 1 (Col U = 20): count matches -> CHOOSE(cnt+1, 0, 0.1, 0.25, 0.5, 1)
            c1_cnt = "+".join([f'IF(UPPER(TRIM({col_letter(16+i)}{excel_r}))={col_letter(16+i)}$6,1,0)' for i in range(4)])
            ws.write_formula(rr, 20, f'=IF(COUNTA(Q{excel_r}:T{excel_r})=0,"",CHOOSE(({c1_cnt})+1,0,0.1,0.25,0.5,1))', f_score)

            # Formula P2 Câu 2 (Col Z = 25)
            c2_cnt = "+".join([f'IF(UPPER(TRIM({col_letter(21+i)}{excel_r}))={col_letter(21+i)}$6,1,0)' for i in range(4)])
            ws.write_formula(rr, 25, f'=IF(COUNTA(V{excel_r}:Y{excel_r})=0,"",CHOOSE(({c2_cnt})+1,0,0.1,0.25,0.5,1))', f_score)

            # Formula P3 (Col AE = 30): allow both comma and dot decimal matching!
            p3_terms = [
                f'IF(AND({col_letter(26+i)}{excel_r}<>"",SUBSTITUTE(TRIM({col_letter(26+i)}{excel_r}&""),".",",")=SUBSTITUTE({col_letter(26+i)}$6&"",".",",")),0.5,0)'
                for i in range(4)
            ]
            ws.write_formula(rr, 30, f'=IF(COUNTA(AA{excel_r}:AD{excel_r})=0,"",{"+".join(p3_terms)})', f_score)

            # Formula P4 (Tự luận) C1 (AJ=35), C2 (AO=40), C3 (AT=45), Tổng TL (AU=46)
            ws.write_formula(rr, 35, f'=IF(COUNT(AF{excel_r}:AI{excel_r})=0,"",SUM(AF{excel_r}:AI{excel_r}))', f_score)
            ws.write_formula(rr, 40, f'=IF(COUNT(AK{excel_r}:AN{excel_r})=0,"",SUM(AK{excel_r}:AN{excel_r}))', f_score)
            ws.write_formula(rr, 45, f'=IF(COUNT(AP{excel_r}:AS{excel_r})=0,"",SUM(AP{excel_r}:AS{excel_r}))', f_score)
            ws.write_formula(rr, 46, f'=IF(COUNT(AJ{excel_r},AO{excel_r},AT{excel_r})=0,"",SUM(AJ{excel_r},AO{excel_r},AT{excel_r}))', f_score)

            # Tổng điểm (Col AV = 47)
            ws.write_formula(rr, 47, f'=IF(COUNT(P{excel_r},U{excel_r},Z{excel_r},AE{excel_r},AU{excel_r})=0,"",SUM(P{excel_r},U{excel_r},Z{excel_r},AE{excel_r},AU{excel_r}))', f_total)

            # Xếp loại (Col AW = 48)
            ws.write_formula(rr, 48, f'=IF(AV{excel_r}="","",IF(AV{excel_r}>=8,"Giỏi",IF(AV{excel_r}>=6.5,"Khá",IF(AV{excel_r}>=5,"Đạt","Chưa đạt"))))', f_rank)

        # Data validation for Tự luận score cells (0 to 0.25)
        for q_idx in range(3):
            base_c = 31 + q_idx * 5
            ws.data_validation(6, base_c, 55, base_c + 3, {
                "validate": "decimal",
                "criteria": "between",
                "minimum": 0,
                "maximum": 0.25,
                "input_title": "Điểm ý Tự luận",
                "input_message": "Nhập điểm từ 0 đến 0,25",
                "error_title": "Sai thang điểm",
                "error_message": "Điểm mỗi ý Tự luận chỉ từ 0 đến 0,25 điểm!"
            })

        # Bảng thống kê lớp ở cuối sheet (rows 58..64)
        ws.merge_range(57, 0, 57, 6, f"THỐNG KÊ KẾT QUẢ CHẤM — ĐỀ {ex['de_num']:02d} (MÃ {ex['ma_de']})", f_hdr_main)
        stats = [
            ("Tổng số bài đã chấm", '=COUNT(AV7:AV56)'),
            ("Điểm trung bình", '=IF(COUNT(AV7:AV56)=0,"",AVERAGE(AV7:AV56))'),
            ("Điểm cao nhất / thấp nhất", '=IF(COUNT(AV7:AV56)=0,"",TEXT(MAX(AV7:AV56),"0.00")&" / "&TEXT(MIN(AV7:AV56),"0.00"))'),
            ("Số bài Giỏi (>= 8,0)", '=COUNTIF(AV7:AV56,">=8")'),
            ("Số bài Khá (6,5 – <8,0)", '=COUNTIFS(AV7:AV56,">=6.5",AV7:AV56,"<8")'),
            ("Số bài Đạt (5,0 – <6,5)", '=COUNTIFS(AV7:AV56,">=5",AV7:AV56,"<6.5")'),
            ("Số bài Chưa đạt (< 5,0)", '=COUNTIF(AV7:AV56,"<5")'),
        ]
        for idx_s, (lbl, formula) in enumerate(stats):
            sr = 58 + idx_s
            ws.merge_range(sr, 0, sr, 4, lbl, f_cell_txt)
            ws.merge_range(sr, 5, sr, 6, formula, f_score if idx_s == 1 else f_inp)

        # Bảng nhắc biểu điểm Tự luận ngay bên cạnh (cols 8..25)
        ws.merge_range(57, 8, 57, 30, "TRA CỨU NHANH BIỂU ĐIỂM PHẦN IV TỰ LUẬN (MỖI Ý 0,25 ĐIỂM)", f_hdr_p4)
        rr_ref = 58
        for q in ex["p4"]:
            for code, desc, pt in q["rubric"]:
                ws.write(rr_ref, 8, code, f_key)
                ws.merge_range(rr_ref, 9, rr_ref, 28, desc.replace("~", "").replace("^", ""), f_cell_txt)
                ws.merge_range(rr_ref, 29, rr_ref, 30, pt, f_inp_num)
                rr_ref += 1

        # Column widths
        ws.set_column(0, 0, 5)
        ws.set_column(1, 1, 28)
        ws.set_column(2, 2, 7)
        ws.set_column(3, 14, 4.5)
        ws.set_column(15, 15, 8)
        ws.set_column(16, 19, 4.5)
        ws.set_column(20, 20, 6.5)
        ws.set_column(21, 24, 4.5)
        ws.set_column(25, 25, 6.5)
        ws.set_column(26, 29, 7.5)
        ws.set_column(30, 30, 8)
        ws.set_column(31, 45, 6)
        ws.set_column(46, 46, 8)
        ws.set_column(47, 47, 10)
        ws.set_column(48, 48, 11)

    wb.close()
    return fpath


def main():
    verify_exams()
    created = []
    for ex in EXAMS:
        f_hs = build_exam_docx(ex, is_teacher=False)
        f_gv = build_exam_docx(ex, is_teacher=True)
        created.extend([f_hs, f_gv])
        print(f"[OK] De {ex['de_num']:02d} (Ma {ex['ma_de']}): HS & GV saved.")

    f_hdc = build_grading_rubric_docx()
    created.append(f_hdc)
    print(f"[OK] Grading Rubric Word saved: {f_hdc}")

    f_xlsx = build_excel_grader()
    created.append(f_xlsx)
    print(f"[OK] Excel Auto-Grader saved: {f_xlsx}")

    print(f"\nDONE! Total {len(created)} files generated in {OUT_DIR}")


if __name__ == "__main__":
    main()
