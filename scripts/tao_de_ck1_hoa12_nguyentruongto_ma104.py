# -*- coding: utf-8 -*-
"""
Script tạo bộ đề kiểm tra Cuối kỳ I - Hóa học lớp 12 - Năm học 2026-2027
Trường THPT Nguyễn Trường Tộ - Mã đề 104
Xuất đầy đủ:
  1. De_Kiem_Tra_CK1_Hoa_12_NguyenTruongTo_Ma104_HocSinh.docx
  2. De_Kiem_Tra_CK1_Hoa_12_NguyenTruongTo_Ma104_GiaoVien.docx
  3. De_Kiem_Tra_CK1_Hoa_12_NguyenTruongTo_Ma104_HocSinh.tex
  4. De_Kiem_Tra_CK1_Hoa_12_NguyenTruongTo_Ma104_GiaoVien.tex
Tuân thủ 100% quy chuẩn FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH).
"""

import os
import sys
import re
import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_de_kiem_tra import (
    setup_header_footer,
    build_title_block,
    add_section_header,
    render_rich_text,
    render_question_prompt,
    render_options_no_table,
    render_statement,
    add_solution_no_table,
    add_student_writing_lines,
    set_run_style,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
)

BASE_DIR = r"c:\Antigravity_Thanh"
OUT_DIR = os.path.join(BASE_DIR, "San_Pham")
IMG_DIR = os.path.join(OUT_DIR, "images_ck1_hoa12_nguyentruongto_104")
IMG_CUON_LEN = os.path.join(IMG_DIR, "cuon_len_cau3.png")
IMG_PIN_ZNCU = os.path.join(IMG_DIR, "so_do_pin_zn_cu.png")

COLOR_BLACK = RGBColor(0, 0, 0)

# ==============================================================================
# DỮ LIỆU ĐỀ THI CHUẨN HÓA (HỖ TRỢ MARKUP ~sub~, ^sup^, *bold*, _italic_)
# ==============================================================================

PART1 = [
    {
        "num": 1,
        "prompt": "Câu 1. Carbohydrate nào sau đây thuộc loại disaccharide?",
        "opts": ["A. Cellulose.", "*B. Saccharose.*", "C. Glucose.", "D. Fructose."],
        "ans": "B",
        "sol": (
            "- Saccharose (C~12~H~22~O~11~) thuộc loại disaccharide (gồm 1 đơn vị α-glucose và 1 đơn vị β-fructose liên kết qua liên kết α-1,2-glycoside).\n"
            "- Cellulose là polysaccharide; Glucose và Fructose là monosaccharide.\n"
            "*Chọn B.*"
        ),
    },
    {
        "num": 2,
        "prompt": "Câu 2. Polymer nào sau đây trong thành phần chứa nguyên tố nitrogen?",
        "opts": ["*A. Nylon-6,6.*", "B. Poly(vinyl chloride).", "C. Polyethylene.", "D. Polybutadiene."],
        "ans": "A",
        "sol": (
            "- Nylon-6,6 thuộc loại polyamide có công thức (–NH–[CH~2~]~6~–NH–CO–[CH~2~]~4~–CO–)~n~, trong thành phần chứa nguyên tố nitrogen (N).\n"
            "- Poly(vinyl chloride) chứa C, H, Cl; Polyethylene và Polybutadiene chỉ chứa C, H.\n"
            "*Chọn A.*"
        ),
    },
    {
        "num": 3,
        "prompt": "Câu 3. Vật liệu polymer tổng hợp E có hình sợi dài, mảnh và giữ nhiệt tốt nên thường được dùng để dệt vải may quần áo ấm hoặc bện thành sợi “len” đan áo rét.",
        "image": IMG_CUON_LEN,
        "image_width_cm": 5.5,
        "prompt_after_img": "Biết E bền với nhiệt và bền trong môi trường acid và base. Vật liệu E là",
        "opts": ["*A. Tơ nitron.*", "B. Tơ nylon-6,6.", "C. Bông.", "D. Tơ tằm."],
        "ans": "A",
        "sol": (
            "- Tơ nitron (hay tơ olon, polyacrylonitrile: (–CH~2~–CH(CN)–)~n~) là polymer tổng hợp, có hình sợi dài, dai, giữ nhiệt tốt, bền với nhiệt và bền trong môi trường acid, base; thường dùng dệt vải may quần áo ấm hoặc bện thành sợi “len” đan áo rét.\n"
            "- Tơ nylon-6,6 là polyamide nên kém bền trong môi trường acid và base (bị thủy phân liên kết –CO–NH–).\n"
            "- Bông và tơ tằm là tơ tự nhiên, không phải polymer tổng hợp.\n"
            "*Chọn A.*"
        ),
    },
    {
        "num": 4,
        "prompt": "Câu 4. Kí hiệu cặp oxi hoá – khử ứng với quá trình khử Fe^3+^ + 1e → Fe^2+^ là",
        "opts": ["A. Fe^3+^/Fe.", "B. Fe^2+^/Fe.", "*C. Fe^3+^/Fe^2+^.*", "D. Fe^2+^/Fe^3+^."],
        "ans": "C",
        "sol": (
            "- Cặp oxi hóa – khử được kí hiệu theo dạng Dạng oxi hóa / Dạng khử (Ox/Kh).\n"
            "- Trong quá trình khử Fe^3+^ + 1e → Fe^2+^, dạng oxi hóa là Fe^3+^ và dạng khử là Fe^2+^ nên kí hiệu cặp oxi hóa – khử là Fe^3+^/Fe^2+^.\n"
            "*Chọn C.*"
        ),
    },
    {
        "num": 5,
        "prompt": "Câu 5. Các động vật ăn cỏ như trâu, bò, dê, cừu,... chuyển hóa cellulose trong thức ăn thành glucose bằng enzyme cellulase để cung cấp năng lượng cho cơ thể. Phản ứng chuyển hóa cellulose thành glucose thuộc loại phản ứng nào sau đây?",
        "opts": ["A. Nhân đôi mạch polymer.", "*B. Cắt mạch polymer.*", "C. Tăng mạch polymer.", "D. Giữ nguyên mạch polymer."],
        "ans": "B",
        "sol": (
            "- Phản ứng thủy phân cellulose thành glucose: (C~6~H~10~O~5~)~n~ + nH~2~O → nC~6~H~12~O~6~ (xúc tác enzyme cellulase) làm đứt gãy các liên kết glycoside trong mạch polymer tạo thành các monomer glucose, thuộc loại phản ứng cắt mạch polymer.\n"
            "*Chọn B.*"
        ),
    },
    {
        "num": 6,
        "prompt": "Câu 6. Thành phần chính của xà phòng là",
        "opts": [
            "A. muối của acid béo.",
            "B. muối của acid vô cơ.",
            "*C. muối sodium hoặc potassium của acid béo.*",
            "D. muối sodium hoặc potassium của acid.",
        ],
        "ans": "C",
        "sol": (
            "- Thành phần chính của xà phòng là muối sodium (RCOONa) hoặc potassium (RCOOK) của các acid béo (thường gặp như palmitic acid, stearic acid, oleic acid,...).\n"
            "*Chọn C.*"
        ),
    },
    {
        "num": 7,
        "prompt": "Câu 7. Amine X có công thức C~2~H~5~NH~2~. Tên gọi của X là",
        "opts": ["A. phenylamine.", "B. methylamine.", "*C. ethylamine.*", "D. propylamine."],
        "ans": "C",
        "sol": (
            "- C~2~H~5~NH~2~ có gốc hydrocarbon là ethyl (–C~2~H~5~) nên tên gốc – chức của X là ethylamine (tên thay thế: ethanamine).\n"
            "*Chọn C.*"
        ),
    },
    {
        "num": 8,
        "prompt": "Câu 8. Thủy phân hoàn toàn 1 mol pentapeptide X, thu được 3 mol Gly, 1 mol Ala và 1 mol Val. Nếu thủy phân không hoàn toàn X thì thu được hỗn hợp sản phẩm trong đó có Ala–Gly, Gly–Ala, Gly–Gly–Ala nhưng không có Val–Gly. Amino acid đầu N và amino acid đầu C của peptide X lần lượt là",
        "opts": ["A. Ala và Gly.", "B. Ala và Val.", "C. Gly và Gly.", "*D. Gly và Val.*"],
        "ans": "D",
        "sol": (
            "- Pentapeptide X gồm 5 đơn vị amino acid: 3 Gly, 1 Ala và 1 Val.\n"
            "- Từ các mảnh thủy phân không hoàn toàn có Gly–Gly–Ala và Ala–Gly, ghép lại thu được đoạn tetrapeptide: Gly–Gly–Ala–Gly (đã đủ 3 Gly và 1 Ala, đồng thời thỏa mãn có cả Gly–Ala).\n"
            "- Vị trí của Val chỉ có thể ở đầu N (Val–Gly–Gly–Ala–Gly) hoặc đầu C (Gly–Gly–Ala–Gly–Val).\n"
            "- Vì sản phẩm thủy phân không hoàn toàn không có dipeptide Val–Gly nên loại trường hợp Val ở đầu N.\n"
            "- Vậy cấu tạo của X là: Gly–Gly–Ala–Gly–Val. Amino acid đầu N là Gly và amino acid đầu C là Val.\n"
            "*Chọn D.*"
        ),
    },
    {
        "num": 9,
        "prompt": "Câu 9. Khi pin Fe–Cu hoạt động, ở cathode (cực dương) xảy ra quá trình",
        "opts": ["A. Cu → Cu^2+^ + 2e.", "B. Fe^2+^ + 2e → Fe.", "C. Fe → Fe^2+^ + 2e.", "*D. Cu^2+^ + 2e → Cu.*"],
        "ans": "D",
        "sol": (
            "- Vì thế điện cực chuẩn E^o^(Fe^2+^/Fe) = –0,44 V < E^o^(Cu^2+^/Cu) = +0,34 V nên trong pin Fe–Cu:\n"
            "  + Anode (cực âm, điện cực Fe): xảy ra quá trình oxi hóa Fe → Fe^2+^ + 2e.\n"
            "  + Cathode (cực dương, điện cực Cu): xảy ra quá trình khử Cu^2+^ + 2e → Cu.\n"
            "*Chọn D.*"
        ),
    },
    {
        "num": 10,
        "prompt": "Câu 10. Trong phân tử chất nào sau đây có 2 nhóm amino (–NH~2~) và 1 nhóm carboxyl (–COOH)?",
        "opts": ["*A. Lysine.*", "B. Glutamic acid.", "C. Aniline.", "D. Glycine."],
        "ans": "A",
        "sol": (
            "- Lysine: H~2~N–[CH~2~]~4~–CH(NH~2~)–COOH có 2 nhóm –NH~2~ và 1 nhóm –COOH.\n"
            "- Glutamic acid có 1 nhóm –NH~2~ và 2 nhóm –COOH; Aniline có 1 nhóm –NH~2~ (không có –COOH); Glycine có 1 nhóm –NH~2~ và 1 nhóm –COOH.\n"
            "*Chọn A.*"
        ),
    },
    {
        "num": 11,
        "prompt": "Câu 11. Polymer nào sau đây *không* thuộc loại chất dẻo?",
        "opts": ["A. Polystyrene.", "B. Poly(vinyl chloride).", "*C. Polybuta-1,3-diene.*", "D. Poly(methyl methacrylate)."],
        "ans": "C",
        "sol": (
            "- Polybuta-1,3-diene (cao su buna) thuộc loại cao su (vật liệu có tính đàn hồi), không thuộc loại chất dẻo.\n"
            "- Polystyrene (PS), poly(vinyl chloride) (PVC) và poly(methyl methacrylate) (PMMA) đều là chất dẻo.\n"
            "*Chọn C.*"
        ),
    },
    {
        "num": 12,
        "prompt": "Câu 12. Trứng (gà, vịt,...) muối là một loại thực phẩm được sử dụng phổ biến. Trứng muối thường được làm bằng cách ngâm trứng trong dung dịch muối ăn bão hòa. Quá trình làm trứng muối xảy ra sự đông tụ chất nào sau đây?",
        "opts": ["A. Amino acid.", "B. Tinh bột.", "*C. Protein.*", "D. Chất béo."],
        "ans": "C",
        "sol": (
            "- Trong lòng trắng và lòng đỏ trứng chứa nhiều protein. Khi ngâm trứng trong dung dịch muối ăn (NaCl) bão hòa có nồng độ cao, nước thoát ra và protein bị biến tính, xảy ra sự đông tụ protein.\n"
            "*Chọn C.*"
        ),
    },
    {
        "num": 13,
        "prompt": "Câu 13. Fructose là một loại monosaccharide có nhiều trong mật ong, có vị ngọt sắc. Công thức phân tử của fructose là",
        "opts": ["A. C~2~H~4~O~2~.", "*B. C~6~H~12~O~6~.*", "C. (C~6~H~10~O~5~)~n~.", "D. C~12~H~22~O~11~."],
        "ans": "B",
        "sol": (
            "- Fructose là đồng phân của glucose, thuộc loại monosaccharide có công thức phân tử là C~6~H~12~O~6~.\n"
            "*Chọn B.*"
        ),
    },
    {
        "num": 14,
        "prompt": (
            "Câu 14. Cho các phát biểu sau:\n"
            "(a) Thành phần của vật liệu composite gồm vật liệu nền (thường là polymer) và vật liệu cốt (thường dạng bột hoặc dạng sợi).\n"
            "(b) Tơ tằm và len là các vật liệu polymer bền với môi trường acid, base.\n"
            "(c) Cao su lưu hoá có nhiều tính năng vượt trội so với cao su thông thường.\n"
            "(d) Keo dán là vật liệu có khả năng kết dính bề mặt của 2 vật liệu rắn với nhau, mà không làm biến đổi bản chất các vật liệu được kết dính.\n"
            "Có bao nhiêu phát biểu đúng?"
        ),
        "opts": ["A. 4.", "*B. 3.*", "C. 1.", "D. 2."],
        "ans": "B",
        "sol": (
            "- (a) Đúng: Vật liệu composite gồm vật liệu nền (polymer) và vật liệu cốt (dạng sợi, hạt hoặc bột).\n"
            "- (b) Sai: Tơ tằm và len có bản chất là protein (chứa liên kết peptide –CO–NH–) nên dễ bị thủy phân, kém bền trong môi trường acid và base.\n"
            "- (c) Đúng: Cao su lưu hóa có các cầu nối disulfide (–S–S–) tạo cấu trúc mạng không gian nên có tính đàn hồi, độ bền cơ học, bền nhiệt và bền hóa chất vượt trội.\n"
            "- (d) Đúng: Đúng với định nghĩa về keo dán trong chương trình Hóa học 12.\n"
            "Vậy có 3 phát biểu đúng là (a), (c), (d).\n"
            "*Chọn B.*"
        ),
    },
    {
        "num": 15,
        "prompt": "Câu 15. Ethyl propionate là ester có mùi thơm của dứa. Công thức của ethyl propionate là",
        "opts": ["A. CH~3~COOCH~3~.", "B. HCOOC~2~H~5~.", "C. C~2~H~5~COOCH~3~.", "*D. C~2~H~5~COOC~2~H~5~.*"],
        "ans": "D",
        "sol": (
            "- Tên ester: tên gốc hydrocarbon của alcohol (ethyl: –C~2~H~5~) + tên gốc acid (propionate: C~2~H~5~COO–).\n"
            "- Do đó công thức của ethyl propionate là C~2~H~5~COOC~2~H~5~.\n"
            "*Chọn D.*"
        ),
    },
    {
        "num": 16,
        "prompt": "Câu 16. Cellulose có cấu tạo mạch không phân nhánh, mỗi đơn vị glucose C~6~H~10~O~5~ có 3 nhóm OH, nên có thể viết là",
        "opts": ["*A. [C~6~H~7~O~2~(OH)~3~]~n~.*", "B. [C~6~H~5~O~2~(OH)~3~]~n~.", "C. [C~6~H~8~O~2~(OH)~3~]~n~.", "D. [C~6~H~7~O~3~(OH)~3~]~n~."],
        "ans": "A",
        "sol": (
            "- Mỗi mắt xích C~6~H~10~O~5~ tách ra 3 nhóm –OH (gồm 3 O và 3 H) thì phần còn lại là C~6~H~7~O~2~.\n"
            "- Do đó công thức cấu tạo thu gọn của cellulose có thể viết là [C~6~H~7~O~2~(OH)~3~]~n~.\n"
            "*Chọn A.*"
        ),
    },
]

PART2 = [
    {
        "num": 1,
        "prompt_lines": [
            "Câu 1. Một nhóm học sinh làm thí nghiệm để nghiên cứu sự phụ thuộc của thế điện cực vào nồng độ của ion kim loại. Giả thuyết mà nhóm học sinh này đặt ra là: “khi giảm nồng độ ion kim loại trong dung dịch thì thế điện cực cũng giảm”. Để kiểm chứng giả thuyết trên, nhóm học sinh tiến hành thí nghiệm như sau:",
            "– Bước 1: Chuẩn bị 5 cốc chứa dung dịch CuSO~4~ 1M; 5 cốc chứa dung dịch ZnSO~4~ có nồng độ lần lượt là 1M; 0,5M; 0,1M; 0,05M; 0,01M; các thanh điện cực Zn và Cu có kích thước như nhau; cầu muối; điện kế để đo sức điện động.",
            "– Bước 2: Tiến hành lắp các dụng cụ theo sơ đồ như hình vẽ bên dưới.",
            "– Bước 3: Lần lượt thay các cốc chứa ZnSO~4~ có nồng độ khác nhau, tiến hành đo sức điện động của pin.",
        ],
        "image": IMG_PIN_ZNCU,
        "image_width_cm": 6.8,
        "table_intro": "Kết quả thí nghiệm được học sinh thu thập được theo bảng sau:",
        "table": [
            ["Nồng độ ZnSO~4~", "1M", "0,5M", "0,1M", "0,05M", "0,01M"],
            ["Sức điện động (V)", "1,102", "1,109", "1,130", "1,138", "1,159"],
        ],
        "table_outro": "Cho biết: thế điện cực chuẩn của Cu^2+^/Cu là 0,34V; của Zn^2+^/Zn là –0,76V.",
        "statements": [
            ("a) Trong pin Galvani Zn–Cu, điện cực Zn là anode và điện cực Cu là cathode.", "Đúng"),
            ("b) Dựa vào kết quả thí nghiệm, có thể kết luận khi giảm nồng độ ion kim loại thì thế điện cực tăng.", "Sai"),
            ("c) Tại điện cực âm (anode) xảy ra sự khử Cu^2+^ thành Cu.", "Sai"),
            ("d) Sức điện động của pin là 1,10V và không thay đổi trong quá trình pin hoạt động.", "Sai"),
        ],
        "sol": (
            "- *a) Đúng:* Vì E^o^(Zn^2+^/Zn) = –0,76 V < E^o^(Cu^2+^/Cu) = +0,34 V nên Zn đóng vai trò anode (cực âm) và Cu đóng vai trò cathode (cực dương).\n"
            "- *b) Sai:* Ta có E~pin~ = E(Cu^2+^/Cu) – E(Zn^2+^/Zn). Trong thí nghiệm, nồng độ CuSO~4~ luôn không đổi (1M) nên E(Cu^2+^/Cu) = +0,34 V không đổi. Khi giảm nồng độ ZnSO~4~ từ 1M xuống 0,01M, E~pin~ tăng từ 1,102 V lên 1,159 V, suy ra E(Zn^2+^/Zn) = E(Cu^2+^/Cu) – E~pin~ giảm dần (từ –0,762 V xuống –0,819 V). Như vậy khi giảm nồng độ ion kim loại thì thế điện cực giảm (giả thuyết ban đầu đúng, phát biểu b sai).\n"
            "- *c) Sai:* Tại điện cực âm (anode, cực Zn) xảy ra sự oxi hóa Zn thành Zn^2+^ (Zn → Zn^2+^ + 2e). Sự khử Cu^2+^ thành Cu xảy ra ở điện cực dương (cathode, cực Cu).\n"
            "- *d) Sai:* Ở điều kiện chuẩn (C = 1M), E^o^~pin~ = 0,34 – (–0,76) = 1,10 V. Tuy nhiên trong quá trình pin hoạt động, phản ứng Zn + Cu^2+^ → Zn^2+^ + Cu làm nồng độ Cu^2+^ giảm dần và nồng độ Zn^2+^ tăng dần, dẫn đến E(Cu^2+^/Cu) giảm và E(Zn^2+^/Zn) tăng nên sức điện động của pin giảm dần theo thời gian."
        ),
    },
    {
        "num": 2,
        "prompt_lines": [
            "Câu 2. Peptide và amino acid đều có chứa nguyên tố C, H, O và N trong phân tử.",
        ],
        "statements": [
            ("a) Ở pH = 6, ion tồn tại chủ yếu đối với Val là cation. Vì vậy, khi đặt trong điện trường sẽ di chuyển về cực âm.", "Sai"),
            ("b) Dung dịch amino acid không làm giấy quỳ đổi màu.", "Sai"),
            ("c) Thuỷ phân hoàn toàn 1,554 gam tripeptide Ala–Ala–Val trong dung dịch HCl dư, thu được 2,427 gam muối.", "Đúng"),
            ("d) Liên kết của nhóm –CO– với nhóm –NH– giữa hai đơn vị α-amino acid được gọi là liên kết peptide.", "Đúng"),
        ],
        "sol": (
            "- *a) Sai:* Valine (Val) có điểm đẳng điện pI ≈ 6,0 nên ở pH = 6, Val tồn tại chủ yếu ở dạng ion lưỡng cực (trung hòa về điện tích), hầu như không di chuyển trong điện trường.\n"
            "- *b) Sai:* Tùy vào số lượng nhóm –NH~2~ và –COOH mà dung dịch amino acid có thể không đổi màu quỳ (Gly, Ala, Val), làm quỳ hóa đỏ (glutamic acid) hoặc làm quỳ hóa xanh (lysine).\n"
            "- *c) Đúng:* Ta có M(Ala–Ala–Val) = 89 × 2 + 117 – 2 × 18 = 259 (g/mol).\n"
            "  + Số mol tripeptide: n = 1,554 / 259 = 0,006 (mol).\n"
            "  + Phương trình phản ứng: Ala–Ala–Val + 2H~2~O + 3HCl → 2Ala.HCl + Val.HCl.\n"
            "  + Bảo toàn khối lượng: m~muối~ = 1,554 + 0,006 × 2 × 18 + 0,006 × 3 × 36,5 = 1,554 + 0,216 + 0,657 = 2,427 (gam).\n"
            "- *d) Đúng:* Đúng theo định nghĩa liên kết peptide trong chương trình Hóa học 12."
        ),
    },
]

PART3 = [
    {
        "num": 1,
        "prompt": "Câu 1. Cho bảng thế điện cực chuẩn của các cặp oxi hóa – khử sau:",
        "table": [
            ["Cặp oxi hóa – khử", "Fe^2+^/Fe", "Cu^2+^/Cu", "Zn^2+^/Zn", "Ag^+^/Ag", "Pb^2+^/Pb"],
            ["Thế điện cực chuẩn (V)", "–0,44", "+0,34", "–0,76", "+0,8", "–0,13"],
        ],
        "prompt_after": "Có bao nhiêu cách tạo ra pin Galvani được thiết lập từ hai cặp oxi hóa – khử để sức điện động đạt tối thiểu 0,5 V?",
        "ans": "6",
        "sol": (
            "- Sức điện động chuẩn của pin Galvani: E^o^~pin~ = E^o^~cathode~ – E^o^~anode~ ≥ 0,5 V.\n"
            "- Sắp xếp theo thứ tự tăng dần E^o^: Zn^2+^/Zn (–0,76 V) < Fe^2+^/Fe (–0,44 V) < Pb^2+^/Pb (–0,13 V) < Cu^2+^/Cu (+0,34 V) < Ag^+^/Ag (+0,80 V).\n"
            "- Xét tất cả 10 cặp ghép đôi có thể tạo thành pin:\n"
            "  + Pin Zn–Pb: E^o^~pin~ = –0,13 – (–0,76) = 0,63 V ≥ 0,5 V (thỏa mãn).\n"
            "  + Pin Zn–Cu: E^o^~pin~ = 0,34 – (–0,76) = 1,10 V ≥ 0,5 V (thỏa mãn).\n"
            "  + Pin Zn–Ag: E^o^~pin~ = 0,80 – (–0,76) = 1,56 V ≥ 0,5 V (thỏa mãn).\n"
            "  + Pin Fe–Cu: E^o^~pin~ = 0,34 – (–0,44) = 0,78 V ≥ 0,5 V (thỏa mãn).\n"
            "  + Pin Fe–Ag: E^o^~pin~ = 0,80 – (–0,44) = 1,24 V ≥ 0,5 V (thỏa mãn).\n"
            "  + Pin Pb–Ag: E^o^~pin~ = 0,80 – (–0,13) = 0,93 V ≥ 0,5 V (thỏa mãn).\n"
            "  + 4 cặp còn lại đều nhỏ hơn 0,5 V: Zn–Fe (0,32 V), Fe–Pb (0,31 V), Pb–Cu (0,47 V), Cu–Ag (0,46 V).\n"
            "- Vậy có *6* cách thiết lập pin Galvani thỏa mãn."
        ),
    },
    {
        "num": 2,
        "prompt": "Câu 2. Chlorine hoá PVC thu được một polymer chứa 63,96% chlorine về khối lượng, trung bình một phân tử chlorine phản ứng với k số mắt xích trong mạch PVC. Giá trị của k là bao nhiêu?",
        "ans": "3",
        "sol": (
            "- Một đoạn gồm k mắt xích PVC có công thức C~2k~H~3k~Cl~k~ (M = 62,5k).\n"
            "- Phản ứng thế với 1 phân tử Cl~2~: C~2k~H~3k~Cl~k~ + Cl~2~ → C~2k~H~3k–1~Cl~k+1~ + HCl.\n"
            "- Phân tử khối của đoạn mạch sản phẩm: 62,5k – 1 + 35,5 = 62,5k + 34,5.\n"
            "- Theo phần trăm khối lượng chlorine:\n"
            "  %m~Cl~ = [35,5 × (k + 1)] / (62,5k + 34,5) = 63,96% = 0,6396\n"
            "  ⇒ 35,5k + 35,5 = 39,975k + 22,0662 ⇒ 4,475k = 13,4338 ⇒ k ≈ 3.\n"
            "- Vậy giá trị của k là *3*."
        ),
    },
    {
        "num": 3,
        "prompt": "Câu 3. Trong phân tử ester X no, đơn chức, mạch hở, nguyên tố oxygen chiếm 36,36% về khối lượng. Phân tử khối của X là bao nhiêu (amu)?",
        "ans": "88",
        "sol": (
            "- Ester X no, đơn chức, mạch hở có công thức phân tử dạng C~n~H~2n~O~2~ (chứa 2 nguyên tử O, m~O~ = 32 amu).\n"
            "- Ta có: %m~O~ = (32 / M~X~) × 100% = 36,36% ⇒ M~X~ = 32 × 100 / 36,36 ≈ 88 (amu) (ứng với C~4~H~8~O~2~).\n"
            "- Vậy phân tử khối của X là *88*."
        ),
    },
    {
        "num": 4,
        "prompt": "Câu 4. Ứng với công thức phân tử C~4~H~11~N có bao nhiêu amine đồng phân cấu tạo khi tác dụng với dung dịch gồm acid HCl và NaNO~2~ ở nhiệt độ thường thấy có khí không màu bay lên?",
        "ans": "4",
        "sol": (
            "- Amine tác dụng với dung dịch HCl + NaNO~2~ (tạo HNO~2~) ở nhiệt độ thường giải phóng khí không màu (khí N~2~) là alkylamine bậc một (R–NH~2~).\n"
            "- Với C~4~H~11~N, các amine bậc một có dạng C~4~H~9~–NH~2~, tương ứng với 4 đồng phân gốc butyl (–C~4~H~9~):\n"
            "  (1) CH~3~–CH~2~–CH~2~–CH~2~–NH~2~ (butan-1-amine)\n"
            "  (2) CH~3~–CH~2~–CH(NH~2~)–CH~3~ (butan-2-amine)\n"
            "  (3) (CH~3~)~2~CH–CH~2~–NH~2~ (2-methylpropan-1-amine)\n"
            "  (4) (CH~3~)~3~C–NH~2~ (2-methylpropan-2-amine)\n"
            "- Vậy có *4* đồng phân thỏa mãn."
        ),
    },
]

ESSAY = [
    {
        "num": 1,
        "lines": 4,
        "prompt_lines": [
            "Câu 1. Ester X có công thức phân tử là C~5~H~10~O~2~. Đun nóng X với dung dịch NaOH thu được ethyl alcohol và muối Y. Tìm công thức cấu tạo của X và viết phương trình phản ứng xảy ra.",
        ],
        "sol": (
            "- Ester X (C~5~H~10~O~2~) thuộc loại ester no, đơn chức, mạch hở.\n"
            "- Đun nóng X với dung dịch NaOH thu được ethyl alcohol (C~2~H~5~OH) nên gốc alcohol của X là –C~2~H~5~.\n"
            "- Phần gốc acid còn lại có 5 – 2 = 3 nguyên tử C là CH~3~–CH~2~–COO– (gốc propionate).\n"
            "- Vậy công thức cấu tạo của X là: CH~3~–CH~2~–COO–C~2~H~5~ (ethyl propionate).\n"
            "- Phương trình phản ứng xà phòng hóa:\n"
            "  CH~3~CH~2~COOC~2~H~5~ + NaOH →(t^o^) CH~3~CH~2~COONa + C~2~H~5~OH"
        ),
    },
    {
        "num": 2,
        "lines": 4,
        "prompt_lines": [
            "Câu 2. Kết quả thí nghiệm của các dung dịch X, Y, Z, T với thuốc thử được ghi ở bảng sau:",
        ],
        "table": [
            ["Chất", "Thuốc thử", "Hiện tượng"],
            ["X, Y", "Cu(OH)~2~", "Dung dịch xanh lam"],
            ["Y", "Thuốc thử Tollens", "Kết tủa Ag trắng sáng"],
            ["Z", "Nước bromine", "Kết tủa trắng"],
            ["T", "Quỳ tím", "Quỳ tím chuyển màu xanh"],
        ],
        "prompt_after": "X, Y, Z, T lần lượt là những chất nào trong các chất sau: aniline, ethylamine, saccharose, glucose, cellulose.",
        "sol": (
            "- X và Y đều hòa tan Cu(OH)~2~ ở điều kiện thường tạo dung dịch màu xanh lam (tính chất polyalcohol) ⇒ X, Y là glucose và saccharose (cellulose không tan trong nước và không phản ứng với Cu(OH)~2~).\n"
            "- Y phản ứng với thuốc thử Tollens tạo kết tủa Ag trắng sáng (phản ứng tráng bạc) ⇒ *Y là glucose*, suy ra *X là saccharose*.\n"
            "- Z tác dụng với nước bromine tạo kết tủa trắng (2,4,6-tribromoaniline) ⇒ *Z là aniline*.\n"
            "- T làm quỳ tím chuyển màu xanh (amine có tính base mạnh hơn NH~3~) ⇒ *T là ethylamine*.\n"
            "- Kết luận: *X: saccharose; Y: glucose; Z: aniline; T: ethylamine.*"
        ),
    },
    {
        "num": 3,
        "lines": 5,
        "prompt_lines": [
            "Câu 3. Trong một nhà máy sản xuất cồn công nghiệp, để sản xuất được 1,0 m^3^ ethanol 90^o^ (khối lượng riêng của ethanol nguyên chất là 0,789 g/cm^3^, hiệu suất của quá trình sản xuất là 70%) thì cần x tấn tinh bột sắn (chứa trung bình 25,5% tạp chất trơ). Giá trị của x bằng bao nhiêu?",
        ],
        "sol": (
            "- Đổi đơn vị: V~cồn~ = 1,0 m^3^ = 10^6^ cm^3^.\n"
            "- Thể tích ethanol nguyên chất: V~C2H5OH~ = 10^6^ × (90 / 100) = 9 × 10^5^ (cm^3^).\n"
            "- Khối lượng ethanol nguyên chất thu được:\n"
            "  m~C2H5OH~ = V × D = 9 × 10^5^ × 0,789 = 710 100 (g) = 710,1 (kg) = 0,7101 (tấn).\n"
            "- Sơ đồ phản ứng sản xuất ethanol từ tinh bột:\n"
            "  (C~6~H~10~O~5~)~n~ → nC~6~H~12~O~6~ → 2nC~2~H~5~OH + 2nCO~2~\n"
            "  Tỉ lệ khối lượng lí thuyết: 162 tấn tinh bột tạo ra 2 × 46 = 92 tấn ethanol.\n"
            "- Khối lượng tinh bột nguyên chất cần dùng (với hiệu suất H = 70%):\n"
            "  m~tinh bột nguyên chất~ = (0,7101 × 162 / 92) × (100 / 70) ≈ 1,7863 (tấn).\n"
            "- Do tinh bột sắn chứa 25,5% tạp chất trơ nên hàm lượng tinh bột nguyên chất là 100% – 25,5% = 74,5%.\n"
            "- Khối lượng tinh bột sắn cần dùng:\n"
            "  x = 1,7863 / 0,745 ≈ *2,40 tấn* (hay 2,4 tấn)."
        ),
    },
    {
        "num": 4,
        "lines": 4,
        "prompt_lines": [
            "Câu 4. Một học sinh tiến hành hai thí nghiệm sau để nghiên cứu tính chất của peptide và protein:",
            "*Thí nghiệm 1:* Cho vào ống nghiệm (1) 1 ml dung dịch NaOH 30% và vài giọt dung dịch CuSO~4~ 2%, lắc nhẹ. Sau đó thêm khoảng 1 ml dung dịch peptide X (Gly–Ala–Val).",
            "*Thí nghiệm 2:* Cho vào ống nghiệm (2) khoảng 2 ml dung dịch lòng trắng trứng (albumin), sau đó nhỏ từ từ vài giọt dung dịch HNO~3~ đặc vào.",
            "Hãy nêu hiện tượng xảy ra ở mỗi thí nghiệm trên.",
        ],
        "sol": (
            "- *Thí nghiệm 1 (Phản ứng màu biuret):* Ban đầu khi cho NaOH tác dụng với CuSO~4~ xuất hiện kết tủa màu xanh lam của Cu(OH)~2~. Khi thêm dung dịch tripeptide Gly–Ala–Val (có 2 liên kết peptide), kết tủa Cu(OH)~2~ tan ra, tạo thành *dung dịch có màu tím đặc trưng*.\n"
            "- *Thí nghiệm 2:* (Phản ứng của protein với HNO~3~ đặc) Xuất hiện *chất rắn (kết tủa) màu vàng* (do phản ứng nitro hóa gốc chứa vòng benzene trong protein và sự đông tụ protein trong môi trường acid đặc)."
        ),
    },
    {
        "num": 5,
        "lines": 5,
        "prompt_lines": [
            "Câu 5. Để hạn chế sử dụng chất dẻo nhằm giảm thiểu ô nhiễm môi trường và bảo vệ sức khỏe con người, nhiều cửa hàng đồ uống đang khuyến khích khách hàng mang bình cá nhân hoặc chuyển sang dùng vật liệu dễ phân hủy sinh học. Giả sử một quán nước trước đây mỗi ngày sử dụng 200 ly nhựa PE dùng một lần (khối lượng 10 g/ly). Nếu quán nước trên áp dụng các biện pháp giảm thiểu và cắt giảm được 60% lượng ly nhựa dùng một lần mỗi ngày, hãy tính khối lượng (kg) nhựa PE giảm phát thải ra môi trường sau 30 ngày và khối lượng (kg) ethylene tiết kiệm được trong quá trình sản xuất (biết hiệu suất trùng hợp đạt 80%). Coi như ly nhựa chứa 100% nhựa PE.",
        ],
        "sol": (
            "- Số ly nhựa cắt giảm được mỗi ngày: 200 × 60% = 120 (ly/ngày).\n"
            "- Số ly nhựa giảm phát thải sau 30 ngày: 120 × 30 = 3 600 (ly).\n"
            "- Khối lượng nhựa PE giảm phát thải ra môi trường sau 30 ngày:\n"
            "  m~PE~ = 3 600 × 10 = 36 000 (g) = *36 kg*.\n"
            "- Phản ứng trùng hợp ethylene tạo PE: nCH~2~=CH~2~ →(t^o^, p, xt) (–CH~2~–CH~2~–)~n~.\n"
            "- Theo định luật bảo toàn khối lượng (nếu H = 100% thì m~ethylene~ = m~PE~). Với hiệu suất trùng hợp H = 80%, khối lượng ethylene tiết kiệm được là:\n"
            "  m~ethylene~ = 36 / 80% = 36 / 0,8 = *45 kg*."
        ),
    },
    {
        "num": 6,
        "lines": 3,
        "prompt_lines": [
            "Câu 6. Cho bảng giá trị thế điện cực chuẩn của một số cặp oxi hóa – khử sau:",
        ],
        "table": [
            ["Cặp oxi hoá – khử", "Cu^2+^ / Cu", "Fe^3+^ / Fe^2+^", "Ag^+^ / Ag"],
            ["Thế điện cực chuẩn (V)", "+0,34", "+0,771", "+0,799"],
        ],
        "prompt_after": "Hãy sắp xếp theo chiều tăng dần tính khử của Cu, Fe^2+^, Ag.",
        "sol": (
            "- Quy tắc: Giá trị thế điện cực chuẩn E^o^ càng nhỏ thì tính khử của dạng khử càng mạnh (và E^o^ càng lớn thì tính khử của dạng khử càng yếu).\n"
            "- So sánh thế điện cực chuẩn: E^o^(Ag^+^/Ag) = +0,799 V > E^o^(Fe^3+^/Fe^2+^) = +0,771 V > E^o^(Cu^2+^/Cu) = +0,34 V.\n"
            "- Vậy chiều tăng dần tính khử là: Ag < Fe^2+^ < Cu (hay Ag, Fe^2+^, Cu)."
        ),
    },
]

# ==============================================================================
# HÀM HỖ TRỢ XÂY DỰNG FILE WORD CHUẨN FORM
# ==============================================================================

def render_prompt_black(p, text, base_size=10.5):
    """Render câu hỏi với 'Câu X.' in đậm đen và các từ nhấn mạnh *...* in đậm đen."""
    m = re.match(r'^(Câu\s+\d+\.)\s*(.*)$', text.strip(), re.DOTALL)
    if m:
        r_lbl = p.add_run(m.group(1) + " ")
        set_run_style(r_lbl, font_size=base_size, bold=True, color=COLOR_BLACK)
        render_rich_text(p, m.group(2), base_size=base_size, base_bold=False, base_color=COLOR_BLACK)
    else:
        render_rich_text(p, text, base_size=base_size, base_bold=False, base_color=COLOR_BLACK)


def add_data_table(doc, rows_data, header_col0=False, col_widths=None):
    """
    Chèn bảng DỮ KIỆN KHOA HỌC (chỉ dùng cho bảng số liệu/thí nghiệm đề bài cho).
    TUYỆT ĐỐI không dùng cho đáp án A-B-C-D hay lời giải.
    """
    ncols = len(rows_data[0])
    nrows = len(rows_data)
    tbl = doc.add_table(rows=nrows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Viền mảnh chuẩn
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="666666"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

    for r_idx, row in enumerate(rows_data):
        for c_idx, cell_text in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths and c_idx < len(col_widths):
                cell.width = Cm(col_widths[c_idx])
            # Tô nền xanh nhạt cho hàng đầu tiên (hoặc cột đầu nếu bảng ngang)
            if r_idx == 0 or (header_col0 and c_idx == 0):
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="E8F5E9"/>')
                cell._tc.get_or_add_tcPr().append(shd)
            # Padding nhỏ đẹp
            tcMar = parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                '<w:top w:w="50" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/>'
                '<w:left w:w="90" w:type="dxa"/><w:right w:w="90" w:type="dxa"/>'
                '</w:tcMar>'
            )
            cell._tc.get_or_add_tcPr().append(tcMar)

            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            is_bold = (r_idx == 0) or (header_col0 and c_idx == 0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (c_idx == 0 and not header_col0 and ncols == 3) else WD_ALIGN_PARAGRAPH.CENTER
            if ncols == 3 and r_idx > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx >= 1 else WD_ALIGN_PARAGRAPH.CENTER
            render_rich_text(p, cell_text, base_size=10, base_bold=is_bold, base_color=COLOR_BLACK)


def add_centered_image(doc, img_path, width_cm=6.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run()
    run.add_picture(img_path, width=Cm(width_cm))


def add_part_banner(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    set_run_style(r, font_size=11.5, bold=True, color=COLOR_CORRECT)


def build_docx(out_path, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)

    build_title_block(
        doc,
        school_line="TRƯỜNG THPT NGUYỄN TRƯỜNG TỘ",
        exam_title="ĐỀ KIỂM TRA CUỐI KỲ I NĂM HỌC 2026 - 2027",
        subject_line="MÔN: HÓA HỌC - LỚP 12",
        num_pages="04",
        duration="45 phút (không kể thời gian phát đề)",
        exam_code="104",
        atomic_masses="H = 1; C = 12; N = 14; O = 16; S = 32; Cl = 35,5",
        is_teacher=is_teacher,
    )

    # ---- A. TRẮC NGHIỆM KHÁCH QUAN (7 ĐIỂM) ----
    add_part_banner(doc, "A. TRẮC NGHIỆM KHÁCH QUAN (7 ĐIỂM)")

    # PHẦN I
    add_section_header(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.",
        "Học sinh trả lời từ câu 1 đến câu 16. Mỗi câu hỏi học sinh chỉ chọn một phương án.",
    )
    for q in PART1:
        lines = q["prompt"].split("\n")
        for idx, ln in enumerate(lines):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3 if idx == 0 else 1)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.12
            if idx == 0:
                render_prompt_black(p, ln, base_size=10.5)
            else:
                if ln.startswith("("):
                    p.paragraph_format.left_indent = Cm(0.4)
                render_rich_text(p, ln, base_size=10.5, base_color=COLOR_BLACK)

        if "image" in q:
            add_centered_image(doc, q["image"], width_cm=q.get("image_width_cm", 5.5))
        if "prompt_after_img" in q:
            p_after = doc.add_paragraph()
            p_after.paragraph_format.space_before = Pt(1)
            p_after.paragraph_format.space_after = Pt(1.5)
            render_rich_text(p_after, q["prompt_after_img"], base_size=10.5, base_color=COLOR_BLACK)

        render_options_no_table(doc, q["opts"], is_teacher=is_teacher)
        if is_teacher:
            add_solution_no_table(doc, q["sol"])

    # PHẦN II
    add_section_header(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai.",
        "Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.",
    )
    for q in PART2:
        for idx, ln in enumerate(q["prompt_lines"]):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3 if idx == 0 else 1)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.12
            if idx == 0:
                render_prompt_black(p, ln, base_size=10.5)
            else:
                p.paragraph_format.left_indent = Cm(0.35)
                render_rich_text(p, ln, base_size=10.5, base_color=COLOR_BLACK)

        if "image" in q:
            add_centered_image(doc, q["image"], width_cm=q.get("image_width_cm", 6.8))
        if "table_intro" in q:
            p_ti = doc.add_paragraph()
            p_ti.paragraph_format.space_before = Pt(2)
            p_ti.paragraph_format.space_after = Pt(2)
            render_rich_text(p_ti, q["table_intro"], base_size=10.5, base_color=COLOR_BLACK)
        if "table" in q:
            add_data_table(doc, q["table"], header_col0=True, col_widths=[4.4, 2.5, 2.5, 2.5, 2.5, 2.5])
        if "table_outro" in q:
            p_to = doc.add_paragraph()
            p_to.paragraph_format.space_before = Pt(2)
            p_to.paragraph_format.space_after = Pt(2)
            render_rich_text(p_to, q["table_outro"], base_size=10.5, base_color=COLOR_BLACK)

        for stmt, ans in q["statements"]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.4)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.12
            render_statement(p, stmt, ans=ans, is_teacher=is_teacher, base_size=10.5)

        if is_teacher:
            add_solution_no_table(doc, q["sol"])

    # PHẦN III
    add_section_header(
        doc,
        "PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn.",
        "Thí sinh trả lời từ câu 1 đến câu 4.",
    )
    for q in PART3:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.12
        render_prompt_black(p, q["prompt"], base_size=10.5)

        if "table" in q:
            add_data_table(doc, q["table"], header_col0=True, col_widths=[4.8, 2.4, 2.4, 2.4, 2.4, 2.4])
        if "prompt_after" in q:
            pa = doc.add_paragraph()
            pa.paragraph_format.space_before = Pt(2)
            pa.paragraph_format.space_after = Pt(2)
            render_rich_text(pa, q["prompt_after"], base_size=10.5, base_color=COLOR_BLACK)

        if is_teacher:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.4)
            p_ans.paragraph_format.space_before = Pt(1)
            p_ans.paragraph_format.space_after = Pt(1)
            r_ans = p_ans.add_run(f"► Đáp án: {q['ans']}")
            set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)
            add_solution_no_table(doc, q["sol"])
        else:
            p_tl = doc.add_paragraph()
            p_tl.paragraph_format.left_indent = Cm(0.4)
            p_tl.paragraph_format.space_before = Pt(1)
            p_tl.paragraph_format.space_after = Pt(2)
            r_tl = p_tl.add_run("Đáp số: ........................")
            set_run_style(r_tl, font_size=10.5, italic=True, color=COLOR_BLACK)

    # ---- B. TỰ LUẬN (3 ĐIỂM) ----
    add_part_banner(doc, "B. TỰ LUẬN (3 ĐIỂM)")
    for q in ESSAY:
        for idx, ln in enumerate(q["prompt_lines"]):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3 if idx == 0 else 1)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.12
            if idx == 0:
                render_prompt_black(p, ln, base_size=10.5)
            else:
                p.paragraph_format.left_indent = Cm(0.35)
                render_rich_text(p, ln, base_size=10.5, base_color=COLOR_BLACK)

        if "table" in q:
            ncols = len(q["table"][0])
            if ncols == 3:
                add_data_table(doc, q["table"], header_col0=False, col_widths=[2.4, 5.2, 7.6])
            else:
                add_data_table(doc, q["table"], header_col0=True, col_widths=[5.2, 3.6, 3.6, 3.6])
        if "prompt_after" in q:
            pa = doc.add_paragraph()
            pa.paragraph_format.space_before = Pt(2)
            pa.paragraph_format.space_after = Pt(2)
            render_rich_text(pa, q["prompt_after"], base_size=10.5, base_color=COLOR_BLACK)

        if is_teacher:
            add_solution_no_table(doc, q["sol"])
        else:
            add_student_writing_lines(doc, num_lines=q.get("lines", 4))

    # Dòng HẾT
    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(4)
    r_end = p_end.add_run("---------- HẾT ----------")
    set_run_style(r_end, font_size=11, bold=True, color=COLOR_BLACK)

    # Tóm tắt đáp án nhanh cho Bản Giáo viên (KHÔNG DÙNG BẢNG)
    if is_teacher:
        doc.add_page_break()
        p_sum = doc.add_paragraph()
        p_sum.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sum.paragraph_format.space_before = Pt(2)
        p_sum.paragraph_format.space_after = Pt(6)
        r_sum = p_sum.add_run("BẢNG ĐÁP ÁN TỔNG HỢP (MÃ ĐỀ 104)")
        set_run_style(r_sum, font_size=12, bold=True, color=COLOR_CORRECT)

        # Phần I (dùng Tab Stops, 0 Table)
        p_s1 = doc.add_paragraph()
        p_s1.paragraph_format.space_before = Pt(4)
        p_s1.paragraph_format.space_after = Pt(2)
        r_s1 = p_s1.add_run("1. Phần I – Trắc nghiệm nhiều phương án lựa chọn (4,0 điểm – 0,25 đ/câu):")
        set_run_style(r_s1, font_size=10.5, bold=True, color=COLOR_PRIMARY)

        for start in (0, 8):
            p_row = doc.add_paragraph()
            p_row.paragraph_format.space_before = Pt(1)
            p_row.paragraph_format.space_after = Pt(2)
            p_row.paragraph_format.tab_stops.clear_all()
            for col in range(1, 8):
                p_row.paragraph_format.tab_stops.add_tab_stop(Cm(col * 2.25), WD_TAB_ALIGNMENT.LEFT)
            for j in range(8):
                q = PART1[start + j]
                if j > 0:
                    p_row.add_run("\t")
                r1 = p_row.add_run(f"C{q['num']}: ")
                set_run_style(r1, font_size=10.5, bold=True, color=COLOR_BLACK)
                r2 = p_row.add_run(q["ans"])
                set_run_style(r2, font_size=10.5, bold=True, color=COLOR_CORRECT)

        # Phần II
        p_s2 = doc.add_paragraph()
        p_s2.paragraph_format.space_before = Pt(5)
        p_s2.paragraph_format.space_after = Pt(2)
        r_s2 = p_s2.add_run("2. Phần II – Trắc nghiệm Đúng / Sai (2,0 điểm):")
        set_run_style(r_s2, font_size=10.5, bold=True, color=COLOR_PRIMARY)
        for q in PART2:
            p_r = doc.add_paragraph()
            p_r.paragraph_format.left_indent = Cm(0.5)
            p_r.paragraph_format.space_before = Pt(1)
            p_r.paragraph_format.space_after = Pt(1.5)
            labels = ["a", "b", "c", "d"]
            summary = "   |   ".join(f"{labels[i]}) {'Đúng' if st[1]=='Đúng' else 'Sai'}" for i, st in enumerate(q["statements"]))
            r_k = p_r.add_run(f"Câu {q['num']}: ")
            set_run_style(r_k, font_size=10.5, bold=True, color=COLOR_BLACK)
            r_v = p_r.add_run(summary)
            set_run_style(r_v, font_size=10.5, bold=True, color=COLOR_CORRECT)

        # Phần III
        p_s3 = doc.add_paragraph()
        p_s3.paragraph_format.space_before = Pt(5)
        p_s3.paragraph_format.space_after = Pt(2)
        r_s3 = p_s3.add_run("3. Phần III – Trắc nghiệm Trả lời ngắn (1,0 điểm – 0,25 đ/câu):")
        set_run_style(r_s3, font_size=10.5, bold=True, color=COLOR_PRIMARY)
        p_r3 = doc.add_paragraph()
        p_r3.paragraph_format.left_indent = Cm(0.5)
        p_r3.paragraph_format.tab_stops.clear_all()
        for col in range(1, 4):
            p_r3.paragraph_format.tab_stops.add_tab_stop(Cm(0.5 + col * 4.2), WD_TAB_ALIGNMENT.LEFT)
        for idx, q in enumerate(PART3):
            if idx > 0:
                p_r3.add_run("\t")
            r_k = p_r3.add_run(f"Câu {q['num']}: ")
            set_run_style(r_k, font_size=10.5, bold=True, color=COLOR_BLACK)
            r_v = p_r3.add_run(q["ans"])
            set_run_style(r_v, font_size=10.5, bold=True, color=COLOR_CORRECT)

        # Phần Tự luận
        p_s4 = doc.add_paragraph()
        p_s4.paragraph_format.space_before = Pt(5)
        p_s4.paragraph_format.space_after = Pt(2)
        r_s4 = p_s4.add_run("4. Phần B – Tóm tắt đáp số Tự luận (3,0 điểm – 0,5 đ/câu):")
        set_run_style(r_s4, font_size=10.5, bold=True, color=COLOR_PRIMARY)
        essay_briefs = [
            "Câu 1: CTCT X là CH~3~–CH~2~–COO–C~2~H~5~; PTHH: CH~3~CH~2~COOC~2~H~5~ + NaOH →(t^o^) CH~3~CH~2~COONa + C~2~H~5~OH.",
            "Câu 2: X là saccharose; Y là glucose; Z là aniline; T là ethylamine.",
            "Câu 3: m~ethanol~ = 0,7101 tấn; m~tinh bột nguyên chất~ ≈ 1,7863 tấn; x ≈ 2,40 tấn (hay 2,4 tấn).",
            "Câu 4: TN1 tạo dung dịch màu tím (phản ứng biuret); TN2 tạo kết tủa (chất rắn) màu vàng.",
            "Câu 5: Khối lượng nhựa PE giảm phát thải = 36 kg; khối lượng ethylene tiết kiệm = 45 kg.",
            "Câu 6: Chiều tăng dần tính khử: Ag < Fe^2+^ < Cu.",
        ]
        for b in essay_briefs:
            pb = doc.add_paragraph()
            pb.paragraph_format.left_indent = Cm(0.5)
            pb.paragraph_format.space_before = Pt(1)
            pb.paragraph_format.space_after = Pt(1.5)
            render_prompt_black(pb, b, base_size=10)

    doc.save(out_path)
    print(f"[OK] Saved DOCX: {out_path}")


# ==============================================================================
# HÀM CHUYỂN MARKUP SANG LATEX VÀ SINH 2 FILE .TEX
# ==============================================================================

def to_latex(text, bold_red=False):
    """Chuyển cú pháp ~sub~, ^sup^, *bold*, _italic_, mũi tên sang LaTeX chuẩn."""
    s = text
    # Escape ký tự đặc biệt trước khi thêm lệnh LaTeX
    s = s.replace("%", r"\%")
    s = s.replace("&", r"\&")
    s = s.replace("–", "--")
    s = s.replace("“", "``").replace("”", "''")
    s = s.replace("α", r"$\alpha$").replace("β", r"$\beta$")
    s = s.replace("≈", r"$\approx$").replace("≥", r"$\ge$").replace("≤", r"$\le$")
    s = s.replace("×", r"$\times$").replace("⇒", r"$\Rightarrow$")
    s = s.replace("→(t^o^, p, xt)", r"$\xrightarrow{t^\circ,\,p,\,\text{xt}}$")
    s = s.replace("→(t^o^)", r"$\xrightarrow{t^\circ}$")
    s = s.replace("→", r"$\to$")
    s = s.replace("°", r"$^\circ$")

    # Xử lý ~sub~, ^sup^, *bold*, _italic_
    s = re.sub(r'~([^~]+)~', lambda m: r'\textsubscript{' + m.group(1) + '}', s)
    s = re.sub(r'\^([^\^]+)\^', lambda m: (r'$^\circ$' if m.group(1) == 'o' else r'\textsuperscript{' + m.group(1) + '}'), s)
    if bold_red:
        s = re.sub(r'\*([^\*]+)\*', lambda m: r'\textbf{\color{hfRed}' + m.group(1) + '}', s)
    else:
        s = re.sub(r'\*([^\*]+)\*', lambda m: r'\textbf{' + m.group(1) + '}', s)
    s = re.sub(r'_([^_]+)_', lambda m: r'\textit{' + m.group(1) + '}', s)
    return s


def strip_opt_prefix(opt_str):
    s = opt_str.strip()
    is_true = False
    if s.startswith("*") and s.endswith("*"):
        is_true = True
        s = s[1:-1].strip()
    s = re.sub(r'^[A-D]\.\s*', '', s)
    return is_true, s


def build_tex(out_path, is_teacher=False):
    ex_opt = "solcolor" if is_teacher else "dethi"
    img_len_rel = "images_ck1_hoa12_nguyentruongto_104/cuon_len_cau3.png"
    img_pin_rel = "images_ck1_hoa12_nguyentruongto_104/so_do_pin_zn_cu.pdf"

    lines = [
        r"\documentclass[11pt,a4paper]{article}",
        r"\usepackage[utf8]{inputenc}",
        r"\usepackage[vietnamese]{babel}",
        r"\usepackage{amsmath,amssymb}",
        r"\usepackage[version=4]{mhchem}",
        r"\usepackage{geometry}",
        r"\geometry{top=1.5cm,bottom=1.2cm,left=1.4cm,right=1.4cm,headheight=28pt,headsep=12pt,footskip=18pt}",
        r"\usepackage{graphicx}",
        r"\usepackage{xcolor}",
        r"\usepackage{tabularx}",
        r"\usepackage{array}",
        r"\usepackage{colortbl}",
        r"\usepackage{fancyhdr}",
        r"\usepackage{enumitem}",
        r"\usepackage{multido}",
        r"\usepackage{tcolorbox}",
        r"",
        r"\definecolor{hfRed}{HTML}{D32F2F}",
        r"\definecolor{hfGreen}{HTML}{8BC390}",
        r"\definecolor{mainGreen}{HTML}{2E7D32}",
        r"\definecolor{solBlue}{HTML}{1565C0}",
        r"\definecolor{tableGreen}{HTML}{E8F5E9}",
        r"",
        rf"\usepackage[{ex_opt}]{{ex_test}}",
        r"",
        r"\pagestyle{fancy}",
        r"\fancyhf{}",
        r"\renewcommand{\headrulewidth}{0.75pt}",
        r"\renewcommand{\headrule}{\hbox to\headwidth{\color{hfGreen}\leaders\hrule height \headrulewidth\hfill}}",
        r"\renewcommand{\footrulewidth}{0.75pt}",
        r"\renewcommand{\footrule}{\hbox to\headwidth{\color{hfGreen}\leaders\hrule height \footrulewidth\hfill}}",
        r"\fancyhead[L]{\small\itshape\color{hfRed}Tài liệu lưu hành nội bộ}",
        r"\fancyhead[R]{\small\color{hfRed}Thầy \textbf{TRẦN VĂN THẠNH} - 0777.470.803}",
        r"\fancyfoot[L]{\footnotesize\itshape\color{hfRed}CS1: 6/15 Nguyễn Hoàng, P. Kim Long, TP Huế \quad|\quad CS2: 24 Đặng Thái Thân, TP Huế}",
        r"\fancyfoot[R]{\small\textbf{\color{hfRed}Trang \thepage}}",
        r"",
        r"\setlength{\parindent}{0pt}",
        r"\setlength{\parskip}{2pt}",
        r"",
        r"\begin{document}",
        r"\begin{minipage}[t]{0.47\textwidth}",
        r"\textbf{TRƯỜNG THPT NGUYỄN TRƯỜNG TỘ}\\",
        r"\textbf{ĐỀ CHÍNH THỨC}\\",
        r"\textit{(Đề có 04 trang)}",
        r"\end{minipage}",
        r"\hfill",
        r"\begin{minipage}[t]{0.51\textwidth}",
        r"\raggedleft",
        r"\textbf{\color{hfRed}ĐỀ KIỂM TRA CUỐI KỲ I}\\",
        r"\textbf{NĂM HỌC 2026 -- 2027}\\",
        r"\textbf{MÔN: HÓA HỌC -- LỚP 12}\\",
        r"{\small\textit{Thời gian làm bài: 45 phút (không kể thời gian phát đề)}}\\",
        r"\textbf{MÃ ĐỀ THI: 104}",
        r"\end{minipage}",
    ]

    if is_teacher:
        lines += [
            r"",
            r"\vspace{3pt}",
            r"\begin{center}",
            r"\textbf{\color{hfRed}(BẢN GIÁO VIÊN -- CÓ LỜI GIẢI CHI TIẾT)}",
            r"\end{center}",
        ]

    lines += [
        r"",
        r"\vspace{4pt}",
        r"\noindent\textit{Họ, tên thí sinh:} \dotfill\ \textit{Lớp:} \dotfill\ \textit{Số báo danh:} \dotfill",
        r"",
        r"\vspace{3pt}",
        r"\noindent\textit{\footnotesize (Cho biết nguyên tử khối của các nguyên tố: H = 1; C = 12; N = 14; O = 16; S = 32; Cl = 35,5).}",
        r"",
        r"\vspace{3pt}",
        r"{\color{hfGreen}\hrule height 0.6pt}",
        r"",
        r"\vspace{5pt}",
        r"\noindent{\color{hfRed}\textbf{A. TRẮC NGHIỆM KHÁCH QUAN (7 ĐIỂM)}}\\[3pt]",
        r"{\color{mainGreen}\textbf{PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.}}\\",
        r"\textit{\small Học sinh trả lời từ câu 1 đến câu 16. Mỗi câu hỏi học sinh chỉ chọn một phương án.}",
        r"\vspace{2pt}",
        r"\setcounter{ex}{0}",
    ]

    # PHẦN I
    for q in PART1:
        prompt_body = re.sub(r'^Câu\s+\d+\.\s*', '', q["prompt"])
        prompt_tex = "\\\\\n".join(to_latex(ln) for ln in prompt_body.split("\n"))
        lines.append(r"\begin{ex}")
        lines.append(prompt_tex)
        if "image" in q:
            lines.append(r"\begin{center}")
            lines.append(rf"\includegraphics[width=5.2cm]{{{img_len_rel}}}")
            lines.append(r"\end{center}")
        if "prompt_after_img" in q:
            lines.append(to_latex(q["prompt_after_img"]))
        lines.append(r"\choice")
        for opt in q["opts"]:
            is_true, body = strip_opt_prefix(opt)
            prefix = r"\True " if is_true else ""
            lines.append("{" + prefix + to_latex(body.rstrip(".")) + "}")
        if is_teacher:
            sol_tex = "\\\\\n".join(to_latex(ln, bold_red=True) for ln in q["sol"].split("\n"))
            lines.append(r"\loigiai{")
            lines.append(sol_tex)
            lines.append(r"}")
        lines.append(r"\end{ex}")
        lines.append("")

    # PHẦN II
    lines += [
        r"\vspace{5pt}",
        r"\noindent{\color{mainGreen}\textbf{PHẦN II. Câu trắc nghiệm đúng sai.}}\\",
        r"\textit{\small Thí sinh trả lời từ câu 1 đến câu 2. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.}",
        r"\vspace{2pt}",
        r"\setcounter{ex}{0}",
    ]
    for q in PART2:
        lines.append(r"\begin{ex}")
        for idx, ln in enumerate(q["prompt_lines"]):
            t = re.sub(r'^Câu\s+\d+\.\s*', '', ln) if idx == 0 else ln
            lines.append(to_latex(t) + (r"\\" if idx < len(q["prompt_lines"]) - 1 else ""))
        if "image" in q:
            lines.append(r"\begin{center}")
            lines.append(rf"\includegraphics[width=6.6cm]{{{img_pin_rel}}}")
            lines.append(r"\end{center}")
        if "table_intro" in q:
            lines.append(to_latex(q["table_intro"]))
        if "table" in q:
            lines.append(r"\begin{center}")
            lines.append(r"\renewcommand{\arraystretch}{1.2}")
            lines.append(r"\begin{tabular}{|l|c|c|c|c|c|}")
            lines.append(r"\hline")
            for r_i, row in enumerate(q["table"]):
                cells = [r"\cellcolor{tableGreen}\textbf{" + to_latex(row[0]) + "}"] + [
                    (r"\textbf{" + to_latex(c) + "}" if r_i == 0 else to_latex(c)) for c in row[1:]
                ]
                if r_i == 0:
                    lines.append(r"\rowcolor{tableGreen} " + " & ".join(cells) + r" \\ \hline")
                else:
                    lines.append(" & ".join(cells) + r" \\ \hline")
            lines.append(r"\end{tabular}")
            lines.append(r"\end{center}")
        if "table_outro" in q:
            lines.append(to_latex(q["table_outro"]))
        lines.append(r"\choiceTF")
        for stmt, ans in q["statements"]:
            body = re.sub(r'^[a-d]\)\s*', '', stmt).rstrip(".")
            prefix = r"\True " if ans == "Đúng" else ""
            lines.append("{" + prefix + to_latex(body) + "}")
        if is_teacher:
            sol_tex = "\\\\\n".join(to_latex(ln, bold_red=True) for ln in q["sol"].split("\n"))
            lines.append(r"\loigiai{")
            lines.append(sol_tex)
            lines.append(r"}")
        lines.append(r"\end{ex}")
        lines.append("")

    # PHẦN III
    lines += [
        r"\vspace{5pt}",
        r"\noindent{\color{mainGreen}\textbf{PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn.}}\\",
        r"\textit{\small Thí sinh trả lời từ câu 1 đến câu 4.}",
        r"\vspace{2pt}",
        r"\setcounter{ex}{0}",
    ]
    for q in PART3:
        lines.append(r"\begin{ex}")
        prompt_body = re.sub(r'^Câu\s+\d+\.\s*', '', q["prompt"])
        lines.append(to_latex(prompt_body))
        if "table" in q:
            lines.append(r"\begin{center}")
            lines.append(r"\renewcommand{\arraystretch}{1.2}")
            lines.append(r"\begin{tabular}{|l|c|c|c|c|c|}")
            lines.append(r"\hline")
            for r_i, row in enumerate(q["table"]):
                cells = [r"\textbf{" + to_latex(row[0]) + "}"] + [
                    (r"\textbf{" + to_latex(c) + "}" if r_i == 0 else to_latex(c)) for c in row[1:]
                ]
                if r_i == 0:
                    lines.append(r"\rowcolor{tableGreen} " + " & ".join(cells) + r" \\ \hline")
                else:
                    lines.append(r"\cellcolor{tableGreen}" + cells[0] + " & " + " & ".join(cells[1:]) + r" \\ \hline")
            lines.append(r"\end{tabular}")
            lines.append(r"\end{center}")
        if "prompt_after" in q:
            lines.append(to_latex(q["prompt_after"]))
        if is_teacher:
            sol_tex = "\\\\\n".join(to_latex(ln, bold_red=True) for ln in q["sol"].split("\n"))
            lines.append(r"\loigiai{")
            lines.append(sol_tex + r"\\")
            lines.append(rf"\textbf{{\color{{hfRed}}Đáp số chuẩn: {q['ans']}}}")
            lines.append(r"}")
        else:
            lines.append(r"\\[2pt]\textit{Đáp số:} \dots\dots\dots\dots\dots")
        lines.append(r"\end{ex}")
        lines.append("")

    # B. TỰ LUẬN
    lines += [
        r"\vspace{6pt}",
        r"\noindent{\color{hfRed}\textbf{B. TỰ LUẬN (3 ĐIỂM)}}",
        r"",
        r"\vspace{3pt}",
    ]
    for q in ESSAY:
        first = re.sub(r'^Câu\s+\d+\.\s*', '', q["prompt_lines"][0])
        lines.append(rf"\noindent\textbf{{Câu {q['num']}.}} " + to_latex(first))
        for ln in q["prompt_lines"][1:]:
            lines.append(r"\\\hspace*{10pt}" + to_latex(ln))
        if "table" in q:
            ncols = len(q["table"][0])
            lines.append(r"\begin{center}")
            lines.append(r"\renewcommand{\arraystretch}{1.2}")
            if ncols == 3:
                lines.append(r"\begin{tabular}{|c|l|l|}")
                lines.append(r"\hline")
                for r_i, row in enumerate(q["table"]):
                    if r_i == 0:
                        lines.append(r"\rowcolor{tableGreen} " + " & ".join(r"\textbf{" + to_latex(c) + "}" for c in row) + r" \\ \hline")
                    else:
                        lines.append(" & ".join(to_latex(c) for c in row) + r" \\ \hline")
            else:
                lines.append(r"\begin{tabular}{|l|c|c|c|}")
                lines.append(r"\hline")
                for r_i, row in enumerate(q["table"]):
                    if r_i == 0:
                        lines.append(r"\rowcolor{tableGreen} " + " & ".join(r"\textbf{" + to_latex(c) + "}" for c in row) + r" \\ \hline")
                    else:
                        lines.append(r"\cellcolor{tableGreen}\textbf{" + to_latex(row[0]) + "} & " + " & ".join(to_latex(c) for c in row[1:]) + r" \\ \hline")
            lines.append(r"\end{tabular}")
            lines.append(r"\end{center}")
        if "prompt_after" in q:
            lines.append(r"\noindent " + to_latex(q["prompt_after"]))

        if is_teacher:
            sol_tex = "\\\\\n".join(to_latex(ln, bold_red=True) for ln in q["sol"].split("\n"))
            lines += [
                r"\begin{tcolorbox}[colback=blue!3,colframe=solBlue!75,left=6pt,right=6pt,top=4pt,bottom=4pt,boxrule=0.6pt]",
                r"\textbf{\color{solBlue}Lời giải chi tiết:}\\[2pt]",
                sol_tex,
                r"\end{tcolorbox}",
            ]
        else:
            lines.append(r"\\[4pt]")
            lines.append(rf"\multido{{\i=1+1}}{{{q.get('lines', 4)}}}{{\noindent\dotfill\\[5pt]}}")
        lines.append("")

    lines += [
        r"\vspace{6pt}",
        r"\begin{center}",
        r"\rule[0.5ex]{2.2cm}{0.6pt}\;\;\textbf{HẾT}\;\;\rule[0.5ex]{2.2cm}{0.6pt}",
        r"\end{center}",
    ]

    if is_teacher:
        lines += [
            r"\newpage",
            r"\begin{center}",
            r"{\large\textbf{\color{hfRed}BẢNG ĐÁP ÁN \& BIỂU ĐIỂM TỔNG HỢP (MÃ ĐỀ 104)}}",
            r"\end{center}",
            r"\vspace{3pt}",
            r"\noindent\textbf{\color{mainGreen}1. Phần I: Trắc nghiệm nhiều phương án lựa chọn (4,0 điểm -- 0,25 đ/câu)}",
            r"\begin{center}",
            r"\renewcommand{\arraystretch}{1.25}",
            r"\setlength{\tabcolsep}{7pt}",
            r"\begin{tabular}{|c|c|c|c|c|c|c|c|c|}",
            r"\hline",
            r"\rowcolor{tableGreen}\textbf{Câu} & \textbf{1} & \textbf{2} & \textbf{3} & \textbf{4} & \textbf{5} & \textbf{6} & \textbf{7} & \textbf{8} \\ \hline",
            r"\textbf{Đ/A} & " + " & ".join(rf"\textbf{{\color{{hfRed}}{q['ans']}}}" for q in PART1[:8]) + r" \\ \hline",
            r"\rowcolor{tableGreen}\textbf{Câu} & \textbf{9} & \textbf{10} & \textbf{11} & \textbf{12} & \textbf{13} & \textbf{14} & \textbf{15} & \textbf{16} \\ \hline",
            r"\textbf{Đ/A} & " + " & ".join(rf"\textbf{{\color{{hfRed}}{q['ans']}}}" for q in PART1[8:]) + r" \\ \hline",
            r"\end{tabular}",
            r"\end{center}",
            r"\vspace{4pt}",
            r"\noindent\textbf{\color{mainGreen}2. Phần II: Trắc nghiệm Đúng / Sai (2,0 điểm)}",
            r"\begin{center}",
            r"\renewcommand{\arraystretch}{1.25}",
            r"\begin{tabular}{|c|p{7.8cm}|c|c|c|c|}",
            r"\hline",
            r"\rowcolor{tableGreen}\textbf{Câu} & \textbf{Chủ đề} & \textbf{Ý a)} & \textbf{Ý b)} & \textbf{Ý c)} & \textbf{Ý d)} \\ \hline",
            r"\textbf{Câu 1} & Pin Galvani Zn--Cu và sự phụ thuộc thế điện cực & \textbf{\color{hfRed}Đ} & \textbf{\color{gray}S} & \textbf{\color{gray}S} & \textbf{\color{gray}S} \\ \hline",
            r"\textbf{Câu 2} & Amino acid và Peptide & \textbf{\color{gray}S} & \textbf{\color{gray}S} & \textbf{\color{hfRed}Đ} & \textbf{\color{hfRed}Đ} \\ \hline",
            r"\end{tabular}",
            r"\end{center}",
            r"\vspace{4pt}",
            r"\noindent\textbf{\color{mainGreen}3. Phần III: Trắc nghiệm Trả lời ngắn (1,0 điểm -- 0,25 đ/câu)}",
            r"\begin{center}",
            r"\renewcommand{\arraystretch}{1.25}",
            r"\setlength{\tabcolsep}{12pt}",
            r"\begin{tabular}{|c|c|c|c|c|}",
            r"\hline",
            r"\rowcolor{tableGreen}\textbf{Câu} & \textbf{Câu 1} & \textbf{Câu 2} & \textbf{Câu 3} & \textbf{Câu 4} \\ \hline",
            r"\textbf{Đáp án} & " + " & ".join(rf"\textbf{{\color{{hfRed}}{q['ans']}}}" for q in PART3) + r" \\ \hline",
            r"\end{tabular}",
            r"\end{center}",
            r"\vspace{4pt}",
            r"\noindent\textbf{\color{mainGreen}4. Phần B: Tóm tắt đáp số Tự luận (3,0 điểm -- 0,5 đ/câu)}",
            r"\begin{center}",
            r"\renewcommand{\arraystretch}{1.25}",
            r"\begin{tabular}{|c|c|p{12.6cm}|}",
            r"\hline",
            r"\rowcolor{tableGreen}\textbf{Câu} & \textbf{Điểm} & \textbf{Nội dung yêu cầu \& Đáp số cốt lõi} \\ \hline",
            r"\textbf{Câu 1} & 0,5 đ & CTCT X: \ce{CH3-CH2-COO-C2H5}; PTHH: \ce{CH3CH2COOC2H5 + NaOH ->[t^\circ] CH3CH2COONa + C2H5OH}. \\ \hline",
            r"\textbf{Câu 2} & 0,5 đ & X: saccharose; Y: glucose; Z: aniline; T: ethylamine. \\ \hline",
            r"\textbf{Câu 3} & 0,5 đ & $m_{\text{ethanol}} = 0,7101$ tấn; $m_{\text{tinh bột nguyên chất}} \approx 1,7863$ tấn; $x \approx 2,40$ tấn. \\ \hline",
            r"\textbf{Câu 4} & 0,5 đ & TN1: dung dịch màu tím (phản ứng biuret); TN2: chất rắn (kết tủa) màu vàng. \\ \hline",
            r"\textbf{Câu 5} & 0,5 đ & Khối lượng nhựa PE giảm phát thải = 36 kg; khối lượng ethylene tiết kiệm = 45 kg. \\ \hline",
            r"\textbf{Câu 6} & 0,5 đ & Chiều tăng dần tính khử: $\text{Ag} < \text{Fe}^{2+} < \text{Cu}$. \\ \hline",
            r"\end{tabular}",
            r"\end{center}",
        ]

    lines.append(r"\end{document}")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(f"[OK] Saved TEX:  {out_path}")


if __name__ == "__main__":
    prefix = os.path.join(OUT_DIR, "De_Kiem_Tra_CK1_Hoa_12_NguyenTruongTo_Ma104")
    build_docx(prefix + "_HocSinh.docx", is_teacher=False)
    build_docx(prefix + "_GiaoVien.docx", is_teacher=True)
    build_tex(prefix + "_HocSinh.tex", is_teacher=False)
    build_tex(prefix + "_GiaoVien.tex", is_teacher=True)
