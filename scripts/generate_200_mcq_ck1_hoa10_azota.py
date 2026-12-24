# -*- coding: utf-8 -*-
"""
Curate 200 verified, deduplicated, clean 4-choice MCQs belonging strictly to
Chemistry 10 Chapters 1, 2, 3 (Cấu tạo nguyên tử, Bảng tuần hoàn, Liên kết hóa học),
with ZERO overlap against the 2 user-uploaded review files (ĐỀ ÔN 01-11, 220 questions).

Sources (Thầy Dũng 2025-2026 project):
  - Primary: '02. Hóa 10 Cuối Kì 1 Năm 2025-2026 (Thầy Dũng)'
  - Supplement (for Ch1 & balanced Ch1/Ch2/Ch3): '01. Hóa 10 Giữa Kì 1 Năm 2025-2026 (Thầy Dũng)'

Output: Azota-ready Word document (.docx), interleaved evenly across Ch1, Ch2, Ch3.
"""
import os, re, sys, json, random, unicodedata
from collections import Counter
from difflib import SequenceMatcher
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

SCRATCH = r'C:\Users\Admin\.gemini\antigravity\brain\f5bf89de-1700-4b8b-a8c7-c467d00917c9\scratch'
POOL_CK1 = os.path.join(SCRATCH, 'extracted_hoa10_pool.json')
POOL_GK1 = os.path.join(SCRATCH, 'extracted_hoa10_gk1_pool.json')
REF_JSON = os.path.join(SCRATCH, 'ref_220_uploaded.json')
OUT_JSON = os.path.join(SCRATCH, 'selected_200_hoa10.json')
OUT_AUDIT = os.path.join(SCRATCH, 'selected_200_hoa10_audit.txt')

OUT_DOCX = r'c:\Antigravity_Thanh\San_Pham\200_Cau_Trac_Nghiem_Ch123_Hoa_10_Azota_XaoDeuChuong.docx'
COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)

# Sources excluded due to mismatched answer tables discovered during audit
BAD_SOURCES = (
    '27.Hoá 10. Cuối kì I. THPT Gia Lộc II',
    '40.Hóa 10 - CK1 - THPT LẤP VÒ 1',
    '29.HOA 10_CK1_THPTNUITHANH_DANANG',
)

# Specific defective items, typos, missing-image items, or subtle overlaps discovered during audit
EXCLUDE_ITEMS = [
    # Defective / missing symbols / missing images / wrong source answer key
    ('21.Hoá 10-CK1-THPT chuyên Lê Quý', 3),      # missing σ in 'Liên kết sigma ()'
    ('15.Hóa 10-CK1-Phan Thanh Nam', 6),          # options missing '(a)'
    ('15.Hóa 10-CK1-Phan Thanh Nam', 12),         # options missing '(a)'
    ('32.Hóa 10 - CK 1- CĐ Đà Lạt', 4),           # missing orbital overlap image
    ('36.Hoá 10-CK1_THPT KHoái CHâu', 7),         # missing orbital overlap image
    ('48.HOÁ 10 - CKI -THPT chuyên Lươ', 2),      # scrambled isotope '29Si ... 39K ... 14 19'
    ('70.HÓA 10 - CK1 - THPT THANH BÌN', 3),      # wrong key in source (nhóm A tính kim loại tăng, key says B giảm)
    ('70.HÓA 10 - CK1 - THPT THANH BÌN', 10),     # missing NaCl crystal image
    ('HÓA 10-CK1-THPT THANH KHÊ', 3),             # scrambled isotope options '28F ... 9 9 19 10'
    ('Hóa 10 -CKI- THPT Thanh Miện', 7),          # missing isotope images '1 2 3 4'
    ('Hóa 10 -CKI- THPT Thanh Miện', 12),         # missing AO images '1 2 3 4'
    ('65.HOA 10 CK1 - THPT LE LOI GIA', 3),       # truncated stem 'Orbital nguyên tử l'
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 2),       # missing [Ne]/[Ar] brackets in options
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 3),       # typo '12Ca'
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 5),       # missing [Ar] bracket in statement (3)
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 12),      # typo 'độ âm điện của Y' instead of Cl
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 17),      # missing [Ne]/[Ar] brackets in options
    ('57.Hóa 10 - CK1 - Trường THPT Gi', 4),      # 'Khối lượng riêng' debatable periodicity
    ('76.Hóa 10 - CK1 - THPT Phạm Văn', 16),      # typo 'Y (X = 17)'
    ('63.HÓA 10-CK1-TTHT.docx', 10),              # typo 'MgOH)2'
    ('64.HOÁ 10. CUỐI KÌ 1 - THPT NĐQ', 18),      # typo 'ố số 24' + dup of Cr
    ('32.Hóa 10 - CK 1- CĐ Đà Lạt', 2),           # typo '8010C' & 'công hóa trị'
    ('62.Hoá 10-CK1-Trường THPT Lương', 11),      # typo 'tinh acid'
    ('72.HÓA 10 CKI- THPT A HẢI HẬU', 12),        # typo 'đặc trung'
    # Subtle overlaps with uploaded ĐỀ ÔN 01-11
    ('02.HÓA 10-CKI-THPT SẦM SƠN', 3),            # dup DE_ON_01 Q19 (Kí hiệu phân lớp sai)
    ('60.HOA 10_CKI_NGUYEN LAN', 8),              # dup DE_ON_05 Q6 (Cấu hình Ca Z=20)
    ('68.Hoa10-CK1-THPT NDH', 1),                 # dup DE_ON_03 Q1 (Nhóm A gồm s và p)
    ('47.Hoa 10-cuoi ki 1- THPT Châu V', 14),     # dup DE_ON_03 Q1 (Nhóm A gồm s và p)
    ('28.Hóa 10 - CK1 - THPT Huỳnh Thú', 2),      # dup DE_ON_05 Q5 (N2 số cặp e dùng chung)
    ('44.HOA 10 - HOC KI I - TRUONG TH', 1),      # dup DE_ON_09 Q20 / DE_ON_08 Q5 (NaOH, Mg(OH)2, Al(OH)3)
    ('17.Hóa 10 -  CK1 - THPT Nghi Lộc', 14),     # dup DE_ON_09 Q20 (Al(OH)3, Mg(OH)2, NaOH)
    ('44.HOA 10 - HOC KI I - TRUONG TH', 4),      # dup DE_ON_04 Q4 ([Ne]3s23p1)
    ('45.HÓA 10- CUỐI KÌ 1-TRƯỜNG THPT', 1),      # dup DE_ON_04 Q4 (1s22s22p63s23p1)
    ('17.Hóa 10 -  CK1 - THPT Nghi Lộc', 10),     # dup DE_ON_04 Q4 (Al Z=13 vị trí)
    ('69.Hóa 10 - CK1 - THPT Nguyễn Vă', 4),      # dup DE_ON_03 Q9 (Al Z=13 cấu hình e)
    ('32.Hóa 10 - CK 1- CĐ Đà Lạt', 11),          # dup DE_ON_03 Q14 (Hạt nhân gồm p và n)
    ('72.HÓA 10 CKI- THPT A HẢI HẬU', 14),        # dup DE_ON_01 Q11 (Sulfur VIA chu kì 3 5 phát biểu)
    ('26.Hóa 10 - CK1 - THPT TRẦN PHÚ', 8),       # dup DE_ON_03 Q10 (O nhận 2e đạt octet)
    ('59.HÓA 10_CK1_Trường THPT Nguyễn', 12),     # dup DE_ON_04 Q2 / DE_ON_05 Q9 (Liên kết ion)
    ('73.HÓA 10-CK1-THPT NGUYỄN THÁI B', 9),      # dup DE_ON_04 Q2 / DE_ON_05 Q9 (Liên kết ion)
    ('73.HÓA 10-CK1-THPT NGUYỄN THÁI B', 14),     # dup DE_ON_03 Q19 (Chu kì là dãy nguyên tố có cùng)
    ('51.HÓA 10-CK1-THPTVINHBINH', 3),            # dup DE_ON_03 Q19 (Chu kì là tập hợp...)
    ('51.HÓA 10-CK1-THPTVINHBINH', 6),            # dup DE_ON_04 Q20 (Liên kết cộng hóa trị là)
    ('Hóa 10 -CKI- THPT Thanh Miện', 1),          # dup DE_ON_04 Q20 (Liên kết cộng hóa trị là)
    ('44.HOA 10 - HOC KI I - TRUONG TH', 12),     # dup DE_ON_04 Q20 (Khái niệm liên kết cộng hóa trị)
    ('60.HOA 10_CKI_NGUYEN LAN', 6),              # dup DE_ON_04 Q15 (Quy tắc octet)
    ('74.HOA 10-CUOI KI 1-THPT NGUYEN', 7),       # dup DE_ON_03 Q20 (Định luật tuần hoàn)
    ('74.HOA 10-CUOI KI 1-THPT NGUYEN', 8),       # dup of 55.HOÁ 10 Q9 (Ca Z=20 phát biểu sai)
    ('72.HÓA 10 CKI- THPT A HẢI HẬU', 1),         # dup DE_ON_10 Q17 (không biến đổi tuần hoàn -> khối lượng)
    ('60.HOA 10_CKI_NGUYEN LAN', 10),             # dup DE_ON_10 Q17 (không biến đổi tuần hoàn -> khối lượng)
    ('60.HOA 10_CKI_NGUYEN LAN', 5),              # dup DE_ON_07 Q4 (Liên kết CHT không phân cực)
    ('67.HÓA HỌC 10-CUỐI HK1- LÊ QUÝ Đ', 13),     # dup DE_ON_07 Q4 (Liên kết CHT không phân cực)
    ('65.HOA 10 CK1 - THPT LE LOI GIA', 17),      # dup DE_ON_04 Q14 (Liên kết hydrogen)
    ('25.Hóa 10-CK1-THPT Thanh Chương', 16),      # dup DE_ON_04 Q14 (Liên kết hydrogen)
    ('77.Hóa 10- Đề thi chính-KTHK 1 2', 3),      # dup DE_ON_07 Q16 (Số khối bằng tổng p và n)
    ('25.Hóa 10-CK1-THPT Thanh Chương', 6),       # dup DE_ON_09 Q6 / DE_ON_10 Q13 (Số hiệu nguyên tử = STT ô)
    ('73.HÓA 10-CK1-THPT NGUYỄN THÁI B', 12),     # dup DE_ON_08 Q17 (KCl liên kết ion)
    ('67.HÓA HỌC 10-CUỐI HK1- LÊ QUÝ Đ', 2),      # dup DE_ON_08 Q8 (Số e hóa trị Cl Z=17)
    # Internal near-duplicates (keep cleaner/richer version)
    ('66.HÓA 10- CK1- THPT CHU VĂN AN', 11),      # dup of 39.HOA 10 Q10 (Mg, Al, K, Ca oxide)
    ('66.HÓA 10- CK1- THPT CHU VĂN AN', 12),      # dup of 39.HOA 10 Q12 (39X 5 phát biểu)
    ('67.HÓA HỌC 10-CUỐI HK1- LÊ QUÝ Đ', 1),      # dup of 32.Hóa 10 Q9 (M 1s22s22p4 số e độc thân; also has 'ls2' typo)
    ('45.HÓA 10- CUỐI KÌ 1-TRƯỜNG THPT', 9),      # dup of 19.Hoá 10 Q8 (Cl nhận 1e đạt octet)
    ('77.Hóa 10- Đề thi chính-KTHK 1 2', 8),      # dup of Nguyễn Hồng Đạo Q7 (Na-Mg-Al-P-Cl độ âm điện)
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 15),      # dup of 55.HOÁ 10 Q6 (Na, Mg, Al tính kim loại)
    ('HÓA 10. CK1. Trường THPT số 2 Lê', 13),     # dup of 66.HÓA 10 Q3 (electron chuyển động không theo quỹ đạo xác định)
    ('44.HOA 10 - HOC KI I - TRUONG TH', 5),      # dup of 31.Hóa 10 Q2 (Nguyên tử cấu tạo rỗng, khối lượng tập trung ở hạt nhân)
    ('44.HOA 10 - HOC KI I - TRUONG TH', 7),      # dup of 76.Hóa 10 Q16 (X Z=20, Y Z=17 -> XY2 ion) — wait keep 44 Q7 since we excluded 76 Q16!
    ('74.HOA 10-CUOI KI 1-THPT NGUYEN', 3),       # dup of 52.Hóa 10 Q3 (Đồng vị khác số neutron)
    ('HÓA 10. CK1. Trường THPT số 2 Lê', 11),     # dup of 26.Hóa 10 Q3 (Định nghĩa năng lượng liên kết Eb)
    ('26.Hóa 10 - CK1 - THPT TRẦN PHÚ', 12),      # dup of 25.Hóa 10 Q1 / 69.Hóa 10 Q8 (mạng tinh thể NaCl lập phương)
    ('69.Hóa 10 - CK1 - THPT Nguyễn Vă', 8),      # dup of 25.Hóa 10 Q1 (tinh thể NaCl)
    ('60.HOA 10_CKI_NGUYEN LAN', 12),             # dup of 69.Hóa 10 Q5 (Nguyên tắc sắp xếp BTH)
    ('HOA 10-CK1-THÁI PHIÊN', 10),                # dup of 69.Hóa 10 Q5 (Nguyên tắc sắp xếp BTH)
    ('70.HÓA 10 - CK1 - THPT THANH BÌN', 9),      # dup of 78.Hóa 10 Q4 (Điền từ định luật tuần hoàn)
    ('68.Hoa10-CK1-THPT NDH', 12),                # dup of 78.Hóa 10 Q4 (Điền từ định luật tuần hoàn)
    ('36.Hoá 10-CK1_THPT KHoái CHâu', 5),         # dup of 52.Hóa 10 Q12 (Tính chất không đúng hợp chất ion)
    ('48.HOÁ 10 - CKI -THPT chuyên Lươ', 11),     # dup of 52.Hóa 10 Q12 (Phát biểu không đúng hợp chất ion)
    ('47.Hoa 10-cuoi ki 1- THPT Châu V', 6),      # dup of DE_ON_08 Q5 (11, 12, 13 tính base tăng dần)
    ('68.Hoa10-CK1-THPT NDH', 10),                # just in case
    ('59.HÓA 10_CK1_Trường THPT Nguyễn', 4),      # dup of 26.Hóa 10 Q10 (Mendeleev 1869)
    # Round 2 full 200-question manual audit exclusions
    ('[GK1]12.Hóa 10_BÀI KIỂM TRA 8 TU', 3),      # dup DE_ON_07 Q16 (Biểu thức số khối A)
    ('[GK1]12.Hóa 10_BÀI KIỂM TRA 8 TU', 5),      # missing orbital box images & '(a)'
    ('[GK1]53.Hóa 10 - GK1 - Trường TH', 2),      # typo 'Nguyên tử K có 20 proton'
    ('[GK1]Hóa 10-GK1-THPT Đức Hòa- D.', 2),      # missing description image
    ('[GK1]Hóa 10-GK1-THPT Đức Hòa- D.', 6),      # dup of 73.HÓA 10 Q3 (Orbital nguyên tử)
    ('[GK1]Hóa 10-GK1-THPT Đức Hòa- D.', 10),     # missing Sr geology table
    ('[GK1]87.Hóa 10 - GK1 - Trường TH', 5),      # wrong answer key (A=17 instead of B=35)
    ('[GK1]87.Hóa 10 - GK1 - Trường TH', 10),     # math typo in source (108,787 instead of 107,87)
    ('[GK1]46.HOA 10. THPT THSP CAN TH', 13),     # references missing image 'Dưới đây là hình ảnh'
    ('[GK1]27.Hóa 10- GK 1-THPT Chuyên', 5),      # typo 'các nguyên tử chuyển động' + dup of 66 Q3
    ('[GK1]19.Hóa 10-GK1-Trường THCS-T', 18),     # corrupted option line '3p4e)'
    ('48.HOÁ 10 - CKI -THPT chuyên Lươ', 9),      # ambiguous: both C and D are true
    ('Hóa 10 -CKI- THPT Thanh Miện', 16),         # options missing '(1)'
    ('44.HOA 10 - HOC KI I - TRUONG TH', 6),      # options missing '(1)'
    ('19.Hoá 10-CK1-THPT Kim Anh', 3),            # imprecise 'nhóm I.' instead of IA
    ('75.HOA10-CKI-THPTSO2 PHANBOICHAU', 9),      # dup DE_ON_03 Q19 (Chu kì là...)
    ('32.Hóa 10 - CK 1- CĐ Đà Lạt', 3),           # dup DE_ON_03 Q19 (Chu kì là...)
    ('Hóa 10 -CKI- THPT Thanh Miện', 5),          # dup DE_ON_09 Q6 / DE_ON_10 Q13 (STT ô)
    ('58.Hoa 10_CK1_THPT CVL', 14),               # dup DE_ON_08 Q5 (11,12,13 tính base)
    ('65.HOA 10 CK1 - THPT LE LOI GIA', 12),      # dup DE_ON_04 Q20 (Liên kết cộng hóa trị là)
    ('26.Hóa 10 - CK1 - THPT TRẦN PHÚ', 9),       # dup DE_ON_04 Q20 (Liên kết cộng hóa trị)
    ('45.HÓA 10- CUỐI KÌ 1-TRƯỜNG THPT', 13),     # dup DE_ON_05 Q5 (N2 số cặp e chung)
    ('74.HOA 10-CUOI KI 1-THPT NGUYEN', 10),      # dup DE_ON_01 Q9 (NaCl rắn, tan dẫn điện)
    ('74.HOA 10-CUOI KI 1-THPT NGUYEN', 9),       # dup DE_ON_04 Q15/Q19 (Quy tắc octet)
    ('62.Hoá 10-CK1-Trường THPT Lương', 7),       # dup DE_ON_04 Q14 (Liên kết hydrogen)
    ('31.Hóa 10, ck1, hưng yên, Quách', 9),       # dup of 70.HÓA 10 Q11 (khí hiếm neon)
    ('31.Hóa 10, ck1, hưng yên, Quách', 8),       # imprecise 'O nhận thêm 2e' in H2O + dup DE_ON_03 Q10
    ('59.HÓA 10_CK1_Trường THPT Nguyễn', 11),     # dup of 62.Hoá 10 Q5 (liên kết cho nhận)
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 10),      # depends on earlier passage (missing Z_Mg, Z_Cl)
    ('22.HÓA 10 _CUỐI KÌ I _ THPT NAM', 13),      # references missing display 'được hiển thị'
    ('HÓA 10-CK1-THPT THANH KHÊ', 10),            # 4 unnumbered statements run together awkwardly
    # Round 3 audit exclusions
    ('52.Hóa 10 - CK1 - THPT Buôn Đôn', 5),       # dup DE_ON_04 Q20 (Liên kết cộng hóa trị)
    ('HÓA 10-CKI-THPT Nguyễn Hồng Đạo', 1),       # dup DE_ON_04 Q15/Q19 (Quy tắc octet)
    ('63.HÓA 10-CK1-TTHT.docx', 16),              # dup DE_ON_04 Q14 (Liên kết hydrogen)
    ('58.Hoa 10_CK1_THPT CVL', 12),               # dup DE_ON_03 Q1 (Nhóm A gồm s và p)
    ('HOA 10-CK1-THÁI PHIÊN', 3),                 # dup DE_ON_03 Q19 (Chu kì là...)
    ('[GK1]10.HÓA 10 - GK1 - LIÊN KẾT', 11),      # dup of 63.HÓA 10 Q3 (Các lớp K, L, M, N)
    ('[GK1]10.HÓA 10 - GK1 - LIÊN KẾT', 6),       # dup of 51.HÓA 10 Q2 (cùng số proton)
    ('[GK1]10.HÓA 10 - GK1 - LIÊN KẾT', 9),       # dup of 66.HÓA 10 Q3 (mô hình hiện đại)
    ('Hóa 10 không chuyên - HK1- THPT', 11),      # dup of 76.Hóa 10 Q15 (kế tiếp tổng Z=25)
    ('[GK1]44.Hóa 10-GIỮA KÌ I-THPT TA', 11),     # dup DE_ON_11 Q6 (Định nghĩa độ âm điện)
    ('[GK1]28.HÓA 10 - GK1 - GDTX', 18),          # dup of [GK1]78.HÓA 10 Q7 (chọn cấu hình kim loại)
    # Round 4 final 4 exclusions
    ('25.Hóa 10-CK1-THPT Thanh Chương', 5),       # dup DE_ON_04 Q20 (Liên kết cộng hóa trị)
    ('HÓA 10. CK1. Trường THPT số 2 Lê', 5),      # dup DE_ON_04 Q12 / DE_ON_05 Q11 (Nhóm nguyên tố là)
    ('HOA 10-CK1-THÁI PHIÊN', 4),                 # dup DE_ON_10 Q17 (không biến đổi tuần hoàn)
    ('[GK1]78.HÓA 10 - KT GK 1', 4),              # dup of 52.Hóa 10 Q3 (phát biểu đúng về đồng vị)
    ('32.Hóa 10 - CK 1- CĐ Đà Lạt', 8),           # dup DE_ON_04 Q20 (Liên kết cộng hóa trị là...)
]
# Wait: remove 44.HOA 10 Q7 from EXCLUDE_ITEMS since it's clean and we excluded 76 Q16 (which had typo X=17)
EXCLUDE_ITEMS = [x for x in EXCLUDE_ITEMS if x != ('44.HOA 10 - HOC KI I - TRUONG TH', 7)]

BAD_REF_PAT = re.compile(
    r'(hình\s*(vẽ|bên|sau|dưới|trên|\d)|sơ\s*đồ\s*(bên|sau|dưới|trên|thí\s*nghiệm)|'
    r'bảng\s*(sau|dưới|trên|số\s*liệu|giá\s*trị)|đồ\s*thị|phổ\s*(khối\s*lượng|MS).*(sau|dưới|bên|trên|hình)|'
    r'mô\s*hình\s*(bên|sau|dưới)|minh\s*họa\s*(như\s*)?(hình|sau|dưới)|quan\s*sát\s*hình|'
    r'cho\s*biết\s*:\s*$|ghép\s*mỗi|ở\s*cột\s*A|trong\s*dãy\s*trên|'
    r'như\s*hình|dưới\s*đây\s*:\s*$|ô\s*orbital\s*nào\s*dưới\s*đây|'
    r'công\s*thức\s*(cấu\s*tạo|electron|Lewis)\s*(sau|dưới\s*đây)\s*:?\s*$|'
    r'các\s*ô\s*orbital\s*như\s*sau|bảng\s*tuần\s*hoàn\s*rút\s*gọn|'
    r'được\s*cho\s*trong\s*bảng\s*sau|ghi\s*trong\s*bảng\s*sau|'
    r'sự\s*xen\s*phủ\s*orbital\s*như\s*sau|ô\s*mạng\s*tinh\s*thể.*như\s*sau|'
    r'hình\s*ảnh\s*(dưới|sau|bên|trên)|thí\s*nghiệm\s*(dưới|sau|bên)\s*đây)',
    re.I
)

META_TAG_PAT = re.compile(r'^(?:(?:\([^)]{1,25}\)|\[[^\]]{1,25}\])\s*|[A-Z]-[^\n]{2,40}HH\d\.\d\s*)+')
UNI_SUB = str.maketrans('₀₁₂₃₄₅₆₇₈₉', '0123456789')
UNI_SUP = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+-')

STOPWORDS = {
    'la', 'cua', 'cac', 'trong', 'sau', 'day', 'nao', 'nguyen', 'tu', 'to', 'chat',
    'hop', 'phan', 'co', 'duoc', 'mot', 'hai', 'ba', 'cho', 'biet', 'voi', 'va',
    'khi', 'de', 'tai', 'theo', 'tuong', 'ung', 'dung', 'sai', 'khong', 'phai',
    'thuoc', 'nhieu', 'bao', 'so', 'bang', 'hinh', 'thanh', 'giua', 'nhung',
    'cau', 'tao', 'phat', 'bieu', 'nhan', 'xet', 'ket', 'luan', 'thu',
    'chieu', 'tang', 'giam', 'dan', 'trai', 'sang', 'tren', 'xuong', 'duoi',
    'tuan', 'hoan', 'hoa', 'hoc', 'dien', 'tich', 'hat', 'nhan', 'lien', 'ket',
}


def strip_accents(s):
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    return s.replace('đ', 'd').replace('Đ', 'D')


def clean_marked_text(s):
    if not s:
        return ''
    s = unicodedata.normalize('NFC', s)
    s = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', s)
    s = s.replace('\xa0', ' ')
    s = re.sub(r'\s*<g>\s*$', '', s)
    s = META_TAG_PAT.sub('', s).strip()
    # Normalize unicode sub/sup into ~...~ and ^...^
    s = re.sub(r'([₀₁₂₃₄₅₆₇₈₉]+)', lambda m: '~' + m.group(1).translate(UNI_SUB) + '~', s)
    s = re.sub(r'([⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)', lambda m: '^' + m.group(1).translate(UNI_SUP) + '^', s)
    # Remove empty sub/sup whitespace and move leading/trailing spaces outside ~...~ and ^...^
    s = re.sub(r'~\s+~|\^\s+\^', ' ', s)
    s = re.sub(r'~\s+([^~]+?)~', r' ~\1~', s)
    s = re.sub(r'~([^~]+?)\s+~', r'~\1~ ', s)
    s = re.sub(r'\^\s+([^\^]+?)\^', r' ^\1^', s)
    s = re.sub(r'\^([^\^]+?)\s+\^', r'^\1^ ', s)
    s = re.sub(r'~~', '', s)
    s = re.sub(r'\^\^', '', s)
    # Minor source typo fixes verified during manual audit
    s = s.replace('được dung để', 'được dùng để')
    s = s.replace('biến quảng cáo', 'biển quảng cáo')
    s = s.replace('eletron', 'electron')
    s = s.replace('lithiium', 'lithium')
    s = s.replace('Hidroxide', 'Hydroxide')
    s = re.sub(r'\banion \^6-\^', 'anion X^6-^', s)
    s = re.sub(r'(?m)^4\) ', '(4) ', s)
    # Remove stray spaces between base and superscript/subscript
    s = re.sub(r'(10|[1-7n][spdf]|Na|K|Mg|Ca|Al|Fe|Cl|Br|O|S|N|P|M|X|Y|R)\s+(\^[^\^]+\^)', r'\1\2', s)
    s = re.sub(r'([A-Za-z\)])\s+(~[0-9]+~)', r'\1\2', s)
    # Clean any remaining whitespace inside ~...~ or ^...^
    s = re.sub(r'~\s+([^~]+?)~', r' ~\1~', s)
    s = re.sub(r'~([^~]+?)\s+~', r'~\1~ ', s)
    s = re.sub(r'\^\s+([^\^]+?)\^', r' ^\1^', s)
    s = re.sub(r'\^([^\^]+?)\s+\^', r'^\1^ ', s)
    lines = [re.sub(r'[ \t]+', ' ', ln).strip() for ln in s.split('\n')]
    s = '\n'.join(ln for ln in lines if ln)
    s = re.sub(r'\s+([,\.;:\?\!])', r'\1', s)
    s = re.sub(r'([a-zA-Z0-9~^])(\(đều|\(acid|\(base)', r'\1 \2', s)
    return s.strip()


def plain_text(s):
    if not s:
        return ''
    s = clean_marked_text(s)
    s = re.sub(r'[~^]', '', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def norm_key(s):
    s = strip_accents(plain_text(s).lower())
    s = re.sub(r'[^a-z0-9]+', ' ', s).strip()
    return s


def content_tokens(s):
    return set(t for t in norm_key(s).split() if len(t) >= 2 and t not in STOPWORDS)


def extract_numbers(s):
    return set(re.findall(r'\d+(?:[,\.]\d+)?', plain_text(s)))


def auto_chem_markup(s):
    """Ensure chemical formulas, electron configs, ions have proper ~sub~ and ^sup^ markup."""
    # Fix split spaces inside electron configs like '1s 22s2' -> '1s^2^2s^2^'
    s = re.sub(r'\b([1-7][spdf])\s+(\d{1,2})(?=[1-7][spdf]|\b|[,\.;:])', r'\1^\2^', s)
    # Electron configurations like 1s22s22p63s23p5, ns2np4, 3d54s1
    def fmt_cfg(m):
        tok = m.group(0)
        if '~' in tok or '^' in tok:
            return tok
        return re.sub(r'([1-7n][spdf])(\d{1,2})', r'\1^\2^', tok)
    s = re.sub(r'\b(?:[1-7n][spdf]\d{1,2}){1,12}\b', fmt_cfg, s)

    # Common ions & formulas
    repls = [
        (r'(?<!\w)H2SO4(?!\w)', 'H~2~SO~4~'),
        (r'(?<!\w)H2SO3(?!\w)', 'H~2~SO~3~'),
        (r'(?<!\w)H2SiO3(?!\w)', 'H~2~SiO~3~'),
        (r'(?<!\w)H3PO4(?!\w)', 'H~3~PO~4~'),
        (r'(?<!\w)HClO4(?!\w)', 'HClO~4~'),
        (r'(?<!\w)HNO3(?!\w)', 'HNO~3~'),
        (r'(?<!\w)H2CO3(?!\w)', 'H~2~CO~3~'),
        (r'(?<!\w)H2S2O3(?!\w)', 'H~2~S~2~O~3~'),
        (r'(?<!\w)H2O(?!\w)', 'H~2~O'),
        (r'(?<!\w)H2S(?!\w)', 'H~2~S'),
        (r'(?<!\w)NH3(?!\w)', 'NH~3~'),
        (r'(?<!\w)PH3(?!\w)', 'PH~3~'),
        (r'(?<!\w)CH4(?!\w)', 'CH~4~'),
        (r'(?<!\w)SiH4(?!\w)', 'SiH~4~'),
        (r'(?<!\w)C2H2(?!\w)', 'C~2~H~2~'),
        (r'(?<!\w)C2H4(?!\w)', 'C~2~H~4~'),
        (r'(?<!\w)C2H6(?!\w)', 'C~2~H~6~'),
        (r'(?<!\w)C2H5OH(?!\w)', 'C~2~H~5~OH'),
        (r'(?<!\w)CH3OH(?!\w)', 'CH~3~OH'),
        (r'(?<!\w)CO2(?!\w)', 'CO~2~'),
        (r'(?<!\w)SO2(?!\w)', 'SO~2~'),
        (r'(?<!\w)SO3(?!\w)', 'SO~3~'),
        (r'(?<!\w)SiO2(?!\w)', 'SiO~2~'),
        (r'(?<!\w)Cl2O(?!\w)', 'Cl~2~O'),
        (r'(?<!\w)Cl2O7(?!\w)', 'Cl~2~O~7~'),
        (r'(?<!\w)P2O5(?!\w)', 'P~2~O~5~'),
        (r'(?<!\w)N2O5(?!\w)', 'N~2~O~5~'),
        (r'(?<!\w)Na2O(?!\w)', 'Na~2~O'),
        (r'(?<!\w)K2O(?!\w)', 'K~2~O'),
        (r'(?<!\w)Al2O3(?!\w)', 'Al~2~O~3~'),
        (r'(?<!\w)MgCl2(?!\w)', 'MgCl~2~'),
        (r'(?<!\w)CaCl2(?!\w)', 'CaCl~2~'),
        (r'(?<!\w)AlCl3(?!\w)', 'AlCl~3~'),
        (r'(?<!\w)PCl5(?!\w)', 'PCl~5~'),
        (r'(?<!\w)PF3(?!\w)', 'PF~3~'),
        (r'(?<!\w)BeH2(?!\w)', 'BeH~2~'),
        (r'(?<!\w)Mg\(OH\)2(?!\w)', 'Mg(OH)~2~'),
        (r'(?<!\w)Al\(OH\)3(?!\w)', 'Al(OH)~3~'),
        (r'(?<!\w)Ca\(OH\)2(?!\w)', 'Ca(OH)~2~'),
        (r'(?<!\w)Si\(OH\)4(?!\w)', 'Si(OH)~4~'),
        (r'(?<!\w)H2(?!\w)', 'H~2~'),
        (r'(?<!\w)O2(?!\w)', 'O~2~'),
        (r'(?<!\w)N2(?!\w)', 'N~2~'),
        (r'(?<!\w)F2(?!\w)', 'F~2~'),
        (r'(?<!\w)Cl2(?!\w)', 'Cl~2~'),
        (r'(?<!\w)Br2(?!\w)', 'Br~2~'),
        (r'(?<!\w)I2(?!\w)', 'I~2~'),
        (r'(?<!\w)SO42-(?!\w)', 'SO~4~^2-^'),
        (r'(?<!\w)PO43-(?!\w)', 'PO~4~^3-^'),
        (r'(?<!\w)NH4\+(?!\w)', 'NH~4~^+^'),
        (r'(?<!\w)NO3-(?!\w)', 'NO~3~^-^'),
        (r'(?<!\w)CO32-(?!\w)', 'CO~3~^2-^'),
        (r'(?<!\w)OH-(?!\w)', 'OH^-^'),
        (r'(?<!\w)(Na|K|Li|H|R|X|Y|M)\+(?!\w)', r'\1^+^'),
        (r'(?<!\w)(Mg|Ca|Ba|Fe|Cu|Zn|R|X|Y|M)2\+(?!\w)', r'\1^2+^'),
        (r'(?<!\w)(Al|Fe|R|X|Y|M)3\+(?!\w)', r'\1^3+^'),
        (r'(?<!\w)(F|Cl|Br|I|X|Y|M)-(?!\w)', r'\1^-^'),
        (r'(?<!\w)(O|S|X|Y|M)2-(?!\w)', r'\1^2-^'),
        (r'(?<!\w)(N|P|X|Y|M)3-(?!\w)', r'\1^3-^'),
        # Generic oxides/hydroxides like R2O5, R2O7, X2O3, XO3, H2XO4, X(OH)2, XY2, X2Y
        (r'(?<!\w)([RXYM])2O([357])(?!\w)', r'\1~2~O~\2~'),
        (r'(?<!\w)([RXYM])2O(?!\w)', r'\1~2~O'),
        (r'(?<!\w)([RXYM])O([23])(?!\w)', r'\1O~\2~'),
        (r'(?<!\w)H2([RXYM])O([34])(?!\w)', r'H~2~\1O~\2~'),
        (r'(?<!\w)([RXYM])\(OH\)([23])(?!\w)', r'\1(OH)~\2~'),
        (r'(?<!\w)XY2(?!\w)', 'XY~2~'),
        (r'(?<!\w)X2Y3(?!\w)', 'X~2~Y~3~'),
        (r'(?<!\w)X2Y(?!\w)', 'X~2~Y'),
        (r'(?<!\w)Y2X(?!\w)', 'Y~2~X'),
    ]
    for pat, rep in repls:
        s = re.sub(pat, rep, s)
    s = re.sub(r'~~', '', s)
    s = re.sub(r'\^\^', '', s)
    return s


def classify_hoa10(stem_p, opts_p):
    all_t = (stem_p + ' ' + ' '.join(opts_p.values())).lower()
    st = stem_p.lower()

    if re.search(r'(đối\s*tượng\s*nghiên\s*cứu\s*của\s*h[oó]a\s*học|phương\s*pháp\s*nghiên\s*cứu\s*h[oó]a\s*học|vai\s*trò\s*của\s*h[oó]a\s*học|an\s*toàn\s*phòng\s*thí\s*nghiệm|hiện\s*tượng\s*nào\s*là\s*hiện\s*tượng\s*h[oó]a\s*học|ngành\s*nông\s*nghiệp.*sản\s*phẩm\s*h[oó]a\s*học)', all_t):
        return 0, 'Nhập môn Hóa học (LOẠI)'

    if re.search(
        r'(số\s*oxi\s*h[oó]a|oxi\s*h[oó]a\s*[-–]\s*khử|phản\s*ứng\s*oxi\s*h[oó]a|'
        r'chất\s*khử|chất\s*oxi\s*h[oó]a|quá\s*trình\s*oxi\s*h[oó]a|quá\s*trình\s*khử|'
        r'sự\s*oxi\s*h[oó]a|sự\s*khử|bị\s*oxi\s*h[oó]a|bị\s*khử|'
        r'tổng\s*hệ\s*số\s*(nguyên|tối\s*giản|cân\s*bằng)|hệ\s*số\s*cân\s*bằng|'
        r'cân\s*bằng\s*phương\s*trình|tỉ\s*lệ\s*a\s*:\s*b|nhường.*nhận.*oxi\s*h[oó]a|'
        r'tăng\s*số\s*oxi|giảm\s*số\s*oxi|thay\s*đổi\s*số\s*oxi|'
        r'enthalpy|biến\s*thiên\s*enthalpy|tỏa\s*nhiệt|thu\s*nhiệt)',
        all_t
    ):
        return 4, 'Chương 4: Oxi hóa - khử (LOẠI)'

    if re.search(r'(?:^|\s)[a-z]\s*[A-Z][a-z]?\w*\s*\+\s*[a-z]\s*[A-Z]|hệ\s*số\s*tối\s*giản|tỉ\s*lệ\s*số\s*phân\s*tử\s*bị', stem_p):
        return 4, 'Chương 4: Oxi hóa - khử (LOẠI)'

    # Fix Ch1 miscategorized as Ch2 when asking about số khối of helium (C002!)
    if re.search(r'(số\s*khối\s*của\s*nguyên\s*tử|số\s*proton.*số\s*neutron.*số\s*khối|số\s*hiệu\s*nguyên\s*tử\s*và\s*số\s*khối)', st):
        return 1, 'Chương 1: Cấu tạo nguyên tử'
    # Fix Ch3 xen phủ p-p miscategorized as Ch1
    if re.search(r'xen\s*phủ\s*(trục|bên|p\s*[-–]\s*p|s\s*[-–]\s*p|s\s*[-–]\s*s|orbital|ao)', all_t):
        return 3, 'Chương 3: Liên kết hóa học'
    # Fix Ch2 Định luật tuần hoàn miscategorized as Ch1
    if re.search(r'(biến\s*đổi.*điện\s*tích\s*hạt\s*nhân|định\s*luật\s*tuần\s*hoàn)', st):
        return 2, 'Chương 2: Bảng tuần hoàn'

    if re.search(
        r'(liên\s*kết\s*(ion|cộng\s*h[oó]a\s*trị|hydrogen|hiđro|hiđrô|kim\s*loại|cho\s*[-–]?\s*nhận|phối\s*trí|đơn|đôi|ba|sigma|pi|\bσ\b|\bπ\b|h[oó]a\s*học)|'
        r'hợp\s*chất\s*ion|tinh\s*thể\s*(ion|nacl|muối)|mạng\s*tinh\s*thể|'
        r'quy\s*tắc\s*(octet|bát\s*tử)|qui\s*tắc\s*(octet|bát\s*tử)|'
        r'tương\s*tác\s*van\s*der\s*waals|lực\s*van\s*der\s*waals|lưỡng\s*cực\s*tạm\s*thời|'
        r'năng\s*lượng\s*liên\s*kết|eb\s*=|'
        r'công\s*thức\s*(lewis|electron\s*của\s*phân\s*tử|cấu\s*tạo)|'
        r'cặp\s*electron\s*(dùng\s*chung|chung|h[oó]a\s*trị\s*chưa\s*tham\s*gia)|'
        r'góp\s*chung\s*electron|lực\s*hút\s*tĩnh\s*điện\s*giữa\s*(các\s*)?ion|'
        r'hiệu\s*độ\s*âm\s*điện|Δχ|độ\s*phân\s*cực|'
        r'nhiệt\s*độ\s*(sôi|nóng\s*chảy).*(cao\s*hơn|thấp\s*hơn|cao\s*nhất|thấp\s*nhất|tăng\s*dần|giảm\s*dần|liên\s*kết|hf|h2o|nh3|h2s|hcl|ch4|nacl|ion|cộng\s*h[oó]a\s*trị)|'
        r'dẫn\s*điện.*(nóng\s*chảy|dung\s*dịch)|tạo\s*thành\s*ion\s*[a-z]|'
        r'xu\s*hướng\s*(nhường|nhận)\s*(đi\s*)?(bao\s*nhiêu|\d+)\s*electron|'
        r'quá\s*trình\s*tạo\s*(thành\s*)?(ion|cation|anion)|ion\s*(đơn|đa)\s*nguyên\s*tử|'
        r'nhường\s*\d+\s*electron\s*để\s*đạt|nhận\s*(thêm\s*)?\d+\s*electron\s*để\s*đạt|'
        r'số\s*liên\s*kết\s*(σ|π|sigma|pi|đơn|đôi|ba|cộng\s*h[oó]a\s*trị)|'
        r'cộng\s*h[oó]a\s*trị\s*(không\s*)?phân\s*cực|phân\s*tử\s*không\s*phân\s*cực)',
        all_t
    ):
        if re.search(r'(vị\s*trí\s*của.*bảng\s*tuần\s*hoàn|thuộc\s*chu\s*kì|thuộc\s*nhóm\s*[iv])', st):
            return 2, 'Chương 2: Bảng tuần hoàn'
        if re.search(r'(cấu\s*hình\s*electron\s*của\s*(nguyên\s*tử|ion)|tổng\s*số\s*hạt.*trong\s*ion)', st) and not re.search(r'(octet|liên\s*kết)', st):
            return 1, 'Chương 1: Cấu tạo nguyên tử'
        return 3, 'Chương 3: Liên kết hóa học'

    if re.search(
        r'(bảng\s*(hệ\s*thống\s*)?tuần\s*hoàn|định\s*luật\s*tuần\s*hoàn|mendeleev|menđêlêép|'
        r'chu\s*k[ìi]|nhóm\s*(a|b|ia|iia|iiia|iva|va|via|viia|viiia|ib|iib|iiib|ivb|vb|vib|viib|viiib|nguyên\s*tố|kim\s*loại\s*kiềm|halogen|khí\s*hiếm)|'
        r'ô\s*(nguyên\s*tố|thứ\s*\d+|số\s*\d+)|'
        r'độ\s*âm\s*điện|bán\s*kính\s*nguyên\s*tử|'
        r'tính\s*kim\s*loại|tính\s*phi\s*kim|tính\s*acid|tính\s*base|tính\s*bazơ|tính\s*lưỡng\s*tính|'
        r'oxide\s*(cao\s*nhất|ứng\s*với\s*h[oó]a\s*trị\s*cao\s*nhất)|oxit\s*cao\s*nhất|'
        r'hydroxide\s*(cao\s*nhất|tương\s*ứng)|hiđroxit\s*(cao\s*nhất|tương\s*ứng)|'
        r'hợp\s*chất\s*khí\s*với\s*hydrogen|h[oó]a\s*trị\s*cao\s*nhất\s*(với|trong)\s*oxygen|'
        r'biến\s*đổi\s*tuần\s*hoàn|nguyên\s*tắc\s*sắp\s*xếp|'
        r'khối\s*nguyên\s*tố|nguyên\s*tố\s*(họ\s*)?(s|p|d|f)\b|hàng\s*ngang|cột\s*dọc|'
        r'kim\s*loại\s*kiềm|kiềm\s*thổ|halogen|khí\s*hiếm|phi\s*kim\s*mạnh\s*nhất|kim\s*loại\s*mạnh\s*nhất)',
        all_t
    ):
        # Double-check: asking about cấu hình electron of kim loại/phi kim/nguyên tử without BTH terms -> Ch1
        if re.search(r'^cấu\s*hình\s*electron\s*(nào\s*sau\s*đây|của\s*nguyên\s*tử)', st) and not re.search(r'(chu\s*kì|nhóm|bảng\s*tuần\s*hoàn)', all_t):
            return 1, 'Chương 1: Cấu tạo nguyên tử'
        return 2, 'Chương 2: Bảng tuần hoàn'

    if re.search(
        r'(hạt\s*nhân|vỏ\s*nguyên\s*tử|proton|neutron|nơtron|electron|hạt\s*mang\s*điện|hạt\s*không\s*mang\s*điện|'
        r'đồng\s*vị|số\s*khối|số\s*hiệu\s*nguyên\s*tử|điện\s*tích\s*hạt\s*nhân|k[íi]\s*hiệu\s*nguyên\s*tử|'
        r'nguyên\s*tử\s*khối\s*trung\s*bình|phổ\s*khối\s*lượng|tỉ\s*lệ\s*phần\s*trăm.*đồng\s*vị|'
        r'cấu\s*hình\s*electron|lớp\s*electron|phân\s*lớp|orbital|obitan|\bao\b|ô\s*lượng\s*tử|'
        r'lớp\s*(k|l|m|n)\b|electron\s*độc\s*thân|electron\s*lớp\s*ngoài\s*cùng|electron\s*h[oó]a\s*trị|'
        r'mô\s*hình\s*(rutherford|bohr|hiện\s*đại|hành\s*tinh)|thomson|chadwick|millikan|'
        r'khối\s*lượng\s*(của\s*)?(nguyên\s*tử|1\s*nguyên\s*tử|proton|electron|neutron)|amu|'
        r'hình\s*cầu|hình\s*số\s*8|đám\s*mây\s*electron|mức\s*năng\s*lượng|tổng\s*số\s*hạt|'
        r'1s2|2s2|2p|3s|3p|3d|4s|\[ne\]|\[ar\]|nguyên\s*tố\s*h[oó]a\s*học\s*là)',
        all_t
    ):
        return 1, 'Chương 1: Cấu tạo nguyên tử'

    return 0, 'Chưa phân loại'


def is_overlap_with_ref(q_stem_p, q_opts_p, refs):
    q_ns = norm_key(q_stem_p)
    q_full_ns = norm_key(q_stem_p + ' ' + ' '.join(q_opts_p.values()))
    q_toks = content_tokens(q_stem_p)
    q_nums = extract_numbers(q_stem_p)
    q_opt_norms = [norm_key(v) for v in q_opts_p.values()]

    for r in refs:
        r_ns = r['ns']
        r_toks = r['toks']
        r_nums = r['nums']

        if q_ns == r_ns:
            return True
        min_l, max_l = min(len(q_ns), len(r_ns)), max(len(q_ns), len(r_ns))
        if min_l >= 25 and min_l / max_l >= 0.70 and (q_ns in r_ns or r_ns in q_ns):
            return True

        nums_compat = (not q_nums and not r_nums) or (q_nums == r_nums)
        if not nums_compat:
            continue

        if len(q_toks) >= 3 and len(r_toks) >= 3:
            jac = len(q_toks & r_toks) / len(q_toks | r_toks)
            if jac >= 0.68:
                return True

        if min_l / max_l >= 0.60:
            sm = SequenceMatcher(None, q_ns, r_ns)
            if sm.real_quick_ratio() >= 0.62 and sm.quick_ratio() >= 0.62:
                sr = sm.ratio()
                if sr >= 0.84:
                    return True
                if sr >= 0.62:
                    r_opt_str = r['opt_ns']
                    opt_hits = sum(1 for o in q_opt_norms if len(o) >= 2 and re.search(r'(?:^|\s)' + re.escape(o) + r'(?:\s|$)', r_opt_str))
                    if opt_hits >= 3:
                        return True

        if abs(len(q_full_ns) - len(r['full_ns'])) <= max(len(q_full_ns), len(r['full_ns'])) * 0.30:
            smf = SequenceMatcher(None, q_full_ns, r['full_ns'])
            if smf.real_quick_ratio() >= 0.76 and smf.quick_ratio() >= 0.76:
                if smf.ratio() >= 0.76:
                    return True
    return False


def is_internal_dup(q, kept):
    q_ns = q['ns']
    q_toks = q['toks']
    q_nums = q['nums']
    q_opt_sig = q['opt_sig']
    for k in kept:
        if q_ns == k['ns']:
            return True
        nums_compat = (not q_nums and not k['nums']) or (q_nums == k['nums'])
        if not nums_compat:
            continue
        min_l, max_l = min(len(q_ns), len(k['ns'])), max(len(q_ns), len(k['ns']))
        if min_l >= 25 and min_l / max_l >= 0.70 and (q_ns in k['ns'] or k['ns'] in q_ns):
            return True
        if len(q_toks) >= 3 and len(k['toks']) >= 3:
            jac = len(q_toks & k['toks']) / len(q_toks | k['toks'])
            if jac >= 0.68:
                return True
        if min_l / max_l >= 0.60:
            sm = SequenceMatcher(None, q_ns, k['ns'])
            if sm.real_quick_ratio() >= 0.55 and sm.quick_ratio() >= 0.55:
                sr = sm.ratio()
                if sr >= 0.82:
                    return True
                if q_opt_sig == k['opt_sig'] and sr >= 0.50:
                    return True
    return False


def add_marked_runs(p, text, size=12, bold=False, italic=False, color=None, underline=False):
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    for tok in tokens:
        if not tok:
            continue
        is_sub = tok.startswith('~') and tok.endswith('~') and len(tok) >= 3
        is_sup = tok.startswith('^') and tok.endswith('^') and len(tok) >= 3
        content = tok[1:-1] if (is_sub or is_sup) else tok
        r = p.add_run(content)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r.underline = underline
        if color is not None:
            r.font.color.rgb = color
        if is_sub:
            r.font.subscript = True
        elif is_sup:
            r.font.superscript = True


def add_azota_options(doc, opts, answer):
    max_len = max(len(re.sub(r'[~^]', '', opts[k])) for k in 'ABCD')
    if max_len <= 18:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(4)
        for pos_cm in (4.3, 8.6, 12.9):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(pos_cm), WD_TAB_ALIGNMENT.LEFT)
        for idx, k in enumerate('ABCD'):
            if idx > 0:
                p.add_run('\t')
            r_lbl = p.add_run(f"{k}.")
            r_lbl.bold = True
            r_lbl.font.name = 'Times New Roman'
            r_lbl.font.size = Pt(12)
            if k == answer:
                r_lbl.underline = True
            add_marked_runs(p, ' ' + opts[k], size=12)
    elif max_len <= 42:
        for pair in (('A', 'B'), ('C', 'D')):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2 if pair == ('A', 'B') else 4)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(8.8), WD_TAB_ALIGNMENT.LEFT)
            for idx, k in enumerate(pair):
                if idx > 0:
                    p.add_run('\t')
                r_lbl = p.add_run(f"{k}.")
                r_lbl.bold = True
                r_lbl.font.name = 'Times New Roman'
                r_lbl.font.size = Pt(12)
                if k == answer:
                    r_lbl.underline = True
                add_marked_runs(p, ' ' + opts[k], size=12)
    else:
        for idx, k in enumerate('ABCD'):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2 if idx < 3 else 4)
            r_lbl = p.add_run(f"{k}.")
            r_lbl.bold = True
            r_lbl.font.name = 'Times New Roman'
            r_lbl.font.size = Pt(12)
            if k == answer:
                r_lbl.underline = True
            add_marked_runs(p, ' ' + opts[k], size=12)


def main():
    raw_ck1 = json.load(open(POOL_CK1, encoding='utf-8'))
    raw_gk1 = json.load(open(POOL_GK1, encoding='utf-8'))
    raw_refs = json.load(open(REF_JSON, encoding='utf-8'))

    refs = []
    for r in raw_refs:
        sp = plain_text(r['stem'])
        refs.append({
            'de': r['de'],
            'qnum': r['qnum'],
            'stem': sp,
            'ns': norm_key(sp),
            'opt_ns': norm_key(r['opt_txt']),
            'full_ns': norm_key(r['full']),
            'toks': content_tokens(sp),
            'nums': extract_numbers(sp),
        })

    # Tag pool tier: 0 = CK1 (Folder 02, primary), 1 = GK1 (Folder 01, supplement)
    combined = []
    for q in raw_ck1:
        q = dict(q)
        q['tier'] = 0
        combined.append(q)
    for q in raw_gk1:
        q = dict(q)
        q['tier'] = 1
        combined.append(q)

    method_prio = {'underline': 0, 'red': 1, 'highlight': 2, 'inline': 3, 'table_matched': 4, 'mcmix_matched': 5, 'table': 6, 'ans_text': 7}
    combined.sort(key=lambda q: (q['tier'], method_prio.get(q.get('ans_method'), 9), q['source'], q['qnum']))

    candidates = []
    for q in combined:
        src = q['source']
        if any(src.startswith(bs) or (src.startswith('[GK1]') and src[5:].startswith(bs)) for bs in BAD_SOURCES):
            continue
        if any(src.startswith(pref) and q['qnum'] == qn for pref, qn in EXCLUDE_ITEMS):
            continue
        if not q.get('answer') or q['answer'] not in 'ABCD':
            continue
        if q.get('has_bad'):
            continue

        stem = auto_chem_markup(clean_marked_text(q['stem']))
        opts = {k: auto_chem_markup(clean_marked_text(q['opts'][k])) for k in 'ABCD'}
        sp = plain_text(stem)
        op = {k: plain_text(opts[k]) for k in 'ABCD'}

        if len(sp) < 15:
            continue
        if BAD_REF_PAT.search(sp):
            continue
        # Block recurring exact-concept repeats of DE_ON_04 Q20 / DE_ON_03 Q19
        if re.match(r'^(khái\s*niệm.*)?liên\s*kết\s*cộng\s*h[oó][aá]\s*trị\s*là\b', sp, re.I):
            continue
        if any(len(op[k]) == 0 or len(op[k]) > 320 for k in 'ABCD'):
            continue
        if any(re.search(r'(Câu\s+\d+|PHẦN\s+II|ĐÁP\s*ÁN|HƯỚNG\s*DẪN)', op[k], re.I) for k in 'ABCD'):
            continue
        if re.search(r'(PHẦN\s+II|ĐÁP\s*ÁN|HƯỚNG\s*DẪN)', sp, re.I):
            continue
        if len(set(norm_key(op[k]) for k in 'ABCD')) < 4:
            continue

        ch_id, ch_name = classify_hoa10(sp, op)
        if ch_id not in (1, 2, 3):
            continue

        if is_overlap_with_ref(sp, op, refs):
            continue

        item = {
            'tier': q['tier'],
            'source': src,
            'qnum': q['qnum'],
            'ans_method': q['ans_method'],
            'stem': stem,
            'opts': opts,
            'answer': q['answer'],
            'ch_id': ch_id,
            'ch_name': ch_name,
            'ns': norm_key(sp),
            'toks': content_tokens(sp),
            'nums': extract_numbers(sp),
            'opt_sig': tuple(sorted(norm_key(op[k]) for k in 'ABCD')),
        }
        if is_internal_dup(item, candidates):
            continue
        candidates.append(item)

    print(f"Total clean non-overlapping Ch1-Ch3 candidates: {len(candidates)}")
    for cid in (1, 2, 3):
        c_ck1 = sum(1 for q in candidates if q['ch_id'] == cid and q['tier'] == 0)
        c_gk1 = sum(1 for q in candidates if q['ch_id'] == cid and q['tier'] == 1)
        print(f"  Ch{cid}: total={c_ck1+c_gk1} (Folder 02 CK1={c_ck1}, Folder 01 GK1={c_gk1})")

    # Select balanced 200: target ~67 Ch1, ~67 Ch2, ~66 Ch3 (prioritizing Folder 02 CK1 first, then reliable method)
    by_ch = {i: [q for q in candidates if q['ch_id'] == i] for i in (1, 2, 3)}
    for cid in (1, 2, 3):
        by_ch[cid].sort(key=lambda q: (q['tier'], method_prio.get(q['ans_method'], 9), -min(len(q['stem']), 160)))

    # Target exact balance (or cap by availability)
    targets = {1: 67, 2: 67, 3: 66}
    chosen_by_ch = {}
    rem = 0
    for cid in (1, 2, 3):
        take = min(len(by_ch[cid]), targets[cid])
        chosen_by_ch[cid] = by_ch[cid][:take]
        rem += targets[cid] - take
    # If any chapter had fewer than target (unlikely), fill from others
    while rem > 0:
        for cid in (2, 3, 1):
            if rem == 0:
                break
            if len(chosen_by_ch[cid]) < len(by_ch[cid]):
                chosen_by_ch[cid].append(by_ch[cid][len(chosen_by_ch[cid])])
                rem -= 1

    rng = random.Random(20261224)
    for cid in (1, 2, 3):
        rng.shuffle(chosen_by_ch[cid])

    counts = {cid: len(chosen_by_ch[cid]) for cid in (1, 2, 3)}
    queues = {cid: list(chosen_by_ch[cid]) for cid in (1, 2, 3)}
    selected = []
    used = {cid: 0 for cid in (1, 2, 3)}
    last_cid = None
    for _ in range(200):
        avail = [c for c in (1, 2, 3) if queues[c]]
        non_rep = [c for c in avail if c != last_cid]
        pool_c = non_rep if non_rep else avail
        best_c = min(pool_c, key=lambda c: ((used[c] + 0.5) / counts[c], c))
        selected.append(queues[best_c].pop(0))
        used[best_c] += 1
        last_cid = best_c

    assert len(selected) == 200, f"Expected 200, got {len(selected)}"
    same_adj = sum(1 for i in range(len(selected) - 1) if selected[i]['ch_id'] == selected[i + 1]['ch_id'])
    print(f"\nSelected 200 chapter distribution: {counts}")
    print(f"Tier breakdown: Folder 02 CK1={sum(1 for q in selected if q['tier']==0)}, Folder 01 GK1={sum(1 for q in selected if q['tier']==1)}")
    print(f"Consecutive same-chapter pairs: {same_adj}")
    print(f"Answer letter distribution: {dict(Counter(q['answer'] for q in selected))}")
    print(f"Unique exam sources: {len(set(q['source'] for q in selected))}")

    out_clean = [{k: v for k, v in q.items() if k not in ('ns', 'toks', 'nums', 'opt_sig')} for q in selected]
    with open(OUT_JSON, 'w', encoding='utf-8') as f:
        json.dump(out_clean, f, ensure_ascii=False, indent=2)

    with open(OUT_AUDIT, 'w', encoding='utf-8') as f:
        for i, q in enumerate(selected, 1):
            t_lbl = 'CK1' if q['tier'] == 0 else 'GK1'
            f.write(f"Q{i:03d} [Ch{q['ch_id']} | {t_lbl} | {q['source'][:32]} Q{q['qnum']} | {q['ans_method']} | ANS={q['answer']}]\n")
            f.write(f"  S: {q['stem'].replace(chr(10), ' / ')}\n")
            f.write(f"  A: {q['opts']['A']}  |  B: {q['opts']['B']}  |  C: {q['opts']['C']}  |  D: {q['opts']['D']}\n")

    # Build Azota Word document
    doc = docx.Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(1.5)
        sec.bottom_margin = Cm(1.5)
        sec.left_margin = Cm(1.8)
        sec.right_margin = Cm(1.8)

    p_sec = doc.add_paragraph()
    p_sec.paragraph_format.space_before = Pt(4)
    p_sec.paragraph_format.space_after = Pt(6)
    r_s1 = p_sec.add_run('PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ')
    r_s1.bold = True
    r_s1.font.name = 'Times New Roman'
    r_s1.font.size = Pt(12)
    r_s2 = p_sec.add_run('Thí sinh trả lời từ câu 1 đến câu 200. Mỗi câu hỏi thí sinh chỉ chọn một phương án.')
    r_s2.font.name = 'Times New Roman'
    r_s2.font.size = Pt(12)

    for idx, q in enumerate(selected, 1):
        stem_lines = q['stem'].split('\n')
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(6)
        p_q.paragraph_format.space_after = Pt(3)
        r_num = p_q.add_run(f"Câu {idx}. ")
        r_num.bold = True
        r_num.font.name = 'Times New Roman'
        r_num.font.size = Pt(12)
        r_num.font.color.rgb = COLOR_AZOTA_BLUE

        add_marked_runs(p_q, stem_lines[0], size=12)
        for extra in stem_lines[1:]:
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(2)
            p_ex.paragraph_format.left_indent = Cm(0.4)
            add_marked_runs(p_ex, extra, size=12)

        add_azota_options(doc, q['opts'], q['answer'])

    os.makedirs(os.path.dirname(OUT_DOCX), exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"\nSaved Azota DOCX: {OUT_DOCX}")


if __name__ == '__main__':
    main()
