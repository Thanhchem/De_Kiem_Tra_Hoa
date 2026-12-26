# -*- coding: utf-8 -*-
"""
Rút Bộ 2 gồm 200 câu hỏi trắc nghiệm 4 phương án lựa chọn (Phần I) – HK1 Hóa học 12
từ Ngân hàng Hóa 12 (Ngan_Hang_Hoa_12_Tron_Bo_9_Chuong.json):
- Tuyệt đối KHÁC 100% với Bộ 1 (loại trừ cả trùng chính xác và gần trùng với
  200_Cau_Trac_Nghiem_CK1_Hoa_12_Azota.docx,
  200_Cau_Trac_Nghiem_CK1_Hoa_12_Azota_XaoDeuChuong.docx, và selected_200.json).
- Đúng 40 câu / chương × 5 chương (Chương 1 → Chương 5) = 200 câu.
- Xáo đều trọn bộ theo ĐÚNG chu kỳ:
  Chương 1 → Chương 2 → Chương 3 → Chương 4 → Chương 5 lặp lại liên tục 40 vòng
  (Câu 1, 6, 11... là C1; Câu 2, 7, 12... là C2; ...; Câu 5, 10, 15... là C5).
- Xuất file Word chuẩn upload AZOTA (nhãn Câu & A/B/C/D xanh dương in đậm,
  chỉ gạch chân nhãn đáp án đúng, xử lý triệt để chỉ số trên/dưới).
"""

import os
import re
import sys
import json
import random
import unicodedata
from collections import Counter, defaultdict

import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

BANK_JSON = r'c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\Ngan_Hang_Hoa_12_Tron_Bo_9_Chuong.json'
OLD_DOCX_1 = r'c:\Antigravity_Thanh\San_Pham\200_Cau_Trac_Nghiem_CK1_Hoa_12_Azota.docx'
OLD_DOCX_2 = r'c:\Antigravity_Thanh\San_Pham\200_Cau_Trac_Nghiem_CK1_Hoa_12_Azota_XaoDeuChuong.docx'
OLD_SEL_JSON = r'C:\Users\Admin\.gemini\antigravity\brain\269f9588-3ff3-40c2-b82f-63afa6e3a2a6\scratch\selected_200.json'

OUT_DOCX = r'c:\Antigravity_Thanh\San_Pham\200_Cau_Trac_Nghiem_CK1_Hoa_12_Bo2_Azota_XaoDeuChuong.docx'
OUT_META_JSON = r'c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\200_Cau_CK1_Hoa_12_Bo2_Metadata.json'
OUT_AUDIT = r'C:\Users\Admin\.gemini\antigravity\brain\b16def2e-3a2a-4275-87a7-188bf6283278\scratch\bo2_200_audit.txt'

COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)

CHAPTER_KEYS = ['C1', 'C2', 'C3', 'C4', 'C5']
CHAPTER_NAMES = {
    1: 'Ester – Lipid',
    2: 'Carbohydrate',
    3: 'Hợp chất chứa Nitrogen',
    4: 'Polymer',
    5: 'Pin điện và Điện phân',
}

# Các ID loại trừ thủ công sau rà soát (thiếu OMML/hình/bảng/mũi tên hoặc lạc chương)
EXCLUDE_IDS = {
    'C1-P1-NB-477', 'C1-P1-NB-039', 'C1-P1-NB-506', 'C1-P1-NB-582',
    'C1-P1-TH-078', 'C1-P1-TH-092', 'C1-P1-NB-649', 'C1-P1-TH-089',
    'C1-P1-TH-226', 'C1-P1-TH-088', 'C1-P1-NB-458', 'C1-P1-TH-198',
    'C1-P1-NB-638', 'C1-P1-NB-040', 'C1-P1-NB-300',
    'C2-P1-VD-201', 'C2-P1-NB-462', 'C2-P1-NB-384', 'C2-P1-VD-162',
    'C2-P1-NB-414', 'C2-P1-TH-051', 'C2-P1-TH-067', 'C2-P1-VD-240',
    'C2-P1-TH-039', 'C2-P1-NB-238', 'C2-P1-NB-147',
    'C3-P1-TH-547', 'C3-P1-VD-115', 'C3-P1-NB-597', 'C3-P1-NB-029',
    'C3-P1-TH-226', 'C3-P1-NB-014', 'C3-P1-TH-073', 'C3-P1-NB-558',
    'C3-P1-VD-114', 'C3-P1-TH-546', 'C3-P1-TH-074', 'C3-P1-TH-083',
    'C3-P1-TH-092', 'C3-P1-TH-446', 'C3-P1-NB-037', 'C3-P1-TH-077',
    'C3-P1-TH-230',
    'C4-P1-NB-156', 'C4-P1-NB-158', 'C4-P1-TH-044', 'C4-P1-NB-160',
    'C4-P1-VD-072', 'C4-P1-NB-015', 'C4-P1-NB-340', 'C4-P1-VD-070',
    'C4-P1-VD-069', 'C4-P1-VD-325', 'C4-P1-TH-066', 'C4-P1-NB-018', 'C4-P1-NB-161',
    'C5-P1-TH-065', 'C5-P1-NB-226', 'C5-P1-VD-091', 'C5-P1-NB-324',
    'C5-P1-TH-066', 'C5-P1-TH-055', 'C5-P1-VD-098', 'C5-P1-TH-070',
    'C5-P1-NB-451', 'C5-P1-VD-238', 'C5-P1-TH-069', 'C5-P1-TH-061',
    'C5-P1-NB-266', 'C5-P1-NB-174', 'C5-P1-NB-428', 'C5-P1-TH-041',
    'C5-P1-TH-029', 'C5-P1-TH-059', 'C5-P1-NB-419', 'C5-P1-TH-411',
    'C5-P1-NB-194', 'C5-P1-TH-050', 'C5-P1-NB-321',
}

# Mục tiêu mức độ cho mỗi chương (tổng 40 câu / chương)
LEVEL_QUOTAS = {
    1: {'NB': 22, 'TH': 12, 'VD': 6},
    2: {'NB': 22, 'TH': 12, 'VD': 6},
    3: {'NB': 22, 'TH': 12, 'VD': 6},
    4: {'NB': 25, 'TH': 11, 'VD': 4},
    5: {'NB': 24, 'TH': 12, 'VD': 4},
}

BAD_REF_PAT = re.compile(
    r'(hình\s*(vẽ|bên|sau|dưới|trên|\d)|sơ\s*đồ\s*(bên|sau|dưới|trên|pin|thí\s*nghiệm|dưới\s*đây)|'
    r'bảng\s*(sau|dưới|trên|số\s*liệu|thế\s*điện\s*cực|giá\s*trị|trên\s*đây)|đồ\s*thị|'
    r'phổ\s*(IR|MS|hồng\s*ngoại|khối\s*lượng)\s*(bên|dưới|sau|trên)|mô\s*hình\s*(bên|sau|dưới)|'
    r'minh\s*họa\s*(như\s*)?(hình|sau|dưới)|quan\s*sát\s*hình|kết\s*quả\s*(thu\s*được\s*)?như\s*sau|'
    r'cho\s*biết\s*:\s*$|ghép\s*mỗi|ở\s*cột\s*A|trong\s*dãy\s*trên|ba\s*chất\s*trên|kim\s*loại\s*trên|'
    r'cho\s*các\s*công\s*thức\s*cấu\s*tạo\s*sau\s*:?\s*$|công\s*thức\s*cấu\s*tạo\s*dưới\s*đây|'
    r'công\s*thức\s*cấu\s*tạo\s*(bên|sau|như\s*sau)\s*:?|như\s*hình|dưới\s*đây\s*:\s*$|'
    r'câu\s*\d+\s*(và|đến|-)\s*(câu\s*)?\d+|sử\s*dụng\s*thông\s*tin|đoạn\s*thông\s*tin|'
    r'\[HÌNH|\[IMAGE|<img|YCCĐ\s*:|HH\d\.\d|nội\s*dung\s*:|'
    r'trạng\s*thái\s*cân\s*bằng|hằng\s*số\s*cân\s*bằng|K[cCpP]\s*=|'
    r'điện\s*cực\s*sau\s*:\s*$|thế\s*điện\s*cực\s*chuẩn\s*sau\s*:\s*$|'
    r'giá\s*trị\s*thế\s*điện\s*cực\s*chuẩn\s*(trong\s*bảng|ở\s*bảng|như\s*sau\s*$)|'
    r'thí\s*nghiệm\s*(như\s*)?(hình|bên|sau\s*$)|hình\s*ảnh\s*(bên|dưới|sau)|'
    r'cấu\s*hình\s*electron\s*của\s*(ion|nguyên\s*tử))',
    re.I
)

# Dấu hiệu bị mất công thức OMML / bảng / phương trình khi trích xuất từ Word
MISSING_FORMULA_PAT = re.compile(
    r'(:\s*=\s*[+\-−\d]|;\s*;\s*|,\s*,\s*|:\s*;\s*|:\s*và\.|Biết\s+và\s+|hợp\s+chất\s+là\s*$|'
    r'pin\s+điện\s+ho[áa]\s*\.|khí\s+như\s*\.|về\s+dạng\s*\.|\(xúc\s*tác\s*\)|'
    r'theo\s*quy\s*trình\s*trên|pin\s*Galvani\s*trên|sơ\s*đồ\s*\(1\)|hình\s*ảnh\s*trên|'
    r'xà\s*phòng\s*ở\s*trên|#'
    r'|(cấu\s*tạo\s*(của\s*[^:\n]{0,40}\s*)?(như\s*)?sau|phản\s*ứng\s*(đơn\s*giản\s*hóa\s*)?sau|phương\s*trình\s*hóa\s*học\s*sau|'
    r'thế\s*điện\s*cực\s*chuẩn\s*tương\s*ứng|công\s*thức\s*(của\s*)?(muối|peptite|peptide|amino\s*acid)[^:\n]*sau|'
    r'nhiệt\s*độ\s*nóng\s*chảy\s*của\s*các\s*chất[^:\n]*sau|ion\s*lưỡng\s*cực|'
    r'cân\s*bằng\s*khi\s*hòa\s*tan[^:\n]*nước|xảy\s*ra\s*phản\s*ứng|cho\s*các\s*polymer\s*sau|'
    r'cơ\s*chế\s*hoạt\s*động[^:\n]*như\s*sau|chuyển\s*hóa\s*qua\s*lại\s*lẫn\s*nhau|'
    r'các\s*pin\s*điện\s*ho[áa]\s*sau|công\s*thức\s*cấu\s*tạo\s*sau\s*mô\s*tả|'
    r'cặp\s*oxi\s*ho[áa]\s*[–\-−]\s*khử\s*(như\s*)?sau|'
    r'dạng\s*cho\s*dưới\s*đây|chủ\s*yếu\s*\([^)]+\)\s*sau|bốn\s*amino\s*acid\s*sau|'
    r'phản\s*ứng\s*đơn\s*giản\s*hóa|adipic\s*acid\s*như\s*sau)\s*:?\s*(\n|$)|'
    r'công\s*thức\s*cấu\s*tạo\s*là\s*(\n|$)|^Giá\s*trị\s*của\s*[a-zA-Z]\s*bằng)',
    re.I
)

# Dấu hiệu mất mũi tên phản ứng (ví dụ "Cu Cu2+ + 2e", "H2 2H+ + 2e", "+ 2e Cu")
MISSING_ARROW_PAT = re.compile(
    r'(\+\s*\d*e\s+[A-Z][a-z]?\d*|\+\s*\d*e[A-Z][a-z]?|'
    r'\b(Cu|Zn|Fe|Ag|Al|Mg|Na|K|H2|Cl2|O2)\s+(Cu|Zn|Fe|Ag|Al|Mg|Na|K|2H|2Cl|2O|2H2O)[0-9\^\+\-]|'
    r'\b(Cu|Zn|Fe|Ag|Al|Mg|Na)(Cu|Zn|Fe|Ag|Al|Mg|Na)\d*\+|'
    r'\+\s*3Br2\s+\(X\)|\+\s*Cu\(OH\)2\s+\(C12)',
    re.I
)

UNI_SUB = str.maketrans('₀₁₂₃₄₅₆₇₈₉', '0123456789')
UNI_SUP = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻º', '0123456789+-o')


def clean_marked_text(s):
    if not s:
        return ''
    s = unicodedata.normalize('NFC', s)
    s = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', s)
    s = s.replace('\xa0', ' ')

    # Convert unicode sub/sup runs to ~...~ / ^...^
    s = re.sub(r'[₀₁₂₃₄₅₆₇₈₉]+', lambda m: '~' + m.group(0).translate(UNI_SUB) + '~', s)
    s = re.sub(r'[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻º]+', lambda m: '^' + m.group(0).translate(UNI_SUP) + '^', s)

    # Normalize degree symbol on temperature / alcohol degree / standard electrode potential
    s = re.sub(r'\bt\s*°', 't^o^', s)
    s = re.sub(r'\bE\s*°', 'E^o^', s)
    s = re.sub(r'E\^0\^', 'E^o^', s)
    s = re.sub(r'(\d+)\s*\^0\^\s*C', r'\1^o^C', s)
    s = re.sub(r'(\d+)\s*°\s*C', r'\1^o^C', s)
    s = re.sub(r'(\d+)\s+oC\b', r'\1^o^C', s)
    s = re.sub(r'(\d+)oC\b', r'\1^o^C', s)
    s = re.sub(r'cồn\s*(\d+)o\b', r'cồn \1^o^', s, flags=re.I)
    s = re.sub(r'(\d+)\s*°\b', r'\1^o^', s)

    # Fix malformed unclosed ^ like Ni^2+ or Mg^2+
    s = re.sub(r'\^(\d*[\+\-])(?!\^)', r'^\1^', s)

    # Remove empty or whitespace-only ~ ~ or ^ ^
    s = re.sub(r'~\s+~', ' ', s)
    s = re.sub(r'\^\s+\^', ' ', s)
    s = re.sub(r'~(\s+)([^~]+?)~', r'\1~\2~', s)
    s = re.sub(r'~([^~]+?)(\s+)~', r'~\1~\2', s)
    s = re.sub(r'\^(\s+)([^\^]+?)\^', r'\1^\2^', s)
    s = re.sub(r'\^([^\^]+?)(\s+)\^', r'\1^\2', s)
    s = re.sub(r'~~|\^\^', '', s)

    # Remove stray prefixes/tags
    s = re.sub(r'^\s*\[(NB|TH|VD|VDC|Biết|Hiểu|Vận\s*dụng)\]\s*', '', s, flags=re.I)
    s = re.sub(r'\s*(NHẬN BIẾT|THÔNG HIỂU|VẬN DỤNG|HIỂU)\s*:?\s*$', '', s)

    # Fix common source typos
    TYPOS = [
        ('Poly(viny chloride)', 'Poly(vinyl chloride)'),
        ('poli(vinyl chloride)', 'poly(vinyl chloride)'),
        ('glicogen', 'glycogen'),
        ('glicerol', 'glycerol'),
        ('ethylen glicol', 'ethylene glycol'),
        ('ethylene glicol', 'ethylene glycol'),
        ('ethylenglycol', 'ethylene glycol'),
        ('accetic acid', 'acetic acid'),
        ('Nilon-6,6', 'Nylon-6,6'),
        ('Nilon-6', 'Nylon-6'),
        ('tơ nilon-6,6', 'tơ nylon-6,6'),
        ('tơ nilon-7', 'tơ nylon-7'),
        ('tơ nilon-6', 'tơ nylon-6'),
        ('túi lylon', 'túi nylon'),
        ('aminoacid', 'amino acid'),
        ('mono saccharide', 'monosaccharide'),
        ('mắc xích', 'mắt xích'),
        ('đipeptide', 'dipeptide'),
        ('tetrepeptide', 'tetrapeptide'),
        ('trieste ', 'triester '),
        ('Abumin', 'Albumin'),
        ('postassium', 'potassium'),
        ('phenylamonichloride', 'phenylammonium chloride'),
        ('quì tím', 'quỳ tím'),
        ('nước brom.', 'nước bromine.'),
        ('sự đông tự', 'sự đông tụ'),
        ('ống nghiệp', 'ống nghiệm'),
        ('ống nghiêm', 'ống nghiệm'),
        ('bê mặt ông nghiệm', 'bề mặt ống nghiệm'),
        ('bề mặt ông nghiệm', 'bề mặt ống nghiệm'),
        ('màu biure.', 'màu biuret.'),
        ('màu biure ', 'màu biuret '),
        ('phenolphtalein', 'phenolphthalein'),
        ('sunfate', 'sulfate'),
        ('saccarose', 'saccharose'),
        ('thoạt nước', 'thoát nước'),
        ('dung địch', 'dung dịch'),
        ('sử dựng', 'sử dụng'),
        ('ỏ pH', 'ở pH'),
        ('monome ', 'monomer '),
        ('dạng dạng', 'dạng'),
        ('chất chất', 'chất'),
        ('Mùi tanh của cả ', 'Mùi tanh của cá '),
        ('mới đầu bắt đầu', 'mới bắt đầu'),
        ('acide,', 'acid,'),
        ('mạch cacbon', 'mạch carbon'),
        ('ethymethyllamin', 'ethylmethylamine'),
        ('Polystyren ', 'Polystyrene '),
        ('CH3 OH', 'CH3OH'),
        ('α -', 'α-'),
        ('β -', 'β-'),
        ('0,762V', '0,762 V'),
        ('1300kJ', '1300 kJ'),
        ('xanh tím.Số', 'xanh tím. Số'),
        ('tồng hợp', 'tổng hợp'),
        ('túi nylon,.', 'túi nylon,…'),
        (',.', ',…'),
        ('quả.. ', 'quả… '),
        ('đồ chơi..Vậy', 'đồ chơi… Vậy'),
        ('..−CH', '…−CH'),
        ('..(', '…('),
        (')..', ')…'),
        ('.,', '…'),
        ('..', '.'),
        ('. ?', '?'),
        (' ?', '?'),
        (' .', '.'),
        (' ,', ','),
        (' )', ')'),
    ]
    for old, new in TYPOS:
        s = s.replace(old, new)
    if s.strip() == 'Polystyren':
        s = 'Polystyrene.'

    lines = []
    for ln in s.split('\n'):
        ln = re.sub(r'[ \t]+', ' ', ln).strip()
        if ln:
            lines.append(ln)
    return '\n'.join(lines)


def auto_chem_markup(text):
    """Thêm chỉ số dưới ~...~ và chỉ số trên ^...^ cho công thức hóa học dạng text thuần."""
    parts = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    out = []
    for tok in parts:
        if not tok:
            continue
        if (tok.startswith('~') and tok.endswith('~')) or (tok.startswith('^') and tok.endswith('^')):
            out.append(tok)
            continue
        s = tok

        # Standard potential, units, exponents
        s = re.sub(r'\bE0\b', 'E^o^', s)
        s = re.sub(r'\bto\b(?=\s*[,)\.]|\s*$)', 't^o^', s)
        s = re.sub(r'10-(\d+)', r'10^-\1^', s)
        s = re.sub(r'\bcm-1\b', 'cm^-1^', s)
        s = re.sub(r'\b(cm|dm|mm|m)([23])\b', r'\1^\2^', s)

        # Complex ions with brackets like [Zn(OH)4]2−, [Al(OH)4]−
        s = re.sub(r'\[([A-Za-z0-9\(\)]+)\]2[\-–−]', lambda m: '[' + re.sub(r'([A-Za-z\)])(\d+)', r'\1~\2~', m.group(1)) + ']^2-^', s)
        s = re.sub(r'\[([A-Za-z0-9\(\)]+)\][\-–−](?=\s|$|[\.,;\)/])', lambda m: '[' + re.sub(r'([A-Za-z\)])(\d+)', r'\1~\2~', m.group(1)) + ']^-^', s)

        # Polyatomic ions with charge (-, en-dash –, or minus −)
        s = re.sub(r'\bSO42[\-–−]', 'SO~4~^2-^', s)
        s = re.sub(r'\bCO32[\-–−]', 'CO~3~^2-^', s)
        s = re.sub(r'\bCr2O72[\-–−]', 'Cr~2~O~7~^2-^', s)
        s = re.sub(r'\bCrO42[\-–−]', 'CrO~4~^2-^', s)
        s = re.sub(r'\bPO43[\-–−]', 'PO~4~^3-^', s)
        s = re.sub(r'\bNO3[\-–−](?![A-Za-z0-9])', 'NO~3~^-^', s)
        s = re.sub(r'\bHCO3[\-–−](?![A-Za-z0-9])', 'HCO~3~^-^', s)
        s = re.sub(r'\bMnO4[\-–−](?![A-Za-z0-9])', 'MnO~4~^-^', s)
        s = re.sub(r'\bNH4\+', 'NH~4~^+^', s)
        s = re.sub(r'\bH3O\+', 'H~3~O^+^', s)
        s = re.sub(r'\+H3N-', '^+^H~3~N-', s)
        s = re.sub(r'\bH3N\+', 'H~3~N^+^', s)
        s = re.sub(r'NH3\+', 'NH~3~^+^', s)
        s = re.sub(r'COO[\-–−](?![A-Za-z0-9])', 'COO^-^', s)
        s = re.sub(r'SO3[\-–−](?![A-Za-z0-9])', 'SO~3~^-^', s)

        # Monoatomic metal / nonmetal ions (including generic X, Y, Z, M, R)
        s = re.sub(r'\b(Ca|Mg|Cu|Fe|Zn|Ba|Pb|Ni|Sn|Cr|Mn|Hg|Cd|Co|Pt|Be|Sr|X|Y|Z|M|R)2\+', r'\1^2+^', s)
        s = re.sub(r'\b(Fe|Al|Cr|Au|Co|Sc|X|Y|Z|M|R)3\+', r'\1^3+^', s)
        s = re.sub(r'\b(Na|K|Ag|Li|Cu|H|X|Y|Z|M|R)\+', r'\1^+^', s)
        s = re.sub(r'(?<=\d)H\+', 'H^+^', s)
        s = re.sub(r'\b(OH|Cl|Br|I|F|CN)([\-–−])(?=\s|$|[\.,;\)/])', r'\1^-^', s)
        s = re.sub(r'\b(S|O)2([\-–−])(?=\s|$|[\.,;\)/])', r'\1^2-^', s)

        # Polymer brackets with n
        s = re.sub(r'([\]\)])n\b', r'\1~n~', s)

        # Chemical formula subscripts
        def sub_formula(m):
            word = m.group(0)
            if re.match(r'^(pH|pI|pK|Ka|Kb|Kc|Kp|Kw|Q\d+|I\d+|M\d+|B\d+|A\d+|D\d+|K\d+|X\d+|Y\d+|Z\d+|T\d+|E\d+|C\d+)$', word):
                if word in ('H2', 'I2', 'O2', 'N2', 'Cl2', 'Br2', 'F2', 'S2', 'P4', 'O3'):
                    return f"{word[0]}~{word[1:]}~"
                return word
            if re.search(r'(nylon|nilon|omega|buta|pent|hex|prop|eth|meth|amino|alpha|beta|buna|tơ|câu|bước|phần|vitamin|nhóm|chu|kì|lớp)', word, re.I):
                return word
            if not re.search(r'[A-Z]', word):
                return word
            if re.match(r'^[A-Z]\d+$', word) and word not in ('H2', 'I2', 'O2', 'N2', 'F2', 'P4', 'O3', 'S8'):
                return word
            return re.sub(r'([A-Za-z\)\]])(\d+)', r'\1~\2~', word)

        s = re.sub(
            r'(?<![A-Za-z0-9\-])(?:\[?[A-Z][A-Za-z0-9\(\)\[\]]*\d+[A-Za-z0-9\(\)\[\]]*)',
            sub_formula,
            s
        )

        # Bonds like -CH2-, =CH2, -NH2, -C6H5
        def sub_after_bond(m):
            prefix, frag = m.group(1), m.group(2)
            if re.search(r'(nylon|nilon|omega|buta|pent|hex|prop|eth|meth|amino|buna)', frag, re.I):
                return m.group(0)
            if re.match(r'^[A-Z]\d+$', frag) and frag not in ('H2', 'I2', 'O2', 'N2', 'F2', 'O3'):
                return m.group(0)
            return prefix + re.sub(r'([A-Za-z\)\]])(\d+)', r'\1~\2~', frag)

        s = re.sub(r'([-=–])([A-Z][A-Za-z\(\)\[\]]*\d+[A-Za-z0-9\(\)\[\]]*)', sub_after_bond, s)

        # Leading stoichiometric coefficient + formula: 6CO2, 2H2O, 3O2, 2NaOH, 3Br2
        s = re.sub(
            r'(?<![A-Za-z0-9~^])(\d+)([A-Z][A-Za-z\(\)]*\d+[A-Za-z0-9\(\)]*)',
            lambda m: m.group(1) + re.sub(r'([A-Za-z\)])(\d+)', r'\1~\2~', m.group(2)),
            s
        )

        out.append(s)

    res = ''.join(out)
    res = re.sub(r'~~|\^\^', '', res)
    res = re.sub(r'([A-Za-z\)\]])\s+~(\d+)~', r'\1~\2~', res)
    # Fix NO~3~– that might have slipped through
    res = re.sub(r'NO~3~[\-–](?=\s|$|[\.,;\)/])', 'NO~3~^-^', res)
    res = re.sub(r'SO~4~2[\-–](?=\s|$|[\.,;\)/])', 'SO~4~^2-^', res)
    return res


def norm_key(s):
    s = unicodedata.normalize('NFC', s or '')
    s = re.sub(r'[~^]', '', s).lower()
    s = re.sub(r'^câu\s*\d+\s*[\.:\)]\s*', '', s)
    for old, new in [
        ('hoá', 'hóa'), ('thuỷ', 'thủy'), ('hoà', 'hòa'), ('toả', 'tỏa'),
        ('bậc iii', 'bậc 3'), ('bậc ba', 'bậc 3'),
        ('bậc ii', 'bậc 2'), ('bậc hai', 'bậc 2'),
        ('bậc i', 'bậc 1'), ('bậc một', 'bậc 1'),
        ('nilon', 'nylon'), ('axit', 'acid'), ('bazơ', 'base'), ('ancol', 'alcohol'),
    ]:
        s = s.replace(old, new)
    s = re.sub(r'[^\w\s]', '', s)
    return re.sub(r'\s+', ' ', s).strip()


def parse_opts(opt_lines):
    full = '\n'.join(opt_lines or []).strip()
    if not full:
        return {}
    parts = re.split(r'(?:^|[\t\n]|\s{2,})(?=[ABCD]\.)', full)
    opts = {}
    for p in parts:
        p = p.strip()
        m = re.match(r'^([ABCD])\.\s*(.*)$', p, re.S)
        if m:
            opts[m.group(1)] = m.group(2).strip()
    if len(opts) < 4:
        m = re.search(r'A\.\s*(.+?)\s+B\.\s*(.+?)\s+C\.\s*(.+?)\s+D\.\s*(.+)$', full, re.S)
        if m:
            opts = {
                'A': m.group(1).strip(),
                'B': m.group(2).strip(),
                'C': m.group(3).strip(),
                'D': m.group(4).strip(),
            }
    return opts


def load_previous_questions():
    prev_entries = []
    if os.path.exists(OLD_SEL_JSON):
        with open(OLD_SEL_JSON, encoding='utf-8') as f:
            for q in json.load(f):
                ns = norm_key(q.get('stem', ''))
                ans_txt = q.get('opts', {}).get(q.get('answer', ''), '')
                na = norm_key(ans_txt)
                if ns:
                    prev_entries.append((ns, set(ns.split()), na))

    for fn in (OLD_DOCX_1, OLD_DOCX_2):
        if os.path.exists(fn):
            d = docx.Document(fn)
            for p in d.paragraphs:
                t = p.text.strip()
                m = re.match(r'^Câu\s+\d+\.\s*(.+)$', t)
                if m:
                    ns = norm_key(m.group(1))
                    if ns:
                        prev_entries.append((ns, set(ns.split()), ''))

    seen = set()
    uniq = []
    for item in prev_entries:
        k = (item[0], item[2])
        if k not in seen:
            seen.add(k)
            uniq.append(item)
    return uniq


def is_duplicate_against(ns_new, toks_new, ans_new, ref_entries):
    for ns_ex, toks_ex, ans_ex in ref_entries:
        if ns_new == ns_ex:
            return True
        if not toks_new or not toks_ex:
            continue
        inter = len(toks_new & toks_ex)
        union = len(toks_new | toks_ex)
        jacc = inter / union
        min_l = min(len(toks_new), len(toks_ex))
        ov = inter / min_l if min_l else 0
        if jacc >= 0.65:
            return True
        if ans_new and ans_ex and ans_new == ans_ex and (jacc >= 0.50 or ov >= 0.72):
            return True
    return False


def add_marked_runs(p, text, size=12, bold=False, color=None, underline=False):
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run()
        r.font.name = 'Times New Roman'
        r.font.size = Pt(size)
        r.bold = bold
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


def add_azota_options(doc, opts, correct_ans):
    plain_lens = [len(re.sub(r'[~^]', '', opts[k])) for k in 'ABCD']
    max_len = max(plain_lens)

    def render_opt(p, letter, txt, prefix_tab=False):
        if prefix_tab:
            p.add_run('\t')
        is_corr = (letter == correct_ans)
        r_lbl = p.add_run(f"{letter}.")
        r_lbl.bold = True
        r_lbl.underline = is_corr
        r_lbl.font.name = 'Times New Roman'
        r_lbl.font.size = Pt(12)
        r_lbl.font.color.rgb = COLOR_AZOTA_BLUE

        r_sp = p.add_run(' ')
        r_sp.font.name = 'Times New Roman'
        r_sp.font.size = Pt(12)

        add_marked_runs(p, txt, size=12, bold=False, color=None, underline=False)

    if max_len <= 36:
        for pair in [('A', 'B'), ('C', 'D')]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(8.5), WD_TAB_ALIGNMENT.LEFT)
            render_opt(p, pair[0], opts[pair[0]], False)
            render_opt(p, pair[1], opts[pair[1]], True)
    else:
        for letter in 'ABCD':
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            render_opt(p, letter, opts[letter], False)


def select_balanced_40(cands, ch_id, rng):
    quotas = LEVEL_QUOTAS[ch_id]
    by_lvl = defaultdict(list)
    for q in cands:
        lvl = q.get('level', 'NB')
        if lvl not in ('NB', 'TH', 'VD'):
            lvl = 'NB'
        by_lvl[lvl].append(q)

    def pick_from_level(pool, need):
        by_topic = defaultdict(list)
        for q in pool:
            by_topic[q.get('topic', 'Khác')].append(q)
        for t in by_topic:
            rng.shuffle(by_topic[t])
            by_topic[t].sort(key=lambda x: (0 if x.get('source_tag') else 1, rng.random()))
        topics = list(by_topic.keys())
        rng.shuffle(topics)
        picked = []
        while len(picked) < need and any(by_topic.values()):
            for t in topics:
                if len(picked) >= need:
                    break
                if by_topic[t]:
                    picked.append(by_topic[t].pop(0))
        return picked

    picked = []
    picked_ids = set()
    for lvl in ('VD', 'TH', 'NB'):
        got = pick_from_level(by_lvl[lvl], quotas[lvl])
        for q in got:
            picked.append(q)
            picked_ids.add(q['id'])

    if len(picked) < 40:
        rem = [q for q in cands if q['id'] not in picked_ids]
        rng.shuffle(rem)
        for q in rem:
            if len(picked) >= 40:
                break
            picked.append(q)
            picked_ids.add(q['id'])

    assert len(picked) == 40, f"Chương {ch_id} chỉ có {len(picked)} câu (< 40)!"
    rng.shuffle(picked)
    return picked


def main():
    prev_entries = load_previous_questions()
    print(f"Loaded {len(prev_entries)} reference entries from Bộ 1 for exclusion.")

    with open(BANK_JSON, encoding='utf-8') as f:
        bank = json.load(f)

    accepted_refs = list(prev_entries)
    per_ch_clean = {i: [] for i in range(1, 6)}

    for ch_idx, ck in enumerate(CHAPTER_KEYS, 1):
        p1_qs = [q for q in bank[ck]['questions'] if q.get('part') == 'P1']
        skipped = Counter()
        for q in p1_qs:
            qid = q.get('id', f'{ck}-Q{q.get("q_num")}')
            if qid in EXCLUDE_IDS:
                skipped['manual_exclude'] += 1
                continue
            if q.get('images'):
                skipped['has_image'] += 1
                continue

            raw_stem = '\n'.join(q.get('stem_lines') or []).strip()
            if not raw_stem or len(raw_stem) < 18:
                skipped['short'] += 1
                continue
            if BAD_REF_PAT.search(raw_stem) or MISSING_FORMULA_PAT.search(raw_stem):
                skipped['bad_ref_or_missing'] += 1
                continue
            if re.search(r'\s{4,}', raw_stem):
                skipped['blank_gap'] += 1
                continue

            raw_opts = parse_opts(q.get('opt_lines'))
            if len(raw_opts) != 4 or any(not raw_opts[k] for k in 'ABCD'):
                skipped['bad_opts'] += 1
                continue

            # Kiểm tra mất mũi tên phản ứng hoặc mất công thức trong các phương án
            combined_raw = raw_stem + '\n' + '\n'.join(raw_opts.values())
            if MISSING_ARROW_PAT.search(combined_raw):
                skipped['missing_arrow'] += 1
                continue
            if any(MISSING_FORMULA_PAT.search(raw_opts[k]) for k in 'ABCD'):
                skipped['opt_missing_formula'] += 1
                continue
            # Kiểm tra câu hỏi tham chiếu (I)/(II) trong phương án mà thân không có (I)
            if any(re.match(r'^\([IV]+\)\.?$', raw_opts[k].strip()) for k in 'ABCD') and '(I)' not in raw_stem:
                skipped['missing_roman_items'] += 1
                continue

            ans = (q.get('answer') or q.get('underlined_ans') or '').strip().upper()
            if ans not in ('A', 'B', 'C', 'D'):
                skipped['no_ans'] += 1
                continue

            stem = auto_chem_markup(clean_marked_text(raw_stem))
            opts = {k: auto_chem_markup(clean_marked_text(raw_opts[k])) for k in 'ABCD'}

            if any(len(opts[k]) == 0 or len(opts[k]) > 350 for k in 'ABCD'):
                skipped['opt_len'] += 1
                continue
            if any(re.search(r'(Câu\s+\d+|PHẦN\s+II|ĐÁP\s*ÁN|HƯỚNG\s*DẪN|YCCĐ)', opts[k], re.I) for k in 'ABCD'):
                skipped['opt_junk'] += 1
                continue
            if len(set(norm_key(opts[k]) for k in 'ABCD')) < 4:
                skipped['dup_opts'] += 1
                continue
            # Kiểm tra markup ~ / ^ cân bằng
            if any(t.count('~') % 2 != 0 or t.count('^') % 2 != 0 for t in [stem] + list(opts.values())):
                skipped['unbalanced_markup'] += 1
                continue

            ns = norm_key(stem)
            toks = set(ns.split())
            ans_norm = norm_key(opts[ans])
            if is_duplicate_against(ns, toks, ans_norm, accepted_refs):
                skipped['dup_prev_or_internal'] += 1
                continue

            accepted_refs.append((ns, toks, ans_norm))
            per_ch_clean[ch_idx].append({
                'id': qid,
                'ch_id': ch_idx,
                'ch_name': CHAPTER_NAMES[ch_idx],
                'level': q.get('level', 'NB'),
                'topic': q.get('topic', ''),
                'source_tag': q.get('source_tag', ''),
                'stem': stem,
                'opts': opts,
                'answer': ans,
            })

        print(f"Ch{ch_idx} ({CHAPTER_NAMES[ch_idx]}): clean_unique={len(per_ch_clean[ch_idx])} | skipped={dict(skipped)}")

    rng = random.Random(20261226)
    selected_by_ch = {}
    for ch_id in range(1, 6):
        selected_by_ch[ch_id] = select_balanced_40(per_ch_clean[ch_id], ch_id, rng)

    # Xáo đều trọn bộ theo ĐÚNG chu kỳ: C1 -> C2 -> C3 -> C4 -> C5 lặp lại liên tục 40 vòng
    selected = []
    for cycle in range(40):
        for ch_id in range(1, 6):
            selected.append(selected_by_ch[ch_id][cycle])

    assert len(selected) == 200
    for idx, q in enumerate(selected, 1):
        expected_ch = ((idx - 1) % 5) + 1
        assert q['ch_id'] == expected_ch, f"Sai chu kỳ tại Câu {idx}: got C{q['ch_id']}, expected C{expected_ch}"

    same_adj = sum(1 for i in range(len(selected) - 1) if selected[i]['ch_id'] == selected[i + 1]['ch_id'])
    print(f"\nVerified 200 questions! Consecutive same-chapter pairs: {same_adj}")
    print("First 25 chapter sequence:", [q['ch_id'] for q in selected[:25]])
    print("Last  25 chapter sequence:", [q['ch_id'] for q in selected[-25:]])
    print("Level distribution per chapter:")
    for ch_id in range(1, 6):
        lv = Counter(q['level'] for q in selected if q['ch_id'] == ch_id)
        print(f"  Ch{ch_id} ({CHAPTER_NAMES[ch_id]}): {dict(lv)}")
    print("Answer letter distribution:", dict(sorted(Counter(q['answer'] for q in selected).items())))

    os.makedirs(os.path.dirname(OUT_META_JSON), exist_ok=True)
    with open(OUT_META_JSON, 'w', encoding='utf-8') as f:
        json.dump(selected, f, ensure_ascii=False, indent=2)

    os.makedirs(os.path.dirname(OUT_AUDIT), exist_ok=True)
    with open(OUT_AUDIT, 'w', encoding='utf-8') as f:
        for i, q in enumerate(selected, 1):
            f.write(f"Q{i:03d} [Ch{q['ch_id']} | {q['level']} | {q['id']} | {q['source_tag']} | ANS={q['answer']}]\n")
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
    print(f"Saved Metadata  : {OUT_META_JSON}")
    print(f"Saved Audit TXT : {OUT_AUDIT}")


if __name__ == '__main__':
    main()
