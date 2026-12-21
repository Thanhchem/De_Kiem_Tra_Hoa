# -*- coding: utf-8 -*-
"""
Curate 200 verified, deduplicated, clean 4-choice MCQs from folder
'06. Hóa 11 Cuối Kì 1 Năm 2025-2026 (Thầy Dũng)' and generate
Azota-ready Word document (.docx), interleaved evenly across HK1 chapters (Ch1, Ch2, Ch3).
"""
import os, re, sys, json, random, unicodedata
from collections import Counter
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

SCRATCH = r'C:\Users\Admin\.gemini\antigravity\brain\b33e0910-5c35-409e-be93-500ba2ebd21b\scratch'
POOL = os.path.join(SCRATCH, 'extracted_hoa11_pool.json')
OUT_JSON = os.path.join(SCRATCH, 'selected_200_hoa11.json')
OUT_AUDIT = os.path.join(SCRATCH, 'selected_200_hoa11_audit.txt')

OUT_DOCX = r'c:\Antigravity_Thanh\San_Pham\200_Cau_Trac_Nghiem_CK1_Hoa_11_Azota_XaoDeuChuong.docx'
COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)

# Sources excluded due to mismatched answer tables discovered during audit
BAD_SOURCES = (
    '23.Hóa 11 -  CK1 - THPT Nghi Lộc 2',
    'HOA11-CK1- THPT Y Đôn',
    'Hoá 11 - CKI-THPT Nguyễn Hồng Đạo',
    '63.HÓA 11_CKI_NGUYEN LAN',
)

# Specific defective items or redundant near-duplicates identified during manual 200-question audit
EXCLUDE_ITEMS = [
    # Defective symbols / missing arrows
    ('54.HÓA 11-CK1-THPTVINHBINH', 8),            # D: 'CHCH' missing triple bond
    ('47.HOA 11- CUOI HKI - THPT LE HONG', 12),   # missing reaction arrow
    ('77.Hoa 11- CK1-Phan thi Cat', 1),           # B: 'vt = vn 0' missing ≠
    ('14.Hóa 11_HKI_THPT Chuyên Thái Nguyên', 5), # missing arrows in 4 equations
    # Manual near-duplicates (keep the richer/cleaner version of each concept)
    ('60.HÓA 11-CK1-THPT HẬU LỘC 3', 10),         # dup pha loãng H2SO4 đặc
    ('Hóa 11 - CKI - THPT Vĩnh Bảo', 10),         # dup pha loãng H2SO4 đặc
    ('70.HOA 11 CUOI KI 1 TRI THPT LE LOI', 3),   # dup kết tinh theo độ tan
    ('70.HOA 11 CUOI KI 1 TRI THPT LE LOI', 4),   # dup chưng cất theo nhiệt độ sôi
    ('60.HÓA 11-CK1-THPT HẬU LỘC 3', 2),          # dup phú dưỡng N, P
    ('07.HÓA 11- Cuối HK1- Đào Thị Hạnh', 2),     # dup BaSO4 cản quang
    ('56.HOÁ 11 - CK1 - THPT QUẢNG NAM', 8),      # dup hợp chất hữu cơ luôn có C
    ('12.HÓA 11-CK1-THPT TAM DƯƠNG', 12),         # dup hợp chất hữu cơ nhất thiết có C
    ('03.HOÁ 11- CK I- THPT SẦM SƠN', 7),         # dup CTPT cho biết
    ('51.HOA 11- HOC KI I - TRUONG THPT SAO NAM', 2), # dup CTPT cho biết
    ('65.Hoá 11-CK1-THPT Lương Thế Vinh', 3),     # dup định nghĩa hợp chất hữu cơ
    ('41.Hóa 11- Cuối kì 1 Năm 2025', 8),         # dup nhiệt kế thủy ngân vỡ
    ('65.Hoá 11-CK1-THPT Lương Thế Vinh', 5),     # dup định nghĩa nhóm chức
    ('07.HÓA 11- Cuối HK1- Đào Thị Hạnh', 11),    # dup đặc điểm phản ứng hữu cơ
    ('52.HOA 11 -CKI - TCV- TT QUYEN', 6),        # dup sấm sét tạo NO
    ('14.Hóa 11_HKI_THPT Chuyên Thái Nguyên', 11),# dup Bronsted-Lowry acid
    ('Hoa 11- CHKI - THPT Phan Boi Chau', 8),     # dup phát biểu sai về cân bằng
    ('57.Hóa 11 - CK1 - Trường THPT Gia Lộc II', 1), # dup trạng thái cân bằng vt=vn
    ('Hóa 11 - CKI - THPT Vĩnh Bảo', 4),          # dup nấu rượu gạo là chưng cất
    ('54.HÓA 11-CK1-THPTVINHBINH', 7),            # dup chưng cất nhiệt độ sôi
    ('75.Hóa 11 - CK1 - THPT Nguyễn Văn Côn', 11),# dup chưng cất
    ('75.Hóa 11 - CK1 - THPT Nguyễn Văn Côn', 12),# dup đồng đẳng
    ('65.Hoá 11-CK1-THPT Lương Thế Vinh', 10),    # dup đồng đẳng
    ('51.HOA 11- HOC KI I - TRUONG THPT SAO NAM', 9), # dup sulfur tồn tại đơn chất & hợp chất
    ('27.Hóa 11-CK1-THPT Chuyên NĐC', 9),         # dup mưa acid SO2, NO2
    ('Hóa 11- không chuyên - HKI- THPT Chuyên Hùng', 8), # dup H2SO4 loãng không tác dụng Cu
    ('Hóa 11 - CKI - THPT Nguyễn Hùng Sơn', 3),   # dup sơ cứu bỏng H2SO4 đặc
]

BAD_REF_PAT = re.compile(
    r'(hình\s*(vẽ|bên|sau|dưới|trên|\d)|sơ\s*đồ\s*(bên|sau|dưới|trên|thí\s*nghiệm)|'
    r'bảng\s*(sau|dưới|trên|số\s*liệu|giá\s*trị)|đồ\s*thị|phổ\s*(IR|MS|hồng\s*ngoại|khối\s*lượng).*(sau|dưới|bên|trên|hình)|'
    r'mô\s*hình\s*(bên|sau|dưới)|minh\s*họa\s*(như\s*)?(hình|sau|dưới)|quan\s*sát\s*hình|'
    r'kết\s*quả\s*(thu\s*được\s*)?như\s*sau|tương\s*ứng\s*:|cho\s*biết\s*:\s*$|'
    r'ghép\s*mỗi|ở\s*cột\s*A|trong\s*dãy\s*trên|ba\s*chất\s*trên|'
    r'cho\s*các\s*công\s*thức\s*cấu\s*tạo\s*sau\s*:?\s*$|công\s*thức\s*cấu\s*tạo\s*dưới\s*đây|'
    r'như\s*hình|dưới\s*đây\s*:\s*$|bộ\s*dụng\s*cụ\s*(bên|sau|dưới|trên)|ống\s*nghiệm\s*(1|2)\s*như\s*hình)',
    re.I
)

UNI_SUB = str.maketrans('₀₁₂₃₄₅₆₇₈₉', '0123456789')
UNI_SUP = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+-')


def clean_marked_text(s):
    if not s:
        return ''
    s = unicodedata.normalize('NFC', s)
    s = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', s)
    s = s.replace('\xa0', ' ')
    s = s.replace('\uf0ba', '≡')
    s = s.replace('\uf0ae', '→')

    # Join accidental mid-sentence linebreaks like 'hoá\nhọc'
    s = s.replace('hoá \nhọc', 'hoá học').replace('hoá\nhọc', 'hoá học')

    # Convert unicode sub/sup runs to ~...~ / ^...^
    s = re.sub(r'[₀₁₂₃₄₅₆₇₈₉]+', lambda m: '~' + m.group(0).translate(UNI_SUB) + '~', s)
    s = re.sub(r'[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+', lambda m: '^' + m.group(0).translate(UNI_SUP) + '^', s)

    s = re.sub(r'~\s+~', ' ', s)
    s = re.sub(r'\^\s+\^', ' ', s)

    s = re.sub(r'~(\s+)([^~]+?)~', r'\1~\2~', s)
    s = re.sub(r'~([^~]+?)(\s+)~', r'~\1~\2', s)
    s = re.sub(r'\^(\s+)([^\^]+?)\^', r'\1^\2^', s)
    s = re.sub(r'\^([^\^]+?)(\s+)\^', r'^\1^\2', s)
    s = re.sub(r'~~|\^\^', '', s)

    # Pull punctuation trapped inside ~...~ or ^...^ out (e.g. H~2~SO~4.~ -> H~2~SO~4~.)
    s = re.sub(r'~([^~]+?)([\.,;:])~', r'~\1~\2', s)
    s = re.sub(r'\^([^\^]+?)([\.,;:])\^', r'^\1^\2', s)

    # Fix split formula spaces caused by Word runs
    s = re.sub(r'([A-Za-z\)\]])(\s+)~(\d+)~', r'\1~\3~', s)
    s = re.sub(r'([A-Za-z\)\]])(\s+)\^(\d*[\+\-–])\^', r'\1^\3^', s)
    s = re.sub(r'~(\d+)~\s+\^([^\^]+?)\^', r'~\1~^\2^', s)
    s = re.sub(r'(\b10)\s+\^([\-–+]?\d+)\^', r'\1^\2^', s)
    s = re.sub(r'~(\d+)~\s+([\(\)\[\]])', r'~\1~\2', s)
    s = re.sub(r'\s+\^o\^\s*C', '^o^C', s)

    # Strip stray trailing exam headers accidentally captured in Option D
    s = re.sub(r'\s*PHẦN\s+(TỰ\s*LUẬN|II|III|IV).*$', '', s, flags=re.I)
    s = re.sub(r'\s*(HIỂU|NHẬN BIẾT|THÔNG HIỂU|VẬN DỤNG)\s*:?\s*$', '', s)
    s = re.sub(r'\s*<g\d+>\s*$', '', s, flags=re.I)

    TYPOS = [
        ('đung dịch', 'dung dịch'),
        ('Các chất trong dây', 'Các chất trong dãy'),
        ('hiện tương gì', 'hiện tượng gì'),
        ('Gía trị pH', 'Giá trị pH'),
        ('mẫu giấy quỳ tím', 'mẩu giấy quỳ tím'),
        ('giấu quỳ tím', 'giấy quỳ tím'),
        ('cách thứ liên kết', 'cách thức liên kết'),
        ('chỉ tồn tạo ở dạng', 'chỉ tồn tại ở dạng'),
        ('thành phần phần chính', 'thành phần chính'),
        ('trong phần tử NH~3~', 'trong phân tử NH~3~'),
        ('Thường xuyên rữa chuồng trại', 'Thường xuyên rửa chuồng trại'),
        ('phù hợp điều vào', 'phù hợp điền vào'),
        ('nghành công nghiệp', 'ngành công nghiệp'),
        ('cacrbon', 'carbon'),
        ('Có bao nhiêu phát biểu nào sau đây là đúng?', 'Có bao nhiêu phát biểu sau đây là đúng?'),
        ('dư thừa các chất dinh dưỡng, Sự dư thừa', 'dư thừa các chất dinh dưỡng. Sự dư thừa'),
        ('động vật thuỷ sinh khác,…Công thức', 'động vật thuỷ sinh khác,… Công thức'),
        ('một người sulfuric acid đậm đặc đổ vào tay', 'một người bị sulfuric acid đậm đặc đổ vào tay'),
        ('h~2~so~4~.4so~3~', 'H~2~SO~4~.4SO~3~'),
        ('h~2~so~4~.2so~3~', 'H~2~SO~4~.2SO~3~'),
        ('h~2~so~4~.so~3~', 'H~2~SO~4~.SO~3~'),
        ('h~2~so~4~.3so~3~', 'H~2~SO~4~.3SO~3~'),
        ('Công thức của (x) là', 'Công thức của (X) là'),
        ('NH4 NO3', 'NH~4~NO~3~'),
        ('Na2 CO3', 'Na~2~CO~3~'),
        ('K3 PO4', 'K~3~PO~4~'),
        ('BaCl2 .', 'BaCl~2~.'),
        ('K~3~PO~4~ .', 'K~3~PO~4~.'),
        ('bó bột .', 'bó bột.'),
        ('0,1 M .', '0,1 M.'),
        ('0,001M', '0,001 M'),
        ('0,1M', '0,1 M'),
        ('của NH~ 3~', 'của NH~3~'),
        ('khí SO~ 2~', 'khí SO~2~'),
        ('SO~ 2~', 'SO~2~'),
        ('NO~ x~', 'NO~x~'),
        ('H~ 2~', 'H~2~'),
        ('O~ 2~', 'O~2~'),
        ('CO~ 2~', 'CO~2~'),
        ('Cl~ 2~', 'Cl~2~'),
        ('NH~ 3~', 'NH~3~'),
        ('NH~ 4~', 'NH~4~'),
        ('CH~ 3~', 'CH~3~'),
        ('CH~ 2~', 'CH~2~'),
        ('C~ 6~', 'C~6~'),
        ('C~ 2~', 'C~2~'),
        ('C~ 12~', 'C~12~'),
        ('KMnO~ 4~', 'KMnO~4~'),
        ('MnSO~ 4~', 'MnSO~4~'),
        ('NaHCO~ 3~', 'NaHCO~3~'),
        ('10^ -9^', '10^-9^'),
        ('10^ -3^', '10^-3^'),
        ('NH~4~^ +^', 'NH~4~^+^'),
        ('HCO~3~^ –^', 'HCO~3~^–^'),
        ('HCO~3~^ -^', 'HCO~3~^-^'),
        ('OH^ –^', 'OH^–^'),
        ('CO~3~^2– ^', 'CO~3~^2–^ '),
        ('NO~3~^- ^', 'NO~3~^-^ '),
        ('98^ o ^C', '98^o^C'),
        ('126^ o^ C', '126^o^C'),
        ('125mL', '125 mL'),
        ('5m^3^', '5 m^3^'),
        ('( NH~4~HCO~3~)', '(NH~4~HCO~3~)'),
        ('làm xanh quỳ tím ẩm', 'làm xanh giấy quỳ tím ẩm'),
        ('sản suất', 'sản xuất'),
        (' , ', ', '),
        (' ?', '?'),
        ('pH<5,6', 'pH < 5,6'),
    ]
    for old, new in TYPOS:
        s = s.replace(old, new)

    s = re.sub(r'CH~2~\s*=\s*CH~2~', 'CH~2~=CH~2~', s)
    s = re.sub(r'CH~3~\s*-\s*CH~3~', 'CH~3~–CH~3~', s)
    s = re.sub(r'\s+\.', '.', s)
    s = re.sub(r'([A-Za-z0-9~])\(([A-F])\)', r'\1 (\2)', s)

    lines = []
    for ln in s.split('\n'):
        ln = re.sub(r'[ \t]+', ' ', ln).strip()
        if ln:
            lines.append(ln)
    return '\n'.join(lines)


def auto_chem_markup(text):
    parts = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    out = []
    for tok in parts:
        if not tok:
            continue
        if (tok.startswith('~') and tok.endswith('~')) or (tok.startswith('^') and tok.endswith('^')):
            out.append(tok)
            continue
        s = tok
        s = re.sub(r'\b(Ca|Mg|Cu|Fe|Zn|Ba|Pb|Ni|Sn|Cr)\s*2\+', r'\1^2+^', s)
        s = re.sub(r'\b(Fe|Al|Cr|Au)\s*3\+', r'\1^3+^', s)
        s = re.sub(r'\b(Na|K|Ag|Li|H)\+', r'\1^+^', s)
        s = re.sub(r'\b(OH|Cl|Br|NO3|HCO3)([\-–])(?=\s|$|[\.,;\)])', r'\1^\2^', s)
        s = re.sub(r'\b(SO4|CO3)2([\-–])', r'\1^2\2^', s)
        s = re.sub(r'\bNOx\b', 'NO~x~', s)

        def sub_formula(m):
            word = m.group(0)
            if re.match(r'^(pH|E0|pI|pK|C\d+|H\d+|Q\d+|I\d+|K\d+)$', word):
                if word in ('H2', 'I2', 'O2', 'N2', 'Cl2', 'Br2', 'F2', 'S8'):
                    return f"{word[0]}~{word[1:]}~"
                return word
            if re.search(r'(nylon|omega|buta|pent|hex|prop|eth|meth|amino|alpha|beta|buna|câu|bước|phần)', word, re.I):
                return word
            if not re.search(r'[A-Z]', word):
                return word
            return re.sub(r'([A-Za-z\)\]])(\d+)', r'\1~\2~', word)

        s = re.sub(r'(?<![A-Za-z0-9\-])(?:\[?[A-Z][A-Za-z0-9\(\)\[\]]*\d+[A-Za-z0-9\(\)\[\]]*)', sub_formula, s)
        out.append(s)
    res = ''.join(out)
    res = re.sub(r'~~|\^\^', '', res)
    return res


def norm_key(s):
    s = unicodedata.normalize('NFC', s)
    s = re.sub(r'[~^]', '', s).lower()
    for old, new in [('hoá', 'hóa'), ('thuỷ', 'thủy'), ('hoà', 'hòa'), ('toả', 'tỏa'),
                     ('axit', 'acid'), ('bazơ', 'base'), ('bazo', 'base'), ('nitơ', 'nitrogen'),
                     ('amoniac', 'ammonia'), ('amoni', 'ammonium'), ('lưu huỳnh', 'sulfur'),
                     ('sunfuric', 'sulfuric'), ('sunfat', 'sulfate')]:
        s = s.replace(old, new)
    s = re.sub(r'\s+', ' ', s).strip()
    s = re.sub(r'[^\w\s]', '', s)
    return s


def is_near_duplicate(q_new, existing_list):
    ns_new = norm_key(q_new['stem'])
    ans_new = norm_key(q_new['opts'][q_new['answer']])
    toks_new = set(ns_new.split())
    for ex in existing_list:
        ans_ex = norm_key(ex['opts'][ex['answer']])
        ns_ex = norm_key(ex['stem'])
        toks_ex = set(ns_ex.split())
        if not toks_new or not toks_ex:
            continue
        inter = len(toks_new & toks_ex)
        union = len(toks_new | toks_ex)
        jacc = inter / union
        min_len = min(len(toks_new), len(toks_ex))
        overlap = inter / min_len if min_len else 0
        if ans_new == ans_ex and (jacc >= 0.55 or overlap >= 0.75):
            return True
        if jacc >= 0.72:
            return True
    return False


def classify_chapter(q):
    """
    Accurate classification into Hóa 11 HK1 chapters:
      1: Chương 1 - Cân bằng hóa học
      2: Chương 2 - Nitrogen – Sulfur
      3: Chương 3 - Đại cương về hóa học hữu cơ
      4: Chương 4 - Hydrocarbon (excluded for HK1 scope)
    """
    stem_plain = re.sub(r'[~^]', '', q['stem']).lower()
    ans_plain = re.sub(r'[~^]', '', q['opts'][q['answer']]).lower()
    txt = stem_plain + ' ' + ans_plain

    # Explicit overrides for cross-topic wording
    if re.search(r'(phổ khối lượng|peak \[m\+\]|tổng số nguyên tử trong phân tử phenolphtalein)', stem_plain):
        return (3, 'Đại cương về hóa học hữu cơ')
    if re.search(r'(phân bón.*nitrogen|nguyên tố nitrogen tồn tại trong hợp chất hữu cơ|hno3.*đóng vai trò acid theo thuyết)', stem_plain):
        return (2, 'Nitrogen – Sulfur')

    # Chương 4: Alkane / Hydrocarbon specific reactions (outside standard HK1 Ch1-Ch3)
    if re.search(r'(alkane|cracking|reforming|monochloro hóa|phản ứng thế halogen|ethane không đúng|alkene|alkyne|quy tắc markovnikov)', stem_plain):
        return (4, 'Hydrocarbon')

    # Chương 1: Cân bằng hóa học, điện li, pH, Brønsted-Lowry, chuẩn độ
    if re.search(r'(cân bằng hóa học|cân bằng hoá học|trạng thái cân bằng|phản ứng thuận nghịch|hằng số cân bằng|biểu thức hằng số|chuyển dịch cân bằng|dịch chuyển cân bằng|le chatelier|chất điện li|chất không điện li|sự điện li|điện li mạnh|điện li yếu|brønsted|bronsted|bronted|lowry|chuẩn độ|burette|giá trị ph|tính ph|công thức tính ph|có ph\s*[><=]|nâng ph|làm xanh quỳ tím|chất chỉ thị|môi trường acid|môi trường base|bị thuỷ phân|bị thủy phân|đại lượng đặc trưng cho mức độ acid|bỏ qua sự điện li)', txt):
        if re.search(r'(nh3|ammonia|muối ammonium|hno3|mưa acid|so2)', stem_plain) and not re.search(r'(cân bằng|thuận nghịch|ph\s*=|brønsted|bronsted|điện li)', stem_plain):
            pass
        else:
            return (1, 'Cân bằng hóa học')

    # Chương 3: Đại cương về hóa học hữu cơ (check both stem + answer)
    if re.search(r'(hợp chất hữu cơ|hóa học hữu cơ|hoá học hữu cơ|nhóm chức|phổ hồng ngoại|phổ ir|phổ khối lượng|phổ ms|m/z|chưng cất|phương pháp chiết|chiết lỏng|kết tinh|sắc kí|sắc ký|tách biệt và tinh chế|tách và tinh chế|kĩ thuật tinh chế|công thức phân tử|công thức đơn giản|công thức cấu tạo|đồng phân|đồng đẳng|thuyết cấu tạo|hóa trị của carbon|hoá trị của carbon|dẫn xuất.*hydrocarbon|là hydrocarbon|thuộc loại hydrocarbon|hydrocarbon là|rượu thuốc|tinh dầu|đường kính|đường phèn|nấu rượu|củ nghệ|curcumin|safrol|glyoxal|glutamic acid|tỉ lệ \(tối giản\)|thành phần vitamin|chứa 32% c|carbon chiếm 85,7%|tách dầu|tách riêng các chất|muối ăn từ nước biển|dầu ăn ra khỏi|đều là alcohol|đều là carboxylic|methyl formate|acetylene.*benzene|khó bay hơi, bền với nhiệt)', txt):
        return (3, 'Đại cương về hóa học hữu cơ')

    # Chương 2: Nitrogen – Sulfur
    if re.search(r'(nitrogen|nitơ|n2|ammonia|nh3|ammonium|amoni|nh4|nitric|hno3|no2|nox|khí cười|n2o|phú dưỡng|mưa acid|phân đạm|phân bón|sulfur|lưu huỳnh|so2|so3|h2so4|sulfuric|oleum|sulfate|thạch cao|pyrite|bỏng.*acid|pha loãng.*h2so4|pha loãng.*acid|bột gỗ|nhiệt kế thủy ngân|dung nham xanh|quặng pyrite|sấm sét|sấm chớp|không khí chứa nhiều nhất|anion có trong dung dịch k2so4|barium sulfate|calcium sulfate|magnesium sulfate|nhỏ một giọt dung dịch nh3|lọ riêng biệt|khí x không màu|hàm lượng đạm|trứng gà ung|nước mưa|62 mg/l|chất rắn, màu vàng)', txt):
        return (2, 'Nitrogen – Sulfur')

    return (0, 'Chưa rõ')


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


def main():
    with open(POOL, encoding='utf-8') as f:
        raw_pool = json.load(f)

    method_prio = {'underline': 0, 'red': 1, 'inline': 2, 'mcmix_matched': 3, 'table_matched': 4, 'table': 5, 'ans_text': 6}
    raw_pool.sort(key=lambda q: (method_prio.get(q.get('ans_method'), 9), q['source'], q['qnum']))

    candidates = []
    seen_stems = set()
    seen_opt_sigs = set()

    for q in raw_pool:
        src = q['source']
        if any(bs in src for bs in BAD_SOURCES):
            continue
        if any(bs in src and q['qnum'] == qn for bs, qn in EXCLUDE_ITEMS):
            continue
        if not q.get('answer') or q['answer'] not in 'ABCD':
            continue
        if q.get('has_bad'):
            continue

        stem = auto_chem_markup(clean_marked_text(q['stem']))
        opts = {k: auto_chem_markup(clean_marked_text(q['opts'][k])) for k in 'ABCD'}

        if len(stem) < 15:
            continue
        if BAD_REF_PAT.search(re.sub(r'[~^]', '', stem)):
            continue
        if any(len(opts[k]) == 0 or len(opts[k]) > 350 for k in 'ABCD'):
            continue
        if any(re.search(r'(Câu\s+\d+|PHẦN\s+II|ĐÁP\s*ÁN|HƯỚNG\s*DẪN)', opts[k], re.I) for k in 'ABCD'):
            continue
        if re.search(r'(PHẦN\s+II|ĐÁP\s*ÁN|HƯỚNG\s*DẪN)', stem, re.I):
            continue
        if len(set(norm_key(opts[k]) for k in 'ABCD')) < 4:
            continue

        ns = norm_key(stem)
        opt_sig = tuple(sorted(norm_key(opts[k]) for k in 'ABCD'))
        if ns in seen_stems:
            continue
        if (ns[:55], opt_sig) in seen_opt_sigs:
            continue

        q_clean = {
            'source': src,
            'qnum': q['qnum'],
            'ans_method': q['ans_method'],
            'stem': stem,
            'opts': opts,
            'answer': q['answer'],
        }
        if is_near_duplicate(q_clean, candidates):
            continue

        ch_id, ch_name = classify_chapter(q_clean)
        if ch_id == 4:
            continue

        seen_stems.add(ns)
        seen_opt_sigs.add((ns[:55], opt_sig))
        q_clean['ch_id'] = ch_id
        q_clean['ch_name'] = ch_name
        candidates.append(q_clean)

    print(f"Total clean deduplicated HK1 (Ch1-Ch3) candidates: {len(candidates)}")
    ch_counts = Counter((q['ch_id'], q['ch_name']) for q in candidates)
    print("Chapter distribution of full candidate pool:")
    for k, v in sorted(ch_counts.items()):
        print(f"  Ch{k[0]} ({k[1]}): {v}")

    ch0 = [q for q in candidates if q['ch_id'] == 0]
    if ch0:
        print("Unclassified Ch0 items:")
        for q in ch0:
            print("  ", q['source'][:30], q['qnum'], q['stem'][:80])

    if len(candidates) < 200:
        print(f"WARNING: Only {len(candidates)} candidates (< 200)!")
        return

    by_ch = {i: [q for q in candidates if q['ch_id'] == i] for i in (1, 2, 3)}
    for cid in (1, 2, 3):
        by_ch[cid].sort(key=lambda q: (method_prio.get(q['ans_method'], 9), -len(q['stem'])))

    total = sum(len(v) for v in by_ch.values())
    excess = total - 200
    while excess > 0:
        largest_cid = max((1, 2, 3), key=lambda c: len(by_ch[c]))
        by_ch[largest_cid].pop()
        excess -= 1

    rng = random.Random(20261221)
    for cid in (1, 2, 3):
        rng.shuffle(by_ch[cid])

    counts = {cid: len(by_ch[cid]) for cid in (1, 2, 3)}
    queues = {cid: list(by_ch[cid]) for cid in (1, 2, 3)}
    selected = []
    used = {cid: 0 for cid in (1, 2, 3)}
    last_cid = None
    for step in range(1, 201):
        avail = [c for c in (1, 2, 3) if queues[c]]
        non_rep = [c for c in avail if c != last_cid]
        pool_c = non_rep if non_rep else avail
        best_c = min(pool_c, key=lambda c: ((used[c] + 0.5) / counts[c], c))
        selected.append(queues[best_c].pop(0))
        used[best_c] += 1
        last_cid = best_c

    assert len(selected) == 200, f"Expected 200, got {len(selected)}"
    same_adj = sum(1 for i in range(len(selected) - 1) if selected[i]['ch_id'] == selected[i + 1]['ch_id'])
    print(f"\nInterleaved order (first 30): {[q['ch_id'] for q in selected[:30]]}")
    print(f"Interleaved order (last 30) : {[q['ch_id'] for q in selected[-30:]]}")
    print(f"Consecutive same-chapter pairs: {same_adj}")
    print("\nSelected 200 chapter distribution:")
    for cid in (1, 2, 3):
        print(f"  Ch{cid} ({by_ch[cid][0]['ch_name'] if by_ch[cid] else ''}): {len(by_ch[cid])}")

    print("\nAnswer letter distribution:")
    print(" ", dict(Counter(q['answer'] for q in selected)))
    print("Source count:", len(set(q['source'] for q in selected)))

    with open(OUT_JSON, 'w', encoding='utf-8') as f:
        json.dump(selected, f, ensure_ascii=False, indent=2)

    with open(OUT_AUDIT, 'w', encoding='utf-8') as f:
        for i, q in enumerate(selected, 1):
            f.write(f"Q{i:03d} [Ch{q['ch_id']} | {q['source'][:30]} Q{q['qnum']} | {q['ans_method']} | ANS={q['answer']}]\n")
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
