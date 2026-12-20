# -*- coding: utf-8 -*-
"""
Curate 200 verified, deduplicated, clean 4-choice MCQs from folder
'10. Hóa 12 Cuối Kì 1 Năm 2025-2026 (Thầy Dũng)' and generate
Azota-ready Word document (.docx).
"""
import os, re, sys, json, random, unicodedata
from collections import Counter
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

POOL1 = r'C:\Users\Admin\.gemini\antigravity\brain\269f9588-3ff3-40c2-b82f-63afa6e3a2a6\scratch\extracted_pool.json'
POOL2 = r'C:\Users\Admin\.gemini\antigravity\brain\269f9588-3ff3-40c2-b82f-63afa6e3a2a6\scratch\extracted_rar_pool.json'
OUT_JSON = r'C:\Users\Admin\.gemini\antigravity\brain\269f9588-3ff3-40c2-b82f-63afa6e3a2a6\scratch\selected_200.json'
OUT_AUDIT = r'C:\Users\Admin\.gemini\antigravity\brain\269f9588-3ff3-40c2-b82f-63afa6e3a2a6\scratch\selected_200_audit.txt'

OUT_DOCX = r'c:\Antigravity_Thanh\San_Pham\200_Cau_Trac_Nghiem_CK1_Hoa_12_Azota_XaoDeuChuong.docx'
COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)

# Sources excluded due to mismatched answer tables or duplicate exam
BAD_SOURCES = (
    '55.HOA 12_CKI_NGUYEN LAN',
    '51.HÓA 12 CKI THPT NGUYỄN QUÁN NHO',
    'PHAN THỤC',
    '39.Hóa 12 - CK1 - THPT Nguyễn Đăng Đạo',
    '10.HOÁ 12 - CKI - THPT SẦM SƠN',
)

# Specific ambiguous or defective (source_substr, qnum) pairs found during manual audit
EXCLUDE_ITEMS = [
    ('37.Hóa 12- CK1- CĐ Đà Lạt', 3),       # ambiguous protein acid/base đun nóng
    ('50.HOÁ 12 - CK1 - THPT QUẢNG NAM', 11), # arguable Galvani component
    ('76.HÓA 12. CK1. Trường THPT số 2 Lê Lợi', 16), # both C and D technically defensible
    ('38.HOA 12- CUOI KI I- THPT LE HONG', 15), # missing table after 'Cho biết:'
]

BAD_REF_PAT = re.compile(
    r'(hình\s*(vẽ|bên|sau|dưới|trên|\d)|sơ\s*đồ\s*(bên|sau|dưới|trên|pin|thí\s*nghiệm)|'
    r'bảng\s*(sau|dưới|trên|số\s*liệu|thế\s*điện\s*cực|giá\s*trị)|đồ\s*thị|phổ\s*(IR|MS|hồng\s*ngoại|khối\s*lượng)|'
    r'mô\s*hình\s*(bên|sau|dưới)|minh\s*họa\s*(như\s*)?(hình|sau|dưới)|quan\s*sát\s*hình|'
    r'kết\s*quả\s*(thu\s*được\s*)?như\s*sau|tương\s*ứng\s*:|cho\s*biết\s*:\s*$|'
    r'ghép\s*mỗi|ở\s*cột\s*A|trong\s*dãy\s*trên|ba\s*chất\s*trên|kim\s*loại\s*trên|'
    r'số\s*kim\s*loại\s*khử\s*được\s*ion\s*H|'
    r'cho\s*các\s*công\s*thức\s*cấu\s*tạo\s*sau\s*:?\s*$|công\s*thức\s*cấu\s*tạo\s*dưới\s*đây|'
    r'như\s*hình|dưới\s*đây\s*:\s*$)',
    re.I
)

# Unicode subscript/superscript maps
UNI_SUB = str.maketrans('₀₁₂₃₄₅₆₇₈₉', '0123456789')
UNI_SUP = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+-')


def clean_marked_text(s):
    if not s:
        return ''
    s = unicodedata.normalize('NFC', s)
    # Remove zero-width spaces and weird control chars
    s = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', s)
    s = s.replace('\xa0', ' ')

    # Convert unicode sub/sup runs to ~...~ / ^...^
    s = re.sub(r'[₀₁₂₃₄₅₆₇₈₉]+', lambda m: '~' + m.group(0).translate(UNI_SUB) + '~', s)
    s = re.sub(r'[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+', lambda m: '^' + m.group(0).translate(UNI_SUP) + '^', s)

    # Remove empty or whitespace-only ~ ~ or ^ ^
    s = re.sub(r'~\s+~', ' ', s)
    s = re.sub(r'\^\s+\^', ' ', s)

    # Trim spaces immediately inside ~...~ and ^...^ (e.g., CH~2 ~ -> CH~2~ )
    s = re.sub(r'~(\s+)([^~]+?)~', r'\1~\2~', s)
    s = re.sub(r'~([^~]+?)(\s+)~', r'~\1~\2', s)
    s = re.sub(r'\^(\s+)([^\^]+?)\^', r'\1^\2^', s)
    s = re.sub(r'\^([^\^]+?)(\s+)\^', r'^\1^\2', s)

    # Remove leftover empty ~~ or ^^
    s = re.sub(r'~~|\^\^', '', s)

    # Fix split formula spaces caused by Word runs like 'CH~2~ =CH~2~' or 'Cu(OH) ~2~'
    s = re.sub(r'([A-Za-z\)\]])(\s+)~(\d+)~', r'\1~\3~', s)
    s = re.sub(r'([A-Za-z\)\]])(\s+)\^(\d*[\+\-])\^', r'\1^\3^', s)
    s = re.sub(r'~(\d+)~\s+([A-Za-z\(\)\[\]])', lambda m: f'~{m.group(1)}~{m.group(2)}' if m.group(2) in '()[]' else m.group(0), s)
    # Specific common split patterns from Word runs:
    s = re.sub(r'CH~2~\s*=CH\s*~2~', 'CH~2~=CH~2~', s)
    s = re.sub(r'CH~3~\s*–\s*CH~2~\s*–\s*NH~2~', 'CH~3~–CH~2~–NH~2~', s)
    s = re.sub(r'\[C~6~H~(\d+)~O~(\d+)~\(OH\)~3~\s*\]n', r'[C~6~H~\1~O~\2~(OH)~3~]~n~', s)
    s = re.sub(r'\(C~6~H~10~O~5~\)n\b', '(C~6~H~10~O~5~)~n~', s)
    s = re.sub(r'Mg\^2\+\.\^', 'Mg^2+^.', s)
    s = re.sub(r'E\^0\^', 'E^o^', s)

    # Strip stray trailing exam tags / headers accidentally captured in Option D
    s = re.sub(r'\s*(HIỂU|NHẬN BIẾT|THÔNG HIỂU|VẬN DỤNG)\s*:?\s*$', '', s)
    s = re.sub(r'\s*Trắc nghiệm đúng/sai\s*$', '', s, flags=re.I)
    s = re.sub(r'\s*Sử dụng thông tin ở bảng dưới đây.*$', '', s, flags=re.I)
    s = re.sub(r'\s*<g\d+>\s*$', '', s, flags=re.I)

    # Fix obvious source typos
    TYPOS = [
        ('Poly(viny chloride)', 'Poly(vinyl chloride)'),
        ('poli(vinyl chloride)', 'poly(vinyl chloride)'),
        ('diều chế trực tiếp tử', 'điều chế trực tiếp từ'),
        ('người ra dùng', 'người ta dùng'),
        ('cần điển vào', 'cần điền vào'),
        ('cần đỉền vào', 'cần điền vào'),
        ('dung dịch kiểm', 'dung dịch kiềm'),
        ('mắc xích', 'mắt xích'),
        ('glicogen', 'glycogen'),
        ('đipeptide', 'dipeptide'),
        ('Fibrobin', 'Fibroin'),
        ('glicerol', 'glycerol'),
        ('ethylen glicol', 'ethylene glycol'),
        ('ethylenglycol', 'ethylene glycol'),
        ('accetic acid', 'acetic acid'),
        ('N-methymethanamine', 'N-methylmethanamine'),
        ('Nilon-6,6', 'Nylon-6,6'),
        ('axit aminoacetic acid', 'aminoacetic acid'),
        ('axit nitric', 'nitric acid'),
        ('trieste ', 'triester '),
        ('càng mạnhvà', 'càng mạnh và'),
        ('là là một', 'là một'),
        ('với với lượng dư', 'với lượng dư'),
        ('Các phát nhận định đúng là', 'Các nhận định đúng là'),
        ('quà trình nào', 'quá trình nào'),
        ('Vinylchloride', 'Vinyl chloride'),
        ('Ethylen.', 'Ethylene.'),
        ('Acid fomic', 'Formic acid'),
        ('aminoacid', 'amino acid'),
        ('Poly (vinyl', 'Poly(vinyl'),
        ('Poly (methyl', 'Poly(methyl'),
        ('Polybuta-1,3- diene', 'Polybuta-1,3-diene'),
        ('Nylon- 6', 'Nylon-6'),
        ('“ riêu cua”', '“riêu cua”'),
        ('củ cải đường..', 'củ cải đường.'),
        ('trong nước,thế điện cực', 'trong nước, thế điện cực'),
        ('Trong nước,thế điện cực', 'Trong nước, thế điện cực'),
        ('ban đầu.Vật liệu', 'ban đầu. Vật liệu'),
        ('kháng thể,…Protein', 'kháng thể,… Protein'),
        ('SO3–Na^+^', 'SO~3~^–^Na^+^'),
        ('ethylene glycol. acid béo.', 'ethylene glycol, acid béo.'),
        ('( dầu thực vật)', '(dầu thực vật)'),
        ('( mỡ rắn', '(mỡ rắn'),
        ('+4e .', '+ 4e.'),
        ('saccharose .', 'saccharose.'),
        ('ethylene glycol .', 'ethylene glycol.'),
        ('lớp sơn .', 'lớp sơn.'),
        ('dung dịch .', 'dung dịch.'),
        ('? ', '? '),
        (' ?\n', '?\n'),
    ]
    for old, new in TYPOS:
        s = s.replace(old, new)

    # Collapse multiple spaces within each line (preserving newlines)
    lines = []
    for ln in s.split('\n'):
        ln = re.sub(r'[ \t]+', ' ', ln).strip()
        if ln:
            lines.append(ln)
    return '\n'.join(lines)


def auto_chem_markup(text):
    """Add ~sub~ / ^sup^ for plain chemical formulas not already marked."""
    # Split on existing ~...~ and ^...^ so we never double-mark
    parts = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    out = []
    for tok in parts:
        if not tok:
            continue
        if (tok.startswith('~') and tok.endswith('~')) or (tok.startswith('^') and tok.endswith('^')):
            out.append(tok)
            continue
        s = tok
        # Ions
        s = re.sub(r'\b(Ca|Mg|Cu|Fe|Zn|Ba|Pb|Ni|Sn|Cr)\s*2\+', r'\1^2+^', s)
        s = re.sub(r'\b(Fe|Al|Cr|Au)\s*3\+', r'\1^3+^', s)
        s = re.sub(r'\b(Na|K|Ag|Li|H)\+', r'\1^+^', s)
        s = re.sub(r'\b(OH|Cl|Br|NO3|HCO3)([\-–])(?=\s|$|[\.,;\)])', r'\1^\2^', s)
        s = re.sub(r'\b(SO4|CO3)2([\-–])', r'\1^2\2^', s)
        # Chemical subscripts: e.g. CH3COOC2H5, C17H35COONa, Cu(OH)2, AgNO3, Cl2, H2, NH3, [CH2]11
        # Avoid touching things like 'nylon-6,6', 'omega-3', 'buta-1,3-diene', 'pH = 2', 'M1', 'Câu 1', '180'
        def sub_formula(m):
            word = m.group(0)
            # Skip known non-formula patterns
            if re.match(r'^(pH|E0|pI|pK|C\d+|H\d+|Q\d+|I\d+)$', word):
                if word in ('H2', 'I2', 'O2', 'N2', 'Cl2', 'Br2', 'F2'):
                    return f"{word[0]}~{word[1:]}~"
                return word
            if re.search(r'(nylon|omega|buta|pent|hex|prop|eth|meth|amino|alpha|beta|buna|tơ|câu|bước|phần)', word, re.I):
                return word
            # Only apply if word looks like a chemical formula (has uppercase element symbols or brackets)
            if not re.search(r'[A-Z]', word):
                return word
            # Replace Element/Bracket + digits with subscript
            w2 = re.sub(r'([A-Za-z\)\]])(\d+)', r'\1~\2~', word)
            return w2

        # Match candidate chemical tokens containing letters/brackets + digits
        s = re.sub(r'(?<![A-Za-z0-9\-])(?:\[?[A-Z][A-Za-z0-9\(\)\[\]]*\d+[A-Za-z0-9\(\)\[\]]*)', sub_formula, s)
        out.append(s)
    res = ''.join(out)
    res = re.sub(r'~~|\^\^', '', res)
    return res


def norm_key(s):
    s = unicodedata.normalize('NFC', s)
    s = re.sub(r'[~^]', '', s)
    s = s.lower()
    # Normalize Vietnamese tone placement variants (hóa/hoá, thủy/thuỷ, hòa/hoà, loại, bậc 3/bậc III/bậc ba)
    for old, new in [('hoá', 'hóa'), ('thuỷ', 'thủy'), ('hoà', 'hòa'), ('toả', 'tỏa'),
                     ('bậc iii', 'bậc 3'), ('bậc ba', 'bậc 3'),
                     ('bậc ii', 'bậc 2'), ('bậc hai', 'bậc 2'),
                     ('bậc i', 'bậc 1'), ('bậc một', 'bậc 1')]:
        s = s.replace(old, new)
    s = re.sub(r'\s+', ' ', s).strip()
    s = re.sub(r'[^\w\s]', '', s)
    return s


def is_near_duplicate(q_new, existing_list):
    """Detect near-duplicate questions using token Jaccard similarity + same answer."""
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
        # If same answer and stems share >= 58% words (or one stem is subset of another >= 75%)
        min_len = min(len(toks_new), len(toks_ex))
        overlap = inter / min_len if min_len else 0
        if ans_new == ans_ex and (jacc >= 0.55 or overlap >= 0.75):
            return True
        # Even if answers written slightly differently (e.g. 'chất béo glycerol' vs 'glycerol'), high stem similarity
        if jacc >= 0.72:
            return True
    return False


def classify_chapter(q):
    # Classify using stem + correct answer only (not distractors!) for high precision
    txt = (q['stem'] + ' ' + q['opts'][q['answer']]).lower()
    txt_plain = re.sub(r'[~^]', '', txt)
    if re.search(r'(điện cực|pin |galvani|điện phân|cathode|anode|cầu muối|tính khử|tính oxi h|dãy điện h|mạng tinh thể|liên kết kim loại|cặp oxi h|fecl3|đinh sắt)', txt_plain):
        return (5, 'Pin điện và Điện phân')
    if re.search(r'(cắt mạch polymer|tăng mạch polymer|giữ nguyên mạch polymer|polymer thiên nhiên nào|không thuộc loại polymer|polymer|polystyrene|polyethylene|polypropylene|poly\(|tơ |cao su|chất dẻo|keo dán|composite|trùng hợp|trùng ngưng|nylon|visco|nitron|pvc|lưu hóa|lưu hoá|monomer|mắt xích|đàn hồi)', txt_plain):
        # Except protein defined as "hợp chất cao phân tử" or starch iodine question
        if not re.search(r'(chuỗi polypeptide|màu xanh tím)', txt_plain):
            return (4, 'Polymer')
    if re.search(r'(sự điện di|amino acid|aminoacid|aminoacetic|amine|aniline|glycine|alanine|valine|lysine|glutamic|peptide|protein|enzyme|albumin|lòng trắng trứng|biuret|riêu cua|quỳ tím|lưỡng tính|oxytocin|h2n-?ch2-?cooh|nh2-?ch2-?cooh|gly-ala|mùi tanh)', txt_plain):
        return (3, 'Hợp chất chứa Nitrogen')
    if re.search(r'(glucose|fructose|saccharose|maltose|tinh bột|cellulose|carbohydrate|monosaccharide|disaccharide|polysaccharide|amylose|amylopectin|tráng bạc|tráng gương|tollens|iodine|schweizer|mùn cưa|quả nho|mật ong|cây mía|khoai tây|sợi bông)', txt_plain):
        return (2, 'Carbohydrate')
    return (1, 'Ester – Lipid')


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
    with open(POOL1, encoding='utf-8') as f:
        p1 = json.load(f)
    with open(POOL2, encoding='utf-8') as f:
        p2 = json.load(f)
    raw_pool = p1 + p2

    # Sort so underline-verified questions get priority over table-verified questions
    raw_pool.sort(key=lambda q: (0 if q.get('ans_method') == 'underline' else 1, q['source'], q['qnum']))

    candidates = []
    seen_stems = set()
    seen_opt_sigs = set()
    seen_fp = Counter()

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
        if re.search(r'công\s*thức\s{2,}', stem, re.I):
            continue
        # Ensure all 4 options are distinct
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

        seen_stems.add(ns)
        seen_opt_sigs.add((ns[:55], opt_sig))
        ch_id, ch_name = classify_chapter(q_clean)
        q_clean['ch_id'] = ch_id
        q_clean['ch_name'] = ch_name
        candidates.append(q_clean)

    print(f"Total clean deduplicated candidates: {len(candidates)}")
    ch_counts = Counter(q['ch_name'] for q in candidates)
    print("Chapter distribution of full candidate pool:")
    for k, v in sorted(ch_counts.items()):
        print(f"  {k}: {v}")

    if len(candidates) < 200:
        print(f"WARNING: Only {len(candidates)} candidates (< 200)!")
        return

    # Select top 200, balancing chapters nicely (take all Pin điện/Điện phân & Ester-Lipid & Nitrogen & Carbohydrate, trim excess simple Polymer duplicates if >200)
    # Actually let's sort by chapter, prioritizing richer/longer/more diverse stems within each chapter when trimming
    by_ch = {i: [q for q in candidates if q['ch_id'] == i] for i in range(1, 6)}
    # Target quotas proportional to pool size, ensuring total == 200
    selected = []
    # Keep all from smaller chapters first, trim largest chapter(s)
    total = sum(len(v) for v in by_ch.values())
    excess = total - 200
    # Prefer keeping questions from distinct sources and longer informative stems
    for cid in range(1, 6):
        by_ch[cid].sort(key=lambda q: (0 if q['ans_method'] == 'underline' else 1, -len(q['stem'])))

    while excess > 0:
        # Remove 1 from the currently largest chapter
        largest_cid = max(range(1, 6), key=lambda c: len(by_ch[c]))
        by_ch[largest_cid].pop()
        excess -= 1

    # Shuffle within each chapter (deterministic seed) so difficulty & sources are mixed evenly
    rng = random.Random(20261220)
    for cid in range(1, 6):
        rng.shuffle(by_ch[cid])

    # Interleave evenly in round-robin order: Ch1 -> Ch2 -> Ch3 -> Ch4 -> Ch5 -> Ch1 -> ...
    queues = {cid: list(by_ch[cid]) for cid in range(1, 6)}
    while any(queues.values()):
        for cid in range(1, 6):
            if queues[cid]:
                selected.append(queues[cid].pop(0))

    assert len(selected) == 200, f"Expected 200, got {len(selected)}"
    # Verify adjacent chapters
    same_adj = sum(1 for i in range(len(selected) - 1) if selected[i]['ch_id'] == selected[i + 1]['ch_id'])
    print(f"\nInterleaved order (first 25): {[q['ch_id'] for q in selected[:25]]}")
    print(f"Interleaved order (last 25) : {[q['ch_id'] for q in selected[-25:]]}")
    print(f"Consecutive same-chapter pairs: {same_adj}")
    print("\nSelected 200 chapter distribution:")
    for cid in range(1, 6):
        print(f"  Ch{cid} ({by_ch[cid][0]['ch_name'] if by_ch[cid] else ''}): {len(by_ch[cid])}")

    print("\nAnswer letter distribution:")
    print(" ", dict(Counter(q['answer'] for q in selected)))
    print("Source count:", len(set(q['source'] for q in selected)))

    with open(OUT_JSON, 'w', encoding='utf-8') as f:
        json.dump(selected, f, ensure_ascii=False, indent=2)

    with open(OUT_AUDIT, 'w', encoding='utf-8') as f:
        for i, q in enumerate(selected, 1):
            f.write(f"Q{i:03d} [Ch{q['ch_id']} | {q['source'][:28]} | {q['ans_method']} | ANS={q['answer']}]\n")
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
