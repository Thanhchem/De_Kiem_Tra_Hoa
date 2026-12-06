# -*- coding: utf-8 -*-
"""
Bộ trích xuất vạn năng (Universal Exam Parser) cho toàn bộ kho Đề thi các trường 2025-2026
(12 thư mục: Hóa 10, Hóa 11, Hóa 12 x GK1/CK1/GK2/CK2):
- Hỗ trợ đọc OMML math (<m:oMath>), phát hiện & loại bỏ câu lỗi MathType OLE trống.
- Đọc đáp án từ 4 nguồn:
  1) Đáp án đánh dấu trực tiếp (gạch chân / màu đỏ / highlight) trong đề Word.
  2) Khối Đáp án / Hướng dẫn giải ngay dưới từng câu hoặc cuối file đề.
  3) File Đáp án / HDC Word đi kèm trong cùng thư mục gói đề (khớp theo Mã đề).
  4) File Excel (.xlsx) bảng đáp án SmartTest / McMix đi kèm (khớp theo Mã đề).
- Trích xuất sạch bảng số liệu và hình vẽ/đồ thị thật (>= 80x45px), lọc bỏ hoàn toàn phần Tự luận (Phần IV) và Ma trận/Đặc tả.
"""

import os
import io
import re
import sys
import json
import time
import hashlib
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from PIL import Image
import docx
from docx.oxml.ns import qn

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

SRC_ROOT = r"G:\day-them\day-them-2025\DE-THI-CAC-TRUONG-TRONG- NAM"
UNPACK_ROOT = r"c:\Antigravity_Thanh\_tmp_unpack"
CONV_ROOT = r"c:\Antigravity_Thanh\_tmp_doc2docx"
OUT_SCRATCH = r"C:\Users\Admin\.gemini\antigravity\brain\573787d3-1964-4d1a-8925-5d1bb9636b6f\scratch\parsed_2025"
os.makedirs(OUT_SCRATCH, exist_ok=True)

IMG_DIRS = {
    10: r"c:\Antigravity_Thanh\San_Pham\images_hoa10",
    11: r"c:\Antigravity_Thanh\San_Pham\images_hoa11",
    12: r"c:\Antigravity_Thanh\San_Pham\images_gk1_hoa12",
}
for d in IMG_DIRS.values():
    os.makedirs(d, exist_ok=True)

FOLDER_META = {
    "01": (10, "GK1"), "02": (10, "CK1"), "03": (10, "GK2"), "04": (10, "CK2"),
    "05": (11, "GK1"), "06": (11, "CK1"), "07": (11, "GK2"), "08": (11, "CK2"),
    "09": (12, "GK1"), "10": (12, "CK1"), "11": (12, "GK2"), "12": (12, "CK2"),
}


def is_matrix_name(fn):
    low = fn.lower()
    if any(k in low for k in [
        "ma tran", "ma trận", "matran", "dac ta", "đặc tả", "dacta", "bdt",
        "phieu tra loi", "phiếu trả lời", "phieu to", "phiếu tô", "to bai lam",
        "tờ bài làm", "bảng đặc tả", "bang dac ta", "khung ma", "phieu cham", "phiếu chấm"
    ]):
        if not any(k in low for k in ["đề", "de ", "de_", "de-", "đáp án", "dap an", "full"]):
            return True
    return False


def is_ans_only_name(fn):
    low = fn.lower()
    has_ans = any(k in low for k in [
        "đáp án", "dap an", "dapan", "hướng dẫn chấm", "huong dan cham", "hdc",
        "hd chấm", "hd cham", "bảng đáp án", "bang dap an", "key", "da_", "da-", "_da", "-da"
    ])
    has_de = any(k in low for k in ["đề gốc", "de goc", "đề chính", "de chinh", "mã đề", "ma de", "ma_de", "đề 1", "de 1", "đề 2", "de 2", "đề số", "full"])
    if "tự luận" in low or "tu luan" in low:
        return True
    return has_ans and not has_de


def clean_school_tag(raw_name, grade, term):
    s = os.path.splitext(raw_name)[0]
    s = re.sub(r'^\d+[\.\-_\s]+', '', s)
    s = re.sub(r'(?i)(hóa|hoá|hoa)\s*(học|hoc)?\s*1[012]\s*[-_\.\s]*', '', s)
    s = re.sub(r'(?i)(gk|ck|ghk|chk|giữa|cuối)\s*(k[ìỳ]|h[kìỳ])?\s*[12iI]{1,2}\s*[-_\.\s]*', '', s)
    s = re.sub(r'\s+', ' ', s).strip(" -_.")
    if len(s) > 42:
        s = s[:42].rsplit(" ", 1)[0]
    if not s:
        s = f"Đề trường {term}"
    return f"[{s} – {term} 2025-2026]"


def extract_exam_code_from_name(fn):
    m = re.search(r'(?i)(?:mã\s*đề|ma\s*de|ma_de|mã)[\s_\-\[\(\.:]*(\d{2,4})\b', fn)
    if m:
        return m.group(1)
    m_de = re.search(r'(?i)\b(?:đề|de)\s*(?:số\s*)?(\d{1,4})\b', fn)
    if m_de:
        val = m_de.group(1)
        return val if len(val) >= 3 else f"DE{int(val)}"
    if re.search(r'(?i)đề\s*chẵn|de\s*chan', fn):
        return "CHAN"
    if re.search(r'(?i)đề\s*lẻ|de\s*le', fn):
        return "LE"
    m2 = re.search(r'\b(10[1-9]|11[0-9]|12[0-9]|13[0-9]|20[1-9]|21[0-9]|30[1-9]|40[1-9]|0[1-9]\d{2}|1[0-2]0[1-9])\b', fn)
    if m2:
        return m2.group(1)
    return None


def extract_exam_code_from_text(text):
    if not text:
        return None
    m = re.search(r'(?i)mã\s*đề(?:\s*thi)?[\s:.\[\(\-]*(\d{2,4})\b', text)
    if m:
        return m.group(1)
    m_de = re.search(r'(?i)\bđề\s*(?:số\s*)?([1-9])\b(?!\s*(?:điểm|phút|trang|câu|phần|năm))', text)
    if m_de:
        return f"DE{m_de.group(1)}"
    if re.search(r'(?i)\bđề\s*chẵn\b', text):
        return "CHAN"
    if re.search(r'(?i)\bđề\s*lẻ\b', text):
        return "LE"
    return None


def extract_exam_code_from_doc(doc):
    texts = [p.text for p in doc.paragraphs[:12]]
    for t in doc.tables[:2]:
        for r in t.rows[:4]:
            for c in r.cells[:4]:
                texts.append(c.text)
    return extract_exam_code_from_text("\n".join(texts))


# ---------------- OMML & RICH PARAGRAPH EXTRACTION ----------------

def omml_to_text(el):
    tag = el.tag.split("}")[-1]
    if tag == "t":
        return el.text or ""
    if tag == "sSub":
        e = el.find("{*}e")
        sub = el.find("{*}sub")
        return (omml_to_text(e) if e is not None else "") + (omml_to_text(sub) if sub is not None else "")
    if tag == "sSup":
        e = el.find("{*}e")
        sup = el.find("{*}sup")
        sup_t = omml_to_text(sup) if sup is not None else ""
        return (omml_to_text(e) if e is not None else "") + (f"^{sup_t}^" if sup_t else "")
    if tag == "sSubSup":
        e = el.find("{*}e")
        sub = el.find("{*}sub")
        sup = el.find("{*}sup")
        sub_t = omml_to_text(sub) if sub is not None else ""
        sup_t = omml_to_text(sup) if sup is not None else ""
        return (omml_to_text(e) if e is not None else "") + sub_t + (f"^{sup_t}^" if sup_t else "")
    if tag == "sPre":
        e = el.find("{*}e")
        sub = el.find("{*}sub")
        sup = el.find("{*}sup")
        sup_t = omml_to_text(sup) if sup is not None else ""
        sub_t = omml_to_text(sub) if sub is not None else ""
        e_t = omml_to_text(e) if e is not None else ""
        return (f"^{sup_t}^" if sup_t else "") + (f"~{sub_t}~" if sub_t else "") + e_t
    if tag == "f":
        num = el.find("{*}num")
        den = el.find("{*}den")
        return f"({omml_to_text(num) if num is not None else ''})/({omml_to_text(den) if den is not None else ''})"
    return "".join(omml_to_text(ch) for ch in el)


def is_red_rgb(rgb_str):
    if not rgb_str or len(rgb_str) != 6:
        return False
    try:
        r = int(rgb_str[0:2], 16)
        g = int(rgb_str[2:4], 16)
        b = int(rgb_str[4:6], 16)
        return r >= 150 and g <= 95 and b <= 95
    except Exception:
        return False


def read_para_rich(p, doc_part):
    """Returns dict: text, has_ole, img_blobs, marked_letters_p1, marked_letters_p2"""
    parts = []
    has_ole = False
    img_blobs = []
    # Track runs with red/underline/highlight to detect inline answer markings
    run_infos = []  # (text, is_underline, is_red, is_highlight)

    for child in p._p:
        tag = child.tag.split("}")[-1]
        if tag == "r":
            rPr = child.find(qn("w:rPr"))
            is_u = False
            is_red = False
            is_hl = False
            is_sub = False
            is_sup = False
            if rPr is not None:
                u_el = rPr.find(qn("w:u"))
                if u_el is not None and u_el.get(qn("w:val")) not in (None, "none"):
                    is_u = True
                c_el = rPr.find(qn("w:color"))
                if c_el is not None and is_red_rgb(c_el.get(qn("w:val"))):
                    is_red = True
                h_el = rPr.find(qn("w:highlight"))
                if h_el is not None and h_el.get(qn("w:val")) not in (None, "none"):
                    is_hl = True
                va = rPr.find(qn("w:vertAlign"))
                if va is not None:
                    vval = va.get(qn("w:val"))
                    if vval == "subscript": is_sub = True
                    elif vval == "superscript": is_sup = True

            r_txt_parts = []
            for sub in child:
                stag = sub.tag.split("}")[-1]
                if stag == "t":
                    if sub.text:
                        r_txt_parts.append(sub.text)
                elif stag == "tab":
                    r_txt_parts.append("\t")
                elif stag == "br":
                    r_txt_parts.append("\n")
                elif stag == "object":
                    has_ole = True
                elif stag in ("drawing", "pict"):
                    # Check if this is inside an OLE or a real embedded image
                    for blip in sub.xpath('.//*[local-name()="blip"]'):
                        rid = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                        if rid and rid in doc_part.related_parts:
                            img_blobs.append(doc_part.related_parts[rid].blob)
                    for idata in sub.xpath('.//*[local-name()="imagedata"]'):
                        rid = idata.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                        if rid and rid in doc_part.related_parts:
                            img_blobs.append(doc_part.related_parts[rid].blob)
            r_txt = "".join(r_txt_parts)
            if r_txt:
                if is_sup and len(r_txt.strip()) <= 5 and not r_txt.strip().startswith("^"):
                    # Preserve superscript charges like 2+, 3+, -, 2-, o
                    st = r_txt.strip()
                    if re.match(r'^[\d\+\-o°]+$', st):
                        parts.append(f"^{st}^")
                    else:
                        parts.append(r_txt)
                else:
                    parts.append(r_txt)
                run_infos.append((r_txt, is_u, is_red, is_hl))
        elif tag in ("oMath", "oMathPara"):
            mt = omml_to_text(child)
            if mt:
                parts.append(mt)
                run_infos.append((mt, False, False, False))
        elif tag == "hyperlink":
            ht = "".join(t.text or "" for t in child.findall(".//" + qn("w:t")))
            if ht:
                parts.append(ht)
        elif tag == "ins":
            it = "".join(t.text or "" for t in child.findall(".//" + qn("w:t")))
            if it:
                parts.append(it)

    text = "".join(parts).replace("\xa0", " ").strip()
    return {
        "text": text,
        "has_ole": has_ole,
        "img_blobs": img_blobs,
        "runs": run_infos,
    }


def detect_marked_p1_letter(runs):
    """Detect if a single option label A./B./C./D. is underlined, red, or highlighted in this paragraph."""
    marked = set()
    # Look at runs containing A. / B. / C. / D. or standalone A/B/C/D before '.'
    for idx, (txt, is_u, is_red, is_hl) in enumerate(runs):
        if not (is_u or is_red or is_hl):
            continue
        t = txt.strip()
        if not t:
            continue
        for m in re.finditer(r'(?:^|[\s\t])([A-D])(?:\.|\)|\s*$)', " " + t):
            # If standalone single letter 'A'.. 'D', check next run starts with '.' or ')' or is space
            ltr = m.group(1)
            if t in ("A", "B", "C", "D"):
                nxt = runs[idx + 1][0].strip() if idx + 1 < len(runs) else ""
                if nxt.startswith((".", ")")) or idx == 0:
                    marked.add(ltr)
            else:
                marked.add(ltr)
    return marked


def iter_block_items(doc):
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield ("p", docx.text.paragraph.Paragraph(child, doc))
        elif child.tag == qn("w:tbl"):
            yield ("tbl", docx.table.Table(child, doc))


def get_cau_num_ids(doc):
    try:
        num_part = doc.part.numbering_part._element
    except Exception:
        return set()
    abs_map = {}
    for an in num_part.findall(qn("w:abstractNum")):
        aid = an.get(qn("w:abstractNumId"))
        lvls = [lt.get(qn("w:val")) or "" for lt in an.findall(".//" + qn("w:lvlText"))]
        abs_map[aid] = lvls[0] if lvls else ""
    cau_nids = set()
    for n in num_part.findall(qn("w:num")):
        nid = n.get(qn("w:numId"))
        aid_el = n.find(qn("w:abstractNumId"))
        aid = aid_el.get(qn("w:val")) if aid_el is not None else ""
        if re.match(r'(?i)^\s*Câu\b', abs_map.get(aid, "")):
            cau_nids.add(nid)
    return cau_nids


def save_real_image(blob, grade):
    """Save valid diagram/figure image (>= 80x45px, non-blank) as PNG and return path, or None."""
    try:
        im = Image.open(io.BytesIO(blob))
        w, h = im.size
        if w < 80 or h < 45:
            return None  # Tiny inline symbol / MathType formula icon
        if w > 3000 or h > 3000:
            im.thumbnail((1600, 1600))
        if im.mode not in ("RGB", "RGBA"):
            im = im.convert("RGB")
        hsh = hashlib.md5(blob).hexdigest()[:12]
        out_p = os.path.join(IMG_DIRS[grade], f"de2025_h{grade}_{hsh}.png")
        if not os.path.exists(out_p):
            im.save(out_p, format="PNG")
        return out_p
    except Exception:
        return None


# ---------------- ANSWER KEY PARSERS (XLSX & DOCX) ----------------

def norm_p2_str(s):
    """Convert 'ĐSĐĐ', 'DSDD', 'a) Đúng, b) Sai...', 'Đ - S - Đ - Đ' -> 'a:Đ - b:S - c:Đ - d:Đ'."""
    if not s:
        return None
    s_clean = s.strip()
    # Pattern 1: compact 4-char string like ĐSĐĐ / DSDD / TFFT / Đ-S-Đ-Đ
    compact = re.sub(r'[\s\-\.,;/\|]+', '', s_clean).upper()
    if re.fullmatch(r'[ĐDSTF]{4}', compact):
        mp = {"Đ": "Đ", "D": "Đ", "T": "Đ", "S": "S", "F": "S"}
        vals = [mp[c] for c in compact]
        return f"a:{vals[0]} - b:{vals[1]} - c:{vals[2]} - d:{vals[3]}"
    # Pattern 2: explicit a:Đ b:S or a) Đúng b) Sai
    found = {}
    for m in re.finditer(r'(?i)\b([a-d])\s*[\)\.\:\-\s]+\s*(Đúng|Dung|Sai|Đ|D|S|True|False)\b', s_clean):
        k = m.group(1).lower()
        v = m.group(2).lower()
        found[k] = "Đ" if v.startswith(("đ", "d", "t")) else "S"
    if len(found) == 4:
        return f"a:{found['a']} - b:{found['b']} - c:{found['c']} - d:{found['d']}"
    return None


def is_valid_p3_ans(s):
    if not s:
        return None
    t = s.strip().replace(" ", "")
    t = t.rstrip(".")
    # Allow signed numbers with comma/dot, e.g. 17, 0,25, -125, 3142, 12.5
    if re.fullmatch(r'[+-]?\d+(?:[,\.]\d+)?%?', t) and len(t) <= 10:
        return t.replace(".", ",")
    return None


def parse_xlsx_answer_file(xlsx_path):
    """Parse SmartTest / McMix Excel answer sheet -> {code: {'P1':{}, 'P2':{}, 'P3':{}}}."""
    out = {}
    try:
        with zipfile.ZipFile(xlsx_path) as zf:
            ss = []
            if "xl/sharedStrings.xml" in zf.namelist():
                root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in root.findall(".//{*}si"):
                    ss.append("".join(t.text or "" for t in si.findall(".//{*}t")))
            for name in sorted(zf.namelist()):
                if not re.match(r'^xl/worksheets/sheet\d+\.xml$', name):
                    continue
                root = ET.fromstring(zf.read(name))
                rows = []
                for row in root.findall(".//{*}row"):
                    # Respect cell column letters (A, B, C...) so empty cells stay aligned!
                    row_map = {}
                    max_col = -1
                    for c in row.findall("{*}c"):
                        ref = c.get("r", "")
                        cm = re.match(r'^([A-Z]+)', ref)
                        if cm:
                            col_idx = 0
                            for ch in cm.group(1):
                                col_idx = col_idx * 26 + (ord(ch) - 64)
                            col_idx -= 1
                        else:
                            col_idx = max_col + 1
                        max_col = max(max_col, col_idx)
                        t = c.get("t")
                        v = c.find("{*}v")
                        is_el = c.find("{*}is")
                        val = ""
                        if t == "s" and v is not None and v.text is not None:
                            idx = int(v.text)
                            val = ss[idx] if idx < len(ss) else ""
                        elif t == "inlineStr" and is_el is not None:
                            val = "".join(x.text or "" for x in is_el.findall(".//{*}t"))
                        elif v is not None and v.text is not None:
                            val = v.text
                        row_map[col_idx] = val.strip()
                    if max_col >= 0:
                        vals = [row_map.get(i, "") for i in range(max_col + 1)]
                        if any(vals):
                            rows.append(vals)

                # Find header row with exam codes (e.g. 'Câu\Mã đề', '101', '102'...)
                code_row_idx = None
                code_cols = {}
                for ri, r in enumerate(rows[:12]):
                    codes_here = {}
                    for ci, cell in enumerate(r):
                        if ci == 0: continue
                        cm = re.search(r'\b(\d{3,4})\b', cell)
                        if cm:
                            codes_here[ci] = cm.group(1)
                    if len(codes_here) >= 1 and ("câu" in r[0].lower() or "mã" in r[0].lower() or "stt" in r[0].lower() or len(codes_here) >= 2):
                        code_row_idx = ri
                        code_cols = codes_here
                        break
                if code_row_idx is None:
                    continue

                # Check if there is a 'Số câu' row above giving exact counts for I, II, III
                part_counts = None
                for ri in range(code_row_idx):
                    if "số câu" in rows[ri][0].lower():
                        nums = [int(x) for x in rows[ri][1:4] if re.fullmatch(r'\d+', x)]
                        if len(nums) >= 2:
                            part_counts = nums
                            break

                cur_section = "P1"
                prev_q = 0
                for r in rows[code_row_idx + 1:]:
                    q_txt = r[0].strip()
                    if not q_txt: continue
                    # Detect explicit section divider row
                    if re.search(r'(?i)phần\s*II\b', q_txt): cur_section = "P2"; prev_q = 0; continue
                    if re.search(r'(?i)phần\s*III\b', q_txt): cur_section = "P3"; prev_q = 0; continue
                    if re.search(r'(?i)phần\s*IV\b|tự\s*luận', q_txt): break
                    qm = re.search(r'(\d+)', q_txt)
                    if not qm: continue
                    qn_val = int(qm.group(1))
                    # Detect reset back to 1 (section transition P1 -> P2 -> P3!)
                    sample_vals = [r[ci] for ci in code_cols if ci < len(r) and r[ci]]
                    if not sample_vals: continue
                    if any(norm_p2_str(v) for v in sample_vals):
                        sec = "P2"
                    elif all(re.fullmatch(r'[A-Da-d]', v.strip()) for v in sample_vals):
                        sec = "P1"
                    elif qn_val <= prev_q and cur_section in ("P1", "P2"):
                        sec = "P3" if cur_section == "P2" else ("P2" if any(norm_p2_str(v) for v in sample_vals) else "P3")
                    elif cur_section == "P3" or (not all(re.fullmatch(r'[A-Da-d]', v.strip()) for v in sample_vals) and any(is_valid_p3_ans(v) for v in sample_vals)):
                        sec = "P3"
                    else:
                        sec = cur_section
                    cur_section = sec
                    prev_q = qn_val

                    for ci, code in code_cols.items():
                        if ci >= len(r): continue
                        val = r[ci].strip()
                        if not val: continue
                        bucket = out.setdefault(code, {"P1": {}, "P2": {}, "P3": {}, "SOL": {}})
                        if sec == "P1" and re.fullmatch(r'[A-Da-d]', val):
                            bucket["P1"][qn_val] = val.upper()
                        elif sec == "P2":
                            p2s = norm_p2_str(val)
                            if p2s:
                                bucket["P2"][qn_val] = p2s
                        elif sec == "P3":
                            p3s = is_valid_p3_ans(val)
                            if p3s:
                                bucket["P3"][qn_val] = p3s
    except Exception:
        pass
    return out


def parse_answer_blocks(blocks, doc_part):
    """Parse answer tables & paragraphs (from a sibling Đáp án DOCX or the bottom section of an exam DOCX).
    Returns {code: {'P1':{qn: 'A'}, 'P2':{qn: 'a:Đ - ...'}, 'P3':{qn: '17'}, 'SOL':{(part,qn): text}}}.
    Tracks AMBIGUOUS codes so colliding multi-exam tables without parsed codes NEVER overwrite each other!
    """
    out = {}
    ambiguous = set()
    cur_code = "DEFAULT"
    cur_part = "P1"

    def get_bucket(code):
        return out.setdefault(code, {"P1": {}, "P2": {}, "P3": {}, "SOL": {}})

    def safe_put(code, part, qn, val):
        if code in ambiguous:
            return
        b = get_bucket(code)
        if qn in b[part] and b[part][qn] != val:
            if code == "DEFAULT":
                ambiguous.add("DEFAULT")
                b["P1"].clear(); b["P2"].clear(); b["P3"].clear()
            return
        b[part][qn] = val

    for btype, blk in blocks:
        if btype == "p":
            txt = read_para_rich(blk, doc_part)["text"]
            if not txt:
                continue
            low = txt.lower()
            if re.search(r'(?i)(?:^|\b)(?:phần\s*(?:iv|4)|b\.\s*tự\s*luận|ii\.\s*tự\s*luận|tự\s*luận\s*\()', txt) and len(txt) < 110:
                cur_part = "P4"
                continue
            if re.search(r'(?i)phần\s*(?:i|1)\b(?!\s*[iv])', txt) and any(k in low for k in ["nhiều", "trắc nghiệm", "lựa chọn", "đề gốc", "mỗi câu"]):
                cur_part = "P1"
            elif re.search(r'(?i)phần\s*(?:ii|2)\b(?!\s*i)', txt) and (len(txt) < 120 or "đúng" in low):
                cur_part = "P2"
            elif re.search(r'(?i)phần\s*(?:iii|3)\b', txt) and (len(txt) < 120 or "ngắn" in low):
                cur_part = "P3"
            elif re.match(r'(?i)^phần\s*I\s*[:\.\-]?$', txt):
                cur_part = "P1"
            elif re.match(r'(?i)^phần\s*II\s*[:\.\-]?$', txt):
                cur_part = "P2"
            elif re.match(r'(?i)^phần\s*III\s*[:\.\-]?$', txt):
                cur_part = "P3"

            # Check exam code heading e.g. "Mã đề [1201]", "Mã đề: 101", "Đề 1", "Đề chẵn"
            if len(txt) < 90:
                ec = extract_exam_code_from_text(txt)
                if ec:
                    cur_code = ec

            if cur_part == "P4":
                continue

            if cur_part == "P1":
                pairs = re.findall(r'(?<!\d)(\d{1,2})\s*[\.\:\-\)]\s*([A-D])\b', txt)
                if len(pairs) >= 2:
                    for q_s, ans_l in pairs:
                        safe_put(cur_code, "P1", int(q_s), ans_l.upper())
                    continue
                m1 = re.match(r'(?i)^Câu\s+(\d{1,2})\s*[\.\:\-\)]?\s*(?:đáp\s*án\s*[:\.]?\s*)?([A-D])\b', txt)
                if m1:
                    safe_put(cur_code, "P1", int(m1.group(1)), m1.group(2).upper())
            elif cur_part == "P2":
                m2 = re.match(r'(?i)^Câu\s+(\d{1,2})\s*[\.\:\-\)]?\s*(.+)', txt)
                if m2:
                    p2s = norm_p2_str(m2.group(2))
                    if p2s:
                        safe_put(cur_code, "P2", int(m2.group(1)), p2s)
            elif cur_part == "P3":
                m3 = re.match(r'(?i)^Câu\s+(\d{1,2})\s*[\.\:\-\)]?\s*(?:đáp\s*(?:án|số)\s*[:\.]?\s*)?([+-]?\d+(?:[,\.]\d+)?)\b', txt)
                if m3:
                    v = is_valid_p3_ans(m3.group(2))
                    if v:
                        safe_put(cur_code, "P3", int(m3.group(1)), v)

        elif btype == "tbl":
            if cur_part == "P4":
                continue
            rows = []
            for r in blk.rows:
                vals = [read_para_rich(c.paragraphs[0], doc_part)["text"] if len(c.paragraphs) == 1 else " ".join(read_para_rich(cp, doc_part)["text"] for cp in c.paragraphs if cp.text.strip()).strip() for c in r.cells]
                rows.append(vals)
            if not rows or len(rows) < 2:
                continue

            r0_low = [x.lower() for x in rows[0]]

            # Type D2: P2 table with columns ['Mã đề', 'Câu', 'Ý a', 'Ý b', 'Ý c', 'Ý d']
            if len(rows[0]) >= 6 and ("mã" in r0_low[0] or "đề" in r0_low[0]) and "câu" in r0_low[1]:
                last_cd = None
                for r in rows[1:]:
                    if len(r) < 6: continue
                    cm = re.search(r'\b(\d{2,4})\b', r[0])
                    if cm: last_cd = cm.group(1)
                    qm = re.search(r'(\d+)', r[1])
                    if last_cd and qm:
                        p2s = norm_p2_str("".join(r[2:6]))
                        if p2s:
                            safe_put(last_cd, "P2", int(qm.group(1)), p2s)
                continue

            # Type A: Matrix by Mã đề -> first row has multiple 2-4 digit exam codes (SUPPORTS MULTI-HEADER ROWS!)
            def extract_code_cols(row_cells):
                cc = {}
                for ci, cell in enumerate(row_cells):
                    if ci == 0: continue
                    cm = re.search(r'\b(\d{2,4})\b', cell)
                    if cm:
                        cc[ci] = cm.group(1)
                return cc

            code_cols = extract_code_cols(rows[0])
            if len(code_cols) >= 2 and ("câu" in r0_low[0] or "mã" in r0_low[0] or "phần" in r0_low[0] or r0_low[0] == ""):
                sec_t = cur_part
                for r in rows[1:]:
                    if not r: continue
                    # Re-check if this row is a NEW header block (e.g. 'Câu \ Mã', '1002', '1004', ...)
                    r_first_low = r[0].lower()
                    if ("câu" in r_first_low or "mã" in r_first_low) and len(extract_code_cols(r)) >= 2:
                        code_cols = extract_code_cols(r)
                        continue
                    qm = re.search(r'(\d+)', r[0])
                    if not qm: continue
                    qn = int(qm.group(1))
                    sample_v = [r[ci] for ci in code_cols if ci < len(r) and r[ci]]
                    if not sample_v: continue
                    if any(norm_p2_str(v) for v in sample_v):
                        sec_t = "P2"
                    elif all(re.fullmatch(r'[A-Da-d]', v.strip()) for v in sample_v):
                        sec_t = "P1"
                    elif any(is_valid_p3_ans(v) for v in sample_v):
                        sec_t = "P3"
                    for ci, cd in code_cols.items():
                        if ci >= len(r): continue
                        v = r[ci].strip()
                        if sec_t == "P1" and re.fullmatch(r'[A-Da-d]', v): safe_put(cd, "P1", qn, v.upper())
                        elif sec_t == "P2":
                            p2s = norm_p2_str(v)
                            if p2s: safe_put(cd, "P2", qn, p2s)
                        elif sec_t == "P3":
                            p3s = is_valid_p3_ans(v)
                            if p3s: safe_put(cd, "P3", qn, p3s)
                continue

            # Type B: Horizontal pairs of rows: ['1','2','3',...] / ['A','B','C',...] or ['Câu 1','Câu 2'] / ['1836','5']
            if len(rows) % 2 == 0 and len(rows[0]) >= 3:
                is_horiz = True
                for ri in range(0, len(rows), 2):
                    nums = [re.search(r'\b(\d{1,2})\b', x) for x in rows[ri]]
                    if sum(1 for m in nums if m) < max(2, len(rows[ri]) // 2):
                        is_horiz = False
                        break
                if is_horiz:
                    for ri in range(0, len(rows), 2):
                        for h_cell, v_cell in zip(rows[ri], rows[ri + 1]):
                            qm = re.search(r'\b(\d{1,2})\b', h_cell)
                            if not qm: continue
                            qn = int(qm.group(1))
                            v = v_cell.strip()
                            if not v: continue
                            if re.fullmatch(r'[A-Da-d]', v):
                                safe_put(cur_code, "P1", qn, v.upper())
                            elif norm_p2_str(v):
                                safe_put(cur_code, "P2", qn, norm_p2_str(v))
                            elif is_valid_p3_ans(v) and cur_part == "P3":
                                safe_put(cur_code, "P3", qn, is_valid_p3_ans(v))
                    continue

            # Type C: Vertical P2 table ['Câu', 'Lệnh hỏi'/'Ý', 'Đáp án'] -> ['1', 'a', 'S']
            if len(rows[0]) >= 3 and any("lệnh" in x or "ý" in x for x in r0_low) and any("đáp án" in x or "đ/s" in x for x in r0_low):
                p2_acc = {}
                last_q = None
                for r in rows[1:]:
                    if len(r) < 3: continue
                    qm = re.search(r'(\d+)', r[0])
                    if qm: last_q = int(qm.group(1))
                    if last_q is None: continue
                    im = re.match(r'^([a-d])', r[1].strip().lower())
                    if im:
                        v_low = r[2].strip().lower()
                        if v_low.startswith(("đ", "d", "t")):
                            p2_acc.setdefault(last_q, {})[im.group(1)] = "Đ"
                        elif v_low.startswith(("s", "f")):
                            p2_acc.setdefault(last_q, {})[im.group(1)] = "S"
                for qn, mp in p2_acc.items():
                    if len(mp) == 4:
                        safe_put(cur_code, "P2", qn, f"a:{mp['a']} - b:{mp['b']} - c:{mp['c']} - d:{mp['d']}")
                continue

            # Type D: P2 table with columns ['Câu', 'a', 'b', 'c', 'd']
            if len(rows[0]) >= 5 and [x.strip("). ") for x in r0_low[1:5]] == ["a", "b", "c", "d"]:
                for r in rows[1:]:
                    qm = re.search(r'(\d+)', r[0])
                    if not qm or len(r) < 5: continue
                    p2s = norm_p2_str("".join(r[1:5]))
                    if p2s:
                        safe_put(cur_code, "P2", int(qm.group(1)), p2s)
                continue

            # Type E: Vertical pairs ['Câu', 'Đáp án', 'Câu', 'Đáp án']
            if len(rows[0]) in (2, 4, 6) and all("câu" in rows[0][i].lower() for i in range(0, len(rows[0]), 2)):
                for r in rows[1:]:
                    for i in range(0, len(r) - 1, 2):
                        qm = re.search(r'(\d+)', r[i])
                        if not qm: continue
                        qn = int(qm.group(1))
                        v = r[i + 1].strip()
                        if not v: continue
                        if re.fullmatch(r'[A-Da-d]', v) and cur_part == "P1":
                            safe_put(cur_code, "P1", qn, v.upper())
                        elif norm_p2_str(v):
                            safe_put(cur_code, "P2", qn, norm_p2_str(v))
                        elif is_valid_p3_ans(v) and cur_part == "P3":
                            safe_put(cur_code, "P3", qn, is_valid_p3_ans(v))
                continue

    if "DEFAULT" in ambiguous and "DEFAULT" in out:
        del out["DEFAULT"]
    return out


# ---------------- OPTION SPLITTER FOR P1 ----------------

def split_p1_options_line(line):
    """Split a line like 'A. foo\tB. bar\tC. baz\tD. qux' into list of (letter, text)."""
    # Find markers A. B. C. D. at start or preceded by whitespace/tab
    matches = list(re.finditer(r'(?:^|[\s\t])([A-D])\.\s*', line))
    if not matches:
        return []
    # Validate letters are strictly increasing (A<B<C<D) to avoid false hits like 'vitamin A. ...'
    valid = []
    last_ord = 64
    for m in matches:
        o = ord(m.group(1))
        if o > last_ord:
            valid.append(m)
            last_ord = o
    if not valid:
        return []
    res = []
    for i, m in enumerate(valid):
        ltr = m.group(1)
        start = m.end()
        end = valid[i + 1].start() if i + 1 < len(valid) else len(line)
        val = line[start:end].strip()
        res.append((ltr, val))
    return res


# ---------------- SINGLE EXAM DOCX PARSER ----------------

def parse_exam_docx(fp, grade, term, school_tag, external_ans_map=None):
    """Parse one exam .docx file -> list of verified clean question dicts."""
    try:
        doc = docx.Document(fp)
    except Exception:
        return []

    cau_nids = get_cau_num_ids(doc)
    blocks = list(iter_block_items(doc))
    if not blocks:
        return []

    # Quick check: skip if this document is actually a Matrix / Đặc tả inside
    head_txt = " ".join(p.text for p in doc.paragraphs[:10]).lower()
    if ("ma trận" in head_txt or "bản đặc tả" in head_txt or "bảng đặc tả" in head_txt) and "phần i" not in head_txt:
        return []

    exam_code = extract_exam_code_from_name(os.path.basename(fp)) or extract_exam_code_from_doc(doc)

    # First locate where the bottom ĐÁP ÁN / HƯỚNG DẪN CHẤM section begins (if any)
    # Note: some files (like multi-code exams) start HƯỚNG DẪN CHẤM with a header table!
    ans_split_idx = len(blocks)
    for i, (btype, blk) in enumerate(blocks):
        if i <= 15:
            continue
        if btype == "p":
            t = blk.text.strip()
            if re.match(r'(?i)^(?:ĐÁP ÁN(?:\s+VÀ\s+HƯỚNG\s+DẪN\s+CHẤM)?|BẢNG ĐÁP ÁN|HƯỚNG DẪN CHẤM)(?:\s+ĐỀ.*)?$', t):
                ans_split_idx = i
                break
        elif btype == "tbl":
            t0_txt = " ".join(c.text for r in blk.rows[:2] for c in r.cells[:3]).upper()
            if "HƯỚNG DẪN CHẤM" in t0_txt or "BẢNG ĐÁP ÁN" in t0_txt:
                ans_split_idx = i
                break
    # Fallback: if no explicit ĐÁP ÁN heading found, split at the LAST '---HẾT---' before answer tables
    if ans_split_idx == len(blocks):
        for i in range(len(blocks) - 1, 15, -1):
            btype, blk = blocks[i]
            if btype == "p":
                t = blk.text.strip()
                if re.match(r'(?i)^[\-\s_=]*(?:HẾT|---HẾT---|----HẾT----)[\-\s_=]*$', t):
                    # Only split here if there are tables or Đáp án text after it
                    if i + 1 < len(blocks):
                        ans_split_idx = i
                    break

    internal_ans_map = {}
    if ans_split_idx < len(blocks):
        internal_ans_map = parse_answer_blocks(blocks[ans_split_idx:], doc.part)

    # Strict answer lookup: NEVER cross-assign answers from a different exam code!
    def lookup_ans(q_code, part, qn):
        for amap in (internal_ans_map, external_ans_map or {}):
            if not amap:
                continue
            if q_code and q_code in amap and qn in amap[q_code].get(part, {}):
                return amap[q_code][part][qn]
            if "DEFAULT" in amap and len(amap) == 1 and qn in amap["DEFAULT"].get(part, {}):
                return amap["DEFAULT"][part][qn]
            if not q_code and len(amap) == 1:
                only_b = next(iter(amap.values()))
                if qn in only_b.get(part, {}):
                    return only_b[part][qn]
        return None

    # Now parse questions in blocks[:ans_split_idx]
    questions = []
    cur_part = "P1"
    cur_code = exam_code
    cur_q = None
    in_p4 = False
    auto_q_counter = 0

    def flush_q():
        nonlocal cur_q
        if cur_q:
            questions.append(cur_q)
            cur_q = None

    for i in range(ans_split_idx):
        btype, blk = blocks[i]
        if btype == "p":
            info = read_para_rich(blk, doc.part)
            t = info["text"]
            nids = blk._p.xpath(".//w:numPr/w:numId/@w:val")
            is_auto_cau = bool(nids and nids[0] in cau_nids)

            if not t and not info["img_blobs"]:
                continue

            # Update cur_code if a new exam header appears inside a multi-exam file
            if len(t) < 90:
                ec = extract_exam_code_from_text(t)
                if ec and (cur_q is None or in_p4 or "mã đề" in t.lower()):
                    cur_code = ec

            # Detect part transitions
            low = t.lower()
            if re.match(r'(?i)^(?:PHẦN\s*(?:IV|4)|[BC]\.\s*TỰ\s*LUẬN|II\.\s*TỰ\s*LUẬN|TỰ\s*LUẬN\b)', t) and len(t) < 130:
                flush_q()
                in_p4 = True
                continue
            if re.match(r'(?i)^PHẦN\s*(?:I|1)\b(?!\s*[IV])', t) and len(t) < 220:
                flush_q()
                cur_part = "P1"
                in_p4 = False
                auto_q_counter = 0
                continue
            if re.match(r'(?i)^PHẦN\s*(?:II|2)\b(?!\s*I)', t) and len(t) < 250:
                flush_q()
                cur_part = "P2"
                in_p4 = False
                auto_q_counter = 0
                continue
            if re.match(r'(?i)^PHẦN\s*(?:III|3)\b', t) and len(t) < 250:
                flush_q()
                cur_part = "P3"
                in_p4 = False
                auto_q_counter = 0
                continue

            if in_p4:
                continue

            # Detect new question heading
            m_cau = re.match(r'(?i)^Câu\s+(\d{1,3})\s*(?:[\.\:\)\-]|(?:\s*\([^\)]{1,15}\)\s*[\.\:]?))\s*(.*)', t)
            if m_cau or is_auto_cau:
                flush_q()
                if m_cau:
                    q_num = int(m_cau.group(1))
                    stem_first = m_cau.group(2).strip()
                    auto_q_counter = q_num
                else:
                    auto_q_counter += 1
                    q_num = auto_q_counter
                    stem_first = t
                # Strip leading [NB] / (Biết) / (1,0 điểm) tags if any
                stem_first = re.sub(r'^[\[\(]\s*(?:NB|TH|VD|VDC|Biết|Hiểu|Vận dụng|\d+[,\.]\d+\s*điểm)[^\]\)]*[\]\)]\s*', '', stem_first, flags=re.I)
                cur_q = {
                    "q_num": q_num,
                    "exam_code": cur_code,
                    "part": cur_part,
                    "stem_lines": [stem_first] if stem_first else [],
                    "p1_opts": {},
                    "p2_items": {},
                    "marked_p1": set(),
                    "marked_p2": set(),
                    "sol_lines": [],
                    "in_sol": False,
                    "has_ole": info["has_ole"],
                    "img_blobs": list(info["img_blobs"]),
                    "tables": [],
                }
                continue

            if cur_q is None:
                continue

            if info["has_ole"] and not cur_q["in_sol"]:
                cur_q["has_ole"] = True
            if info["img_blobs"] and not cur_q["in_sol"]:
                cur_q["img_blobs"].extend(info["img_blobs"])

            if not t:
                continue

            # Inline solution / answer marker right below question
            if re.match(r'(?i)^(?:📝\s*)?(?:Hướng dẫn giải|Lời giải|Giải|Đáp án|Đáp số|Chọn)\s*[:\.\-]?', t):
                cur_q["in_sol"] = True
                cur_q["sol_lines"].append(t)
                continue

            if cur_q["in_sol"]:
                cur_q["sol_lines"].append(t)
                continue

            if cur_q["part"] == "P1":
                opts = split_p1_options_line(t)
                if opts:
                    for ltr, val in opts:
                        cur_q["p1_opts"][ltr] = val
                    cur_q["marked_p1"].update(detect_marked_p1_letter(info["runs"]))
                else:
                    cur_q["stem_lines"].append(t)
            elif cur_q["part"] == "P2":
                m_it = re.match(r'^([a-d])[\)\.]\s+(.+)', t)
                if m_it:
                    k = m_it.group(1)
                    val_it = re.sub(r'\s*[\(\[]\s*(?:NB|TH|VD|VDC|Biết|Hiểu|Vận dụng)\s*[\)\]]\s*$', '', m_it.group(2).strip(), flags=re.I)
                    cur_q["p2_items"][k] = val_it
                    for r_txt, is_u, is_red, is_hl in info["runs"][:3]:
                        if (is_u or is_red or is_hl) and re.search(rf'(?:^|\s){k}[\)\.]?', r_txt.lower()):
                            cur_q["marked_p2"].add(k)
                            break
                else:
                    cur_q["stem_lines"].append(t)
            else:
                cur_q["stem_lines"].append(t)

        elif btype == "tbl":
            # Check if this table is a new exam header banner (in multi-exam DOCX files like NUITHANH)
            hdr_blob = " ".join(c.text for r in blk.rows[:2] for c in r.cells[:3])
            if re.search(r'(?i)(SỞ GIÁO DỤC|TRƯỜNG THPT|KIỂM TRA (?:GIỮA|CUỐI))', hdr_blob):
                flush_q()
                ec = extract_exam_code_from_text(hdr_blob)
                if ec:
                    cur_code = ec
                in_p4 = False
                continue
            if in_p4 or cur_q is None or cur_q["in_sol"]:
                continue
            # Check if this table holds P1 options (A./B./C./D.) or P2 items (a)/b)/c)/d)) or data table
            tbl_rows = []
            tbl_has_ole = False
            tbl_blobs = []
            tbl_marked_p1 = set()
            for r in blk.rows:
                row_vals = []
                for c in r.cells:
                    c_texts = []
                    for cp in c.paragraphs:
                        ci = read_para_rich(cp, doc.part)
                        if ci["has_ole"]: tbl_has_ole = True
                        tbl_blobs.extend(ci["img_blobs"])
                        if ci["text"]:
                            c_texts.append(ci["text"])
                            if cur_q["part"] == "P1":
                                tbl_marked_p1.update(detect_marked_p1_letter(ci["runs"]))
                    row_vals.append(" ".join(c_texts).strip())
                tbl_rows.append(row_vals)

            flat = [x for r in tbl_rows for x in r if x]
            # P1 option table?
            if cur_q["part"] == "P1" and sum(1 for x in flat if re.match(r'^[A-D]\.\s*', x)) >= 2:
                if tbl_has_ole: cur_q["has_ole"] = True
                for x in flat:
                    for ltr, val in split_p1_options_line(x):
                        cur_q["p1_opts"][ltr] = val
                cur_q["marked_p1"].update(tbl_marked_p1)
                continue
            # P2 statement table?
            if cur_q["part"] == "P2" and sum(1 for x in flat if re.match(r'^[a-d][\)\.]\s+', x)) >= 2:
                if tbl_has_ole: cur_q["has_ole"] = True
                for r in tbl_rows:
                    for x in r:
                        m_it = re.match(r'^([a-d])[\)\.]\s+(.+)', x)
                        if m_it:
                            cur_q["p2_items"][m_it.group(1)] = m_it.group(2).strip()
                continue
            # Image container table?
            if tbl_blobs and sum(len(x) for x in flat) < 40:
                cur_q["img_blobs"].extend(tbl_blobs)
                continue
            # Genuine data table inside stem!
            if any(any(cell for cell in r) for r in tbl_rows) and len(tbl_rows) <= 12:
                if tbl_has_ole: cur_q["has_ole"] = True
                cur_q["tables"].append(tbl_rows)

    flush_q()

    # Finalize and apply STRICT QUALITY GATE
    verified = []
    for q in questions:
        # Reject OLE-corrupted questions (missing MathType formulas)
        if q["has_ole"]:
            continue

        stem_lines = [s for s in q["stem_lines"] if s and not re.match(r'^[-_=]{4,}$', s)]
        stem_full = " ".join(stem_lines).strip()
        if len(stem_full) < 12:
            continue
        # Reject matrix/rubric leaks
        if re.search(r'(?i)(tổng số câu|tỉ lệ %|bảng đặc tả|ma trận đề)', stem_full):
            continue

        sol_text = "\n".join(q["sol_lines"]).strip()
        sol_text = re.sub(r'^(?:📝\s*)?(?:Hướng dẫn giải|Lời giải|Giải)\s*[:\.\-]?\s*', '', sol_text, flags=re.I).strip()

        part = q["part"]
        ans = None

        if part == "P1":
            opts = q["p1_opts"]
            if set(opts.keys()) != {"A", "B", "C", "D"}:
                continue
            if any(len(opts[k].strip()) < 1 for k in "ABCD"):
                continue
            if len({opts[k].strip().lower() for k in "ABCD"}) < 4:
                continue
            # Answer priority: inline solution -> external/bottom key -> single marked letter
            if sol_text:
                m = re.search(r'(?i)(?:Đáp\s*án|Chọn)\s*[:\.\-]?\s*([A-D])\b', sol_text)
                if m: ans = m.group(1).upper()
            if not ans:
                ans = lookup_ans(q["exam_code"], "P1", q["q_num"])
            if not ans and len(q["marked_p1"]) == 1:
                ans = next(iter(q["marked_p1"]))
            if ans not in ("A", "B", "C", "D"):
                continue
            opt_lines = [f"{k}. {opts[k]}" for k in ("A", "B", "C", "D")]
            p2_items = {}

        elif part == "P2":
            p2 = q["p2_items"]
            if set(p2.keys()) != {"a", "b", "c", "d"}:
                continue
            if any(len(p2[k].strip()) < 8 for k in "abcd"):
                continue
            if sol_text:
                ans = norm_p2_str(sol_text)
            if not ans:
                ans = lookup_ans(q["exam_code"], "P2", q["q_num"])
            if not ans and 1 <= len(q["marked_p2"]) <= 3:
                ans = " - ".join(f"{k}:{'Đ' if k in q['marked_p2'] else 'S'}" for k in "abcd")
            if not ans:
                continue
            opt_lines = [f"{k}) {p2[k]}" for k in ("a", "b", "c", "d")]
            p2_items = p2

        elif part == "P3":
            if len(stem_full) < 20:
                continue
            # Reject if it actually has a)/b)/c)/d) or A./B. options
            if q["p1_opts"] or q["p2_items"]:
                continue
            if sol_text:
                m = re.search(r'(?i)(?:Đáp\s*(?:án|số))\s*[:\.\-]?\s*([+-]?\d+(?:[,\.]\d+)?)', sol_text)
                if m:
                    ans = is_valid_p3_ans(m.group(1))
            if not ans:
                ans = lookup_ans(q["exam_code"], "P3", q["q_num"])
            if not ans:
                continue
            opt_lines = []
            p2_items = {}
        else:
            continue

        # Save real diagram images (if any)
        img_paths = []
        for blob in q["img_blobs"]:
            ip = save_real_image(blob, grade)
            if ip and ip not in img_paths:
                img_paths.append(ip)

        if not sol_text:
            sol_text = f"Đáp án chuẩn ({school_tag}): {ans}."

        verified.append({
            "grade": grade,
            "term": term,
            "part": part,
            "source_tag": school_tag,
            "source_file": os.path.basename(fp),
            "stem_lines": stem_lines,
            "opt_lines": opt_lines,
            "p2_items": p2_items,
            "answer": ans,
            "solution": sol_text,
            "image_paths": img_paths,
            "tables": q["tables"],
        })

    return verified


def process_single_folder(args):
    prefix, grade, term, manifest = args
    top_dirs = [d for d in os.listdir(SRC_ROOT) if d.startswith(prefix + ".")]
    if not top_dirs:
        return prefix, grade, term, [], Counter()
    top_dir = os.path.join(SRC_ROOT, top_dirs[0])
    out_qs = []
    fstats = Counter()

    # 1) Direct .docx + converted direct .doc
    direct_files = []
    for fn in sorted(os.listdir(top_dir)):
        fp = os.path.join(top_dir, fn)
        if os.path.isfile(fp) and fn.lower().endswith(".docx") and not fn.startswith("~$") and not is_matrix_name(fn):
            direct_files.append((fp, clean_school_tag(fn, grade, term)))
    conv_direct = os.path.join(CONV_ROOT, prefix)
    if os.path.isdir(conv_direct):
        for sub in sorted(os.listdir(conv_direct)):
            if sub.startswith("DIRECT"):
                sp = os.path.join(conv_direct, sub)
                for fn in sorted(os.listdir(sp)):
                    if fn.lower().endswith(".docx"):
                        direct_files.append((os.path.join(sp, fn), clean_school_tag(fn, grade, term)))

    for fp, stag in direct_files:
        fstats["direct_exams"] += 1
        qs = parse_exam_docx(fp, grade, term, stag)
        out_qs.extend(qs)
        if qs: fstats["direct_yielded"] += 1

    # 2) Unpacked archive folders a001..aXXX
    arch_root = os.path.join(UNPACK_ROOT, prefix)
    if os.path.isdir(arch_root):
        for arch in sorted(os.listdir(arch_root)):
            ap = os.path.join(arch_root, arch)
            if not os.path.isdir(ap):
                continue
            arch_meta = manifest.get(ap, {})
            arch_name = arch_meta.get("archive", arch)
            stag = clean_school_tag(arch_name, grade, term)

            docxs = []
            xlsxs = []
            for r, d, fs in os.walk(ap):
                for fn in sorted(fs):
                    if fn.startswith("~$"): continue
                    ext = os.path.splitext(fn)[1].lower()
                    fp = os.path.join(r, fn)
                    if ext == ".docx" and not is_matrix_name(fn):
                        docxs.append(fp)
                    elif ext == ".xlsx" and not is_matrix_name(fn):
                        xlsxs.append(fp)
            if os.path.isdir(conv_direct):
                for sub in sorted(os.listdir(conv_direct)):
                    if sub.startswith(f"ARCH_{arch}"):
                        sp = os.path.join(conv_direct, sub)
                        for fn in sorted(os.listdir(sp)):
                            if fn.lower().endswith(".docx") and not is_matrix_name(fn):
                                docxs.append(os.path.join(sp, fn))
            if not docxs:
                continue

            ext_ans = {}
            for xp in xlsxs:
                am = parse_xlsx_answer_file(xp)
                for cd, bkt in am.items():
                    dst = ext_ans.setdefault(cd, {"P1": {}, "P2": {}, "P3": {}, "SOL": {}})
                    for pt in ("P1", "P2", "P3"):
                        dst[pt].update(bkt[pt])

            exam_docxs = []
            for dp in docxs:
                if is_ans_only_name(os.path.basename(dp)):
                    try:
                        d_obj = docx.Document(dp)
                        am = parse_answer_blocks(list(iter_block_items(d_obj)), d_obj.part)
                        for cd, bkt in am.items():
                            dst = ext_ans.setdefault(cd, {"P1": {}, "P2": {}, "P3": {}, "SOL": {}})
                            for pt in ("P1", "P2", "P3"):
                                dst[pt].update(bkt[pt])
                    except Exception:
                        pass
                else:
                    exam_docxs.append(dp)

            def prio(p):
                low = os.path.basename(p).lower()
                if any(k in low for k in ["đề gốc", "de goc", "gốc", "đáp án", "dap an", "full", "lời giải"]):
                    return 0
                return 1
            exam_docxs.sort(key=lambda p: (prio(p), os.path.basename(p).lower()))

            parsed_shuffled = 0
            got_goc = False
            for dp in exam_docxs:
                fn = os.path.basename(dp)
                is_goc = (prio(dp) == 0)
                code = extract_exam_code_from_name(fn)
                if code and not is_goc:
                    if got_goc or parsed_shuffled >= 1:
                        continue
                fstats["arch_exams"] += 1
                qs = parse_exam_docx(dp, grade, term, stag, external_ans_map=ext_ans)
                if qs:
                    fstats["arch_yielded"] += 1
                    out_qs.extend(qs)
                    if is_goc and len(qs) >= 10:
                        got_goc = True
                    elif code and len(qs) >= 10:
                        parsed_shuffled += 1

    return prefix, grade, term, out_qs, fstats


def main():
    from concurrent.futures import ProcessPoolExecutor
    t0 = time.time()
    manifest_p = os.path.join(UNPACK_ROOT, "_manifest.json")
    manifest = json.load(open(manifest_p, encoding="utf-8")) if os.path.exists(manifest_p) else {}

    tasks = [(pref, g, term, manifest) for pref, (g, term) in sorted(FOLDER_META.items())]
    all_by_grade = {10: [], 11: [], 12: []}
    file_stats = Counter()

    with ProcessPoolExecutor(max_workers=6) as ex:
        for prefix, grade, term, qs, fstats in ex.map(process_single_folder, tasks):
            all_by_grade[grade].extend(qs)
            file_stats.update(fstats)
            print(f"Finished folder {prefix} (H{grade} {term}): +{len(qs)} qs ({time.time()-t0:.1f}s)", flush=True)

    print("\n=== RAW PARSED SUMMARY (STRICT MULTI-CODE VERIFIED ANSWERS, ZERO OLE GAPS) ===")
    print("File stats:", dict(file_stats))
    for g in (10, 11, 12):
        qs = all_by_grade[g]
        pc = Counter(q["part"] for q in qs)
        ic = sum(1 for q in qs if q["image_paths"])
        tc = sum(1 for q in qs if q["tables"])
        out_p = os.path.join(OUT_SCRATCH, f"raw_h{g}_2025.json")
        with open(out_p, "w", encoding="utf-8") as f:
            json.dump(qs, f, ensure_ascii=False, indent=2)
        print(f"  Hóa {g}: {len(qs)} câu (P1={pc['P1']}, P2={pc['P2']}, P3={pc['P3']}, with_img={ic}, with_tbl={tc}) -> {out_p}")


if __name__ == "__main__":
    main()
