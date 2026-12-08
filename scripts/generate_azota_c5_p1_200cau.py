# -*- coding: utf-8 -*-
"""
Tạo 2 file Word chuẩn upload AZOTA cho CHƯƠNG 5: PIN ĐIỆN VÀ ĐIỆN PHÂN (Hóa học 12)
- Mỗi file gồm đúng 100 câu hỏi trắc nghiệm 4 phương án lựa chọn (Phần I),
  tổng cộng 200 câu hoàn toàn KHÔNG trùng lặp giữa 2 file.
- Phân bố cân đối 100% ở cả 2 file:
  + Pin điện: 60 câu (Biết: 30, Hiểu: 24, Vận dụng: 6)
  + Điện phân: 40 câu (Biết: 28, Hiểu: 10, Vận dụng: 2)
- Giữ nguyên 100% hình ảnh, bảng dữ liệu thế điện cực chuẩn, công thức OMML/MathType
  và chỉ số trên/dưới từ file nguồn Ngan_Hang_Hoa_12_Chuong_5_Pin_Dien_Dien_Phan_GiaoVien.docx.
- Nhúng trực tiếp đoạn ngữ liệu chung (Q92-93, Q98-99) vào từng câu để Azota trộn đề độc lập.
- Định dạng chuẩn Azota (đồng bộ chuẩn Chương 4 Polymer):
  + Không header/footer, không nhãn [C5-P1-...] hay [Sở ...]/[THPT ...].
  + Đánh số liên tục Câu 1. -> Câu 100. (in đậm, màu xanh dương #0000FF).
  + Phương án A., B., C., D. (nhãn in đậm, màu #0000FF; CHỈ gạch chân nhãn đáp án đúng).
  + Không xuất phần Lời giải và dòng Chọn đáp án.
"""

import os
import re
import sys
import copy
import shutil
import unicodedata
from difflib import SequenceMatcher
from collections import Counter

import docx
from lxml import etree
from docx.shared import Cm, Pt, RGBColor
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_ngan_hang_hoa12_c123 import iter_block_items

SRC_DOCX = r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\Ngan_Hang_Hoa_12_Chuong_5_Pin_Dien_Dien_Phan_GiaoVien.docx"
BANK_DIR = r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12"
SAN_PHAM_DIR = r"c:\Antigravity_Thanh\San_Pham"

OUT_FILES = [
    "Ngan_Hang_Hoa_12_Chuong_5_P1_Azota_De01_100Cau.docx",
    "Ngan_Hang_Hoa_12_Chuong_5_P1_Azota_De02_100Cau.docx",
]

# Các vùng P1 trong file Ngân hàng Chương 5 (Giáo viên)
P1_RANGES = [
    ("R1_Main", 5, 622),
    ("R2_BS1", 1557, 1654),
    ("R3_BS2", 1836, 1985),
    ("R4_BS3", 2173, 2384),
    ("R5_BS4", 2686, 2723),
    ("R6_BS5", 2728, 2744),
    ("R7_2025", 3618, 4096),
]

# Các câu loại bỏ (trùng lặp, thiếu đáp án, lỗi trích xuất hoặc nhầm chương)
EXCLUDE_QS = {
    ("R1_Main", 4),   # Trùng Q2
    ("R1_Main", 25),  # Trùng Q24
    ("R1_Main", 30),  # Trùng Q28
    ("R1_Main", 51),  # Trùng Q28
    ("R1_Main", 97),  # Trùng Q83
    ("R5_BS4", 322),  # Thiếu đáp án
    ("R5_BS4", 323),  # Thiếu đáp án
    ("R5_BS4", 325),  # Thiếu đáp án
    # R7_2025: câu lỗi/nhầm chương/thiếu ngữ liệu
    ("R7_2025", 404), ("R7_2025", 405), ("R7_2025", 406), ("R7_2025", 407),
    ("R7_2025", 408), ("R7_2025", 409), ("R7_2025", 410), ("R7_2025", 415),
    ("R7_2025", 416), ("R7_2025", 420), ("R7_2025", 423), ("R7_2025", 428),
    ("R7_2025", 432), ("R7_2025", 12),  ("R7_2025", 451), ("R7_2025", 453),
    ("R7_2025", 477), ("R7_2025", 480),
}

# Tỉ lệ mục tiêu cho MỖI file 100 câu (tổng 2 file = 200 câu)
QUOTA_PER_FILE = [
    ("Pin điện", "NB", 30),
    ("Điện phân", "NB", 28),
    ("Pin điện", "TH", 24),
    ("Điện phân", "TH", 10),
    ("Pin điện", "VD", 6),
    ("Điện phân", "VD", 2),
]


def norm_nfc(s):
    return unicodedata.normalize("NFC", s or "")


def get_p_text(p_el):
    parts = []
    for node in p_el.iter():
        tag = etree.QName(node).localname
        if tag == "t":
            parts.append(node.text or "")
        elif tag == "tab":
            parts.append("\t")
    return "".join(parts)


def has_visual_or_math(el):
    return bool(el.xpath('.//*[local-name()="blip" or local-name()="imagedata" or local-name()="oMath" or local-name()="OLEObject"]'))


def make_run_xml(text, bold=False, italic=False, underline=False, color_hex=None, size_pt=12, vert_align=None):
    rPr_parts = [
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>',
        f'<w:sz w:val="{int(size_pt * 2)}"/>',
        f'<w:szCs w:val="{int(size_pt * 2)}"/>',
    ]
    rPr_parts.append("<w:b/>" if bold else '<w:b w:val="0"/>')
    if italic:
        rPr_parts.append("<w:i/>")
    rPr_parts.append('<w:u w:val="single"/>' if underline else '<w:u w:val="none"/>')
    rPr_parts.append(f'<w:color w:val="{color_hex}"/>' if color_hex else '<w:color w:val="000000"/>')
    if vert_align in ("subscript", "superscript"):
        rPr_parts.append(f'<w:vertAlign w:val="{vert_align}"/>')

    r = parse_xml(f'<w:r {nsdecls("w")}><w:rPr>{"".join(rPr_parts)}</w:rPr></w:r>')
    if text == "\t":
        r.append(parse_xml(f'<w:tab {nsdecls("w")}/>'))
    else:
        t = parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve"/>')
        t.text = text
        r.append(t)
    return r


def strip_run_prefix_chars(p_el, n_chars):
    """Xóa đúng n_chars ký tự đầu tiên trong các <w:t> / <w:tab> của đoạn, giữ nguyên các phần tử khác."""
    rem = n_chars
    if rem <= 0:
        return
    for r in list(p_el.findall(qn("w:r"))):
        if rem <= 0:
            break
        for child in list(r):
            if rem <= 0:
                break
            tag = etree.QName(child).localname
            if tag == "t":
                txt = child.text or ""
                if len(txt) <= rem:
                    rem -= len(txt)
                    r.remove(child)
                else:
                    child.text = txt[rem:]
                    child.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    rem = 0
            elif tag == "tab":
                rem -= 1
                r.remove(child)
        content_children = [c for c in r if etree.QName(c).localname != "rPr"]
        if not content_children:
            p_el.remove(r)


def normalize_run_font(r_el, force_black=False, clear_underline=False, size_pt=12):
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
        r_el.insert(0, rPr)

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")

    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = parse_xml(f'<{tag} {nsdecls("w")}/>')
            rPr.append(el)
        el.set(qn("w:val"), str(int(size_pt * 2)))

    if clear_underline:
        for u in list(rPr.findall(qn("w:u"))):
            rPr.remove(u)
        rPr.append(parse_xml(f'<w:u {nsdecls("w")} w:val="none"/>'))

    if force_black:
        for c in list(rPr.findall(qn("w:color"))):
            rPr.remove(c)
        rPr.append(parse_xml(f'<w:color {nsdecls("w")} w:val="000000"/>'))

    for tag in ("w:highlight", "w:shd"):
        for el in list(rPr.findall(qn(tag))):
            rPr.remove(el)


def set_para_spacing(p_el, before_pt=2, after_pt=2, left_indent_cm=None, align=None):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
        p_el.insert(0, pPr)
    for sp in list(pPr.findall(qn("w:spacing"))):
        pPr.remove(sp)
    pPr.append(parse_xml(
        f'<w:spacing {nsdecls("w")} w:before="{int(before_pt * 20)}" w:after="{int(after_pt * 20)}"/>'
    ))
    if left_indent_cm is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = parse_xml(f'<w:ind {nsdecls("w")}/>')
            pPr.append(ind)
        ind.set(qn("w:left"), str(int(round(left_indent_cm * 567))))
        for attr in (qn("w:firstLine"), qn("w:hanging")):
            if attr in ind.attrib:
                del ind.attrib[attr]
    if align:
        for jc in list(pPr.findall(qn("w:jc"))):
            pPr.remove(jc)
        pPr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="{align}"/>'))


def normalize_table_xml(tbl_el):
    """Chuẩn hóa bảng dữ liệu thế điện cực chuẩn trong thân câu hỏi cho sạch đẹp trên Azota."""
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = parse_xml(f'<w:tblPr {nsdecls("w")}/>')
        tbl_el.insert(0, tblPr)
    # Căn giữa bảng
    for jc in list(tblPr.findall(qn("w:jc"))):
        tblPr.remove(jc)
    tblPr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="center"/>'))
    # Viền bảng mảnh màu đen chuẩn
    for bd in list(tblPr.findall(qn("w:tblBorders"))):
        tblPr.remove(bd)
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
    ))
    # Chuẩn hóa font trong các ô
    for r in tbl_el.xpath(".//w:r"):
        normalize_run_font(r, force_black=True, clear_underline=False, size_pt=11)
    for p in tbl_el.xpath(".//w:p"):
        set_para_spacing(p, before_pt=1, after_pt=1)


def strip_question_prefix(p_el):
    """Xóa phần 'Câu X. [C5-P1-...] [Sở ...]' ở đầu đoạn (hỗ trợ cả NFC và NFD như Câu)."""
    full_txt = ""
    for r in p_el.xpath("./w:r"):
        for c in r:
            tag = etree.QName(c).localname
            if tag == "t":
                full_txt += c.text or ""
            elif tag == "tab":
                full_txt += "\t"

    # Match trên bản nguyên gốc (kể cả ký tự tổ hợp NFD như a + \u0302)
    m = re.match(r"^\s*C(?:â|a\u0302)u\s+\d+[\.\:]\s*(?:\[[^\]]+\]\s*)*", full_txt)
    prefix_len = len(m.group(0)) if m else 0
    strip_run_prefix_chars(p_el, prefix_len)


def clean_stem_first_para(p_el, new_qnum, add_label=True):
    strip_question_prefix(p_el)
    for r in p_el.xpath("./w:r"):
        normalize_run_font(r, force_black=True, clear_underline=False, size_pt=12)

    if add_label:
        q_run = make_run_xml(f"Câu {new_qnum}. ", bold=True, underline=False, color_hex="0000FF", size_pt=12)
        pPr = p_el.find(qn("w:pPr"))
        if pPr is not None:
            pPr.addnext(q_run)
        else:
            p_el.insert(0, q_run)
        set_para_spacing(p_el, before_pt=6, after_pt=3)
    else:
        set_para_spacing(p_el, before_pt=2, after_pt=3)


def style_option_paragraph_xml(p_el, correct_ans):
    """
    Chuẩn hóa đoạn phương án A., B., C., D. trực tiếp trên XML:
    - Nhãn A., B., C., D.: bold=True, color=#0000FF, underline=(letter == correct_ans).
    - Nội dung phương án: màu đen #000000, không đậm, không gạch chân, giữ nguyên
      chỉ số trên/dưới, in nghiêng, hình ảnh, OMML, MathType OLE.
    """
    pPr = p_el.find(qn("w:pPr"))

    tokens = []
    for child in list(p_el):
        tag = etree.QName(child).localname
        if tag == "pPr":
            continue
        if tag == "r":
            orig_rPr = child.find(qn("w:rPr"))
            for rc in list(child):
                rtag = etree.QName(rc).localname
                if rtag in ("rPr", "lastRenderedPageBreak"):
                    continue
                elif rtag == "t":
                    txt = (rc.text or "").replace("\u2003", "")
                    for ch in txt:
                        tokens.append(("char", ch, orig_rPr))
                elif rtag == "tab":
                    tokens.append(("tab", None, None))
                else:
                    r_keep = parse_xml(f'<w:r {nsdecls("w")}/>')
                    if orig_rPr is not None:
                        r_keep.append(copy.deepcopy(orig_rPr))
                    normalize_run_font(r_keep, force_black=True, clear_underline=True, size_pt=12)
                    r_keep.append(copy.deepcopy(rc))
                    tokens.append(("elem", r_keep, None))
        else:
            tokens.append(("elem", copy.deepcopy(child), None))

    def clone_text_run(txt, orig_rPr):
        r_new = parse_xml(f'<w:r {nsdecls("w")}/>')
        if orig_rPr is not None:
            r_new.append(copy.deepcopy(orig_rPr))
        normalize_run_font(r_new, force_black=True, clear_underline=True, size_pt=12)
        rPr_new = r_new.find(qn("w:rPr"))
        for b in list(rPr_new.findall(qn("w:b"))):
            rPr_new.remove(b)
        rPr_new.append(parse_xml(f'<w:b {nsdecls("w")} w:val="0"/>'))
        t = parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve"/>')
        t.text = txt
        r_new.append(t)
        return r_new

    def rpr_key(rPr):
        if rPr is None:
            return None
        va = rPr.find(qn("w:vertAlign"))
        va_val = va.get(qn("w:val")) if va is not None else None
        it = rPr.find(qn("w:i"))
        it_val = it is not None and it.get(qn("w:val")) != "0"
        return (va_val, it_val)

    new_children = []
    if pPr is not None:
        new_children.append(pPr)

    buf_chars = []
    buf_rPr = None
    buf_key = None

    def flush_buf():
        nonlocal buf_chars, buf_rPr, buf_key
        if buf_chars:
            new_children.append(clone_text_run("".join(buf_chars), buf_rPr))
            buf_chars = []
            buf_rPr = None
            buf_key = None

    i = 0
    n = len(tokens)
    at_boundary = True

    while i < n:
        kind, val, rPr = tokens[i]

        if at_boundary and kind == "char" and val in (" ", "\u00a0"):
            i += 1
            continue

        if (
            at_boundary
            and kind == "char"
            and val in ("A", "B", "C", "D")
            and i + 1 < n
            and tokens[i + 1][0] == "char"
            and tokens[i + 1][1] == "."
        ):
            flush_buf()
            letter = val
            is_corr = (letter == correct_ans)
            new_children.append(
                make_run_xml(f"{letter}.", bold=True, underline=is_corr, color_hex="0000FF", size_pt=12)
            )
            new_children.append(make_run_xml(" ", bold=False, underline=False, color_hex="000000", size_pt=12))
            i += 2
            while i < n and tokens[i][0] == "char" and tokens[i][1] in (" ", "\u00a0"):
                i += 1
            at_boundary = False
            continue

        if kind == "tab":
            flush_buf()
            if not (new_children and new_children[-1].find(qn("w:tab")) is not None):
                new_children.append(make_run_xml("\t", bold=False, underline=False, color_hex="000000", size_pt=12))
            at_boundary = True
            i += 1
            continue

        if kind == "elem":
            flush_buf()
            el_tag = etree.QName(val).localname
            if el_tag not in ("proofErr", "bookmarkStart", "bookmarkEnd"):
                new_children.append(val)
                at_boundary = False
            i += 1
            continue

        if kind == "char" and val in (" ", "\u00a0"):
            j = i
            while j < n and tokens[j][0] == "char" and tokens[j][1] in (" ", "\u00a0"):
                j += 1
            if (
                j - i >= 2
                and j + 1 < n
                and tokens[j][0] == "char"
                and tokens[j][1] in ("A", "B", "C", "D")
                and tokens[j + 1][0] == "char"
                and tokens[j + 1][1] == "."
            ):
                flush_buf()
                if not (new_children and new_children[-1].find(qn("w:tab")) is not None):
                    new_children.append(make_run_xml("\t", bold=False, underline=False, color_hex="000000", size_pt=12))
                at_boundary = True
                i = j
                continue

        k = rpr_key(rPr)
        if buf_chars and k != buf_key:
            flush_buf()
        buf_chars.append(val)
        buf_rPr = rPr
        buf_key = k
        if val.strip():
            at_boundary = False
        i += 1

    flush_buf()

    for ch in list(p_el):
        p_el.remove(ch)
    for ch in new_children:
        p_el.append(ch)

    set_para_spacing(p_el, before_pt=2, after_pt=2, left_indent_cm=0.5)


def is_heading_or_divider(txt):
    tl = txt.lower().strip()
    if not tl:
        return False
    if re.match(r"^[-_]{4,}", tl):
        return True
    if any(k in tl for k in [
        "trắc nghiệm nhiều phương án",
        "mức độ biết",
        "mức độ hiểu",
        "mức độ vận dụng",
        "bổ sung trắc nghiệm",
        "phần bổ sung",
    ]):
        return True
    if txt.strip().upper() in ("PIN ĐIỆN", "ĐIỆN PHÂN"):
        return True
    return False


def extract_clean_c5_p1_pool(doc):
    """Trích xuất toàn bộ câu P1 sạch (không trùng lặp) kèm XML gốc và ngữ liệu chung."""
    blocks = list(iter_block_items(doc))

    raw_qs = []
    passage_by_key = {}  # (rname, orig_num) -> list of (kind, xml_el)

    for rname, rs, re_idx in P1_RANGES:
        cur = None
        cur_topic = "Pin điện"
        cur_level = "NB"
        in_passage_targets = []
        pending_passage = []

        def flush_q():
            nonlocal cur
            if cur is not None:
                raw_qs.append(cur)
                cur = None

        for idx in range(rs, re_idx):
            bt, blk = blocks[idx]
            if bt == "p":
                p_el = blk._p
                txt = norm_nfc(blk.text.strip())
                vis = has_visual_or_math(p_el)
                if not txt and not vis:
                    continue

                tl = txt.lower()
                if "mức độ biết" in tl:
                    flush_q(); cur_level = "NB"; continue
                if "mức độ hiểu" in tl:
                    flush_q(); cur_level = "TH"; continue
                if "mức độ vận dụng" in tl:
                    flush_q(); cur_level = "VD"; continue
                if txt.upper() in ("PIN ĐIỆN", "ĐIỆN PHÂN"):
                    flush_q()
                    cur_topic = "Pin điện" if "PIN" in txt.upper() else "Điện phân"
                    continue
                if is_heading_or_divider(txt) and not re.match(r"^Câu\s+\d+[\.\:]", txt):
                    continue

                # Ngữ liệu chung ở R1_Main (Q92-93, Q98-99)
                if rname == "R1_Main":
                    m_pass = re.search(
                        r"Sử dụng thông tin.*câu\s*(?:hỏi\s*|số\s*)?(\d+)\s*[–\-−]\s*(\d+)",
                        txt, re.IGNORECASE
                    )
                    if m_pass:
                        flush_q()
                        qf, qt = int(m_pass.group(1)), int(m_pass.group(2))
                        in_passage_targets = list(range(qf, qt + 1))
                        pending_passage = []
                        continue

                m_q = re.match(r"^Câu\s+(\d+)[\.\:]", txt)
                if m_q:
                    qn_val = int(m_q.group(1))
                    if in_passage_targets and pending_passage:
                        for tq in in_passage_targets:
                            passage_by_key[(rname, tq)] = list(pending_passage)
                        in_passage_targets = []
                        pending_passage = []
                    flush_q()
                    m_da = re.search(r"ĐA:\s*([A-D])", txt)
                    m_lv = re.search(r"C5-P1-(NB|TH|VD)-", txt)
                    m_tp = re.search(r"\|\s*(?:Biết|Hiểu|Vận dụng)\s*[–\-]\s*([^|\]]+)", txt)
                    ans = m_da.group(1) if m_da else ("D" if (rname == "R1_Main" and qn_val == 18) else "")
                    tp_raw = m_tp.group(1).strip() if m_tp else cur_topic
                    topic = "Điện phân" if "điện phân" in tp_raw.lower() else "Pin điện"
                    cur = {
                        "range": rname,
                        "orig_num": qn_val,
                        "level": m_lv.group(1) if m_lv else cur_level,
                        "topic": topic,
                        "answer": ans,
                        "stem_els": [("p", copy.deepcopy(p_el))],
                        "opt_els": [],
                        "in_sol": False,
                        "seen_opt": False,
                    }
                    continue

                if in_passage_targets:
                    pending_passage.append(("p", copy.deepcopy(p_el)))
                    continue

                if cur is not None:
                    if txt.startswith("Hướng dẫn giải") or txt.startswith("Lời giải"):
                        cur["in_sol"] = True
                        continue
                    if cur["in_sol"]:
                        continue
                    if re.match(r"^[A-D]\.", txt):
                        cur["seen_opt"] = True
                        cur["opt_els"].append(copy.deepcopy(p_el))
                    elif not cur["seen_opt"]:
                        cur["stem_els"].append(("p", copy.deepcopy(p_el)))

            elif bt == "tbl":
                if in_passage_targets:
                    pending_passage.append(("tbl", copy.deepcopy(blk._tbl)))
                elif cur is not None and not cur["in_sol"] and not cur["seen_opt"]:
                    cur["stem_els"].append(("tbl", copy.deepcopy(blk._tbl)))

        flush_q()

    # Lọc các câu loại bỏ và khử trùng lặp (ưu tiên giữ các nguồn đã hiệu đính trước)
    def norm_stem_key(q):
        parts = []
        for k, el in q["stem_els"]:
            if k == "p":
                parts.append(norm_nfc(get_p_text(el)))
        s = " ".join(parts)
        s = re.sub(r"^Câu\s+\d+[\.\:]\s*(?:\[[^\]]+\]\s*)*", "", s)
        s = re.sub(r"\s+", " ", s).strip().lower()
        return s

    clean_pool = []
    seen_keys = []
    for q in raw_qs:
        key_id = (q["range"], q["orig_num"])
        if key_id in EXCLUDE_QS:
            continue
        if q["answer"] not in ("A", "B", "C", "D"):
            continue
        # Kiểm tra đủ 4 chữ cái A, B, C, D trong phương án
        otxt = "\n".join(norm_nfc(get_p_text(op)) for op in q["opt_els"])
        letters = set(re.findall(r"(?:^|[\t\n]|\s{2,})([A-D])\.", otxt))
        if letters != {"A", "B", "C", "D"}:
            continue

        sk = norm_stem_key(q)
        is_dup = False
        for pk in seen_keys:
            if abs(len(sk) - len(pk)) <= 40 and SequenceMatcher(None, sk, pk).ratio() >= 0.88:
                is_dup = True
                break
        if is_dup:
            continue

        seen_keys.append(sk)
        if key_id in passage_by_key:
            q["passage_els"] = passage_by_key[key_id]
        else:
            q["passage_els"] = []
        clean_pool.append(q)

    return clean_pool


def split_into_two_balanced_sets(clean_pool):
    """
    Chọn 200 câu và chia xen kẽ đều vào 2 đề (mỗi đề đúng 100 câu, 0% trùng lặp):
    - Đều 60 Pin điện + 40 Điện phân mỗi đề
    - Đều 58 Biết + 34 Hiểu + 8 Vận dụng mỗi đề
    - Trong mỗi đề sắp xếp mượt mà: Biết -> Hiểu -> Vận dụng.
    """
    buckets = {}
    for q in clean_pool:
        buckets.setdefault((q["topic"], q["level"]), []).append(q)

    set1, set2 = [], []
    for topic, level, per_file in QUOTA_PER_FILE:
        avail = buckets.get((topic, level), [])
        need = per_file * 2
        if len(avail) < need:
            raise RuntimeError(f"Thiếu câu cho ({topic}, {level}): cần {need}, chỉ có {len(avail)}")
        picked = avail[:need]
        # Chia xen kẽ chẵn/lẻ để 2 đề cân bằng cả nguồn câu hỏi, ảnh và bảng
        for idx, q in enumerate(picked):
            if idx % 2 == 0:
                set1.append(q)
            else:
                set2.append(q)

    assert len(set1) == 100 and len(set2) == 100
    # Đảm bảo 0% giao nhau
    ids1 = {(q["range"], q["orig_num"]) for q in set1}
    ids2 = {(q["range"], q["orig_num"]) for q in set2}
    assert len(ids1 & ids2) == 0, "Phát hiện trùng lặp giữa Đề 1 và Đề 2!"
    return set1, set2


def clear_headers_footers_and_setup_page(doc):
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)
        section.different_first_page_header_footer = False

        for hf in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            hf.is_linked_to_previous = False
            el = hf._element
            for child in list(el):
                el.remove(child)
            el.append(parse_xml(f'<w:p {nsdecls("w")}/>'))


def write_azota_file(questions, out_filename):
    # Mở bản sao trực tiếp từ file gốc để giữ nguyên 100% quan hệ hình ảnh & OLE MathType
    doc = docx.Document(SRC_DOCX)

    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    for child in list(body):
        if child is not sectPr:
            body.remove(child)

    clear_headers_footers_and_setup_page(doc)

    def append_el(el):
        if sectPr is not None:
            sectPr.addprevious(el)
        else:
            body.append(el)

    # Tiêu đề PHẦN I chuẩn Azota
    p_sec1 = doc.add_paragraph()
    p_sec1.paragraph_format.space_before = Pt(4)
    p_sec1.paragraph_format.space_after = Pt(6)
    r_s1 = p_sec1.add_run("PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ")
    r_s1.bold = True
    r_s1.font.name = "Times New Roman"
    r_s1.font.size = Pt(12)
    r_s1_sub = p_sec1.add_run(
        f"Thí sinh trả lời từ câu 1 đến câu {len(questions)}. Mỗi câu hỏi thí sinh chỉ chọn một phương án."
    )
    r_s1_sub.font.name = "Times New Roman"
    r_s1_sub.font.size = Pt(12)

    for new_idx, q in enumerate(questions, 1):
        ans = q["answer"]
        pass_els = q["passage_els"]

        # ----- THÂN CÂU HỎI -----
        if pass_els:
            # Gắn nhãn "Câu X. " vào đoạn đầu tiên của ngữ liệu chung
            first_k, first_pel = pass_els[0]
            fp = copy.deepcopy(first_pel)
            for r in fp.xpath("./w:r"):
                normalize_run_font(r, force_black=True, size_pt=12)
            q_run = make_run_xml(f"Câu {new_idx}. ", bold=True, underline=False, color_hex="0000FF", size_pt=12)
            pPr = fp.find(qn("w:pPr"))
            if pPr is not None:
                pPr.addnext(q_run)
            else:
                fp.insert(0, q_run)
            set_para_spacing(fp, before_pt=6, after_pt=2)
            append_el(fp)

            for pk, pel in pass_els[1:]:
                cp = copy.deepcopy(pel)
                if pk == "p":
                    for r in cp.xpath("./w:r"):
                        normalize_run_font(r, force_black=True, size_pt=12)
                    if not get_p_text(cp).strip() and has_visual_or_math(cp):
                        set_para_spacing(cp, before_pt=2, after_pt=2, align="center")
                    else:
                        set_para_spacing(cp, before_pt=1, after_pt=2)
                else:
                    normalize_table_xml(cp)
                append_el(cp)

            # Sau ngữ liệu là thân câu hỏi chính (bỏ nhãn Câu cũ)
            first_sk, first_sel = q["stem_els"][0]
            fs = copy.deepcopy(first_sel)
            clean_stem_first_para(fs, new_idx, add_label=False)
            append_el(fs)
        else:
            first_sk, first_sel = q["stem_els"][0]
            fs = copy.deepcopy(first_sel)
            clean_stem_first_para(fs, new_idx, add_label=True)
            append_el(fs)

        # Các đoạn / bảng / hình bổ sung trong thân câu hỏi
        for sk, sel in q["stem_els"][1:]:
            cp = copy.deepcopy(sel)
            if sk == "p":
                for r in cp.xpath("./w:r"):
                    normalize_run_font(r, force_black=True, size_pt=12)
                if not get_p_text(cp).strip() and has_visual_or_math(cp):
                    set_para_spacing(cp, before_pt=2, after_pt=2, align="center")
                else:
                    set_para_spacing(cp, before_pt=1, after_pt=2)
            else:
                normalize_table_xml(cp)
            append_el(cp)

        # ----- 4 PHƯƠNG ÁN A, B, C, D -----
        for opt_el in q["opt_els"]:
            op = copy.deepcopy(opt_el)
            style_option_paragraph_xml(op, ans)
            append_el(op)

    # Lưu vào cả 2 thư mục chuẩn
    out_bank = os.path.join(BANK_DIR, out_filename)
    out_root = os.path.join(SAN_PHAM_DIR, out_filename)
    os.makedirs(BANK_DIR, exist_ok=True)
    doc.save(out_bank)
    shutil.copy2(out_bank, out_root)
    print(f"  + Đã lưu: {out_bank}")
    print(f"  + Đã sao lưu: {out_root}")
    return out_bank, out_root


def main():
    print("Đang đọc file nguồn Ngân hàng Hóa 12 – Chương 5...")
    src_doc = docx.Document(SRC_DOCX)
    pool = extract_clean_c5_p1_pool(src_doc)
    print(f"Tổng số câu P1 sạch, không trùng lặp: {len(pool)}")

    set1, set2 = split_into_two_balanced_sets(pool)
    for idx, (s, fname) in enumerate([(set1, OUT_FILES[0]), (set2, OUT_FILES[1])], 1):
        tp = Counter(q["topic"] for q in s)
        lv = Counter(q["level"] for q in s)
        ans_dist = Counter(q["answer"] for q in s)
        print(f"\n--- Đang xuất Đề {idx:02d} ({len(s)} câu) ---")
        print(f"  Chủ đề: {dict(tp)} | Mức độ: {dict(lv)} | Phân bố ĐA: {dict(sorted(ans_dist.items()))}")
        write_azota_file(s, fname)

    print("\n=== HOÀN TẤT XUẤT 2 FILE AZOTA CHƯƠNG 5 (MỖI FILE 100 CÂU 4 LỰA CHỌN, 0% TRÙNG LẶP) ===")


if __name__ == "__main__":
    main()
