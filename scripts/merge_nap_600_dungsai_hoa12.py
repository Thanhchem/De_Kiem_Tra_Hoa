# -*- coding: utf-8 -*-
"""
Tổng hợp, đối khớp đáp án, lọc trùng lặp và bổ sung bộ:
"600 Câu Trắc Nghiệm Đúng Sai - Full 8 Chương Lớp 12 Có Đáp Án Chi Tiết (Thầy Nguyễn Anh Phong)"
vào Kho Ngân hàng câu hỏi Hóa học 12 (Chương 1 -> Chương 8):
1. Lưu bản trích xuất đầy đủ: San_Pham/Ngan_Hang_Hoa_12/NAP_600_DungSai_Hoa12_Extracted.json
2. Lưu báo cáo lọc trùng: San_Pham/Ngan_Hang_Hoa_12/NAP_600_Dedup_Report.json
3. Cập nhật CSDL JSON: San_Pham/Ngan_Hang_Hoa_12/Ngan_Hang_Hoa_12_Tron_Bo_9_Chuong.json
4. Cập nhật đồng bộ 16 file Word Ngân hàng Chương 1 -> Chương 8 (_HocSinh.docx & _GiaoVien.docx)
   tại cả San_Pham/Ngan_Hang_Hoa_12/ và San_Pham/ theo đúng chuẩn "FORM ĐỀ KIỂM TRA".
"""

import os
import re
import sys
import json
from difflib import SequenceMatcher
from PIL import Image
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generate_5_de_gk1_hoa12 import (
    add_data_table_to_doc, COLOR_PRIMARY, COLOR_CORRECT,
    COLOR_SOLUTION, COLOR_TAG, COLOR_HF_RED
)
from build_ngan_hang_hoa12_c123 import (
    LEVEL_NAMES, setup_page_and_hf, insert_matrix_summary_at_top,
    classify_p2_item_level, classify_p2_overall_level
)
from build_ngan_hang_hoa12_full import ALL_CHAPTERS

EXTRACTED_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\573787d3-1964-4d1a-8925-5d1bb9636b6f\scratch\extracted"
IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_nap_hoa12"
BANK_DIR = r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12"
OUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
BANK_JSON = os.path.join(BANK_DIR, "Ngan_Hang_Hoa_12_Tron_Bo_9_Chuong.json")
BUNDLE_JSON = os.path.join(BANK_DIR, "NAP_600_DungSai_Hoa12_Extracted.json")
DEDUP_REPORT_JSON = os.path.join(BANK_DIR, "NAP_600_Dedup_Report.json")

SOURCE_TAG = "[NAP – 600 Đúng/Sai]"
NAP_SECTION_MARKER = "PHẦN BỔ SUNG TRẮC NGHIỆM ĐÚNG / SAI – 600 CÂU HÓA 12 (THẦY NGUYỄN ANH PHONG – ĐÃ LỌC TRÙNG LẶP)"

LESSONS = [
    ("C1_B1",  "C1", ["C1_B1_Ester_Q1", "C1_B1_Ester_Q2", "C1_B1_Lipid_Q"], ["C1_B1_A1", "C1_B1_A2"], {"ESTER": "Ester", "LIPID": "Chất béo"}),
    ("C1_B2",  "C1", ["C1_B2_Q"], ["C1_B2_A"], {"MAIN": "Xà phòng và chất giặt rửa"}),
    ("C2_B4",  "C2", ["C2_B4_Q"], ["C2_B4_A"], {"MAIN": "Glucose – Fructose"}),
    ("C2_B5",  "C2", ["C2_B5_Q"], ["C2_B5_A"], {"MAIN": "Saccharose – Maltose"}),
    ("C2_B6",  "C2", ["C2_B6_Q"], ["C2_B6_A"], {"MAIN": "Tinh bột – Cellulose"}),
    ("C3_B8",  "C3", ["C3_B8_Q1", "C3_B8_Q2"], ["C3_B8_A"], {"MAIN": "Amine"}),
    ("C3_B9",  "C3", ["C3_B9_AA_Q1", "C3_B9_AA_Q2", "C3_B9_Pep_Q"], ["C3_B9_A"], {"AMINO ACID": "Amino acid", "PEPTIDE": "Peptide – Protein – Enzyme"}),
    ("C3_B10", "C3", ["C3_B10_Q"], ["C3_B10_A"], {"MAIN": "Peptide – Protein – Enzyme"}),
    ("C4_B12", "C4", ["C4_B12_Q"], ["C4_B12_A"], {"MAIN": "Đại cương về Polymer"}),
    ("C4_B13", "C4", ["C4_B13_Q1", "C4_B13_Q2"], ["C4_B13_A"], {"MAIN": "Vật liệu Polymer"}),
    ("C5_B15", "C5", ["C5_B15_Q1", "C5_B15_Q2"], ["C5_B15_A"], {"MAIN": "Pin điện"}),
    ("C5_B16", "C5", ["C5_B16_Q"], ["C5_B16_A"], {"MAIN": "Điện phân"}),
    ("C6_B18", "C6", ["C6_B18_Q"], ["C6_B18_A"], {"MAIN": "Cấu tạo và tính chất vật lí của kim loại"}),
    ("C6_B19", "C6", ["C6_B19_Q"], ["C6_B19_A"], {"MAIN": "Tính chất hóa học và phương pháp tách kim loại"}),
    ("C6_B20", "C6", ["C6_B20_Q"], ["C6_B20_A"], {"MAIN": "Tính chất hóa học và phương pháp tách kim loại"}),
    ("C6_B21", "C6", ["C6_B21_Q"], ["C6_B21_A"], {"MAIN": "Hợp kim và ăn mòn kim loại"}),
    ("C7_B24", "C7", ["C7_B24_Q1", "C7_B24_Q2"], ["C7_B24_A"], {"MAIN": "Nguyên tố nhóm IA"}),
    ("C7_B25", "C7", ["C7_B25_Q1", "C7_B25_Q2"], ["C7_B25_A"], {"MAIN": "Nguyên tố nhóm IIA"}),
    ("C8_B27", "C8", ["C8_B27_Q"], ["C8_B27_A"], {"MAIN": "Kim loại chuyển tiếp dãy thứ nhất"}),
    ("C8_B28", "C8", ["C8_B28_Q"], ["C8_B28_A"], {"MAIN": "Phức chất"}),
    ("C8_B29", "C8", ["C8_B29_Q"], ["C8_B29_A"], {"MAIN": "Phức chất"}),
]

CHEM_ELEMENTS = (
    "He|Li|Be|Ne|Na|Mg|Al|Si|Cl|Ar|Ca|Sc|Ti|Cr|Mn|Fe|Co|Ni|Cu|Zn|Ga|Ge|As|Se|Br|Kr|"
    "Rb|Sr|Zr|Nb|Mo|Tc|Ru|Rh|Pd|Ag|Cd|In|Sn|Sb|Te|Xe|Cs|Ba|La|Ce|Pr|Nd|Pm|Sm|Eu|Gd|"
    "Tb|Dy|Ho|Er|Tm|Yb|Lu|Hf|Ta|Re|Os|Ir|Pt|Au|Hg|Tl|Pb|Bi|Po|At|Rn|Fr|Ra|Ac|Th|Pa|"
    "H|B|C|N|O|F|P|S|K|V|Y|I|W|U|M|R"
)


def add_chem_runs_v2(p, text, bold=False, italic=False, underline=False, color=None, size=11.5):
    """In văn bản Word kèm xử lý chuẩn chỉ số dưới/trên cho công thức hóa học, ion và phức chất."""
    if not text:
        return
    s = str(text)
    # Normalize Unicode sub/sup into ASCII + markers first so rendering is 100% uniform in Times New Roman
    uni_sub = str.maketrans("₀₁₂₃₄₅₆₇₈₉", "0123456789")
    s = s.translate(uni_sub)
    s = re.sub(r'([⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)', lambda m: "^" + m.group(1).translate(str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻", "0123456789+-")) + "^", s)

    # Units & common superscripts
    s = re.sub(r'(\d+)\s*oC\b', r'\1°C', s)
    s = re.sub(r'\bcm-1\b', r'cm^-1^', s)
    s = re.sub(r'\bg\.mL-1\b', r'g.mL^-1^', s)
    s = re.sub(r'\bg/cm3\b', r'g/cm^3^', s)
    s = re.sub(r'\b(mol|kJ|J)\.(L|mol)-1\b', r'\1.\2^-1^', s)

    # Complex ions like [Fe(OH2)5(SCN)]2+, [PtCl4]2-, [Co(NH3)6]3+, [Cu(H2O)6]2+
    s = re.sub(r'(\])(\d*[+-])(?![\w\^])', r'\1^\2^', s)
    # Polyatomic ions with explicit charge not already marked with ^...^
    s = re.sub(r'(?<!\^)\b(SO4|CO3|C2O4|CrO4|Cr2O7|HPO4|SiO3|S2O3|ZnO2|AlO2|Be\(OH\)4)2-(?!\^)', r'\1^2-^', s)
    s = re.sub(r'(?<!\^)\b(PO4)3-(?!\^)', r'\1^3-^', s)
    s = re.sub(r'(?<!\^)\b(OH|Cl|Br|NO3|NO2|HCO3|HSO4|H2PO4|ClO|ClO3|MnO4|SCN|CN|CH3COO|HCOO|C6H5O|Be\(OH\)3)-(?![\w\^])', r'\1^-^', s)
    s = re.sub(r'(?<!\^)\b(F|I)-(?![\w\^])', r'\1^-^', s)
    # Metal / simple cations
    s = re.sub(r'(?<!\^)\b(Ca|Mg|Cu|Fe|Zn|Ba|Be|Sr|Ni|Co|Mn|Cr|Pb|Sn|Hg|Cd|Pt|M|R)2\+(?!\^)', r'\1^2+^', s)
    s = re.sub(r'(?<!\^)\b(Fe|Al|Cr|Co|Au|Ti|Sc|V|M)3\+(?!\^)', r'\1^3+^', s)
    s = re.sub(r'(?<!\^)\b(Mn|Cr|Ti|V)4\+(?!\^)', r'\1^4+^', s)
    s = re.sub(r'(?<!\^)\b(Na|K|Li|Ag|Cu|H|NH4|H3O|M)\+(?!\^)', r'\1^+^', s)
    # Protect already marked ^...^ and ~...~ before subscripting
    protected = []
    def protect(m):
        protected.append(m.group(0))
        return f"\x00P{len(protected)-1}\x00"
    s = re.sub(r'\^[^\^]+\^|\~[^\~]+\~', protect, s)

    # Chemical subscripts: closing bracket/paren + digits or element letter + digits inside formula tokens
    # Avoid subscripting hyphenated names like nylon-6,6 / omega-3 / butan-1-ol / 1,4- / vitamin C
    def fmt_token(tok):
        if "\x00P" in tok:
            # Handle tokens that have protected charge at end like SO4\x00P0\x00 or [Fe(OH2)5]\x00P0\x00
            parts = re.split(r'(\x00P\d+\x00)', tok)
            return "".join(pt if pt.startswith("\x00P") else fmt_token(pt) for pt in parts)
        # Skip pure Vietnamese/English non-formula words like B12, C6 (if standalone?), nylon-6, omega-3, 1,2-
        low = tok.lower()
        if any(w in low for w in ("nylon", "nilon", "omega", "vitamin", "bài", "câu", "bước", "hình", "bảng", "mục", "phần", "lần", "đề", "nhóm")):
            return tok
        # General algebraic formula CnH2n+2, CnH2nO2, CnH2n-2O2, Cn(H2O)m
        if re.match(r'^C[nx]H[0-9nm\+\-]*O?[0-9]*$', tok) or tok.startswith("Cn(H2O)m"):
            t = re.sub(r'C([nx])', r'C~\1~', tok)
            t = re.sub(r'H(2[nx][\+\-]\d+|2[nx]|[my])', r'H~\1~', t)
            t = re.sub(r'([A-Z\)\]])(\d+|m|n)(?=[A-Z\(\[\)\]\~]|$)', r'\1~\2~', t)
            return t
        # Check if token looks like a chemical formula (contains uppercase Element followed by digit or ) followed by digit/n)
        if re.search(r'(?:[A-Z][a-z]?|\)|\])\d+', tok) or re.search(r'(?:\)|\])n\b', tok):
            # Avoid matching things like "A1", "X2", "Y1" only? Wait: X1, X2, E1 are variables in schemes - subscripting X2 -> X~2~ is actually great!
            # Avoid matching "1-ol", "2-ene", "1,4-..." where digit is preceded by '-'
            t = tok
            for _ in range(4):
                t = re.sub(r'(?<![\-\d])([A-Za-z\)\]])(\d+)(?=[A-Za-z\(\[\)\]\~=\-\+\.,;:]|$)', r'\1~\2~', t)
            t = re.sub(r'(\)|\])n\b', r'\1~n~', t)
            return t
        return tok

    # Split by whitespace and punctuation outside formulas
    chunks = re.split(r'(\s+)', s)
    s = "".join(ch if ch.isspace() else fmt_token(ch) for ch in chunks)

    # Restore protected
    for idx, val in enumerate(protected):
        s = s.replace(f"\x00P{idx}\x00", val)

    # Emit runs
    tokens = re.split(r'(\~[^\~]+\~|\^[^\^]+\^)', s)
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
        if tok.startswith("~") and tok.endswith("~") and len(tok) > 2:
            r.text = tok[1:-1]
            r.font.subscript = True
        elif tok.startswith("^") and tok.endswith("^") and len(tok) > 2:
            r.text = tok[1:-1]
            r.font.superscript = True
        else:
            r.text = tok


def norm_sub(sub, lesson):
    s = (sub or "").upper().strip()
    if lesson == "C1_B1":
        return "LIPID" if ("LIPID" in s or "CHẤT BÉO" in s) else "ESTER"
    if lesson == "C3_B9":
        return "PEPTIDE" if "PEPTID" in s else "AMINO ACID"
    return "MAIN"


def norm_txt(s):
    if not s:
        return ""
    s = str(s).translate(str.maketrans("₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹−–—", "01234567890123456789---"))
    s = re.sub(r"\^([0-9\+\-]+)\^", r"\1", s)
    s = re.sub(r"~([0-9]+)~", r"\1", s)
    s = re.sub(r"^Câu\s+\d+[\.\:]?\s*", "", s, flags=re.I)
    s = re.sub(r"^\[[^\]]+\]\s*", "", s)
    s = re.sub(r"^[a-d][\)\.]\s*", "", s, flags=re.I)
    s = s.lower()
    s = re.sub(r"[\s\.,;:\-\(\)\[\]\'\"“”\?\!]+", " ", s).strip()
    return s


def full_p2_sig(stem_lines, p2_items):
    st = norm_txt(" ".join(stem_lines or []))
    its = [norm_txt((p2_items or {}).get(k, "")) for k in ("a", "b", "c", "d")]
    return st, its, (st + " | " + " | ".join(its)).strip()


def is_p2_dup(sig1, sig2):
    st1, its1, full1 = sig1
    st2, its2, full2 = sig2
    if full1 == full2:
        return True, 1.0, "exact"
    r_full = SequenceMatcher(None, full1, full2).ratio()
    if r_full >= 0.82:
        return True, r_full, "full"
    matched_stmts = 0
    for s1 in its1:
        if len(s1) < 10:
            continue
        for s2 in its2:
            if len(s2) < 10:
                continue
            if s1 == s2 or SequenceMatcher(None, s1, s2).ratio() >= 0.85:
                matched_stmts += 1
                break
    if matched_stmts >= 3:
        return True, matched_stmts / 4.0, f"stmts={matched_stmts}/4"
    it_full1 = " ".join(sorted(its1))
    it_full2 = " ".join(sorted(its2))
    r_it = SequenceMatcher(None, it_full1, it_full2).ratio()
    if r_it >= 0.84:
        return True, r_it, "items"
    return False, max(r_full, r_it), ""


def load_all_extracted_nap():
    """Đọc toàn bộ 52 file JSON trích xuất (hoặc bundle JSON) và đối khớp câu hỏi – đáp án 1-1."""
    records = []
    if os.path.isdir(EXTRACTED_DIR) and len(os.listdir(EXTRACTED_DIR)) >= 52:
        for lesson, chap, qcs, acs, topic_map in LESSONS:
            q_map = {}
            for c in qcs:
                with open(os.path.join(EXTRACTED_DIR, f"{c}.json"), encoding="utf-8") as f:
                    for item in json.load(f):
                        sub = norm_sub(item.get("subsection"), lesson)
                        q_map[(sub, int(item["q_num"]))] = item
            a_map = {}
            for c in acs:
                with open(os.path.join(EXTRACTED_DIR, f"{c}.json"), encoding="utf-8") as f:
                    for item in json.load(f):
                        sub = norm_sub(item.get("subsection"), lesson)
                        a_map[(sub, int(item["q_num"]))] = item

            for (sub, qn), qitem in sorted(q_map.items()):
                aitem = a_map.get((sub, qn))
                topic = topic_map.get(sub, list(topic_map.values())[0])
                fig_key = f"{lesson}_{sub}_Q{qn}"
                safe_name = re.sub(r"[^A-Za-z0-9_]+", "_", fig_key) + ".png"
                fig_path = os.path.join(IMG_DIR, safe_name)
                img_paths = [fig_path] if (qitem.get("has_figure") and os.path.exists(fig_path)) else []

                ans_dict = (aitem or {}).get("ans", {})
                ans_str = ""
                if all(k in ans_dict for k in ("a", "b", "c", "d")):
                    ans_str = " - ".join(f"{k}:{ans_dict[k]}" for k in ("a", "b", "c", "d"))

                records.append({
                    "chap": chap,
                    "lesson": lesson,
                    "sub": sub,
                    "orig_q_num": qn,
                    "fig_key": fig_key,
                    "topic": topic,
                    "stem_lines": [s.strip() for s in (qitem.get("stem_lines") or []) if str(s).strip()],
                    "p2_items": {k: str((qitem.get("p2_items") or {}).get(k, "")).strip() for k in ("a", "b", "c", "d")},
                    "tables": qitem.get("tables") or [],
                    "image_paths": img_paths,
                    "answer": ans_str,
                    "solution": str((aitem or {}).get("solution", "")).strip(),
                })
        with open(BUNDLE_JSON, "w", encoding="utf-8") as f:
            json.dump(records, f, ensure_ascii=False, indent=2)
        print(f"Saved bundled NAP extracted dataset ({len(records)} questions) -> {BUNDLE_JSON}")
    else:
        with open(BUNDLE_JSON, encoding="utf-8") as f:
            records = json.load(f)
        print(f"Loaded bundled NAP extracted dataset ({len(records)} questions) from {BUNDLE_JSON}")
    return records


def add_p2_solution_block(doc, q):
    """Hiển thị khối lời giải chi tiết không dùng bảng theo chuẩn FORM ĐỀ KIỂM TRA."""
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.left_indent = Cm(0.5)
    p_hdr.paragraph_format.space_before = Pt(3)
    p_hdr.paragraph_format.space_after = Pt(1.5)
    r_h = p_hdr.add_run("Hướng dẫn giải:")
    r_h.bold = True
    r_h.font.name = "Times New Roman"
    r_h.font.size = Pt(11)
    r_h.font.color.rgb = COLOR_SOLUTION
    if q.get("answer"):
        r_a = p_hdr.add_run(f"  [{q['answer']}]")
        r_a.bold = True
        r_a.font.name = "Times New Roman"
        r_a.font.size = Pt(10.5)
        r_a.font.color.rgb = COLOR_CORRECT

    sol = (q.get("solution") or "").strip()
    if sol:
        for line in sol.split("\n"):
            ln = line.strip()
            if not ln:
                continue
            p_s = doc.add_paragraph()
            p_s.paragraph_format.left_indent = Cm(0.7)
            p_s.paragraph_format.space_before = Pt(0.5)
            p_s.paragraph_format.space_after = Pt(1)
            add_chem_runs_v2(p_s, ln, size=10.5)


def update_chapter_word_files(chap_num, all_questions, new_nap_questions):
    """Mở file Word ngân hàng hiện hành của chương, cập nhật Bảng Ma trận đầu trang và nối thêm phần NAP."""
    info = ALL_CHAPTERS[chap_num]
    for is_teacher in (False, True):
        suffix = "GiaoVien" if is_teacher else "HocSinh"
        fname = f"{info['file_prefix']}_{suffix}.docx"
        bank_path = os.path.join(BANK_DIR, fname)
        out_path = os.path.join(OUT_DIR, fname)

        doc = docx.Document(bank_path)
        body = doc.element.body

        # 1) Remove old top header block + Matrix Summary Table (inserted by insert_matrix_summary_at_top)
        # First 3 paragraphs ("NGÂN HÀNG CÂU HỎI...", "PHÂN LOẠI...", "(BẢN ...)") + first table + optional blank para
        removed_tbl = False
        for el in list(body[:8]):
            tag = el.tag.split("}")[-1]
            if tag == "p":
                txt = "".join(el.itertext()).strip().upper()
                if (
                    txt.startswith("NGÂN HÀNG CÂU HỎI HÓA HỌC 12")
                    or txt.startswith("PHÂN LOẠI THEO DẠNG THỨC")
                    or txt.startswith("(BẢN HỌC SINH")
                    or txt.startswith("(BẢN GIÁO VIÊN")
                    or (removed_tbl and txt == "")
                ):
                    body.remove(el)
                    if removed_tbl and txt == "":
                        break
                elif removed_tbl:
                    break
            elif tag == "tbl" and not removed_tbl:
                # Confirm it's the matrix summary table
                t_txt = "".join(el.itertext())
                if "Chủ đề / Bài học" in t_txt or "TỔNG CỘNG TOÀN CHƯƠNG" in t_txt:
                    body.remove(el)
                    removed_tbl = True

        # 2) Remove previous NAP section if re-running, plus trailing HẾT line
        nap_start_idx = None
        children = list(body)
        for idx, el in enumerate(children):
            if el.tag.split("}")[-1] == "p":
                txt = "".join(el.itertext()).strip()
                if "THẦY NGUYỄN ANH PHONG" in txt.upper() and "BỔ SUNG" in txt.upper():
                    nap_start_idx = idx
                    break
        if nap_start_idx is not None:
            for el in children[nap_start_idx:]:
                if el.tag.split("}")[-1] != "sectPr":
                    body.remove(el)

        # Remove trailing HẾT paragraph if present
        for p in list(doc.paragraphs[-5:]):
            t_up = p.text.strip().upper()
            if "HẾT" in t_up and len(t_up) < 25:
                p._element.getparent().remove(p._element)

        # 3) Append NAP section
        p_sec = doc.add_paragraph()
        p_sec.paragraph_format.space_before = Pt(12)
        p_sec.paragraph_format.space_after = Pt(4)
        r_sec = p_sec.add_run(NAP_SECTION_MARKER)
        r_sec.bold = True
        r_sec.font.name = "Times New Roman"
        r_sec.font.size = Pt(12.5)
        r_sec.font.color.rgb = COLOR_HF_RED

        cur_topic = None
        for q in new_nap_questions:
            if q["topic"] != cur_topic:
                cur_topic = q["topic"]
                p_tp = doc.add_paragraph()
                p_tp.paragraph_format.space_before = Pt(8)
                p_tp.paragraph_format.space_after = Pt(3)
                r_tp = p_tp.add_run(f"CHỦ ĐỀ: {cur_topic.upper()}")
                r_tp.bold = True
                r_tp.font.name = "Times New Roman"
                r_tp.font.size = Pt(11.5)
                r_tp.font.color.rgb = COLOR_PRIMARY

            p_q = doc.add_paragraph()
            p_q.paragraph_format.space_before = Pt(5)
            p_q.paragraph_format.space_after = Pt(2)
            r_qn = p_q.add_run(f"Câu {q['q_num']}. ")
            r_qn.bold = True
            r_qn.font.name = "Times New Roman"
            r_qn.font.size = Pt(11.5)
            r_qn.font.color.rgb = COLOR_PRIMARY

            lv_name = LEVEL_NAMES.get(q["level"], "Hiểu")
            ans_str = f" | ĐA: {q['answer']}" if (is_teacher and q.get("answer")) else ""
            r_tag = p_q.add_run(f"[{q['id']} | {lv_name} – {q['topic']}{ans_str}] ")
            r_tag.bold = True
            r_tag.font.name = "Times New Roman"
            r_tag.font.size = Pt(10.5)
            r_tag.font.color.rgb = COLOR_TAG

            if q["stem_lines"]:
                add_chem_runs_v2(p_q, q["stem_lines"][0], size=11.5)
                for extra_ln in q["stem_lines"][1:]:
                    p_ex = doc.add_paragraph()
                    p_ex.paragraph_format.space_before = Pt(1)
                    p_ex.paragraph_format.space_after = Pt(1)
                    add_chem_runs_v2(p_ex, extra_ln, size=11.5)

            for img_p in q.get("image_paths", []):
                if os.path.exists(img_p):
                    with Image.open(img_p) as im:
                        iw, ih = im.size
                    # Smart proportional width at 200 DPI (~78.7 px/cm), capped nicely for A4
                    w_cm = min(13.5, max(3.2, iw / 95.0))
                    if ih > 0 and (ih / iw) * w_cm > 8.5:
                        w_cm = 8.5 * (iw / ih)
                    p_img = doc.add_paragraph()
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.space_before = Pt(2)
                    p_img.paragraph_format.space_after = Pt(2)
                    p_img.add_run().add_picture(img_p, width=Cm(w_cm))

            for tbl_d in q.get("tables", []):
                if tbl_d:
                    add_data_table_to_doc(doc, tbl_d)

            ans_map = {}
            for part_ans in (q.get("answer") or "").split("-"):
                if ":" in part_ans:
                    k_a, v_a = part_ans.strip().split(":", 1)
                    ans_map[k_a.strip()] = v_a.strip()

            for key in ("a", "b", "c", "d"):
                stmt_txt = q.get("p2_items", {}).get(key, "")
                p_it = doc.add_paragraph()
                p_it.paragraph_format.left_indent = Cm(0.4)
                p_it.paragraph_format.space_before = Pt(1)
                p_it.paragraph_format.space_after = Pt(1.5)
                r_k = p_it.add_run(f"{key}) ")
                r_k.bold = True
                r_k.font.name = "Times New Roman"
                r_k.font.size = Pt(11.5)
                il_lv = q.get("item_levels", {}).get(key, "TH")
                r_mt = p_it.add_run(f"[{LEVEL_NAMES.get(il_lv, 'Hiểu')}] ")
                r_mt.bold = True
                r_mt.font.name = "Times New Roman"
                r_mt.font.size = Pt(10.5)
                r_mt.font.color.rgb = COLOR_SOLUTION
                add_chem_runs_v2(p_it, stmt_txt, size=11.5)
                if is_teacher and key in ans_map:
                    ds_val = "Đúng" if ans_map[key] == "Đ" else "Sai"
                    r_ds = p_it.add_run(f"   → [{ds_val}]")
                    r_ds.bold = True
                    r_ds.font.name = "Times New Roman"
                    r_ds.font.size = Pt(11)
                    r_ds.font.color.rgb = COLOR_CORRECT

            if is_teacher:
                add_p2_solution_block(doc, q)

        # 4) Re-insert updated Matrix Summary Table + Header/Footer
        setup_page_and_hf(doc)
        insert_matrix_summary_at_top(doc, info, all_questions, is_teacher=is_teacher)

        doc.save(bank_path)
        doc.save(out_path)
        print(f"  + Saved C{chap_num} {suffix}: {fname} (total={len(all_questions)} qs)")


def main():
    nap_records = load_all_extracted_nap()

    with open(BANK_JSON, "r", encoding="utf-8") as f:
        bank = json.load(f)

    dedup_report = {"summary": {}, "duplicates": [], "incomplete": []}
    total_before = 0
    total_after = 0
    total_added = 0
    total_dup_bank = 0
    total_dup_self = 0
    total_incomplete = 0

    for chap_num in range(1, 9):
        ckey = f"C{chap_num}"
        # Idempotent baseline: remove any previous NAP entries before merging
        base_qs = [q for q in bank[ckey]["questions"] if q.get("source_tag") != SOURCE_TAG]
        before_cnt = len(base_qs)
        before_p2 = sum(1 for q in base_qs if q.get("part") == "P2")
        total_before += before_cnt

        existing_p2_sigs = [
            (q["id"], full_p2_sig(q.get("stem_lines"), q.get("p2_items")))
            for q in base_qs if q.get("part") == "P2"
        ]

        chap_nap = [r for r in nap_records if r["chap"] == ckey]
        seen_new_by_topic = {}
        new_unique = []
        c_dup_bank = 0
        c_dup_self = 0
        c_inc = 0

        for r in chap_nap:
            if any(not r["p2_items"].get(k, "").strip() for k in ("a", "b", "c", "d")) or not r["answer"]:
                c_inc += 1
                total_incomplete += 1
                dedup_report["incomplete"].append({
                    "chap": ckey, "lesson": r["lesson"], "orig_q_num": r["orig_q_num"],
                    "reason": "Thiếu phát biểu (lỗi in ấn trong file PDF gốc)"
                })
                continue

            sig = full_p2_sig(r["stem_lines"], r["p2_items"])
            is_dup = False
            for eid, esig in existing_p2_sigs:
                d, ratio, why = is_p2_dup(sig, esig)
                if d:
                    is_dup = True
                    c_dup_bank += 1
                    total_dup_bank += 1
                    dedup_report["duplicates"].append({
                        "chap": ckey, "lesson": r["lesson"], "orig_q_num": r["orig_q_num"],
                        "type": "BANK", "matched_with": eid, "reason": f"{why} ({ratio:.2f})",
                        "stem": (r["stem_lines"] or [""])[0][:90]
                    })
                    break

            if not is_dup:
                topic_seen = seen_new_by_topic.setdefault(r["topic"], [])
                for nid, nsig in topic_seen:
                    d, ratio, why = is_p2_dup(sig, nsig)
                    if d:
                        is_dup = True
                        c_dup_self += 1
                        total_dup_self += 1
                        dedup_report["duplicates"].append({
                            "chap": ckey, "lesson": r["lesson"], "orig_q_num": r["orig_q_num"],
                            "type": "SELF", "matched_with": nid, "reason": f"{why} ({ratio:.2f})",
                            "stem": (r["stem_lines"] or [""])[0][:90]
                        })
                        break

            if not is_dup:
                seen_new_by_topic.setdefault(r["topic"], []).append((r["fig_key"], sig))
                new_unique.append(r)

        # Assign sequential q_num & IDs
        next_qnum = max((q.get("q_num", 0) for q in base_qs), default=0) + 1
        final_new_qs = []
        for r in new_unique:
            q_num = next_qnum
            next_qnum += 1
            item_levels = {k: classify_p2_item_level(r["p2_items"][k]) for k in ("a", "b", "c", "d")}
            full_text = " ".join(r["stem_lines"] + list(r["p2_items"].values()))
            lvl = classify_p2_overall_level(q_num, chap_num, full_text, item_levels)
            qid = f"{ckey}-P2-{lvl}-{q_num:03d}"
            opt_lines = [f"{k}) {r['p2_items'][k]}" for k in ("a", "b", "c", "d")]

            q_rec = {
                "seq_num": q_num,
                "q_num": q_num,
                "id": qid,
                "part": "P2",
                "level": lvl,
                "raw_topic": r["topic"],
                "topic": r["topic"],
                "source_tag": SOURCE_TAG,
                "stem_lines": r["stem_lines"],
                "opt_lines": opt_lines,
                "p2_items": r["p2_items"],
                "item_levels": item_levels,
                "answer": r["answer"],
                "solution": r["solution"],
                "image_paths": r["image_paths"],
                "tables": r["tables"],
            }
            final_new_qs.append(q_rec)

        all_chap_qs = base_qs + final_new_qs
        bank[ckey]["questions"] = all_chap_qs
        bank[ckey]["total_questions"] = len(all_chap_qs)

        after_cnt = len(all_chap_qs)
        after_p2 = before_p2 + len(final_new_qs)
        total_after += after_cnt
        total_added += len(final_new_qs)

        dedup_report["summary"][ckey] = {
            "before_total": before_cnt,
            "before_p2": before_p2,
            "nap_extracted": len(chap_nap),
            "incomplete_skipped": c_inc,
            "dup_with_bank": c_dup_bank,
            "dup_within_nap": c_dup_self,
            "added_unique": len(final_new_qs),
            "added_with_images": sum(1 for q in final_new_qs if q["image_paths"]),
            "after_total": after_cnt,
            "after_p2": after_p2,
        }

        print(
            f"{ckey}: {before_cnt} -> {after_cnt} (+{len(final_new_qs)} P2 mới | "
            f"lọc trùng kho: {c_dup_bank}, trùng nội bộ: {c_dup_self}, lỗi in: {c_inc})"
        )
        update_chapter_word_files(chap_num, all_chap_qs, final_new_qs)

    # Save updated bank JSON & dedup report
    with open(BANK_JSON, "w", encoding="utf-8") as f:
        json.dump(bank, f, ensure_ascii=False, indent=2)
    with open(DEDUP_REPORT_JSON, "w", encoding="utf-8") as f:
        json.dump(dedup_report, f, ensure_ascii=False, indent=2)

    c9_total = len(bank["C9"]["questions"])
    print("\n================ TỔNG KẾT CẬP NHẬT KHO ĐỀ HÓA 12 ================")
    print(f"Tổng trích xuất từ file PDF (NAP 600 Đúng/Sai): {len(nap_records)} câu")
    print(f"  - Bỏ qua câu lỗi in thiếu ý trong PDF gốc  : {total_incomplete} câu")
    print(f"  - Lọc trùng với Kho đề Hóa 12 hiện có      : {total_dup_bank} câu")
    print(f"  - Lọc trùng lặp nội bộ trong file NAP      : {total_dup_self} câu")
    print(f"  => BỔ SUNG MỚI HOÀN TOÀN                   : {total_added} câu Đúng/Sai")
    print(f"Tổng Kho đề Hóa 12 (C1-C8): {total_before} -> {total_after} câu")
    print(f"Tổng toàn bộ 9 chuyên đề (C1-C8 + CĐHT C9) : {total_before + c9_total} -> {total_after + c9_total} câu")
    print(f"Đã cập nhật JSON: {BANK_JSON}")
    print(f"Đã lưu báo cáo lọc trùng: {DEDUP_REPORT_JSON}")


if __name__ == "__main__":
    main()
