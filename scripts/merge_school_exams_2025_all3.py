# -*- coding: utf-8 -*-
"""
Phân loại Chương/Chủ đề (Hybrid TF-IDF + Luật Hóa học theo học kì), Lọc trùng lặp 2 lớp
và Cập nhật đồng bộ cả 3 Kho Ngân hàng câu hỏi Hóa học 10, 11, 12 từ bộ Đề thi các trường 2025-2026:
- Cập nhật 3 CSDL JSON:
  1. San_Pham/Ngan_Hang_Hoa_10/Ngan_Hang_Hoa_10_Tron_Bo.json
  2. San_Pham/Ngan_Hang_Hoa_11/Ngan_Hang_Hoa_11_Tron_Bo.json
  3. San_Pham/Ngan_Hang_Hoa_12/Ngan_Hang_Hoa_12_Tron_Bo_9_Chuong.json
- Cập nhật toàn bộ 42 file Word Ngân hàng chương (_HocSinh.docx & _GiaoVien.docx) chuẩn FORM ĐỀ KIỂM TRA.
- Lưu 3 báo cáo lọc trùng chi tiết (De_Truong_2025_Dedup_Report_H10/11/12.json).
"""

import os
import re
import sys
import json
import math
import time
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from PIL import Image
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generate_5_de_gk1_hoa12 import (
    add_data_table_to_doc, COLOR_PRIMARY, COLOR_CORRECT,
    COLOR_SOLUTION, COLOR_TAG, COLOR_HF_RED
)
from build_ngan_hang_hoa12_c123 import (
    LEVEL_NAMES, setup_page_and_hf, classify_p2_item_level
)
from merge_nap_600_dungsai_hoa12 import add_chem_runs_v2

PARSED_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\573787d3-1964-4d1a-8925-5d1bb9636b6f\scratch\parsed_2025"
OUT_ROOT = r"c:\Antigravity_Thanh\San_Pham"

BATCH_TAG = "DE_TRUONG_2025_2026"
SEC_MARKER = "PHẦN BỔ SUNG ĐỀ THI CÁC TRƯỜNG NĂM HỌC 2025 – 2026 (ĐÃ LỌC TRÙNG LẶP)"

BANK_CONFIG = {
    10: {
        "json": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_10\Ngan_Hang_Hoa_10_Tron_Bo.json",
        "dir": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_10",
        "report": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_10\De_Truong_2025_Dedup_Report_H10.json",
        "chapters": {
            "C1": ("CHƯƠNG 1: CẤU TẠO NGUYÊN TỬ", "Ngan_Hang_Hoa_10_Chuong_1_Cau_Tao_Nguyen_Tu"),
            "C2": ("CHƯƠNG 2: BẢNG TUẦN HOÀN CÁC NGUYÊN TỐ HÓA HỌC VÀ ĐỊNH LUẬT TUẦN HOÀN", "Ngan_Hang_Hoa_10_Chuong_2_Bang_Tuan_Hoan"),
            "C3": ("CHƯƠNG 3: LIÊN KẾT HÓA HỌC", "Ngan_Hang_Hoa_10_Chuong_3_Lien_Ket_Hoa_Hoc"),
            "C4": ("CHƯƠNG 4: PHẢN ỨNG OXI HÓA – KHỬ", "Ngan_Hang_Hoa_10_Chuong_4_Phan_Ung_Oxi_Hoa_Khu"),
            "C5": ("CHƯƠNG 5: NĂNG LƯỢNG HÓA HỌC", "Ngan_Hang_Hoa_10_Chuong_5_Nang_Luong_Hoa_Hoc"),
            "C6": ("CHƯƠNG 6: TỐC ĐỘ PHẢN ỨNG HÓA HỌC", "Ngan_Hang_Hoa_10_Chuong_6_Toc_Do_Phan_Ung"),
            "C7": ("CHƯƠNG 7: NGUYÊN TỐ NHÓM HALOGEN", "Ngan_Hang_Hoa_10_Chuong_7_Halogen"),
        },
        "term_chapters": {
            "GK1": ["C1", "C2", "C3"],
            "CK1": ["C1", "C2", "C3", "C4"],
            "GK2": ["C4", "C5", "C6"],
            "CK2": ["C4", "C5", "C6", "C7"],
        },
        "kw_rules": {
            "C1": ["orbital", "đồng vị", "hạt nhân", "proton", "neutron", "số khối", "phân lớp", "lớp k", "lớp l", "lớp m", "cấu hình electron", "nguyên tử khối trung bình", "mô hình nguyên tử", "rutherford", "đám mây electron", "kí hiệu nguyên tử", "electron độc thân", "đối tượng nghiên cứu"],
            "C2": ["bảng tuần hoàn", "chu kì", "nhóm a", "nhóm b", "độ âm điện", "bán kính nguyên tử", "tính kim loại", "tính phi kim", "oxide cao nhất", "hydroxide", "định luật tuần hoàn", "nguyên tố s", "nguyên tố p", "nguyên tố d", "nguyên tố f", "khí hiếm"],
            "C3": ["octet", "bát tử", "liên kết ion", "liên kết cộng hóa trị", "liên kết cộng hoá trị", "cộng hóa trị", "cặp electron chung", "liên kết hydrogen", "van der waals", "tương tác van", "xen phủ", "sigma", "liên kết pi", "công thức lewis", "tinh thể ion", "phân cực", "không phân cực", "năng lượng liên kết"],
            "C4": ["số oxi hóa", "số oxi hoá", "oxi hóa - khử", "oxi hoá - khử", "oxi hóa – khử", "oxi hoá – khử", "chất khử", "chất oxi hóa", "chất oxi hoá", "sự oxi hóa", "sự oxi hoá", "sự khử", "thăng bằng electron", "nhường electron", "nhận electron"],
            "C5": ["enthalpy", "tỏa nhiệt", "toả nhiệt", "thu nhiệt", "nhiệt tạo thành", "biến thiên enthalpy", "Δh", "δh", "kj", "nhiệt phản ứng", "năng lượng liên kết", "điều kiện chuẩn", "phản ứng tỏa", "phản ứng thu"],
            "C6": ["tốc độ phản ứng", "tốc độ trung bình", "tốc độ tức thời", "xúc tác", "hằng số tốc độ", "định luật tác dụng khối lượng", "diện tích bề mặt", "hệ số nhiệt độ", "van't hoff", "vant hoff", "chất ức chế", "nhiệt độ tăng thêm 10"],
            "C7": ["halogen", "fluorine", "chlorine", "bromine", "iodine", "halide", "hydrohalic", "nước javel", "clorua vôi", "tẩy màu", "agno3", "kết tủa vàng", "kết tủa trắng", "hf", "hcl", "hbr", "hi", "cl2", "br2", "i2", "f2", "nhóm viia"],
        },
    },
    11: {
        "json": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_11\Ngan_Hang_Hoa_11_Tron_Bo.json",
        "dir": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_11",
        "report": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_11\De_Truong_2025_Dedup_Report_H11.json",
        "chapters": {
            "C1": ("CHƯƠNG 1: CÂN BẰNG HÓA HỌC", "Ngan_Hang_Hoa_11_Chuong_1_Can_Bang_Hoa_Hoc"),
            "C2": ("CHƯƠNG 2: NITROGEN – SULFUR", "Ngan_Hang_Hoa_11_Chuong_2_Nitrogen_Sulfur"),
            "C3": ("CHƯƠNG 3: ĐẠI CƯƠNG HÓA HỌC HỮU CƠ", "Ngan_Hang_Hoa_11_Chuong_3_Dai_Cuong_Hoa_Huu_Co"),
            "C4": ("CHƯƠNG 4: HYDROCARBON", "Ngan_Hang_Hoa_11_Chuong_4_Hydrocarbon"),
            "C5": ("CHƯƠNG 5: DẪN XUẤT HALOGEN – ALCOHOL – PHENOL", "Ngan_Hang_Hoa_11_Chuong_5_Dan_Xuat_Halogen_Alcohol_Phenol"),
            "C6": ("CHƯƠNG 6: HỢP CHẤT CARBONYL – CARBOXYLIC ACID", "Ngan_Hang_Hoa_11_Chuong_6_Hop_Chat_Carbonyl_Carboxylic_Acid"),
        },
        "term_chapters": {
            "GK1": ["C1", "C2"],
            "CK1": ["C1", "C2", "C3"],
            "GK2": ["C3", "C4", "C5"],
            "CK2": ["C4", "C5", "C6"],
        },
        "kw_rules": {
            "C1": ["cân bằng hóa học", "cân bằng hoá học", "thuận nghịch", "hằng số cân bằng", "kc", "le chatelier", "chuyển dịch cân bằng", "điện li", "chất điện li", "thuyết brønsted", "bronsted", "ph =", "giá trị ph", "chuẩn độ", "phenolphthalein", "môi trường acid", "môi trường base", "thủy phân ion"],
            "C2": ["nitrogen", "ammonia", "nh3", "ammonium", "nh4+", "phú dưỡng", "mưa acid", "nitric acid", "hno3", "muối nitrate", "sulfur", "lưu huỳnh", "so2", "so3", "sulfuric acid", "h2so4", "oleum", "muối sulfate", "quặng pyrite", "haber"],
            "C3": ["hợp chất hữu cơ", "hóa học hữu cơ", "hoá học hữu cơ", "chưng cất", "chiết", "kết tinh", "sắc kí", "sắc ký", "phổ hồng ngoại", "phổ ir", "phổ khối lượng", "phổ ms", "m/z", "công thức đơn giản nhất", "công thức phân tử", "đồng phân", "đồng đẳng", "nhóm chức", "thuyết cấu tạo"],
            "C4": ["hydrocarbon", "alkane", "methane", "ethane", "propane", "butane", "cracking", "reforming", "alkene", "ethylene", "propene", "đồng phân hình học", "cis-", "trans-", "markovnikov", "alkyne", "acetylene", "propyne", "arene", "benzene", "toluene", "styrene", "xylene", "naphthalene", "vòng benzene"],
            "C5": ["dẫn xuất halogen", "cfc", "chloroform", "alcohol", "ethanol", "methanol", "glycerol", "ethylene glycol", "bậc alcohol", "độ cồn", "phenol", "c6h5oh", "picric", "2,4,6-tribromophenol", "tách nước tạo alkene", "ether"],
            "C6": ["carbonyl", "aldehyde", "ketone", "methanal", "ethanal", "formalin", "fomon", "acetone", "thuốc thử tollens", "tráng bạc", "iodoform", "chi3", "carboxylic", "formic acid", "acetic acid", "propanoic acid", "oxalic acid", "ester hóa", "ester hoá", "giấm ăn"],
        },
    },
    12: {
        "json": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\Ngan_Hang_Hoa_12_Tron_Bo_9_Chuong.json",
        "dir": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12",
        "report": r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\De_Truong_2025_Dedup_Report_H12.json",
        "chapters": {
            "C1": ("CHƯƠNG 1: ESTER – LIPID", "Ngan_Hang_Hoa_12_Chuong_1_Ester_Lipid"),
            "C2": ("CHƯƠNG 2: CARBOHYDRATE", "Ngan_Hang_Hoa_12_Chuong_2_Carbohydrate"),
            "C3": ("CHƯƠNG 3: HỢP CHẤT CHỨA NITROGEN", "Ngan_Hang_Hoa_12_Chuong_3_Hop_Chat_Nitrogen"),
            "C4": ("CHƯƠNG 4: POLYMER", "Ngan_Hang_Hoa_12_Chuong_4_Polymer"),
            "C5": ("CHƯƠNG 5: PIN ĐIỆN VÀ ĐIỆN PHÂN", "Ngan_Hang_Hoa_12_Chuong_5_Pin_Dien_Dien_Phan"),
            "C6": ("CHƯƠNG 6: ĐẠI CƯƠNG VỀ KIM LOẠI", "Ngan_Hang_Hoa_12_Chuong_6_Dai_Cuong_Kim_Loai"),
            "C7": ("CHƯƠNG 7: NGUYÊN TỐ NHÓM IA VÀ NHÓM IIA", "Ngan_Hang_Hoa_12_Chuong_7_Nhom_IA_IIA"),
            "C8": ("CHƯƠNG 8: SƠ LƯỢC VỀ DÃY KIM LOẠI CHUYỂN TIẾP THỨ NHẤT VÀ PHỨC CHẤT", "Ngan_Hang_Hoa_12_Chuong_8_Kim_Loai_Chuyen_Tiep_Phuc_Chat"),
        },
        "term_chapters": {
            "GK1": ["C1", "C2", "C3"],
            "CK1": ["C1", "C2", "C3", "C4", "C5"],
            "GK2": ["C5", "C6", "C7"],
            "CK2": ["C5", "C6", "C7", "C8"],
        },
        "kw_rules": {
            "C1": ["ester", "este", "lipid", "chất béo", "triglyceride", "triolein", "tristearin", "tripalmitin", "trilinolein", "acid béo", "omega-3", "omega-6", "xà phòng", "chất giặt rửa", "xà phòng hóa", "xà phòng hoá", "palmitic", "stearic", "oleic", "linoleic", "acetate", "formate", "propionate", "isoamyl"],
            "C2": ["carbohydrate", "monosaccharide", "disaccharide", "polysaccharide", "glucose", "fructose", "saccharose", "maltose", "tinh bột", "amylose", "amylopectin", "cellulose", "hemiacetal", "hemiketal", "glycoside", "thuốc súng không khói"],
            "C3": ["amine", "methylamine", "ethylamine", "dimethylamine", "trimethylamine", "aniline", "amino acid", "glycine", "alanine", "valine", "lysine", "glutamic", "ion lưỡng cực", "điện di", "peptide", "dipeptide", "tripeptide", "tetrapeptide", "protein", "biuret", "đông tụ", "enzyme", "lòng trắng trứng"],
            "C4": ["polymer", "monomer", "trùng hợp", "trùng ngưng", "chất dẻo", "nhựa", "polyethylene", "pvc", "pp", "ps", "pmma", "thủy tinh hữu cơ", "tơ ", "nylon", "nilon", "capron", "visco", "nitron", "olon", "cao su", "buna", "isoprene", "lưu hóa", "keo dán", "composite", "nhiệt dẻo", "nhiệt rắn"],
            "C5": ["pin điện", "pin galvani", "galvani", "thế điện cực", "cặp oxi hóa", "cặp oxi hoá", "sức điện động", "cầu muối", "điện phân", "anode", "cathode", "faraday", "mạ điện", "tinh luyện đồng", "acquy", "pin nhiên liệu", "cực âm", "cực dương"],
            "C6": ["tinh thể kim loại", "liên kết kim loại", "tính dẻo", "dẫn điện", "dẫn nhiệt", "ánh kim", "tách kim loại", "nhiệt luyện", "thủy luyện", "thuỷ luyện", "điện phân nóng chảy", "quặng bauxite", "hematite", "hợp kim", "gang", "thép", "duralumin", "ăn mòn kim loại", "ăn mòn điện hóa", "ăn mòn điện hoá", "ăn mòn hóa học", "bảo vệ điện hóa"],
            "C7": ["nhóm ia", "kim loại kiềm", "lithium", "sodium", "potassium", "solvay", "nahco3", "na2co3", "soda", "baking soda", "xút", "nhóm iia", "kiềm thổ", "magnesium", "calcium", "barium", "beryllium", "nước cứng", "tính cứng tạm thời", "tính cứng vĩnh cửu", "thạch cao", "đá vôi", "vôi sống", "vôi tôi", "ngọn lửa"],
            "C8": ["chuyển tiếp", "dãy thứ nhất", "scandium", "titanium", "vanadium", "chromium", "manganese", "cobalt", "nickel", "phức chất", "phối tử", "nguyên tử trung tâm", "cầu nội", "cầu ngoại", "bát diện", "tứ diện", "vuông phẳng", "số phối trí", "liên kết cho - nhận", "màu của dung dịch", "chuẩn độ fe", "kmno4"],
        },
    },
}


def norm_txt(s):
    if not s:
        return ""
    s = str(s).translate(str.maketrans("₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹−–—", "01234567890123456789---"))
    s = re.sub(r"\^([0-9\+\-o°]+)\^", r"\1", s)
    s = re.sub(r"~([0-9nm]+)~", r"\1", s)
    s = re.sub(r"^C[âầ]u\s+\d+[\.\:\)]?\s*", "", s, flags=re.I)
    s = re.sub(r"^\[[^\]]+\]\s*", "", s)
    s = re.sub(r"^\([^\)]{1,18}\)\s*", "", s)
    s = re.sub(r"^[A-Da-d][\)\.]\s*", "", s)
    s = s.lower()
    s = re.sub(r"[\s\.,;:\-\(\)\[\]\'\"“”\?\!]+", " ", s).strip()
    return s


def tokenize(s):
    return [w for w in norm_txt(s).split() if len(w) >= 2]


def get_q_part(q):
    return q.get("part") or q.get("section") or "P1"


def get_q_stem_lines(q):
    if q.get("stem_lines"):
        return q["stem_lines"]
    if q.get("stem"):
        return [q["stem"]]
    return []


def get_q_p1_opts(q):
    if q.get("opt_lines"):
        res = []
        for ln in q["opt_lines"]:
            t = re.sub(r'^[A-D][\.\)]\s*', '', str(ln).strip())
            if t: res.append(t)
        return res
    if isinstance(q.get("options"), dict):
        return [str(q["options"].get(k, "")).strip() for k in ("A", "B", "C", "D") if q["options"].get(k)]
    return []


def get_q_p2_items(q):
    if isinstance(q.get("p2_items"), dict) and q["p2_items"]:
        return q["p2_items"]
    if isinstance(q.get("sub_items"), list) and q["sub_items"]:
        return {str(it.get("label", "")).lower(): str(it.get("text", "")) for it in q["sub_items"]}
    return {}


def q_full_text(q):
    parts = list(get_q_stem_lines(q))
    pt = get_q_part(q)
    if pt == "P1":
        parts.extend(get_q_p1_opts(q))
    elif pt == "P2":
        p2 = get_q_p2_items(q)
        parts.extend(p2.get(k, "") for k in ("a", "b", "c", "d"))
    return " ".join(str(x) for x in parts if x)


# ---------------- HYBRID TF-IDF + RULE CLASSIFIER ----------------

class GradeClassifier:
    def __init__(self, grade, bank, cfg):
        self.grade = grade
        self.cfg = cfg
        self.chap_topics = {}  # chap -> list of topics
        self.topic_docs = defaultdict(list)  # (chap, topic) -> list of token counters
        self.chap_docs = defaultdict(list)   # chap -> list of token counters
        self.df = Counter()
        self.n_docs = 0

        for ck in cfg["chapters"]:
            qs = bank[ck]["questions"]
            tps = sorted(set(q.get("topic", "") for q in qs if q.get("topic")))
            self.chap_topics[ck] = tps or [cfg["chapters"][ck][0]]
            for q in qs:
                toks = tokenize(q_full_text(q))
                if not toks:
                    continue
                self.n_docs += 1
                tf = Counter(toks)
                for w in tf:
                    self.df[w] += 1
                self.chap_docs[ck].append(tf)
                tp = q.get("topic") or self.chap_topics[ck][0]
                self.topic_docs[(ck, tp)].append(tf)

        self.idf = {w: math.log((self.n_docs + 1) / (df + 1)) + 1.0 for w, df in self.df.items()}
        self.chap_vecs = {ck: self._centroid(docs) for ck, docs in self.chap_docs.items()}
        self.topic_vecs = {k: self._centroid(docs) for k, docs in self.topic_docs.items()}

    def _centroid(self, docs):
        acc = Counter()
        for tf in docs:
            norm = math.sqrt(sum((c * self.idf.get(w, 1.0)) ** 2 for w, c in tf.items())) or 1.0
            for w, c in tf.items():
                acc[w] += (c * self.idf.get(w, 1.0)) / norm
        n = len(docs) or 1
        vec = {w: v / n for w, v in acc.items()}
        vnorm = math.sqrt(sum(v * v for v in vec.values())) or 1.0
        return {w: v / vnorm for w, v in vec.items()}

    def _cosine(self, q_vec, c_vec):
        return sum(v * c_vec.get(w, 0.0) for w, v in q_vec.items())

    def classify(self, q):
        full = q_full_text(q)
        low = full.lower()
        toks = tokenize(full)
        tf = Counter(toks)
        qnorm = math.sqrt(sum((c * self.idf.get(w, 1.0)) ** 2 for w, c in tf.items())) or 1.0
        q_vec = {w: (c * self.idf.get(w, 1.0)) / qnorm for w, c in tf.items()}

        term = q.get("term", "")
        eligible = self.cfg["term_chapters"].get(term, list(self.cfg["chapters"].keys()))

        best_ck = eligible[0]
        best_score = -1.0
        for ck in eligible:
            sim = self._cosine(q_vec, self.chap_vecs.get(ck, {}))
            # Keyword rule boost
            kw_hits = sum(1 for kw in self.cfg["kw_rules"].get(ck, []) if kw in low)
            score = sim + 0.14 * min(kw_hits, 4)
            if score > best_score:
                best_score = score
                best_ck = ck

        # Pick best topic within best_ck
        cand_topics = self.chap_topics[best_ck]
        best_tp = cand_topics[0]
        best_ts = -1.0
        for tp in cand_topics:
            ts = self._cosine(q_vec, self.topic_vecs.get((best_ck, tp), {}))
            # Boost if topic keywords appear directly
            tp_toks = [w for w in tokenize(tp) if len(w) >= 4 and w not in ("bài", "chương", "hóa", "học", "nguyên", "hợp", "chất", "tính")]
            if tp_toks:
                hits = sum(1 for w in tp_toks if w in low)
                ts += 0.08 * min(hits, 3)
            if ts > best_ts:
                best_ts = ts
                best_tp = tp

        return best_ck, best_tp


# ---------------- FAST 2-LAYER DEDUPLICATOR ----------------

class FastDedupIndex:
    """Fast inverted-token + exact-hash + SequenceMatcher deduplicator."""
    def __init__(self):
        self.records = []  # list of (part, qid, stem_norm, full_norm, items_norm, tok_set)
        self.exact_full = {}  # (part, full_norm) -> qid
        self.exact_stem_p3 = {}  # stem_norm -> qid
        self.inv = defaultdict(list)  # token -> list of record indices

    def _make_sig(self, part, stem_lines, p1_opts, p2_items):
        st = norm_txt(" ".join(stem_lines or []))
        if part == "P1":
            opts_n = sorted(norm_txt(o) for o in (p1_opts or []) if norm_txt(o))
            full = st + " | " + " | ".join(opts_n)
            items = opts_n
        elif part == "P2":
            its = [norm_txt((p2_items or {}).get(k, "")) for k in ("a", "b", "c", "d")]
            full = st + " | " + " | ".join(sorted(its))
            items = its
        else:
            full = st
            items = []
        toks = set(w for w in full.split() if len(w) >= 3)
        return st, full, items, toks

    def add(self, part, qid, stem_lines, p1_opts, p2_items):
        st, full, items, toks = self._make_sig(part, stem_lines, p1_opts, p2_items)
        idx = len(self.records)
        self.records.append((part, qid, st, full, items, toks))
        self.exact_full[(part, full)] = qid
        if part == "P3" and st:
            self.exact_stem_p3[st] = qid
        # Index rarest/informative tokens (limit to 25 per doc for speed)
        for tk in list(toks)[:30]:
            self.inv[(part, tk)].append(idx)

    def check_dup(self, part, stem_lines, p1_opts, p2_items):
        st, full, items, toks = self._make_sig(part, stem_lines, p1_opts, p2_items)
        if not st:
            return True, "EMPTY", 1.0
        if (part, full) in self.exact_full:
            return True, self.exact_full[(part, full)], 1.0
        if part == "P3" and st in self.exact_stem_p3:
            return True, self.exact_stem_p3[st], 1.0

        # Candidate retrieval via inverted token overlap
        cand_counts = Counter()
        for tk in toks:
            for ridx in self.inv.get((part, tk), ()):
                cand_counts[ridx] += 1
        if not cand_counts:
            return False, None, 0.0

        # Check top 12 candidates by Jaccard / overlap
        n_toks = len(toks) or 1
        top_cands = cand_counts.most_common(12)
        for ridx, ov in top_cands:
            _, eid, est, efull, eitems, etoks = self.records[ridx]
            jacc = ov / float(n_toks + len(etoks) - ov + 1e-9)
            if jacc < 0.38:
                continue
            r_full = SequenceMatcher(None, full, efull).ratio()
            if part == "P1":
                if r_full >= 0.84:
                    return True, eid, r_full
                if len(st) >= 38 and SequenceMatcher(None, st, est).ratio() >= 0.88:
                    # Verify at least 2 options overlap
                    opt_ov = sum(1 for o1 in items if any(o1 == o2 or SequenceMatcher(None, o1, o2).ratio() >= 0.85 for o2 in eitems))
                    if opt_ov >= 2:
                        return True, eid, r_full
            elif part == "P2":
                if r_full >= 0.82:
                    return True, eid, r_full
                m_cnt = 0
                for s1 in items:
                    if len(s1) < 10: continue
                    if any(s1 == s2 or SequenceMatcher(None, s1, s2).ratio() >= 0.85 for s2 in eitems if len(s2) >= 10):
                        m_cnt += 1
                if m_cnt >= 3:
                    return True, eid, m_cnt / 4.0
            else:
                if r_full >= 0.84:
                    return True, eid, r_full
        return False, None, 0.0


def classify_level_general(part, stem_full, sol_text, item_levels=None):
    low = (stem_full + " " + sol_text).lower()
    if part == "P2" and item_levels:
        vds = sum(1 for v in item_levels.values() if v == "VD")
        ths = sum(1 for v in item_levels.values() if v == "TH")
        if vds >= 1 or any(k in low for k in ["thí nghiệm", "bước 1:", "hiệu suất", "tấn", "tính ", "nồng độ"]):
            return "VD"
        if ths >= 2:
            return "TH"
        return "NB"
    if any(k in low for k in [
        "hiệu suất", "tấn", "bao nhiêu gam", "bao nhiêu ml", "bao nhiêu lít", "tính khối lượng",
        "thể tích", "nồng độ", "tỉ lệ phần trăm", "phần trăm khối lượng", "số phát biểu đúng",
        "có bao nhiêu chất", "có bao nhiêu phản ứng", "bước 1:", "giá trị của m", "giá trị của v",
        "giá trị của x", "tính biến thiên enthalpy", "ph của dung dịch", "nguyên tử khối trung bình"
    ]):
        return "VD" if (part == "P3" or any(k in low for k in ["hiệu suất", "tấn", "giá trị của", "m gam", "ml dung dịch", "bước 1:"])) else "TH"
    if any(k in low for k in ["phát biểu nào", "không đúng", "nhận định nào", "sắp xếp", "nhiệt độ sôi", "đồng phân", "thủy phân", "cân bằng", "phương trình", "phổ ms", "phổ ir", "sơ đồ"]):
        return "TH"
    return "NB"


# ---------------- WORD FORMATTING (NO TABLES FOR OPTIONS/SOLUTIONS) ----------------

def add_p1_options_no_table(doc, opt_lines, correct_ans, is_teacher):
    """Bố trí phương án A, B, C, D bằng đoạn văn bản + Tab stops chuẩn FORM ĐỀ KIỂM TRA (tuyệt đối không dùng bảng)."""
    opts = {}
    for ln in opt_lines:
        m = re.match(r'^([A-D])\.\s*(.*)', ln.strip())
        if m:
            opts[m.group(1)] = m.group(2).strip()
    max_len = max((len(v) for v in opts.values()), default=0)

    def add_opt_run(p, ltr, txt):
        is_c = (is_teacher and ltr == correct_ans)
        r_l = p.add_run(f"{ltr}. ")
        r_l.bold = True
        r_l.underline = is_c
        r_l.font.name = "Times New Roman"
        r_l.font.size = Pt(11.5)
        if is_c:
            r_l.font.color.rgb = COLOR_CORRECT
        add_chem_runs_v2(p, txt, bold=is_c, color=(COLOR_CORRECT if is_c else None), size=11.5)

    if max_len <= 16:
        # 1 line with 4 tab stops
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        for pos in (4.5, 9.0, 13.5):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(pos), WD_TAB_ALIGNMENT.LEFT)
        for idx, k in enumerate(("A", "B", "C", "D")):
            if idx > 0:
                p.add_run("\t")
            add_opt_run(p, k, opts.get(k, ""))
    elif max_len <= 38:
        # 2 lines x 2 columns using Tab stop at 9.0 cm
        for pair in (("A", "B"), ("C", "D")):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.4)
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
            add_opt_run(p, pair[0], opts.get(pair[0], ""))
            p.add_run("\t")
            add_opt_run(p, pair[1], opts.get(pair[1], ""))
    else:
        # 4 clean indented lines
        for k in ("A", "B", "C", "D"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.4)
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(1.5)
            add_opt_run(p, k, opts.get(k, ""))


def add_solution_paragraph_block(doc, q):
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.left_indent = Cm(0.5)
    p_hdr.paragraph_format.space_before = Pt(2)
    p_hdr.paragraph_format.space_after = Pt(1)
    r_h = p_hdr.add_run("Hướng dẫn giải:")
    r_h.bold = True
    r_h.font.name = "Times New Roman"
    r_h.font.size = Pt(11)
    r_h.font.color.rgb = COLOR_SOLUTION
    if q.get("answer"):
        r_a = p_hdr.add_run(f"  [Đáp án: {q['answer']}]")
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


def insert_matrix_table_generic(doc, grade, chap_name, topics_order, questions, is_teacher):
    """Chèn tiêu đề + Bảng Ma trận Thống kê tổng hợp vào đầu file Word chương."""
    first_el = doc.element.body[0]

    def add_p_top(text="", bold=False, italic=False, size=12, color_rgb=None, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = doc.add_paragraph()
        doc.element.body.insert(doc.element.body.index(first_el), p._element)
        p.alignment = align
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(3)
        if text:
            r = p.add_run(text)
            r.bold = bold
            r.italic = italic
            r.font.name = "Times New Roman"
            r.font.size = Pt(size)
            if color_rgb:
                r.font.color.rgb = color_rgb
        return p

    add_p_top(f"NGÂN HÀNG CÂU HỎI HÓA HỌC {grade} – {chap_name}", bold=True, size=14, color_rgb=COLOR_PRIMARY, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p_top("PHÂN LOẠI THEO CHỦ ĐỀ, DẠNG THỨC & MỨC ĐỘ NHẬN THỨC (BIẾT – HIỂU – VẬN DỤNG) PHỤC VỤ RA ĐỀ THEO MA TRẬN", bold=True, size=10.5, color_rgb=COLOR_SOLUTION, align=WD_ALIGN_PARAGRAPH.CENTER)
    ver_note = "(BẢN GIÁO VIÊN — CÓ ĐÁP ÁN, LỜI GIẢI CHI TIẾT & MÃ ĐỊNH DANH MA TRẬN)" if is_teacher else "(BẢN HỌC SINH — ĐỀ GỐC PHÂN LOẠI THEO MỨC ĐỘ NHẬN THỨC)"
    add_p_top(ver_note, bold=True, italic=True, size=11, color_rgb=COLOR_HF_RED, align=WD_ALIGN_PARAGRAPH.CENTER)

    tbl = doc.add_table(rows=1, cols=7)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    doc.element.body.insert(doc.element.body.index(first_el), tbl._element)
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="8BC390"/>'
        f'<w:left w:val="single" w:sz="6" w:space="0" w:color="8BC390"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="8BC390"/>'
        f'<w:right w:val="single" w:sz="6" w:space="0" w:color="8BC390"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="8BC390"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="8BC390"/>'
        f'</w:tblBorders>'
    ))

    headers = ["Chủ đề / Bài học", "Dạng thức", "Biết (NB)", "Hiểu (TH)", "Vận dụng (VD)", "Tổng số câu", "Phạm vi câu"]
    for i, h in enumerate(headers):
        p = tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True; r.font.name = "Times New Roman"; r.font.size = Pt(10); r.font.color.rgb = COLOR_PRIMARY

    all_topics = list(topics_order)
    for q in questions:
        tp = q.get("topic", "")
        if tp and tp not in all_topics:
            all_topics.append(tp)

    for part_code, part_label in [("P1", "Phần I (TN 4 lựa chọn)"), ("P2", "Phần II (Đúng / Sai)"), ("P3", "Phần III (Trả lời ngắn)")]:
        for topic in all_topics:
            sub_qs = [q for q in questions if get_q_part(q) == part_code and q.get("topic") == topic]
            if not sub_qs:
                continue
            rc = tbl.add_row().cells
            nb = sum(1 for q in sub_qs if q.get("level") == "NB")
            th = sum(1 for q in sub_qs if q.get("level") == "TH")
            vd = sum(1 for q in sub_qs if q.get("level") == "VD")
            qnums = [q.get("q_num", 0) for q in sub_qs if q.get("q_num")]
            q_range = f"Câu {min(qnums)} – {max(qnums)}" if len(qnums) > 1 else (f"Câu {qnums[0]}" if qnums else "-")
            vals = [topic, part_label, str(nb), str(th), str(vd), f"{len(sub_qs)} câu", q_range]
            for i, val in enumerate(vals):
                p = rc[i].paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i in (0, 1) else WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(val)
                r.font.name = "Times New Roman"; r.font.size = Pt(9.5)
                if i == 5: r.bold = True

    tc = tbl.add_row().cells
    tot_nb = sum(1 for q in questions if q.get("level") == "NB")
    tot_th = sum(1 for q in questions if q.get("level") == "TH")
    tot_vd = sum(1 for q in questions if q.get("level") == "VD")
    tvals = ["TỔNG CỘNG TOÀN CHƯƠNG", "3 Phần (I, II, III)", f"{tot_nb} câu", f"{tot_th} câu", f"{tot_vd} câu", f"{len(questions)} câu", f"Câu 1 – {len(questions)}"]
    for i, val in enumerate(tvals):
        p = tc[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i > 1 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(val)
        r.bold = True; r.font.name = "Times New Roman"; r.font.size = Pt(10); r.font.color.rgb = COLOR_HF_RED

    add_p_top("", size=6)


def update_chapter_word(grade, chap_key, chap_name, file_prefix, bank_dir, topics_order, all_qs, new_qs):
    if not new_qs:
        return
    for is_teacher in (False, True):
        suffix = "GiaoVien" if is_teacher else "HocSinh"
        fname = f"{file_prefix}_{suffix}.docx"
        bank_path = os.path.join(bank_dir, fname)
        out_path = os.path.join(OUT_ROOT, fname)
        if not os.path.exists(bank_path):
            continue

        doc = docx.Document(bank_path)
        body = doc.element.body

        # Check if this chapter doc has a Matrix Summary Table at top (ONLY replace if present!)
        has_matrix_at_top = False
        for el in list(body[:8]):
            if el.tag.split("}")[-1] == "tbl":
                t_txt = "".join(el.itertext())
                if "Chủ đề / Bài học" in t_txt or "TỔNG CỘNG TOÀN CHƯƠNG" in t_txt:
                    has_matrix_at_top = True
                break

        if has_matrix_at_top:
            removed_tbl = False
            for el in list(body[:10]):
                tag = el.tag.split("}")[-1]
                if tag == "p":
                    txt = "".join(el.itertext()).strip().upper()
                    if (
                        txt.startswith("NGÂN HÀNG CÂU HỎI HÓA HỌC")
                        or txt.startswith("PHÂN LOẠI THEO")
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
                    t_txt = "".join(el.itertext())
                    if "Chủ đề / Bài học" in t_txt or "TỔNG CỘNG TOÀN CHƯƠNG" in t_txt:
                        body.remove(el)
                        removed_tbl = True

        # Remove previous DE_TRUONG_2025_2026 appendix if re-running
        children = list(body)
        start_rm = None
        for idx, el in enumerate(children):
            if el.tag.split("}")[-1] == "p":
                txt = "".join(el.itertext()).strip().upper()
                if "ĐỀ THI CÁC TRƯỜNG NĂM HỌC 2025" in txt and "BỔ SUNG" in txt:
                    start_rm = idx
                    break
        if start_rm is not None:
            for el in children[start_rm:]:
                if el.tag.split("}")[-1] != "sectPr":
                    body.remove(el)

        # Remove trailing HẾT paragraph
        for p in list(doc.paragraphs[-5:]):
            t_up = p.text.strip().upper()
            if "HẾT" in t_up and len(t_up) < 25:
                p._element.getparent().remove(p._element)

        # Append new section sorted by Part (P1 -> P2 -> P3), then Topic
        p_sec = doc.add_paragraph()
        p_sec.paragraph_format.space_before = Pt(12)
        p_sec.paragraph_format.space_after = Pt(4)
        r_sec = p_sec.add_run(SEC_MARKER)
        r_sec.bold = True; r_sec.font.name = "Times New Roman"; r_sec.font.size = Pt(12.5); r_sec.font.color.rgb = COLOR_HF_RED

        part_order = {"P1": 0, "P2": 1, "P3": 2}
        part_titles = {
            "P1": "I. BỔ SUNG TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN",
            "P2": "II. BỔ SUNG TRẮC NGHIỆM ĐÚNG / SAI",
            "P3": "III. BỔ SUNG TRẮC NGHIỆM TRẢ LỜI NGẮN",
        }
        cur_pt = None
        for q in sorted(new_qs, key=lambda x: (part_order.get(get_q_part(x), 9), x.get("q_num", 0))):
            pt = get_q_part(q)
            if pt != cur_pt:
                cur_pt = pt
                p_pt = doc.add_paragraph()
                p_pt.paragraph_format.space_before = Pt(8)
                p_pt.paragraph_format.space_after = Pt(3)
                r_pt = p_pt.add_run(part_titles.get(pt, ""))
                r_pt.bold = True; r_pt.font.name = "Times New Roman"; r_pt.font.size = Pt(11.5); r_pt.font.color.rgb = COLOR_PRIMARY

            p_q = doc.add_paragraph()
            p_q.paragraph_format.space_before = Pt(5)
            p_q.paragraph_format.space_after = Pt(2)
            r_qn = p_q.add_run(f"Câu {q['q_num']}. ")
            r_qn.bold = True; r_qn.font.name = "Times New Roman"; r_qn.font.size = Pt(11.5); r_qn.font.color.rgb = COLOR_PRIMARY

            lv_name = LEVEL_NAMES.get(q["level"], "Hiểu")
            ans_str = f" | ĐA: {q['answer']}" if (is_teacher and q.get("answer")) else ""
            r_tag = p_q.add_run(f"[{q['id']} | {lv_name} – {q['topic']}{ans_str}] ")
            r_tag.bold = True; r_tag.font.name = "Times New Roman"; r_tag.font.size = Pt(10.5); r_tag.font.color.rgb = COLOR_TAG

            slines = get_q_stem_lines(q)
            if slines:
                add_chem_runs_v2(p_q, slines[0], size=11.5)
                for ex_ln in slines[1:]:
                    p_ex = doc.add_paragraph()
                    p_ex.paragraph_format.space_before = Pt(1)
                    p_ex.paragraph_format.space_after = Pt(1)
                    add_chem_runs_v2(p_ex, ex_ln, size=11.5)

            for img_p in (q.get("image_paths") or q.get("images") or []):
                if os.path.exists(img_p):
                    try:
                        with Image.open(img_p) as im:
                            iw, ih = im.size
                        w_cm = min(13.0, max(3.0, iw / 95.0))
                        if ih > 0 and (ih / iw) * w_cm > 8.0:
                            w_cm = 8.0 * (iw / ih)
                        p_img = doc.add_paragraph()
                        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p_img.paragraph_format.space_before = Pt(2)
                        p_img.paragraph_format.space_after = Pt(2)
                        p_img.add_run().add_picture(img_p, width=Cm(w_cm))
                    except Exception:
                        pass

            for tbl_d in (q.get("tables") or q.get("data_tables") or []):
                if tbl_d:
                    add_data_table_to_doc(doc, tbl_d)

            if pt == "P1":
                add_p1_options_no_table(doc, q.get("opt_lines", []), q.get("answer", ""), is_teacher)
                if is_teacher:
                    add_solution_paragraph_block(doc, q)
            elif pt == "P2":
                ans_map = {}
                for pa in (q.get("answer") or "").split("-"):
                    if ":" in pa:
                        ka, va = pa.strip().split(":", 1)
                        ans_map[ka.strip()] = va.strip()
                p2_dict = get_q_p2_items(q)
                for key in ("a", "b", "c", "d"):
                    p_it = doc.add_paragraph()
                    p_it.paragraph_format.left_indent = Cm(0.4)
                    p_it.paragraph_format.space_before = Pt(1)
                    p_it.paragraph_format.space_after = Pt(1.5)
                    r_k = p_it.add_run(f"{key}) ")
                    r_k.bold = True; r_k.font.name = "Times New Roman"; r_k.font.size = Pt(11.5)
                    il_lv = (q.get("item_levels") or {}).get(key, "TH")
                    r_mt = p_it.add_run(f"[{LEVEL_NAMES.get(il_lv, 'Hiểu')}] ")
                    r_mt.bold = True; r_mt.font.name = "Times New Roman"; r_mt.font.size = Pt(10.5); r_mt.font.color.rgb = COLOR_SOLUTION
                    add_chem_runs_v2(p_it, p2_dict.get(key, ""), size=11.5)
                    if is_teacher and key in ans_map:
                        ds_val = "Đúng" if ans_map[key] == "Đ" else "Sai"
                        r_ds = p_it.add_run(f"   → [{ds_val}]")
                        r_ds.bold = True; r_ds.font.name = "Times New Roman"; r_ds.font.size = Pt(11); r_ds.font.color.rgb = COLOR_CORRECT
                if is_teacher:
                    add_solution_paragraph_block(doc, q)
            elif pt == "P3":
                if is_teacher:
                    add_solution_paragraph_block(doc, q)

        setup_page_and_hf(doc)
        if has_matrix_at_top:
            insert_matrix_table_generic(doc, grade, chap_name, topics_order, all_qs, is_teacher=is_teacher)

        doc.save(bank_path)
        if os.path.exists(out_path):
            doc.save(out_path)


def process_grade(grade):
    t0 = time.time()
    cfg = BANK_CONFIG[grade]
    with open(cfg["json"], encoding="utf-8") as f:
        bank = json.load(f)
    raw_path = os.path.join(PARSED_DIR, f"raw_h{grade}_2025.json")
    with open(raw_path, encoding="utf-8") as f:
        raw_qs = json.load(f)

    # 1) Idempotent reset: strip any previous BATCH_TAG entries
    base_counts = {}
    for ck in cfg["chapters"]:
        base = [q for q in bank[ck]["questions"] if q.get("batch_tag") != BATCH_TAG]
        bank[ck]["questions"] = base
        bank[ck]["total_questions"] = len(base)
        base_counts[ck] = len(base)

    # 2) Train hybrid classifier on existing ground-truth bank
    clf = GradeClassifier(grade, bank, cfg)

    # 3) Build inverted dedup index over ALL existing questions in this grade's bank
    dedup = FastDedupIndex()
    for ck, cdata in bank.items():
        if not isinstance(cdata, dict) or "questions" not in cdata:
            continue
        for q in cdata["questions"]:
            dedup.add(get_q_part(q), q.get("id", ck), get_q_stem_lines(q), get_q_p1_opts(q), get_q_p2_items(q))

    # 4) Sort raw questions so those with detailed solutions (and tables/images) come FIRST when deduplicating internally!
    raw_qs.sort(key=lambda q: (
        0 if not q["solution"].startswith("Đáp án chuẩn (") else 1,
        -len(q["solution"]),
        -len(q["image_paths"]),
        -len(q["tables"]),
    ))

    # Clean stray typos in stems ("Cầu 3. ..." etc.)
    def clean_stem_line(s):
        s = re.sub(r'^C[âầ]u\s+\d+[\.\:\)]?\s*', '', s.strip(), flags=re.I)
        return s.strip()

    added_by_chap = defaultdict(list)
    dup_bank = 0
    dup_self = 0
    dup_log = []

    for r in raw_qs:
        slines = [clean_stem_line(x) for x in r["stem_lines"] if clean_stem_line(x)]
        if not slines or len(" ".join(slines)) < 12:
            continue
        r["stem_lines"] = slines
        pt = r["part"]
        p1_opts = [re.sub(r'^[A-D]\.\s*', '', o) for o in r["opt_lines"]] if pt == "P1" else []
        is_dup, matched_id, ratio = dedup.check_dup(pt, slines, p1_opts, r["p2_items"])
        if is_dup:
            if str(matched_id).startswith("NEW_"):
                dup_self += 1
                dtype = "SELF"
            else:
                dup_bank += 1
                dtype = "BANK"
            if len(dup_log) < 500:
                dup_log.append({"type": dtype, "part": pt, "matched_with": matched_id, "ratio": round(ratio, 3), "stem": slines[0][:85], "source": r["source_tag"]})
            continue

        ck, tp = clf.classify(r)
        r["chap"] = ck
        r["topic"] = tp
        nid = f"NEW_{ck}_{len(added_by_chap[ck])+1}"
        dedup.add(pt, nid, slines, p1_opts, r["p2_items"])
        added_by_chap[ck].append(r)

    # 5) Format exact schema records per chapter & append to bank JSON + update Word files
    report = {
        "grade": grade,
        "raw_extracted": len(raw_qs),
        "dup_with_bank": dup_bank,
        "dup_internal": dup_self,
        "total_added": sum(len(v) for v in added_by_chap.values()),
        "chapters": {},
        "sample_duplicates": dup_log[:120],
    }

    print(f"\n==================== HÓA {grade} (raw={len(raw_qs)}, dup_bank={dup_bank}, dup_self={dup_self}, UNIQUE_NEW={report['total_added']}) ====================")
    for ck, (chap_name, file_prefix) in cfg["chapters"].items():
        base_qs = bank[ck]["questions"]
        new_raw = added_by_chap[ck]
        # Order new questions P1 -> P2 -> P3 for clean numbering
        part_ord = {"P1": 0, "P2": 1, "P3": 2}
        new_raw.sort(key=lambda x: (part_ord.get(x["part"], 9), x["topic"]))

        next_qnum = max(len(base_qs), max((q.get("q_num", 0) for q in base_qs), default=0)) + 1
        final_new = []
        is_h10_c37 = (grade == 10 and ck in ("C3", "C4", "C5", "C6", "C7"))
        chap_num = int(ck[1:])

        for r in new_raw:
            qn = next_qnum
            next_qnum += 1
            pt = r["part"]
            item_levels = {k: classify_p2_item_level(r["p2_items"][k]) for k in ("a", "b", "c", "d")} if pt == "P2" else {}
            lv = classify_level_general(pt, " ".join(r["stem_lines"]), r["solution"], item_levels)
            qid = f"{ck}-{pt}-{lv}-{qn:03d}" if grade == 12 else f"H{grade}-{ck}-{pt}-{lv}-{qn:03d}"

            rec = {
                "q_num": qn,
                "id": qid,
                "part": pt,
                "level": lv,
                "topic": r["topic"],
                "source_tag": r["source_tag"],
                "batch_tag": BATCH_TAG,
                "stem_lines": r["stem_lines"],
                "opt_lines": r["opt_lines"],
                "p2_items": r["p2_items"],
                "item_levels": item_levels,
                "answer": r["answer"],
                "solution": r["solution"],
                "image_paths": r["image_paths"],
                "tables": r["tables"],
            }
            if grade == 12:
                rec["seq_num"] = qn
                rec["raw_topic"] = r["topic"]
            if is_h10_c37:
                # Dual-schema compatibility for H10 C3..C7 readers!
                rec["grade"] = 10
                rec["chapter_number"] = chap_num
                rec["chapter_name"] = bank[ck].get("chapter_name", chap_name)
                rec["section"] = pt
                rec["stem"] = "\n".join(r["stem_lines"])
                rec["images"] = r["image_paths"]
                rec["data_tables"] = r["tables"]
                if pt == "P1":
                    rec["options"] = {ln[0]: ln[3:].strip() for ln in r["opt_lines"] if len(ln) > 2}
                elif pt == "P2":
                    ans_mp = {p.split(":")[0].strip(): ("Đúng" if p.split(":")[1].strip() == "Đ" else "Sai") for p in r["answer"].split("-") if ":" in p}
                    rec["sub_items"] = [{"label": k, "text": r["p2_items"][k], "answer": ans_mp.get(k, "Sai"), "solution": ""} for k in ("a", "b", "c", "d")]

            final_new.append(rec)

        all_chap = base_qs + final_new
        bank[ck]["questions"] = all_chap
        bank[ck]["total_questions"] = len(all_chap)

        pc_new = Counter(q["part"] for q in final_new)
        report["chapters"][ck] = {
            "before": base_counts[ck],
            "added": len(final_new),
            "added_P1": pc_new["P1"],
            "added_P2": pc_new["P2"],
            "added_P3": pc_new["P3"],
            "after": len(all_chap),
        }
        print(f"  {ck}: {base_counts[ck]:4d} -> {len(all_chap):4d} (+{len(final_new):3d}: P1={pc_new['P1']:3d}, P2={pc_new['P2']:2d}, P3={pc_new['P3']:3d})", flush=True)

        update_chapter_word(grade, ck, chap_name, file_prefix, cfg["dir"], clf.chap_topics[ck], all_chap, final_new)

    with open(cfg["json"], "w", encoding="utf-8") as f:
        json.dump(bank, f, ensure_ascii=False, indent=2)
    with open(cfg["report"], "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    tot_after = sum(len(v["questions"]) for v in bank.values() if isinstance(v, dict) and "questions" in v)
    tot_before = tot_after - report["total_added"]
    print(f"DONE HÓA {grade}: {tot_before} -> {tot_after} (+{report['total_added']} câu mới) trong {time.time()-t0:.1f}s!", flush=True)
    return report


def main():
    t0 = time.time()
    all_rep = {}
    for g in (10, 11, 12):
        all_rep[g] = process_grade(g)
    print("\n================ TỔNG KẾT CẢ 3 KHO ĐỀ HÓA 10 – 11 – 12 ================")
    for g in (10, 11, 12):
        r = all_rep[g]
        print(f"  Hóa {g}: Trích xuất={r['raw_extracted']} | Trùng kho={r['dup_with_bank']} | Trùng nội bộ={r['dup_internal']} | BỔ SUNG MỚI=+{r['total_added']}")
    print(f"Tổng thời gian phân loại, lọc trùng và xuất 42 file Word: {time.time()-t0:.1f}s")


if __name__ == "__main__":
    main()
