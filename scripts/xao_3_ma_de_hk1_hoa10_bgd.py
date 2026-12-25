# -*- coding: utf-8 -*-
r"""
Xáo Đề Kiểm Tra Học Kì I – Hóa Học 10 (Chuẩn BGD – Phân loại mạnh) thành 3 mã đề (101, 102, 103)
và xuất file Excel đáp án chuẩn mẫu 81 cột (A -> CC: Đề\câu | 1..40 | 1a..8d | 1..8).

Sản phẩm xuất tại: c:\Antigravity_Thanh\San_Pham\Bo_3_Ma_De_HK1_Hoa_10_ChuanBGD\
  - 3 file Bản Học sinh (.docx) chuẩn FORM ĐỀ KIỂM TRA (Mã 101, 102, 103)
  - 3 file Bản Giáo viên (.docx) có lời giải chi tiết khớp 100% sau khi xáo (Mã 101, 102, 103)
  - 1 file Excel đáp án tổng hợp (gồm mã đề gốc 0000 và 3 mã đề xáo 101, 102, 103)
"""

import copy
import os
import random
import re
import sys
import docx
import xlsxwriter
from docx.shared import Pt, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_de_kiem_tra import (
    setup_header_footer,
    add_p_border_bottom,
    set_run_style,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX,
)
import generate_de_hk1_hoa10_bgd_phan_loai as base_exam


def split_p2_solution(sol_text):
    """Tách lời giải Phần II thành phần mở đầu (nếu có) và 4 khối a), b), c), d)."""
    preamble = []
    blocks = {"a": [], "b": [], "c": [], "d": []}
    current_key = None
    for raw_line in sol_text.strip().split("\n"):
        line = raw_line.rstrip()
        if not line.strip():
            continue
        m = re.match(r'^([a-d])\)\s*(.*)$', line.strip())
        if m:
            current_key = m.group(1)
            blocks[current_key].append(m.group(2))
        elif current_key is None:
            preamble.append(line.strip())
        else:
            blocks[current_key].append(line.strip())
    return preamble, blocks


def shuffle_exam_variant(exam_code, seed):
    """Tạo 1 bản đề xáo độc lập (xáo câu & đáp án P1; xáo câu & 4 ý a-d P2; xáo câu P3)."""
    rng = random.Random(seed)

    # 1. Xáo PHẦN I (18 câu + 4 đáp án A, B, C, D)
    p1_src = copy.deepcopy(base_exam.PART1_QUESTIONS)
    p1_indices = list(range(len(p1_src)))
    rng.shuffle(p1_indices)

    p1_shuffled = []
    for orig_idx in p1_indices:
        q = p1_src[orig_idx]
        old_ans = q["answer"]
        old_opts = q["options"]

        letters = ["A", "B", "C", "D"]
        perm_letters = letters[:]
        rng.shuffle(perm_letters)

        new_opts = {}
        new_ans = None
        for new_l, old_l in zip(letters, perm_letters):
            new_opts[new_l] = old_opts[old_l]
            if old_l == old_ans:
                new_ans = new_l

        # Chuẩn hóa lời giải cho đáp án mới (không phụ thuộc chữ cái cũ)
        sol = q["solution"]
        sol = sol.replace("Vậy C sai.", "Vậy phát biểu về tính base của X(OH)~2~ mạnh hơn Y(OH)~2~ là sai.")
        sol = re.sub(r'→ Chọn đáp án \*[A-D]\*\.', f'→ Chọn đáp án *{new_ans}*.', sol)

        p1_shuffled.append({
            "ch": q["ch"],
            "level": q["level"],
            "stem": q["stem"],
            "options": new_opts,
            "answer": new_ans,
            "solution": sol,
            "orig_q": orig_idx + 1,
        })

    # 2. Xáo PHẦN II (4 câu + 4 ý a, b, c, d trong từng câu)
    p2_src = copy.deepcopy(base_exam.PART2_QUESTIONS)
    p2_indices = list(range(len(p2_src)))
    rng.shuffle(p2_indices)

    p2_shuffled = []
    for orig_idx in p2_indices:
        q = p2_src[orig_idx]
        preamble, sol_blocks = split_p2_solution(q["solution"])

        keys = ["a", "b", "c", "d"]
        perm_keys = keys[:]
        rng.shuffle(perm_keys)

        new_items = {}
        new_sol_lines = list(preamble)
        for new_k, old_k in zip(keys, perm_keys):
            new_items[new_k] = q["items"][old_k]
            blk = sol_blocks[old_k]
            if blk:
                new_sol_lines.append(f"{new_k}) {blk[0]}")
                for cont in blk[1:]:
                    new_sol_lines.append(f"   {cont}")

        p2_shuffled.append({
            "ch": q["ch"],
            "stem": q["stem"],
            "items": new_items,
            "solution": "\n".join(new_sol_lines),
            "orig_q": orig_idx + 1,
        })

    # 3. Xáo PHẦN III (6 câu)
    p3_src = copy.deepcopy(base_exam.PART3_QUESTIONS)
    p3_indices = list(range(len(p3_src)))
    rng.shuffle(p3_indices)

    p3_shuffled = []
    for orig_idx in p3_indices:
        q = p3_src[orig_idx]
        q["orig_q"] = orig_idx + 1
        p3_shuffled.append(q)

    return {
        "code": str(exam_code),
        "p1": p1_shuffled,
        "p2": p2_shuffled,
        "p3": p3_shuffled,
    }


def build_title_block_for_code(doc, exam_code, is_teacher=False):
    num_pages = "08" if is_teacher else "04"
    headers_data = [
        ("LỚP HÓA THẦY TRẦN VĂN THẠNH", "ĐỀ KIỂM TRA CUỐI HỌC KÌ I (CHUẨN BGD)", 10, True, 11, True),
        ("ĐỀ PHÂN LOẠI MẠNH (CHƯƠNG 1, 2, 3)", "MÔN: HOÁ HỌC - LỚP 10", 10, True, 11, True),
        (f"(Đề thi có {num_pages} trang)", f"Thời gian làm bài: 50 phút | MÃ ĐỀ: {exam_code}", 9.5, False, 10, True),
    ]
    for l_text, r_text, l_size, l_bold, r_size, r_bold in headers_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)

        rl = p.add_run(l_text)
        set_run_style(rl, font_size=l_size, bold=l_bold, italic=(not l_bold))
        p.add_run("\t")
        rr = p.add_run(r_text)
        set_run_style(rr, font_size=r_size, bold=r_bold, italic=(not r_bold))

    if is_teacher:
        p_gv = doc.add_paragraph()
        p_gv.paragraph_format.space_before = Pt(2)
        p_gv.paragraph_format.space_after = Pt(2)
        p_gv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rgv = p_gv.add_run("(BẢN GIÁO VIÊN -- CÓ LỜI GIẢI CHI TIẾT)")
        set_run_style(rgv, font_size=11, bold=True, color=COLOR_CORRECT)

    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(2)
    base_exam.render_text_clean(
        p_info,
        "*Họ, tên thí sinh:* ............................................................ *Lớp:* ............. *Số báo danh:* .............",
        base_size=10.5,
    )

    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(0)
    p_note.paragraph_format.space_after = Pt(3)
    base_exam.render_text_clean(
        p_note,
        "(Cho biết nguyên tử khối: H = 1; Be = 9; C = 12; N = 14; O = 16; F = 19; Na = 23; Mg = 24; Al = 27; Si = 28; P = 31; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Cu = 64; Sr = 88; Ba = 137. Thể tích 1 mol khí ở đkc 25^o^C, 1 bar là 24,79 lít).",
        base_size=9.5,
        base_italic=True,
    )

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def render_variant_summary_key(doc, variant):
    code = variant["code"]
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    base_exam.render_text_clean(
        p_title, f"BẢNG ĐÁP ÁN TỔNG HỢP (MÃ ĐỀ {code})", base_size=11.5, base_bold=True, base_color=COLOR_PRIMARY
    )

    # Phần I
    p_h1 = doc.add_paragraph()
    p_h1.paragraph_format.space_before = Pt(3)
    p_h1.paragraph_format.space_after = Pt(2)
    base_exam.render_text_clean(p_h1, "*PHẦN I (18 câu – 4,5 điểm):*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    p1 = variant["p1"]
    for row_start in range(0, len(p1), 6):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        for col in range(1, 6):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(col * 3.0), WD_TAB_ALIGNMENT.LEFT)
        for offset in range(6):
            idx = row_start + offset
            if idx >= len(p1):
                break
            if offset > 0:
                p.add_run("\t")
            r_n = p.add_run(f"Câu {idx + 1:02d}: ")
            set_run_style(r_n, font_size=10.5, bold=True)
            r_a = p.add_run(p1[idx]["answer"])
            set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)

    # Phần II
    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(4)
    p_h2.paragraph_format.space_after = Pt(2)
    base_exam.render_text_clean(p_h2, "*PHẦN II (4 câu – 4,0 điểm):*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    for idx, q in enumerate(variant["p2"], start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        r_c = p.add_run(f"Câu {idx}:  ")
        set_run_style(r_c, font_size=10.5, bold=True)
        parts_str = "   |   ".join(f"{k}) {'Đúng' if q['items'][k][1] else 'Sai'}" for k in ["a", "b", "c", "d"])
        r_v = p.add_run(parts_str)
        set_run_style(r_v, font_size=10.5, bold=True, color=COLOR_CORRECT)

    # Phần III
    p_h3 = doc.add_paragraph()
    p_h3.paragraph_format.space_before = Pt(4)
    p_h3.paragraph_format.space_after = Pt(2)
    base_exam.render_text_clean(p_h3, "*PHẦN III (6 câu – 1,5 điểm):*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

    p3_p = doc.add_paragraph()
    p3_p.paragraph_format.space_before = Pt(1)
    p3_p.paragraph_format.space_after = Pt(2)
    p3_p.paragraph_format.tab_stops.clear_all()
    for col in range(1, 6):
        p3_p.paragraph_format.tab_stops.add_tab_stop(Cm(col * 3.0), WD_TAB_ALIGNMENT.LEFT)
    for idx, q in enumerate(variant["p3"]):
        if idx > 0:
            p3_p.add_run("\t")
        r_n = p3_p.add_run(f"Câu {idx + 1}: ")
        set_run_style(r_n, font_size=10.5, bold=True)
        r_a = p3_p.add_run(str(q["answer"]))
        set_run_style(r_a, font_size=10.5, bold=True, color=COLOR_CORRECT)


def export_variant_docx(variant, out_path, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)
    build_title_block_for_code(doc, variant["code"], is_teacher=is_teacher)

    base_exam.add_section_header_clean(
        doc,
        "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (4,5 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 18. Mỗi câu hỏi thí sinh chỉ chọn một phương án (0,25 điểm/câu).",
    )
    for idx, q in enumerate(variant["p1"], start=1):
        base_exam.render_p1_question(doc, idx, q, is_teacher=is_teacher)

    base_exam.add_section_header_clean(
        doc,
        "PHẦN II. Câu trắc nghiệm đúng sai (4,0 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 4. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.",
    )
    for idx, q in enumerate(variant["p2"], start=1):
        base_exam.render_p2_question(doc, idx, q, is_teacher=is_teacher)

    base_exam.add_section_header_clean(
        doc,
        "PHẦN III. Câu trắc nghiệm yêu cầu trả lời ngắn (1,5 điểm).",
        "Thí sinh trả lời từ câu 1 đến câu 6 (0,25 điểm/câu).",
    )
    for idx, q in enumerate(variant["p3"], start=1):
        base_exam.render_p3_question(doc, idx, q, is_teacher=is_teacher)

    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(4)
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    base_exam.render_text_clean(p_end, "-------------- HẾT --------------", base_size=10.5, base_bold=True)

    if is_teacher:
        render_variant_summary_key(doc, variant)

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    print(f"Saved Word: {out_path}")


def export_excel_answer_key(all_variants, out_xlsx):
    r"""
    Xuất file Excel đáp án chuẩn ĐÚNG 100% mẫu 81 cột (A -> CC) của người dùng:
      - Sheet1
      - Cột A: Đề\câu (0000 là đề gốc, tiếp theo là các mã đề đã xáo)
      - Cột B..AO (40 cột): 1..40 (Phần I: điền 1..18, để trống 19..40)
      - Cột AP..BU (32 cột): 1a..8d (Phần II: dùng 'D'/'S', điền 1a..4d, để trống 5a..8d)
      - Cột BV..CC (8 cột): 1..8 (Phần III: điền 1..6 dùng dấu phẩy thập phân, để trống 7..8)
    """
    os.makedirs(os.path.dirname(out_xlsx), exist_ok=True)
    wb = xlsxwriter.Workbook(out_xlsx)
    ws = wb.add_worksheet("Sheet1")

    fmt_header = wb.add_format({
        "font_name": "Times New Roman", "font_size": 11, "bold": True,
        "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#E8F5E9",
    })
    fmt_code = wb.add_format({
        "font_name": "Times New Roman", "font_size": 11, "bold": True,
        "align": "center", "valign": "vcenter", "border": 1, "num_format": "@",
    })
    fmt_cell = wb.add_format({
        "font_name": "Times New Roman", "font_size": 11,
        "align": "center", "valign": "vcenter", "border": 1,
    })

    # Dựng hàng tiêu đề 81 cột (A -> CC)
    headers = ["Đề\\câu"]
    headers.extend(range(1, 41))  # B..AO (cols 1..40)
    for q_i in range(1, 9):
        for sub_l in ["a", "b", "c", "d"]:
            headers.append(f"{q_i}{sub_l}")  # AP..BU (cols 41..72)
    headers.extend(range(1, 9))  # BV..CC (cols 73..80)
    assert len(headers) == 81

    ws.set_row(0, 22)
    ws.set_column(0, 0, 10)
    ws.set_column(1, 72, 4.2)
    ws.set_column(73, 80, 6.5)

    for c_idx, h in enumerate(headers):
        ws.write(0, c_idx, h, fmt_header)

    for r_idx, var in enumerate(all_variants, start=1):
        ws.set_row(r_idx, 20)
        ws.write_string(r_idx, 0, var["code"], fmt_code)

        # Phần I: cols 1..40
        for i in range(40):
            col = 1 + i
            if i < len(var["p1"]):
                ws.write_string(r_idx, col, var["p1"][i]["answer"], fmt_cell)
            else:
                ws.write_blank(r_idx, col, None, fmt_cell)

        # Phần II: cols 41..72 (1a..8d)
        for q_i in range(8):
            for s_idx, sub_l in enumerate(["a", "b", "c", "d"]):
                col = 41 + q_i * 4 + s_idx
                if q_i < len(var["p2"]):
                    is_true = var["p2"][q_i]["items"][sub_l][1]
                    ws.write_string(r_idx, col, "D" if is_true else "S", fmt_cell)
                else:
                    ws.write_blank(r_idx, col, None, fmt_cell)

        # Phần III: cols 73..80 (1..8)
        for i in range(8):
            col = 73 + i
            if i < len(var["p3"]):
                ans_str = str(var["p3"][i]["answer"]).strip()
                if ans_str.isdigit():
                    ws.write_number(r_idx, col, int(ans_str), fmt_cell)
                else:
                    ws.write_string(r_idx, col, ans_str, fmt_cell)
            else:
                ws.write_blank(r_idx, col, None, fmt_cell)

    wb.close()
    print(f"Saved Excel: {out_xlsx}")


def main():
    out_dir = r"c:\Antigravity_Thanh\San_Pham\Bo_3_Ma_De_HK1_Hoa_10_ChuanBGD"
    os.makedirs(out_dir, exist_ok=True)

    # Mã đề gốc 0000 (chỉ đưa vào hàng 2 của file Excel giống hệt file mẫu)
    orig_variant = {
        "code": "0000",
        "p1": copy.deepcopy(base_exam.PART1_QUESTIONS),
        "p2": copy.deepcopy(base_exam.PART2_QUESTIONS),
        "p3": copy.deepcopy(base_exam.PART3_QUESTIONS),
    }

    # Tạo 3 mã đề xáo: 101, 102, 103 đảm bảo phân bố đáp án Phần I cân bằng (4-5 câu mỗi chữ cái A/B/C/D)
    codes_and_base_seeds = [("101", 2026101), ("102", 2026202), ("103", 2026303)]
    shuffled_variants = []
    for code, base_seed in codes_and_base_seeds:
        seed = base_seed
        while True:
            var = shuffle_exam_variant(code, seed)
            ans_seq = [q["answer"] for q in var["p1"]]
            p1_dist = {k: ans_seq.count(k) for k in "ABCD"}
            has_triple = any(ans_seq[i] == ans_seq[i + 1] == ans_seq[i + 2] for i in range(len(ans_seq) - 2))
            if all(4 <= v <= 5 for v in p1_dist.values()) and not has_triple:
                break
            seed += 1
        shuffled_variants.append(var)

        hs_path = os.path.join(out_dir, f"De_Kiem_Tra_HK1_Hoa_10_ChuanBGD_Ma{code}_HocSinh.docx")
        gv_path = os.path.join(out_dir, f"De_Kiem_Tra_HK1_Hoa_10_ChuanBGD_Ma{code}_GiaoVien.docx")
        export_variant_docx(var, hs_path, is_teacher=False)
        export_variant_docx(var, gv_path, is_teacher=True)

        print(f"  Ma {code} (seed={seed}): P1 dist={p1_dist} | P3 order={[q['answer'] for q in var['p3']]}")

    xlsx_path = os.path.join(out_dir, "Dap_An_HK1_Hoa_10_ChuanBGD_Ma101_102_103.xlsx")
    export_excel_answer_key([orig_variant] + shuffled_variants, xlsx_path)


if __name__ == "__main__":
    main()
