# -*- coding: utf-8 -*-
r"""
Xuất Bộ 5 Đề Kiểm Tra HK1 Hóa Học 10 (Chuẩn BGD 18-4-6) FULL LÝ THUYẾT – PHÂN HÓA MẠNH
định dạng chuẩn đăng AZOTA (Mục 9.5 GEMINI.md):
  - Không Header/Footer/khung tiêu đề, không bảng, không chèn Lời giải.
  - Phần I (18 câu): Gạch chân nhãn đáp án đúng (A./B./C./D.).
  - Phần II (4 câu Đúng/Sai): Gạch chân nhãn ý Đúng (a)/b)/c)/d)), không gạch chân ý Sai.
  - Phần III (6 câu Trả lời ngắn): Ghi dòng 'Đáp án: <số>' ngay dưới câu hỏi.
Kèm 1 file Excel đáp án tổng hợp 81 cột (A -> CC) cho cả 5 đề.
"""

import os
import re
import sys
import docx
import xlsxwriter
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_de_kiem_tra import set_run_style
from data_5_de_hk1_hoa10_ly_thuyet_part1 import DE_01, DE_02, DE_03
from data_5_de_hk1_hoa10_ly_thuyet_part2 import DE_04, DE_05

COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)


def render_text_clean(p, text, base_size=12, base_bold=False, base_italic=False, base_color=None):
    """Render *bold*, _italic_, ~sub~, ^sup^ sạch sẽ bằng Times New Roman."""
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^|\*[^\*]+\*|_[^_]+_)', text)
    for token in tokens:
        if not token:
            continue
        is_bold = base_bold
        is_italic = base_italic
        is_sub = False
        is_sup = False
        content = token

        if token.startswith("*") and token.endswith("*"):
            is_bold = True
            content = token[1:-1]
        elif token.startswith("_") and token.endswith("_"):
            is_italic = True
            content = token[1:-1]
        elif token.startswith("~") and token.endswith("~"):
            is_sub = True
            content = token[1:-1]
        elif token.startswith("^") and token.endswith("^"):
            is_sup = True
            content = token[1:-1]

        run = p.add_run(content)
        set_run_style(
            run,
            font_name="Times New Roman",
            font_size=base_size,
            bold=is_bold,
            italic=is_italic,
            subscript=is_sub,
            superscript=is_sup,
            color=base_color,
        )


def export_azota_docx(exam, out_path):
    doc = docx.Document()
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

    # ================= PHẦN I (18 câu) =================
    p_s1 = doc.add_paragraph()
    p_s1.paragraph_format.space_before = Pt(4)
    p_s1.paragraph_format.space_after = Pt(4)
    r1 = p_s1.add_run("PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ")
    set_run_style(r1, font_size=12, bold=True)
    r1_sub = p_s1.add_run("Thí sinh trả lời từ câu 1 đến câu 18. Mỗi câu hỏi thí sinh chỉ chọn một phương án.")
    set_run_style(r1_sub, font_size=12)

    for idx, q in enumerate(exam["p1"], start=1):
        lines = q["stem"].strip().split("\n")
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(5)
        p_q.paragraph_format.space_after = Pt(2)
        r_qn = p_q.add_run(f"Câu {idx}. ")
        set_run_style(r_qn, font_size=12, bold=True, color=COLOR_AZOTA_BLUE)
        render_text_clean(p_q, lines[0].strip(), base_size=12)

        for extra_ln in lines[1:]:
            txt = extra_ln.strip()
            if not txt:
                continue
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(1.5)
            if re.match(r'^(\(\d+\)|\([a-z]\))', txt):
                p_ex.paragraph_format.left_indent = Cm(0.5)
            render_text_clean(p_ex, txt, base_size=12)

        opts = q["options"]
        correct_ans = q["answer"]
        max_len = max(len(re.sub(r'[*_~^]', '', opts[k])) for k in "ABCD")

        def add_opt(p, letter, txt, prefix_tab=False):
            if prefix_tab:
                p.add_run("\t")
            r_lbl = p.add_run(f"{letter}.")
            set_run_style(r_lbl, font_size=12, bold=True)
            r_lbl.underline = (letter == correct_ans)
            r_sp = p.add_run(" ")
            set_run_style(r_sp, font_size=12)
            render_text_clean(p, txt, base_size=12)

        if max_len <= 16:
            p_opt = doc.add_paragraph()
            p_opt.paragraph_format.space_before = Pt(1.5)
            p_opt.paragraph_format.space_after = Pt(2)
            p_opt.paragraph_format.tab_stops.add_tab_stop(Cm(4.2), WD_TAB_ALIGNMENT.LEFT)
            p_opt.paragraph_format.tab_stops.add_tab_stop(Cm(8.4), WD_TAB_ALIGNMENT.LEFT)
            p_opt.paragraph_format.tab_stops.add_tab_stop(Cm(12.6), WD_TAB_ALIGNMENT.LEFT)
            for i_l, letter in enumerate("ABCD"):
                add_opt(p_opt, letter, opts[letter], prefix_tab=(i_l > 0))
        elif max_len <= 34:
            for pair in [("A", "B"), ("C", "D")]:
                p_opt = doc.add_paragraph()
                p_opt.paragraph_format.space_before = Pt(1.5)
                p_opt.paragraph_format.space_after = Pt(1.5)
                p_opt.paragraph_format.tab_stops.add_tab_stop(Cm(8.5), WD_TAB_ALIGNMENT.LEFT)
                add_opt(p_opt, pair[0], opts[pair[0]], prefix_tab=False)
                add_opt(p_opt, pair[1], opts[pair[1]], prefix_tab=True)
        else:
            for letter in "ABCD":
                p_opt = doc.add_paragraph()
                p_opt.paragraph_format.space_before = Pt(1.5)
                p_opt.paragraph_format.space_after = Pt(1.5)
                add_opt(p_opt, letter, opts[letter], prefix_tab=False)

    # ================= PHẦN II (4 câu Đúng / Sai) =================
    p_s2 = doc.add_paragraph()
    p_s2.paragraph_format.space_before = Pt(8)
    p_s2.paragraph_format.space_after = Pt(4)
    r2 = p_s2.add_run("PHẦN II. Câu trắc nghiệm đúng sai. ")
    set_run_style(r2, font_size=12, bold=True)
    r2_sub = p_s2.add_run("Thí sinh trả lời từ câu 1 đến câu 4. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.")
    set_run_style(r2_sub, font_size=12)

    for idx, q in enumerate(exam["p2"], start=1):
        lines = q["stem"].strip().split("\n")
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(5)
        p_q.paragraph_format.space_after = Pt(2)
        r_qn = p_q.add_run(f"Câu {idx}. ")
        set_run_style(r_qn, font_size=12, bold=True, color=COLOR_AZOTA_BLUE)
        render_text_clean(p_q, lines[0].strip(), base_size=12)

        for extra_ln in lines[1:]:
            txt = extra_ln.strip()
            if not txt:
                continue
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(1.5)
            render_text_clean(p_ex, txt, base_size=12)

        for key in ["a", "b", "c", "d"]:
            stmt_txt, is_true = q["items"][key]
            p_it = doc.add_paragraph()
            p_it.paragraph_format.space_before = Pt(1.5)
            p_it.paragraph_format.space_after = Pt(1.5)
            r_k = p_it.add_run(f"{key})")
            set_run_style(r_k, font_size=12, bold=True)
            r_k.underline = is_true
            r_sp = p_it.add_run(" ")
            set_run_style(r_sp, font_size=12)
            render_text_clean(p_it, stmt_txt, base_size=12)

    # ================= PHẦN III (6 câu Trả lời ngắn) =================
    p_s3 = doc.add_paragraph()
    p_s3.paragraph_format.space_before = Pt(8)
    p_s3.paragraph_format.space_after = Pt(4)
    r3 = p_s3.add_run("PHẦN III. Câu trắc nghiệm trả lời ngắn. ")
    set_run_style(r3, font_size=12, bold=True)
    r3_sub = p_s3.add_run("Thí sinh trả lời từ câu 1 đến câu 6.")
    set_run_style(r3_sub, font_size=12)

    for idx, q in enumerate(exam["p3"], start=1):
        lines = q["stem"].strip().split("\n")
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(5)
        p_q.paragraph_format.space_after = Pt(2)
        r_qn = p_q.add_run(f"Câu {idx}. ")
        set_run_style(r_qn, font_size=12, bold=True, color=COLOR_AZOTA_BLUE)
        render_text_clean(p_q, lines[0].strip(), base_size=12)

        for extra_ln in lines[1:]:
            txt = extra_ln.strip()
            if not txt:
                continue
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.space_before = Pt(1)
            p_ex.paragraph_format.space_after = Pt(1.5)
            if re.match(r'^(\(\d+\)|\([a-z]\))', txt):
                p_ex.paragraph_format.left_indent = Cm(0.5)
            render_text_clean(p_ex, txt, base_size=12)

        p_da = doc.add_paragraph()
        p_da.paragraph_format.space_before = Pt(1)
        p_da.paragraph_format.space_after = Pt(2)
        r_da = p_da.add_run(f"Đáp án: {q['answer']}")
        set_run_style(r_da, font_size=12, bold=True)

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    print(f"Saved Azota DOCX: {out_path}")


def export_excel_81col(exams, out_xlsx):
    """Xuất file Excel đáp án chuẩn 81 cột (A -> CC) cho cả 5 đề."""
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

    headers = ["Đề\\câu"]
    headers.extend(range(1, 41))
    for q_i in range(1, 9):
        for sub_l in ["a", "b", "c", "d"]:
            headers.append(f"{q_i}{sub_l}")
    headers.extend(range(1, 9))
    assert len(headers) == 81

    ws.set_row(0, 22)
    ws.set_column(0, 0, 10)
    ws.set_column(1, 72, 4.2)
    ws.set_column(73, 80, 6.5)

    for c_idx, h in enumerate(headers):
        ws.write(0, c_idx, h, fmt_header)

    for r_idx, ex in enumerate(exams, start=1):
        ws.set_row(r_idx, 20)
        ws.write_string(r_idx, 0, f"De{ex['code']}", fmt_code)

        for i in range(40):
            col = 1 + i
            if i < len(ex["p1"]):
                ws.write_string(r_idx, col, ex["p1"][i]["answer"], fmt_cell)
            else:
                ws.write_blank(r_idx, col, None, fmt_cell)

        for q_i in range(8):
            for s_idx, sub_l in enumerate(["a", "b", "c", "d"]):
                col = 41 + q_i * 4 + s_idx
                if q_i < len(ex["p2"]):
                    is_true = ex["p2"][q_i]["items"][sub_l][1]
                    ws.write_string(r_idx, col, "D" if is_true else "S", fmt_cell)
                else:
                    ws.write_blank(r_idx, col, None, fmt_cell)

        for i in range(8):
            col = 73 + i
            if i < len(ex["p3"]):
                ans_str = str(ex["p3"][i]["answer"]).strip()
                if ans_str.isdigit():
                    ws.write_number(r_idx, col, int(ans_str), fmt_cell)
                else:
                    ws.write_string(r_idx, col, ans_str, fmt_cell)
            else:
                ws.write_blank(r_idx, col, None, fmt_cell)

    wb.close()
    print(f"Saved Excel: {out_xlsx}")


def run_qa_audit(exams, out_dir):
    """Kiểm duyệt tự động toàn diện theo Mục 9 GEMINI.md."""
    forbidden = re.compile(
        r'liên\s*kết\s*hydrogen|liên\s*kết\s*hiđro|liên\s*kết\s*hydro|van\s*der\s*waal|vanderwaal|'
        r'tương\s*tác\s*yếu|liên\s*kết\s*H\b|bậc\s*liên\s*kết|Fe\^3\+\^|BF~3~|Lời\s*giải',
        re.I,
    )
    all_stems = set()
    for ex in exams:
        code = ex["code"]
        assert len(ex["p1"]) == 18, f"De {code}: P1 != 18"
        assert len(ex["p2"]) == 4, f"De {code}: P2 != 4"
        assert len(ex["p3"]) == 6, f"De {code}: P3 != 6"

        # P1 balance & no triple consecutive answers
        ans_seq = [q["answer"] for q in ex["p1"]]
        dist = {k: ans_seq.count(k) for k in "ABCD"}
        assert all(4 <= v <= 5 for v in dist.values()), f"De {code}: unbalanced P1 {dist}"
        has_triple = any(ans_seq[i] == ans_seq[i + 1] == ans_seq[i + 2] for i in range(len(ans_seq) - 2))
        assert not has_triple, f"De {code}: 3 consecutive same answers in P1 {ans_seq}"

        # P2 diverse patterns
        p2_pats = ["".join("D" if q["items"][k][1] else "S" for k in "abcd") for q in ex["p2"]]
        assert len(set(p2_pats)) == 4, f"De {code}: duplicate P2 patterns {p2_pats}"

        # P3 short answers <= 4 chars
        p3_ans = [str(q["answer"]) for q in ex["p3"]]
        assert all(len(a) <= 4 for a in p3_ans), f"De {code}: P3 ans too long {p3_ans}"

        # Uniqueness across all 5 exams
        for sec in ["p1", "p2", "p3"]:
            for q in ex[sec]:
                st = q["stem"].strip()
                assert st not in all_stems, f"Duplicate stem found: {st[:80]}"
                all_stems.add(st)

        # Verify generated DOCX
        fp = os.path.join(out_dir, f"De_{code}_HK1_Hoa_10_FullLyThuyet_Azota.docx")
        d = docx.Document(fp)
        assert len(d.tables) == 0, f"De {code}: tables found in Azota docx"
        full_txt = "\n".join(p.text for p in d.paragraphs)
        assert not forbidden.search(full_txt), f"De {code}: forbidden match {forbidden.search(full_txt).group(0)}"
        assert not re.findall(r'[~^*_]', full_txt), f"De {code}: unparsed markup {re.findall(r'[~^*_]', full_txt)}"

        qs = re.findall(r'^Câu (\d+)\.', full_txt, re.M)
        exp_qs = [str(i) for i in range(1, 19)] + [str(i) for i in range(1, 5)] + [str(i) for i in range(1, 7)]
        assert qs == exp_qs, f"De {code}: question numbering mismatch"

        # Verify exact underlined runs (P1 = 18 labels + P2 = True item labels)
        underlined = [r.text for p in d.paragraphs for r in p.runs if r.underline]
        exp_underlined = [f"{q['answer']}." for q in ex["p1"]] + [
            f"{k})" for q in ex["p2"] for k in "abcd" if q["items"][k][1]
        ]
        assert underlined == exp_underlined, f"De {code}: underline mismatch!\nGot: {underlined}\nExp: {exp_underlined}"

        # Verify P3 "Đáp án: " lines
        da_lines = re.findall(r'^Đáp án:\s*(.+)$', full_txt, re.M)
        assert da_lines == p3_ans, f"De {code}: P3 answer lines mismatch {da_lines} vs {p3_ans}"

        print(f"QA PASS De {code}: P1={dist} | P2={p2_pats} | P3={p3_ans} | underlined={len(underlined)} OK")

    assert len(all_stems) == 140, f"Expected 140 unique questions, got {len(all_stems)}"
    print(f"\nALL 5 EXAMS ({len(all_stems)} UNIQUE QUESTIONS) PASSED 100% SECTION 9 QA AUDIT!")


def main():
    exams = [DE_01, DE_02, DE_03, DE_04, DE_05]
    out_dir = r"c:\Antigravity_Thanh\San_Pham\Bo_5_De_HK1_Hoa_10_FullLyThuyet_Azota"
    os.makedirs(out_dir, exist_ok=True)

    for ex in exams:
        out_path = os.path.join(out_dir, f"De_{ex['code']}_HK1_Hoa_10_FullLyThuyet_Azota.docx")
        export_azota_docx(ex, out_path)

    xlsx_path = os.path.join(out_dir, "Dap_An_5_De_HK1_Hoa_10_FullLyThuyet.xlsx")
    export_excel_81col(exams, xlsx_path)

    run_qa_audit(exams, out_dir)


if __name__ == "__main__":
    main()
