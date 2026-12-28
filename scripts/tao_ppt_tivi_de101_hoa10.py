# -*- coding: utf-8 -*-
"""
Chuyển Đề Kiểm Tra Học Kì I – Hóa Học 10 – MÃ ĐỀ 101 (Chuẩn BGD: 18 TN, 4 Đ/S, 6 TLN)
thành file PowerPoint (.pptx) trình chiếu Tivi 65 inch chuẩn tỉ lệ 16:9:
  - Khổ 16:9 Widescreen (13.333 in x 7.5 in), tràn viền 100% trên Tivi 65 inch (1920x1080).
  - Nền trắng tinh (#FFFFFF), chữ đen tuyền (#000000), font Times New Roman.
  - KHÔNG khung viền rườm rà, KHÔNG header/footer chiếm chiều cao trên slide câu hỏi.
  - Xử lý chuẩn xác chỉ số trên (superscript) và chỉ số dưới (subscript) trong PowerPoint XML.
  - Phân bổ slide thông minh (không tràn chữ):
      + Slide 1: Bìa đề thi Mã 101 + Dòng nguyên tử khối.
      + Phần I (18 câu): 2 câu/slide (các câu lý thuyết đếm 5 ý dài tách riêng 1 câu/slide để chữ lớn, không tràn).
      + Phần II (4 câu Đúng/Sai): 1 câu/slide, có ô [   ] cuối mỗi ý.
      + Phần III (6 câu Trả lời ngắn): 1 câu/slide, cỡ chữ 28pt, để trống 50-60% phía dưới chữa bài.
      + Slide cuối: Bảng đáp án tổng hợp Mã đề 101.
  - Tự động chèn lời giải chi tiết vào Speaker Notes của từng slide.
"""

import math
import os
import re
import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xao_3_ma_de_hk1_hoa10_bgd as shuffler

FONT_NAME = "Times New Roman"
COLOR_BLACK = RGBColor(0, 0, 0)
COLOR_RED = RGBColor(198, 40, 40)
COLOR_GRAY = RGBColor(90, 90, 90)
COLOR_GREEN = RGBColor(27, 94, 32)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = Inches(0.55)
CONTENT_W = Inches(12.233)


def set_slide_bg_white(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)


def set_run_baseline(run, baseline_val):
    """Set superscript (30000) or subscript (-25000) on a python-pptx Run via DrawingML rPr."""
    rPr = run._r.get_or_add_rPr()
    rPr.set("baseline", str(baseline_val))


def add_rich_runs(p, text, font_size=24, base_bold=False, base_italic=False, base_color=COLOR_BLACK):
    """
    Hỗ trợ cú pháp:
      *text* -> in đậm
      _text_ -> in nghiêng
      ~text~ -> chỉ số dưới (baseline = -25000)
      ^text^ -> chỉ số trên (baseline = 30000)
    """
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^|\*[^\*]+\*|_[^_]+_)', text)
    for token in tokens:
        if not token:
            continue
        is_bold = base_bold
        is_italic = base_italic
        baseline = None
        content = token

        if token.startswith("*") and token.endswith("*"):
            is_bold = True
            content = token[1:-1]
        elif token.startswith("_") and token.endswith("_"):
            is_italic = True
            content = token[1:-1]
        elif token.startswith("~") and token.endswith("~"):
            baseline = -25000
            content = token[1:-1]
        elif token.startswith("^") and token.endswith("^"):
            baseline = 30000
            content = token[1:-1]

        r = p.add_run()
        r.text = content
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.font.bold = is_bold
        r.font.italic = is_italic
        r.font.color.rgb = base_color
        if baseline is not None:
            set_run_baseline(r, baseline)


def set_line_spacing(p, multiple=1.18, space_before=0, space_after=4):
    p.line_spacing = multiple
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)


def add_tab_stops(p, positions_inches):
    """Thêm tab stops vào DrawingML paragraph properties (a:tabLst)."""
    pPr = p._p.get_or_add_pPr()
    old = pPr.find(qn("a:tabLst"))
    if old is not None:
        pPr.remove(old)
    tabLst = etree.SubElement(pPr, qn("a:tabLst"))
    for pos_in in positions_inches:
        tab = etree.SubElement(tabLst, qn("a:tab"))
        tab.set("pos", str(int(pos_in * 914400)))
        tab.set("algn", "l")


def clean_plain(text):
    return re.sub(r'[*_~^]', '', text)


def estimate_p1_lines(q, font_size):
    """Ước lượng số dòng chiếm dụng của 1 câu Phần I trên bề rộng 12.233 in."""
    chars_per_line = int(12.233 * 72 / (font_size * 0.48))
    stem_lines = q["stem"].strip().split("\n")
    total = 0
    for idx, ln in enumerate(stem_lines):
        plain = clean_plain(ln)
        if idx == 0:
            plain = f"Câu 18. {plain}"
        total += max(1, math.ceil(len(plain) / chars_per_line))
    opts = q["options"]
    max_opt_len = max(len(clean_plain(f"{k}. {opts[k]}")) for k in "ABCD")
    if max_opt_len <= 17:
        total += 1
    elif max_opt_len <= 37:
        total += 2
    else:
        for k in "ABCD":
            total += max(1, math.ceil(len(clean_plain(f"{k}. {opts[k]}")) / (chars_per_line - 2)))
    return total


def render_p1_block(slide, q_num, q, top_in, height_in, font_size):
    tb = slide.shapes.add_textbox(MARGIN_X, Inches(top_in), CONTENT_W, Inches(height_in))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    lines = q["stem"].strip().split("\n")
    p0 = tf.paragraphs[0]
    set_line_spacing(p0, multiple=1.16, space_before=0, space_after=4)
    r_lbl = p0.add_run()
    r_lbl.text = f"Câu {q_num}. "
    r_lbl.font.name = FONT_NAME
    r_lbl.font.size = Pt(font_size)
    r_lbl.font.bold = True
    r_lbl.font.color.rgb = COLOR_BLACK
    add_rich_runs(p0, lines[0].strip(), font_size=font_size)

    for extra_ln in lines[1:]:
        txt = extra_ln.strip()
        if not txt:
            continue
        p_ex = tf.add_paragraph()
        set_line_spacing(p_ex, multiple=1.14, space_before=1, space_after=3)
        if re.match(r'^(\(\d+\)|\([a-z]\))', txt):
            p_ex.level = 0
            add_rich_runs(p_ex, "   " + txt, font_size=font_size)
        else:
            add_rich_runs(p_ex, txt, font_size=font_size)

    # Render 4 options A, B, C, D
    opts = q["options"]
    max_opt_len = max(len(clean_plain(f"{k}. {opts[k]}")) for k in "ABCD")

    if max_opt_len <= 17:
        p_opt = tf.add_paragraph()
        set_line_spacing(p_opt, multiple=1.18, space_before=6, space_after=2)
        add_tab_stops(p_opt, [3.05, 6.1, 9.15])
        for idx, k in enumerate("ABCD"):
            if idx > 0:
                rt = p_opt.add_run()
                rt.text = "\t"
                rt.font.name = FONT_NAME
                rt.font.size = Pt(font_size)
            rk = p_opt.add_run()
            rk.text = f"{k}. "
            rk.font.name = FONT_NAME
            rk.font.size = Pt(font_size)
            rk.font.bold = True
            rk.font.color.rgb = COLOR_BLACK
            add_rich_runs(p_opt, opts[k], font_size=font_size)
    elif max_opt_len <= 37:
        for r_i, pair in enumerate([("A", "B"), ("C", "D")]):
            p_opt = tf.add_paragraph()
            set_line_spacing(p_opt, multiple=1.18, space_before=(6 if r_i == 0 else 4), space_after=2)
            add_tab_stops(p_opt, [6.15])
            for c_i, k in enumerate(pair):
                if c_i > 0:
                    rt = p_opt.add_run()
                    rt.text = "\t"
                    rt.font.name = FONT_NAME
                    rt.font.size = Pt(font_size)
                rk = p_opt.add_run()
                rk.text = f"{k}. "
                rk.font.name = FONT_NAME
                rk.font.size = Pt(font_size)
                rk.font.bold = True
                rk.font.color.rgb = COLOR_BLACK
                add_rich_runs(p_opt, opts[k], font_size=font_size)
    else:
        for r_i, k in enumerate("ABCD"):
            p_opt = tf.add_paragraph()
            set_line_spacing(p_opt, multiple=1.15, space_before=(5 if r_i == 0 else 3), space_after=2)
            rk = p_opt.add_run()
            rk.text = f"   {k}. "
            rk.font.name = FONT_NAME
            rk.font.size = Pt(font_size)
            rk.font.bold = True
            rk.font.color.rgb = COLOR_BLACK
            add_rich_runs(p_opt, opts[k], font_size=font_size)


def add_speaker_notes(slide, notes_text):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = clean_plain(notes_text)


def add_cover_slide(prs, code):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg_white(slide)

    tb = slide.shapes.add_textbox(Inches(0.8), Inches(1.2), Inches(11.733), Inches(5.3))
    tf = tb.text_frame
    tf.word_wrap = True

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    set_line_spacing(p1, 1.2, 0, 12)
    add_rich_runs(p1, "*LỚP HÓA THẦY TRẦN VĂN THẠNH*", font_size=26, base_bold=True, base_color=COLOR_RED)

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    set_line_spacing(p2, 1.2, 10, 10)
    add_rich_runs(p2, "*ĐỀ KIỂM TRA CUỐI HỌC KÌ I – HÓA HỌC 10*", font_size=36, base_bold=True, base_color=COLOR_BLACK)

    p3 = tf.add_paragraph()
    p3.alignment = PP_ALIGN.CENTER
    set_line_spacing(p3, 1.2, 6, 16)
    add_rich_runs(p3, f"*MÃ ĐỀ: {code}*", font_size=34, base_bold=True, base_color=COLOR_GREEN)

    p4 = tf.add_paragraph()
    p4.alignment = PP_ALIGN.CENTER
    set_line_spacing(p4, 1.3, 6, 14)
    add_rich_runs(
        p4,
        "Cấu trúc chuẩn BGD&ĐT: Phần I (18 câu) – Phần II (4 câu Đúng/Sai) – Phần III (6 câu Trả lời ngắn)\nThời gian làm bài: 50 phút",
        font_size=22,
        base_color=COLOR_BLACK,
    )

    p5 = tf.add_paragraph()
    p5.alignment = PP_ALIGN.CENTER
    set_line_spacing(p5, 1.25, 16, 0)
    add_rich_runs(
        p5,
        "(Cho biết nguyên tử khối: H = 1; Be = 9; C = 12; N = 14; O = 16; F = 19; Na = 23; Mg = 24; Al = 27; Si = 28; P = 31; S = 32; Cl = 35,5; K = 39; Ca = 40; Fe = 56; Cu = 64; Sr = 88; Ba = 137. Thể tích 1 mol khí ở đkc 25^o^C, 1 bar là 24,79 lít).",
        font_size=18,
        base_italic=True,
        base_color=COLOR_GRAY,
    )


def add_section_divider_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg_white(slide)

    tb = slide.shapes.add_textbox(Inches(0.8), Inches(2.4), Inches(11.733), Inches(2.8))
    tf = tb.text_frame
    tf.word_wrap = True

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    set_line_spacing(p1, 1.2, 0, 14)
    add_rich_runs(p1, f"*{title}*", font_size=38, base_bold=True, base_color=COLOR_BLACK)

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    set_line_spacing(p2, 1.3, 6, 0)
    add_rich_runs(p2, f"_{subtitle}_", font_size=24, base_italic=True, base_color=COLOR_GRAY)


def add_p1_slides(prs, p1_questions):
    """
    Phần I: 2 câu / 1 slide đối với các câu ngắn-vừa;
    riêng câu lý thuyết đếm nhiều dòng (stem có >= 4 dòng) trình bày 1 câu / 1 slide để chữ lớn 26pt và không bao giờ tràn.
    """
    idx = 0
    n = len(p1_questions)
    while idx < n:
        q1 = p1_questions[idx]
        q1_multiline = len(q1["stem"].strip().split("\n")) >= 4
        q1_lines_24 = estimate_p1_lines(q1, 24)

        can_pair = False
        if not q1_multiline and idx + 1 < n:
            q2 = p1_questions[idx + 1]
            q2_multiline = len(q2["stem"].strip().split("\n")) >= 4
            q2_lines_24 = estimate_p1_lines(q2, 24)
            if not q2_multiline and (q1_lines_24 + q2_lines_24 <= 12):
                can_pair = True

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_slide_bg_white(slide)

        if can_pair:
            q2 = p1_questions[idx + 1]
            tot_lines = estimate_p1_lines(q1, 25) + estimate_p1_lines(q2, 25)
            fs = 25 if tot_lines <= 10 else (23 if tot_lines <= 12 else 21)
            l1 = estimate_p1_lines(q1, fs)
            l2 = estimate_p1_lines(q2, fs)
            # Chia chiều cao tỉ lệ theo số dòng thực tế để 2 câu dàn đều đẹp mắt
            usable_h = 6.75
            gap = 0.25
            h1 = max(2.6, min(4.2, usable_h * l1 / (l1 + l2)))
            top1 = 0.35
            top2 = top1 + h1 + gap
            h2 = 7.15 - top2

            render_p1_block(slide, idx + 1, q1, top1, h1, fs)
            render_p1_block(slide, idx + 2, q2, top2, h2, fs)

            notes = (
                f"Câu {idx + 1}: Đáp án {q1['answer']}\n{q1['solution']}\n\n"
                f"Câu {idx + 2}: Đáp án {q2['answer']}\n{q2['solution']}"
            )
            add_speaker_notes(slide, notes)
            idx += 2
        else:
            # 1 câu / 1 slide (câu đếm dài hoặc câu lẻ cuối)
            fs = 25 if estimate_p1_lines(q1, 25) <= 11 else 23
            render_p1_block(slide, idx + 1, q1, 0.40, 6.70, fs)
            notes = f"Câu {idx + 1}: Đáp án {q1['answer']}\n{q1['solution']}"
            add_speaker_notes(slide, notes)
            idx += 1


def add_p2_slides(prs, p2_questions):
    """Phần II: 1 câu Đúng/Sai trên 1 slide, cỡ chữ 22-24pt, có ô [   ] bên phải mỗi ý."""
    for idx, q in enumerate(p2_questions, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_slide_bg_white(slide)

        # Ước lượng tổng độ dài để chọn font tối ưu (22-24pt) không bao giờ tràn mép dưới
        total_chars = len(clean_plain(q["stem"])) + sum(len(clean_plain(q["items"][k][0])) for k in "abcd")
        fs = 24 if total_chars < 560 else (22 if total_chars < 700 else 20)

        tb = slide.shapes.add_textbox(MARGIN_X, Inches(0.35), CONTENT_W, Inches(6.85))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.05)
        tf.margin_right = Inches(0.05)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)

        lines = q["stem"].strip().split("\n")
        p0 = tf.paragraphs[0]
        set_line_spacing(p0, multiple=1.15, space_before=0, space_after=4)
        r_lbl = p0.add_run()
        r_lbl.text = f"Câu {idx}. "
        r_lbl.font.name = FONT_NAME
        r_lbl.font.size = Pt(fs)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = COLOR_BLACK
        add_rich_runs(p0, lines[0].strip(), font_size=fs)

        for extra_ln in lines[1:]:
            txt = extra_ln.strip()
            if not txt:
                continue
            p_ex = tf.add_paragraph()
            set_line_spacing(p_ex, multiple=1.14, space_before=1, space_after=4)
            add_rich_runs(p_ex, "  " + txt, font_size=fs)

        for k in ["a", "b", "c", "d"]:
            stmt_txt, _ = q["items"][k]
            p_st = tf.add_paragraph()
            set_line_spacing(p_st, multiple=1.15, space_before=6, space_after=4)
            rk = p_st.add_run()
            rk.text = f"  {k}) "
            rk.font.name = FONT_NAME
            rk.font.size = Pt(fs)
            rk.font.bold = True
            rk.font.color.rgb = COLOR_BLACK
            add_rich_runs(p_st, stmt_txt, font_size=fs)
            r_box = p_st.add_run()
            r_box.text = "\u00A0\u00A0[\u00A0\u00A0\u00A0]"
            r_box.font.name = FONT_NAME
            r_box.font.size = Pt(fs)
            r_box.font.bold = True
            r_box.font.color.rgb = COLOR_GRAY

        ans_summary = " | ".join(f"{k}) {'Đúng' if q['items'][k][1] else 'Sai'}" for k in "abcd")
        add_speaker_notes(slide, f"Phần II - Câu {idx}: {ans_summary}\n\n{q['solution']}")


def add_p3_slides(prs, p3_questions):
    """Phần III: 1 câu Trả lời ngắn / 1 slide, cỡ chữ 28pt, để trống ~55% phía dưới cho thầy chữa bài."""
    for idx, q in enumerate(p3_questions, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_slide_bg_white(slide)

        char_len = len(clean_plain(q["stem"]))
        fs = 28 if char_len <= 240 else 26

        tb = slide.shapes.add_textbox(MARGIN_X, Inches(0.40), CONTENT_W, Inches(4.0))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.05)
        tf.margin_right = Inches(0.05)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)

        p0 = tf.paragraphs[0]
        set_line_spacing(p0, multiple=1.22, space_before=0, space_after=14)
        r_lbl = p0.add_run()
        r_lbl.text = f"Câu {idx}. "
        r_lbl.font.name = FONT_NAME
        r_lbl.font.size = Pt(fs)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = COLOR_BLACK
        add_rich_runs(p0, q["stem"].strip(), font_size=fs)

        p_ans = tf.add_paragraph()
        set_line_spacing(p_ans, multiple=1.2, space_before=14, space_after=0)
        add_rich_runs(p_ans, "*Trả lời:* ........................................", font_size=fs, base_color=COLOR_BLACK)

        add_speaker_notes(slide, f"Phần III - Câu {idx}: Đáp án = {q['answer']}\n\n{q['solution']}")


def add_answer_key_slide(prs, variant):
    """Slide cuối cùng: Bảng đáp án tổng hợp toàn bộ Mã đề 101 rõ nét trên Tivi 65 inch."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg_white(slide)

    tb = slide.shapes.add_textbox(MARGIN_X, Inches(0.30), CONTENT_W, Inches(6.95))
    tf = tb.text_frame
    tf.word_wrap = True

    p_title = tf.paragraphs[0]
    p_title.alignment = PP_ALIGN.CENTER
    set_line_spacing(p_title, 1.15, 0, 12)
    add_rich_runs(p_title, f"*BẢNG ĐÁP ÁN TỔNG HỢP – MÃ ĐỀ {variant['code']}*", font_size=28, base_bold=True, base_color=COLOR_GREEN)

    # Phần I (3 hàng x 6 cột)
    p_h1 = tf.add_paragraph()
    set_line_spacing(p_h1, 1.15, 4, 6)
    add_rich_runs(p_h1, "*PHẦN I. Trắc nghiệm nhiều phương án lựa chọn (4,5 điểm):*", font_size=22, base_bold=True, base_color=COLOR_BLACK)

    p1 = variant["p1"]
    for row_start in range(0, len(p1), 6):
        p = tf.add_paragraph()
        set_line_spacing(p, 1.18, 2, 4)
        add_tab_stops(p, [2.05, 4.10, 6.15, 8.20, 10.25])
        for offset in range(6):
            idx = row_start + offset
            if idx >= len(p1):
                break
            if offset > 0:
                rt = p.add_run()
                rt.text = "\t"
                rt.font.name = FONT_NAME
                rt.font.size = Pt(22)
            rn = p.add_run()
            rn.text = f"Câu {idx + 1:02d}: "
            rn.font.name = FONT_NAME
            rn.font.size = Pt(22)
            rn.font.bold = True
            rn.font.color.rgb = COLOR_BLACK
            ra = p.add_run()
            ra.text = p1[idx]["answer"]
            ra.font.name = FONT_NAME
            ra.font.size = Pt(22)
            ra.font.bold = True
            ra.font.color.rgb = COLOR_RED

    # Phần II
    p_h2 = tf.add_paragraph()
    set_line_spacing(p_h2, 1.15, 12, 6)
    add_rich_runs(p_h2, "*PHẦN II. Trắc nghiệm Đúng / Sai (4,0 điểm):*", font_size=22, base_bold=True, base_color=COLOR_BLACK)

    for idx, q in enumerate(variant["p2"], start=1):
        p = tf.add_paragraph()
        set_line_spacing(p, 1.18, 2, 4)
        add_tab_stops(p, [1.8, 4.3, 6.8, 9.3])
        rc = p.add_run()
        rc.text = f"Câu {idx}:"
        rc.font.name = FONT_NAME
        rc.font.size = Pt(22)
        rc.font.bold = True
        rc.font.color.rgb = COLOR_BLACK
        for k in ["a", "b", "c", "d"]:
            rt = p.add_run()
            rt.text = "\t"
            rt.font.name = FONT_NAME
            rt.font.size = Pt(22)
            rk = p.add_run()
            rk.text = f"{k}) "
            rk.font.name = FONT_NAME
            rk.font.size = Pt(22)
            rk.font.bold = True
            rk.font.color.rgb = COLOR_BLACK
            rv = p.add_run()
            rv.text = "Đúng" if q["items"][k][1] else "Sai"
            rv.font.name = FONT_NAME
            rv.font.size = Pt(22)
            rv.font.bold = True
            rv.font.color.rgb = COLOR_RED if q["items"][k][1] else COLOR_BLACK

    # Phần III
    p_h3 = tf.add_paragraph()
    set_line_spacing(p_h3, 1.15, 12, 6)
    add_rich_runs(p_h3, "*PHẦN III. Trắc nghiệm Trả lời ngắn (1,5 điểm):*", font_size=22, base_bold=True, base_color=COLOR_BLACK)

    p3_p = tf.add_paragraph()
    set_line_spacing(p3_p, 1.2, 2, 4)
    add_tab_stops(p3_p, [2.05, 4.10, 6.15, 8.20, 10.25])
    for idx, q in enumerate(variant["p3"]):
        if idx > 0:
            rt = p3_p.add_run()
            rt.text = "\t"
            rt.font.name = FONT_NAME
            rt.font.size = Pt(22)
        rn = p3_p.add_run()
        rn.text = f"Câu {idx + 1}: "
        rn.font.name = FONT_NAME
        rn.font.size = Pt(22)
        rn.font.bold = True
        rn.font.color.rgb = COLOR_BLACK
        ra = p3_p.add_run()
        ra.text = str(q["answer"])
        ra.font.name = FONT_NAME
        ra.font.size = Pt(22)
        ra.font.bold = True
        ra.font.color.rgb = COLOR_RED


def build_ma101_variant():
    """Tái tạo chính xác tuyệt đối Mã đề 101 (seed=2026109) khớp 100% file Word và Excel đã xuất."""
    seed = 2026101
    while True:
        var = shuffler.shuffle_exam_variant("101", seed)
        ans_seq = [q["answer"] for q in var["p1"]]
        p1_dist = {k: ans_seq.count(k) for k in "ABCD"}
        has_triple = any(ans_seq[i] == ans_seq[i + 1] == ans_seq[i + 2] for i in range(len(ans_seq) - 2))
        if all(4 <= v <= 5 for v in p1_dist.values()) and not has_triple:
            break
        seed += 1
    assert seed == 2026109, f"Unexpected seed {seed} for Ma 101"
    return var


def main():
    variant = build_ma101_variant()

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    add_cover_slide(prs, variant["code"])
    add_section_divider_slide(
        prs,
        "PHẦN I. TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN",
        "18 câu hỏi (4,5 điểm) – Mỗi câu thí sinh chỉ chọn một phương án đúng",
    )
    add_p1_slides(prs, variant["p1"])

    add_section_divider_slide(
        prs,
        "PHẦN II. TRẮC NGHIỆM ĐÚNG – SAI",
        "4 câu hỏi (4,0 điểm) – Trong mỗi ý a), b), c), d), chọn Đúng hoặc Sai",
    )
    add_p2_slides(prs, variant["p2"])

    add_section_divider_slide(
        prs,
        "PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN",
        "6 câu hỏi (1,5 điểm) – Ghi kết quả số vào ô trả lời",
    )
    add_p3_slides(prs, variant["p3"])

    add_answer_key_slide(prs, variant)

    out_path = r"c:\Antigravity_Thanh\San_Pham\Bo_3_Ma_De_HK1_Hoa_10_ChuanBGD\De_Kiem_Tra_HK1_Hoa_10_ChuanBGD_Ma101_TrinhChieu_Tivi_16x9.pptx"
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    prs.save(out_path)
    print(f"Saved PPTX: {out_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
