# -*- coding: utf-8 -*-
"""
Script tạo bài giảng PowerPoint KHTN 9 - Bài 45: DI TRUYỀN LIÊN KẾT
Áp dụng đúng chuẩn mẫu thiết kế (Dark Purple #2B0348, Header 2 tầng,
Thẻ nội dung có bóng khối lệch, Hỏi-Đáp tương tác, Bảng 45.1, Em đã học,
Em có thể, Câu hỏi luyện tập, Em có biết, Slide Cảm ơn) kèm hiệu ứng trình chiếu.
"""

import os
from lxml import etree
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn

# ===================== PATHS =====================
BASE_TEMPLATE = r"C:\Users\Admin\.gemini\antigravity\brain\919ca7c6-e8aa-4d45-bda1-89e405acc594\scratch\base_template_clean.pptx"
ASSETS_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\919ca7c6-e8aa-4d45-bda1-89e405acc594\scratch\extracted_assets"
CROPPED_DIR = r"C:\Users\Admin\.gemini\antigravity\brain\919ca7c6-e8aa-4d45-bda1-89e405acc594\scratch\cropped"
IMG_FLY_FULL = r"C:\Users\Admin\.gemini\antigravity\brain\919ca7c6-e8aa-4d45-bda1-89e405acc594\drosophila_wildtype_vs_ebony_vestigial_1798040788663.jpg"
IMG_LOGO_KNTT = os.path.join(ASSETS_DIR, "s1_pic2.png")
IMG_Q_CLOUD = os.path.join(ASSETS_DIR, "s3_pic3.png")
IMG_FLY_GRAY = os.path.join(CROPPED_DIR, "fly_gray_long.png")
IMG_FLY_BLACK = os.path.join(CROPPED_DIR, "fly_black_short.png")
IMG_AG_1 = os.path.join(CROPPED_DIR, "ag_1_gene_map.png")
IMG_AG_2 = os.path.join(CROPPED_DIR, "ag_2_crops_shield.png")
IMG_AG_3 = os.path.join(CROPPED_DIR, "ag_3_seedling_lab.png")

OUT_PPTX = r"c:\Antigravity_Thanh\San_Pham\KHTN9_Bai45_Di_Truyen_Lien_Ket.pptx"

# ===================== COLOR PALETTE (FROM SAMPLE) =====================
C_BG_DARK    = RGBColor(0x2B, 0x03, 0x48)
C_PURPLE_MID = RGBColor(0x76, 0x37, 0x88)
C_RED_BRIGHT = RGBColor(0xEF, 0x05, 0x0C)
C_CRIMSON    = RGBColor(0xB0, 0x1E, 0x4C)
C_BLUE_ACC   = RGBColor(0x05, 0x65, 0xFA)
C_CYAN       = RGBColor(0x0B, 0xE1, 0xFF)
C_HEADER_L1  = RGBColor(0xCD, 0xE0, 0xFE)
C_HEADER_L2  = RGBColor(0xFB, 0xFF, 0xD5)
C_HEADER_TXT = RGBColor(0xC0, 0x00, 0x00)
C_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
C_BLACK      = RGBColor(0x11, 0x11, 0x11)
C_YELLOW     = RGBColor(0xFF, 0xFF, 0x00)
C_GOLD       = RGBColor(0xFF, 0xC0, 0x00)
C_CYAN_BOX   = RGBColor(0xCE, 0xF9, 0xFF)
C_LAVENDER   = RGBColor(0xEB, 0xD9, 0xF9)
C_PINK_BG    = RGBColor(0xFC, 0xE4, 0xEC)
C_TABLE_ROW1 = RGBColor(0xD6, 0xF5, 0xFF)
C_TABLE_ROW2 = RGBColor(0xF0, 0xFB, 0xFF)
C_CHR_RED    = RGBColor(0xD6, 0x28, 0x28)
C_CHR_BLUE   = RGBColor(0x1D, 0x4E, 0xD8)
C_RULE_BLUE  = RGBColor(0x99, 0xE2, 0xFF)
C_PILL_BG    = RGBColor(0xFF, 0xE0, 0x82)

FONT_MAIN = "Arial"

# ===================== LAYOUT & XML HELPERS =====================
def get_layout(prs, name):
    for l in prs.slide_masters[0].slide_layouts:
        if l.name == name:
            return l
    return prs.slide_masters[0].slide_layouts[-1]

def add_clean_slide(prs, layout_name="Blank"):
    slide = prs.slides.add_slide(get_layout(prs, layout_name))
    for ph in list(slide.placeholders):
        el = ph._element
        el.getparent().remove(el)
    return slide

def set_dashed_border(shape, color=C_BLACK, width_pt=1.5, dash="sysDash"):
    shape.line.color.rgb = color
    shape.line.width = Pt(width_pt)
    ln = shape.line._get_or_add_ln()
    prstDash = etree.SubElement(ln, qn("a:prstDash"))
    prstDash.set("val", dash)

def set_no_line(shape):
    shape.line.fill.background()

def set_round_radius(shape, adj_val=0.08):
    try:
        shape.adjustments[0] = adj_val
    except Exception:
        pass

def add_rect(slide, left, top, width, height, fill_color=None, line_color=None, line_w=1.5, rounded=False, radius=0.08, dashed=False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Cm(left), Cm(top), Cm(width), Cm(height))
    if rounded:
        set_round_radius(sh, radius)
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        if dashed:
            set_dashed_border(sh, line_color, line_w)
        else:
            sh.line.color.rgb = line_color
            sh.line.width = Pt(line_w)
    else:
        set_no_line(sh)
    sh.text_frame.word_wrap = True
    return sh

def add_textbox(slide, left, top, width, height, text="", font_size=24, bold=False, italic=False,
                color=C_WHITE, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.18):
    tb = slide.shapes.add_textbox(Cm(left), Cm(top), Cm(width), Cm(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Cm(0.15)
    tf.margin_right = Cm(0.15)
    tf.margin_top = Cm(0.06)
    tf.margin_bottom = Cm(0.06)
    if text:
        lines = text.split("\n")
        for idx, line in enumerate(lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            r = p.add_run()
            r.text = line
            r.font.name = FONT_MAIN
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color
    return tb

def add_rich_paragraph(tf, segments, align=PP_ALIGN.LEFT, space_after=6, space_before=0, line_spacing=1.20, first=False):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(space_after)
    p.space_before = Pt(space_before)
    p.line_spacing = line_spacing
    for seg in segments:
        txt, sz, b, it, col = seg[:5]
        script = seg[5] if len(seg) > 5 else None
        r = p.add_run()
        r.text = txt
        r.font.name = FONT_MAIN
        r.font.size = Pt(sz)
        r.font.bold = b
        r.font.italic = it
        r.font.color.rgb = col
        if script == "sub":
            r._r.get_or_add_rPr().set("baseline", "-25000")
        elif script == "sup":
            r._r.get_or_add_rPr().set("baseline", "30000")
    return p

def add_header(slide, title_l1, title_l2=None):
    sh1 = add_rect(slide, 0, 0, 33.87, 1.50, fill_color=C_HEADER_L1)
    tf1 = sh1.text_frame
    tf1.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf1.margin_left = Cm(1.0)
    tf1.margin_top = Cm(0.02); tf1.margin_bottom = Cm(0.02)
    p1 = tf1.paragraphs[0]; p1.alignment = PP_ALIGN.LEFT
    r1 = p1.add_run(); r1.text = title_l1
    r1.font.name = FONT_MAIN; r1.font.size = Pt(29); r1.font.bold = True; r1.font.color.rgb = C_HEADER_TXT

    if title_l2:
        sh2 = add_rect(slide, 0, 1.50, 33.87, 1.22, fill_color=C_HEADER_L2)
        tf2 = sh2.text_frame
        tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf2.margin_left = Cm(1.8)
        tf2.margin_top = Cm(0.02); tf2.margin_bottom = Cm(0.02)
        p2 = tf2.paragraphs[0]; p2.alignment = PP_ALIGN.LEFT
        r2 = p2.add_run(); r2.text = title_l2
        r2.font.name = FONT_MAIN; r2.font.size = Pt(23); r2.font.bold = True; r2.font.color.rgb = C_HEADER_TXT

def add_shadow_card(slide, left, top, width, height, fill_color=C_WHITE, shadow_color=C_PURPLE_MID,
                    offset=0.20, radius=0.07, line_color=None, dashed=False):
    sh_bg = add_rect(slide, left + offset, top + offset, width, height,
                     fill_color=shadow_color, rounded=True, radius=radius)
    sh_fg = add_rect(slide, left, top, width, height,
                     fill_color=fill_color, line_color=line_color, line_w=1.5,
                     rounded=True, radius=radius, dashed=dashed)
    return sh_bg, sh_fg

def add_answer_pill(slide, left, top, width=4.4, height=1.05, text="Trả lời", bg_color=C_PILL_BG, txt_color=C_BLACK):
    sh = add_rect(slide, left, top, width, height, fill_color=bg_color, line_color=C_GOLD, line_w=1.5, rounded=True, radius=0.45)
    tf = sh.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_top = Cm(0.02); tf.margin_bottom = Cm(0.02)
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    r.font.name = FONT_MAIN; r.font.size = Pt(22); r.font.bold = True; r.font.color.rgb = txt_color
    return sh

def add_arrow_line(slide, x1, y1, x2, y2, color=C_BLACK, width_pt=2.5, head=True):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Cm(x1), Cm(y1), Cm(x2), Cm(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width_pt)
    if head:
        ln = conn.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return conn

def add_click_animations(slide, shape_groups):
    if not shape_groups:
        return
    P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
    def p_el(tag, attrib=None):
        return etree.Element(f"{{{P_NS}}}{tag}", attrib or {})

    timing = p_el("timing")
    tnLst = etree.SubElement(timing, f"{{{P_NS}}}tnLst")
    par_root = etree.SubElement(tnLst, f"{{{P_NS}}}par")
    cTn_root = etree.SubElement(par_root, f"{{{P_NS}}}cTn", {"id": "1", "dur": "indefinite", "restart": "never", "nodeType": "tmRoot"})
    child_root = etree.SubElement(cTn_root, f"{{{P_NS}}}childTnLst")
    seq = etree.SubElement(child_root, f"{{{P_NS}}}seq", {"concurrent": "1", "nextAc": "seek"})
    cTn_seq = etree.SubElement(seq, f"{{{P_NS}}}cTn", {"id": "2", "dur": "indefinite", "nodeType": "mainSeq"})
    child_seq = etree.SubElement(cTn_seq, f"{{{P_NS}}}childTnLst")

    nid = 3
    for grp in shape_groups:
        shapes = [s for s in grp if s is not None]
        if not shapes:
            continue
        par_click = etree.SubElement(child_seq, f"{{{P_NS}}}par")
        cTn_click = etree.SubElement(par_click, f"{{{P_NS}}}cTn", {"id": str(nid), "fill": "hold"}); nid += 1
        st_click = etree.SubElement(cTn_click, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st_click, f"{{{P_NS}}}cond", {"delay": "indefinite"})
        ch_click = etree.SubElement(cTn_click, f"{{{P_NS}}}childTnLst")

        par_grp = etree.SubElement(ch_click, f"{{{P_NS}}}par")
        cTn_grp = etree.SubElement(par_grp, f"{{{P_NS}}}cTn", {"id": str(nid), "fill": "hold"}); nid += 1
        st_grp = etree.SubElement(cTn_grp, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st_grp, f"{{{P_NS}}}cond", {"delay": "0"})
        ch_grp = etree.SubElement(cTn_grp, f"{{{P_NS}}}childTnLst")

        for idx, sh in enumerate(shapes):
            spid = str(sh.shape_id)
            par_eff = etree.SubElement(ch_grp, f"{{{P_NS}}}par")
            node_type = "clickEffect" if idx == 0 else "withEffect"
            cTn_eff = etree.SubElement(par_eff, f"{{{P_NS}}}cTn", {
                "id": str(nid), "presetID": "10", "presetClass": "entr", "presetSubtype": "0",
                "fill": "hold", "nodeType": node_type
            }); nid += 1
            st_eff = etree.SubElement(cTn_eff, f"{{{P_NS}}}stCondLst")
            etree.SubElement(st_eff, f"{{{P_NS}}}cond", {"delay": "0"})
            ch_eff = etree.SubElement(cTn_eff, f"{{{P_NS}}}childTnLst")

            set_el = etree.SubElement(ch_eff, f"{{{P_NS}}}set")
            cBhvr = etree.SubElement(set_el, f"{{{P_NS}}}cBhvr")
            cTn_s = etree.SubElement(cBhvr, f"{{{P_NS}}}cTn", {"id": str(nid), "dur": "1", "fill": "hold"}); nid += 1
            st_s = etree.SubElement(cTn_s, f"{{{P_NS}}}stCondLst")
            etree.SubElement(st_s, f"{{{P_NS}}}cond", {"delay": "0"})
            tgt = etree.SubElement(cBhvr, f"{{{P_NS}}}tgtEl")
            etree.SubElement(tgt, f"{{{P_NS}}}spTgt", {"spid": spid})
            attr = etree.SubElement(cBhvr, f"{{{P_NS}}}attrNameLst")
            an = etree.SubElement(attr, f"{{{P_NS}}}attrName"); an.text = "style.visibility"
            to = etree.SubElement(set_el, f"{{{P_NS}}}to")
            etree.SubElement(to, f"{{{P_NS}}}strVal", {"val": "visible"})

            animEff = etree.SubElement(ch_eff, f"{{{P_NS}}}animEffect", {"transition": "in", "filter": "fade"})
            cBhvr2 = etree.SubElement(animEff, f"{{{P_NS}}}cBhvr")
            etree.SubElement(cBhvr2, f"{{{P_NS}}}cTn", {"id": str(nid), "dur": "350"}); nid += 1
            tgt2 = etree.SubElement(cBhvr2, f"{{{P_NS}}}tgtEl")
            etree.SubElement(tgt2, f"{{{P_NS}}}spTgt", {"spid": spid})

    prev = etree.SubElement(seq, f"{{{P_NS}}}prevCondLst")
    etree.SubElement(prev, f"{{{P_NS}}}cond", {"evt": "onPrev", "delay": "0"}).append(
        etree.Element(f"{{{P_NS}}}tgtEl"))
    prev[0][0].append(etree.Element(f"{{{P_NS}}}sldTgt"))
    nxt = etree.SubElement(seq, f"{{{P_NS}}}nextCondLst")
    etree.SubElement(nxt, f"{{{P_NS}}}cond", {"evt": "onNext", "delay": "0"}).append(
        etree.Element(f"{{{P_NS}}}tgtEl"))
    nxt[0][0].append(etree.Element(f"{{{P_NS}}}sldTgt"))

    sld = slide._element
    old = sld.find(f"{{{P_NS}}}timing")
    if old is not None:
        sld.remove(old)
    sld.append(timing)

# ===================== CHROMOSOME VECTOR DRAWING HELPER =====================
def draw_chrom_rod(slide, x, y, allele_top, allele_bot, color, label_side="left", h=2.0, w=0.40, font_sz=18):
    created = []
    rod = add_rect(slide, x, y, w, h, fill_color=color, line_color=C_BLACK, line_w=1.0, rounded=True, radius=0.45)
    created.append(rod)
    dot_d = w * 0.52
    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Cm(x + (w - dot_d)/2), Cm(y + h*0.67), Cm(dot_d), Cm(dot_d))
    dot.fill.solid(); dot.fill.fore_color.rgb = C_WHITE
    set_no_line(dot)
    created.append(dot)
    for ly in [y + h*0.24, y + h*0.52]:
        tk = add_rect(slide, x + 0.04, ly, w - 0.08, 0.05, fill_color=C_WHITE)
        created.append(tk)
    lx = (x - 0.72) if label_side == "left" else (x + w + 0.05)
    al = PP_ALIGN.RIGHT if label_side == "left" else PP_ALIGN.LEFT
    t1 = add_textbox(slide, lx, y + h*0.02, 0.68, 0.70, allele_top, font_size=font_sz, bold=True, color=C_BLACK, align=al)
    t2 = add_textbox(slide, lx, y + h*0.35, 0.68, 0.70, allele_bot, font_size=font_sz, bold=True, color=C_BLACK, align=al)
    created.extend([t1, t2])
    return created

def draw_chrom_pair(slide, cx, y, left_alleles, right_alleles, left_col, right_col, h=2.0, w=0.40, gap=0.22, font_sz=18):
    x_left = cx - gap/2 - w
    x_right = cx + gap/2
    s1 = draw_chrom_rod(slide, x_left, y, left_alleles[0], left_alleles[1], left_col, "left", h, w, font_sz)
    s2 = draw_chrom_rod(slide, x_right, y, right_alleles[0], right_alleles[1], right_col, "right", h, w, font_sz)
    return s1 + s2

# ===================== BUILD PRESENTATION =====================
def build():
    prs = Presentation(BASE_TEMPLATE)

    # =========================================================================
    # SLIDE 1: BÌA BÀI HỌC (Layout Title)
    # =========================================================================
    s1 = add_clean_slide(prs, "Title")
    s1.shapes.add_picture(IMG_LOGO_KNTT, Cm(0.60), Cm(0.41), Cm(3.6), Cm(3.6))
    add_textbox(s1, 0.90, 4.30, 12.0, 1.2, "BÀI 45", font_size=30, bold=True, color=C_YELLOW)
    add_textbox(s1, 0.85, 5.45, 19.5, 4.8, "DI TRUYỀN\nLIÊN KẾT", font_size=56, bold=True, color=C_CYAN, line_spacing=1.1)
    add_rect(s1, 1.05, 10.95, 7.2, 0.08, fill_color=C_CYAN)
    add_textbox(s1, 1.05, 11.55, 14.0, 2.4, "LỚP KHOA HỌC TỰ NHIÊN\nCÔ CHÂU – THẦY THẠNH",
                font_size=22, bold=True, color=C_WHITE, line_spacing=1.35)

    # =========================================================================
    # SLIDE 2: MỤC TIÊU BÀI HỌC & KHỞI ĐỘNG
    # =========================================================================
    s2 = add_clean_slide(prs, "Blank")
    add_header(s2, "BÀI 45: DI TRUYỀN LIÊN KẾT", "Mục tiêu bài học & Khởi động")

    # Trái: Thẻ Mục tiêu
    add_shadow_card(s2, 1.0, 3.3, 15.2, 14.4, fill_color=C_WHITE, shadow_color=C_PURPLE_MID, offset=0.22)
    pill_mt = add_rect(s2, 1.7, 3.85, 9.4, 1.15, fill_color=C_BLUE_ACC, rounded=True, radius=0.45)
    tf_pmt = pill_mt.text_frame; tf_pmt.vertical_anchor = MSO_ANCHOR.MIDDLE; tf_pmt.margin_top = Cm(0.02); tf_pmt.margin_bottom = Cm(0.02)
    add_rich_paragraph(tf_pmt, [("MỤC TIÊU BÀI HỌC", 21, True, False, C_WHITE)], align=PP_ALIGN.CENTER, space_after=0, first=True)

    tb_mt = add_textbox(s2, 1.6, 5.55, 14.0, 11.2)
    tf_mt = tb_mt.text_frame
    add_rich_paragraph(tf_mt, [
        ("❖ ", 23, True, False, C_PURPLE_MID),
        ("Dựa vào sơ đồ phép lai, trình bày được ", 23, False, False, C_BLACK),
        ("khái niệm di truyền liên kết", 23, True, False, C_PURPLE_MID),
        (" và ", 23, False, False, C_BLACK),
        ("phân biệt với quy luật phân li độc lập.", 23, True, False, C_BLUE_ACC),
    ], space_after=18, line_spacing=1.35, first=True)
    add_rich_paragraph(tf_mt, [
        ("❖ ", 23, True, False, C_PURPLE_MID),
        ("Nêu được một số ", 23, False, False, C_BLACK),
        ("ứng dụng về di truyền liên kết", 23, True, False, C_HEADER_TXT),
        (" trong thực tiễn.", 23, False, False, C_BLACK),
    ], space_after=8, line_spacing=1.35)

    # Phải: Khởi động + Hình 2 con ruồi giấm
    add_rect(s2, 17.2, 3.3, 15.7, 14.4, fill_color=RGBColor(0x3B, 0x0A, 0x63), line_color=C_YELLOW, line_w=2.0, rounded=True, radius=0.06, dashed=True)
    pill_kd = add_rect(s2, 18.0, 3.85, 6.6, 1.15, fill_color=C_YELLOW, rounded=True, radius=0.45)
    tf_pkd = pill_kd.text_frame; tf_pkd.vertical_anchor = MSO_ANCHOR.MIDDLE; tf_pkd.margin_top = Cm(0.02); tf_pkd.margin_bottom = Cm(0.02)
    add_rich_paragraph(tf_pkd, [("KHỞI ĐỘNG", 21, True, False, C_BLACK)], align=PP_ALIGN.CENTER, space_after=0, first=True)
    s2.shapes.add_picture(IMG_Q_CLOUD, Cm(30.2), Cm(3.5), Cm(2.2), Cm(2.2))

    tb_kd = add_textbox(s2, 17.8, 5.25, 14.5, 5.3)
    tf_kd = tb_kd.text_frame
    add_rich_paragraph(tf_kd, [
        ("Khi làm thí nghiệm trên ruồi giấm, quan sát thấy có hiện tượng tính trạng ", 19.5, False, True, C_WHITE),
        ("thân xám", 19.5, True, True, C_YELLOW),
        (" thường di truyền cùng ", 19.5, False, True, C_WHITE),
        ("cánh dài", 19.5, True, True, C_YELLOW),
        (", tính trạng ", 19.5, False, True, C_WHITE),
        ("thân đen", 19.5, True, True, C_CYAN),
        (" thường di truyền cùng ", 19.5, False, True, C_WHITE),
        ("cánh cụt.", 19.5, True, True, C_CYAN),
        (" Đây là hiện tượng gì?", 19.5, True, True, C_YELLOW),
    ], line_spacing=1.24, first=True)

    add_rect(s2, 18.1, 10.95, 13.9, 6.2, fill_color=C_WHITE, rounded=True, radius=0.06)
    s2.shapes.add_picture(IMG_FLY_FULL, Cm(19.6), Cm(11.10), height=Cm(4.9))
    add_textbox(s2, 18.3, 16.10, 6.7, 0.85, "Thân xám, cánh dài", font_size=18, bold=True, color=C_PURPLE_MID, align=PP_ALIGN.CENTER)
    add_textbox(s2, 25.1, 16.10, 6.7, 0.85, "Thân đen, cánh cụt", font_size=18, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    # =========================================================================
    # SLIDE 3: I.1 THÍ NGHIỆM CỦA MORGAN – GIỚI THIỆU & ĐỐI TƯỢNG
    # =========================================================================
    s3 = add_clean_slide(prs, "Blank")
    add_header(s3, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "1. Thí nghiệm của Morgan")

    add_shadow_card(s3, 1.5, 3.2, 30.8, 4.1, fill_color=C_WHITE, shadow_color=C_PURPLE_MID, offset=0.20)
    tb3 = add_textbox(s3, 2.2, 3.55, 29.4, 3.4)
    add_rich_paragraph(tb3.text_frame, [
        ("Thomas Hunt Morgan (1866 – 1945)", 23.5, True, False, C_HEADER_TXT),
        (" là nhà di truyền học người Mĩ. Ông là người đầu tiên phát hiện ", 23.5, False, False, C_BLACK),
        ("hiện tượng di truyền liên kết trên ruồi giấm", 23.5, True, False, C_PURPLE_MID),
        (" vào năm ", 23.5, False, False, C_BLACK),
        ("1910.", 23.5, True, False, C_BLUE_ACC),
    ], line_spacing=1.32, first=True)

    add_shadow_card(s3, 3.2, 8.1, 12.0, 9.7, fill_color=C_WHITE, shadow_color=C_CYAN, offset=0.20)
    s3.shapes.add_picture(IMG_FLY_GRAY, Cm(5.5), Cm(8.45), height=Cm(7.5))
    add_textbox(s3, 3.5, 16.25, 11.4, 1.15, "Ruồi thân xám, cánh dài", font_size=24, bold=True, color=C_BLUE_ACC, align=PP_ALIGN.CENTER)

    add_textbox(s3, 15.6, 11.6, 2.6, 2.0, "×", font_size=54, bold=True, color=C_YELLOW, align=PP_ALIGN.CENTER)

    add_shadow_card(s3, 18.6, 8.1, 12.0, 9.7, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.20)
    s3.shapes.add_picture(IMG_FLY_BLACK, Cm(20.9), Cm(8.45), height=Cm(7.5))
    add_textbox(s3, 18.9, 16.25, 11.4, 1.15, "Ruồi thân đen, cánh cụt", font_size=24, bold=True, color=C_HEADER_TXT, align=PP_ALIGN.CENTER)

    # =========================================================================
    # SLIDE 4: CÁCH TIẾN HÀNH VÀ KẾT QUẢ THÍ NGHIỆM CỦA MORGAN
    # =========================================================================
    s4 = add_clean_slide(prs, "Blank")
    add_header(s4, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "1. Thí nghiệm của Morgan")

    add_textbox(s4, 1.5, 3.05, 30.8, 1.0, "Cách tiến hành và kết quả thí nghiệm của Morgan:", font_size=25, bold=True, color=C_YELLOW)
    add_shadow_card(s4, 1.5, 4.25, 30.8, 13.7, fill_color=RGBColor(0xE3, 0xF4, 0xFF), shadow_color=C_CYAN, offset=0.22)

    b_ptc = add_rect(s4, 2.3, 5.0, 2.4, 1.3, fill_color=C_BLUE_ACC, rounded=True, radius=0.25)
    b_ptc.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_rich_paragraph(b_ptc.text_frame, [("P", 24, True, False, C_WHITE), ("tc", 16, True, False, C_WHITE, "sub")], align=PP_ALIGN.CENTER, space_after=0, first=True)
    t_ptc = add_textbox(s4, 5.2, 5.1, 26.2, 1.2)
    add_rich_paragraph(t_ptc.text_frame, [
        ("Ruồi thân xám, cánh dài    ", 26, True, False, C_BLACK),
        ("×", 28, True, False, C_HEADER_TXT),
        ("    Ruồi thân đen, cánh cụt", 26, True, False, C_BLACK),
    ], first=True)

    g4_2 = []
    arr1 = add_arrow_line(s4, 3.5, 6.45, 3.5, 7.55, color=C_BLUE_ACC, width_pt=3.0)
    b_f1 = add_rect(s4, 2.3, 7.7, 2.4, 1.3, fill_color=C_PURPLE_MID, rounded=True, radius=0.25)
    b_f1.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_rich_paragraph(b_f1.text_frame, [("F", 24, True, False, C_WHITE), ("1", 16, True, False, C_WHITE, "sub")], align=PP_ALIGN.CENTER, space_after=0, first=True)
    t_f1 = add_textbox(s4, 5.2, 7.8, 26.2, 1.2)
    add_rich_paragraph(t_f1.text_frame, [("100% ruồi thân xám, cánh dài", 26, True, False, C_PURPLE_MID)], first=True)
    g4_2.extend([arr1, b_f1, t_f1])

    g4_3 = []
    arr2 = add_arrow_line(s4, 3.5, 9.15, 3.5, 10.25, color=C_PURPLE_MID, width_pt=3.0)
    t_lpt_lbl = add_textbox(s4, 5.2, 9.75, 26.2, 1.0, "Cho ruồi đực F1 lai phân tích:", font_size=23, bold=True, italic=True, color=C_BLUE_ACC)
    t_lpt = add_textbox(s4, 5.2, 10.95, 26.2, 1.3)
    add_rich_paragraph(t_lpt.text_frame, [
        ("♂ F", 26, True, False, C_BLUE_ACC), ("1", 17, True, False, C_BLUE_ACC, "sub"),
        (" ruồi thân xám, cánh dài   ", 25, True, False, C_BLACK),
        ("×", 28, True, False, C_HEADER_TXT),
        ("   ♀ ", 26, True, False, C_CRIMSON),
        ("ruồi thân đen, cánh cụt", 25, True, False, C_BLACK),
    ], first=True)
    g4_3.extend([arr2, t_lpt_lbl, t_lpt])

    g4_4 = []
    arr3 = add_arrow_line(s4, 3.5, 12.4, 3.5, 13.7, color=C_HEADER_TXT, width_pt=3.0)
    b_fa = add_rect(s4, 2.3, 13.9, 2.4, 1.45, fill_color=C_HEADER_TXT, rounded=True, radius=0.25)
    b_fa.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_rich_paragraph(b_fa.text_frame, [("F", 24, True, False, C_WHITE), ("a", 16, True, False, C_WHITE, "sub")], align=PP_ALIGN.CENTER, space_after=0, first=True)

    box_fa = add_rect(s4, 5.2, 13.65, 25.8, 3.0, fill_color=C_WHITE, line_color=C_HEADER_TXT, line_w=2.0, rounded=True, radius=0.1)
    tf_fa = box_fa.text_frame; tf_fa.vertical_anchor = MSO_ANCHOR.MIDDLE; tf_fa.margin_left = Cm(0.4)
    add_rich_paragraph(tf_fa, [
        ("50% ruồi thân xám, cánh dài  :  50% ruồi thân đen, cánh cụt", 24, True, False, C_HEADER_TXT),
    ], align=PP_ALIGN.CENTER, space_after=6, first=True)
    add_rich_paragraph(tf_fa, [("(Tỉ lệ kiểu hình  1 : 1)", 22, True, True, C_BLUE_ACC)], align=PP_ALIGN.CENTER, space_after=0)
    g4_4.extend([arr3, b_fa, box_fa])

    add_click_animations(s4, [g4_2, g4_3, g4_4])

    # =========================================================================
    # SLIDE 5: HOẠT ĐỘNG THẢO LUẬN (3 CÂU HỎI TRANG 194)
    # =========================================================================
    s5 = add_clean_slide(prs, "Blank")
    add_header(s5, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "1. Thí nghiệm của Morgan")

    add_shadow_card(s5, 1.5, 3.2, 30.2, 9.9, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.22)
    s5.shapes.add_picture(IMG_Q_CLOUD, Cm(29.8), Cm(2.85), Cm(2.7), Cm(2.7))

    tb5 = add_textbox(s5, 2.2, 3.6, 27.4, 9.1)
    tf5 = tb5.text_frame
    add_rich_paragraph(tf5, [
        ("Hoạt động trang 194: ", 23, True, False, C_HEADER_TXT),
        ("Dựa vào kết quả thí nghiệm, trả lời các câu hỏi sau:", 23, True, False, C_BLUE_ACC),
    ], space_after=10, first=True)
    add_rich_paragraph(tf5, [
        ("1. ", 22, True, False, C_PURPLE_MID),
        ("Phép lai trên gồm những tính trạng nào?", 22, False, False, C_BLACK),
    ], space_after=10, line_spacing=1.26)
    add_rich_paragraph(tf5, [
        ("2. ", 22, True, False, C_PURPLE_MID),
        ("Trong phép lai trên, nếu các tính trạng di truyền theo quy luật di truyền của Mendel thì kết quả phép lai sẽ có bao nhiêu kiểu hình?", 22, False, False, C_BLACK),
    ], space_after=10, line_spacing=1.26)
    add_rich_paragraph(tf5, [
        ("3. ", 22, True, False, C_PURPLE_MID),
        ("Em có nhận xét gì về sự di truyền của các tính trạng trong phép lai trên?", 22, False, False, C_BLACK),
    ], space_after=4, line_spacing=1.26)

    add_rect(s5, 1.5, 13.85, 30.2, 4.1, fill_color=RGBColor(0x3B, 0x0A, 0x63), line_color=C_CYAN, line_w=1.8, rounded=True, radius=0.08, dashed=True)
    tb5b = add_textbox(s5, 2.1, 14.3, 29.0, 3.3)
    tf5b = tb5b.text_frame
    add_rich_paragraph(tf5b, [
        ("Nhắc lại kết quả lai phân tích:  ", 21, True, False, C_YELLOW),
        ("♂ F", 21, True, False, C_CYAN), ("1", 14, True, False, C_CYAN, "sub"),
        (" thân xám, cánh dài  ×  ♀ thân đen, cánh cụt", 21, False, False, C_WHITE),
    ], space_after=10, first=True)
    add_rich_paragraph(tf5b, [
        ("→  F", 21, True, False, C_YELLOW), ("a", 14, True, False, C_YELLOW, "sub"),
        (":  50% ruồi thân xám, cánh dài  :  50% ruồi thân đen, cánh cụt  (tỉ lệ 1 : 1)", 21, True, False, C_CYAN),
    ])

    # =========================================================================
    # SLIDE 6: TRẢ LỜI CÂU 1 & CÂU 2 TRANG 194
    # =========================================================================
    s6 = add_clean_slide(prs, "Blank")
    add_header(s6, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "1. Thí nghiệm của Morgan")

    # Câu 1
    add_shadow_card(s6, 1.4, 3.05, 31.0, 1.55, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.16)
    tb6_q1 = add_textbox(s6, 2.0, 3.32, 29.8, 1.1)
    add_rich_paragraph(tb6_q1.text_frame, [
        ("Câu 1: ", 22.5, True, False, C_HEADER_TXT),
        ("Phép lai trên gồm những tính trạng nào?", 22.5, True, False, C_BLACK),
    ], first=True)

    p6_1 = add_answer_pill(s6, 14.7, 4.85, 4.4, 0.95)
    a6_1 = add_rect(s6, 1.4, 6.0, 31.0, 2.55, fill_color=C_CYAN_BOX, line_color=C_BLACK, line_w=1.5, rounded=True, radius=0.08, dashed=True)
    tf6_a1 = a6_1.text_frame; tf6_a1.vertical_anchor = MSO_ANCHOR.TOP; tf6_a1.margin_top = Cm(0.3); tf6_a1.margin_left = Cm(0.6); tf6_a1.margin_right = Cm(0.5)
    add_rich_paragraph(tf6_a1, [
        ("Phép lai gồm ", 21, False, False, C_BLACK),
        ("2 cặp tính trạng tương phản:", 21, True, False, C_HEADER_TXT),
        ("   • Màu sắc thân (thân xám – thân đen)   • Chiều dài cánh (cánh dài – cánh cụt).", 21, False, False, C_BLACK),
    ], line_spacing=1.25, first=True)

    # Câu 2
    add_shadow_card(s6, 1.4, 9.0, 31.0, 2.5, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.16)
    tb6_q2 = add_textbox(s6, 2.0, 9.28, 29.8, 2.05)
    add_rich_paragraph(tb6_q2.text_frame, [
        ("Câu 2: ", 22, True, False, C_HEADER_TXT),
        ("Trong phép lai trên, nếu các tính trạng di truyền theo quy luật di truyền của Mendel thì kết quả phép lai sẽ có bao nhiêu kiểu hình?", 22, True, False, C_BLACK),
    ], line_spacing=1.22, first=True)

    p6_2 = add_answer_pill(s6, 14.7, 11.8, 4.4, 0.95)
    a6_2 = add_rect(s6, 1.4, 12.95, 31.0, 5.2, fill_color=C_CYAN_BOX, line_color=C_BLACK, line_w=1.5, rounded=True, radius=0.08, dashed=True)
    tf6_a2 = a6_2.text_frame; tf6_a2.vertical_anchor = MSO_ANCHOR.TOP; tf6_a2.margin_top = Cm(0.35); tf6_a2.margin_left = Cm(0.6); tf6_a2.margin_right = Cm(0.5)
    add_rich_paragraph(tf6_a2, [
        ("• Nếu di truyền theo quy luật ", 21, False, False, C_BLACK),
        ("phân li độc lập của Mendel", 21, True, False, C_BLUE_ACC),
        (", phép lai phân tích 2 cặp tính trạng sẽ thu được ", 21, False, False, C_BLACK),
        ("4 loại kiểu hình với tỉ lệ 1 : 1 : 1 : 1.", 21, True, False, C_HEADER_TXT),
    ], space_after=8, line_spacing=1.24, first=True)
    add_rich_paragraph(tf6_a2, [
        ("• Cụ thể: 25% thân xám, cánh dài : 25% thân xám, cánh cụt : 25% thân đen, cánh dài : 25% thân đen, cánh cụt.", 20, False, True, C_BLACK),
    ], line_spacing=1.24)

    add_click_animations(s6, [[p6_1, a6_1], [p6_2, a6_2]])

    # =========================================================================
    # SLIDE 7: TRẢ LỜI CÂU 3 TRANG 194
    # =========================================================================
    s7 = add_clean_slide(prs, "Blank")
    add_header(s7, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "1. Thí nghiệm của Morgan")

    add_shadow_card(s7, 1.6, 3.3, 30.6, 2.9, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.20)
    s7.shapes.add_picture(IMG_Q_CLOUD, Cm(29.8), Cm(2.9), Cm(2.6), Cm(2.6))
    tb7_q = add_textbox(s7, 2.3, 3.7, 27.0, 2.2)
    add_rich_paragraph(tb7_q.text_frame, [
        ("Câu 3: ", 24, True, False, C_HEADER_TXT),
        ("Em có nhận xét gì về sự di truyền của các tính trạng trong phép lai trên?", 24, True, False, C_BLACK),
    ], line_spacing=1.24, first=True)

    p7 = add_answer_pill(s7, 14.7, 6.65, 4.5, 1.05)
    a7 = add_rect(s7, 1.6, 8.05, 30.6, 9.75, fill_color=C_CYAN_BOX, line_color=C_BLACK, line_w=1.8, rounded=True, radius=0.07, dashed=True)
    tf7 = a7.text_frame; tf7.vertical_anchor = MSO_ANCHOR.TOP; tf7.margin_top = Cm(0.5); tf7.margin_left = Cm(0.8); tf7.margin_right = Cm(0.7)
    add_rich_paragraph(tf7, [("Nhận xét:", 23, True, False, C_HEADER_TXT)], space_after=10, first=True)
    add_rich_paragraph(tf7, [
        ("– Phép lai phân tích chỉ thu được ", 22, False, False, C_BLACK),
        ("2 loại kiểu hình", 22, True, False, C_BLUE_ACC),
        (" với tỉ lệ ", 22, False, False, C_BLACK),
        ("1 : 1", 22, True, False, C_HEADER_TXT),
        (" (50% thân xám, cánh dài : 50% thân đen, cánh cụt) — khác hẳn tỉ lệ 1 : 1 : 1 : 1 của Mendel.", 22, False, False, C_BLACK),
    ], space_after=12, line_spacing=1.32)
    add_rich_paragraph(tf7, [
        ("– Tính trạng ", 22, False, False, C_BLACK),
        ("thân xám luôn di truyền cùng cánh dài", 22, True, False, C_PURPLE_MID),
        (", tính trạng ", 22, False, False, C_BLACK),
        ("thân đen luôn di truyền cùng cánh cụt", 22, True, False, C_PURPLE_MID),
        (" ⇒ hai cặp tính trạng này ", 22, False, False, C_BLACK),
        ("không phân li độc lập mà di truyền cùng nhau.", 22, True, False, C_HEADER_TXT),
    ], line_spacing=1.32)

    add_click_animations(s7, [[p7, a7]])

    # =========================================================================
    # SLIDE 8: 2. GIẢI THÍCH THÍ NGHIỆM (3 BƯỚC LẬP LUẬN)
    # =========================================================================
    s8 = add_clean_slide(prs, "Blank")
    add_header(s8, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "2. Giải thích thí nghiệm")

    steps_s8 = [
        ("1", C_BLUE_ACC, "Xác định tính trạng trội – lặn:",
         [("P thuần chủng, F", 20.5, False, False, C_BLACK), ("1", 14, False, False, C_BLACK, "sub"),
          (" thu được 100% ruồi thân xám, cánh dài ⇒ ", 20.5, False, False, C_BLACK),
          ("thân xám (B), cánh dài (V) là tính trạng trội", 20.5, True, False, C_BLUE_ACC),
          ("; ", 20.5, False, False, C_BLACK),
          ("thân đen (b), cánh cụt (v) là tính trạng lặn.", 20.5, True, False, C_PURPLE_MID)]),
        ("2", C_PURPLE_MID, "Loại trừ quy luật phân li độc lập:",
         [("Nếu phân li độc lập, lai phân tích 1 tính trạng cho tỉ lệ 1 : 1, lai phân tích 2 tính trạng cho tỉ lệ ", 20.5, False, False, C_BLACK),
          ("1 : 1 : 1 : 1", 20.5, True, False, C_HEADER_TXT),
          (". Thực tế chỉ thu được 2 kiểu hình tỉ lệ ", 20.5, False, False, C_BLACK),
          ("1 : 1", 20.5, True, False, C_HEADER_TXT),
          (" ⇒ không di truyền theo quy luật phân li độc lập.", 20.5, False, False, C_BLACK)]),
        ("3", C_HEADER_TXT, "Kết luận về sự liên kết gene:",
         [("Tính trạng thân xám luôn đi cùng cánh dài, thân đen luôn đi cùng cánh cụt ⇒ ", 20.5, False, False, C_BLACK),
          ("hai cặp gene Bb và Vv cùng nằm trên một cặp NST tương đồng", 20.5, True, False, C_HEADER_TXT),
          (" và ", 20.5, False, False, C_BLACK),
          ("di truyền cùng nhau theo quy luật liên kết gene.", 20.5, True, False, C_BLUE_ACC)]),
    ]

    anim_s8 = []
    for idx, (num, col, heading, segs) in enumerate(steps_s8):
        y0 = 3.25 + idx * 5.05
        sh_bg, sh_fg = add_shadow_card(s8, 3.1, y0, 29.3, 4.45, fill_color=C_WHITE, shadow_color=col, offset=0.18)
        badge = add_rect(s8, 1.3, y0 + 1.05, 1.9, 2.3, fill_color=col, rounded=True, radius=0.25)
        badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(badge.text_frame, [(num, 32, True, False, C_WHITE)], align=PP_ALIGN.CENTER, space_after=0, first=True)

        tb = add_textbox(s8, 3.65, y0 + 0.25, 28.2, 4.0)
        tf = tb.text_frame
        add_rich_paragraph(tf, [(heading, 21.5, True, False, col)], space_after=4, first=True)
        add_rich_paragraph(tf, segs, line_spacing=1.22)
        if idx > 0:
            anim_s8.append([sh_bg, sh_fg, badge, tb])

    add_click_animations(s8, anim_s8)

    # =========================================================================
    # SLIDE 9: HÌNH 45.1 (PHẦN 1) – SƠ ĐỒ LAI Ptc -> F1 TRÊN NST
    # =========================================================================
    s9 = add_clean_slide(prs, "Blank")
    add_header(s9, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "2. Giải thích thí nghiệm – Sơ đồ lai (Hình 45.1)")

    add_rect(s9, 1.1, 3.1, 31.6, 14.3, fill_color=C_WHITE, line_color=C_CYAN, line_w=2.0, rounded=True, radius=0.05)

    # Hộp quy ước gene gọn đẹp góc trên phải
    box_qu = add_rect(s9, 21.5, 3.55, 10.6, 3.85, fill_color=C_RULE_BLUE, line_color=C_BLUE_ACC, line_w=1.5, rounded=True, radius=0.14)
    tf_qu = box_qu.text_frame; tf_qu.vertical_anchor = MSO_ANCHOR.TOP; tf_qu.margin_top = Cm(0.32); tf_qu.margin_left = Cm(0.45)
    add_rich_paragraph(tf_qu, [("Quy ước gene:", 20, True, False, C_HEADER_TXT)], space_after=6, first=True)
    add_rich_paragraph(tf_qu, [("B: thân xám     V: cánh dài", 18.5, True, False, C_BLACK)], space_after=5)
    add_rich_paragraph(tf_qu, [("b: thân đen      v: cánh cụt", 18.5, True, False, C_BLACK)], space_after=0)

    # Hàng Ptc
    tb_p_lbl = add_textbox(s9, 1.8, 5.2, 2.3, 1.2)
    add_rich_paragraph(tb_p_lbl.text_frame, [("P", 26, True, False, C_HEADER_TXT), ("tc", 17, True, False, C_HEADER_TXT, "sub"), (":", 26, True, False, C_HEADER_TXT)], first=True)

    add_textbox(s9, 4.1, 3.55, 8.2, 1.0, "Thân xám, cánh dài", font_size=21, bold=True, color=C_CHR_RED, align=PP_ALIGN.CENTER)
    draw_chrom_pair(s9, 8.2, 4.85, ("B", "V"), ("B", "V"), C_CHR_RED, C_CHR_RED, h=2.3, w=0.44, gap=0.28, font_sz=20)

    add_textbox(s9, 11.7, 5.3, 1.6, 1.2, "×", font_size=34, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    add_textbox(s9, 12.8, 3.55, 8.2, 1.0, "Thân đen, cánh cụt", font_size=21, bold=True, color=C_CHR_BLUE, align=PP_ALIGN.CENTER)
    draw_chrom_pair(s9, 16.9, 4.85, ("b", "v"), ("b", "v"), C_CHR_BLUE, C_CHR_BLUE, h=2.3, w=0.44, gap=0.28, font_sz=20)

    # Hàng Gp
    g9_gp = []
    tb_gp_lbl = add_textbox(s9, 1.8, 9.25, 2.3, 1.2)
    add_rich_paragraph(tb_gp_lbl.text_frame, [("G", 26, True, False, C_BLUE_ACC), ("P", 17, True, False, C_BLUE_ACC, "sub"), (":", 26, True, False, C_BLUE_ACC)], first=True)
    g9_gp.append(tb_gp_lbl)
    g9_gp.append(add_arrow_line(s9, 8.2, 7.35, 8.2, 8.55, color=C_CHR_RED, width_pt=2.5))
    g9_gp.append(add_arrow_line(s9, 16.9, 7.35, 16.9, 8.55, color=C_CHR_BLUE, width_pt=2.5))
    g9_gp.extend(draw_chrom_rod(s9, 7.98, 8.75, "B", "V", C_CHR_RED, "left", h=2.2, w=0.44, font_sz=20))
    g9_gp.extend(draw_chrom_rod(s9, 16.68, 8.75, "b", "v", C_CHR_BLUE, "right", h=2.2, w=0.44, font_sz=20))

    # Hàng F1
    g9_f1 = []
    tb_f1_lbl = add_textbox(s9, 1.8, 13.9, 2.3, 1.2)
    add_rich_paragraph(tb_f1_lbl.text_frame, [("F", 26, True, False, C_PURPLE_MID), ("1", 17, True, False, C_PURPLE_MID, "sub"), (":", 26, True, False, C_PURPLE_MID)], first=True)
    g9_f1.append(tb_f1_lbl)
    g9_f1.append(add_arrow_line(s9, 8.6, 11.1, 11.8, 12.75, color=C_BLACK, width_pt=2.2))
    g9_f1.append(add_arrow_line(s9, 16.5, 11.1, 13.3, 12.75, color=C_BLACK, width_pt=2.2))
    g9_f1.append(add_textbox(s9, 7.5, 12.9, 10.2, 1.0, "100% thân xám, cánh dài", font_size=22, bold=True, color=C_PURPLE_MID, align=PP_ALIGN.CENTER))
    g9_f1.extend(draw_chrom_pair(s9, 12.55, 14.05, ("B", "V"), ("b", "v"), C_CHR_RED, C_CHR_BLUE, h=2.3, w=0.44, gap=0.28, font_sz=20))

    add_textbox(s9, 1.2, 17.6, 31.4, 1.1, "Hình 45.1 (Phần 1). Sơ đồ lai tạo ruồi F1 trong thí nghiệm của Morgan",
                font_size=21, bold=True, italic=True, color=C_YELLOW, align=PP_ALIGN.CENTER)

    add_click_animations(s9, [g9_gp, g9_f1])

    # =========================================================================
    # SLIDE 10: HÌNH 45.1 (PHẦN 2) – LAI PHÂN TÍCH & BẢNG PUNNETT Fa
    # =========================================================================
    s10 = add_clean_slide(prs, "Blank")
    add_header(s10, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "2. Giải thích thí nghiệm – Lai phân tích (Hình 45.1)")

    add_rect(s10, 1.1, 3.1, 31.6, 14.3, fill_color=C_WHITE, line_color=C_CYAN, line_w=2.0, rounded=True, radius=0.05)

    add_textbox(s10, 1.6, 4.7, 4.0, 1.8, "Lai phân\ntích:", font_size=22, bold=True, color=C_HEADER_TXT)

    t10_m = add_textbox(s10, 5.5, 3.25, 8.2, 1.5, align=PP_ALIGN.CENTER)
    add_rich_paragraph(t10_m.text_frame, [
        ("♂ F", 19, True, False, C_BLUE_ACC), ("1", 13, True, False, C_BLUE_ACC, "sub"),
        (" Thân xám, cánh dài", 19, True, False, C_CHR_RED),
    ], align=PP_ALIGN.CENTER, space_after=0, first=True)
    draw_chrom_pair(s10, 9.6, 4.45, ("B", "V"), ("b", "v"), C_CHR_RED, C_CHR_BLUE, h=2.15, w=0.40, gap=0.24, font_sz=18)

    add_textbox(s10, 13.3, 4.85, 1.4, 1.1, "×", font_size=32, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    t10_f = add_textbox(s10, 14.3, 3.25, 7.6, 1.5, align=PP_ALIGN.CENTER)
    add_rich_paragraph(t10_f.text_frame, [
        ("♀ Thân đen, cánh cụt", 19, True, False, C_CHR_BLUE),
    ], align=PP_ALIGN.CENTER, space_after=0, first=True)
    draw_chrom_pair(s10, 18.1, 4.45, ("b", "v"), ("b", "v"), C_CHR_BLUE, C_CHR_BLUE, h=2.15, w=0.40, gap=0.24, font_sz=18)

    b_qu2 = add_rect(s10, 22.4, 3.45, 9.6, 2.35, fill_color=C_RULE_BLUE, line_color=C_BLUE_ACC, line_w=1.5, rounded=True, radius=0.14)
    tf_qu2 = b_qu2.text_frame; tf_qu2.vertical_anchor = MSO_ANCHOR.MIDDLE; tf_qu2.margin_left = Cm(0.35)
    add_rich_paragraph(tf_qu2, [("B: thân xám    V: cánh dài", 18.5, True, False, C_BLACK)], space_after=4, first=True)
    add_rich_paragraph(tf_qu2, [("b: thân đen     v: cánh cụt", 18.5, True, False, C_BLACK)], space_after=0)

    # Hàng G_F1
    g10_1 = []
    tb_gf1 = add_textbox(s10, 1.6, 8.35, 3.0, 1.2)
    add_rich_paragraph(tb_gf1.text_frame, [("G", 24, True, False, C_BLUE_ACC), ("F1", 15, True, False, C_BLUE_ACC, "sub"), (":", 24, True, False, C_BLUE_ACC)], first=True)
    g10_1.append(tb_gf1)
    g10_1.append(add_arrow_line(s10, 9.2, 6.75, 7.5, 7.95, color=C_CHR_RED, width_pt=2.2))
    g10_1.append(add_arrow_line(s10, 10.0, 6.75, 11.7, 7.95, color=C_CHR_BLUE, width_pt=2.2))
    g10_1.append(add_arrow_line(s10, 18.1, 6.75, 18.1, 7.95, color=C_CHR_BLUE, width_pt=2.2))
    g10_1.extend(draw_chrom_rod(s10, 7.25, 8.15, "B", "V", C_CHR_RED, "left", h=1.95, w=0.38, font_sz=18))
    g10_1.extend(draw_chrom_rod(s10, 11.55, 8.15, "b", "v", C_CHR_BLUE, "right", h=1.95, w=0.38, font_sz=18))
    g10_1.extend(draw_chrom_rod(s10, 17.90, 8.15, "b", "v", C_CHR_BLUE, "right", h=1.95, w=0.38, font_sz=18))

    box_note = add_rect(s10, 22.4, 6.25, 9.6, 3.85, fill_color=C_HEADER_L2, line_color=C_GOLD, line_w=1.5, rounded=True, radius=0.1)
    tf_n = box_note.text_frame; tf_n.vertical_anchor = MSO_ANCHOR.MIDDLE; tf_n.margin_left = Cm(0.35); tf_n.margin_right = Cm(0.25)
    add_rich_paragraph(tf_n, [
        ("• ♂ F", 18.5, True, False, C_BLUE_ACC), ("1", 12, True, False, C_BLUE_ACC, "sub"),
        (" tạo 2 loại giao tử: ", 18.5, False, False, C_BLACK), ("BV, bv", 18.5, True, False, C_HEADER_TXT),
    ], space_after=6, first=True)
    add_rich_paragraph(tf_n, [
        ("• ♀ tạo 1 loại giao tử: ", 18.5, False, False, C_BLACK), ("bv", 18.5, True, False, C_BLUE_ACC),
    ], space_after=0)
    g10_1.append(box_note)

    # Bảng Punnett Fa
    g10_2 = []
    tb_fa_l = add_textbox(s10, 1.6, 12.5, 2.0, 1.2)
    add_rich_paragraph(tb_fa_l.text_frame, [("F", 26, True, False, C_HEADER_TXT), ("a", 17, True, False, C_HEADER_TXT, "sub"), (":", 26, True, False, C_HEADER_TXT)], first=True)
    g10_2.append(tb_fa_l)

    bx, by = 4.0, 10.95
    col_ws = [5.2, 11.2, 11.2]
    row_hs = [2.35, 3.55]
    c00 = add_rect(s10, bx, by, col_ws[0], row_hs[0], fill_color=C_TABLE_ROW1, line_color=C_BLACK, line_w=1.5)
    c01 = add_rect(s10, bx + col_ws[0], by, col_ws[1], row_hs[0], fill_color=C_TABLE_ROW1, line_color=C_BLACK, line_w=1.5)
    c02 = add_rect(s10, bx + col_ws[0] + col_ws[1], by, col_ws[2], row_hs[0], fill_color=C_TABLE_ROW1, line_color=C_BLACK, line_w=1.5)
    c10 = add_rect(s10, bx, by + row_hs[0], col_ws[0], row_hs[1], fill_color=C_TABLE_ROW2, line_color=C_BLACK, line_w=1.5)
    c11 = add_rect(s10, bx + col_ws[0], by + row_hs[0], col_ws[1], row_hs[1], fill_color=C_WHITE, line_color=C_BLACK, line_w=1.5)
    c12 = add_rect(s10, bx + col_ws[0] + col_ws[1], by + row_hs[0], col_ws[2], row_hs[1], fill_color=C_WHITE, line_color=C_BLACK, line_w=1.5)
    g10_2.extend([c00, c01, c02, c10, c11, c12])

    g10_2.append(add_arrow_line(s10, bx, by, bx + col_ws[0], by + row_hs[0], color=C_BLACK, width_pt=1.2, head=False))
    g10_2.append(add_textbox(s10, bx + 0.4, by + 1.15, 1.5, 0.9, "♀", font_size=24, bold=True, color=C_CRIMSON))
    g10_2.append(add_textbox(s10, bx + 3.2, by + 0.15, 1.5, 0.9, "♂", font_size=24, bold=True, color=C_BLUE_ACC))

    g10_2.extend(draw_chrom_rod(s10, bx + col_ws[0] + 5.4, by + 0.25, "B", "V", C_CHR_RED, "left", h=1.8, w=0.38, font_sz=17))
    g10_2.extend(draw_chrom_rod(s10, bx + col_ws[0] + col_ws[1] + 5.4, by + 0.25, "b", "v", C_CHR_BLUE, "left", h=1.8, w=0.38, font_sz=17))
    g10_2.extend(draw_chrom_rod(s10, bx + 2.4, by + row_hs[0] + 0.8, "b", "v", C_CHR_BLUE, "left", h=1.85, w=0.38, font_sz=17))

    g10_2.append(add_textbox(s10, bx + col_ws[0] + 0.3, by + row_hs[0] + 0.15, col_ws[1] - 0.6, 0.9,
                             "50% Thân xám, cánh dài", font_size=21, bold=True, color=C_HEADER_TXT, align=PP_ALIGN.CENTER))
    g10_2.extend(draw_chrom_pair(s10, bx + col_ws[0] + col_ws[1]/2, by + row_hs[0] + 1.15, ("B", "V"), ("b", "v"), C_CHR_RED, C_CHR_BLUE, h=2.0, w=0.38, gap=0.24, font_sz=17))

    g10_2.append(add_textbox(s10, bx + col_ws[0] + col_ws[1] + 0.3, by + row_hs[0] + 0.15, col_ws[2] - 0.6, 0.9,
                             "50% Thân đen, cánh cụt", font_size=21, bold=True, color=C_BLUE_ACC, align=PP_ALIGN.CENTER))
    g10_2.extend(draw_chrom_pair(s10, bx + col_ws[0] + col_ws[1] + col_ws[2]/2, by + row_hs[0] + 1.15, ("b", "v"), ("b", "v"), C_CHR_BLUE, C_CHR_BLUE, h=2.0, w=0.38, gap=0.24, font_sz=17))

    add_textbox(s10, 1.2, 17.6, 31.4, 1.1, "Hình 45.1 (Phần 2). Giải thích kết quả phép lai phân tích của Morgan",
                font_size=21, bold=True, italic=True, color=C_YELLOW, align=PP_ALIGN.CENTER)

    add_click_animations(s10, [g10_1, g10_2])

    # =========================================================================
    # SLIDE 11: HỎI ĐÁP CÂU 1 TRANG 195 (CƠ CHẾ TẠO 2 GIAO TỬ)
    # =========================================================================
    s11 = add_clean_slide(prs, "Blank")
    add_header(s11, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "2. Giải thích thí nghiệm")

    add_shadow_card(s11, 1.5, 3.2, 30.6, 3.0, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.20)
    s11.shapes.add_picture(IMG_Q_CLOUD, Cm(29.8), Cm(2.85), Cm(2.6), Cm(2.6))
    tb11_q = add_textbox(s11, 2.2, 3.6, 27.2, 2.3)
    add_rich_paragraph(tb11_q.text_frame, [
        ("Câu 1 (trang 195): ", 23, True, False, C_HEADER_TXT),
        ("Vì sao cơ thể F", 23, True, False, C_BLACK), ("1", 15, True, False, C_BLACK, "sub"),
        (" trong thí nghiệm của Morgan giảm phân chỉ hình thành hai loại giao tử?", 23, True, False, C_BLACK),
    ], line_spacing=1.24, first=True)

    p11 = add_answer_pill(s11, 14.7, 6.65, 4.5, 1.05)

    a11 = add_rect(s11, 1.5, 8.1, 20.8, 9.8, fill_color=C_CYAN_BOX, line_color=C_BLACK, line_w=1.8, rounded=True, radius=0.07, dashed=True)
    tf11 = a11.text_frame; tf11.vertical_anchor = MSO_ANCHOR.TOP; tf11.margin_top = Cm(0.45); tf11.margin_left = Cm(0.65); tf11.margin_right = Cm(0.5)
    add_rich_paragraph(tf11, [
        ("– Hai cặp gene ", 20.5, False, False, C_BLACK),
        ("Bb và Vv cùng nằm trên một cặp NST tương đồng.", 20.5, True, False, C_HEADER_TXT),
    ], space_after=10, line_spacing=1.30, first=True)
    add_rich_paragraph(tf11, [
        ("– Trong quá trình giảm phân, hai NST tương đồng phân li về hai cực của tế bào, kéo theo ", 20.5, False, False, C_BLACK),
        ("các gene nằm trên cùng một NST đi cùng nhau vào một giao tử.", 20.5, True, False, C_BLUE_ACC),
    ], space_after=10, line_spacing=1.30)
    add_rich_paragraph(tf11, [
        ("⇒ Cơ thể F", 21, True, False, C_PURPLE_MID), ("1", 14, True, False, C_PURPLE_MID, "sub"),
        (" chỉ tạo ra ", 21, True, False, C_PURPLE_MID),
        ("2 loại giao tử: BV và bv", 21, True, False, C_HEADER_TXT),
        (" với tỉ lệ bằng nhau (1 : 1).", 20.5, False, False, C_BLACK),
    ], line_spacing=1.30)

    g11_vis = [p11, a11]
    card_v11 = add_rect(s11, 23.0, 8.1, 9.3, 9.8, fill_color=C_WHITE, line_color=C_CYAN, line_w=1.8, rounded=True, radius=0.08)
    g11_vis.append(card_v11)
    g11_vis.append(add_textbox(s11, 23.2, 8.45, 8.9, 0.9, "Tế bào F1", font_size=21, bold=True, color=C_PURPLE_MID, align=PP_ALIGN.CENTER))
    g11_vis.extend(draw_chrom_pair(s11, 27.65, 9.5, ("B", "V"), ("b", "v"), C_CHR_RED, C_CHR_BLUE, h=2.15, w=0.40, gap=0.26, font_sz=18))
    g11_vis.append(add_arrow_line(s11, 27.1, 11.9, 25.4, 13.7, color=C_CHR_RED, width_pt=2.5))
    g11_vis.append(add_arrow_line(s11, 28.2, 11.9, 29.9, 13.7, color=C_CHR_BLUE, width_pt=2.5))
    # Nhãn Giảm phân đặt trên nền trắng ở giữa 2 mũi tên để không đè đường kẻ
    gp_pill = add_rect(s11, 25.9, 12.35, 3.5, 0.72, fill_color=C_HEADER_L2, line_color=C_GOLD, line_w=1.0, rounded=True, radius=0.4)
    gp_pill.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE; gp_pill.text_frame.margin_top = Cm(0.01); gp_pill.text_frame.margin_bottom = Cm(0.01)
    add_rich_paragraph(gp_pill.text_frame, [("Giảm phân", 15, True, True, C_BLUE_ACC)], align=PP_ALIGN.CENTER, space_after=0, first=True)
    g11_vis.append(gp_pill)
    g11_vis.extend(draw_chrom_rod(s11, 25.2, 14.0, "B", "V", C_CHR_RED, "left", h=2.05, w=0.40, font_sz=18))
    g11_vis.extend(draw_chrom_rod(s11, 29.7, 14.0, "b", "v", C_CHR_BLUE, "right", h=2.05, w=0.40, font_sz=18))
    g11_vis.append(add_textbox(s11, 23.3, 16.5, 8.7, 0.9, "2 loại giao tử (BV : bv)", font_size=18.5, bold=True, color=C_HEADER_TXT, align=PP_ALIGN.CENTER))

    add_click_animations(s11, [g11_vis])

    # =========================================================================
    # SLIDE 12: CÂU 2 TRANG 195 – CHỐT KHÁI NIỆM DI TRUYỀN LIÊN KẾT
    # =========================================================================
    s12 = add_clean_slide(prs, "Blank")
    add_header(s12, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "2. Giải thích thí nghiệm – Khái niệm di truyền liên kết")

    add_shadow_card(s12, 2.2, 3.5, 29.2, 2.2, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.20)
    s12.shapes.add_picture(IMG_Q_CLOUD, Cm(29.3), Cm(3.1), Cm(2.6), Cm(2.6))
    tb12_q = add_textbox(s12, 2.9, 4.05, 26.0, 1.3)
    add_rich_paragraph(tb12_q.text_frame, [
        ("Câu 2 (trang 195): ", 25, True, False, C_HEADER_TXT),
        ("Trình bày khái niệm di truyền liên kết.", 25, True, False, C_BLACK),
    ], first=True)

    p12 = add_answer_pill(s12, 14.5, 6.45, 4.8, 1.1)

    box12 = add_rect(s12, 2.2, 8.15, 29.4, 9.2, fill_color=RGBColor(0x3B, 0x0A, 0x63), line_color=C_CYAN, line_w=2.8, rounded=True, radius=0.07)
    tf12 = box12.text_frame; tf12.vertical_anchor = MSO_ANCHOR.TOP; tf12.margin_top = Cm(0.6); tf12.margin_left = Cm(1.0); tf12.margin_right = Cm(1.0)
    add_rich_paragraph(tf12, [("KHÁI NIỆM DI TRUYỀN LIÊN KẾT", 24, True, False, C_CYAN)], align=PP_ALIGN.CENTER, space_after=14, first=True)
    add_rich_paragraph(tf12, [
        ("Di truyền liên kết ", 25, True, False, C_YELLOW),
        ("là hiện tượng ", 25, False, False, C_WHITE),
        ("các gene quy định các tính trạng cùng nằm trên một NST", 25, True, False, C_YELLOW),
        (" có xu hướng ", 25, False, False, C_WHITE),
        ("di truyền cùng nhau trong quá trình giảm phân.", 25, True, False, C_CYAN),
    ], align=PP_ALIGN.CENTER, space_after=16, line_spacing=1.32)
    add_rich_paragraph(tf12, [
        ("(Các tính trạng do các gene trên cùng một NST quy định luôn di truyền cùng nhau tạo thành nhóm tính trạng di truyền liên kết.)", 19.5, False, True, C_HEADER_L2),
    ], align=PP_ALIGN.CENTER, line_spacing=1.25)

    add_click_animations(s12, [[p12, box12]])

    # =========================================================================
    # SLIDE 13: HOẠT ĐỘNG HOÀN THÀNH BẢNG 45.1 (ĐỀ BÀI – DẤU ?)
    # =========================================================================
    s13 = add_clean_slide(prs, "Blank")
    add_header(s13, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "3. Phân biệt di truyền liên kết và phân li độc lập")

    add_rect(s13, 1.3, 3.0, 31.2, 2.8, fill_color=C_WHITE, rounded=True, radius=0.08)
    tb13 = add_textbox(s13, 1.85, 3.25, 30.1, 2.35)
    add_rich_paragraph(tb13.text_frame, [
        ("Câu 3 (trang 195): ", 20.5, True, False, C_HEADER_TXT),
        ("Dựa vào kiến thức đã học, phân biệt ", 20.5, False, False, C_BLACK),
        ("quy luật di truyền liên kết", 20.5, True, False, C_PURPLE_MID),
        (" với ", 20.5, False, False, C_BLACK),
        ("quy luật di truyền phân li độc lập", 20.5, True, False, C_BLUE_ACC),
        (" bằng cách hoàn thành vào vở theo mẫu Bảng 45.1.", 20.5, False, False, C_BLACK),
    ], line_spacing=1.22, first=True)

    add_rect(s13, 1.3, 6.2, 31.2, 11.9, fill_color=C_WHITE, rounded=True, radius=0.06)
    add_textbox(s13, 1.8, 6.5, 30.2, 1.0, "Bảng 45.1. Phân biệt di truyền liên kết với di truyền phân li độc lập",
                font_size=23, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    tbl13 = s13.shapes.add_table(4, 3, Cm(2.1), Cm(7.75), Cm(29.6), Cm(9.6)).table
    tbl13.columns[0].width = Cm(10.8)
    tbl13.columns[1].width = Cm(9.4)
    tbl13.columns[2].width = Cm(9.4)
    rows13 = [
        ["Đặc điểm phân biệt", "Liên kết gene", "Phân li độc lập"],
        ["Sự di truyền các tính trạng", "?", "?"],
        ["Sự phân bố của các gene quy định các tính trạng", "?", "?"],
        ["Biến dị tổ hợp ở đời con", "?", "?"],
    ]
    for ri, rdata in enumerate(rows13):
        for ci, val in enumerate(rdata):
            cell = tbl13.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_CYAN if ri == 0 else (C_TABLE_ROW1 if ri % 2 == 1 else C_TABLE_ROW2)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (ri == 0 or ci > 0) else PP_ALIGN.LEFT
            r = p.add_run(); r.text = val
            r.font.name = FONT_MAIN
            r.font.size = Pt(24 if (ri == 0 or val == "?") else 21)
            r.font.bold = (ri == 0 or val == "?")
            r.font.color.rgb = C_HEADER_TXT if val == "?" else C_BLACK

    # =========================================================================
    # SLIDE 14: ĐÁP ÁN BẢNG 45.1 (HOÀN CHỈNH KÈM HIỆU ỨNG TỪNG HÀNG)
    # =========================================================================
    s14 = add_clean_slide(prs, "Blank")
    add_header(s14, "I. QUY LUẬT DI TRUYỀN LIÊN KẾT", "3. Phân biệt di truyền liên kết và phân li độc lập")

    add_rect(s14, 1.1, 3.15, 31.6, 15.05, fill_color=C_WHITE, rounded=True, radius=0.06)
    add_textbox(s14, 1.5, 3.45, 30.8, 1.0, "ĐÁP ÁN BẢNG 45.1. Phân biệt di truyền liên kết với di truyền phân li độc lập",
                font_size=23.5, bold=True, color=C_HEADER_TXT, align=PP_ALIGN.CENTER)

    bx14, by14 = 1.7, 4.7
    cw = [9.2, 10.6, 10.6]
    rh = [1.55, 3.55, 3.65, 4.0]
    headers14 = ["Đặc điểm phân biệt", "Liên kết gene", "Phân li độc lập"]
    cx = bx14
    for ci, htxt in enumerate(headers14):
        c = add_rect(s14, cx, by14, cw[ci], rh[0], fill_color=C_CYAN, line_color=C_WHITE, line_w=1.5)
        c.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(c.text_frame, [(htxt, 22, True, False, C_BLACK)], align=PP_ALIGN.CENTER, space_after=0, first=True)
        cx += cw[ci]

    ans14 = [
        ("Sự di truyền các tính trạng",
         "Các tính trạng di truyền cùng nhau (tạo thành nhóm tính trạng liên kết).",
         "Các tính trạng di truyền độc lập với nhau."),
        ("Sự phân bố của các gene quy định các tính trạng",
         "Các gene quy định các tính trạng cùng nằm trên một cặp NST tương đồng.",
         "Các gene quy định các tính trạng nằm trên các cặp NST tương đồng khác nhau."),
        ("Biến dị tổ hợp ở đời con",
         "Hạn chế xuất hiện biến dị tổ hợp, đảm bảo sự di truyền bền vững của nhóm tính trạng.",
         "Tạo ra nhiều biến dị tổ hợp, làm tăng sự đa dạng cho sinh giới."),
    ]
    anim_s14 = []
    cy = by14 + rh[0]
    for ri, (col0, col1, col2) in enumerate(ans14):
        bg = C_TABLE_ROW1 if ri % 2 == 0 else C_TABLE_ROW2
        c0 = add_rect(s14, bx14, cy, cw[0], rh[ri+1], fill_color=bg, line_color=C_WHITE, line_w=1.5)
        c0.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE; c0.text_frame.margin_left = Cm(0.35); c0.text_frame.margin_right = Cm(0.25)
        add_rich_paragraph(c0.text_frame, [(col0, 20, True, False, C_BLACK)], line_spacing=1.22, space_after=0, first=True)

        c1 = add_rect(s14, bx14 + cw[0], cy, cw[1], rh[ri+1], fill_color=bg, line_color=C_WHITE, line_w=1.5)
        c1.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE; c1.text_frame.margin_left = Cm(0.35); c1.text_frame.margin_right = Cm(0.3)
        add_rich_paragraph(c1.text_frame, [(col1, 20, False, False, C_HEADER_TXT)], line_spacing=1.24, space_after=0, first=True)

        c2 = add_rect(s14, bx14 + cw[0] + cw[1], cy, cw[2], rh[ri+1], fill_color=bg, line_color=C_WHITE, line_w=1.5)
        c2.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE; c2.text_frame.margin_left = Cm(0.35); c2.text_frame.margin_right = Cm(0.3)
        add_rich_paragraph(c2.text_frame, [(col2, 20, False, False, C_BLUE_ACC)], line_spacing=1.24, space_after=0, first=True)

        anim_s14.append([c1, c2])
        cy += rh[ri+1]
    add_click_animations(s14, anim_s14)

    # =========================================================================
    # SLIDE 15: II. ỨNG DỤNG VỀ DI TRUYỀN LIÊN KẾT (Layout Funding)
    # =========================================================================
    s15 = add_clean_slide(prs, "Funding")
    add_header(s15, "II. ỨNG DỤNG VỀ DI TRUYỀN LIÊN KẾT")

    tb15 = add_textbox(s15, 2.0, 2.25, 29.8, 9.2)
    tf15 = tb15.text_frame
    add_rich_paragraph(tf15, [
        ("– Di truyền liên kết đảm bảo ", 23, False, False, C_WHITE),
        ("sự di truyền bền vững của nhóm tính trạng", 23, True, False, C_CYAN),
        (" luôn đi cùng nhau → trong chọn giống, giúp chọn được những ", 23, False, False, C_WHITE),
        ("nhóm tính trạng tốt luôn đi cùng nhau,", 23, True, False, C_YELLOW),
        (" phù hợp mục tiêu sản xuất.", 23, False, False, C_WHITE),
    ], space_after=14, line_spacing=1.30, first=True)
    add_rich_paragraph(tf15, [
        ("– Các nhà khoa học đã thiết lập ", 23, False, False, C_WHITE),
        ("bản đồ gene", 23, True, False, C_CYAN),
        (" (biết vị trí gene trên NST của nhiều loài) → giúp lựa chọn và ", 23, False, False, C_WHITE),
        ("chuyển những gene quy định tính trạng tốt nằm trên cùng một NST", 23, True, False, C_YELLOW),
        (" để tạo thành nhóm tính trạng tốt di truyền cùng nhau.", 23, False, False, C_WHITE),
    ], space_after=6, line_spacing=1.30)

    q15 = add_rect(s15, 2.2, 11.95, 29.4, 3.25, fill_color=RGBColor(0x3E, 0x05, 0x70), line_color=C_WHITE, line_w=2.0, rounded=True, radius=0.08, dashed=True)
    tf15q = q15.text_frame; tf15q.vertical_anchor = MSO_ANCHOR.MIDDLE; tf15q.margin_left = Cm(0.8); tf15q.margin_right = Cm(0.6)
    add_rich_paragraph(tf15q, [
        ("Câu hỏi (trang 196): ", 24, True, False, C_YELLOW),
        ("Di truyền liên kết có ý nghĩa như thế nào trong nông nghiệp? Nêu ví dụ.", 24, False, False, C_WHITE),
    ], line_spacing=1.28, space_after=0, first=True)

    # =========================================================================
    # SLIDE 16: MINH HỌA 3 ỨNG DỤNG NÔNG NGHIỆP
    # =========================================================================
    s16 = add_clean_slide(prs, "Blank")
    add_header(s16, "II. ỨNG DỤNG VỀ DI TRUYỀN LIÊN KẾT", "Một số ứng dụng tiêu biểu trong chọn giống và nông nghiệp")

    cards_ag = [
        (IMG_AG_1, "1. Thiết lập bản đồ gene",
         "Xác định chính xác vị trí các gene trên NST để phục vụ nghiên cứu và chọn tạo giống.", C_CYAN),
        (IMG_AG_2, "2. Chuyển nhóm gene tốt",
         "Chuyển các gene quy định cây trồng kháng thuốc diệt cỏ, kháng sâu bệnh, tăng sản lượng.", C_YELLOW),
        (IMG_AG_3, "3. Chọn giống bền vững",
         "Tạo các giống cây trồng nâng cao giá trị dinh dưỡng và di truyền ổn định qua các thế hệ.", C_GOLD),
    ]
    for idx, (img_p, title_c, desc_c, acc) in enumerate(cards_ag):
        x0 = 1.4 + idx * 10.6
        add_rect(s16, x0, 3.4, 9.8, 7.6, fill_color=C_WHITE, line_color=acc, line_w=2.0, rounded=True, radius=0.06)
        if idx == 0:
            s16.shapes.add_picture(img_p, Cm(x0 + 2.4), Cm(3.7), height=Cm(7.0))
        elif idx == 1:
            s16.shapes.add_picture(img_p, Cm(x0 + 1.0), Cm(3.7), height=Cm(7.0))
        else:
            s16.shapes.add_picture(img_p, Cm(x0 + 1.5), Cm(3.8), height=Cm(6.8))
        add_textbox(s16, x0, 11.45, 9.8, 1.05, title_c, font_size=22, bold=True, color=acc, align=PP_ALIGN.CENTER)
        add_textbox(s16, x0 + 0.1, 12.6, 9.6, 4.3, desc_c, font_size=20, bold=False, color=C_WHITE, align=PP_ALIGN.CENTER, line_spacing=1.30)

    add_textbox(s16, 1.4, 17.5, 31.0, 1.0, "Ứng dụng di truyền liên kết và bản đồ gene trong chọn tạo giống cây trồng",
                font_size=20, bold=True, italic=True, color=C_HEADER_L2, align=PP_ALIGN.CENTER)

    # =========================================================================
    # SLIDE 17: TRẢ LỜI CÂU HỎI TRANG 196
    # =========================================================================
    s17 = add_clean_slide(prs, "Blank")
    add_header(s17, "II. ỨNG DỤNG VỀ DI TRUYỀN LIÊN KẾT")

    add_shadow_card(s17, 1.6, 2.25, 30.4, 2.65, fill_color=C_WHITE, shadow_color=C_GOLD, offset=0.20)
    s17.shapes.add_picture(IMG_Q_CLOUD, Cm(29.8), Cm(1.9), Cm(2.5), Cm(2.5))
    tb17_q = add_textbox(s17, 2.25, 2.65, 27.0, 2.0)
    add_rich_paragraph(tb17_q.text_frame, [
        ("Câu hỏi (trang 196): ", 23, True, False, C_HEADER_TXT),
        ("Di truyền liên kết có ý nghĩa như thế nào trong nông nghiệp? Nêu ví dụ.", 23, True, False, C_BLACK),
    ], line_spacing=1.24, first=True)

    p17 = add_answer_pill(s17, 14.7, 5.25, 4.5, 1.05)

    a17 = add_rect(s17, 1.6, 6.6, 30.6, 11.6, fill_color=C_CYAN_BOX, line_color=C_BLACK, line_w=1.8, rounded=True, radius=0.07, dashed=True)
    tf17 = a17.text_frame; tf17.vertical_anchor = MSO_ANCHOR.TOP; tf17.margin_top = Cm(0.35); tf17.margin_left = Cm(0.75); tf17.margin_right = Cm(0.65)
    add_rich_paragraph(tf17, [("1. Ý nghĩa trong nông nghiệp:", 21, True, False, C_HEADER_TXT)], space_after=5, first=True)
    add_rich_paragraph(tf17, [
        ("– Giúp chọn tạo được những giống cây trồng, vật nuôi mang ", 19.5, False, False, C_BLACK),
        ("nhóm tính trạng tốt luôn di truyền bền vững cùng nhau.", 19.5, True, False, C_BLUE_ACC),
    ], space_after=6, line_spacing=1.22)
    add_rich_paragraph(tf17, [
        ("– Dựa vào ", 19.5, False, False, C_BLACK),
        ("bản đồ gene", 19.5, True, False, C_PURPLE_MID),
        (", con người có thể chủ động lựa chọn và chuyển các gene quý nằm trên cùng một NST.", 19.5, False, False, C_BLACK),
    ], space_after=10, line_spacing=1.22)
    add_rich_paragraph(tf17, [("2. Ví dụ thực tiễn:", 21, True, False, C_HEADER_TXT)], space_after=5)
    add_rich_paragraph(tf17, [
        ("– Chuyển gene tạo thành nhóm gene quy định cây trồng (lúa, ngô, đậu tương...) có ", 19.5, False, False, C_BLACK),
        ("sức đề kháng với thuốc diệt cỏ, thuốc diệt côn trùng", 19.5, True, False, C_PURPLE_MID),
        (", đồng thời ", 19.5, False, False, C_BLACK),
        ("tăng sản lượng", 19.5, True, False, C_BLUE_ACC),
        (" và ", 19.5, False, False, C_BLACK),
        ("nâng cao giá trị dinh dưỡng.", 19.5, True, False, C_BLUE_ACC),
    ], line_spacing=1.22)

    add_click_animations(s17, [[p17, a17]])

    # =========================================================================
    # SLIDE 18: EM ĐÃ HỌC (Layout Our Competition)
    # =========================================================================
    s18 = add_clean_slide(prs, "Our Competition")
    add_rect(s18, 0.0, 5.2, 33.87, 13.85, fill_color=C_LAVENDER)
    lbl18 = add_rect(s18, 0.85, 3.2, 8.2, 1.95, fill_color=C_WHITE, line_color=C_PURPLE_MID, line_w=1.5, rounded=True, radius=0.18)
    lbl18.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_rich_paragraph(lbl18.text_frame, [("EM ĐÃ HỌC", 32, True, False, C_PURPLE_MID)], align=PP_ALIGN.CENTER, space_after=0, first=True)

    tb18 = add_textbox(s18, 1.1, 5.8, 31.6, 12.6)
    tf18 = tb18.text_frame
    add_rich_paragraph(tf18, [
        ("❖  Di truyền liên kết ", 22.5, True, False, C_PURPLE_MID),
        ("là hiện tượng các gene quy định các tính trạng cùng nằm trên một NST có xu hướng di truyền cùng nhau trong quá trình giảm phân.", 22.5, False, False, C_BLACK),
    ], space_after=15, line_spacing=1.34, first=True)
    add_rich_paragraph(tf18, [
        ("❖  Các tính trạng do các gene trên một NST quy định ", 22.5, True, False, C_BLUE_ACC),
        ("luôn di truyền cùng nhau tạo thành nhóm tính trạng di truyền liên kết. Trong chọn giống, có thể ứng dụng di truyền liên kết để chọn được những nhóm tính trạng tốt luôn đi cùng với nhau, phù hợp với mục tiêu sản xuất của con người.", 22.5, False, False, C_BLACK),
    ], space_after=15, line_spacing=1.34)
    add_rich_paragraph(tf18, [
        ("❖  Di truyền phân li độc lập ", 22.5, True, False, C_HEADER_TXT),
        ("làm xuất hiện các biến dị tổ hợp, tạo ra sự đa dạng cho sinh giới, còn ", 22.5, False, False, C_BLACK),
        ("di truyền liên kết ", 22.5, True, False, C_HEADER_TXT),
        ("hạn chế biến dị tổ hợp, đảm bảo cho sự di truyền bền vững của nhóm tính trạng.", 22.5, False, False, C_BLACK),
    ], space_after=6, line_spacing=1.34)

    # =========================================================================
    # SLIDE 19: EM CÓ THỂ (SGK tr. 196)
    # =========================================================================
    s19 = add_clean_slide(prs, "Our Competition")
    add_rect(s19, 0.0, 5.2, 33.87, 13.85, fill_color=C_PINK_BG)
    lbl19 = add_rect(s19, 0.85, 3.2, 8.2, 1.95, fill_color=C_WHITE, line_color=C_CRIMSON, line_w=1.5, rounded=True, radius=0.18)
    lbl19.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_rich_paragraph(lbl19.text_frame, [("EM CÓ THỂ", 32, True, False, C_CRIMSON)], align=PP_ALIGN.CENTER, space_after=0, first=True)

    add_shadow_card(s19, 2.0, 6.1, 29.6, 5.3, fill_color=C_WHITE, shadow_color=C_CRIMSON, offset=0.22)
    b19_1 = add_textbox(s19, 2.75, 6.55, 28.1, 4.4)
    add_rich_paragraph(b19_1.text_frame, [
        ("✔  ", 25, True, False, C_CRIMSON),
        ("Nhận biết được các tính trạng di truyền liên kết với nhau ở sinh vật.", 24, True, False, C_BLACK),
    ], space_after=10, line_spacing=1.25, first=True)
    add_rich_paragraph(b19_1.text_frame, [
        ("     (Ví dụ: Dựa vào tỉ lệ kiểu hình lai phân tích 1 : 1 để phân biệt với phân li độc lập 1 : 1 : 1 : 1).", 20, False, True, C_PURPLE_MID),
    ], line_spacing=1.25)

    add_shadow_card(s19, 2.0, 12.2, 29.6, 5.3, fill_color=C_WHITE, shadow_color=C_BLUE_ACC, offset=0.22)
    b19_2 = add_textbox(s19, 2.75, 12.65, 28.1, 4.4)
    add_rich_paragraph(b19_2.text_frame, [
        ("✔  ", 25, True, False, C_BLUE_ACC),
        ("Giải thích được cơ sở ứng dụng di truyền liên kết gene trong chọn giống.", 24, True, False, C_BLACK),
    ], space_after=10, line_spacing=1.25, first=True)
    add_rich_paragraph(b19_2.text_frame, [
        ("     (Ví dụ: Giải thích vì sao các nhà khoa học chuyển nhiều gene quý lên cùng một NST ở cây trồng).", 20, False, True, C_BLUE_ACC),
    ], line_spacing=1.25)

    # =========================================================================
    # SLIDES 20 & 21: CÂU HỎI LUYỆN TẬP & LƯỢNG GIÁ (Layout Divider Slide)
    # =========================================================================
    def build_mcq_slide(banner_txt, q_list):
        sl = add_clean_slide(prs, "Divider Slide")
        lbl = add_rect(sl, 14.5, 0.45, 14.8, 1.75, fill_color=C_YELLOW, rounded=True, radius=0.2)
        lbl.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(lbl.text_frame, [(banner_txt, 29, True, False, C_BLACK)], align=PP_ALIGN.CENTER, space_after=0, first=True)

        anim_groups = []
        for qi, (q_stem, opts, correct_idx) in enumerate(q_list):
            y_base = 2.60 if qi == 0 else 10.65
            # Estimate stem lines (width 21.8 cm at 20pt fits ~60 chars/line)
            stem_lines = 2 if len(q_stem) <= 118 else 3
            h_stem = 1.95 if stem_lines == 2 else 2.65
            tb_q = add_textbox(sl, 11.2, y_base, 21.9, h_stem)
            add_rich_paragraph(tb_q.text_frame, [(q_stem, 20, True, False, C_YELLOW)], line_spacing=1.18, space_after=0, first=True)

            y_opt = y_base + h_stem + 0.05
            correct_hl = None
            for oi, opt_txt in enumerate(opts):
                # 18.5pt in 21.6 cm fits ~66 chars on 1 line
                opt_lines = 1 if len(opt_txt) <= 66 else 2
                h_opt = 1.05 if opt_lines == 1 else 1.65

                tb_o = add_textbox(sl, 11.4, y_opt, 21.6, h_opt, valign=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(tb_o.text_frame, [(opt_txt, 18.5, False, False, C_WHITE)], line_spacing=1.14, space_after=0, first=True)

                if oi == correct_idx:
                    hl = add_rect(sl, 11.15, y_opt - 0.04, 22.0, h_opt + 0.08,
                                  fill_color=RGBColor(0x00, 0x7A, 0x3D), line_color=C_YELLOW, line_w=2.0,
                                  rounded=True, radius=0.16)
                    hl.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                    hl.text_frame.margin_left = Cm(0.35); hl.text_frame.margin_right = Cm(0.2)
                    hl.text_frame.margin_top = Cm(0.02); hl.text_frame.margin_bottom = Cm(0.02)
                    add_rich_paragraph(hl.text_frame, [("✓  " + opt_txt, 18.5, True, False, C_YELLOW)], line_spacing=1.14, space_after=0, first=True)
                    correct_hl = hl

                y_opt += h_opt + 0.14
            if correct_hl is not None:
                anim_groups.append([correct_hl])
        add_click_animations(sl, anim_groups)
        return sl

    build_mcq_slide("CÂU HỎI LUYỆN TẬP", [
        ("Câu 1. Đối tượng nghiên cứu giúp T. H. Morgan phát hiện hiện tượng di truyền liên kết (1910) là:",
         ["A. Cây đậu hà lan.",
          "B. Ruồi giấm.",
          "C. Cây hoa phấn.",
          "D. Chuột bạch."], 1),
        ("Câu 2. Lai phân tích ruồi đực F1 thân xám, cánh dài với ruồi cái thân đen, cánh cụt, tỉ lệ Fa là:",
         ["A. 1 thân xám, cánh dài : 1 thân đen, cánh cụt.",
          "B. 1 : 1 : 1 : 1.",
          "C. 3 thân xám, cánh dài : 1 thân đen, cánh cụt.",
          "D. 9 : 3 : 3 : 1."], 0),
    ])

    build_mcq_slide("CÂU HỎI LƯỢNG GIÁ", [
        ("Câu 3. Cơ sở tế bào học của hiện tượng di truyền liên kết là:",
         ["A. Các gene quy định tính trạng nằm trên nhiều cặp NST khác nhau.",
          "B. Các gene cùng nằm trên một NST và phân li cùng nhau khi giảm phân.",
          "C. Các tính trạng chỉ được biểu hiện ở cá thể giới đực.",
          "D. NST không nhân đôi trước khi bước vào giảm phân."], 1),
        ("Câu 4. So với phân li độc lập, hiện tượng di truyền liên kết có đặc điểm nổi bật là:",
         ["A. Tạo ra nhiều biến dị tổ hợp hơn ở đời con.",
          "B. Các gene phân bố trên các cặp NST tương đồng khác nhau.",
          "C. Hạn chế biến dị tổ hợp, đảm bảo di truyền bền vững nhóm tính trạng.",
          "D. Không có ứng dụng trong chọn tạo giống cây trồng, vật nuôi."], 2),
    ])

    # =========================================================================
    # SLIDE 22: EM CÓ BIẾT (Layout Product Benefits)
    # =========================================================================
    s22 = add_clean_slide(prs, "Product Benefits")

    lbl22 = add_rect(s22, 0.85, 3.2, 8.2, 1.95, fill_color=C_WHITE, line_color=C_BLUE_ACC, line_w=1.5, rounded=True, radius=0.18)
    lbl22.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_rich_paragraph(lbl22.text_frame, [("EM CÓ BIẾT", 32, True, False, C_BLUE_ACC)], align=PP_ALIGN.CENTER, space_after=0, first=True)

    tb22 = add_textbox(s22, 0.95, 5.45, 31.8, 12.8)
    tf22 = tb22.text_frame
    add_rich_paragraph(tf22, [
        ("Vì sao ruồi giấm trở thành \"sinh vật mô hình vàng\" của di truyền học?", 24.5, True, False, C_YELLOW),
    ], space_after=12, first=True)
    add_rich_paragraph(tf22, [
        ("➤  Ruồi giấm (Drosophila melanogaster) ", 20.5, True, False, C_CYAN),
        ("có kích thước nhỏ, dễ nuôi trong ống nghiệm, đẻ nhiều trứng và vòng đời rất ngắn (chỉ khoảng 10 – 14 ngày ở 25°C), giúp các nhà khoa học theo dõi được nhiều thế hệ trong thời gian ngắn.", 20.5, False, False, C_WHITE),
    ], space_after=10, line_spacing=1.28)
    add_rich_paragraph(tf22, [
        ("➤  Bộ nhiễm sắc thể đơn giản: ", 20.5, True, False, C_CYAN),
        ("Ruồi giấm chỉ có 4 cặp NST (2n = 8) nên rất dễ quan sát và lập bản đồ gene; đồng thời có nhiều cặp tính trạng tương phản dễ nhận biết như màu mắt, màu thân, chiều dài cánh.", 20.5, False, False, C_WHITE),
    ], space_after=10, line_spacing=1.28)
    add_rich_paragraph(tf22, [
        ("➤  Giải Nobel lịch sử: ", 20.5, True, False, C_CYAN),
        ("Nhờ các phát hiện trên ruồi giấm (di truyền liên kết, di truyền liên kết giới tính, lập bản đồ NST), Thomas Hunt Morgan đã được trao Giải Nobel Sinh lí học và Y học năm 1933.", 20.5, False, False, C_WHITE),
    ], line_spacing=1.28)

    # =========================================================================
    # SLIDE 23: CẢM ƠN (Layout Summary)
    # =========================================================================
    s23 = add_clean_slide(prs, "Summary")
    s23.shapes.add_picture(IMG_LOGO_KNTT, Cm(28.8), Cm(0.35), Cm(3.6), Cm(3.6))

    add_textbox(s23, 12.8, 5.2, 20.0, 5.4, "CÁM ƠN CÁC EM ĐÃ\nTHEO DÕI BÀI HỌC",
                font_size=50, bold=True, color=C_CYAN, align=PP_ALIGN.CENTER, line_spacing=1.2)
    add_rect(s23, 17.6, 11.6, 10.6, 0.08, fill_color=C_CYAN)
    add_textbox(s23, 12.8, 12.35, 20.0, 2.6, "LỚP KHOA HỌC TỰ NHIÊN\nCÔ CHÂU – THẦY THẠNH",
                font_size=23, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, line_spacing=1.35)

    # ===================== SAVE =====================
    os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)
    prs.save(OUT_PPTX)
    print(f"SUCCESS: Saved {OUT_PPTX} ({len(prs.slides)} slides, {os.path.getsize(OUT_PPTX)/1024/1024:.2f} MB)")

if __name__ == "__main__":
    build()
