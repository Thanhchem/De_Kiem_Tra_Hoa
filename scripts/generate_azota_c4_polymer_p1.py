# -*- coding: utf-8 -*-
"""
Tạo file Word chuẩn upload AZOTA cho CHƯƠNG 4: POLYMER (Hóa học 12)
- Chỉ lấy toàn bộ câu hỏi trắc nghiệm 4 phương án lựa chọn (Phần I - 149 câu).
- Giữ nguyên 100% hình ảnh cấu tạo/đồ thị/sơ đồ, công thức OMML và chỉ số trên/dưới
  từ file nguồn Ngan_Hang_Hoa_12_Chuong_4_Polymer_GiaoVien.docx.
- Sửa triệt để các lỗi công thức WMF bị chồng chữ ở các câu bổ sung (Q141, Q151, Q160,
  Q192, Q193, Q212, Q214, Q215, Q216, Q227), tách bảng Q55, nhúng đoạn ngữ liệu chung
  vào từng câu Q70-Q71 và Q72-Q73 để Azota trộn đề độc lập hoàn hảo, sửa lời giải sai Q14.
- Định dạng chuẩn Azota:
  + Không header/footer, không bảng, không nhãn [C4-P1-...] hay [Sở ...].
  + Đánh số liên tục Câu 1. -> Câu 149. (in đậm, màu xanh dương #0000FF).
  + Phương án A., B., C., D. (nhãn in đậm, màu #0000FF; CHỈ gạch chân nhãn đáp án đúng).
  + Mỗi câu đều có khối Lời giải: chuẩn Azota.
"""

import os
import re
import sys
import copy
import docx
from lxml import etree
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_ngan_hang_hoa12_c123 import iter_block_items
from generate_5_de_gk1_hoa12 import add_chem_runs

SRC_DOCX = r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\Ngan_Hang_Hoa_12_Chuong_4_Polymer_GiaoVien.docx"
OUT_PATH_1 = r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\Ngan_Hang_Hoa_12_Chuong_4_Polymer_P1_Azota.docx"
OUT_PATH_2 = r"c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12_Chuong_4_Polymer_P1_Azota.docx"

COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)  # #0000FF
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def make_run_xml(text, bold=False, italic=False, underline=False, color_hex=None, size_pt=12, vert_align=None):
    rPr_parts = [
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>',
        f'<w:sz w:val="{int(size_pt * 2)}"/>',
        f'<w:szCs w:val="{int(size_pt * 2)}"/>',
    ]
    if bold:
        rPr_parts.append("<w:b/>")
    else:
        rPr_parts.append('<w:b w:val="0"/>')
    if italic:
        rPr_parts.append("<w:i/>")
    if underline:
        rPr_parts.append('<w:u w:val="single"/>')
    else:
        rPr_parts.append('<w:u w:val="none"/>')
    if color_hex:
        rPr_parts.append(f'<w:color w:val="{color_hex}"/>')
    else:
        rPr_parts.append('<w:color w:val="000000"/>')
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


def get_p_text(p_el):
    return "".join(t.text or "" for t in p_el.findall(".//" + qn("w:t")))


def has_visual_or_math(el):
    return bool(el.xpath('.//*[local-name()="blip" or local-name()="imagedata" or local-name()="oMath"]'))


def is_heading_text(txt):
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
    if txt.strip().upper() in ("ĐẠI CƯƠNG VỀ POLYMER", "VẬT LIỆU POLYMER"):
        return True
    return False


def strip_run_prefix_chars(p_el, n_chars):
    """Xóa đúng n_chars ký tự đầu tiên trong các <w:t> của đoạn văn bản, giữ nguyên mọi phần tử khác."""
    rem = n_chars
    if rem <= 0:
        return
    for r in list(p_el.findall(qn("w:r"))):
        if rem <= 0:
            break
        # Check child elements of run in order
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
        # Remove run if it has no content children left (besides rPr)
        content_children = [c for c in r if etree.QName(c).localname != "rPr"]
        if not content_children:
            p_el.remove(r)


def normalize_run_font(r_el, force_black=False, clear_underline=False, size_pt=12):
    """Chuẩn hóa font Times New Roman 12pt cho run XML, giữ nguyên subscript/superscript/italic/bold."""
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
        r_el.insert(0, rPr)

    # Set Times New Roman
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")

    # Set font size 12pt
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

    # Remove highlight/shading if any
    for tag in ("w:highlight", "w:shd"):
        for el in list(rPr.findall(qn(tag))):
            rPr.remove(el)


def clean_stem_first_para(p_el, new_qnum, orig_qnum):
    """
    Xóa phần đầu 'Câu X. [C4-P1-... | ĐA: ...] [Sở ...]' rồi chèn 'Câu {new_qnum}. ' chuẩn Azota (#0000FF, in đậm).
    """
    full_txt = ""
    # Compute full text including <w:tab/> as '\t'
    for r in p_el.xpath("./w:r"):
        for c in r:
            tag = etree.QName(c).localname
            if tag == "t":
                full_txt += c.text or ""
            elif tag == "tab":
                full_txt += "\t"

    # Match prefix: Câu <num>. [tag1] [source_tag] + whitespace/tabs
    m = re.match(r"^\s*Câu\s+\d+[\.\:]\s*(?:\[[^\]]+\]\s*)*", full_txt)
    prefix_len = len(m.group(0)) if m else 0

    # Extra typo cleanup for Q71: "Để Cho các phát biểu sau:"
    if orig_qnum == 71 and full_txt[prefix_len:].startswith("Để Cho "):
        prefix_len += 3

    strip_run_prefix_chars(p_el, prefix_len)

    # Normalize remaining runs
    for r in p_el.xpath("./w:r"):
        normalize_run_font(r, force_black=True, clear_underline=False, size_pt=12)

    # Prepend "Câu {new_qnum}. " in bold blue #0000FF
    q_run = make_run_xml(f"Câu {new_qnum}. ", bold=True, underline=False, color_hex="0000FF", size_pt=12)
    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(q_run)
    else:
        p_el.insert(0, q_run)

    # Set clean paragraph spacing
    set_para_spacing(p_el, before_pt=6, after_pt=3)


def set_para_spacing(p_el, before_pt=2, after_pt=2, left_indent_cm=None, align=None):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
        p_el.insert(0, pPr)
    for sp in list(pPr.findall(qn("w:spacing"))):
        pPr.remove(sp)
    sp = parse_xml(
        f'<w:spacing {nsdecls("w")} w:before="{int(before_pt * 20)}" w:after="{int(after_pt * 20)}"/>'
    )
    pPr.append(sp)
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


def style_option_paragraph_xml(p_el, correct_ans, orig_qnum):
    """
    Chuẩn hóa đoạn phương án A., B., C., D. trực tiếp trên XML (giữ nguyên hình ảnh nội tuyến
    như ở Câu 6, chỉ số trên/dưới, OMML):
    - Xử lý chính xác ngay cả khi nhãn đáp án bị tách nhiều run (ví dụ run1='A', run2='. ').
    - Tách nhãn A., B., C., D. thành run riêng: bold=True, color=#0000FF, underline=(letter == correct_ans).
    - Toàn bộ nội dung phương án: màu đen, không gạch chân, giữ subscript/superscript/italic/image.
    """
    # Fix known minor typos in option text directly on text nodes
    if orig_qnum == 13:
        for t in p_el.findall(".//" + qn("w:t")):
            if t.text and "Ch" in t.text:
                t.text = t.text.replace("Ch", "CH")
    elif orig_qnum == 69:
        for t in p_el.findall(".//" + qn("w:t")):
            if t.text and "#" in t.text:
                t.text = t.text.replace("#", " ")
    elif orig_qnum == 214:
        for t in p_el.findall(".//" + qn("w:t")):
            if t.text and "là –aminocaproic" in t.text:
                t.text = t.text.replace("là –aminocaproic", "là ε–aminocaproic")

    pPr = p_el.find(qn("w:pPr"))

    # 1. Phẳng hóa thành luồng token nguyên tử:
    #    ('char', ch, orig_rPr) | ('tab',) | ('elem', el_xml)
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

    # 2. Quét luồng token, nhận diện chính xác nhãn [A-D]. ở đầu dòng, sau tab, hoặc sau >=2 khoảng trắng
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

        # Bỏ khoảng trắng dẫn đầu tại boundary trước nhãn A./B./C./D.
        if at_boundary and kind == "char" and val in (" ", "\u00a0"):
            i += 1
            continue

        # Kiểm tra nhãn [A-D]. (dù 'A' và '.' nằm cùng run hay tách khác run!)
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
            # Bỏ các khoảng trắng ngay sau dấu chấm
            while i < n and tokens[i][0] == "char" and tokens[i][1] in (" ", "\u00a0"):
                i += 1
            at_boundary = False
            continue

        if kind == "tab":
            flush_buf()
            # Gộp các tab liên tiếp thành 1 tab sạch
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

        # Kiểm tra >=2 khoảng trắng ngay trước nhãn [A-D]. -> chuyển thành tab + boundary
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

        # Ký tự nội dung bình thường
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

    # Replace children of p_el
    for ch in list(p_el):
        p_el.remove(ch)
    for ch in new_children:
        p_el.append(ch)

    set_para_spacing(p_el, before_pt=2, after_pt=2, left_indent_cm=0.5)


def make_chem_paragraph(doc, text, prefix_runs=None, before_pt=2, after_pt=2, left_indent_cm=None, align=None):
    """Tạo đoạn văn bản mới bằng python-docx với công thức hóa học có chỉ số chuẩn."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before_pt)
    p.paragraph_format.space_after = Pt(after_pt)
    if left_indent_cm is not None:
        p.paragraph_format.left_indent = Cm(left_indent_cm)
    if align is not None:
        p.alignment = align
    if prefix_runs:
        for txt, bld, und, col in prefix_runs:
            r = p.add_run(txt)
            r.bold = bld
            r.underline = und
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            if col is not None:
                r.font.color.rgb = col
    if text:
        add_chem_runs(p, text, bold=False, underline=False, color=None, size=12)
    return p


def add_azota_options_from_dict(doc, opts_dict, correct_ans):
    """Tạo các dòng phương án A, B, C, D từ dict text (dùng cho Q212 và Q227 bị lỗi WMF)."""
    max_len = max(len(v) for v in opts_dict.values())

    def render_opt(p, letter, txt, prefix_tab=False):
        if prefix_tab:
            p.add_run("\t")
        is_corr = (letter == correct_ans)
        r_lbl = p.add_run(f"{letter}.")
        r_lbl.bold = True
        r_lbl.underline = is_corr
        r_lbl.font.name = "Times New Roman"
        r_lbl.font.size = Pt(12)
        r_lbl.font.color.rgb = COLOR_AZOTA_BLUE

        r_sp = p.add_run(" ")
        r_sp.font.name = "Times New Roman"
        r_sp.font.size = Pt(12)
        add_chem_runs(p, txt, bold=False, underline=False, color=None, size=12)

    if max_len <= 38:
        for pair in [("A", "B"), ("C", "D")]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(8.5), WD_TAB_ALIGNMENT.LEFT)
            render_opt(p, pair[0], opts_dict[pair[0]], False)
            render_opt(p, pair[1], opts_dict[pair[1]], True)
    else:
        for letter in ["A", "B", "C", "D"]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            render_opt(p, letter, opts_dict[letter], False)


# Các bản vá triệt để cho 9 câu bổ sung có công thức WMF bị chồng chữ + Q14 bị lệch lời giải
WMF_PATCHES = {
    141: {
        "stem": ["Polymer (–CH2–CH=CH–CH2–)n có tên gọi là"],
        "drop_imgs": True,
    },
    151: {
        "stem": [
            "Polymer Z được tổng hợp theo phương trình hóa học sau:",
            "nH2N–[CH2]6–NH2 + nHOOC–[CH2]4–COOH → (–HN–[CH2]6–NH–CO–[CH2]4–CO–)n + 2nH2O",
            "Polymer Z được điều chế bằng phản ứng",
        ],
        "drop_imgs": True,
    },
    160: {
        "stem": [
            "Nhiệt độ tự bốc cháy là nhiệt độ thấp nhất ở áp suất khí quyển mà chất cháy tự cháy trong không khí dù không cần tiếp xúc với nguồn lửa. Khi nhà kho chứa các đồ vật làm bằng nhựa poly(vinyl chloride) (PVC) bị cháy sẽ tạo nên khói đám cháy có nhiệt độ rất cao và chứa các khí như HCl, CO,... Trong khi di chuyển ra xa đám cháy, cần cúi thấp người, đồng thời dùng khăn ướt che mũi và miệng.",
            "Cho các phát biểu sau:",
            "(a) Khăn ướt không có tác dụng hạn chế khí HCl đi vào cơ thể.",
            "(b) Việc cúi thấp người nhằm tránh khói đám cháy (có xu hướng bốc lên cao).",
            "(c) Khói từ đám cháy nhựa PVC độc hại hơn khói từ đám cháy các đồ vật làm bằng gỗ.",
            "(d) Việc sử dụng nước để chữa cháy nhằm mục đích hạ nhiệt độ đám cháy thấp hơn nhiệt độ tự bốc cháy của PVC.",
            "Các phát biểu đúng là",
        ],
        "drop_imgs": True,
    },
    192: {
        "stem": [
            "Polymer X là chất rắn trong suốt, có khả năng cho ánh sáng truyền qua tốt nên được dùng để chế tạo thủy tinh hữu cơ. Tên gọi của X là"
        ],
        "drop_imgs": True,
    },
    193: {
        "stem": [
            "Polystyrene (PS) là chất nhiệt dẻo thường được sử dụng để sản xuất đồ nhựa như li, chén dùng một lần hoặc hộp đựng thức ăn mang về tại các cửa hàng. Ở khoảng trên 80 °C, PS bị biến đổi trở nên mềm, dính. Do vậy, nên tránh hâm nóng thực phẩm chứa trong các loại hộp này. Monomer được dùng để điều chế PS là"
        ],
        "drop_imgs": True,
    },
    212: {
        "stem": [
            "Cellulose triacetate (CTA) là polymer được sản xuất thương mại lần đầu tiên ở Mỹ vào năm 1954. Polymer này được sử dụng để sản xuất tơ sợi chống nhăn, màng cho màn hình tinh thể lỏng,... Công thức của cellulose triacetate là"
        ],
        "opts": {
            "A": "[C6H7O2(OCOCH3)3]n.",
            "B": "(–NH–[CH2]5–CO–)n.",
            "C": "(–CH2–C(CH3)(COOCH3)–)n.",
            "D": "[C6H7O2(ONO2)3]n.",
        },
        "sol": "Chọn đáp án A ([C6H7O2(OCOCH3)3]n).",
        "drop_imgs": True,
    },
    215: {
        "stem": [
            "Tơ sợi là một nguyên liệu quan trọng trong ngành dệt may và nhiều lĩnh vực khác. Cho các phát biểu sau:",
            "a) Tơ nylon–6,6 và tơ capron thuộc loại tơ polyamide.",
            "b) Tơ nylon, tơ tằm, tơ visco đều bền với nhiệt độ.",
            "c) Quần áo được dệt bằng sợi len lông cừu, tơ tằm không nên giặt với xà phòng có độ kiềm cao.",
            "d) Tơ capron và tơ olon đều có thành phần chứa nhóm –CO–NH–.",
            "Số phát biểu đúng là",
        ],
        "drop_imgs": True,
    },
    216: {
        "stem": [
            "Phản ứng: nCH2=CH–CH=CH2 → (–CH2–CH=CH–CH2–)n (xt, p, t°), dùng để điều chế polymer nào sau đây?"
        ],
        "drop_imgs": True,
    },
    227: {
        "stem": ["Polychloroprene có công thức là"],
        "opts": {
            "A": "(–CH2–CH2–)n.",
            "B": "(–CH2–CH=CH–CH2–)n.",
            "C": "(–CH2–CHCl–)n.",
            "D": "(–CH2–CCl=CH–CH2–)n.",
        },
        "sol": "Chọn đáp án D ((–CH2–CCl=CH–CH2–)n).",
        "drop_imgs": True,
    },
}

SOL_OVERRIDE = {
    14: "Poly(methyl methacrylate) được điều chế bằng phản ứng trùng hợp methyl methacrylate: CH2=C(CH3)–COOCH3. Chọn đáp án C.",
}


def extract_p1_questions_and_passages(doc):
    """
    Trích xuất toàn bộ 149 câu P1 (giữ nguyên XML gốc) từ 3 vùng P1 trong file C4 Giáo viên,
    đồng thời tách riêng 2 đoạn ngữ liệu chung (Q70-71 và Q72-73).
    """
    blocks = list(iter_block_items(doc))

    # Xác định chính xác các vùng P1 dựa vào tiêu đề mục
    ranges = []
    cur_start = None
    for idx, (bt, blk) in enumerate(blocks):
        if bt != "p":
            continue
        tl = blk.text.strip().lower()
        if "trắc nghiệm nhiều phương án lựa chọn" in tl:
            cur_start = idx
        elif cur_start is not None and ("trắc nghiệm đúng" in tl and "sai" in tl):
            ranges.append((cur_start, idx))
            cur_start = None
    if cur_start is not None:
        ranges.append((cur_start, len(blocks)))

    print("Vùng P1 tìm thấy:", ranges)

    questions = []
    cur_q = None
    pending_passage = []  # Lưu đoạn ngữ liệu chung trước Q70-71 và Q72-73
    passage_by_qnum = {}  # orig_qnum -> list[p_el]

    def flush_q():
        nonlocal cur_q
        if cur_q:
            questions.append(cur_q)
            cur_q = None

    for r_s, r_e in ranges:
        in_passage_targets = []
        for idx in range(r_s, r_e):
            bt, blk = blocks[idx]
            if bt == "p":
                p_el = blk._p
                txt = blk.text.strip()
                vis = has_visual_or_math(p_el)
                if not txt and not vis:
                    continue
                if is_heading_text(txt) and not re.match(r"^Câu\s+\d+[\.\:]", txt):
                    continue

                # Kiểm tra đoạn ngữ liệu chung: "Sử dụng thông tin..."
                m_pass = re.search(r"Sử dụng thông tin.*câu\s*(?:số\s*)?(\d+)\s*[–\-−]\s*(\d+)", txt, re.IGNORECASE)
                if m_pass:
                    flush_q()
                    q_from, q_to = int(m_pass.group(1)), int(m_pass.group(2))
                    in_passage_targets = list(range(q_from, q_to + 1))
                    pending_passage = []
                    continue

                m_q = re.match(r"^Câu\s+(\d+)[\.\:]", txt)
                if m_q:
                    qn_val = int(m_q.group(1))
                    if in_passage_targets and pending_passage:
                        for tq in in_passage_targets:
                            passage_by_qnum[tq] = list(pending_passage)
                        in_passage_targets = []
                        pending_passage = []
                    flush_q()
                    m_da = re.search(r"ĐA:\s*([A-D])", txt)
                    cur_q = {
                        "orig_num": qn_val,
                        "answer": m_da.group(1) if m_da else "",
                        "stem_els": [copy.deepcopy(p_el)],
                        "opt_els": [],
                        "sol_els": [],
                        "in_sol": False,
                    }
                    continue

                if in_passage_targets:
                    pending_passage.append(copy.deepcopy(p_el))
                    continue

                if cur_q:
                    if txt.startswith("Hướng dẫn giải"):
                        cur_q["in_sol"] = True
                        # Nếu nội dung nằm cùng dòng: "Hướng dẫn giải: Chọn đáp án ..."
                        rest_sol = re.sub(r"^Hướng dẫn giải\s*[:.]?\s*", "", txt).strip()
                        if rest_sol:
                            p_cp = copy.deepcopy(p_el)
                            # Xóa phần "Hướng dẫn giải: " ở đầu
                            m_hdr = re.match(r"^\s*Hướng dẫn giải\s*[:.]?\s*", get_p_text(p_cp))
                            if m_hdr:
                                strip_run_prefix_chars(p_cp, len(m_hdr.group(0)))
                            cur_q["sol_els"].append(p_cp)
                        continue

                    if cur_q["in_sol"]:
                        cur_q["sol_els"].append(copy.deepcopy(p_el))
                    else:
                        if re.match(r"^[A-D]\.", txt):
                            cur_q["opt_els"].append(copy.deepcopy(p_el))
                        else:
                            cur_q["stem_els"].append(copy.deepcopy(p_el))

            elif bt == "tbl":
                # Unwrap Q55 layout table (1x2: col0 = stem paragraph, col1 = image paragraph)
                first_p = blk.rows[0].cells[0].paragraphs[0]
                ftxt = first_p.text.strip()
                m_q = re.match(r"^Câu\s+(\d+)[\.\:]", ftxt)
                if m_q:
                    flush_q()
                    qn_val = int(m_q.group(1))
                    m_da = re.search(r"ĐA:\s*([A-D])", ftxt)
                    stem_list = []
                    for row in blk.rows:
                        for cell in row.cells:
                            for cp in cell.paragraphs:
                                if cp.text.strip() or has_visual_or_math(cp._p):
                                    stem_list.append(copy.deepcopy(cp._p))
                    cur_q = {
                        "orig_num": qn_val,
                        "answer": m_da.group(1) if m_da else "",
                        "stem_els": stem_list,
                        "opt_els": [],
                        "sol_els": [],
                        "in_sol": False,
                    }

    flush_q()
    return questions, passage_by_qnum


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
            # Keep one empty paragraph required by OOXML
            el.append(parse_xml(f'<w:p {nsdecls("w")}/>'))


def build_azota_c4_p1():
    doc = docx.Document(SRC_DOCX)
    questions, passage_by_qnum = extract_p1_questions_and_passages(doc)
    print(f"Tổng số câu P1 trích xuất được: {len(questions)}")
    print(f"Các câu có ngữ liệu chung nhúng trực tiếp: {sorted(passage_by_qnum.keys())}")

    # Xóa sạch nội dung body (giữ lại <w:sectPr>)
    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    for child in list(body):
        if child is not sectPr:
            body.remove(child)

    clear_headers_footers_and_setup_page(doc)

    # Helper chèn element trước sectPr
    def append_el(el):
        if sectPr is not None:
            sectPr.addprevious(el)
        else:
            body.append(el)

    # 1. Tiêu đề PHẦN I chuẩn Azota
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

    # 2. Ghi từng câu hỏi 1 -> 149
    for new_idx, q in enumerate(questions, 1):
        orig_qnum = q["orig_num"]
        ans = q["answer"]
        patch = WMF_PATCHES.get(orig_qnum)

        # ----- THÂN CÂU HỎI -----
        if patch and "stem" in patch:
            # Dùng bản vá text sạch (thay các ảnh WMF bị chồng chữ)
            stem_lines = patch["stem"]
            make_chem_paragraph(
                doc,
                stem_lines[0],
                prefix_runs=[(f"Câu {new_idx}. ", True, False, COLOR_AZOTA_BLUE)],
                before_pt=6,
                after_pt=3,
            )
            for extra in stem_lines[1:]:
                make_chem_paragraph(doc, extra, before_pt=1, after_pt=2)
        else:
            # Nếu câu có đoạn ngữ liệu chung (Q70, Q71, Q72, Q73), gộp ngữ liệu chung vào ngay sau nhãn Câu X.
            if orig_qnum in passage_by_qnum:
                pass_els = [copy.deepcopy(pe) for pe in passage_by_qnum[orig_qnum]]
                # Gắn nhãn "Câu {new_idx}. " vào đầu đoạn ngữ liệu đầu tiên
                first_pass = pass_els[0]
                for r in first_pass.xpath("./w:r"):
                    normalize_run_font(r, force_black=True, size_pt=12)
                q_run = make_run_xml(f"Câu {new_idx}. ", bold=True, underline=False, color_hex="0000FF", size_pt=12)
                pPr = first_pass.find(qn("w:pPr"))
                if pPr is not None:
                    pPr.addnext(q_run)
                else:
                    first_pass.insert(0, q_run)
                set_para_spacing(first_pass, before_pt=6, after_pt=2)
                append_el(first_pass)

                for pe in pass_els[1:]:
                    for r in pe.xpath("./w:r"):
                        normalize_run_font(r, force_black=True, size_pt=12)
                    set_para_spacing(pe, before_pt=2, after_pt=2)
                    append_el(pe)

                # Tiếp theo là câu hỏi chính (bỏ nhãn Câu cũ)
                first_stem = copy.deepcopy(q["stem_els"][0])
                full_t = ""
                for r in first_stem.xpath("./w:r"):
                    for c in r:
                        tag = etree.QName(c).localname
                        if tag == "t":
                            full_t += c.text or ""
                        elif tag == "tab":
                            full_t += "\t"
                m_pref = re.match(r"^\s*Câu\s+\d+[\.\:]\s*(?:\[[^\]]+\]\s*)*", full_t)
                pref_len = len(m_pref.group(0)) if m_pref else 0
                if orig_qnum == 71 and full_t[pref_len:].startswith("Để Cho "):
                    pref_len += 3
                strip_run_prefix_chars(first_stem, pref_len)
                for r in first_stem.xpath("./w:r"):
                    normalize_run_font(r, force_black=True, size_pt=12)
                set_para_spacing(first_stem, before_pt=2, after_pt=3)
                append_el(first_stem)

                for extra_el in q["stem_els"][1:]:
                    ep = copy.deepcopy(extra_el)
                    for r in ep.xpath("./w:r"):
                        normalize_run_font(r, force_black=True, size_pt=12)
                    set_para_spacing(ep, before_pt=1, after_pt=2)
                    append_el(ep)
            else:
                # Câu hỏi chuẩn bình thường: giữ nguyên toàn bộ XML gốc (ảnh, công thức, chỉ số)
                first_stem = copy.deepcopy(q["stem_els"][0])
                clean_stem_first_para(first_stem, new_idx, orig_qnum)
                append_el(first_stem)

                for extra_el in q["stem_els"][1:]:
                    ep = copy.deepcopy(extra_el)
                    for r in ep.xpath("./w:r"):
                        normalize_run_font(r, force_black=True, size_pt=12)
                    # Nếu đoạn chỉ chứa hình ảnh, căn giữa đẹp
                    if not get_p_text(ep).strip() and has_visual_or_math(ep):
                        set_para_spacing(ep, before_pt=2, after_pt=2, align="center")
                    else:
                        set_para_spacing(ep, before_pt=1, after_pt=2)
                    append_el(ep)

        # ----- CÁC PHƯƠNG ÁN A, B, C, D -----
        if patch and "opts" in patch:
            add_azota_options_from_dict(doc, patch["opts"], ans)
        else:
            for opt_el in q["opt_els"]:
                op = copy.deepcopy(opt_el)
                style_option_paragraph_xml(op, ans, orig_qnum)
                append_el(op)

        # ----- LỜI GIẢI CHUẨN AZOTA -----
        p_lg = doc.add_paragraph()
        p_lg.paragraph_format.space_before = Pt(3)
        p_lg.paragraph_format.space_after = Pt(2)
        r_lg = p_lg.add_run("Lời giải:")
        r_lg.font.name = "Times New Roman"
        r_lg.font.size = Pt(12)

        if orig_qnum in SOL_OVERRIDE:
            make_chem_paragraph(doc, SOL_OVERRIDE[orig_qnum], before_pt=1, after_pt=2)
        elif patch and "sol" in patch:
            make_chem_paragraph(doc, patch["sol"], before_pt=1, after_pt=2)
        elif q["sol_els"]:
            valid_sol_written = False
            for s_el in q["sol_els"]:
                sp = copy.deepcopy(s_el)
                stxt = get_p_text(sp).strip()
                if not stxt and not has_visual_or_math(sp):
                    continue
                for r in sp.xpath("./w:r"):
                    normalize_run_font(r, force_black=True, clear_underline=False, size_pt=12)
                set_para_spacing(sp, before_pt=1, after_pt=2)
                append_el(sp)
                valid_sol_written = True
            if not valid_sol_written:
                make_chem_paragraph(doc, f"Chọn đáp án {ans}.", before_pt=1, after_pt=2)
        else:
            make_chem_paragraph(doc, f"Chọn đáp án {ans}.", before_pt=1, after_pt=2)

    # 3. Lưu file vào cả 2 vị trí chuẩn
    for out_p in (OUT_PATH_1, OUT_PATH_2):
        os.makedirs(os.path.dirname(out_p), exist_ok=True)
        doc.save(out_p)
        print(f"  + Đã lưu: {out_p}")

    print("\n=== HOÀN TẤT XUẤT FILE AZOTA CHƯƠNG 4 (POLYMER - 149 CÂU 4 LỰA CHỌN) ===")


if __name__ == "__main__":
    build_azota_c4_p1()
