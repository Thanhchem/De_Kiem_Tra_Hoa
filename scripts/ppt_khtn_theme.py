import os
import re
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

# === DESIGN TOKENS (Adapted & Standardized from KHTN6-SINHHOC-10-nguyensinhvat.pptx) ===
NAVY_BG      = RGBColor(0x00, 0x20, 0x60)  # Master deep navy
HEADER_BG    = RGBColor(0xDE, 0xEB, 0xF7)  # Pastel blue header strip
SUBHEADER_BG = RGBColor(0xE2, 0xEF, 0xDA)  # Pastel green subheader strip
HEADER_TXT   = RGBColor(0x84, 0x3C, 0x0C)  # Deep rust-brown header text
YELLOW       = RGBColor(0xFF, 0xFF, 0x00)  # Bright yellow title/accent
GOLD         = RGBColor(0xFF, 0xD5, 0x4F)  # Warm gold accent
CREAM        = RGBColor(0xFF, 0xFF, 0xE2)  # Warm cream labels
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)  # Crisp white body text
LIGHT_BLUE   = RGBColor(0xA9, 0xC4, 0xE8)  # Subtle slide number / caption
CARD_BG      = RGBColor(0x22, 0x2A, 0x35)  # Dark slate callout card
CARD_BORDER  = RGBColor(0xF8, 0xCB, 0xAD)  # Soft peach border
BLUE_ACCENT  = RGBColor(0x5B, 0x9B, 0xD5)  # Sky blue accent
GREEN_OK     = RGBColor(0x81, 0xC7, 0x84)  # Correct answer green
RED_ALERT    = RGBColor(0xFF, 0x8A, 0x80)  # Alert coral

TBL_HDR_BG   = RGBColor(0x44, 0x72, 0xC4)
TBL_ROW1_BG  = RGBColor(0xCF, 0xD5, 0xEA)
TBL_ROW2_BG  = RGBColor(0xE9, 0xED, 0xF4)
TBL_TXT_DARK = RGBColor(0x11, 0x18, 0x27)
TBL_COL0_TXT = RGBColor(0x0D, 0x2B, 0x5C)

FONT_HEAD = 'Arial'
FONT_BODY = 'Segoe UI'

ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN8\assets'

def asset(name):
    return os.path.join(ASSETS_DIR, name)

def new_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    # Apply navy background on slide master so every slide inherits cleanly
    master = prs.slide_masters[0]
    bg_fill = master.background.fill
    bg_fill.solid()
    bg_fill.fore_color.rgb = NAVY_BG
    return prs

def add_slide(prs, transition=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    # Also ensure explicit navy background fill for maximum compatibility
    bg_fill = slide.background.fill
    bg_fill.solid()
    bg_fill.fore_color.rgb = NAVY_BG
    if transition in ('push', 'fade'):
        trans_el = parse_xml(
            f'<p:transition {nsdecls("p")} spd="med">'
            f'<p:{transition}/>'
            f'</p:transition>'
        )
        slide._element.append(trans_el)
    return slide

def add_rich_runs(p, text, base_size=20, base_color=WHITE, base_font=FONT_BODY,
                  bold_color=YELLOW, base_bold=False, base_italic=False):
    """Supports **bold highlighted** and *italic* inline markup."""
    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+?\*)', text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run()
        r.font.name = base_font
        r.font.size = Pt(base_size)
        if tok.startswith('**') and tok.endswith('**'):
            r.text = tok[2:-2]
            r.font.bold = True
            r.font.italic = base_italic
            r.font.color.rgb = bold_color
        elif tok.startswith('*') and tok.endswith('*'):
            r.text = tok[1:-1]
            r.font.bold = base_bold
            r.font.italic = True
            r.font.color.rgb = base_color
        else:
            r.text = tok
            r.font.bold = base_bold
            r.font.italic = base_italic
            r.font.color.rgb = base_color

def add_header(slide, title, icon_name=None, subheader=None):
    # Top pastel blue bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.68))
    bar.fill.solid()
    bar.fill.fore_color.rgb = HEADER_BG
    bar.line.fill.background()

    tf = bar.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.86 if icon_name else 0.35)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    r = p.add_run()
    r.text = title
    r.font.name = FONT_HEAD
    r.font.size = Pt(28 if len(title) > 40 else 31)
    r.font.bold = True
    r.font.color.rgb = HEADER_TXT

    if icon_name and os.path.exists(asset(icon_name)):
        slide.shapes.add_picture(asset(icon_name), Inches(0.16), Inches(0.06), width=Inches(0.56), height=Inches(0.56))

    if subheader:
        sub = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.68), Inches(13.333), Inches(0.52))
        sub.fill.solid()
        sub.fill.fore_color.rgb = SUBHEADER_BG
        sub.line.fill.background()
        stf = sub.text_frame
        stf.word_wrap = True
        stf.margin_left = Inches(0.86 if icon_name else 0.35)
        stf.margin_top = Inches(0.03)
        stf.margin_bottom = Inches(0.03)
        stf.vertical_anchor = MSO_ANCHOR.MIDDLE
        sp = stf.paragraphs[0]
        sp.alignment = PP_ALIGN.LEFT
        sr = sp.add_run()
        sr.text = subheader
        sr.font.name = FONT_HEAD
        sr.font.size = Pt(23)
        sr.font.bold = True
        sr.font.color.rgb = HEADER_TXT

def add_slide_number(slide, num):
    tb = slide.shapes.add_textbox(Inches(12.45), Inches(7.12), Inches(0.75), Inches(0.32))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    r = p.add_run()
    r.text = str(num)
    r.font.name = FONT_HEAD
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = LIGHT_BLUE

def add_question_banner(slide, question_text, top=0.80, height=0.86, font_size=25):
    # Subtle blue-tinted left accent bar + crisp white bold question + yellow ? badge
    tb = slide.shapes.add_textbox(Inches(0.45), Inches(top), Inches(11.45), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, question_text, base_size=font_size, base_color=WHITE, base_font=FONT_HEAD,
                  bold_color=YELLOW, base_bold=True)
    # Yellow ? icon on right
    q_icon = asset('icon_question.png')
    if os.path.exists(q_icon):
        slide.shapes.add_picture(q_icon, Inches(12.05), Inches(top + (height - 0.86)/2), width=Inches(0.86), height=Inches(0.86))
    return tb

def add_callout_box(slide, left, top, width, height, lines, title=None, font_size=20,
                    align=PP_ALIGN.LEFT, fill_color=CARD_BG, border_color=CARD_BORDER,
                    bold_color=YELLOW, space_after=8):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.adjustments[0] = 0.06
    box.fill.solid()
    box.fill.fore_color.rgb = fill_color
    box.line.color.rgb = border_color
    box.line.width = Pt(1.8)

    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.24)
    tf.margin_right = Inches(0.24)
    tf.margin_top = Inches(0.16)
    tf.margin_bottom = Inches(0.16)

    first = True
    if title:
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if align == PP_ALIGN.CENTER else PP_ALIGN.LEFT
        p.space_after = Pt(space_after + 2)
        r = p.add_run()
        r.text = title
        r.font.name = FONT_HEAD
        r.font.size = Pt(font_size + 2)
        r.font.bold = True
        r.font.color.rgb = YELLOW
        first = False

    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        p.space_after = Pt(space_after if idx < len(lines) - 1 else 0)
        p.line_spacing = 1.18
        add_rich_runs(p, line, base_size=font_size, base_color=WHITE, base_font=FONT_BODY, bold_color=bold_color)
    return box

def add_textbox(slide, left, top, width, height, lines, font_size=21, color=WHITE,
                bold=False, align=PP_ALIGN.LEFT, font_name=FONT_BODY, bold_color=YELLOW, space_after=8):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after if idx < len(lines) - 1 else 0)
        p.line_spacing = 1.18
        add_rich_runs(p, line, base_size=font_size, base_color=color, base_font=font_name,
                      bold_color=bold_color, base_bold=bold)
    return tb

def add_image_fit(slide, img_name, left, top, max_w, max_h, white_frame=False, border_color=None):
    path = asset(img_name) if not os.path.isabs(img_name) else img_name
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = iw / ih
    pad = 0.08 if white_frame else 0.0
    avail_w = max_w - 2 * pad
    avail_h = max_h - 2 * pad
    if avail_w / avail_h > ratio:
        h = avail_h
        w = h * ratio
    else:
        w = avail_w
        h = w / ratio
    x = left + (max_w - w) / 2
    y = top + (max_h - h) / 2

    frame = None
    if white_frame:
        frame = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x - pad), Inches(y - pad), Inches(w + 2*pad), Inches(h + 2*pad)
        )
        frame.adjustments[0] = 0.03
        frame.fill.solid()
        frame.fill.fore_color.rgb = WHITE
        if border_color:
            frame.line.color.rgb = border_color
            frame.line.width = Pt(2.0)
        else:
            frame.line.color.rgb = RGBColor(0xD0, 0xDC, 0xEB)
            frame.line.width = Pt(1.2)
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    return pic, (x, y, w, h)

def add_leader_tag(slide, x_dot, y_dot, x_box, y_box, text, w_box=2.35, h_box=0.46,
                   dot_color=RGBColor(0xE6, 0x51, 0x00), bg_color=CARD_BG, font_size=16):
    # Connector line from dot to nearest edge of box
    x_end = x_box if x_box > x_dot else (x_box + w_box)
    y_end = y_box + h_box / 2
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x_dot), Inches(y_dot), Inches(x_end), Inches(y_end))
    conn.line.color.rgb = RGBColor(0xE6, 0x51, 0x00)
    conn.line.width = Pt(1.8)

    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x_dot - 0.06), Inches(y_dot - 0.06), Inches(0.12), Inches(0.12))
    dot.fill.solid()
    dot.fill.fore_color.rgb = dot_color
    dot.line.color.rgb = WHITE
    dot.line.width = Pt(1.0)

    tag = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x_box), Inches(y_box), Inches(w_box), Inches(h_box))
    tag.adjustments[0] = 0.18
    tag.fill.solid()
    tag.fill.fore_color.rgb = bg_color
    tag.line.color.rgb = CARD_BORDER
    tag.line.width = Pt(1.4)
    tf = tag.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT_HEAD
    r.font.size = Pt(font_size)
    r.font.bold = True
    r.font.color.rgb = CREAM
    return [conn, dot, tag]

def add_styled_table(slide, left, top, width, height, headers, rows, col_widths=None, font_size=17):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = tbl_shape.table

    if col_widths:
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = Inches(cw)

    # Header row
    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = TBL_HDR_BG
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.10)
        cell.margin_top = cell.margin_bottom = Inches(0.06)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h_text
        r.font.name = FONT_HEAD
        r.font.size = Pt(font_size + 1)
        r.font.bold = True
        r.font.color.rgb = WHITE

    # Data rows
    for r_idx, row_vals in enumerate(rows, start=1):
        bg = TBL_ROW1_BG if r_idx % 2 == 1 else TBL_ROW2_BG
        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.12)
            cell.margin_top = cell.margin_bottom = Inches(0.06)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = 1.12
            if c_idx == 0:
                add_rich_runs(p, val, base_size=font_size, base_color=TBL_COL0_TXT, base_font=FONT_HEAD,
                              bold_color=TBL_COL0_TXT, base_bold=True)
            else:
                add_rich_runs(p, val, base_size=font_size, base_color=TBL_TXT_DARK, base_font=FONT_BODY,
                              bold_color=RGBColor(0xB7, 0x1C, 0x1C), base_bold=False)
    return tbl_shape

def add_notes(slide, text):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text

def add_click_animations(slide, groups):
    """
    Adds clean PowerPoint onClick Fade-In animations.
    `groups`: list of shape OR list-of-shapes (each item in `groups` animates together on 1 click).
    """
    if not groups:
        return
    # Normalize to list of lists of shape_ids
    click_groups = []
    for g in groups:
        if isinstance(g, (list, tuple)):
            ids = [s.shape_id for s in g if s is not None]
        else:
            ids = [g.shape_id] if g is not None else []
        if ids:
            click_groups.append(ids)
    if not click_groups:
        return

    nid = 1
    def next_id():
        nonlocal nid
        nid += 1
        return nid

    pars_xml = []
    for g_idx, ids in enumerate(click_groups):
        inner_nodes = []
        for idx_in_g, sid in enumerate(ids):
            node_type = 'clickEffect' if idx_in_g == 0 else 'withEffect'
            delay = '0'
            inner_nodes.append(f'''
              <p:par>
                <p:cTn id="{next_id()}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node_type}">
                  <p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>
                  <p:childTnLst>
                    <p:set>
                      <p:cBhvr>
                        <p:cTn id="{next_id()}" dur="1" fill="hold">
                          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        </p:cTn>
                        <p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl>
                        <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                      </p:cBhvr>
                      <p:to><p:strVal val="visible"/></p:to>
                    </p:set>
                    <p:animEffect transition="in" filter="fade">
                      <p:cBhvr>
                        <p:cTn id="{next_id()}" dur="350"/>
                        <p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl>
                      </p:cBhvr>
                    </p:animEffect>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            ''')
        pars_xml.append(f'''
          <p:par>
            <p:cTn id="{next_id()}" fill="hold">
              <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
              <p:childTnLst>
                <p:par>
                  <p:cTn id="{next_id()}" fill="hold">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                    <p:childTnLst>
                      {''.join(inner_nodes)}
                    </p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
          </p:par>
        ''')

    timing_xml = f'''
    <p:timing {nsdecls("p")}>
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="{next_id()}" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>
                    {''.join(pars_xml)}
                  </p:childTnLst>
                </p:cTn>
                <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
                <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
              </p:seq>
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
    </p:timing>
    '''
    slide._element.append(parse_xml(timing_xml))

def add_quiz_slide(prs, slide_num, header_title, q_num, question, options, correct_idx, explanation):
    slide = add_slide(prs, transition='fade')
    add_header(slide, header_title, 'icon_quiz.png', f'Câu hỏi {q_num}')
    add_question_banner(slide, question, top=1.35, height=1.10, font_size=24)

    letters = ['A', 'B', 'C', 'D']
    opt_shapes = []
    # 2x2 option cards
    positions = [
        (0.55, 2.75), (6.80, 2.75),
        (0.55, 4.15), (6.80, 4.15),
    ]
    for idx, (ox, oy) in enumerate(positions):
        card = add_callout_box(
            slide, ox, oy, 5.95, 1.15,
            [f'**{letters[idx]}.** {options[idx]}'],
            font_size=20, align=PP_ALIGN.LEFT,
            fill_color=CARD_BG, border_color=BLUE_ACCENT, bold_color=GOLD
        )
        opt_shapes.append(card)

    # Reveal answer banner (animated on click!)
    ans_box = add_callout_box(
        slide, 0.55, 5.55, 12.20, 1.45,
        [f'**Đáp án đúng: {letters[correct_idx]}.** {explanation}'],
        font_size=19, align=PP_ALIGN.LEFT,
        fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
    )
    add_click_animations(slide, [ans_box])
    add_slide_number(slide, slide_num)
    add_notes(slide, f'Đáp án đúng: {letters[correct_idx]}. {explanation}')
    return slide
