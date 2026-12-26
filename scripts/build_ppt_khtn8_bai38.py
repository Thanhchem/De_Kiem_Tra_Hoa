import os
import sys
sys.path.insert(0, os.path.dirname(__file__))

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from ppt_khtn_theme import (
    NAVY_BG, HEADER_BG, SUBHEADER_BG, HEADER_TXT, YELLOW, GOLD, CREAM, WHITE,
    LIGHT_BLUE, CARD_BG, CARD_BORDER, BLUE_ACCENT, GREEN_OK, RED_ALERT,
    FONT_HEAD, FONT_BODY,
    new_presentation, add_slide, add_header, add_slide_number,
    add_question_banner, add_callout_box, add_textbox, add_image_fit,
    add_leader_tag, add_styled_table, add_notes, add_click_animations,
    add_quiz_slide
)

OUT_FILE = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN8\KHTN8_Bai38_He_Noi_Tiet_O_Nguoi.pptx'
os.makedirs(os.path.dirname(OUT_FILE), exist_ok=True)

prs = new_presentation()

# ==============================================================================
# SLIDE 1: TRANG BÌA (Theo mẫu Slide 1 Nguyên sinh vật)
# ==============================================================================
s1 = add_slide(prs, transition='push')
add_image_fit(s1, 'b38_cover.jpg', left=0.55, top=0.95, max_w=5.30, max_h=5.60, white_frame=False)
add_textbox(s1, 6.05, 1.85, 6.80, 0.65, ['KHOA HỌC TỰ NHIÊN 8 — KẾT NỐI TRI THỨC'],
            font_size=20, color=LIGHT_BLUE, bold=True, font_name=FONT_HEAD)
add_textbox(s1, 6.05, 2.55, 6.85, 1.80, ['BÀI 38:', 'HỆ NỘI TIẾT Ở NGƯỜI'],
            font_size=44, color=YELLOW, bold=True, font_name=FONT_HEAD, space_after=4)
# Thin golden accent bar
line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.12), Inches(4.55), Inches(4.60), Inches(0.06))
line.fill.solid(); line.fill.fore_color.rgb = CARD_BORDER; line.line.fill.background()
add_textbox(s1, 6.05, 4.78, 6.80, 0.70, ['CHỦ ĐỀ: SINH HỌC CƠ THỂ NGƯỜI'],
            font_size=23, color=WHITE, bold=True, font_name=FONT_HEAD)
add_notes(s1, 'Giới thiệu Bài 38: Hệ nội tiết ở người (SGK KHTN 8 – Kết nối tri thức với cuộc sống, trang 157–159).')

# ==============================================================================
# SLIDE 2: KHỞI ĐỘNG – TÌNH HUỐNG NÊU VẤN ĐỀ (Trang 157)
# ==============================================================================
s2 = add_slide(prs, transition='push')
add_header(s2, 'KHỞI ĐỘNG – ĐẶT VẤN ĐỀ', 'icon_endocrine.png')
add_question_banner(
    s2,
    'Anh Kosen (Thổ Nhĩ Kì) cao **2,51 m** – người cao nhất thế giới; anh Dangi (Nepal) cao **0,51 m** – người trưởng thành thấp nhất thế giới. Điều gì khiến họ cao lớn hoặc thấp bé bất thường?',
    top=0.82, height=1.28, font_size=22
)
add_image_fit(s2, 'b38_hook_height.jpg', left=0.80, top=2.22, max_w=7.60, max_h=4.35, white_frame=False)
# Captions under height image
add_textbox(s2, 1.05, 6.56, 2.55, 0.45, ['Anh Kosen (2,51 m)'], font_size=16.5, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)
add_textbox(s2, 3.60, 6.56, 2.30, 0.45, ['Trung bình (~1,70 m)'], font_size=16, color=LIGHT_BLUE, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)
add_textbox(s2, 5.90, 6.56, 2.50, 0.45, ['Anh Dangi (0,51 m)'], font_size=16.5, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

box_s2 = add_callout_box(
    s2, 8.65, 2.28, 4.25, 4.45,
    [
        '• Sự phát triển chiều cao bất thường liên quan trực tiếp đến hoạt động của **hệ nội tiết**.',
        '• Cụ thể là sự rối loạn tiết **hormone tăng trưởng (GH)** của **tuyến yên** ở giai đoạn đang lớn.',
        '→ Vậy hệ nội tiết gồm những tuyến nào và hoạt động ra sao?'
    ],
    title='GỢI MỞ BÀI HỌC', font_size=17, bold_color=YELLOW, space_after=6
)
add_click_animations(s2, [box_s2])
add_slide_number(s2, 2)
add_notes(s2, 'GV nêu tình huống thực tế (SGK tr. 157): Sultan Kösen (2,51 m – kỉ lục 9/5/2011) và Chandra Bahadur Dangi (0,51 m – kỉ lục 26/2/2012). Cho HS dự đoán trước khi bấm hiện khung Gợi mở.')

# ==============================================================================
# SLIDE 3: I. CÁC TUYẾN NỘI TIẾT – KHÁI NIỆM & CƠ CHẾ HOẠT ĐỘNG
# ==============================================================================
s3 = add_slide(prs, transition='push')
add_header(s3, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png')
add_image_fit(s3, 'b38_hormone_mechanism.jpg', left=0.50, top=0.95, max_w=12.33, max_h=3.45, white_frame=True)
# Crisp labels under 3 stages of mechanism diagram
add_textbox(s3, 0.90, 4.46, 3.20, 0.48, ['1. Tuyến nội tiết tiết hormone'], font_size=19, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)
add_textbox(s3, 4.75, 4.46, 3.80, 0.48, ['2. Vận chuyển theo đường máu'], font_size=19, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)
add_textbox(s3, 9.05, 4.46, 3.55, 0.48, ['3. Tác động đến cơ quan đích'], font_size=19, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

box_s3 = add_callout_box(
    s3, 0.50, 5.08, 12.33, 2.02,
    [
        '• Các tuyến nội tiết tiết ra **hormone** đổ thẳng vào **máu**, vận chuyển đến **cơ quan đích** để điều khiển, điều hòa hoạt động các cơ quan và duy trì ổn định môi trường trong cơ thể.',
        '• Hormone có **hoạt tính sinh học cao**: chỉ cần một lượng rất nhỏ cũng tạo hiệu quả rõ rệt; rối loạn tiết hormone sẽ ảnh hưởng sinh trưởng, phát triển và gây bệnh.'
    ],
    font_size=19, bold_color=YELLOW
)
add_click_animations(s3, [box_s3])
add_slide_number(s3, 3)
add_notes(s3, 'Phân biệt nhanh cho HS: Tuyến nội tiết không có ống dẫn, sản phẩm (hormone) ngấm thẳng vào máu. Tuyến ngoại tiết (như tuyến nước bọt, tuyến mồ hôi) có ống dẫn đưa chất tiết ra ngoài hoặc vào khoang cơ quan.')

# ==============================================================================
# SLIDE 4: I. VỊ TRÍ CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ (Hình 38.1 làm mới)
# ==============================================================================
s4 = add_slide(prs, transition='fade')
add_header(s4, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png')
add_question_banner(s4, 'Quan sát sơ đồ và xác định vị trí các **tuyến nội tiết** chính trong cơ thể người.', top=0.76, height=0.74, font_size=23)

_, (ix, iy, iw, ih) = add_image_fit(s4, 'b38_endocrine_body.jpg', left=2.85, top=1.58, max_w=7.60, max_h=5.45, white_frame=True)
# Add animated anatomical leader tags anchored to exact normalized coords inside image!
t1 = add_leader_tag(s4, ix + iw*0.50, iy + ih*0.17, 0.35, 1.85, '1. Tuyến yên', w_box=2.35, font_size=15)
t2 = add_leader_tag(s4, ix + iw*0.50, iy + ih*0.28, 10.55, 2.15, '2. Tuyến giáp', w_box=2.45, font_size=15)
t3 = add_leader_tag(s4, ix + iw*0.50, iy + ih*0.56, 0.35, 3.95, '3. Tuyến tụy', w_box=2.35, font_size=15)
t4 = add_leader_tag(s4, ix + iw*0.55, iy + ih*0.64, 10.55, 3.95, '4. Tuyến trên thận', w_box=2.45, font_size=15)
t5 = add_leader_tag(s4, ix + iw*0.76, iy + ih*0.80, 10.55, 5.25, '5a. Buồng trứng (nữ)', w_box=2.50, font_size=14)
t6 = add_leader_tag(s4, ix + iw*0.87, iy + ih*0.84, 10.55, 6.10, '5b. Tinh hoàn (nam)', w_box=2.50, font_size=14)

add_click_animations(s4, [t1, t2, t3, t4, t5, t6])
add_slide_number(s4, 4)
add_notes(s4, 'GV gọi HS chỉ tên từng tuyến nội tiết theo sơ đồ Hình 38.1 rồi bấm chuột để hiện lần lượt 6 nhãn vị trí: Tuyến yên (nền sọ), Tuyến giáp (trước cổ), Tuyến tụy (khoang bụng), Tuyến trên thận (trên 2 quả thận), Buồng trứng (nữ) và Tinh hoàn (nam).')

# ==============================================================================
# SLIDE 5: I.1. TUYẾN YÊN (Hình 38.2 làm mới)
# ==============================================================================
s5 = add_slide(prs, transition='fade')
add_header(s5, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png', '1. Tuyến yên')

_, (px, py, pw, ph) = add_image_fit(s5, 'b38_pituitary.jpg', left=0.45, top=1.42, max_w=6.75, max_h=5.25, white_frame=True)
# Clean subtle callout tags around pituitary target organs
add_textbox(s5, px + pw*0.01, py + ph*0.03, 2.55, 0.36, ['ACTH → Tuyến trên thận'], font_size=11.5, color=RGBColor(0x84,0x3C,0x0C), bold=True, font_name=FONT_HEAD)
add_textbox(s5, px + pw*0.62, py + ph*0.03, 2.45, 0.36, ['Prolactin → Tuyến vú'], font_size=11.5, color=RGBColor(0x84,0x3C,0x0C), bold=True, align=PP_ALIGN.RIGHT, font_name=FONT_HEAD)
add_textbox(s5, px + pw*0.75, py + ph*0.37, 1.60, 0.36, ['ADH → Thận'], font_size=11.5, color=RGBColor(0x84,0x3C,0x0C), bold=True, align=PP_ALIGN.RIGHT, font_name=FONT_HEAD)
add_textbox(s5, px + pw*0.01, py + ph*0.91, 2.25, 0.36, ['GH → Xương, cơ'], font_size=11.5, color=RGBColor(0x84,0x3C,0x0C), bold=True, font_name=FONT_HEAD)
add_textbox(s5, px + pw*0.35, py + ph*0.91, 2.00, 0.36, ['TSH → Tuyến giáp'], font_size=11.5, color=RGBColor(0x84,0x3C,0x0C), bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)
add_textbox(s5, px + pw*0.62, py + ph*0.91, 2.50, 0.36, ['FSH/LH → Tuyến sinh dục'], font_size=11.5, color=RGBColor(0x84,0x3C,0x0C), bold=True, align=PP_ALIGN.RIGHT, font_name=FONT_HEAD)

add_textbox(s5, 0.45, 6.72, 6.75, 0.42, ['Sơ đồ hormone tuyến yên và các cơ quan đích'], font_size=17, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_callout_box(
    s5, 7.42, 1.45, 5.45, 5.25,
    [
        '• **Vị trí:** Nằm ở nền sọ, liên quan mật thiết với vùng dưới đồi.',
        '• **Chức năng "nhạc trưởng":** Tiết các hormone (TSH, ACTH, Gonadotropins...) **kích thích hoạt động của nhiều tuyến nội tiết khác**.',
        '• **Tác động trực tiếp:**',
        '  – Hormone **GH**: kích thích tăng trưởng **cơ và xương**.',
        '  – Hormone **ADH**: điều hòa trao đổi nước ở **thận**.',
        '  – **Oxytocin, Prolactin**: co thắt tử cung, tiết sữa ở tuyến vú.'
    ],
    title='VAI TRÒ CỦA TUYẾN YÊN', font_size=16.5, bold_color=YELLOW, space_after=5
)
add_slide_number(s5, 5)
add_notes(s5, 'Liên hệ lại phần Khởi động: Khi còn nhỏ, nếu tuyến yên tiết quá nhiều GH gây bệnh khổng lồ (như anh Kosen 2,51m); tiết quá ít GH gây bệnh lùn tuyến yên (như anh Dangi 0,51m).')

# ==============================================================================
# SLIDE 6: I.2. TUYẾN GIÁP
# ==============================================================================
s6 = add_slide(prs, transition='fade')
add_header(s6, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png', '2. Tuyến giáp')

add_image_fit(s6, 'b38_thyroid.jpg', left=0.50, top=1.50, max_w=6.25, max_h=4.95, white_frame=True)
add_textbox(s6, 0.50, 6.55, 6.25, 0.45, ['Tuyến giáp hình cánh bướm trước khí quản & thực phẩm giàu iodine'], font_size=16.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_callout_box(
    s6, 7.05, 1.55, 5.80, 4.95,
    [
        '• **Vị trí:** Nằm ở phía trước cổ, ôm lấy khí quản, có hình cánh bướm (tuyến nội tiết lớn nhất cơ thể).',
        '• **Hormone Thyroxine (TH):**',
        '  – Thành phần có chứa **iodine**.',
        '  – Vai trò quan trọng trong **trao đổi chất** và **chuyển hóa năng lượng** ở tế bào.',
        '• **Hormone Calcitonin:**',
        '  – Tham gia điều hòa lượng **calcium (Ca)** và **phosphorus (P)** trong máu.'
    ],
    title='CHỨC NĂNG CỦA TUYẾN GIÁP', font_size=19, bold_color=YELLOW
)
add_slide_number(s6, 6)
add_notes(s6, 'Nhấn mạnh thành phần iodine trong phân tử thyroxine (TH) để chuẩn bị dẫn sang cơ chế bệnh bướu cổ ở phần II. Nguồn thực phẩm giàu iodine: muối iodine, rong biển, cá biển, hải sản.')

# ==============================================================================
# SLIDE 7: I.3. TUYẾN TỤY (TUYẾN PHA)
# ==============================================================================
s7 = add_slide(prs, transition='fade')
add_header(s7, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png', '3. Tuyến tụy (Tuyến pha)')

add_image_fit(s7, 'b38_pancreas.jpg', left=0.45, top=1.42, max_w=7.30, max_h=4.15, white_frame=True)
add_textbox(s7, 0.45, 5.64, 7.30, 0.44, ['Cơ chế điều hòa đường huyết nhờ Insulin (giảm) & Glucagon (tăng)'], font_size=15.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_callout_box(
    s7, 7.95, 1.38, 4.95, 4.72,
    [
        '• **Là tuyến pha** gồm 2 chức năng:',
        '  – **Ngoại tiết:** Tiết dịch tiêu hóa theo ống dẫn đổ vào tá tràng.',
        '  – **Nội tiết:** Tiết 2 hormone điều hòa đường huyết:',
        '    + **Insulin:** Chuyển **glucose → glycogen** dự trữ ở gan ⇒ **giảm** đường huyết.',
        '    + **Glucagon:** Chuyển **glycogen → glucose** ⇒ **tăng** đường huyết khi hạ thấp.'
    ],
    title='CHỨC NĂNG TUYẾN TỤY', font_size=15.5, bold_color=YELLOW, space_after=4
)

# Bottom quick summary ribbon
add_callout_box(
    s7, 0.45, 6.22, 12.45, 0.85,
    ['**Ghi nhớ nhanh:**  Đường huyết TĂNG → tuyến tụy tiết **Insulin** (hạ xuống)   |   Đường huyết GIẢM → tuyến tụy tiết **Glucagon** (nâng lên)'],
    font_size=18.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=BLUE_ACCENT, bold_color=YELLOW
)
add_slide_number(s7, 7)
add_notes(s7, 'Hỏi HS: Tại sao tuyến tụy được gọi là tuyến pha? (Vì vừa có chức năng ngoại tiết – tiết dịch tụy tiêu hóa thức ăn, vừa có chức năng nội tiết – tiết insulin và glucagon vào máu).')

# ==============================================================================
# SLIDE 8: THẢO LUẬN & CHỐT CƠ CHẾ ĐIỀU HÒA ĐƯỜNG HUYẾT (Câu hỏi SGK tr.158)
# ==============================================================================
s8 = add_slide(prs, transition='fade')
add_header(s8, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png', 'Thảo luận – Vận dụng kiến thức tuyến tụy')
add_question_banner(
    s8,
    'Em hãy giải thích vì sao hoạt động của các hormone tuyến tụy giúp **ổn định lượng đường trong máu**? Quá trình tiết hormone này bị rối loạn có thể dẫn đến hậu quả gì?',
    top=1.35, height=1.22, font_size=23
)

b8_1 = add_callout_box(
    s8, 0.65, 2.68, 12.00, 2.05,
    [
        '• **Cơ chế điều hòa đối lập:**',
        '  – Sau bữa ăn (đường huyết tăng): **Insulin** chuyển hóa glucose dư thừa trong máu thành glycogen dự trữ tại gan và cơ → đưa đường huyết về mức ổn định (~0,12%).',
        '  – Khi đói hoặc vận động mạnh (đường huyết giảm): **Glucagon** phân giải glycogen ở gan thành glucose đổ vào máu → nâng đường huyết trở lại mức bình thường.'
    ],
    font_size=17, bold_color=YELLOW, space_after=5
)
b8_2 = add_callout_box(
    s8, 0.65, 4.92, 12.00, 2.02,
    [
        '• **Hậu quả khi rối loạn tiết hormone tuyến tụy:**',
        '  – Thiếu **insulin** (hoặc insulin giảm tác dụng): đường huyết tăng cao kéo dài, thải qua nước tiểu → gây **bệnh đái tháo đường (tiểu đường)**.',
        '  – Rối loạn tăng quá mức insulin hoặc thiếu glucagon: gây **hạ đường huyết**, hoa mắt, chóng mặt, có thể hôn mê nguy hiểm.'
    ],
    font_size=17, border_color=RED_ALERT, bold_color=GOLD, space_after=5
)
add_click_animations(s8, [b8_1, b8_2])
add_slide_number(s8, 8)
add_notes(s8, 'Cho HS thảo luận cặp đôi 2 phút để trả lời câu hỏi SGK tr.158, sau đó bấm lần lượt 2 khung chốt kiến thức.')

# ==============================================================================
# SLIDE 9: I.4. TUYẾN TRÊN THẬN & I.5. TUYẾN SINH DỤC (Bố cục 2 cột)
# ==============================================================================
s9 = add_slide(prs, transition='fade')
add_header(s9, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png', '4. Tuyến trên thận  &  5. Tuyến sinh dục')

# Left Card: Tuyến trên thận
c_left = add_callout_box(
    s9, 0.50, 1.42, 6.00, 5.55,
    [
        '• **Vị trí:** Gồm 1 đôi tuyến úp trên đỉnh 2 quả thận.',
        '• **Hormone Adrenaline & Noradrenaline:**',
        '  – Tăng nhịp tim, co mạch máu, tăng nhịp hô hấp, giãn phế quản.',
        '  – Góp phần **tăng đường huyết** khi đường huyết giảm (giúp cơ thể phản ứng nhanh khi căng thẳng, sợ hãi, vận động mạnh).',
        '• **Các hormone khác:**',
        '  – Điều hòa nồng độ **glucose**, muối **sodium (Na)** và **potassium (K)** trong máu.',
        '  – Điều hòa sinh dục nam, góp phần gây biến đổi đặc tính sinh dục ở nam.'
    ],
    title='4. TUYẾN TRÊN THẬN', font_size=16.5, border_color=GOLD, bold_color=YELLOW, space_after=5
)

# Right Card: Tuyến sinh dục
c_right = add_callout_box(
    s9, 6.82, 1.42, 6.00, 5.55,
    [
        '• **Là tuyến pha** (vừa sản xuất giao tử, vừa tiết hormone sinh dục):',
        '• **Ở nam – Tinh hoàn:**',
        '  – Tiết hormone **testosterone**.',
        '  – Kích thích sự sản sinh **tinh trùng**.',
        '• **Ở nữ – Buồng trứng:**',
        '  – Tiết hormone **estrogen**.',
        '  – Kích thích sự phát triển và **rụng trứng**.',
        '• **Vai trò chung:** Cả hai hormone đều gây ra những **biến đổi cơ thể ở tuổi dậy thì** của nam và nữ.'
    ],
    title='5. TUYẾN SINH DỤC', font_size=16.5, border_color=BLUE_ACCENT, bold_color=YELLOW, space_after=5
)
add_click_animations(s9, [c_left, c_right])
add_slide_number(s9, 9)
add_notes(s9, 'Gợi ý liên hệ thực tế: Hỏi HS vì sao khi gặp tình huống bất ngờ (giật mình, lên bảng kiểm tra), tim đập nhanh, thở gấp? → Do tuyến trên thận tăng tiết adrenaline giúp cơ thể tăng cường năng lượng và oxy kịp thời.')

# ==============================================================================
# SLIDE 10: BẢNG TỔNG HỢP 5 TUYẾN NỘI TIẾT CHÍNH
# ==============================================================================
s10 = add_slide(prs, transition='fade')
add_header(s10, 'I. CÁC TUYẾN NỘI TIẾT TRONG CƠ THỂ NGƯỜI', 'icon_endocrine.png', 'Tổng hợp chức năng các tuyến nội tiết chính')

add_styled_table(
    s10, left=0.45, top=1.42, width=12.43, height=5.55,
    headers=['Tuyến nội tiết', 'Hormone tiêu biểu', 'Chức năng chủ yếu'],
    rows=[
        ['Tuyến yên', 'GH, TSH, ACTH, ADH, Oxytocin, Prolactin...', 'Kích thích nhiều tuyến nội tiết khác; điều hòa tăng trưởng cơ–xương, trao đổi nước ở thận, co thắt tử cung, tiết sữa.'],
        ['Tuyến giáp', 'Thyroxine (TH), Calcitonin', 'Điều hòa trao đổi chất và chuyển hóa năng lượng (cần iodine); điều hòa calcium và phosphorus trong máu.'],
        ['Tuyến tụy\n(Tuyến pha)', 'Insulin, Glucagon', 'Insulin làm giảm đường huyết (glucose → glycogen); Glucagon làm tăng đường huyết (glycogen → glucose).'],
        ['Tuyến trên thận', 'Adrenaline, Noradrenaline...', 'Tăng nhịp tim, co mạch, giãn phế quản, tăng đường huyết; điều hòa muối Na, K và đặc tính sinh dục nam.'],
        ['Tuyến sinh dục\n(Tuyến pha)', 'Testosterone (nam)\nEstrogen (nữ)', 'Kích thích sinh tinh trùng (nam), phát triển & rụng trứng (nữ); tạo các biến đổi cơ thể ở tuổi dậy thì.'],
    ],
    col_widths=[2.45, 3.25, 6.73],
    font_size=16.5
)
add_slide_number(s10, 10)
add_notes(s10, 'Dùng bảng tổng hợp này để HS chốt lại toàn bộ kiến thức mục I vào vở ghi.')

# ==============================================================================
# SLIDE 11: II. MỘT SỐ BỆNH LIÊN QUAN ĐẾN HỆ NỘI TIẾT – 1. BỆNH ĐÁI THÁO ĐƯỜNG
# ==============================================================================
s11 = add_slide(prs, transition='push')
add_header(s11, 'II. MỘT SỐ BỆNH LIÊN QUAN ĐẾN HỆ NỘI TIẾT', 'icon_disease.png', '1. Bệnh đái tháo đường (Tiểu đường)')

add_image_fit(s11, 'b38_diabetes.jpg', left=0.45, top=1.48, max_w=6.20, max_h=5.00, white_frame=True)
add_textbox(s11, 0.45, 6.55, 6.20, 0.45, ['4 biểu hiện điển hình: Ăn nhiều – Uống nhiều – Tiểu nhiều – Sụt cân'], font_size=16, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b11_1 = add_callout_box(
    s11, 6.90, 1.42, 5.95, 2.95,
    [
        '• **Bản chất:** Bệnh rối loạn chuyển hóa **glucose** trong máu.',
        '• **Nguyên nhân:** Do thiếu hormone **insulin** hoặc insulin bị giảm tác dụng điều hòa đường huyết.',
        '• **Cơ chế:** Đường trong máu tăng cao nhưng tế bào không hấp thụ đủ để trao đổi chất → đường thải ra ngoài qua **nước tiểu**.'
    ],
    title='NGUYÊN NHÂN & CƠ CHẾ', font_size=16, bold_color=YELLOW, space_after=4
)
b11_2 = add_callout_box(
    s11, 6.90, 4.55, 5.95, 2.40,
    [
        '• **Triệu chứng:** Ăn nhiều, uống nhiều, đi tiểu nhiều, sụt cân nhanh, mệt mỏi.',
        '• **Biến chứng nguy hiểm:** Mù lòa (tổn thương võng mạc), tổn thương dây thần kinh, **hoại tử da**, suy thận, tim mạch...'
    ],
    title='TRIỆU CHỨNG & BIẾN CHỨNG', font_size=16, border_color=RED_ALERT, bold_color=GOLD, space_after=4
)
add_click_animations(s11, [b11_1, b11_2])
add_slide_number(s11, 11)
add_notes(s11, 'Giải thích cho HS tên gọi "đái tháo đường": lượng glucose trong máu vượt ngưỡng tái hấp thu của thận nên thoát ra nước tiểu. Phân biệt ngắn gọn tiểu đường tuýp 1 (thiếu insulin bẩm sinh/tự miễn) và tuýp 2 (kháng insulin do lối sống, thừa cân).')

# ==============================================================================
# SLIDE 12: EM CÓ BIẾT – CÔNG NGHỆ CHUYỂN GENE SẢN XUẤT INSULIN (SGK tr.159)
# ==============================================================================
s12 = add_slide(prs, transition='fade')
add_header(s12, 'EM CÓ BIẾT', 'icon_bulb.png', 'Sản xuất hormone Insulin nhờ vi khuẩn E. coli chuyển gene')

add_image_fit(s12, 'b38_ecoli_insulin.jpg', left=0.50, top=1.42, max_w=12.33, max_h=3.20, white_frame=True)
# 4 stage labels under workflow
stage_lbls = [
    (0.75, '1. Tách gene insulin\ntừ DNA tế bào người'),
    (3.70, '2. Chuyển gene vào\nplasmid vi khuẩn'),
    (6.85, '3. Nuôi cấy vi khuẩn\nE. coli nhân nhanh'),
    (9.95, '4. Tách chiết hormone\ninsulin số lượng lớn'),
]
for sx, stxt in stage_lbls:
    add_textbox(s12, sx, 4.66, 2.75, 0.70, [stxt], font_size=16, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_callout_box(
    s12, 0.50, 5.45, 12.33, 1.65,
    [
        '• Hormone **insulin** điều trị bệnh đái tháo đường hiện nay **không cần tách trực tiếp từ tuyến tụy người hay động vật** mà được sản xuất nhờ ứng dụng **công nghệ di truyền**.',
        '• Vi khuẩn *E. coli* **chuyển gene** sinh sản cực nhanh tạo ra **lượng lớn insulin tinh khiết, giá thành rẻ**, giúp hàng triệu bệnh nhân đái tháo đường duy trì sự sống.'
    ],
    font_size=18.5, bold_color=YELLOW
)
add_slide_number(s12, 12)
add_notes(s12, 'Mục Em có biết SGK trang 159. Trước năm 1982, insulin phải chiết từ tuyến tụy lợn hoặc bò (giá đắt, dễ gây dị ứng). Nhờ công nghệ DNA tái tổ hợp ở vi khuẩn E. coli, insulin giống hệt của người, an toàn và rẻ hơn rất nhiều.')

# ==============================================================================
# SLIDE 13: II.2. BỆNH BƯỚU CỔ DO THIẾU IODINE
# ==============================================================================
s13 = add_slide(prs, transition='fade')
add_header(s13, 'II. MỘT SỐ BỆNH LIÊN QUAN ĐẾN HỆ NỘI TIẾT', 'icon_disease.png', '2. Bệnh bướu cổ do thiếu iodine')

add_image_fit(s13, 'b38_goiter.jpg', left=0.50, top=1.42, max_w=6.75, max_h=3.80, white_frame=True)
add_textbox(s13, 0.55, 5.32, 3.25, 0.44, ['Tuyến giáp bình thường'], font_size=16.5, color=GREEN_OK, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)
add_textbox(s13, 3.90, 5.32, 3.35, 0.44, ['Bướu cổ (Phì đại tuyến giáp)'], font_size=16.5, color=RED_ALERT, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

# Mechanism flow box below image
add_callout_box(
    s13, 0.50, 5.90, 6.75, 1.12,
    ['**Cơ chế:** Thiếu **iodine** → Không tiết đủ **TH** → Tuyến yên tăng tiết **TSH** → Kích thích tuyến giáp hoạt động mạnh → **Phì đại (bướu cổ)**'],
    font_size=16, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW
)

b13 = add_callout_box(
    s13, 7.50, 1.42, 5.35, 5.60,
    [
        '• **Khái niệm:** Bướu cổ là tình trạng **phì đại tuyến giáp** ở vùng trước cổ.',
        '• **Nguyên nhân:** Khẩu phần ăn hằng ngày bị **thiếu iodine** (nguyên liệu tổng hợp hormone thyroxine – TH).',
        '• **Hậu quả nghiêm trọng:**',
        '  – **Ở trẻ em:** Chậm lớn, **trí tuệ chậm phát triển**.',
        '  – **Ở người lớn:** Giảm sút trí nhớ, hoạt động thần kinh suy giảm, mệt mỏi.',
        '• **Phòng tránh hiệu quả nhất:** Sử dụng **muối iodine** và thực phẩm giàu iodine (hải sản, rong biển...) hợp lí hằng ngày.'
    ],
    title='NGUYÊN NHÂN & HẬU QUẢ', font_size=16.5, bold_color=YELLOW, space_after=5
)
add_click_animations(s13, [b13])
add_slide_number(s13, 13)
add_notes(s13, 'Hỏi HS: Vì sao đồng bào miền núi trước đây dễ mắc bệnh bướu cổ hơn vùng ven biển? (Do đất, nước và thực phẩm xa biển thường nghèo iodine; vì vậy Nhà nước phát động chương trình toàn dân sử dụng muối iodine).')

# ==============================================================================
# SLIDE 14: BẢNG SO SÁNH TƯƠNG TÁC – ĐÁI THÁO ĐƯỜNG vs BƯỚU CỔ (Mẫu Slide 26 NSV)
# ==============================================================================
s14 = add_slide(prs, transition='fade')
add_header(s14, 'II. MỘT SỐ BỆNH LIÊN QUAN ĐẾN HỆ NỘI TIẾT', 'icon_disease.png')
add_textbox(s14, 0.50, 0.80, 12.33, 0.52, ['PHÂN BIỆT BỆNH ĐÁI THÁO ĐƯỜNG VÀ BỆNH BƯỚU CỔ DO THIẾU IODINE'],
            font_size=24, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_styled_table(
    s14, left=0.45, top=1.42, width=12.43, height=5.55,
    headers=['Tiêu chí so sánh', 'Bệnh đái tháo đường', 'Bệnh bướu cổ do thiếu iodine'],
    rows=[
        ['Tuyến nội tiết liên quan', 'Tuyến tụy (hormone insulin).', 'Tuyến giáp (hormone thyroxine – TH) và tuyến yên (TSH).'],
        ['Nguyên nhân gây bệnh', 'Thiếu insulin hoặc insulin bị giảm tác dụng điều hòa lượng glucose trong máu.', 'Cơ thể thiếu iodine → không tạo đủ TH → tuyến yên tăng tiết TSH làm phì đại tuyến giáp.'],
        ['Biểu hiện & Hậu quả', 'Ăn nhiều, uống nhiều, tiểu nhiều, sụt cân; biến chứng mù lòa, tổn thương thần kinh, hoại tử da...', 'Cổ phình to; trẻ em chậm lớn, trí tuệ chậm phát triển; người lớn giảm trí nhớ, suy giảm thần kinh.'],
        ['Biện pháp phòng chống', 'Chế độ ăn cân bằng, hạn chế đường/tinh bột tinh chế, tập thể dục đều đặn, giữ cân nặng hợp lí, khám định kì.', 'Sử dụng muối iodine hằng ngày (bảo quản nơi kín, khô ráo), ăn thêm hải sản, cá biển, rong biển.'],
    ],
    col_widths=[2.63, 4.90, 4.90],
    font_size=17
)
add_slide_number(s14, 14)
add_notes(s14, 'Giống mẫu Slide 26 của Nguyên sinh vật: GV có thể cho HS thi đua điền từng tiêu chí vào phiếu học tập trước khi chiếu bảng tổng kết chuẩn.')

# ==============================================================================
# SLIDE 15: THẢO LUẬN NHÓM & BIỆN PHÁP BẢO VỆ HỆ NỘI TIẾT (SGK tr.159)
# ==============================================================================
s15 = add_slide(prs, transition='push')
add_header(s15, 'III. BẢO VỆ HỆ NỘI TIẾT & VẬN DỤNG THỰC TIỄN', 'icon_shield.png', 'Các biện pháp bảo vệ sức khỏe bản thân và gia đình')

measures = [
    ('1. Dinh dưỡng hợp lí', 'Bổ sung đủ **muối iodine**, rau xanh; hạn chế ăn quá nhiều đồ ngọt, nước ngọt có gas, chất béo bão hòa.', RGBColor(0x1B, 0x4F, 0x72)),
    ('2. Tập luyện thể dục', 'Vận động tối thiểu 30 phút/ngày giúp tăng nhạy cảm với **insulin**, duy trì cân nặng chuẩn, giảm nguy cơ tiểu đường.', RGBColor(0x14, 0x5A, 0x32)),
    ('3. Lối sống lành mạnh', 'Ngủ đủ giấc, hạn chế căng thẳng kéo dài (stress làm rối loạn hormone tuyến trên thận & tuyến yên); không dùng chất kích thích.', RGBColor(0x51, 0x2E, 0x5F)),
    ('4. Khám sức khỏe định kì', 'Kiểm tra đường huyết và khám tuyến giáp định kì để phát hiện sớm rối loạn nội tiết và điều trị kịp thời.', RGBColor(0x7E, 0x51, 0x09)),
]
cards_s15 = []
pos_s15 = [(0.50, 1.48), (6.80, 1.48), (0.50, 4.30), (6.80, 4.30)]
for (mx, my), (mt, md, mcol) in zip(pos_s15, measures):
    c = add_callout_box(s15, mx, my, 6.00, 2.55, [md], title=mt, font_size=18.5,
                        fill_color=mcol, border_color=CARD_BORDER, bold_color=YELLOW)
    cards_s15.append(c)

add_click_animations(s15, cards_s15)
add_slide_number(s15, 15)
add_notes(s15, 'Liên hệ mục Thảo luận nhóm câu 2 (SGK tr.159): yêu cầu mỗi nhóm trình bày 1 biện pháp và giải thích tác dụng cụ thể của biện pháp đó đối với hệ nội tiết.')

# ==============================================================================
# SLIDE 16: NHIỆM VỤ ĐIỀU TRA ĐỊA PHƯƠNG (Bảng 38.1 – SGK tr.159)
# ==============================================================================
s16 = add_slide(prs, transition='fade')
add_header(s16, 'III. BẢO VỆ HỆ NỘI TIẾT & VẬN DỤNG THỰC TIỄN', 'icon_shield.png', 'Hoạt động dự án: Tìm hiểu bệnh nội tiết ở địa phương')

add_textbox(s16, 0.50, 1.38, 12.33, 0.72,
            ['Các nhóm tìm hiểu, thống kê một số bệnh nội tiết thường gặp tại gia đình / địa phương và hoàn thành **Bảng 38.1**:'],
            font_size=21, color=WHITE, bold_color=YELLOW)

add_styled_table(
    s16, left=0.50, top=2.22, width=12.33, height=3.10,
    headers=['Tên bệnh, tật nội tiết', 'Số lượng người mắc', 'Nguyên nhân chính', 'Biện pháp phòng chống'],
    rows=[
        ['Bệnh đái tháo đường', '? (Khảo sát thực tế)', 'Thiếu insulin / chế độ ăn thừa đường, ít vận động', 'Ăn uống khoa học, tập thể dục, khám định kì'],
        ['Bệnh bướu cổ thiếu iodine', '? (Khảo sát thực tế)', 'Chế độ ăn thiếu iodine', 'Dùng muối iodine, ăn hải sản, rong biển'],
        ['Bệnh nội tiết khác (nếu có)', '?', '?', '?'],
    ],
    col_widths=[2.95, 2.38, 3.50, 3.50],
    font_size=16.5
)

add_callout_box(
    s16, 0.50, 5.55, 12.33, 1.45,
    [
        '• **EM CÓ THỂ:** Vận dụng kiến thức bài học để **lựa chọn khẩu phần ăn phù hợp** (đủ iodine, giảm đường tinh luyện, tăng rau xanh) nhằm phòng chống các bệnh về hệ nội tiết cho bản thân và gia đình.'
    ],
    font_size=19, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
)
add_slide_number(s16, 16)
add_notes(s16, 'Giao nhiệm vụ về nhà cho các nhóm thực hiện khảo sát Bảng 38.1 (SGK tr.159) và nộp báo cáo vào tiết học tiếp theo.')

# ==============================================================================
# SLIDE 17: TỔNG KẾT – EM ĐÃ HỌC (SGK tr.159)
# ==============================================================================
s17 = add_slide(prs, transition='fade')
add_header(s17, 'TỔNG KẾT BÀI HỌC – EM ĐÃ HỌC', 'icon_endocrine.png')

add_callout_box(
    s17, 0.75, 1.35, 11.83, 5.45,
    [
        '1. **Các tuyến nội tiết chính** trong cơ thể người gồm: **tuyến yên, tuyến giáp, tuyến tụy, tuyến trên thận** và **tuyến sinh dục**.',
        '2. Các tuyến nội tiết tiết ra **hormone** vận chuyển theo **đường máu** đến **cơ quan đích**, giúp điều khiển và điều hòa hoạt động của các cơ quan cũng như toàn bộ cơ thể.',
        '3. Rối loạn hoạt động của tuyến nội tiết gây ra nhiều bệnh lí nguy hiểm như **bệnh đái tháo đường** (rối loạn insulin tuyến tụy) và **bệnh bướu cổ** (thiếu iodine làm phì đại tuyến giáp).',
        '4. **Chế độ dinh dưỡng cân bằng** (đủ iodine, hạn chế đường), **rèn luyện thể lực** và **khám sức khỏe định kì** là chìa khóa bảo vệ hệ nội tiết khỏe mạnh.'
    ],
    title='KIẾN THỨC CỐT LÕI BÀI 38', font_size=21, bold_color=YELLOW, space_after=14
)
add_slide_number(s17, 17)
add_notes(s17, 'Cho 1–2 HS đọc to phần Tổng kết Em đã học trước khi chuyển sang phần Luyện tập củng cố.')

# ==============================================================================
# SLIDE 18–20: LUYỆN TẬP – CỦNG CỐ (3 CÂU TRẮC NGHIỆM TƯƠNG TÁC)
# ==============================================================================
add_quiz_slide(
    prs, 18, 'LUYỆN TẬP – CỦNG CỐ', 1,
    'Tuyến nào sau đây được gọi là **tuyến pha** (vừa thực hiện chức năng ngoại tiết, vừa thực hiện chức năng nội tiết)?',
    ['Tuyến yên', 'Tuyến giáp', 'Tuyến tụy', 'Tuyến trên thận'],
    correct_idx=2,
    explanation='Tuyến tụy vừa tiết dịch tiêu hóa đổ vào tá tràng (ngoại tiết) vừa tiết hormone insulin và glucagon vào máu điều hòa đường huyết (nội tiết).'
)

add_quiz_slide(
    prs, 19, 'LUYỆN TẬP – CỦNG CỐ', 2,
    'Nguyên nhân trực tiếp dẫn đến **bệnh bướu cổ do thiếu iodine** là do:',
    [
        'Tuyến tụy không tiết đủ hormone insulin',
        'Thiếu iodine để tổng hợp TH, tuyến yên tăng tiết TSH làm phì đại tuyến giáp',
        'Tuyến yên ngừng tiết hormone tăng trưởng GH',
        'Tuyến trên thận tăng tiết quá mức adrenaline'
    ],
    correct_idx=1,
    explanation='Khi cơ thể thiếu iodine, tuyến giáp không tiết đủ thyroxine (TH); tuyến yên phản ứng bằng cách tăng tiết TSH kích thích tuyến giáp phì đại gây bướu cổ.'
)

add_quiz_slide(
    prs, 20, 'LUYỆN TẬP – CỦNG CỐ', 3,
    'Biện pháp nào sau đây giúp **phòng tránh hiệu quả bệnh đái tháo đường**?',
    [
        'Ăn thật nhiều đường và tinh bột tinh chế để bổ sung năng lượng',
        'Hạn chế vận động thể chất để tiết kiệm năng lượng cho cơ thể',
        'Ăn uống cân bằng, giảm đường, tập thể dục đều đặn và khám sức khỏe định kì',
        'Chỉ sử dụng muối iodine trong bữa ăn hằng ngày'
    ],
    correct_idx=2,
    explanation='Duy trì khẩu phần ăn cân bằng (hạn chế đường), rèn luyện thể lực thường xuyên, giữ cân nặng hợp lí và kiểm tra đường huyết định kì giúp phòng tránh đái tháo đường hiệu quả.'
)

prs.save(OUT_FILE)
print('SUCCESSFULLY SAVED:', OUT_FILE, 'Slides:', len(prs.slides))
