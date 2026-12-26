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

OUT_FILE = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN8\KHTN8_Bai40_Sinh_San_O_Nguoi.pptx'
os.makedirs(os.path.dirname(OUT_FILE), exist_ok=True)

prs = new_presentation()

# ==============================================================================
# SLIDE 1: TRANG BÌA (Theo mẫu Slide 1 Nguyên sinh vật)
# ==============================================================================
s1 = add_slide(prs, transition='push')
add_image_fit(s1, 'b40_cover.jpg', left=0.55, top=0.95, max_w=5.30, max_h=5.60, white_frame=False)
add_textbox(s1, 6.05, 1.75, 6.80, 0.65, ['KHOA HỌC TỰ NHIÊN 8 — KẾT NỐI TRI THỨC'],
            font_size=20, color=LIGHT_BLUE, bold=True, font_name=FONT_HEAD)
add_textbox(s1, 6.05, 2.45, 6.85, 1.85, ['BÀI 40:', 'SINH SẢN Ở NGƯỜI'],
            font_size=44, color=YELLOW, bold=True, font_name=FONT_HEAD, space_after=4)
line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.12), Inches(4.45), Inches(4.60), Inches(0.06))
line.fill.solid(); line.fill.fore_color.rgb = CARD_BORDER; line.line.fill.background()
add_textbox(s1, 6.05, 4.68, 6.80, 0.70, ['CHỦ ĐỀ: SINH HỌC CƠ THỂ NGƯỜI  |  3 TIẾT'],
            font_size=22, color=WHITE, bold=True, font_name=FONT_HEAD)
add_notes(s1, 'Bài 40: Sinh sản ở người (3 tiết – Tuần 30, KHTN 8 Kết nối tri thức với cuộc sống).')

# ==============================================================================
# SLIDE 2: KHỞI ĐỘNG & MỤC TIÊU BÀI HỌC (Theo YCCĐ PPCT đã tải lên)
# ==============================================================================
s2 = add_slide(prs, transition='push')
add_header(s2, 'KHỞI ĐỘNG & MỤC TIÊU BÀI HỌC', 'icon_repro.png')
add_question_banner(
    s2,
    'Nhờ cơ chế nào loài người có thể **duy trì nòi giống** qua nhiều thế hệ? Làm thế nào để **bảo vệ sức khỏe sinh sản** ở lứa tuổi học sinh?',
    top=0.82, height=1.10, font_size=22
)

add_callout_box(
    s2, 0.55, 2.15, 12.23, 4.75,
    [
        '• Nêu được **chức năng của hệ sinh dục**; kể tên và trình bày chức năng các **cơ quan sinh dục nam và nữ**.',
        '• Nêu được khái niệm **thụ tinh** và **thụ thai**.',
        '• Nêu được **hiện tượng kinh nguyệt** và các **biện pháp phòng tránh thai** an toàn.',
        '• Kể tên một số **bệnh lây truyền qua đường sinh dục** (HIV/AIDS, giang mai, lậu,...) và cách phòng chống.',
        '• Nêu được ý nghĩa, các biện pháp **bảo vệ sức khỏe sinh sản vị thành niên**; vận dụng bảo vệ bản thân và thực hiện **điều tra hiểu biết** về an toàn tình dục trong trường học.'
    ],
    title='YÊU CẦU CẦN ĐẠT CỦA BÀI HỌC (3 TIẾT)', font_size=19, bold_color=YELLOW, space_after=10
)
add_slide_number(s2, 2)
add_notes(s2, 'Giới thiệu đầy đủ 6 Yêu cầu cần đạt theo Phân phối chương trình (Tuần 30, tiết 118–120). Nhấn mạnh thái độ học tập khoa học, nghiêm túc, cởi mở và tôn trọng.')

# ==============================================================================
# SLIDE 3: I. HỆ SINH DỤC – CHỨC NĂNG CHUNG
# ==============================================================================
s3 = add_slide(prs, transition='push')
add_header(s3, 'I. HỆ SINH DỤC Ở NGƯỜI', 'icon_repro.png', 'Chức năng chung của hệ sinh dục')

add_question_banner(s3, 'Hệ sinh dục ở người đảm nhiệm những **chức năng sinh học** quan trọng nào?', top=1.35, height=0.88, font_size=24)

c3_1 = add_callout_box(
    s3, 0.60, 2.48, 3.85, 3.85,
    [
        'Sản sinh **giao tử** mang vật chất di truyền:',
        '• Nam: sản xuất **tinh trùng** (ở tinh hoàn).',
        '• Nữ: sản xuất **trứng** (ở buồng trứng).'
    ],
    title='1. TẠO GIAO TỬ', font_size=19, align=PP_ALIGN.LEFT,
    fill_color=RGBColor(0x1B, 0x4F, 0x72), border_color=GOLD, bold_color=YELLOW
)
c3_2 = add_callout_box(
    s3, 4.74, 2.48, 3.85, 3.85,
    [
        'Tiết **hormone sinh dục** điều hòa phát triển cơ thể:',
        '• Nam: **testosterone**.',
        '• Nữ: **estrogen**.',
        '→ Tạo đặc điểm giới tính tuổi dậy thì.'
    ],
    title='2. TIẾT HORMONE', font_size=19, align=PP_ALIGN.LEFT,
    fill_color=RGBColor(0x51, 0x2E, 0x5F), border_color=GOLD, bold_color=YELLOW
)
c3_3 = add_callout_box(
    s3, 8.88, 2.48, 3.85, 3.85,
    [
        'Đảm bảo quá trình **thụ tinh, thụ thai**, mang thai và sinh con.',
        '→ Thực hiện chức năng **sinh sản, duy trì nòi giống** cho loài người.'
    ],
    title='3. DUY TRÌ NÒI GIỐNG', font_size=19, align=PP_ALIGN.LEFT,
    fill_color=RGBColor(0x14, 0x5A, 0x32), border_color=GOLD, bold_color=YELLOW
)

add_click_animations(s3, [c3_1, c3_2, c3_3])
add_slide_number(s3, 3)
add_notes(s3, 'Liên hệ với Bài 38 (Hệ nội tiết): Tinh hoàn và buồng trứng đều là tuyến pha, vừa sản xuất giao tử (ngoại tiết) vừa tiết hormone sinh dục (nội tiết).')

# ==============================================================================
# SLIDE 4: I.1. CƠ QUAN SINH DỤC NAM (Sơ đồ mới + nhãn tương tác)
# ==============================================================================
s4 = add_slide(prs, transition='fade')
add_header(s4, 'I. HỆ SINH DỤC Ở NGƯỜI', 'icon_repro.png', '1. Cơ quan sinh dục nam')

_, (mx, my, mw, mh) = add_image_fit(s4, 'b40_male_repro.jpg', left=0.45, top=1.42, max_w=6.35, max_h=5.20, white_frame=True)
add_textbox(s4, 0.45, 6.68, 6.35, 0.40, ['Sơ đồ cấu tạo cơ quan sinh dục nam'], font_size=16.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

# Leader labels cleanly positioned on left/right edges of image
lm1 = add_leader_tag(s4, mx + mw*0.40, my + mh*0.46, 0.55, 2.35, 'Túi tinh', w_box=1.45, h_box=0.38, font_size=13.5)
lm2 = add_leader_tag(s4, mx + mw*0.47, my + mh*0.54, 0.55, 3.80, 'Tuyến tiền liệt', w_box=1.75, h_box=0.38, font_size=13.5)
lm3 = add_leader_tag(s4, mx + mw*0.62, my + mh*0.46, 4.95, 2.25, 'Ống dẫn tinh', w_box=1.70, h_box=0.38, font_size=13.5)
lm4 = add_leader_tag(s4, mx + mw*0.60, my + mh*0.77, 4.65, 5.75, 'Tinh hoàn & mào tinh', w_box=2.15, h_box=0.40, font_size=12.5)

b4 = add_callout_box(
    s4, 7.05, 1.42, 5.80, 5.55,
    [
        '• **Tinh hoàn** (nằm trong bìu): sản xuất **tinh trùng** và tiết hormone **testosterone**.',
        '• **Mào tinh:** nơi tinh trùng tiếp tục hoàn thiện về cấu tạo và khả năng di chuyển.',
        '• **Ống dẫn tinh:** dẫn tinh trùng từ mào tinh đến túi tinh và ống đái.',
        '• **Túi tinh, tuyến tiền liệt, tuyến hành:** tiết dịch nhờn hòa trộn với tinh trùng tạo thành **tinh dịch**, giúp nuôi dưỡng và bảo vệ tinh trùng.',
        '• **Ống đái & dương vật:** đưa tinh dịch (và nước tiểu) ra ngoài cơ thể.'
    ],
    title='CẤU TẠO & CHỨC NĂNG', font_size=17.5, bold_color=YELLOW
)
add_click_animations(s4, [lm1, lm2, lm3, lm4, b4])
add_slide_number(s4, 4)
add_notes(s4, 'Giải thích thêm cho HS: Tinh hoàn nằm ngoài khoang bụng (trong bìu) để duy trì nhiệt độ thấp hơn thân nhiệt khoảng 1–2°C, tạo điều kiện tối ưu cho quá trình sinh tinh trùng.')

# ==============================================================================
# SLIDE 5: I.2. CƠ QUAN SINH DỤC NỮ (Sơ đồ mới + nhãn tương tác)
# ==============================================================================
s5 = add_slide(prs, transition='fade')
add_header(s5, 'I. HỆ SINH DỤC Ở NGƯỜI', 'icon_repro.png', '2. Cơ quan sinh dục nữ')

_, (fx, fy, fw, fh) = add_image_fit(s5, 'b40_female_repro.png', left=0.45, top=1.42, max_w=6.35, max_h=5.20, white_frame=True)
add_textbox(s5, 0.45, 6.68, 6.35, 0.40, ['Sơ đồ cấu tạo cơ quan sinh dục nữ'], font_size=16.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

lf1 = add_leader_tag(s5, fx + fw*0.26, fy + fh*0.22, 0.55, 1.60, 'Ống dẫn trứng', w_box=1.70, h_box=0.38, font_size=13.5)
lf2 = add_leader_tag(s5, fx + fw*0.22, fy + fh*0.47, 0.55, 4.75, 'Buồng trứng', w_box=1.60, h_box=0.38, font_size=13.5)
lf3 = add_leader_tag(s5, fx + fw*0.50, fy + fh*0.36, 4.95, 1.60, 'Tử cung', w_box=1.50, h_box=0.38, font_size=13.5)
lf4 = add_leader_tag(s5, fx + fw*0.50, fy + fh*0.64, 4.95, 4.65, 'Cổ tử cung', w_box=1.60, h_box=0.38, font_size=13.5)
lf5 = add_leader_tag(s5, fx + fw*0.50, fy + fh*0.82, 4.95, 5.75, 'Âm đạo', w_box=1.50, h_box=0.38, font_size=13.5)

b5 = add_callout_box(
    s5, 7.05, 1.42, 5.80, 5.55,
    [
        '• **Buồng trứng** (1 đôi): sản xuất **trứng** và tiết hormone sinh dục nữ **estrogen**.',
        '• **Phễu & ống dẫn trứng:** hứng trứng rụng và dẫn trứng về tử cung; là nơi thường diễn ra **quá trình thụ tinh**.',
        '• **Tử cung (dạ con):** nơi đón trứng đã thụ tinh làm tổ và **nuôi dưỡng phôi thai** phát triển trong suốt thai kì.',
        '• **Cổ tử cung & âm đạo:** thông tử cung ra ngoài; tiếp nhận tinh trùng khi giao hợp và là đường ra của thai nhi khi sinh nở (và thoát máu kinh).'
    ],
    title='CẤU TẠO & CHỨC NĂNG', font_size=17.5, bold_color=YELLOW
)
add_click_animations(s5, [lf1, lf2, lf3, lf4, lf5, b5])
add_slide_number(s5, 5)
add_notes(s5, 'GV bấm chuột để lần lượt hiện 5 nhãn giải phẫu (Ống dẫn trứng, Buồng trứng, Tử cung, Cổ tử cung, Âm đạo) giúp HS ghi nhớ vị trí và liên hệ trực tiếp với chức năng từng cơ quan.')

# ==============================================================================
# SLIDE 6: BẢNG SO SÁNH CƠ QUAN SINH DỤC NAM & NỮ
# ==============================================================================
s6 = add_slide(prs, transition='fade')
add_header(s6, 'I. HỆ SINH DỤC Ở NGƯỜI', 'icon_repro.png')
add_textbox(s6, 0.50, 0.78, 12.33, 0.50, ['SO SÁNH HỆ SINH DỤC NAM VÀ HỆ SINH DỤC NỮ'],
            font_size=24, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_styled_table(
    s6, left=0.45, top=1.40, width=12.43, height=5.55,
    headers=['Tiêu chí', 'Hệ sinh dục nam', 'Hệ sinh dục nữ'],
    rows=[
        ['Cơ quan tạo giao tử', 'Tinh hoàn (1 đôi nằm trong bìu).', 'Buồng trứng (1 đôi nằm trong khoang bụng).'],
        ['Giao tử được tạo ra', 'Tinh trùng (kích thước rất nhỏ, có đuôi di chuyển nhanh, số lượng rất lớn).', 'Trứng (kích thước lớn hơn nhiều, chứa chất dinh dưỡng, không tự di chuyển).'],
        ['Hormone sinh dục', 'Testosterone.', 'Estrogen (và Progesterone).'],
        ['Đường dẫn & cơ quan phụ', 'Mào tinh, ống dẫn tinh, túi tinh, tuyến tiền liệt, tuyến hành, ống đái, dương vật.', 'Phễu dẫn trứng, ống dẫn trứng, tử cung, cổ tử cung, âm đạo.'],
        ['Chức năng đặc trưng', 'Sản sinh tinh trùng và đưa tinh dịch vào đường sinh dục nữ.', 'Sản sinh trứng, là nơi thụ tinh, mang thai, nuôi dưỡng thai nhi và sinh con.'],
    ],
    col_widths=[2.63, 4.90, 4.90],
    font_size=16.5
)
add_slide_number(s6, 6)
add_notes(s6, 'So sánh giúp HS dễ nhận ra sự tương ứng giải phẫu giữa 2 giới: Tinh hoàn ↔ Buồng trứng; Ống dẫn tinh ↔ Ống dẫn trứng; Testosterone ↔ Estrogen.')

# ==============================================================================
# SLIDE 7: II. THỤ TINH VÀ THỤ THAI – SƠ ĐỒ HÀNH TRÌNH
# ==============================================================================
s7 = add_slide(prs, transition='push')
add_header(s7, 'II. THỤ TINH VÀ THỤ THAI', 'icon_repro.png', 'Quá trình thụ tinh và làm tổ tạo thai')

add_image_fit(s7, 'b40_fertilization.jpg', left=0.45, top=1.38, max_w=7.55, max_h=4.25, white_frame=True)
add_textbox(s7, 0.45, 5.72, 7.55, 0.42, ['Sơ đồ: Rụng trứng → Thụ tinh → Phân chia phôi → Làm tổ ở tử cung'],
            font_size=14.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b7_1 = add_callout_box(
    s7, 8.20, 1.38, 4.70, 2.25,
    [
        '• **Thụ tinh:** Là quá trình **tinh trùng kết hợp với trứng** tạo thành **hợp tử**.',
        '• Thường xảy ra ở **1/3 phía ngoài của ống dẫn trứng**.'
    ],
    title='1. KHÁI NIỆM THỤ TINH', font_size=16.5, bold_color=YELLOW, space_after=4
)
b7_2 = add_callout_box(
    s7, 8.20, 3.78, 4.70, 2.42,
    [
        '• **Thụ thai:** Hợp tử vừa di chuyển xuống tử cung vừa phân chia thành **phôi**, sau đó bám và **làm tổ trong lớp niêm mạc tử cung** để phát triển thành thai nhi.'
    ],
    title='2. KHÁI NIỆM THỤ THAI', font_size=16.5, border_color=GREEN_OK, bold_color=YELLOW, space_after=4
)

# Bottom key insight
add_callout_box(
    s7, 0.45, 6.32, 12.45, 0.78,
    ['**Điều kiện cần:** Trứng chín gặp được tinh trùng sống trong ống dẫn trứng (thụ tinh) và **phôi bám chắc vào niêm mạc tử cung** (thụ thai).'],
    font_size=17.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=BLUE_ACCENT, bold_color=YELLOW
)
add_click_animations(s7, [b7_1, b7_2])
add_slide_number(s7, 7)
add_notes(s7, 'Nhấn mạnh cho HS phân biệt rõ: Có thụ tinh nhưng phôi không bám được vào niêm mạc tử cung thì vẫn CHƯA có sự thụ thai. Nếu phôi làm tổ ngoài tử cung (ở ống dẫn trứng) gọi là mang thai ngoài tử cung – rất nguy hiểm.')

# ==============================================================================
# SLIDE 8: EM CÓ BIẾT – SINH ĐÔI CÙNG TRỨNG & KHÁC TRỨNG
# ==============================================================================
s8 = add_slide(prs, transition='fade')
add_header(s8, 'EM CÓ BIẾT', 'icon_bulb.png', 'Phân biệt sinh đôi cùng trứng và sinh đôi khác trứng')

add_image_fit(s8, 'b40_twins.png', left=0.50, top=1.42, max_w=12.33, max_h=5.35, white_frame=True)
add_slide_number(s8, 8)
add_notes(s8, 'Mở rộng thú vị giúp HS hiểu sâu hơn về quá trình thụ tinh và phân chia hợp tử: Sinh đôi cùng trứng có chung bộ gene nên luôn cùng giới tính; sinh đôi khác trứng hình thành từ 2 trứng rụng cùng lúc thụ tinh bởi 2 tinh trùng khác nhau.')

# ==============================================================================
# SLIDE 9: III. HIỆN TƯỢNG KINH NGUYỆT VÀ CÁC BIỆN PHÁP TRÁNH THAI – 1. KINH NGUYỆT
# ==============================================================================
s9 = add_slide(prs, transition='push')
add_header(s9, 'III. HIỆN TƯỢNG KINH NGUYỆT VÀ TRÁNH THAI', 'icon_cycle.png', '1. Hiện tượng kinh nguyệt')

add_image_fit(s9, 'b40_menstrual_cycle.png', left=0.45, top=1.42, max_w=7.35, max_h=5.45, white_frame=True)

b9 = add_callout_box(
    s9, 8.05, 1.42, 4.82, 5.45,
    [
        '• **Khái niệm:** Là hiện tượng **lớp niêm mạc tử cung bong ra** kèm máu và dịch nhầy thoát ra ngoài qua âm đạo theo chu kì hằng tháng.',
        '• **Nguyên nhân:** Trứng chín và rụng nhưng **không được thụ tinh** → lớp niêm mạc tử cung đã dày lên để đón phôi bị bong ra.',
        '• **Chu kì:** Trung bình **28 – 32 ngày** (hành kinh kéo dài 3 – 5 ngày).',
        '• **Ý nghĩa sinh học:** Đánh dấu nữ giới đã bước vào tuổi dậy thì và **có khả năng sinh sản**.'
    ],
    title='BẢN CHẤT & Ý NGHĨA', font_size=18, bold_color=YELLOW
)
add_click_animations(s9, [b9])
add_slide_number(s9, 9)
add_notes(s9, 'Lưu ý giáo dục tâm lí cho HS nữ: Kinh nguyệt là hiện tượng sinh lí hoàn toàn bình thường, khỏe mạnh; cần giữ vệ sinh sạch sẽ, thay băng vệ sinh 3–4 giờ/lần, ăn uống đủ chất và nghỉ ngơi hợp lí.')

# ==============================================================================
# SLIDE 10: III.2. NGUYÊN TẮC & CÁC BIỆN PHÁP TRÁNH THAI
# ==============================================================================
s10 = add_slide(prs, transition='fade')
add_header(s10, 'III. HIỆN TƯỢNG KINH NGUYỆT VÀ TRÁNH THAI', 'icon_cycle.png', '2. Nguyên tắc và các biện pháp tránh thai')

# Top 3 principles bar
add_callout_box(
    s10, 0.45, 1.35, 12.43, 0.92,
    ['**3 Nguyên tắc tránh thai khoa học:**   (1) Ngăn **trứng chín và rụng**   |   (2) Ngăn **tinh trùng gặp trứng**   |   (3) Ngăn **hợp tử làm tổ** ở tử cung'],
    font_size=18, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW
)

add_image_fit(s10, 'b40_contraception.png', left=0.45, top=2.42, max_w=12.43, max_h=4.65, white_frame=True)
add_slide_number(s10, 10)
add_notes(s10, 'Cho HS đối chiếu từng biện pháp với 3 nguyên tắc tránh thai ở thanh trên: Thuốc tránh thai → Nguyên tắc (1); Bao cao su & Tính ngày → Nguyên tắc (2); Đặt vòng IUD → Nguyên tắc (3).')

# ==============================================================================
# SLIDE 11: THẢO LUẬN – SO SÁNH CÁC BIỆN PHÁP TRÁNH THAI
# ==============================================================================
s11 = add_slide(prs, transition='fade')
add_header(s11, 'III. HIỆN TƯỢNG KINH NGUYỆT VÀ TRÁNH THAI', 'icon_cycle.png', 'Đánh giá ưu – nhược điểm các biện pháp tránh thai')

add_styled_table(
    s11, left=0.45, top=1.42, width=12.43, height=4.45,
    headers=['Biện pháp tránh thai', 'Cơ chế tác động', 'Ưu điểm nổi bật', 'Lưu ý / Hạn chế'],
    rows=[
        ['Bao cao su', 'Ngăn tinh trùng gặp trứng.', 'An toàn, dễ dùng; **duy nhất giúp phòng bệnh lây truyền qua đường sinh dục**.', 'Cần dùng đúng cách, mỗi chiếc chỉ dùng 1 lần.'],
        ['Thuốc tránh thai hằng ngày', 'Ngăn trứng chín và rụng.', 'Hiệu quả tránh thai rất cao (~99% nếu dùng đúng).', 'Không phòng được bệnh STIs; cần uống đúng giờ, có tư vấn y tế.'],
        ['Đặt vòng tránh thai (IUD)', 'Ngăn hợp tử làm tổ ở tử cung.', 'Hiệu quả lâu dài (3–10 năm), tiết kiệm.', 'Phải do bác sĩ thực hiện; không phòng được bệnh STIs.'],
        ['Tính ngày rụng trứng', 'Tránh giao hợp quanh ngày rụng trứng.', 'Tự nhiên, không tốn chi phí.', 'Hiệu quả thấp nếu chu kì kinh không đều; không phòng STIs.'],
    ],
    col_widths=[2.55, 2.78, 3.85, 3.25],
    font_size=16
)

add_callout_box(
    s11, 0.45, 6.02, 12.43, 1.00,
    ['**Lưu ý quan trọng:** Với lứa tuổi học sinh THCS, biện pháp an toàn nhất là **không quan hệ tình dục sớm** và trang bị kiến thức khoa học để bảo vệ bản thân.'],
    font_size=18.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
)
add_slide_number(s11, 11)
add_notes(s11, 'Nhấn mạnh điểm đặc biệt: Trong các biện pháp phổ biến, chỉ có Bao cao su có tác dụng kép (vừa tránh thai vừa ngăn ngừa các bệnh lây truyền qua đường tình dục).')

# ==============================================================================
# SLIDE 12: IV. BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC – TÁC NHÂN GÂY BỆNH
# ==============================================================================
s12 = add_slide(prs, transition='push')
add_header(s12, 'IV. BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC', 'icon_disease.png', '1. Một số bệnh phổ biến và tác nhân gây bệnh')

add_image_fit(s12, 'b40_sti_pathogens.png', left=0.45, top=1.42, max_w=12.43, max_h=3.65, white_frame=True)

b12 = add_callout_box(
    s12, 0.45, 5.22, 12.43, 1.85,
    [
        '• **Bệnh lây truyền qua đường sinh dục (STIs):** Là các bệnh truyền nhiễm lây truyền chủ yếu qua **quan hệ tình dục không an toàn** (ngoài ra có thể lây qua đường máu hoặc từ mẹ sang con).',
        '• **Các bệnh nguy hiểm thường gặp:** **HIV/AIDS** (do virus HIV), **bệnh lậu** (do song cầu khuẩn *Neisseria gonorrhoeae*), **bệnh giang mai** (do xoắn khuẩn *Treponema pallidum*), sùi mào gà (HPV)...'
    ],
    font_size=18.5, bold_color=YELLOW
)
add_click_animations(s12, [b12])
add_slide_number(s12, 12)
add_notes(s12, 'Giới thiệu 3 nhóm tác nhân vi sinh vật chính trên hình kính hiển vi: Virus HIV (dạng cầu có gai), Song cầu khuẩn lậu (hình hạt cà phê xếp đôi), Xoắn khuẩn giang mai (dạng lò xo xoắn).')

# ==============================================================================
# SLIDE 13: IV.1. CHI TIẾT BỆNH HIV/AIDS (3 con đường lây & KHÔNG kì thị)
# ==============================================================================
s13 = add_slide(prs, transition='fade')
add_header(s13, 'IV. BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC', 'icon_disease.png', 'Bệnh HIV/AIDS – Hội chứng suy giảm miễn dịch mắc phải')

c13_1 = add_callout_box(
    s13, 0.50, 1.48, 6.00, 5.45,
    [
        '• **Tác nhân:** Virus **HIV** tấn công phá hủy tế bào bạch cầu (tế bào lympho T), làm cơ thể **mất khả năng miễn dịch** chống lại bệnh tật.',
        '• **3 con đường lây truyền duy nhất:**',
        '  1. Quan hệ tình dục không an toàn.',
        '  2. Đường **máu** (dùng chung kim tiêm, dao cạo, truyền máu nhiễm HIV).',
        '  3. Từ **mẹ nhiễm HIV sang con** (khi mang thai, sinh nở, cho con bú).',
        '• **Hậu quả:** Giai đoạn cuối (AIDS) dễ tử vong do các **bệnh nhiễm trùng cơ hội**.'
    ],
    title='TÁC NHÂN & CON ĐƯỜNG LÂY', font_size=18, border_color=RED_ALERT, bold_color=YELLOW
)

c13_2 = add_callout_box(
    s13, 6.82, 1.48, 6.00, 5.45,
    [
        '• **HIV KHÔNG lây qua tiếp xúc thông thường:**',
        '  – Không lây khi bắt tay, ôm hôn xã giao, ngồi học chung bàn.',
        '  – Không lây khi ăn uống chung, dùng chung nhà vệ sinh, hồ bơi.',
        '  – **Không lây qua muỗi hoặc côn trùng đốt**.',
        '• **Thái độ đúng đắn:**',
        '  – **Không kì thị, xa lánh** người nhiễm HIV/AIDS.',
        '  – Động viên người bệnh điều trị thuốc kháng virus (**ARV**) đều đặn để sống khỏe mạnh và giảm nguy cơ lây truyền.'
    ],
    title='HIỂU ĐÚNG – KHÔNG KÌ THỊ', font_size=18, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
)
add_click_animations(s13, [c13_1, c13_2])
add_slide_number(s13, 13)
add_notes(s13, 'Nhấn mạnh thông điệp nhân văn K=K (Không phát hiện = Không lây truyền qua đường tình dục) khi người bệnh tuân thủ điều trị ARV, đồng thời xóa bỏ định kiến sai lầm rằng muỗi đốt hay ăn chung bát đũa có thể lây HIV.')

# ==============================================================================
# SLIDE 14: IV.2. BỆNH LẬU VÀ BỆNH GIANG MAI (2 cột đối chiếu)
# ==============================================================================
s14 = add_slide(prs, transition='fade')
add_header(s14, 'IV. BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC', 'icon_disease.png', 'Bệnh lậu và Bệnh giang mai')

c14_1 = add_callout_box(
    s14, 0.50, 1.42, 6.00, 5.55,
    [
        '• **Tác nhân:** Song cầu khuẩn lậu (*Neisseria gonorrhoeae*).',
        '• **Con đường lây:** Quan hệ tình dục không an toàn; truyền từ mẹ sang con khi sinh thường.',
        '• **Triệu chứng điển hình:**',
        '  – Đau rát khi đi tiểu, tiểu buốt.',
        '  – Chảy **dịch mủ màu trắng hoặc vàng xanh** từ cơ quan sinh dục.',
        '• **Biến chứng nguy hiểm:** Viêm nhiễm đường sinh dục, tắc ống dẫn tinh/ống dẫn trứng → **vô sinh**; gây viêm kết mạc mắt ở trẻ sơ sinh.'
    ],
    title='BỆNH LẬU', font_size=16.5, border_color=BLUE_ACCENT, bold_color=YELLOW, space_after=5
)

c14_2 = add_callout_box(
    s14, 6.82, 1.42, 6.00, 5.55,
    [
        '• **Tác nhân:** Xoắn khuẩn giang mai (*Treponema pallidum*).',
        '• **Con đường lây:** Quan hệ tình dục không an toàn; truyền máu; tiếp xúc vết xây xát da/niêm mạc; từ mẹ sang con.',
        '• **Triệu chứng điển hình:**',
        '  – Giai đoạn đầu: xuất hiện **vết loét nông** (săng giang mai) ở cơ quan sinh dục, thường không đau.',
        '  – Giai đoạn sau: phát ban ngoài da, rụng tóc, sốt.',
        '• **Biến chứng nguy hiểm:** Nếu không điều trị, tổn thương **tim, gan, hệ thần kinh**, gây dị tật bẩm sinh hoặc **tử vong**.'
    ],
    title='BỆNH GIANG MAI', font_size=16.5, border_color=GOLD, bold_color=YELLOW, space_after=5
)
add_click_animations(s14, [c14_1, c14_2])
add_slide_number(s14, 14)
add_notes(s14, 'Lưu ý: Cả bệnh lậu và giang mai đều do vi khuẩn gây ra nên có thể chữa khỏi hoàn toàn bằng kháng sinh nếu phát hiện sớm và điều trị đúng phác đồ tại cơ sở y tế chuyên khoa.')

# ==============================================================================
# SLIDE 15: BẢNG SO SÁNH TỔNG HỢP 3 BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC
# ==============================================================================
s15 = add_slide(prs, transition='fade')
add_header(s15, 'IV. BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC', 'icon_disease.png')
add_textbox(s15, 0.50, 0.78, 12.33, 0.50, ['PHÂN BIỆT HIV/AIDS, BỆNH LẬU VÀ BỆNH GIANG MAI'],
            font_size=24, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_styled_table(
    s15, left=0.40, top=1.40, width=12.53, height=5.55,
    headers=['Tiêu chí', 'HIV / AIDS', 'Bệnh lậu', 'Bệnh giang mai'],
    rows=[
        ['Tác nhân', 'Virus HIV.', 'Song cầu khuẩn\n*Neisseria gonorrhoeae*.', 'Xoắn khuẩn\n*Treponema pallidum*.'],
        ['Con đường lây', 'Tình dục không an toàn, đường máu, mẹ sang con.', 'Tình dục không an toàn, mẹ sang con khi sinh.', 'Tình dục không an toàn, máu, vết xước da, mẹ sang con.'],
        ['Biểu hiện chính', 'Suy giảm miễn dịch, sốt kéo dài, sụt cân, nhiễm trùng cơ hội.', 'Tiểu buốt, đau rát, chảy mủ trắng/xanh ở cơ quan sinh dục.', 'Vết loét nông ở cơ quan sinh dục, phát ban, tổn thương nội tạng.'],
        ['Khả năng điều trị', 'Chưa có thuốc chữa khỏi hẳn; dùng thuốc ARV kiểm soát suốt đời.', 'Chữa khỏi được bằng kháng sinh nếu điều trị sớm.', 'Chữa khỏi được bằng kháng sinh nếu phát hiện sớm.'],
    ],
    col_widths=[2.13, 3.55, 3.40, 3.45],
    font_size=15.5
)
add_slide_number(s15, 15)
add_notes(s15, 'Tương tự Slide 26 của mẫu Nguyên sinh vật: tổng hợp ngắn gọn giúp HS phân biệt rõ tác nhân virus vs vi khuẩn và mức độ nguy hiểm.')

# ==============================================================================
# SLIDE 16: IV.3. BIỆN PHÁP PHÒNG CHỐNG BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC
# ==============================================================================
s16 = add_slide(prs, transition='fade')
add_header(s16, 'IV. BỆNH LÂY TRUYỀN QUA ĐƯỜNG SINH DỤC', 'icon_shield.png', '2. Biện pháp phòng chống hiệu quả')

sti_prev = [
    ('1. Sống lành mạnh, an toàn', 'Không quan hệ tình dục sớm; chung thủy, sử dụng **bao cao su** đúng cách khi quan hệ tình dục.', RGBColor(0x1B, 0x4F, 0x72)),
    ('2. An toàn đường máu', '**Không dùng chung** bơm kim tiêm, dao cạo râu, bàn chải đánh răng hoặc dụng cụ có dính máu.', RGBColor(0x51, 0x2E, 0x5F)),
    ('3. Chủ động tiêm phòng & khám', 'Tiêm vaccine phòng **HPV**, **Viêm gan B**; khám sức khỏe sinh sản định kì và điều trị sớm khi có dấu hiệu bất thường.', RGBColor(0x14, 0x5A, 0x32)),
    ('4. Dự phòng lây từ mẹ sang con', 'Phụ nữ mang thai cần xét nghiệm sàng lọc HIV, giang mai sớm để được bác sĩ hướng dẫn dự phòng an toàn cho bé.', RGBColor(0x7E, 0x51, 0x09)),
]
cards_s16 = []
pos_s16 = [(0.50, 1.48), (6.80, 1.48), (0.50, 4.30), (6.80, 4.30)]
for (px, py), (pt, pd, pcol) in zip(pos_s16, sti_prev):
    c = add_callout_box(s16, px, py, 6.00, 2.55, [pd], title=pt, font_size=18.5,
                        fill_color=pcol, border_color=CARD_BORDER, bold_color=YELLOW)
    cards_s16.append(c)

add_click_animations(s16, cards_s16)
add_slide_number(s16, 16)
add_notes(s16, 'Nhấn mạnh: Phòng bệnh luôn tốt hơn chữa bệnh, đặc biệt với HIV/AIDS hiện chưa có vaccine phòng ngừa và chưa có thuốc điều trị khỏi hoàn toàn.')

# ==============================================================================
# SLIDE 17: V. BẢO VỆ SỨC KHỎE SINH SẢN VỊ THÀNH NIÊN – Ý NGHĨA & HỆ LỤY
# ==============================================================================
s17 = add_slide(prs, transition='push')
add_header(s17, 'V. BẢO VỆ SỨC KHỎE SINH SẢN VỊ THÀNH NIÊN', 'icon_shield.png', '1. Đặc điểm tuổi vị thành niên & Hệ lụy mang thai sớm')

add_callout_box(
    s17, 0.50, 1.40, 12.33, 1.35,
    [
        '• **Tuổi vị thành niên (10 – 19 tuổi):** Giai đoạn chuyển tiếp từ trẻ em sang người lớn với nhiều biến đổi mạnh về **thể chất, tâm sinh lí**; cơ quan sinh dục phát triển nhưng **cơ thể và tâm lí chưa hoàn thiện toàn diện**.'
    ],
    font_size=18.5, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=BLUE_ACCENT, bold_color=YELLOW
)

h1 = add_callout_box(
    s17, 0.50, 2.98, 6.00, 3.95,
    [
        '• Xương chậu và cơ quan sinh dục chưa phát triển hết → dễ **sảy thai, sinh non, băng huyết**, nguy cơ tử vong cao cho cả mẹ và con.',
        '• Thai nhi dễ bị **nhẹ cân, suy dinh dưỡng**, chậm phát triển.',
        '• Nạo phá thai không an toàn dễ gây **viêm nhiễm, thủng tử cung, vô sinh** về sau.'
    ],
    title='HỆ LỤY VỀ SỨC KHỎE THỂ CHẤT', font_size=18, border_color=RED_ALERT, bold_color=GOLD
)
h2 = add_callout_box(
    s17, 6.82, 2.98, 6.00, 3.95,
    [
        '• Phải **nghỉ học sớm**, gián đoạn con đường học vấn và cơ hội nghề nghiệp tương lai.',
        '• Chịu áp lực lớn về **tâm lí** (lo âu, trầm cảm, mặc cảm) và **kinh tế** khi chưa có khả năng tự lập.',
        '→ Bảo vệ sức khỏe sinh sản vị thành niên có ý nghĩa quyết định cho **hạnh phúc và tương lai** của mỗi bạn trẻ.'
    ],
    title='HỆ LỤY VỀ TÂM LÍ & TƯƠNG LAI', font_size=18, border_color=GOLD, bold_color=YELLOW
)
add_click_animations(s17, [h1, h2])
add_slide_number(s17, 17)
add_notes(s17, 'Giúp HS nhận thức sâu sắc ý nghĩa của việc bảo vệ sức khỏe sinh sản vị thành niên không chỉ cho hiện tại mà cho cả sức khỏe làm cha mẹ và tương lai sau này.')

# ==============================================================================
# SLIDE 18: V.2. 5 NGUYÊN TẮC VÀNG BẢO VỆ SỨC KHỎE SINH SẢN VỊ THÀNH NIÊN
# ==============================================================================
s18 = add_slide(prs, transition='fade')
add_header(s18, 'V. BẢO VỆ SỨC KHỎE SINH SẢN VỊ THÀNH NIÊN', 'icon_shield.png', '2. Các biện pháp bảo vệ sức khỏe bản thân')

rules = [
    '1. **Trang bị kiến thức khoa học:** Chủ động tìm hiểu đúng đắn về giới tính, tuổi dậy thì, sinh sản và cách phòng tránh thai/STIs từ nguồn tin cậy (SGK, thầy cô, cha mẹ, bác sĩ).',
    '2. **Vệ sinh cơ quan sinh dục đúng cách:** Giữ sạch sẽ, khô thoáng hằng ngày; mặc đồ lót thoáng mát; đặc biệt chú ý vệ sinh trong kì kinh nguyệt.',
    '3. **Xây dựng tình bạn trong sáng – Nói KHÔNG với quan hệ tình dục sớm:** Tôn trọng ranh giới bản thân và người khác; tránh xa văn hóa phẩm độc hại và chất kích thích.',
    '4. **Kỹ năng phòng tránh xâm hại tình dục:** Không đi một mình nơi vắng vẻ với người lạ; mạnh dạn nói **KHÔNG**, tìm sự trợ giúp ngay và gọi tổng đài **111** khi gặp nguy cơ.',
    '5. **Chủ động khám y tế khi cần thiết:** Trao đổi cởi mở với cha mẹ, thầy cô hoặc đến cơ sở y tế chuyên khoa khi có dấu hiệu bất thường ở cơ quan sinh dục.'
]
add_callout_box(
    s18, 0.55, 1.42, 12.23, 5.55,
    rules,
    title='5 BIỆN PHÁP BẢO VỆ SỨC KHỎE SINH SẢN VỊ THÀNH NIÊN',
    font_size=18.5, fill_color=CARD_BG, border_color=GREEN_OK, bold_color=YELLOW, space_after=11
)
add_slide_number(s18, 18)
add_notes(s18, 'Giới thiệu cho HS Tổng đài Quốc gia Bảo vệ Trẻ em 111 (miễn phí, hoạt động 24/7) để các em biết nơi cầu cứu khi cần hỗ trợ về phòng chống xâm hại.')

# ==============================================================================
# SLIDE 19: HOẠT ĐỘNG ĐIỀU TRA – DỰ ÁN NHÓM (Theo YCCĐ PPCT Tuần 30)
# ==============================================================================
s19 = add_slide(prs, transition='fade')
add_header(s19, 'VẬN DỤNG – DỰ ÁN ĐIỀU TRA TRONG TRƯỜNG HỌC', 'icon_shield.png', 'Điều tra sự hiểu biết của học sinh về sức khỏe sinh sản vị thành niên')

add_textbox(s19, 0.45, 1.35, 12.43, 0.65,
            ['**Nhiệm vụ theo nhóm:** Thiết kế phiếu khảo sát ẩn danh (10–15 bạn trong trường) và tổng hợp kết quả theo bảng mẫu sau:'],
            font_size=19.5, color=WHITE, bold_color=YELLOW)

add_styled_table(
    s19, left=0.45, top=2.12, width=12.43, height=3.35,
    headers=['Nội dung khảo sát (Ẩn danh)', 'Biết rõ (%)', 'Biết sơ qua (%)', 'Chưa biết (%)', 'Đề xuất tuyên truyền'],
    rows=[
        ['1. Hiểu biết về thay đổi cơ thể tuổi dậy thì', '...', '...', '...', 'Tổ chức góc tư vấn học đường'],
        ['2. Các biện pháp tránh thai & phòng STIs', '...', '...', '...', 'Phát tờ rơi / infographic khoa học'],
        ['3. Hậu quả mang thai tuổi vị thành niên', '...', '...', '...', 'Sinh hoạt ngoại khóa, tọa đàm'],
        ['4. Kỹ năng phòng tránh xâm hại tình dục', '...', '...', '...', 'Tập huấn kỹ năng tự bảo vệ & số 111'],
    ],
    col_widths=[4.43, 1.55, 1.85, 1.65, 2.95],
    font_size=15.5
)

add_callout_box(
    s19, 0.45, 5.65, 12.43, 1.32,
    ['• **Yêu cầu sản phẩm:** Mỗi nhóm lập báo cáo thống kê (biểu đồ cột hoặc bảng tỉ lệ %) và thiết kế **1 poster tuyên truyền ngắn** về *An toàn tình dục & Sức khỏe sinh sản vị thành niên*.'],
    font_size=18, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW
)
add_slide_number(s19, 19)
add_notes(s19, 'Đáp ứng trực tiếp YCCĐ cuối cùng trong ảnh PPCT: "Điều tra được sự hiểu biết của học sinh trong trường về sức khỏe sinh sản vị thành niên (an toàn tình dục)". Nhắc HS khảo sát ẩn danh, tôn trọng quyền riêng tư.')

# ==============================================================================
# SLIDE 20–22: LUYỆN TẬP – CỦNG CỐ (3 CÂU TRẮC NGHIỆM TƯƠNG TÁC)
# ==============================================================================
add_quiz_slide(
    prs, 20, 'LUYỆN TẬP – CỦNG CỐ', 1,
    'Quá trình **thụ tinh** ở người thường diễn ra tại vị trí nào của cơ quan sinh dục nữ?',
    ['Buồng trứng', '1/3 phía ngoài của ống dẫn trứng', 'Trong khoang tử cung', 'Cổ tử cung và âm đạo'],
    correct_idx=1,
    explanation='Trứng sau khi rụng vào ống dẫn trứng sẽ gặp tinh trùng và thụ tinh ở khoảng 1/3 phía ngoài của ống dẫn trứng; sau đó hợp tử mới di chuyển xuống tử cung để làm tổ (thụ thai).'
)

add_quiz_slide(
    prs, 21, 'LUYỆN TẬP – CỦNG CỐ', 2,
    'Biện pháp tránh thai nào sau đây vừa có tác dụng **ngăn ngừa mang thai ngoài ý muốn**, vừa giúp **phòng tránh các bệnh lây truyền qua đường sinh dục**?',
    ['Uống thuốc tránh thai hằng ngày', 'Đặt vòng tránh thai (IUD)', 'Sử dụng bao cao su đúng cách', 'Tính ngày rụng trứng'],
    correct_idx=2,
    explanation='Bao cao su tạo màng ngăn cơ học vừa không cho tinh trùng gặp trứng, vừa ngăn tiếp xúc trực tiếp với dịch sinh dục chứa tác nhân gây bệnh STIs (HIV, lậu, giang mai...).'
)

add_quiz_slide(
    prs, 22, 'LUYỆN TẬP – CỦNG CỐ', 3,
    'Phát biểu nào sau đây là **SAI** khi nói về bệnh HIV/AIDS và bảo vệ sức khỏe sinh sản vị thành niên?',
    [
        'HIV lây truyền qua 3 con đường: tình dục không an toàn, đường máu và mẹ sang con',
        'HIV có thể lây truyền qua việc ăn uống chung hoặc bị muỗi đốt',
        'Mang thai ở tuổi vị thành niên gây nguy cơ cao cho sức khỏe mẹ và con',
        'Không nên kì thị, xa lánh người nhiễm HIV/AIDS'
    ],
    correct_idx=1,
    explanation='HIV KHÔNG lây truyền qua tiếp xúc thông thường (ăn uống chung, bắt tay, học chung lớp) và KHÔNG lây qua muỗi hay côn trùng đốt.'
)

prs.save(OUT_FILE)
print('SUCCESSFULLY SAVED:', OUT_FILE, 'Slides:', len(prs.slides))
