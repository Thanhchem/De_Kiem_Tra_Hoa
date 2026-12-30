import os
import sys
sys.path.insert(0, os.path.dirname(__file__))

import ppt_khtn_theme as T
T.ASSETS_DIR = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN7\assets'

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from ppt_khtn_theme import (
    NAVY_BG, YELLOW, GOLD, CREAM, WHITE, LIGHT_BLUE, CARD_BG, CARD_BORDER,
    BLUE_ACCENT, GREEN_OK, RED_ALERT, FONT_HEAD, FONT_BODY,
    new_presentation, add_slide, add_header, add_slide_number,
    add_question_banner, add_callout_box, add_textbox, add_image_fit,
    add_styled_table, add_notes, add_click_animations, add_quiz_slide
)

OUT_FILE = r'c:\Antigravity_Thanh\San_Pham\PPT_KHTN7\KHTN7_Bai17_Anh_Cua_Vat_Qua_Guong_Phang_40Slides.pptx'
os.makedirs(os.path.dirname(OUT_FILE), exist_ok=True)

prs = new_presentation()

# ==============================================================================
# SLIDE 01: TRANG BÌA
# ==============================================================================
s1 = add_slide(prs, transition='push')
add_image_fit(s1, 'b17_cover.png', left=0.55, top=0.95, max_w=5.35, max_h=5.60, white_frame=False)
add_textbox(s1, 6.10, 1.55, 6.75, 0.60, ['KHOA HỌC TỰ NHIÊN 7 — KẾT NỐI TRI THỨC'],
            font_size=20, color=LIGHT_BLUE, bold=True, font_name=FONT_HEAD)
add_textbox(s1, 6.10, 2.25, 6.80, 2.25, ['BÀI 17:', 'ẢNH CỦA VẬT', 'QUA GƯƠNG PHẲNG'],
            font_size=42, color=YELLOW, bold=True, font_name=FONT_HEAD, space_after=4)
line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.16), Inches(4.70), Inches(4.80), Inches(0.06))
line.fill.solid(); line.fill.fore_color.rgb = CARD_BORDER; line.line.fill.background()
add_textbox(s1, 6.10, 4.92, 6.75, 0.65, ['CHƯƠNG V: ÁNH SÁNG  |  SGK TRANG 82 – 85'],
            font_size=21, color=WHITE, bold=True, font_name=FONT_HEAD)
add_notes(s1, 'Giới thiệu Bài 17: Ảnh của vật qua gương phẳng (SGK KHTN 7 – Kết nối tri thức với cuộc sống, trang 82–85).')

# ==============================================================================
# SLIDE 02: MỤC TIÊU BÀI HỌC (SGK tr. 82)
# ==============================================================================
s2 = add_slide(prs, transition='fade')
add_header(s2, 'MỤC TIÊU BÀI HỌC', 'icon_mirror.png', 'Yêu cầu cần đạt sau khi học xong Bài 17')

goals = [
    ('MỤC TIÊU 1', 'Vẽ được **hình biểu diễn** và nêu được đầy đủ các **tính chất ảnh** của vật qua gương phẳng.', RGBColor(0x1B, 0x4F, 0x72)),
    ('MỤC TIÊU 2', '**Dựng được ảnh** của một điểm sáng và của một vật sáng qua gương phẳng bằng hai cách chuẩn xác.', RGBColor(0x51, 0x2E, 0x5F)),
    ('MỤC TIÊU 3', '**Vận dụng được định luật phản xạ ánh sáng** trong giải thích hiện tượng thực tế và chế tạo kính tiềm vọng.', RGBColor(0x14, 0x5A, 0x32)),
]
g_cards = []
for idx, (gt, gd, gcol) in enumerate(goals):
    gx = 0.50 + idx * 4.22
    c = add_callout_box(s2, gx, 1.85, 3.92, 4.45, [gd], title=gt, font_size=19,
                        fill_color=gcol, border_color=GOLD, bold_color=YELLOW)
    g_cards.append(c)
add_click_animations(s2, g_cards)
add_slide_number(s2, 2)
add_notes(s2, 'Nêu 3 mục tiêu trọng tâm SGK trang 82 giúp HS định hướng rõ nhiệm vụ học tập của toàn bài.')

# ==============================================================================
# SLIDE 03: KHỞI ĐỘNG – TÌNH HUỐNG XE CỨU THƯƠNG (SGK tr. 82)
# ==============================================================================
s3 = add_slide(prs, transition='push')
add_header(s3, 'KHỞI ĐỘNG – TÌNH HUỐNG THỰC TIỄN', 'icon_mirror.png')
add_question_banner(
    s3,
    'Quan sát đầu xe cứu thương trong ảnh: **Tại sao chữ AMBULANCE trên đầu xe cứu thương lại được viết ngược từ phải sang trái?**',
    top=0.80, height=1.15, font_size=22
)
add_image_fit(s3, 'b17_ambulance_photo.jpg', left=0.65, top=2.15, max_w=5.55, max_h=4.65, white_frame=True)
add_textbox(s3, 0.65, 6.82, 5.55, 0.36, ['Chữ viết ngược phía trước đầu xe cứu thương'], font_size=15, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b3 = add_callout_box(
    s3, 6.55, 2.25, 6.25, 4.45,
    [
        '• Nếu đứng trực diện nhìn đầu xe, ta thấy dòng chữ **ECNALUBMA** viết ngược rất lạ mắt.',
        '• Khi xe cứu thương chạy phía sau, tài xế xe đi trước sẽ nhìn nó qua **gương chiếu hậu** (là một gương phẳng).',
        '• Điều gì xảy ra với hình ảnh của chữ viết khi phản chiếu qua gương phẳng?',
        '→ Hãy cùng khám phá bài học hôm nay để tự giải mã!'
    ],
    title='SUY NGHĨ & DỰ ĐOÁN', font_size=18, bold_color=YELLOW, space_after=8
)
add_click_animations(s3, [b3])
add_slide_number(s3, 3)
add_notes(s3, 'GV cho HS nêu dự đoán tự do (không vội chốt đáp án ngay), hứa sẽ kiểm chứng bằng thí nghiệm ở cuối mục II.')

# ==============================================================================
# SLIDE 04: I. ẢNH CỦA VẬT QUA GƯƠNG PHẲNG – KHÁI NIỆM (Hình 17.1)
# ==============================================================================
s4 = add_slide(prs, transition='push')
add_header(s4, 'I. ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_mirror.png', 'Khái niệm ảnh của vật qua gương phẳng')

add_image_fit(s4, 'b17_girl_mirror.jpg', left=0.55, top=1.50, max_w=5.55, max_h=4.85, white_frame=True)
add_textbox(s4, 0.55, 6.45, 5.55, 0.42, ['Hình 17.1. Ảnh của khuôn mặt qua gương phẳng'], font_size=16, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b4 = add_callout_box(
    s4, 6.45, 1.55, 6.35, 4.80,
    [
        '• Khi soi gương, ta nhìn thấy hình của khuôn mặt mình hiện ra **ở trong gương**.',
        '• **Khái niệm:** Hình của một vật nhìn thấy trong gương phẳng được gọi là **ảnh của vật qua gương phẳng**.',
        '• **Đặc điểm của gương phẳng:** Là một bề mặt **phẳng, nhẵn bóng**, có khả năng phản xạ rất tốt phần lớn ánh sáng chiếu tới nó.'
    ],
    title='GHI NHỚ KHÁI NIỆM', font_size=19, bold_color=YELLOW, space_after=10
)
add_click_animations(s4, [b4])
add_slide_number(s4, 4)
add_notes(s4, 'Cho HS quan sát Hình 17.1 (SGK tr. 82) hoặc tự soi chiếc gương cầm tay nhỏ trên bàn để rút ra khái niệm.')

# ==============================================================================
# SLIDE 05: I. HOẠT ĐỘNG CÂU HỎI SGK TR.82 – VÍ DỤ THỰC TẾ
# ==============================================================================
s5 = add_slide(prs, transition='fade')
add_header(s5, 'I. ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_mirror.png', 'Liên hệ thực tế đời sống')
add_question_banner(s5, 'Hãy nêu thêm ví dụ về **ảnh của vật qua gương phẳng** hoặc các **mặt phản xạ khác** trong đời sống.', top=1.28, height=0.82, font_size=22)

add_image_fit(s5, 'b17_examples_collage.png', left=0.55, top=2.18, max_w=12.23, max_h=4.90, white_frame=True)
add_slide_number(s5, 5)
add_notes(s5, 'Gọi 3–4 HS kể ví dụ thực tế trước khi chiếu 4 nhóm ví dụ minh họa: mặt hồ nước yên lặng, gương chiếu hậu, gương soi/trang điểm, cửa kính/kim loại phẳng nhẵn bóng.')

# ==============================================================================
# SLIDE 06: I. LIÊN HỆ BÀI 16 – PHẢN XẠ GƯƠNG vs PHẢN XẠ KHUẾCH TÁN
# ==============================================================================
s6 = add_slide(prs, transition='fade')
add_header(s6, 'I. ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_mirror.png', 'Vì sao gương phẳng tạo ảnh rõ nét còn tờ giấy trắng thì không?')

add_image_fit(s6, 'b17_specular_vs_diffuse.png', left=0.50, top=1.40, max_w=12.33, max_h=4.35, white_frame=True)

add_callout_box(
    s6, 0.50, 5.88, 12.33, 1.18,
    ['• **Kết luận:** Chỉ các bề mặt **phẳng, nhẵn bóng** (như gương phẳng, mặt nước lặng) mới xảy ra **phản xạ gương**, giúp mắt nhìn thấy ảnh rõ nét của vật!'],
    font_size=18.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW
)
add_slide_number(s6, 6)
add_notes(s6, 'Liên hệ kiến thức Bài 16 (Phản xạ ánh sáng) để HS hiểu bản chất vật lí: tại sao mặt hồ gợn sóng lại làm ảnh nhòe vỡ, còn mặt hồ phẳng lặng lại soi bóng rõ nét.')

# ==============================================================================
# SLIDE 07: II. TÍNH CHẤT ẢNH – 1. DỰ ĐOÁN (SGK tr. 82)
# ==============================================================================
s7 = add_slide(prs, transition='push')
add_header(s7, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_lab.png', '1. Dự đoán về tính chất của ảnh qua gương phẳng')
add_question_banner(s7, 'Quan sát ảnh của chính mình trong gương phẳng và **dự đoán** trả lời 3 câu hỏi sau:', top=1.30, height=0.80, font_size=22)

preds = [
    ('DỰ ĐOÁN 1: BẢN CHẤT ẢNH', 'Có thể **thu (hứng) được** ảnh của vật qua gương phẳng trên một màn chắn đặt phía sau gương không?', 'Dự đoán: ...', RGBColor(0x1B, 0x4F, 0x72)),
    ('DỰ ĐOÁN 2: KHOẢNG CÁCH', '**Khoảng cách** từ ảnh tới gương phẳng có **bằng** khoảng cách từ vật tới gương phẳng không?', 'Dự đoán: ...', RGBColor(0x51, 0x2E, 0x5F)),
    ('DỰ ĐOÁN 3: ĐỘ LỚN ẢNH', '**Độ lớn** của ảnh tạo bởi gương phẳng có **bằng** độ lớn của vật không?', 'Dự đoán: ...', RGBColor(0x14, 0x5A, 0x32)),
]
p_cards = []
for i, (pt, pq, pd, pcol) in enumerate(preds):
    c = add_callout_box(s7, 0.50 + i*4.22, 2.30, 3.92, 4.35, [pq, f'**{pd}**'], title=pt,
                        font_size=18, fill_color=pcol, border_color=CARD_BORDER, bold_color=YELLOW, space_after=14)
    p_cards.append(c)
add_click_animations(s7, p_cards)
add_slide_number(s7, 7)
add_notes(s7, 'GV tổ chức cho HS giơ tay/ghi phiếu dự đoán cho 3 câu hỏi SGK tr. 82 trước khi tiến hành thí nghiệm kiểm chứng ở các slide tiếp theo.')

# ==============================================================================
# SLIDE 08: II.2. THÍ NGHIỆM KIỂM TRA – a) DỤNG CỤ THÍ NGHIỆM (SGK tr. 83)
# ==============================================================================
s8 = add_slide(prs, transition='fade')
add_header(s8, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_lab.png', '2. Thí nghiệm kiểm tra dự đoán – a) Dụng cụ thí nghiệm')

add_callout_box(
    s8, 0.50, 1.45, 6.20, 5.45,
    [
        '• **1 tấm kính mỏng, phẳng** (dùng để thay cho gương phẳng).',
        '• **2 cây nến giống hệt nhau** (cùng chiều cao, kích thước).',
        '• **1 thước đo** có ĐCNN tới milimét (mm) và **1 tờ giấy trắng**.',
        '• **1 giá đỡ tấm kính** và **2 giá đỡ nến** (kèm diêm/bật lửa để thắp nến 1).',
        '• **1 màn chắn sáng** (tấm bìa trắng cứng).'
    ],
    title='DANH MỤC DỤNG CỤ (SGK TR. 83)', font_size=18, bold_color=YELLOW, space_after=8
)

b8_why = add_callout_box(
    s8, 6.95, 1.45, 5.88, 5.45,
    [
        '• **Câu hỏi tư duy:** Tại sao trong thí nghiệm đo vị trí và độ lớn ảnh, ta lại dùng **tấm kính mỏng trong suốt** thay vì gương phẳng tráng bạc?',
        '• **Giải thích:**',
        '  – Mặt trước tấm kính vẫn phản xạ ánh sáng nên **nhìn thấy ảnh của cây nến 1** (như gương phẳng).',
        '  – Đồng thời tấm kính trong suốt nên mắt **nhìn xuyên qua được** để điều chỉnh cây nến 2 phía sau trùng khít với ảnh ảo của cây nến 1!'
    ],
    title='TẠI SAO DÙNG TẤM KÍNH MỎNG?', font_size=17.5, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW, space_after=7
)
add_click_animations(s8, [b8_why])
add_slide_number(s8, 8)
add_notes(s8, 'Đây là câu hỏi kiểm tra rất hay ra trong đề KHTN 7: giải thích lí do thay gương phẳng bằng tấm kính mỏng trong suốt trong thí nghiệm kiểm chứng.')

# ==============================================================================
# SLIDE 09: II.2. b) THÍ NGHIỆM 1 – KIỂM TRA HỨNG ẢNH TRÊN MÀN CHẮN
# ==============================================================================
s9 = add_slide(prs, transition='fade')
add_header(s9, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_lab.png', 'b) Thí nghiệm 1: Ảnh qua gương phẳng có hứng được trên màn chắn không?')

add_image_fit(s9, 'b17_screen_test.png', left=0.45, top=1.40, max_w=7.35, max_h=4.65, white_frame=True)
add_textbox(s9, 0.45, 6.12, 7.35, 0.40, ['Đặt màn chắn tại vị trí ảnh phía sau gương phẳng'], font_size=16, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b9 = add_callout_box(
    s9, 8.00, 1.40, 4.88, 5.20,
    [
        '• **Cách tiến hành:**',
        '  – Đặt cây nến 1 đang cháy trước gương phẳng (hoặc tấm kính).',
        '  – Đưa tấm bìa làm **màn chắn** ra phía sau gương, dịch chuyển lại gần/ra xa gương để tìm ảnh.',
        '• **Hiện tượng quan sát:** **Không thu được** ảnh của ngọn nến trên màn chắn ở bất kì vị trí nào.',
        '• **Kết luận 1:** Ảnh của vật tạo bởi gương phẳng là **ảnh ảo** (không hứng được trên màn chắn).'
    ],
    title='KẾT QUẢ THÍ NGHIỆM 1', font_size=16.5, border_color=RED_ALERT, bold_color=YELLOW, space_after=5
)
add_click_animations(s9, [b9])
add_slide_number(s9, 9)
add_notes(s9, 'Trả lời nhiệm vụ 1 mục b trang 83 SGK: thiết kế phương án đặt màn chắn phía sau gương để kiểm chứng tính chất ảnh ảo.')

# ==============================================================================
# SLIDE 10: II.2. b) THÍ NGHIỆM 2 – BỐ TRÍ ĐO KHOẢNG CÁCH & ĐỘ LỚN (Hình 17.2)
# ==============================================================================
s10 = add_slide(prs, transition='fade')
add_header(s10, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_lab.png', 'b) Thí nghiệm 2: Kiểm tra khoảng cách và độ lớn ảnh (Hình 17.2)')

add_image_fit(s10, 'b17_candle_lab_photo.jpg', left=0.45, top=1.42, max_w=6.45, max_h=4.95, white_frame=True)
add_textbox(s10, 0.45, 6.45, 6.45, 0.42, ['Hình 17.2. Bố trí thí nghiệm kiểm tra tính chất ảnh qua tấm kính'], font_size=15.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b10 = add_callout_box(
    s10, 7.12, 1.42, 5.75, 5.45,
    [
        '• **Bước 1:** Đặt tấm kính mỏng thẳng đứng trên tờ giấy trắng; đặt **cây nến 1** trước tấm kính (không đặt sát kính) và **thắp sáng**.',
        '• **Bước 2:** Nhìn qua tấm kính thấy ảnh nến 1. Di chuyển **cây nến 2** (chưa thắp) phía sau tấm kính tới đúng vị trí sao cho **ảnh ngọn lửa nến 1 nằm đúng tại ngọn nến 2** (trông như nến 2 đang cháy!).',
        '• **Bước 3:** So sánh độ lớn ảnh nến 1 với nến 2; dùng thước đo khoảng cách từ nến 1 và nến 2 tới tấm kính.'
    ],
    title='3 BƯỚC TIẾN HÀNH THÍ NGHIỆM', font_size=17, bold_color=YELLOW, space_after=8
)
add_click_animations(s10, [b10])
add_slide_number(s10, 10)
add_notes(s10, 'Lưu ý an toàn thí nghiệm với lửa nến: không cúi đầu sát ngọn lửa, đặt tấm kính chắc chắn trên giá đỡ thẳng đứng 90° với mặt bàn.')

# ==============================================================================
# SLIDE 11: II.2. XỬ LÍ SỐ LIỆU & KẾT QUẢ ĐO THÍ NGHIỆM 2
# ==============================================================================
s11 = add_slide(prs, transition='fade')
add_header(s11, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_lab.png', 'Ghi nhận kết quả đo từ thí nghiệm hai cây nến')

add_image_fit(s11, 'b17_topview_candle.png', left=0.45, top=1.38, max_w=7.10, max_h=3.95, white_frame=True)
add_textbox(s11, 0.45, 5.40, 7.10, 0.38, ['Hình chiếu từ trên xuống khi cây nến 2 trùng khít ảnh ảo cây nến 1'], font_size=14.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_styled_table(
    s11, left=7.72, top=1.42, width=5.15, height=3.85,
    headers=['Lần đo', 'd1 (Nến 1 → Kính)', 'd2 (Nến 2 → Kính)'],
    rows=[
        ['Lần 1', '10,0 cm', '10,0 cm'],
        ['Lần 2', '15,0 cm', '15,0 cm'],
        ['Lần 3', '20,0 cm', '20,0 cm'],
        ['Nhận xét', 'd1 = d2', 'Ảnh trùng khít nến 2'],
    ],
    col_widths=[1.35, 1.90, 1.90],
    font_size=15.5
)

add_callout_box(
    s11, 0.45, 5.92, 12.43, 1.12,
    ['• **Kết quả kiểm chứng:** Vì cây nến 2 giống hệt cây nến 1 và trùng khít ảnh ảo nến 1 nên: **Độ lớn ảnh = Độ lớn vật** và **Khoảng cách ảnh tới gương = Khoảng cách vật tới gương (d1 = d2)**!'],
    font_size=17.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
)
add_slide_number(s11, 11)
add_notes(s11, 'Cho các nhóm HS tự báo cáo số liệu đo thực tế tại lớp để đối chiếu với bảng mẫu (cho phép sai số đo 0,1–0,2 cm do độ dày tấm kính).')

# ==============================================================================
# SLIDE 12: II.3. KẾT LUẬN 3 TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG
# ==============================================================================
s12 = add_slide(prs, transition='fade')
add_header(s12, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_lab.png', '3. Kết luận trọng tâm (Ghi vở)')

props = [
    ('TÍNH CHẤT 1', 'Ảnh của vật tạo bởi gương phẳng là **ảnh ảo**.\n\n→ **Không hứng được** trên màn chắn.', RGBColor(0x1B, 0x4F, 0x72)),
    ('TÍNH CHẤT 2', '**Độ lớn** của ảnh **bằng** độ lớn của vật.\n\n→ Vật lớn bao nhiêu thì ảnh trong gương lớn đúng bấy nhiêu.', RGBColor(0x51, 0x2E, 0x5F)),
    ('TÍNH CHẤT 3', '**Khoảng cách** từ một điểm của vật đến gương phẳng **bằng** khoảng cách từ ảnh của điểm đó đến gương.\n\n→ Ảnh và vật **đối xứng nhau** qua mặt phẳng gương.', RGBColor(0x14, 0x5A, 0x32)),
]
pr_cards = []
for idx, (t, desc, col) in enumerate(props):
    c = add_callout_box(s12, 0.45 + idx*4.24, 1.65, 3.96, 5.10, [desc], title=t, font_size=18.5,
                        fill_color=col, border_color=GOLD, bold_color=YELLOW, space_after=8)
    pr_cards.append(c)
add_click_animations(s12, pr_cards)
add_slide_number(s12, 12)
add_notes(s12, 'Chốt 3 tính chất vàng của ảnh qua gương phẳng để HS ghi chép cẩn thận vào vở: (1) Ảnh ảo; (2) Lớn bằng vật; (3) Đối xứng với vật qua gương.')

# ==============================================================================
# SLIDE 13: GIẢI MÃ KHỞI ĐỘNG – CHỮ "AMBULANCE" TRÊN XE CỨU THƯƠNG (SGK tr. 83)
# ==============================================================================
s13 = add_slide(prs, transition='fade')
add_header(s13, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_mirror.png', 'Hoạt động giải mã câu hỏi Mở bài (SGK tr. 83)')

add_image_fit(s13, 'b17_ambulance_mirror.png', left=0.45, top=1.38, max_w=12.43, max_h=4.35, white_frame=True)

b13 = add_callout_box(
    s13, 0.45, 5.88, 12.43, 1.20,
    ['• **Giải đáp:** Do tính chất **đối xứng qua gương phẳng**, chữ in ngược trên đầu xe cứu thương khi phản chiếu vào **gương chiếu hậu** của xe đi phía trước sẽ hiện lên thành chữ **AMBULANCE đúng chiều**, giúp tài xế nhận ra ngay lập tức để nhường đường!'],
    font_size=17.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
)
add_click_animations(s13, [b13])
add_slide_number(s13, 13)
add_notes(s13, 'Cho HS thực hành dùng miếng bìa ghi chữ viết ngược soi vào gương phẳng nhỏ trên bàn (hoạt động SGK tr. 83) rồi bấm hiện lời giải thích.')

# ==============================================================================
# SLIDE 14: LUYỆN TẬP NHANH SGK TR.83 – CÂU 1 (BÀI TOÁN BẠN A)
# ==============================================================================
s14 = add_slide(prs, transition='fade')
add_header(s14, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Vận dụng tính chất khoảng cách (Câu 1 – SGK tr. 83)')

add_question_banner(
    s14,
    'Bạn A đứng cách bức tường **4 m**, trên tường treo thẳng đứng một tấm gương phẳng rộng. Bạn A phải di chuyển **về phía nào, bao nhiêu mét** để cách ảnh của mình **2 m**?',
    top=1.26, height=0.95, font_size=20.5
)

add_image_fit(s14, 'b17_ban_a_distance.png', left=0.45, top=2.28, max_w=7.55, max_h=4.65, white_frame=True)

b14 = add_callout_box(
    s14, 8.20, 2.28, 4.68, 4.65,
    [
        '• **Ban đầu:** Bạn A cách gương **4 m** → Ảnh A\' cách gương **4 m** → A cách A\' là **4 + 4 = 8 m**.',
        '• **Yêu cầu lúc sau:** A cách ảnh A\' là **2 m**.',
        '  → Vì khoảng cách từ vật đến gương bằng từ ảnh đến gương nên khoảng cách từ A đến gương lúc sau là: **2 : 2 = 1 m**.',
        '• **Kết luận:** Bạn A phải **tiến lại gần gương** một khoảng: **4 - 1 = 3 m**.'
    ],
    title='LỜI GIẢI CHI TIẾT', font_size=16.5, border_color=GREEN_OK, bold_color=YELLOW, space_after=6
)
add_click_animations(s14, [b14])
add_slide_number(s14, 14)
add_notes(s14, 'Nhấn mạnh lỗi sai HS hay mắc: nhầm lẫn giữa "khoảng cách tới gương" (1 m) và "khoảng cách tới ảnh" (2 m). Luôn ghi nhớ: Khoảng cách vật–ảnh = 2 × Khoảng cách vật–gương.')

# ==============================================================================
# SLIDE 15: LUYỆN TẬP NHANH SGK TR.83 – CÂU 2 (ẢNH CỦA CHỮ "TÌM")
# ==============================================================================
s15 = add_slide(prs, transition='fade')
add_header(s15, 'II. TÍNH CHẤT ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Vận dụng tính đối xứng (Câu 2 – SGK tr. 83)')
add_question_banner(s15, 'Ảnh của chữ **"TÌM"** trong gương phẳng là chữ gì?', top=1.28, height=0.78, font_size=24)

add_image_fit(s15, 'b17_tim_mirror.png', left=0.45, top=2.12, max_w=12.43, max_h=4.90, white_frame=True)
add_slide_number(s15, 15)
add_notes(s15, 'Điểm thú vị cực hay của Câu 2 SGK tr.83: Khi đặt chữ TÌM thẳng đứng hướng mặt chữ vào gương, T và M tự đối xứng trục dọc, còn dấu huyền đảo thành dấu sắc → đọc ngược lại trông đúng thành chữ "MÍT"!')

# ==============================================================================
# SLIDE 16: EM CÓ BIẾT – GƯƠNG ĐẢO NGƯỢC TRỤC TRƯỚC–SAU
# ==============================================================================
s16 = add_slide(prs, transition='fade')
add_header(s16, 'EM CÓ BIẾT', 'icon_bulb.png', 'Tại sao gương phẳng đảo "trái – phải" nhưng không đảo "trên – dưới"?')

add_image_fit(s16, 'b17_left_right_flip.png', left=0.50, top=1.40, max_w=12.33, max_h=4.35, white_frame=True)

add_callout_box(
    s16, 0.50, 5.88, 12.33, 1.18,
    ['• **Bí mật vật lí:** Khi ta giơ tay phải lên, ảnh trong gương cũng giơ bàn tay ở **đúng phía bên đó** (không hề đổi trái sang phải!). Gương thực chất chỉ đảo ngược trục **trước – sau** (đối xứng vuông góc mặt gương), khiến người đối diện trong gương bị xoay mặt lại nên tay đó trở thành "tay trái" của ảnh!'],
    font_size=16.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW
)
add_slide_number(s16, 16)
add_notes(s16, 'Kiến thức mở rộng rất hay giúp HS hiểu sâu sắc bản chất hình học 3D của phép đối xứng qua mặt phẳng gương.')

# ==============================================================================
# SLIDE 17: III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG – ÔN ĐỊNH LUẬT PHẢN XẠ
# ==============================================================================
s17 = add_slide(prs, transition='push')
add_header(s17, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Ôn tập nhanh: Định luật phản xạ ánh sáng & Quy ước vẽ gương')

add_image_fit(s17, 'b17_reflection_law.png', left=0.45, top=1.42, max_w=6.75, max_h=5.40, white_frame=True)

add_callout_box(
    s17, 7.42, 1.42, 5.45, 5.40,
    [
        '• **Quy ước vẽ gương phẳng:**',
        '  – Vẽ bằng một đoạn thẳng (mặt phản xạ nhẵn).',
        '  – Phần có **gạch chéo ngắn** biểu diễn **mặt sau** không phản xạ của gương.',
        '• **Định luật phản xạ ánh sáng:**',
        '  1. Tia phản xạ nằm trong mặt phẳng tới.',
        '  2. **Góc phản xạ bằng góc tới (i\' = i)**.',
        '• **Quy ước nét vẽ:** Tia sáng thật và vật thật vẽ **nét liền** (có mũi tên chiều truyền); ảnh ảo và đường kéo dài vẽ **nét đứt**.'
    ],
    title='CƠ SỞ DỰNG HÌNH QUANG HỌC', font_size=17, bold_color=YELLOW, space_after=6
)
add_slide_number(s17, 17)
add_notes(s17, 'Nhắc HS chuẩn bị thước thẳng và thước đo độ (hoặc êke) để thực hành vẽ trực tiếp vào vở theo 3 bước dựng ảnh tiếp theo.')

# ==============================================================================
# SLIDE 18: III.1. DỰNG ẢNH ĐIỂM SÁNG S (CÁCH 1) – BƯỚC 1
# ==============================================================================
s18 = add_slide(prs, transition='fade')
add_header(s18, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', '1. Dựng ảnh điểm sáng S (Cách 1 – Định luật phản xạ): Bước 1')

add_image_fit(s18, 'b17_step1_point.png', left=0.45, top=1.42, max_w=7.75, max_h=5.40, white_frame=True)

add_callout_box(
    s18, 8.40, 1.42, 4.48, 5.40,
    [
        '• **BƯỚC 1:** Từ điểm sáng **S**, vẽ một chùm sáng tới gương được giới hạn bởi **2 tia sáng tới SI1 và SI2**.',
        '• **Lưu ý khi vẽ:**',
        '  – Vẽ hai tia tới bằng **nét liền**.',
        '  – Đánh dấu **mũi tên** chỉ chiều truyền ánh sáng từ **S → gương**.',
        '  – Chọn 2 điểm tới I1, I2 cách nhau vừa đủ để góc vẽ rõ ràng.'
    ],
    title='BƯỚC 1: VẼ 2 TIA TỚI', font_size=17.5, border_color=GOLD, bold_color=YELLOW, space_after=8
)
add_slide_number(s18, 18)
add_notes(s18, 'GV vẽ mẫu Bước 1 trên bảng hoặc hướng dẫn HS vẽ ngay vào vở song song với slide.')

# ==============================================================================
# SLIDE 19: III.1. DỰNG ẢNH ĐIỂM SÁNG S (CÁCH 1) – BƯỚC 2
# ==============================================================================
s19 = add_slide(prs, transition='fade')
add_header(s19, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', '1. Dựng ảnh điểm sáng S (Cách 1 – Định luật phản xạ): Bước 2')

add_image_fit(s19, 'b17_step2_point.png', left=0.45, top=1.42, max_w=7.75, max_h=5.40, white_frame=True)

add_callout_box(
    s19, 8.40, 1.42, 4.48, 5.40,
    [
        '• **BƯỚC 2:** Áp dụng **định luật phản xạ ánh sáng**, vẽ chùm tia sáng phản xạ giới hạn bởi **2 tia phản xạ I1R1 và I2R2**.',
        '• **Cách thao tác chính xác:**',
        '  – Tại I1 và I2, dựng hai **pháp tuyến** (nét đứt vuông góc mặt gương).',
        '  – Đo góc tới i1, i2 rồi vẽ góc phản xạ **i1\' = i1** và **i2\' = i2**.',
        '  – Đánh mũi tên chiều truyền từ **gương → ra ngoài**.'
    ],
    title='BƯỚC 2: VẼ 2 TIA PHẢN XẠ', font_size=17, border_color=BLUE_ACCENT, bold_color=YELLOW, space_after=7
)
add_slide_number(s19, 19)
add_notes(s19, 'Nhắc HS kiểm tra góc tới và góc phản xạ bằng thước đo độ để 2 tia kéo dài ở Bước 3 cắt nhau thật chính xác.')

# ==============================================================================
# SLIDE 20: III.1. DỰNG ẢNH ĐIỂM SÁNG S (CÁCH 1) – BƯỚC 3 (Hình 17.3 hoàn chỉnh)
# ==============================================================================
s20 = add_slide(prs, transition='fade')
add_header(s20, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', '1. Dựng ảnh điểm sáng S (Cách 1): Bước 3 – Tìm ảnh ảo S\' (Hình 17.3)')

add_image_fit(s20, 'b17_step3_point.png', left=0.45, top=1.42, max_w=7.75, max_h=5.40, white_frame=True)

add_callout_box(
    s20, 8.40, 1.42, 4.48, 5.40,
    [
        '• **BƯỚC 3:** Kéo dài hai tia sáng phản xạ I1R1 và I2R2 về phía sau gương bằng **đường nét đứt**.',
        '• Hai đường kéo dài cắt nhau tại điểm **S\'** → **S\' là ảnh ảo của S** qua gương phẳng.',
        '• **Vì sao mắt nhìn thấy S\'?**',
        '  – Khi đặt mắt hứng chùm tia sáng phản xạ, ta có cảm giác như ánh sáng đi thẳng từ **S\'** tới mắt!'
    ],
    title='BƯỚC 3: XÁC ĐỊNH ẢNH ẢO S\'', font_size=17, border_color=GREEN_OK, bold_color=YELLOW, space_after=7
)
add_slide_number(s20, 20)
add_notes(s20, 'Hoàn chỉnh Hình 17.3 SGK tr. 84. Nhấn mạnh: Mắt phải nằm trong vùng chùm tia phản xạ (giữa I1R1 và I2R2) mới nhìn thấy ảnh S\'.')

# ==============================================================================
# SLIDE 21: GIẢI ĐÁP CÂU HỎI 1 SGK TR.84 – VÌ SAO KHÔNG HỨNG ĐƯỢC S' TRÊN MÀN?
# ==============================================================================
s21 = add_slide(prs, transition='fade')
add_header(s21, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Thảo luận Câu hỏi 1 (SGK tr. 84)')
add_question_banner(s21, 'Giải thích tại sao ta **chỉ nhìn thấy ảnh S\'** mà **không thể thu được ảnh này trên màn chắn**?', top=1.32, height=0.88, font_size=23)

b21_1 = add_callout_box(
    s21, 0.65, 2.45, 12.03, 2.00,
    [
        '• **Vì sao ta nhìn thấy ảnh S\'?**',
        '  – Vì chùm tia sáng phản xạ từ gương truyền tới mắt có **đường kéo dài giao nhau tại S\'**. Do thói quen truyền thẳng của ánh sáng, mắt ta nhìn thấy như có điểm sáng phát ra từ S\' sau gương.'
    ],
    font_size=18.5, border_color=BLUE_ACCENT, bold_color=YELLOW, space_after=5
)
b21_2 = add_callout_box(
    s21, 0.65, 4.70, 12.03, 2.05,
    [
        '• **Vì sao không thể thu được ảnh S\' trên màn chắn?**',
        '  – Vì gương phẳng chắn sáng, **không có tia sáng thật nào truyền qua phía sau gương để đi tới S\'** (S\' chỉ là giao điểm của các đường kéo dài tưởng tượng). Do đó đặt màn chắn tại S\' sẽ không có ánh sáng chiếu vào để tạo ảnh!'
    ],
    font_size=18.5, border_color=RED_ALERT, bold_color=GOLD, space_after=5
)
add_click_animations(s21, [b21_1, b21_2])
add_slide_number(s21, 21)
add_notes(s21, 'Giải đáp trọn vẹn Câu hỏi 1 khung ? trang 84 SGK.')

# ==============================================================================
# SLIDE 22: GIẢI ĐÁP CÂU HỎI 2 SGK TR.84 – CÁCH 2 (DỰNG ẢNH KHÔNG CẦN TIA SÁNG)
# ==============================================================================
s22 = add_slide(prs, transition='fade')
add_header(s22, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Cách 2: Dựng ảnh bằng tính chất đối xứng (Câu hỏi 2 – SGK tr. 84)')

add_image_fit(s22, 'b17_symmetry_method.png', left=0.45, top=1.42, max_w=7.15, max_h=5.35, white_frame=True)

b22 = add_callout_box(
    s22, 7.82, 1.42, 5.05, 5.35,
    [
        '• **Ý tưởng:** Dùng trực tiếp **tính chất đối xứng** của ảnh qua gương phẳng, **không cần vẽ tia sáng**!',
        '• **2 bước siêu nhanh:**',
        '  1. Từ điểm sáng **S**, hạ đường vuông góc **SH** xuống mặt phẳng gương (vẽ bằng **nét đứt**, kí hiệu góc vuông).',
        '  2. Kéo dài SH ra phía sau gương lấy điểm **S\'** sao cho **S\'H = SH** (đánh dấu bằng nhau).',
        '• **Kết quả:** Điểm **S\'** chính là ảnh ảo của S qua gương phẳng!'
    ],
    title='CÁCH 2: TÍNH ĐỐI XỨNG', font_size=17, border_color=GREEN_OK, bold_color=YELLOW, space_after=6
)
add_click_animations(s22, [b22])
add_slide_number(s22, 22)
add_notes(s22, 'Đây là cách dựng ảnh nhanh, gọn và chính xác nhất được dùng phổ biến trong bài tập vật lí THCS.')

# ==============================================================================
# SLIDE 23: III.2. DỰNG ẢNH CỦA MỘT VẬT SÁNG AB (Hình 17.4 – SGK tr. 84)
# ==============================================================================
s23 = add_slide(prs, transition='fade')
add_header(s23, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', '2. Dựng ảnh của một vật sáng AB qua gương phẳng (Hình 17.4)')

add_image_fit(s23, 'b17_object_ab_vertical.png', left=0.45, top=1.42, max_w=7.15, max_h=5.35, white_frame=True)

b23 = add_callout_box(
    s23, 7.82, 1.42, 5.05, 5.35,
    [
        '• **Đề bài (SGK tr. 84):** Dựa vào tính chất đối xứng, hãy dựng ảnh của mũi tên **AB** qua gương phẳng.',
        '• **Quy trình 3 bước chuẩn:**',
        '  – **Bước 1:** Dựng ảnh **A\'** đối xứng với điểm A qua gương.',
        '  – **Bước 2:** Dựng ảnh **B\'** đối xứng với điểm B qua gương.',
        '  – **Bước 3:** Nối **A\'B\'** bằng **nét đứt** (có mũi tên tại đầu A\').',
        '• **Nhận xét:** Ảnh ảo **A\'B\'** cùng chiều với AB, song song gương và có độ dài **A\'B\' = AB**.'
    ],
    title='DỰNG ẢNH MŨI TÊN AB', font_size=16.5, border_color=GOLD, bold_color=YELLOW, space_after=6
)
add_click_animations(s23, [b23])
add_slide_number(s23, 23)
add_notes(s23, 'Nhấn mạnh 2 lỗi vẽ HS hay quên khi làm bài kiểm tra: (1) Quên vẽ ảnh A\'B\' bằng nét đứt; (2) Quên đánh dấu góc vuông và kí hiệu 2 đoạn thẳng bằng nhau.')

# ==============================================================================
# SLIDE 24: THỰC HÀNH NÂNG CAO – VẬT AB ĐẶT NGHIÊNG & VUÔNG GÓC GƯƠNG
# ==============================================================================
s24 = add_slide(prs, transition='fade')
add_header(s24, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Thực hành dựng ảnh khi vật AB đặt nghiêng và vuông góc với gương')

add_image_fit(s24, 'b17_object_ab_variants.png', left=0.45, top=1.38, max_w=12.43, max_h=4.60, white_frame=True)

add_callout_box(
    s24, 0.45, 6.10, 12.43, 0.96,
    ['• **Bí quyết bất bại:** Với **mọi tư thế đặt vật** (đứng, nghiêng, ngang hay hình tam giác), chỉ cần lấy đối xứng từng **điểm đầu mút** qua mặt phẳng gương (hoặc mặt gương kéo dài) rồi nối chúng bằng **nét đứt**!'],
    font_size=17.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=BLUE_ACCENT, bold_color=YELLOW
)
add_slide_number(s24, 24)
add_notes(s24, 'Cho 2 HS lên bảng vẽ thử 2 trường hợp (đặt nghiêng và vuông góc gương) trước khi chiếu đáp án chuẩn.')

# ==============================================================================
# SLIDE 25: BÀI TẬP VẬN DỤNG – VẼ TIA SÁNG TỪ S PHẢN XẠ VÀO MẮT M
# ==============================================================================
s25 = add_slide(prs, transition='fade')
add_header(s25, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png', 'Vận dụng định luật phản xạ: Vẽ tia sáng từ S phản xạ đi qua mắt M')

add_image_fit(s25, 'b17_ray_to_eye.png', left=0.45, top=1.42, max_w=7.15, max_h=5.35, white_frame=True)

b25 = add_callout_box(
    s25, 7.82, 1.42, 5.05, 5.35,
    [
        '• **Bài toán kinh điển:** Cho điểm sáng **S** và mắt **M** trước gương phẳng. Hãy vẽ tia sáng xuất phát từ S phản xạ trên gương rồi đi vào mắt M.',
        '• **3 bước giải chính xác:**',
        '  1. Dựng ảnh ảo **S\'** đối xứng với S qua gương phẳng.',
        '  2. Nối **S\' với M**, đoạn thẳng này cắt gương tại điểm tới **I** (phần sau gương vẽ nét đứt, phần IM vẽ nét liền có mũi tên hướng về M).',
        '  3. Nối **S với I** (nét liền, mũi tên hướng tới I) → **SI → IM** là tia sáng cần tìm!'
    ],
    title='PHƯƠNG PHÁP VẼ TIA S → I → M', font_size=16.5, border_color=GREEN_OK, bold_color=YELLOW, space_after=6
)
add_click_animations(s25, [b25])
add_slide_number(s25, 25)
add_notes(s25, 'Đây là dạng bài tập trọng tâm thường xuất hiện trong đề kiểm tra giữa kì / cuối kì KHTN 7 (đáp ứng Mục tiêu 3 SGK: Vận dụng định luật phản xạ ánh sáng).')

# ==============================================================================
# SLIDE 26: BẢNG SO SÁNH 2 CÁCH DỰNG ẢNH QUA GƯƠNG PHẲNG
# ==============================================================================
s26 = add_slide(prs, transition='fade')
add_header(s26, 'III. DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG', 'icon_ruler.png')
add_textbox(s26, 0.50, 0.78, 12.33, 0.50, ['SO SÁNH HAI CÁCH DỰNG ẢNH CỦA VẬT QUA GƯƠNG PHẲNG'],
            font_size=23, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

add_styled_table(
    s26, left=0.45, top=1.40, width=12.43, height=5.55,
    headers=['Tiêu chí', 'Cách 1: Dùng định luật phản xạ ánh sáng', 'Cách 2: Dùng tính chất đối xứng của ảnh'],
    rows=[
        ['Cơ sở lí thuyết', 'Góc phản xạ bằng góc tới (i\' = i); giao điểm đường kéo dài các tia phản xạ là ảnh ảo.', 'Khoảng cách từ vật đến gương bằng từ ảnh đến gương (vật và ảnh đối xứng qua gương).'],
        ['Dụng cụ cần thiết', 'Thước thẳng, êke dựng pháp tuyến, thước đo độ.', 'Chỉ cần thước thẳng có chia vạch và êke vuông góc.'],
        ['Ưu điểm', 'Thấy rõ đường truyền ánh sáng thực tế và vùng đặt mắt nhìn thấy ảnh.', 'Thực hiện cực nhanh, gọn, ít sai số, dễ dựng ảnh các vật phức tạp (mũi tên, tam giác...).'],
        ['Khi nào nên dùng', 'Khi đề yêu cầu giải thích đường truyền tia sáng hoặc xác định vùng nhìn thấy ảnh.', 'Khi đề yêu cầu dựng nhanh ảnh của điểm sáng S hoặc vật sáng AB.'],
    ],
    col_widths=[2.43, 5.00, 5.00],
    font_size=16
)
add_slide_number(s26, 26)
add_notes(s26, 'Tổng kết toàn bộ Mục III để HS biết chọn linh hoạt Cách 1 hay Cách 2 tùy yêu cầu bài toán.')

# ==============================================================================
# SLIDE 27: IV. ỨNG DỤNG – EM CÓ THỂ (1): GƯƠNG TRONG TIỆM CẮT TÓC, THỜI TRANG
# ==============================================================================
s27 = add_slide(prs, transition='push')
add_header(s27, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', '1. Cách bố trí gương trong tiệm cắt tóc, tiệm trang điểm, cửa hàng thời trang')

add_image_fit(s27, 'b17_barber_mirror.png', left=0.45, top=1.42, max_w=7.45, max_h=4.95, white_frame=True)
add_textbox(s27, 0.45, 6.45, 7.45, 0.42, ['Sơ đồ bố trí 2 gương đối diện giúp nhìn thấy rõ phần gáy phía sau đầu'], font_size=15.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_HEAD)

b27 = add_callout_box(
    s27, 8.10, 1.42, 4.78, 5.45,
    [
        '• **Tác dụng 1 – Mở rộng không gian:** Đặt gương phẳng lớn ốp tường tạo ra ảnh ảo đối xứng của căn phòng → tạo cảm giác cửa hàng **rộng rãi, sáng sủa gấp đôi**.',
        '• **Tác dụng 2 – Quan sát toàn diện:** Đặt hai gương song song đối diện (hoặc gương phụ phía sau) để ánh sáng từ **phía sau đầu/lưng** phản xạ liên tiếp vào mắt → khách dễ dàng kiểm tra kiểu tóc và trang phục từ nhiều góc độ!'
    ],
    title='VÌ SAO BỐ TRÍ GƯƠNG LỚN?', font_size=17, border_color=GOLD, bold_color=YELLOW, space_after=8
)
add_click_animations(s27, [b27])
add_slide_number(s27, 27)
add_notes(s27, 'Đáp ứng ý thứ nhất của mục EM CÓ THỂ (SGK trang 85).')

# ==============================================================================
# SLIDE 28: IV. EM CÓ THỂ (2): VẺ ĐẸP TÍNH ĐỐI XỨNG TRONG TỰ NHIÊN & KIẾN TRÚC
# ==============================================================================
s28 = add_slide(prs, transition='fade')
add_header(s28, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', '2. Vẻ đẹp của tính đối xứng trong tự nhiên và đời sống')

add_image_fit(s28, 'b17_nature_symmetry.png', left=0.45, top=1.40, max_w=12.43, max_h=4.45, white_frame=True)

add_callout_box(
    s28, 0.45, 5.98, 12.43, 1.08,
    ['• **Kết nối khoa học – nghệ thuật:** Trong tự nhiên (cánh bướm, chiếc lá, khuôn mặt người) và kiến trúc (đền đài, cây cầu soi bóng mặt hồ), **tính đối xứng gương** mang lại sự cân đối, hài hòa và vẻ đẹp tuyệt vời!'],
    font_size=17.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW
)
add_slide_number(s28, 28)
add_notes(s28, 'Đáp ứng ý thứ hai của mục EM CÓ THỂ (SGK trang 85): nhận ra vẻ đẹp đối xứng trong tự nhiên và đời sống.')

# ==============================================================================
# SLIDE 29: IV. EM CÓ THỂ (3): GIỚI THIỆU KÍNH TIỀM VỌNG (PERISCOPE)
# ==============================================================================
s29 = add_slide(prs, transition='fade')
add_header(s29, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', '3. Kính tiềm vọng – Công cụ nhìn vượt qua vật cản')

add_question_banner(s29, 'Làm thế nào thủy thủ trong **tàu ngầm** dưới nước có thể quan sát được tàu thuyền trên mặt biển?', top=1.30, height=0.82, font_size=22)

c29_1 = add_callout_box(
    s29, 0.50, 2.32, 6.00, 4.50,
    [
        '• **Công dụng:** Kính tiềm vọng là dụng cụ quang học giúp người quan sát nhìn thấy **những vật nằm sau vật cản che khuất tầm nhìn** của mắt.',
        '• **Ứng dụng thực tế:**',
        '  – Trên **tàu ngầm** quan sát mặt biển mà không cần nổi lên.',
        '  – Trong **quân sự** (quan sát từ chiến hào, xe tăng).',
        '  – Quan sát đám đông, góc khuất hoặc kiểm tra đường ống hẹp.'
    ],
    title='TÁC DỤNG & ỨNG DỤNG', font_size=17.5, fill_color=RGBColor(0x1B, 0x4F, 0x72), border_color=GOLD, bold_color=YELLOW, space_after=6
)
c29_2 = add_callout_box(
    s29, 6.82, 2.32, 6.00, 4.50,
    [
        '• **Cấu tạo cốt lõi của kính tiềm vọng đơn giản:**',
        '  – Một ống kín hình hộp chữ nhật (hoặc ống trụ) có 2 cửa sổ mở đối diện nhau ở hai đầu.',
        '  – Bên trong gắn **2 gương phẳng đặt song song nhau** và **nghiêng góc 45°** so với phương ngang (và trục ống).',
        '→ Ánh sáng bị **phản xạ 2 lần liên tiếp**, đổi hướng truyền vòng qua vật cản vào mắt!'
    ],
    title='CẤU TẠO CỐT LÕI', font_size=17.5, fill_color=RGBColor(0x14, 0x5A, 0x32), border_color=GOLD, bold_color=YELLOW, space_after=7
)
add_click_animations(s29, [c29_1, c29_2])
add_slide_number(s29, 29)
add_notes(s29, 'Dẫn dắt HS vào hoạt động thực hành STEM: Tự làm kính tiềm vọng (SGK tr. 85).')

# ==============================================================================
# SLIDE 30: DỰ ÁN STEM – BƯỚC 1: CHUẨN BỊ DỤNG CỤ LÀM KÍNH TIỀM VỌNG (SGK tr. 85)
# ==============================================================================
s30 = add_slide(prs, transition='fade')
add_header(s30, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', 'Hướng dẫn chế tạo kính tiềm vọng – Bước 1: Chuẩn bị vật liệu')

mats = [
    ('1. TẤM BÌA CỨNG', 'Bìa carton hộp sữa hoặc bìa mô hình cứng, dễ gấp thành hình hộp chữ nhật dài 30–40 cm.', RGBColor(0x1B, 0x4F, 0x72)),
    ('2. HAI GƯƠNG PHẲNG', '**2 chiếc gương phẳng hình vuông** bằng nhau (cạnh khoảng 6–8 cm), bề mặt sáng rõ.', RGBColor(0x51, 0x2E, 0x5F)),
    ('3. DỤNG CỤ CẮT – DÁN', 'Kéo, dao rọc giấy, **băng dính**, keo dán (keo nến hoặc keo sữa) để cố định hộp và gương.', RGBColor(0x14, 0x5A, 0x32)),
    ('4. DỤNG CỤ ĐO GÓC', 'Thước thẳng, bút chì và **êke 45°** (hoặc thước đo độ) để kẻ rãnh gắn gương chính xác góc 45°.', RGBColor(0x7E, 0x51, 0x09)),
]
m_cards = []
m_pos = [(0.50, 1.48), (6.80, 1.48), (0.50, 4.30), (6.80, 4.30)]
for (mx, my), (mt, md, mcol) in zip(m_pos, mats):
    c = add_callout_box(s30, mx, my, 6.00, 2.55, [md], title=mt, font_size=18,
                        fill_color=mcol, border_color=CARD_BORDER, bold_color=YELLOW)
    m_cards.append(c)
add_click_animations(s30, m_cards)
add_slide_number(s30, 30)
add_notes(s30, 'Nhắc nhở HS quy tắc an toàn khi dùng dao rọc giấy và bọc viền băng dính quanh mép gương phẳng để tránh đứt tay.')

# ==============================================================================
# SLIDE 31: DỰ ÁN STEM – BƯỚC 2: CHẾ TẠO HỘP & GẮN GƯƠNG (Hình 16.7a – SGK tr. 85)
# ==============================================================================
s31 = add_slide(prs, transition='fade')
add_header(s31, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', 'Hướng dẫn chế tạo – Bước 2: Làm thân ống & lắp gương (Hình 16.7a)')

add_image_fit(s31, 'b17_periscope_box.png', left=0.45, top=1.40, max_w=6.35, max_h=5.45, white_frame=True)

b31 = add_callout_box(
    s31, 7.02, 1.40, 5.85, 5.45,
    [
        '• **Bước A – Tạo thân hộp:** Gấp tấm bìa cứng thành hình hộp chữ nhật đứng (chú ý **chiều rộng hộp lớn hơn độ dài cạnh gương** một chút để đặt gương lọt gọn bên trong).',
        '• **Bước B – Khoét 2 cửa sổ:** Khoét hai lỗ hình chữ nhật ở **hai mặt đối diện nhau** (một lỗ ở đầu trên để đón sáng từ vật, một lỗ ở đầu dưới để đặt mắt nhìn).',
        '• **Bước C – Gắn 2 gương 45°:** Đặt hai gương phẳng **song song nhau**, mặt phản xạ quay vào lòng ống, nghiêng đúng **góc 45°** so với thành ống rồi dán chặt bằng băng dính.'
    ],
    title='QUY TRÌNH LẮP RÁP (SGK TR. 85)', font_size=17, border_color=GOLD, bold_color=YELLOW, space_after=8
)
add_click_animations(s31, [b31])
add_slide_number(s31, 31)
add_notes(s31, 'Lưu ý kỹ thuật: Nếu 2 gương không đặt đúng 45° hoặc không song song, ảnh nhìn qua cửa sổ dưới sẽ bị lệch lên trần hoặc xuống sàn.')

# ==============================================================================
# SLIDE 32: GIẢI THÍCH NGUYÊN LÍ KÍNH TIỀM VỌNG (Hình 16.7b – Câu 2 SGK tr. 85)
# ==============================================================================
s32 = add_slide(prs, transition='fade')
add_header(s32, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', 'Giải thích nguyên lí hoạt động của kính tiềm vọng (Hình 16.7b)')

add_image_fit(s32, 'b17_periscope_rays.png', left=0.45, top=1.40, max_w=6.75, max_h=5.45, white_frame=True)

b32 = add_callout_box(
    s32, 7.42, 1.40, 5.45, 5.45,
    [
        '• **Đường truyền ánh sáng qua 2 lần phản xạ:**',
        '  1. Tia sáng đi ngang từ vật truyền qua cửa sổ trên gặp **Gương 1** (nghiêng 45°) với **góc tới i1 = 45°**.',
        '  2. Theo định luật phản xạ, tia phản xạ tạo góc **i1\' = 45°** (tổng góc quay 90°) nên truyền **thẳng đứng xuống dưới**.',
        '  3. Tia sáng tiếp tục gặp **Gương 2** (song song Gương 1) với **góc tới i2 = 45°**, phản xạ lần 2 tạo góc **i2\' = 45°** và truyền **nằm ngang đi thẳng vào mắt**!',
        '• **Kết quả:** Mắt nhìn thấy ảnh rõ nét, **cùng chiều (không bị lộn ngược)** của vật phía sau vật cản!'
    ],
    title='GIẢI THÍCH BẰNG ĐỊNH LUẬT PHẢN XẠ', font_size=16, border_color=GREEN_OK, bold_color=YELLOW, space_after=5
)
add_click_animations(s32, [b32])
add_slide_number(s32, 32)
add_notes(s32, 'Giải đáp trọn vẹn Câu 1 & Câu 2 mục EM CÓ THỂ trang 85 SGK. Lưu ý: Vì phản xạ 2 lần nên ảnh nhìn thấy qua kính tiềm vọng là ảnh cùng chiều với vật thật!')

# ==============================================================================
# SLIDE 33: TIÊU CHÍ ĐÁNH GIÁ SẢN PHẨM STEM KÍNH TIỀM VỌNG
# ==============================================================================
s33 = add_slide(prs, transition='fade')
add_header(s33, 'IV. ỨNG DỤNG THỰC TIỄN & STEM KÍNH TIỀM VỌNG', 'icon_periscope.png', 'Bảng tiêu chí (Rubric) đánh giá sản phẩm nhóm')

add_styled_table(
    s33, left=0.45, top=1.42, width=12.43, height=4.45,
    headers=['Tiêu chí đánh giá', 'Điểm tối đa', 'Yêu cầu đạt điểm tối đa'],
    rows=[
        ['1. Thiết kế & Góc lắp gương', '3,0 điểm', 'Hai gương phẳng gắn chắc chắn, song song nhau và nghiêng chính xác góc 45°; cửa sổ khoét đối diện hợp lí.'],
        ['2. Hiệu quả quan sát thực tế', '3,0 điểm', 'Quan sát được vật nằm sau vật cản rõ nét, sáng, đúng chiều, không bị che khuất góc nhìn.'],
        ['3. Giải thích kiến thức vật lí', '2,0 điểm', 'Vẽ được sơ đồ đường truyền tia sáng và giải thích đúng dựa trên định luật phản xạ ánh sáng.'],
        ['4. Tính thẩm mĩ & Làm việc nhóm', '2,0 điểm', 'Ống hộp chắc chắn, trang trí đẹp, tận dụng vật liệu tái chế; các thành viên phối hợp tốt.'],
    ],
    col_widths=[3.23, 1.80, 7.40],
    font_size=16
)

add_callout_box(
    s33, 0.45, 6.02, 12.43, 0.96,
    ['• **Thử thách thực tế:** Thử dùng kính tiềm vọng nhóm tự chế để đọc một dòng chữ đặt phía trên bàn giáo viên khi em đang ngồi thấp sau mặt bàn!'],
    font_size=17.5, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x16, 0x35, 0x5C), border_color=GOLD, bold_color=YELLOW
)
add_slide_number(s33, 33)
add_notes(s33, 'Dùng bảng Rubric này để tổ chức chấm chéo sản phẩm STEM giữa các nhóm học sinh trong tiết thực hành.')

# ==============================================================================
# SLIDE 34: TỔNG KẾT BÀI HỌC – EM ĐÃ HỌC (SGK tr. 85)
# ==============================================================================
s34 = add_slide(prs, transition='push')
add_header(s34, 'TỔNG KẾT BÀI HỌC – EM ĐÃ HỌC', 'icon_mirror.png')

add_callout_box(
    s34, 0.65, 1.25, 12.03, 5.65,
    [
        '1. **Ảnh của vật qua gương phẳng là ảnh ảo** (không hứng được trên màn chắn).',
        '2. **Độ lớn của ảnh bằng độ lớn của vật**; **khoảng cách** từ một điểm của vật đến gương phẳng **bằng khoảng cách** từ ảnh của điểm đó đến gương (**ảnh và vật đối xứng nhau qua gương**).',
        '3. **Hai cách dựng ảnh của vật qua gương phẳng:**',
        '   – **Cách 1:** Dựa vào **định luật phản xạ ánh sáng** (vẽ 2 tia tới → 2 tia phản xạ → kéo dài cắt nhau tại ảnh ảo).',
        '   – **Cách 2:** Dựa vào **tính chất đối xứng của ảnh** (hạ vuông góc và lấy điểm đối xứng qua gương, nối bằng nét đứt).',
        '4. **Vận dụng:** Giải thích chữ viết ngược trên xe cứu thương, bố trí gương cửa hàng và chế tạo **kính tiềm vọng** (2 gương song song nghiêng 45°).'
    ],
    title='KIẾN THỨC CỐT LÕI BÀI 17 (SGK TR. 85)', font_size=18.5, border_color=GOLD, bold_color=YELLOW, space_after=10
)
add_slide_number(s34, 34)
add_notes(s34, 'Chốt lại toàn bộ kiến thức trọng tâm Bài 17 trước khi chuyển sang phần 5 câu Trắc nghiệm nhiều lựa chọn củng cố.')

# ==============================================================================
# SLIDE 35–39: 5 SLIDE TRẮC NGHIỆM NHIỀU LỰA CHỌN (Đáp án cân bằng: B, C, A, D, B)
# ==============================================================================
add_quiz_slide(
    prs, 35, 'LUYỆN TẬP – TRẮC NGHIỆM NHIỀU LỰA CHỌN', 1,
    'Phát biểu nào sau đây là **ĐÚNG** về ảnh của một vật tạo bởi gương phẳng?',
    [
        'Là ảnh thật, hứng được trên màn chắn và lớn bằng vật',
        'Là ảnh ảo, không hứng được trên màn chắn và có độ lớn bằng vật',
        'Là ảnh ảo, hứng được trên màn chắn và nhỏ hơn vật',
        'Là ảnh ảo, không hứng được trên màn chắn và luôn lớn hơn vật'
    ],
    correct_idx=1,
    explanation='Ảnh của vật tạo bởi gương phẳng luôn là ảnh ảo (không hứng được trên màn chắn), có độ lớn bằng vật và đối xứng với vật qua gương.'
)

add_quiz_slide(
    prs, 36, 'LUYỆN TẬP – TRẮC NGHIỆM NHIỀU LỰA CHỌN', 2,
    'Một cây nến đặt thẳng đứng trước một gương phẳng và **cách gương 25 cm**. Khoảng cách từ **cây nến đến ảnh của nó** qua gương phẳng là bao nhiêu?',
    [
        '12,5 cm',
        '25 cm',
        '50 cm',
        '75 cm'
    ],
    correct_idx=2,
    explanation='Khoảng cách từ ảnh đến gương bằng khoảng cách từ vật đến gương (25 cm). Vậy khoảng cách từ cây nến đến ảnh của nó là: 25 + 25 = 50 cm.'
)

add_quiz_slide(
    prs, 37, 'LUYỆN TẬP – TRẮC NGHIỆM NHIỀU LỰA CHỌN', 3,
    'Khi dùng **Cách 2 (tính chất đối xứng)** để dựng ảnh A\'B\' của một mũi tên AB qua gương phẳng, ảnh A\'B\' phải được vẽ như thế nào?',
    [
        'Đối xứng với AB qua gương phẳng và biểu diễn bằng đường nét đứt',
        'Đối xứng với AB qua gương phẳng và biểu diễn bằng đường nét liền',
        'Nằm cùng phía với vật AB trước gương và biểu diễn bằng nét đứt',
        'Có độ dài bằng một nửa AB và vuông góc với mặt phẳng gương'
    ],
    correct_idx=0,
    explanation='Vì ảnh tạo bởi gương phẳng là ảnh ảo và đối xứng với vật qua gương nên A\'B\' có độ dài bằng AB, đối xứng với AB qua gương và bắt buộc vẽ bằng nét đứt.'
)

add_quiz_slide(
    prs, 38, 'LUYỆN TẬP – TRẮC NGHIỆM NHIỀU LỰA CHỌN', 4,
    'Bạn Lan đứng trước một gương phẳng và **cách gương 1,5 m**. Nếu bạn Lan **lùi ra xa gương thêm 0,5 m** thì khoảng cách từ bạn Lan đến ảnh của mình lúc sau là:',
    [
        '2,0 m',
        '2,5 m',
        '3,0 m',
        '4,0 m'
    ],
    correct_idx=3,
    explanation='Sau khi lùi ra xa thêm 0,5 m, khoảng cách từ bạn Lan đến gương là: 1,5 + 0,5 = 2,0 m. Do đó khoảng cách từ bạn Lan đến ảnh của mình là: 2 × 2,0 = 4,0 m.'
)

add_quiz_slide(
    prs, 39, 'LUYỆN TẬP – TRẮC NGHIỆM NHIỀU LỰA CHỌN', 5,
    'Trong một chiếc **kính tiềm vọng đơn giản**, hai gương phẳng được lắp đặt bên trong ống như thế nào để tia sáng đi ngang từ vật truyền thẳng ngang vào mắt?',
    [
        'Đặt vuông góc với nhau và hợp với phương ngang góc 30°',
        'Đặt song song với nhau và nghiêng góc 45° so với phương ngang',
        'Đặt song song với nhau và vuông góc (90°) với phương ngang',
        'Đặt cắt nhau tạo góc 60° ở giữa thân ống kính tiềm vọng'
    ],
    correct_idx=1,
    explanation='Hai gương phẳng đặt song song nhau và nghiêng 45° giúp tia sáng tới ngang phản xạ 90° xuống dưới ở gương 1, rồi phản xạ tiếp 90° theo phương ngang đi thẳng vào mắt ở gương 2.'
)

# ==============================================================================
# SLIDE 40: HƯỚNG DẪN VỀ NHÀ & KẾT THÚC BÀI HỌC
# ==============================================================================
s40 = add_slide(prs, transition='push')
add_header(s40, 'HƯỚNG DẪN VỀ NHÀ & KẾT THÚC BÀI HỌC', 'icon_mirror.png')

add_callout_box(
    s40, 0.75, 1.35, 11.83, 3.65,
    [
        '1. **Ôn tập lí thuyết:** Học thuộc 3 tính chất của ảnh tạo bởi gương phẳng và nắm vững cả 2 cách dựng ảnh.',
        '2. **Luyện vẽ vào vở:** Tự dựng ảnh của 1 đoạn thẳng AB đặt song song, đặt nghiêng và đặt vuông góc với gương phẳng; làm đầy đủ bài tập trong Sách Bài tập KHTN 7.',
        '3. **Thực hành STEM theo nhóm:** Hoàn thiện mô hình **kính tiềm vọng** từ bìa cứng và 2 gương phẳng 45° để trưng bày, chấm điểm vào tiết sau.'
    ],
    title='NHIỆM VỤ VỀ NHÀ', font_size=19, border_color=GOLD, bold_color=YELLOW, space_after=10
)

add_callout_box(
    s40, 2.35, 5.35, 8.63, 1.45,
    [
        '**CẢM ƠN THẦY CÔ VÀ CÁC EM HỌC SINH ĐÃ CHÚ Ý LẮNG NGHE!**',
        'Chúc các em học tốt môn Khoa học tự nhiên 7!'
    ],
    font_size=21, align=PP_ALIGN.CENTER, fill_color=RGBColor(0x13, 0x38, 0x24), border_color=GREEN_OK, bold_color=YELLOW, space_after=6
)
add_slide_number(s40, 40)
add_notes(s40, 'Kết thúc trọn vẹn Bài 17: Ảnh của vật qua gương phẳng (40 slide).')

assert len(prs.slides) == 40, f'Expected 40 slides, got {len(prs.slides)}'
prs.save(OUT_FILE)
print('SUCCESSFULLY SAVED:', OUT_FILE, 'EXACT SLIDE COUNT:', len(prs.slides))
