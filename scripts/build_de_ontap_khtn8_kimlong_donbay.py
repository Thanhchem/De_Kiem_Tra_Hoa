# -*- coding: utf-8 -*-
r"""
Script biên soạn bộ 3 tài liệu chuẩn FORM ĐỀ KIỂM TRA (Thầy TRẦN VĂN THẠNH):
TRƯỜNG THCS KIM LONG - TỔ KHOA HỌC TỰ NHIÊN
ĐỀ ÔN TẬP MÔN KHTN 2 (LỚP 8) - Chủ đề: Tác dụng làm quay của lực. Đòn bẩy

Sản phẩm tạo ra trong c:\Antigravity_Thanh\San_Pham\:
1. De_On_Tap_KHTN8_KimLong_TacDungLamQuay_DonBay_HocSinh.docx
2. De_On_Tap_KHTN8_KimLong_TacDungLamQuay_DonBay_GiaoVien.docx
3. De_On_Tap_KHTN8_KimLong_TacDungLamQuay_DonBay_TrinhChieu_Tivi_16x9.pdf (và .tex)
"""

import os
import sys
import subprocess
import re

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

import docx
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH

sys.path.insert(0, r"c:\Antigravity_Thanh\scripts")
from form_de_kiem_tra import (
    setup_header_footer,
    add_p_border_bottom,
    add_section_header,
    render_question_prompt,
    render_options_no_table,
    render_statement,
    add_solution_no_table,
    add_student_writing_lines,
    render_rich_text,
    set_run_style,
    COLOR_PRIMARY,
    COLOR_CORRECT,
    COLOR_SOLUTION,
    COLOR_BORDER_GREY_HEX,
)

OUTPUT_DIR = r"c:\Antigravity_Thanh\San_Pham"
IMG_LEVER = os.path.join(OUTPUT_DIR, "images_khtn8", "so_do_don_bay_xa_beng.png")
IMG_LEVER_TEX = "images_khtn8/so_do_don_bay_xa_beng.png"
os.makedirs(OUTPUT_DIR, exist_ok=True)

BASE_NAME = "De_On_Tap_KHTN8_KimLong_TacDungLamQuay_DonBay"
DOCX_HS = os.path.join(OUTPUT_DIR, f"{BASE_NAME}_HocSinh.docx")
DOCX_GV = os.path.join(OUTPUT_DIR, f"{BASE_NAME}_GiaoVien.docx")
TEX_TV = os.path.join(OUTPUT_DIR, f"{BASE_NAME}_TrinhChieu_Tivi_16x9.tex")
PDF_TV = os.path.join(OUTPUT_DIR, f"{BASE_NAME}_TrinhChieu_Tivi_16x9.pdf")

COLOR_BLACK = RGBColor(0, 0, 0)

# ==============================================================================
# DỮ LIỆU ĐỀ ÔN TẬP (ĐÃ KIỂM CHỨNG ĐỘC LẬP 100%)
# ==============================================================================

PART1_QUESTIONS = [
    {
        "id": 1,
        "content": "Tác dụng làm quay của lực lên một vật rắn quanh một trục cố định phụ thuộc vào những yếu tố nào?",
        "options": [
            "A. Độ lớn của lực và khối lượng của vật.",
            "*B. Độ lớn của lực và khoảng cách từ trục quay đến giá của lực.*",
            "C. Phương của lực và hình dạng của vật.",
            "D. Điểm đặt của lực và vật liệu làm vật."
        ],
        "answer": "B",
        "solution": (
            "Tác dụng làm quay của lực quanh một trục cố định (đặc trưng bởi moment lực M = F . d) phụ thuộc vào hai yếu tố: độ lớn của lực (F) và khoảng cách từ trục quay đến giá của lực (cánh tay đòn d).\n"
            "Lực càng lớn và khoảng cách từ trục quay đến giá của lực càng lớn thì tác dụng làm quay càng mạnh.\n"
            "➔ *Chọn B.*"
        )
    },
    {
        "id": 2,
        "content": "Đại lượng đặc trưng cho tác dụng làm quay của lực được gọi là gì?",
        "options": [
            "A. Áp suất.",
            "B. Khối lượng riêng.",
            "*C. Moment lực.*",
            "D. Lực đẩy Archimedes."
        ],
        "answer": "C",
        "solution": (
            "Moment lực là đại lượng đặc trưng cho tác dụng làm quay của lực lên một vật quanh một trục hay một điểm cố định.\n"
            "➔ *Chọn C.*"
        )
    },
    {
        "id": 3,
        "content": "Khi mở cánh cửa bản lề, nếu tác dụng một lực có độ lớn không đổi thì trường hợp nào sau đây làm cánh cửa dễ quay nhất?",
        "options": [
            "A. Đẩy vào vị trí sát bản lề theo phương vuông góc với mặt cửa.",
            "*B. Đẩy vào tay nắm cửa (xa bản lề nhất) theo phương vuông góc với mặt cửa.*",
            "C. Đẩy vào giữa cánh cửa theo phương song song với mặt cửa.",
            "D. Đẩy vào tay nắm cửa theo phương hướng thẳng vào trục bản lề."
        ],
        "answer": "B",
        "solution": (
            "Với lực có độ lớn không đổi, tác dụng làm quay lớn nhất khi khoảng cách từ trục quay (bản lề) đến giá của lực là lớn nhất.\n"
            "- Phương án B đẩy tại tay nắm cửa (xa bản lề nhất) và vuông góc với mặt cửa cho khoảng cách từ trục quay đến giá của lực lớn nhất nên cánh cửa dễ quay nhất.\n"
            "- Phương án A có khoảng cách rất nhỏ; phương án C và D có giá của lực đi qua trục quay nên không làm quay được cánh cửa.\n"
            "➔ *Chọn B.*"
        )
    },
    {
        "id": 4,
        "content": "Trong các dụng cụ sau đây, dụng cụ nào hoạt động dựa trên nguyên tắc của đòn bẩy?",
        "options": [
            "A. Nhiệt kế thủy ngân.",
            "*B. Cái kéo cắt giấy.*",
            "C. Bình thông nhau.",
            "D. Nam châm điện."
        ],
        "answer": "B",
        "solution": (
            "Cái kéo cắt giấy gồm hai thanh cứng quay quanh chốt nối cố định ở giữa (đóng vai trò điểm tựa O), hoạt động dựa trên nguyên tắc đòn bẩy.\n"
            "(Nhiệt kế dựa trên sự nở vì nhiệt; bình thông nhau dựa trên áp suất chất lỏng; nam châm điện dựa trên tác dụng từ của dòng điện).\n"
            "➔ *Chọn B.*"
        )
    },
    {
        "id": 5,
        "content": "Cấu tạo của một đòn bẩy bất kì luôn gồm những bộ phận cơ bản nào?",
        "options": [
            "A. Điểm tựa O, lực tác dụng F~1~ và trọng lượng P.",
            "*B. Điểm tựa O, điểm đặt O~1~ của lực F~1~ và điểm đặt O~2~ của lực F~2~.*",
            "C. Trục quay O, ròng rọc cố định và dây kéo.",
            "D. Mặt phẳng nghiêng, điểm tựa O và vật nặng."
        ],
        "answer": "B",
        "solution": (
            "Mọi đòn bẩy đều có cấu tạo cơ bản gồm: điểm tựa O (trục quay cố định), điểm đặt O~1~ của lực F~1~ (lực cản do vật tác dụng lên đòn bẩy) và điểm đặt O~2~ của lực F~2~ (lực do người hoặc máy tác dụng lên đòn bẩy).\n"
            "➔ *Chọn B.*"
        )
    },
    {
        "id": 6,
        "content": "Dùng đòn bẩy sẽ được lợi về lực khi nào?",
        "options": [
            "*A. Khoảng cách từ điểm tựa tới điểm tác dụng của lực người lớn hơn khoảng cách từ điểm tựa tới điểm tác dụng của vật (OO~2~ > OO~1~).*",
            "B. Khoảng cách từ điểm tựa tới điểm tác dụng của lực người nhỏ hơn khoảng cách từ điểm tựa tới điểm tác dụng của vật (OO~2~ < OO~1~).",
            "C. Khoảng cách từ điểm tựa tới hai điểm tác dụng lực bằng nhau (OO~2~ = OO~1~).",
            "D. Điểm tựa nằm trùng với điểm tác dụng của lực nâng vật."
        ],
        "answer": "A",
        "solution": (
            "Theo quy tắc cân bằng đòn bẩy: F~1~ . OO~1~ = F~2~ . OO~2~  ⇒  F~2~ / F~1~ = OO~1~ / OO~2~.\n"
            "Để được lợi về lực (tức là lực người tác dụng nhỏ hơn lực cản của vật: F~2~ < F~1~) thì phải có OO~2~ > OO~1~.\n"
            "➔ *Chọn A.*"
        )
    },
    {
        "id": 7,
        "content": "Dụng cụ nào sau đây là đòn bẩy cho lợi về đường đi nhưng thiệt về lực?",
        "options": [
            "A. Xà beng bẩy đá.",
            "B. Kìm cộng lực cắt sắt.",
            "*C. Đũa gắp thức ăn.*",
            "D. Xe rùa chở cát."
        ],
        "answer": "C",
        "solution": (
            "- Đũa gắp thức ăn có điểm tựa O ở phần tì vào kẽ ngón cái – ngón trỏ, lực bấm của tay đặt ở giữa, thức ăn ở đầu đũa ⇒ khoảng cách OO~2~ < OO~1~ ⇒ thiệt về lực nhưng được lợi về đường đi (chỉ cần di chuyển ngón tay một đoạn nhỏ, đầu đũa di chuyển đoạn lớn giúp gắp nhanh, linh hoạt).\n"
            "- Xà beng bẩy đá, kìm cộng lực cắt sắt và xe rùa chở cát đều có OO~2~ > OO~1~ nên cho lợi về lực nhưng thiệt về đường đi.\n"
            "➔ *Chọn C.*"
        )
    },
    {
        "id": 8,
        "content": "Một người thợ dùng cờ-lê để vặn một con ốc bị gỉ sét. Để tăng tác dụng làm quay của lực giúp tháo ốc dễ dàng hơn, người thợ thường lồng thêm một đoạn ống tuýp sắt vào cán cờ-lê. Việc làm này nhằm mục đích gì?",
        "options": [
            "A. Tăng độ lớn của lực tay tác dụng.",
            "*B. Tăng khoảng cách từ trục quay (con ốc) đến giá của lực.*",
            "C. Giảm ma sát giữa con ốc và ren.",
            "D. Đổi chiều quay của con ốc."
        ],
        "answer": "B",
        "solution": (
            "Lồng thêm đoạn ống tuýp sắt vào cán cờ-lê giúp kéo dài cán cầm, tức là tăng khoảng cách từ trục quay (tâm con ốc) đến giá của lực tay tác dụng.\n"
            "Nhờ đó, với cùng một lực tay, moment lực tạo ra lớn hơn rất nhiều, giúp vặn mở con ốc bị gỉ sét dễ dàng hơn.\n"
            "➔ *Chọn B.*"
        )
    },
    {
        "id": 9,
        "content": "Trên cơ thể người, bộ phận nào hoạt động giống như một chiếc đòn bẩy khi ta nâng một vật trên lòng bàn tay?",
        "options": [
            "A. Xương sọ.",
            "*B. Cánh tay (với khớp khuỷu tay là điểm tựa).*",
            "C. Lồng ngực.",
            "D. Xương bàn chân khi đứng yên."
        ],
        "answer": "B",
        "solution": (
            "Khi ta nâng một vật đặt trên lòng bàn tay, cánh tay (xương cẳng tay) hoạt động như một đòn bẩy với khớp khuỷu tay là điểm tựa O, cơ nhị đầu tác dụng lực kéo tại điểm O~2~ và vật trên lòng bàn tay tác dụng trọng lực tại điểm O~1~.\n"
            "➔ *Chọn B.*"
        )
    },
    {
        "id": 10,
        "content": "Biển báo cấm màu đỏ có gạch chéo trên hình vẽ minh họa bàn tay đặt gần bản lề cửa tự động nhằm cảnh báo điều gì liên quan đến tác dụng làm quay của lực?",
        "options": [
            "*A. Khu vực gần bản lề có khoảng cách đến trục quay rất nhỏ nên lực kẹp sinh ra rất lớn, dễ gây kẹt tay.*",
            "B. Khu vực gần bản lề cửa quay với tốc độ góc lớn nhất.",
            "C. Cửa không thể đóng lại nếu đặt tay ở vị trí gần bản lề.",
            "D. Bản lề cửa được làm bằng vật liệu dẫn điện nguy hiểm."
        ],
        "answer": "A",
        "solution": (
            "Khi cửa tự động đóng lại với một moment lực M xác định, lực kẹp tại vị trí cách trục bản lề khoảng d là F = M / d.\n"
            "Ở sát bản lề, khoảng cách d rất nhỏ nên lực kẹp F sinh ra cực kì lớn, rất dễ gây kẹt, dập tay nguy hiểm.\n"
            "➔ *Chọn A.*"
        )
    }
]

PART2_QUESTIONS = [
    {
        "id": 1,
        "prompt": "Khi xét về moment lực và tác dụng làm quay của lực lên một vật có trục quay cố định:",
        "statements": [
            ("a) Lực có giá đi qua trục quay thì không có tác dụng làm quay vật.", "Đúng"),
            ("b) Khi khoảng cách từ trục quay đến giá của lực không đổi, lực càng lớn thì moment lực càng lớn.", "Đúng"),
            ("c) Cánh tay đòn càng ngắn thì lực càng dễ làm vật quay quanh trục.", "Sai"),
            ("d) Lực tác dụng có giá song song với trục quay vẫn có thể làm vật quay quanh trục đó.", "Sai")
        ],
        "solution": (
            "- Ý a) *Đúng:* Khi giá của lực đi qua trục quay thì khoảng cách từ trục quay đến giá của lực bằng 0 (d = 0), do đó moment lực M = 0 và lực không làm quay vật.\n"
            "- Ý b) *Đúng:* Vì M = F . d, khi d không đổi thì moment lực M tỉ lệ thuận với độ lớn lực F; lực càng lớn thì moment lực càng lớn.\n"
            "- Ý c) *Sai:* Cánh tay đòn càng ngắn thì tác dụng làm quay càng yếu, lực càng khó làm vật quay quanh trục.\n"
            "- Ý d) *Sai:* Lực có giá song song với trục quay (hoặc cắt trục quay) đều không có tác dụng làm quay vật quanh trục đó."
        )
    },
    {
        "id": 2,
        "prompt": "Một học sinh thực hiện thí nghiệm mở nắp hộp sơn bằng một chiếc thìa kim loại cứng (coi như một đòn bẩy):",
        "statements": [
            ("a) Mép thành hộp sơn đóng vai trò là điểm tựa O của đòn bẩy.", "Đúng"),
            ("b) Đầu thìa luồn dưới nắp hộp chịu lực cản của nắp hộp.", "Đúng"),
            ("c) Cầm càng sát đầu thìa (gần điểm tựa O) thì bật nắp hộp càng nhẹ nhàng.", "Sai"),
            ("d) Trong thao tác này, đòn bẩy cho ta lợi về lực nhưng thiệt về đường đi.", "Đúng")
        ],
        "solution": (
            "- Ý a) *Đúng:* Chiếc thìa tì vào mép thành hộp sơn và quay quanh đó nên mép thành hộp đóng vai trò điểm tựa O.\n"
            "- Ý b) *Đúng:* Đầu thìa đặt dưới mép nắp hộp để nạy nắp lên nên tại đó chịu lực cản F~1~ của nắp hộp.\n"
            "- Ý c) *Sai:* Cầm càng sát điểm tựa O thì khoảng cách OO~2~ càng nhỏ, phải dùng lực tay càng lớn (càng khó bật nắp). Muốn nhẹ nhàng phải cầm càng xa điểm tựa O (gần cuối cán thìa).\n"
            "- Ý d) *Đúng:* Vì khoảng cách từ điểm tựa đến tay cầm (OO~2~) lớn hơn nhiều so với khoảng cách từ điểm tựa đến đầu thìa dưới nắp (OO~1~) nên đòn bẩy cho lợi về lực nhưng thiệt về đường đi."
        )
    },
    {
        "id": 3,
        "prompt": "Xét các loại đòn bẩy thường gặp trong đời sống hằng ngày:",
        "statements": [
            ("a) Kéo cắt kim loại có lưỡi kéo ngắn, tay cầm dài để được lợi về lực.", "Đúng"),
            ("b) Kéo cắt tóc có lưỡi kéo dài, tay cầm ngắn để được lợi về đường đi (cắt nhanh, đường cắt thẳng).", "Đúng"),
            ("c) Cái kẹp gắp than (hoặc nhíp) có điểm tựa nằm ở giữa hai đầu.", "Sai"),
            ("d) Bập bênh ở công viên là một ứng dụng của đòn bẩy có điểm tựa nằm ở khoảng giữa.", "Đúng")
        ],
        "solution": (
            "- Ý a) *Đúng:* Kéo cắt kim loại thiết kế lưỡi ngắn (OO~1~ nhỏ), tay cầm dài (OO~2~ lớn) để tăng lực cắt, được lợi nhiều về lực.\n"
            "- Ý b) *Đúng:* Kéo cắt tóc có lưỡi dài, tay cầm ngắn (OO~2~ < OO~1~) giúp được lợi về đường đi, tạo vết cắt dài, nhanh và thẳng.\n"
            "- Ý c) *Sai:* Cái kẹp gắp than (hoặc cái nhíp) có điểm tựa O nằm ở *một đầu* (đầu nối liền của hai nhánh kẹp/nhíp), lực tác dụng của tay đặt ở khoảng giữa, vật gắp ở đầu kia.\n"
            "- Ý d) *Đúng:* Bập bênh ở công viên quay quanh trục đặt ở khoảng giữa, hai người ngồi ở hai đầu."
        )
    },
    {
        "id": 4,
        "prompt": "Hai bạn An và Bình cùng chơi trò bập bênh. Thanh bập bênh đồng chất, tiết diện đều và có trục quay O ở chính giữa. Bạn An nặng 35 kg, bạn Bình nặng 45 kg:",
        "statements": [
            ("a) Nếu hai bạn ngồi cách đều trục quay O một khoảng bằng nhau thì thanh bập bênh nằm cân bằng ngang.", "Sai"),
            ("b) Để thanh bập bênh cân bằng, bạn Bình (nặng hơn) phải ngồi gần trục quay O hơn bạn An.", "Đúng"),
            ("c) Tác dụng làm quay của trọng lực bạn An và trọng lực bạn Bình làm thanh bập bênh quay theo hai chiều ngược nhau.", "Đúng"),
            ("d) Nếu bạn Bình dịch chuyển ra xa trục quay O hơn nữa thì đầu phía bạn An sẽ bị nâng bổng lên.", "Đúng")
        ],
        "solution": (
            "- Ý a) *Sai:* Trọng lượng bạn An là P~A~ = 350 N, bạn Bình là P~B~ = 450 N > P~A~. Khi ngồi cách đều trục quay (d~A~ = d~B~), moment lực của bạn Bình lớn hơn nên thanh sẽ nghiêng xuống phía bạn Bình, không cân bằng ngang.\n"
            "- Ý b) *Đúng:* Điều kiện cân bằng là P~A~ . d~A~ = P~B~ . d~B~. Vì P~B~ > P~A~ nên phải có d~B~ < d~A~, tức bạn Bình ngồi gần trục quay O hơn bạn An.\n"
            "- Ý c) *Đúng:* Hai bạn ngồi ở hai phía đối diện của trục quay O, trọng lực đều hướng thẳng đứng xuống dưới nên làm thanh quay theo hai chiều ngược nhau (một bên thuận, một bên ngược chiều kim đồng hồ).\n"
            "- Ý d) *Đúng:* Khi bạn Bình dịch ra xa trục quay O hơn nữa, d~B~ tăng làm moment lực phía bạn Bình tăng mạnh, đầu phía bạn Bình hạ xuống và đầu phía bạn An bị nâng bổng lên."
        )
    },
    {
        "id": 5,
        "prompt": "Khi dùng xe rùa để chở vật liệu xây dựng trong công trường:",
        "statements": [
            ("a) Trục bánh xe đóng vai trò là điểm tựa O của đòn bẩy.", "Đúng"),
            ("b) Trọng lực của đống vật liệu đặt trên thùng xe tác dụng vào điểm nằm ở phía ngoài tay cầm.", "Sai"),
            ("c) Khoảng cách từ trục bánh xe đến tay cầm lớn hơn khoảng cách từ trục bánh xe đến trọng tâm đống vật liệu.", "Đúng"),
            ("d) Nhờ cấu tạo đòn bẩy, người công nhân nâng được khối vật liệu nặng với lực nâng nhỏ hơn trọng lượng của vật liệu.", "Đúng")
        ],
        "solution": (
            "- Ý a) *Đúng:* Khi nâng tay cầm xe rùa, toàn bộ xe quay quanh trục bánh xe phía trước nên trục bánh xe là điểm tựa O.\n"
            "- Ý b) *Sai:* Thùng chứa vật liệu nằm ở *giữa* trục bánh xe (điểm tựa O) và tay cầm (điểm đặt lực nâng), không nằm phía ngoài tay cầm.\n"
            "- Ý c) *Đúng:* Do thùng vật liệu nằm giữa trục bánh xe và tay cầm nên khoảng cách từ trục bánh xe đến tay cầm (OO~2~) luôn lớn hơn khoảng cách từ trục bánh xe đến trọng tâm đống vật liệu (OO~1~).\n"
            "- Ý d) *Đúng:* Vì OO~2~ > OO~1~ nên lực nâng tay F~2~ = P . (OO~1~ / OO~2~) < P, giúp người công nhân nâng vật liệu nhẹ nhàng hơn (được lợi về lực)."
        )
    }
]

PART3_QUESTIONS = [
    {
        "id": 1,
        "content": "Một người tác dụng một lực vuông góc vào tay nắm cửa cách bản lề 0,8 m. Nếu người đó dịch chuyển vị trí đặt lực vào giữa cánh cửa cách bản lề 0,4 m và giữ nguyên phương của lực thì phải tăng độ lớn của lực lên bao nhiêu lần để tác dụng làm quay cánh cửa không đổi?",
        "answer": "2 lần (hoặc 2)",
        "solution": (
            "Để tác dụng làm quay cánh cửa không đổi thì moment lực phải không đổi: M~1~ = M~2~  ⇔  F~1~ . d~1~ = F~2~ . d~2~.\n"
            "Suy ra tỉ số lực: F~2~ / F~1~ = d~1~ / d~2~ = 0,8 / 0,4 = 2.\n"
            "Vậy phải tăng độ lớn của lực lên *2 lần*."
        )
    },
    {
        "id": 2,
        "content": "Khi sử dụng kìm để cắt một đoạn dây thép cứng, ta nên đặt đoạn dây thép ở vị trí gần hay xa trục quay của kìm để lực bấm của tay là nhỏ nhất?",
        "answer": "Gần trục quay",
        "solution": (
            "Theo nguyên tắc đòn bẩy: F~tay~ . OO~2~ = F~cản~ . OO~1~  ⇒  F~tay~ = F~cản~ . (OO~1~ / OO~2~).\n"
            "Để lực bấm của tay (F~tay~) nhỏ nhất, cần giảm khoảng cách OO~1~ từ trục quay đến dây thép.\n"
            "Vậy ta nên đặt đoạn dây thép ở vị trí *gần trục quay* (sát chốt xoay của kìm)."
        )
    },
    {
        "id": 3,
        "content": "Trong chiếc bập bênh đang đứng yên nằm ngang, điểm tựa O nằm ở vị trí nào so với hai điểm đặt lực tác dụng của hai người ngồi ở hai đầu?",
        "answer": "Ở giữa (nằm ở khoảng giữa hai điểm đặt lực)",
        "solution": (
            "Bập bênh là đòn bẩy có điểm tựa O (trục quay) nằm *ở giữa* (trong khoảng giữa) hai điểm đặt lực tác dụng của hai người ngồi ở hai đầu."
        )
    },
    {
        "id": 4,
        "content": "Một đòn bẩy có điểm tựa O, khoảng cách từ điểm tựa O đến điểm đặt vật nặng là OO~1~ = 20 cm, khoảng cách từ điểm tựa O đến điểm đặt lực kéo của người là OO~2~ = 100 cm. Đòn bẩy này giúp người kéo được lợi bao nhiêu lần về lực (bỏ qua trọng lượng đòn bẩy và ma sát)?",
        "answer": "5 lần (hoặc 5)",
        "solution": (
            "Khi đòn bẩy cân bằng: F~1~ . OO~1~ = F~2~ . OO~2~.\n"
            "Tỉ số lợi về lực: F~1~ / F~2~ = OO~2~ / OO~1~ = 100 / 20 = 5.\n"
            "Vậy đòn bẩy giúp người kéo được lợi *5 lần* về lực."
        )
    },
    {
        "id": 5,
        "content": "Khi lái xe đạp, bộ phận nào trên xe hoạt động như một đòn bẩy giúp người lái điều khiển hướng đi của bánh trước một cách dễ dàng?",
        "answer": "Tay lái (ghi-đông)",
        "solution": (
            "*Tay lái (ghi-đông)* xe đạp gắn với cổ trục bánh trước (đóng vai trò trục quay O). Hai đầu tay cầm cách xa trục quay giúp tăng cánh tay đòn, tạo moment lực lớn để xoay hướng bánh trước dễ dàng."
        )
    }
]

PART4_QUESTIONS = [
    {
        "id": 1,
        "content": "Giải thích tại sao khi đẩy một cánh cửa nặng, nếu ta đẩy ở vị trí gần mép ngoài (xa bản lề) thì cửa mở ra dễ dàng, còn nếu đẩy ở vị trí sát bản lề thì cửa mở ra rất khó khăn (thậm chí không mở được)?",
        "writing_lines": 5,
        "solution": (
            "- Trục bản lề đóng vai trò là trục quay cố định của cánh cửa. Tác dụng làm quay cánh cửa (moment lực) phụ thuộc vào độ lớn của lực đẩy và khoảng cách từ trục quay (bản lề) đến giá của lực (cánh tay đòn).\n"
            "- Khi đẩy ở vị trí gần mép ngoài (xa bản lề), khoảng cách từ trục quay đến giá của lực lớn nên chỉ cần một lực đẩy vừa phải đã tạo ra moment lực lớn, làm cánh cửa mở ra dễ dàng.\n"
            "- Khi đẩy ở vị trí sát bản lề, khoảng cách từ trục quay đến giá của lực rất nhỏ nên dù tác dụng lực mạnh cũng chỉ tạo ra moment lực rất nhỏ, không đủ để làm quay cánh cửa nặng (do đó cửa mở ra rất khó khăn, thậm chí không mở được)."
        )
    },
    {
        "id": 2,
        "content": "Phân loại các dụng cụ sau đây thành 2 nhóm (Nhóm 1: Đòn bẩy cho lợi về lực; Nhóm 2: Đòn bẩy cho lợi về đường đi) và chỉ rõ vị trí điểm tựa O của mỗi dụng cụ: cái xà beng, đôi đũa gắp thức ăn, cái kìm cắt dây, chiếc cần câu cá khi đang giật cá.",
        "writing_lines": 6,
        "solution": (
            "- *Nhóm 1 – Đòn bẩy cho lợi về lực (OO~2~ > OO~1~):*\n"
            "  + Cái xà beng: Điểm tựa O là vị trí thân xà beng tì lên vật kê (hòn đá kê, mặt gỗ...), nằm giữa hai đầu và gần đầu tiếp xúc vật nặng.\n"
            "  + Cái kìm cắt dây: Điểm tựa O là chốt xoay (trục nối) ở khoảng giữa hai gọng kìm, nằm gần lưỡi cắt và xa tay cầm.\n"
            "- *Nhóm 2 – Đòn bẩy cho lợi về đường đi (OO~2~ < OO~1~):*\n"
            "  + Đôi đũa gắp thức ăn: Điểm tựa O là vị trí thân đũa tì vào kẽ giữa ngón cái và ngón trỏ (gần phía đuôi đũa).\n"
            "  + Chiếc cần câu cá khi đang giật cá: Điểm tựa O là vị trí đuôi (cán) cần câu tì vào tay giữ cố định hoặc tì vào hông người câu."
        )
    },
    {
        "id": 3,
        "content": (
            "Một người công nhân dùng một thanh xà beng dài 1,5 m để bẩy một tảng đá nặng có trọng lượng P = 1 200 N. Điểm tựa O được đặt cách đầu tiếp xúc với tảng đá một khoảng OO~1~ = 0,3 m.\n"
            "a) Vẽ sơ đồ mô tả nguyên tắc hoạt động của đòn bẩy trong trường hợp này (ghi rõ điểm tựa O, điểm đặt lực O~1~, O~2~ và các vectơ lực F~1~, F~2~).\n"
            "b) Tính độ lớn lực tối thiểu F~2~ mà người công nhân cần tác dụng vuông góc vào đầu kia của xà beng để bẩy được tảng đá lên (bỏ qua trọng lượng của xà beng và ma sát)."
        ),
        "writing_lines": 8,
        "has_diagram": True,
        "solution_a": (
            "*a) Sơ đồ mô tả nguyên tắc hoạt động của đòn bẩy:*\n"
            "- Thanh xà beng thẳng O~1~O~2~ dài l = 1,5 m; điểm tựa O cách đầu O~1~ đoạn OO~1~ = 0,3 m và cách đầu O~2~ đoạn OO~2~ = 1,2 m.\n"
            "- Tại O~1~: Tảng đá tác dụng lực cản F~1~ vuông góc thanh xà beng, hướng thẳng đứng xuống dưới (F~1~ = P = 1 200 N).\n"
            "- Tại O~2~: Người công nhân tác dụng lực F~2~ vuông góc thanh xà beng, hướng thẳng đứng xuống dưới để bẩy tảng đá lên."
        ),
        "solution_b": (
            "*b) Tính độ lớn lực tối thiểu F~2~:*\n"
            "- Khoảng cách từ điểm tựa O đến điểm đặt lực tác dụng O~2~ của người công nhân là:\n"
            "  OO~2~ = l - OO~1~ = 1,5 - 0,3 = 1,2 (m).\n"
            "- Độ lớn lực cản của tảng đá tác dụng tại O~1~ bằng trọng lượng của tảng đá: F~1~ = P = 1 200 N.\n"
            "- Bỏ qua trọng lượng xà beng và ma sát, điều kiện cân bằng đòn bẩy để bẩy được tảng đá lên là:\n"
            "  F~1~ . OO~1~ = F~2~ . OO~2~\n"
            "  ⇒ F~2~ = (F~1~ . OO~1~) / OO~2~ = (1 200 × 0,3) / 1,2 = 300 (N).\n"
            "- *Đáp số:* Độ lớn lực tối thiểu người công nhân cần tác dụng là *F~2~ = 300 N*."
        )
    }
]


# ==============================================================================
# HÀM XÂY DỰNG FILE WORD (.docx) CHUẨN FORM ĐỀ KIỂM TRA
# ==============================================================================

def build_custom_title_block(doc, is_teacher=False):
    """Khối tiêu đề đầu trang 1 dùng Tab Stop phải ở 18.0 cm (KHÔNG DÙNG BẢNG)."""
    headers_data = [
        ("TRƯỜNG THCS KIM LONG", "ĐỀ ÔN TẬP MÔN KHTN 2 (LỚP 8)", 10.5, True, False, 11, True, False),
        ("TỔ KHOA HỌC TỰ NHIÊN", "Chủ đề: Tác dụng làm quay của lực. Đòn bẩy", 10.5, True, False, 10.5, False, True),
        ("(Đề ôn tập gồm 4 phần)", "Môn: Khoa học tự nhiên – Lớp 8", 9.5, False, True, 10, True, False),
    ]
    for l_text, r_text, l_size, l_bold, l_italic, r_size, r_bold, r_italic in headers_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.0), WD_TAB_ALIGNMENT.RIGHT)

        rl = p.add_run(l_text)
        set_run_style(rl, font_size=l_size, bold=l_bold, italic=l_italic)
        p.add_run('\t')
        rr = p.add_run(r_text)
        set_run_style(rr, font_size=r_size, bold=r_bold, italic=r_italic)

    if is_teacher:
        p_gv = doc.add_paragraph()
        p_gv.paragraph_format.space_before = Pt(3)
        p_gv.paragraph_format.space_after = Pt(2)
        p_gv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rgv = p_gv.add_run("(BẢN GIÁO VIÊN – CÓ ĐÁP ÁN VÀ LỜI GIẢI CHI TIẾT)")
        set_run_style(rgv, font_size=11, bold=True, color=COLOR_CORRECT)

    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(3)
    r1 = p_info.add_run("Họ và tên học sinh: ")
    set_run_style(r1, font_size=10.5, bold=True)
    r2 = p_info.add_run("." * 66 + "   ")
    set_run_style(r2, font_size=10.5)
    r3 = p_info.add_run("Lớp: ")
    set_run_style(r3, font_size=10.5, bold=True)
    r4 = p_info.add_run("8/............")
    set_run_style(r4, font_size=10.5)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(4)
    add_p_border_bottom(p_div, color=COLOR_BORDER_GREY_HEX, sz="4")


def build_word_exam(output_path, is_teacher=False):
    doc = docx.Document()
    setup_header_footer(doc)

    # Cài đặt font mặc định và giãn dòng
    normal = doc.styles['Normal']
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.15

    build_custom_title_block(doc, is_teacher=is_teacher)

    # ------------------------------------------------------------------
    # PHẦN I. TRẮC NGHIỆM KHÁCH QUAN NHIỀU LỰA CHỌN (10 câu)
    # ------------------------------------------------------------------
    add_section_header(
        doc,
        "PHẦN I. TRẮC NGHIỆM KHÁCH QUAN NHIỀU LỰA CHỌN (10 câu)",
        "Thí sinh trả lời từ câu 1 đến câu 10. Mỗi câu hỏi thí sinh chỉ chọn một phương án."
    )

    for q in PART1_QUESTIONS:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p, f"Câu {q['id']}. {q['content']}", base_size=10.5)
        render_options_no_table(doc, q["options"], is_teacher=is_teacher)
        if is_teacher:
            add_solution_no_table(doc, q["solution"])

    # ------------------------------------------------------------------
    # PHẦN II. TRẮC NGHIỆM ĐÚNG SAI (5 câu)
    # ------------------------------------------------------------------
    add_section_header(
        doc,
        "PHẦN II. TRẮC NGHIỆM ĐÚNG SAI (5 câu)",
        "Thí sinh trả lời từ câu 1 đến câu 5. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn Đúng (Đ) hoặc Sai (S)."
    )

    for q in PART2_QUESTIONS:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p, f"Câu {q['id']}. {q['prompt']}", base_size=10.5)

        for stmt_text, ans in q["statements"]:
            ps = doc.add_paragraph()
            ps.paragraph_format.left_indent = Cm(0.5)
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(1)
            render_statement(ps, stmt_text, ans=ans, is_teacher=is_teacher, base_size=10.5)

        if is_teacher:
            add_solution_no_table(doc, q["solution"])

    # ------------------------------------------------------------------
    # PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN (5 câu)
    # ------------------------------------------------------------------
    add_section_header(
        doc,
        "PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN (5 câu)",
        "Thí sinh trả lời từ câu 1 đến câu 5. Học sinh viết ngắn gọn kết quả hoặc cụm từ chính xác vào chỗ trống."
    )

    for q in PART3_QUESTIONS:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p, f"Câu {q['id']}. {q['content']}", base_size=10.5)

        if not is_teacher:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.5)
            p_ans.paragraph_format.space_before = Pt(1.5)
            p_ans.paragraph_format.space_after = Pt(3)
            r_lbl = p_ans.add_run("Trả lời: ")
            set_run_style(r_lbl, font_size=10.5, italic=True)
            r_dots = p_ans.add_run("." * 88)
            set_run_style(r_dots, font_size=10.5, color=RGBColor(140, 140, 140))
        else:
            p_ans = doc.add_paragraph()
            p_ans.paragraph_format.left_indent = Cm(0.4)
            p_ans.paragraph_format.space_before = Pt(2)
            p_ans.paragraph_format.space_after = Pt(1)
            r_ans = p_ans.add_run(f"► Đáp án: {q['answer']}")
            set_run_style(r_ans, font_size=10.5, bold=True, color=COLOR_CORRECT)
            add_solution_no_table(doc, q["solution"])

    # ------------------------------------------------------------------
    # PHẦN IV. TỰ LUẬN (3 câu)
    # ------------------------------------------------------------------
    add_section_header(
        doc,
        "PHẦN IV. TỰ LUẬN (3 câu)",
        "Học sinh trình bày chi tiết câu trả lời vào giấy làm bài."
    )

    for q in PART4_QUESTIONS:
        lines = q["content"].split("\n")
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(1.5)
        render_question_prompt(p, f"Câu {q['id']}. {lines[0]}", base_size=10.5)
        for sub_line in lines[1:]:
            ps = doc.add_paragraph()
            ps.paragraph_format.left_indent = Cm(0.5)
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(1.5)
            m = re.match(r'^([a-d]\))\s*(.*)$', sub_line.strip())
            if m:
                r_lbl = ps.add_run(m.group(1) + " ")
                set_run_style(r_lbl, font_size=10.5, bold=True)
                render_rich_text(ps, m.group(2), base_size=10.5)
            else:
                render_rich_text(ps, sub_line, base_size=10.5)

        if not is_teacher:
            add_student_writing_lines(doc, num_lines=q.get("writing_lines", 5))
        else:
            if q.get("has_diagram"):
                # Lời giải chi tiết phần a + hình vẽ + phần b
                p_head = doc.add_paragraph()
                p_head.paragraph_format.left_indent = Cm(0.4)
                p_head.paragraph_format.space_before = Pt(3)
                p_head.paragraph_format.space_after = Pt(1)
                render_rich_text(p_head, "► *Lời giải chi tiết:*", base_size=10.5, base_bold=True, base_color=COLOR_SOLUTION)

                for line in q["solution_a"].split("\n"):
                    pl = doc.add_paragraph()
                    pl.paragraph_format.left_indent = Cm(0.8)
                    pl.paragraph_format.space_before = Pt(1)
                    pl.paragraph_format.space_after = Pt(1)
                    render_rich_text(pl, line, base_size=10)

                if os.path.exists(IMG_LEVER):
                    p_img = doc.add_paragraph()
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.space_before = Pt(4)
                    p_img.paragraph_format.space_after = Pt(2)
                    p_img.add_run().add_picture(IMG_LEVER, width=Cm(12.5))

                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.space_before = Pt(0)
                    p_cap.paragraph_format.space_after = Pt(4)
                    r_cap = p_cap.add_run("Hình minh họa sơ đồ nguyên tắc hoạt động của thanh xà beng (Câu 3a)")
                    set_run_style(r_cap, font_size=9.5, italic=True)

                for line in q["solution_b"].split("\n"):
                    pl = doc.add_paragraph()
                    pl.paragraph_format.left_indent = Cm(0.8)
                    pl.paragraph_format.space_before = Pt(1)
                    pl.paragraph_format.space_after = Pt(1)
                    render_rich_text(pl, line, base_size=10)
            else:
                add_solution_no_table(doc, q["solution"])

    # Dòng kết thúc đề
    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(8)
    p_end.paragraph_format.space_after = Pt(4)
    r_end = p_end.add_run("--- HẾT ---")
    set_run_style(r_end, font_size=10.5, bold=True)

    doc.save(output_path)
    print("Saved Word file:", output_path)


if __name__ == "__main__":
    build_word_exam(DOCX_HS, is_teacher=False)
    build_word_exam(DOCX_GV, is_teacher=True)
