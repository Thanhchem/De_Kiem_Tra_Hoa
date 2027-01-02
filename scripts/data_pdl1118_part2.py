# -*- coding: utf-8 -*-
"""Dữ liệu Phần III và Phần IV - Đề Hóa 11 THPT Phan Đăng Lưu - Mã đề 1118."""

import os

IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_ck1_hoa11_phandangluu_1118"

P3_QUESTIONS = [
    {
        "num": 1,
        "prompt": "Cho các chất sau: HCl, HF, NH~4~Cl, KOH, NaNO~3~, Fe(OH)~2~. Có bao nhiêu chất là chất điện li mạnh?",
        "ans": "4",
        "sol": [
            "Xét khả năng điện li của từng chất trong nước:",
            "– Chất điện li mạnh gồm: acid mạnh (HCl), base mạnh (KOH) và các muối tan (NH~4~Cl, NaNO~3~) → có *4* chất.",
            "– HF là acid yếu (chất điện li yếu); Fe(OH)~2~ là base không tan trong nước (không phải chất điện li mạnh).",
            "Vậy số chất điện li mạnh là !4!.",
        ],
    },
    {
        "num": 2,
        "prompt": (
            "Cho khoảng 30 mL hỗn hợp tinh dầu lẫn nước vào phễu chiết 60 mL, thêm tiếp khoảng 15 mL hexane. "
            "Đậy nắp phễu chiết, lắc đều rồi để phễu chiết lên giá, mở nắp phễu chiết rồi đậy lại ngay. "
            "Sau khi để yên khoảng 5 phút, mở nắp phễu chiết rồi mở khóa phễu chiết. Khi toàn bộ lớp chất lỏng phía dưới "
            "(lớp nước) chảy xuống bình hứng thì khóa phễu chiết và thu lấy lớp chất lỏng ở phía trên.\n"
            "Cho các phát biểu sau:\n"
            "(1) Dung dịch chảy xuống bình có chứa hexane.\n"
            "(2) Lớp chất lỏng phía trên chứa tinh dầu và hexane.\n"
            "(3) Lớp chất lỏng phía trên chỉ chứa tinh dầu.\n"
            "(4) Phương pháp đã sử dụng để tách các chất trong hỗn hợp là phương pháp chiết.\n"
            "Sắp xếp các phát biểu đúng theo số thứ tự tăng dần."
        ),
        "ans": "24",
        "sol": [
            "– (1) Sai: Hexane không tan trong nước và nhẹ hơn nước nên nổi ở lớp trên; dung dịch chảy xuống bình hứng là lớp nước ở phía dưới, không chứa hexane.",
            "– (2) Đúng: Tinh dầu tan tốt trong dung môi hữu cơ không phân cực là hexane, nhẹ hơn nước nên lớp chất lỏng phía trên chứa tinh dầu và hexane.",
            "– (3) Sai: Lớp chất lỏng phía trên chứa cả tinh dầu hòa tan trong dung môi hexane (cần chưng cất để tách riêng hexane nếu muốn thu tinh dầu nguyên chất).",
            "– (4) Đúng: Thí nghiệm dùng phễu chiết và dung môi hexane để tách tinh dầu ra khỏi hỗn hợp lỏng lẫn nước là phương pháp chiết lỏng – lỏng.",
            "Sắp xếp các phát biểu đúng theo thứ tự tăng dần: !24!.",
        ],
    },
    {
        "num": 3,
        "prompt": "Cho các hợp chất: C~6~H~6~, CCl~4~, NaHCO~3~, C~2~H~4~, CH~4~, CH~3~OH, HCOOH, CH~3~CHO. Có bao nhiêu hợp chất thuộc loại hydrocarbon trong các hợp chất trên?",
        "ans": "3",
        "sol": [
            "Hydrocarbon là hợp chất hữu cơ mà phân tử chỉ gồm hai nguyên tố carbon (C) và hydrogen (H).",
            "– Các hydrocarbon trong dãy gồm: C~6~H~6~, C~2~H~4~, CH~4~ → có *3* chất.",
            "– NaHCO~3~ là hợp chất vô cơ; CCl~4~, CH~3~OH, HCOOH, CH~3~CHO là các dẫn xuất của hydrocarbon.",
            "Vậy có !3! hợp chất thuộc loại hydrocarbon.",
        ],
    },
    {
        "num": 4,
        "prompt": "Cho hợp chất hữu cơ X có công thức khung phân tử như sau:",
        "img": os.path.join(IMG_DIR, "cau4_p3_khung_phan_tu_X.png"),
        "img_w": 3.4,
        "prompt_after": "Trong công thức phân tử của X, nguyên tố C (carbon) chiếm a % về khối lượng. Xác định giá trị của a? *(kết quả làm tròn đến hàng phần mười)*",
        "ans": "60,0",
        "sol": [
            "Từ công thức khung phân tử của X (gồm 1 đầu mút và 2 đỉnh gấp khúc gắn nhóm –OH), xác định được X có 3 nguyên tử C:",
            "– Công thức cấu tạo thu gọn của X: CH~3~–CH~2~–CH~2~–OH (propan-1-ol).",
            "– Công thức phân tử của X: C~3~H~8~O → M~X~ = 3 × 12 + 8 × 1 + 16 = 60 (g/mol).",
            "– Phần trăm khối lượng của nguyên tố carbon trong X:",
            "   a = %m~C~ = (3 × 12 / 60) × 100% = (36 / 60) × 100% = 60,0%.",
            "Vậy giá trị của a là !60,0! (hoặc 60).",
        ],
    },
]

P4_QUESTIONS = [
    {
        "num": 1,
        "score": "1,0 điểm",
        "prompt": "Những chất nào trong các chất sau đây *bị oxi hóa* bởi H~2~SO~4~ đặc, nóng: Cu, Fe(OH)~3~, Fe(OH)~2~, S, Ca(OH)~2~? Viết phương trình phản ứng xảy ra.",
        "lines": 5,
        "sol": [
            "Các chất *bị oxi hóa* bởi dung dịch H~2~SO~4~ đặc, nóng là: !Cu, Fe(OH)~2~, S!.",
            "(Fe(OH)~3~ và Ca(OH)~2~ chỉ xảy ra phản ứng trao đổi acid – base, không có sự thay đổi số oxi hóa).",
            "Các phương trình hóa học xảy ra (có đun nóng t°):",
            "1) Cu + 2H~2~SO~4~ (đặc) → CuSO~4~ + SO~2~↑ + 2H~2~O   (t°)",
            "2) 2Fe(OH)~2~ + 4H~2~SO~4~ (đặc) → Fe~2~(SO~4~)~3~ + SO~2~↑ + 6H~2~O   (t°)",
            "3) S + 2H~2~SO~4~ (đặc) → 3SO~2~↑ + 2H~2~O   (t°)",
        ],
    },
    {
        "num": 2,
        "score": "1,0 điểm",
        "prompt": "Viết công thức cấu tạo (đầy đủ và thu gọn) của hợp chất hữu cơ có công thức phân tử là C~4~H~10~.",
        "lines": 6,
        "sol": [
            "Hợp chất C~4~H~10~ có *2 đồng phân cấu tạo*:",
            "– *Công thức cấu tạo thu gọn:*",
            "   (1) CH~3~–CH~2~–CH~2~–CH~3~   (butane)",
            "   (2) CH~3~–CH(CH~3~)–CH~3~   (isobutane hay 2-methylpropane)",
            "– *Công thức cấu tạo đầy đủ:*",
        ],
        "sol_img": os.path.join(IMG_DIR, "cau2_p4_ctct_c4h10.png"),
        "sol_img_w": 13.5,
    },
    {
        "num": 3,
        "score": "1,0 điểm",
        "prompt": (
            "Acetone là một hợp chất hữu cơ dùng để làm sạch dụng cụ trong phòng thí nghiệm, tẩy rửa sơn móng tay "
            "và là chất đầu của quá trình tổng hợp hữu cơ. Kết quả phân tích nguyên tố của acetone như sau: "
            "62,07% C, 27,59% O về khối lượng, còn lại là hydrogen. Phân tử khối của acetone được xác định thông qua "
            "phổ khối lượng với peak ion phân tử có giá trị m/z lớn nhất."
        ),
        "sub_items": [
            "*a.* Hãy lập công thức phân tử của acetone.",
            "*b.* Phổ hồng ngoại (IR) của acetone có một tín hiệu hấp thụ rộng ở vùng số sóng 1700 – 1725 cm^-1^. Điều này chứng tỏ trong phân tử acetone có nhóm chức nào?",
            "_Biết NTK của H(1), C(12), O(16)_",
        ],
        "img": os.path.join(IMG_DIR, "cau3_p4_pho_ms_acetone.png"),
        "img_w": 11.2,
        "lines": 7,
        "sol": [
            "*a) Lập công thức phân tử của acetone:*",
            "– Phần trăm khối lượng của hydrogen: %m~H~ = 100% − 62,07% − 27,59% = 10,34%.",
            "– Dựa vào phổ khối lượng (MS) của acetone, peak ion phân tử [M^+^] có giá trị m/z lớn nhất là 58 ⇒ M~acetone~ = 58 (g/mol).",
            "– Đặt công thức phân tử của acetone là C~x~H~y~O~z~, ta có:",
            "   x = (62,07 × 58) / (12 × 100) ≈ 3,00 ⇒ x = 3",
            "   y = (10,34 × 58) / (1 × 100) ≈ 6,00 ⇒ y = 6",
            "   z = (27,59 × 58) / (16 × 100) ≈ 1,00 ⇒ z = 1",
            "– Vậy công thức phân tử của acetone là !C~3~H~6~O!.",
            "*b) Xác định nhóm chức từ phổ hồng ngoại (IR):*",
            "– Tín hiệu hấp thụ mạnh ở vùng số sóng 1700 – 1725 cm^-1^ đặc trưng cho dao động hóa trị của liên kết C=O (nhóm carbonyl).",
            "– Điều này chứng tỏ trong phân tử acetone có !nhóm chức carbonyl (C=O), cụ thể là nhóm chức ketone (–CO–)! (công thức cấu tạo: CH~3~–CO–CH~3~).",
        ],
    },
]
