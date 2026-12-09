# -*- coding: utf-8 -*-
"""
Dữ liệu chuẩn hóa (Kiến thức cần nhớ + Đề + Đáp án + Lời giải chi tiết) cho:
ĐỀ CƯƠNG ÔN TẬP CUỐI HỌC KỲ I NĂM HỌC 2026 – 2027
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 7 (ĐỦ BÀI 1 & 3 PHÂN MÔN)
- Bài 1: Phương pháp và kĩ năng học tập môn Khoa học tự nhiên
- Phân môn 1: KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (Hóa học)
- Phân môn 2: KHTN – NĂNG LƯỢNG (Vật lí)
- Phân môn 3: KHTN – VẬT SỐNG (Sinh học)

Quy ước inline: **đậm**, _nghiêng_, ~chỉ số dưới~, ^chỉ số trên^ (không lồng ** trong _, không dùng ~ đơn lẻ).
"""

INTRO_BAI1 = [
    "**Bài 1: Phương pháp và kĩ năng học tập môn Khoa học tự nhiên**",
    "Trình bày và vận dụng được một số phương pháp và kĩ năng trong học tập môn Khoa học tự nhiên:",
    "+ Phương pháp tìm hiểu tự nhiên.",
    "+ Thực hiện được các kĩ năng tiến trình: quan sát, phân loại, liên kết, đo, dự báo."
]

# ==============================================================================
# PHÂN MÔN 1: KHTN – CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)
# ==============================================================================
HOA_THEORY = [
    "**I. KIẾN THỨC CẦN NHỚ:** Bài 2 (Nguyên tử), Bài 3 (Nguyên tố hóa học), Bài 4 (Sơ lược về bảng tuần hoàn các nguyên tố hóa học)."
]

HOA_MCQ = [
    {
        "num": 1,
        "q": "Theo mô hình nguyên tử Rutherford – Bohr, lớp thứ hai chứa tối đa bao nhiêu electron?",
        "opts": ["A. 2", "B. 3", "C. 6", "D. 8"],
        "ans": "D",
        "sol": [
            "Theo mô hình nguyên tử Rutherford – Bohr, lớp electron thứ nhất (lớp K) chứa tối đa 2 electron; lớp electron thứ hai (lớp L) chứa tối đa **8 electron**. Chọn **D**."
        ]
    },
    {
        "num": 2,
        "q": "Loại hạt nào sau đây đặc trưng cho một nguyên tố hóa học?",
        "opts": ["A. Hạt neutron", "B. Hạt proton", "C. Hạt electron", "D. Hạt proton và neutron."],
        "ans": "B",
        "sol": [
            "Nguyên tố hóa học là tập hợp những nguyên tử cùng loại, có cùng số proton trong hạt nhân. Vì vậy, **hạt proton** là loại hạt đặc trưng cho một nguyên tố hóa học. Chọn **B**."
        ]
    },
    {
        "num": 3,
        "q": "Cho dãy các kí hiệu hóa học sau: O, na, P, FE, Cu, MG, Cl, aL. Dãy kí hiệu hóa học viết đúng:",
        "opts": ["A. na, P, FE, Cu.", "B. Cu, MG, Cl, aL", "C. O, P, Cu, Cl", "D. O, MG, Cl, aL"],
        "ans": "C",
        "sol": [
            "Quy tắc viết kí hiệu hóa học (IUPAC): chữ cái đầu tiên viết in hoa, chữ cái thứ hai (nếu có) viết in thường.",
            "Các kí hiệu viết đúng là: **O, P, Cu, Cl** (các kí hiệu sai: na → Na, FE → Fe, MG → Mg, aL → Al). Chọn **C**."
        ]
    },
    {
        "num": 4,
        "q": "Nguyên tắc sắp xếp các nguyên tố vào bảng tuần hoàn:\n(1) Các nguyên tố được sắp xếp theo chiều tăng dần điện tích hạt nhân nguyên tử.\n(2) Các nguyên tố có tính chất hóa học tương tự nhau được xếp thành một cột gọi là chu kì.\n(3) Các nguyên tố có cùng số lớp electron trong nguyên tử được xếp thành một hàng được gọi là chu kì.\n(4) Các nguyên tố được sắp xếp theo chiều tăng dần của khối lượng nguyên tử.\nSố nguyên tắc đúng là:",
        "opts": ["A. 2", "B. 3", "C. 4", "D. 5"],
        "ans": "A",
        "sol": [
            "- (1) **Đúng**.",
            "- (2) **Sai**: các nguyên tố có tính chất hóa học tương tự nhau xếp thành một cột gọi là **nhóm** (không phải chu kì).",
            "- (3) **Đúng**.",
            "- (4) **Sai**: sắp xếp theo chiều tăng dần **điện tích hạt nhân** (không phải khối lượng nguyên tử).",
            "Vậy có **2** nguyên tắc đúng là (1) và (3). Chọn **A**."
        ]
    },
    {
        "num": 5,
        "q": "Cho các phát biểu sau:\n(1) Tất cả các nguyên tố nhóm IA đều là kim loại kiềm.\n(2) Mở đầu chu kì là kim loại kiềm và kết thúc là một khí trơ.\n(3) Số thứ tự chu kì bằng số lớp electron.\n(4) Tất cả các nguyên tử của nguyên tố khí trơ đều có 8 hạt electron ở lớp ngoài cùng.\n(5) Các nguyên tử của nguyên tố phi kim đều có 5, 6, 7 electron ở lớp ngoài cùng.\nSố phát biểu đúng:",
        "opts": ["A. 4", "B. 1", "C. 3", "D. 2"],
        "ans": "B",
        "sol": [
            "- (1) **Sai**: Hydrogen (H) thuộc nhóm IA nhưng là phi kim.",
            "- (2) **Sai**: Chu kì 1 mở đầu bằng nguyên tố phi kim Hydrogen (H), không phải kim loại kiềm.",
            "- (3) **Đúng**: Số thứ tự của chu kì bằng số lớp electron trong nguyên tử.",
            "- (4) **Sai**: Khí hiếm Helium (He) chỉ có 2 electron ở lớp ngoài cùng.",
            "- (5) **Sai**: Một số phi kim như H có 1e, C và Si có 4e ở lớp ngoài cùng.",
            "Vậy chỉ có **1** phát biểu đúng là (3). Chọn **B**."
        ]
    },
    {
        "num": 6,
        "q": "Nguyên tố Aluminium có 13 hạt proton trong nguyên tử. Vị trí của Aluminium trong bảng tuần hoàn các nguyên tố hóa học:",
        "opts": [
            "A. Nhóm IA, Chu kì 3",
            "B. Nhóm IIA, Chu kì 2",
            "C. Nhóm IIIA, Chu kì 3",
            "D. Nhóm IVA, Chu kì 2"
        ],
        "ans": "C",
        "sol": [
            "Nguyên tử Aluminium (Al) có 13 proton ⇒ có 13 electron ở vỏ nguyên tử, phân bố vào **3 lớp** (lớp 1: 2e, lớp 2: 8e, lớp 3: 3e).",
            "Suy ra Al thuộc **Chu kì 3, Nhóm IIIA** (ô số 13). Chọn **C**."
        ]
    },
    {
        "num": 7,
        "q": "Cho dãy các kí hiệu hóa học sau: O, Na, P, Be, Cl. Thứ tự tên của các nguyên tố lần lượt là?",
        "opts": [
            "A. Oxygen, sodium, phosphorus, beryllium, calcium.",
            "B. Oxygen, potassium, phosphorus, beryllium, chlorine.",
            "C. Oxygen, sodium, phosphorus, beryllium, chlorine.",
            "D. Oxygen, potassium, phosphorus, beryllium, calcium."
        ],
        "ans": "C",
        "sol": [
            "O: Oxygen; Na: Sodium; P: Phosphorus; Be: Beryllium; Cl: Chlorine (lưu ý K mới là Potassium, Ca là Calcium). Chọn **C**."
        ]
    },
    {
        "num": 8,
        "q": "Dãy chỉ gồm toàn kim loại:",
        "opts": [
            "A. Fe, N, C, S.",
            "B. Mg, K, Cu, B.",
            "C. Fe, Na, Ca, Cu.",
            "D. Cu, He, Mg, C."
        ],
        "ans": "C",
        "sol": [
            "Dãy **Fe, Na, Ca, Cu** chỉ gồm toàn các nguyên tố kim loại (A có N, C, S là phi kim; B có B là phi kim/á kim; D có He là khí hiếm, C là phi kim). Chọn **C**."
        ]
    },
    {
        "num": 9,
        "q": "Cho nguyên tử magnesium có 12 proton trong hạt nhân. Phát biểu nào sau đây **không đúng**?",
        "opts": [
            "A. Magnesium có 12 electron ở lớp vỏ nguyên tử.",
            "B. Nguyên tử magnesium có 3 lớp electron.",
            "C. Magnesium có số đơn vị điện tích hạt nhân là 12.",
            "D. Trong nguyên tử magnesium có 12 hạt mang điện."
        ],
        "ans": "D",
        "sol": [
            "Nguyên tử magnesium (Mg) trung hòa điện có 12 proton (mang điện dương) và 12 electron (mang điện âm).",
            "⇒ Tổng số hạt mang điện trong nguyên tử là 12 + 12 = **24 hạt** (không phải 12 hạt). Vậy phát biểu **D** không đúng. Chọn **D**."
        ]
    },
    {
        "num": 10,
        "q": "Nguyên tố M có số hiệu nguyên tử là 19, chu kì 4, nhóm IA trong bảng tuần hoàn các nguyên tố hóa học. Phát biểu nào sau đây đúng?",
        "opts": [
            "A. Điện tích hạt nhân +19, 4 lớp electron, lớp ngoài cùng có 1 electron, kim loại mạnh.",
            "B. Điện tích hạt nhân +19, 1 lớp electron, lớp ngoài cùng có 4 electron, kim loại mạnh.",
            "C. Điện tích hạt nhân +19, 4 lớp electron, lớp ngoài cùng có 4 electron, kim loại yếu.",
            "D. Điện tích hạt nhân +19, 4 lớp electron, lớp ngoài cùng có 1 electron, kim loại yếu."
        ],
        "ans": "A",
        "sol": [
            "Nguyên tố M là Potassium (K): Z = 19 ⇒ điện tích hạt nhân +19 (19+); chu kì 4 ⇒ có 4 lớp electron (2/8/8/1); nhóm IA ⇒ lớp ngoài cùng có 1 electron, là **kim loại kiềm rất mạnh**. Chọn **A**."
        ]
    }
]

HOA_TF = [
    {
        "num": 1,
        "q": "Cho thông tin về hai nguyên tử X (có 11 proton, 12 neutron) và Y (có 11 proton, 13 neutron) thuộc các nguyên tố hóa học trong Bảng tuần hoàn:",
        "items": [
            ("a) Nguyên tử X và nguyên tử Y đều thuộc cùng một nguyên tố hóa học vì có cùng số hạt proton (p = 11).", "Đúng"),
            ("b) Số hạt electron ở vỏ nguyên tử của Y là 13 electron.", "Sai"),
            ("c) Kí hiệu hóa học theo chuẩn quốc tế IUPAC của nguyên tố chứa các nguyên tử X và Y là Na (Sodium).", "Đúng"),
            ("d) Khối lượng nguyên tử X xấp xỉ bằng 23 amu và khối lượng nguyên tử Y xấp xỉ bằng 24 amu.", "Đúng")
        ],
        "sol": [
            "- **a) Đúng:** X và Y đều có 11 proton trong hạt nhân nên thuộc cùng một nguyên tố hóa học.",
            "- **b) Sai:** Nguyên tử trung hòa về điện nên số electron bằng số proton: e = p = **11 electron** (không phải 13).",
            "- **c) Đúng:** Nguyên tố có số hiệu nguyên tử Z = 11 là Sodium, kí hiệu hóa học là **Na**.",
            "- **d) Đúng:** Khối lượng nguyên tử xấp xỉ tổng số hạt proton và neutron (tính theo amu): m~X~ ≈ 11 + 12 = **23 amu**; m~Y~ ≈ 11 + 13 = **24 amu**."
        ]
    },
    {
        "num": 2,
        "q": "Cho nguyên tố Aluminium (Al, ô số 13, chu kì 3, nhóm IIIA) và nguyên tố Chlorine (Cl, ô số 17, chu kì 3, nhóm VIIA) trong Bảng tuần hoàn:",
        "items": [
            ("a) Điện tích hạt nhân của nguyên tử Aluminium là +13 và của nguyên tử Chlorine là +17.", "Đúng"),
            ("b) Nguyên tử Aluminium và nguyên tử Chlorine được xếp vào cùng một hàng (chu kì 3) vì nguyên tử của chúng đều có 3 lớp electron.", "Đúng"),
            ("c) Nguyên tử Aluminium có 3 electron ở lớp ngoài cùng (thuộc loại nguyên tố kim loại), còn nguyên tử Chlorine có 7 electron ở lớp ngoài cùng (thuộc loại nguyên tố phi kim).", "Đúng"),
            ("d) Các nguyên tố hóa học nằm trong cùng một chu kì đều có tính chất hóa học tương tự nhau.", "Sai")
        ],
        "sol": [
            "- **a) Đúng:** Số thứ tự ô = số hiệu nguyên tử Z ⇒ điện tích hạt nhân của Al là +13, của Cl là +17.",
            "- **b) Đúng:** Al (2/8/3) và Cl (2/8/7) đều có 3 lớp electron nên cùng nằm ở hàng ngang thứ 3 (chu kì 3).",
            "- **c) Đúng:** Al ở nhóm IIIA có 3e lớp ngoài cùng (kim loại); Cl ở nhóm VIIA có 7e lớp ngoài cùng (phi kim).",
            "- **d) Sai:** Các nguyên tố nằm trong cùng một **nhóm** mới có tính chất hóa học tương tự nhau; trong cùng một chu kì tính chất biến đổi dần từ kim loại sang phi kim rồi kết thúc bằng khí hiếm."
        ]
    }
]

HOA_SHORT = [
    {
        "num": 1,
        "q": "Nguyên tử của nguyên tố X có tổng số hạt cơ bản (proton, neutron, electron) là 34 hạt. Trong đó, số hạt mang điện (proton và electron) nhiều hơn số hạt không mang điện (neutron) là 10 hạt. Số hạt proton trong hạt nhân nguyên tử X bằng bao nhiêu?",
        "ans": "11",
        "sol": [
            "Gọi số proton, neutron, electron lần lượt là p, n, e. Vì nguyên tử trung hòa điện nên p = e.",
            "Theo đề bài ta có hệ phương trình:",
            "+ Tổng số hạt: 2p + n = 34   (1)",
            "+ Số hạt mang điện nhiều hơn hạt không mang điện: 2p - n = 10   (2)",
            "Cộng (1) và (2): 4p = 44 ⇒ **p = 11** (và n = 12, nguyên tố Sodium – Na). Đáp án: **11**."
        ]
    },
    {
        "num": 2,
        "q": "Trong các cách viết kí hiệu hóa học sau: CA, cL, NA, Al, Fe, mg, K, O, cu. Có bao nhiêu kí hiệu hóa học được viết ĐÚNG theo quy ước quốc tế (IUPAC)?",
        "ans": "4",
        "sol": [
            "Có **4** kí hiệu hóa học viết đúng quy ước là: **Al, Fe, K, O**.",
            "(Các kí hiệu sai: CA → Ca; cL → Cl; NA → Na; mg → Mg; cu → Cu). Đáp án: **4**."
        ]
    },
    {
        "num": 3,
        "q": "Nguyên tố Potassium (K) có số hiệu nguyên tử Z = 19. Lớp vỏ nguyên tử Potassium có 19 electron phân bố trên 4 lớp electron lần lượt là: lớp thứ nhất có 2e, lớp thứ hai có 8e, lớp thứ ba có 8e, lớp thứ tư có 1e. Nguyên tố Potassium nằm ở chu kì mấy và nhóm mấy trong Bảng tuần hoàn?",
        "ans": "Chu kì 4, nhóm IA",
        "sol": [
            "Nguyên tử K có **4 lớp electron** ⇒ thuộc **chu kì 4**.",
            "Lớp ngoài cùng có **1 electron** ⇒ thuộc **nhóm IA**.",
            "Đáp án: **Chu kì 4, nhóm IA**."
        ]
    },
    {
        "num": 4,
        "q": "Cho danh sách các nguyên tố hóa học theo chiều tăng dần số hiệu nguyên tử Z: Na (Z = 11), Mg (Z = 12), Al (Z = 13), Si (Z = 14), P (Z = 15), S (Z = 16), Cl (Z = 17), Ar (Z = 18). Trong dãy trên có bao nhiêu nguyên tố thuộc loại KIM LOẠI?",
        "ans": "3",
        "sol": [
            "Trong chu kì 3 trên, các nguyên tố thuộc loại **kim loại** gồm: **Na, Mg, Al** (Si là phi kim/á kim; P, S, Cl là phi kim; Ar là khí hiếm).",
            "Vậy có **3** nguyên tố kim loại. Đáp án: **3**."
        ]
    }
]

HOA_ESSAY = [
    {
        "num": 1,
        "q": "Chu kì là gì? Nhóm là gì? Nguyên tắc sắp xếp các nguyên tố trong bảng tuần hoàn?",
        "lines": 6,
        "sol": [
            "- **Chu kì:** Là tập hợp các nguyên tố hóa học mà nguyên tử của chúng có **cùng số lớp electron**, được xếp thành một **hàng ngang** theo chiều điện tích hạt nhân tăng dần từ trái sang phải.",
            "- **Nhóm:** Là tập hợp các nguyên tố hóa học có **tính chất hóa học tương tự nhau**, được xếp thành một **cột dọc** theo chiều tăng dần điện tích hạt nhân từ trên xuống dưới.",
            "- **Nguyên tắc sắp xếp các nguyên tố trong bảng tuần hoàn:**",
            "  1. Các nguyên tố được sắp xếp theo chiều tăng dần của **điện tích hạt nhân** nguyên tử.",
            "  2. Các nguyên tố có **cùng số lớp electron** trong nguyên tử được xếp thành cùng một hàng (chu kì).",
            "  3. Các nguyên tố có **tính chất hóa học tương tự nhau** được xếp thành cùng một cột (nhóm)."
        ]
    },
    {
        "num": 2,
        "q": "Xác định vị trí các nguyên tố trong bảng tuần hoàn, cho biết tên và kí hiệu hóa học của nguyên tố:\na) Nguyên tử của nguyên tố A có 3 lớp electron, 5 electron ở lớp ngoài cùng.\nb) Nguyên tử của nguyên tố B có 19 hạt electron ở vỏ.",
        "lines": 6,
        "sol": [
            "**a) Nguyên tố A:**",
            "- Nguyên tử A có 3 lớp electron, lớp ngoài cùng có 5 electron ⇒ sự phân bố electron trên các lớp là: lớp 1 có 2e, lớp 2 có 8e, lớp 3 có 5e ⇒ Tổng số electron = 2 + 8 + 5 = 15 ⇒ Z = 15.",
            "- **Vị trí:** Ô số 15, chu kì 3, nhóm VA.",
            "- **Tên nguyên tố:** Phosphorus; **Kí hiệu hóa học:** P.",
            "**b) Nguyên tố B:**",
            "- Nguyên tử B có 19 electron (Z = 19) ⇒ phân bố trên **4 lớp** (2e, 8e, 8e, 1e).",
            "- **Vị trí:** Ô số 19, chu kì 4, nhóm IA.",
            "- **Tên nguyên tố:** Potassium; **Kí hiệu hóa học:** K."
        ]
    },
    {
        "num": 3,
        "q": "Quan sát ô nguyên tố sau và cho biết những thông tin về nguyên tố Calcium.",
        "img": "hoa_o_calcium.png",
        "img_w": 2.6,
        "lines": 5,
        "sol": [
            "Từ ô nguyên tố Calcium, ta biết được các thông tin sau:",
            "- **Số hiệu nguyên tử:** 20 (tức số thứ tự ô là 20; số proton = số electron = 20; điện tích hạt nhân = +20).",
            "- **Kí hiệu hóa học:** Ca.",
            "- **Tên nguyên tố:** Calcium.",
            "- **Khối lượng nguyên tử:** 40 amu."
        ]
    },
    {
        "num": 4,
        "q": "X và Y là hai nguyên tố trong cùng một chu kì và ở hai nhóm liên tiếp trong bảng tuần hoàn. Tổng số hạt proton trong hạt nhân của X và Y là 33. Tìm hai nguyên tố đó?",
        "lines": 6,
        "sol": [
            "Gọi số hạt proton của X và Y lần lượt là Z~X~ và Z~Y~ (giả sử Z~X~ < Z~Y~).",
            "Vì X và Y nằm trong cùng một chu kì và thuộc hai nhóm liên tiếp nhau nên chúng đứng liền kề nhau: Z~Y~ - Z~X~ = 1   (1).",
            "Theo đề bài, tổng số hạt proton của X và Y là 33: Z~X~ + Z~Y~ = 33   (2).",
            "Giải hệ (1) và (2): 2.Z~Y~ = 34 ⇒ **Z~Y~ = 17** và **Z~X~ = 16**.",
            "Tra bảng tuần hoàn:",
            "- Nguyên tố X (Z = 16): **Sulfur (S)** (chu kì 3, nhóm VIA).",
            "- Nguyên tố Y (Z = 17): **Chlorine (Cl)** (chu kì 3, nhóm VIIA) – thỏa mãn cùng chu kì và hai nhóm liên tiếp."
        ]
    }
]

# ==============================================================================
# PHÂN MÔN 2: KHTN – NĂNG LƯỢNG (VẬT LÍ)
# ==============================================================================
NL_THEORY = [
    "**I. KIẾN THỨC CẦN NHỚ:**",
    "1. Nêu ý nghĩa vật lí của tốc độ. Viết công thức tính tốc độ, nêu tên và đơn vị của các đại lượng có mặt trong công thức.",
    "2. Mô tả sơ lược cách đo tốc độ bằng đồng hồ bấm giây và cổng quang điện trong dụng cụ thực hành ở nhà trường; Thiết bị “bắn tốc độ” trong kiểm tra tốc độ các phương tiện giao thông.",
    "3. Nội dung bài 10: Đồ thị quãng đường – thời gian.",
    "4. Nội dung bài 11: Thảo luận ảnh hưởng của tốc độ trong an toàn giao thông."
]

NL_MCQ = [
    {
        "num": 1,
        "q": "Gọi s là quãng đường đi được, t là thời gian đi hết quãng đường đó, v là tốc độ chuyển động. Công thức nào sau đây dùng để tính tốc độ chuyển động?",
        "opts": ["A. v = s × t.", "B. v = s / t.", "C. s = v / t.", "D. t = v / s."],
        "ans": "B",
        "sol": ["Tốc độ bằng thương số giữa quãng đường đi được và thời gian đi hết quãng đường đó: **v = s / t**. Chọn **B**."]
    },
    {
        "num": 2,
        "q": "Đại lượng nào đặc trưng cho sự nhanh, chậm của chuyển động?",
        "opts": ["A. Quãng đường.", "B. Thời gian.", "C. Tốc độ.", "D. Nhiệt độ."],
        "ans": "C",
        "sol": ["**Tốc độ** là đại lượng vật lí đặc trưng cho mức độ nhanh hay chậm của chuyển động. Chọn **C**."]
    },
    {
        "num": 3,
        "q": "Đơn vị đo tốc độ là:",
        "opts": ["A. m.", "B. s/m.", "C. m/s.", "D. m.s."],
        "ans": "C",
        "sol": ["Đơn vị đo tốc độ chuẩn trong hệ SI là mét trên giây (**m/s**), ngoài ra thường dùng km/h. Chọn **C**."]
    },
    {
        "num": 4,
        "q": "Đồ thị quãng đường – thời gian là một đường thẳng nằm ngang song song với trục thời gian cho biết vật đang:",
        "opts": [
            "A. Chuyển động nhanh dần.",
            "B. Chuyển động thẳng đều.",
            "C. Đứng yên.",
            "D. Chuyển động chậm dần."
        ],
        "ans": "C",
        "sol": ["Khi đồ thị s – t là đường thẳng nằm ngang song song với trục thời gian Ot, thời gian tăng nhưng quãng đường không đổi ⇒ vật đang **đứng yên**. Chọn **C**."]
    },
    {
        "num": 5,
        "q": "Thiết bị “bắn tốc độ” thường được lực lượng cảnh sát giao thông sử dụng nhằm mục đích chính là:",
        "opts": [
            "A. Đo thời gian xe chạy hết một đoạn đường.",
            "B. Xác định trực tiếp tốc độ tức thời của xe đang lưu thông.",
            "C. Đo chiều dài của phương tiện giao thông.",
            "D. Chụp ảnh người điều khiển xe."
        ],
        "ans": "B",
        "sol": ["Thiết bị bắn tốc độ giúp lực lượng cảnh sát giao thông đo và xác định nhanh tốc độ của phương tiện đang lưu thông trên đường để kiểm soát và xử lí vi phạm tốc độ. Chọn **B**."]
    }
]

NL_SHORT = [
    {
        "num": 1,
        "q": "Cho đồ thị quãng đường – thời gian của một người đi xe đạp chuyển động trên đường thẳng được thể hiện trong hình bên.\nMột bạn học sinh đã đưa ra các nhận định sau:\na) Trong 2 giờ đầu tiên (đoạn O đến A), người đi xe đạp di chuyển được quãng đường là 24 km.\nb) Trong khoảng thời gian từ 2 giờ đến 3 giờ (đoạn AB), người đi xe đạp di chuyển với tốc độ 24 km/h.\nc) Quãng đường người đi xe đạp di chuyển được trong giai đoạn từ 3 giờ đến 5 giờ (đoạn BC) là 60 km.\nd) Tốc độ chuyển động của người đi xe đạp trên đoạn BC (từ 3h đến 5h) bé hơn tốc độ trên đoạn OA (từ 0h đến 2h).\nCó bao nhiêu nhận định là chính xác?",
        "img": "nl_tln_cau1_dothi.png",
        "img_w": 7.6,
        "ans": "1",
        "sol": [
            "- **a) Đúng:** Từ đồ thị, tại t = 2 h ta có s = 24 km ⇒ trong 2 giờ đầu người đó đi được 24 km.",
            "- **b) Sai:** Từ 2 h đến 3 h (đoạn AB), đồ thị nằm ngang (s không đổi = 24 km) ⇒ người đi xe đạp **đứng yên** (v = 0).",
            "- **c) Sai:** Quãng đường đi được trên đoạn BC là Δs = 60 - 24 = **36 km** (60 km là tổng quãng đường từ lúc xuất phát).",
            "- **d) Sai:** v~OA~ = 24 / 2 = **12 km/h**; v~BC~ = (60 - 24) / (5 - 3) = 36 / 2 = **18 km/h** ⇒ v~BC~ **lớn hơn** v~OA~.",
            "Vậy chỉ có **1** nhận định chính xác (là nhận định a). Đáp án: **1**."
        ]
    }
]

NL_ESSAY = [
    {
        "num": 1,
        "q": "Khi trời mưa to đường trơn trượt, tài xế lái xe nên thực hiện các thao tác nào để đảm bảo an toàn?",
        "lines": 5,
        "sol": [
            "Khi trời mưa to, đường trơn trượt, tầm nhìn hạn chế và lực ma sát giữa bánh xe với mặt đường giảm mạnh, tài xế cần:",
            "- **Chủ động giảm tốc độ**, không chạy vượt tốc độ tối đa cho phép.",
            "- **Tăng khoảng cách an toàn** với xe chạy liền trước để đủ quãng đường phanh khi có tình huống bất ngờ.",
            "- **Bật đèn chiếu sáng gần / đèn sương mù** và cần gạt nước để tăng tầm quan sát và giúp xe khác nhận diện dễ dàng.",
            "- **Không phanh gấp, không đánh lái hoặc chuyển làn đột ngột**, tránh đi vào vùng ngập sâu và luôn tập trung cao độ."
        ]
    },
    {
        "num": 2,
        "q": "Một học sinh đi xe đạp có đồ thị quãng đường – thời gian như hình bên. Dựa vào đồ thị, hãy trả lời các câu hỏi sau:\na) Sau 4 s, học sinh đi được quãng đường bao nhiêu m?\nb) Tính tốc độ chuyển động của học sinh?\nc) Học sinh đi quãng đường 45 m mất thời gian bao lâu?",
        "img": "nl_tl_bai2_dothi.png",
        "img_w": 7.0,
        "lines": 6,
        "sol": [
            "**a)** Từ đồ thị, tại thời điểm t = 4 s, gióng lên đường đồ thị rồi gióng sang trục Os ta được quãng đường **s = 20 m**.",
            "**b)** Vì đồ thị là đường thẳng đi qua gốc tọa độ nên học sinh chuyển động đều với tốc độ: v = s / t = 20 / 4 = **5 m/s** (hoặc 50 / 10 = 5 m/s).",
            "**c)** Thời gian để học sinh đi hết quãng đường 45 m là: t = s / v = 45 / 5 = **9 s**."
        ]
    },
    {
        "num": 3,
        "q": "Đồ thị quãng đường – thời gian của một ô tô chuyển động được biểu diễn như sau. Dựa vào đồ thị, hãy thực hiện các yêu cầu sau:\na) Xác định khoảng thời gian ô tô chuyển động và khoảng thời gian ô tô đứng yên.\nb) Tính tốc độ của ô tô trong từng giai đoạn chuyển động. Nhận xét về sự thay đổi tốc độ của ô tô.\nc) Nếu ô tô tiếp tục chuyển động với tốc độ ở giai đoạn cuối, hãy tính thời gian để ô tô đi thêm 80 km.",
        "img": "nl_tl_bai3_dothi.png",
        "img_w": 7.8,
        "lines": 7,
        "sol": [
            "**a) Thời gian chuyển động và đứng yên:**",
            "- Ô tô **chuyển động** trong 2 khoảng: từ 0 h đến 2 h (2 giờ) và từ 4 h đến 6 h (2 giờ) ⇒ Tổng thời gian chuyển động là **4 giờ**.",
            "- Ô tô **đứng yên** (đoạn đồ thị nằm ngang ở s = 40 km): từ 2 h đến 4 h ⇒ Thời gian đứng yên là **2 giờ**.",
            "**b) Tốc độ trong từng giai đoạn và nhận xét:**",
            "- Giai đoạn 1 (từ 0 h đến 2 h): v~1~ = 40 / 2 = **20 km/h**.",
            "- Giai đoạn 2 (từ 2 h đến 4 h): ô tô đứng yên, **v~2~ = 0 km/h**.",
            "- Giai đoạn 3 (từ 4 h đến 6 h): v~3~ = (120 - 40) / (6 - 4) = 80 / 2 = **40 km/h**.",
            "- **Nhận xét:** Sau khi dừng nghỉ 2 giờ, ở giai đoạn cuối ô tô chuyển động nhanh gấp đôi so với giai đoạn đầu (tốc độ tăng từ 20 km/h lên 40 km/h, biểu hiện bằng đoạn đồ thị dốc hơn).",
            "**c) Thời gian đi thêm 80 km với tốc độ giai đoạn cuối (v~3~ = 40 km/h):**",
            "- t = s / v~3~ = 80 / 40 = **2 giờ**."
        ]
    }
]

# ==============================================================================
# PHÂN MÔN 3: KHTN – VẬT SỐNG (SINH HỌC)
# ==============================================================================
VS_THEORY = [
    "**I. KIẾN THỨC CẦN NHỚ:**",
    "**1. Khái quát về trao đổi chất và chuyển hóa năng lượng**",
    "- Chuyển hóa năng lượng là sự biến đổi của năng lượng từ dạng này sang dạng khác.",
    "- Mối quan hệ: Trao đổi chất và chuyển hóa năng lượng luôn gắn liền với nhau.",
    "- Vai trò: Trao đổi chất và chuyển hóa năng lượng giúp sinh vật tồn tại, sinh trưởng, phát triển, sinh sản, cảm ứng và vận động.",
    "**2. Quang hợp ở thực vật**",
    "- Quang hợp là quá trình lá cây sử dụng nước và khí carbon dioxide nhờ năng lượng ánh sáng đã được diệp lục hấp thụ để tổng hợp chất hữu cơ và giải phóng khí oxygen.",
    "- Phương trình quang hợp (dạng chữ): Nước + Carbon dioxide → _(Ánh sáng, Diệp lục)_ → Glucose + Oxygen.",
    "**3. Một số yếu tố ảnh hưởng đến quang hợp**",
    "- Các yếu tố ảnh hưởng đến quang hợp: Ánh sáng, nước, khí carbon dioxide, nhiệt độ.",
    "- Ý nghĩa thực tiễn: Trồng và bảo vệ cây xanh giúp cung cấp thức ăn, khí oxygen, điều hòa khí hậu, giảm hiệu ứng nhà kính và bảo vệ môi trường...",
    "**4. Hô hấp tế bào**",
    "- Hô hấp tế bào là quá trình phân giải các chất hữu cơ tạo thành nước và carbon dioxide, đồng thời giải phóng ra năng lượng cung cấp cho các hoạt động sống của tế bào và cơ thể.",
    "- Mối quan hệ: Quá trình tổng hợp và phân giải chất hữu cơ có biểu hiện trái ngược nhau nhưng phụ thuộc lẫn nhau.",
    "**5. Một số yếu tố ảnh hưởng đến hô hấp tế bào**",
    "- Các yếu tố ảnh hưởng: Nhiệt độ, nước, nồng độ khí oxygen, nồng độ khí carbon dioxide.",
    "- Ứng dụng thực tiễn (bảo quản nông sản): Xem SGK.",
    "**6. Trao đổi khí ở sinh vật**",
    "- _Trao đổi khí ở thực vật:_ Thực vật trao đổi khí với môi trường chủ yếu qua khí khổng ở lá cây. Cấu tạo khí khổng gồm 2 tế bào hình hạt đậu áp sát nhau, thành trong dày, thành ngoài mỏng tạo nên lỗ khí. Chức năng: trao đổi khí (CO~2~, O~2~) và thoát hơi nước (Quang hợp: CO~2~ vào, O~2~ ra; Hô hấp: O~2~ vào, CO~2~ ra).",
    "- _Trao đổi khí ở động vật:_ Diễn ra qua cơ quan trao đổi khí như da (giun đất), hệ thống ống khí (châu chấu), mang (cá, tôm), phổi (người).",
    "**7. Vai trò của nước và chất dinh dưỡng đối với sinh vật**",
    "- Vai trò của nước: Thành phần chủ yếu cấu tạo nên tế bào và cơ thể; dung môi hòa tan và vận chuyển các chất; nguyên liệu và môi trường cho các phản ứng chuyển hóa; điều hòa nhiệt độ cơ thể...",
    "- Vai trò của chất dinh dưỡng: Cung cấp nguyên liệu cấu tạo nên tế bào, mô, cơ quan và cung cấp năng lượng cho mọi hoạt động sống của cơ thể sinh vật.",
    "**8. Trao đổi nước và chất dinh dưỡng ở thực vật**",
    "- Ở đa số thực vật, sự hấp thụ nước và chất khoáng diễn ra chủ yếu ở các tế bào lông hút ở rễ; sau đó vận chuyển theo mạch gỗ lên các bộ phận khác của cây (dòng đi lên).",
    "- _Vai trò thoát hơi nước ở lá:_ Tạo động lực đầu trên của dòng đi lên giúp vận chuyển nước và chất khoáng; khí khổng mở rộng cho khí CO~2~ đi vào quang hợp và giải phóng O~2~; mang theo nhiệt lượng giúp hạ nhiệt độ của lá vào ngày nắng nóng.",
    "**9. Trao đổi nước và chất dinh dưỡng ở động vật**",
    "- _Nguy cơ khi thiếu hoặc thừa dinh dưỡng:_ Nếu thiếu hụt hoặc hấp thụ quá nhiều một số chất dinh dưỡng đều khiến cơ thể không hoạt động bình thường, gây ra những hậu quả không tốt cho sức khỏe.",
    "- _Vệ sinh ăn uống:_ Tác nhân gây hại như vi khuẩn, nấm trong thức ăn ôi thiu gây ngộ độc thực phẩm; thói quen ăn vội vàng, nhai không kĩ, ăn không đúng giờ, khẩu phần không hợp lí làm giảm hiệu quả tiêu hóa và hấp thụ. → Cần có chế độ dinh dưỡng hợp lí, đảm bảo vệ sinh."
]

VS_MCQ = [
    {
        "num": 1,
        "q": "Vai trò nào sau đây **không phải** của quá trình trao đổi chất và chuyển hóa năng lượng đối với cơ thể sinh vật?",
        "opts": [
            "A. Giúp cơ thể tồn tại, sinh trưởng và phát triển.",
            "B. Cung cấp năng lượng cho các hoạt động vận động và cảm ứng.",
            "C. Cung cấp nguyên liệu xây dựng tế bào phục vụ sinh sản.",
            "D. Giúp sinh vật không cần lấy chất dinh dưỡng từ môi trường mà vẫn sống được."
        ],
        "ans": "D",
        "sol": ["Mọi sinh vật đều phải thường xuyên lấy chất dinh dưỡng và năng lượng từ môi trường mới có thể tồn tại. Phát biểu **D** sai. Chọn **D**."]
    },
    {
        "num": 2,
        "q": "Nguyên liệu của quá trình quang hợp ở thực vật gồm:",
        "opts": [
            "A. glucose và khí oxygen.",
            "B. nước và khí carbon dioxide.",
            "C. khí oxygen và nước.",
            "D. glucose và khí carbon dioxide."
        ],
        "ans": "B",
        "sol": ["Quang hợp sử dụng nguyên liệu là **nước và khí carbon dioxide** dưới tác dụng của ánh sáng và diệp lục để tổng hợp glucose và khí oxygen. Chọn **B**."]
    },
    {
        "num": 3,
        "q": "Yếu tố nào sau đây **không phải** là yếu tố ảnh hưởng đến quá trình quang hợp?",
        "opts": ["A. Nước.", "B. Nhiệt độ.", "C. Khí oxygen.", "D. Khí carbon dioxide."],
        "ans": "C",
        "sol": ["Các yếu tố môi trường chính ảnh hưởng đến quang hợp là ánh sáng, nước, khí carbon dioxide và nhiệt độ. **Khí oxygen** là sản phẩm của quang hợp (ảnh hưởng đến hô hấp tế bào). Chọn **C**."]
    },
    {
        "num": 4,
        "q": "Vì sao quá trình tổng hợp và phân giải chất hữu cơ lại có mối quan hệ phụ thuộc lẫn nhau?",
        "opts": [
            "A. Vì sản phẩm của quá trình tổng hợp là nguyên liệu cho quá trình phân giải và ngược lại.",
            "B. Vì cả hai quá trình này đều diễn ra tại cùng một vị trí duy nhất ở trên lá cây.",
            "C. Vì quá trình tổng hợp chỉ xảy ra vào ban ngày còn quá trình phân giải chỉ xảy ra vào ban đêm.",
            "D. Vì cả hai quá trình đều có mục đích chung là giải phóng năng lượng nhiệt ra môi trường."
        ],
        "ans": "A",
        "sol": ["Quang hợp tổng hợp chất hữu cơ (glucose) và O~2~ làm nguyên liệu cho hô hấp tế bào; ngược lại hô hấp tế bào phân giải chất hữu cơ tạo ra CO~2~, H~2~O và năng lượng cung cấp lại cho quá trình tổng hợp. Chọn **A**."]
    },
    {
        "num": 5,
        "q": "Chức năng chính của khí khổng ở lá cây là:",
        "opts": [
            "A. hút nước và muối khoáng từ đất lên thân cây.",
            "B. trao đổi khí với môi trường và thoát hơi nước.",
            "C. vận chuyển chất hữu cơ đi nuôi toàn bộ cơ thể cây.",
            "D. tổng hợp chất diệp lục để hấp thụ ánh sáng."
        ],
        "ans": "B",
        "sol": ["Khí khổng là nơi trực tiếp thực hiện quá trình **trao đổi khí (CO~2~, O~2~) với môi trường và thoát hơi nước** của lá cây. Chọn **B**."]
    },
    {
        "num": 6,
        "q": "Khi di chuyển cây đi trồng ở nơi khác, người làm vườn thường tỉa bớt một phần cành và lá nhằm mục đích gì?",
        "opts": [
            "A. Giúp cây nhẹ hơn để dễ dàng vận chuyển đi xa.",
            "B. Giảm diện tích thoát hơi nước ở lá, tránh cho cây bị mất nước quá nhiều khi bộ rễ mới trồng chưa ổn định.",
            "C. Kích thích cây ra nhiều hoa và quả ngay sau khi trồng.",
            "D. Hạn chế sâu bệnh tấn công vào phần ngọn của cây."
        ],
        "ans": "B",
        "sol": ["Khi đánh cây đi trồng, nhiều lông hút ở rễ bị đứt gãy làm giảm mạnh khả năng hút nước. Tỉa bớt cành lá giúp **giảm diện tích thoát hơi nước**, giữ cân bằng nước giúp cây không bị héo chết. Chọn **B**."]
    },
    {
        "num": 7,
        "q": "Biện pháp nào sau đây giúp bảo vệ hệ tiêu hóa và phòng tránh các bệnh về đường tiêu hóa hiệu quả nhất?",
        "opts": [
            "A. Ăn thật nhanh để tiết kiệm thời gian và uống nhiều nước ngọt có gas trong bữa ăn.",
            "B. Ăn chín, uống sôi, ăn chậm nhai kĩ, ăn đúng giờ và đảm bảo vệ sinh an toàn thực phẩm.",
            "C. Thường xuyên ăn đồ ăn tái, sống để giữ nguyên vẹn các chất dinh dưỡng.",
            "D. Vận động thể thao cường độ mạnh ngay sau khi vừa ăn no."
        ],
        "ans": "B",
        "sol": ["Ăn chín, uống sôi, ăn chậm nhai kĩ, ăn đúng giờ và giữ vệ sinh an toàn thực phẩm giúp hệ tiêu hóa hoạt động hiệu quả và ngăn ngừa vi khuẩn, kí sinh trùng gây bệnh. Chọn **B**."]
    }
]

VS_TF = [
    {
        "num": 1,
        "q": "Trong các phát biểu sau đây, phát biểu nào đúng, phát biểu nào sai?",
        "items": [
            ("a) Cường độ hô hấp tế bào chịu ảnh hưởng bởi các yếu tố môi trường như nhiệt độ, nước, nồng độ khí oxygen và nồng độ khí carbon dioxide.", "Đúng"),
            ("b) Trong quá trình quang hợp, khí carbon dioxide (CO~2~) từ môi trường ngoài khuếch tán qua khí khổng vào bên trong lá.", "Đúng"),
            ("c) Trong cả hai quá trình quang hợp và hô hấp, khí O~2~ luôn di chuyển theo một chiều duy nhất là từ bên trong lá khuếch tán ra môi trường ngoài.", "Sai"),
            ("d) Chất dinh dưỡng chỉ có vai trò cung cấp năng lượng cho cơ thể hoạt động chứ không tham gia cấu tạo nên tế bào và các cơ quan.", "Sai"),
            ("e) Trong nông nghiệp, để cây trồng sinh trưởng tốt và đạt năng suất cao, người nông dân cần bón phân hợp lí kết hợp với tưới nước đầy đủ.", "Đúng"),
            ("f) Bón phân hóa học với liều lượng càng cao và sát vào gốc cây sẽ giúp rễ cây hút được nhiều chất khoáng hơn, làm cây lớn nhanh vượt bậc.", "Sai")
        ],
        "sol": [
            "- **a) Đúng:** Nhiệt độ, hàm lượng nước, nồng độ O~2~ và CO~2~ là 4 yếu tố chính ảnh hưởng đến cường độ hô hấp tế bào.",
            "- **b) Đúng:** Trong quang hợp, khí CO~2~ khuếch tán từ không khí bên ngoài qua khe khí khổng vào tế bào lá.",
            "- **c) Sai:** Trong quang hợp O~2~ đi từ lá ra ngoài, nhưng trong **hô hấp** khí O~2~ đi từ **môi trường ngoài vào bên trong lá**.",
            "- **d) Sai:** Chất dinh dưỡng vừa cung cấp năng lượng vừa cung cấp **nguyên liệu cấu tạo nên tế bào, mô và các cơ quan**.",
            "- **e) Đúng:** Bón phân đúng liều lượng, đúng thời điểm kết hợp tưới nước đầy đủ giúp phân hòa tan và rễ hấp thụ tối ưu.",
            "- **f) Sai:** Bón phân hóa học quá đặc và sát gốc làm nồng độ dung dịch đất cao hơn dịch bào lông hút, gây cháy rễ, rễ không hút được nước khiến cây héo và chết."
        ]
    }
]

VS_SHORT = [
    {
        "num": 1,
        "q": "Khi tìm hiểu về vai trò của quá trình thoát hơi nước ở lá cây, một nhóm học sinh đưa ra các ý kiến sau:\n1. Tạo lực kéo đầu trên giúp vận chuyển nước và chất khoáng từ rễ lên các bộ phận phía trên của cây.\n2. Làm khí khổng đóng kín hoàn toàn để ngăn chặn sự xâm nhập của các loại khí độc vào lá.\n3. Giúp khí CO~2~ khuếch tán vào bên trong tế bào lá, cung cấp nguyên liệu cho quá trình quang hợp.\n4. Mang theo một lượng nhiệt nhất định giúp hạ nhiệt độ của lá vào những ngày nắng nóng.\n5. Thúc đẩy quá trình vận chuyển chất hữu cơ từ rễ đi ngược lên lá theo mạch gỗ.\nTheo em nhận định nào trên đây là đúng?",
        "ans": "1, 3, 4 (hoặc 134)",
        "sol": [
            "- **1. Đúng:** Thoát hơi nước tạo lực hút (động lực đầu trên) kéo dòng nước và muối khoáng từ rễ lên lá.",
            "- **2. Sai:** Khi thoát hơi nước, khí khổng **mở rộng** chứ không đóng kín.",
            "- **3. Đúng:** Khí khổng mở giúp khí CO~2~ khuếch tán vào trong lá phục vụ quang hợp.",
            "- **4. Đúng:** Hơi nước thoát ra mang theo nhiệt lượng giúp làm mát, hạ nhiệt độ bề mặt lá.",
            "- **5. Sai:** Mạch gỗ vận chuyển nước và muối khoáng (không phải chất hữu cơ); chất hữu cơ do lá tổng hợp vận chuyển chủ yếu theo **mạch rây**.",
            "Vậy các nhận định đúng là **1, 3, 4** (ghi liền: **134**)."
        ]
    }
]

VS_ESSAY = [
    {
        "num": 1,
        "q": "Đề xuất 4 biện pháp chăm sóc, bảo vệ cơ quan hô hấp của bản thân.",
        "lines": 5,
        "sol": [
            "Bốn biện pháp chăm sóc, bảo vệ cơ quan hô hấp:",
            "1. **Đeo khẩu trang** khi đi ra đường, đến nơi đông người hoặc môi trường nhiều khói bụi; giữ vệ sinh mũi họng (súc miệng nước muối sinh lí).",
            "2. **Trồng nhiều cây xanh**, giữ không gian sống và học tập sạch sẽ, thoáng khí; tránh xa khói thuốc lá và khí thải độc hại.",
            "3. **Thường xuyên tập thể dục, rèn luyện hít thở sâu** giúp tăng dung tích phổi và nâng cao sức đề kháng.",
            "4. **Giữ ấm cổ, ngực khi trời lạnh** và tiêm phòng đầy đủ các loại vắc-xin phòng bệnh đường hô hấp."
        ]
    },
    {
        "num": 2,
        "q": "Giải thích vì sao chúng ta nên ăn đa dạng các loại thức ăn mà không nên chỉ ăn một loại thức ăn dù loại thức ăn đó rất bổ dưỡng.",
        "lines": 5,
        "sol": [
            "- Cơ thể con người cần đầy đủ tất cả các nhóm chất dinh dưỡng thiết yếu (chất bột đường, chất đạm, chất béo, vitamin, chất khoáng và nước) với tỉ lệ cân đối để sinh trưởng, phát triển và duy trì mọi hoạt động sống.",
            "- **Không có một loại thực phẩm đơn lẻ nào** chứa đầy đủ tất cả các chất dinh dưỡng với tỉ lệ đáp ứng trọn vẹn nhu cầu của cơ thể.",
            "- Nếu chỉ ăn một loại thức ăn kéo dài, cơ thể sẽ rơi vào tình trạng **thừa một số chất nhưng lại thiếu hụt nghiêm trọng các chất dinh dưỡng khác**, dẫn tới suy dinh dưỡng, rối loạn chuyển hóa và suy giảm miễn dịch.",
            "- Vì vậy, ăn đa dạng và cân đối nhiều loại thực phẩm giúp cung cấp đủ chất dinh dưỡng và nâng cao sức khỏe toàn diện."
        ]
    },
    {
        "num": 3,
        "q": "Đề xuất một số biện pháp bảo vệ hệ tiêu hóa khỏe mạnh.",
        "lines": 5,
        "sol": [
            "Một số biện pháp bảo vệ hệ tiêu hóa khỏe mạnh:",
            "1. **Đảm bảo vệ sinh an toàn thực phẩm:** Ăn chín, uống sôi, rửa sạch rau quả, không ăn thực phẩm ôi thiu hay không rõ nguồn gốc; rửa tay bằng xà phòng trước khi ăn và sau khi đi vệ sinh.",
            "2. **Xây dựng thói quen ăn uống khoa học:** Ăn đúng giờ, đủ bữa (không bỏ bữa sáng), ăn chậm nhai kĩ, không vừa ăn vừa xem điện thoại hay chạy nhảy ngay sau khi ăn no.",
            "3. **Khẩu phần ăn cân đối, giàu chất xơ:** Bổ sung đủ rau xanh, trái cây tươi, uống đủ 1,5 – 2 lít nước/ngày; hạn chế đồ ăn nhanh, thực phẩm quá cay nóng, nhiều dầu mỡ và nước ngọt có gas.",
            "4. **Vệ sinh răng miệng sạch sẽ** sau khi ăn và **tẩy giun định kì** (6 tháng/lần) theo hướng dẫn y tế."
        ]
    }
]
