# -*- coding: utf-8 -*-
"""
DỮ LIỆU TRỌN BỘ HƯỚNG DẪN ÔN TẬP CUỐI KÌ I – MÔN: KHOA HỌC TỰ NHIÊN LỚP 8
UBND PHƯỜNG KIM LONG – TRƯỜNG THCS KIM LONG
Bao gồm đầy đủ 3 phân môn:
- KHTN 1 (Hóa học): Lý thuyết (Bài 1–7), 12 TNKQ, 3 Đúng–Sai, 3 Trả lời ngắn, 4 Tự luận
- KHTN 2 (Vật lí): 7 TNKQ (Câu 1–7), 4 Trả lời ngắn/Tính toán (Câu 8–11), 2 Tự luận (Câu 12–13)
- KHTN 3 (Sinh học): 7 TNKQ, 2 Đúng–Sai, 5 Trả lời ngắn, 4 Tự luận
Tổng cộng: 53 câu hỏi kèm đáp án và lời giải chi tiết 100%.

Quy ước định dạng inline:
  **text** : in đậm
  _text_   : in nghiêng
  ~text~   : chỉ số dưới (subscript)
  ^text^   : chỉ số trên (superscript)
"""

IMG_CO_LE = r"c:\Antigravity_Thanh\San_Pham\images_khtn8_ck1_kimlong\cau12_co_le_bu_long.png"

# ==============================================================================
# KHTN 1 – PHÂN MÔN HÓA HỌC
# ==============================================================================

KHTN1_THEORY = [
    "Bài 1. Sử dụng một số hoá chất, thiết bị cơ bản trong phòng thí nghiệm.",
    "Bài 2. Phản ứng hoá học.",
    "Bài 3. Mol và tỉ khối chất khí.",
    "Bài 4. Dung dịch và nồng độ.",
    "Bài 5. Định luật bảo toàn khối lượng và phương trình hoá học.",
    "Bài 6. Tính theo phương trình hoá học.",
    "Bài 7. Tốc độ phản ứng và chất xúc tác.",
]

KHTN1_MCQ = [
    {
        "num": 1,
        "q": "Cho các quá trình sau, quá trình xảy ra biến đổi hoá học là:",
        "opts": [
            "A. Đốt cháy cồn trong đĩa.",
            "B. Hơ nóng chiếc thìa inox.",
            "C. Hoà tan muối ăn vào nước.",
            "D. Nước hoa trong lọ mở nắp bị bay hơi.",
        ],
        "ans": "A",
        "sol": [
            "Đốt cháy cồn trong đĩa xảy ra phản ứng cháy giữa cồn (ethanol) và khí oxygen, tạo thành chất mới là khí carbon dioxide (CO~2~) và hơi nước (H~2~O) → đây là **biến đổi hoá học**.",
            "Các quá trình hơ nóng thìa inox, hoà tan muối ăn vào nước, nước hoa bay hơi chỉ thay đổi nhiệt độ hoặc trạng thái/hình dạng, không tạo thành chất mới → là **biến đổi vật lí**.",
        ],
    },
    {
        "num": 2,
        "q": "Cho hai quá trình sau:\n(1) Đun nước đá nóng chảy thành nước lỏng.\n(2) Nung thuốc tím rắn chuyển thành bột màu đen và có khí không màu thoát ra.\nKết luận đúng là:",
        "opts": [
            "A. (1) và (2) đều là biến đổi vật lí.",
            "B. (1) và (2) đều là biến đổi hoá học.",
            "C. (1) là biến đổi vật lí, (2) là biến đổi hoá học.",
            "D. (1) là biến đổi hoá học, (2) là biến đổi vật lí.",
        ],
        "ans": "C",
        "sol": [
            "(1) Nước đá nóng chảy thành nước lỏng chỉ thay đổi trạng thái (rắn → lỏng), vẫn là chất H~2~O, không tạo chất mới → **biến đổi vật lí**.",
            "(2) Nung thuốc tím (KMnO~4~) bị nhiệt phân tạo chất mới (chất rắn màu đen MnO~2~, K~2~MnO~4~ và khí không màu O~2~) → **biến đổi hoá học**.",
        ],
    },
    {
        "num": 3,
        "q": "Quá trình nào sau đây chỉ xảy ra biến đổi vật lí:",
        "opts": [
            "A. Đốt cháy củi trong bếp.",
            "B. Thắp sáng bóng đèn dây tóc.",
            "C. Đốt sợi dây đồng trên lửa đèn cồn.",
            "D. Để sợi dây thép ngoài không khí ẩm bị gỉ.",
        ],
        "ans": "B",
        "sol": [
            "Thắp sáng bóng đèn dây tóc chỉ làm dây tóc kim loại nóng sáng (chuyển hoá điện năng thành nhiệt năng và quang năng), không tạo thành chất mới → **chỉ xảy ra biến đổi vật lí**.",
            "Đốt củi (tạo CO~2~, H~2~O, tro), đốt dây đồng (tạo CuO màu đen), dây thép bị gỉ (tạo gỉ sắt màu nâu đỏ) đều có tạo thành chất mới → biến đổi hoá học.",
        ],
    },
    {
        "num": 4,
        "q": "Nung nóng đá vôi (calcium carbonate) thu được vôi sống (calcium oxide) và khí carbon dioxide. Chất đầu của phản ứng là:",
        "opts": [
            "A. Không khí.",
            "B. Calcium oxide.",
            "C. Carbon dioxide.",
            "D. Calcium carbonate.",
        ],
        "ans": "D",
        "sol": [
            "Sơ đồ phản ứng: Calcium carbonate (đá vôi) → Calcium oxide (vôi sống) + Carbon dioxide.",
            "Chất đầu (chất tham gia phản ứng) là **calcium carbonate** (CaCO~3~). Calcium oxide (CaO) và carbon dioxide (CO~2~) là sản phẩm.",
        ],
    },
    {
        "num": 5,
        "q": "Trong công nghiệp, người ta sản xuất ammonia từ phản ứng tổng hợp giữa nitrogen và hydrogen, có xúc tác bột sắt (iron). Sản phẩm của phản ứng là:",
        "opts": [
            "A. Ammonia.",
            "B. Nitrogen.",
            "C. Hydrogen.",
            "D. Iron.",
        ],
        "ans": "A",
        "sol": [
            "Phương trình hoá học: N~2~ + 3H~2~ → 2NH~3~ (điều kiện: t^o^, p, xúc tác bột sắt).",
            "Chất tham gia (chất đầu) là nitrogen và hydrogen; bột sắt (iron) là chất xúc tác; **sản phẩm của phản ứng là ammonia (NH~3~)**.",
        ],
    },
    {
        "num": 6,
        "q": "Khi tăng nhiệt độ thì tốc độ của phản ứng sẽ:",
        "opts": [
            "A. biến đổi ít",
            "B. tăng",
            "C. giảm",
            "D. không đổi",
        ],
        "ans": "B",
        "sol": [
            "Khi tăng nhiệt độ, các phân tử/nguyên tử chuyển động nhanh hơn, số lần va chạm hiệu quả giữa các hạt chất tham gia tăng lên nên **tốc độ phản ứng tăng**.",
        ],
    },
    {
        "num": 7,
        "q": "Mol là gì?",
        "opts": [
            "A. Là khối lượng ban đầu của chất đó",
            "B. Là khối lượng sau khi tham gia phản ứng hóa học",
            "C. Bằng 6.10^23^",
            "D. Là lượng chất có chứa N~A~ (6,022.10^23^) nguyên tử hoặc phân tử chất đó",
        ],
        "ans": "D",
        "sol": [
            "Theo định nghĩa trong SGK KHTN 8: **Mol** là lượng chất có chứa N~A~ (6,022 × 10^23^) nguyên tử hoặc phân tử của chất đó.",
        ],
    },
    {
        "num": 8,
        "q": "Thể tích mol là:",
        "opts": [
            "A. Là thể tích của chất lỏng",
            "B. Thể tích chiếm bởi N~A~ phân tử của chất khí đó",
            "C. Thể tích của 1 nguyên tử nào đó.",
            "D. Thể tích của 1 mol chất lỏng",
        ],
        "ans": "B",
        "sol": [
            "**Thể tích mol của chất khí** là thể tích chiếm bởi N~A~ phân tử (tức 1 mol) của chất khí đó. Ở điều kiện chuẩn (25 °C, 1 bar), 1 mol của bất kì chất khí nào đều chiếm thể tích bằng 24,79 lít.",
        ],
    },
    {
        "num": 9,
        "q": "Cho sơ đồ phản ứng: Fe~3~O~4~ + ?HCl → 2FeCl~3~ + FeCl~2~ + 4H~2~O\nCần điền hệ số nào sau đây để hoàn thành PTHH của phản ứng trên?",
        "opts": [
            "A. 8.",
            "B. 6.",
            "C. 5.",
            "D. 4.",
        ],
        "ans": "A",
        "sol": [
            "Đếm số nguyên tử ở vế phải: có 4 × 2 = 8 nguyên tử H và 2 × 3 + 2 = 8 nguyên tử Cl.",
            "Do đó hệ số cần điền trước HCl là **8**: Fe~3~O~4~ + **8**HCl → 2FeCl~3~ + FeCl~2~ + 4H~2~O.",
        ],
    },
    {
        "num": 10,
        "q": "Hãy sắp xếp các phản ứng sau theo chiều tăng dần tốc độ của phản ứng:\n(1) Phản ứng than cháy trong không khí\n(2) Phản ứng gỉ sắt\n(3) Phản ứng nổ của pháo hoa.",
        "opts": [
            "A. 1, 2, 3",
            "B. 3, 2, 1",
            "C. 2, 1, 3",
            "D. 3, 1, 2",
        ],
        "ans": "C",
        "sol": [
            "Phản ứng gỉ sắt (2) xảy ra rất chậm (nhiều ngày, tháng) < phản ứng than cháy trong không khí (1) (vài phút, giờ) < phản ứng nổ của pháo hoa (3) (tức thời, trong tích tắc).",
            "Thứ tự tăng dần tốc độ phản ứng là: **(2), (1), (3)** → chọn **C**.",
        ],
    },
    {
        "num": 11,
        "q": "Cho phương trình hóa học: N~2~ + 3H~2~ → 2NH~3~\nTỉ lệ mol của các chất N~2~ : H~2~ : NH~3~ lần lượt là:",
        "opts": [
            "A. 1:2:3.",
            "B. 1:3:2.",
            "C. 2:1:3.",
            "D. 2:3:1.",
        ],
        "ans": "B",
        "sol": [
            "Tỉ lệ số mol các chất tham gia và sản phẩm đúng bằng tỉ lệ hệ số cân bằng của chúng trong phương trình hoá học: n~N2~ : n~H2~ : n~NH3~ = **1 : 3 : 2**.",
        ],
    },
    {
        "num": 12,
        "q": "Chất xúc tác là chất:",
        "opts": [
            "A. làm tăng tốc độ của phản ứng",
            "B. làm tăng tốc độ của phản ứng nhưng không bị thay đổi sau phản ứng.",
            "C. làm tăng tốc độ của phản ứng và bị thay đổi sau phản ứng.",
            "D. làm tăng tốc độ của phản ứng và bị thay đổi sau phản ứng.",
        ],
        "ans": "B",
        "sol": [
            "Chất xúc tác là chất **làm tăng tốc độ phản ứng nhưng không bị thay đổi (về khối lượng và tính chất hoá học) sau phản ứng** → chọn **B**.",
            "_(Lưu ý: Trong đề gốc phương án C và D in trùng nhau; đáp án đúng là B.)_",
        ],
    },
]

KHTN1_TF = [
    {
        "num": 13,
        "q": "Một học sinh thực hiện phản ứng giữa 10 gam CaCO~3~ với 100 mL dung dịch HCl 1M ở điều kiện thường (25 °C).",
        "items": [
            ("a) Nếu nghiền nhỏ 10 gam CaCO~3~ trước khi cho vào acid thì tốc độ phản ứng sẽ tăng.", "Đúng"),
            ("b) Nếu thay 100 mL dung dịch HCl 1M bằng 100 mL dung dịch HCl 2M thì tốc độ phản ứng sẽ tăng.", "Đúng"),
            ("c) Nếu ngâm bình phản ứng vào chậu nước đá lạnh thì tốc độ thoát khí CO~2~ sẽ giảm xuống.", "Đúng"),
            ("d) Nếu dùng 200 mL dung dịch HCl 1M (cùng nồng độ 1M) thì tốc độ phản ứng ban đầu tăng gấp đôi.", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Nghiền nhỏ CaCO~3~ làm tăng diện tích bề mặt tiếp xúc của chất rắn với dung dịch acid nên tốc độ phản ứng tăng.",
            "b) **Đúng**: Tăng nồng độ dung dịch HCl từ 1M lên 2M làm tăng mật độ hạt chất phản ứng nên tốc độ phản ứng tăng.",
            "c) **Đúng**: Ngâm vào chậu nước đá làm giảm nhiệt độ phản ứng nên tốc độ thoát khí CO~2~ giảm.",
            "d) **Sai**: Dùng 200 mL dung dịch HCl 1M chỉ làm tăng thể tích (số mol HCl) chứ không làm tăng nồng độ dung dịch HCl (vẫn là 1M), nên tốc độ phản ứng ban đầu không đổi.",
        ],
    },
    {
        "num": 14,
        "q": "Xét các phát biểu sau về tốc độ phản ứng và các yếu tố ảnh hưởng đến tốc độ phản ứng:",
        "items": [
            ("a) Khi tăng nhiệt độ thì tốc độ của hầu hết phản ứng sẽ tăng.", "Đúng"),
            ("b) Chất xúc tác đã được sử dụng để làm tăng tốc độ phản ứng khi rắc men vào tinh bột đã được nấu chín (cơm, ngô, khoai, sắn) để ủ rượu.", "Đúng"),
            ("c) Các lỗ nhỏ trên viên than tổ ong có tác dụng làm tăng nhiệt độ khi than cháy.", "Sai"),
            ("d) Một chất xúc tác có thể là chất xúc tác cho tất cả các phản ứng.", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Tăng nhiệt độ làm tăng tốc độ chuyển động của các hạt và số va chạm hiệu quả, nên hầu hết các phản ứng xảy ra nhanh hơn.",
            "b) **Đúng**: Men rượu chứa các enzyme đóng vai trò chất xúc tác sinh học thúc đẩy quá trình chuyển hoá tinh bột thành đường và rượu.",
            "c) **Sai**: Các lỗ nhỏ trên viên than tổ ong có tác dụng làm **tăng diện tích bề mặt tiếp xúc** giữa than với khí oxygen trong không khí (không phải để tăng nhiệt độ ban đầu).",
            "d) **Sai**: Chất xúc tác có tính chọn lọc cao; mỗi chất xúc tác chỉ làm tăng tốc độ cho một hoặc một số phản ứng nhất định.",
        ],
    },
    {
        "num": 15,
        "q": "Dẫn 3,7185 lít khí CO~2~ (ở điều kiện chuẩn 25 °C, 1 bar) sục vào dung dịch nước vôi trong Ca(OH)~2~ dư: CO~2~ + Ca(OH)~2~ → CaCO~3~↓ + H~2~O.",
        "items": [
            ("a) Số mol khí CO~2~ đã phản ứng là 0,15 mol.", "Đúng"),
            ("b) Khối lượng kết tủa CaCO~3~ (M = 100 g/mol) thu được là 15 gam.", "Đúng"),
            ("c) Số mol Ca(OH)~2~ đã tham gia phản ứng là 0,3 mol.", "Sai"),
            ("d) Nếu chỉ thu được 10 gam kết tủa CaCO~3~ thì lượng CO~2~ đã phản ứng là 2,479 lít (đkc).", "Đúng"),
        ],
        "sol": [
            "a) **Đúng**: n~CO2~ = V / 24,79 = 3,7185 / 24,79 = 0,15 (mol).",
            "b) **Đúng**: Theo PTHH, n~CaCO3~ = n~CO2~ = 0,15 mol ⇒ m~CaCO3~ = 0,15 × 100 = 15 (gam).",
            "c) **Sai**: Theo tỉ lệ mol trong PTHH, n~Ca(OH)2~ = n~CO2~ = 0,15 mol (không phải 0,3 mol).",
            "d) **Đúng**: Khi m~CaCO3~ = 10 gam ⇒ n~CaCO3~ = 10 / 100 = 0,1 mol ⇒ n~CO2~ = 0,1 mol ⇒ V~CO2~ = 0,1 × 24,79 = 2,479 (lít).",
        ],
    },
]

KHTN1_SHORT = [
    {
        "num": 16,
        "q": "Cho các phản ứng hóa học sau:\n1. Phản ứng than cháy trong không khí\n2. Phản ứng gỉ sắt\n3. Phản ứng nổ của khí gas.\n4. Phản ứng nổ của pháo hoa\n5. Phản ứng lên men rau, củ thành dưa chua\n6. Nến cháy\nTrong các phản ứng trên, có ..... phản ứng xảy ra nhanh và có ..... phản ứng xảy ra chậm.",
        "ans": "4 và 2",
        "sol": [
            "• **4 phản ứng xảy ra nhanh**: (1) than cháy trong không khí, (3) nổ của khí gas, (4) nổ của pháo hoa, (6) nến cháy.",
            "• **2 phản ứng xảy ra chậm**: (2) gỉ sắt, (5) lên men rau, củ thành dưa chua.",
            "→ Điền vào chỗ trống lần lượt: **4** và **2**.",
        ],
    },
    {
        "num": 17,
        "q": "Trong một thí nghiệm ở phòng thí nghiệm, người ta đốt cháy hoàn toàn 4,8 g Mg trong khí oxygen thu được 8,0 g MgO. Khối lượng khí oxygen đã tham gia phản ứng là ......... gam _(làm tròn đến 1 chữ số thập phân sau dấu phẩy)_.",
        "ans": "3,2",
        "sol": [
            "Phương trình chữ: Magnesium + Oxygen → Magnesium oxide.",
            "Áp dụng Định luật bảo toàn khối lượng: m~Mg~ + m~O2~ = m~MgO~.",
            "⇒ m~O2~ = m~MgO~ – m~Mg~ = 8,0 – 4,8 = **3,2 (gam)**.",
        ],
    },
    {
        "num": 18,
        "q": "Trong sản xuất vật liệu xây dựng, người ta nung đá vôi (thành phần chính là calcium carbonate (CaCO~3~)) để tạo calcium oxide (CaO) và giải phóng khí carbon dioxide (CO~2~). Giả sử nung hoàn toàn 25,0 g calcium carbonate, thu được 14,0 g calcium oxide. Khối lượng khí carbon dioxide thoát ra là ......... gam _(làm tròn đến 1 chữ số thập phân sau dấu phẩy)_.",
        "ans": "11,0",
        "sol": [
            "Sơ đồ phản ứng: CaCO~3~ → CaO + CO~2~↑ (t^o^).",
            "Áp dụng Định luật bảo toàn khối lượng: m~CaCO3~ = m~CaO~ + m~CO2~.",
            "⇒ m~CO2~ = m~CaCO3~ – m~CaO~ = 25,0 – 14,0 = **11,0 (gam)**.",
        ],
    },
]

KHTN1_ESSAY = [
    {
        "num": 19,
        "q": "Lập phương trình hóa học và cho biết ý nghĩa của các phương trình hóa học sau đây:\n(1) Phosphorus tác dụng với khí oxygen (O~2~) tạo thành phosphorus(V) oxide (P~2~O~5~).\n(2) Khí nitrogen và khí hydrogen tác dụng với nhau tạo thành khí ammonia (NH~3~).\n(3) Cho một thanh nhôm (aluminium) tác dụng với dung dịch hydrochloric acid (HCl) thu được muối aluminium chloride (AlCl~3~) và thấy có khí hydrogen thoát ra.",
        "lines": 7,
        "sol": [
            "**(1)** PTHH: **4P + 5O~2~ → 2P~2~O~5~** (điều kiện: t^o^).",
            "  _Ý nghĩa:_ Tỉ lệ số nguyên tử P : số phân tử O~2~ : số phân tử P~2~O~5~ (cũng là tỉ lệ số mol) là **4 : 5 : 2** (cứ 4 nguyên tử P tác dụng với 5 phân tử O~2~ tạo ra 2 phân tử P~2~O~5~).",
            "**(2)** PTHH: **N~2~ + 3H~2~ → 2NH~3~** (điều kiện: t^o^, p, xúc tác).",
            "  _Ý nghĩa:_ Tỉ lệ số phân tử (và tỉ lệ số mol) N~2~ : H~2~ : NH~3~ là **1 : 3 : 2** (cứ 1 phân tử N~2~ tác dụng với 3 phân tử H~2~ tạo ra 2 phân tử NH~3~).",
            "**(3)** PTHH: **2Al + 6HCl → 2AlCl~3~ + 3H~2~↑**.",
            "  _Ý nghĩa:_ Tỉ lệ số nguyên tử/phân tử (và tỉ lệ số mol) Al : HCl : AlCl~3~ : H~2~ là **2 : 6 : 2 : 3**.",
        ],
    },
    {
        "num": 20,
        "q": "a) Than cháy trong bình khí oxygen nhanh hơn cháy trong không khí. Yếu tố nào ảnh hưởng đến tốc độ của phản ứng đốt cháy than? Giải thích?\nb) Vì sao người ta thường tạo các hàng lỗ trong các viên than tổ ong?",
        "lines": 6,
        "sol": [
            "**a)** Yếu tố ảnh hưởng: **Nồng độ chất phản ứng** (nồng độ khí oxygen).",
            "  _Giải thích:_ Trong bình khí oxygen tinh khiết, nồng độ khí oxygen cao hơn nhiều so với trong không khí (oxygen chỉ chiếm khoảng 21% thể tích không khí). Khi nồng độ oxygen tăng, số lần va chạm hiệu quả giữa các phân tử oxygen với bề mặt than tăng lên nên tốc độ phản ứng cháy nhanh hơn.",
            "**b)** Người ta tạo các hàng lỗ trong viên than tổ ong nhằm **tăng diện tích bề mặt tiếp xúc** giữa than (chất rắn) với khí oxygen trong không khí, đồng thời giúp không khí lưu thông dễ dàng, nhờ đó tốc độ cháy tăng lên, than cháy đều và cháy kiệt hơn.",
        ],
    },
    {
        "num": 21,
        "q": "Đốt cháy hoàn toàn 12,8 g lưu huỳnh bằng khí oxygen, thu được khí SO~2~.\na) Hãy viết phương trình hoá học của phản ứng.\nb) Tính số mol oxygen đã phản ứng?\nc) Tính thể tích của khí SO~2~ thu được ở đkc?",
        "lines": 7,
        "sol": [
            "**a)** Phương trình hoá học: **S + O~2~ → SO~2~** (điều kiện: t^o^).",
            "**b)** Số mol lưu huỳnh (S) đã đốt cháy: n~S~ = m / M = 12,8 / 32 = **0,4 (mol)**.",
            "  Theo PTHH, tỉ lệ mol n~O2~ = n~S~ = **0,4 (mol)**.",
            "**c)** Theo PTHH, số mol khí SO~2~ thu được: n~SO2~ = n~S~ = **0,4 (mol)**.",
            "  Thể tích khí SO~2~ thu được ở điều kiện chuẩn (25 °C, 1 bar): V~SO2~ = 0,4 × 24,79 = **9,916 (lít)**.",
        ],
    },
    {
        "num": 22,
        "q": "Trộn 5,4 g Al với bột S dư. Cho hỗn hợp vào ống nghiệm và đun nóng để phản ứng xảy ra. Sau khi phản ứng kết thúc, thu được 12,75 g Al~2~S~3~. Tính hiệu suất phản ứng?",
        "lines": 7,
        "sol": [
            "Phương trình hoá học: **2Al + 3S → Al~2~S~3~** (điều kiện: t^o^).",
            "• Số mol Al ban đầu: n~Al~ = 5,4 / 27 = **0,2 (mol)**.",
            "• Vì bột S lấy dư nên hiệu suất tính theo Al. Theo PTHH, số mol Al~2~S~3~ thu được theo lí thuyết:",
            "  n~Al2S3 (LT)~ = (1/2) × n~Al~ = (1/2) × 0,2 = **0,1 (mol)**.",
            "• Khối lượng mol của Al~2~S~3~: M = 27 × 2 + 32 × 3 = 150 (g/mol).",
            "• Khối lượng Al~2~S~3~ theo lí thuyết: m~LT~ = 0,1 × 150 = **15,0 (gam)**.",
            "• Hiệu suất phản ứng: H = (m~TT~ / m~LT~) × 100% = (12,75 / 15,0) × 100% = **85%**.",
        ],
    },
]


# ==============================================================================
# KHTN 2 – PHÂN MÔN VẬT LÍ
# ==============================================================================

KHTN2_MCQ = [
    {
        "num": 1,
        "q": "Thiết bị nào sau đây là thiết bị đo điện?",
        "opts": [
            "A. Pin.",
            "B. Cầu chì.",
            "C. Ampe kế.",
            "D. Công tắc.",
        ],
        "ans": "C",
        "sol": [
            "**Ampe kế** là thiết bị dùng để đo cường độ dòng điện trong mạch điện.",
            "Pin là nguồn điện; cầu chì là thiết bị bảo vệ mạch điện khi có sự cố quá tải/đoản mạch; công tắc dùng để đóng – ngắt dòng điện.",
        ],
    },
    {
        "num": 2,
        "q": "Đơn vị đo áp suất là:",
        "opts": [
            "A. N/m^2^",
            "B. N/m^3^",
            "C. kg/m^3^",
            "D. N",
        ],
        "ans": "A",
        "sol": [
            "Áp suất được tính bằng công thức p = F / S, trong đó lực F có đơn vị niutơn (N), diện tích S có đơn vị m^2^ ⇒ đơn vị đo áp suất là **N/m^2^** (còn gọi là paxcan, kí hiệu Pa: 1 Pa = 1 N/m^2^).",
        ],
    },
    {
        "num": 3,
        "q": "Trong các cách sau, cách nào tăng được áp suất nhiều nhất?",
        "opts": [
            "A. Tăng áp lực, giảm diện tích bị ép",
            "B. Tăng áp lực, tăng diện tích bị ép",
            "C. Giảm áp lực, giảm diện tích bị ép",
            "D. Giảm áp lực, tăng diện tích bị ép",
        ],
        "ans": "A",
        "sol": [
            "Từ công thức p = F / S, áp suất tỉ lệ thuận với áp lực F và tỉ lệ nghịch với diện tích bị ép S.",
            "Do đó, để tăng áp suất nhiều nhất ta cần đồng thời **tăng áp lực và giảm diện tích bị ép** → chọn **A**.",
        ],
    },
    {
        "num": 4,
        "q": "Dụng cụ nào sau đây không phải là ứng dụng của đòn bẩy?",
        "opts": [
            "A. Cái kéo",
            "B. Cái kìm",
            "C. Cái cưa",
            "D. Cái mở nút chai",
        ],
        "ans": "C",
        "sol": [
            "Cái kéo, cái kìm, cái mở nút chai đều có điểm tựa cố định và hoạt động dựa trên nguyên tắc đòn bẩy.",
            "**Cái cưa** hoạt động dựa vào lưỡi răng sắc tạo áp suất lớn và lực ma sát khi kéo đẩy, **không phải** ứng dụng của đòn bẩy → chọn **C**.",
        ],
    },
    {
        "num": 5,
        "q": "Đơn vị nào sau đây **không phải** là đơn vị tính áp suất?",
        "opts": [
            "A. N/m^2^",
            "B. Pa",
            "C. N/m^3^",
            "D. kPa",
        ],
        "ans": "C",
        "sol": [
            "N/m^2^, Pa (1 Pa = 1 N/m^2^) và kPa (1 kPa = 1000 Pa) đều là đơn vị đo áp suất.",
            "**N/m^3^** là đơn vị của trọng lượng riêng, không phải đơn vị áp suất → chọn **C**.",
        ],
    },
    {
        "num": 6,
        "q": "Phương án nào trong các phương án sau đây có thể giảm áp suất của vật tác dụng lên mặt sàn nằm ngang?",
        "opts": [
            "A. Tăng áp lực và giảm diện tích bị ép",
            "B. Giảm áp lực và giảm diện tích bị ép",
            "C. Tăng áp lực và tăng diện tích bị ép",
            "D. Giảm áp lực và tăng diện tích bị ép",
        ],
        "ans": "D",
        "sol": [
            "Theo công thức p = F / S, muốn giảm áp suất p thì cần **giảm áp lực F và tăng diện tích bị ép S** → chọn **D**.",
        ],
    },
    {
        "num": 7,
        "q": "Vật nào sau đây là ứng dụng của đòn bẩy?",
        "opts": [
            "A. Cầu trượt.",
            "B. Đẩy xe lên nhà bằng tấm ván.",
            "C. Bánh xe ở đỉnh cột cờ.",
            "D. Cây bấm giấy.",
        ],
        "ans": "D",
        "sol": [
            "**Cây bấm giấy** (đồ bấm ghim/đục lỗ giấy) là ứng dụng của đòn bẩy.",
            "Cầu trượt và tấm ván là mặt phẳng nghiêng; bánh xe ở đỉnh cột cờ là ròng rọc cố định.",
        ],
    },
]

KHTN2_SHORT = [
    {
        "num": 8,
        "q": "Một vật có khối lượng 5 kg được đặt trên mặt bàn nằm ngang với diện tích tiếp xúc là 40 dm^2^. Áp suất của vật đó tác dụng lên mặt bàn là bao nhiêu Pa?",
        "ans": "125 Pa",
        "sol": [
            "• Đổi diện tích tiếp xúc: S = 40 dm^2^ = 40 / 100 = **0,4 m^2^**.",
            "• Áp lực vật tác dụng lên mặt bàn nằm ngang bằng trọng lượng của vật: F = P = 10 × m = 10 × 5 = **50 N**.",
            "• Áp suất tác dụng lên mặt bàn: p = F / S = 50 / 0,4 = **125 Pa** (hay 125 N/m^2^).",
        ],
    },
    {
        "num": 9,
        "q": "Cánh tay người là đòn bẩy loại mấy?",
        "ans": "Đòn bẩy loại 3",
        "sol": [
            "Cánh tay người là **đòn bẩy loại 3** (điểm tựa O nằm ở khớp khuỷu tay, điểm đặt lực nâng của cơ nhị đầu O~1~ nằm ở giữa, gần khớp khuỷu tay hơn so với vật cần nâng ở bàn tay O~2~). Loại đòn bẩy này tuy không lợi về lực nhưng cho lợi về tốc độ và biên độ cử động.",
        ],
    },
    {
        "num": 10,
        "q": "Một người tác dụng lên mặt sàn một áp suất 1,7.10^4^ N/m^2^. Diện tích của bàn chân tiếp xúc với mặt sàn là 0,04 m^2^. Trọng lượng của người đó là bao nhiêu?",
        "ans": "680 N",
        "sol": [
            "Vì người đứng trên mặt sàn nằm ngang nên áp lực F bằng trọng lượng P của người đó.",
            "Từ công thức p = F / S ⇒ P = F = p × S = 1,7 × 10^4^ × 0,04 = **680 N**.",
        ],
    },
    {
        "num": 11,
        "q": "Cho các dụng cụ sau: Dao cắt giấy ở một cửa hiệu photocopy; cầu trượt; cân đòn; cân đồng hồ; bánh xe ở đỉnh cột cờ; cân Robecvan. Có bao nhiêu dụng cụ ứng dụng của đòn bẩy?",
        "ans": "3",
        "sol": [
            "Xét từng dụng cụ:",
            "• **Dao cắt giấy ở cửa hiệu photocopy**: Ứng dụng đòn bẩy (✓).",
            "• Cầu trượt: Ứng dụng mặt phẳng nghiêng (✗).",
            "• **Cân đòn**: Ứng dụng đòn bẩy (✓).",
            "• Cân đồng hồ: Ứng dụng tính chất đàn hồi của lò xo (✗).",
            "• Bánh xe ở đỉnh cột cờ: Ứng dụng ròng rọc cố định (✗).",
            "• **Cân Robecvan (cân đĩa)**: Ứng dụng đòn bẩy (✓).",
            "→ Vậy có **3** dụng cụ ứng dụng của đòn bẩy.",
        ],
    },
]

KHTN2_ESSAY = [
    {
        "num": 12,
        "q": "Khi tháo đai ốc (bu lông) ở các máy móc thiết bị, người thợ cần dùng dụng cụ là cờ lê như hình vẽ.\na) Hãy chỉ ra vật chịu lực tác dụng làm quay của lực?\nb) Nếu ốc quá chặt, người thợ thường phải dùng thêm 1 đoạn ống thép để nối dài thêm cán của chiếc cờ lê. Giải thích cách làm này.",
        "img": IMG_CO_LE,
        "lines": 6,
        "sol": [
            "**a)** Vật chịu lực tác dụng làm quay của lực là **chiếc cờ lê và đai ốc (bu lông)** (tay người tác dụng lực làm quay cờ lê quanh trục quay là tâm đai ốc, từ đó làm quay đai ốc/bu lông).",
            "**b)** Khi nối thêm một đoạn ống thép để kéo dài cán cờ lê, **khoảng cách từ giá của lực (tay người cầm) đến trục quay (tâm bu lông) tăng lên** (tăng cánh tay đòn). Nhờ vậy, với cùng một lực tác dụng F nhưng **moment lực (tác dụng làm quay) tăng lên rất nhiều**, giúp người thợ vặn tháo đai ốc quá chặt một cách dễ dàng và đỡ tốn sức hơn.",
        ],
    },
    {
        "num": 13,
        "q": "a) Học sinh tác dụng lực lên tay nắm cửa theo hướng vuông góc với mặt phẳng cửa. Trường hợp này, lực tác dụng lên cánh cửa có làm quay cánh cửa không? Giải thích?",
        "lines": 5,
        "sol": [
            "**a)** Trường hợp này, lực tác dụng lên tay nắm cửa **có làm quay cánh cửa** (quanh trục quay là bản lề cửa).",
            "_Giải thích:_ Vì lực tác dụng theo hướng vuông góc với mặt phẳng cánh cửa có **giá của lực không đi qua trục quay (bản lề) và không song song với trục quay** (thậm chí vuông góc với khoảng cách từ tay nắm tới bản lề nên tạo ra moment lực lớn nhất), do đó lực gây ra tác dụng làm quay cánh cửa.",
        ],
    },
]


# ==============================================================================
# KHTN 3 – PHÂN MÔN SINH HỌC
# ==============================================================================

KHTN3_MCQ = [
    {
        "num": 1,
        "q": "Ví dụ nào sau đây là **khớp động**?",
        "opts": [
            "A. Khớp hộp sọ",
            "B. Khớp giữa các đốt sống",
            "C. Khớp gối",
            "D. Khớp răng",
        ],
        "ans": "C",
        "sol": [
            "**Khớp gối** là khớp động (giúp chân cử động gập – duỗi dễ dàng, linh hoạt).",
            "Khớp hộp sọ và khớp răng là khớp bất động; khớp giữa các đốt sống là khớp bán động.",
        ],
    },
    {
        "num": 2,
        "q": "Ví dụ nào sau đây là **khớp bất động**?",
        "opts": [
            "A. Khớp hộp sọ",
            "B. Khớp giữa các đốt sống",
            "C. Khớp gối",
            "D. Khớp ngón tay",
        ],
        "ans": "A",
        "sol": [
            "**Khớp hộp sọ** là khớp bất động (các xương sọ gắn chặt với nhau bằng đường khớp răng cưa để bảo vệ não bộ). Khớp giữa các đốt sống là khớp bán động; khớp gối và khớp ngón tay là khớp động.",
        ],
    },
    {
        "num": 3,
        "q": "Tiêu hoá là quá trình:",
        "opts": [
            "A. Hấp thụ chất dinh dưỡng",
            "B. Thải phân ra ngoài",
            "C. Biến đổi thức ăn thành chất đơn giản",
            "D. Vận chuyển thức ăn",
        ],
        "ans": "C",
        "sol": [
            "Tiêu hoá là quá trình **biến đổi thức ăn thành các chất dinh dưỡng đơn giản** (nhờ tiêu hoá cơ học và tiêu hoá hoá học) mà cơ thể có thể hấp thụ được.",
        ],
    },
    {
        "num": 4,
        "q": "Máu gồm những thành phần nào?",
        "opts": [
            "A. Huyết tương và hồng cầu",
            "B. Huyết tương và bạch cầu",
            "C. Huyết tương và tiểu cầu",
            "D. Huyết tương và các tế bào máu",
        ],
        "ans": "D",
        "sol": [
            "Máu gồm hai thành phần chính là **huyết tương** (khoảng 55% thể tích) và **các tế bào máu** (khoảng 45%, gồm hồng cầu, bạch cầu và tiểu cầu).",
        ],
    },
    {
        "num": 5,
        "q": "Chức năng chính của hồng cầu là:",
        "opts": [
            "A. Đông máu",
            "B. Vận chuyển oxygen và khí carbon dioxide",
            "C. Bảo vệ cơ thể",
            "D. Tạo kháng thể",
        ],
        "ans": "B",
        "sol": [
            "Hồng cầu chứa sắc tố hemoglobin (Hb) có khả năng kết hợp lỏng lẻo với O~2~ và CO~2~, thực hiện chức năng chính là **vận chuyển khí oxygen và khí carbon dioxide**.",
        ],
    },
    {
        "num": 6,
        "q": "Tiểu cầu có vai trò chủ yếu trong:",
        "opts": [
            "A. Vận chuyển khí",
            "B. Đông máu",
            "C. Miễn dịch",
            "D. Tiêu hoá",
        ],
        "ans": "B",
        "sol": [
            "**Tiểu cầu** tham gia trực tiếp vào cơ chế **đông máu**, giúp bịt kín vết thương và ngăn chặn sự mất máu khi mạch máu bị tổn thương.",
        ],
    },
    {
        "num": 7,
        "q": "Các cơ hô hấp chủ yếu giúp hít thở là:",
        "opts": [
            "A. Cơ tim và cơ hoành",
            "B. Cơ hoành và cơ liên sườn",
            "C. Cơ bụng và cơ liên sườn",
            "D. Cơ tay",
        ],
        "ans": "B",
        "sol": [
            "Sự co dãn nhịp nhàng của **cơ hoành và cơ liên sườn** làm thay đổi thể tích lồng ngực, tạo nên động tác hít vào và thở ra.",
        ],
    },
]

KHTN3_TF = [
    {
        "num": 1,
        "q": "Xét các phát biểu sau về hệ tuần hoàn ở người:",
        "items": [
            ("a) Bạch cầu có vai trò tham gia bảo vệ cơ thể.", "Đúng"),
            ("b) Động mạch là mạch máu đưa máu từ phổi về tim.", "Sai"),
            ("c) Hệ tuần hoàn có chức năng vận chuyển các chất trong cơ thể.", "Đúng"),
            ("d) Mao mạch là mạch máu có thành dày nhất.", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Bạch cầu bảo vệ cơ thể bằng cơ chế thực bào, tạo kháng thể và phá huỷ tế bào nhiễm bệnh.",
            "b) **Sai**: Động mạch là mạch máu đưa máu **từ tim đi** đến các cơ quan; tĩnh mạch phổi mới đưa máu từ phổi về tim.",
            "c) **Đúng**: Hệ tuần hoàn vận chuyển chất dinh dưỡng, oxygen, hormone đến tế bào và mang chất thải, CO~2~ đến cơ quan bài tiết/hô hấp.",
            "d) **Sai**: Mao mạch có thành **mỏng nhất** (chỉ gồm một lớp tế bào biểu mô) để thuận lợi cho việc trao đổi chất; động mạch mới có thành dày nhất.",
        ],
    },
    {
        "num": 2,
        "q": "Xét các phát biểu sau về hệ hô hấp ở người:",
        "items": [
            ("a) Hệ hô hấp có chức năng chính là lấy khí oxygen (ôxi) và thải CO~2~.", "Đúng"),
            ("b) Mũi là cơ quan hô hấp đầu tiên, giúp lọc, làm ấm và làm ẩm không khí.", "Đúng"),
            ("c) Cơ liên sườn ngoài nâng lồng ngực khi hít vào.", "Đúng"),
            ("d) Cơ hoành dãn ra khi hít vào.", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Hệ hô hấp đảm nhiệm quá trình trao đổi khí, cung cấp O~2~ cho cơ thể và thải khí CO~2~ ra ngoài.",
            "b) **Đúng**: Khoang mũi có lông mũi, lớp niêm mạc tiết chất nhầy và mạng mao mạch dày đặc giúp lọc bụi, làm ẩm và làm ấm không khí đi vào phổi.",
            "c) **Đúng**: Khi hít vào, cơ liên sườn ngoài co kéo xương sườn và xương ức lên trên và ra ngoài, nâng lồng ngực làm tăng thể tích.",
            "d) **Sai**: Khi hít vào, cơ hoành **co lại** và hạ thấp xuống làm tăng thể tích lồng ngực; cơ hoành chỉ dãn ra khi thở ra.",
        ],
    },
]

KHTN3_SHORT = [
    {
        "num": 1,
        "q": "Mạch máu trong hệ tuần hoàn đóng vai trò chính đưa máu từ tim đi là gì?",
        "ans": "Động mạch",
        "sol": [
            "**Động mạch** là loại mạch máu dẫn máu từ tâm thất của tim đi đến phổi và các cơ quan trong cơ thể.",
        ],
    },
    {
        "num": 2,
        "q": "Mạch máu trong hệ tuần hoàn đóng vai trò chính đưa máu về tim là gì?",
        "ans": "Tĩnh mạch",
        "sol": [
            "**Tĩnh mạch** là loại mạch máu dẫn máu từ các cơ quan và từ phổi trở về tâm nhĩ của tim.",
        ],
    },
    {
        "num": 3,
        "q": "Mạch máu nào trong hệ mạch có thành mỏng nhất là gì?",
        "ans": "Mao mạch",
        "sol": [
            "**Mao mạch** có kích thước rất nhỏ và thành mỏng nhất (chỉ gồm một lớp tế bào biểu mô) giúp sự trao đổi chất giữa máu và tế bào diễn ra dễ dàng.",
        ],
    },
    {
        "num": 4,
        "q": "Nếu cơ thể không điều hòa được môi trường trong, các yếu tố như nồng độ glucose, muối, ure, pH sẽ thay đổi ra sao?",
        "ans": "Mất cân bằng",
        "sol": [
            "Nếu cơ thể không điều hoà được môi trường trong thì các yếu tố như nồng độ glucose, muối khoáng, urea, pH sẽ bị **mất cân bằng**.",
        ],
    },
    {
        "num": 5,
        "q": "Khi môi trường trong của cơ thể mất cân bằng sẽ gây ra biến đổi hoặc rối loạn hoạt động của thành phần nào?",
        "ans": "Tế bào",
        "sol": [
            "Khi môi trường trong bị mất cân bằng sẽ gây biến đổi hoặc rối loạn hoạt động của **tế bào** (thậm chí của các cơ quan và toàn bộ cơ thể, gây bệnh).",
        ],
    },
]

KHTN3_ESSAY = [
    {
        "num": 1,
        "q": "Một người có thói quen nhịn tiểu thường xuyên. Dựa vào hiểu biết về hệ bài tiết, hãy giải thích vì sao thói quen này có thể gây hại cho sức khoẻ và đề xuất cách khắc phục.",
        "lines": 5,
        "sol": [
            "• **Giải thích tác hại:** Nhịn tiểu thường xuyên làm nước tiểu ứ đọng lâu trong bàng quang, tạo điều kiện cho vi khuẩn phát triển, dễ gây viêm đường tiết niệu, tăng nguy cơ tạo sỏi và ảnh hưởng xấu đến chức năng bài tiết của thận.",
            "• **Cách khắc phục:** Để bảo vệ sức khoẻ hệ bài tiết, cần tập thói quen **đi tiểu đúng lúc, không nhịn tiểu**.",
        ],
    },
    {
        "num": 2,
        "q": "Vào mùa hè, cơ thể ra nhiều mồ hôi. Theo em, cần điều chỉnh chế độ uống nước như thế nào để bảo vệ hoạt động của thận? Giải thích.",
        "lines": 5,
        "sol": [
            "• **Điều chỉnh chế độ uống nước:** Cần **uống đủ nước** (tăng lượng nước uống hằng ngày và chia đều thành nhiều lần) để bù lại lượng nước đã mất qua mồ hôi.",
            "• **Giải thích:** Khi ra nhiều mồ hôi, cơ thể mất nhiều nước. Uống đủ nước giúp đảm bảo lượng nước cần thiết cho quá trình lọc máu và tạo nước tiểu của thận, giúp thận hoạt động bình thường và hạn chế tích tụ chất thải, muối khoáng (ngăn ngừa sỏi thận) trong cơ thể.",
        ],
    },
    {
        "num": 3,
        "q": "Một học sinh thường xuyên uống ít nước, ăn mặn và ít vận động. Hãy nêu những nguy cơ đối với hệ bài tiết và biện pháp phòng tránh.",
        "lines": 5,
        "sol": [
            "• **Nguy cơ đối với hệ bài tiết:** Uống ít nước và ăn mặn làm tăng nồng độ muối khoáng và chất thải cần xử lí, làm tăng áp lực lọc cho thận, dễ gây **sỏi thận** hoặc **rối loạn bài tiết** (viêm thận, suy thận).",
            "• **Biện pháp phòng tránh:** Uống đủ nước mỗi ngày, ăn uống hợp lí (**giảm ăn mặn**), thường xuyên vận động thể dục thể thao để tăng cường tuần hoàn và bảo vệ hệ bài tiết.",
        ],
    },
    {
        "num": 4,
        "q": "Hãy nêu một số biện pháp bảo vệ sức khoẻ hệ bài tiết ở người.",
        "lines": 5,
        "sol": [
            "Một số biện pháp bảo vệ sức khoẻ hệ bài tiết ở người là:",
            "• Uống đủ nước hằng ngày; không nhịn tiểu.",
            "• Giữ vệ sinh cá nhân và cơ quan bài tiết sạch sẽ.",
            "• Ăn uống hợp lí, hạn chế ăn quá mặn, hạn chế các chất dễ tạo sỏi.",
            "• Thường xuyên luyện tập thể dục thể thao và khám sức khoẻ định kì (đi khám ngay khi có dấu hiệu bất thường).",
        ],
    },
]
