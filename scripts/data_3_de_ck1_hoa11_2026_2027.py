# -*- coding: utf-8 -*-
"""
DỮ LIỆU 3 ĐỀ KIỂM TRA CUỐI HỌC KÌ 1 - MÔN HÓA HỌC 11 - NĂM HỌC 2026 - 2027
Bám sát 100% Ma trận đề kiểm tra Cuối học kì 1 (Thời gian: 45 phút):
- Phần I (3,0 điểm - 12 câu): 8 Biết, 2 Hiểu, 2 Vận dụng (0,25 đ/câu)
  + Bài 1 (CBHH): 1B, 1H
  + Bài 2 (CB dd nước): 1B, 1H
  + Bài 6 (Hợp chất N với O): 1B
  + Bài 7 (Sulfur và SO2): 1B
  + Bài 10 (HCHC và HHHữu cơ): 1B, 1VD
  + Bài 11 (Tách biệt & tinh chế): 1B
  + Bài 12 (CTPT HCHC): 1B
  + Bài 15 (Alkane): 1B, 1VD
- Phần II (2,0 điểm - 2 câu = 8 ý): 4 Biết, 4 Hiểu (0,25 đ/ý)
  + Câu 13 (Chủ đề 2 - Nitrogen - Sulfur): a) Bài 4 (B), b) Bài 5 (B), c) Bài 6 (B), d) Bài 7 (H)
  + Câu 14 (Chủ đề 3 - Đại cương hữu cơ): a) Bài 10 (B), b) Bài 10 (H), c) Bài 11 (H), d) Bài 12 (H)
- Phần III (2,0 điểm - 4 câu): 2 Biết, 1 Hiểu, 1 Vận dụng (0,5 đ/câu)
  + Câu 15: Bài 2 (VD)
  + Câu 16: Bài 11 (B)
  + Câu 17: Bài 12 (B)
  + Câu 18: Bài 15 (H)
- Phần IV (3,0 điểm - 3 câu): 1 Hiểu, 2 Vận dụng (1,0 đ/câu)
  + Câu 19: Bài 8 - Sulfuric acid và muối sulfate (VD - 1,0 đ)
  + Câu 20: Bài 13 - Cấu tạo hóa học HCHC (H - 1,0 đ)
  + Câu 21: Bài 15 - Alkane (VD - 1,0 đ)
Tổng: 27 câu/ý | 10,0 điểm | 40% Biết (4,0 đ) - 30% Hiểu (3,0 đ) - 30% Vận dụng (3,0 đ).
"""

# ==============================================================================
# ĐỀ SỐ 01 - MÃ ĐỀ 111
# ==============================================================================
DE01 = {
    "exam_num": "01",
    "exam_code": "111",
    "atomic_masses": "H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; S = 32; Cl = 35,5; Fe = 56; Cu = 64; Ba = 137",
    "p1": [
        {
            "num": 1, "lesson": "Bài 1", "level": "NB",
            "stem": "Phản ứng thuận nghịch là phản ứng",
            "opts": [
                "*A. xảy ra theo hai chiều trái ngược nhau trong cùng điều kiện.*",
                "B. chỉ xảy ra theo một chiều từ chất đầu tạo thành sản phẩm.",
                "C. có phương trình hóa học được biểu diễn bằng mũi tên một chiều.",
                "D. luôn xảy ra hoàn toàn giữa các chất ở thể khí."
            ],
            "correct": "A",
            "solution": "Theo định nghĩa, phản ứng thuận nghịch là phản ứng hóa học xảy ra đồng thời theo hai chiều trái ngược nhau trong cùng điều kiện, biểu diễn bằng hai nửa mũi tên ngược chiều nhau (⇌)."
        },
        {
            "num": 2, "lesson": "Bài 1", "level": "TH",
            "stem": "Cho cân bằng hóa học trong bình kín: PCl~5~(g) ⇌ PCl~3~(g) + Cl~2~(g); Δ~r~H^o^~298~ > 0. Cân bằng trên chuyển dịch theo chiều thuận khi",
            "opts": [
                "A. thêm khí PCl~3~ vào hệ phản ứng.",
                "B. tăng áp suất chung của hệ phản ứng.",
                "*C. tăng nhiệt độ của hệ phản ứng.*",
                "D. thêm khí Cl~2~ vào hệ phản ứng."
            ],
            "correct": "C",
            "solution": "Phản ứng thuận có Δ~r~H^o^~298~ > 0 (thu nhiệt). Theo nguyên lí chuyển dịch cân bằng Le Chatelier, khi tăng nhiệt độ, cân bằng chuyển dịch theo chiều thu nhiệt, tức là chiều thuận. Tăng áp suất làm chuyển dịch theo chiều giảm số mol khí (chiều nghịch); thêm PCl~3~ hoặc Cl~2~ làm chuyển dịch theo chiều nghịch."
        },
        {
            "num": 3, "lesson": "Bài 2", "level": "NB",
            "stem": "Chất nào sau đây thuộc loại chất điện li mạnh trong dung môi nước?",
            "opts": [
                "A. CH~3~COOH.",
                "B. C~2~H~5~OH.",
                "C. H~2~O.",
                "*D. NaCl.*"
            ],
            "correct": "D",
            "solution": "NaCl là muối tan, khi tan trong nước phân li hoàn toàn thành ion Na^+^ và Cl^-^ nên là chất điện li mạnh. CH~3~COOH và H~2~O là chất điện li yếu; C~2~H~5~OH là chất không điện li."
        },
        {
            "num": 4, "lesson": "Bài 2", "level": "TH",
            "stem": "Cho cân bằng: NH~3~(aq) + H~2~O(l) ⇌ NH~4~^+^(aq) + OH^-^(aq). Trong phản ứng thuận, theo thuyết Brønsted – Lowry, chất đóng vai trò acid là",
            "opts": [
                "A. NH~3~.",
                "*B. H~2~O.*",
                "C. NH~4~^+^.",
                "D. OH^-^."
            ],
            "correct": "B",
            "solution": "Trong phản ứng thuận, H~2~O nhường proton H^+^ cho NH~3~ để tạo thành OH^-^, nên theo thuyết Brønsted – Lowry, H~2~O là acid còn NH~3~ là base."
        },
        {
            "num": 5, "lesson": "Bài 6", "level": "NB",
            "stem": "Nước mưa thông thường có pH khoảng 5,6 do có khí CO~2~ hòa tan. Khi nước mưa có pH < 5,6 gọi là hiện tượng mưa acid. Tác nhân chính gây ra hiện tượng mưa acid là",
            "opts": [
                "A. CO~2~ và H~2~O.",
                "B. SO~2~ và CO~2~.",
                "*C. SO~2~ và NO~x~.*",
                "D. CO~2~ và CH~4~."
            ],
            "correct": "C",
            "solution": "Các khí thải SO~2~ và NO~x~ (NO, NO~2~) trong khí quyển bị oxi hóa rồi hòa tan trong nước mưa tạo thành H~2~SO~4~ và HNO~3~, là tác nhân chính gây ra mưa acid (pH < 5,6)."
        },
        {
            "num": 6, "lesson": "Bài 7", "level": "NB",
            "stem": "Khi nhiệt kế thủy ngân bị vỡ, để xử lí thủy ngân rơi vãi thành hợp chất rắn ít độc hại, người ta thường rắc chất bột nào sau đây lên chỗ thủy ngân?",
            "opts": [
                "A. Than đá.",
                "B. Đá vôi.",
                "C. Muối ăn.",
                "*D. Sulfur.*"
            ],
            "correct": "D",
            "solution": "Sulfur (S) phản ứng trực tiếp với thủy ngân ngay ở nhiệt độ thường tạo thành thủy ngân(II) sulfide không bay hơi và dễ thu gom: Hg(l) + S(s) → HgS(s)."
        },
        {
            "num": 7, "lesson": "Bài 10", "level": "NB",
            "stem": "Trong các hợp chất sau đây, chất nào là hợp chất hữu cơ?",
            "opts": [
                "A. CO~2~.",
                "*B. CH~3~COONa.*",
                "C. Na~2~CO~3~.",
                "D. Al~4~C~3~."
            ],
            "correct": "B",
            "solution": "Hợp chất hữu cơ là hợp chất của carbon (trừ các oxide của carbon, muối carbonate, cyanide, carbide,...). Do đó CH~3~COONa là hợp chất hữu cơ; CO~2~, Na~2~CO~3~, Al~4~C~3~ là hợp chất vô cơ."
        },
        {
            "num": 8, "lesson": "Bài 10", "level": "VD",
            "stem": "Phổ hồng ngoại (IR) của hợp chất hữu cơ X (chứa C, H, O) xuất hiện tín hiệu hấp thụ mạnh, tù ở vùng 3350 cm^-1^ và không có tín hiệu hấp thụ đặc trưng ở vùng 1750 – 1680 cm^-1^. Nhóm chức có khả năng tồn tại trong phân tử X là",
            "opts": [
                "*A. nhóm –OH của alcohol.*",
                "B. nhóm –CHO của aldehyde.",
                "C. nhóm –COOH của carboxylic acid.",
                "D. nhóm >C=O của ketone."
            ],
            "correct": "A",
            "solution": "Tín hiệu hấp thụ mạnh, tù ở vùng 3600 – 3200 cm^-1^ đặc trưng cho liên kết O–H (nhóm –OH của alcohol). Việc không có tín hiệu hấp thụ mạnh ở vùng 1750 – 1680 cm^-1^ chứng tỏ không có liên kết C=O (loại aldehyde, ketone, carboxylic acid)."
        },
        {
            "num": 9, "lesson": "Bài 11", "level": "NB",
            "stem": "Phương pháp dùng dung môi lỏng hòa tan chất hữu cơ để tách chúng ra khỏi hỗn hợp rắn (như ngâm rượu thuốc, chiết tinh dầu từ thảo dược) là phương pháp",
            "opts": [
                "A. chiết lỏng – lỏng.",
                "*B. chiết lỏng – rắn.*",
                "C. chưng cất phân đoạn.",
                "D. sắc kí cột."
            ],
            "correct": "B",
            "solution": "Chiết lỏng – rắn là phương pháp dùng dung môi lỏng thích hợp để hòa tan và tách các hợp chất hữu cơ ra khỏi mẫu chất rắn."
        },
        {
            "num": 10, "lesson": "Bài 12", "level": "NB",
            "stem": "Glucose là hợp chất hữu cơ có công thức phân tử C~6~H~12~O~6~. Công thức đơn giản nhất của glucose là",
            "opts": [
                "A. C~2~H~4~O~2~.",
                "*B. CH~2~O.*",
                "C. C~3~H~6~O~3~.",
                "D. CHO."
            ],
            "correct": "B",
            "solution": "Chia các chỉ số của C~6~H~12~O~6~ cho ước chung lớn nhất là 6, thu được tỉ lệ tối giản C : H : O = 1 : 2 : 1, nên công thức đơn giản nhất là CH~2~O."
        },
        {
            "num": 11, "lesson": "Bài 15", "level": "NB",
            "stem": "Alkane là những hydrocarbon no, mạch hở có công thức chung là",
            "opts": [
                "*A. C~n~H~2n+2~ (n ≥ 1).*",
                "B. C~n~H~2n~ (n ≥ 2).",
                "C. C~n~H~2n–2~ (n ≥ 2).",
                "D. C~n~H~2n–6~ (n ≥ 6)."
            ],
            "correct": "A",
            "solution": "Alkane là hydrocarbon no, mạch hở, trong phân tử chỉ chứa liên kết đơn (σ), có công thức phân tử chung là C~n~H~2n+2~ (với n ≥ 1)."
        },
        {
            "num": 12, "lesson": "Bài 15", "level": "VD",
            "stem": "Một alkane X có phần trăm khối lượng carbon bằng 82,76%. Công thức phân tử của X là",
            "opts": [
                "A. C~2~H~6~.",
                "B. C~3~H~8~.",
                "*C. C~4~H~10~.*",
                "D. C~5~H~12~."
            ],
            "correct": "C",
            "solution": "Gọi công thức của alkane X là C~n~H~2n+2~ (n ≥ 1).\nTa có: %m~C~ = (12n / (14n + 2)) × 100% = 82,76% ⇒ 12n = 0,8276 × (14n + 2) ⇒ 0,4136n = 1,6552 ⇒ n = 4.\nVậy công thức phân tử của X là C~4~H~10~."
        }
    ],
    "p2": [
        {
            "num": 13, "title": "Chủ đề 2: Nitrogen – Sulfur",
            "stem": "Cho các phát biểu về đơn chất nitrogen, ammonia, hợp chất của nitrogen với oxygen và sulfur dioxide:",
            "items": [
                ("a", "Ở điều kiện thường, đơn chất nitrogen (N~2~) khá trơ về mặt hóa học do trong phân tử có liên kết ba N≡N rất bền vững.", "Đúng", "Bài 4", "NB"),
                ("b", "Phân tử ammonia (NH~3~) có cấu trúc hình chóp tam giác, tan rất nhiều trong nước tạo dung dịch có môi trường base.", "Đúng", "Bài 5", "NB"),
                ("c", "Khí nitrogen dioxide (NO~2~) là chất khí không màu, không mùi và nhẹ hơn không khí.", "Sai", "Bài 6", "NB"),
                ("d", "Khi sục khí SO~2~ vào dung dịch nước bromine, màu vàng nâu của nước bromine bị nhạt dần do SO~2~ thể hiện tính khử.", "Đúng", "Bài 7", "TH")
            ],
            "solution": "- Ý a) Đúng: Liên kết ba N≡N có năng lượng liên kết rất lớn (945 kJ/mol) nên N~2~ rất trơ ở điều kiện thường.\n- Ý b) Đúng: NH~3~ có cấu trúc chóp tam giác, tạo được liên kết hydrogen với nước nên tan rất tốt và thể hiện tính base yếu (NH~3~ + H~2~O ⇌ NH~4~^+^ + OH^-^).\n- Ý c) Sai: NO~2~ là khí có màu nâu đỏ, mùi xốc, rất độc và nặng hơn không khí (M = 46 > 29).\n- Ý d) Đúng: SO~2~ khử Br~2~ theo phản ứng: SO~2~ + Br~2~ + 2H~2~O → H~2~SO~4~ + 2HBr (số oxi hóa của S tăng từ +4 lên +6)."
        },
        {
            "num": 14, "title": "Chủ đề 3: Đại cương về hóa học hữu cơ",
            "stem": "Cho các nhận định về hợp chất hữu cơ, phương pháp tách biệt – tinh chế và công thức phân tử hợp chất hữu cơ:",
            "items": [
                ("a", "Trong phân tử hợp chất hữu cơ, liên kết hóa học giữa các nguyên tử chủ yếu là liên kết cộng hóa trị.", "Đúng", "Bài 10", "NB"),
                ("b", "Các hợp chất hữu cơ thường có nhiệt độ nóng chảy, nhiệt độ sôi cao và tan rất tốt trong nước.", "Sai", "Bài 10", "TH"),
                ("c", "Để tách tinh dầu sả (không tan trong nước, nhẹ hơn nước) ra khỏi hỗn hợp lỏng với nước sau khi chưng cất lôi cuốn hơi nước, người ta sử dụng phễu chiết.", "Đúng", "Bài 11", "TH"),
                ("d", "Hai hợp chất hữu cơ khác nhau có thể có cùng công thức đơn giản nhất nhưng khác công thức phân tử, ví dụ như C~2~H~4~ và C~3~H~6~.", "Đúng", "Bài 12", "TH")
            ],
            "solution": "- Ý a) Đúng: Đặc điểm chung của hợp chất hữu cơ là liên kết cộng hóa trị chiếm ưu thế.\n- Ý b) Sai: Đa số hợp chất hữu cơ có nhiệt độ nóng chảy, nhiệt độ sôi thấp, dễ bay hơi, thường không tan hoặc ít tan trong nước nhưng tan nhiều trong dung môi hữu cơ.\n- Ý c) Đúng: Tinh dầu sả và nước là hai chất lỏng không trộn lẫn vào nhau, tách thành hai lớp riêng biệt nên dùng phương pháp chiết lỏng – lỏng bằng phễu chiết.\n- Ý d) Đúng: Cả C~2~H~4~ và C~3~H~6~ đều có chung công thức đơn giản nhất là CH~2~ nhưng công thức phân tử khác nhau."
        }
    ],
    "p3": [
        {
            "num": 15, "lesson": "Bài 2", "level": "VD",
            "stem": "Trộn 100 mL dung dịch HCl 0,15 M với 100 mL dung dịch NaOH 0,05 M, thu được 200 mL dung dịch X. Tính giá trị pH của dung dịch X ở 25 ^o^C (làm tròn kết quả đến hàng phần mười).",
            "answer": "1,3",
            "solution": "n~H+~ = 0,1 × 0,15 = 0,015 mol; n~OH-~ = 0,1 × 0,05 = 0,005 mol.\nPhản ứng trung hòa: H^+^ + OH^-^ → H~2~O.\nSố mol H^+^ dư = 0,015 – 0,005 = 0,010 mol.\nNồng độ [H^+^] = 0,010 / 0,200 = 0,05 M.\nGiá trị pH = –log(0,05) ≈ 1,301 ≈ 1,3."
        },
        {
            "num": 16, "lesson": "Bài 11", "level": "NB",
            "stem": "Cho các quá trình thực tiễn sau: (1) Nấu rượu gạo thủ công; (2) Sản xuất đường cát từ nước mía; (3) Ngâm củ nghệ với ethanol nóng để tách lấy curcumin; (4) Tách các sắc tố trong lá cây bằng cột nhồi silica gel. Có bao nhiêu quá trình sử dụng phương pháp chiết?",
            "answer": "1",
            "solution": "Phân loại từng quá trình:\n(1) Nấu rượu gạo: phương pháp chưng cất.\n(2) Làm đường cát từ nước mía: phương pháp kết tinh.\n(3) Ngâm củ nghệ với ethanol nóng: phương pháp chiết (chiết lỏng – rắn).\n(4) Tách sắc tố lá cây bằng cột silica gel: phương pháp sắc kí cột.\nVậy có 1 quá trình sử dụng phương pháp chiết."
        },
        {
            "num": 17, "lesson": "Bài 12", "level": "NB",
            "stem": "Hợp chất hữu cơ X (có trong giấm ăn) có công thức đơn giản nhất là CH~2~O. Trên phổ khối lượng (MS) của X xuất hiện peak ion phân tử [M^+^] có giá trị m/z = 60. Số nguyên tử hydrogen trong một phân tử X là bao nhiêu?",
            "answer": "4",
            "solution": "Công thức phân tử của X có dạng (CH~2~O)~n~. Từ phổ MS, phân tử khối M~X~ = 60.\nTa có: (12 + 2 + 16) × n = 60 ⇒ 30n = 60 ⇒ n = 2.\nCông thức phân tử của X là C~2~H~4~O~2~. Vậy số nguyên tử hydrogen trong một phân tử X là 4."
        },
        {
            "num": 18, "lesson": "Bài 15", "level": "TH",
            "stem": "Khi cho 2,2-dimethylbutane phản ứng thế với khí chlorine (có chiếu sáng, tỉ lệ mol 1 : 1), thu được tối đa bao nhiêu dẫn xuất monochloro là đồng phân cấu tạo của nhau?",
            "answer": "3",
            "solution": "Công thức cấu tạo của 2,2-dimethylbutane là: (CH~3~)~3~C–CH~2~–CH~3~.\nPhân tử có 3 vị trí nguyên tử hydrogen không tương đương về mặt đối xứng:\n(1) Ba nhóm –CH~3~ gắn vào C số 2 (tương đương nhau);\n(2) Nhóm –CH~2~– ở vị trí C số 3;\n(3) Nhóm –CH~3~ ở vị trí C số 4.\nDo đó phản ứng thế chlorine (tỉ lệ 1 : 1) tạo tối đa 3 dẫn xuất monochloro khác nhau."
        }
    ],
    "p4": [
        {
            "num": 19, "lesson": "Bài 8", "level": "VD", "points": "1,0 điểm",
            "stem": "Trong công nghiệp, sulfuric acid được sản xuất theo phương pháp tiếp xúc đi từ nguyên liệu chính là quặng pyrite sắt (chứa 80% FeS~2~ về khối lượng, phần còn lại là tạp chất trơ không chứa sulfur).\n  a) Viết các phương trình hóa học chính của quá trình sản xuất H~2~SO~4~ từ FeS~2~ (ghi rõ điều kiện phản ứng nếu có).\n  b) Từ 1,5 tấn quặng pyrite sắt nói trên, với hiệu suất của cả quá trình đạt 80%, hãy tính khối lượng (tấn) dung dịch H~2~SO~4~ 98% thu được.",
            "summary_ans": "Viết đúng 4 PTHH tiếp xúc (0,5 đ); m(dd H~2~SO~4~ 98%) = 1,6 tấn (0,5 đ).",
            "solution": "a) Các phương trình hóa học chính (0,5 điểm):\n  (1) 4FeS~2~(s) + 11O~2~(g) —(t^o^)→ 2Fe~2~O~3~(s) + 8SO~2~(g)\n  (2) 2SO~2~(g) + O~2~(g) ⇌(V~2~O~5~, 450 ^o^C) 2SO~3~(g)\n  (3) H~2~SO~4~(l) + nSO~3~(g) → H~2~SO~4~.nSO~3~(l) (oleum)\n  (4) H~2~SO~4~.nSO~3~(l) + nH~2~O(l) → (n + 1)H~2~SO~4~(aq)\n  (Hoặc học sinh viết gộp giai đoạn hấp thụ: SO~3~ + H~2~O → H~2~SO~4~ theo sơ đồ bảo toàn S vẫn cho đủ điểm bước tính).\nb) Tính khối lượng dung dịch H~2~SO~4~ 98% (0,5 điểm):\n  - Khối lượng FeS~2~ nguyên chất trong 1,5 tấn quặng: m~FeS2~ = 1,5 × 80% = 1,2 (tấn).\n  - Theo bảo toàn nguyên tố S: FeS~2~ (120) → 2H~2~SO~4~ (2 × 98 = 196).\n  - Khối lượng H~2~SO~4~ nguyên chất thu được (H = 80%):\n    m~H2SO4~ = (1,2 / 120) × 196 × 80% = 1,568 (tấn).\n  - Khối lượng dung dịch H~2~SO~4~ 98% thu được:\n    m~dd~ = (1,568 × 100) / 98 = 1,6 (tấn)."
        },
        {
            "num": 20, "lesson": "Bài 13", "level": "TH", "points": "1,0 điểm",
            "stem": "Cho hợp chất hữu cơ X có công thức phân tử là C~3~H~8~O.\n  a) Viết tất cả các công thức cấu tạo thu gọn (các đồng phân cấu tạo) ứng với công thức phân tử C~3~H~8~O.\n  b) Chỉ rõ loại nhóm chức có trong từng đồng phân và phân loại cặp đồng phân vị trí nhóm chức, cặp đồng phân loại nhóm chức trong các chất vừa viết.",
            "summary_ans": "Viết đúng 3 CTCT C~3~H~8~O (0,5 đ); xác định đúng nhóm chức –OH, –O– và loại đồng phân (0,5 đ).",
            "solution": "a) Các đồng phân cấu tạo của C~3~H~8~O gồm 3 chất (0,5 điểm):\n  (1) CH~3~–CH~2~–CH~2~–OH\n  (2) CH~3~–CH(OH)–CH~3~\n  (3) CH~3~–O–CH~2~–CH~3~\nb) Phân loại nhóm chức và loại đồng phân (0,5 điểm):\n  - Chất (1) và (2) chứa nhóm chức alcohol (–OH); chất (3) chứa nhóm chức ether (–O–).\n  - Cặp (1) và (2) là đồng phân vị trí nhóm chức (vị trí nhóm –OH khác nhau trên mạch carbon).\n  - Cặp (1) với (3) và cặp (2) với (3) là đồng phân loại nhóm chức."
        },
        {
            "num": 21, "lesson": "Bài 15", "level": "VD", "points": "1,0 điểm",
            "stem": "Một bình gas dân dụng chứa 10,2 kg hỗn hợp khí hóa lỏng (LPG) gồm propane (C~3~H~8~) và butane (C~4~H~10~) với tỉ lệ số mol là 1 : 1. Biết khi đốt cháy hoàn toàn 1 mol C~3~H~8~ tỏa ra 2220 kJ nhiệt và 1 mol C~4~H~10~ tỏa ra 2874 kJ nhiệt.\n  a) Viết phương trình hóa học của phản ứng đốt cháy hoàn toàn propane và butane.\n  b) Tính tổng nhiệt lượng tỏa ra khi đốt cháy hoàn toàn bình gas trên. Nếu trung bình mỗi ngày một hộ gia đình cần dùng 10 000 kJ nhiệt để đun nấu và hiệu suất hấp thụ nhiệt của bếp gas là 80%, hỏi sau bao nhiêu ngày hộ gia đình đó dùng hết bình gas này (làm tròn đến hàng đơn vị)?",
            "summary_ans": "2 PTHH đốt cháy (0,25 đ); Q~tỏa~ = 509 400 kJ (0,5 đ); thời gian ≈ 41 ngày (0,25 đ).",
            "solution": "a) Phương trình hóa học đốt cháy hoàn toàn (0,25 điểm):\n  C~3~H~8~(g) + 5O~2~(g) —(t^o^)→ 3CO~2~(g) + 4H~2~O(g)\n  C~4~H~10~(g) + 13/2 O~2~(g) —(t^o^)→ 4CO~2~(g) + 5H~2~O(g)\nb) Tính nhiệt lượng và số ngày sử dụng (0,75 điểm):\n  - Đặt số mol của C~3~H~8~ và C~4~H~10~ đều bằng x (mol).\n  - Ta có: 44x + 58x = 10 200 (g) ⇒ 102x = 10 200 ⇒ x = 100 (mol).\n  - Tổng nhiệt lượng tỏa ra khi đốt cháy hoàn toàn bình gas:\n    Q~tỏa~ = 100 × 2220 + 100 × 2874 = 509 400 (kJ).\n  - Nhiệt lượng có ích hộ gia đình hấp thụ được (H = 80%):\n    Q~có ích~ = 509 400 × 80% = 407 520 (kJ).\n  - Số ngày sử dụng hết bình gas: 407 520 / 10 000 = 40,752 ≈ 41 (ngày)."
        }
    ]
}

# ==============================================================================
# ĐỀ SỐ 02 - MÃ ĐỀ 112
# ==============================================================================
DE02 = {
    "exam_num": "02",
    "exam_code": "112",
    "atomic_masses": "H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; S = 32; Cl = 35,5; Fe = 56; Cu = 64; Ba = 137",
    "p1": [
        {
            "num": 1, "lesson": "Bài 1", "level": "NB",
            "stem": "Ở trạng thái cân bằng hóa học, mối quan hệ giữa tốc độ phản ứng thuận (v~t~) và tốc độ phản ứng nghịch (v~n~) là",
            "opts": [
                "A. v~t~ = 2v~n~.",
                "*B. v~t~ = v~n~ > 0.*",
                "C. v~t~ = 0,5v~n~.",
                "D. v~t~ = v~n~ = 0."
            ],
            "correct": "B",
            "solution": "Cân bằng hóa học là cân bằng động: tại trạng thái cân bằng, phản ứng thuận và nghịch vẫn tiếp diễn nhưng với tốc độ bằng nhau (v~t~ = v~n~ > 0)."
        },
        {
            "num": 2, "lesson": "Bài 1", "level": "TH",
            "stem": "Cho hệ cân bằng trong bình kín: H~2~(g) + I~2~(g) ⇌ 2HI(g); Δ~r~H^o^~298~ > 0. Cân bằng trên KHÔNG bị chuyển dịch khi",
            "opts": [
                "A. tăng nhiệt độ của hệ.",
                "B. giảm nồng độ khí HI.",
                "C. tăng nồng độ khí H~2~.",
                "*D. giảm áp suất chung của hệ.*"
            ],
            "correct": "D",
            "solution": "Phản ứng có tổng số mol khí vế trái (1 + 1 = 2 mol) bằng tổng số mol khí vế phải (2 mol). Do đó sự thay đổi áp suất chung không làm chuyển dịch cân bằng của hệ."
        },
        {
            "num": 3, "lesson": "Bài 2", "level": "NB",
            "stem": "Chất nào sau đây KHÔNG phải là chất điện li?",
            "opts": [
                "A. KOH.",
                "B. H~2~S.",
                "C. HNO~3~.",
                "*D. C~2~H~5~OH.*"
            ],
            "correct": "D",
            "solution": "Ethanol (C~2~H~5~OH) tan trong nước nhưng không phân li ra ion nên là chất không điện li. KOH, HNO~3~ là chất điện li mạnh; H~2~S là chất điện li yếu."
        },
        {
            "num": 4, "lesson": "Bài 2", "level": "TH",
            "stem": "Cho cân bằng: CH~3~COOH(aq) + H~2~O(l) ⇌ CH~3~COO^-^(aq) + H~3~O^+^(aq). Trong phản ứng nghịch, theo thuyết Brønsted – Lowry, chất đóng vai trò base là",
            "opts": [
                "A. CH~3~COOH.",
                "B. H~2~O.",
                "*C. CH~3~COO^-^.*",
                "D. H~3~O^+^."
            ],
            "correct": "C",
            "solution": "Trong phản ứng nghịch: CH~3~COO^-^ + H~3~O^+^ → CH~3~COOH + H~2~O. Ion CH~3~COO^-^ nhận proton H^+^ từ H~3~O^+^ nên CH~3~COO^-^ là base, còn H~3~O^+^ là acid."
        },
        {
            "num": 5, "lesson": "Bài 6", "level": "NB",
            "stem": "Trong tự nhiên, khi có sấm sét (tia lửa điện), nitrogen trong không khí bị oxi hóa trực tiếp bởi oxygen tạo thành oxide nào sau đây?",
            "opts": [
                "*A. NO.*",
                "B. N~2~O~5~.",
                "C. N~2~O.",
                "D. N~2~O~4~."
            ],
            "correct": "A",
            "solution": "Ở nhiệt độ rất cao khoảng 3000 ^o^C (hoặc có tia lửa điện), nitrogen tác dụng với oxygen tạo thành nitrogen monoxide: N~2~(g) + O~2~(g) ⇌ 2NO(g)."
        },
        {
            "num": 6, "lesson": "Bài 7", "level": "NB",
            "stem": "Trong công nghiệp, phần lớn đơn chất sulfur khai thác được dùng làm nguyên liệu chính để",
            "opts": [
                "A. sản xuất phân đạm.",
                "*B. sản xuất sulfuric acid.*",
                "C. sản xuất thủy tinh.",
                "D. tinh luyện muối ăn."
            ],
            "correct": "B",
            "solution": "Khoảng 90% lượng sulfur khai thác trong công nghiệp được dùng làm nguyên liệu để sản xuất sulfuric acid (H~2~SO~4~)."
        },
        {
            "num": 7, "lesson": "Bài 10", "level": "NB",
            "stem": "Dãy chất nào sau đây gồm toàn các hợp chất hữu cơ?",
            "opts": [
                "A. (NH~4~)~2~CO~3~, CO~2~, CH~4~, C~2~H~6~.",
                "*B. C~2~H~4~, CH~4~, C~2~H~6~O, C~3~H~9~N.*",
                "C. CO~2~, K~2~CO~3~, NaHCO~3~, C~2~H~5~Cl.",
                "D. NH~4~HCO~3~, CH~3~OH, CH~4~, CCl~4~."
            ],
            "correct": "B",
            "solution": "Các chất C~2~H~4~, CH~4~, C~2~H~6~O, C~3~H~9~N đều là hợp chất hữu cơ. Các dãy còn lại chứa hợp chất vô cơ (CO~2~, muối carbonate, hydrogencarbonate)."
        },
        {
            "num": 8, "lesson": "Bài 10", "level": "VD",
            "stem": "Trên phổ hồng ngoại (IR) của hợp chất hữu cơ Y (mạch hở, chứa C, H, O) thấy xuất hiện đồng thời một tín hiệu hấp thụ mạnh ở 1715 cm^-1^ và một tín hiệu hấp thụ tù, rộng ở vùng 3300 – 2500 cm^-1^. Hợp chất Y có thể thuộc loại nào sau đây?",
            "opts": [
                "A. Alcohol.",
                "B. Ether.",
                "*C. Carboxylic acid.*",
                "D. Ester."
            ],
            "correct": "C",
            "solution": "Tín hiệu hấp thụ mạnh ở khoảng 1715 cm^-1^ đặc trưng cho nhóm C=O kết hợp với tín hiệu tù, rất rộng ở 3300 – 2500 cm^-1^ đặc trưng cho nhóm O–H của carboxylic acid (–COOH)."
        },
        {
            "num": 9, "lesson": "Bài 11", "level": "NB",
            "stem": "Phương pháp nào sau đây được dùng để tách các chất hữu cơ có hàm lượng nhỏ, khó tách ra khỏi nhau dựa trên sự phân bố khác nhau giữa pha tĩnh và pha động?",
            "opts": [
                "A. Phương pháp chưng cất.",
                "B. Phương pháp chiết.",
                "C. Phương pháp kết tinh.",
                "*D. Phương pháp sắc kí cột.*"
            ],
            "correct": "D",
            "solution": "Sắc kí cột là phương pháp tách biệt và tinh chế hỗn hợp các chất (kể cả lượng nhỏ, tính chất gần giống nhau) dựa trên sự phân bố khác nhau giữa pha tĩnh và pha động."
        },
        {
            "num": 10, "lesson": "Bài 12", "level": "NB",
            "stem": "Chất nào sau đây có công thức phân tử trùng với công thức đơn giản nhất?",
            "opts": [
                "A. CH~3~COOH.",
                "B. C~6~H~6~.",
                "C. C~2~H~4~Cl~2~.",
                "*D. C~2~H~5~OH.*"
            ],
            "correct": "D",
            "solution": "C~2~H~5~OH có công thức phân tử là C~2~H~6~O (tỉ lệ 2 : 6 : 1 đã tối giản) nên trùng với công thức đơn giản nhất. Các chất còn lại có CTĐGN lần lượt là CH~2~O, CH và CH~2~Cl."
        },
        {
            "num": 11, "lesson": "Bài 15", "level": "NB",
            "stem": "Số nguyên tử hydrogen có trong một phân tử propane là",
            "opts": [
                "A. 6.",
                "B. 4.",
                "C. 10.",
                "*D. 8.*"
            ],
            "correct": "D",
            "solution": "Propane là alkane có 3 nguyên tử carbon, công thức phân tử là C~3~H~8~, nên có 8 nguyên tử hydrogen."
        },
        {
            "num": 12, "lesson": "Bài 15", "level": "VD",
            "stem": "Một alkane X phản ứng thế với khí chlorine (ánh sáng, tỉ lệ mol 1 : 1) tạo thành một dẫn xuất monochloro trong đó chlorine chiếm 55,04% về khối lượng. Công thức phân tử của X là",
            "opts": [
                "A. CH~4~.",
                "*B. C~2~H~6~.*",
                "C. C~3~H~8~.",
                "D. C~4~H~10~."
            ],
            "correct": "B",
            "solution": "Dẫn xuất monochloro của alkane có công thức C~n~H~2n+1~Cl.\nTa có: %m~Cl~ = 35,5 / (14n + 36,5) = 0,5504 ⇒ 14n + 36,5 = 64,5 ⇒ 14n = 28 ⇒ n = 2.\nVậy alkane X là C~2~H~6~."
        }
    ],
    "p2": [
        {
            "num": 13, "title": "Chủ đề 2: Nitrogen – Sulfur",
            "stem": "Cho các phát biểu về nitrogen, muối ammonium, nitric acid và sulfur:",
            "items": [
                ("a", "Trong bầu khí quyển Trái Đất, khí nitrogen chiếm khoảng 78% về thể tích.", "Đúng", "Bài 4", "NB"),
                ("b", "Muối ammonium (như NH~4~Cl, (NH~4~)~2~SO~4~) đều dễ tan trong nước và khi đun nóng với dung dịch kiềm giải phóng khí NH~3~ có mùi khai.", "Đúng", "Bài 5", "NB"),
                ("c", "Nitric acid (HNO~3~) tinh khiết là chất lỏng không màu, bốc khói mạnh trong không khí ẩm và có tính oxi hóa mạnh.", "Đúng", "Bài 6", "NB"),
                ("d", "Ở phản ứng SO~2~ + 2H~2~S → 3S + 2H~2~O, khí SO~2~ đóng vai trò là chất khử.", "Sai", "Bài 7", "TH")
            ],
            "solution": "- Ý a) Đúng: Khí quyển khô gồm khoảng 78% N~2~, 21% O~2~ và 1% các khí khác theo thể tích.\n- Ý b) Đúng: Các muối ammonium tan tốt trong nước, phản ứng đặc trưng với dung dịch kiềm: NH~4~^+^ + OH^-^ —(t^o^)→ NH~3~↑ + H~2~O.\n- Ý c) Đúng: HNO~3~ tinh khiết là chất lỏng không màu, bốc khói mạnh trong không khí ẩm, thể hiện tính acid mạnh và tính oxi hóa mạnh.\n- Ý d) Sai: Trong phản ứng SO~2~ + 2H~2~S → 3S + 2H~2~O, số oxi hóa của S trong SO~2~ giảm từ +4 xuống 0 nên SO~2~ đóng vai trò là chất oxi hóa (H~2~S là chất khử)."
        },
        {
            "num": 14, "title": "Chủ đề 3: Đại cương về hóa học hữu cơ",
            "stem": "Cho các nhận định về hợp chất hữu cơ, phương pháp tách – tinh chế và xác định công thức phân tử:",
            "items": [
                ("a", "Hydrocarbon là những hợp chất hữu cơ trong phân tử chỉ chứa hai nguyên tố carbon và hydrogen.", "Đúng", "Bài 10", "NB"),
                ("b", "Các hợp chất CH~3~OH và HOOC–COOH đều thuộc cùng loại dẫn xuất alcohol vì phân tử cùng chứa nhóm –OH.", "Sai", "Bài 10", "TH"),
                ("c", "Phương pháp kết tinh dựa trên sự khác nhau về độ tan của các chất rắn trong dung môi theo nhiệt độ để tách và tinh chế chất rắn.", "Đúng", "Bài 11", "TH"),
                ("d", "Trên phổ khối lượng (MS) của một hợp chất hữu cơ đơn giản, giá trị m/z của peak ion phân tử [M^+^] thường bằng phân tử khối của chất đó.", "Đúng", "Bài 12", "TH")
            ],
            "solution": "- Ý a) Đúng: Hydrocarbon chỉ gồm hai nguyên tố C và H.\n- Ý b) Sai: CH~3~OH là alcohol (nhóm –OH gắn với C no), còn HOOC–COOH (oxalic acid) chứa hai nhóm chức –COOH nên thuộc loại carboxylic acid.\n- Ý c) Đúng: Nguyên tắc kết tinh dựa vào độ tan khác nhau của chất cần tinh chế và tạp chất ở nhiệt độ cao và nhiệt độ thấp.\n- Ý d) Đúng: Peak ion phân tử [M^+^] cho phép xác định trực tiếp phân tử khối M của hợp chất hữu cơ."
        }
    ],
    "p3": [
        {
            "num": 15, "lesson": "Bài 2", "level": "VD",
            "stem": "Để xác định nồng độ dung dịch NaOH, người ta tiến hành chuẩn độ 20,0 mL dung dịch NaOH bằng dung dịch chuẩn HCl 0,10 M (dùng chất chỉ thị phenolphthalein). Thể tích dung dịch HCl đã dùng ở điểm tương đương qua 3 lần chuẩn độ lần lượt là 24,8 mL; 25,0 mL và 25,2 mL. Nồng độ mol của dung dịch NaOH bằng bao nhiêu mol/L (làm tròn đến hàng phần nghìn)?",
            "answer": "0,125",
            "solution": "Thể tích trung bình của dung dịch HCl: V~HCl~ = (24,8 + 25,0 + 25,2) / 3 = 25,0 (mL).\nPhản ứng chuẩn độ: NaOH + HCl → NaCl + H~2~O.\nTại điểm tương đương: C~NaOH~ × V~NaOH~ = C~HCl~ × V~HCl~\n⇒ C~NaOH~ = (0,10 × 25,0) / 20,0 = 0,125 (mol/L)."
        },
        {
            "num": 16, "lesson": "Bài 11", "level": "NB",
            "stem": "Cho các phát biểu về phương pháp tách biệt và tinh chế hợp chất hữu cơ:\n  (1) Ngâm thảo dược trong rượu để lấy dược chất thuộc phương pháp chiết lỏng – rắn.\n  (2) Làm đường phèn từ dung dịch đường mía bão hòa thuộc phương pháp kết tinh.\n  (3) Tách ethanol ra khỏi hỗn hợp ethanol – nước bằng cách đun sôi và ngưng tụ thuộc phương pháp chưng cất.\n  (4) Trong sắc kí cột, pha tĩnh là dung môi lỏng chảy liên tục từ trên xuống dưới.\nCó bao nhiêu phát biểu đúng?",
            "answer": "3",
            "solution": "Các phát biểu đúng là (1), (2), (3). Phát biểu (4) sai vì trong sắc kí cột, pha tĩnh là chất rắn hấp phụ (như silica gel, Al~2~O~3~) được nhồi cố định trong cột, còn dung môi lỏng chảy qua cột là pha động.\nVậy có 3 phát biểu đúng."
        },
        {
            "num": 17, "lesson": "Bài 12", "level": "NB",
            "stem": "Hợp chất hữu cơ Y có công thức đơn giản nhất là CH~2~O. Trên phổ khối lượng (MS) của Y có peak ion phân tử [M^+^] ứng với m/z = 180. Số nguyên tử carbon trong một phân tử Y là bao nhiêu?",
            "answer": "6",
            "solution": "Công thức phân tử của Y có dạng (CH~2~O)~n~. Từ phổ MS, M~Y~ = 180.\nTa có: 30n = 180 ⇒ n = 6.\nCông thức phân tử của Y là C~6~H~12~O~6~, nên số nguyên tử carbon trong một phân tử Y là 6."
        },
        {
            "num": 18, "lesson": "Bài 15", "level": "TH",
            "stem": "Trong phân tử alkane có công thức cấu tạo CH~3~–CH(CH~3~)–CH(CH~3~)–CH~2~–CH~3~, có bao nhiêu nguyên tử carbon bậc III?",
            "answer": "2",
            "solution": "Đánh số mạch chính 5 carbon từ trái sang phải: ^1^CH~3~–^2^CH(CH~3~)–^3^CH(CH~3~)–^4^CH~2~–^5^CH~3~.\nNguyên tử carbon bậc III là nguyên tử carbon liên kết trực tiếp với 3 nguyên tử carbon khác.\nTrong phân tử trên, hai nguyên tử C số 2 và C số 3 đều liên kết với 3 nguyên tử C khác nên có 2 nguyên tử carbon bậc III."
        }
    ],
    "p4": [
        {
            "num": 19, "lesson": "Bài 8", "level": "VD", "points": "1,0 điểm",
            "stem": "Cho 12,0 gam hỗn hợp X gồm Mg và Cu tác dụng hoàn toàn với dung dịch H~2~SO~4~ loãng dư, thu được 2,479 lít khí H~2~ (ở đkc: 25 ^o^C, 1 bar) và chất rắn không tan Y. Hòa tan hoàn toàn chất rắn Y bằng dung dịch H~2~SO~4~ đặc, nóng dư thu được V lít khí SO~2~ (ở đkc, là sản phẩm khử duy nhất của S^+6^).\n  a) Viết các phương trình hóa học xảy ra.\n  b) Tính phần trăm khối lượng của mỗi kim loại trong hỗn hợp X và giá trị của V (làm tròn đến hàng phần trăm).",
            "summary_ans": "2 PTHH (0,25 đ); %m~Mg~ = 20%, %m~Cu~ = 80% (0,5 đ); V~SO2~ ≈ 3,72 lít (0,25 đ).",
            "solution": "a) Các phương trình hóa học (0,25 điểm):\n  - Với H~2~SO~4~ loãng (chỉ Mg phản ứng, Cu không phản ứng):\n    Mg + H~2~SO~4~(loãng) → MgSO~4~ + H~2~↑\n  - Chất rắn không tan Y là Cu. Hòa tan Y trong H~2~SO~4~ đặc, nóng dư:\n    Cu + 2H~2~SO~4~(đặc) —(t^o^)→ CuSO~4~ + SO~2~↑ + 2H~2~O\nb) Tính phần trăm khối lượng và thể tích khí SO~2~ (0,75 điểm):\n  - Số mol H~2~: n~H2~ = 2,479 / 24,79 = 0,10 (mol).\n  - Theo PTHH: n~Mg~ = n~H2~ = 0,10 (mol) ⇒ m~Mg~ = 0,10 × 24 = 2,4 (gam).\n  - Phần trăm khối lượng mỗi kim loại trong X:\n    %m~Mg~ = (2,4 / 12,0) × 100% = 20%;   %m~Cu~ = 100% – 20% = 80%.\n  - Khối lượng Cu: m~Cu~ = 12,0 – 2,4 = 9,6 (gam) ⇒ n~Cu~ = 9,6 / 64 = 0,15 (mol).\n  - Theo PTHH: n~SO2~ = n~Cu~ = 0,15 (mol).\n  - Thể tích khí SO~2~ (đkc): V = 0,15 × 24,79 = 3,7185 ≈ 3,72 (lít)."
        },
        {
            "num": 20, "lesson": "Bài 13", "level": "TH", "points": "1,0 điểm",
            "stem": "Cho công thức phân tử C~4~H~8~ (mạch hở, trong phân tử có một liên kết đôi C=C).\n  a) Viết các công thức cấu tạo thu gọn (các đồng phân cấu tạo mạch hở) ứng với công thức phân tử C~4~H~8~.\n  b) Trong các đồng phân vừa viết, hãy chỉ ra một cặp đồng phân vị trí liên kết bội và một cặp đồng phân mạch carbon. Giải thích ngắn gọn vì sao C~2~H~4~ và C~4~H~8~ (mạch hở) thuộc cùng một dãy đồng đẳng.",
            "summary_ans": "Viết đúng 3 đồng phân cấu tạo mạch hở của C~4~H~8~ (0,5 đ); phân loại cặp đồng phân & giải thích đồng đẳng (0,5 đ).",
            "solution": "a) Các đồng phân cấu tạo mạch hở của C~4~H~8~ gồm 3 chất (0,5 điểm):\n  (1) CH~2~=CH–CH~2~–CH~3~\n  (2) CH~3~–CH=CH–CH~3~\n  (3) CH~2~=C(CH~3~)–CH~3~\nb) Phân loại đồng phân và giải thích dãy đồng đẳng (0,5 điểm):\n  - Cặp đồng phân vị trí liên kết bội: (1) và (2) (cùng mạch không nhánh 4C nhưng vị trí liên kết đôi C=C khác nhau).\n  - Cặp đồng phân mạch carbon: (1) và (3) hoặc (2) và (3) (mạch không nhánh và mạch phân nhánh).\n  - C~2~H~4~ và C~4~H~8~ (mạch hở) thuộc cùng một dãy đồng đẳng (alkene) vì chúng có cấu tạo hóa học tương tự nhau (hydrocarbon mạch hở, có 1 liên kết đôi C=C) và thành phần phân tử hơn kém nhau hai nhóm –CH~2~–."
        },
        {
            "num": 21, "lesson": "Bài 15", "level": "VD", "points": "1,0 điểm",
            "stem": "Khi cho propane (CH~3~–CH~2~–CH~3~) phản ứng thế với khí chlorine (có chiếu sáng, tỉ lệ mol 1 : 1), thu được hỗn hợp gồm hai dẫn xuất monochloro là đồng phân cấu tạo của nhau. Biết tỉ lệ khả năng phản ứng thế tương đối của nguyên tử H gắn với carbon bậc I và carbon bậc II lần lượt là 1 : 4.\n  a) Viết phương trình hóa học tạo thành hai dẫn xuất monochloro trên và gọi tên chúng theo danh pháp thay thế.\n  b) Tính phần trăm khối lượng của mỗi dẫn xuất monochloro trong hỗn hợp sản phẩm (làm tròn đến hàng phần trăm) và chỉ rõ sản phẩm chính.",
            "summary_ans": "2 PTHH + tên 1-chloropropane & 2-chloropropane (0,5 đ); 42,86% và 57,14% (sản phẩm chính) (0,5 đ).",
            "solution": "a) Phương trình hóa học và tên gọi (0,5 điểm):\n  (1) CH~3~–CH~2~–CH~3~ + Cl~2~ —(ánh sáng)→ CH~3~–CH~2~–CH~2~Cl + HCl\n      Tên sản phẩm: 1-chloropropane.\n  (2) CH~3~–CH~2~–CH~3~ + Cl~2~ —(ánh sáng)→ CH~3~–CHCl–CH~3~ + HCl\n      Tên sản phẩm: 2-chloropropane.\nb) Tính phần trăm khối lượng các sản phẩm (0,5 điểm):\n  - Trong phân tử CH~3~–CH~2~–CH~3~ có 6 nguyên tử H bậc I và 2 nguyên tử H bậc II.\n  - Do hai dẫn xuất monochloro là đồng phân của nhau (cùng phân tử khối M = 78,5) nên tỉ lệ khối lượng cũng là tỉ lệ số mol:\n    Tỉ lệ tạo 1-chloropropane : 2-chloropropane = (6 × 1) : (2 × 4) = 6 : 8 = 3 : 4.\n  - Phần trăm khối lượng của 1-chloropropane: (6 / (6 + 8)) × 100% = 42,86%.\n  - Phần trăm khối lượng của 2-chloropropane: (8 / (6 + 8)) × 100% = 57,14%.\n  - Vậy 2-chloropropane là sản phẩm chính."
        }
    ]
}

# ==============================================================================
# ĐỀ SỐ 03 - MÃ ĐỀ 113
# ==============================================================================
DE03 = {
    "exam_num": "03",
    "exam_code": "113",
    "atomic_masses": "H = 1; C = 12; N = 14; O = 16; Na = 23; Mg = 24; S = 32; Cl = 35,5; Fe = 56; Cu = 64; Ba = 137",
    "p1": [
        {
            "num": 1, "lesson": "Bài 1", "level": "NB",
            "stem": "Hằng số cân bằng K~C~ của một phản ứng thuận nghịch xác định chỉ phụ thuộc vào yếu tố nào sau đây?",
            "opts": [
                "*A. Nhiệt độ.*",
                "B. Nồng độ chất tham gia.",
                "C. Áp suất chung của hệ.",
                "D. Chất xúc tác."
            ],
            "correct": "A",
            "solution": "Hằng số cân bằng K~C~ chỉ phụ thuộc vào bản chất của phản ứng và nhiệt độ, không phụ thuộc vào nồng độ, áp suất hay chất xúc tác."
        },
        {
            "num": 2, "lesson": "Bài 1", "level": "TH",
            "stem": "Cho cân bằng tổng hợp ammonia: N~2~(g) + 3H~2~(g) ⇌ 2NH~3~(g); Δ~r~H^o^~298~ = –92 kJ. Để cân bằng chuyển dịch theo chiều thuận (tăng hiệu suất tạo NH~3~), cần thực hiện biện pháp nào sau đây?",
            "opts": [
                "A. Tăng nhiệt độ của hệ phản ứng.",
                "B. Giảm áp suất chung của hệ.",
                "*C. Tăng áp suất chung của hệ.*",
                "D. Thêm chất xúc tác bột Fe."
            ],
            "correct": "C",
            "solution": "Tổng số mol khí vế trái (4 mol) lớn hơn vế phải (2 mol). Khi tăng áp suất, cân bằng chuyển dịch theo chiều giảm số mol khí (chiều thuận). Phản ứng thuận tỏa nhiệt nên tăng nhiệt độ làm dịch chuyển theo chiều nghịch; chất xúc tác không làm chuyển dịch cân bằng."
        },
        {
            "num": 3, "lesson": "Bài 2", "level": "NB",
            "stem": "Dung dịch sodium chloride (NaCl) trong nước dẫn được điện là do",
            "opts": [
                "A. NaCl có vị mặn đặc trưng.",
                "*B. NaCl phân li trong nước thành các ion mang điện chuyển động tự do.*",
                "C. trong dung dịch NaCl có các electron chuyển động tự do.",
                "D. phân tử NaCl là hợp chất cộng hóa trị không phân cực."
            ],
            "correct": "B",
            "solution": "Khi tan trong nước, tinh thể NaCl phân li hoàn toàn thành ion Na^+^ và Cl^-^ chuyển động tự do, giúp dung dịch dẫn được điện."
        },
        {
            "num": 4, "lesson": "Bài 2", "level": "TH",
            "stem": "Theo thuyết Brønsted – Lowry, ion nào sau đây có tính lưỡng tính (vừa có thể nhường H^+^, vừa có thể nhận H^+^) trong nước?",
            "opts": [
                "*A. HCO~3~^-^.*",
                "B. CO~3~^2-^.",
                "C. NH~4~^+^.",
                "D. Cl^-^."
            ],
            "correct": "A",
            "solution": "Ion HCO~3~^-^ vừa có thể nhường H^+^ (HCO~3~^-^ + H~2~O ⇌ CO~3~^2-^ + H~3~O^+^) vừa có thể nhận H^+^ (HCO~3~^-^ + H~2~O ⇌ H~2~CO~3~ + OH^-^) nên là chất lưỡng tính."
        },
        {
            "num": 5, "lesson": "Bài 6", "level": "NB",
            "stem": "Hiện tượng phú dưỡng xảy ra ở các ao, hồ, đầm nước tù đọng chủ yếu là do sự dư thừa hàm lượng các nguyên tố dinh dưỡng nào sau đây?",
            "opts": [
                "A. Carbon và hydrogen.",
                "*B. Nitrogen và phosphorus.*",
                "C. Sodium và potassium.",
                "D. Calcium và magnesium."
            ],
            "correct": "B",
            "solution": "Hiện tượng phú dưỡng phát sinh khi nguồn nước nhận dư thừa các hợp chất chứa nitrogen (NH~4~^+^, NO~3~^-^) và phosphorus (PO~4~^3-^) từ nước thải, phân bón dư thừa làm tảo phát triển quá mức."
        },
        {
            "num": 6, "lesson": "Bài 7", "level": "NB",
            "stem": "Trong tự nhiên, sulfur tồn tại phổ biến ở dạng hợp chất trong nhiều khoáng vật. Thành phần chính của quặng pyrite sắt là",
            "opts": [
                "A. FeS.",
                "*B. FeS~2~.*",
                "C. CaSO~4~.2H~2~O.",
                "D. BaSO~4~."
            ],
            "correct": "B",
            "solution": "Thành phần chính của quặng pyrite sắt là iron(II) disulfide (FeS~2~). CaSO~4~.2H~2~O là thạch cao sống; BaSO~4~ là khoáng vật barite."
        },
        {
            "num": 7, "lesson": "Bài 10", "level": "NB",
            "stem": "Trong các hợp chất dưới đây, chất nào KHÔNG phải là hợp chất hữu cơ?",
            "opts": [
                "A. CH~3~COOH.",
                "B. (NH~2~)~2~CO.",
                "*C. KCN.*",
                "D. C~2~H~5~OH."
            ],
            "correct": "C",
            "solution": "KCN thuộc nhóm muối cyanide của carbon nên là hợp chất vô cơ. CH~3~COOH, (NH~2~)~2~CO (urea) và C~2~H~5~OH đều là hợp chất hữu cơ."
        },
        {
            "num": 8, "lesson": "Bài 10", "level": "VD",
            "stem": "Phổ hồng ngoại (IR) của hợp chất hữu cơ Z (mạch hở, chứa C, H, O) có tín hiệu hấp thụ mạnh ở số sóng 1720 cm^-1^ và cặp tín hiệu đặc trưng ở 2820 cm^-1^ và 2720 cm^-1^, nhưng không có tín hiệu tù ở vùng 3600 – 3200 cm^-1^. Nhóm chức có trong phân tử Z là",
            "opts": [
                "A. nhóm –OH (alcohol).",
                "*B. nhóm –CHO (aldehyde).*",
                "C. nhóm –COOH (carboxylic acid).",
                "D. nhóm –O– (ether)."
            ],
            "correct": "B",
            "solution": "Tín hiệu hấp thụ mạnh ở 1720 cm^-1^ đặc trưng cho liên kết C=O kết hợp cặp tín hiệu ở khoảng 2820 cm^-1^ và 2720 cm^-1^ đặc trưng cho liên kết C–H của nhóm –CHO (aldehyde). Không có tín hiệu O–H ở vùng 3600 – 3200 cm^-1^ nên loại alcohol và carboxylic acid."
        },
        {
            "num": 9, "lesson": "Bài 11", "level": "NB",
            "stem": "Phương pháp chưng cất thường được sử dụng để tách các chất lỏng hòa tan hoàn toàn vào nhau dựa trên sự khác nhau về tính chất nào sau đây?",
            "opts": [
                "*A. Nhiệt độ sôi.*",
                "B. Khối lượng riêng.",
                "C. Độ tan trong dung môi.",
                "D. Khả năng hấp phụ trên chất rắn."
            ],
            "correct": "A",
            "solution": "Chưng cất là phương pháp tách các chất lỏng hòa tan vào nhau dựa trên sự khác biệt đáng kể về nhiệt độ sôi của chúng ở cùng một áp suất."
        },
        {
            "num": 10, "lesson": "Bài 12", "level": "NB",
            "stem": "Công thức đơn giản nhất của hợp chất hữu cơ cho ta biết thông tin nào sau đây?",
            "opts": [
                "A. Trật tự liên kết giữa các nguyên tử trong phân tử.",
                "*B. Tỉ lệ tối giản về số nguyên tử của các nguyên tố trong phân tử.*",
                "C. Số lượng chính xác nguyên tử của mỗi nguyên tố trong phân tử.",
                "D. Hình dạng không gian của phân tử hợp chất hữu cơ."
            ],
            "correct": "B",
            "solution": "Công thức đơn giản nhất biểu thị tỉ lệ tối giản về số lượng nguyên tử của các nguyên tố hóa học có trong phân tử hợp chất hữu cơ."
        },
        {
            "num": 11, "lesson": "Bài 15", "level": "NB",
            "stem": "Công thức phân tử nào sau đây KHÔNG phải là công thức của một alkane?",
            "opts": [
                "A. C~2~H~6~.",
                "*B. C~3~H~6~.*",
                "C. C~4~H~10~.",
                "D. C~5~H~12~."
            ],
            "correct": "B",
            "solution": "Alkane có công thức tổng quát C~n~H~2n+2~ (n ≥ 1). C~3~H~6~ có dạng C~n~H~2n~ nên không phải alkane."
        },
        {
            "num": 12, "lesson": "Bài 15", "level": "VD",
            "stem": "Khi cho khí methane tác dụng với khí chlorine (có chiếu sáng), ngoài CH~3~Cl còn thu được một dẫn xuất chứa chlorine X trong đó chlorine chiếm 89,12% về khối lượng. Công thức phân tử của X là",
            "opts": [
                "A. CH~2~Cl~2~.",
                "*B. CHCl~3~.*",
                "C. CCl~4~.",
                "D. CH~3~Cl."
            ],
            "correct": "B",
            "solution": "Gọi công thức dẫn xuất thế chlorine của methane là CH~4-k~Cl~k~ (1 ≤ k ≤ 4).\nTa có: %m~Cl~ = 35,5k / (16 + 34,5k) = 0,8912 ⇒ 35,5k = 14,2592 + 30,7464k ⇒ 4,7536k = 14,2592 ⇒ k = 3.\nVậy công thức phân tử của X là CHCl~3~ (chloroform)."
        }
    ],
    "p2": [
        {
            "num": 13, "title": "Chủ đề 2: Nitrogen – Sulfur",
            "stem": "Cho các phát biểu về nitrogen, ammonia, hợp chất nitrogen – oxygen và sulfur dioxide:",
            "items": [
                ("a", "Nitrogen lỏng có nhiệt độ sôi rất thấp (–196 ^o^C), được dùng để bảo quản mẫu sinh học và làm lạnh nhanh thực phẩm.", "Đúng", "Bài 4", "NB"),
                ("b", "Khi đưa hai đũa thủy tinh nhúng vào dung dịch NH~3~ đặc và dung dịch HCl đặc lại gần nhau, xuất hiện làn khói màu trắng do tạo thành tinh thể NH~4~Cl.", "Đúng", "Bài 5", "NB"),
                ("c", "Khí NO sinh ra trong quá trình đốt nhiên liệu hóa thạch dễ dàng bị oxi hóa ngay trong không khí ở nhiệt độ thường thành khí NO~2~ màu nâu đỏ.", "Đúng", "Bài 6", "NB"),
                ("d", "Để giảm thiểu khí thải SO~2~ gây ô nhiễm không khí tại các nhà máy nhiệt điện, người ta có thể dùng dung dịch acid mạnh để hấp thụ SO~2~.", "Sai", "Bài 7", "TH")
            ],
            "solution": "- Ý a) Đúng: Nitrogen lỏng hóa lỏng ở –196 ^o^C, trơ và an toàn nên dùng rộng rãi trong bảo quản mẫu sinh học, thực phẩm.\n- Ý b) Đúng: Hơi NH~3~ gặp hơi HCl tạo ngay khói trắng là các hạt muối rắn NH~4~Cl: NH~3~(g) + HCl(g) → NH~4~Cl(s).\n- Ý c) Đúng: Khí NO không màu hóa nâu ngay khi tiếp xúc không khí: 2NO(g) + O~2~(g) → 2NO~2~(g).\n- Ý d) Sai: SO~2~ là acidic oxide nên không bị hấp thụ bởi dung dịch acid mạnh; trong công nghiệp người ta dùng sữa vôi Ca(OH)~2~, đá vôi CaCO~3~ hoặc MgO để hấp thụ SO~2~."
        },
        {
            "num": 14, "title": "Chủ đề 3: Đại cương về hóa học hữu cơ",
            "stem": "Cho các nhận định về đặc điểm hợp chất hữu cơ, kĩ thuật tách – tinh chế và công thức phân tử:",
            "items": [
                ("a", "Nhóm chức là nguyên tử hoặc nhóm nguyên tử gây ra những tính chất hóa học đặc trưng của hợp chất hữu cơ.", "Đúng", "Bài 10", "NB"),
                ("b", "Phản ứng hóa học của các hợp chất hữu cơ thường xảy ra rất nhanh, hoàn toàn và chỉ theo một hướng duy nhất.", "Sai", "Bài 10", "TH"),
                ("c", "Khi tách hỗn hợp hai chất lỏng không tan vào nhau là hexane (D = 0,66 g/cm^3^) và nước (D = 1,00 g/cm^3^) bằng phễu chiết, lớp chất lỏng ở phía dưới là nước.", "Đúng", "Bài 11", "TH"),
                ("d", "Biết phần trăm khối lượng các nguyên tố và phân tử khối của hợp chất hữu cơ X, ta có thể xác định được công thức phân tử của X.", "Đúng", "Bài 12", "TH")
            ],
            "solution": "- Ý a) Đúng: Đây là định nghĩa chuẩn về nhóm chức trong hóa học hữu cơ.\n- Ý b) Sai: Phản ứng của hợp chất hữu cơ thường xảy ra chậm, không hoàn toàn và theo nhiều hướng khác nhau tạo hỗn hợp sản phẩm.\n- Ý c) Đúng: Do khối lượng riêng của nước (1,00 g/cm^3^) lớn hơn hexane (0,66 g/cm^3^) nên lớp nước chìm xuống dưới, lớp hexane nổi lên trên.\n- Ý d) Đúng: Từ %m các nguyên tố và M~X~, tính trực tiếp được số nguyên tử của từng nguyên tố trong phân tử X."
        }
    ],
    "p3": [
        {
            "num": 15, "lesson": "Bài 2", "level": "VD",
            "stem": "Cho 10 mL dung dịch HCl có pH = 1. Cần thêm bao nhiêu mL nước cất vào dung dịch trên để thu được dung dịch mới có pH = 3?",
            "answer": "990",
            "solution": "Ban đầu: pH = 1 ⇒ [H^+^]~1~ = 0,1 M ⇒ n~H+~ = 0,01 × 0,1 = 0,001 (mol).\nSau khi pha loãng: pH = 3 ⇒ [H^+^]~2~ = 10^-3^ M = 0,001 M.\nThể tích dung dịch sau pha loãng: V~2~ = n~H+~ / [H^+^]~2~ = 0,001 / 0,001 = 1,0 L = 1000 mL.\nThể tích nước cất cần thêm: V~H2O~ = 1000 – 10 = 990 (mL)."
        },
        {
            "num": 16, "lesson": "Bài 11", "level": "NB",
            "stem": "Để tách curcumin từ củ nghệ vàng, người ta ngâm bột nghệ trong ethanol nóng, lọc bỏ bã rắn, sau đó cô bớt dung môi, làm lạnh và lọc lấy tinh thể curcumin màu vàng. Quá trình trên đã kết hợp sử dụng bao nhiêu phương pháp tách biệt và tinh chế chính (trong các phương pháp: chưng cất, chiết, kết tinh, sắc kí cột)?",
            "answer": "2",
            "solution": "Quá trình trên gồm 2 phương pháp tách biệt và tinh chế chính:\n(1) Ngâm bột nghệ trong ethanol nóng rồi lọc bỏ bã là phương pháp chiết (chiết lỏng – rắn).\n(2) Cô bớt dung môi rồi làm lạnh để thu tinh thể curcumin là phương pháp kết tinh.\nVậy đáp án là 2."
        },
        {
            "num": 17, "lesson": "Bài 12", "level": "NB",
            "stem": "Hydrocarbon Z có công thức đơn giản nhất là CH. Trên phổ khối lượng (MS) của Z có peak ion phân tử [M^+^] ứng với giá trị m/z = 78. Tổng số nguyên tử (gồm C và H) trong một phân tử Z là bao nhiêu?",
            "answer": "12",
            "solution": "Công thức phân tử của Z có dạng (CH)~n~. Từ phổ MS, M~Z~ = 78.\nTa có: 13n = 78 ⇒ n = 6 ⇒ Công thức phân tử của Z là C~6~H~6~.\nTổng số nguyên tử trong một phân tử Z là: 6 + 6 = 12."
        },
        {
            "num": 18, "lesson": "Bài 15", "level": "TH",
            "stem": "Tổng số nguyên tử carbon và hydrogen có trong một phân tử 2,3-dimethylbutane là bao nhiêu?",
            "answer": "20",
            "solution": "2,3-dimethylbutane có mạch chính 4C (butane) và 2 nhánh methyl (–CH~3~) ở vị trí C2, C3:\nCH~3~–CH(CH~3~)–CH(CH~3~)–CH~3~.\nCông thức phân tử là C~6~H~14~.\nTổng số nguyên tử C và H là: 6 + 14 = 20."
        }
    ],
    "p4": [
        {
            "num": 19, "lesson": "Bài 8", "level": "VD", "points": "1,0 điểm",
            "stem": "Hòa tan hoàn toàn 33,8 gam một loại oleum X (công thức H~2~SO~4~.nSO~3~) vào nước dư, thu được dung dịch Y. Để trung hòa hoàn toàn dung dịch Y cần vừa đủ 800 mL dung dịch NaOH 1,0 M.\n  a) Viết các phương trình hóa học xảy ra. Trình bày ngắn gọn cách pha loãng dung dịch H~2~SO~4~ đặc an toàn trong phòng thí nghiệm.\n  b) Xác định công thức của oleum X và tính thể tích (lít) dung dịch BaCl~2~ 0,5 M tối thiểu cần dùng để kết tủa hoàn toàn ion SO~4~^2-^ có trong dung dịch Y.",
            "summary_ans": "2 PTHH + quy tắc rót acid vào nước (0,25 đ); oleum H~2~SO~4~.3SO~3~ (0,5 đ); V~BaCl2~ = 0,8 lít (0,25 đ).",
            "solution": "a) Phương trình hóa học và quy tắc an toàn (0,25 điểm):\n  - PTHH:\n    H~2~SO~4~.nSO~3~ + nH~2~O → (n + 1)H~2~SO~4~\n    H~2~SO~4~ + 2NaOH → Na~2~SO~4~ + 2H~2~O\n  - Quy tắc pha loãng H~2~SO~4~ đặc: Rót từ từ dung dịch H~2~SO~4~ đặc dọc theo thành cốc vào nước và khuấy nhẹ bằng đũa thủy tinh (tuyệt đối không rót nước vào acid đặc để tránh nước sôi đột ngột bắn acid gây bỏng).\nb) Xác định công thức oleum và thể tích BaCl~2~ (0,75 điểm):\n  - Số mol NaOH: n~NaOH~ = 0,8 × 1,0 = 0,8 (mol).\n  - Theo PTHH trung hòa: n~H2SO4 (Y)~ = 0,8 / 2 = 0,4 (mol).\n  - Theo PTHH hòa tan oleum: n~oleum~ = 0,4 / (n + 1) (mol).\n  - Ta có: m~oleum~ = [0,4 / (n + 1)] × (98 + 80n) = 33,8\n    ⇒ 98 + 80n = 84,5(n + 1) = 84,5n + 84,5 ⇒ 4,5n = 13,5 ⇒ n = 3.\n  - Vậy công thức của oleum X là H~2~SO~4~.3SO~3~.\n  - Kết tủa ion SO~4~^2-^: Ba^2+^ + SO~4~^2-^ → BaSO~4~↓.\n  - Số mol BaCl~2~ tối thiểu: n(BaCl~2~) = n(SO~4~^2-^) = n(H~2~SO~4~ trong Y) = 0,4 (mol).\n  - Thể tích dung dịch BaCl~2~ 0,5 M: V = 0,4 / 0,5 = 0,8 (lít)."
        },
        {
            "num": 20, "lesson": "Bài 13", "level": "TH", "points": "1,0 điểm",
            "stem": "Cho hai công thức phân tử: C~5~H~12~ và C~2~H~6~O.\n  a) Viết tất cả các công thức cấu tạo thu gọn (các đồng phân cấu tạo) ứng với công thức phân tử C~5~H~12~ và C~2~H~6~O.\n  b) Cho biết các đồng phân của C~5~H~12~ thuộc loại đồng phân cấu tạo nào, các đồng phân của C~2~H~6~O thuộc loại đồng phân cấu tạo nào? Chỉ rõ nhóm chức có trong từng đồng phân của C~2~H~6~O.",
            "summary_ans": "3 đồng phân mạch C của C~5~H~12~ (0,5 đ); 2 đồng phân loại nhóm chức của C~2~H~6~O gồm –OH và –O– (0,5 đ).",
            "solution": "a) Các công thức cấu tạo thu gọn (0,5 điểm):\n  - Ứng với C~5~H~12~ (3 đồng phân):\n    (1) CH~3~–CH~2~–CH~2~–CH~2~–CH~3~\n    (2) CH~3~–CH(CH~3~)–CH~2~–CH~3~\n    (3) CH~3~–C(CH~3~)~2~–CH~3~\n  - Ứng với C~2~H~6~O (2 đồng phân):\n    (4) CH~3~–CH~2~–OH\n    (5) CH~3~–O–CH~3~\nb) Phân loại đồng phân và nhóm chức (0,5 điểm):\n  - Ba đồng phân (1), (2), (3) của C~5~H~12~ là đồng phân mạch carbon (mạch không nhánh và mạch phân nhánh).\n  - Hai đồng phân (4), (5) của C~2~H~6~O là đồng phân loại nhóm chức: chất (4) chứa nhóm chức alcohol (–OH), chất (5) chứa nhóm chức ether (–O–)."
        },
        {
            "num": 21, "lesson": "Bài 15", "level": "VD", "points": "1,0 điểm",
            "stem": "Đốt cháy hoàn toàn 7,2 gam một alkane X thu được 12,395 lít khí CO~2~ (ở đkc: 25 ^o^C, 1 bar) và m gam H~2~O. Biết rằng khi cho X phản ứng thế với khí chlorine (có chiếu sáng, tỉ lệ mol 1 : 1), chỉ thu được duy nhất một dẫn xuất monochloro.\n  a) Xác định công thức phân tử của X và tính giá trị của m.\n  b) Xác định công thức cấu tạo đúng của X, viết phương trình hóa học của phản ứng thế chlorine (tỉ lệ 1 : 1) và gọi tên sản phẩm thế theo danh pháp thay thế.",
            "summary_ans": "X là C~5~H~12~, m~H2O~ = 10,8 g (0,5 đ); CTCT C(CH~3~)~4~, sản phẩm 1-chloro-2,2-dimethylpropane (0,5 đ).",
            "solution": "a) Xác định công thức phân tử của X và giá trị m (0,5 điểm):\n  - Số mol CO~2~: n~CO2~ = 12,395 / 24,79 = 0,50 (mol) ⇒ m~C~ = 0,50 × 12 = 6,0 (gam).\n  - Khối lượng H trong X: m~H~ = 7,2 – 6,0 = 1,2 (gam) ⇒ n~H~ = 1,2 (mol).\n  - Số mol H~2~O: n~H2O~ = n~H~ / 2 = 0,60 (mol) ⇒ m = 0,60 × 18 = 10,8 (gam).\n  - Do X là alkane nên: n~X~ = n~H2O~ – n~CO2~ = 0,60 – 0,50 = 0,10 (mol).\n  - Số nguyên tử C của X: n = n~CO2~ / n~X~ = 0,50 / 0,10 = 5 ⇒ Công thức phân tử của X là C~5~H~12~.\nb) Công thức cấu tạo, PTHH và tên sản phẩm (0,5 điểm):\n  - Vì X (C~5~H~12~) tác dụng với Cl~2~ (tỉ lệ 1 : 1) chỉ tạo duy nhất một dẫn xuất monochloro nên tất cả các nguyên tử H trong phân tử X phải đối xứng tương đương nhau.\n  - Công thức cấu tạo của X là: C(CH~3~)~4~ (2,2-dimethylpropane hay neopentane).\n  - PTHH: C(CH~3~)~4~ + Cl~2~ —(ánh sáng)→ (CH~3~)~3~C–CH~2~Cl + HCl.\n  - Tên thay thế của sản phẩm thế: 1-chloro-2,2-dimethylpropane."
        }
    ]
}

ALL_EXAMS = [DE01, DE02, DE03]

def verify_matrix():
    """Kiểm tra tự động 100% ma trận cho cả 3 đề."""
    expected_p1 = [
        ("Bài 1", "NB"), ("Bài 1", "TH"),
        ("Bài 2", "NB"), ("Bài 2", "TH"),
        ("Bài 6", "NB"), ("Bài 7", "NB"),
        ("Bài 10", "NB"), ("Bài 10", "VD"),
        ("Bài 11", "NB"), ("Bài 12", "NB"),
        ("Bài 15", "NB"), ("Bài 15", "VD"),
    ]
    expected_p2_1 = [("Bài 4", "NB"), ("Bài 5", "NB"), ("Bài 6", "NB"), ("Bài 7", "TH")]
    expected_p2_2 = [("Bài 10", "NB"), ("Bài 10", "TH"), ("Bài 11", "TH"), ("Bài 12", "TH")]
    expected_p3 = [("Bài 2", "VD"), ("Bài 11", "NB"), ("Bài 12", "NB"), ("Bài 15", "TH")]
    expected_p4 = [("Bài 8", "VD"), ("Bài 13", "TH"), ("Bài 15", "VD")]

    seen_stems = set()
    for ex in ALL_EXAMS:
        code = ex["exam_code"]
        assert [(q["lesson"], q["level"]) for q in ex["p1"]] == expected_p1, f"P1 mismatch in {code}"
        assert [(it[3], it[4]) for it in ex["p2"][0]["items"]] == expected_p2_1, f"P2-1 mismatch in {code}"
        assert [(it[3], it[4]) for it in ex["p2"][1]["items"]] == expected_p2_2, f"P2-2 mismatch in {code}"
        assert [(q["lesson"], q["level"]) for q in ex["p3"]] == expected_p3, f"P3 mismatch in {code}"
        assert [(q["lesson"], q["level"]) for q in ex["p4"]] == expected_p4, f"P4 mismatch in {code}"

        # Verify score totals by level
        score = {"NB": 0.0, "TH": 0.0, "VD": 0.0}
        for q in ex["p1"]:
            score[q["level"]] += 0.25
            assert q["stem"] not in seen_stems, f"Duplicate P1 stem: {q['stem']}"
            seen_stems.add(q["stem"])
        for q in ex["p2"]:
            for it in q["items"]:
                score[it[4]] += 0.25
                assert it[1] not in seen_stems, f"Duplicate P2 item: {it[1]}"
                seen_stems.add(it[1])
        for q in ex["p3"]:
            score[q["level"]] += 0.5
            assert q["stem"] not in seen_stems, f"Duplicate P3 stem: {q['stem']}"
            seen_stems.add(q["stem"])
        for q in ex["p4"]:
            score[q["level"]] += 1.0
            assert q["stem"] not in seen_stems, f"Duplicate P4 stem: {q['stem']}"
            seen_stems.add(q["stem"])

        assert abs(score["NB"] - 4.0) < 1e-9, f"NB score {score['NB']} != 4.0 in {code}"
        assert abs(score["TH"] - 3.0) < 1e-9, f"TH score {score['TH']} != 3.0 in {code}"
        assert abs(score["VD"] - 3.0) < 1e-9, f"VD score {score['VD']} != 3.0 in {code}"
    print("OK: Tat ca 3 de (Ma 111, 112, 113) khop 100% ma tran (4,0 NB - 3,0 TH - 3,0 VD = 10,0 diem) va khong trung lap!")

if __name__ == "__main__":
    verify_matrix()
