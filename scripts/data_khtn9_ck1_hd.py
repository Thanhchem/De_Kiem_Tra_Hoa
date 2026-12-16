# -*- coding: utf-8 -*-
"""
Dữ liệu chuẩn hóa (Đề + Đáp án + Lời giải chi tiết) cho:
HƯỚNG DẪN ÔN TẬP KIỂM TRA ĐỊNH KÌ CUỐI KÌ I
MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9

Gồm 42 câu hỏi:
- I. TRẮC NGHIỆM KHÁCH QUAN:
  + Phần 1: 24 câu trắc nghiệm nhiều lựa chọn (Câu 1 -> Câu 24)
  + Phần 2: 4 câu trắc nghiệm chọn đúng – sai (Câu 1 -> Câu 4)
  + Phần 3: 4 câu trắc nghiệm trả lời ngắn (Câu 1 -> Câu 4)
- II. TỰ LUẬN: 4 câu (Câu 1 -> Câu 4)
- III. BÀI TẬP LÀM THÊM: 6 bài (Bài 1 -> Bài 6)

Quy ước inline: **đậm**, _nghiêng_, ~chỉ số dưới~, ^chỉ số trên^ (không lồng ** trong _, không dùng ~ đơn lẻ).
"""

# ==============================================================================
# I. PHẦN 1: 24 CÂU TRẮC NGHIỆM NHIỀU LỰA CHỌN
# ==============================================================================
MCQ_LIST = [
    {
        "num": 1,
        "q": "Khi chiếu một chùm ánh sáng trắng hẹp của Mặt Trời đi qua một lăng kính thủy tinh, dải màu thu được trên màn chắn có đặc điểm sắp xếp như thế nào từ phía đỉnh lăng kính xuống phía đáy lăng kính?",
        "opts": [
            "A. Gồm bảy dải màu riêng biệt cách nhau bởi các khoảng tối rõ rệt.",
            "B. Chuyển tiếp liên tục từ màu tím ở phía trên xuống màu đỏ ở phía dưới.",
            "C. Chỉ xuất hiện ba vùng màu cơ bản là đỏ, lục và lam tách rời nhau.",
            "D. Chuyển tiếp liên tục từ màu đỏ ở phía trên xuống màu tím ở phía dưới."
        ],
        "ans": "D",
        "sol": ["Khi qua lăng kính, tia đỏ bị lệch ít nhất (nằm phía trên gần đỉnh lăng kính), tia tím bị lệch nhiều nhất (nằm phía dưới gần đáy lăng kính), tạo dải màu **chuyển tiếp liên tục từ đỏ ở trên xuống tím ở dưới**. Chọn **D**."]
    },
    {
        "num": 2,
        "q": "Công thức cấu tạo của một hợp chất cho biết:",
        "opts": [
            "A. thành phần phân tử.",
            "B. trật tự liên kết giữa các nguyên tử trong phân tử.",
            "C. cách thức liên kết và trật tự liên kết giữa các nguyên tử trong phân tử.",
            "D. thành phần phân tử và sự tham gia liên kết với các hợp chất khác."
        ],
        "ans": "C",
        "sol": ["Công thức cấu tạo biểu diễn đầy đủ thành phần nguyên tử, **cách thức liên kết (liên kết đơn, đôi, ba) và trật tự liên kết giữa các nguyên tử trong phân tử**. Chọn **C**."]
    },
    {
        "num": 3,
        "q": "Ethylene không có phản ứng nào sau đây?",
        "opts": [
            "A. Tác dụng với NaOH.",
            "B. Tác dụng với H~2~ (xúc tác Ni, đun nóng).",
            "C. Làm nhạt màu dung dịch Br~2~.",
            "D. Cháy trong không khí."
        ],
        "ans": "A",
        "sol": ["Ethylene (C~2~H~4~) là alkene, có phản ứng cháy, cộng H~2~ (Ni, t°), cộng Br~2~ làm mất màu nước bromine và phản ứng trùng hợp, nhưng **không tác dụng với dung dịch base NaOH**. Chọn **A**."]
    },
    {
        "num": 4,
        "q": "Tính trạng chỉ được biểu hiện ra kiểu hình khi cơ thể có kiểu gene đồng hợp lặn được gọi là:",
        "opts": ["A. tính trạng trội.", "B. tính trạng lặn.", "C. kiểu gene.", "D. nhân tố di truyền."],
        "ans": "B",
        "sol": ["**Tính trạng lặn** chỉ biểu hiện thành kiểu hình khi ở trạng thái đồng hợp lặn (aa), bị che khuất ở trạng thái dị hợp (Aa). Chọn **B**."]
    },
    {
        "num": 5,
        "q": "Gene là:",
        "opts": [
            "A. một đoạn của phân tử DNA có chức năng di truyền xác định.",
            "B. một đoạn của phân tử DNA mang thông tin quy định một sản phẩm xác định.",
            "C. một đoạn của phân tử RNA có chức năng di truyền xác định.",
            "D. thông tin di truyền trực tiếp biểu hiện thành tính trạng."
        ],
        "ans": "B",
        "sol": ["Theo chương trình KHTN 9 mới, **gene là một đoạn của phân tử DNA mang thông tin quy định một sản phẩm xác định** (chuỗi polypeptide hoặc phân tử RNA). Chọn **B**."]
    },
    {
        "num": 6,
        "q": "Quá trình tái bản DNA có giai đoạn: Các nucleotide tự do trong môi trường tế bào liên kết với các nucleotide trên mỗi mạch khuôn của DNA theo nguyên tắc bổ sung: A liên kết với T bằng 2 liên kết hydrogen, G liên kết với C bằng 3 liên kết hydrogen. Đây là giai đoạn:",
        "opts": ["A. Chuẩn bị.", "B. 1.", "C. 2.", "D. 3."],
        "ans": "C",
        "sol": ["Quá trình tái bản DNA gồm 3 giai đoạn: Giai đoạn 1 (Khởi đầu – tháo xoắn, tách hai mạch); **Giai đoạn 2** (Kéo dài – các nucleotide tự do liên kết với từng mạch khuôn theo nguyên tắc bổ sung A–T, G–C); Giai đoạn 3 (Kết thúc – tạo 2 phân tử DNA con giống hệt nhau). Chọn **C**."]
    },
    {
        "num": 7,
        "q": "Vì sao hình dạng đặc trưng của NST thể hiện rõ nhất vào kì giữa của quá trình phân bào?",
        "opts": [
            "A. Vì kì này NST tồn tại thành từng cặp tương đồng trên mặt phẳng xích đạo của thoi phân bào.",
            "B. Vì kì này các NST thể hiện các dạng đặc trưng như dạng que, chữ V, chữ X hoặc hình hạt.",
            "C. Vì kì này các NST đang ở dạng sợi mảnh duỗi xoắn cực đại trong nhân tế bào.",
            "D. Vì kì này các NST ở trạng thái kép và đóng xoắn cực đại thể hiện hình dạng đặc trưng."
        ],
        "ans": "D",
        "sol": ["Vào kì giữa của quá trình phân bào, mỗi NST đang ở **trạng thái kép (gồm 2 chromatid chị em dính nhau ở tâm động) và đóng xoắn cực đại** (ngắn và dày nhất) nên quan sát được hình dạng, kích thước đặc trưng rõ nhất. Chọn **D**."]
    },
    {
        "num": 8,
        "q": "Để cố định và giữ mẫu vật (như tế bào biểu bì vảy hành hoặc tiêu bản nhiễm sắc thể) trên bàn kính khi quan sát dưới kính hiển vi, ta sử dụng bộ dụng cụ nào?",
        "opts": [
            "A. Lam kính (phiến kính) và lamen (lá kính).",
            "B. Ống nghiệm và kẹp gỗ.",
            "C. Bình tam giác và phễu lọc.",
            "D. Bát sứ và chày cối sứ."
        ],
        "ans": "A",
        "sol": ["Khi làm tiêu bản hiển vi, người ta đặt mẫu vật lên **lam kính (phiến kính)** và đậy lên bằng **lamen (lá kính)** rồi kẹp cố định trên bàn kính. Chọn **A**."]
    },
    {
        "num": 9,
        "q": "Một vật có khối lượng m đang chuyển động với tốc độ v. Biểu thức tính động năng W~đ~ của vật là:",
        "opts": ["A. W~đ~ = (1/2)mv^2^.", "B. W~đ~ = 2mv^2^.", "C. W~đ~ = mv^2^.", "D. W~đ~ = (1/2)m^2^v."],
        "ans": "A",
        "sol": ["Biểu thức tính động năng của vật khối lượng m chuyển động với tốc độ v: **W~đ~ = (1/2)mv^2^**. Chọn **A**."]
    },
    {
        "num": 10,
        "q": "Đơn vị đo công suất trong hệ đo lường quốc tế (SI) là:",
        "opts": ["A. Joule (J).", "B. Watt (W).", "C. Newton (N).", "D. Pascal (Pa)."],
        "ans": "B",
        "sol": ["Trong hệ SI, đơn vị công suất là **Watt (W)** (1 W = 1 J/s). Joule là đơn vị công/năng lượng, Newton là đơn vị lực, Pascal là đơn vị áp suất. Chọn **B**."]
    },
    {
        "num": 11,
        "q": "Khi một tia sáng truyền xiên góc từ không khí vào nước thì góc khúc xạ r và góc tới i có mối quan hệ nào sau đây?",
        "opts": ["A. r > i.", "B. r = i.", "C. r = 90°.", "D. r < i."],
        "ans": "D",
        "sol": ["Khi tia sáng truyền xiên góc từ môi trường có chiết suất nhỏ (không khí, n ≈ 1) sang môi trường có chiết suất lớn hơn (nước, n ≈ 1,33), tia khúc xạ lệch lại gần pháp tuyến nên **r < i**. Chọn **D**."]
    },
    {
        "num": 12,
        "q": "Điểm nằm trên trục chính của thấu kính hội tụ mà mọi tia sáng tới song song với trục chính sau khi qua thấu kính đều hội tụ tại đó được gọi là:",
        "opts": [
            "A. quang tâm của thấu kính.",
            "B. tiêu điểm ảnh chính của thấu kính.",
            "C. tiêu cự của thấu kính.",
            "D. tâm đối xứng của vật."
        ],
        "ans": "B",
        "sol": ["Mọi tia tới song song với trục chính của thấu kính hội tụ cho tia ló đi qua **tiêu điểm ảnh chính (F')** của thấu kính. Chọn **B**."]
    },
    {
        "num": 13,
        "q": "Khi chiếu một chùm ánh sáng trắng hẹp của Mặt Trời đi qua một lăng kính thủy tinh, trên màn chắn đặt phía sau lăng kính ta thu được dải màu biến thiên liên tục từ đỏ đến tím. Hiện tượng này chứng tỏ:",
        "opts": [
            "A. lăng kính đã nhuộm màu cho chùm ánh sáng trắng.",
            "B. tốc độ truyền của mọi ánh sáng màu trong thủy tinh đều bằng nhau.",
            "C. tia sáng màu đỏ bị lệch về phía đáy lăng kính nhiều nhất.",
            "D. ánh sáng trắng là hỗn hợp của nhiều ánh sáng màu khác nhau."
        ],
        "ans": "D",
        "sol": ["Hiện tượng tán sắc ánh sáng chứng tỏ **ánh sáng trắng là hỗn hợp của nhiều ánh sáng đơn sắc có màu khác nhau** biến thiên liên tục từ đỏ đến tím. Chọn **D**."]
    },
    {
        "num": 14,
        "q": "Công thức nào sau đây biểu diễn đầy đủ thứ tự và cách thức liên kết giữa các nguyên tử trong phân tử hợp chất hữu cơ?",
        "opts": ["A. Công thức phân tử.", "B. Công thức thu gọn.", "C. Công thức cấu tạo.", "D. Công thức tổng quát."],
        "ans": "C",
        "sol": ["**Công thức cấu tạo** thể hiện rõ thứ tự và cách thức liên kết giữa tất cả các nguyên tử trong phân tử hợp chất hữu cơ. Chọn **C**."]
    },
    {
        "num": 15,
        "q": "Ethylene làm mất màu dung dịch bromine ở nhiệt độ thường là do trong phân tử ethylene có chứa:",
        "opts": [
            "A. liên kết đơn C–H rất bền vững.",
            "B. phân tử khối nhỏ hơn alkane.",
            "C. liên kết đôi C=C chứa 1 liên kết kém bền dễ bị đứt ra.",
            "D. nguyên tử hydrogen linh động."
        ],
        "ans": "C",
        "sol": ["Trong phân tử ethylene (CH~2~=CH~2~) có **liên kết đôi C=C gồm 1 liên kết bền và 1 liên kết kém bền dễ đứt ra** để tham gia phản ứng cộng với Br~2~: CH~2~=CH~2~ + Br~2~ → CH~2~Br–CH~2~Br. Chọn **C**."]
    },
    {
        "num": 16,
        "q": "Trong thí nghiệm lai một cặp tính trạng ở đậu Hà Lan, khi lai hai cây đậu Hà Lan thuần chủng có hoa đỏ và hoa trắng với nhau, đời con F~1~ đều có hoa đỏ. Phát biểu nào sau đây là đúng?",
        "opts": [
            "A. Hoa đỏ và hoa trắng là một cặp tính trạng giống nhau.",
            "B. Hoa đỏ và hoa trắng là một cặp kiểu gene.",
            "C. Hoa đỏ và hoa trắng là một cặp tính trạng tương phản.",
            "D. Hoa đỏ và hoa trắng là một cặp nhân tố di truyền."
        ],
        "ans": "C",
        "sol": ["Hai trạng thái biểu hiện trái ngược nhau của cùng một loại tính trạng màu sắc hoa (hoa đỏ và hoa trắng) được gọi là **một cặp tính trạng tương phản**. Chọn **C**."]
    },
    {
        "num": 17,
        "q": "Gene là gì?",
        "opts": [
            "A. Gene là một đoạn của phân tử DNA mang thông tin di truyền quy định một sản phẩm nhất định.",
            "B. Gene là một loại protein có chức năng cấu tạo nên tế bào.",
            "C. Gene là cấu trúc nằm trong tế bào chất, có chức năng cung cấp năng lượng.",
            "D. Gene là một loại RNA có chức năng vận chuyển các chất trong tế bào."
        ],
        "ans": "A",
        "sol": ["**Gene là một đoạn của phân tử DNA mang thông tin di truyền quy định một sản phẩm nhất định** (chuỗi polypeptide hoặc RNA). Chọn **A**."]
    },
    {
        "num": 18,
        "q": "Quan sát sơ đồ quá trình tái bản DNA (Hình 39.1), mô tả nào sau đây đúng về quá trình tái bản DNA?",
        "img": "cau18_tai_ban_dna.png",
        "img_w": 8.6,
        "opts": [
            "A. DNA tháo xoắn, hai mạch đơn tách nhau; các nucleotide tự do liên kết với từng mạch đơn theo nguyên tắc bổ sung (A–T, G–C).",
            "B. DNA tháo xoắn, hai mạch đơn tách nhau; các nucleotide tự do liên kết ngẫu nhiên với từng mạch đơn.",
            "C. DNA tháo xoắn, các nucleotide tự do liên kết ngẫu nhiên với từng mạch đơn.",
            "D. DNA tháo xoắn, các nucleotide tự do liên kết với từng mạch đơn theo nguyên tắc bổ sung (A–U, G–C)."
        ],
        "ans": "A",
        "sol": ["Trong tái bản DNA, phân tử DNA mẹ tháo xoắn và tách thành 2 mạch đơn làm khuôn; enzyme DNA polymerase lắp ghép các nucleotide tự do theo **nguyên tắc bổ sung A–T, G–C** tạo thành 2 phân tử DNA con giống nhau và giống DNA mẹ. Chọn **A**."]
    },
    {
        "num": 19,
        "q": "Quan sát hình ảnh nhiễm sắc thể ở kì giữa (Hình 42.2), nhận xét nào sau đây đúng về hình dạng nhiễm sắc thể?",
        "img": "cau19_hinh_dang_nst.png",
        "img_w": 5.8,
        "opts": [
            "A. Vị trí tâm động quyết định độ dài tương đối của hai cánh nhiễm sắc thể.",
            "B. Tâm động luôn nằm chính giữa nên hai cánh nhiễm sắc thể luôn bằng nhau.",
            "C. Nhiễm sắc thể chỉ có một cánh ở mỗi phía của tâm động.",
            "D. Hình dạng nhiễm sắc thể không phụ thuộc vào vị trí tâm động."
        ],
        "ans": "A",
        "sol": ["Tùy vị trí của tâm động (ở đầu mút, gần đầu mút, lệch tâm hay chính giữa) mà độ dài tương đối hai cánh NST khác nhau, tạo nên các hình dạng đặc trưng (hình que, hình hạt, chữ V, chữ X). Chọn **A**."]
    },
    {
        "num": 20,
        "q": "Trong môn Khoa học tự nhiên 9, dụng cụ nào sau đây được dùng để thực hiện thí nghiệm tán sắc ánh sáng?",
        "opts": ["A. Kính lúp.", "B. Thấu kính hội tụ.", "C. Lăng kính.", "D. Thấu kính phân kì."],
        "ans": "C",
        "sol": ["**Lăng kính** là dụng cụ quang học dùng để phân tích (tán sắc) chùm ánh sáng trắng thành dải màu cầu vồng từ đỏ đến tím. Chọn **C**."]
    },
    {
        "num": 21,
        "q": "Trong biểu thức tính thế năng trọng trường W~t~ = P.h, đơn vị của thế năng W~t~ trong hệ SI là:",
        "opts": ["A. Jun.", "B. Oát.", "C. Niutơn.", "D. mét."],
        "ans": "A",
        "sol": ["Thế năng là một dạng năng lượng nên đơn vị trong hệ SI là **Jun (J)**. Chọn **A**."]
    },
    {
        "num": 22,
        "q": "Dãy nào sau đây chỉ gồm các đơn vị đo công suất?",
        "opts": ["A. W, J, kJ.", "B. MJ, MW, HP.", "C. kW, kWh, MW.", "D. W, kW, HP."],
        "ans": "D",
        "sol": ["**W (Watt), kW (kilowatt), HP (mã lực)** đều là đơn vị đo công suất (lưu ý J, kJ, MJ và kWh là đơn vị của công/năng lượng). Chọn **D**."]
    },
    {
        "num": 23,
        "q": "Vì tốc độ ánh sáng trong các môi trường trong suốt như nước hay thủy tinh luôn nhỏ hơn tốc độ ánh sáng trong không khí nên chiết suất của các môi trường này luôn có giá trị như thế nào?",
        "opts": ["A. Nhỏ hơn 1.", "B. Lớn hơn 1.", "C. Nhỏ hơn 0.", "D. Bằng 0."],
        "ans": "B",
        "sol": ["Chiết suất n = c / v. Vì tốc độ ánh sáng trong nước, thủy tinh v < c (tốc độ trong chân không/không khí) nên chiết suất luôn **lớn hơn 1**. Chọn **B**."]
    },
    {
        "num": 24,
        "q": "Trong cấu tạo của thấu kính, điểm O nằm chính giữa thấu kính mà mọi tia sáng đi qua nó đều truyền thẳng không bị đổi hướng được gọi là gì?",
        "opts": ["A. Đỉnh thấu kính.", "B. Quang tâm.", "C. Tiêu điểm chính.", "D. Tiêu cự."],
        "ans": "B",
        "sol": ["**Quang tâm O** là điểm chính giữa của thấu kính mỏng, mọi tia sáng đi qua quang tâm O đều truyền thẳng không bị đổi hướng. Chọn **B**."]
    }
]

# ==============================================================================
# I. PHẦN 2: 4 CÂU TRẮC NGHIỆM CHỌN ĐÚNG – SAI
# ==============================================================================
TF_LIST = [
    {
        "num": 1,
        "q": "Một chai rượu nếp trên nhãn có ghi 45°. Hãy xác định tính Đúng hoặc Sai của các phát biểu sau:",
        "items": [
            ("a) Công thức cấu tạo của ethylic alcohol là CH~3~–CH~2~–OH, do có nhóm –OH nên ethylic alcohol có khả năng tác dụng với các kim loại đứng trước H để giải phóng khí H~2~.", "Sai"),
            ("b) Phương pháp điều chế ethanol từ ethylene thường được dùng để sản xuất cồn công nghiệp thay vì dùng để pha chế rượu uống do có thể lẫn tạp chất độc hại.", "Đúng"),
            ("c) Kí hiệu 45° có nghĩa là trong 100 mL rượu nếp đó có chứa 45 gam ethylic alcohol nguyên chất.", "Sai"),
            ("d) Ethylic alcohol là chất lỏng không màu, nhẹ hơn nước và tan vô hạn trong nước.", "Đúng")
        ],
        "sol": [
            "- **a) Sai:** Ethylic alcohol chỉ phản ứng với **kim loại kiềm** (Na, K...) giải phóng H~2~, không tác dụng với mọi kim loại đứng trước H (như Mg, Zn, Fe...).",
            "- **b) Đúng:** Ethanol tổng hợp từ ethylene có thể lẫn tạp chất độc hại nên dùng trong công nghiệp (dung môi, nhiên liệu, sát khuẩn), không dùng pha rượu uống.",
            "- **c) Sai:** Kí hiệu 45° có nghĩa là trong 100 mL rượu nếp có chứa **45 mL** (không phải 45 gam) ethylic alcohol nguyên chất.",
            "- **d) Đúng:** Ethylic alcohol lỏng, không màu, khối lượng riêng 0,789 g/cm^3^ (nhẹ hơn nước) và tan vô hạn trong nước."
        ]
    },
    {
        "num": 2,
        "q": "Ethylic alcohol (ethanol) là một chất được sử dụng phổ biến trong đời sống như làm dung môi, sát khuẩn và làm nhiên liệu. Trong các nhận định về ethylic alcohol sau, nhận định nào đúng (Đ), nhận định nào sai (S)?",
        "items": [
            ("a) Ethylic alcohol có phản ứng cháy trong oxygen tạo thành carbon dioxide và nước; tác dụng với sodium giải phóng khí hydrogen.", "Đúng"),
            ("b) Ethylic alcohol có thể được điều chế bằng cách lên men tinh bột hoặc cho ethylene tác dụng với nước (xúc tác acid).", "Đúng"),
            ("c) Độ cồn cho biết số mL ethylic alcohol nguyên chất có trong 100 mL dung dịch ở 20 °C. Ví dụ trong 100 mL cồn 90° có 9 mL ethylic alcohol.", "Sai"),
            ("d) Ethylic alcohol là chất lỏng, không màu, có mùi đặc trưng, tan vô hạn trong nước, nặng hơn nước, có nhiệt độ sôi khoảng 78,3 °C.", "Sai")
        ],
        "sol": [
            "- **a) Đúng:** C~2~H~5~OH + 3O~2~ → (t°) 2CO~2~ + 3H~2~O; 2C~2~H~5~OH + 2Na → 2C~2~H~5~ONa + H~2~↑.",
            "- **b) Đúng:** Hai phương pháp điều chế phổ biến là lên men tinh bột/đường và cộng nước vào ethylene (xúc tác H~2~SO~4~ loãng, t°).",
            "- **c) Sai:** Trong 100 mL cồn 90° có **90 mL** ethylic alcohol nguyên chất (không phải 9 mL).",
            "- **d) Sai:** Ethylic alcohol **nhẹ hơn nước** (D = 0,789 g/mL < 1 g/mL), không phải nặng hơn nước."
        ]
    },
    {
        "num": 3,
        "q": "Carbohydrate là nhóm hợp chất hữu cơ có vai trò quan trọng đối với đời sống sinh vật và được ứng dụng rộng rãi trong sản xuất. Trong các nhận định về carbohydrate sau, nhận định nào đúng (Đ), nhận định nào sai (S)?",
        "items": [
            ("a) Tinh bột và cellulose đều có thể tham gia phản ứng thủy phân tạo thành glucose. Hồ tinh bột tác dụng với dung dịch iodine tạo màu đỏ gạch.", "Sai"),
            ("b) Phương trình hóa học của phản ứng thủy phân hoàn toàn tinh bột được biểu diễn như sau: (C~6~H~10~O~5~)~n~ + nH~2~O → (Enzyme hoặc acid, t°) nC~6~H~12~O~6~.", "Đúng"),
            ("c) Carbohydrate là hợp chất hữu cơ được cấu tạo từ ba nguyên tố carbon, hydrogen và oxygen. Công thức chung của carbohydrate thường được biểu diễn là C~n~(H~2~O)~m~.", "Đúng"),
            ("d) Glucose là chất dinh dưỡng quan trọng đối với người và động vật, cung cấp năng lượng cho cơ thể. Saccharose được sử dụng làm nguyên liệu quan trọng trong công nghiệp sản xuất bánh kẹo, nước giải khát và thực phẩm.", "Đúng")
        ],
        "sol": [
            "- **a) Sai:** Hồ tinh bột tác dụng với dung dịch iodine tạo màu **xanh tím** đặc trưng (không phải màu đỏ gạch).",
            "- **b) Đúng:** Thủy phân hoàn toàn tinh bột nhờ xúc tác enzyme hoặc acid đun nóng thu được glucose.",
            "- **c) Đúng:** Carbohydrate gồm 3 nguyên tố C, H, O với công thức chung C~n~(H~2~O)~m~.",
            "- **d) Đúng:** Glucose cung cấp năng lượng trực tiếp cho tế bào; saccharose là đường ăn phổ biến trong công nghiệp thực phẩm."
        ]
    },
    {
        "num": 4,
        "q": "Nhận xét các nhận định về carbohydrate dưới đây:",
        "items": [
            ("a) Thủy phân hoàn toàn tinh bột hoặc cellulose trong môi trường acid đều thu được sản phẩm cuối cùng là saccharose.", "Sai"),
            ("b) Để nhận biết hồ tinh bột, người ta thường dùng dung dịch iodine (I~2~) vì tạo ra dung dịch màu xanh tím đặc trưng.", "Đúng"),
            ("c) Glucose và saccharose đều thuộc nhóm hợp chất hữu cơ lipid.", "Sai"),
            ("d) Glucose tham gia phản ứng tráng bạc (tác dụng với dung dịch AgNO~3~/NH~3~) tạo ra lớp bạc kim loại sáng bóng.", "Đúng")
        ],
        "sol": [
            "- **a) Sai:** Thủy phân hoàn toàn tinh bột hoặc cellulose đều thu được sản phẩm cuối cùng là **glucose** (C~6~H~12~O~6~).",
            "- **b) Đúng:** Phản ứng màu xanh tím với I~2~ là phản ứng đặc trưng nhận biết hồ tinh bột.",
            "- **c) Sai:** Glucose và saccharose thuộc nhóm **carbohydrate** (không phải lipid).",
            "- **d) Đúng:** Glucose có phản ứng tráng bạc: C~6~H~12~O~6~ + Ag~2~O → (NH~3~, t°) C~6~H~12~O~7~ + 2Ag↓."
        ]
    }
]

# ==============================================================================
# I. PHẦN 3: 4 CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN
# ==============================================================================
SHORT_LIST = [
    {
        "num": 1,
        "q": "Đốt cháy hoàn toàn 1,5 kg than đá chứa 72% carbon về khối lượng (phần còn lại là tạp chất không cháy). Tính khối lượng khí CO~2~ (theo đơn vị kg) phát thải vào không khí. (Cho C = 12, O = 16).",
        "ans": "3,96",
        "sol": [
            "Khối lượng carbon nguyên chất trong 1,5 kg than đá: m~C~ = 1,5 × 72% = 1,08 kg.",
            "PTHH: C + O~2~ → (t°) CO~2~.",
            "Theo tỉ lệ khối lượng (12 kg C tạo 44 kg CO~2~): m~CO2~ = 1,08 × (44 / 12) = **3,96** (kg)."
        ]
    },
    {
        "num": 2,
        "q": "Nhằm tận dụng nguồn chất thải chăn nuôi, hạn chế việc chặt phá rừng lấy củi và góp phần bảo vệ môi trường, một trang trại đã xây dựng hệ thống hầm biogas để sản xuất khí đốt phục vụ sinh hoạt và chăn nuôi. Thành phần chính của khí biogas là methane (CH~4~), thuộc dãy alkane. Trong một ngày, trang trại thu hồi và sử dụng 80 gam methane từ hệ thống biogas để phục vụ hoạt động đun nấu. Biết rằng khi đốt cháy hoàn toàn 1 mol methane tỏa ra nhiệt lượng 890 kJ. Nhiệt lượng tỏa ra khi đốt cháy hoàn toàn lượng methane trên là bao nhiêu kJ? _(Cho nguyên tử khối: C = 12; H = 1)._",
        "ans": "4450",
        "sol": [
            "Khối lượng mol của CH~4~: M~CH4~ = 12 + 4 × 1 = 16 g/mol.",
            "Số mol methane: n~CH4~ = 80 / 16 = 5 mol.",
            "Nhiệt lượng tỏa ra: Q = 5 × 890 = **4450** (kJ)."
        ]
    },
    {
        "num": 3,
        "q": "Một gia đình đốt 4 kg than đá mỗi ngày với hệ số phát thải CO~2~ là 2,5 kg/kg. Dựa trên số liệu này, nếu chuyển sang dùng bếp năng lượng mặt trời giúp giảm 60% lượng than đốt, lượng CO~2~ giảm được mỗi ngày là bao nhiêu kg?",
        "ans": "6",
        "sol": [
            "Lượng khí CO~2~ phát thải ban đầu mỗi ngày: 4 × 2,5 = 10 kg.",
            "Lượng CO~2~ giảm được khi giảm 60% lượng than đốt: 10 × 60% = **6** (kg)."
        ]
    },
    {
        "num": 4,
        "q": "Một nhà máy nhiệt điện chạy bằng than đá tiêu thụ hết 500 tấn than trong một ngày để phát điện. Biết rằng khi đốt cháy hoàn toàn 1 tấn than đá loại này sẽ thải ra môi trường khoảng 2,86 tấn khí CO~2~ (tác nhân chính gây hiệu ứng nhà kính). Khối lượng khí CO~2~ (tính theo đơn vị tấn) mà nhà máy này thải ra môi trường trong một ngày là bao nhiêu?",
        "ans": "1430",
        "sol": ["Khối lượng khí CO~2~ thải ra trong một ngày: 500 × 2,86 = **1430** (tấn)."]
    }
]

# ==============================================================================
# II. TỰ LUẬN (CÂU 1 -> CÂU 4)
# ==============================================================================
ESSAY_LIST = [
    {
        "num": 1,
        "q": "Quan sát sơ đồ quá trình dịch mã (Hình 40.4), em hãy cho biết dịch mã là gì?",
        "img": "tl_cau1_dich_ma.png",
        "img_w": 11.2,
        "lines": 5,
        "sol": [
            "- **Dịch mã** là quá trình tổng hợp **chuỗi polypeptide (protein)** diễn ra ở tế bào chất (tại ribosome), dựa trên trình tự các bộ ba nucleotide (codon) của phân tử **mRNA** làm khuôn.",
            "- Trong quá trình dịch mã, các phân tử **tRNA** mang các amino acid tương ứng đến ribosome khớp bổ sung với các bộ ba trên mRNA để lắp ghép thành chuỗi polypeptide hoàn chỉnh (gồm 3 giai đoạn: Khởi đầu → Kéo dài → Kết thúc tại mã kết thúc như UGA, UAA, UAG)."
        ]
    },
    {
        "num": 2,
        "q": "Mã di truyền là gì? Nêu đặc điểm của mã di truyền.",
        "lines": 6,
        "sol": [
            "- **Mã di truyền:** Là mật mã sinh học quy định trình tự sắp xếp các amino acid trong chuỗi polypeptide tương ứng với trình tự các nucleotide trên gene (DNA) và mRNA.",
            "- **Các đặc điểm cơ bản của mã di truyền:**",
            "  1. **Là mã bộ ba:** Cứ 3 nucleotide đứng kế tiếp nhau trên mạch khuôn DNA (hay trên mRNA – gọi là codon) quy định một amino acid (tạo ra 4^3^ = 64 bộ ba, trong đó 61 bộ ba mã hóa 20 loại amino acid và 3 bộ ba kết thúc UAA, UAG, UGA; bộ ba mở đầu là AUG mã hóa Methionine).",
            "  2. **Được đọc liên tục** từ một điểm xác định theo từng bộ ba, không gối lên nhau.",
            "  3. **Tính phổ biến:** Tất cả các loài sinh vật đều dùng chung một bộ mã di truyền (trừ một vài ngoại lệ rất nhỏ).",
            "  4. **Tính đặc hiệu:** Một bộ ba chỉ mã hóa cho một loại amino acid duy nhất.",
            "  5. **Tính thoái hóa:** Nhiều bộ ba khác nhau có thể cùng mã hóa cho một loại amino acid (trừ AUG và UGG)."
        ]
    },
    {
        "num": 3,
        "q": "a) Trong bài thực hành đo tiêu cự của thấu kính hội tụ bằng phương pháp dựng ảnh thật của một vật sáng có kích thước bằng vật thật (d = d' = 2f), hãy nêu ngắn gọn các bước tiến hành thí nghiệm và công thức tính tiêu cự f của thấu kính.\nb) Nêu một ví dụ thực tế chứng tỏ việc đốt cháy các nhiên liệu hóa thạch (than đá, xăng, dầu mỏ, khí tự nhiên...) có thể gây ô nhiễm môi trường và cho biết tác hại cụ thể của ví dụ đó.",
        "lines": 7,
        "sol": [
            "**a) Các bước đo tiêu cự thấu kính hội tụ (phương pháp d = d' = 2f):**",
            "- **Bước 1:** Đo chiều cao h của vật sáng (chữ F hoặc khe sáng trên đèn chiếu).",
            "- **Bước 2:** Bố trí vật sáng, thấu kính hội tụ và màn hứng ảnh thẳng hàng trên giá quang học (trục chính đi qua tâm vật và màn).",
            "- **Bước 3:** Dịch chuyển đồng thời vật và màn sao cho giữ khoảng cách d = d' đến khi thu được trên màn một **ảnh thật, ngược chiều, rõ nét và có kích thước bằng đúng vật (h' = h)**.",
            "- **Bước 4:** Đo khoảng cách L giữa vật và màn (L = d + d' = 4f), lặp lại phép đo 3 lần lấy giá trị trung bình.",
            "- **Công thức tính tiêu cự:** **f = (d + d') / 4 = L / 4**.",
            "**b) Ví dụ thực tế về ô nhiễm từ nhiên liệu hóa thạch và tác hại:**",
            "- **Ví dụ:** Khí thải từ các phương tiện giao thông chạy xăng, dầu diesel hoặc từ các nhà máy nhiệt điện đốt than thải ra lượng lớn khí CO~2~, SO~2~, NO~x~, CO và bụi mịn PM~2.5~.",
            "- **Tác hại cụ thể:** Gây hiệu ứng nhà kính làm biến đổi khí hậu (nóng lên toàn cầu, băng tan, thiên tai cực đoan); khí SO~2~, NO~x~ gây **mưa acid** phá hủy mùa màng, công trình xây dựng và hủy hoại hệ sinh thái nước; bụi mịn và khí độc gây các bệnh nguy hiểm về đường hô hấp và tim mạch cho con người."
        ]
    },
    {
        "num": 4,
        "q": "a) Khi sử dụng kính lúp đúng cách để đọc dòng chữ nhỏ, ảnh thu được có tính chất gì?\nb) Vào mùa lạnh, một số gia đình đốt củi hoặc than đá trong phòng kín để sưởi ấm và gặp sự cố ngạt khói hoặc ô nhiễm không khí trong nhà. Từ trải nghiệm hoặc thông tin thực tế đó, em hãy đề xuất tác hại của việc đốt cháy nhiên liệu hóa thạch trên.",
        "lines": 6,
        "sol": [
            "**a) Tính chất ảnh qua kính lúp khi sử dụng đúng cách:**",
            "- Đặt dòng chữ nhỏ trong khoảng tiêu cự (d < f) của kính lúp (thấu kính hội tụ có tiêu cự ngắn), ta thu được **ảnh ảo, cùng chiều và lớn hơn vật**.",
            "**b) Tác hại của việc đốt củi, than đá trong phòng kín:**",
            "- Khi đốt trong phòng kín thiếu oxygen, nhiên liệu cháy không hoàn toàn sinh ra rất nhiều khí **carbon monoxide (CO)** không màu, không mùi nhưng cực độc; đồng thời tiêu thụ hết khí O~2~ trong phòng và thải ra khí CO~2~, SO~2~, bụi khói.",
            "- **Tác hại:** Gây ô nhiễm không khí nặng trong nhà, kích ứng mắt và đường hô hấp, gây **ngộ độc khí CO cấp tính** (đau đầu, chóng mặt, buồn nôn, mất ý thức, ngạt thở và có thể dẫn đến tử vong nhanh chóng), đồng thời tiềm ẩn nguy cơ cháy nổ rất cao."
        ]
    }
]

# ==============================================================================
# III. BÀI TẬP LÀM THÊM (BÀI 1 -> BÀI 6)
# ==============================================================================
EXTRA_LIST = [
    {
        "num": 1,
        "q": "Nêu ưu điểm và nhược điểm của năng lượng hóa thạch. Lấy ví dụ chứng tỏ việc đốt cháy các nhiên liệu hóa thạch có thể gây ô nhiễm môi trường.",
        "lines": 6,
        "sol": [
            "- **Ưu điểm của năng lượng hóa thạch:** Sẵn có với trữ lượng lớn, dễ khai thác, vận chuyển và dự trữ; công nghệ chuyển hóa thành điện năng/nhiệt năng đã rất hoàn thiện, tỏa nhiệt lượng cao, chi phí sản xuất tương đối rẻ và cung cấp nguồn điện ổn định không phụ thuộc thời tiết.",
            "- **Nhược điểm:** Là **nguồn năng lượng không tái tạo** (đang cạn kiệt dần); quá trình khai thác và đốt cháy phát thải lượng lớn khí nhà kính (CO~2~), khí độc (SO~2~, NO~x~, CO) và bụi mịn gây **ô nhiễm môi trường nghiêm trọng** và biến đổi khí hậu.",
            "- **Ví dụ:** Nhà máy nhiệt điện chạy than và xe cộ chạy xăng dầu xả khí SO~2~, NO~x~, CO~2~, bụi mịn PM~2.5~ gây khói bụi mù mịt ở các đô thị lớn, gây mưa acid và các bệnh viêm phổi, hen suyễn."
        ]
    },
    {
        "num": 2,
        "q": "Một vật sáng AB đặt trước thấu kính hội tụ có tiêu cự 10 cm, vật đặt cách thấu kính 7,5 cm. Hãy dựng ảnh của vật sáng AB và tính khoảng cách từ ảnh đến thấu kính.",
        "lines": 7,
        "sol_img": "bt_bai2_tkht_ao.png",
        "sol_img_w": 11.0,
        "sol": [
            "**Tóm tắt:** f = OF = OF' = 10 cm; d = OA = 7,5 cm. Vì d < f nên ảnh A'B' là **ảnh ảo, cùng chiều và lớn hơn vật**.",
            "**1. Dựng ảnh A'B' của vật sáng AB:**",
            "- Tia tới BI song song trục chính cho tia ló đi qua tiêu điểm ảnh chính F'.",
            "- Tia tới BO đi qua quang tâm O truyền thẳng.",
            "- Kéo dài hai tia ló về phía trước thấu kính, chúng cắt nhau tại ảnh ảo B'. Từ B' hạ đường vuông góc xuống trục chính cắt tại A', ta được ảnh ảo A'B'.",
            "__SOL_IMG__",
            "**2. Tính khoảng cách từ ảnh đến thấu kính (d' = OA'):**",
            "- Xét hai cặp tam giác đồng dạng:",
            "  + ΔOAB ∽ ΔOA'B' ⇒ A'B' / AB = OA' / OA = d' / d   (1).",
            "  + ΔF'OI ∽ ΔF'A'B' (với OI = AB) ⇒ A'B' / AB = F'A' / F'O = (OA' + OF') / OF' = (d' + f) / f   (2).",
            "- Từ (1) và (2) suy ra: d' / d = (d' + f) / f ⇒ d' / 7,5 = (d' + 10) / 10.",
            "- Giải phương trình: 10.d' = 7,5.d' + 75 ⇒ 2,5.d' = 75 ⇒ **d' = 30 cm**.",
            "- **Kết luận:** Ảnh A'B' là ảnh ảo, nằm cùng phía với vật và cách thấu kính **30 cm**."
        ]
    },
    {
        "num": 3,
        "q": "Một vật sáng AB đặt trước thấu kính hội tụ có tiêu cự 15 cm, vật đặt cách thấu kính 25 cm. Dịch chuyển vật đến gần thấu kính một đoạn 5 cm thì ảnh dịch chuyển một đoạn bằng bao nhiêu và dịch chuyển như thế nào?",
        "lines": 7,
        "sol": [
            "**Tóm tắt:** f = 15 cm; ban đầu d~1~ = 25 cm; sau khi dịch lại gần thấu kính 5 cm thì d~2~ = 25 - 5 = 20 cm. Vì d~1~ > f và d~2~ > f nên cả hai vị trí đều cho **ảnh thật**.",
            "- Với ảnh thật qua thấu kính hội tụ, từ hai cặp tam giác đồng dạng (ΔOAB ∽ ΔOA'B' và ΔF'OI ∽ ΔF'A'B') ta có hệ thức: d' / d = (d' - f) / f (hay 1/f = 1/d + 1/d').",
            "**1. Vị trí ảnh ban đầu (d~1~ = 25 cm):**",
            "- d~1~' / 25 = (d~1~' - 15) / 15 ⇒ 15.d~1~' = 25.d~1~' - 375 ⇒ 10.d~1~' = 375 ⇒ **d~1~' = 37,5 cm**.",
            "**2. Vị trí ảnh lúc sau (d~2~ = 20 cm):**",
            "- d~2~' / 20 = (d~2~' - 15) / 15 ⇒ 15.d~2~' = 20.d~2~' - 300 ⇒ 5.d~2~' = 300 ⇒ **d~2~' = 60 cm**.",
            "**3. Độ dịch chuyển của ảnh:**",
            "- Δd' = d~2~' - d~1~' = 60 - 37,5 = **22,5 cm**.",
            "- **Kết luận:** Ảnh dịch chuyển **ra xa thấu kính một đoạn 22,5 cm** (cùng chiều dịch chuyển của vật)."
        ]
    },
    {
        "num": 4,
        "q": "Viết các phương trình thực hiện dãy chuyển hóa:\nC~2~H~4~ → (1) C~2~H~5~OH → (2) CH~3~COOH → (3) CH~3~COOC~2~H~5~ → (4) CH~3~COOK",
        "lines": 6,
        "sol": [
            "(1) C~2~H~4~ + H~2~O → (H~2~SO~4~ loãng, t°) C~2~H~5~OH",
            "(2) C~2~H~5~OH + O~2~ → (men giấm) CH~3~COOH + H~2~O",
            "(3) CH~3~COOH + C~2~H~5~OH ⇌ (H~2~SO~4~ đặc, t°) CH~3~COOC~2~H~5~ + H~2~O",
            "(4) CH~3~COOC~2~H~5~ + KOH → (t°) CH~3~COOK + C~2~H~5~OH"
        ]
    },
    {
        "num": 5,
        "q": "Cho 12 gam acetic acid tác dụng với lượng sodium hydroxide 1 M vừa đủ.\na) Tính thể tích dung dịch sodium hydroxide 1 M cần dùng.\nb) Tính khối lượng muối tạo thành.",
        "lines": 6,
        "sol": [
            "- Số mol acetic acid (CH~3~COOH, M = 60): n~CH3COOH~ = 12 / 60 = **0,2 mol**.",
            "- Phương trình hóa học: CH~3~COOH + NaOH → CH~3~COONa + H~2~O.",
            "**a) Thể tích dung dịch NaOH 1 M cần dùng:**",
            "- Theo PTHH: n~NaOH~ = n~CH3COOH~ = 0,2 mol.",
            "- V~dd NaOH~ = n / C~M~ = 0,2 / 1 = **0,2 lít** (hay 200 mL).",
            "**b) Khối lượng muối sodium acetate (CH~3~COONa, M = 82) tạo thành:**",
            "- Theo PTHH: n~CH3COONa~ = n~CH3COOH~ = 0,2 mol.",
            "- m~CH3COONa~ = 0,2 × 82 = **16,4 gam**."
        ]
    },
    {
        "num": 6,
        "q": "Cho 50 gam đá vôi tác dụng hoàn toàn với 200 mL dung dịch acetic acid.\na) Tính thể tích khí thoát ra ở điều kiện chuẩn.\nb) Tính nồng độ mol của dung dịch acetic acid đã dùng.\nc) Tính khối lượng muối calcium acetate tạo thành.",
        "lines": 7,
        "sol": [
            "- Số mol đá vôi CaCO~3~ (M = 100): n~CaCO3~ = 50 / 100 = **0,5 mol**; V~dd~ = 200 mL = 0,2 lít.",
            "- Phương trình hóa học: 2CH~3~COOH + CaCO~3~ → (CH~3~COO)~2~Ca + CO~2~↑ + H~2~O.",
            "**a) Thể tích khí CO~2~ thoát ra ở điều kiện chuẩn (24,79 L/mol):**",
            "- Theo PTHH: n~CO2~ = n~CaCO3~ = 0,5 mol.",
            "- V~CO2~ = 0,5 × 24,79 = **12,395 lít**.",
            "**b) Nồng độ mol của dung dịch acetic acid đã dùng:**",
            "- Theo PTHH: n~CH3COOH~ = 2 × n~CaCO3~ = 2 × 0,5 = 1,0 mol.",
            "- C~M(CH3COOH)~ = n / V = 1,0 / 0,2 = **5 M**.",
            "**c) Khối lượng muối calcium acetate ((CH~3~COO)~2~Ca, M = 158) tạo thành:**",
            "- Theo PTHH: n~muối~ = n~CaCO3~ = 0,5 mol.",
            "- m~muối~ = 0,5 × 158 = **79 gam**."
        ]
    }
]
