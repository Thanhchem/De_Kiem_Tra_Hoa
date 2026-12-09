# -*- coding: utf-8 -*-
"""
Dữ liệu chuẩn hóa (Đề + Đáp án + Lời giải chi tiết) cho:
UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI
ĐỀ CƯƠNG ÔN TẬP KIỂM TRA HỌC KÌ I – MÔN: KHTN 8 – NĂM HỌC: 2026 - 2027

Gồm 100 câu hỏi:
- A. PHẦN TRẮC NGHIỆM KHÁCH QUAN:
  + Phần I:   60 câu trắc nghiệm nhiều lựa chọn (Câu 1 -> Câu 60)
  + Phần II:  2 câu trắc nghiệm Đúng – Sai (Câu 1 -> Câu 2)
  + Phần III: 23 câu trắc nghiệm trả lời ngắn (Câu 1 -> Câu 23, gồm đủ câu nối cột)
- PHẦN IV. TỰ LUẬN: 15 câu (Câu 1 -> Câu 15)

Quy ước inline: **đậm**, _nghiêng_, ~chỉ số dưới~, ^chỉ số trên^ (không lồng ** trong _, không dùng ~ đơn lẻ).
"""

# ==============================================================================
# PHẦN I: 60 CÂU TRẮC NGHIỆM NHIỀU LỰA CHỌN
# ==============================================================================
MCQ_LIST = [
    {
        "num": 1,
        "q": "Trong lao động sản xuất và sinh hoạt hằng ngày, người ta thường làm lưỡi dao, kim khâu, mũi khoan, ống hút cắm vào hộp sữa có đầu rất nhọn hoặc mỏng. Việc làm này dựa trên nguyên tắc vật lý nào?",
        "opts": [
            "A. Tăng diện tích bị ép S để làm giảm áp suất p giúp dụng cụ hoạt động dễ dàng.",
            "B. Giữ nguyên áp lực F và tăng diện tích bị ép S để làm tăng áp suất p.",
            "C. Giảm diện tích bị ép S nhằm làm tăng áp suất p sinh ra, giúp dụng cụ dễ dàng đâm xuyên hoặc cắt gọt vật.",
            "D. Giảm áp lực F và tăng diện tích bị ép S nhằm tạo ra áp lực vuông góc lớn hơn."
        ],
        "ans": "C",
        "sol": ["Theo công thức p = F / S, khi **giảm diện tích bị ép S** (mài mỏng, vót nhọn) thì **áp suất p tăng mạnh**, giúp dụng cụ dễ dàng cắt gọt hoặc đâm xuyên qua vật. Chọn **C**."]
    },
    {
        "num": 2,
        "q": "Một xe tăng có trọng lượng P~1~ = 350 000 N với tổng diện tích tiếp xúc của các bản xích với mặt đất là S~1~ = 1,5 m^2^. Một ô tô có trọng lượng P~2~ = 25 000 N với tổng diện tích tiếp xúc của các bánh xe với mặt đường là S~2~ = 250 cm^2^ (0,025 m^2^). Phát biểu nào sau đây giải thích đúng nhất lý do xe tăng nặng hơn ô tô rất nhiều nhưng lại không bị lún sâu và chạy được trên nền đất mềm?",
        "opts": [
            "A. Áp lực của xe tăng tác dụng lên mặt đường nhỏ hơn ô tô rất nhiều.",
            "B. Xe tăng có diện tích tiếp xúc lớn (1,5 m^2^), làm giảm áp suất tác dụng xuống đất (p~1~ ≈ 233 333 N/m^2^), nhỏ hơn áp suất của ô tô (p~2~ = 1 000 000 N/m^2^).",
            "C. Xe tăng sử dụng động cơ công suất lớn nên triệt tiêu được độ lún của nền đất lầy lội.",
            "D. Xe tăng có trọng lượng lớn làm diện tích bị ép tăng theo nên áp suất giảm đi."
        ],
        "ans": "B",
        "sol": [
            "Áp suất xe tăng tác dụng lên đất: p~1~ = 350 000 / 1,5 ≈ **233 333 N/m^2^**.",
            "Áp suất ô tô tác dụng lên đường: p~2~ = 25 000 / 0,025 = **1 000 000 N/m^2^**.",
            "Vì p~1~ < p~2~ (nhờ bản xích có diện tích tiếp xúc lớn) nên xe tăng không bị lún sâu trên nền đất mềm. Chọn **B**."
        ]
    },
    {
        "num": 3,
        "q": "Để tránh hiện tượng làm sụt lún đường ray hỏa khi tàu có trọng lượng rất lớn chạy qua, các kỹ sư xây dựng đường sắt đã ứng dụng nguyên tắc giảm áp suất bằng cách nào?",
        "opts": [
            "A. Đặt các thanh đường ray thép lên các thanh tà vẹt to nằm ngang nhằm làm tăng diện tích bị ép S tác dụng lên mặt đường đá/nền đất.",
            "B. Làm nhỏ kích thước các thanh tà vẹt để tập trung lực ép vuông góc xuống nền đất.",
            "C. Tăng trọng lượng các toa tàu để làm tăng lực ma sát và giảm diện tích tiếp xúc.",
            "D. Mài nhọn mặt tiếp xúc của bánh xe tàu hỏa với đường ray để giảm độ lún."
        ],
        "ans": "A",
        "sol": ["Đặt thanh ray lên các thanh tà vẹt bản rộng giúp **tăng diện tích bị ép S**, từ đó **giảm áp suất** của đoàn tàu tác dụng lên nền đất đá, chống sụt lún. Chọn **A**."]
    },
    {
        "num": 4,
        "q": "Các thợ lặn chuyên nghiệp khi lặn xuống độ sâu hàng chục mét dưới lòng đại dương bắt buộc phải mặc bộ quần áo lặn chịu áp suất cao chuyên dụng. Nguyên nhân chính là do:",
        "opts": [
            "A. Nhiệt độ dưới lòng biển rất cao làm tăng áp suất khí nén trong cơ thể.",
            "B. Chất lỏng gây ra áp suất theo mọi phương và áp suất này tăng dần theo độ sâu; ở độ sâu lớn áp suất nước biển cực lớn sẽ nén ép nguy hiểm đến cơ thể thợ lặn.",
            "C. Khối lượng riêng của người lớn hơn khối lượng riêng của nước biển làm thợ lặn bị chìm nhanh.",
            "D. Áp suất khí quyển trên mặt nước biển lớn hơn áp suất nước dưới đáy biển."
        ],
        "ans": "B",
        "sol": ["Chất lỏng gây ra áp suất theo mọi phương và tăng theo độ sâu (p = d.h). Càng xuống sâu, áp suất nước biển càng cực lớn nên thợ lặn cần bộ đồ chịu áp suất cao để bảo vệ cơ thể. Chọn **B**."]
    },
    {
        "num": 5,
        "q": "Một nhóm học sinh thiết kế phương án thí nghiệm khảo sát sự phụ thuộc của áp suất chất lỏng vào độ cao cột chất lỏng như sau: Dùng một ống hình trụ có đáy C và các lỗ thành A, B được bịt bằng màng cao su mỏng rồi nhúng chìm vào bình thủy tinh chứa nước. Hiện tượng nào sau đây chứng minh áp suất chất lỏng tăng khi độ sâu của cột chất lỏng tăng?",
        "opts": [
            "A. Khi di chuyển ống hình trụ tới các vị trí khác nhau ở cùng một độ sâu, độ lõm màng cao su bị phẳng ra.",
            "B. Khi nhấn ống hình trụ xuống vị trí sâu hơn trong nước, các màng cao su A, B, C bị biến dạng lõm vào trong nhiều hơn.",
            "C. Khi đưa ống hình trụ lên gần mặt nước, màng cao su ở đáy C bị phồng căng ra ngoài.",
            "D. Màng cao su ở thành bình bị biến dạng nhưng màng cao su ở đáy bình không thay đổi."
        ],
        "ans": "B",
        "sol": ["Khi nhấn ống xuống sâu hơn, áp suất nước tác dụng lên các màng cao su tăng mạnh khiến các màng cao su A, B, C **bị nén lõm vào trong nhiều hơn**. Chọn **B**."]
    },
    {
        "num": 6,
        "q": "Khi đi máy bay lúc cất cánh hoặc hạ cánh nhanh, hay khi đi ô tô di chuyển lên vùng núi cao, hành khách thường có cảm giác bị ù tai hoặc thấy tiếng “lụp bụp” trong tai. Cơ sở khoa học giải thích hiện tượng này là gì?",
        "opts": [
            "A. Áp suất khí quyển bên ngoài thay đổi đột ngột làm chênh lệch áp suất giữa tai ngoài và tai giữa, làm màng nhĩ bị đẩy biến dạng; hành khách ngáp hoặc nuốt nước bọt giúp vòi tai mở ra để cân bằng áp suất.",
            "B. Âm thanh cơ học của động cơ máy bay tác dụng lực làm thủng màng nhĩ.",
            "C. Nhiệt độ không khí trên cao giảm làm chất lỏng trong ốc tai co lại đột ngột.",
            "D. Trọng lực của Trái Đất tăng lên làm máu dồn mạnh về vùng màng nhĩ."
        ],
        "ans": "A",
        "sol": ["Khi thay đổi độ cao nhanh, áp suất khí quyển thay đổi đột ngột tạo sự chênh lệch áp suất hai bên màng nhĩ làm màng nhĩ bị đẩy phồng/lõm gây ù tai; nuốt nước bọt hay ngáp giúp mở vòi tai cân bằng áp suất. Chọn **A**."]
    },
    {
        "num": 7,
        "q": "Tác dụng làm quay của một lực lên một vật quanh một điểm hoặc một trục được đặc trưng bằng đại lượng vật lý nào sau đây?",
        "opts": ["A. Áp lực.", "B. Khối lượng riêng.", "C. Moment lực.", "D. Lực đẩy Archimedes."],
        "ans": "C",
        "sol": ["**Moment lực** là đại lượng đặc trưng cho tác dụng làm quay của một lực lên vật quanh một điểm hoặc một trục cố định. Chọn **C**."]
    },
    {
        "num": 8,
        "q": "Một lực tác dụng vào vật quay quanh một trục cố định sẽ LÀM QUAY VẬT khi giá của lực đó đáp ứng điều kiện nào sau đây?",
        "opts": [
            "A. Giá của lực song song với trục quay.",
            "B. Giá của lực cắt trục quay.",
            "C. Giá của lực trùng với trục quay.",
            "D. Giá của lực không song song và không cắt trục quay."
        ],
        "ans": "D",
        "sol": ["Lực chỉ có tác dụng làm quay vật khi giá của lực **không song song và không cắt trục quay** (khi đó cánh tay đòn d > 0 nên moment lực M = F.d > 0). Chọn **D**."]
    },
    {
        "num": 9,
        "q": "Nội dung nào sau đây mô tả đúng cấu tạo cơ bản của một đòn bẩy?",
        "opts": [
            "A. Là một thanh cứng có thể quay quanh một điểm tựa cố định xác định gọi là điểm tựa O.",
            "B. Là một lò xo đàn hồi có thể co giãn quanh một điểm tựa.",
            "C. Là một mặt phẳng nghiêng có thể điều chỉnh độ dốc.",
            "D. Là một đĩa tròn có rãnh quay quanh trục cố định."
        ],
        "ans": "A",
        "sol": ["Đòn bẩy là một **thanh cứng có thể quay quanh một điểm tựa cố định O**. Chọn **A**."]
    },
    {
        "num": 10,
        "q": "Phát biểu nào sau đây là ĐÚNG khi nói về tác dụng của đòn bẩy đối với lực tác dụng?",
        "opts": [
            "A. Đòn bẩy luôn luôn làm tăng khối lượng của vật cần nâng.",
            "B. Đòn bẩy có tác dụng làm thay đổi hướng hoặc độ lớn của lực tác dụng lên vật, giúp người lao động thực hiện công việc dễ dàng hơn.",
            "C. Đòn bẩy triệt tiêu hoàn toàn lực cản của vật nặng.",
            "D. Sử dụng đòn bẩy luôn luôn cho ta lợi về công cơ học."
        ],
        "ans": "B",
        "sol": ["Đòn bẩy giúp thay đổi hướng và/hoặc độ lớn của lực tác dụng lên vật, làm công việc nâng, cắt, bẩy vật trở nên dễ dàng hơn. Chọn **B**."]
    },
    {
        "num": 11,
        "q": "Tại sao phần lưỡi của con dao, cái kéo thường được mài thật mỏng và sắc?",
        "opts": [
            "A. Để tăng diện tích bị ép, giúp giảm áp suất khi cắt vật.",
            "B. Để giảm diện tích bị ép, giúp tăng áp suất tác dụng lên vật cần cắt.",
            "C. Để giảm áp lực của tay tác dụng lên dao, kéo.",
            "D. Để tăng trọng lượng của dao, kéo giúp cắt vật dễ dàng hơn."
        ],
        "ans": "B",
        "sol": ["Mài mỏng lưỡi dao, kéo làm **giảm diện tích bị ép S**, từ đó **tăng áp suất** (p = F / S) giúp cắt gọt vật dễ dàng. Chọn **B**."]
    },
    {
        "num": 12,
        "q": "Khi đóng cọc xuống đất, người ta thường vót nhọn đầu cọc cắm xuống đất nhằm mục đích gì?",
        "opts": [
            "A. Giảm diện tích bị ép để tăng áp suất, giúp cọc dễ lún sâu vào đất.",
            "B. Tăng diện tích bị ép để giảm áp suất, giúp cọc không bị gãy.",
            "C. Giảm áp lực tác dụng lên đầu cọc.",
            "D. Tăng diện tích tiếp xúc giữa cọc và đất để cọc đứng vững hơn."
        ],
        "ans": "A",
        "sol": ["Vót nhọn đầu cọc giúp **giảm diện tích bị ép**, làm **tăng áp suất** khi đóng để cọc dễ đâm sâu xuống đất. Chọn **A**."]
    },
    {
        "num": 13,
        "q": "Khi đi qua vùng đất bùn lầy mềm, người ta thường đặt các tấm ván rộng lên mặt bùn để đi qua mà không bị lún sâu. Giải thích nào sau đây là đúng?",
        "opts": [
            "A. Tấm ván làm giảm trọng lượng của người đi trên đó.",
            "B. Tấm ván làm tăng diện tích bị ép, từ đó làm giảm áp suất tác dụng lên mặt bùn.",
            "C. Tấm ván làm giảm diện tích bị ép, từ đó làm tăng áp suất lên mặt bùn.",
            "D. Tấm ván làm tăng áp lực của người tác dụng xuống mặt bùn."
        ],
        "ans": "B",
        "sol": ["Tấm ván rộng phân bố trọng lượng người trên diện tích tiếp xúc lớn hơn (**tăng S**), làm **giảm áp suất** xuống nền bùn nên không bị lún. Chọn **B**."]
    },
    {
        "num": 14,
        "q": "Khi ấn mạnh chiếc giác mút bằng cao su vào mặt kính phẳng rồi thả tay ra, giác mút bám chặt vào mặt kính. Nguyên nhân của hiện tượng này là do:",
        "opts": [
            "A. Lực hút tĩnh điện giữa cao su và mặt kính rất lớn.",
            "B. Không khí bên trong giác mút bị đẩy ra ngoài, áp suất khí quyển bên ngoài lớn hơn áp suất bên trong ép chặt giác mút vào kính.",
            "C. Cao su bị biến dạng đàn hồi nên tự dính chặt vào bề mặt kính.",
            "D. Áp suất không khí bên trong giác mút lớn hơn áp suất khí quyển bên ngoài."
        ],
        "ans": "B",
        "sol": ["Ấn mạnh đẩy không khí ra khỏi lòng giác mút làm áp suất bên trong giảm mạnh; **áp suất khí quyển bên ngoài lớn hơn** tạo áp lực ép chặt giác mút vào mặt kính. Chọn **B**."]
    },
    {
        "num": 15,
        "q": "Trên nắp của ấm pha trà hoặc nắp bình đựng nước lớn thường có một lỗ nhỏ. Vai trò của lỗ nhỏ này là gì?",
        "opts": [
            "A. Để thoát hơi nước nóng làm trà nhanh nguội.",
            "B. Để không khí bên ngoài tràn vào, giúp áp suất khí bên trong bình cân bằng với áp suất khí quyển bên ngoài, làm nước chảy ra dễ dàng.",
            "C. Để giảm áp suất khí quyển tác dụng lên mặt nước trong bình.",
            "D. Để trang trí và giúp quan sát lượng nước còn lại trong bình."
        ],
        "ans": "B",
        "sol": ["Lỗ nhỏ thông hơi giúp không khí bên ngoài đi vào khoảng trống phía trên mặt nước, làm **áp suất bên trong cân bằng với áp suất khí quyển bên ngoài**, giúp nước chảy ra đều và dễ dàng. Chọn **B**."]
    },
    {
        "num": 16,
        "q": "Khi thực hiện thí nghiệm đẩy cánh cửa mở ra quanh bản lề (trục quay), trường hợp nào sau đây lực đẩy của tay KHÔNG làm cánh cửa quay?",
        "opts": [
            "A. Đẩy vào tay nắm cửa theo phương vuông góc với mặt cửa.",
            "B. Đẩy vào mép ngoài cánh cửa theo phương hợp với mặt cửa một góc 45°.",
            "C. Đẩy vào bản lề cửa hoặc đẩy dọc theo mặt phẳng cánh cửa hướng thẳng vào trục bản lề.",
            "D. Đẩy vào điểm giữa cánh cửa theo phương vuông góc với mặt cửa."
        ],
        "ans": "C",
        "sol": ["Khi đẩy vào bản lề hoặc đẩy dọc theo mặt phẳng cánh cửa hướng thẳng vào trục bản lề, **giá của lực cắt trục quay** nên moment lực bằng 0, không thể làm cánh cửa quay. Chọn **C**."]
    },
    {
        "num": 17,
        "q": "Khi sử dụng chiếc kéo cắt kim loại (kéo cắt tôn), người ta thường thiết kế phần tay cầm rất dài còn phần lưỡi kéo rất ngắn nhằm mục đích gì?",
        "opts": [
            "A. Làm giảm lực cắt tác dụng lên tấm kim loại.",
            "B. Giúp lực do tay tác dụng nhỏ nhưng tạo ra lực cắt rất lớn tác dụng lên tấm kim loại.",
            "C. Để kéo nhẹ hơn và dễ cất giữ hơn.",
            "D. Để thay đổi hướng của lực cắt sang phương thẳng đứng."
        ],
        "ans": "B",
        "sol": ["Tay cầm dài (cánh tay đòn lực tay lớn) và lưỡi kéo ngắn (cánh tay đòn lực cản nhỏ) cho lợi rất lớn về lực: chỉ cần lực tay nhỏ vẫn tạo ra lực cắt kim loại rất lớn. Chọn **B**."]
    },
    {
        "num": 18,
        "q": "Dụng cụ nào sau đây trong đời sống hoạt động dựa trên nguyên tắc của đòn bẩy?",
        "opts": [
            "A. Cái kéo cắt giấy, kìm nhổ đinh, bập bênh.",
            "B. Nhiệt kế thủy ngân, cân điện tử.",
            "C. Bình xịt nước hoa, giác mút chân không.",
            "D. Lực kế lò xo, ống đong chia độ."
        ],
        "ans": "A",
        "sol": ["**Cái kéo cắt giấy, kìm nhổ đinh, bập bênh** đều có thanh cứng quay quanh điểm tựa O, hoạt động theo nguyên tắc đòn bẩy. Chọn **A**."]
    },
    {
        "num": 19,
        "q": "Khi sử dụng đòn bẩy để nâng một vật nặng, đòn bẩy có tác dụng gì đối với lực tác dụng lên vật?",
        "opts": [
            "A. Luôn làm tăng độ lớn của lực tác dụng lên vật.",
            "B. Làm thay đổi độ lớn và (hoặc) hướng của lực tác dụng lên vật.",
            "C. Không làm thay đổi cả độ lớn lẫn hướng của lực tác dụng.",
            "D. Làm giảm trọng lượng của vật cần nâng."
        ],
        "ans": "B",
        "sol": ["Đòn bẩy có tác dụng **làm thay đổi độ lớn và (hoặc) hướng của lực tác dụng lên vật**. Chọn **B**."]
    },
    {
        "num": 20,
        "q": "Trong thí nghiệm với thanh nhựa cứng có trục quay O ở giữa và các lỗ treo quả nặng cách đều nhau, nếu treo quả nặng ở phía bên trái trục quay O thì thanh sẽ quay như thế nào?",
        "opts": [
            "A. Thanh đứng yên cân bằng.",
            "B. Thanh quay theo chiều ngược chiều kim đồng hồ.",
            "C. Thanh quay theo chiều cùng chiều kim đồng hồ.",
            "D. Thanh chuyển động tịnh tiến thẳng đứng xuống dưới."
        ],
        "ans": "B",
        "sol": ["Trọng lượng của quả nặng treo bên trái trục quay O kéo đầu bên trái đi xuống (đầu phải nâng lên), làm thanh quay **ngược chiều kim đồng hồ**. Chọn **B**."]
    },
    {
        "num": 21,
        "q": "Khi làm thí nghiệm với các hóa chất trong môn Khoa học tự nhiên 8 (như dung dịch acid, base, dung dịch muối hoặc chất dễ cháy), quy tắc an toàn nào sau đây là **đúng**?",
        "opts": [
            "A. Dùng tay không cầm trực tiếp vào hóa chất rắn hoặc ngửi sát miệng lọ hóa chất.",
            "B. Đọc kĩ nhãn ghi tên hóa chất và kí hiệu cảnh báo trước khi lấy, sử dụng đúng lượng cần thiết.",
            "C. Đổ phần hóa chất thừa sau thí nghiệm trở lại lọ ban đầu để tiết kiệm.",
            "D. Tự ý trộn lẫn các hóa chất với nhau để quan sát hiện tượng mới."
        ],
        "ans": "B",
        "sol": ["Quy tắc an toàn bắt buộc: đọc kĩ nhãn tên hóa chất và kí hiệu cảnh báo trước khi lấy, chỉ lấy đúng lượng cần thiết; không cầm trực tiếp, không tự ý trộn lẫn và không đổ hóa chất thừa ngược vào lọ gốc. Chọn **B**."]
    },
    {
        "num": 22,
        "q": "Một học sinh tiến hành thí nghiệm nung nóng đường trắng trên ngọn lửa đèn cồn, quan sát thấy đường nóng chảy, chuyển sang màu nâu đen, có mùi khét và hơi nước ngưng tụ trên thành ống nghiệm. Phát biểu nào sau đây giải thích **đúng** hiện tượng trên?",
        "opts": [
            "A. Quá trình đường nóng chảy và chuyển thành màu nâu đen đều chỉ là sự biến đổi vật lí do chỉ thay đổi trạng thái và màu sắc.",
            "B. Giai đoạn đường chuyển thành màu nâu đen có mùi khét là sự biến đổi hóa học vì đã tạo thành chất mới (than và nước), đây là phản ứng thu nhiệt.",
            "C. Quá trình này không xảy ra phản ứng hóa học vì không có chất kết tủa hay sủi bọt khí thoát ra ngoài.",
            "D. Phản ứng phân hủy đường ở trên là phản ứng tỏa nhiệt mạnh nên không cần cung cấp nhiệt từ ngọn lửa đèn cồn."
        ],
        "ans": "B",
        "sol": ["Đường nóng chảy là biến đổi vật lí, sau đó đường bị phân hủy thành than (màu đen) và hơi nước (có chất mới tạo thành) là **biến đổi hóa học**, đồng thời cần đun nóng liên tục nên là **phản ứng thu nhiệt**. Chọn **B**."]
    },
    {
        "num": 23,
        "q": "Trong bản tin khuyến cáo bảo vệ sức khỏe và nguồn nước sau thiên tai (lũ lụt và nắng nóng cực đoan), nội dung nào sau đây **đúng** với kiến thức về dung dịch và nồng độ?",
        "opts": [
            "A. Nước lũ hòa tan nhiều chất vô cơ và hữu cơ từ môi trường tạo thành các dung dịch – là những hỗn hợp lỏng đồng nhất của các chất đã tan trong nhau.",
            "B. Nồng độ mol (C~M~) của một dung dịch cho biết số gam chất tan có trong 100 g dung dịch đó.",
            "C. Khi nhiệt độ môi trường tăng cao do nắng nóng cực đoan, độ tan của mọi chất khí và chất rắn trong nước sinh hoạt đều tăng như nhau.",
            "D. Để bù nước nhanh cho người bị tiêu chảy sau lũ lụt, nên pha một gói Oresol chuẩn WHO/UNICEF với nửa lượng nước quy định để tăng gấp đôi nồng độ điện giải."
        ],
        "ans": "A",
        "sol": [
            "- **A đúng:** Dung dịch là hỗn hợp đồng nhất của chất tan và dung môi.",
            "- B sai (C~M~ là số mol chất tan trong 1 lít dung dịch); C sai (nhiệt độ tăng thì độ tan của chất khí **giảm**); D sai (pha Oresol đặc gấp đôi gây rối loạn điện giải, cực kì nguy hiểm). Chọn **A**."
        ]
    },
    {
        "num": 24,
        "q": "Trong giờ thực hành hóa học, một nhóm học sinh thực hiện hai thí nghiệm sau:\n+ Thí nghiệm 1: Đun nóng nhẹ tinh thể iodine (I~2~) màu tím đen trong ống nghiệm thấy xuất hiện hơi tím bay lên, khi ngừng đun và để nguội thì tinh thể iodine tím đen bám lại ở phần ống nghiệm mát hơn.\n+ Thí nghiệm 2: Cho mẩu kẽm (Zn) vào dung dịch hydrochloric acid (HCl) thấy sủi bọt khí không màu và đáy ống nghiệm nóng lên rõ rệt.\nNhận xét nào sau đây **đúng** về hai thí nghiệm trên?",
        "opts": [
            "A. Cả hai thí nghiệm đều là sự biến đổi hóa học vì đều có sự thay đổi trạng thái và kèm theo sự trao đổi nhiệt với môi trường.",
            "B. Thí nghiệm 1 là biến đổi vật lí (sự thăng hoa và ngưng kết của iodine), còn thí nghiệm 2 là biến đổi hóa học kèm dấu hiệu sinh khí và tỏa nhiệt.",
            "C. Thí nghiệm 1 là biến đổi hóa học vì xuất hiện hơi màu tím mới, còn thí nghiệm 2 là biến đổi vật lí do chỉ làm nóng dung dịch.",
            "D. Thí nghiệm 2 là biến đổi hóa học thuộc loại phản ứng thu nhiệt vì đáy ống nghiệm nóng lên khi phản ứng xảy ra."
        ],
        "ans": "B",
        "sol": [
            "- TN1: Iodine chuyển từ rắn → hơi → rắn (thăng hoa và ngưng kết), không tạo chất mới ⇒ **biến đổi vật lí**.",
            "- TN2: Zn + 2HCl → ZnCl~2~ + H~2~↑ tạo chất mới kèm sủi bọt khí và làm nóng ống nghiệm ⇒ **biến đổi hóa học (phản ứng tỏa nhiệt)**. Chọn **B**."
        ]
    },
    {
        "num": 25,
        "q": "Khi quan sát các quá trình dưới đây, phát biểu nào **đúng**?",
        "opts": [
            "A. Đun sôi nước thấy hơi nước bay lên là biến đổi hóa học vì nước chuyển từ thể lỏng sang thể khí.",
            "B. Đốt tờ giấy thấy giấy cháy tạo thành tro đen và khói là biến đổi hóa học, có dấu hiệu tạo chất mới.",
            "C. Hòa tan muối ăn vào nước thu được nước muối là biến đổi hóa học vì muối không còn ở dạng hạt rắn.",
            "D. Viên sủi hòa tan trong nước tạo bọt khí là biến đổi vật lí vì chỉ có khí thoát ra."
        ],
        "ans": "B",
        "sol": ["Đốt tờ giấy tạo thành chất mới (tro đen, khí CO~2~, khói) là **biến đổi hóa học** (A, C là biến đổi vật lí; D là biến đổi hóa học). Chọn **B**."]
    },
    {
        "num": 26,
        "q": "Khi sử dụng hóa chất trong phòng thí nghiệm KHTN 8, quy tắc an toàn nào sau đây là **đúng**?",
        "opts": [
            "A. Dùng tay trực tiếp lấy hóa chất rắn hoặc nếm thử để nhận biết vị.",
            "B. Đọc kĩ nhãn chai lọ trước khi sử dụng và không tự ý đổ hóa chất thừa trở lại bình chứa ban đầu.",
            "C. Cúi sát mặt vào miệng ống nghiệm khi đang đun nóng hóa chất lỏng để quan sát rõ hơn.",
            "D. Hướng miệng ống nghiệm đang chứa hóa chất về phía bạn học ngồi cạnh để cùng quan sát."
        ],
        "ans": "B",
        "sol": ["Phải đọc kĩ nhãn chai lọ trước khi dùng và không đổ hóa chất thừa trở lại lọ gốc để tránh làm hỏng hoặc gây phản ứng nguy hiểm trong bình chứa. Chọn **B**."]
    },
    {
        "num": 27,
        "q": "Thao tác nào sau đây đảm bảo an toàn khi lấy hóa chất lỏng từ lọ đựng?",
        "opts": [
            "A. Đặt nút chai lọ hóa chất ngửa lên mặt bàn, rót từ từ hóa chất vào ống nghiệm.",
            "B. Dốc ngược lọ hóa chất và đổ nhanh vào cốc thủy tinh để tiết kiệm thời gian.",
            "C. Dùng ống hút nhỏ giọt của lọ này để hút hóa chất ở lọ khác nhằm tránh lãng phí.",
            "D. Dùng miệng hút trực tiếp chất lỏng qua ống thủy tinh."
        ],
        "ans": "A",
        "sol": ["Khi rót hóa chất lỏng, đặt nút chai ngửa lên bàn (tránh làm bẩn nút và mặt bàn) và rót từ từ hóa chất vào ống nghiệm (quay phần nhãn lên trên). Chọn **A**."]
    },
    {
        "num": 28,
        "q": "Trong các quá trình sau, quá trình nào thể hiện sự **biến đổi hóa học** và có dấu hiệu xuất hiện chất khí?",
        "opts": [
            "A. Đun sôi nước trong ấm, thấy hơi nước bay lên.",
            "B. Hòa tan đường ăn vào nước khuấy đều được dung dịch trong suốt.",
            "C. Cho viên kẽm vào dung dịch hydrochloric acid (HCl), thấy có bọt khí sủi lên và viên kẽm tan dần.",
            "D. Nghiền nhỏ đá vôi thành bột mịn để làm nguyên liệu sản xuất."
        ],
        "ans": "C",
        "sol": ["Zn phản ứng với dung dịch HCl tạo muối ZnCl~2~ tan và giải phóng bọt khí hydrogen (H~2~) là biến đổi hóa học có dấu hiệu sủi bọt khí. Chọn **C**."]
    },
    {
        "num": 29,
        "q": "Khi so sánh sự biến đổi vật lí và biến đổi hóa học qua các thí nghiệm ở lớp, nhận định nào sau đây là **đúng**?",
        "opts": [
            "A. Cồn bay hơi ở nhiệt độ phòng là biến đổi hóa học vì cồn chuyển từ lỏng sang khí.",
            "B. Đốt cháy tờ giấy tạo thành tro và khí thoát ra là biến đổi hóa học vì có chất mới tạo thành.",
            "C. Quá trình thu nhiệt luôn là biến đổi vật lí, còn quá trình tỏa nhiệt luôn là biến đổi hóa học.",
            "D. Sự thay đổi màu sắc của chất luôn chứng tỏ có phản ứng hóa học xảy ra."
        ],
        "ans": "B",
        "sol": ["Đốt cháy tờ giấy tạo chất mới (tro, khí CO~2~, hơi nước) nên chắc chắn là **biến đổi hóa học**. Chọn **B**."]
    },
    {
        "num": 30,
        "q": "Phát biểu nào sau đây nêu **đúng** định nghĩa về dung dịch, độ tan hoặc nồng độ dung dịch?",
        "opts": [
            "A. Dung dịch là hỗn hợp đồng nhất của chất rắn không tan phân tán đều trong chất lỏng.",
            "B. Độ tan của một chất trong nước là số gam chất đó tan được trong 100 g nước để tạo thành dung dịch bão hòa ở một nhiệt độ xác định.",
            "C. Nồng độ phần trăm (C%) là số mol chất tan có trong 1 lít dung dịch.",
            "D. Nồng độ mol (C~M~) là số gam chất tan có trong 100 mL dung dịch."
        ],
        "ans": "B",
        "sol": ["Định nghĩa chuẩn về độ tan S: là số gam chất đó tan được trong **100 g nước** để tạo thành dung dịch bão hòa ở một nhiệt độ (và áp suất) xác định. Chọn **B**."]
    },
    {
        "num": 31,
        "q": "Hành động nào sau đây tuân thủ đúng quy tắc an toàn khi làm việc trong phòng thí nghiệm?",
        "opts": [
            "A. Nếm thử để phân biệt các loại hóa chất.",
            "B. Đeo kính bảo hộ và găng tay khi tiếp xúc với hóa chất.",
            "C. Đổ trực tiếp hóa chất thừa trở lại lọ.",
            "D. Ngửi trực tiếp hóa chất bằng cách kề mũi sát lọ."
        ],
        "ans": "B",
        "sol": ["Đeo kính bảo hộ, găng tay (và mặc áo blouse) khi tiếp xúc hóa chất giúp bảo vệ mắt và da an toàn. Chọn **B**."]
    },
    {
        "num": 32,
        "q": "Quá trình nào sau đây là sự biến đổi hóa học?",
        "opts": [
            "A. Hòa tan đường vào nước tạo thành nước đường.",
            "B. Nước đá tan chảy thành nước lỏng.",
            "C. Đốt cháy than để đun nấu.",
            "D. Bẻ gãy một cành cây khô."
        ],
        "ans": "C",
        "sol": ["Đốt cháy than (C + O~2~ → CO~2~) tạo ra chất mới là khí carbon dioxide ⇒ **biến đổi hóa học**. Chọn **C**."]
    },
    {
        "num": 33,
        "q": "Phản ứng nào sau đây thuộc loại phản ứng tỏa nhiệt?",
        "opts": [
            "A. Phản ứng phân hủy calcium carbonate (nung đá vôi).",
            "B. Phản ứng đốt cháy cồn (ethanol) trong không khí.",
            "C. Phản ứng phân hủy copper(II) hydroxide bằng cách đun nóng.",
            "D. Quá trình quang hợp của cây xanh."
        ],
        "ans": "B",
        "sol": ["Đốt cháy cồn (ethanol) giải phóng lượng nhiệt lớn ra môi trường xung quanh nên là **phản ứng tỏa nhiệt** (A, C, D là các quá trình thu nhiệt/năng lượng). Chọn **B**."]
    },
    {
        "num": 34,
        "q": "Hiện tượng nào sau đây là biến đổi vật lí?",
        "opts": [
            "A. Dây sắt để lâu ngày trong không khí ẩm bị gỉ.",
            "B. Đun sôi nước, nước chuyển từ thể lỏng sang thể hơi.",
            "C. Thức ăn để lâu ngày bị ôi thiu.",
            "D. Nhỏ giấm ăn vào viên đá vôi thấy sủi bọt khí."
        ],
        "ans": "B",
        "sol": ["Đun sôi nước chỉ làm thay đổi trạng thái vật lí (lỏng → hơi), bản chất chất vẫn là H~2~O ⇒ **biến đổi vật lí**. Chọn **B**."]
    },
    {
        "num": 35,
        "q": "Dấu hiệu nào sau đây KHÔNG phải là dấu hiệu nhận biết một phản ứng hóa học đã xảy ra?",
        "opts": [
            "A. Kích thước của vật thể bị chia nhỏ.",
            "B. Sự xuất hiện của chất khí.",
            "C. Sự tạo thành chất kết tủa.",
            "D. Sự tỏa nhiệt và phát sáng."
        ],
        "ans": "A",
        "sol": ["Việc vật thể bị nghiền/chia nhỏ kích thước chỉ là thay đổi hình dạng vật lí, **không phải** dấu hiệu nhận biết phản ứng hóa học. Chọn **A**."]
    },
    {
        "num": 36,
        "q": "Độ tan của một chất trong nước được định nghĩa là gì?",
        "opts": [
            "A. Số lít chất đó hòa tan trong 1 lít nước.",
            "B. Số gam chất đó hòa tan trong 100 gam dung dịch.",
            "C. Số gam chất đó hòa tan trong 100 gam nước để tạo thành dung dịch bão hòa ở nhiệt độ, áp suất xác định.",
            "D. Số mol chất đó hòa tan trong 1 lít dung dịch."
        ],
        "ans": "C",
        "sol": ["Độ tan (S) là số gam chất đó hòa tan tối đa trong **100 gam nước** để tạo thành dung dịch bão hòa ở nhiệt độ và áp suất xác định. Chọn **C**."]
    },
    {
        "num": 37,
        "q": "Ứng dụng phổ biến nhất của gói muối điện giải Oresol được pha chế đúng nồng độ theo chuẩn WHO là gì?",
        "opts": [
            "A. Làm dung dịch sát khuẩn vết thương ngoài da.",
            "B. Bù nước và điện giải phục vụ phòng chống mất nước, dịch bệnh (tiêu chảy, sốt).",
            "C. Làm dung dịch bảo quản thực phẩm.",
            "D. Dùng để tẩy rửa dụng cụ y tế."
        ],
        "ans": "B",
        "sol": ["Dung dịch Oresol pha đúng chuẩn WHO dùng để uống **bù nước và các chất điện giải** khi cơ thể bị mất nước do tiêu chảy, sốt cao, nôn mửa... Chọn **B**."]
    },
    {
        "num": 38,
        "q": "Nồng độ phần trăm (C%) của một dung dịch cho biết thông tin gì?",
        "opts": [
            "A. Số gam chất tan có trong 100 gam dung môi.",
            "B. Số gam chất tan có trong 1 lít dung dịch.",
            "C. Số mol chất tan có trong 1 lít dung dịch.",
            "D. Số gam chất tan có trong 100 gam dung dịch."
        ],
        "ans": "D",
        "sol": ["Nồng độ phần trăm (C%) cho biết **số gam chất tan có trong 100 gam dung dịch**: C% = (m~ct~ / m~dd~) × 100%. Chọn **D**."]
    },
    {
        "num": 39,
        "q": "Yếu tố nào sau đây thường làm giảm độ tan của các chất khí (như oxygen) trong nước sinh hoạt khi thời tiết cực đoan?",
        "opts": [
            "A. Áp suất tăng lên.",
            "B. Nhiệt độ tăng cao do hạn hán, nắng nóng.",
            "C. Khối lượng nước tăng do mưa lũ.",
            "D. Thể tích nước giảm."
        ],
        "ans": "B",
        "sol": ["Độ tan của chất khí trong nước tỉ lệ nghịch với nhiệt độ: khi **nhiệt độ tăng cao**, độ tan của khí oxygen trong nước giảm mạnh. Chọn **B**."]
    },
    {
        "num": 40,
        "q": "Kí hiệu cảnh báo có hình ngọn lửa trên nhãn chai hóa chất mang ý nghĩa gì?",
        "opts": [
            "A. Hóa chất có tính ăn mòn.",
            "B. Hóa chất độc hại với môi trường.",
            "C. Hóa chất dễ cháy.",
            "D. Hóa chất dễ nổ."
        ],
        "ans": "C",
        "sol": ["Biểu tượng hình ngọn lửa cảnh báo **hóa chất dễ cháy** (như cồn/ethanol, xăng, acetone...), cần tránh xa nguồn nhiệt và tia lửa. Chọn **C**."]
    },
    {
        "num": 41,
        "q": "Khi lớp sụn ở đầu xương trong khớp động bị tổn thương, hậu quả nào sau đây có khả năng xảy ra trực tiếp nhất?",
        "opts": [
            "A. Các đầu xương tăng ma sát khi cử động, gây đau và hạn chế vận động.",
            "B. Cơ không còn khả năng co vì thiếu sự liên kết với xương.",
            "C. Xương mất hoàn toàn khả năng tạo tế bào máu.",
            "D. Gân mất khả năng truyền lực từ cơ đến xương."
        ],
        "ans": "A",
        "sol": ["Lớp sụn đầu xương trơn bóng giúp giảm ma sát giữa hai đầu xương khi cử động. Khi sụn bị tổn thương/mài mòn, hai đầu xương cọ xát mạnh gây **đau nhức và hạn chế vận động**. Chọn **A**."]
    },
    {
        "num": 42,
        "q": "Một khớp có các đầu xương tiếp xúc với nhau qua lớp sụn, được bao bọc bởi bao khớp và có dịch khớp. Đây là đặc điểm cấu tạo của loại khớp nào?",
        "opts": ["A. Khớp bất động.", "B. Khớp bán động.", "C. Khớp động.", "D. Khớp động và khớp bán động."],
        "ans": "C",
        "sol": ["**Khớp động** (như khớp gối, khớp khuỷu tay, khớp vai) có hai đầu xương bọc sụn, bao khớp và dịch khớp giúp cử động linh hoạt. Chọn **C**."]
    },
    {
        "num": 43,
        "q": "Khi quan sát một cơ vân dưới kính hiển vi, người ta thấy cơ được cấu tạo từ nhiều bó cơ, mỗi bó cơ gồm nhiều sợi cơ. Nhận định nào giải thích đúng nhất ý nghĩa của cấu tạo này?",
        "opts": [
            "A. Giúp cơ phân chia thành nhiều cơ quan độc lập.",
            "B. Giúp tổ chức cơ có cấu trúc thống nhất và phối hợp thực hiện hoạt động co cơ.",
            "C. Giúp cơ có thể tự di chuyển mà không cần bám vào xương.",
            "D. Giúp cơ chuyển đổi trực tiếp chất vô cơ thành lực cơ học."
        ],
        "ans": "B",
        "sol": ["Cấu trúc phân cấp từ sợi cơ → bó cơ → bắp cơ giúp cơ hoạt động đồng bộ, thống nhất và tạo lực co cơ mạnh mẽ, nhịp nhàng. Chọn **B**."]
    },
    {
        "num": 44,
        "q": "Một người bị đứt gân nối cơ với xương. Mặc dù cơ vẫn có khả năng co, người đó khó thực hiện vận động ở vị trí bị tổn thương vì:",
        "opts": [
            "A. Gân có chức năng tạo ra xung thần kinh điều khiển cơ.",
            "B. Gân là bộ phận truyền lực co của cơ đến xương.",
            "C. Gân có chức năng tạo dịch khớp giúp xương vận động.",
            "D. Gân có chức năng làm tăng chiều dài của xương."
        ],
        "ans": "B",
        "sol": ["Gân gắn hai đầu bắp cơ vào xương và đóng vai trò **truyền lực co của cơ đến xương** để kéo xương cử động. Đứt gân thì lực co cơ không truyền được tới xương. Chọn **B**."]
    },
    {
        "num": 45,
        "q": "Vì sao xương, khớp và cơ được xem là ba thành phần có cấu tạo khác nhau nhưng không thể thay thế chức năng cho nhau trong hệ vận động?",
        "opts": [
            "A. Vì xương tạo lực, cơ liên kết xương, còn khớp dự trữ chất dinh dưỡng.",
            "B. Vì xương tạo bộ khung, khớp liên kết và tạo khả năng cử động giữa các xương, cơ co tạo lực kéo xương.",
            "C. Vì xương co rút, khớp tạo lực kéo, cơ giữ cố định các xương.",
            "D. Vì cả ba cơ quan đều có chức năng chính là bảo vệ nội quan."
        ],
        "ans": "B",
        "sol": ["Mỗi thành phần có vai trò riêng phối hợp chặt chẽ: **xương** tạo bộ khung nâng đỡ, **khớp** kết nối và giúp xương cử động, **cơ** co dãn tạo lực kéo xương chuyển động. Chọn **B**."]
    },
    {
        "num": 46,
        "q": "Mối quan hệ giữa quá trình tiêu hóa và dinh dưỡng ở người được thể hiện chính xác nhất qua nội dung nào sau đây?",
        "opts": [
            "A. Tiêu hóa cung cấp chất dinh dưỡng cho cơ thể sử dụng trong các hoạt động sống.",
            "B. Dinh dưỡng chỉ diễn ra sau khi thức ăn đã được thải ra ngoài.",
            "C. Tiêu hóa có chức năng trực tiếp tạo ra năng lượng cho mọi hoạt động của cơ thể.",
            "D. Dinh dưỡng chỉ phụ thuộc vào lượng thức ăn được đưa vào cơ thể."
        ],
        "ans": "A",
        "sol": ["Quá trình tiêu hóa biến đổi thức ăn thành các chất dinh dưỡng đơn giản để hấp thụ vào máu, từ đó **cung cấp chất dinh dưỡng cho cơ thể** phục vụ quá trình dinh dưỡng và hoạt động sống. Chọn **A**."]
    },
    {
        "num": 47,
        "q": "Quá trình nào sau đây thể hiện trực tiếp vai trò của tiêu hóa đối với dinh dưỡng?",
        "opts": [
            "A. Biến đổi thức ăn thành các chất dinh dưỡng đơn giản để cơ thể hấp thụ.",
            "B. Vận chuyển oxygen từ phổi đến các tế bào.",
            "C. Đưa chất thải từ máu đến cơ quan bài tiết.",
            "D. Điều hòa hoạt động co bóp của cơ."
        ],
        "ans": "A",
        "sol": ["Vai trò cốt lõi của tiêu hóa là **biến đổi thức ăn (cơ học và hóa học) thành các chất dinh dưỡng đơn giản** để cơ thể hấp thụ được qua thành ruột. Chọn **A**."]
    },
    {
        "num": 48,
        "q": "Trong mối quan hệ giữa tiêu hóa và dinh dưỡng, chất dinh dưỡng sau khi được hấp thụ qua thành ruột sẽ được cơ thể sử dụng chủ yếu để thực hiện hoạt động nào?",
        "opts": [
            "A. Cung cấp nguyên liệu xây dựng cơ thể, cung cấp năng lượng và điều hòa các hoạt động sống.",
            "B. Chỉ tham gia cấu tạo nên tế bào mới.",
            "C. Chỉ cung cấp năng lượng cho hoạt động cơ bắp.",
            "D. Trực tiếp loại bỏ các chất độc ra khỏi cơ thể."
        ],
        "ans": "A",
        "sol": ["Chất dinh dưỡng sau khi hấp thụ vào máu được tế bào sử dụng để **xây dựng cơ thể, giải phóng năng lượng và điều hòa các hoạt động sống**. Chọn **A**."]
    },
    {
        "num": 49,
        "q": "Một học sinh thường xuyên nhịn tiểu trong nhiều giờ, uống ít nước và có thói quen ăn mặn. Để hạn chế nguy cơ mắc các bệnh liên quan đến hệ bài tiết nước tiểu, biện pháp nào sau đây phù hợp nhất?",
        "opts": [
            "A. Uống nhiều nước vào buổi tối, tiếp tục nhịn tiểu vào ban ngày để giảm số lần đi vệ sinh.",
            "B. Uống đủ nước phù hợp với nhu cầu cơ thể, không nhịn tiểu và hạn chế ăn quá mặn.",
            "C. Giảm lượng nước uống hằng ngày để thận hoạt động ít hơn, đồng thời tăng lượng muối trong khẩu phần.",
            "D. Chỉ uống nước khi cảm thấy khát và sử dụng thuốc lợi tiểu để tăng đào thải nước tiểu."
        ],
        "ans": "B",
        "sol": ["Để bảo vệ thận và đường tiết niệu, cần **uống đủ nước mỗi ngày, không nhịn tiểu và giảm muối (hạn chế ăn mặn)**. Chọn **B**."]
    },
    {
        "num": 50,
        "q": "Một người có thói quen tự ý sử dụng thuốc giảm đau kéo dài mà không có chỉ định của bác sĩ. Biện pháp giải thích và phòng tránh nào sau đây là phù hợp nhất?",
        "opts": [
            "A. Tiếp tục sử dụng thuốc vì thuốc giảm đau chỉ tác động đến hệ thần kinh, không ảnh hưởng đến thận.",
            "B. Tăng lượng muối trong khẩu phần để bù lại các chất có thể bị đào thải qua nước tiểu.",
            "C. Không tự ý sử dụng thuốc kéo dài, dùng thuốc theo hướng dẫn của nhân viên y tế và kiểm tra sức khỏe khi cần thiết.",
            "D. Hạn chế uống nước khi sử dụng thuốc để tránh làm giảm tác dụng của thuốc."
        ],
        "ans": "C",
        "sol": ["Lạm dụng thuốc giảm đau kéo dài có thể gây tổn thương thận nặng (suy thận). Cần **dùng thuốc đúng chỉ định của bác sĩ** và khám sức khỏe định kì. Chọn **C**."]
    },
    {
        "num": 51,
        "q": "Sau một buổi tập thể dục cường độ cao trong thời tiết nóng, một học sinh ra nhiều mồ hôi nhưng không bổ sung nước kịp thời. Nếu tình trạng này kéo dài, biện pháp nào sau đây giúp bảo vệ hệ bài tiết hiệu quả nhất?",
        "opts": [
            "A. Tiếp tục vận động để cơ thể tăng tiết mồ hôi, giảm lượng nước tiểu và giảm hoạt động của thận.",
            "B. Bổ sung nước phù hợp, nghỉ ngơi ở nơi thoáng mát và bù điện giải khi cần thiết.",
            "C. Hạn chế uống nước để tránh tăng áp lực lọc của cầu thận.",
            "D. Uống thật nhiều nước trong một lần để nhanh chóng bù lượng nước đã mất."
        ],
        "ans": "B",
        "sol": ["Khi mất nhiều mồ hôi cần **nghỉ nơi thoáng mát, bổ sung nước từ từ (và bù điện giải khi cần)** giúp duy trì thể tích tuần hoàn và bảo vệ thận. Chọn **B**."]
    },
    {
        "num": 52,
        "q": "Một học sinh phát hiện nước tiểu có màu đỏ bất thường và xuất hiện tình trạng phù ở mặt vào buổi sáng. Cách xử lí nào sau đây phù hợp nhất để bảo vệ sức khỏe hệ bài tiết?",
        "opts": [
            "A. Tự mua thuốc kháng sinh uống vì có thể đang bị viêm đường tiết niệu.",
            "B. Giảm uống nước để hạn chế lượng nước tiểu tạo thành.",
            "C. Tiếp tục sinh hoạt bình thường vì đây có thể là hiện tượng sinh lí sau khi ngủ dậy.",
            "D. Báo cho người thân và đến cơ sở y tế để được thăm khám, xét nghiệm và xác định nguyên nhân."
        ],
        "ans": "D",
        "sol": ["Tiểu ra máu (nước tiểu đỏ) và phù mặt buổi sáng là dấu hiệu cảnh báo bệnh lí thận – tiết niệu (như viêm cầu thận). Phải **báo người thân và đi khám tại cơ sở y tế** ngay. Chọn **D**."]
    },
    {
        "num": 53,
        "q": "Một gia đình có thói quen ăn nhiều thực phẩm chế biến sẵn, thường xuyên ăn mặn và ít vận động. Để giảm nguy cơ mắc bệnh liên quan đến hệ bài tiết nước tiểu, phương án điều chỉnh nào sau đây khoa học nhất?",
        "opts": [
            "A. Giảm muối trong khẩu phần, ăn uống cân đối, uống đủ nước, vận động thường xuyên và không tự ý sử dụng thuốc.",
            "B. Loại bỏ hoàn toàn chất đạm khỏi khẩu phần, tăng ăn thực phẩm chứa đường để giảm gánh nặng cho thận.",
            "C. Uống thật nhiều nước mỗi ngày bất kể tình trạng sức khỏe và duy trì chế độ ăn hiện tại.",
            "D. Chỉ cần tăng cường vận động, không cần thay đổi chế độ ăn vì thận có khả năng tự điều chỉnh mọi chất dư thừa."
        ],
        "ans": "A",
        "sol": ["Chế độ sinh hoạt khoa học để bảo vệ thận: **giảm muối, ăn uống cân đối, uống đủ nước, tập thể dục đều đặn và không tự ý lạm dụng thuốc**. Chọn **A**."]
    },
    {
        "num": 54,
        "q": "Một người có kết quả xét nghiệm máu như sau:",
        "table_data": [
            ["Chỉ số", "Kết quả", "Giá trị tham chiếu"],
            ["Glucose lúc đói", "7,2 mmol/L", "3,9 – 5,6 mmol/L"],
            ["Uric acid", "350 μmol/L", "210 – 420 μmol/L"]
        ],
        "q_after": "Nhận xét nào sau đây chính xác nhất?",
        "opts": [
            "A. Cả hai chỉ số đều bình thường vì uric acid không vượt ngưỡng.",
            "B. Glucose tăng cao, uric acid trong giới hạn tham chiếu.",
            "C. Glucose bình thường, uric acid tăng cao.",
            "D. Cả hai chỉ số đều tăng cao."
        ],
        "ans": "B",
        "sol": ["So sánh với ngưỡng tham chiếu: Glucose = 7,2 mmol/L > 5,6 mmol/L (**tăng cao**); Uric acid = 350 μmol/L nằm trong khoảng 210 – 420 μmol/L (**trong giới hạn tham chiếu**). Chọn **B**."]
    },
    {
        "num": 55,
        "q": "Hai người có kết quả xét nghiệm uric acid như sau:\n- Người A: 480 μmol/L.\n- Người B: 390 μmol/L.\nBiết giới hạn tham chiếu của phòng xét nghiệm là 210 – 420 μmol/L. Kết luận nào phù hợp nhất?",
        "opts": [
            "A. Cả hai người đều có nguy cơ mắc bệnh gout như nhau.",
            "B. Người A có uric acid cao hơn giới hạn tham chiếu, cần được đánh giá thêm; người B nằm trong giới hạn tham chiếu.",
            "C. Người B có uric acid cao hơn vì gần giới hạn trên.",
            "D. Cả hai đều có kết quả bất thường."
        ],
        "ans": "B",
        "sol": ["Người A có 480 > 420 μmol/L (vượt ngưỡng tham chiếu, cần theo dõi/đánh giá thêm); Người B có 390 nằm trong khoảng 210 – 420 μmol/L (trong giới hạn tham chiếu). Chọn **B**."]
    },
    {
        "num": 56,
        "q": "Một người có glucose máu lúc đói là 6,3 mmol/L và uric acid là 500 μmol/L. Biết giá trị tham chiếu tương ứng là 3,9 – 5,6 mmol/L và 210 – 420 μmol/L. Nhận định nào đúng?",
        "opts": [
            "A. Chỉ số glucose và uric acid đều cao hơn giới hạn tham chiếu.",
            "B. Chỉ số glucose bình thường, uric acid tăng.",
            "C. Chỉ số glucose tăng, uric acid bình thường.",
            "D. Cả hai chỉ số đều bình thường vì mức tăng không quá lớn."
        ],
        "ans": "A",
        "sol": ["Cả Glucose (6,3 > 5,6 mmol/L) và Uric acid (500 > 420 μmol/L) đều **cao hơn giới hạn tham chiếu**. Chọn **A**."]
    },
    {
        "num": 57,
        "q": "Kết quả xét nghiệm của một người cho thấy glucose máu lúc đói là 5,2 mmol/L, uric acid là 460 μmol/L. Nhận định nào sau đây hợp lí nhất?",
        "opts": [
            "A. Người này chắc chắn mắc bệnh đái tháo đường.",
            "B. Người này chắc chắn mắc bệnh gout.",
            "C. Glucose trong giới hạn tham chiếu, uric acid cao hơn giới hạn tham chiếu; cần được tư vấn và đánh giá thêm.",
            "D. Cả hai chỉ số đều bình thường nên không cần quan tâm."
        ],
        "ans": "C",
        "sol": ["Glucose = 5,2 mmol/L (trong ngưỡng 3,9 – 5,6); Uric acid = 460 μmol/L (cao hơn 420). Tuy nhiên không thể kết luận “chắc chắn mắc bệnh” chỉ qua 1 lần xét nghiệm mà **cần bác sĩ tư vấn và đánh giá thêm**. Chọn **C**."]
    },
    {
        "num": 58,
        "q": "Một người xét nghiệm hai lần, đều sau khi nhịn ăn đúng hướng dẫn:",
        "table_data": [
            ["Chỉ số", "Lần 1", "Lần 2"],
            ["Glucose máu lúc đói", "5,4 mmol/L", "7,0 mmol/L"],
            ["Uric acid", "390 μmol/L", "450 μmol/L"]
        ],
        "q_after": "Biết giá trị tham chiếu lần lượt là 3,9 – 5,6 mmol/L và 210 – 420 μmol/L. Nhận định nào phù hợp nhất?",
        "opts": [
            "A. Cả hai chỉ số đều giảm sau lần xét nghiệm thứ hai.",
            "B. Glucose và uric acid đều tăng; lần hai cả hai chỉ số đều vượt giới hạn tham chiếu.",
            "C. Chỉ glucose tăng, uric acid không thay đổi.",
            "D. Chỉ uric acid tăng, glucose vẫn trong giới hạn tham chiếu."
        ],
        "ans": "B",
        "sol": ["So với lần 1 (5,4 và 390 – đều trong ngưỡng), ở lần 2 cả Glucose (7,0 > 5,6) và Uric acid (450 > 420) **đều tăng và cùng vượt giới hạn tham chiếu**. Chọn **B**."]
    },
    {
        "num": 59,
        "q": "Bộ phận nào của mắt có chức năng tiếp nhận kích thích ánh sáng và chuyển thành xung thần kinh?",
        "opts": ["A. Giác mạc.", "B. Thủy tinh thể.", "C. Võng mạc.", "D. Mống mắt."],
        "ans": "C",
        "sol": ["**Võng mạc (màng lưới)** chứa các tế bào thụ cảm ánh sáng (tế bào que và tế bào nón) có nhiệm vụ tiếp nhận kích thích ánh sáng và chuyển thành xung thần kinh truyền về não. Chọn **C**."]
    },
    {
        "num": 60,
        "q": "Chức năng chủ yếu của tế bào thụ cảm ánh sáng ở võng mạc là gì?",
        "opts": [
            "A. Điều chỉnh lượng ánh sáng đi vào mắt.",
            "B. Tiếp nhận ánh sáng và tạo tín hiệu thần kinh.",
            "C. Điều chỉnh độ cong của thủy tinh thể.",
            "D. Bảo vệ các tế bào thần kinh thị giác."
        ],
        "ans": "B",
        "sol": ["Các tế bào thụ cảm ánh sáng ở võng mạc có chức năng **tiếp nhận kích thích ánh sáng và tạo ra tín hiệu (xung) thần kinh** truyền theo dây thần kinh thị giác lên trung khu thị giác ở não. Chọn **B**."]
    }
]

# ==============================================================================
# PHẦN II: 2 CÂU TRẮC NGHIỆM ĐÚNG – SAI
# ==============================================================================
TF_LIST = [
    {
        "num": 1,
        "q": "Trong phòng thí nghiệm, khí hydrogen (H~2~) được điều chế bằng cách cho kim loại kẽm (Zn) tác dụng với dung dịch hydrochloric acid (HCl) dư theo phương trình hóa học:\nZn + 2HCl → ZnCl~2~ + H~2~↑\nCho 13 g kẽm phản ứng với lượng dư dung dịch HCl. Biết thể tích khí đo ở điều kiện chuẩn (1 bar, 25 °C, 1 mol khí chiếm thể tích 24,79 lít; nguyên tử khối Zn = 65).",
        "items": [
            ("a) Hiệu suất phản ứng luôn bằng 100% khi có một chất phản ứng được lấy dư.", "Sai"),
            ("b) Kí hiệu của hiệu suất phản ứng thường là H và giá trị của H trong thực tế thường thỏa mãn 0 < H ≤ 100%.", "Đúng"),
            ("c) Nếu hiệu suất phản ứng đạt 100%, thể tích khí H~2~ thu được ở điều kiện chuẩn là 4,598 lít.", "Sai"),
            ("d) Nếu thực tế chỉ thu được 3,9664 lít khí H~2~ (ở điều kiện chuẩn) thì hiệu suất phản ứng đạt 80%.", "Đúng")
        ],
        "sol": [
            "- **a) Sai:** Lấy dư một chất chỉ giúp tăng hiệu suất phản ứng nhưng trong thực tế hiệu suất thường nhỏ hơn 100% (do hao hụt, phản ứng chưa hoàn toàn hoặc phản ứng phụ).",
            "- **b) Đúng:** Hiệu suất kí hiệu là H và trong thực tế thường thỏa mãn 0 < H ≤ 100%.",
            "- **c) Sai:** Số mol Zn: n~Zn~ = 13 / 65 = 0,2 mol ⇒ Theo PTHH, n~H2~(lí thuyết) = n~Zn~ = 0,2 mol ⇒ V~H2~(lí thuyết ở đkc) = 0,2 × 24,79 = **4,958 lít** (không phải 4,598 lít). _(Lưu ý: đề gốc in nhầm số 23,79 thay cho 24,79 lít ở đkc chuẩn SGK)._",
            "- **d) Đúng:** H = (V~thực tế~ / V~lí thuyết~) × 100% = (3,9664 / 4,958) × 100% = **80%**."
        ]
    },
    {
        "num": 2,
        "q": "Trong một buổi chạy bền, một học sinh xuất hiện tình trạng thở nhanh, thở sâu. Sau đó, học sinh được kiểm tra và phát hiện có dấu hiệu viêm đường hô hấp. Giáo viên yêu cầu nhóm học sinh giải thích sự thay đổi hoạt động hô hấp và đề xuất biện pháp bảo vệ phổi. Hãy xác định các nhận định sau đúng hay sai:",
        "items": [
            ("a) Hệ hô hấp giúp duy trì sự trao đổi khí cần thiết cho hoạt động sống của cơ thể.", "Đúng"),
            ("b) Khi nắp thanh quản không đóng kín lúc nuốt, thức ăn có thể lọt vào khí quản, gây cản trở đường dẫn khí.", "Đúng"),
            ("c) Khi cơ hoành co và hạ xuống, thể tích lồng ngực giảm, tạo điều kiện để không khí thoát ra ngoài phổi.", "Sai"),
            ("d) Người mắc viêm phổi nhưng vẫn thở với nhịp bình thường thì chắc chắn lượng oxygen khuếch tán vào máu vẫn đáp ứng đủ nhu cầu của tế bào.", "Sai")
        ],
        "sol": [
            "- **a) Đúng:** Hệ hô hấp lấy O~2~ từ môi trường cung cấp cho tế bào và thải CO~2~ ra ngoài.",
            "- **b) Đúng:** Nắp thanh quản đậy khí quản khi nuốt; nếu không đóng kín (do cười đùa, nói chuyện lúc ăn) thức ăn dễ lọt vào khí quản gây sặc, tắc đường thở.",
            "- **c) Sai:** Khi cơ hoành co và hạ xuống (động tác hít vào), **thể tích lồng ngực tăng lên**, áp suất phổi giảm làm không khí từ ngoài **tràn vào phổi**.",
            "- **d) Sai:** Khi bị viêm phổi, các phế nang bị tổn thương hoặc ứ dịch làm giảm diện tích và hiệu quả trao đổi khí, nên dù nhịp thở bình thường lượng O~2~ vào máu vẫn có thể bị thiếu hụt."
        ]
    }
]

# ==============================================================================
# PHẦN III: 23 CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN
# ==============================================================================
SHORT_LIST = [
    {
        "num": 1,
        "q": "Một người thợ dùng cờ lê để vặn một bu-lông quá chặt. Tác dụng lực F~1~ = 40 N vuông góc vào cán cờ lê tại vị trí cách bu-lông d~1~ = 0,25 m thì tạo ra moment lực làm quay bu-lông. Nếu người thợ chuyển sang nắm cán cờ lê ở vị trí cách bu-lông d~2~ = 0,05 m thì độ lớn lực F~2~ (theo đơn vị N) tối thiểu phải bằng bao nhiêu để tạo ra cùng moment lực vặn bu-lông đó?",
        "ans": "200",
        "sol": [
            "Moment lực cần tạo ra: M = F~1~ × d~1~ = 40 × 0,25 = 10 N.m.",
            "Để tạo cùng moment lực tại d~2~ = 0,05 m: F~2~ = M / d~2~ = 10 / 0,05 = **200** (N)."
        ]
    },
    {
        "num": 2,
        "q": "Khi sử dụng đòn bẩy loại 1 để bẩy một tảng đá có trọng lượng P = 4000 N đặt tại điểm O~1~, biết khoảng cách từ điểm tựa O đến tảng đá là OO~1~ = 0,2 m và khoảng cách từ điểm tựa O đến điểm đặt lực nâng O~2~ là OO~2~ = 0,8 m. Tính độ lớn lực tác dụng F~2~ (theo đơn vị N) tối thiểu cần ấn xuống ở đầu O~2~ để bẩy tảng đá.",
        "ans": "1000",
        "sol": ["Áp dụng điều kiện cân bằng đòn bẩy: F~2~ × OO~2~ = P × OO~1~ ⇒ F~2~ = (4000 × 0,2) / 0,8 = **1000** (N)."]
    },
    {
        "num": 3,
        "q": "Để nâng một cối đá có trọng lượng P = 8000 N ở điểm O~1~, công nhân tác dụng lực F~2~ = 2000 N vào điểm O~2~ của đòn bẩy. Nếu khoảng cách từ điểm tựa O đến cối đá là OO~1~ = 0,5 m thì khoảng cách cánh tay đòn OO~2~ (mét) phải bằng bao nhiêu?",
        "ans": "2",
        "sol": ["Từ P × OO~1~ = F~2~ × OO~2~ ⇒ OO~2~ = (8000 × 0,5) / 2000 = **2** (m)."]
    },
    {
        "num": 4,
        "q": "Trong bài thực hành khảo sát áp suất chất lỏng, một học sinh đục 3 lỗ nhỏ ở các độ sâu 10 cm, 20 cm và 30 cm trên thành một chai nhựa chứa đầy nước. Tia nước phun ra xa nhất khỏi chân bình là tia nước chảy ra từ vị trí lỗ đục ở độ sâu bao nhiêu xentimét (cm)?",
        "ans": "30",
        "sol": ["Áp suất chất lỏng tăng theo độ sâu (p = d.h). Lỗ càng sâu áp suất nước càng lớn nên tia nước phun ra càng xa ⇒ ở độ sâu **30** cm."]
    },
    {
        "num": 5,
        "q": "Người ta ứng dụng áp suất khí quyển để phễu giác mút treo tường dính chặt vào mặt kính phẳng. Cho diện tích phễu giác mút bị ép là S = 0,01 m^2^ và áp suất khí quyển là p = 100 000 Pa. Tính độ lớn áp lực F (theo đơn vị Niutơn – N) do khí quyển nén chặt giác mút vào tường kính.",
        "ans": "1000",
        "sol": ["Áp lực do khí quyển nén giác mút: F = p × S = 100 000 × 0,01 = **1000** (N)."]
    },
    {
        "num": 6,
        "q": "Trong bài thực hành xác định khối lượng riêng của khối gang hình hộp chữ nhật, học sinh đo được các kích thước tương ứng là a = 2 cm, b = 3 cm, c = 5 cm và khối lượng cân được m = 210 g. Tính khối lượng riêng D của khối gang theo đơn vị kg/m^3^.",
        "ans": "7000",
        "sol": [
            "Thể tích khối gang: V = a.b.c = 2 × 3 × 5 = 30 cm^3^ = 30 × 10^-6^ m^3^.",
            "Khối lượng: m = 210 g = 0,21 kg ⇒ D = m / V = 0,21 / (30 × 10^-6^) = **7000** (kg/m^3^)."
        ]
    },
    {
        "num": 7,
        "q": "Trong thí nghiệm xác định khối lượng riêng của dung dịch nước muối, học sinh cân ống đong rỗng thu được m~1~ = 120 g. Rót vào ống đong V = 100 cm^3^ nước muối rồi cân lại thu được m~2~ = 240 g. Tính khối lượng riêng D của nước muối theo đơn vị kg/m^3^.",
        "ans": "1200",
        "sol": [
            "Khối lượng nước muối: m = m~2~ - m~1~ = 240 - 120 = 120 g = 0,12 kg; thể tích V = 100 cm^3^ = 10^-4^ m^3^.",
            "Khối lượng riêng: D = m / V = 0,12 / 10^-4^ = **1200** (kg/m^3^)."
        ]
    },
    {
        "num": 8,
        "q": "Khi thực hành xác định khối lượng riêng của một hòn sỏi nhỏ không thấm nước, học sinh dùng cân điện tử đo được khối lượng sỏi m = 54 g. Thả ngập hòn sỏi vào bình chia độ chứa V~1~ = 50 cm^3^ nước thì nước dâng lên V~2~ = 70 cm^3^. Tính khối lượng riêng D của hòn sỏi theo đơn vị g/cm^3^ dưới dạng số thập phân.",
        "ans": "2,7",
        "sol": [
            "Thể tích hòn sỏi: V = V~2~ - V~1~ = 70 - 50 = 20 cm^3^.",
            "Khối lượng riêng: D = m / V = 54 / 20 = **2,7** (g/cm^3^)."
        ]
    },
    {
        "num": 9,
        "q": "Một người thợ dùng cờ lê dài d = 0,25 m để vặn một chiếc bu-lông. Biết lực tác dụng vuông góc với cán cờ lê có độ lớn F = 40 N. Độ lớn moment lực (tính theo đơn vị N.m) tác dụng lên bu-lông là bao nhiêu?",
        "ans": "10",
        "sol": ["Độ lớn moment lực: M = F × d = 40 × 0,25 = **10** (N.m)."]
    },
    {
        "num": 10,
        "q": "Để mở một cánh cửa nặng, một học sinh tác dụng lực vuông góc vào mép cánh cửa cách trục bản lề 0,8 m với moment lực là 12 N.m. Độ lớn của lực tác dụng (tính theo đơn vị N) là bao nhiêu?",
        "ans": "15",
        "sol": ["Từ M = F × d ⇒ F = M / d = 12 / 0,8 = **15** (N)."]
    },
    {
        "num": 11,
        "q": "Trong bài thực hành xác định khối lượng riêng của một khối gỗ hình hộp chữ nhật, học sinh dùng cân điện tử đo được khối lượng m = 120 g và dùng thước đo được các kích thước chiều dài, chiều rộng, chiều cao lần lượt là 5 cm, 4 cm, 3 cm. Khối lượng riêng của khối gỗ (tính theo đơn vị g/cm^3^) là bao nhiêu?",
        "ans": "2",
        "sol": [
            "Thể tích khối gỗ: V = 5 × 4 × 3 = 60 cm^3^.",
            "Khối lượng riêng: D = m / V = 120 / 60 = **2** (g/cm^3^)."
        ]
    },
    {
        "num": 12,
        "q": "Để xác định khối lượng riêng của một lượng nước sạch trong phòng thí nghiệm, một nhóm học sinh tiến hành 3 bước chính: (1) Đổ nước vào ống đong để đo thể tích V; (2) Cân khối lượng cốc rỗng m~1~ và cân khối lượng cốc đựng nước m~2~; (3) Tính khối lượng nước m = m~2~ - m~1~ rồi tính D = m / V. Nếu m~1~ = 50 g, m~2~ = 130 g và V = 80 cm^3^ thì khối lượng riêng của nước (theo đơn vị g/cm^3^) bằng bao nhiêu?",
        "ans": "1",
        "sol": ["m = 130 - 50 = 80 g ⇒ D = m / V = 80 / 80 = **1** (g/cm^3^)."]
    },
    {
        "num": 13,
        "q": "Một bình hình trụ chứa nước đặt thẳng đứng có diện tích đáy S = 0,05 m^2^. Áp lực của cột nước tác dụng lên toàn bộ đáy bình là F = 100 N. Áp suất của nước tác dụng lên đáy bình (tính theo đơn vị Pa) là bao nhiêu?",
        "ans": "2000",
        "sol": ["Áp suất của nước tác dụng lên đáy bình: p = F / S = 100 / 0,05 = **2000** (Pa)."]
    },
    {
        "num": 14,
        "q": "Một giác mút bằng cao su có diện tích tiếp xúc với mặt kính phẳng là S = 10 cm^2^. Sau khi ấn chặt để đẩy hết không khí bên trong ra ngoài, áp suất khí quyển bên ngoài tác dụng vuông góc lên mặt giác mút là p = 100 000 Pa. Độ lớn áp lực do khí quyển ép chặt giác mút vào kính (tính theo đơn vị N) là bao nhiêu?",
        "ans": "100",
        "sol": [
            "Đổi diện tích: S = 10 cm^2^ = 10 × 10^-4^ m^2^ = 0,001 m^2^.",
            "Áp lực khí quyển: F = p × S = 100 000 × 0,001 = **100** (N)."
        ]
    },
    {
        "num": 15,
        "q": "Ở điều kiện tiêu chuẩn tại mực nước biển, áp suất khí quyển có giá trị khoảng 760 mmHg. Khi một người di chuyển từ mặt đất lên đỉnh núi cao, áp suất khí quyển bên ngoài tai giảm xuống còn 600 mmHg. Độ chênh lệch áp suất khí quyển giữa hai vị trí này (tính theo đơn vị mmHg) là bao nhiêu?",
        "ans": "160",
        "sol": ["Độ chênh lệch áp suất khí quyển: Δp = 760 - 600 = **160** (mmHg)."]
    },
    {
        "num": 16,
        "q": "Cho phương trình hóa học: 2Mg + O~2~ → (t°) 2MgO. Tỉ lệ số nguyên tử Mg : số phân tử O~2~ : số đơn vị công thức MgO trong phương trình là 2 : a : 2. Giá trị của a là bao nhiêu?",
        "ans": "1",
        "sol": ["Trong phương trình hóa học đã cân bằng, hệ số của O~2~ là **1** ⇒ a = **1**."]
    },
    {
        "num": 17,
        "q": "Khi cân bằng phương trình hóa học của phản ứng đốt cháy aluminium (Al) trong khí oxygen (O~2~) tạo thành aluminium oxide (Al~2~O~3~) với hệ số nguyên tối giản: aAl + bO~2~ → (t°) cAl~2~O~3~. Tổng các hệ số nguyên tối giản (a + b + c) bằng bao nhiêu?",
        "ans": "9",
        "sol": ["Phương trình hóa học cân bằng: 4Al + 3O~2~ → (t°) 2Al~2~O~3~ ⇒ a = 4, b = 3, c = 2 ⇒ a + b + c = 4 + 3 + 2 = **9**."]
    },
    {
        "num": 18,
        "q": "Trong thực tiễn đời sống và phòng thí nghiệm, có 4 hiện tượng sau liên quan đến tốc độ phản ứng hóa học:\n1. Quạt gió vào bếp than để than cháy nhanh và mạnh hơn.\n2. Bảo quản thịt, cá tươi trong ngăn mát hoặc ngăn đông tủ lạnh để chậm bị ôi thiu.\n3. Dùng dung dịch HCl đặc (nồng độ cao) sủi bọt khí mạnh hơn dung dịch HCl loãng khi tác dụng với cùng lượng đá vôi (CaCO~3~).\n4. Cất giữ thực phẩm đã nấu chín trong tủ lạnh giúp thức ăn để được lâu hơn so với để ở nhiệt độ phòng.\nHãy viết liền số thứ tự (từ nhỏ đến lớn, không dấu cách) các hiện tượng thể hiện **ảnh hưởng của nhiệt độ** đến tốc độ phản ứng hóa học.",
        "ans": "24",
        "sol": [
            "- (1) và (3) thể hiện ảnh hưởng của **nồng độ** chất tham gia.",
            "- **(2) và (4)** dùng tủ lạnh để hạ thấp nhiệt độ làm chậm tốc độ phản ứng phân hủy/ôi thiu thực phẩm ⇒ ảnh hưởng của **nhiệt độ**. Đáp án: **24**."
        ]
    },
    {
        "num": 19,
        "q": "Xét 4 mệnh đề sau về phương trình hóa học:\n1. Phương trình hóa học dùng để biểu diễn chi tiết các hiện tượng vật lí.\n2. Lập phương trình hóa học gồm 3 bước: viết sơ đồ, cân bằng và viết phương trình hoàn chỉnh.\n3. Tỉ lệ hệ số của các chất trong phương trình cho biết tỉ lệ khối lượng chính xác của chúng.\n4. Cân bằng phương trình hóa học là làm cho số nguyên tử của mỗi nguyên tố ở hai vế bằng nhau.\nSố thứ tự tăng dần các mệnh đề đúng:",
        "ans": "24",
        "sol": [
            "- (1) Sai (biểu diễn ngắn gọn phản ứng hóa học); (2) **Đúng**; (3) Sai (cho biết tỉ lệ số nguyên tử/phân tử hoặc tỉ lệ số mol, không phải tỉ lệ khối lượng); (4) **Đúng**.",
            "Các mệnh đề đúng là **(2) và (4)** ⇒ Đáp án: **24**."
        ]
    },
    {
        "num": 20,
        "q": "Xét 4 mệnh đề sau về phương trình hóa học:\n1. Bước cuối cùng trong việc lập PTHH là thay mũi tên nét đứt (--->) bằng mũi tên nét liền (→).\n2. Phương trình hóa học chỉ cho ta biết tên các chất, không cung cấp thông tin về tỉ lệ phản ứng.\n3. Hệ số đặt trước các công thức hóa học phải là những số nguyên đơn giản nhất.\n4. Định luật bảo toàn khối lượng không áp dụng được khi lập phương trình hóa học của phản ứng cháy.\nSố thứ tự tăng dần các mệnh đề **sai**:",
        "ans": "24",
        "sol": [
            "- (1) Đúng; (2) **Sai** (PTHH cho biết cả tỉ lệ số nguyên tử, phân tử các chất); (3) Đúng; (4) **Sai** (Định luật bảo toàn khối lượng áp dụng cho mọi phản ứng hóa học, kể cả phản ứng cháy).",
            "Các mệnh đề sai là **(2) và (4)** ⇒ Đáp án: **24**."
        ]
    },
    {
        "num": 21,
        "q": "Nối sơ đồ phản ứng chữ ở Cột A với phương trình hóa học tương ứng ở Cột B theo thứ tự a, b, c, d đúng là:",
        "table_data": [
            ["Cột A", "Cột B"],
            ["a. Hydrogen + Oxygen → Nước", "1. 3Fe + 2O~2~ → Fe~3~O~4~"],
            ["b. Iron + Oxygen → Iron(II, III) oxide", "2. C + O~2~ → CO~2~"],
            ["c. Zinc + Hydrochloric acid → Zinc chloride + Hydrogen", "3. 2H~2~ + O~2~ → 2H~2~O"],
            ["d. Carbon + Oxygen → Carbon dioxide", "4. Zn + 2HCl → ZnCl~2~ + H~2~"]
        ],
        "ans": "3142",
        "sol": [
            "- a) Hydrogen + Oxygen → Nước nối với **3**: 2H~2~ + O~2~ → 2H~2~O.",
            "- b) Iron + Oxygen → Iron(II, III) oxide nối với **1**: 3Fe + 2O~2~ → Fe~3~O~4~.",
            "- c) Zinc + Hydrochloric acid → Zinc chloride + Hydrogen nối với **4**: Zn + 2HCl → ZnCl~2~ + H~2~.",
            "- d) Carbon + Oxygen → Carbon dioxide nối với **2**: C + O~2~ → CO~2~.",
            "Thứ tự ghép đúng a, b, c, d là: **3142**."
        ]
    },
    {
        "num": 22,
        "q": "Thí nghiệm cho 2 mẫu đá vôi giống hệt nhau vào ống 1 (chứa dung dịch HCl 1 M) và ống 2 (chứa dung dịch HCl 0,1 M). Sau khi quan sát, 4 học sinh nêu ý kiến:\n1. Học sinh 1: Bọt khí ở ống 1 thoát ra nhanh và mãnh liệt hơn ở ống 2.\n2. Học sinh 2: Nồng độ dung dịch acid không làm thay đổi tốc độ phản ứng trong cả hai ống.\n3. Học sinh 3: Lượng khí CO~2~ sinh ra tối đa ở ống 1 nhiều gấp 10 lần ống 2.\n4. Học sinh 4: Thí nghiệm này chứng minh nồng độ chất tham gia càng cao thì tốc độ phản ứng càng nhanh.\nHỏi những học sinh nào phát biểu đúng theo thứ tự tăng dần?",
        "ans": "14",
        "sol": [
            "- **HS 1 đúng:** Ống 1 có nồng độ HCl cao hơn gấp 10 lần nên tốc độ phản ứng nhanh hơn, bọt khí sủi mạnh hơn.",
            "- HS 2 sai; HS 3 sai (cùng lượng đá vôi giống hệt nhau nên nếu acid đều dư thì lượng khí CO~2~ tối đa bằng nhau).",
            "- **HS 4 đúng:** Thí nghiệm khẳng định nồng độ chất tham gia tăng làm tốc độ phản ứng tăng.",
            "Đáp án: **14**."
        ]
    },
    {
        "num": 23,
        "q": "Đọc các ví dụ đời sống và lời giải thích sau:\n1. Để thức ăn lâu ôi thiu, người ta cất vào ngăn mát tủ lạnh (Giải thích: Giảm nhiệt độ làm chậm tốc độ phản ứng phân hủy thức ăn).\n2. Chẻ nhỏ củi sẽ làm củi cháy bùng lên nhanh hơn (Giải thích: Nhiệt độ ngọn lửa làm củi bén nhanh).\n3. Khi hầm xương, dùng nồi áp suất sẽ làm xương nhanh mềm (Giải thích: Nồi áp suất làm tăng nhiệt độ sôi của nước, từ đó tăng tốc độ phản ứng thủy phân).\n4. Cà muối vào mùa đông thường lâu chua hơn mùa hè (Giải thích: Mùa đông nhiệt độ thấp, tốc độ phản ứng lên men xảy ra chậm hơn).\nHãy chọn những câu có lời giải thích ĐÚNG theo yếu tố NHIỆT ĐỘ theo thứ tự tăng dần.",
        "ans": "134",
        "sol": [
            "- **(1) Đúng:** Hạ nhiệt độ làm chậm tốc độ phân hủy thức ăn.",
            "- (2) Sai: Chẻ nhỏ củi giúp **tăng diện tích bề mặt tiếp xúc** (không phải do yếu tố nhiệt độ ngọn lửa).",
            "- **(3) Đúng:** Nồi áp suất tăng nhiệt độ sôi (> 100 °C) giúp phản ứng thủy phân làm mềm xương xảy ra nhanh hơn.",
            "- **(4) Đúng:** Mùa đông nhiệt độ thấp làm tốc độ phản ứng lên men chua chậm lại.",
            "Đáp án: **134**."
        ]
    }
]

# ==============================================================================
# PHẦN IV: 15 CÂU TỰ LUẬN
# ==============================================================================
ESSAY_LIST = [
    {
        "num": 1,
        "q": "a) Trình bày điều kiện để một vật chìm xuống, nổi lên hoặc lơ lửng trong lòng chất lỏng dựa trên việc so sánh độ lớn giữa Lực đẩy Archimedes (F~A~) tác dụng lên vật và Trọng lượng (P) của vật.\nb) Dựa vào công thức F~A~ = d~l~.V và P = d~v~.V, hãy so sánh khối lượng riêng (hoặc trọng lượng riêng) của vật (D~v~) với chất lỏng (D~l~) để rút ra kết luận định tính khi nào vật sẽ chìm, nổi hoặc lơ lửng.",
        "lines": 6,
        "sol": [
            "**a) Dựa vào so sánh lực đẩy Archimedes (F~A~) và trọng lượng vật (P) khi nhúng chìm hoàn toàn vật trong chất lỏng:**",
            "- Vật **chìm xuống đáy** khi: P > F~A~.",
            "- Vật **lơ lửng** trong chất lỏng khi: P = F~A~.",
            "- Vật **nổi lên mặt thoáng** khi: P < F~A~.",
            "**b) Dựa vào so sánh trọng lượng riêng / khối lượng riêng (với cùng thể tích V, P = d~v~.V = 10.D~v~.V và F~A~ = d~l~.V = 10.D~l~.V):**",
            "- Vật **chìm xuống** khi: d~v~ > d~l~ (hay D~v~ > D~l~).",
            "- Vật **lơ lửng** khi: d~v~ = d~l~ (hay D~v~ = D~l~).",
            "- Vật **nổi lên** khi: d~v~ < d~l~ (hay D~v~ < D~l~)."
        ]
    },
    {
        "num": 2,
        "q": "Một nhóm học sinh lớp 8 tiến hành thí nghiệm khảo sát độ lớn Lực đẩy Archimedes tác dụng lên các khối kim loại có thể tích khác nhau nhưng chìm hoàn toàn trong nước sạch (có trọng lượng riêng d~n~ = 10 000 N/m^3^). Kết quả đo được ghi chép như sau:\n• Khối 1: Thể tích V~1~ = 100 cm^3^ = 0,0001 m^3^; Đo được lực đẩy Archimedes F~A1~ = 1,0 N.\n• Khối 2: Thể tích V~2~ = 250 cm^3^ = 0,00025 m^3^; Đo được lực đẩy Archimedes F~A2~ = 2,5 N.\n• Khối 3: Thể tích V~3~ = 400 cm^3^ = 0,0004 m^3^; Đo được lực đẩy Archimedes F~A3~ = 4,0 N.\na) Hãy kẻ và hoàn thiện Bảng tổ chức số liệu thực nghiệm vào giấy làm bài theo mẫu bên dưới (tính F~A lí thuyết~ theo công thức F~A~ = d.V). So sánh kết quả thực nghiệm đo được với công thức lý thuyết.",
        "table_data": [
            ["Tên khối vật", "Thể tích V (m^3^)", "F~A đo được~ (N)", "F~A lí thuyết~ (N)"],
            ["Khối 1", "0,0001 m^3^", "1,0", "?"],
            ["Khối 2", "0,00025 m^3^", "2,5", "?"],
            ["Khối 3", "0,0004 m^3^", "4,0", "?"]
        ],
        "q_after": "b) Nếu nhóm học sinh tiếp tục thả khối vật 1 (V~1~ = 100 cm^3^) nhúng chìm hoàn toàn vào dung dịch nước muối đậm đặc có trọng lượng riêng d~muối~ = 11 500 N/m^3^, hãy tính độ lớn Lực đẩy Archimedes F~A~' tác dụng lên khối 1 và giải thích sự chênh lệch so với khi nhúng trong nước sạch.",
        "lines": 7,
        "sol": [
            "**a) Hoàn thiện số liệu lý thuyết (áp dụng F~A~ = d~n~ × V với d~n~ = 10 000 N/m^3^):**",
            "- Khối 1: F~A1 lí thuyết~ = 10 000 × 0,0001 = **1,0 N**.",
            "- Khối 2: F~A2 lí thuyết~ = 10 000 × 0,00025 = **2,5 N**.",
            "- Khối 3: F~A3 lí thuyết~ = 10 000 × 0,0004 = **4,0 N**.",
            "- **So sánh:** Các giá trị thực nghiệm đo được **trùng khớp hoàn toàn** với kết quả tính theo công thức lý thuyết F~A~ = d.V (độ lớn lực đẩy Archimedes tỉ lệ thuận với thể tích phần chất lỏng bị vật chiếm chỗ).",
            "**b) Khi nhúng khối 1 vào nước muối đậm đặc (d~muối~ = 11 500 N/m^3^):**",
            "- F~A~' = d~muối~ × V~1~ = 11 500 × 0,0001 = **1,15 N**.",
            "- **Chênh lệch:** Lực đẩy Archimedes trong nước muối lớn hơn trong nước sạch một lượng là 1,15 - 1,0 = **0,15 N** vì trọng lượng riêng của nước muối lớn hơn trọng lượng riêng của nước sạch (d~muối~ > d~n~)."
        ]
    },
    {
        "num": 3,
        "q": "Thả một viên đất nặn hình tròn nặng 100 g vào một cốc nước, viên đất nặn lập tức bị chìm nghỉm xuống đáy cốc.\na) Giải thích tại sao viên đất nặn lại bị chìm nghỉm trong nước.\nb) Hãy đề xuất phương án biến đổi hình dạng viên đất nặn trên để khi thả lại vào cốc nước thì nó nổi trên mặt nước. Giải thích cơ sở khoa học của phương án đó dựa trên định luật Archimedes.",
        "lines": 6,
        "sol": [
            "**a) Giải thích viên đất nặn bị chìm:**",
            "- Đất nặn đặc có khối lượng riêng lớn hơn khối lượng riêng của nước (D~đất nặn~ > D~nước~), đồng thời thể tích viên đất nặn nhỏ nên lực đẩy Archimedes nhỏ hơn trọng lượng của nó (F~A~ < P), khiến viên đất nặn chìm xuống đáy.",
            "**b) Phương án và cơ sở khoa học:**",
            "- **Phương án:** Nặn (dát mỏng) viên đất nặn thành hình **chiếc thuyền hoặc cái bát rỗng** có thành cao rồi đặt nhẹ lên mặt nước.",
            "- **Giải thích:** Khi tạo khoang rỗng bên trong, tổng trọng lượng P của đất nặn không đổi nhưng **thể tích phần nước bị chiếm chỗ V tăng lên rất lớn** (khối lượng riêng trung bình của chiếc thuyền đất nặn + không khí bên trong nhỏ hơn nước) ⇒ Lực đẩy Archimedes F~A~ = d~n~.V tăng lên đủ lớn để cân bằng với trọng lượng P, giúp thuyền đất nặn nổi trên mặt nước."
        ]
    },
    {
        "num": 4,
        "q": "Một phao cứu sinh hình hộp chữ nhật được làm bằng chất nhẹ có thể tích toàn phần V = 0,08 m^3^ và khối lượng phao m = 16 kg. Biết khối lượng riêng của nước ngọt là D~n~ = 1000 kg/m^3^ (trọng lượng riêng d~n~ = 10 000 N/m^3^).\na) Tính khối lượng riêng D~p~ của chất làm phao. Giải thích vì sao phao cứu sinh này có thể tự nổi trên mặt nước.\nb) Tính thể tích phần phao bị chìm trong nước khi phao tự do nổi trên mặt nước (chưa chở người).\nc) Tính số người tối đa (mỗi người có khối lượng trung bình 60 kg) mà phao có thể hỗ trợ chở trên sông mà phao vẫn không bị ngập hoàn toàn dưới nước.",
        "lines": 8,
        "sol": [
            "**a) Khối lượng riêng của phao và giải thích:**",
            "- D~p~ = m / V = 16 / 0,08 = **200 kg/m^3^**.",
            "- Vì D~p~ = 200 kg/m^3^ < D~n~ = 1000 kg/m^3^ nên phao cứu sinh có thể tự nổi trên mặt nước.",
            "**b) Thể tích phần phao bị chìm khi tự nổi (chưa chở người):**",
            "- Trọng lượng phao: P~p~ = 10.m = 10 × 16 = 160 N.",
            "- Khi phao nổi cân bằng: F~A~ = P~p~ ⇒ d~n~.V~chìm~ = 160 ⇒ V~chìm~ = 160 / 10 000 = **0,016 m^3^** (hay 16 lít).",
            "**c) Số người tối đa phao có thể đỡ (tính theo trọng lượng trên phao chưa ngập hoàn toàn):**",
            "- Lực đẩy Archimedes cực đại khi phao ngập sát mép: F~A,max~ = d~n~.V = 10 000 × 0,08 = **800 N**.",
            "- Trọng lượng tối đa của người mà phao gánh thêm được: P~người,max~ = F~A,max~ - P~p~ = 800 - 160 = **640 N** (tương ứng 64 kg).",
            "- Trọng lượng 1 người (60 kg): P~1~ = 10 × 60 = 600 N.",
            "- Số người tối đa: N = 640 / 600 ≈ 1,07 ⇒ phao chở an toàn tối đa được **1 người**."
        ]
    },
    {
        "num": 5,
        "q": "Một nhóm học sinh thả ba khối vật liệu đặc khác nhau có cùng thể tích V = 200 cm^3^ vào một bể nước lớn (biết khối lượng riêng của nước là D~nước~ = 1000 kg/m^3^, tương ứng với trọng lượng riêng d~nước~ = 10 000 N/m^3^):\n- Vật 1 làm bằng gỗ thông có khối lượng riêng D~1~ = 500 kg/m^3^.\n- Vật 2 làm bằng nhựa đặc có khối lượng riêng D~2~ = 1000 kg/m^3^.\n- Vật 3 làm bằng sắt có khối lượng riêng D~3~ = 7800 kg/m^3^.\na) Nêu điều kiện để một vật nổi lên, lơ lửng hoặc chìm xuống khi thả vào trong một chất lỏng dựa trên sự so sánh giữa trọng lực (hoặc khối lượng riêng của vật) với lực đẩy Archimedes (hoặc khối lượng riêng của chất lỏng).\nb) Dự đoán và giải thích hiện tượng xảy ra đối với từng vật (Vật 1, Vật 2, Vật 3) khi thả chúng vào bể nước trên.",
        "lines": 7,
        "sol": [
            "**a) Điều kiện nổi, lơ lửng, chìm:**",
            "- Vật **nổi lên** khi P < F~A~ (hay D~vật~ < D~chất lỏng~).",
            "- Vật **lơ lửng** khi P = F~A~ (hay D~vật~ = D~chất lỏng~).",
            "- Vật **chìm xuống** khi P > F~A~ (hay D~vật~ > D~chất lỏng~).",
            "**b) Dự đoán và giải thích cho 3 vật (so sánh với D~nước~ = 1000 kg/m^3^):**",
            "- **Vật 1 (gỗ thông, D~1~ = 500 kg/m^3^):** Vì D~1~ < D~nước~ (P~1~ = 1 N < F~A~ = 2 N) ⇒ Vật 1 **nổi lên** trên mặt nước.",
            "- **Vật 2 (nhựa đặc, D~2~ = 1000 kg/m^3^):** Vì D~2~ = D~nước~ (P~2~ = 2 N = F~A~ = 2 N) ⇒ Vật 2 **lơ lửng** trong lòng nước.",
            "- **Vật 3 (sắt, D~3~ = 7800 kg/m^3^):** Vì D~3~ > D~nước~ (P~3~ = 15,6 N > F~A~ = 2 N) ⇒ Vật 3 **chìm xuống** đáy bể."
        ]
    },
    {
        "num": 6,
        "q": "Trong một thí nghiệm, học sinh cho cùng một khối lượng đá vôi (CaCO~3~) **dạng viên** vào cốc (1) và **dạng bột mịn** vào cốc (2), rồi rót vào mỗi cốc cùng một thể tích dung dịch giấm ăn ở nhiệt độ phòng.\na) Quan sát hiện tượng sủi bọt khí, hãy **so sánh tốc độ phản ứng** xảy ra ở cốc (1) và cốc (2).\nb) Nêu **yếu tố** đã làm thay đổi tốc độ phản ứng trong thí nghiệm trên.",
        "lines": 5,
        "sol": [
            "**a) So sánh:** Ở **cốc (2)** (đá vôi dạng bột mịn), bọt khí sủi lên nhanh và mãnh liệt hơn, đá vôi tan nhanh hơn so với cốc (1) (dạng viên) ⇒ **Tốc độ phản ứng ở cốc (2) lớn hơn ở cốc (1)**.",
            "**b) Yếu tố ảnh hưởng:** **Diện tích bề mặt tiếp xúc** của chất rắn (CaCO~3~). Khi nghiền nhỏ thành bột mịn, tổng diện tích bề mặt tiếp xúc giữa đá vôi và dung dịch giấm ăn tăng lên rất nhiều làm tốc độ phản ứng tăng nhanh."
        ]
    },
    {
        "num": 7,
        "q": "Trong giờ thực hành thí nghiệm về tốc độ phản ứng giữa kẽm (Zn) và dung dịch hydrochloric acid (HCl), một học sinh làm 2 thí nghiệm ở cùng nhiệt độ phòng:\n+ Thí nghiệm 1: Cho 1 g kẽm viên vào 20 mL dung dịch HCl nồng độ 0,5 M.\n+ Thí nghiệm 2: Cho 1 g kẽm viên vào 20 mL dung dịch HCl nồng độ 2,0 M.\na) Ở thí nghiệm nào bọt khí thoát ra nhanh hơn?\nb) Hãy nêu tên yếu tố đã làm thay đổi tốc độ phản ứng trong thí nghiệm trên và rút ra kết luận về ảnh hưởng của yếu tố đó.",
        "lines": 5,
        "sol": [
            "**a)** Ở **Thí nghiệm 2** (dung dịch HCl 2,0 M), bọt khí H~2~ thoát ra nhanh và mạnh hơn so với Thí nghiệm 1 (HCl 0,5 M).",
            "**b) Yếu tố và kết luận:**",
            "- Yếu tố làm thay đổi tốc độ phản ứng: **Nồng độ** của chất tham gia phản ứng (dung dịch HCl).",
            "- **Kết luận:** Khi **tăng nồng độ** chất phản ứng thì số va chạm hiệu quả giữa các hạt tăng lên, làm **tốc độ phản ứng tăng**."
        ]
    },
    {
        "num": 8,
        "q": "Trong quá trình sản xuất ammonia (NH~3~) bằng phản ứng tổng hợp Haber: N~2~ + 3H~2~ → 2NH~3~. Phản ứng này trong thực tế diễn ra rất chậm, do đó người ta thường cho thêm bột sắt (Fe) mịn trộn chất xúc tiến để phản ứng xảy ra nhanh hơn.\na) Bột sắt (Fe) đóng vai trò gì trong phản ứng tổng hợp ammonia?\nb) Sau phản ứng, khối lượng của bột sắt có bị tiêu hao không? Giải thích.",
        "lines": 5,
        "sol": [
            "**a)** Bột sắt (Fe) đóng vai trò là **chất xúc tác** giúp làm tăng tốc độ phản ứng tổng hợp ammonia.",
            "**b)** Sau phản ứng, khối lượng của bột sắt **không bị tiêu hao** (giữ nguyên khối lượng và tính chất hóa học), vì bản chất của chất xúc tác là làm tăng tốc độ phản ứng nhưng **không bị tiêu thụ** sau khi phản ứng kết thúc."
        ]
    },
    {
        "num": 9,
        "q": "Trong quá trình xử lí khí thải ô tô bằng bộ chuyển đổi xúc tác (Catalytic converter), người ta phủ một lớp kim loại Platinum (Pt) dạng tổ ong. Khi khí thải độc hại đi qua đây sẽ phản ứng cực kì nhanh thành khí không độc xả ra môi trường.\na) Lớp kim loại Platinum (Pt) đóng vai trò gì trong bộ chuyển đổi khí thải?\nb) Chiếc ô tô chạy 10 năm thì lớp kim loại Pt này có bị tiêu hao dần khối lượng do tham gia phản ứng không?",
        "lines": 5,
        "sol": [
            "**a)** Lớp kim loại Platinum (Pt) đóng vai trò là **chất xúc tác** giúp đẩy nhanh quá trình chuyển hóa các khí thải độc hại (CO, NO~x~, hydrocarbon chưa cháy hết) thành khí ít độc hơn (CO~2~, N~2~, H~2~O).",
            "**b)** Lớp kim loại Pt **không bị tiêu hao khối lượng do tham gia phản ứng hóa học** vì chất xúc tác được bảo toàn sau phản ứng (dù qua nhiều năm sử dụng bộ chuyển đổi có thể giảm hiệu quả do bám muội than hoặc tạp chất, chứ không phải do Pt bị phản ứng tiêu thụ)."
        ]
    },
    {
        "num": 10,
        "q": "a) Nêu các thành phần của máu và chức năng của từng thành phần.\nb) Kể tên hai lĩnh vực trong xã hội mà AI không nên thay thế hoàn toàn con người. Liên hệ lĩnh vực y tế.",
        "lines": 6,
        "sol": [
            "**a) Các thành phần của máu và chức năng:**",
            "- **Huyết tương** (chiếm khoảng 55%): Duy trì máu ở trạng thái lỏng để dễ lưu thông; vận chuyển chất dinh dưỡng, chất thải, hormone và kháng thể.",
            "- **Các tế bào máu** (chiếm khoảng 45%):",
            "  + **Hồng cầu:** Vận chuyển khí oxygen (O~2~) và một phần carbon dioxide (CO~2~).",
            "  + **Bạch cầu:** Bảo vệ cơ thể chống lại vi khuẩn, virus và tác nhân gây bệnh (thực bào, tạo kháng thể).",
            "  + **Tiểu cầu:** Tham gia quá trình đông máu, bảo vệ cơ thể chống mất máu khi bị thương.",
            "**b) Hai lĩnh vực AI không nên thay thế hoàn toàn con người & liên hệ y tế:**",
            "- Hai lĩnh vực tiêu biểu: **Y tế (chăm sóc sức khỏe)** và **Giáo dục** (hoặc Pháp luật – xét xử).",
            "- **Liên hệ y tế:** AI rất hữu ích trong phân tích hình ảnh X-quang, gợi ý chẩn đoán và tra cứu dữ liệu nhanh, nhưng **không thể thay thế hoàn toàn bác sĩ** trong việc ra quyết định điều trị cuối cùng, xử lí các ca cấp cứu phức tạp, chịu trách nhiệm đạo đức – pháp lí và lắng nghe, sẻ chia, động viên tâm lí người bệnh."
        ]
    },
    {
        "num": 11,
        "q": "a) Trình bày chức năng của hồng cầu, bạch cầu, tiểu cầu và huyết tương.\nb) Nêu một ứng dụng của AI trong lĩnh vực y tế và một công việc trong y tế không nên giao hoàn toàn cho AI thực hiện.",
        "lines": 6,
        "sol": [
            "**a) Chức năng của các thành phần máu:**",
            "- **Hồng cầu:** Chứa hemoglobin giúp vận chuyển O~2~ từ phổi đến tế bào và CO~2~ từ tế bào về phổi.",
            "- **Bạch cầu:** Tham gia hệ miễn dịch, tiêu diệt vi sinh vật gây bệnh và tạo kháng thể bảo vệ cơ thể.",
            "- **Tiểu cầu:** Giúp làm đông máu tại vết thương để cầm máu.",
            "- **Huyết tương:** Duy trì máu ở trạng thái lỏng; vận chuyển chất dinh dưỡng, chất cần thiết khác và chất thải.",
            "**b) Ứng dụng và giới hạn của AI trong y tế:**",
            "- **Ứng dụng:** AI hỗ trợ phân tích nhanh phim chụp X-quang, CT, MRI để phát hiện sớm khối u hoặc tổn thương bất thường; nhắc lịch uống thuốc và theo dõi chỉ số sức khỏe.",
            "- **Công việc không nên giao hoàn toàn cho AI:** Quyết định phác đồ điều trị/phẫu thuật cuối cùng và tư vấn, chăm sóc tâm lí trực tiếp cho bệnh nhân (vì cần chuyên môn tổng hợp, sự thấu cảm và trách nhiệm pháp lí của bác sĩ)."
        ]
    },
    {
        "num": 12,
        "q": "Một người thường xuyên nhịn tiểu, uống ít nước và có thói quen ăn mặn. Theo em, những thói quen này có thể làm tăng nguy cơ mắc những bệnh nào của hệ bài tiết? Giải thích và đề xuất biện pháp phòng tránh.",
        "lines": 6,
        "sol": [
            "- **Các bệnh có nguy cơ cao:** **Sỏi thận (sỏi đường tiết niệu), viêm đường tiết niệu (viêm bàng quang, viêm niệu đạo), viêm cầu thận và suy thận**.",
            "- **Giải thích:** Uống ít nước và ăn mặn làm nồng độ muối khoáng trong nước tiểu tăng cao, dễ kết tinh tạo sỏi; thận phải làm việc quá tải để lọc muối dư gây tổn thương thận; nhịn tiểu kéo dài làm nước tiểu ứ đọng trong bàng quang tạo điều kiện cho vi khuẩn sinh sôi gây viêm nhiễm đường tiết niệu.",
            "- **Biện pháp phòng tránh:** Uống đủ 1,5 – 2 lít nước/ngày; đi tiểu ngay khi có nhu cầu (không nhịn tiểu); ăn nhạt, giảm muối và đồ chế biến sẵn; giữ vệ sinh cơ quan bài tiết sạch sẽ và khám sức khỏe định kì."
        ]
    },
    {
        "num": 13,
        "q": "Một học sinh có biểu hiện tiểu buốt, tiểu rắt nhưng vẫn chủ quan, không đi khám và thường xuyên nhịn tiểu. Em hãy giải thích nguy cơ sức khỏe của học sinh này và nêu các biện pháp phòng chống bệnh về hệ bài tiết.",
        "lines": 6,
        "sol": [
            "- **Nguy cơ sức khỏe:** Tiểu buốt, tiểu rắt là dấu hiệu điển hình của **viêm đường tiết niệu hoặc sỏi tiết niệu**. Nếu chủ quan không đi khám và tiếp tục nhịn tiểu, vi khuẩn sẽ sinh sôi mạnh và lan ngược dòng lên thận gây **viêm thận – bể thận, tổn thương thận, thậm chí dẫn đến suy thận**.",
            "- **Các biện pháp phòng chống bệnh hệ bài tiết:**",
            "  1. Báo ngay cho cha mẹ và đến cơ sở y tế khám, điều trị đúng phác đồ bác sĩ.",
            "  2. Không nhịn tiểu, uống đủ nước hằng ngày.",
            "  3. Giữ vệ sinh cơ thể và vùng bài tiết sạch sẽ hằng ngày.",
            "  4. Ăn uống hợp lí, hạn chế ăn quá mặn, quá nhiều đạm hoặc đồ ăn chứa chất tạo sỏi; không tự ý dùng thuốc."
        ]
    },
    {
        "num": 14,
        "q": "Qua điều tra tại một lớp học, em phát hiện nhiều học sinh bị cận thị, một số em có biểu hiện nhìn mờ khi đọc chữ trên bảng. Hãy đề xuất một kế hoạch tuyên truyền tại lớp nhằm hạn chế tình trạng mắc các bệnh, tật về mắt và bảo vệ thị lực cho học sinh.",
        "lines": 7,
        "sol": [
            "**Kế hoạch tuyên truyền bảo vệ thị lực tại lớp học:**",
            "1. **Mục tiêu:** Giúp 100% học sinh hiểu nguyên nhân, tác hại của cận thị và thực hành đúng các thói quen bảo vệ mắt.",
            "2. **Nội dung tuyên truyền:**",
            "   - Ngồi học đúng tư thế (lưng thẳng, khoảng cách từ mắt đến sách vở 25 – 30 cm), không đọc sách nơi thiếu sáng hoặc trên xe đang rung lắc.",
            "   - Hạn chế thời gian dùng điện thoại/máy tính; áp dụng **quy tắc 20-20-20** (cứ 20 phút nhìn gần thì nhìn xa 20 feet/6 m trong 20 giây).",
            "   - Tăng cường hoạt động ngoài trời, ngủ đủ giấc, ăn thực phẩm giàu vitamin A (cà rốt, bí đỏ, rau xanh đậm, cá, trứng) và khám mắt định kì 6 tháng/lần.",
            "3. **Hình thức tổ chức:** Thiết kế poster/infographic dán góc lớp, tổ chức buổi sinh hoạt lớp chuyên đề “Đôi mắt sáng – Tương lai tươi” kèm trò chơi hỏi đáp và ký cam kết thực hiện nhóm đôi nhắc nhở nhau tư thế ngồi học."
        ]
    },
    {
        "num": 15,
        "q": "Sau khi điều tra sức khỏe mắt tại trường, nhóm em nhận thấy một số học sinh đã bị cận thị nhưng vẫn thường xuyên sử dụng điện thoại trong thời gian dài, học bài ở nơi thiếu ánh sáng và không đeo kính theo chỉ định. Em hãy phân tích những nguy cơ từ các thói quen trên và xây dựng thông điệp tuyên truyền để thay đổi hành vi của học sinh.",
        "lines": 7,
        "sol": [
            "- **Phân tích các nguy cơ:**",
            "  + Dùng điện thoại kéo dài và học nơi thiếu sáng buộc mắt phải **điều tiết liên tục quá mức**, gây mỏi mắt, khô mắt, nhức đầu và làm **tăng độ cận thị rất nhanh**.",
            "  + Không đeo kính đúng số theo chỉ định khiến mắt phải nheo và gắng sức nhìn rõ, làm giảm hiệu quả học tập, tăng nhanh độ cận và tăng nguy cơ biến chứng về sau (nhược thị, thoái hóa võng mạc nếu cận thị nặng).",
            "- **Thông điệp tuyên truyền (ngắn gọn, ấn tượng):**",
            "  + _“Ánh sáng đủ – Đeo kính chuẩn – Giảm màn hình: Giữ vững đôi mắt sáng cho tương lai!”_",
            "  + _“Đừng để điện thoại đánh cắp thị lực của bạn – Nghỉ mắt mỗi 20 phút, đeo kính đúng chỉ định và khám mắt định kì!”_"
        ]
    }
]
