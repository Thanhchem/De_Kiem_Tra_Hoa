# -*- coding: utf-8 -*-
"""
Dữ liệu chuẩn hóa (Đề + Đáp án + Lời giải chi tiết) cho:
UBND PHƯỜNG THỦY XUÂN – TRƯỜNG THCS NGUYỄN THỊ MINH KHAI
ĐỀ CƯƠNG ÔN TẬP KIỂM TRA CUỐI HỌC KÌ I – MÔN: KHTN 7 – NĂM HỌC: 2026 - 2027

Gồm:
- A. PHẦN TRẮC NGHIỆM KHÁCH QUAN:
  + Phần I:  60 câu trắc nghiệm nhiều lựa chọn (Câu 1 -> Câu 60)
  + Phần II: 6 câu trắc nghiệm Đúng - Sai (Câu 1 -> Câu 6)
  + Phần III: 28 câu trắc nghiệm trả lời ngắn (Câu 1 -> Câu 28)
- B. PHẦN TỰ LUẬN: 12 câu (Câu 1 -> Câu 12)

Quy ước định dạng inline:
  **đậm**, _nghiêng_, ~chỉ số dưới~, ^chỉ số trên^ (không lồng ** trong _, không dùng ~ đơn lẻ).
"""

# ==============================================================================
# PHẦN I: 60 CÂU TRẮC NGHIỆM NHIỀU LỰA CHỌN
# ==============================================================================
MCQ_LIST = [
    {
        "num": 1,
        "q": "Trong thí nghiệm đo tốc độ chuyển động của viên bi bằng cổng quang điện và đồng hồ đo thời gian hiện số, vai trò của cổng quang điện là gì?",
        "opts": [
            "A. Đo trực tiếp quãng đường viên bi đi được trên máng nghiêng.",
            "B. Tạo ra lực đẩy giúp viên bi chuyển động thẳng đều trên máng.",
            "C. Đóng vai trò như công tắc điều khiển mở/đóng đồng hồ đo thời gian hiện số.",
            "D. Giữ cố định viên bi sắt tại vị trí xuất phát trước khi thả."
        ],
        "ans": "C",
        "sol": [
            "Khi viên bi đi qua cổng quang điện, nó chắn chùm tia hồng ngoại làm cổng quang điện phát tín hiệu đóng hoặc mở đồng hồ đo thời gian hiện số (tương tự công tắc điện tự động). Chọn **C**."
        ]
    },
    {
        "num": 2,
        "q": "Camera của một thiết bị bắn tốc độ ghi được thời gian một ô tô chạy từ vạch mốc 1 sang vạch mốc 2 cách nhau 10 m là 0,5 s. Nếu tốc độ giới hạn cho phép của cung đường này là 60 km/h thì kết luận nào sau đây là đúng?",
        "opts": [
            "A. Ô tô chạy với tốc độ 50 km/h, không vượt quá tốc độ cho phép.",
            "B. Ô tô chạy với tốc độ 60 km/h, đúng bằng tốc độ giới hạn cho phép.",
            "C. Ô tô chạy với tốc độ 72 km/h, đã vượt quá tốc độ cho phép.",
            "D. Ô tô chạy với tốc độ 20 km/h, thấp hơn tốc độ cho phép."
        ],
        "ans": "C",
        "sol": [
            "Tốc độ của ô tô là: v = s / t = 10 / 0,5 = 20 m/s.",
            "Đổi sang km/h: 20 m/s = 20 × 3,6 = **72 km/h** > 60 km/h ⇒ Ô tô đã vượt quá tốc độ cho phép. Chọn **C**."
        ]
    },
    {
        "num": 3,
        "q": "Khi thiết bị bắn tốc độ phát hiện một ô tô chạy vượt quá tốc độ giới hạn cho phép của cung đường, bộ phận camera sẽ tự động thực hiện thao tác nào tiếp theo?",
        "opts": [
            "A. Phát tín hiệu âm thanh cảnh báo lớn để buộc xe dừng lại ngay tại vạch mốc 2.",
            "B. Chụp số liệu về tốc độ kèm theo biển số của ô tô rồi gửi về các trạm kiểm soát giao thông để xử lí.",
            "C. Tự động xoá dữ liệu thời gian và đặt lại đồng hồ đo về trạng thái ban đầu.",
            "D. Bật đèn tín hiệu giao thông chuyển sang màu đỏ ở ngã tư phía trước."
        ],
        "ans": "B",
        "sol": [
            "Thiết bị bắn tốc độ tự động tính tốc độ của xe; nếu vượt quá giới hạn cho phép, camera sẽ chụp lại số liệu tốc độ kèm biển số xe và truyền về trạm kiểm soát giao thông để xử lí vi phạm. Chọn **B**."
        ]
    },
    {
        "num": 4,
        "q": "Ba bạn An, Bình, Đông học cùng lớp. Khi tan học, ba bạn đi cùng chiều trên đường về nhà. Tốc độ của An là 6,2 km/h, của Bình là 1,5 m/s, của Đông là 72 m/min. Kết luận nào sau đây là đúng?",
        "opts": [
            "A. Bạn An đi nhanh nhất.",
            "B. Bạn Bình đi nhanh nhất.",
            "C. Bạn Đông đi nhanh nhất.",
            "D. Ba bạn đi nhanh như nhau."
        ],
        "ans": "A",
        "sol": [
            "Đổi tốc độ của cả ba bạn về cùng đơn vị km/h:",
            "- Bạn An: v~An~ = **6,2 km/h**.",
            "- Bạn Bình: v~Bình~ = 1,5 m/s = 1,5 × 3,6 = **5,4 km/h**.",
            "- Bạn Đông: v~Đông~ = 72 m/min = (72 × 60) / 1000 = **4,32 km/h**.",
            "Vì 6,2 > 5,4 > 4,32 nên **bạn An đi nhanh nhất**. Chọn **A**."
        ]
    },
    {
        "num": 5,
        "q": "Một nhóm học sinh cần đo chiều dài của một chiếc bàn học trong lớp để làm báo cáo. Nhóm đã thực hiện các hoạt động sau:\n(1) Dùng thước đo chiều dài bàn, ghi kết quả đo và xử lí số liệu.\n(2) Ước lượng trước chiều dài bàn để chọn loại thước đo phù hợp.\n(3) Thảo luận trong nhóm về kết quả đo được và rút ra nhận xét.\n(4) Đánh giá độ chính xác của kết quả đo dựa vào loại thước và cách đo.\nTrình tự hợp lí nhất để hình thành kĩ năng đo trong tình huống trên là:",
        "opts": [
            "A. (1) → (2) → (3) → (4).",
            "B. (1) → (3) → (2) → (4).",
            "C. (3) → (2) → (4) → (1).",
            "D. (2) → (1) → (4) → (3)."
        ],
        "ans": "D",
        "sol": [
            "Trình tự chuẩn của kĩ năng đo trong KHTN: Ước lượng để chọn dụng cụ đo phù hợp **(2)** → Thực hiện đo, ghi và xử lí số liệu **(1)** → Đánh giá độ chính xác của kết quả đo **(4)** → Thảo luận và rút ra nhận xét **(3)**. Chọn **D**."
        ]
    },
    {
        "num": 6,
        "q": "Đồ thị quãng đường – thời gian của một ô tô chuyển động trên một đường thẳng được biểu diễn như hình vẽ bên dưới. Tốc độ của ô tô bằng bao nhiêu?",
        "img": "cau6_dothi_oto.png",
        "img_w": 6.6,
        "opts": [
            "A. 25 km/h.",
            "B. 50 km/h.",
            "C. 100 km/h.",
            "D. 200 km/h."
        ],
        "ans": "B",
        "sol": [
            "Từ đồ thị, chọn điểm có tọa độ (t = 2 h; s = 100 km) hoặc (t = 4 h; s = 200 km).",
            "Tốc độ của ô tô: v = s / t = 100 / 2 = **50 km/h**. Chọn **B**."
        ]
    },
    {
        "num": 7,
        "q": "Hình vẽ dưới đây là đồ thị quãng đường – thời gian của một người đi xe đạp. Tốc độ của người đi xe đạp trong 1 giờ đầu tiên là bao nhiêu?",
        "img": "cau7_dothi_xedap.png",
        "img_w": 6.8,
        "opts": [
            "A. 10 km/h.",
            "B. 15 km/h.",
            "C. 20 km/h.",
            "D. 25 km/h."
        ],
        "ans": "B",
        "sol": [
            "Từ đồ thị, trong 1 giờ đầu tiên (từ t = 0 đến t = 1,0 h), người đi xe đạp đi được quãng đường s = 15 km.",
            "Tốc độ trong 1 giờ đầu: v = s / t = 15 / 1,0 = **15 km/h**. Chọn **B**."
        ]
    },
    {
        "num": 8,
        "q": "Đồ thị quãng đường – thời gian của chuyển động có tốc độ không đổi có dạng là đường gì?",
        "opts": [
            "A. Đường thẳng.",
            "B. Không có dạng xác định.",
            "C. Đường tròn.",
            "D. Đường gấp khúc."
        ],
        "ans": "A",
        "sol": [
            "Trong chuyển động có tốc độ không đổi (chuyển động đều), quãng đường tỉ lệ thuận với thời gian (s = v.t) nên đồ thị s – t là một **đường thẳng** đi qua gốc tọa độ. Chọn **A**."
        ]
    },
    {
        "num": 9,
        "q": "Xe buýt chạy trên đường không có dải phân cách cứng với tốc độ v nào sau đây là tuân thủ quy định về tốc độ tối đa được chỉ ra trên hình?",
        "img": "cau9_bang_toc_do.png",
        "img_w": 11.2,
        "opts": [
            "A. 50 km/h < v < 80 km/h.",
            "B. 70 km/h < v < 80 km/h.",
            "C. 60 km/h < v < 70 km/h.",
            "D. 50 km/h < v < 60 km/h."
        ],
        "ans": "D",
        "sol": [
            "Theo bảng quy định tốc độ tối đa cho phép xe cơ giới trên đường bộ không có dải phân cách cứng ngoài khu vực đông dân cư, tốc độ tối đa của **ô tô buýt** là **60 km/h**.",
            "Do đó, tốc độ nằm trong khoảng **50 km/h < v < 60 km/h** là hoàn toàn tuân thủ quy định. Chọn **D**."
        ]
    },
    {
        "num": 10,
        "q": "Để đảm bảo an toàn giao thông thì người tham gia giao thông phải:",
        "opts": [
            "A. có ý thức tôn trọng các quy định về an toàn giao thông.",
            "B. có hiểu biết về ảnh hưởng của tốc độ trong an toàn giao thông.",
            "C. chỉ cần đi chậm, không cần quan sát tín hiệu, biển báo.",
            "D. vừa có ý thức tôn trọng các quy định về an toàn giao thông, vừa phải có hiểu biết về ảnh hưởng của tốc độ trong an toàn giao thông."
        ],
        "ans": "D",
        "sol": [
            "Để bảo đảm an toàn giao thông, người tham gia giao thông cần đồng thời có ý thức chấp hành quy định pháp luật và hiểu biết đầy đủ về ảnh hưởng của tốc độ đến an toàn giao thông. Chọn **D**."
        ]
    },
    {
        "num": 11,
        "q": "Phương án nào dưới đây mô tả đúng về tốc độ chuyển động?",
        "opts": [
            "A. Tốc độ cho biết mức độ nhanh hay chậm của chuyển động.",
            "B. Tốc độ cho biết vật đó chuyển động hay không.",
            "C. Đơn vị của tốc độ không phụ thuộc vào đơn vị thời gian và đơn vị chiều dài.",
            "D. Công thức tính tốc độ là v = s.t (s là quãng đường; t là thời gian)."
        ],
        "ans": "A",
        "sol": [
            "Tốc độ là đại lượng vật lí cho biết mức độ nhanh hay chậm của chuyển động, được tính bằng công thức v = s / t (đơn vị phụ thuộc vào đơn vị chiều dài và thời gian). Chọn **A**."
        ]
    },
    {
        "num": 12,
        "q": "Để đo tốc độ của một viên bi lăn trên máng nghiêng trong phòng thí nghiệm, sử dụng dụng cụ nào dưới đây?",
        "opts": [
            "A. Thước cuộn đo quãng đường, đồng hồ bấm giây để đo thời gian.",
            "B. Đồng hồ hiện số để đo thời gian.",
            "C. Máy đo tốc độ của nhà trường.",
            "D. Cổng quang điện và đồng hồ hiện số đo thời gian."
        ],
        "ans": "D",
        "sol": [
            "Trong phòng thí nghiệm KHTN 7, để đo tốc độ viên bi lăn nhanh trên máng nghiêng với độ chính xác cao, người ta dùng **cổng quang điện kết hợp đồng hồ đo thời gian hiện số** (cùng thước đo khoảng cách giữa 2 cổng). Chọn **D**."
        ]
    },
    {
        "num": 13,
        "q": "Khi đo tốc độ của viên bi sắt chuyển động từ cổng quang điện A đến cổng quang điện B, đồng hồ đo thời gian hiện số cần được cài đặt ở chế độ làm việc (MODE) nào?",
        "opts": [
            "A. Chế độ A (đo thời gian vật qua cổng A).",
            "B. Chế độ B (đo thời gian vật qua cổng B).",
            "C. Chế độ A ↔ B (đo khoảng thời gian vật di chuyển từ cổng A đến cổng B).",
            "D. Chế độ A + B (đo tổng thời gian vật chắn ở hai cổng)."
        ],
        "ans": "C",
        "sol": [
            "Để đo khoảng thời gian viên bi đi hết quãng đường từ cổng quang điện A đến cổng quang điện B, ta gạt công tắc MODE của đồng hồ đo thời gian hiện số sang chế độ **A ↔ B**. Chọn **C**."
        ]
    },
    {
        "num": 14,
        "q": "Ưu điểm vượt trội của phương pháp đo tốc độ bằng cổng quang điện kết hợp đồng hồ đo thời gian hiện số so với phương pháp dùng đồng hồ bấm giây thủ công là gì?",
        "opts": [
            "A. Không cần phải tiến hành đo quãng đường giữa hai vị trí.",
            "B. Loại bỏ hoàn toàn sai số do phản xạ bấm nút ngắt/mở của con người, cho độ chính xác cao.",
            "C. Dụng cụ rất gọn nhẹ, không cần sử dụng nguồn điện lưới hay pin.",
            "D. Có thể đo trực tiếp tốc độ của các vật chuyển động ở khoảng cách rất xa."
        ],
        "ans": "B",
        "sol": [
            "Cổng quang điện tự động đóng/ngắt đồng hồ bằng tia hồng ngoại nên loại bỏ được sai số phản xạ bấm tay của người làm thí nghiệm và đo được thời gian rất ngắn với độ chính xác cao (tới 0,001 s). Chọn **B**."
        ]
    },
    {
        "num": 15,
        "q": "Để xác định tốc độ của một vật chuyển động qua cổng quang điện nối với đồng hồ đo thời gian hiện số, học sinh cần thực hiện các phép đo trực tiếp nào?",
        "opts": [
            "A. Đo trực tiếp tốc độ bằng cảm biến của đồng hồ hiện số.",
            "B. Đo thời gian bằng đồng hồ bấm giây và đo quãng đường bằng cổng quang.",
            "C. Đo chiều rộng tấm cản quang (hoặc khoảng cách 2 cổng) bằng thước và đo thời gian chắn tia hồng ngoại bằng đồng hồ hiện số.",
            "D. Đo khối lượng của vật và khoảng thời gian vật đi qua cổng quang."
        ],
        "ans": "C",
        "sol": [
            "Tốc độ được tính theo công thức v = s / t. Ta đo trực tiếp quãng đường s (khoảng cách giữa 2 cổng quang hoặc chiều rộng tấm cản quang) bằng thước và đo trực tiếp thời gian t bằng đồng hồ hiện số nối cổng quang điện. Chọn **C**."
        ]
    },
    {
        "num": 16,
        "q": "Đồ thị quãng đường – thời gian của một xe máy chuyển động thẳng đều đi qua điểm A có tọa độ (t = 2 h; s = 60 km). Tốc độ chuyển động của xe máy là:",
        "opts": [
            "A. 20 km/h",
            "B. 30 km/h",
            "C. 40 km/h",
            "D. 60 km/h"
        ],
        "ans": "B",
        "sol": [
            "Tốc độ của xe máy: v = s / t = 60 / 2 = **30 km/h**. Chọn **B**."
        ]
    },
    {
        "num": 17,
        "q": "Đồ thị quãng đường – thời gian của một ô tô gồm 3 đoạn: từ t = 0 đến t = 1 h đi được 40 km; từ t = 1 h đến t = 2 h đồ thị nằm ngang (s = 40 km); từ t = 2 h đến t = 3 h ô tô đi từ 40 km đến 100 km. Tốc độ của ô tô trong khoảng thời gian từ t = 2 h đến t = 3 h là:",
        "opts": [
            "A. 30 km/h",
            "B. 40 km/h",
            "C. 60 km/h",
            "D. 100 km/h"
        ],
        "ans": "C",
        "sol": [
            "Trong khoảng từ t = 2 h đến t = 3 h: Δt = 3 - 2 = 1 h; quãng đường đi thêm Δs = 100 - 40 = 60 km.",
            "Tốc độ của ô tô trong đoạn này: v = Δs / Δt = 60 / 1 = **60 km/h**. Chọn **C**."
        ]
    },
    {
        "num": 18,
        "q": "Đồ thị quãng đường – thời gian của hai vật A và B xuất phát cùng lúc từ một vị trí: Sau t = 0,5 h, vật A đi được s~A~ = 20 km, vật B đi được s~B~ = 30 km. Kết luận nào sau đây đúng về tốc độ của hai vật?",
        "opts": [
            "A. Tốc độ vật A (40 km/h) lớn hơn tốc độ vật B (30 km/h).",
            "B. Tốc độ vật B (60 km/h) lớn hơn tốc độ vật A (40 km/h).",
            "C. Hai vật chuyển động với cùng tốc độ 50 km/h.",
            "D. Tốc độ vật A là 20 km/h, tốc độ vật B là 30 km/h."
        ],
        "ans": "B",
        "sol": [
            "Tốc độ vật A: v~A~ = 20 / 0,5 = **40 km/h**.",
            "Tốc độ vật B: v~B~ = 30 / 0,5 = **60 km/h**.",
            "Vậy tốc độ vật B (60 km/h) lớn hơn tốc độ vật A (40 km/h). Chọn **B**."
        ]
    },
    {
        "num": 19,
        "q": "Đồ thị quãng đường – thời gian của một người đi bộ cho biết: Trong 10 phút đầu người đó đi được 1 km; trong 20 phút tiếp theo đi thêm được 2 km. Tốc độ trung bình của người đi bộ trên toàn bộ quãng đường 3 km là:",
        "opts": [
            "A. 4 km/h",
            "B. 5 km/h",
            "C. 6 km/h",
            "D. 8 km/h"
        ],
        "ans": "C",
        "sol": [
            "Tổng quãng đường: s = 1 + 2 = 3 km.",
            "Tổng thời gian: t = 10 + 20 = 30 phút = 0,5 giờ.",
            "Tốc độ trung bình: v~tb~ = s / t = 3 / 0,5 = **6 km/h**. Chọn **C**."
        ]
    },
    {
        "num": 20,
        "q": "Cho đồ thị sau. Tốc độ của chuyển động này là:",
        "img": "cau20_dothi_ABCD.png",
        "img_w": 6.4,
        "opts": [
            "A. 1,875 m/s.",
            "B. 2,5 m/s.",
            "C. 15 m/s.",
            "D. 1,67 m/s."
        ],
        "ans": "A",
        "sol": [
            "Từ đồ thị, trong cả quá trình (từ O đến D), tổng quãng đường vật đi được là s = 15 m trong tổng thời gian t = 8 s (trong đó đoạn BC từ 4 s đến 6 s vật dừng nghỉ).",
            "Tốc độ trung bình của cả chuyển động: v = s / t = 15 / 8 = **1,875 m/s**. Chọn **A**."
        ]
    },
    {
        "num": 21,
        "q": "Trong phương pháp tìm hiểu tự nhiên, bước nào sau đây nhằm mục đích dự đoán câu trả lời cho câu hỏi nghiên cứu?",
        "opts": [
            "A. Hình thành giả thuyết.",
            "B. Quan sát và đặt câu hỏi.",
            "C. Thực hiện kế hoạch.",
            "D. Rút ra kết luận."
        ],
        "ans": "A",
        "sol": [
            "Hình thành giả thuyết là bước đưa ra câu trả lời dự đoán (có cơ sở) cho câu hỏi nghiên cứu trước khi lập kế hoạch thí nghiệm kiểm chứng. Chọn **A**."
        ]
    },
    {
        "num": 22,
        "q": "Theo mô hình nguyên tử của Rutherford – Bohr, các electron trong nguyên tử được sắp xếp như thế nào?",
        "opts": [
            "A. Đứng yên tại các vị trí ngẫu nhiên xung quanh hạt nhân.",
            "B. Chuyển động nhanh quanh hạt nhân theo từng lớp.",
            "C. Tập trung toàn bộ ở ngay tâm của nguyên tử.",
            "D. Chỉ chuyển động trên một vòng tròn duy nhất quanh hạt nhân."
        ],
        "ans": "B",
        "sol": [
            "Theo mô hình nguyên tử Rutherford – Bohr, các electron mang điện tích âm chuyển động rất nhanh xung quanh hạt nhân và được sắp xếp thành từng lớp. Chọn **B**."
        ]
    },
    {
        "num": 23,
        "q": "Phương pháp tìm hiểu tự nhiên là cách thức tìm hiểu các sự vật, hiện tượng trong tự nhiên và chứng minh được các vấn đề đó bằng các:",
        "opts": [
            "A. Suy đoán chủ quan của cá nhân.",
            "B. Ý kiến của số đông.",
            "C. Dẫn chứng khoa học.",
            "D. Kinh nghiệm dân gian truyền miệng."
        ],
        "ans": "C",
        "sol": [
            "Phương pháp tìm hiểu tự nhiên đòi hỏi mọi nhận định đều phải được kiểm chứng và chứng minh bằng các **dẫn chứng khoa học** khách quan. Chọn **C**."
        ]
    },
    {
        "num": 24,
        "q": "Đâu là trình tự đúng các bước cơ bản của phương pháp tìm hiểu tự nhiên?",
        "opts": [
            "A. Đề xuất vấn đề → Lập kế hoạch kiểm tra → Thực hiện kế hoạch → Viết báo cáo; thảo luận và chia sẻ → Rút ra kết luận.",
            "B. Hình thành giả thuyết → Quan sát, đặt câu hỏi → Lập kế hoạch kiểm tra → Rút ra kết luận → Thực hiện kế hoạch.",
            "C. Lập kế hoạch kiểm tra → Quan sát, đặt câu hỏi → Thực hiện kế hoạch → Rút ra kết luận → Viết báo cáo.",
            "D. Quan sát, đặt câu hỏi → Hình thành giả thuyết → Lập kế hoạch kiểm tra → Thực hiện kế hoạch → Rút ra kết luận."
        ],
        "ans": "D",
        "sol": [
            "Năm bước cơ bản của phương pháp tìm hiểu tự nhiên theo đúng trình tự là: (1) Quan sát và đặt câu hỏi → (2) Hình thành giả thuyết → (3) Lập kế hoạch kiểm tra giả thuyết → (4) Thực hiện kế hoạch → (5) Rút ra kết luận (và viết báo cáo, chia sẻ). Chọn **D**."
        ]
    },
    {
        "num": 25,
        "q": "Theo mô hình nguyên tử của Rutherford – Bohr, nguyên tử gồm những thành phần nào?",
        "opts": [
            "A. Hạt nhân ở trung tâm và các electron chuyển động xung quanh.",
            "B. Hạt nhân ở trung tâm và các proton chuyển động xung quanh.",
            "C. Các electron ở trung tâm và hạt nhân chuyển động xung quanh.",
            "D. Các hạt proton và neutron chuyển động thành từng lớp quanh tâm."
        ],
        "ans": "A",
        "sol": [
            "Nguyên tử gồm **hạt nhân mang điện tích dương ở trung tâm** và **các electron mang điện tích âm chuyển động xung quanh** tạo thành vỏ nguyên tử. Chọn **A**."
        ]
    },
    {
        "num": 26,
        "q": "Trong mô hình nguyên tử của Rutherford – Bohr, hạt nhân nguyên tử mang điện tích gì?",
        "opts": [
            "A. Điện tích âm.",
            "B. Điện tích dương.",
            "C. Không mang điện.",
            "D. Vừa mang điện dương vừa mang điện âm."
        ],
        "ans": "B",
        "sol": [
            "Hạt nhân nguyên tử chứa proton (mang điện tích dương) và neutron (không mang điện) nên hạt nhân mang **điện tích dương**. Chọn **B**."
        ]
    },
    {
        "num": 27,
        "q": "Khi quan sát mô hình nguyên tử của Rutherford – Bohr, ta nhận thấy cấu tạo chung của nguyên tử gồm:",
        "opts": [
            "A. Hạt nhân ở tâm và các electron chuyển động xung quanh.",
            "B. Các electron ở tâm và hạt nhân chuyển động xung quanh.",
            "C. Hạt nhân ở tâm và các hạt mang điện dương chuyển động xung quanh.",
            "D. Các hạt chuyển động tự do không theo lớp quanh một điểm bất kì."
        ],
        "ans": "A",
        "sol": [
            "Cấu tạo chung của nguyên tử gồm hạt nhân nằm ở tâm nguyên tử và vỏ gồm các electron chuyển động xung quanh hạt nhân. Chọn **A**."
        ]
    },
    {
        "num": 28,
        "q": "Theo mô hình nguyên tử của Rutherford – Bohr, đặc điểm nào sau đây mô tả đúng sự sắp xếp của electron trong nguyên tử?",
        "opts": [
            "A. Electron đứng yên tại các vị trí cố định quanh hạt nhân.",
            "B. Electron chuyển động nhanh quanh hạt nhân và xếp thành từng lớp.",
            "C. Electron chỉ chuyển động trên một quỹ đạo tròn duy nhất quanh hạt nhân.",
            "D. Electron nằm dồn hết vào phần trung tâm của nguyên tử."
        ],
        "ans": "B",
        "sol": [
            "Trong mô hình Rutherford – Bohr, các electron chuyển động rất nhanh xung quanh hạt nhân và được sắp xếp thành từng lớp theo thứ tự từ trong ra ngoài. Chọn **B**."
        ]
    },
    {
        "num": 29,
        "q": "Trong mô hình nguyên tử của Rutherford – Bohr, phát biểu nào sau đây đúng về hạt nhân nguyên tử?",
        "opts": [
            "A. Hạt nhân mang điện tích âm.",
            "B. Hạt nhân mang điện tích dương.",
            "C. Hạt nhân không mang điện.",
            "D. Hạt nhân luôn mang điện tích thay đổi theo từng lớp electron."
        ],
        "ans": "B",
        "sol": [
            "Hạt nhân nguyên tử luôn mang **điện tích dương** (do chứa các hạt proton mang điện tích dương). Chọn **B**."
        ]
    },
    {
        "num": 30,
        "q": "Khi muốn giải thích một hiện tượng tự nhiên và chứng minh lời giải thích đó có cơ sở đáng tin cậy, người học cần sử dụng cách thức nào sau đây?",
        "opts": [
            "A. Đưa ra nhận định dựa trên cảm tính cá nhân.",
            "B. Vận dụng phương pháp tìm hiểu tự nhiên và chứng minh bằng dẫn chứng khoa học.",
            "C. Lấy ý kiến biểu quyết của đa số bạn trong lớp.",
            "D. Áp dụng suy đoán chủ quan rồi mặc định là đúng."
        ],
        "ans": "B",
        "sol": [
            "Để lời giải thích hiện tượng tự nhiên đáng tin cậy, cần vận dụng phương pháp tìm hiểu tự nhiên và kiểm chứng bằng các dẫn chứng khoa học. Chọn **B**."
        ]
    },
    {
        "num": 31,
        "q": "Phương pháp tìm hiểu tự nhiên là cách thức tìm hiểu các sự vật, hiện tượng trong tự nhiên dựa trên cơ sở nào sau đây?",
        "opts": [
            "A. Những suy nghĩ và phán đoán chủ quan của con người.",
            "B. Các quan sát, thí nghiệm và bằng chứng khoa học.",
            "C. Những kinh nghiệm được truyền miệng trong dân gian.",
            "D. Ý kiến riêng của một số người có hiểu biết."
        ],
        "ans": "B",
        "sol": [
            "Phương pháp tìm hiểu tự nhiên dựa trên quan sát thực tế, tiến hành thí nghiệm và các bằng chứng khoa học khách quan. Chọn **B**."
        ]
    },
    {
        "num": 32,
        "q": "Trong phương pháp tìm hiểu tự nhiên, sau khi quan sát sự vật, hiện tượng và đặt câu hỏi nghiên cứu, người học cần thực hiện bước nào tiếp theo?",
        "opts": [
            "A. Rút ra kết luận.",
            "B. Viết báo cáo kết quả.",
            "C. Hình thành giả thuyết.",
            "D. Thảo luận và chia sẻ kết quả."
        ],
        "ans": "C",
        "sol": [
            "Bước 1 là Quan sát và đặt câu hỏi; bước 2 ngay sau đó là **Hình thành giả thuyết**. Chọn **C**."
        ]
    },
    {
        "num": 33,
        "q": "Bước nào sau đây trong phương pháp tìm hiểu tự nhiên nhằm kiểm tra tính đúng đắn của giả thuyết đã đề xuất?",
        "opts": [
            "A. Quan sát và đặt câu hỏi.",
            "B. Hình thành giả thuyết.",
            "C. Lập kế hoạch kiểm tra.",
            "D. Thực hiện kế hoạch kiểm tra."
        ],
        "ans": "D",
        "sol": [
            "Bước **Thực hiện kế hoạch kiểm tra** (làm thí nghiệm, thu thập và xử lí số liệu) trực tiếp giúp xác minh xem giả thuyết đã đề xuất là đúng hay sai. Chọn **D**."
        ]
    },
    {
        "num": 34,
        "q": "Trong học tập môn Khoa học tự nhiên, việc tiến hành thí nghiệm, thu thập và xử lí số liệu thuộc bước nào của phương pháp tìm hiểu tự nhiên?",
        "opts": [
            "A. Quan sát và đặt câu hỏi.",
            "B. Hình thành giả thuyết.",
            "C. Thực hiện kế hoạch kiểm tra.",
            "D. Viết báo cáo, thảo luận và chia sẻ."
        ],
        "ans": "C",
        "sol": [
            "Làm thí nghiệm, đo đạc, ghi chép và xử lí số liệu là nội dung cốt lõi của bước **Thực hiện kế hoạch kiểm tra**. Chọn **C**."
        ]
    },
    {
        "num": 35,
        "q": "Kết quả cuối cùng của quá trình tìm hiểu tự nhiên giúp người học thực hiện hoạt động nào sau đây?",
        "opts": [
            "A. Đưa ra kết luận dựa trên các bằng chứng thu thập được.",
            "B. Đưa ra dự đoán mà không cần kiểm chứng.",
            "C. Khẳng định giả thuyết ban đầu luôn đúng.",
            "D. Lựa chọn kết quả phù hợp với suy nghĩ cá nhân."
        ],
        "ans": "A",
        "sol": [
            "Sau khi phân tích bằng chứng, số liệu thu được, người học rút ra **kết luận** (chấp nhận hoặc bác bỏ giả thuyết ban đầu). Chọn **A**."
        ]
    },
    {
        "num": 36,
        "q": "Theo mô hình nguyên tử Rutherford – Bohr, nguyên tử có cấu tạo gồm những thành phần chính nào?",
        "opts": [
            "A. Hạt nhân và các electron.",
            "B. Proton và electron.",
            "C. Neutron và electron.",
            "D. Proton và neutron."
        ],
        "ans": "A",
        "sol": [
            "Cấu tạo chung của nguyên tử gồm hai phần chính: **hạt nhân** (ở tâm) và **các electron** (ở lớp vỏ). Chọn **A**."
        ]
    },
    {
        "num": 37,
        "q": "Theo mô hình nguyên tử Rutherford – Bohr, hạt nhân nguyên tử nằm ở vị trí nào?",
        "opts": [
            "A. Ở lớp electron ngoài cùng.",
            "B. Ở chính giữa nguyên tử.",
            "C. Phân bố đều trong nguyên tử.",
            "D. Chuyển động xung quanh các electron."
        ],
        "ans": "B",
        "sol": [
            "Hạt nhân có kích thước rất nhỏ nhưng tập trung hầu hết khối lượng và nằm ở **chính giữa (trung tâm)** nguyên tử. Chọn **B**."
        ]
    },
    {
        "num": 38,
        "q": "Theo mô hình nguyên tử Rutherford – Bohr, lớp electron thứ nhất (lớp K) chứa tối đa bao nhiêu electron?",
        "opts": [
            "A. 2 electron.",
            "B. 4 electron.",
            "C. 8 electron.",
            "D. 18 electron."
        ],
        "ans": "A",
        "sol": [
            "Lớp electron thứ nhất (trong cùng, gần hạt nhân nhất – lớp K) chứa tối đa **2 electron**. Chọn **A**."
        ]
    },
    {
        "num": 39,
        "q": "Theo mô hình nguyên tử Rutherford – Bohr, các electron được sắp xếp thành từng lớp theo thứ tự từ gần hạt nhân ra ngoài. Lớp electron thứ nhất được gọi là lớp nào?",
        "opts": [
            "A. Lớp K.",
            "B. Lớp L.",
            "C. Lớp M.",
            "D. Lớp N."
        ],
        "ans": "A",
        "sol": [
            "Các lớp electron từ trong ra ngoài lần lượt được kí hiệu là **K** (lớp 1), L (lớp 2), M (lớp 3), N (lớp 4)... Chọn **A**."
        ]
    },
    {
        "num": 40,
        "q": "Theo mô hình nguyên tử Rutherford – Bohr, lớp electron thứ hai (lớp L) có số electron tối đa là bao nhiêu?",
        "opts": [
            "A. 2 electron.",
            "B. 4 electron.",
            "C. 8 electron.",
            "D. 18 electron."
        ],
        "ans": "C",
        "sol": [
            "Lớp electron thứ hai (lớp L) chứa tối đa **8 electron** (theo công thức 2n^2^ với n = 2 ⇒ 2 × 2^2^ = 8). Chọn **C**."
        ]
    },
    {
        "num": 41,
        "q": "Ở một số trang trại trồng rau trong nhà kính, người ta bổ sung khí carbon dioxide vào không khí và tưới nước nhỏ giọt để tăng năng suất. Nhờ có đủ ánh sáng, nước và khí carbon dioxide, lá rau quang hợp mạnh và tạo ra sản phẩm là:",
        "opts": [
            "A. khí carbon dioxide và nước.",
            "B. khí nitrogen và glucose.",
            "C. tinh bột và khí carbon dioxide.",
            "D. glucose và khí oxygen."
        ],
        "ans": "D",
        "sol": [
            "Phương trình quang hợp: Nước + Carbon dioxide → (Ánh sáng, Diệp lục) → **Glucose + Oxygen**. Chọn **D**."
        ]
    },
    {
        "num": 42,
        "q": "Sau khi chạy bền 800 m trong giờ Giáo dục thể chất, bạn Huy thở gấp, cơ thể nóng lên và ra nhiều mồ hôi. Nguyên nhân là các tế bào cơ tăng cường hô hấp tế bào để có năng lượng hoạt động. Phương trình dạng chữ nào sau đây mô tả đúng quá trình đó?",
        "opts": [
            "A. Nước + Carbon dioxide → Glucose + Oxygen.",
            "B. Glucose + Oxygen → Carbon dioxide + Nước + Năng lượng (ATP + nhiệt).",
            "C. Glucose + Carbon dioxide → Oxygen + Nước + Năng lượng (ATP + nhiệt).",
            "D. Carbon dioxide + Nước + Năng lượng → Glucose + Oxygen."
        ],
        "ans": "B",
        "sol": [
            "Hô hấp tế bào là quá trình phân giải chất hữu cơ (glucose) có sự tham gia của oxygen tạo ra carbon dioxide, nước và giải phóng năng lượng (ATP + nhiệt): **Glucose + Oxygen → Carbon dioxide + Nước + Năng lượng (ATP + nhiệt)**. Chọn **B**."
        ]
    },
    {
        "num": 43,
        "q": "Trong giờ thực hành, bạn Lan bóc lớp biểu bì mặt dưới của lá cây thài lài tía, quan sát dưới kính hiển vi và vẽ lại cấu tạo khí khổng như Hình 1. Dựa vào Hình 1, phát biểu nào sau đây mô tả đúng cấu tạo và chức năng của khí khổng?",
        "img": "cau43_hinh1_khi_khong.png",
        "img_w": 6.4,
        "img_caption": "Hình 1. Cấu tạo khí khổng ở biểu bì lá (Lan vẽ lại)",
        "opts": [
            "A. Gồm một tế bào hình hạt đậu, ở giữa có khe hở; chỉ có chức năng thoát hơi nước.",
            "B. Gồm hai tế bào hình hạt đậu có thành ngoài dày, thành trong mỏng; là nơi hấp thụ nước và chất khoáng.",
            "C. Gồm nhiều tế bào biểu bì xếp sát nhau, không có khe hở; chỉ có chức năng bảo vệ lá.",
            "D. Gồm hai tế bào hình hạt đậu nằm áp sát nhau, thành trong dày, thành ngoài mỏng; là nơi trao đổi khí và thoát hơi nước."
        ],
        "ans": "D",
        "sol": [
            "Mỗi khí khổng gồm **hai tế bào hình hạt đậu** xếp úp vào nhau tạo nên khe khí khổng ở giữa; mỗi tế bào có **thành trong dày, thành ngoài mỏng** và chứa lục lạp. Khí khổng có chức năng **trao đổi khí** (CO~2~, O~2~) và **thoát hơi nước**. Chọn **D**."
        ]
    },
    {
        "num": 44,
        "q": "Những buổi sáng rét đậm, khi thở ra bằng mũi, ta thấy có “làn khói” trắng bay ra trước mũi do hơi nước trong khí thở ra gặp lạnh. Cho các cơ quan của hệ hô hấp ở người: (1) phế quản; (2) khoang mũi; (3) phổi (phế nang); (4) khí quản; (5) hầu (họng). Dựa vào sơ đồ đường đi của khí qua các cơ quan của hệ hô hấp, khí thở ra đi từ phổi ra ngoài môi trường theo thứ tự nào sau đây?",
        "opts": [
            "A. (3) → (1) → (4) → (5) → (2).",
            "B. (2) → (5) → (4) → (1) → (3).",
            "C. (3) → (4) → (1) → (5) → (2).",
            "D. (3) → (1) → (5) → (4) → (2)."
        ],
        "ans": "A",
        "sol": [
            "Khi thở ra, không khí đi từ trong ra ngoài: **Phổi (phế nang) (3) → Phế quản (1) → Khí quản (4) → Hầu/họng (5) → Khoang mũi (2)** → Môi trường ngoài. Chọn **A**."
        ]
    },
    {
        "num": 45,
        "q": "Gia đình bạn Nam trồng một luống rau cải. Sau khi rải phân đạm dạng hạt quanh gốc rau, bố Nam luôn tưới nước ngay. Việc làm này giúp:",
        "opts": [
            "A. phân hoà tan, rễ cây hấp thụ được chất khoáng.",
            "B. cây không cần thoát hơi nước nữa.",
            "C. tiêu diệt sâu bệnh hại trong đất.",
            "D. lá cây quang hợp được vào ban đêm."
        ],
        "ans": "A",
        "sol": [
            "Rễ cây chỉ hấp thụ được chất khoáng ở dạng ion hoà tan trong nước. Tưới nước sau khi bón phân giúp phân đạm hoà tan vào đất, giảm nồng độ phân cục bộ và giúp rễ hấp thụ thuận lợi. Chọn **A**."
        ]
    },
    {
        "num": 46,
        "q": "Quan sát Hình 2 mô tả sự trao đổi khí qua khí khổng ở lá cây bàng trên sân trường vào hai thời điểm. Mũi tên liền (1), (3) chỉ khí đi từ môi trường vào lá; mũi tên đứt (2), (4) chỉ khí đi từ lá ra môi trường. Các khí (1), (2), (3), (4) lần lượt là:",
        "img": "cau46_hinh2_trao_doi_khi.png",
        "img_w": 11.4,
        "img_caption": "Hình 2. Trao đổi khí qua khí khổng ở lá cây bàng",
        "opts": [
            "A. O~2~; CO~2~; CO~2~; O~2~.",
            "B. CO~2~; O~2~; O~2~; CO~2~.",
            "C. CO~2~; O~2~; CO~2~; O~2~.",
            "D. O~2~; CO~2~; O~2~; CO~2~."
        ],
        "ans": "B",
        "sol": [
            "- Lúc 9 giờ sáng trời nắng, quang hợp diễn ra mạnh hơn hô hấp: lá lấy vào **CO~2~ (1)** và thải ra **O~2~ (2)**.",
            "- Lúc 22 giờ đêm (không có ánh sáng), cây không quang hợp mà chỉ hô hấp: lá lấy vào **O~2~ (3)** và thải ra **CO~2~ (4)**.",
            "Thứ tự đúng là **CO~2~; O~2~; O~2~; CO~2~**. Chọn **B**."
        ]
    },
    {
        "num": 47,
        "q": "Bạn Hoa thường bỏ bữa sáng để kịp giờ học, nên đến tiết thứ tư hay mệt mỏi, chóng mặt, khó tập trung. Lời khuyên hợp lí nhất cho Hoa là:",
        "opts": [
            "A. uống nước ngọt có ga thay cho bữa sáng.",
            "B. ăn thật nhiều vào bữa trưa để bù lại.",
            "C. ăn sáng đủ chất (có tinh bột, chất đạm, rau quả) trước khi đến trường.",
            "D. ngủ thêm vào giờ ra chơi là đủ."
        ],
        "ans": "C",
        "sol": [
            "Bữa sáng cung cấp nguồn năng lượng và dưỡng chất thiết yếu sau một đêm dài, giúp duy trì đường huyết ổn định để học tập hiệu quả. Hoa nên **ăn sáng đầy đủ chất dinh dưỡng** trước khi đến lớp. Chọn **C**."
        ]
    },
    {
        "num": 48,
        "q": "Một luống rau cải có lá vàng úa, cây còi cọc, chậm lớn. Cán bộ khuyến nông kết luận cây bị “nitrogen deficiency” (thiếu nitrogen) và khuyên bón loại phân bón (fertilizer) chứa nguyên tố N – chữ cái đầu tiên trong kí hiệu N-P-K in trên bao phân. Nitrogen có vai trò nào sau đây đối với cây?",
        "opts": [
            "A. Là thành phần chủ yếu của nước trong tế bào cây.",
            "B. Là nguyên tố cần thiết để cây tổng hợp protein và diệp lục.",
            "C. Chỉ giúp rễ hút nước, không tham gia cấu tạo cơ thể cây.",
            "D. Là nguồn cung cấp năng lượng trực tiếp cho mọi hoạt động của cây."
        ],
        "ans": "B",
        "sol": [
            "Nitrogen (đạm) là nguyên tố khoáng đa lượng thiết yếu giúp thực vật tổng hợp **protein** (cấu tạo tế bào, kích thích sinh trưởng) và **diệp lục** (giúp lá xanh tốt, quang hợp mạnh). Chọn **B**."
        ]
    },
    {
        "num": 49,
        "q": "Một luống rau cải có lá vàng úa, cây còi cọc, chậm lớn. Cán bộ khuyến nông kết luận cây bị thiếu nguyên tố đạm (N) và khuyên bón thêm phân bón chứa nguyên tố này – chữ cái đầu tiên trong kí hiệu N-P-K in trên bao phân. Hai cụm từ tiếng Anh nào sau đây lần lượt có nghĩa là “thiếu đạm” và “phân bón”?",
        "opts": [
            "A. fertilizer; nitrogen deficiency.",
            "B. nitrogen deficiency; fertilizer.",
            "C. nutrient; solvent.",
            "D. solvent; nitrogen deficiency."
        ],
        "ans": "B",
        "sol": [
            "Trong tiếng Anh chuyên ngành Sinh học – Nông nghiệp: **nitrogen deficiency** = thiếu đạm (thiếu nitrogen); **fertilizer** = phân bón. Chọn **B**."
        ]
    },
    {
        "num": 50,
        "q": "Vào buổi sáng có nắng, ở lá cây đang quang hợp, sự trao đổi khí qua khí khổng diễn ra như thế nào?",
        "opts": [
            "A. Khí oxygen đi vào lá, khí carbon dioxide đi ra môi trường.",
            "B. Chỉ có hơi nước đi ra, không có sự trao đổi khí.",
            "C. Khí carbon dioxide và khí oxygen cùng đi vào lá.",
            "D. Khí carbon dioxide đi vào lá, khí oxygen đi ra môi trường."
        ],
        "ans": "D",
        "sol": [
            "Khi có ánh sáng mặt trời, lá cây quang hợp hấp thụ **khí carbon dioxide (CO~2~)** từ môi trường vào lá và giải phóng **khí oxygen (O~2~)** ra môi trường qua khí khổng. Chọn **D**."
        ]
    },
    {
        "num": 51,
        "q": "Khi xây dựng sơ đồ mô tả quá trình quang hợp ở cây xanh, học sinh cần xác định các chất tham gia và các chất được tạo thành trong quá trình này. Cặp chất nào sau đây là nguyên liệu của quá trình quang hợp?",
        "opts": [
            "A. Nước và oxygen.",
            "B. Glucose và oxygen.",
            "C. Nước và carbon dioxide.",
            "D. Glucose và carbon dioxide."
        ],
        "ans": "C",
        "sol": [
            "Nguyên liệu (chất tham gia) của quá trình quang hợp là **nước (H~2~O)** và **carbon dioxide (CO~2~)**; sản phẩm tạo thành là glucose và oxygen. Chọn **C**."
        ]
    },
    {
        "num": 52,
        "q": "Phát biểu nào sau đây mô tả chính xác nhất bản chất của quá trình hô hấp tế bào?",
        "opts": [
            "A. Tế bào phân giải chất hữu cơ thành các chất đơn giản, giải phóng năng lượng cung cấp cho hoạt động sống.",
            "B. Tế bào tổng hợp chất hữu cơ từ các chất vô cơ và tích lũy năng lượng.",
            "C. Tế bào hấp thụ oxygen để tạo ra chất hữu cơ và tích lũy năng lượng.",
            "D. Tế bào sử dụng carbon dioxide và nước để giải phóng năng lượng."
        ],
        "ans": "A",
        "sol": [
            "Bản chất của hô hấp tế bào là quá trình **phân giải chất hữu cơ** (chủ yếu là glucose) thành các chất đơn giản (CO~2~, H~2~O), đồng thời **giải phóng năng lượng** cung cấp cho mọi hoạt động sống của tế bào và cơ thể. Chọn **A**."
        ]
    },
    {
        "num": 53,
        "q": "Quan sát Hình 1 (Hình 28.1), đặc điểm nào sau đây mô tả đúng cấu tạo của mỗi tế bào khí khổng?",
        "img": "cau53_hinh1_qh_hh.png",
        "img_w": 6.6,
        "img_caption": "Hình 1 (Hình 28.1). Cấu tạo khí khổng và quá trình trao đổi khí qua khí khổng",
        "opts": [
            "A. Có dạng hình hạt đậu, chứa lục lạp, thành ngoài dày hơn thành trong.",
            "B. Có dạng hình hạt đậu, chứa lục lạp, thành trong dày hơn thành ngoài.",
            "C. Có dạng hình hạt đậu, không chứa lục lạp, thành trong dày hơn thành ngoài.",
            "D. Có dạng hình hạt đậu, chứa lục lạp, thành trong và thành ngoài dày bằng nhau."
        ],
        "ans": "B",
        "sol": [
            "Mỗi tế bào khí khổng (tế bào bảo vệ) có dạng **hình hạt đậu, chứa nhiều lục lạp, thành trong dày hơn thành ngoài** giúp điều chỉnh độ đóng mở của khe khí khổng khi no nước hoặc mất nước. Chọn **B**."
        ]
    },
    {
        "num": 54,
        "q": "Dựa vào chiều các mũi tên trong Hình 28.1 (ở Câu 53), nhận xét nào sau đây mô tả đúng sự trao đổi khí qua khí khổng của lá khi xét riêng từng quá trình quang hợp và hô hấp?",
        "opts": [
            "A. Trong quang hợp, lá tiếp nhận carbon dioxide và thải oxygen; trong hô hấp, lá tiếp nhận oxygen và thải carbon dioxide.",
            "B. Trong quang hợp, lá tiếp nhận oxygen và thải carbon dioxide; trong hô hấp, lá tiếp nhận carbon dioxide và thải oxygen.",
            "C. Trong cả quang hợp và hô hấp, lá đều tiếp nhận carbon dioxide và thải oxygen.",
            "D. Trong cả quang hợp và hô hấp, lá đều tiếp nhận oxygen và thải carbon dioxide."
        ],
        "ans": "A",
        "sol": [
            "Quan sát chiều mũi tên trên hình: ở **quang hợp** lá lấy CO~2~ và thải O~2~; ở **hô hấp** lá lấy O~2~ và thải CO~2~. Chọn **A**."
        ]
    },
    {
        "num": 55,
        "q": "Khi khí khổng mở, các chất khí có thể khuếch tán qua khe khí khổng theo chiều ngược nhau. Điều này được giải thích chủ yếu bởi đặc điểm nào?",
        "opts": [
            "A. Các chất khí luôn di chuyển theo một chiều cố định từ lá ra môi trường.",
            "B. Sự khuếch tán của các chất khí phụ thuộc vào sự chênh lệch nồng độ giữa bên trong và bên ngoài lá.",
            "C. Tế bào khí khổng chủ động bơm oxygen và carbon dioxide qua khe khí khổng.",
            "D. Các chất khí chỉ di chuyển từ nơi có nồng độ thấp đến nơi có nồng độ cao."
        ],
        "ans": "B",
        "sol": [
            "Các chất khí (O~2~, CO~2~) khuếch tán thụ động qua khí khổng theo chiều từ nơi có nồng độ cao đến nơi có nồng độ thấp, phụ thuộc vào **sự chênh lệch nồng độ khí giữa bên trong lá và môi trường bên ngoài**. Chọn **B**."
        ]
    },
    {
        "num": 56,
        "q": "Trong quá trình hít vào, không khí đi từ môi trường ngoài đến phế nang theo trình tự nào sau đây?",
        "opts": [
            "A. Khoang mũi → Thanh quản → Hầu → Khí quản → Phế quản → Tiểu phế quản → Phế nang.",
            "B. Khoang mũi → Hầu → Khí quản → Thanh quản → Phế quản → Tiểu phế quản → Phế nang.",
            "C. Khoang mũi → Hầu → Thanh quản → Khí quản → Tiểu phế quản → Phế quản → Phế nang.",
            "D. Khoang mũi → Hầu → Thanh quản → Khí quản → Phế quản → Tiểu phế quản → Phế nang."
        ],
        "ans": "D",
        "sol": [
            "Đường đi đúng của không khí khi hít vào: **Khoang mũi → Hầu → Thanh quản → Khí quản → Phế quản → Tiểu phế quản → Phế nang**. Chọn **D**."
        ]
    },
    {
        "num": 57,
        "q": "Một vườn rau được người trồng bón phân đạm với lượng lớn và tưới nước thường xuyên. Sau một thời gian, cây có biểu hiện héo rũ mặc dù đất luôn ẩm. Giải thích nào sau đây hợp lí nhất?",
        "opts": [
            "A. Bón quá nhiều phân làm cây tăng cường quang hợp, tiêu hao hết lượng nước trong đất.",
            "B. Nồng độ chất tan trong dung dịch đất quá cao có thể làm rễ khó hấp thụ nước, thậm chí nước bị rút từ tế bào rễ ra môi trường.",
            "C. Lượng phân đạm lớn làm khí khổng đóng hoàn toàn, khiến cây không thể hấp thụ oxygen.",
            "D. Tưới nước thường xuyên làm cây không thể hấp thụ chất khoáng qua rễ."
        ],
        "ans": "B",
        "sol": [
            "Khi bón quá nhiều phân đạm, nồng độ muối khoáng trong dung dịch đất cao hơn nồng độ dịch bào của tế bào lông hút nên rễ không hút được nước (thậm chí bị mất nước ngược ra đất), làm cây bị “xót phân” và héo rũ. Chọn **B**."
        ]
    },
    {
        "num": 58,
        "q": "Một học sinh thường xuyên bỏ bữa sáng, đến gần trưa mới ăn và cảm thấy mệt mỏi khi học tập. Giải thích nào sau đây phù hợp nhất?",
        "opts": [
            "A. Cơ thể không được cung cấp đủ chất khoáng nên không thể hấp thụ nước.",
            "B. Cơ thể thiếu nguồn chất dinh dưỡng để chuyển hóa, giải phóng năng lượng phục vụ hoạt động.",
            "C. Hệ tiêu hóa ngừng hoạt động khi không có thức ăn nên cơ thể không trao đổi chất.",
            "D. Cơ thể tăng cường thải chất dinh dưỡng ra ngoài nên gây mệt mỏi."
        ],
        "ans": "B",
        "sol": [
            "Khi bỏ bữa sáng, lượng glucose trong máu giảm, tế bào thiếu nguyên liệu dinh dưỡng để hô hấp giải phóng năng lượng (ATP) cho não và cơ bắp hoạt động, dẫn tới mệt mỏi, kém tập trung. Chọn **B**."
        ]
    },
    {
        "num": 59,
        "q": "Một người có thói quen ăn nhiều thức ăn giàu chất béo, ít vận động trong thời gian dài. Biện pháp nào sau đây phù hợp nhất để hạn chế nguy cơ thừa cân, béo phì?",
        "opts": [
            "A. Cắt bỏ hoàn toàn chất béo khỏi khẩu phần ăn.",
            "B. Tăng lượng thức ăn để cơ thể có nhiều năng lượng dự trữ.",
            "C. Điều chỉnh khẩu phần ăn cân đối, hạn chế chất béo dư thừa và tăng cường vận động.",
            "D. Chỉ ăn rau xanh và không cần bổ sung các nhóm chất dinh dưỡng khác."
        ],
        "ans": "C",
        "sol": [
            "Để phòng tránh thừa cân, béo phì một cách khoa học, cần xây dựng **khẩu phần ăn cân đối đủ nhóm chất, giảm chất béo dư thừa** kết hợp **tăng cường vận động thể lực** để tiêu hao năng lượng. Chọn **C**."
        ]
    },
    {
        "num": 60,
        "q": "Vai trò chủ yếu của protein đối với cơ thể sinh vật là gì?",
        "opts": [
            "A. Cung cấp năng lượng duy nhất cho mọi hoạt động sống.",
            "B. Tham gia cấu tạo tế bào, mô và tạo nên nhiều enzyme, góp phần điều hòa hoạt động sống.",
            "C. Chỉ có vai trò dự trữ năng lượng lâu dài.",
            "D. Chỉ tham gia điều hòa thân nhiệt."
        ],
        "ans": "B",
        "sol": [
            "Protein là thành phần cấu trúc chính của tế bào và mô, đồng thời cấu tạo nên các **enzyme, hormone, kháng thể** giúp xúc tác và điều hòa các hoạt động sống trong cơ thể. Chọn **B**."
        ]
    }
]

# ==============================================================================
# PHẦN II: 6 CÂU TRẮC NGHIỆM ĐÚNG - SAI
# ==============================================================================
TF_YEU_CAU_CAN_DAT = [
    "- Nêu được các nguyên tắc xây dựng bảng tuần hoàn các nguyên tố hoá học.",
    "- Mô tả được cấu tạo bảng tuần hoàn gồm: ô, nhóm, chu kì.",
    "- Từ số hiệu nguyên tử và mô hình sắp xếp electron, xác định được vị trí (ô, chu kì, nhóm) của nguyên tố trong bảng tuần hoàn.",
    "- Sử dụng được bảng tuần hoàn để chỉ ra các nhóm nguyên tố/nguyên tố kim loại, các nhóm nguyên tố/nguyên tố phi kim, nhóm nguyên tố khí hiếm trong bảng tuần hoàn."
]

TF_LIST = [
    {
        "num": 1,
        "q": "Trên đường cao tốc, quy tắc “3 giây” thường được áp dụng để đảm bảo khoảng cách an toàn giữa các xe. Dựa vào kiến thức đã học, em hãy cho biết các nhận định sau đúng hay sai?",
        "items": [
            ("a) Quy tắc “3 giây” yêu cầu người lái xe giữ khoảng cách an toàn dựa trên thời gian 3 giây so với xe phía trước.", "Đúng"),
            ("b) Ở tốc độ 100 km/h, khoảng cách an toàn tối thiểu theo quy tắc “3 giây” là 83 m.", "Đúng"),
            ("c) Quy tắc “3 giây” chỉ áp dụng cho xe ô tô, không dành cho xe máy.", "Sai"),
            ("d) Khi mật độ giao thông dày đặc, quy tắc “3 giây” có thể không thực hiện được.", "Đúng"),
        ],
        "sol": [
            "- **a) Đúng:** Quy tắc “3 giây” giúp tính khoảng cách an toàn gần đúng bằng quãng đường xe đi được trong 3 giây.",
            "- **b) Đúng:** Đổi v = 100 km/h ≈ 27,78 m/s ⇒ Khoảng cách an toàn tối thiểu s = v × 3 ≈ 27,78 × 3 = 83,3 m ≈ **83 m**.",
            "- **c) Sai:** Quy tắc “3 giây” là nguyên tắc giữ khoảng cách an toàn có thể áp dụng cho nhiều loại phương tiện giao thông (cả ô tô và xe máy), không riêng gì ô tô.",
            "- **d) Đúng:** Khi giao thông quá đông đúc, các xe di chuyển sát nhau với tốc độ rất chậm nên khó giữ đúng khoảng cách 3 giây."
        ]
    },
    {
        "num": 2,
        "q": "Một người đi bộ có đồ thị quãng đường – thời gian với các điểm biểu diễn s = 0 km tại t = 0 giờ, s = 2,5 km tại t = 0,5 giờ, và s = 10 km tại t = 2 giờ. Dựa dữ kiện đã cho và kiến thức đã học, em hãy cho biết các nhận định sau đúng hay sai?",
        "items": [
            ("a) Tốc độ trung bình của người đi bộ là 5 km/h.", "Đúng"),
            ("b) Đồ thị có dạng đường thẳng biểu diễn chuyển động đều.", "Đúng"),
            ("c) Nếu thời gian tăng mà quãng đường không tăng, đồ thị sẽ thẳng đứng.", "Sai"),
            ("d) Độ dốc của đồ thị sẽ giảm nếu tốc độ trung bình của người đi bộ là 10 km/h.", "Sai"),
        ],
        "sol": [
            "- **a) Đúng:** v = 2,5 / 0,5 = 10 / 2 = **5 km/h**.",
            "- **b) Đúng:** Các điểm (0; 0), (0,5; 2,5), (2; 10) cùng nằm trên một đường thẳng có tỉ số s/t = 5 không đổi ⇒ chuyển động đều.",
            "- **c) Sai:** Nếu thời gian tăng mà quãng đường không đổi (vật đứng yên), đồ thị là một đoạn **nằm ngang** song song với trục thời gian Ot (không phải thẳng đứng).",
            "- **d) Sai:** Tốc độ càng lớn thì đồ thị càng dốc. Nếu tốc độ tăng từ 5 km/h lên 10 km/h thì độ dốc của đồ thị sẽ **tăng** lên."
        ]
    },
    {
        "num": 3,
        "q": "Khi thảo luận về quy luật cấu tạo và phân loại nguyên tố trong bảng tuần hoàn, bốn bạn học sinh đưa ra các nhận xét dưới đây. Hãy xác định mỗi nhận định sau là Đúng hay Sai:",
        "items": [
            ("a) Các nguyên tố trong bảng tuần hoàn được sắp xếp theo chiều tăng dần của khối lượng nguyên tử tuyệt đối tính theo gam.", "Sai"),
            ("b) Ô nguyên tố cho biết số hiệu nguyên tử, kí hiệu hóa học, tên nguyên tố và nguyên tử khối của nguyên tố đó.", "Đúng"),
            ("c) Nguyên tố Oxygen có số hiệu nguyên tử là 8 và có 2 lớp electron nên thuộc ô số 8, chu kì 2.", "Đúng"),
            ("d) Trong bảng tuần hoàn, hầu hết các nguyên tố hóa học là kim loại; các nguyên tố khí hiếm nằm ở cột ngoài cùng bên phải.", "Đúng"),
        ],
        "sol": [
            "- **a) Sai:** Các nguyên tố trong bảng tuần hoàn được sắp xếp theo chiều tăng dần của **điện tích hạt nhân** (số hiệu nguyên tử), không phải theo khối lượng tuyệt đối.",
            "- **b) Đúng:** Mỗi ô nguyên tố thể hiện đầy đủ: số hiệu nguyên tử, kí hiệu hóa học, tên nguyên tố và khối lượng nguyên tử.",
            "- **c) Đúng:** Số thứ tự ô = số hiệu nguyên tử = 8; số thứ tự chu kì = số lớp electron = 2 ⇒ Oxygen ở ô số 8, chu kì 2.",
            "- **d) Đúng:** Hơn 80% các nguyên tố trong bảng tuần hoàn là kim loại; nhóm VIIIA (khí hiếm) nằm ở cột ngoài cùng bên phải."
        ]
    },
    {
        "num": 4,
        "q": "Trong quá trình khám phá bảng tuần hoàn các nguyên tố hóa học, một nhóm học sinh tiến hành tìm hiểu quy luật sắp xếp, cấu tạo bảng tuần hoàn và đặc điểm của một số nguyên tố. Sau khi thảo luận, các bạn đưa ra những nhận định sau. Hãy xác định mỗi nhận định là Đúng hay Sai:",
        "items": [
            ("a) Các nguyên tố hóa học trong bảng tuần hoàn được sắp xếp theo chiều tăng dần của điện tích hạt nhân nguyên tử.", "Đúng"),
            ("b) Các nguyên tố nằm trong cùng một chu kì có cùng số lớp electron, còn các nguyên tố nằm trong cùng một nhóm A có cùng số electron lớp ngoài cùng.", "Đúng"),
            ("c) Nguyên tử nguyên tố magnesium (Mg) có số hiệu nguyên tử là 12, có 3 lớp electron và 2 electron lớp ngoài cùng nên Mg thuộc ô số 12, chu kì 3, nhóm IIA.", "Đúng"),
            ("d) Dựa vào bảng tuần hoàn, có thể xác định được sodium (Na) và calcium (Ca) là kim loại, chlorine (Cl) và sulfur (S) là phi kim, còn neon (Ne) thuộc nhóm khí hiếm.", "Đúng"),
        ],
        "sol": [
            "- **a) Đúng:** Đây là nguyên tắc cơ bản nhất xây dựng bảng tuần hoàn hiện đại.",
            "- **b) Đúng:** Các nguyên tố cùng chu kì có cùng số lớp electron; các nguyên tố cùng nhóm A có số electron lớp ngoài cùng bằng nhau (trừ He có 2e nằm ở nhóm VIIIA).",
            "- **c) Đúng:** Mg có Z = 12 (ô số 12), 3 lớp electron (chu kì 3), 2 electron lớp ngoài cùng (nhóm IIA).",
            "- **d) Đúng:** Na, Ca là kim loại; Cl, S là phi kim; Ne là khí hiếm (nhóm VIIIA)."
        ]
    },
    {
        "num": 5,
        "q": "Trong một thí nghiệm, nhóm học sinh chọn hai cây non cùng loài, có kích thước tương đương. Cây A được đặt trong điều kiện đủ ánh sáng, độ ẩm đất thích hợp; cây B được đặt trong điều kiện nắng nóng kéo dài, đất thiếu nước. Sau một thời gian, nhóm nhận thấy cây B có lá héo, khí khổng phần lớn đóng lại. Khi quan sát quá trình vận chuyển các chất, nhóm sử dụng sơ đồ mô tả đường đi của nước, muối khoáng và chất hữu cơ trong cây. Kết quả cho thấy, nước và muối khoáng được vận chuyển từ rễ lên lá, còn sản phẩm quang hợp được vận chuyển từ lá đến các cơ quan đang sinh trưởng và dự trữ. Dựa vào thông tin trên, hãy xác định mỗi nhận định sau là đúng hay sai:",
        "items": [
            ("a) Khi khí khổng mở, nước thoát ra ngoài chủ yếu dưới dạng hơi nước; quá trình này vừa góp phần tạo lực hút vận chuyển nước từ rễ lên lá, vừa giúp điều hòa nhiệt độ của cây.", "Đúng"),
            ("b) Nếu quan sát thấy khe khí khổng thu hẹp, có thể kết luận hai tế bào khí khổng đã mất hoàn toàn khả năng trương nước và thành trong của chúng mỏng hơn thành ngoài.", "Sai"),
            ("c) Khi một cơ quan dự trữ của cây nhận được chất hữu cơ do lá tổng hợp, chất hữu cơ đó được vận chuyển theo mạch rây; trong khi nước và ion khoáng được vận chuyển theo mạch gỗ chủ yếu theo chiều từ rễ lên lá.", "Đúng"),
            ("d) Khi cây B bị héo do thiếu nước kéo dài, người trồng cây nên bón ngay một lượng phân khoáng đậm đặc vào đất để tăng nồng độ chất dinh dưỡng quanh rễ, nhờ đó thúc đẩy rễ hút nước và giúp lá nhanh chóng phục hồi.", "Sai"),
        ],
        "sol": [
            "- **a) Đúng:** Thoát hơi nước qua khí khổng tạo động lực đầu trên kéo dòng nước và ion khoáng từ rễ lên lá, đồng thời làm mát, hạ nhiệt độ bề mặt lá.",
            "- **b) Sai:** Tế bào khí khổng có **thành trong dày hơn thành ngoài** (không phải mỏng hơn), và khi khe thu hẹp chỉ là tế bào mất bớt nước giảm sức trương, không phải mất hoàn toàn khả năng trương nước.",
            "- **c) Đúng:** Mạch gỗ vận chuyển nước và muối khoáng từ rễ lên thân, lá; mạch rây vận chuyển chất hữu cơ từ lá đến các cơ quan sinh trưởng và dự trữ.",
            "- **d) Sai:** Khi đất thiếu nước mà bón phân khoáng đậm đặc sẽ làm nồng độ dung dịch đất tăng vọt, khiến rễ càng không hút được nước (thậm chí mất nước ngược ra đất), làm cây chết héo nhanh hơn."
        ]
    },
    {
        "num": 6,
        "q": "Mùa hè, ở nhiều tỉnh miền Trung có những đợt nắng nóng gay gắt kéo dài. Gia đình bạn Mai trồng một vườn rau cải và ớt; vào buổi trưa, lá cây thường héo rũ, đến chiều mát lại tươi trở lại.",
        "items": [
            ("a) Nước và chất khoáng được lông hút của rễ hấp thụ, rồi vận chuyển theo mạch gỗ của rễ, thân lên lá.", "Đúng"),
            ("b) Khí khổng chỉ có chức năng thoát hơi nước, không tham gia trao đổi khí.", "Sai"),
            ("c) Chất hữu cơ tổng hợp ở lá được vận chuyển đến rễ, quả chủ yếu theo mạch gỗ.", "Sai"),
            ("d) Để hạn chế cây bị héo, nên tưới nước vào sáng sớm hoặc chiều mát, không tưới lúc trưa nắng gắt.", "Đúng"),
        ],
        "sol": [
            "- **a) Đúng:** Con đường hấp thụ và vận chuyển nước, chất khoáng là: Lông hút của rễ → Mạch gỗ rễ → Mạch gỗ thân → Mạch gỗ lá.",
            "- **b) Sai:** Khí khổng đảm nhận đồng thời hai chức năng: **trao đổi khí** (CO~2~, O~2~) và **thoát hơi nước**.",
            "- **c) Sai:** Chất hữu cơ tổng hợp ở lá được vận chuyển đến các cơ quan khác theo **mạch rây**, không phải mạch gỗ.",
            "- **d) Đúng:** Tưới nước vào sáng sớm hoặc chiều mát giúp cây hấp thụ nước tốt, giảm thất thoát do bay hơi và tránh gây sốc nhiệt, cháy lá khi nắng gắt."
        ]
    }
]

# ==============================================================================
# PHẦN III: 28 CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN
# ==============================================================================
SHORT_LIST = [
    {
        "num": 1,
        "q": "Tuyến đường sắt Bắc – Nam đoạn từ ga Huế đến ga Đà Nẵng dài khoảng 102 km. Nếu một đoàn tàu hoả di chuyển trên đoạn đường này với tốc độ trung bình 51 km/h thì thời gian tàu chạy hết quãng đường là bao nhiêu giờ?",
        "ans": "2",
        "sol": ["Thời gian đoàn tàu chạy hết quãng đường là: t = s / v = 102 / 51 = **2** (giờ)."]
    },
    {
        "num": 2,
        "q": "Để giảm phát thải khí CO~2~ gây hiệu ứng nhà kính và biến đổi khí hậu, nhiều học sinh lựa chọn đi xe đạp đến trường thay vì đi xe máy. Hằng ngày, bạn An đạp xe trên quãng đường thẳng dài 3,6 km từ nhà tới trường hết thời gian 15 min. Tính tốc độ đạp xe trung bình của bạn An theo đơn vị km/h.",
        "ans": "14,4",
        "sol": [
            "Đổi thời gian: t = 15 min = 15 / 60 = 0,25 h.",
            "Tốc độ đạp xe trung bình của An: v = s / t = 3,6 / 0,25 = **14,4** (km/h)."
        ]
    },
    {
        "num": 3,
        "q": "Khi tiến hành phép đo khối lượng cuốn sách Khoa học tự nhiên 7 bằng cân điện tử, bạn Nam thực hiện theo 4 bước sau:\n(1) Thực hiện phép đo, ghi kết quả đo và xử lí số liệu đo.\n(2) Ước lượng khối lượng của vật để lựa chọn dụng cụ đo phù hợp.\n(3) Phân tích kết quả và thảo luận về kết quả nghiên cứu thu được.\n(4) Nhận xét độ chính xác của kết quả đo căn cứ vào loại dụng cụ đo và cách đo.\nHãy viết dãy 4 chữ số liền nhau biểu diễn trình tự đúng các bước hình thành kĩ năng đo.",
        "ans": "2143",
        "sol": [
            "Trình tự đúng: Ước lượng chọn dụng cụ **(2)** → Thực hiện đo, ghi và xử lí số liệu **(1)** → Nhận xét độ chính xác **(4)** → Phân tích, thảo luận kết quả **(3)**.",
            "Dãy 4 chữ số liền nhau: **2143**."
        ]
    },
    {
        "num": 4,
        "q": "Trên mặt trước của đồng hồ đo thời gian hiện số dùng trong phòng thực hành KHTN 7 có nút THANG ĐO ghi giới hạn đo và độ chia nhỏ nhất (ĐCNN) là: 9,999 s – 0,001 s và 99,99 s – 0,01 s. Khi học sinh ước lượng thời gian chuyển động của một viên bi là khoảng 15 s và gạt nút THANG ĐO sang vị trí phù hợp thì độ chia nhỏ nhất (ĐCNN) của đồng hồ lúc này là bao nhiêu giây?",
        "ans": "0,01",
        "sol": [
            "Vì thời gian ước lượng khoảng 15 s lớn hơn giới hạn đo 9,999 s nên phải chọn thang đo **99,99 s – 0,01 s**.",
            "Vậy độ chia nhỏ nhất (ĐCNN) lúc này là **0,01** (giây)."
        ]
    },
    {
        "num": 5,
        "q": "Trong hội khoẻ Phù Đổng cấp trường, một học sinh lớp 7 chạy cự li ngắn 60 m hết thời gian 12 s. Tính tốc độ chạy trung bình của học sinh đó theo đơn vị m/s.",
        "ans": "5",
        "sol": ["Tốc độ chạy trung bình: v = s / t = 60 / 12 = **5** (m/s)."]
    },
    {
        "num": 6,
        "q": "Để đo độ dày của một tờ giấy trong cuốn sách Khoa học tự nhiên 7 (không tính hai tờ bìa) bằng thước thẳng có độ chia nhỏ nhất (ĐCNN) là 1 mm, một học sinh đếm được phần ruột sách có 180 trang (tương ứng 90 tờ giấy) và đo độ dày ép chặt của 90 tờ giấy này là 9 mm. Độ dày của một tờ giấy bằng bao nhiêu milimét?",
        "ans": "0,1",
        "sol": ["Độ dày trung bình của 1 tờ giấy là: d = 9 / 90 = **0,1** (mm)."]
    },
    {
        "num": 7,
        "q": "Để chủ động cảnh báo ứng phó thiên tai do biến đổi khí hậu, Trung tâm Khí tượng quan sát một cơn bão đang di chuyển hướng vào đất liền. Trong 3 giờ, bão di chuyển được quãng đường 60 km. Tốc độ di chuyển trung bình của cơn bão theo đơn vị km/h là bao nhiêu?",
        "ans": "20",
        "sol": ["Tốc độ di chuyển trung bình của cơn bão: v = s / t = 60 / 3 = **20** (km/h)."]
    },
    {
        "num": 8,
        "q": "Để giảm thiểu thiệt hại do biến đổi khí hậu mưa bão lũ quét, trạm quan trắc tự động đo tốc độ dòng chảy. Khi tốc độ dòng nước vượt quá 12 m/s, trạm phát tín hiệu cảnh báo khẩn cấp cho vùng hạ lưu cách đó 7,2 km. Khoảng thời gian từ lúc phát cảnh báo đến khi nước lũ tràn về hạ lưu là bao nhiêu phút?",
        "ans": "10",
        "sol": [
            "Đổi quãng đường: s = 7,2 km = 7 200 m.",
            "Thời gian nước lũ chảy về hạ lưu: t = s / v = 7 200 / 12 = 600 s = 600 / 60 = **10** (phút)."
        ]
    },
    {
        "num": 9,
        "q": "Một ô tô chuyển động thẳng đều trên đường cao tốc đi được quãng đường s = 240 km trong thời gian t = 3 h. Tốc độ chuyển động của ô tô tính theo đơn vị km/h là bao nhiêu?",
        "ans": "80",
        "sol": ["Tốc độ của ô tô: v = s / t = 240 / 3 = **80** (km/h)."]
    },
    {
        "num": 10,
        "q": "Một học sinh chạy cự ly 100 m trong giờ thể dục hết thời gian t = 12,5 s. Tốc độ trung bình của học sinh đó tính theo đơn vị m/s là bao nhiêu?",
        "ans": "8",
        "sol": ["Tốc độ trung bình: v = s / t = 100 / 12,5 = **8** (m/s)."]
    },
    {
        "num": 11,
        "q": "Khi sử dụng đồng hồ đo thời gian hiện số ở phòng thực hành KHTN 7, nếu cài đặt thang đo 99,99 s thì độ chia nhỏ nhất (ĐCNN) của đồng hồ có giá trị theo đơn vị giây là bao nhiêu?",
        "ans": "0,01",
        "sol": ["Ở thang đo 99,99 s (hiển thị 2 chữ số sau dấu phẩy), độ chia nhỏ nhất (ĐCNN) là **0,01** (giây)."]
    },
    {
        "num": 12,
        "q": "Học sinh thực hiện đo chiều dài cuốn sách KHTN 7 ba lần bằng thước chia độ đến mm, thu được các kết quả: 26,4 cm; 26,5 cm; 26,6 cm. Giá trị trung bình chiều dài cuốn sách thu được là bao nhiêu xentimét (cm)?",
        "ans": "26,5",
        "sol": ["Giá trị trung bình: l~tb~ = (26,4 + 26,5 + 26,6) / 3 = **26,5** (cm)."]
    },
    {
        "num": 13,
        "q": "Trong các cách viết sau đây, có bao nhiêu cách viết **đúng** kí hiệu hóa học của các nguyên tố carbon, sodium, oxygen, calcium: c, Na, o, Ca, CA, nA?",
        "ans": "2",
        "sol": [
            "Quy tắc viết kí hiệu hóa học: chữ cái đầu tiên viết in hoa, chữ cái thứ hai (nếu có) viết in thường.",
            "Trong danh sách trên, chỉ có **2** cách viết đúng là **Na** (sodium) và **Ca** (calcium). Các kí hiệu sai: c (đúng là C), o (đúng là O), CA (đúng là Ca), nA (đúng là Na)."
        ]
    },
    {
        "num": 14,
        "q": "Kí hiệu hoá học của mỗi nguyên tố được biểu diễn bằng một hoặc hai chữ cái trong bảng chữ cái. Trong đó, có bao nhiêu chữ cái đầu tiên được viết ở dạng chữ in hoa?",
        "ans": "1",
        "sol": ["Theo quy ước quốc tế, chỉ có **1** chữ cái đầu tiên trong kí hiệu hóa học được viết in hoa (chữ cái thứ hai nếu có phải viết thường)."]
    },
    {
        "num": 15,
        "q": "Tập hợp những nguyên tử cùng loại, có cùng số proton trong hạt nhân được gọi là nguyên tố hoá học. Tính đến nay, các nhà khoa học đã tìm ra tổng cộng bao nhiêu nguyên tố hoá học?",
        "ans": "118",
        "sol": ["Tính đến nay, con người đã phát hiện và công nhận **118** nguyên tố hóa học (98 nguyên tố có trong tự nhiên và 20 nguyên tố tổng hợp nhân tạo)."]
    },
    {
        "num": 16,
        "q": "Trong các nguyên tử sau, có bao nhiêu tập hợp là những nguyên tử thuộc cùng một nguyên tố hóa học: (6 proton, 6 neutron), (8 proton, 8 neutron), (6 proton, 7 neutron), (11 proton, 12 neutron), (8 proton, 9 neutron)?",
        "ans": "2",
        "sol": [
            "Các nguyên tử thuộc cùng một nguyên tố hóa học có cùng số proton trong hạt nhân:",
            "- Tập hợp 1 (cùng 6 proton – nguyên tố Carbon): (6p, 6n) và (6p, 7n).",
            "- Tập hợp 2 (cùng 8 proton – nguyên tố Oxygen): (8p, 8n) và (8p, 9n).",
            "(Nguyên tử (11p, 12n) chỉ đứng một mình). Vậy có **2** tập hợp các nguyên tử thuộc cùng một nguyên tố hóa học."
        ]
    },
    {
        "num": 17,
        "q": "Nguyên tố hóa học là tập hợp những nguyên tử cùng loại, có cùng số proton trong hạt nhân. Một tập hợp gồm 15 nguyên tử đều có 8 proton trong hạt nhân. Hỏi tập hợp này thuộc bao nhiêu nguyên tố hóa học?",
        "ans": "1",
        "sol": ["Vì cả 15 nguyên tử đều có cùng số proton là 8 nên chúng đều thuộc về **1** nguyên tố hóa học duy nhất (nguyên tố Oxygen)."]
    },
    {
        "num": 18,
        "q": "Kí hiệu hóa học của một nguyên tố được viết bằng một hoặc hai chữ cái, trong đó chữ cái đầu tiên viết in hoa. Trong các kí hiệu sau: Mg, CL, O, na, Al, FE, có bao nhiêu kí hiệu hóa học được viết đúng quy tắc?",
        "ans": "3",
        "sol": [
            "Có **3** kí hiệu viết đúng quy tắc là: **Mg**, **O**, **Al**.",
            "(Các kí hiệu sai: CL đúng là Cl; na đúng là Na; FE đúng là Fe)."
        ]
    },
    {
        "num": 19,
        "q": "Trong thí nghiệm chứng minh quang hợp giải phóng khí oxygen, học sinh đặt một cành rong đuôi chó dưới ánh sáng. Sau 20 phút, nhóm thu được 24 ml khí oxygen. Nếu tốc độ quang hợp không đổi, sau 75 phút, thể tích khí oxygen thu được là bao nhiêu ml?",
        "ans": "90",
        "sol": [
            "Tốc độ tạo khí oxygen mỗi phút: 24 / 20 = 1,2 ml/phút.",
            "Sau 75 phút, thể tích khí oxygen thu được là: 1,2 × 75 = **90** (ml)."
        ]
    },
    {
        "num": 20,
        "q": "Trong thí nghiệm về hô hấp tế bào, học sinh chia 2 phần hạt đậu có khối lượng bằng nhau: một phần đang nảy mầm, một phần đã luộc chín. Sau 30 phút, nhiệt độ bình chứa hạt nảy mầm tăng từ 25 °C lên 29 °C, còn bình chứa hạt đã luộc chín không thay đổi. Nếu nhiệt độ bình hạt nảy mầm tiếp tục tăng đều với tốc độ trên, sau 90 phút nhiệt độ bình sẽ tăng thêm bao nhiêu °C so với ban đầu?",
        "ans": "12",
        "sol": [
            "Trong 30 phút, nhiệt độ bình tăng thêm: 29 - 25 = 4 °C.",
            "Sau 90 phút (gấp 3 lần 30 phút), nhiệt độ bình tăng thêm so với ban đầu là: 4 × (90 / 30) = **12** (°C)."
        ]
    },
    {
        "num": 21,
        "q": "Để chứng minh lá cây có quá trình thoát hơi nước, một học sinh tiến hành thí nghiệm như sau. Hãy sắp xếp các bước dưới đây theo đúng trình tự tiến hành thí nghiệm (ghi liền các chữ số):\n1. Quan sát sự xuất hiện của hơi nước ngưng tụ thành giọt trên mặt trong túi nylon.\n2. Chọn một cành cây có nhiều lá, còn nguyên trên cây.\n3. Dùng túi nylon trong suốt trùm kín cành lá và buộc chặt miệng túi.\n4. Đặt cây ở nơi có ánh sáng trong một khoảng thời gian.",
        "ans": "2341",
        "sol": [
            "Trình tự tiến hành thí nghiệm đúng: Chọn cành lá nguyên vẹn **(2)** → Trùm túi nylon buộc kín **(3)** → Đặt nơi có ánh sáng để lá thoát hơi nước **(4)** → Quan sát các giọt nước ngưng tụ bên trong túi **(1)**.",
            "Đáp án: **2341**."
        ]
    },
    {
        "num": 22,
        "q": "Khi quan sát cấu tạo và tìm hiểu chức năng của khí khổng, một học sinh đưa ra các thao tác sau. Hãy sắp xếp theo đúng trình tự để mô tả cấu tạo và giải thích chức năng đóng, mở khí khổng (ghi liền các chữ số):\n1. Xác định khe khí khổng nằm giữa hai tế bào bảo vệ và nhận xét thành trong dày hơn thành ngoài.\n2. Quan sát hình ảnh biểu bì lá dưới kính hiển vi để xác định vị trí khí khổng.\n3. Giải thích khi tế bào bảo vệ hút nước, trương lên thì khe khí khổng mở; khi mất nước, tế bào xẹp xuống thì khe khí khổng đóng.\n4. Nhận diện hai tế bào bảo vệ có dạng hình hạt đậu bao quanh khe khí khổng.",
        "ans": "2413",
        "sol": [
            "Trình tự logic từ tổng quan đến chi tiết rồi giải thích chức năng: Quan sát biểu bì tìm vị trí khí khổng **(2)** → Nhận diện 2 tế bào bảo vệ hình hạt đậu **(4)** → Xác định khe khí khổng và độ dày thành trong/ngoài **(1)** → Giải thích cơ chế đóng mở khí khổng **(3)**.",
            "Đáp án: **2413**."
        ]
    },
    {
        "num": 23,
        "q": "Để chứng minh quang hợp giải phóng khí oxygen, nhóm của Lan cho bốn cành rong đuôi chó giống nhau vào bốn ống nghiệm đầy nước, úp ngược mỗi ống vào một cốc nước rồi đặt ở các điều kiện sau:\n- Ống (1): đặt ngoài sân, nơi có nắng.\n- Ống (2): đặt ngoài sân, nơi có nắng, nhưng cả ống nghiệm và cốc được bọc kín bằng giấy đen.\n- Ống (3): đặt trong tủ kín, không có ánh sáng.\n- Ống (4): đặt trong phòng tối, được chiếu sáng bằng bóng đèn điện (500 W).\nSau 6 giờ, ở những ống nghiệm nào có khí tích tụ ở phần đáy ống (phía trên) và khí này làm que đóm còn tàn đỏ bùng cháy? (Ghi số thứ tự các ống thành một dãy số, viết tăng dần từ trái sang phải.)",
        "ans": "14",
        "sol": [
            "Quá trình quang hợp cần có ánh sáng (ánh sáng mặt trời hoặc ánh sáng đèn nhân tạo đủ mạnh) để tạo ra khí O~2~ làm que đóm còn tàn đỏ bùng cháy.",
            "- Ống (1) có ánh sáng mặt trời và Ống (4) có ánh sáng đèn 500 W nên rong đuôi chó quang hợp, giải phóng O~2~.",
            "- Ống (2) bị bọc giấy đen và Ống (3) ở trong tủ kín nên không có ánh sáng, không quang hợp.",
            "Đáp án: **14**."
        ]
    },
    {
        "num": 24,
        "q": "Nhóm của Hùng làm thí nghiệm về hô hấp ở hạt. Mỗi chuông thuỷ tinh được đậy kín, bên trong có một cốc nước vôi trong và cùng một lượng hạt đậu xanh như sau:\n- Chuông (1): hạt đậu xanh khô, chưa ngâm nước, để ở 30 °C.\n- Chuông (2): hạt đậu xanh đang nảy mầm, để trong ngăn mát tủ lạnh (khoảng 8 °C).\n- Chuông (3): hạt đậu xanh đang nảy mầm đã được luộc chín, để ở 30 °C.\n- Chuông (4): hạt đậu xanh đang nảy mầm, để ở 30 °C.\nSau 1 giờ, cốc nước vôi trong ở chuông số mấy có lớp váng trắng đục dày nhất?",
        "ans": "4",
        "sol": [
            "Hạt đang nảy mầm ở nhiệt độ thích hợp (khoảng 30 °C) có cường độ hô hấp tế bào mạnh nhất, thải ra nhiều khí CO~2~ nhất nên làm cốc nước vôi trong (Ca(OH)~2~) xuất hiện lớp váng trắng đục (CaCO~3~) dày nhất.",
            "- Chuông (1) hạt khô hô hấp rất yếu; Chuông (2) nhiệt độ thấp (8 °C) ức chế hô hấp; Chuông (3) hạt luộc chín đã chết nên không hô hấp.",
            "Đáp án: **4**."
        ]
    },
    {
        "num": 25,
        "q": "Cây xanh trồng ven các tuyến đường đông xe cộ thường bị bụi bám dày ở mặt dưới lá, làm cây trao đổi khí và thoát hơi nước kém. Quan sát Hình 1 (ở Câu 43 – Phần I), bụi đã bít bộ phận được đánh số mấy – nơi khí carbon dioxide, khí oxygen và hơi nước đi vào, đi ra khỏi lá?",
        "ans": "3",
        "sol": [
            "Quan sát Hình 1 (ở Câu 43 – Phần I), bộ phận được đánh số **(3)** là **khe khí khổng** – nơi khí CO~2~, O~2~ và hơi nước trực tiếp đi vào, đi ra khỏi lá.",
            "Đáp án: **3**."
        ]
    },
    {
        "num": 26,
        "q": "Bạn Tú dùng kính hiển vi quan sát một vùng nhỏ của lớp biểu bì mặt dưới lá cải xanh và đếm được 3 khí khổng. Biết mỗi khí khổng gồm các tế bào hình hạt đậu áp sát nhau, tạo thành khe hở ở giữa. Số tế bào hình hạt đậu mà Tú quan sát được trong vùng đó là bao nhiêu?",
        "ans": "6",
        "sol": ["Mỗi khí khổng được cấu tạo bởi 2 tế bào hình hạt đậu. Với 3 khí khổng, số tế bào hình hạt đậu là: 3 × 2 = **6**."]
    },
    {
        "num": 27,
        "q": "Khi bị tiêu chảy, bạn Nam được bác sĩ hướng dẫn pha một gói oresol (gồm muối và đường glucose) với đúng lượng nước đun sôi để nguội. Khuấy một lúc, bột trong gói tan hết tạo thành dung dịch trong suốt. Quan sát mô hình phân tử nước ở Hình 3 và cho các nhận định sau:\n(1) Phân tử nước gồm một nguyên tử oxygen liên kết với hai nguyên tử hydrogen bằng liên kết cộng hoá trị.\n(2) Trong phân tử nước, đầu mang nguyên tử oxygen tích điện âm, đầu mang nguyên tử hydrogen tích điện dương nên phân tử nước có tính phân cực.\n(3) Nước hoà tan được mọi chất, kể cả dầu ăn, vì vậy nước được gọi là “dung môi của sự sống”.\n(4) Các phân tử nước hút các phân tử phân cực khác, nhờ đó muối và đường trong gói oresol tan được trong nước.\n(5) Bột oresol tan được là nhờ nước đã được đun sôi và còn nóng.\nNhững nhận định nào ở trên là đúng? (Ghi đáp án là dãy số thứ tự các nhận định, viết tăng dần từ trái sang phải.)",
        "img": "p3_cau27_phan_tu_nuoc.png",
        "img_w": 5.2,
        "img_caption": "Hình 3. Mô hình phân tử nước",
        "ans": "124",
        "sol": [
            "- (1) Đúng: Phân tử H~2~O gồm 1 nguyên tử O liên kết cộng hóa trị với 2 nguyên tử H.",
            "- (2) Đúng: Đầu O mang điện tích âm (δ^-^), hai đầu H mang điện tích dương (δ^+^) nên phân tử nước có tính phân cực.",
            "- (3) Sai: Nước không hòa tan được các chất không phân cực như dầu ăn, mỡ.",
            "- (4) Đúng: Nhờ tính phân cực, phân tử nước hút các ion muối và phân tử đường phân cực nên hòa tan được gói oresol.",
            "- (5) Sai: Nước pha oresol là nước đun sôi **để nguội** (không còn nóng).",
            "Các nhận định đúng là **(1), (2), (4)** ⇒ Đáp án: **124**."
        ]
    },
    {
        "num": 28,
        "q": "Quan sát mô hình các phân tử nước, một nhóm học sinh xác định có 120 phân tử nước trong mô hình. Biết mỗi phân tử nước gồm 2 nguyên tử hydrogen và 1 nguyên tử oxygen. Hỏi trong mô hình có tất cả bao nhiêu nguyên tử hydrogen?",
        "ans": "240",
        "sol": ["Mỗi phân tử nước (H~2~O) chứa 2 nguyên tử hydrogen ⇒ 120 phân tử nước có: 120 × 2 = **240** (nguyên tử hydrogen)."]
    }
]

# ==============================================================================
# B. PHẦN TỰ LUẬN (CÂU 1 -> CÂU 12)
# ==============================================================================
ESSAY_LIST = [
    {
        "num": 1,
        "q": "Lúc 6h, một xe tải chở hàng xuất phát từ kho A đi giao hàng đến kho B trên một tuyến đường cao tốc. Từ lúc bắt đầu xuất phát đến 7h30, xe tải chạy với tốc độ 60 km/h. Sau đó, xe tải dừng lại tại trạm dừng nghỉ trên đường cao tốc trong 30 phút để tài xế nghỉ ngơi và kiểm tra hàng hoá. Lúc 8h trời bắt đầu đổ mưa, xe bắt đầu chạy thêm quãng đường 75 km trong 1,5 giờ nữa thì đến kho B.\na) Hãy vẽ đồ thị quãng đường – thời gian của xe tải trong suốt hành trình từ kho A đến kho B.\nb) Dựa vào đồ thị quãng đường – thời gian vừa vẽ ở câu a), hãy cho biết quãng đường xe tải đi được sau 1 giờ và sau 1,5 giờ kể từ lúc xuất phát. Tổng quãng đường từ kho A đến kho B và tổng thời gian xe tải thực hiện toàn bộ hành trình là bao nhiêu?\nc) Cho quy định khoảng cách an toàn tối thiểu dưới đây:",
        "has_table_c1": True,
        "q_after_table": "Trong thời điểm từ 6h đến 7h30, xe chạy với tốc độ 60 km/h, nếu tài xế áp dụng quy tắc “3 giây” thì khoảng cách an toàn ước tính với xe chạy liền trước là bao nhiêu mét? Khoảng cách này có tuân thủ quy định trong bảng trên không? Từ đó, hãy đề xuất các cách ứng xử an toàn khi tham gia giao thông.",
        "lines": 10,
        "sol_img": "tl_cau1_dothi_xetai.png",
        "sol_img_w": 9.8,
        "sol": [
            "**a) Lập bảng số liệu và vẽ đồ thị quãng đường – thời gian:**",
            "- Chọn gốc thời gian t = 0 lúc 6h00:",
            "  + Giai đoạn 1 (6h00 → 7h30, tức t = 0 → 1,5 h): Xe chạy với v = 60 km/h ⇒ s~1~ = 60 × 1,5 = 90 km. Điểm A(1,5 h; 90 km).",
            "  + Giai đoạn 2 (7h30 → 8h00, tức t = 1,5 h → 2,0 h): Xe dừng nghỉ 30 phút (0,5 h), quãng đường không đổi s = 90 km. Điểm B(2,0 h; 90 km).",
            "  + Giai đoạn 3 (8h00 → 9h30, tức t = 2,0 h → 3,5 h): Xe chạy thêm 75 km ⇒ tổng quãng đường s = 90 + 75 = 165 km. Điểm C(3,5 h; 165 km).",
            "- Đồ thị quãng đường – thời gian của xe tải như hình vẽ bên dưới:",
            "__SOL_IMG__",
            "**b) Đọc kết quả từ đồ thị:**",
            "- Quãng đường xe đi được sau 1 giờ (t = 1,0 h): **s = 60 km**.",
            "- Quãng đường xe đi được sau 1,5 giờ (t = 1,5 h): **s = 90 km**.",
            "- Tổng quãng đường từ kho A đến kho B: **165 km**.",
            "- Tổng thời gian thực hiện toàn bộ hành trình (từ 6h00 đến 9h30): **3,5 giờ** (3 giờ 30 phút).",
            "**c) Kiểm tra khoảng cách an toàn và đề xuất ứng xử:**",
            "- Đổi tốc độ: v = 60 km/h = 60 / 3,6 ≈ 16,67 m/s.",
            "- Khoảng cách an toàn ước tính theo quy tắc “3 giây”: d = v × 3 = (60 / 3,6) × 3 = **50 m**.",
            "- So sánh với bảng quy định: Tại v = 60 km/h, khoảng cách an toàn tối thiểu là 35 m. Vì **50 m > 35 m** nên khoảng cách này **hoàn toàn tuân thủ quy định**.",
            "- Đề xuất cách ứng xử an toàn khi tham gia giao thông: Luôn chấp hành giới hạn tốc độ và biển báo; giữ khoảng cách an toàn với xe phía trước (đặc biệt chủ động giảm tốc độ khi trời mưa, đường trơn trượt); không vượt ẩu, không sử dụng điện thoại hay rượu bia khi lái xe; nghỉ ngơi hợp lí khi chạy đường dài."
        ]
    },
    {
        "num": 2,
        "q": "Một ô tô chuyển động trên đường thẳng có đồ thị quãng đường – thời gian được mô tả như sau: Từ t = 0 đến t = 1,5 h, đồ thị là đường nằm nghiêng đi từ gốc O(0; 0) đến điểm A(1,5 h; 90 km). Từ t = 1,5 h đến t = 2,0 h, đồ thị là đoạn nằm ngang AB với B(2,0 h; 90 km). Từ t = 2,0 h đến t = 3,0 h, đồ thị là đoạn nằm nghiêng BC đến C(3,0 h; 150 km).\na) Lập bảng số liệu quãng đường – thời gian.\nb) Vẽ đồ thị quãng đường – thời gian.\nc) Xác định quãng đường ô tô đi được trong 1,5 h đầu tiên.\nd) Xác định khoảng thời gian ô tô dừng lại nghỉ trên đường.\ne) Tại sao đến đoạn đường giao nhau, tất cả các phương tiện đều phải giảm tốc độ?",
        "lines": 9,
        "sol_img": "tl_cau2_dothi_oto.png",
        "sol_img_w": 9.2,
        "sol": [
            "**a) Bảng số liệu quãng đường – thời gian:**",
            "- Thời gian t (h):    0   |   1,5   |   2,0   |   3,0",
            "- Quãng đường s (km): 0   |   90    |   90    |   150",
            "**b) Đồ thị quãng đường – thời gian (nối O → A → B → C):**",
            "__SOL_IMG__",
            "**c)** Quãng đường ô tô đi được trong 1,5 h đầu tiên (đoạn OA) là **90 km**.",
            "**d)** Trên đoạn AB đồ thị nằm ngang (quãng đường không đổi = 90 km) ⇒ Thời gian ô tô dừng nghỉ là: Δt = 2,0 - 1,5 = **0,5 giờ (30 phút)**.",
            "**e)** Đến đoạn đường giao nhau (ngã ba, ngã tư), mật độ phương tiện cắt ngang từ nhiều hướng rất phức tạp, tầm nhìn thường bị hạn chế. Giảm tốc độ giúp người lái có đủ thời gian quan sát, phán đoán tình huống, rút ngắn quãng đường phanh để dừng xe kịp thời và tránh va chạm."
        ]
    },
    {
        "num": 3,
        "q": "Một bạn học sinh đi xe đạp từ nhà đến trường: Trong 15 phút (0,25 h) đầu đi được 3 km; 15 phút tiếp theo đi được thêm 3 km nữa đến trường.\na) Lập bảng số liệu quãng đường – thời gian và trình bày quy trình các bước vẽ đồ thị s – t cho chuyển động của bạn học sinh.\nb) Dựa vào kiến thức học liệu điện tử về an toàn giao thông:\n- Nêu 2 ảnh hưởng trực tiếp của việc điều khiển phương tiện vượt quá tốc độ quy định đối với khả năng xảy ra tai nạn giao thông.\n- Đề xuất 3 hành vi/cách ứng xử an toàn cụ thể khi em tham gia giao thông bằng xe đạp hoặc xe máy điện.",
        "lines": 9,
        "sol_img": "tl_cau3_dothi_xedap.png",
        "sol_img_w": 7.6,
        "sol": [
            "**a) Bảng số liệu và quy trình vẽ đồ thị s – t:**",
            "- Bảng số liệu:",
            "  + Thời gian t (h):    0   |   0,25   |   0,50",
            "  + Quãng đường s (km): 0   |   3      |   6",
            "- Quy trình các bước vẽ đồ thị s – t:",
            "  + Bước 1: Vẽ hai trục vuông góc tại gốc O: trục nằm ngang Ot biểu diễn thời gian (h), trục thẳng đứng Os biểu diễn quãng đường (km).",
            "  + Bước 2: Chọn tỉ lệ chia độ thích hợp trên mỗi trục (ví dụ: trục Ot chia mỗi khoảng 0,25 h; trục Os chia mỗi khoảng 3 km).",
            "  + Bước 3: Xác định các điểm tọa độ O(0; 0), A(0,25; 3), B(0,50; 6) trên hệ trục.",
            "  + Bước 4: Nối các điểm O, A, B lại với nhau ta được đường thẳng biểu diễn đồ thị s – t của chuyển động.",
            "__SOL_IMG__",
            "**b) Ảnh hưởng của vượt quá tốc độ và ứng xử an toàn:**",
            "- **2 ảnh hưởng trực tiếp của việc vượt quá tốc độ:**",
            "  1. Làm giảm thời gian phản xạ, người lái không kịp xử lí khi gặp chướng ngại vật hoặc tình huống bất ngờ.",
            "  2. Làm tăng mạnh quãng đường phanh và lực va chạm, khiến nguy cơ tai nạn và mức độ thương vong tăng cao.",
            "- **3 hành vi ứng xử an toàn khi đi xe đạp / xe máy điện:**",
            "  1. Đội mũ bảo hiểm cài quai đúng quy cách (với xe máy điện), đi đúng phần đường, làn đường bên phải, không dàn hàng ngang.",
            "  2. Tuân thủ tín hiệu đèn giao thông, biển báo, giảm tốc độ và quan sát kĩ khi qua ngã tư, cổng trường.",
            "  3. Không lạng lách, đánh võng, không vượt đèn đỏ, không sử dụng điện thoại hay tai nghe khi đang điều khiển xe."
        ]
    },
    {
        "num": 4,
        "q": "Một ô tô chuyển động thẳng đều với tốc độ không đổi v = 60 km/h.\na) Lập bảng ghi quãng đường s (km) ô tô đi được tại các thời điểm t = 0 h; 0,5 h; 1,0 h; 1,5 h; 2,0 h và vẽ đồ thị quãng đường – thời gian của ô tô trên hệ trục tọa độ s – t.\nb) Giải thích vì sao khi lái xe trong điều kiện thời tiết xấu (trời mưa to, đường trơn trượt hoặc sương mù), người điều khiển phương tiện bắt buộc phải chủ động giảm tốc độ và tăng khoảng cách an toàn so với xe phía trước?",
        "lines": 8,
        "sol_img": "tl_cau4_dothi_60kmh.png",
        "sol_img_w": 7.8,
        "sol": [
            "**a) Lập bảng số liệu (áp dụng s = v × t = 60 × t) và vẽ đồ thị:**",
            "- Thời gian t (h):    0   |   0,5   |   1,0   |   1,5   |   2,0",
            "- Quãng đường s (km): 0   |   30    |   60    |   90    |   120",
            "- Đồ thị là đường thẳng đi qua gốc O(0; 0) và các điểm (0,5; 30), (1,0; 60), (1,5; 90), (2,0; 120):",
            "__SOL_IMG__",
            "**b) Giải thích:**",
            "- Khi trời mưa to, sương mù, **tầm nhìn của người lái bị hạn chế mạnh**, khó phát hiện sớm xe phía trước hoặc chướng ngại vật.",
            "- Mặt đường ướt làm **giảm lực ma sát giữa lốp xe và mặt đường**, khiến xe dễ bị trượt bánh và **quãng đường phanh dài hơn nhiều** so với đường khô ráo.",
            "- Vì vậy, giảm tốc độ và tăng khoảng cách an toàn giúp người lái có đủ thời gian quan sát, phanh dừng xe an toàn, tránh đâm va liên hoàn."
        ]
    },
    {
        "num": 5,
        "q": "a) Viết kí hiệu hóa học và đọc tên của hai nguyên tố sau:\n- Nguyên tố có số hiệu nguyên tử là 6.\n- Nguyên tố có số hiệu nguyên tử là 11.\nb) Nguyên tử của nguyên tố X có số hiệu nguyên tử là 17, gồm 3 lớp electron và lớp ngoài cùng có 7 electron. Hãy xác định vị trí (ô nguyên tố, chu kì, nhóm) của X trong bảng tuần hoàn các nguyên tố hóa học.\nc) Cho các nguyên tố sau: **Sodium (Na), Oxygen (O), Neon (Ne), Calcium (Ca)**. Hãy sắp xếp các nguyên tố trên vào đúng nhóm phân loại: **nguyên tố kim loại, nguyên tố phi kim, nguyên tố khí hiếm**.",
        "lines": 7,
        "sol": [
            "**a)**",
            "- Số hiệu nguyên tử 6: Kí hiệu **C**, tên gọi: **Carbon**.",
            "- Số hiệu nguyên tử 11: Kí hiệu **Na**, tên gọi: **Sodium**.",
            "**b)** Vị trí của nguyên tố X (Chlorine, Cl) trong bảng tuần hoàn:",
            "- Số hiệu nguyên tử là 17 ⇒ thuộc **ô nguyên tố số 17**.",
            "- Có 3 lớp electron ⇒ thuộc **chu kì 3**.",
            "- Có 7 electron lớp ngoài cùng ⇒ thuộc **nhóm VIIA**.",
            "**c)** Phân loại các nguyên tố:",
            "- **Nguyên tố kim loại:** Sodium (Na), Calcium (Ca).",
            "- **Nguyên tố phi kim:** Oxygen (O).",
            "- **Nguyên tố khí hiếm:** Neon (Ne)."
        ]
    },
    {
        "num": 6,
        "q": "Trong tự nhiên và đời sống, nhiều nguyên tố hóa học quen thuộc giữ vai trò quan trọng đối với cơ thể sống, vật liệu và môi trường:\na) Viết kí hiệu hóa học và đọc tên của hai nguyên tố sau: nguyên tố có số hiệu nguyên tử là 8 (thành phần thiết yếu cho sự hô hấp) và nguyên tố có số hiệu nguyên tử là 19 (thành phần quan trọng trong phân bón kali và cân bằng điện giải của cơ thể).\nb) Nguyên tử của nguyên tố X có số hiệu nguyên tử là 12, gồm 3 lớp electron và lớp ngoài cùng có 2 electron. Dựa vào thông tin trên, hãy xác định vị trí (ô nguyên tố, chu kì, nhóm) của X trong bảng tuần hoàn các nguyên tố hóa học và giải thích ngắn gọn.\nc) Trong số các nguyên tố thuộc 20 nguyên tố đầu tiên của bảng tuần hoàn, hãy chỉ ra:\n+ Một nguyên tố **kim loại** và nêu một ứng dụng phổ biến của nó trong đời sống.\n+ Một nguyên tố **phi kim** hoặc **khí hiếm** và nêu đặc điểm hoặc ứng dụng tương ứng.",
        "lines": 8,
        "sol": [
            "**a)**",
            "- Nguyên tố có số hiệu nguyên tử 8: Kí hiệu **O**, tên gọi: **Oxygen**.",
            "- Nguyên tố có số hiệu nguyên tử 19: Kí hiệu **K**, tên gọi: **Potassium**.",
            "**b)** Vị trí của nguyên tố X (Magnesium, Mg) trong bảng tuần hoàn:",
            "- **Ô số 12** (vì số thứ tự ô bằng số hiệu nguyên tử = 12).",
            "- **Chu kì 3** (vì số thứ tự chu kì bằng số lớp electron = 3).",
            "- **Nhóm IIA** (vì số thứ tự nhóm A bằng số electron ở lớp ngoài cùng = 2).",
            "**c)** Ví dụ trong 20 nguyên tố đầu tiên:",
            "- **Nguyên tố kim loại:** Aluminium (Al) – nhẹ, bền, dẫn điện và dẫn nhiệt tốt, dùng làm khung cửa, vỏ máy bay, dây dẫn điện, dụng cụ nhà bếp (hoặc Calcium – Ca cấu tạo xương, răng).",
            "- **Nguyên tố phi kim / khí hiếm:** Oxygen (O, phi kim) – duy trì sự hô hấp và sự cháy; hoặc Helium (He, khí hiếm) – nhẹ hơn không khí, rất bền vững, không cháy, dùng bơm khinh khí cầu, bóng bay."
        ]
    },
    {
        "num": 7,
        "q": "Magnesium là nguyên tố có trong thành phần một số loại thuốc bổ sung khoáng chất; sulfur (lưu huỳnh) được dùng để sản xuất diêm, thuốc trừ sâu; neon được nạp vào ống đèn quảng cáo để phát ra ánh sáng màu đỏ cam.\na) Viết kí hiệu hóa học của nguyên tố magnesium và nguyên tố sulfur.\nb) Biết magnesium có số hiệu nguyên tử là 12 (và tra bảng tuần hoàn, sulfur có số hiệu nguyên tử là 16). Hãy cho biết sự sắp xếp electron trên các lớp của nguyên tử mỗi nguyên tố và xác định vị trí (ô, chu kì, nhóm) của hai nguyên tố này trong bảng tuần hoàn.\nc) Dựa vào bảng tuần hoàn, cho biết trong ba nguyên tố magnesium, sulfur và neon (số hiệu nguyên tử 10), nguyên tố nào là kim loại, nguyên tố nào là phi kim, nguyên tố nào là khí hiếm?",
        "lines": 8,
        "sol": [
            "**a)** Kí hiệu hóa học: Magnesium là **Mg**; Sulfur là **S**.",
            "**b)** Sự sắp xếp electron và vị trí trong bảng tuần hoàn:",
            "- **Magnesium (Mg, Z = 12):** Có 12 electron xếp thành **3 lớp** (lớp 1 có 2e, lớp 2 có 8e, lớp 3 có 2e) ⇒ Vị trí: **ô số 12, chu kì 3, nhóm IIA**.",
            "- **Sulfur (S, Z = 16):** Có 16 electron xếp thành **3 lớp** (lớp 1 có 2e, lớp 2 có 8e, lớp 3 có 6e) ⇒ Vị trí: **ô số 16, chu kì 3, nhóm VIA**.",
            "**c)** Phân loại ba nguyên tố:",
            "- **Kim loại:** Magnesium (Mg).",
            "- **Phi kim:** Sulfur (S).",
            "- **Khí hiếm:** Neon (Ne)."
        ]
    },
    {
        "num": 8,
        "q": "Trong đời sống và kĩ thuật, nhiều nguyên tố hóa học có ứng dụng quan trọng: aluminium (nhôm) dùng để chế tạo vỏ máy bay, dây dẫn điện; chlorine (clo) dùng để khử trùng nước sinh hoạt; argon được bơm vào bóng đèn sợi đốt để bảo vệ dây tóc bóng đèn. Dựa vào kiến thức đã học và **sử dụng bảng tuần hoàn các nguyên tố hóa học**, em hãy thực hiện các yêu cầu sau:\na) Viết kí hiệu hóa học của nguyên tố aluminium và nguyên tố chlorine.\nb) Biết nguyên tử aluminium có số hiệu nguyên tử là 13 (gồm 3 lớp electron: lớp 1 có 2e, lớp 2 có 8e, lớp 3 có 3e); nguyên tử chlorine có số hiệu nguyên tử là 17 (gồm 3 lớp electron: lớp 1 có 2e, lớp 2 có 8e, lớp 3 có 7e). Xác định vị trí (ô, chu kì, nhóm) của hai nguyên tố này trong bảng tuần hoàn.\nc) Dựa vào bảng tuần hoàn, cho biết trong ba nguyên tố aluminium, chlorine và argon (số hiệu nguyên tử 18), nguyên tố nào là kim loại, nguyên tố nào là phi kim, nguyên tố nào là khí hiếm.",
        "lines": 7,
        "sol": [
            "**a)** Kí hiệu hóa học: Aluminium là **Al**; Chlorine là **Cl**.",
            "**b)** Vị trí trong bảng tuần hoàn:",
            "- **Aluminium (Al):** Z = 13, 3 lớp electron, 3 electron lớp ngoài cùng ⇒ thuộc **ô số 13, chu kì 3, nhóm IIIA**.",
            "- **Chlorine (Cl):** Z = 17, 3 lớp electron, 7 electron lớp ngoài cùng ⇒ thuộc **ô số 17, chu kì 3, nhóm VIIA**.",
            "**c)** Phân loại ba nguyên tố:",
            "- **Kim loại:** Aluminium (Al).",
            "- **Phi kim:** Chlorine (Cl).",
            "- **Khí hiếm:** Argon (Ar)."
        ]
    },
    {
        "num": 9,
        "q": "a) Ở người, nước được đưa vào cơ thể bằng những con đường nào? Nước được thải ra ngoài qua những cơ quan và hoạt động nào?\nb) Khi chạy bộ, một người thường thở nhanh và sâu hơn bình thường. Dựa vào sơ đồ hệ hô hấp ở người, hãy mô tả đường đi của không khí khi hít vào và thở ra, đồng thời giải thích vì sao cơ thể cần tăng cường hô hấp khi vận động.\nc) Một gia đình có thói quen ăn nhiều thịt, ít rau xanh, thường xuyên sử dụng thức ăn chế biến sẵn và ít vận động. Em hãy đề xuất những thay đổi trong chế độ dinh dưỡng và sinh hoạt để giúp các thành viên trong gia đình duy trì cơ thể khỏe mạnh.",
        "lines": 9,
        "sol": [
            "**a) Con đường lấy nước và thải nước ở người:**",
            "- **Đưa vào cơ thể:** Qua đường tiêu hóa nhờ **thức ăn** và **nước uống** (ngoài ra còn một phần nhỏ sinh ra từ quá trình hô hấp tế bào).",
            "- **Thải ra ngoài:** Qua **thận** (bài tiết nước tiểu – nhiều nhất), qua **da** (bài tiết mồ hôi), qua **phổi** (hơi nước theo hơi thở) và qua **ruột già** (theo phân).",
            "**b) Đường đi của không khí và giải thích:**",
            "- **Khi hít vào:** Môi trường ngoài → Khoang mũi → Hầu → Thanh quản → Khí quản → Phế quản → Tiểu phế quản → Phế nang (phổi).",
            "- **Khi thở ra:** Đi theo chiều ngược lại từ Phế nang → Tiểu phế quản → Phế quản → Khí quản → Thanh quản → Hầu → Khoang mũi → Môi trường ngoài.",
            "- **Giải thích:** Khi chạy bộ, các tế bào cơ hoạt động mạnh nên cần rất nhiều năng lượng (ATP). Do đó tế bào tăng cường hô hấp tế bào, tiêu thụ nhiều khí O~2~ và thải ra nhiều khí CO~2~, buộc cơ thể phải thở nhanh và sâu hơn để cung cấp đủ O~2~ và đào thải kịp thời CO~2~.",
            "**c) Đề xuất thay đổi chế độ dinh dưỡng và sinh hoạt:**",
            "- **Dinh dưỡng:** Cân đối khẩu phần ăn hằng ngày; giảm bớt thịt đỏ, đồ ăn chế biến sẵn (nhiều muối, chất béo bão hòa, chất bảo quản); tăng cường rau xanh, trái cây tươi, ngũ cốc nguyên hạt, cá và uống đủ nước (1,5 – 2 lít/ngày).",
            "- **Sinh hoạt:** Duy trì thói quen tập thể dục, vận động thể lực ít nhất 30 phút mỗi ngày; ngủ đủ giấc, ăn đúng giờ và khám sức khỏe định kì."
        ]
    },
    {
        "num": 10,
        "q": "a) Trình bày con đường nước đi vào cơ thể và con đường thải nước ra khỏi cơ thể người. Nêu một vai trò của nước đối với cơ thể.\nb) Dựa vào sơ đồ hệ hô hấp ở người, hãy mô tả đường đi của không khí từ môi trường ngoài vào phổi và từ phổi ra ngoài khi thở.\nc) Một học sinh thường xuyên bỏ bữa sáng, ăn nhiều thức ăn nhanh, ít rau xanh và không rửa tay trước khi ăn. Em hãy chỉ ra hai tác hại có thể xảy ra và đề xuất hai biện pháp giúp bạn điều chỉnh thói quen ăn uống, sinh hoạt để bảo vệ sức khỏe.",
        "lines": 9,
        "sol": [
            "**a) Trao đổi nước và vai trò của nước:**",
            "- **Con đường lấy vào:** Qua thức ăn và nước uống (hấp thụ vào máu chủ yếu qua ruột non và ruột già).",
            "- **Con đường thải ra:** Qua nước tiểu (thận), mồ hôi (da), hơi thở (phổi) và phân (hệ tiêu hóa).",
            "- **Vai trò của nước:** Là thành phần chủ yếu cấu tạo nên tế bào và cơ thể; là dung môi hòa tan và vận chuyển các chất dinh dưỡng, chất thải; tham gia điều hòa thân nhiệt và là nguyên liệu/môi trường của nhiều phản ứng sinh hóa.",
            "**b) Đường đi của không khí:**",
            "- **Từ ngoài vào phổi (hít vào):** Khoang mũi → Hầu → Thanh quản → Khí quản → Phế quản → Tiểu phế quản → Phế nang.",
            "- **Từ phổi ra ngoài (thở ra):** Phế nang → Tiểu phế quản → Phế quản → Khí quản → Thanh quản → Hầu → Khoang mũi → Môi trường ngoài.",
            "**c) Hai tác hại và hai biện pháp điều chỉnh:**",
            "- **Hai tác hại:**",
            "  1. Bỏ bữa sáng, ăn nhiều đồ ăn nhanh, ít rau xanh gây thiếu hụt năng lượng buổi sáng, đau dạ dày, táo bón, thừa cân – béo phì và thiếu vitamin/khoáng chất.",
            "  2. Không rửa tay trước khi ăn dễ đưa vi khuẩn, trứng giun sán vào đường tiêu hóa gây ngộ độc thực phẩm, tiêu chảy, nhiễm giun sán.",
            "- **Hai biện pháp điều chỉnh:**",
            "  1. Ăn sáng đầy đủ, đúng giờ; hạn chế thức ăn nhanh và bổ sung nhiều rau xanh, hoa quả tươi trong mỗi bữa ăn.",
            "  2. Rèn thói quen rửa tay sạch bằng xà phòng trước khi ăn và sau khi đi vệ sinh."
        ]
    },
    {
        "num": 11,
        "q": "a) Ở người, nước được hấp thụ vào máu chủ yếu tại cơ quan nào của hệ tiêu hóa? Kể tên các con đường thải nước ra khỏi cơ thể.\nb) Dựa vào sơ đồ hệ hô hấp ở người, hãy mô tả đường đi của không khí từ khi đi vào cơ thể đến phế nang. Vì sao phế nang có vai trò quan trọng trong quá trình trao đổi khí?\nc) Một học sinh có thói quen ăn quá nhanh, vừa ăn vừa xem điện thoại, thường xuyên bỏ bữa và uống ít nước. Em hãy phân tích những ảnh hưởng của các thói quen này đến quá trình tiêu hóa, trao đổi chất và đề xuất cách khắc phục.",
        "lines": 9,
        "sol": [
            "**a) Hấp thụ và thải nước ở người:**",
            "- Nước được hấp thụ vào máu chủ yếu tại **ruột già** (ngoài ra còn được hấp thụ đáng kể ở ruột non).",
            "- Các con đường thải nước ra khỏi cơ thể: qua **nước tiểu** (hệ bài tiết/thận), **mồ hôi** (tuyến mồ hôi ở da), **hơi thở** (phổi) và **phân** (hệ tiêu hóa).",
            "**b) Đường đi của không khí và vai trò của phế nang:**",
            "- **Đường đi khi hít vào:** Khoang mũi → Hầu → Thanh quản → Khí quản → Phế quản → Tiểu phế quản → Phế nang.",
            "- **Vai trò quan trọng của phế nang:** Phổi có hàng trăm triệu phế nang tạo diện tích bề mặt trao đổi khí rất lớn; thành phế nang mỏng (chỉ gồm một lớp tế bào biểu mô ẩm ướt) và được bao bọc bởi mạng lưới mao mạch máu dày đặc, giúp khí O~2~ khuếch tán nhanh vào máu và khí CO~2~ khuếch tán nhanh từ máu ra ngoài.",
            "**c) Phân tích ảnh hưởng xấu và cách khắc phục:**",
            "- **Ảnh hưởng xấu:** Ăn quá nhanh khiến thức ăn chưa được nghiền nhỏ, làm dạ dày phải co bóp nặng nhọc, dễ đau dạ dày và giảm hấp thụ dinh dưỡng; vừa ăn vừa xem điện thoại làm giảm tiết dịch tiêu hóa, gây đầy bụng, khó tiêu; bỏ bữa gây hạ đường huyết, viêm loét dạ dày; uống ít nước làm giảm hiệu quả trao đổi chất, dễ gây táo bón và sỏi thận.",
            "- **Cách khắc phục:** Ăn chậm, nhai kĩ, không sử dụng điện thoại khi ăn; ăn đủ 3 bữa chính đúng giờ; chủ động uống đủ nước đều đặn trong ngày."
        ]
    },
    {
        "num": 12,
        "q": "Những ngày nắng nóng gay gắt, bạn An lớp 7 mỗi ngày chỉ uống khoảng hai cốc nước vì ngại đi vệ sinh ở trường. Gần đây An hay thấy mệt mỏi, khô môi, khó tập trung trong giờ học.\na) Trình bày con đường trao đổi nước ở cơ thể người (nước được lấy vào và thải ra khỏi cơ thể bằng những con đường nào).\nb) Khi An hít vào, không khí đi qua các cơ quan nào của hệ hô hấp để đến phổi? Hãy mô tả theo đúng thứ tự.\nc) Theo em, thói quen uống ít nước của An có thể gây hại gì cho cơ thể? Em sẽ khuyên An điều gì?",
        "lines": 9,
        "sol": [
            "**a) Con đường trao đổi nước ở cơ thể người:**",
            "- **Lấy vào:** Qua thức ăn và nước uống (hấp thụ qua ống tiêu hóa vào máu rồi theo hệ tuần hoàn đến các tế bào).",
            "- **Thải ra:** Qua nước tiểu (thận), mồ hôi (da), hơi nước trong khí thở ra (phổi) và qua phân.",
            "**b) Đường đi của không khí khi hít vào theo đúng thứ tự:**",
            "- Môi trường ngoài → **Khoang mũi → Hầu → Thanh quản → Khí quản → Phế quản → Tiểu phế quản → Phế nang (phổi)**.",
            "**c) Tác hại của uống ít nước và lời khuyên cho An:**",
            "- **Tác hại:** Trong ngày nắng nóng cơ thể mất nhiều nước qua mồ hôi; nếu chỉ uống 2 cốc nước sẽ dẫn đến thiếu nước, làm rối loạn quá trình trao đổi chất và điều hòa thân nhiệt, gây **mệt mỏi, khô môi, đau đầu, giảm khả năng tập trung**, lâu dài dễ gây **táo bón, viêm đường tiết niệu và sỏi thận**.",
            "- **Lời khuyên cho An:** Cần chủ động uống đủ nước mỗi ngày (khoảng 1,5 – 2 lít/ngày, tăng thêm khi trời nắng nóng hoặc vận động nhiều); mang theo bình nước cá nhân đến trường, uống thành nhiều ngụm nhỏ rải rác trong ngày (không đợi khát mới uống); ăn thêm canh, rau xanh, trái cây mọng nước và không nhịn đi vệ sinh."
        ]
    }
]
