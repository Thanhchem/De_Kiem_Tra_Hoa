# -*- coding: utf-8 -*-
"""
Dữ liệu chuẩn hóa (Đề + Đáp án + Lời giải chi tiết) cho:
ĐỀ CƯƠNG ÔN TẬP CUỐI KÌ I – KHTN 9 – NĂM HỌC 2026 – 2027 (102 CÂU)

Gồm:
- PHẦN 1: Câu trắc nghiệm nhiều phương án lựa chọn (Câu 1 -> Câu 62)
- PHẦN 2: Câu trắc nghiệm Đúng – Sai (Câu 63 -> Câu 72)
- PHẦN 3: Câu trắc nghiệm trả lời ngắn (Câu 73 -> Câu 83)
- PHẦN 4: Tự luận (Câu 84 -> Câu 102)

Quy ước inline: **đậm**, _nghiêng_, ~chỉ số dưới~, ^chỉ số trên^ (không lồng ** trong _, không dùng ~ đơn lẻ).
"""

# ==============================================================================
# PHẦN 1: 62 CÂU TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN (CÂU 1 -> CÂU 62)
# ==============================================================================
MCQ_LIST = [
    {"num": 1, "q": "Chất nào sau đây thuộc loại polymer?",
     "opts": ["A. Glucose.", "B. Tinh bột.", "C. Khí Oxygen.", "D. Chất béo."], "ans": "B",
     "sol": ["**Tinh bột** (C~6~H~10~O~5~)~n~ là polymer thiên nhiên có khối lượng phân tử rất lớn do nhiều mắt xích glucose tạo nên. Chọn **B**."]},
    {"num": 2, "q": "Tơ nào sau đây có nguồn gốc từ thiên nhiên?",
     "opts": ["A. Nylon.", "B. Tơ tằm.", "C. Nhựa.", "D. Tơ tổng hợp."], "ans": "B",
     "sol": ["**Tơ tằm** là tơ thiên nhiên lấy từ kén tằm (cấu tạo từ protein). Chọn **B**."]},
    {"num": 3, "q": "Polymer nào sau đây thuộc loại polymer tổng hợp?",
     "opts": ["A. Polyethylene.", "B. Tơ tằm.", "C. Tinh bột.", "D. Cellulose."], "ans": "A",
     "sol": ["**Polyethylene (PE)** được điều chế bằng phản ứng trùng hợp ethylene nên là polymer tổng hợp; tơ tằm, tinh bột, cellulose là polymer thiên nhiên. Chọn **A**."]},
    {"num": 4, "q": "Khi cho chất béo tác dụng với kiềm sẽ thu được glycerol và:",
     "opts": ["A. Một muối của acid béo.", "B. Hai muối của acid béo.", "C. Ba muối của acid béo.", "D. Một hỗn hợp muối của các acid béo."], "ans": "D",
     "sol": ["Chất béo là hỗn hợp các triester của glycerol với nhiều acid béo khác nhau nên khi xà phòng hóa bằng dung dịch kiềm thu được glycerol và **một hỗn hợp muối của các acid béo**. Chọn **D**."]},
    {"num": 5, "q": "Phản ứng xà phòng hóa là phản ứng ......... ester trong môi trường ......... tạo ra glycerol và các muối của acid béo. Từ cần điền vào câu trên lần lượt là:",
     "opts": ["A. trung hòa, acid.", "B. trung hòa, base.", "C. thủy phân, base.", "D. thủy phân, acid."], "ans": "C",
     "sol": ["Phản ứng xà phòng hóa là phản ứng **thủy phân** chất béo (ester) trong môi trường **base (kiềm)** tạo ra glycerol và các muối của acid béo. Chọn **C**."]},
    {"num": 6, "q": "Chất nào sau đây là chất béo?",
     "opts": ["A. C~17~H~35~COOC~2~H~5~.", "B. (C~17~H~35~COO)~3~C~3~H~5~.", "C. C~3~H~5~(OH)~3~.", "D. (C~17~H~33~COO)~2~C~2~H~4~."], "ans": "B",
     "sol": ["Chất béo có công thức tổng quát (RCOO)~3~C~3~H~5~. **(C~17~H~35~COO)~3~C~3~H~5~** (tristearin) là chất béo. Chọn **B**."]},
    {"num": 7, "q": "Công thức phân tử của glucose là:",
     "opts": ["A. C~6~H~12~O~6~", "B. C~12~H~22~O~11~", "C. C~6~H~12~O~7~", "D. C~12~H~22~O~12~"], "ans": "A",
     "sol": ["Glucose có công thức phân tử là **C~6~H~12~O~6~** (C~12~H~22~O~11~ là saccharose). Chọn **A**."]},
    {"num": 8, "q": "Đặc điểm nào sau đây không phải của glucose?",
     "opts": ["A. dễ tan trong nước.", "B. có nhiều trong cây mía.", "C. có vị ngọt.", "D. dùng nâng cao sức khỏe cho người ốm."], "ans": "B",
     "sol": ["Đường có nhiều trong cây mía là **saccharose** (đường mía), còn glucose có nhiều trong quả nho chín và mật ong. Chọn **B**."]},
    {"num": 9, "q": "Trong thí nghiệm về phản ứng tráng gương của glucose, dung dịch nào sau đây không được sử dụng?",
     "opts": ["A. dung dịch AgNO~3~", "B. Dung dịch NH~3~", "C. Dung dịch glucose", "D. Dung dịch NaCl"], "ans": "D",
     "sol": ["Phản ứng tráng gương dùng dung dịch AgNO~3~ trong dung dịch NH~3~ tác dụng với dung dịch glucose; **dung dịch NaCl** không được sử dụng (thậm chí gây kết tủa AgCl). Chọn **D**."]},
    {"num": 10, "q": "Phát biểu nào sau đây là **đúng**?",
     "opts": [
         "A. Thủy phân hoàn toàn saccharose chỉ thu được một sản phẩm duy nhất.",
         "B. Phản ứng thủy phân saccharose được thực hiện trong môi trường base.",
         "C. Glucose có phản ứng thủy phân như saccharose.",
         "D. Sản phẩm của phản ứng thủy phân saccharose có thể tham gia phản ứng tráng bạc."
     ], "ans": "D",
     "sol": ["Thủy phân saccharose trong môi trường acid/enzyme tạo glucose và fructose; cả hai sản phẩm này đều có khả năng tham gia **phản ứng tráng bạc** (trong môi trường kiềm NH~3~). Chọn **D**."]},
    {"num": 11, "q": "Phát biểu nào sau đây là **sai**?",
     "opts": [
         "A. Glucose và Saccharose có cùng thành phần nguyên tố.",
         "B. Glucose và Saccharose tốt cho sức khỏe nên có thể sử dụng nhiều hằng ngày.",
         "C. Lên men glucose được ứng dụng để sản xuất nước giải khát, đồ uống có cồn.",
         "D. Saccharose được sản xuất từ cây mía, cây thốt nốt hoặc củ cải trắng."
     ], "ans": "B",
     "sol": ["Lạm dụng tiêu thụ quá nhiều đường glucose và saccharose hằng ngày sẽ gây **béo phì, sâu răng, đái tháo đường và các bệnh tim mạch**. Phát biểu **B** sai. Chọn **B**."]},
    {"num": 12, "q": "Nhận định nào sau đây là đúng nhất?",
     "opts": [
         "A. Tinh bột và cellulose dễ tan trong nước.",
         "B. Tinh bột dễ tan trong nước còn cellulose không tan trong nước.",
         "C. Tinh bột và cellulose không tan trong nước lạnh nhưng tan trong nước nóng.",
         "D. Tinh bột không tan trong nước lạnh nhưng tan được trong nước nóng. Còn cellulose không tan cả trong nước lạnh và nước nóng."
     ], "ans": "D",
     "sol": ["Tinh bột không tan trong nước lạnh nhưng tan tạo dung dịch keo (hồ tinh bột) trong nước nóng; còn cellulose không tan cả trong nước lạnh lẫn nước nóng. Chọn **D**."]},
    {"num": 13, "q": "Nhỏ dung dịch iodine lên miếng chuối xanh thấy xuất hiện màu xanh tím là do chuối xanh có chứa:",
     "opts": ["A. tinh bột.", "B. cellulose.", "C. saccharose.", "D. glucose."], "ans": "A",
     "sol": ["Quả chuối xanh chứa nhiều **tinh bột**, khi gặp dung dịch iodine sẽ tạo thành hợp chất có màu xanh tím đặc trưng. Chọn **A**."]},
    {"num": 14, "q": "Trong mùn cưa có chứa hợp chất nào sau đây?",
     "opts": ["A. Tinh bột.", "B. Cellulose.", "C. Saccharose.", "D. Glucose."], "ans": "B",
     "sol": ["Mùn cưa có nguồn gốc từ gỗ, thành phần chính là **cellulose**. Chọn **B**."]},
    {"num": 15, "q": "Trứng là loại thực phẩm chứa nhiều:",
     "opts": ["A. chất béo.", "B. chất đường.", "C. chất bột.", "D. protein."], "ans": "D",
     "sol": ["Trứng (đặc biệt lòng trắng trứng) là thực phẩm rất giàu **protein**. Chọn **D**."]},
    {"num": 16, "q": "Trong thành phần phân tử của protein ngoài các nguyên tố C, H, O thì nhất thiết phải có nguyên tố:",
     "opts": ["A. sulfur.", "B. nitrogen.", "C. iron.", "D. chlorine."], "ans": "B",
     "sol": ["Protein được cấu tạo từ các đơn vị amino acid nên ngoài C, H, O nhất thiết phải chứa nguyên tố **nitrogen (N)**. Chọn **B**."]},
    {"num": 17, "q": "Để giặt áo bằng lông cừu cần dùng loại xà phòng có tính chất:",
     "opts": ["A. Xà phòng có tính acid.", "B. Xà phòng có tính trung tính.", "C. Xà phòng có tính base.", "D. Xà phòng nào cũng được."], "ans": "B",
     "sol": ["Lông cừu có bản chất là protein, dễ bị thủy phân/hư hại trong môi trường acid hoặc base mạnh nên cần giặt bằng **xà phòng có tính trung tính**. Chọn **B**."]},
    {"num": 18, "q": "Tính chất **không phải** là tính chất đặc trưng của protein:",
     "opts": ["A. Có khả năng tham gia phản ứng tráng gương.", "B. Bị đông tụ.", "C. Bị phân hủy bởi nhiệt.", "D. Có khả năng tham gia phản ứng thủy phân."], "ans": "A",
     "sol": ["Protein có phản ứng thủy phân, bị đông tụ (nhiệt, acid, base) và bị phân hủy bởi nhiệt (mùi khét như tóc cháy), nhưng **không có phản ứng tráng gương**. Chọn **A**."]},
    {"num": 19, "q": "Độ cồn là đại lượng cho biết:",
     "opts": [
         "A. số gam ethylic alcohol nguyên chất có trong 100 g dung dịch rượu.",
         "B. số mililít ethylic alcohol nguyên chất có trong 100 mL dung dịch rượu ở 20 °C.",
         "C. số mol ethylic alcohol có trong 1 lít dung dịch rượu ở 20 °C.",
         "D. số mililít ethylic alcohol nguyên chất có trong 1000 mL dung dịch rượu ở 20 °C."
     ], "ans": "B",
     "sol": ["Độ cồn (độ rượu) là **số mL ethylic alcohol nguyên chất có trong 100 mL dung dịch rượu (hỗn hợp rượu – nước) ở 20 °C**. Chọn **B**."]},
    {"num": 20, "q": "Phản ứng giữa acetic acid và ethylic alcohol (xúc tác H~2~SO~4~ đặc, đun nóng) tạo thành sản phẩm hữu cơ thuộc loại hợp chất nào sau đây?",
     "opts": ["A. Alkane.", "B. Alkene.", "C. Ester.", "D. Carbohydrate."], "ans": "C",
     "sol": ["CH~3~COOH + C~2~H~5~OH ⇌ (H~2~SO~4~ đặc, t°) CH~3~COOC~2~H~5~ + H~2~O. Sản phẩm ethyl acetate thuộc loại hợp chất **ester**. Chọn **C**."]},
    {"num": 21, "q": "Hóa chất dùng để loại bỏ khí ethylene có lẫn trong khí methane là:",
     "opts": ["A. dung dịch bromine.", "B. dung dịch phenolphthalein.", "C. dung dịch hydrochloric acid.", "D. dung dịch nước vôi trong."], "ans": "A",
     "sol": ["Dẫn hỗn hợp qua **dung dịch bromine dư**: khí ethylene phản ứng cộng bị giữ lại, còn khí methane không phản ứng thoát ra tinh khiết. Chọn **A**."]},
    {"num": 22, "q": "Khái niệm nào sau đây đúng khi nói về lipid?",
     "opts": [
         "A. Lipid là những hợp chất hữu cơ có trong tế bào sống, không hòa tan trong nước nhưng tan trong dung môi hữu cơ không phân cực.",
         "B. Lipid là hợp chất đa chức được tạo thành từ các đơn phân amino acid.",
         "C. Lipid là những polymer thiên nhiên tan tốt trong nước tạo dung dịch keo.",
         "D. Lipid là những hydrocarbon mạch dài không chứa nguyên tố oxygen."
     ], "ans": "A",
     "sol": ["**Lipid** là những hợp chất hữu cơ có trong tế bào sống, không tan trong nước nhưng tan nhiều trong dung môi hữu cơ không phân cực (như xăng, dầu, benzene...). Chọn **A**."]},
    {"num": 23, "q": "Acetic acid không phản ứng được với chất nào sau đây?",
     "opts": ["A. Mg kim loại", "B. C~2~H~5~OH", "C. NaCl", "D. CaCO~3~"], "ans": "C",
     "sol": ["Acetic acid (CH~3~COOH) tác dụng với Mg (tạo H~2~), C~2~H~5~OH (tạo ester), CaCO~3~ (tạo CO~2~), nhưng **không phản ứng với NaCl**. Chọn **C**."]},
    {"num": 24, "q": "Trong giờ thực hành, học sinh chuẩn bị nhỏ vài giọt dung dịch acetic acid 5% vào ống nghiệm chứa một ít bột đá vôi (CaCO~3~). Phán đoán khoa học nào sau đây là đúng về hiện tượng sẽ xảy ra?",
     "opts": [
         "A. Bột đá vôi tan dần và có bọt khí không màu thoát ra.",
         "B. Xuất hiện kết tủa màu trắng đục lắng xuống đáy ống nghiệm.",
         "C. Dung dịch chuyển sang màu xanh lam đặc trưng.",
         "D. Không có hiện tượng gì xảy ra do acetic acid là acid yếu."
     ], "ans": "A",
     "sol": ["2CH~3~COOH + CaCO~3~ → (CH~3~COO)~2~Ca + CO~2~↑ + H~2~O ⇒ **Bột đá vôi tan dần và sủi bọt khí không màu (CO~2~)**. Chọn **A**."]},
    {"num": 25, "q": "Dưới ánh sáng trắng, chiếc lá có màu xanh lục vì chiếc lá:",
     "opts": ["A. Hấp thụ tốt ánh sáng xanh lục.", "B. Phản xạ tốt ánh sáng xanh lục.", "C. Phản xạ tốt mọi ánh sáng màu.", "D. Không phản xạ ánh sáng."], "ans": "B",
     "sol": ["Vật có màu nào dưới ánh sáng trắng là do nó **phản xạ mạnh ánh sáng màu đó** (và hấp thụ hầu hết các màu còn lại). Lá xanh lục phản xạ tốt ánh sáng xanh lục. Chọn **B**."]},
    {"num": 26, "q": "Ánh sáng trắng qua lăng kính bị phân tách thành nhiều màu vì:",
     "opts": [
         "A. Lăng kính tự phát ra ánh sáng màu.",
         "B. Các ánh sáng màu bị hấp thụ hết.",
         "C. Các ánh sáng màu bị lệch như nhau.",
         "D. Các ánh sáng màu bị lệch khác nhau."
     ], "ans": "D",
     "sol": ["Chiết suất của thủy tinh đối với mỗi ánh sáng màu là khác nhau nên khi qua lăng kính **các ánh sáng màu bị khúc xạ (lệch) theo các góc khác nhau** (đỏ lệch ít nhất, tím lệch nhiều nhất). Chọn **D**."]},
    {"num": 27, "q": "Tia tới song song với trục chính của thấu kính phân kì cho tia ló:",
     "opts": ["A. Đi qua tiêu điểm phía sau.", "B. Đi qua quang tâm.", "C. Có đường kéo dài qua tiêu điểm phía trước.", "D. Song song với trục chính."], "ans": "C",
     "sol": ["Với thấu kính phân kì, tia tới song song với trục chính cho tia ló **có đường kéo dài đi qua tiêu điểm chính F nằm ở phía trước (cùng phía tia tới)**. Chọn **C**."]},
    {"num": 28, "q": "Vật sáng đặt cách thấu kính hội tụ 18 cm, tiêu cự 12 cm. Ảnh thu được là:",
     "opts": ["A. Thật, ngược chiều, lớn hơn vật.", "B. Thật, ngược chiều, nhỏ hơn vật.", "C. Ảo, cùng chiều, lớn hơn vật.", "D. Thật, ngược chiều, bằng vật."], "ans": "A",
     "sol": ["Ta có f = 12 cm, d = 18 cm ⇒ f < d < 2f (12 < 18 < 24) ⇒ Ảnh thu được là **ảnh thật, ngược chiều và lớn hơn vật** (cụ thể d' = 36 cm, lớn gấp 2 lần vật). Chọn **A**."]},
    {"num": 29, "q": "Ảnh của một vật thật qua thấu kính phân kì luôn có tính chất:",
     "opts": ["A. Thật, ngược chiều, nhỏ hơn vật.", "B. Ảo, cùng chiều, nhỏ hơn vật.", "C. Ảo, cùng chiều, lớn hơn vật.", "D. Thật, ngược chiều, lớn hơn vật."], "ans": "B",
     "sol": ["Vật thật đặt ở mọi vị trí trước thấu kính phân kì luôn cho **ảnh ảo, cùng chiều và nhỏ hơn vật**. Chọn **B**."]},
    {"num": 30, "q": "Thả một vật từ độ cao h xuống mặt đất. Bỏ qua lực cản của không khí. Trong quá trình rơi, cơ năng của vật đã chuyển hóa như thế nào?",
     "opts": [
         "A. Động năng chuyển hóa thành thế năng.",
         "B. Thế năng chuyển hóa thành động năng.",
         "C. Thế năng và động năng đều giảm.",
         "D. Thế năng và động năng đều tăng."
     ], "ans": "B",
     "sol": ["Khi vật rơi xuống, độ cao h giảm (thế năng giảm) và tốc độ v tăng (động năng tăng) ⇒ **Thế năng chuyển hóa thành động năng**. Chọn **B**."]},
    {"num": 31, "q": "Chọn mặt đất làm mốc thế năng. Trường hợp nào sau đây vật **không** có cơ năng?",
     "opts": ["A. Tảng đá nằm yên trên mặt đất.", "B. Tảng đá được nâng lên khỏi mặt đất.", "C. Chiếc thuyền chạy trên mặt nước.", "D. Viên phấn rơi từ trên bàn xuống."], "ans": "A",
     "sol": ["Tảng đá nằm yên trên mặt đất có tốc độ v = 0 (W~đ~ = 0) và độ cao h = 0 (W~t~ = 0) ⇒ cơ năng W = 0. Chọn **A**."]},
    {"num": 32, "q": "Khi con lắc đơn đến vị trí cao nhất:",
     "opts": ["A. Cơ năng bằng không.", "B. Thế năng đạt giá trị cực đại.", "C. Động năng đạt giá trị cực đại.", "D. Thế năng bằng động năng."], "ans": "B",
     "sol": ["Tại vị trí cao nhất (vị trí biên), độ cao cực đại nên **thế năng đạt giá trị cực đại**, còn tốc độ bằng 0 nên động năng bằng 0. Chọn **B**."]},
    {"num": 33, "q": "Nhiên liệu hóa thạch được hình thành chủ yếu từ:",
     "opts": [
         "A. Nguồn nhiên liệu tái tạo.",
         "B. Đá có chứa ít nhất 50% xác động và thực vật.",
         "C. Chỉ bao gồm dầu mỏ và than đá.",
         "D. Việc phân hủy xác các vật sống qua hàng triệu năm."
     ], "ans": "D",
     "sol": ["Nhiên liệu hóa thạch (than đá, dầu mỏ, khí thiên nhiên) hình thành từ quá trình **phân hủy kị khí xác sinh vật bị vùi lấp qua hàng triệu năm** dưới áp suất và nhiệt độ cao. Chọn **D**."]},
    {"num": 34, "q": "Trong vòng tuần hoàn của nước, nguồn năng lượng cung cấp cho quá trình bay hơi nước chủ yếu là:",
     "opts": ["A. Mặt Trời.", "B. Gió.", "C. Dòng chảy.", "D. Sóng biển."], "ans": "A",
     "sol": ["Năng lượng bức xạ nhiệt từ **Mặt Trời** làm nước ở sông, hồ, biển, đại dương bay hơi tạo thành mây. Chọn **A**."]},
    {"num": 35, "q": "Nhiên liệu nào sau đây **không** phải là nhiên liệu hóa thạch?",
     "opts": ["A. Ethanol.", "B. Dầu mỏ.", "C. Khí tự nhiên.", "D. Than đá."], "ans": "A",
     "sol": ["**Ethanol** (cồn sinh học điều chế từ lên men nông sản) là nhiên liệu tái tạo/sinh học, không phải nhiên liệu hóa thạch. Chọn **A**."]},
    {"num": 36, "q": "Dạng năng lượng nào sau đây là năng lượng tái tạo?",
     "opts": ["A. Năng lượng từ than đá.", "B. Năng lượng từ xăng.", "C. Năng lượng Mặt Trời.", "D. Năng lượng khí gas."], "ans": "C",
     "sol": ["**Năng lượng Mặt Trời** là nguồn năng lượng sạch, vô tận và có khả năng tái tạo. Chọn **C**."]},
    {"num": 37, "q": "Đâu **không phải** là ưu điểm của các nguồn năng lượng tái tạo?",
     "opts": [
         "A. Ít tác động tiêu cực đến môi trường.",
         "B. Có khả năng bổ sung, tái tạo nhanh chóng.",
         "C. Luôn có giá thành thấp hơn các nguồn năng lượng khác.",
         "D. Sẵn có trong tự nhiên để sử dụng."
     ], "ans": "C",
     "sol": ["Nhược điểm lớn của năng lượng tái tạo là chi phí đầu tư thiết bị ban đầu thường cao và phụ thuộc vào thời tiết, nên phát biểu **“Luôn có giá thành thấp hơn...”** không đúng. Chọn **C**."]},
    {"num": 38, "q": "Khi chiếu xiên góc một tia sáng từ không khí vào nước, tia khúc xạ sẽ:",
     "opts": [
         "A. Lệch gần pháp tuyến hơn so với tia tới.",
         "B. Lệch xa pháp tuyến hơn so với tia tới.",
         "C. Truyền thẳng không đổi hướng.",
         "D. Bị phản xạ hoàn toàn."
     ], "ans": "A",
     "sol": ["Truyền từ môi trường chiết quang kém (không khí) sang chiết quang hơn (nước) nên r < i ⇒ tia khúc xạ **lệch lại gần pháp tuyến hơn**. Chọn **A**."]},
    {"num": 39, "q": "Chiếu ánh sáng màu lục vào quả táo có vỏ màu đỏ. Khi đó, quả táo có màu gì?",
     "opts": ["A. Màu da cam.", "B. Màu vàng.", "C. Màu đỏ.", "D. Màu gần như đen."], "ans": "D",
     "sol": ["Vỏ quả táo màu đỏ chỉ phản xạ tốt ánh sáng đỏ và hấp thụ mạnh các ánh sáng màu khác (kể cả màu lục). Vì không có ánh sáng lục phản xạ tới mắt nên quả táo có **màu gần như đen**. Chọn **D**."]},
    {"num": 40, "q": "Một tia sáng truyền từ nước ra không khí. Biết chiết suất tỉ đối của nước đối với không khí là n = 4/3 và góc tới bằng 30°. Độ lớn góc khúc xạ là:",
     "opts": ["A. 48,59°.", "B. 22,02°.", "C. 41,81°.", "D. 19,47°."], "ans": "C",
     "sol": ["Áp dụng định luật khúc xạ: n~nước~.sin i = n~kk~.sin r ⇒ (4/3).sin 30° = 1.sin r ⇒ sin r = (4/3) × 0,5 = 2/3 ≈ 0,6667 ⇒ **r ≈ 41,81°**. Chọn **C**."]},
    {"num": 41, "q": "Một tia sáng truyền từ không khí vào nước với góc tới là i = 60° thì góc khúc xạ trong nước là r = 40°. Chiết suất của nước bằng:",
     "opts": ["A. 1,53.", "B. 1,35.", "C. 1,50.", "D. 1,30."], "ans": "B",
     "sol": ["Chiết suất của nước: n = sin i / sin r = sin 60° / sin 40° ≈ 0,8660 / 0,6428 ≈ **1,35**. Chọn **B**."]},
    {"num": 42, "q": "Kính lúp là dụng cụ dùng để làm gì?",
     "opts": ["A. Đo chiều dài của vật.", "B. Quan sát các vật nhỏ.", "C. Đo khối lượng của vật.", "D. Đo nhiệt độ của vật."], "ans": "B",
     "sol": ["Kính lúp là thấu kính hội tụ tiêu cự ngắn dùng để **quan sát các vật nhỏ** (tạo ảnh ảo phóng đại). Chọn **B**."]},
    {"num": 43, "q": "Bộ phận chính của kính lúp là:",
     "opts": ["A. Một thấu kính hội tụ.", "B. Một thấu kính phân kì.", "C. Một gương phẳng.", "D. Một lăng kính."], "ans": "A",
     "sol": ["Bộ phận chính của kính lúp là **một thấu kính hội tụ có tiêu cự ngắn** (thường vài cm đến khoảng 25 cm). Chọn **A**."]},
    {"num": 44, "q": "Kính lúp thường được sử dụng để quan sát:",
     "opts": [
         "A. Những vật có kích thước rất lớn.",
         "B. Những vật ở rất xa.",
         "C. Những vật nhỏ mà mắt thường khó quan sát rõ.",
         "D. Những vật phát ra âm thanh."
     ], "ans": "C",
     "sol": ["Kính lúp dùng để quan sát **những vật nhỏ mà mắt thường khó nhìn rõ** (như gân lá, côn trùng nhỏ, chữ in nhỏ, mạch điện tử). Chọn **C**."]},
    {"num": 45, "q": "Một cơ thể có kiểu gene AaBB. Sau khi giảm phân, cơ thể đó sẽ tạo ra những loại giao tử nào dưới đây?",
     "opts": ["A. AB, ab.", "B. Aa, BB.", "C. AB, aB.", "D. aB, ab."], "ans": "C",
     "sol": ["Cặp Aa cho 2 loại (A, a); cặp BB cho 1 loại (B) ⇒ tổ hợp thu được 2 loại giao tử là **AB và aB**. Chọn **C**."]},
    {"num": 46, "q": "Số loại giao tử có thể được tạo ra từ cơ thể có kiểu gene AabbDDEe là:",
     "opts": ["A. 2.", "B. 4.", "C. 16.", "D. 8."], "ans": "B",
     "sol": ["Kiểu gene AabbDDEe có **2 cặp gene dị hợp** (Aa và Ee) ⇒ số loại giao tử tối đa là 2^2^ = **4** (AbDE, AbDe, abDE, abDe). Chọn **B**."]},
    {"num": 47, "q": "Cho hai cây đậu có kiểu gene là Aa và Aa giao phấn với nhau. Tỉ lệ kiểu gene ở đời con sẽ là:",
     "opts": ["A. 1 AA : 2 Aa : 1 aa.", "B. 100% Aa.", "C. 1 Aa : 1 aa.", "D. 3 Aa : 1 aa."], "ans": "A",
     "sol": ["P: Aa × Aa → G: (1A : 1a) × (1A : 1a) → F~1~: **1 AA : 2 Aa : 1 aa**. Chọn **A**."]},
    {"num": 48, "q": "Đơn phân cấu tạo nên nucleic acid là:",
     "opts": ["A. amino acid.", "B. protein.", "C. nucleotide.", "D. glucose."], "ans": "C",
     "sol": ["Nucleic acid (DNA và RNA) là đại phân tử sinh học cấu tạo theo nguyên tắc đa phân, đơn phân là **nucleotide**. Chọn **C**."]},
    {"num": 49, "q": "Một đơn phân nucleotide cấu tạo nên DNA bao gồm các thành phần:",
     "opts": [
         "A. Base nitơ, đường ribose, nhóm phosphate.",
         "B. Base nitơ, đường deoxyribose, nhóm phosphate.",
         "C. Base nitơ, đường glucose, nhóm phosphate.",
         "D. Base nitơ, amino acid."
     ], "ans": "B",
     "sol": ["Mỗi nucleotide của DNA gồm 3 thành phần: **nhóm phosphate, đường 5 carbon deoxyribose (C~5~H~10~O~4~) và 1 trong 4 loại base nitơ (A, T, G, C)**. Chọn **B**."]},
    {"num": 50, "q": "Loại RNA có chức năng truyền đạt thông tin di truyền từ DNA đến ribosome để tổng hợp protein là:",
     "opts": ["A. RNA vận chuyển (tRNA).", "B. RNA thông tin (mRNA).", "C. RNA ribosome (rRNA).", "D. Cả A và B."], "ans": "B",
     "sol": ["**mRNA (RNA thông tin)** làm khuôn mang thông tin di truyền từ nhân (DNA) ra ribosome ở tế bào chất để tổng hợp chuỗi polypeptide. Chọn **B**."]},
    {"num": 51, "q": "Kết quả của quá trình tái bản DNA là:",
     "opts": [
         "A. từ một phân tử DNA tạo ra bốn phân tử DNA con giống hệt nhau.",
         "B. từ một phân tử DNA tạo ra hai phân tử DNA con, mỗi phân tử gồm một mạch cũ và một mạch mới.",
         "C. từ một phân tử DNA tạo ra hai phân tử DNA con, mỗi phân tử gồm hai mạch mới hoàn toàn.",
         "D. từ một phân tử DNA tạo ra hai phân tử RNA thông tin (mRNA)."
     ], "ans": "B",
     "sol": ["Theo nguyên tắc bán bảo toàn, từ 1 phân tử DNA mẹ sau 1 lần tái bản tạo ra **2 phân tử DNA con giống nhau và giống DNA mẹ, mỗi phân tử gồm 1 mạch cũ và 1 mạch mới tổng hợp**. Chọn **B**."]},
    {"num": 52, "q": "Phân tử DNA có đường kính là:",
     "opts": ["A. 10 Å.", "B. 20 Å.", "C. 30 Å.", "D. 40 Å."], "ans": "B",
     "sol": ["Chuỗi xoắn kép DNA có đường kính đều đặn là **20 Å** (tương đương 2 nm). Chọn **B**."]},
    {"num": 53, "q": "Một đoạn phân tử DNA có chức năng di truyền xác định được gọi là:",
     "opts": ["A. Gene.", "B. Ribosome.", "C. tRNA.", "D. mRNA."], "ans": "A",
     "sol": ["**Gene** là một đoạn của phân tử DNA mang thông tin quy định một sản phẩm (chức năng di truyền) xác định. Chọn **A**."]},
    {"num": 54, "q": "Phân tử RNA khác DNA ở điểm nào sau đây về cấu trúc mạch?",
     "opts": [
         "A. RNA luôn có cấu trúc xoắn kép giống DNA.",
         "B. RNA luôn có cấu trúc mạch vòng.",
         "C. RNA thường chỉ có một mạch đơn.",
         "D. RNA không chứa nhóm phosphate."
     ], "ans": "C",
     "sol": ["DNA có cấu trúc 2 mạch xoắn kép, trong khi **RNA thường chỉ có cấu trúc một mạch đơn** (polynucleotide đơn). Chọn **C**."]},
    {"num": 55, "q": "Loại base có trong phân tử RNA nhưng không có trong phân tử DNA là:",
     "opts": ["A. Adenine (A).", "B. Guanine (G).", "C. Cytosine (C).", "D. Uracil (U)."], "ans": "D",
     "sol": ["DNA gồm 4 loại base A, T, G, C; còn RNA gồm 4 loại base A, **U (Uracil)**, G, C. Chọn **D**."]},
    {"num": 56, "q": "Quá trình phiên mã ở tế bào nhân thực (tế bào có nhân) diễn ra chủ yếu ở:",
     "opts": ["A. Ribosome.", "B. trong nhân tế bào.", "C. lưới nội chất.", "D. ti thể."], "ans": "B",
     "sol": ["Ở tế bào nhân thực, DNA tập trung chủ yếu trong nhân nên quá trình phiên mã (tổng hợp RNA từ mạch khuôn DNA) diễn ra chủ yếu **trong nhân tế bào**. Chọn **B**."]},
    {"num": 57, "q": "Sản phẩm trực tiếp của quá trình phiên mã là:",
     "opts": ["A. Phân tử DNA.", "B. Amino acid.", "C. Phân tử RNA.", "D. Chuỗi polypeptide."], "ans": "C",
     "sol": ["Phiên mã là quá trình tổng hợp **phân tử RNA** (mRNA, tRNA, rRNA) dựa trên mạch khuôn của gene (DNA). Chọn **C**."]},
    {"num": 58, "q": "Dịch mã là quá trình:",
     "opts": [
         "A. tổng hợp chuỗi polypeptide.",
         "B. tái bản DNA.",
         "C. truyền đạt thông tin di truyền từ gene đến mRNA.",
         "D. duy trì thông tin di truyền qua các thế hệ."
     ], "ans": "A",
     "sol": ["Dịch mã là quá trình chuyển thông tin di truyền từ trình tự bộ ba trên mRNA thành trình tự amino acid để **tổng hợp chuỗi polypeptide (protein)**. Chọn **A**."]},
    {"num": 59, "q": "Đột biến gene là gì?",
     "opts": [
         "A. Sự thay đổi số lượng nhiễm sắc thể trong tế bào.",
         "B. Sự biến đổi trong cấu trúc của gene.",
         "C. Sự thay đổi hình dạng của tế bào.",
         "D. Sự thay đổi số lượng tế bào trong cơ thể."
     ], "ans": "B",
     "sol": ["**Đột biến gene** là những biến đổi trong cấu trúc của gene, thường liên quan đến một hoặc một số cặp nucleotide (mất, thêm, thay thế). Chọn **B**."]},
    {"num": 60, "q": "Dạng đột biến gene nào sau đây làm tăng số lượng nucleotide của gene?",
     "opts": [
         "A. Mất một cặp nucleotide.",
         "B. Thay thế một cặp nucleotide.",
         "C. Thêm một cặp nucleotide.",
         "D. Đảo vị trí các cặp nucleotide."
     ], "ans": "C",
     "sol": ["Đột biến **thêm một cặp nucleotide** làm tăng chiều dài và tăng thêm 2 nucleotide cho gene. Chọn **C**."]},
    {"num": 61, "q": "Nhiễm sắc thể là cấu trúc mang thông tin di truyền của tế bào, được cấu tạo chủ yếu từ:",
     "opts": ["A. DNA và protein.", "B. RNA và lipid.", "C. glucose và protein.", "D. DNA và tinh bột."], "ans": "A",
     "sol": ["Ở sinh vật nhân thực, nhiễm sắc thể được cấu tạo chủ yếu từ **phân tử DNA và protein (histone)**. Chọn **A**."]},
    {"num": 62, "q": "Nhiễm sắc thể có chức năng chủ yếu là:",
     "opts": [
         "A. cung cấp năng lượng cho tế bào.",
         "B. lưu giữ và truyền đạt thông tin di truyền.",
         "C. tổng hợp chất dinh dưỡng.",
         "D. bảo vệ tế bào khỏi tác động bên ngoài."
     ], "ans": "B",
     "sol": ["Nhiễm sắc thể mang các gene trên DNA nên có chức năng chủ yếu là **lưu giữ, bảo quản và truyền đạt thông tin di truyền** qua các thế hệ tế bào và cơ thể. Chọn **B**."]}
]

# ==============================================================================
# PHẦN 2: CÂU TRẮC NGHIỆM ĐÚNG – SAI (CÂU 63 -> CÂU 72)
# ==============================================================================
TF_LIST = [
    {
        "num": 63,
        "q": "Xác định tính Đúng (Đ) hoặc Sai (S) cho các phát biểu sau về chất béo, carbohydrate, protein và polymer:",
        "items": [
            ("a) Chất béo không tan trong nước nhưng tan trong dung môi hữu cơ.", "Đúng"),
            ("b) Chất béo đều ở trạng thái rắn ở nhiệt độ phòng.", "Sai"),
            ("c) Phản ứng xà phòng hóa của chất béo tạo ra acid béo và glycerol.", "Sai"),
            ("d) Chất béo có thể được sử dụng làm nhiên liệu trong công nghiệp.", "Đúng"),
            ("e) Công thức tổng quát của chất béo là (RCOO)~3~C~3~H~5~.", "Đúng"),
            ("f) Glucose bị thủy phân tạo thành saccharose.", "Sai"),
            ("g) Glucose tác dụng với dung dịch AgNO~3~/NH~3~ tạo kim loại bạc.", "Đúng"),
            ("h) Saccharose có nhiều trong mía, củ cải đường.", "Đúng"),
            ("i) Saccharose bị thủy phân thành glucose và fructose.", "Đúng"),
            ("j) Tinh bột tan tốt trong nước nguội.", "Sai"),
            ("k) Tinh bột cho phản ứng màu xanh tím với dung dịch iodine.", "Đúng"),
            ("l) Cellulose là chất rắn dạng sợi, không tan trong nước.", "Đúng"),
            ("m) Cellulose là cấu tạo chính của thành tế bào thực vật.", "Đúng"),
            ("n) Protein tan tốt trong nước lạnh.", "Sai"),
            ("o) Protein có trong thịt, trứng, sữa, đậu nành.", "Đúng"),
            ("p) Tính chất chung của protein là bền vững với nhiệt độ cao.", "Sai"),
            ("q) Tơ tằm thuộc loại tơ nhân tạo.", "Sai"),
            ("r) PE được điều chế từ ethylene.", "Đúng"),
            ("s) Amylose có cấu trúc mạch phân nhánh.", "Sai"),
            ("t) Sợi gai thuộc loại tơ tổng hợp.", "Sai")
        ],
        "sol": [
            "- **Đúng:** a, d, e, g, h, i, k, l, m, o, r.",
            "- **Sai và giải thích:** b) dầu thực vật ở trạng thái lỏng; c) xà phòng hóa tạo **muối của acid béo** và glycerol; f) glucose là đường đơn **không bị thủy phân**; j) tinh bột **không tan** trong nước nguội; n) nhiều protein không tan (tóc, móng, tơ), một số tan tạo dung dịch keo; p) protein dễ bị **đông tụ và phân hủy** ở nhiệt độ cao; q) tơ tằm là **tơ thiên nhiên**; s) amylose có mạch **không phân nhánh**; t) sợi gai là **tơ thiên nhiên** (cellulose)."
        ]
    },
    {
        "num": 64,
        "q": "Các nhận định sau là Đúng hay Sai?",
        "items": [
            ("a) Công thức cấu tạo của ethylic alcohol là CH~3~–CH~2~–OH.", "Đúng"),
            ("b) Ethylic alcohol tác dụng được với dung dịch Na có khí không màu thoát ra.", "Sai"),
            ("c) Cho Na vào ống nghiệm chứa 5 mL ethylic alcohol 65°. Số phản ứng hóa học xảy ra là 1.", "Sai"),
            ("d) Phản ứng cháy của ethylic alcohol là phản ứng tỏa nhiệt.", "Đúng")
        ],
        "sol": [
            "- **a) Đúng:** Công thức cấu tạo thu gọn của ethylic alcohol là CH~3~–CH~2~–OH.",
            "- **b) Sai:** Ethylic alcohol tác dụng với **kim loại Na** (không có “dung dịch Na”).",
            "- **c) Sai:** Trong ethylic alcohol 65° có cả C~2~H~5~OH và H~2~O nên khi cho Na vào xảy ra **2 phản ứng hóa học** (Na + H~2~O và Na + C~2~H~5~OH).",
            "- **d) Đúng:** Đốt cháy ethylic alcohol tỏa nhiều nhiệt (dùng làm nhiên liệu đèn cồn, xăng sinh học E5)."
        ]
    },
    {
        "num": 65,
        "q": "Ethylene là hóa chất cơ bản đứng hàng đầu trong ngành công nghiệp hóa dầu.",
        "items": [
            ("a) Ethylene là chất khí ở điều kiện thường, ít tan trong nước và nặng hơn không khí.", "Sai"),
            ("b) Trùng hợp ethylene thu được nhựa PE dùng để sản xuất ống dẫn nước, túi đựng, màng mỏng che phủ nông nghiệp.", "Đúng"),
            ("c) Phản ứng đặc trưng của alkene như ethylene là phản ứng cộng (với Br~2~, H~2~...), khác với phản ứng thế đặc trưng của alkane như methane.", "Đúng"),
            ("d) Khi sục khí ethylene dư qua ống nghiệm đựng dung dịch bromine, khối lượng bình đựng dung dịch bromine tăng lên đúng bằng khối lượng khí ethylene đã phản ứng.", "Đúng")
        ],
        "sol": [
            "- **a) Sai:** M~C2H4~ = 28 < 29 nên ethylene **nhẹ hơn không khí** (không phải nặng hơn).",
            "- **b) Đúng:** nCH~2~=CH~2~ → (t°, p, xt) (–CH~2~–CH~2~–)~n~ (nhựa PE).",
            "- **c) Đúng:** Alkene có liên kết đôi C=C đặc trưng bởi phản ứng cộng; alkane chỉ có liên kết đơn đặc trưng bởi phản ứng thế.",
            "- **d) Đúng:** Lượng C~2~H~4~ phản ứng bị giữ lại hoàn toàn tạo C~2~H~4~Br~2~ lỏng trong bình nên Δm~bình tăng~ = m~C2H4 phản ứng~."
        ]
    },
    {
        "num": 66,
        "q": "Một tia sáng truyền từ nước sang không khí. Biết chiết suất của nước lớn hơn chiết suất của không khí. Xét tính đúng hoặc sai của các phát biểu sau:",
        "items": [
            ("a) Phản xạ toàn phần là hiện tượng toàn bộ tia sáng tới bị phản xạ trở lại môi trường cũ tại mặt phân cách giữa hai môi trường.", "Đúng"),
            ("b) Khi tia sáng truyền từ nước sang không khí với góc tới nhỏ hơn góc giới hạn thì xảy ra hiện tượng phản xạ toàn phần.", "Sai"),
            ("c) Khi góc tới bằng góc giới hạn phản xạ toàn phần, tia khúc xạ đi sát mặt phân cách giữa hai môi trường.", "Đúng"),
            ("d) Khi góc tới lớn hơn góc giới hạn phản xạ toàn phần, tia sáng bị phản xạ toàn phần trở lại môi trường nước.", "Đúng")
        ],
        "sol": [
            "- **a) Đúng:** Định nghĩa chuẩn của hiện tượng phản xạ toàn phần.",
            "- **b) Sai:** Phản xạ toàn phần chỉ xảy ra khi góc tới **lớn hơn hoặc bằng** góc tới hạn (i ≥ i~th~).",
            "- **c) Đúng:** Tại i = i~th~, góc khúc xạ r = 90° nên tia khúc xạ đi là là sát mặt phân cách.",
            "- **d) Đúng:** Khi i > i~th~, không còn tia khúc xạ, toàn bộ tia sáng bị phản xạ trở lại môi trường nước."
        ]
    },
    {
        "num": 67,
        "q": "Xét tính đúng hoặc sai của các phát biểu sau về thấu kính và hiện tượng khúc xạ ánh sáng:",
        "items": [
            ("a) Đặt vật sáng AB dạng mũi tên trước thấu kính hội tụ sao cho khoảng cách từ vật đến thấu kính nhỏ hơn tiêu cự (OA < OF), thấu kính sẽ cho ảnh thật.", "Sai"),
            ("b) Khi tia sáng truyền từ môi trường không khí sang môi trường nước, góc tới nhỏ hơn góc khúc xạ.", "Sai"),
            ("c) Một chùm tia sáng song song, đơn sắc truyền qua lăng kính thủy tinh trong không khí sẽ tạo ra chùm tia ló đơn sắc và bị lệch về phía đáy của lăng kính.", "Đúng"),
            ("d) Một tia sáng truyền từ không khí vào thủy tinh với góc tới 30°. Biết chiết suất của thủy tinh là 1,53. Góc khúc xạ của tia sáng xấp xỉ 19°.", "Đúng")
        ],
        "sol": [
            "- **a) Sai:** Khi OA < OF (d < f), thấu kính hội tụ cho **ảnh ảo**, cùng chiều, lớn hơn vật.",
            "- **b) Sai:** Từ không khí vào nước (n~1~ < n~2~) thì **góc tới lớn hơn góc khúc xạ** (i > r).",
            "- **c) Đúng:** Ánh sáng đơn sắc không bị tán sắc qua lăng kính mà chỉ bị khúc xạ lệch về phía đáy lăng kính.",
            "- **d) Đúng:** sin r = sin 30° / 1,53 = 0,5 / 1,53 ≈ 0,3268 ⇒ **r ≈ 19,07° ≈ 19°**."
        ]
    },
    {
        "num": 68, "single_tf": True, "ans": "Đúng",
        "q": "Phân tử DNA có cấu trúc xoắn kép, gồm hai mạch polynucleotide xoắn quanh một trục.",
        "sol": ["**Đúng.** Đây là đặc điểm cấu trúc không gian đặc trưng (mô hình Watson – Crick) của phân tử DNA."]
    },
    {
        "num": 69, "single_tf": True, "ans": "Sai",
        "q": "Hai mạch của DNA được liên kết với nhau theo nguyên tắc bổ sung (A–U, G–C).",
        "sol": ["**Sai.** Trong phân tử DNA không có U; hai mạch liên kết bổ sung theo nguyên tắc **A–T và G–C**."]
    },
    {
        "num": 70, "single_tf": True, "ans": "Đúng",
        "q": "Cấu trúc xoắn kép của DNA được ổn định nhờ liên kết hydrogen giữa các base nitơ trên hai mạch.",
        "sol": ["**Đúng.** Số lượng lớn các liên kết hydrogen (A=T có 2 liên kết, G≡C có 3 liên kết) giúp cấu trúc xoắn kép DNA bền vững mà vẫn dễ tách mạch khi tái bản/phiên mã."]
    },
    {
        "num": 71, "single_tf": True, "ans": "Sai",
        "q": "Trong một phân tử DNA, số lượng A luôn bằng số lượng C và số lượng G luôn bằng số lượng T.",
        "sol": ["**Sai.** Theo nguyên tắc bổ sung A–T, G–C thì trong DNA mạch kép luôn có **A = T và G = C**."]
    },
    {
        "num": 72, "single_tf": True, "ans": "Đúng",
        "q": "Các đơn phân cấu tạo DNA có 4 loại base nitơ là A, T, G, C.",
        "sol": ["**Đúng.** Bốn loại đơn phân nucleotide của DNA tương ứng với 4 loại base nitơ: Adenine (A), Thymine (T), Guanine (G), Cytosine (C)."]
    }
]

# ==============================================================================
# PHẦN 3: CÂU TRẮC NGHIỆM TRẢ LỜI NGẮN (CÂU 73 -> CÂU 83)
# ==============================================================================
SHORT_LIST = [
    {"num": 73, "q": "Số nguyên tử hydrogen có trong 1 phân tử glycerol là bao nhiêu?", "ans": "8",
     "sol": ["Công thức phân tử của glycerol là C~3~H~5~(OH)~3~ hay **C~3~H~8~O~3~** ⇒ có **8** nguyên tử hydrogen."]},
    {"num": 74, "q": "Cho CuO, Mg, NaCl, CaCO~3~, Cu. Số chất tác dụng được với acetic acid là bao nhiêu?", "ans": "3",
     "sol": ["Có **3** chất phản ứng được với acetic acid (CH~3~COOH) là: **CuO, Mg, CaCO~3~** (NaCl và Cu không phản ứng)."]},
    {"num": 75, "q": "Thực hiện phản ứng tráng gương 36 gam dung dịch glucose 10% trong dung dịch AgNO~3~/NH~3~ dư với hiệu suất 40%. Sau phản ứng khối lượng Ag thu được là bao nhiêu gam?", "ans": "1,728",
     "sol": [
         "Khối lượng glucose: m~glucose~ = 36 × 10% = 3,6 g ⇒ n~glucose~ = 3,6 / 180 = 0,02 mol.",
         "C~6~H~12~O~6~ → 2Ag ⇒ n~Ag(LT)~ = 2 × 0,02 = 0,04 mol.",
         "Với hiệu suất H = 40%: n~Ag(TT)~ = 0,04 × 40% = 0,016 mol ⇒ m~Ag~ = 0,016 × 108 = **1,728** (g)."
     ]},
    {"num": 76, "q": "Cho các chất: cellulose, glucose, tinh bột, glycerol, chất béo, saccharose, protein. Có bao nhiêu chất tham gia phản ứng thủy phân?", "ans": "5",
     "sol": ["Có **5** chất tham gia phản ứng thủy phân là: **cellulose, tinh bột, chất béo, saccharose, protein** (glucose và glycerol không bị thủy phân)."]},
    {"num": 77, "q": "Chiếu một chùm ánh sáng trắng qua lăng kính. Xét các phát biểu sau:\n(1) Ánh sáng trắng bị phân tách thành nhiều chùm sáng màu khác nhau.\n(2) Ánh sáng tím bị lệch nhiều hơn ánh sáng đỏ khi đi qua lăng kính.\n(3) Ánh sáng đỏ bị lệch nhiều hơn ánh sáng tím khi đi qua lăng kính.\n(4) Hiện tượng ánh sáng trắng bị phân tách thành các ánh sáng màu gọi là hiện tượng tán sắc ánh sáng.\nCó bao nhiêu phát biểu đúng?", "ans": "3",
     "sol": ["Các phát biểu đúng là **(1), (2), (4)**; phát biểu (3) sai (tia đỏ lệch ít nhất, tia tím lệch nhiều nhất). Vậy có **3** phát biểu đúng."]},
    {"num": 78, "q": "Chiếu một tia sáng đơn sắc từ không khí tới mặt nước với góc tới 60°, tia khúc xạ đi vào trong nước với góc khúc xạ là r. Biết chiết suất của không khí và của nước đối với ánh sáng đơn sắc này lần lượt là 1 và 4/3. Tính số đo của góc khúc xạ r.", "ans": "40,5°",
     "sol": ["Áp dụng định luật khúc xạ: 1 × sin 60° = (4/3) × sin r ⇒ sin r = (3√3) / 8 ≈ 0,6495 ⇒ **r ≈ 40,5°** (hay 40°30')."]},
    {"num": 79, "q": "Tính chiết suất của môi trường thứ (2). Biết tia sáng truyền từ không khí với góc tới là i = 60° thì góc khúc xạ trong môi trường thứ 2 là r = 30°. Tính tỉ số chiết suất của môi trường (2) so với môi trường (1)?", "ans": "1,73",
     "sol": ["Chiết suất tỉ đối n~2~ / n~1~ = sin i / sin r = sin 60° / sin 30° = (√3/2) / (1/2) = √3 ≈ **1,73**. Vì môi trường (1) là không khí (n~1~ = 1) nên n~2~ = √3 ≈ **1,73**."]},
    {"num": 80, "q": "Nếu tốc độ ánh sáng trong chân không là 300 000 km/s và tốc độ ánh sáng trong một môi trường là 200 000 km/s, chiết suất của môi trường đó là bao nhiêu?", "ans": "1,5",
     "sol": ["Chiết suất của môi trường: n = c / v = 300 000 / 200 000 = **1,5**."]},
    {"num": 81, "q": "Tia sáng truyền từ không khí vào thủy tinh với góc tới 60°, góc khúc xạ 30°. Tính chiết suất của thủy tinh.", "ans": "1,73",
     "sol": ["Chiết suất của thủy tinh: n = sin i / sin r = sin 60° / sin 30° = √3 ≈ **1,73**."]},
    {"num": 82, "q": "Tính góc tới hạn khi ánh sáng truyền từ môi trường có chiết suất 1,50 ra không khí.", "ans": "41,81°",
     "sol": ["sin i~th~ = n~2~ / n~1~ = 1 / 1,50 = 2/3 ≈ 0,6667 ⇒ **i~th~ ≈ 41,81°** (hay 41°49')."]},
    {"num": 83, "q": "a) Công thức chung của carbohydrate thường được viết dưới dạng C~n~(H~2~O)~m~. Trong phân tử glucose, giá trị của n bằng bao nhiêu?\nb) Cho các nhận định sau về carbohydrate:\n(1) Glucose là chất dinh dưỡng quan trọng cung cấp năng lượng cho người và động vật;\n(2) Saccharose là nguyên liệu quan trọng trong công nghiệp thực phẩm và dược phẩm;\n(3) Glucose có nhiều trong quả chín nên còn gọi là đường nho;\n(4) Saccharose không tan trong nước ở nhiệt độ thường.\nCó bao nhiêu nhận định đúng?\nc) Trong các nguồn thực phẩm sau: (1) Nước mía tươi, (2) Quả nho chín, (3) Mật ong rừng, (4) Đường thốt nốt. Có bao nhiêu thực phẩm chứa hàm lượng cao đường đôi saccharose?\nd) Một cốc trà sữa size L chứa khoảng 55 gam đường saccharose. Nếu một bạn học sinh sử dụng 1 cốc trà sữa này mỗi ngày (trong khi mức khuyến nghị tối đa cho lứa tuổi thiếu niên là 25 gam/ngày) thì lượng đường nạp vào gấp bao nhiêu lần mức khuyến nghị?",
     "ans": "a) 6 | b) 3 | c) 2 | d) 2,2",
     "sol": [
         "- **a)** Glucose có CTPT C~6~H~12~O~6~ = C~6~(H~2~O)~6~ ⇒ **n = 6**.",
         "- **b)** Các nhận định đúng là (1), (2), (3); nhận định (4) sai vì saccharose tan rất tốt trong nước ⇒ có **3** nhận định đúng.",
         "- **c)** Thực phẩm giàu saccharose gồm **(1) Nước mía tươi** và **(4) Đường thốt nốt** (nho chín giàu glucose; mật ong giàu fructose và glucose) ⇒ có **2** thực phẩm.",
         "- **d)** Tỉ số lượng đường nạp vào so với mức khuyến nghị: 55 / 25 = **2,2 lần**."
     ]}
]

# ==============================================================================
# PHẦN 4: TỰ LUẬN (CÂU 84 -> CÂU 102)
# ==============================================================================
ESSAY_LIST = [
    {
        "num": 84,
        "q": "Thực hiện dãy chuyển hóa sau:\nTinh bột → (1) Glucose → (2) Ethylic Alcohol → (3) Acetic Acid → (4) Ethyl Acetate",
        "lines": 6,
        "sol": [
            "(1) (C~6~H~10~O~5~)~n~ + nH~2~O → (acid hoặc enzyme, t°) nC~6~H~12~O~6~",
            "(2) C~6~H~12~O~6~ → (enzyme, 30 – 35 °C) 2C~2~H~5~OH + 2CO~2~↑",
            "(3) C~2~H~5~OH + O~2~ → (men giấm) CH~3~COOH + H~2~O",
            "(4) CH~3~COOH + C~2~H~5~OH ⇌ (H~2~SO~4~ đặc, t°) CH~3~COOC~2~H~5~ + H~2~O"
        ]
    },
    {
        "num": 85,
        "q": "Lên men 200 g dung dịch glucose 36% thu được 32 gam ethylic alcohol. Tính hiệu suất quá trình lên men.",
        "lines": 6,
        "sol": [
            "- Khối lượng glucose ban đầu: m~glucose~ = 200 × 36% = 72 g ⇒ n~glucose~ = 72 / 180 = 0,4 mol.",
            "- PTHH: C~6~H~12~O~6~ → (enzyme) 2C~2~H~5~OH + 2CO~2~↑.",
            "- Số mol C~2~H~5~OH thu được theo lí thuyết: n~C2H5OH(LT)~ = 2 × 0,4 = 0,8 mol ⇒ m~C2H5OH(LT)~ = 0,8 × 46 = 36,8 g.",
            "- Hiệu suất quá trình lên men: H = (m~TT~ / m~LT~) × 100% = (32 / 36,8) × 100% ≈ **86,96%**."
        ]
    },
    {
        "num": 86,
        "q": "Trong quá trình nấu canh cua, thấy xuất hiện các tảng “gạch cua” nổi lên. Giải thích hiện tượng trên.",
        "lines": 4,
        "sol": [
            "- Trong nước lọc từ thịt cua giã nhuyễn có chứa rất nhiều **protein hòa tan** tạo thành dung dịch keo.",
            "- Khi đun nóng (nhiệt độ cao), các phân tử protein bị **đông tụ** lại kết dính với nhau thành từng mảng xốp (tảng “gạch cua” / riêu cua) nhẹ hơn nước nên nổi lên trên mặt nồi canh."
        ]
    },
    {
        "num": 87,
        "q": "Khối lượng của tinh bột cần dùng trong quá trình lên men để tạo thành 5 lít ethylic alcohol 46° là bao nhiêu? (Biết hiệu suất của cả quá trình là 72% và khối lượng riêng của ethylic alcohol nguyên chất là 0,8 g/mL).",
        "lines": 6,
        "sol": [
            "- Đổi 5 lít = 5000 mL. Thể tích C~2~H~5~OH nguyên chất: V = 5000 × (46 / 100) = 2300 mL.",
            "- Khối lượng C~2~H~5~OH nguyên chất: m~C2H5OH~ = V × D = 2300 × 0,8 = 1840 g ⇒ n~C2H5OH~ = 1840 / 46 = 40 mol.",
            "- Sơ đồ phản ứng: (C~6~H~10~O~5~)~n~ → nC~6~H~12~O~6~ → 2nC~2~H~5~OH (cứ 1 mol mắt xích tinh bột M = 162 tạo 2 mol C~2~H~5~OH).",
            "- Số mol mắt xích tinh bột theo lí thuyết: n~TB(LT)~ = 40 / 2 = 20 mol ⇒ m~TB(LT)~ = 20 × 162 = 3240 g = 3,24 kg.",
            "- Với hiệu suất cả quá trình H = 72%, khối lượng tinh bột thực tế cần dùng là: m~TB~ = 3,24 / 72% = **4,5 kg** (4500 g)."
        ]
    },
    {
        "num": 88,
        "q": "a) Có bao nhiêu mL ethylic alcohol trong 50 mL dung dịch ethylic alcohol 30°?\nb) Nêu tác hại của việc lạm dụng rượu bia và đồ uống có cồn?",
        "lines": 6,
        "sol": [
            "**a)** Thể tích ethylic alcohol nguyên chất: V = 50 × (30 / 100) = **15 mL**.",
            "**b) Tác hại của việc lạm dụng rượu bia và đồ uống có cồn:**",
            "- Gây tổn thương nặng hệ thần kinh trung ương (suy giảm trí nhớ, mất kiểm soát hành vi, ảo giác), hệ tiêu hóa và gan (viêm loét dạ dày, gan nhiễm mỡ, xơ gan, ung thư gan), tăng nguy cơ bệnh tim mạch và huyết áp.",
            "- Làm giảm phản xạ, là nguyên nhân hàng đầu gây tai nạn giao thông, bạo lực gia đình và mất trật tự an toàn xã hội; ảnh hưởng đặc biệt xấu tới sự phát triển não bộ và thể chất của thanh thiếu niên."
        ]
    },
    {
        "num": 89,
        "q": "a) Trong các hợp chất gồm ethylic alcohol, acetic acid, glucose, saccharose, tinh bột và cellulose, có bao nhiêu chất thuộc loại carbohydrate?\nb) Thủy phân hoàn toàn một mẫu 10 g bột gạo trong môi trường acid sẽ thu được bao nhiêu gam glucose? Giả thiết trong bột gạo chứa 80% tinh bột và hiệu suất quá trình thủy phân đạt đến 90%.",
        "lines": 6,
        "sol": [
            "**a)** Có **4** chất thuộc loại carbohydrate là: **glucose, saccharose, tinh bột và cellulose**.",
            "**b)** Khối lượng tinh bột trong 10 g bột gạo: m~TB~ = 10 × 80% = 8 g.",
            "- PTHH: (C~6~H~10~O~5~)~n~ + nH~2~O → (acid, t°) nC~6~H~12~O~6~ (162 g tinh bột tạo 180 g glucose).",
            "- Khối lượng glucose thu được với hiệu suất 90%: m~glucose~ = 8 × (180 / 162) × 90% = **8 gam**."
        ]
    },
    {
        "num": 90,
        "q": "Nhiên liệu hóa thạch (gas, xăng, dầu hỏa, than đá...) đóng vai trò thiết yếu trong đời sống và sản xuất, nhưng việc sử dụng thiếu kiểm soát có thể gây cháy nổ và ô nhiễm môi trường.\na) Đề xuất 2 biện pháp cụ thể nhằm sử dụng khí gas (LPG) an toàn và tiết kiệm trong đun nấu hằng ngày tại gia đình.\nb) Tại sao không nên đốt than tổ ong trong phòng kín để sưởi ấm vào mùa đông? Hãy đề xuất giải pháp thay thế thân thiện với môi trường.",
        "lines": 7,
        "sol": [
            "**a) Hai biện pháp sử dụng khí gas an toàn và tiết kiệm:**",
            "1. Khóa van bình gas ngay sau khi đun nấu; kiểm tra định kì dây dẫn, van điều áp, đặt bình gas nơi thoáng khí xa nguồn lửa/ổ điện.",
            "2. Điều chỉnh ngọn lửa vừa đáy nồi (màu xanh), đậy vung khi đun và vệ sinh đầu đốt thường xuyên để gas cháy hoàn toàn, tiết kiệm nhiên liệu.",
            "**b) Lí do không đốt than tổ ong trong phòng kín & giải pháp thay thế:**",
            "- Trong phòng kín thiếu O~2~, than cháy không hoàn toàn sinh ra lượng lớn khí **carbon monoxide (CO)** không màu, không mùi nhưng cực độc, gây ngạt thở, hôn mê và tử vong rất nhanh (kèm khí CO~2~, SO~2~ gây ô nhiễm).",
            "- **Giải pháp thay thế thân thiện môi trường:** Mặc ấm, đóng kín cửa tránh gió lùa, sử dụng **điều hòa hai chiều hoặc máy sưởi điện an toàn** dùng điện năng (ưu tiên kết hợp năng lượng tái tạo như điện mặt trời áp mái)."
        ]
    },
    {
        "num": 91,
        "q": "**Thấu kính hội tụ.** Vật sáng AB cao 4 cm, đặt vuông góc trục chính, A nằm trên trục chính, cách quang tâm O là 18 cm. Tiêu cự 12 cm.\na) Dựng ảnh A'B', nêu tính chất ảnh.\nb) Dùng tam giác đồng dạng tính OA' và A'B'.",
        "lines": 7,
        "sol_img": "tl_cau91_tkht.png",
        "sol_img_w": 10.2,
        "sol": [
            "**a) Dựng ảnh và tính chất ảnh:** Vì f < d < 2f (12 < 18 < 24) nên ảnh A'B' là **ảnh thật, ngược chiều và lớn hơn vật**.",
            "__SOL_IMG__",
            "**b) Tính OA' và A'B' bằng tam giác đồng dạng:**",
            "- ΔOAB ∽ ΔOA'B' ⇒ A'B' / AB = OA' / OA = d' / 18   (1).",
            "- ΔF'OI ∽ ΔF'A'B' (với OI = AB) ⇒ A'B' / AB = F'A' / F'O = (d' - 12) / 12   (2).",
            "- Từ (1) và (2): d' / 18 = (d' - 12) / 12 ⇒ 12.d' = 18.d' - 216 ⇒ 6.d' = 216 ⇒ **OA' = d' = 36 cm**.",
            "- Chiều cao ảnh: **A'B' = AB × (OA' / OA) = 4 × (36 / 18) = 8 cm**."
        ]
    },
    {
        "num": 92,
        "q": "**Thấu kính phân kì.** Vật sáng AB cao 6 cm, đặt vuông góc trục chính, A nằm trên trục chính, cách quang tâm O là 30 cm. Tiêu cự 15 cm.\na) Dựng ảnh A'B', nêu tính chất ảnh.\nb) Dùng tam giác đồng dạng tính OA' và A'B'.",
        "lines": 7,
        "sol_img": "tl_cau92_tkpk.png",
        "sol_img_w": 8.2,
        "sol": [
            "**a) Dựng ảnh và tính chất ảnh:** Ảnh A'B' qua thấu kính phân kì là **ảnh ảo, cùng chiều và nhỏ hơn vật**.",
            "__SOL_IMG__",
            "**b) Tính OA' và A'B' bằng tam giác đồng dạng:**",
            "- ΔOAB ∽ ΔOA'B' ⇒ A'B' / AB = OA' / OA = d' / 30   (1).",
            "- ΔFOI ∽ ΔFA'B' (với OI = AB) ⇒ A'B' / AB = FA' / FO = (15 - d') / 15   (2).",
            "- Từ (1) và (2): d' / 30 = (15 - d') / 15 ⇒ d' = 30 - 2.d' ⇒ 3.d' = 30 ⇒ **OA' = d' = 10 cm**.",
            "- Chiều cao ảnh: **A'B' = AB × (OA' / OA) = 6 × (10 / 30) = 2 cm**."
        ]
    },
    {
        "num": 93,
        "q": "**Dựng lại thấu kính.** Cho vật AB và ảnh A'B' như hình vẽ bên dưới. Xác định loại thấu kính; dựng vị trí thấu kính, hai tiêu điểm chính và nêu các bước dựng.",
        "img": "cau93_de_dung_tk.png",
        "img_w": 7.6,
        "lines": 7,
        "sol_img": "tl_cau93_giai_dung_tk.png",
        "sol_img_w": 9.0,
        "sol": [
            "- **Loại thấu kính:** Vì ảnh A'B' là ảnh ảo, **cùng chiều và lớn hơn vật AB** nên đây là **thấu kính hội tụ**.",
            "- **Các bước dựng:**",
            "  + Bước 1: Nối B' với B kéo dài cắt trục chính A'A tại **quang tâm O**.",
            "  + Bước 2: Qua O dựng đường thẳng vuông góc với trục chính, vẽ kí hiệu thấu kính hội tụ.",
            "  + Bước 3: Từ B vẽ tia tới BI song song trục chính cắt thấu kính tại I; nối B' với I kéo dài cắt trục chính tại **tiêu điểm ảnh chính F'**.",
            "  + Bước 4: Lấy điểm **F** đối xứng với F' qua O (OF = OF').",
            "__SOL_IMG__"
        ]
    },
    {
        "num": 94,
        "q": "Một vật có khối lượng 500 gam đang ở độ cao 30 m so với mặt đất. Chọn mốc thế năng ở mặt đất. Tính thế năng của vật ở độ cao 30 m.",
        "lines": 4,
        "sol": [
            "- Đổi khối lượng: m = 500 g = 0,5 kg ⇒ Trọng lượng vật: P = 10.m = 10 × 0,5 = 5 N.",
            "- Thế năng trọng trường của vật: **W~t~ = P.h = 5 × 30 = 150 J**."
        ]
    },
    {
        "num": 95,
        "q": "Một thang máy có trọng lượng 10 000 N được kéo đều lên tầng 5 cao 20 m mất thời gian 1 phút 20 giây. Công suất của động cơ thang máy bằng bao nhiêu?",
        "lines": 5,
        "sol": [
            "- Đổi thời gian: t = 1 phút 20 giây = 60 + 20 = 80 s.",
            "- Công của động cơ kéo thang máy: A = P.h = 10 000 × 20 = 200 000 J.",
            "- Công suất của động cơ: **P = A / t = 200 000 / 80 = 2500 W (2,5 kW)**."
        ]
    },
    {
        "num": 96,
        "q": "Tia sáng truyền từ không khí với góc tới là i = 45° thì góc khúc xạ trong nước là bao nhiêu? Biết chiết suất của nước là 1,33.",
        "lines": 4,
        "sol": [
            "- Áp dụng định luật khúc xạ ánh sáng: n~1~.sin i = n~2~.sin r ⇒ 1 × sin 45° = 1,33 × sin r.",
            "- Suy ra: sin r = (√2 / 2) / 1,33 ≈ 0,5317 ⇒ **r ≈ 32,1°** (hay 32°7')."
        ]
    },
    {
        "num": 97,
        "q": "Biết chiết suất của thủy tinh là 1,5; của nước là 4/3. Góc tới hạn phản xạ toàn phần khi ánh sáng truyền từ thủy tinh sang nước là bao nhiêu?",
        "lines": 4,
        "sol": [
            "- Vì ánh sáng truyền từ thủy tinh (n~1~ = 1,5) sang nước (n~2~ = 4/3 < n~1~):",
            "- sin i~th~ = n~2~ / n~1~ = (4/3) / 1,5 = 8/9 ≈ 0,8889 ⇒ **i~th~ ≈ 62,73°** (hay 62°44')."
        ]
    },
    {
        "num": 98,
        "q": "Đặt vật sáng AB vuông góc với trục chính của thấu kính hội tụ có tiêu cự f = 24 cm. Điểm A nằm trên trục chính. Hãy dựng ảnh A'B' của AB và nhận xét đặc điểm của ảnh trong hai trường hợp:\na) Đặt vật cách thấu kính một khoảng OA = d = 36 cm.\nb) Đặt vật cách thấu kính một khoảng OA = d = 12 cm.",
        "lines": 7,
        "sol_img": "tl_cau98_tkht_ab.png",
        "sol_img_w": 13.5,
        "sol": [
            "**a) Trường hợp OA = d = 36 cm (f < d < 2f vì 24 < 36 < 48):**",
            "- Ảnh A'B' là **ảnh thật, ngược chiều, lớn hơn vật** (nằm bên kia thấu kính, tính thêm: d' = 72 cm, cao gấp 2 lần vật).",
            "**b) Trường hợp OA = d = 12 cm (d < f vì 12 < 24):**",
            "- Ảnh A'B' là **ảnh ảo, cùng chiều, lớn hơn vật** (nằm cùng phía với vật, tính thêm: d' = 24 cm, cao gấp 2 lần vật).",
            "__SOL_IMG__"
        ]
    },
    {
        "num": 99,
        "q": "Cho vật AB đặt vuông góc với trục chính của thấu kính phân kì có tiêu cự 15 cm, điểm A nằm trên trục chính và cách quang tâm O một khoảng 30 cm.\na) Hãy dựng ảnh A'B' của AB qua thấu kính đã cho.\nb) Nêu đặc điểm của ảnh trong trường hợp trên.",
        "lines": 6,
        "sol_img": "tl_cau92_tkpk.png",
        "sol_img_w": 8.2,
        "sol": [
            "**a) Dựng ảnh A'B' qua thấu kính phân kì (f = 15 cm, d = 30 cm):**",
            "- Tia tới BI // trục chính cho tia ló có đường kéo dài đi qua tiêu điểm F; tia tới BO qua quang tâm truyền thẳng. Giao điểm của tia ló BO và đường kéo dài tia ló qua F là ảnh ảo B'; hạ vuông góc xuống trục chính được A'.",
            "__SOL_IMG__",
            "**b) Đặc điểm của ảnh:** Ảnh A'B' là **ảnh ảo, cùng chiều, nhỏ hơn vật**, nằm cùng phía với vật trong khoảng tiêu cự (cách thấu kính d' = 10 cm, cao bằng 1/3 vật)."
        ]
    },
    {
        "num": 100,
        "q": "Một phân tử DNA có 1000 nucleotide, trong đó nucleotide loại A chiếm 20% tổng số nucleotide. Hãy xác định số lượng từng loại nucleotide còn lại trong phân tử DNA.",
        "lines": 5,
        "sol": [
            "- Số nucleotide loại A: A = 20% × 1000 = **200 nucleotide**.",
            "- Theo nguyên tắc bổ sung (A = T, G = C và A + T + G + C = N):",
            "  + **T = A = 200 nucleotide**.",
            "  + **G = C = (1000 - 200 × 2) / 2 = 300 nucleotide**."
        ]
    },
    {
        "num": 101,
        "q": "Một đoạn DNA có mạch khuôn với trình tự nucleotide: ...A – T – G – C – C – A...\na) Xác định trình tự nucleotide trên mạch bổ sung của DNA.\nb) Xác định trình tự nucleotide trên phân tử mRNA được tổng hợp từ mạch khuôn trên.",
        "lines": 4,
        "sol": [
            "- Mạch khuôn DNA:     ...A – T – G – C – C – A...",
            "**a) Mạch bổ sung DNA (A–T, G–C):**   **...T – A – C – G – G – T...**",
            "**b) Phân tử mRNA (A–U, T–A, G–C, C–G):**   **...U – A – C – G – G – U...**"
        ]
    },
    {
        "num": 102,
        "q": "Trong quá trình nghiên cứu một gene, người ta xác định được phân tử mRNA có trình tự nucleotide như sau: ...U – A – C – G – U – A...\na) Hãy xác định trình tự nucleotide của mạch DNA khuôn đã tổng hợp nên phân tử mRNA trên.\nb) Xác định trình tự nucleotide của mạch DNA còn lại.",
        "lines": 4,
        "sol": [
            "- Phân tử mRNA:       ...U – A – C – G – U – A...",
            "**a) Mạch DNA khuôn (U→A, A→T, C→G, G→C):**   **...A – T – G – C – A – T...**",
            "**b) Mạch DNA còn lại (bổ sung mạch khuôn):**   **...T – A – C – G – T – A...**"
        ]
    }
]
