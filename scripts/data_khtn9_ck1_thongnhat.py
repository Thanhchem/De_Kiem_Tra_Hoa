# -*- coding: utf-8 -*-
"""
DỮ LIỆU TRỌN BỘ HƯỚNG DẪN ÔN TẬP CUỐI HỌC KỲ I – MÔN: KHOA HỌC TỰ NHIÊN – LỚP 9
TRƯỜNG THCS THỐNG NHẤT – TỔ: KHOA HỌC TỰ NHIÊN – NĂM HỌC: 2026 – 2027

Bao gồm đầy đủ 3 Chủ đề:
1. CHỦ ĐỀ "CHẤT VÀ SỰ BIẾN ĐỔI CHẤT" (Hóa học):
   - A. Kiến thức trọng tâm (Chương VI Bài 18–21, Chương VII Bài 22–23)
   - B. Bài tập tham khảo: 11 TNKQ (Câu 1–11), 2 Đúng/Sai (Câu 12–13), 3 Trả lời ngắn (Câu 14–16), 4 Tự luận (Câu 1–4)
2. CHỦ ĐỀ "NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI" (Vật lí):
   - A. Kiến thức trọng tâm (Bài 2–8, Bài 16–17 + II. Trọng tâm)
   - B. Bài tập tham khảo: 6 TNKQ (Câu 1–6), 3 Đúng/Sai (Câu 7–9), 9 Trả lời ngắn (Câu 10–18), 5 Tự luận (Câu 1–5)
3. CHỦ ĐỀ "VẬT SỐNG" (Sinh học):
   - A. Kiến thức trọng tâm (Bài 36–41, kèm đáp án điền chỗ trống cho Bản Đáp án)
   - B. Bài tập tham khảo: 11 TNKQ (Câu 1–11), 4 Đúng/Sai (Câu 12–15), 3 Trả lời ngắn (Câu 16–18), 5 Tự luận (Câu 1–5)

Quy ước định dạng inline:
  **text** : in đậm
  _text_   : in nghiêng
  ~text~   : chỉ số dưới (subscript)
  ^text^   : chỉ số trên (superscript)
"""

IMG_DIR = r"c:\Antigravity_Thanh\San_Pham\images_khtn9_ck1_thongnhat"
IMG_CENTRAL_DOGMA = IMG_DIR + r"\so_do_truyen_dat_ttdt.png"
IMG_THREE_RNAS = IMG_DIR + r"\ba_loai_rna.png"
IMG_CODON_POLY = IMG_DIR + r"\ma_di_truyen_polypeptide.png"

# ==============================================================================
# CHỦ ĐỀ 1: CHẤT VÀ SỰ BIẾN ĐỔI CHẤT (HÓA HỌC)
# ==============================================================================

HOA_THEORY = [
    "**Chương VI: Kim loại. Sự khác nhau cơ bản giữa phi kim và kim loại.**",
    "**Bài 18 đến bài 21.**",
    "– Trình bày được tính chất vật lí và tính chất hoá học cơ bản của kim loại.",
    "– Nắm vững ý nghĩa dãy hoạt động hoá học (K, Na, Ca, Mg, Al, Zn, Fe, Pb, H, Cu, Ag, Au).",
    "– Nêu được phương pháp tách kim loại theo mức độ hoạt động hoá học của chúng.",
    "– Nêu được thành phần, tính chất đặc trưng của một số hợp kim: gang, thép, inox, duralumin.",
    "– Nêu được ứng dụng của một số đơn chất phi kim thiết thực trong cuộc sống (than, lưu huỳnh, khí chlorine...).",
    "– Chỉ ra được sự khác nhau cơ bản về một số tính chất giữa phi kim và kim loại: Khả năng dẫn điện, nhiệt độ nóng chảy, nhiệt độ sôi, khối lượng riêng; khả năng tạo ion dương, ion âm; phản ứng với oxygen tạo oxide acid, oxide base.",
    "**Chương VII: Giới thiệu về hợp chất hữu cơ. Hydrocarbon và nguồn nhiên liệu:**",
    "**Bài 22 và bài 23**",
    "– Nêu được khái niệm hợp chất hữu cơ, hoá học hữu cơ.",
    "– Phân biệt được chất vô cơ hay hữu cơ theo công thức phân tử.",
    "– Phân loại chất hữu cơ theo 2 loại Hydrocarbon và dẫn xuất Hydrocarbon.",
    "– Nêu được khái niệm công thức phân tử, công thức cấu tạo.",
    "– Hiểu được đặc điểm cấu tạo hợp chất hữu cơ, viết các công thức cấu tạo dạng thu gọn của một số hợp chất (như C~2~H~6~, C~3~H~8~, C~4~H~10~, C~5~H~12~, C~2~H~6~O, C~3~H~6~, C~4~H~8~).",
    "– Hiểu được khái niệm – đặc điểm cấu tạo phân tử Alkane. Tính chất hóa học và ứng dụng của chúng.",
    "  + **Alkane là những hợp chất hydrocarbon, cấu tạo mạch hở, phân tử chỉ chứa liên kết đơn.** Công thức dạng chung C~n~H~2n+2~ (n ≥ 1).",
    "– Viết được công thức phân tử, công thức cấu tạo và gọi tên một số alkane từ C1 đến C5.",
    "– Viết được phương trình hoá học phản ứng đốt cháy một số hợp chất alkane (như methane, ethane, propane, butane).",
    "– Trình bày được ứng dụng làm nhiên liệu của alkane trong thực tiễn. Tính toán được nhiệt lượng toả ra khi đốt cháy một lượng hợp chất alkane ứng dụng nhiều trong thực tiễn (như khí methane, propane, butane,...).",
]

HOA_MCQ = [
    {
        "num": 1,
        "q": "Tính chất vật lí chung của kim loại.",
        "opts": [
            "A. Tính dẻo, tính nhiễm từ, tính ánh kim.",
            "B. Tính dẫn điện, dẫn nhiệt tốt, nhiệt độ nóng chảy cao.",
            "C. Tính dẻo, tính ánh kim, tính dẫn điện, dẫn nhiệt.",
            "D. Tính ánh kim, tính cứng, tính dẫn điện, dẫn nhiệt.",
        ],
        "ans": "C",
        "sol": [
            "Kim loại có 4 tính chất vật lí chung là: **tính dẻo, tính dẫn điện, tính dẫn nhiệt và tính ánh kim** → chọn **C**.",
            "_(Tính nhiễm từ chỉ có ở một số kim loại như Fe, Co, Ni; không phải kim loại nào cũng cứng hay có nhiệt độ nóng chảy cao, ví dụ Hg lỏng ở điều kiện thường, Na mềm.)_",
        ],
    },
    {
        "num": 2,
        "q": "Hiện tượng xảy ra khi đốt cháy mảnh kim loại Magnesium trong không khí là gì?",
        "opts": [
            "A. Kim loại magnesium cháy sáng tạo khói màu nâu đỏ.",
            "B. Kim loại magnesium cháy sáng, tỏa nhiều nhiệt, tạo chất rắn màu trắng.",
            "C. Kim loại magnesium cháy sáng tạo chất rắn không màu.",
            "D. Kim loại magnesium nóng chảy, tỏa nhiệt nhưng không xảy ra phản ứng.",
        ],
        "ans": "B",
        "sol": [
            "Khi đốt cháy trong không khí, magnesium cháy sáng chói, toả nhiều nhiệt, tạo thành chất rắn màu trắng là magnesium oxide (MgO): 2Mg + O~2~ → 2MgO (đk: t^o^) → chọn **B**.",
        ],
    },
    {
        "num": 3,
        "q": "Để loại bỏ kim loại Cu ra khỏi hỗn hợp gồm Ag và Cu, người ta ngâm hỗn hợp kim loại trên vào lượng dư dung dịch nào?",
        "opts": [
            "A. AgNO~3~",
            "B. HCl",
            "C. ZnSO~4~",
            "D. CuCl~2~",
        ],
        "ans": "A",
        "sol": [
            "Trong dãy hoạt động hoá học, Cu đứng trước Ag nên Cu phản ứng với dung dịch **AgNO~3~** dư: Cu + 2AgNO~3~ → Cu(NO~3~)~2~ + 2Ag↓.",
            "Toàn bộ Cu tan hết và chuyển thành Ag bám thêm vào lượng Ag ban đầu; lọc rửa chất rắn thu được Ag tinh khiết → chọn **A**.",
            "_(Cu và Ag đều đứng sau H, Zn nên không phản ứng với HCl, ZnSO~4~; cũng không phản ứng với CuCl~2~.)_",
        ],
    },
    {
        "num": 4,
        "q": "Khi tìm hiểu tính chất hóa học và phương pháp điều chế kim loại. Một nhóm học sinh đã đưa ra các kết luận như sau:\n(1) Tất cả các kim loại đều có phản ứng với dung dịch acid HydroChloric giải phóng khí Hydrogen.\n(2) Có thể điều chế kim loại Magnesium bằng phương pháp điện phân nóng chảy muối khan Magnesium Chloride.\n(3) Kim loại Iron có thể đẩy được Aluminium ra khỏi dung dịch muối Aluminium Chloride.\n(4) Các kim loại tan như K, Na, Ca, Ba đều có phản ứng với nước ở điều kiện thường giải phóng khí hydrogen.\n(5) Trong công nghiệp người ta sản xuất Aluminium từ quặng Bauxite.\nSố kết luận **đúng** là",
        "opts": [
            "A. 2.",
            "B. 3.",
            "C. 4.",
            "D. 5.",
        ],
        "ans": "B",
        "sol": [
            "• (1) **Sai**: Các kim loại đứng sau H trong dãy hoạt động hoá học (Cu, Ag, Au,...) không phản ứng với dung dịch HCl.",
            "• (2) **Đúng**: Mg là kim loại hoạt động hoá học mạnh nên điều chế bằng điện phân nóng chảy MgCl~2~: MgCl~2~ → Mg + Cl~2~↑ (đpnc).",
            "• (3) **Sai**: Fe đứng sau Al trong dãy hoạt động hoá học nên không đẩy được Al ra khỏi dung dịch AlCl~3~.",
            "• (4) **Đúng**: Các kim loại kiềm và kiềm thổ tan như K, Na, Ca, Ba phản ứng mạnh với nước ở điều kiện thường tạo dung dịch base và khí H~2~.",
            "• (5) **Đúng**: Trong công nghiệp, Al được sản xuất bằng cách điện phân nóng chảy Al~2~O~3~ tách từ quặng bauxite (có mặt cryolite).",
            "→ Có **3** kết luận đúng là (2), (4), (5) → chọn **B**.",
        ],
    },
    {
        "num": 5,
        "q": "Do có tính hấp phụ, nên carbon vô định hình được dùng làm",
        "opts": [
            "A. Ruột bút chì, chất bôi trơn.",
            "B. Trắng đường, mặt nạ phòng hơi độc",
            "C. Điện cực, chất khử.",
            "D. Mũi khoan, dao cắt kính.",
        ],
        "ans": "B",
        "sol": [
            "Carbon vô định hình (than hoạt tính, than gỗ, than xương) có khả năng hấp phụ mạnh chất màu, chất khí độc nên được dùng làm **chất tẩy trắng đường, mặt nạ phòng hơi độc**, lọc nước → chọn **B**.",
            "_(Ruột bút chì, điện cực là ứng dụng của than chì; mũi khoan, dao cắt kính là ứng dụng của kim cương.)_",
        ],
    },
    {
        "num": 6,
        "q": "Cho các đơn chất: Mg, S, O~2~, Cl~2~, Na, Al. Có bao nhiêu đơn chất có xu hướng nhận electron trong các phản ứng hóa học?",
        "opts": [
            "A. 2.",
            "B. 3.",
            "C. 4.",
            "D. 5.",
        ],
        "ans": "B",
        "sol": [
            "Trong phản ứng hoá học, phi kim có xu hướng nhận electron tạo ion âm; kim loại có xu hướng nhường electron tạo ion dương.",
            "Trong dãy đã cho có **3** đơn chất phi kim là **S, O~2~, Cl~2~** (còn Mg, Na, Al là kim loại) → chọn **B**.",
        ],
    },
    {
        "num": 7,
        "q": "Cho dãy chất sau: NaHCO~3~, C~4~H~10~, KCN, CO~2~, C~2~H~7~N, C~2~H~4~, C~6~H~12~O~6~. Số chất thuộc loại chất hữu cơ là",
        "opts": [
            "A. 3",
            "B. 4",
            "C. 5",
            "D. 6.",
        ],
        "ans": "B",
        "sol": [
            "• Các chất hữu cơ (4 chất): **C~4~H~10~, C~2~H~7~N, C~2~H~4~, C~6~H~12~O~6~**.",
            "• Các chất vô cơ (3 chất): NaHCO~3~ (muối carbonate/hydrogencarbonate), KCN (muối cyanide), CO~2~ (oxide của carbon).",
            "→ Chọn **B**.",
        ],
    },
    {
        "num": 8,
        "q": "Dãy chất thuộc nhóm hydrocarbon là",
        "opts": [
            "A. C~4~H~10~, C~2~H~7~N, C~2~H~4~, C~6~H~14~.",
            "B. C~4~H~10~O, CH~3~COOH, C~2~H~4~, C~5~H~12~.",
            "C. C~3~H~8~, C~2~H~6~, C~2~H~4~O~2~, CCl~4~.",
            "D. CH~4~, C~2~H~6~, C~2~H~4~, C~5~H~10~.",
        ],
        "ans": "D",
        "sol": [
            "Hydrocarbon là hợp chất hữu cơ mà phân tử **chỉ gồm hai nguyên tố là carbon (C) và hydrogen (H)**.",
            "Dãy **D** gồm CH~4~, C~2~H~6~, C~2~H~4~, C~5~H~10~ đều chỉ chứa C và H → chọn **D**.",
            "_(A có C~2~H~7~N chứa N; B có C~4~H~10~O, CH~3~COOH chứa O; C có C~2~H~4~O~2~ chứa O và CCl~4~ chứa Cl – đều là dẫn xuất hydrocarbon.)_",
        ],
    },
    {
        "num": 9,
        "q": "Alkane là các hydrocarbon mạch hở, có công thức chung là",
        "opts": [
            "A. C~n~H~2n+2~ (n ≥ 1).",
            "B. C~n~H~2n~ (n ≥ 2).",
            "C. C~n~H~2n+1~ (n ≥ 1).",
            "D. C~n~H~2n~ (n ≥ 1).",
        ],
        "ans": "A",
        "sol": [
            "Alkane là hydrocarbon mạch hở chỉ chứa liên kết đơn trong phân tử, có công thức chung là **C~n~H~2n+2~ (n ≥ 1)** → chọn **A**.",
        ],
    },
    {
        "num": 10,
        "q": "Hợp chất nào sau đây là một alkane?",
        "opts": [
            "A. CH~3~–CH~2~–CH=CH~2~.",
            "B. CH~3~–CH=CH–CH~3~.",
            "C. CH~3~–CH~2~–C≡CH.",
            "D. CH~3~–CH~2~–CH~2~–CH~3~.",
        ],
        "ans": "D",
        "sol": [
            "Alkane chỉ chứa liên kết đơn (C–C và C–H). **CH~3~–CH~2~–CH~2~–CH~3~** (butane, C~4~H~10~) là một alkane → chọn **D**.",
            "_(A và B có liên kết đôi C=C là alkene; C có liên kết ba C≡C là alkyne.)_",
        ],
    },
    {
        "num": 11,
        "q": "Cho phản ứng sau: X + 5O~2~ → 3CO~2~ + 4H~2~O (đk: t^o^). X là hydrocarbon nào sau đây?",
        "opts": [
            "A. C~3~H~8~.",
            "B. C~4~H~10~.",
            "C. C~2~H~6~",
            "D. C~3~H~4~.",
        ],
        "ans": "A",
        "sol": [
            "Bảo toàn số nguyên tử các nguyên tố ở hai vế phương trình:",
            "• Số nguyên tử C trong X = 3; số nguyên tử H trong X = 4 × 2 = 8; số nguyên tử O vế phải = 3 × 2 + 4 = 10 = 5 × 2 (X không chứa O).",
            "⇒ X là **C~3~H~8~** (propane) → chọn **A**.",
        ],
    },
]

HOA_TF = [
    {
        "num": 12,
        "q": "Hóa học hữu cơ là ngành hóa học nghiên cứu cấu trúc, tính chất và ứng dụng của các hợp chất hữu cơ. Một số nhận định về đặc điểm và ứng dụng của một số hợp chất hữu cơ như sau:",
        "summary": "Đặc điểm hợp chất hữu cơ và alkane",
        "items": [
            ("a) Hợp chất hữu cơ là hợp chất của nguyên tố carbon trừ CO, CO~2~.", "Sai"),
            ("b) Trong các hợp chất hữu cơ, liên kết giữa các nguyên tử chủ yếu là liên kết cộng hoá trị, hoá trị của carbon luôn là IV, hydrogen là I, oxygen là II,...", "Đúng"),
            ("c) Alkane là những hợp chất hữu cơ, phân tử cấu tạo mạch hở, chỉ có 1 liên kết đơn.", "Sai"),
            ("d) Các alkane cháy thường sinh ra nhiều nhiệt. Vì vậy, chúng trở thành nguồn nhiên liệu quan trọng được sử dụng rộng rãi trong nhiều lĩnh vực của đời sống và sản xuất.", "Đúng"),
        ],
        "sol": [
            "a) **Sai**: Hợp chất hữu cơ là hợp chất của carbon, ngoại trừ các oxide của carbon (CO, CO~2~), muối carbonate (Na~2~CO~3~, CaCO~3~, NaHCO~3~,...), muối cyanide, carbide,... (chỉ trừ CO, CO~2~ là chưa đầy đủ).",
            "b) **Đúng**: Liên kết trong hợp chất hữu cơ chủ yếu là liên kết cộng hoá trị; trong đó C luôn có hoá trị IV, H có hoá trị I, O có hoá trị II.",
            "c) **Sai**: Alkane là **hydrocarbon** mạch hở, trong phân tử **chỉ chứa các liên kết đơn** (không phải chỉ có 1 liên kết đơn).",
            "d) **Đúng**: Phản ứng đốt cháy alkane toả lượng nhiệt rất lớn nên được dùng phổ biến làm nhiên liệu (khí thiên nhiên, khí dầu mỏ hoá lỏng LPG, xăng, dầu...).",
        ],
    },
    {
        "num": 13,
        "q": "Thực hiện đốt cháy hoàn toàn 2,479 lít khí methane ở điều kiện chuẩn trong không khí. Một số kết luận về kết quả khi thực hiện phản ứng trên như sau:",
        "summary": "Đốt cháy hoàn toàn 2,479 lít khí methane (đkc)",
        "items": [
            ("a) Khí methane có công thức phân tử là C~2~H~6~", "Sai"),
            ("b) Sản phẩm đốt cháy khí methane là khí carbon dioxide và hơi nước. Phương trình phản ứng xảy ra là: CH~4~ + 2O~2~ → CO~2~ + 2H~2~O (đk: t^o^)", "Đúng"),
            ("c) Thể tích khí CO~2~ sinh ra sau phản ứng ở điều kiện chuẩn là 4,958 lít.", "Sai"),
            ("d) Methane thuộc nhóm hợp chất alkane có công thức dạng chung là C~n~H~2n+2~ (n ≥ 1).", "Đúng"),
        ],
        "sol": [
            "a) **Sai**: Khí methane có công thức phân tử là **CH~4~** (C~2~H~6~ là ethane).",
            "b) **Đúng**: Đốt cháy hoàn toàn methane tạo CO~2~ và H~2~O theo PTHH: CH~4~ + 2O~2~ → CO~2~ + 2H~2~O (t^o^).",
            "c) **Sai**: n~CH4~ = 2,479 / 24,79 = 0,1 mol ⇒ theo PTHH n~CO2~ = n~CH4~ = 0,1 mol ⇒ V~CO2~ = 0,1 × 24,79 = **2,479 lít** (không phải 4,958 lít).",
            "d) **Đúng**: Methane (CH~4~, ứng với n = 1) thuộc dãy đồng đẳng alkane có công thức chung C~n~H~2n+2~ (n ≥ 1).",
        ],
    },
]

HOA_SHORT = [
    {
        "num": 14,
        "q": "Cho dãy các công thức cấu tạo sau:\n(1) CH~3~–CH–CH~2~–CH~3~ ;  (2) CH~2~=CH–CH~2~–CH~3~ ;  (3) CH~2~–CH=CH~2~–CH~3~ ;  (4) CH~3~–CH=CH–CH~3~ ;\n(5) CH~3~=C(CH~3~)–CH~3~ ;\nCác công thức biểu diễn đúng cấu tạo dạng mạch hở của phân tử C~4~H~8~ là: ...........................",
        "label": "CTCT mạch hở đúng của C~4~H~8~",
        "ans": "(2) và (4)",
        "sol": [
            "Kiểm tra hoá trị của carbon (hoá trị IV) và tổng số nguyên tử C, H của từng công thức:",
            "• (1) CH~3~–CH–CH~2~–CH~3~: C số 2 chỉ có hoá trị III, công thức là C~4~H~9~ → **Sai**.",
            "• (2) CH~2~=CH–CH~2~–CH~3~: Mọi nguyên tử C đều đủ hoá trị IV, công thức C~4~H~8~, mạch hở → **Đúng**.",
            "• (3) CH~2~–CH=CH~2~–CH~3~: C số 1 có hoá trị III, C số 3 có hoá trị V → **Sai**.",
            "• (4) CH~3~–CH=CH–CH~3~: Mọi nguyên tử C đều đủ hoá trị IV, công thức C~4~H~8~, mạch hở → **Đúng**.",
            "• (5) Trong đề in CH~3~=C(CH~3~)–CH~3~: C đầu tiên có hoá trị V và tổng là C~4~H~9~ → **Sai** theo bản in. _(Lưu ý cho giáo viên: Nếu bản gốc định in là CH~2~=C(CH~3~)–CH~3~ thì (5) cũng là đồng phân mạch hở đúng của C~4~H~8~.)_",
            "→ Đáp án chính xác theo đề in: **(2) và (4)**.",
        ],
    },
    {
        "num": 15,
        "q": "Biết 1 mol propane khi đốt cháy hoàn toàn nhiệt lượng toả ra 2220 kJ. Nhiệt lượng giải phóng khi đốt cháy hết 1 kg propane là ........................................",
        "label": "Nhiệt lượng đốt cháy 1 kg propane",
        "ans": "50 454,55 kJ",
        "sol": [
            "• Propane có công thức C~3~H~8~, khối lượng mol M = 3 × 12 + 8 × 1 = **44 (g/mol)**.",
            "• Số mol của 1 kg (= 1000 g) propane: n = 1000 / 44 = 250 / 11 ≈ **22,727 (mol)**.",
            "• Nhiệt lượng giải phóng: Q = n × 2220 = (1000 / 44) × 2220 ≈ **50 454,55 kJ** (hay ≈ 50,45 MJ).",
        ],
    },
    {
        "num": 16,
        "q": "Đốt cháy hoàn toàn 5,8 gam một Alkane thu được 0,4 mol CO~2~. Số công thức cấu tạo thu gọn của alkane trên là ..........",
        "label": "Số CTCT thu gọn của alkane (5,8 g → 0,4 mol CO~2~)",
        "ans": "2",
        "sol": [
            "• Trong 5,8 g alkane có: n~C~ = n~CO2~ = 0,4 mol ⇒ m~C~ = 0,4 × 12 = 4,8 (g).",
            "• Vì alkane chỉ gồm C và H nên: m~H~ = 5,8 – 4,8 = 1,0 (g) ⇒ n~H~ = 1,0 mol ⇒ n~H2O~ = 0,5 mol.",
            "• Với alkane: n~alkane~ = n~H2O~ – n~CO2~ = 0,5 – 0,4 = **0,1 (mol)**.",
            "• Số nguyên tử C trong phân tử alkane: n = n~CO2~ / n~alkane~ = 0,4 / 0,1 = **4** ⇒ Alkane là **C~4~H~10~**.",
            "• C~4~H~10~ có **2** công thức cấu tạo thu gọn: CH~3~–CH~2~–CH~2~–CH~3~ và CH~3~–CH(CH~3~)–CH~3~.",
        ],
    },
]

HOA_ESSAY = [
    {
        "num": 1,
        "title": "Viết công thức cấu tạo thu gọn của các hợp chất hữu cơ",
        "q": "Viết công thức cấu tạo thu gọn của các hợp chất hữu cơ có công thức phân tử sau: C~4~H~10~, C~5~H~12~, C~6~H~14~, C~3~H~8~O, C~4~H~9~Cl, C~5~H~10~, C~4~H~8~, C~3~H~9~N.",
        "lines": 9,
        "sol": [
            "**1. C~4~H~10~ (2 CTCT):**",
            "  CH~3~–CH~2~–CH~2~–CH~3~  ;   CH~3~–CH(CH~3~)–CH~3~",
            "**2. C~5~H~12~ (3 CTCT):**",
            "  CH~3~–CH~2~–CH~2~–CH~2~–CH~3~  ;   CH~3~–CH(CH~3~)–CH~2~–CH~3~  ;   C(CH~3~)~4~",
            "**3. C~6~H~14~ (5 CTCT):**",
            "  CH~3~–CH~2~–CH~2~–CH~2~–CH~2~–CH~3~  ;   CH~3~–CH(CH~3~)–CH~2~–CH~2~–CH~3~  ;   CH~3~–CH~2~–CH(CH~3~)–CH~2~–CH~3~",
            "  CH~3~–CH(CH~3~)–CH(CH~3~)–CH~3~  ;   CH~3~–C(CH~3~)~2~–CH~2~–CH~3~",
            "**4. C~3~H~8~O (3 CTCT):**",
            "  CH~3~–CH~2~–CH~2~–OH  ;   CH~3~–CH(OH)–CH~3~  ;   CH~3~–O–CH~2~–CH~3~",
            "**5. C~4~H~9~Cl (4 CTCT):**",
            "  CH~3~–CH~2~–CH~2~–CH~2~Cl  ;   CH~3~–CH~2~–CHCl–CH~3~  ;   CH~3~–CH(CH~3~)–CH~2~Cl  ;   (CH~3~)~3~C–Cl",
            "**6. C~5~H~10~ (5 CTCT mạch hở có 1 nối đôi + 5 CTCT mạch vòng đơn):**",
            "  _Mạch hở:_ CH~2~=CH–CH~2~–CH~2~–CH~3~ ; CH~3~–CH=CH–CH~2~–CH~3~ ; CH~2~=C(CH~3~)–CH~2~–CH~3~ ; CH~2~=CH–CH(CH~3~)–CH~3~ ; CH~3~–C(CH~3~)=CH–CH~3~.",
            "  _Mạch vòng:_ vòng 5 cạnh (cyclopentane); vòng 4 cạnh gắn 1 nhánh –CH~3~; vòng 3 cạnh gắn 1 nhánh –C~2~H~5~; vòng 3 cạnh gắn 2 nhánh –CH~3~ cùng 1 C; vòng 3 cạnh gắn 2 nhánh –CH~3~ ở 2 C khác nhau.",
            "**7. C~4~H~8~ (3 CTCT mạch hở + 2 CTCT mạch vòng):**",
            "  _Mạch hở:_ CH~2~=CH–CH~2~–CH~3~  ;   CH~3~–CH=CH–CH~3~  ;   CH~2~=C(CH~3~)–CH~3~.",
            "  _Mạch vòng:_ vòng 4 cạnh (cyclobutane); vòng 3 cạnh gắn 1 nhánh –CH~3~ (methylcyclopropane).",
            "**8. C~3~H~9~N (4 CTCT):**",
            "  CH~3~–CH~2~–CH~2~–NH~2~  ;   CH~3~–CH(NH~2~)–CH~3~  ;   CH~3~–NH–CH~2~–CH~3~  ;   N(CH~3~)~3~.",
        ],
    },
    {
        "num": 2,
        "title": "Đốt cháy hoàn toàn 74,37 lít khí Butane (đkc)",
        "q": "Đốt cháy hoàn toàn 74,37 lít khí Butane ở điều kiện chuẩn trong không khí.\na) Tính nhiệt lượng tỏa ra khi đốt cháy hoàn toàn lượng khí trên. Biết nhiệt lượng tỏa ra khi đốt cháy 1 mol khí butane bằng 2878 kJ.\nb) Tính lượng khí thải CO~2~ sinh ra sau phản ứng. Giả sử hiệu suất phản ứng đạt 100%.",
        "lines": 7,
        "sol": [
            "• Số mol khí butane (C~4~H~10~) ở điều kiện chuẩn (25 °C, 1 bar): n~C4H10~ = 74,37 / 24,79 = **3 (mol)**.",
            "**a)** Nhiệt lượng toả ra khi đốt cháy hoàn toàn 3 mol butane: Q = 3 × 2878 = **8634 (kJ)**.",
            "**b)** Phương trình hoá học: **2C~4~H~10~ + 13O~2~ → 8CO~2~ + 10H~2~O** (đk: t^o^).",
            "• Theo PTHH, số mol khí CO~2~ sinh ra: n~CO2~ = 4 × n~C4H10~ = 4 × 3 = **12 (mol)**.",
            "• Khối lượng khí thải CO~2~: m~CO2~ = 12 × 44 = **528 (gam)**.",
            "• Thể tích khí thải CO~2~ (đkc): V~CO2~ = 12 × 24,79 = **297,48 (lít)**.",
        ],
    },
    {
        "num": 3,
        "title": "Đốt cháy 2,479 lít propane rồi dẫn qua nước vôi trong dư",
        "q": "Đốt cháy hoàn toàn 2,479 lít khí propane (ở điều kiện chuẩn) trong không khí rồi dẫn toàn bộ sản phẩm qua bình đựng dung dịch nước vôi trong dư. Tính khối lượng kết tủa thu được sau phản ứng.",
        "lines": 6,
        "sol": [
            "• Số mol khí propane (C~3~H~8~): n~C3H8~ = 2,479 / 24,79 = **0,1 (mol)**.",
            "• PTHH đốt cháy: **C~3~H~8~ + 5O~2~ → 3CO~2~ + 4H~2~O** (đk: t^o^).",
            "  Theo PTHH: n~CO2~ = 3 × n~C3H8~ = 3 × 0,1 = **0,3 (mol)**.",
            "• Dẫn toàn bộ sản phẩm qua dung dịch nước vôi trong Ca(OH)~2~ dư:",
            "  **CO~2~ + Ca(OH)~2~ → CaCO~3~↓ + H~2~O**.",
            "  Theo PTHH: n~CaCO3~ = n~CO2~ = **0,3 (mol)**.",
            "• Khối lượng kết tủa CaCO~3~ (M = 100 g/mol): m~CaCO3~ = 0,3 × 100 = **30 (gam)**.",
        ],
    },
    {
        "num": 4,
        "title": "Xác định công thức phân tử và công thức cấu tạo của hợp chất hữu cơ A",
        "q": "Đốt cháy hoàn toàn 5,8 gam một hợp chất hữu cơ A thu được 17,6g carbon dioxide và 9,0 gam nước.\na. Xác định công thức phân tử của A. Biết khối lượng mol của A ≤ 60 g/mol.\nb. Viết các công thức cấu tạo của A.",
        "lines": 7,
        "sol": [
            "**a)** Tính số mol và khối lượng các nguyên tố trong 5,8 g hợp chất hữu cơ A:",
            "• n~CO2~ = 17,6 / 44 = 0,4 (mol) ⇒ n~C~ = 0,4 mol ⇒ m~C~ = 0,4 × 12 = **4,8 (gam)**.",
            "• n~H2O~ = 9,0 / 18 = 0,5 (mol) ⇒ n~H~ = 2 × 0,5 = 1,0 mol ⇒ m~H~ = 1,0 × 1 = **1,0 (gam)**.",
            "• Ta có: m~C~ + m~H~ = 4,8 + 1,0 = 5,8 (g) = m~A~ ⇒ A **không chứa nguyên tố O** (A chỉ gồm C và H).",
            "• Gọi công thức phân tử của A là C~x~H~y~. Ta có tỉ lệ: x : y = n~C~ : n~H~ = 0,4 : 1,0 = **2 : 5** ⇒ Công thức đơn giản nhất là (C~2~H~5~)~k~ (k ∈ N*).",
            "• Khối lượng mol của A: M~A~ = 29k ≤ 60 ⇒ k ≤ 2,07 ⇒ k = 1 hoặc k = 2.",
            "  + Với k = 1: C~2~H~5~ (loại vì số nguyên tử H lẻ, không tồn tại phân tử hydrocarbon).",
            "  + Với k = 2: **C~4~H~10~** (M = 58 ≤ 60 g/mol, thoả mãn). Vậy CTPT của A là **C~4~H~10~**.",
            "**b)** Các công thức cấu tạo của A (C~4~H~10~):",
            "• Mạch không phân nhánh: **CH~3~–CH~2~–CH~2~–CH~3~**",
            "• Mạch phân nhánh: **CH~3~–CH(CH~3~)–CH~3~**",
        ],
    },
]


# ==============================================================================
# CHỦ ĐỀ 2: NĂNG LƯỢNG VÀ SỰ BIẾN ĐỔI (VẬT LÍ)
# ==============================================================================

LY_THEORY = [
    "_Học sinh ôn tập từ Bài 2. Động năng và thế năng đến Bài 8. Thấu kính; Bài 16. Vòng năng lượng trên Trái Đất. Năng lượng hóa thạch; Bài 17. Một số dạng năng lượng tái tạo._",
    "**I. KIẾN THỨC**",
    "**1) Bài 2. Động năng. Thế năng.**",
    "**a. Động năng:** Năng lượng mà vật có được do chuyển động được gọi là động năng. Động năng phụ thuộc vào khối lượng và tốc độ của vật. Công thức: **W~đ~ = (1/2)m.v^2^** (m: khối lượng [kg]; v: tốc độ [m/s]; W~đ~: động năng [J]).",
    "**b. Thế năng:** Thế năng trọng trường là năng lượng của vật khi ở độ cao nhất định so với mốc tính độ cao. Công thức: **W~t~ = P.h** (P = 10.m: trọng lượng [N]; h: độ cao [m]; W~t~: thế năng [J]).",
    "**2) Bài 3. Cơ năng:** Tổng động năng và thế năng gọi là cơ năng: **W~C~ = W~đ~ + W~t~ = (1/2)m.v^2^ + P.h** (đơn vị: Jun, J). Nếu cơ năng không chuyển hoá thành dạng năng lượng khác thì cơ năng được bảo toàn.",
    "**3) Bài 4. Công và công suất:**",
    "• **Công cơ học:** **A = F.s** (F: lực tác dụng [N]; s: quãng đường dịch chuyển [m]; A: công [J]). Đơn vị: 1 J = 1 N.m; 1 kJ = 10^3^ J; 1 MJ = 10^6^ J; 1 BTU = 1055 J; 1 cal = 4,186 J; 1 kcal = 4186 J.",
    "• **Công suất:** Đặc trưng cho tốc độ thực hiện công: **P = A / t** (đơn vị: oát [W], 1 W = 1 J/s; 1 kW = 10^3^ W; 1 MW = 10^6^ W; 1 GW = 10^9^ W; 1 HP = 746 W; 1 BTU/h = 0,293 W).",
    "**4) Bài 5. Khúc xạ ánh sáng:**",
    "• Hiện tượng tia sáng truyền từ môi trường trong suốt này sang môi trường trong suốt khác bị gãy khúc tại mặt phân cách gọi là hiện tượng khúc xạ ánh sáng.",
    "• Định luật khúc xạ: Tia khúc xạ nằm trong mặt phẳng tới, ở phía bên kia pháp tuyến so với tia tới; **sin i / sin r = n~21~ = n~2~ / n~1~**.",
    "• Chiết suất tuyệt đối: **n = c / v** (c = 3.10^8^ m/s là tốc độ ánh sáng trong chân không; v là tốc độ ánh sáng trong môi trường).",
    "**5) Bài 6. Phản xạ toàn phần:** Hiện tượng phản xạ toàn bộ tia tới tại mặt phân cách hai môi trường trong suốt. Điều kiện: ánh sáng truyền từ môi trường chiết quang hơn sang chiết quang kém (**n~1~ > n~2~**) và góc tới **i ≥ i~th~** (với **sin i~th~ = n~2~ / n~1~**).",
    "**6) Bài 7. Lăng kính:** Lăng kính tạo quang phổ của ánh sáng trắng (tán sắc từ đỏ đến tím); ánh sáng đơn sắc không bị tán sắc khi qua lăng kính. Vật có màu nào dưới ánh sáng trắng là do phản xạ ánh sáng màu đó và hấp thụ các màu còn lại; vật màu đen hấp thụ tất cả các ánh sáng màu.",
    "**7) Bài 8. Thấu kính:** Thấu kính hội tụ: vật đặt ngoài khoảng tiêu cự cho ảnh thật, ngược chiều; vật đặt trong khoảng tiêu cự cho ảnh ảo, lớn hơn vật, cùng chiều. Thấu kính phân kì luôn cho ảnh ảo, cùng chiều, nhỏ hơn vật.",
    "**8) Bài 16. Vòng năng lượng trên Trái Đất & Năng lượng hóa thạch:** Năng lượng trên Trái Đất có nguồn gốc từ Mặt Trời. Nhiên liệu hoá thạch dễ khai thác quy mô lớn, công nghệ phổ biến, nhưng gây ô nhiễm môi trường, phát thải khí nhà kính và dần cạn kiệt.",
    "**9) Bài 17. Năng lượng tái tạo:** Có sẵn trong thiên nhiên, được bổ sung liên tục, ít phát thải khí nhà kính; nhược điểm là chi phí đầu tư ban đầu cao, hiệu suất còn thấp, phụ thuộc tự nhiên.",
    "**II. TRỌNG TÂM:** Viết được biểu thức động năng, thế năng, cơ năng; kể tên đơn vị công & công suất; vận dụng công thức khúc xạ n = sin i / sin r và điều kiện phản xạ toàn phần (góc tới hạn); giải thích màu sắc vật và tán sắc ánh sáng; nêu ưu – nhược điểm của năng lượng hoá thạch và năng lượng tái tạo.",
]

LY_MCQ = [
    {
        "num": 1,
        "q": "Biểu thức nào sau đây dùng để tính động năng của một vật có khối lượng m đang chuyển động với tốc độ v?",
        "opts": [
            "A. W~đ~ = m.v",
            "B. W~đ~ = (1/2)m.v^2^",
            "C. W~đ~ = m.v^2^",
            "D. W~đ~ = (1/2)m^2^.v",
        ],
        "ans": "B",
        "sol": [
            "Động năng của vật khối lượng m chuyển động với tốc độ v được tính theo công thức: **W~đ~ = (1/2)m.v^2^** → chọn **B**.",
        ],
    },
    {
        "num": 2,
        "q": "Một vật có khối lượng m (kg) ở độ cao h (m) so với mặt đất. Biểu thức tính thế năng trọng trường của vật ở gần mặt đất là",
        "opts": [
            "A. W~t~ = P.h",
            "B. W~t~ = (1/2)P.h",
            "C. W~t~ = P.h^2^",
            "D. W~t~ = P / h",
        ],
        "ans": "A",
        "sol": [
            "Thế năng trọng trường của vật ở gần mặt đất được tính bởi công thức: **W~t~ = P.h = 10.m.h** → chọn **A**.",
        ],
    },
    {
        "num": 3,
        "q": "Cơ năng của một vật là",
        "opts": [
            "A. hiệu giữa động năng và thế năng của vật.",
            "B. tổng động năng và thế năng của vật.",
            "C. tích của động năng và thế năng của vật.",
            "D. tỉ số giữa động năng và thế năng của vật.",
        ],
        "ans": "B",
        "sol": [
            "Cơ năng của một vật bằng **tổng động năng và thế năng của vật**: W~C~ = W~đ~ + W~t~ → chọn **B**.",
        ],
    },
    {
        "num": 4,
        "q": "Trường hợp nào sau đây vật vừa có động năng vừa có thế năng (chọn mốc thế năng tại mặt đất)?",
        "opts": [
            "A. Viên bi đang lăn trên mặt sàn nằm ngang.",
            "B. Quyển sách nằm yên trên mặt bàn.",
            "C. Chiếc máy bay đang bay trên bầu trời.",
            "D. Quả táo nằm yên trên cành cây.",
        ],
        "ans": "C",
        "sol": [
            "**Chiếc máy bay đang bay trên bầu trời** vừa đang chuyển động (có động năng) vừa ở độ cao so với mặt đất (có thế năng trọng trường) → chọn **C**.",
            "_(A chỉ có động năng; B và D nằm yên nên chỉ có thế năng.)_",
        ],
    },
    {
        "num": 5,
        "q": "Đơn vị nào sau đây là đơn vị đo công cơ học?",
        "opts": [
            "A. J.",
            "B. HP.",
            "C. W.",
            "D. BTU/h.",
        ],
        "ans": "A",
        "sol": [
            "**Jun (J)** là đơn vị đo công cơ học (1 J = 1 N.m). HP (mã lực), W (oát) và BTU/h đều là đơn vị đo công suất → chọn **A**.",
        ],
    },
    {
        "num": 6,
        "q": "Đơn vị nào sau đây dùng để đo công suất?",
        "opts": [
            "A. BTU.",
            "B. Nm.",
            "C. GW.",
            "D. cal.",
        ],
        "ans": "C",
        "sol": [
            "**GW** (gigaoát, 1 GW = 10^9^ W) là đơn vị đo công suất. BTU, N.m và cal đều là đơn vị đo công / năng lượng → chọn **C**.",
        ],
    },
]

LY_TF = [
    {
        "num": 7,
        "q": "Việt Nam có hệ thống sông ngòi dày đặc và đường bờ biển dài, rất thuận lợi để khai thác thủy điện (năng lượng từ dòng sông) và năng lượng sóng biển nhằm giảm bớt việc phụ thuộc vào các nhà máy nhiệt điện chạy dầu và khí đốt.",
        "summary": "Năng lượng hoá thạch, thuỷ điện và năng lượng sóng biển",
        "items": [
            ("a) Trong vòng năng lượng trên Trái Đất, thực vật quang hợp nhờ ánh sáng Mặt Trời để tích lũy hóa năng, sau hàng triệu năm bị vùi lấp tạo thành than đá, dầu mỏ; vì vậy năng lượng hóa thạch cũng có nguồn gốc từ Mặt Trời.", "Đúng"),
            ("b) Khí thải từ các phương tiện giao thông đốt cháy xăng, dầu diesel là một ví dụ điển hình làm gia tăng nồng độ khí độc hại và hiệu ứng nhà kính ở các đô thị lớn.", "Đúng"),
            ("c) Năng lượng từ sóng biển có ưu điểm là nguồn cung dồi dào, tái tạo liên tục, không gây ảnh hưởng đến giao thông đường biển và không thải ra chất thải rắn hay khí độc hại khi vận hành.", "Sai"),
            ("d) Việc xây dựng các đập thủy điện lớn trên dòng sông luôn có chi phí đầu tư ban đầu rất thấp và không bao giờ làm thay đổi hệ sinh thái vùng hạ lưu.", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Nhiên liệu hoá thạch (than đá, dầu mỏ, khí tự nhiên) hình thành từ xác sinh vật đã tích luỹ năng lượng Mặt Trời qua quang hợp hàng triệu năm trước.",
            "b) **Đúng**: Đốt xăng, dầu diesel sinh ra CO~2~, CO, NO~x~, SO~2~, bụi mịn gây ô nhiễm không khí và làm tăng hiệu ứng nhà kính.",
            "c) **Sai**: Các công trình, thiết bị khai thác năng lượng sóng biển đặt ngoài khơi có thể cản trở giao thông đường biển, đánh bắt thuỷ sản và ảnh hưởng đến sinh vật biển ven bờ.",
            "d) **Sai**: Xây dựng đập thuỷ điện lớn có chi phí đầu tư ban đầu rất cao, gây ngập lụt vùng lòng hồ và làm thay đổi mạnh chế độ dòng chảy, phù sa cũng như hệ sinh thái vùng hạ lưu.",
        ],
    },
    {
        "num": 8,
        "q": "Một trường học quyết định lắp đặt hệ thống pin mặt trời áp mái để cung cấp điện cho các phòng học, thay thế cho máy phát điện dự phòng chạy bằng xăng, dầu vốn gây nhiều khói bụi và tiếng ồn trước đây.",
        "summary": "Năng lượng gió, đốt nhiên liệu và pin mặt trời áp mái",
        "items": [
            ("a) Bức xạ Mặt Trời làm nóng không khí không đều giữa các vùng trên Trái Đất tạo ra sự chênh lệch áp suất sinh ra gió, chứng tỏ năng lượng gió có nguồn gốc từ năng lượng Mặt Trời.", "Đúng"),
            ("b) Khi đốt cháy củi khô hoặc than tổ ong trong sinh hoạt hằng ngày, khói thải sinh ra chứa khí CO và bụi mịn gây ảnh hưởng xấu đến hệ hô hấp và môi trường xung quanh.", "Đúng"),
            ("c) Năng lượng Mặt Trời có ưu điểm là nguồn năng lượng vô tận, dễ lắp đặt ở quy mô hộ gia đình và không gây ô nhiễm môi trường trong quá trình phát điện.", "Đúng"),
            ("d) Nhược điểm lớn nhất của pin mặt trời là các tấm pin hết hạn sử dụng nếu không xử lí đúng cách có thể gây hại môi trường.", "Đúng"),
        ],
        "sol": [
            "a) **Đúng**: Chênh lệch nhiệt độ và áp suất khí quyển do bức xạ Mặt Trời tạo ra chuyển động của không khí (gió), nên năng lượng gió bắt nguồn từ Mặt Trời.",
            "b) **Đúng**: Đốt củi, than tổ ong trong điều kiện thiếu oxygen sinh khí CO độc hại và bụi mịn ảnh hưởng trực tiếp tới đường hô hấp.",
            "c) **Đúng**: Điện mặt trời áp mái tận dụng nguồn bức xạ vô tận, linh hoạt ở quy mô hộ gia đình/trường học và không phát thải khí nhà kính khi vận hành.",
            "d) **Đúng**: Các tấm pin mặt trời sau khi hết hạn sử dụng (khoảng 20–25 năm) chứa kim loại nặng và vật liệu bán dẫn; nếu không thu gom, tái chế đúng quy trình sẽ gây ô nhiễm môi trường nghiêm trọng.",
        ],
    },
    {
        "num": 9,
        "q": "Để hướng tới mục tiêu phát triển bền vững, nhiều quốc gia đang đẩy mạnh sử dụng năng lượng sóng biển, năng lượng gió và năng lượng Mặt Trời thay cho các lò đốt nhiên liệu hóa thạch truyền thống.",
        "summary": "Vòng năng lượng, ô nhiễm nhiên liệu hoá thạch và năng lượng tái tạo",
        "items": [
            ("a) Vòng năng lượng trên Trái Đất khép kín và được duy trì liên tục là nhờ nguồn năng lượng khổng lồ truyền tới từ Mặt Trời.", "Đúng"),
            ("b) Khí thải từ các khu công nghiệp đốt nhiên liệu hóa thạch chứa nhiều CO~2~, CO, NO,... khi hòa tan vào nước mưa sẽ tạo thành mưa acid phá hủy cây trồng và công trình.", "Đúng"),
            ("c) Năng lượng từ sóng biển và dòng sông là các dạng năng lượng tái tạo giúp giảm sự phụ thuộc vào nguồn nhiên liệu hóa thạch đang dần cạn kiệt.", "Đúng"),
            ("d) Công nghệ khai thác năng lượng sóng biển hiện nay đã rất đơn giản, chi phí bảo trì thấp và hoàn toàn không chịu tác động bởi sự ăn mòn của nước biển hay bão tố.", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Mặt Trời liên tục cung cấp nguồn năng lượng bức xạ khổng lồ duy trì mọi vòng chuyển hoá năng lượng trên Trái Đất.",
            "b) **Đúng**: Các khí thải oxide như SO~2~, NO~x~, CO~2~ khi hoà tan trong nước mưa làm giảm pH nước mưa, gây mưa acid ăn mòn công trình và huỷ hoại hệ sinh thái.",
            "c) **Đúng**: Sóng biển và thuỷ năng từ dòng sông là nguồn năng lượng tái tạo sạch, giúp thay thế dần nhiên liệu hoá thạch.",
            "d) **Sai**: Công nghệ khai thác năng lượng sóng biển còn phức tạp, chi phí đầu tư và bảo trì cao, thiết bị chịu tác động rất lớn từ sự ăn mòn của nước biển mặn và thời tiết khắc nghiệt (bão tố).",
        ],
    },
]

LY_SHORT = [
    {
        "num": 10,
        "q": "Một tia sáng truyền từ không khí (có chiết suất gần bằng 1) vào một khối thủy tinh trong suốt với góc tới i = 45° thì đo được góc khúc xạ r = 28°. Tính chiết suất n của khối thủy tinh này (làm tròn kết quả đến chữ số thập phân thứ hai).",
        "label": "Chiết suất thuỷ tinh (i = 45°, r = 28°)",
        "ans": "1,51",
        "sol": [
            "Áp dụng định luật khúc xạ ánh sáng: sin i / sin r = n.",
            "⇒ n = sin 45° / sin 28° ≈ 0,7071 / 0,4695 ≈ **1,51**.",
        ],
    },
    {
        "num": 11,
        "q": "Một tia sáng truyền từ không khí (có chiết suất gần bằng 1) vào một chất lỏng có chiết suất n = 1,5. Biết góc khúc xạ trong chất lỏng là r = 30°. Tính góc tới i của tia sáng (làm tròn kết quả đến chữ số thập phân thứ nhất, đơn vị độ).",
        "label": "Góc tới i (n = 1,5; r = 30°)",
        "ans": "48,6°",
        "sol": [
            "Áp dụng công thức: sin i / sin r = n ⇒ sin i = n × sin r = 1,5 × sin 30° = 1,5 × 0,5 = **0,75**.",
            "⇒ i = arcsin(0,75) ≈ **48,6°**.",
        ],
    },
    {
        "num": 12,
        "q": "Chiếu một tia sáng từ một chất lỏng trong suốt có chiết suất n~1~ ra ngoài không khí (có chiết suất n~2~ ≈ 1) với góc tới i = 30° thì đo được góc khúc xạ trong không khí là r = 48,6°. Tính chiết suất n~1~ của chất lỏng này (làm tròn kết quả đến chữ số thập phân thứ hai).",
        "label": "Chiết suất chất lỏng n~1~ (i = 30°, r = 48,6°)",
        "ans": "1,50",
        "sol": [
            "Áp dụng định luật khúc xạ: n~1~ × sin i = n~2~ × sin r.",
            "⇒ n~1~ = (n~2~ × sin r) / sin i = (1 × sin 48,6°) / sin 30° ≈ 0,7501 / 0,5 ≈ **1,50**.",
        ],
    },
    {
        "num": 13,
        "q": "Một tia sáng truyền từ nước (có chiết suất n~1~ = 4/3) vào một khối thủy tinh (có chiết suất n~2~ = 1,5), với góc tới i = 40°. Tính góc khúc xạ r của tia sáng trong khối thủy tinh (làm tròn kết quả đến chữ số thập phân thứ nhất, đơn vị độ).",
        "label": "Góc khúc xạ r (n~1~ = 4/3, n~2~ = 1,5, i = 40°)",
        "ans": "34,8°",
        "sol": [
            "Áp dụng: n~1~ × sin i = n~2~ × sin r ⇒ sin r = (n~1~ / n~2~) × sin i = ((4/3) / 1,5) × sin 40° = (8/9) × 0,6428 ≈ **0,5714**.",
            "⇒ r = arcsin(0,5714) ≈ **34,8°**.",
        ],
    },
    {
        "num": 14,
        "q": "Chiếu một tia sáng từ không khí (có chiết suất n~1~ ≈ 1) vào một khối nhựa trong suốt (có chiết suất n~2~ = 1,45) thì đo được góc khúc xạ trong khối nhựa là r = 25°. Tính góc tới i của tia sáng (làm tròn kết quả đến chữ số thập phân thứ nhất, đơn vị độ).",
        "label": "Góc tới i (n~2~ = 1,45, r = 25°)",
        "ans": "37,8°",
        "sol": [
            "Áp dụng: n~1~ × sin i = n~2~ × sin r ⇒ sin i = 1,45 × sin 25° ≈ 1,45 × 0,4226 ≈ **0,6128**.",
            "⇒ i = arcsin(0,6128) ≈ **37,8°**.",
        ],
    },
    {
        "num": 15,
        "q": "Một tia sáng truyền từ nước (có chiết suất n~1~ = 4/3) ra không khí (n~2~ ≈ 1). Tính góc tới hạn phản xạ toàn phần i~th~ tại mặt phân cách giữa nước và không khí (làm tròn kết quả đến chữ số thập phân thứ nhất, đơn vị độ).",
        "label": "Góc tới hạn i~th~ nước → không khí",
        "ans": "48,6°",
        "sol": [
            "Công thức góc tới hạn: sin i~th~ = n~2~ / n~1~ = 1 / (4/3) = **0,75**.",
            "⇒ i~th~ = arcsin(0,75) ≈ **48,6°**.",
        ],
    },
    {
        "num": 16,
        "q": "Một loại thủy tinh làm lõi sợi quang có chiết suất n~tt~ = 1,5 được đặt trong không khí (n~kk~ ≈ 1). Tính góc tới hạn phản xạ toàn phần i~th~ của tia sáng khi truyền từ thủy tinh ra không khí (làm tròn kết quả đến chữ số thập phân thứ nhất, đơn vị độ).",
        "label": "Góc tới hạn i~th~ thuỷ tinh (1,5) → không khí",
        "ans": "41,8°",
        "sol": [
            "Áp dụng: sin i~th~ = n~kk~ / n~tt~ = 1 / 1,5 = 2/3 ≈ **0,6667**.",
            "⇒ i~th~ = arcsin(2/3) ≈ **41,8°**.",
        ],
    },
    {
        "num": 17,
        "q": "Chiếu tia sáng từ một khối nhựa trong suốt ra không khí (n~kk~ ≈ 1) có góc tới hạn phản xạ toàn phần là i~th~ = 45°. Tính chiết suất n của khối nhựa đó (làm tròn kết quả đến chữ số thập phân thứ hai).",
        "label": "Chiết suất khối nhựa (i~th~ = 45°)",
        "ans": "1,41",
        "sol": [
            "Từ sin i~th~ = n~kk~ / n ⇒ n = 1 / sin 45° = √2 ≈ **1,41**.",
        ],
    },
    {
        "num": 18,
        "q": "Một sợi quang học gồm phần lõi có chiết suất n~1~ = 1,62 và lớp vỏ bọc có chiết suất n~2~ = 1,48. Tính góc tới hạn phản xạ toàn phần i~th~ tại mặt phân cách giữa lõi và vỏ sợi quang (làm tròn kết quả đến chữ số thập phân thứ nhất, đơn vị độ).",
        "label": "Góc tới hạn i~th~ lõi (1,62) → vỏ (1,48)",
        "ans": "66,0°",
        "sol": [
            "Áp dụng: sin i~th~ = n~2~ / n~1~ = 1,48 / 1,62 ≈ **0,9136**.",
            "⇒ i~th~ = arcsin(1,48 / 1,62) ≈ **66,0°**.",
        ],
    },
]

LY_ESSAY = [
    {
        "num": 1,
        "title": "Ánh sáng đơn sắc qua lăng kính & màu sắc váy trắng dưới đèn đỏ",
        "q": "Trong một buổi biểu diễn văn nghệ trên sân khấu, người ta dùng một đèn chiếu phát ra ánh sáng trắng chiếu qua một tấm kính lọc màu đỏ để tạo ánh sáng đỏ chiếu lên sân khấu. Một ca sĩ mặc chiếc váy màu trắng đứng dưới ánh đèn này.\na) Ánh sáng chiếu tới ca sĩ là ánh sáng đơn sắc hay ánh sáng trắng? Nếu cho chùm sáng này đi qua một lăng kính thì nó có bị tán sắc thành nhiều màu khác nhau không? Vì sao?\nb) Lúc này khán giả sẽ thấy chiếc váy của ca sĩ có màu gì? Giải thích.",
        "lines": 6,
        "sol": [
            "**a)** Ánh sáng chiếu tới ca sĩ là **ánh sáng đơn sắc màu đỏ** (vì tấm kính lọc màu đỏ chỉ cho ánh sáng đỏ đi qua và hấp thụ các màu còn lại).",
            "• Nếu cho chùm sáng đỏ này đi qua một lăng kính thì nó **không bị tán sắc** thành nhiều màu khác nhau, chỉ bị lệch về phía đáy lăng kính. _Giải thích:_ Ánh sáng đơn sắc chỉ có một màu nhất định, không phải là hỗn hợp của nhiều ánh sáng màu nên không bị tán sắc.",
            "**b)** Khán giả sẽ thấy chiếc váy của ca sĩ có **màu đỏ**.",
            "• _Giải thích:_ Vật màu trắng có khả năng tán xạ (phản xạ) tốt hầu hết mọi ánh sáng màu chiếu tới nó. Khi chiếu ánh sáng đỏ vào váy trắng, chiếc váy phản xạ ánh sáng đỏ tới mắt khán giả nên ta nhìn thấy váy có màu đỏ.",
        ],
    },
    {
        "num": 2,
        "title": "Màu sắc trang phục cầu thủ và sân cỏ dưới ánh sáng trắng & xanh lục",
        "q": "Một cầu thủ mặc bộ quần áo thi đấu gồm áo màu đỏ và quần màu trắng đứng trên sân cỏ màu xanh lục.\na) Vào ban ngày, dưới ánh sáng Mặt Trời (ánh sáng trắng), vì sao mắt ta nhìn thấy áo có màu đỏ, quần có màu trắng và mặt sân có màu xanh lục?\nb) Vào ban đêm, nếu sân vận động tắt hết đèn trắng và chỉ chiếu duy nhất ánh sáng đơn sắc màu xanh lục lên sân, lúc này mắt ta sẽ thấy áo, quần của cầu thủ và mặt cỏ có màu gì? Giải thích.",
        "lines": 6,
        "sol": [
            "**a)** Dưới ánh sáng trắng (chứa đầy đủ các ánh sáng màu):",
            "• Áo màu đỏ phản xạ mạnh ánh sáng đỏ và hấp thụ các màu còn lại nên mắt thấy màu đỏ.",
            "• Quần màu trắng phản xạ đều tất cả các ánh sáng màu trong ánh sáng trắng nên mắt thấy màu trắng.",
            "• Mặt sân cỏ màu xanh lục phản xạ mạnh ánh sáng xanh lục và hấp thụ các màu còn lại nên mắt thấy màu xanh lục.",
            "**b)** Khi chỉ chiếu duy nhất ánh sáng đơn sắc màu xanh lục:",
            "• **Áo màu đỏ → thấy màu đen (gần như đen)**: vì vật màu đỏ hấp thụ ánh sáng màu xanh lục, hầu như không có ánh sáng phản xạ vào mắt.",
            "• **Quần màu trắng → thấy màu xanh lục**: vì vật màu trắng phản xạ tốt ánh sáng xanh lục chiếu tới nó.",
            "• **Mặt sân cỏ màu xanh lục → vẫn thấy màu xanh lục**: vì mặt cỏ phản xạ mạnh ánh sáng màu xanh lục.",
        ],
    },
    {
        "num": 3,
        "title": "Dải màu vàng, cam trên áo bảo hộ lao động ban đêm",
        "q": "Để đảm bảo an toàn cho công nhân làm việc vào ban đêm ở các công trường, người ta thường may thêm các dải màu vàng hoặc màu cam trên áo bảo hộ lao động. Em hãy giải thích vì sao vào ban đêm, khi có ánh đèn pha ô tô (ánh sáng trắng) chiếu vào, người lái xe lại nhìn thấy các dải màu vàng, cam này rất rõ, còn nếu chiếu ánh sáng đơn sắc màu xanh lam vào thì các dải này lại trông gần như màu đen?",
        "lines": 5,
        "sol": [
            "• **Khi đèn pha ô tô (ánh sáng trắng) chiếu vào:** Trong ánh sáng trắng có chứa đầy đủ các ánh sáng màu (trong đó có ánh sáng vàng và cam). Các dải màu vàng, cam phản xạ mạnh ánh sáng màu vàng, cam tới mắt người lái xe nên hiện lên rất sáng và nổi bật trên nền tối.",
            "• **Khi chiếu ánh sáng đơn sắc màu xanh lam vào:** Các dải màu vàng, cam chỉ phản xạ tốt ánh sáng màu vàng/cam và **hấp thụ mạnh ánh sáng màu xanh lam**. Do hầu như không có ánh sáng phản xạ từ dải màu tới mắt nên ta thấy các dải này trông gần như **màu đen**.",
        ],
    },
    {
        "num": 4,
        "title": "Màu sắc hoa hướng dương, lá xanh và bình trắng dưới đèn vàng",
        "q": "Một bình hoa đặt trên bàn gồm những bông hoa hướng dương màu vàng, cành lá màu xanh lục và cắm trong một chiếc bình màu trắng.\na) Dưới ánh sáng ban ngày (ánh sáng trắng), vì sao mắt ta nhận biết được hoa màu vàng, lá màu xanh lục và bình màu trắng?\nb) Vào buổi tối, nếu ta tắt hết đèn trong phòng và chỉ bật một chiếc đèn ngủ phát ra ánh sáng đơn sắc màu vàng chiếu vào bình hoa, lúc này mắt ta sẽ nhìn thấy hoa, lá và chiếc bình có màu gì? Giải thích.",
        "lines": 6,
        "sol": [
            "**a)** Dưới ánh sáng trắng (gồm nhiều ánh sáng màu): hoa hướng dương phản xạ ánh sáng màu vàng (hấp thụ các màu khác) nên có màu vàng; cành lá phản xạ ánh sáng màu xanh lục nên có màu xanh lục; chiếc bình trắng phản xạ tốt mọi ánh sáng màu trong ánh sáng trắng nên có màu trắng.",
            "**b)** Khi chỉ chiếu ánh sáng đơn sắc màu vàng:",
            "• **Hoa hướng dương màu vàng → vẫn thấy màu vàng**: vì cánh hoa vàng phản xạ mạnh ánh sáng màu vàng.",
            "• **Cành lá màu xanh lục → thấy màu đen (gần như đen)**: vì lá màu xanh lục hấp thụ ánh sáng màu vàng, hầu như không phản xạ ánh sáng vào mắt.",
            "• **Chiếc bình màu trắng → thấy màu vàng**: vì vật màu trắng phản xạ tốt ánh sáng màu vàng chiếu tới nó.",
        ],
    },
    {
        "num": 5,
        "title": "Màu sắc quân cờ, tờ giấy trắng và bìa vở dưới ánh sáng trắng & xanh lục",
        "q": "Trên bàn học của bạn Nam có đặt một quân cờ màu cam, một tờ giấy trắng và một quyển vở bìa màu tím.\na) Dưới ánh sáng đèn học phát ra ánh sáng trắng, vì sao mắt Nam nhìn thấy quân cờ có màu đỏ, tờ giấy có màu trắng và bìa vở có màu xanh lục?\nb) Nếu tắt đèn trắng và chỉ bật đèn chiếu ánh sáng đơn sắc màu xanh lục lên bàn học, lúc này mắt Nam sẽ thấy quân cờ, tờ giấy và bìa vở có màu gì? Giải thích.",
        "lines": 6,
        "sol": [
            "_(Lưu ý về đề gốc: Câu dẫn ghi quân cờ màu cam, bìa vở màu tím; câu a) lại hỏi quân cờ màu đỏ, bìa vở màu xanh lục. Dưới đây giải thích rõ cho cả hai trường hợp để giáo viên và học sinh tiện đối chiếu.)_",
            "**a)** Dưới ánh sáng trắng (chứa đầy đủ các ánh sáng màu): mỗi vật có màu nào là do nó **phản xạ mạnh ánh sáng màu đó** vào mắt ta và hấp thụ các ánh sáng màu còn lại (quân cờ phản xạ ánh sáng màu cam/đỏ; bìa vở phản xạ ánh sáng màu tím/xanh lục); còn **tờ giấy màu trắng** phản xạ đều tất cả các ánh sáng màu có trong ánh sáng trắng nên mắt thấy màu trắng.",
            "**b)** Khi chỉ chiếu ánh sáng đơn sắc màu xanh lục:",
            "• **Quân cờ (màu cam hoặc đỏ) → thấy màu đen**: vì hấp thụ ánh sáng xanh lục, hầu như không có ánh sáng phản xạ.",
            "• **Tờ giấy trắng → thấy màu xanh lục**: vì vật màu trắng phản xạ tốt ánh sáng màu xanh lục chiếu tới nó.",
            "• **Bìa vở:** Nếu bìa vở **màu tím** (theo câu dẫn) → **thấy màu đen** (vì hấp thụ ánh sáng xanh lục); nếu bìa vở **màu xanh lục** (theo câu a) → **vẫn thấy màu xanh lục** (vì phản xạ mạnh ánh sáng xanh lục).",
        ],
    },
]


# ==============================================================================
# CHỦ ĐỀ 3: VẬT SỐNG (SINH HỌC)
# ==============================================================================

SINH_THEORY_STUDENT = [
    "**Bài 36: Khái quát về di truyền học.**",
    "• Một số kí hiệu: P: cặp bố mẹ thế hệ xuất phát; ×: kí hiệu phép lai; G: giao tử; ♀: con cái; ♂: con đực; F: thế hệ con (F~1~: thế hệ con lai đời thứ nhất; F~2~: thế hệ con sinh ra từ F~1~ tự thụ phấn hoặc giao phấn giữa các cá thể F~1~,...).",
    "**Bài 37: Các quy luật di truyền của Mendel.**",
    "– Nội dung quy luật phân li độc lập: Các cặp nhân tố di truyền (cặp allele) quy định các tính trạng khác nhau. Trong quá trình hình thành giao tử, cặp allele này phân li độc lập với cặp allele khác.",
    "– Sơ đồ lai 2 cặp tính trạng: ........................................................................................................",
    "**Bài 38: Nucleic acid và gene.**",
    "**1. Khái niệm gene:** Gene là một đoạn của phân tử DNA mang thông tin mã hóa cho một sản phẩm xác định là RNA hoặc chuỗi polypeptide.",
    "**2. Chức năng của phân tử DNA:** Lưu trữ, bảo quản và truyền đạt thông tin di truyền.",
    "**3. Ribonucleic acid (RNA):**",
    "• _Kích thước và cấu trúc hoá học:_ RNA là đại phân tử sinh học nhưng kích thước và khối lượng thường nhỏ hơn DNA; cấu tạo từ C, H, O, N, P theo nguyên tắc đa phân mà đơn phân là 4 loại nucleotide: A, U, G, C (hàng trăm đến hàng nghìn đơn phân).",
    "• _Các loại RNA trong tế bào:_ **mRNA** (trực tiếp làm khuôn cho quá trình tổng hợp chuỗi polypeptide); **tRNA** (vận chuyển amino acid đến ribosome tổng hợp chuỗi polypeptide); **rRNA** (kết hợp với protein cấu thành nên ribosome – nơi tổng hợp chuỗi polypeptide).",
    "• _So sánh RNA và DNA:_ Số mạch đơn: RNA thường có cấu trúc 1 mạch; DNA thường có cấu trúc 2 mạch. Đơn phân: RNA gồm ..............................; DNA gồm ..............................",
    "**Bài 39: Tái bản DNA và phiên mã tạo RNA**",
    "**I – Quá trình tái bản DNA:** Diễn ra trong nhân tế bào ở sinh vật nhân thực (hoặc vùng nhân ở sinh vật nhân sơ), trước khi tế bào bước vào giai đoạn phân chia.",
    "  – Kết quả: ....................................................................................................................................",
    "  – Ý nghĩa: ....................................................................................................................................",
    "**II – Quá trình phiên mã:** Phiên mã là quá trình tổng hợp các phân tử RNA dựa trên trình tự polynucleotide của gene (DNA). Diễn ra trong nhân tế bào (sinh vật nhân thực) hoặc vùng nhân (sinh vật nhân sơ).",
    "  – Kết quả: ....................................................................................................................................",
    "**Bài 40: Dịch mã và mối quan hệ từ gene đến tính trạng**",
    "**I – Mã di truyền là gì?**",
    "  – Khái niệm: .................................................................................................................................",
    "  – Có 64 loại codon được hình thành từ 4 loại ribonucleotide (A, U, G, C): 61 codon quy định 20 loại amino acid; 3 codon kết thúc (...................) không mã hoá amino acid; codon ......... vừa là codon mở đầu vừa mã hoá amino acid methionine (Met).",
    "  – Trình tự mã di truyền trên gene và bản phiên mã (mRNA) quy định thành phần và trình tự amino acid trên chuỗi polypeptide, từ đó quy định thành phần và cấu trúc của protein.",
    "**III – Quá trình dịch mã:**",
    "  – Khái niệm: .................................................................................................................................",
    "  – Vị trí diễn ra: ở tế bào chất. Thời điểm diễn ra: khi tế bào có nhu cầu về sản phẩm do gene quy định.",
    "  – Các thành phần tham gia: ..........................................................................................................",
    "  – Sơ đồ mối quan hệ: Gene → mRNA → Protein → Tính trạng.",
    "  – Ý nghĩa di truyền của mối quan hệ giữa gene và tính trạng: ......................................................",
    "**Bài 41: Đột biến gene**",
    "  – Khái niệm: .................................................................................................................................",
    "  – Phân loại: Một số dạng đột biến liên quan tới một cặp nucleotide điển hình gồm mất một cặp nucleotide, thêm một cặp nucleotide, thay thế một cặp nucleotide.",
    "  – Đột biến gene có thể có lợi, có hại hoặc trung tính (phụ thuộc chức năng gene và điều kiện môi trường bên trong, bên ngoài cơ thể).",
]

SINH_THEORY_ANSWERS = [
    "**Bài 37 – Sơ đồ lai 2 cặp tính trạng (Mendel):** P~t/c~: AABB (Vàng, trơn) × aabb (Xanh, nhăn) → G~P~: AB ; ab → F~1~: 100% AaBb (Vàng, trơn). Cho F~1~ × F~1~: AaBb × AaBb → F~2~ có tỉ lệ kiểu hình **9 vàng, trơn : 3 vàng, nhăn : 3 xanh, trơn : 1 xanh, nhăn**.",
    "**Bài 38 – Đơn phân của RNA và DNA:** RNA gồm 4 loại nucleotide là **A, U, G, C**; DNA gồm 4 loại nucleotide là **A, T, G, C**.",
    "**Bài 39 – Tái bản DNA:** _Kết quả:_ Từ 1 phân tử DNA mẹ tạo ra 2 phân tử DNA con giống hệt nhau và giống DNA mẹ (mỗi DNA con có 1 mạch cũ và 1 mạch mới tổng hợp). _Ý nghĩa:_ Đảm bảo truyền đạt thông tin di truyền ổn định qua các thế hệ tế bào và cơ thể.",
    "**Bài 39 – Phiên mã:** _Kết quả:_ Tạo ra các phân tử RNA (mRNA, tRNA, rRNA) mạch đơn có trình tự nucleotide bổ sung với mạch khuôn của gene (DNA).",
    "**Bài 40 – Mã di truyền:** _Khái niệm:_ Là trình tự sắp xếp các nucleotide trong gene (hoặc trên mRNA) quy định trình tự sắp xếp các amino acid trong chuỗi polypeptide (cứ 3 nucleotide kế tiếp tạo thành 1 bộ ba / codon). • 3 codon kết thúc: **UAA, UAG, UGA**. • Codon mở đầu: **AUG** (mã hoá Methionine – Met).",
    "**Bài 40 – Dịch mã:** _Khái niệm:_ Là quá trình tổng hợp chuỗi polypeptide (protein) dựa trên trình tự nucleotide của mRNA. _Vị trí:_ Tế bào chất (lưu ý: đề gốc trang 11 in nhầm chữ 'phiên mã' ở mục III, phải là **quá trình dịch mã** diễn ra ở tế bào chất). _Thành phần tham gia:_ mRNA, tRNA, ribosome, các amino acid tự do và các enzyme. _Ý nghĩa mối quan hệ Gene → mRNA → Protein → Tính trạng:_ Thông tin di truyền chứa trong trình tự nucleotide của gene quy định trình tự amino acid của protein, từ đó biểu hiện thành tính trạng của cơ thể.",
    "**Bài 41 – Đột biến gene:** _Khái niệm:_ Là những biến đổi trong cấu trúc của gene, liên quan đến một hoặc một số cặp nucleotide tại một điểm nào đó trên phân tử DNA.",
]

SINH_MCQ = [
    {
        "num": 1,
        "q": "Đặc điểm về hình thái, cấu tạo, sinh lí của một cơ thể sinh vật được gọi là",
        "opts": [
            "A. kiểu gene.",
            "B. tính trạng.",
            "C. biến dị tổ hợp.",
            "D. cặp allele.",
        ],
        "ans": "B",
        "sol": [
            "**Tính trạng** là những đặc điểm cụ thể về hình thái, cấu tạo, sinh lí của một cơ thể sinh vật → chọn **B**.",
        ],
    },
    {
        "num": 2,
        "q": "Trong thí nghiệm lai một cặp tính trạng của Mendel, tính trạng biểu hiện ngay ở thế hệ F~1~ (khi lai bố mẹ thuần chủng khác nhau về một cặp tính trạng tương phản) được gọi là",
        "opts": [
            "A. tính trạng lặn.",
            "B. tính trạng trội.",
            "C. kiểu gene đồng hợp.",
            "D. biến dị tổ hợp.",
        ],
        "ans": "B",
        "sol": [
            "Tính trạng được biểu hiện ngay ở thế hệ F~1~ khi lai bố mẹ thuần chủng tương phản gọi là **tính trạng trội** → chọn **B**.",
        ],
    },
    {
        "num": 3,
        "q": "Trong phép lai một cặp tính trạng của Mendel, khi lai hai cơ thể thuần chủng khác nhau về một cặp tính trạng tương phản, thế hệ F~1~ thu được có đặc điểm là",
        "opts": [
            "A. đồng tính về một bên bố hoặc mẹ (tính trạng trội).",
            "B. phân tính theo tỉ lệ 1 trội : 1 lặn.",
            "C. phân tính theo tỉ lệ 3 trội : 1 lặn.",
            "D. biểu hiện trung gian ở tất cả các cá thể.",
        ],
        "ans": "A",
        "sol": [
            "Khi lai hai cơ thể thuần chủng tương phản (AA × aa), thế hệ F~1~ (100% Aa) **đồng tính về một bên bố hoặc mẹ (biểu hiện tính trạng trội)** → chọn **A**.",
        ],
    },
    {
        "num": 4,
        "q": "Trong phép lai hai cặp tính trạng thuần chủng của Mendel (hạt vàng, trơn lai với hạt xanh, nhăn), tỉ lệ kiểu hình thu được ở thế hệ F~2~ là",
        "opts": [
            "A. 3 : 1.",
            "B. 1 : 2 : 1.",
            "C. 9 : 3 : 3 : 1.",
            "D. 1 : 1 : 1 : 1.",
        ],
        "ans": "C",
        "sol": [
            "Theo quy luật phân li độc lập của Mendel, tỉ lệ kiểu hình ở F~2~ là (3 : 1) × (3 : 1) = **9 : 3 : 3 : 1** → chọn **C**.",
        ],
    },
    {
        "num": 5,
        "q": "Đơn phân cấu tạo nên phân tử DNA là",
        "opts": [
            "A. amino acid.",
            "B. Polypeptide",
            "C. nucleotide.",
            "D. peptide",
        ],
        "ans": "C",
        "sol": [
            "Phân tử DNA cấu tạo theo nguyên tắc đa phân, đơn phân là các **nucleotide** (4 loại: A, T, G, C) → chọn **C**.",
        ],
    },
    {
        "num": 6,
        "q": "Mỗi gene là một đoạn của phân tử DNA có chức năng",
        "opts": [
            "A. cung cấp năng lượng trực tiếp cho tế bào hoạt động.",
            "B. vận chuyển các chất dinh dưỡng qua màng tế bào.",
            "C. mang thông tin di truyền quy định một loại sản phẩm nhất định (RNA hoặc chuỗi polypeptide).",
            "D. xúc tác cho tất cả các phản ứng hoá học trong cơ thể.",
        ],
        "ans": "C",
        "sol": [
            "Theo khái niệm SGK KHTN 9, mỗi gene là một đoạn của phân tử DNA **mang thông tin di truyền quy định một loại sản phẩm xác định là RNA hoặc chuỗi polypeptide** → chọn **C**.",
        ],
    },
    {
        "num": 7,
        "q": "Loại nucleotide có ở RNA và **không** có ở DNA là:",
        "opts": [
            "A. Adenine.",
            "B. Thymine.",
            "C. Cytosine.",
            "D. Uracil.",
        ],
        "ans": "D",
        "sol": [
            "RNA gồm 4 loại nucleotide A, U, G, C; DNA gồm A, T, G, C. Do đó loại nucleotide chỉ có ở RNA mà không có ở DNA là **Uracil (U)** → chọn **D**.",
        ],
    },
    {
        "num": 8,
        "q": "Loại RNA nào dưới đây có vai trò truyền đạt thông tin quy định cấu trúc của protein cần tổng hợp?",
        "opts": [
            "A. tRNA.",
            "B. mRNA.",
            "C. rRNA.",
            "D. Không có RNA nào.",
        ],
        "ans": "B",
        "sol": [
            "**mRNA** (RNA thông tin) làm khuôn trực tiếp truyền đạt thông tin di truyền từ DNA đến ribosome để tổng hợp chuỗi polypeptide/protein → chọn **B**.",
        ],
    },
    {
        "num": 9,
        "q": "Kí hiệu của phân tử RNA thông tin là",
        "opts": [
            "A. mRNA.",
            "B. rRNA.",
            "C. tRNA.",
            "D. RNA.",
        ],
        "ans": "A",
        "sol": [
            "RNA thông tin (messenger RNA) có kí hiệu là **mRNA** → chọn **A**.",
        ],
    },
    {
        "num": 10,
        "q": "Xét các đoạn gene I, II, III sau:\n  Gene I:   3'–AGTTGA–  /  5'–TCAACT–\n  Gene II:  3'–AGCTGA–  /  5'–TCGACT–\n  Gene III: 3'–GAGCTGA–  /  5'–CTCGACT–\nTừ gene II sang gene III là dạng đột biến nào?",
        "opts": [
            "A. Thay thế 2 cặp nucleotide.",
            "B. Thêm 1 cặp nucleotide.",
            "C. Đảo vị trí của 2 cặp nucleotide.",
            "D. Mất 2 cặp nucleotide.",
        ],
        "ans": "B",
        "sol": [
            "So sánh Gene II (6 cặp nucleotide: AGCTGA / TCGACT) với Gene III (7 cặp nucleotide: **G**AGCTGA / **C**TCGACT), thấy Gene III được **thêm 1 cặp nucleotide G–C** ở vị trí đầu tiên → chọn **B**.",
        ],
    },
    {
        "num": 11,
        "q": "(Sử dụng dữ kiện các đoạn gene I, II, III ở Câu 10) Hậu quả của đột biến từ gene I sang gene II là",
        "opts": [
            "A. làm thay đổi tất cả các amino acid.",
            "B. làm thay đổi 1 amino acid.",
            "C. làm thay đổi một số amino acid.",
            "D. làm thay đổi 2 amino acid.",
        ],
        "ans": "B",
        "sol": [
            "So sánh Gene I (AG**T**TGA / TC**A**ACT) và Gene II (AG**C**TGA / TC**G**ACT): đây là đột biến **thay thế 1 cặp nucleotide (T–A bằng C–G)** ở bộ ba thứ nhất.",
            "Đột biến thay thế 1 cặp nucleotide chỉ ảnh hưởng đến đúng 1 bộ ba chứa nó (không làm dịch khung đọc) nên theo kiến thức KHTN 9 sẽ **làm thay đổi 1 amino acid** (nhiều nhất 1 amino acid) → chọn **B**.",
        ],
    },
]

SINH_TF = [
    {
        "num": 12,
        "q": "Cho sơ đồ thể hiện quá trình truyền đạt thông tin di truyền như sau:",
        "img": IMG_CENTRAL_DOGMA,
        "summary": "Sơ đồ truyền đạt thông tin di truyền DNA – RNA – Protein",
        "items": [
            ("a) (1) là cơ chế truyền đạt thông tin di truyền từ gene ra tế bào chất.", "Sai"),
            ("b) (2) và (4) là cơ chế biểu hiện thông tin di truyền thành kiểu hình.", "Đúng"),
            ("c) Nguyên tắc bổ sung được thể hiện ở cả 4 cơ chế.", "Đúng"),
            ("d) Nếu protein bị biến tính chắc chắn đã sai sót xảy ra ở quá trình (4).", "Sai"),
        ],
        "sol": [
            "_(Trong sơ đồ: (1) Tái bản DNA; (2) Phiên mã; (3) Phiên mã ngược; (4) Dịch mã.)_",
            "a) **Sai**: (1) là tái bản DNA giúp truyền đạt thông tin di truyền qua các thế hệ tế bào/cơ thể; cơ chế truyền thông tin từ gene ra tế bào chất là (2) phiên mã.",
            "b) **Đúng**: Quá trình phiên mã (2) và dịch mã (4) tổng hợp nên protein, từ đó biểu hiện thành tính trạng/kiểu hình của cơ thể.",
            "c) **Đúng**: Cả 4 cơ chế đều diễn ra theo nguyên tắc bổ sung (tái bản DNA: A–T, G–C; phiên mã: A–U, T–A, G–C, C–G; phiên mã ngược: A–T, U–A, G–C, C–G; dịch mã: codon trên mRNA khớp anticodon trên tRNA theo A–U, G–C).",
            "d) **Sai**: Protein bị biến tính hoặc sai hỏng cấu trúc có thể do sai sót ở tái bản/đột biến gene (1), phiên mã (2), dịch mã (4), hoặc do tác nhân môi trường (nhiệt độ cao, pH, hoá chất) làm hỏng cấu trúc không gian của protein.",
        ],
    },
    {
        "num": 13,
        "q": "Các nhận định sau đây về quá trình tái bản DNA đúng hay sai?",
        "summary": "Các nhận định về quá trình tái bản DNA",
        "items": [
            ("a) Mạch DNA mới được tổng hợp dựa trên mạch đơn của DNA làm khuôn.", "Đúng"),
            ("b) Phân tử DNA mới giống phân tử DNA ban đầu chỉ nhờ nguyên tắc bổ sung.", "Sai"),
            ("c) Quá trình tái bản DNA diễn ra trong nhân tế bào ở sinh vật nhân thực.", "Đúng"),
            ("d) Quá trình tái bản DNA diễn ra ở kì trung gian (trước khi tế bào phân chia).", "Đúng"),
        ],
        "sol": [
            "a) **Đúng**: Hai mạch đơn của DNA mẹ tách nhau ra và mỗi mạch làm khuôn để tổng hợp mạch mới tương ứng.",
            "b) **Sai**: Phân tử DNA con giống DNA mẹ là nhờ đồng thời **nguyên tắc bổ sung** và **nguyên tắc bán bảo toàn (giữ lại một nửa / khuôn mẫu)**.",
            "c) **Đúng**: Ở sinh vật nhân thực, quá trình tái bản DNA chủ yếu diễn ra trong nhân tế bào.",
            "d) **Đúng**: Tái bản DNA diễn ra ở kì trung gian, ngay trước khi tế bào bước vào giai đoạn phân chia.",
        ],
    },
    {
        "num": 14,
        "q": "Một gene có tổng số nucleotide là 2400. Gene có số liên kết hydrogene trong các cặp A–T bằng số liên kết hydrogene trong các cặp G–C trong gene. Gene bị đột biến thay thế hai cặp A–T bằng hai cặp G–C.",
        "summary": "Gene 2400 nu bị đột biến thay thế 2 cặp A–T bằng 2 cặp G–C",
        "items": [
            ("a) Đột biến này làm tăng tổng số nucleotide của gene.", "Sai"),
            ("b) Đột biến này làm tăng số liên kết hydrogene của gene.", "Đúng"),
            ("c) Đột biến này là đột biến điểm.", "Sai"),
            ("d) Đột biến gene thường gây hại cho sinh vật vì làm phá vỡ sự hài hòa trong kiểu gene.", "Đúng"),
        ],
        "sol": [
            "a) **Sai**: Đột biến thay thế cặp nucleotide không làm thay đổi tổng số nucleotide của gene (vẫn bằng 2400).",
            "b) **Đúng**: Mỗi cặp A–T có 2 liên kết hydrogen, mỗi cặp G–C có 3 liên kết hydrogen. Thay 2 cặp A–T bằng 2 cặp G–C làm số liên kết hydrogen tăng thêm 2 × (3 – 2) = **2 liên kết**.",
            "c) **Sai**: Đột biến điểm chỉ liên quan tới **một** cặp nucleotide; ở đây đột biến liên quan đến **hai** cặp nucleotide nên không phải đột biến điểm.",
            "d) **Đúng**: Đa số đột biến gene là có hại vì làm phá vỡ sự thống nhất, hài hoà trong kiểu gene đã được chọn lọc tự nhiên duy trì lâu dài.",
        ],
    },
    {
        "num": 15,
        "q": "Xét các phát biểu sau:",
        "summary": "7 phát biểu về đột biến gene, tái bản DNA, phiên mã, dịch mã",
        "items": [
            ("a) Đột biến gene là những biến đổi trong cấu trúc của gene, liên quan đến một hoặc một số cặp nucleotide.", "Đúng"),
            ("b) Quá trình tái bản DNA diễn ra theo nguyên tắc bổ sung và nguyên tắc bán bảo toàn, giúp truyền đạt thông tin di truyền qua các thế hệ tế bào.", "Đúng"),
            ("c) Sự thay đổi trình tự nucleotide của gene có thể làm thay đổi trình tự amino acid trong chuỗi polypeptide do gene đó quy định.", "Đúng"),
            ("d) Nếu một đoạn mạch khuôn của phân tử DNA có trình tự như sau: –G–A–T–T–C–A– thì mạch mới được tổng hợp bổ sung với đoạn mạch này (theo nguyên tắc bổ sung) có trình tự là: –C–T–A–A–G–T–", "Đúng"),
            ("e) Trong mã di truyền, mỗi bộ ba nucleotide (codon) trên tRNA quy định một loại amino acid (trừ các bộ ba kết thúc).", "Sai"),
            ("f) Trình tự các nucleotide trên gene quy định trình tự các nucleotide trên mRNA qua phiên mã, từ đó quy định trình tự các amino acid trong phân tử protein qua dịch mã.", "Đúng"),
            ("g) Một đoạn mạch đơn của phân tử DNA có trình tự các nucleotide là 3'–T–G–A–C–G–T–5'. Khi phiên mã, đoạn mạch RNA được tạo ra từ đoạn gene trên có trình tự các nucleotide là 5'–A–C–T–G–C–A–3'", "Sai"),
        ],
        "sol": [
            "a) **Đúng**: Đúng theo định nghĩa đột biến gene trong SGK KHTN 9.",
            "b) **Đúng**: Tái bản DNA theo nguyên tắc bổ sung và bán bảo toàn giúp truyền đạt ổn định thông tin di truyền qua các thế hệ tế bào.",
            "c) **Đúng**: Trình tự nucleotide của gene quy định trình tự codon trên mRNA, từ đó quy định trình tự amino acid trong chuỗi polypeptide.",
            "d) **Đúng**: Theo nguyên tắc bổ sung trong tái bản DNA (G–C, A–T, T–A, C–G): mạch khuôn –G–A–T–T–C–A– tạo mạch mới –C–T–A–A–G–T–.",
            "e) **Sai**: Mỗi bộ ba mã sao (**codon**) nằm trên **mRNA** (còn trên tRNA là bộ ba đối mã **anticodon**).",
            "f) **Đúng**: Thể hiện đúng mối quan hệ Gene (phiên mã) → mRNA (dịch mã) → Protein.",
            "g) **Sai**: Trong RNA không có Thymine (T) mà thay bằng Uracil (U). Đoạn mạch RNA đúng phải là **5'–A–C–U–G–C–A–3'** (A trên mạch khuôn bắt cặp với U, T trên mạch khuôn bắt cặp với A).",
        ],
    },
]

SINH_SHORT = [
    {
        "num": 16,
        "q": "Điền vào chỗ trống.\nTừ 4 loại nucleotide là A, U, G và C tạo ra được số bộ ba mã di truyền là ..............................",
        "label": "Số bộ ba mã di truyền từ 4 loại nu (A, U, G, C)",
        "ans": "64",
        "sol": [
            "Mỗi bộ ba mã di truyền (codon) gồm 3 nucleotide, mỗi vị trí có 4 cách chọn (A, U, G, C) ⇒ số bộ ba tạo ra là 4^3^ = **64** bộ ba.",
        ],
    },
    {
        "num": 17,
        "q": "Hoàn thành thông tin dưới đây.\nBộ ba mã di truyền mở đầu cho quá trình dịch mã có trình tự là 5' ............... 3'.",
        "label": "Bộ ba mã di truyền mở đầu (5'→3')",
        "ans": "AUG",
        "sol": [
            "Bộ ba mã di truyền mở đầu cho quá trình dịch mã là **5'–AUG–3'** (quy định amino acid mở đầu Methionine – Met).",
        ],
    },
    {
        "num": 18,
        "q": "Cho một phân tử mRNA có trình tự như sau:\n5' AUG GUU AAU CAU UAC UGU AGC UGA 3'\nCó bao nhiêu amino acid trong chuỗi polypeptide được dịch mã từ phân tử RNA trên?",
        "label": "Số amino acid từ mRNA (8 bộ ba gồm UGA)",
        "ans": "7",
        "sol": [
            "Phân tử mRNA trên gồm 8 bộ ba: (1) AUG – (2) GUU – (3) AAU – (4) CAU – (5) UAC – (6) UGU – (7) AGC – (8) UGA.",
            "Trong đó bộ ba cuối cùng **UGA** là bộ ba kết thúc (không mã hoá amino acid).",
            "Do đó chuỗi polypeptide được dịch mã (chuỗi mới tổng hợp) gồm **7** amino acid (nếu tính chuỗi hoàn chỉnh sau khi cắt bỏ amino acid mở đầu Met là 6).",
        ],
    },
]

SINH_ESSAY = [
    {
        "num": 1,
        "title": "Mã di truyền (mã mở đầu, mã kết thúc) & các loại RNA",
        "q": "a) Mã di truyền là gì? Viết kí hiệu mã mở đầu, mã kết thúc.\nb) Có những loại RNA nào, chức năng mỗi loại?",
        "lines": 6,
        "sol": [
            "**a) Mã di truyền:**",
            "• _Khái niệm:_ Mã di truyền là trình tự sắp xếp các nucleotide trong gene (hay trên mRNA) quy định trình tự sắp xếp các amino acid trong chuỗi polypeptide của protein. Mã di truyền là mã bộ ba (cứ 3 nucleotide kế tiếp nhau mã hoá cho 1 amino acid).",
            "• _Kí hiệu mã mở đầu:_ **5'–AUG–3'** (mã hoá amino acid Methionine).",
            "• _Kí hiệu 3 mã kết thúc:_ **5'–UAA–3'**, **5'–UAG–3'**, **5'–UGA–3'** (không mã hoá amino acid, báo hiệu kết thúc quá trình dịch mã).",
            "**b) Các loại RNA và chức năng:**",
            "• **mRNA (RNA thông tin):** Trực tiếp làm khuôn cho quá trình dịch mã tổng hợp chuỗi polypeptide.",
            "• **tRNA (RNA vận chuyển):** Vận chuyển các amino acid tự do đến ribosome để lắp ráp thành chuỗi polypeptide.",
            "• **rRNA (RNA ribosome):** Kết hợp với protein cấu tạo nên ribosome – nơi diễn ra quá trình tổng hợp chuỗi polypeptide.",
        ],
    },
    {
        "num": 2,
        "title": "Khái niệm, các dạng đột biến gene và vì sao đa số gây hại",
        "q": "Nêu khái niệm và các dạng đột biến gene. Tại sao đa số đột biến gene lại gây hại cho sinh vật?",
        "lines": 5,
        "sol": [
            "• **Khái niệm:** Đột biến gene là những biến đổi trong cấu trúc của gene, liên quan đến một hoặc một số cặp nucleotide tại một điểm nào đó trên phân tử DNA.",
            "• **Các dạng đột biến gene thường gặp (liên quan 1 cặp nucleotide):** Mất một cặp nucleotide; thêm một cặp nucleotide; thay thế một cặp nucleotide.",
            "• **Giải thích vì sao đa số đột biến gene gây hại:** Các gene trong cơ thể sinh vật đã trải qua quá trình tiến hoá lâu dài tạo nên sự thống nhất, hài hoà giữa các gene và sự thích nghi với môi trường. Khi xảy ra đột biến, cấu trúc của gene bị thay đổi → làm sai lệch cấu trúc và chức năng của protein tương ứng → phá vỡ sự hài hoà trong kiểu gene và rối loạn hoạt động sinh lí của cơ thể nên đa số gây hại.",
        ],
    },
    {
        "num": 3,
        "title": "Vận dụng mối quan hệ từ gene đến tính trạng khi trình tự nu thay đổi",
        "q": "Vì sao khi trình tự sắp xếp của các nucleotide trong một gene bị biến đổi thì tính trạng do gene đó quy định có thể bị thay đổi? Hãy vận dụng mối quan hệ \"từ gene đến tính trạng\" để giải thích.",
        "lines": 5,
        "sol": [
            "• Mối quan hệ từ gene đến tính trạng được biểu diễn qua sơ đồ: **Gene (DNA) → (Phiên mã) → mRNA → (Dịch mã) → Protein → Tính trạng**.",
            "• Khi trình tự sắp xếp các nucleotide trong gene bị biến đổi (đột biến gene) sẽ làm thay đổi trình tự các bộ ba (codon) trên phân tử mRNA được phiên mã từ gene đó.",
            "• Qua quá trình dịch mã, trình tự các amino acid trong chuỗi polypeptide bị thay đổi → làm thay đổi cấu trúc không gian và chức năng sinh học của phân tử protein tương ứng → từ đó làm **thay đổi tính trạng** do gene đó quy định.",
        ],
    },
    {
        "num": 4,
        "title": "Giải thích sự đa dạng và phong phú về tính trạng ở các loài sinh vật",
        "q": "Ở các loài sinh vật, thông tin di truyền đều được cấu tạo từ 4 loại nucleotide cơ bản (A, T, G, C). Vận dụng mối quan hệ \"từ gene đến tính trạng\", hãy giải thích tại sao các loài sinh vật trên Trái Đất lại có tính trạng rất đa dạng và phong phú.",
        "lines": 5,
        "sol": [
            "• Mặc dù DNA của các loài sinh vật đều được cấu tạo từ 4 loại đơn phân cơ bản (A, T, G, C), nhưng các phân tử DNA và các gene ở các loài khác nhau rất nhiều về **số lượng, thành phần và đặc biệt là trình tự sắp xếp** các nucleotide.",
            "• Sự khác nhau đó tạo nên vô số loại gene khác nhau → qua phiên mã tạo ra vô số loại phân tử mRNA khác nhau → qua dịch mã tạo nên vô số loại chuỗi polypeptide và phân tử **protein khác nhau** về cấu trúc và chức năng.",
            "• Vì protein trực tiếp biểu hiện thành các tính trạng của cơ thể nên các loài sinh vật trên Trái Đất có kiểu hình, tính trạng vô cùng **đa dạng và phong phú**.",
        ],
    },
    {
        "num": 5,
        "title": "Hệ thống công thức tính số nucleotide, amino acid & cách viết đoạn gene, mRNA, polypeptide",
        "q": "Bài tập tính toán về số nucleotide và số amino acid.\nBài tập cách viết các đoạn gene, mRNA được tổng hợp từ gene và chuỗi polypeptide.",
        "lines": 7,
        "sol": [
            "**1. Hệ thống công thức tính nhanh thường dùng (KHTN 9):**",
            "• Tổng số nucleotide của gene: **N = 2A + 2G = 2(A + G)** (với A = T, G = C).",
            "• Chiều dài của gene: **L = (N / 2) × 3,4 Å** (1 μm = 10^4^ Å; 1 nm = 10 Å).",
            "• Số liên kết hydrogen của gene: **H = 2A + 3G**.",
            "• Số nucleotide của 1 phân tử mRNA (mạch đơn): **rN = N / 2 = rA + rU + rG + rC**.",
            "• Số bộ ba (codon) trên mRNA: **rN / 3 = N / 6**.",
            "• Số amino acid trong chuỗi polypeptide mới được tổng hợp (trừ 1 bộ ba kết thúc): **(rN / 3) – 1**; số amino acid trong chuỗi polypeptide hoàn chỉnh (trừ thêm 1 amino acid mở đầu): **(rN / 3) – 2**.",
            "**2. Cách viết đoạn mạch DNA bổ sung, mRNA và chuỗi polypeptide:**",
            "• _Nguyên tắc bổ sung tái bản DNA:_ A ↔ T ; G ↔ C (hai mạch ngược chiều 3'→5' và 5'→3').",
            "• _Nguyên tắc bổ sung phiên mã (từ mạch khuôn 3'→5' tạo mRNA 5'→3'):_ A~gốc~ → U~mRNA~ ; T~gốc~ → A~mRNA~ ; G~gốc~ → C~mRNA~ ; C~gốc~ → G~mRNA~.",
            "• _Ví dụ minh hoạ:_ Mạch khuôn gene: 3'–T A C – G G A – A T T–5' ⇒ Mạch bổ sung DNA: 5'–A T G – C C T – T A A–3' ⇒ mRNA: 5'–A U G – C C U – U A A–3' (gồm 3 bộ ba; UAA là bộ ba kết thúc ⇒ tổng hợp được 2 amino acid trong chuỗi polypeptide mới tạo thành).",
        ],
    },
]
