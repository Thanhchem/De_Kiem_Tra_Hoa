# -*- coding: utf-8 -*-
"""
Bổ sung 50 câu hỏi trắc nghiệm THÍ NGHIỆM (Chương 1 -> Chương 4 – Hóa học 12 CT GDPT 2018)
và xuất trọn bộ 150 câu chuẩn upload AZOTA:
  - File trọn bộ 150 câu:
      + Câu 1   – 100: Các phản ứng hóa học Chương 1 – 4 (25 câu / chương)
      + Câu 101 – 150: Các thí nghiệm thực hành Chương 1 – 4 (C1: 15, C2: 15, C3: 15, C4: 5)
  - File tách riêng 50 câu thí nghiệm (Câu 1 – 50) để tiện upload riêng khi cần.
"""

import os
import re
import sys
import shutil
import random
from collections import Counter

import docx
from docx.shared import Cm, Pt, RGBColor

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generate_100_cau_phan_ung_c1_c4_hoa12_azota import (
    Q,
    QUESTIONS as REACTION_QUESTIONS_100,
    COLOR_AZOTA_BLUE,
    add_marked_runs,
    add_azota_options,
    assign_balanced_answers as assign_100,
)

OUT_150_MAIN = r'c:\Antigravity_Thanh\San_Pham\150_Cau_Phan_Ung_Va_Thi_Nghiem_Chuong_1_4_Hoa_12_Azota.docx'
OUT_150_BANK = r'c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\150_Cau_Phan_Ung_Va_Thi_Nghiem_Chuong_1_4_Hoa_12_Azota.docx'

OUT_50_MAIN = r'c:\Antigravity_Thanh\San_Pham\50_Cau_Thi_Nghiem_Chuong_1_4_Hoa_12_Azota.docx'
OUT_50_BANK = r'c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\50_Cau_Thi_Nghiem_Chuong_1_4_Hoa_12_Azota.docx'

OUT_AUDIT_50 = r'C:\Users\Admin\.gemini\antigravity\brain\ce0f38e0-cef3-44d8-aa5c-333957a7d3b3\scratch\audit_50_cau_thi_nghiem.txt'


EXPERIMENT_QUESTIONS_50 = [
    # =========================================================================
    # CHƯƠNG 1: THÍ NGHIỆM ESTER – LIPID (15 CÂU: Câu 101 -> Câu 115)
    # =========================================================================
    Q(1, 'NB',
      'Trong thí nghiệm điều chế ethyl acetate từ acetic acid và ethanol (xúc tác H~2~SO~4~ đặc), sau khi phản ứng kết thúc người ta thêm dung dịch NaCl bão hòa vào hỗn hợp sản phẩm nhằm mục đích chính là',
      'làm giảm độ tan của ethyl acetate và tăng khối lượng riêng lớp nước để ester tách lớp nổi lên trên.',
      ['trung hòa hoàn toàn lượng acetic acid và H~2~SO~4~ đặc còn dư.',
       'làm chất xúc tác giúp phản ứng ester hóa xảy ra nhanh hơn.',
       'hòa tan hoàn toàn ethyl acetate tạo thành dung dịch đồng nhất.']),

    Q(1, 'NB',
      'Trong thí nghiệm điều chế ethyl acetate bằng phương pháp chưng cất, ống nghiệm hứng sản phẩm thường được đặt trong cốc nước đá nhằm mục đích nào sau đây?',
      'Giúp hơi ethyl acetate ngưng tụ nhanh và hạn chế bay hơi thất thoát.',
      ['Ngăn không cho ethyl acetate phản ứng với hơi nước trong không khí.',
       'Tăng tốc độ phản ứng ester hóa diễn ra trong bình cầu.',
       'Làm đông đặc ethyl acetate thành chất rắn màu trắng để dễ lọc tách.']),

    Q(1, 'NB',
      'Trong thí nghiệm điều chế ethyl acetate, trước khi đun nóng bình cầu chứa hỗn hợp acetic acid, ethanol và H~2~SO~4~ đặc, người ta thường cho thêm vài viên đá bọt nhằm mục đích',
      'giúp hỗn hợp sôi đều, tránh hiện tượng quá sôi gây trào hỗn hợp.',
      ['làm chất xúc tác dị thể tăng hiệu suất phản ứng ester hóa.',
       'hấp thụ nước sinh ra để cân bằng chuyển dịch theo chiều thuận.',
       'trung hòa lượng acid dư còn lại trong bình phản ứng.']),

    Q(1, 'NB',
      'Khi chuẩn bị hỗn hợp phản ứng điều chế ethyl acetate trong ống nghiệm (gồm ethanol, acetic acid và H~2~SO~4~ đặc), thao tác rót hóa chất nào sau đây đảm bảo an toàn và đúng kĩ thuật?',
      'Cho ethanol và acetic acid vào ống nghiệm trước, sau đó nhỏ từ từ H~2~SO~4~ đặc theo thành ống nghiệm và lắc nhẹ.',
      ['Cho H~2~SO~4~ đặc vào ống nghiệm trước, sau đó đổ nhanh ethanol và acetic acid vào.',
       'Đun sôi H~2~SO~4~ đặc trước rồi mới thêm đồng thời ethanol và acetic acid.',
       'Trộn đều H~2~SO~4~ đặc với nước cất rồi mới cho ethanol và acetic acid vào.']),

    Q(1, 'NB',
      'Sau khi kết thúc thí nghiệm điều chế ethyl acetate và thêm dung dịch NaCl bão hòa vào ống nghiệm hứng sản phẩm, lắc nhẹ rồi để yên, hiện tượng quan sát được là',
      'chất lỏng tách thành hai lớp, lớp chất lỏng không màu ở phía trên là ethyl acetate có mùi thơm đặc trưng.',
      ['chất lỏng đồng nhất hoàn toàn, không màu và có mùi chua gắt của giấm.',
       'xuất hiện kết tủa màu trắng lắng xuống đáy ống nghiệm.',
       'chất lỏng tách thành hai lớp, lớp ethyl acetate nặng hơn nước nên lắng xuống dưới.']),

    Q(1, 'TH',
      'Trong thí nghiệm điều chế ethyl acetate, để nâng cao hiệu suất tạo ester người ta thường dùng acetic acid nguyên chất (acetic acid băng), ethanol tuyệt đối và H~2~SO~4~ đặc thay vì dùng dung dịch loãng. Giải thích nào sau đây đúng?',
      'Hạn chế lượng nước trong hệ để cân bằng ester hóa chuyển dịch theo chiều thuận.',
      ['Nước sẽ phá hủy hoàn toàn chất xúc tác H~2~SO~4~ nên phản ứng không xảy ra.',
       'Ethanol tuyệt đối phản ứng với acetic acid theo một chiều không thuận nghịch.',
       'Dung dịch loãng không thể đun nóng đến nhiệt độ sôi trên ngọn lửa đèn cồn.']),

    Q(1, 'TH',
      'Tiến hành thí nghiệm thủy phân ethyl acetate: ống nghiệm (1) chứa ethyl acetate và dung dịch H~2~SO~4~ 20%; ống nghiệm (2) chứa ethyl acetate và dung dịch NaOH 30%. Đun cách thủy cả hai ống nghiệm ở 65 – 70^o^C trong 5 phút rồi để nguội. Hiện tượng quan sát được là',
      'ống nghiệm (1) vẫn tách thành hai lớp chất lỏng; ống nghiệm (2) trở thành dung dịch đồng nhất.',
      ['cả hai ống nghiệm đều trở thành dung dịch đồng nhất trong suốt.',
       'ống nghiệm (1) trở thành dung dịch đồng nhất; ống nghiệm (2) vẫn tách hai lớp.',
       'cả hai ống nghiệm đều xuất hiện kết tủa trắng lắng xuống đáy.']),

    Q(1, 'TH',
      'Trong thí nghiệm thủy phân ethyl acetate ở 65 – 70^o^C, người ta thường đun cách thủy trong cốc nước nóng thay vì đun trực tiếp trên ngọn lửa đèn cồn nhằm mục đích chính là',
      'giữ nhiệt độ ổn định và tránh làm bay hơi mạnh ethyl acetate (t^o^~s~ ≈ 77^o^C).',
      ['ngăn không cho dung dịch NaOH bị nhiệt phân hủy thành Na~2~O.',
       'tăng nhiệt độ phản ứng lên trên 150^o^C để phản ứng xảy ra nhanh hơn.',
       'tránh làm kết tủa muối CH~3~COONa bám vào thành ống nghiệm.']),

    Q(1, 'NB',
      'Trong thí nghiệm điều chế xà phòng từ dầu thực vật và dung dịch NaOH 40%, trong suốt quá trình đun sôi nhẹ hỗn hợp (khoảng 10 phút), người ta phải khuấy đều và thỉnh thoảng thêm vài giọt nước cất nhằm mục đích',
      'giữ thể tích hỗn hợp không đổi, tránh hỗn hợp bị cạn khô và cháy.',
      ['pha loãng NaOH để dừng phản ứng xà phòng hóa lại.',
       'tách ngay lớp xà phòng nổi lên trên bề mặt chất lỏng.',
       'chuyển hóa xà phòng thành glycerol tan trong nước.']),

    Q(1, 'NB',
      'Sau khi đun sôi hỗn hợp dầu thực vật với dung dịch NaOH 40% trong thí nghiệm xà phòng hóa, người ta rót thêm dung dịch NaCl bão hòa nóng vào và khuấy nhẹ, sau đó để nguội. Vai trò của dung dịch NaCl bão hòa là',
      'làm giảm độ tan của muối sodium của acid béo để xà phòng tách ra nổi lên trên.',
      ['phản ứng với glycerol tạo thành chất kết tủa lắng xuống đáy cốc.',
       'cung cấp ion Cl^-^ để chuyển muối sodium thành muối chloride dễ tan.',
       'tăng độ hòa tan của dầu thực vật dư trong nước.']),

    Q(1, 'TH',
      'Sau khi thêm dung dịch NaCl bão hòa vào hỗn hợp sản phẩm thí nghiệm xà phòng hóa dầu thực vật bằng NaOH dư và để yên, lớp chất lỏng ở phía dưới chứa chủ yếu các chất nào sau đây?',
      'Glycerol, NaCl và NaOH dư.',
      ['Muối sodium của acid béo và dầu thực vật.',
       'Glycerol và acid béo tự do.',
       'Chỉ chứa nước cất nguyên chất và NaCl.']),

    Q(1, 'NB',
      'Trong thí nghiệm điều chế xà phòng, khi lấy một ít lớp chất rắn màu trắng ngà nổi lên trên bề mặt sau khi thêm dung dịch NaCl bão hòa rồi khuấy mạnh với nước cất, hiện tượng quan sát được là',
      'tan tạo dung dịch có nhiều bọt và có cảm giác nhờn tay.',
      ['không tan trong nước và chìm hoàn toàn xuống đáy ống nghiệm.',
       'sủi bọt khí CO~2~ mạnh và tạo dung dịch có vị chua.',
       'chuyển ngay sang màu xanh lam đặc trưng.']),

    Q(1, 'TH',
      'Thực hiện thí nghiệm cho 5 mL nước cứng (chứa ion Ca^2+^, Mg^2+^) vào hai ống nghiệm: ống (1) thêm vài giọt dung dịch xà phòng; ống (2) thêm vài giọt dung dịch chất giặt rửa tổng hợp, rồi lắc mạnh cả hai ống. Hiện tượng đúng là',
      'ống (1) xuất hiện kết tủa trắng đục và ít bọt; ống (2) không có kết tủa và tạo nhiều bọt.',
      ['cả hai ống nghiệm đều xuất hiện kết tủa trắng dày đặc và không có bọt.',
       'ống (1) tạo rất nhiều bọt và trong suốt; ống (2) xuất hiện kết tủa trắng đục.',
       'cả hai ống nghiệm đều trong suốt và không có hiện tượng gì xảy ra.']),

    Q(1, 'NB',
      'Nhỏ từ từ vài giọt nước bromine (Br~2~) vào ống nghiệm chứa 1 mL dầu ăn (chứa chủ yếu triolein) rồi lắc mạnh ống nghiệm ở nhiệt độ thường, hiện tượng quan sát được là',
      'màu vàng nâu của nước bromine nhạt dần rồi mất màu.',
      ['xuất hiện kết tủa trắng mịn không tan trong dầu.',
       'có khí không màu thoát ra làm đục nước vôi trong.',
       'màu vàng nâu của nước bromine không thay đổi.']),

    Q(1, 'TH',
      'Trong thí nghiệm xà phòng hóa chất béo, sau khi lọc tách lớp xà phòng, lấy phần dung dịch lọc (đã trung hòa bớt kiềm dư nếu cần) cho tác dụng với kết tủa Cu(OH)~2~ ở nhiệt độ thường thấy xuất hiện dung dịch màu xanh lam. Thí nghiệm này chứng minh sản phẩm xà phòng hóa có chứa',
      'glycerol.',
      ['sodium stearate.', 'acetic acid.', 'glucose.']),

    # =========================================================================
    # CHƯƠNG 2: THÍ NGHIỆM CARBOHYDRATE (15 CÂU: Câu 116 -> Câu 130)
    # =========================================================================
    Q(2, 'NB',
      'Trong thí nghiệm phản ứng của glucose với Cu(OH)~2~, để tạo kết tủa Cu(OH)~2~ mới điều chế trong ống nghiệm trước khi nhỏ dung dịch glucose vào, người ta trộn hai dung dịch nào sau đây?',
      'Dung dịch CuSO~4~ và dung dịch NaOH dư.',
      ['Dung dịch CuSO~4~ và dung dịch H~2~SO~4~ loãng.',
       'Dung dịch CuCl~2~ và dung dịch NaCl bão hòa.',
       'Dung dịch Cu(NO~3~)~2~ và dung dịch HCl đặc.']),

    Q(2, 'NB',
      'Trong thí nghiệm phản ứng của glucose với Cu(OH)~2~ trong môi trường kiềm: ở bước 1 lắc ống nghiệm thu được dung dịch màu xanh lam; để thu được kết tủa đỏ gạch Cu~2~O ở bước 2, cần thực hiện thao tác nào sau đây?',
      'Đun nóng nhẹ ống nghiệm trên ngọn lửa đèn cồn (hoặc đun cách thủy).',
      ['Đặt ống nghiệm vào cốc nước đá trong 10 phút.',
       'Thêm vài giọt dung dịch H~2~SO~4~ đặc vào ống nghiệm ở nhiệt độ thường.',
       'Sục khí CO~2~ dư vào ống nghiệm ở nhiệt độ thường.']),

    Q(2, 'NB',
      'Trong phòng thí nghiệm, cách pha chế thuốc thử Tollens để tiến hành thí nghiệm tráng bạc glucose đúng quy trình là',
      'nhỏ từ từ dung dịch NH~3~ vào ống nghiệm chứa dung dịch AgNO~3~ và lắc nhẹ đến khi kết tủa vừa tan hết.',
      ['trộn dung dịch AgNO~3~ với dung dịch NaOH dư rồi đun sôi.',
       'nhỏ dung dịch HCl vào ống nghiệm chứa dung dịch AgNO~3~ đến khi có kết tủa trắng.',
       'trộn dung dịch AgNO~3~ với dung dịch NaCl bão hòa rồi lọc lấy kết tủa.']),

    Q(2, 'TH',
      'Trong thí nghiệm tráng bạc của glucose với thuốc thử Tollens, người ta thường ngâm ống nghiệm trong cốc nước nóng (60 – 70^o^C) và không lắc ống nghiệm nhằm mục đích nào sau đây?',
      'Để kim loại Ag sinh ra bám đều, mịn thành lớp gương sáng bóng trên thành ống nghiệm.',
      ['Để tăng tốc độ phân hủy thuốc thử Tollens thành khí NH~3~.',
       'Để chuyển hóa hoàn toàn glucose thành tinh bột kết tủa.',
       'Để tạo ra kết tủa màu đỏ gạch bám đều trên thành ống nghiệm.']),

    Q(2, 'TH',
      'Trước khi tiến hành thí nghiệm tráng bạc glucose, người ta thường rửa sạch thành trong ống nghiệm bằng dung dịch NaOH nóng rồi tráng kĩ bằng nước cất nhằm mục đích',
      'loại bỏ lớp dầu mỡ bám trên thành thủy tinh để lớp bạc bám chắc và sáng đều.',
      ['tạo môi trường acid cho phản ứng tráng bạc xảy ra thuận lợi hơn.',
       'làm ăn mòn thủy tinh để tạo các lỗ rỗng giữ kết tủa Ag.',
       'trung hòa hoàn toàn lượng glucose dư trong ống nghiệm.']),

    Q(2, 'NB',
      'Chuẩn bị hai ống nghiệm: ống (1) đựng 2 mL dung dịch glucose 2%; ống (2) đựng 2 mL dung dịch fructose 2%. Nhỏ vào mỗi ống nghiệm 1 mL nước bromine loãng rồi lắc đều ở nhiệt độ thường. Hiện tượng quan sát được là',
      'ống (1) làm mất màu nước bromine; ống (2) không làm mất màu nước bromine.',
      ['cả hai ống nghiệm đều làm mất màu nước bromine ngay lập tức.',
       'ống (1) không đổi màu; ống (2) làm mất màu nước bromine.',
       'cả hai ống nghiệm đều xuất hiện kết tủa trắng đục.']),

    Q(2, 'NB',
      'Cho 2 mL dung dịch saccharose 5% vào ống nghiệm chứa kết tủa Cu(OH)~2~ mới điều chế (từ CuSO~4~ và NaOH), lắc đều ở nhiệt độ thường. Hiện tượng quan sát được là',
      'kết tủa Cu(OH)~2~ tan tạo thành dung dịch màu xanh lam.',
      ['xuất hiện ngay kết tủa đỏ gạch Cu~2~O.',
       'kết tủa Cu(OH)~2~ không tan và không đổi màu.',
       'dung dịch chuyển sang màu tím đặc trưng.']),

    Q(2, 'TH',
      'Trong thí nghiệm thủy phân saccharose (đun sôi dung dịch saccharose với dung dịch H~2~SO~4~ loãng trong vài phút), trước khi cho dung dịch sau phản ứng tác dụng với thuốc thử Tollens hoặc Cu(OH)~2~/OH^-^ (t^o^), cần thực hiện bước nào sau đây?',
      'Trung hòa lượng H~2~SO~4~ còn dư bằng dung dịch NaHCO~3~ (hoặc NaOH).',
      ['Thêm tiếp vài giọt dung dịch HCl đặc để tăng tính acid.',
       'Thêm vài giọt dung dịch iodine (I~2~) để loại bỏ saccharose dư.',
       'Làm lạnh dung dịch xuống 0^o^C rồi lọc bỏ kết tủa trắng.']),

    Q(2, 'TH',
      'Trong thí nghiệm thủy phân saccharose bằng dung dịch H~2~SO~4~ loãng, nếu quên bước trung hòa acid dư trước khi nhỏ vào ống nghiệm chứa kết tủa Cu(OH)~2~ (hoặc thuốc thử Tollens) thì thí nghiệm thử tính khử sẽ không thành công vì',
      'H~2~SO~4~ dư sẽ hòa tan Cu(OH)~2~ (hoặc phá hủy phức [Ag(NH~3~)~2~]OH), làm mất môi trường kiềm của phản ứng.',
      ['H~2~SO~4~ dư sẽ oxi hóa hoàn toàn glucose và fructose thành CO~2~ và H~2~O.',
       'saccharose sẽ tái hợp lại từ glucose và fructose trong môi trường acid.',
       'kết tủa Ag tạo thành sẽ phản ứng ngay với H~2~SO~4~ loãng tạo khí H~2~.']),

    Q(2, 'TH',
      'Khi thực hiện thí nghiệm thủy phân hồ tinh bột bằng dung dịch H~2~SO~4~ loãng (đun nóng), để kiểm tra xem tinh bột đã bị thủy phân hoàn toàn hay chưa, ta lấy vài giọt dung dịch để nguội rồi thử với thuốc thử nào sau đây?',
      'Dung dịch iodine (I~2~), nếu không xuất hiện màu xanh tím chứng tỏ tinh bột đã thủy phân hoàn toàn.',
      ['Dung dịch NaOH, nếu không có kết tủa chứng tỏ tinh bột đã thủy phân hoàn toàn.',
       'Giấy quỳ tím, nếu quỳ tím không đổi màu chứng tỏ tinh bột đã thủy phân hoàn toàn.',
       'Dung dịch BaCl~2~, nếu không xuất hiện kết tủa trắng chứng tỏ tinh bột đã thủy phân hết.']),

    Q(2, 'TH',
      'Trong thí nghiệm thủy phân hồ tinh bột bằng dung dịch H~2~SO~4~ loãng, nếu chỉ đun nóng trong thời gian ngắn (tinh bột mới thủy phân một phần) rồi lấy mẫu để nguội nhỏ thêm vài giọt dung dịch I~2~ thì thấy',
      'dung dịch vẫn xuất hiện màu xanh tím (hoặc tím nâu).',
      ['dung dịch chuyển ngay sang màu đỏ gạch.',
       'xuất hiện lớp bạc sáng bóng bám trên thành ống nghiệm.',
       'có khí không màu thoát ra làm xanh giấy quỳ tím ẩm.']),

    Q(2, 'NB',
      'Nhỏ vài giọt dung dịch iodine (I~2~) lên bề mặt lát cắt của củ khoai lang tươi, lát chuối xanh và lát chuối chín kĩ. Nhận xét nào sau đây đúng về hiện tượng quan sát được?',
      'Lát khoai lang và lát chuối xanh chuyển sang màu xanh tím đậm hơn nhiều so với lát chuối chín kĩ.',
      ['Chỉ lát chuối chín kĩ mới chuyển sang màu xanh tím đậm.',
       'Cả ba lát cắt đều không đổi màu vì tinh bột trong thực vật không tác dụng với I~2~.',
       'Lát khoai lang chuyển sang màu đỏ gạch còn lát chuối xanh chuyển màu vàng.']),

    Q(2, 'TH',
      'Tiến hành thí nghiệm thủy phân cellulose: cho nhúm bông gòn vào cốc đựng dung dịch H~2~SO~4~ 70%, khuấy đều, đun nóng cho đến khi thu được dung dịch đồng nhất; để nguội, trung hòa acid dư bằng dung dịch NaHCO~3~ rồi đun nóng với Cu(OH)~2~ trong môi trường kiềm. Hiện tượng quan sát được ở bước cuối cùng là',
      'xuất hiện kết tủa màu đỏ gạch (Cu~2~O).',
      ['xuất hiện dung dịch màu xanh tím đặc trưng.',
       'xuất hiện kết tủa màu tím sẫm.',
       'không có hiện tượng gì vì cellulose không bị thủy phân.']),

    Q(2, 'TH',
      'Trong thí nghiệm điều chế cellulose trinitrate từ bông gòn, HNO~3~ đặc và H~2~SO~4~ đặc (sau đó rửa sạch bằng nước, dung dịch NaHCO~3~ loãng rồi ép khô), khi đốt mẫu sản phẩm khô trên đĩa sứ thì hiện tượng quan sát được là',
      'sản phẩm cháy rất nhanh, ngọn lửa sáng, hầu như không sinh khói và không để lại tàn.',
      ['sản phẩm không bắt cháy mà chỉ chảy lỏng thành chất dẻo màu đen.',
       'sản phẩm cháy chậm, sinh rất nhiều khói đen và có mùi khét như tóc cháy.',
       'sản phẩm cháy tạo khí màu nâu đỏ có mùi hắc nồng nặc.']),

    Q(2, 'NB',
      'Để tiến hành thí nghiệm hòa tan bông gòn (cellulose) trong nước Schweizer, người ta điều chế nước Schweizer bằng cách hòa tan kết tủa Cu(OH)~2~ mới tạo thành vào dung dịch nào sau đây?',
      'Dung dịch NH~3~ đặc dư.',
      ['Dung dịch NaOH đặc dư.',
       'Dung dịch H~2~SO~4~ đặc dư.',
       'Dung dịch CH~3~COOH đặc dư.']),

    # =========================================================================
    # CHƯƠNG 3: THÍ NGHIỆM AMINE – AMINO ACID – PEPTIDE – PROTEIN (15 CÂU: Câu 131 -> Câu 145)
    # =========================================================================
    Q(3, 'NB',
      'Thực hiện thí nghiệm nhúng riêng hai mẩu giấy quỳ tím vào ống nghiệm (1) đựng dung dịch ethylamine (C~2~H~5~NH~2~) và ống nghiệm (2) đựng dung dịch aniline (C~6~H~5~NH~2~). Hiện tượng quan sát được là',
      'quỳ tím ở ống (1) chuyển sang màu xanh; quỳ tím ở ống (2) không đổi màu.',
      ['cả hai mẩu giấy quỳ tím đều chuyển sang màu xanh đậm.',
       'quỳ tím ở ống (1) chuyển sang màu đỏ; quỳ tím ở ống (2) chuyển màu xanh.',
       'cả hai mẩu giấy quỳ tím đều không đổi màu.']),

    Q(3, 'NB',
      'Trong thí nghiệm minh họa tính base của methylamine, khi đưa đầu đũa thủy tinh có thấm dung dịch HCl đặc lại gần miệng lọ đựng dung dịch CH~3~NH~2~ đặc thấy hiện tượng nào sau đây?',
      'Xuất hiện làn khói trắng dày đặc (các tinh thể muối CH~3~NH~3~Cl).',
      ['Xuất hiện khí màu nâu đỏ bay lên từ miệng lọ.',
       'Có ngọn lửa màu xanh nhạt bùng cháy ở đầu đũa thủy tinh.',
       'Không có bất kì hiện tượng nào quan sát được.']),

    Q(3, 'TH',
      'Tiến hành thí nghiệm với aniline: (Bước 1) Cho 1 mL aniline vào ống nghiệm chứa 3 mL nước cất, lắc mạnh rồi để yên; (Bước 2) Nhỏ từ từ 2 mL dung dịch HCl đặc vào ống nghiệm và lắc đều. Hiện tượng đúng sau hai bước lần lượt là',
      'Bước 1 hỗn hợp bị đục và tách lớp; Bước 2 tạo dung dịch đồng nhất trong suốt.',
      ['Bước 1 tạo dung dịch trong suốt; Bước 2 xuất hiện kết tủa trắng.',
       'Bước 1 và Bước 2 đều cho dung dịch trong suốt đồng nhất.',
       'Bước 1 hỗn hợp tách lớp; Bước 2 có bọt khí không màu thoát ra mạnh.']),

    Q(3, 'TH',
      'Trong thí nghiệm khảo sát tác dụng của enzyme, ngâm hai mẩu lòng trắng trứng chín (hoặc lát thịt bò) vào hai cốc: cốc (1) đựng nước ép quả dứa tươi; cốc (2) đựng nước cất. Sau vài giờ, mẫu ở cốc (1) mềm và tơi ra rõ rệt hơn cốc (2). Nguyên nhân là do',
      'enzyme bromelain trong nước ép dứa tươi xúc tác phản ứng thủy phân một phần protein thành các peptide mạch ngắn và amino acid.',
      ['nước ép dứa tươi chứa nhiều dung dịch kiềm mạnh làm đông tụ protein.',
       'enzyme trong nước ép dứa tươi thực hiện phản ứng trùng ngưng tạo thêm mạch protein mới.',
       'nước ép dứa tươi làm đóng băng các phân tử nước trong thớ thịt.']),

    Q(3, 'TH',
      'Trong thí nghiệm điều chế muối benzenediazonium chloride ([C~6~H~5~N~2~]^+^Cl^-^) từ aniline, NaNO~2~ và dung dịch HCl, người ta phải ngâm bình phản ứng trong nước đá để giữ nhiệt độ ở 0 – 5^o^C nhằm mục đích nào sau đây?',
      'Tránh làm phân hủy muối diazonium kém bền nhiệt thành phenol (C~6~H~5~OH) và khí N~2~.',
      ['Ngăn không cho aniline bay hơi hoàn toàn ở nhiệt độ phòng.',
       'Làm đông đặc toàn bộ dung dịch HCl để phản ứng xảy ra ở pha rắn.',
       'Tăng tốc độ phản ứng thế bromine vào vòng benzene của aniline.']),

    Q(3, 'TH',
      'Nhỏ từ từ dung dịch methylamine (CH~3~NH~2~) vào ống nghiệm chứa 2 mL dung dịch FeCl~3~ 3% thấy xuất hiện kết tủa màu nâu đỏ. Chất kết tủa tạo thành trong thí nghiệm này là',
      'Fe(OH)~3~.',
      ['Fe(CH~3~NH~2~)~3~.', 'CH~3~NH~3~Cl.', 'Fe~2~O~3~.']),

    Q(3, 'TH',
      'Trong thí nghiệm nhỏ từ từ đến dư dung dịch methylamine vào ống nghiệm chứa dung dịch CuSO~4~, ban đầu xuất hiện kết tủa xanh nhạt Cu(OH)~2~, sau đó kết tủa tan tạo dung dịch màu xanh lam thẫm. Màu xanh lam thẫm của dung dịch là do sự hình thành hợp chất phức nào sau đây?',
      '[Cu(CH~3~NH~2~)~4~](OH)~2~.',
      ['[Cu(NH~3~)~4~](OH)~2~.',
       'Cu(CH~3~NH~2~)~2~SO~4~.',
       '[Cu(OH)~4~]^2-^.']),

    Q(3, 'NB',
      'Trong thí nghiệm cho dung dịch ethylamine (C~2~H~5~NH~2~) tác dụng với hỗn hợp NaNO~2~ và dung dịch HCl loãng ở nhiệt độ thường, dấu hiệu thực nghiệm dễ quan sát nhất chứng tỏ phản ứng đã xảy ra là',
      'có bọt khí không màu, không mùi (N~2~) thoát ra từ dung dịch.',
      ['xuất hiện kết tủa trắng dày đặc lắng xuống đáy ống nghiệm.',
       'dung dịch chuyển sang màu tím sẫm đặc trưng.',
       'xuất hiện lớp kim loại sáng bóng bám lên thành ống nghiệm.']),

    Q(3, 'NB',
      'Thử môi trường pH của ba dung dịch amino acid riêng biệt gồm: glycine, lysine và glutamic acid bằng ba mẩu giấy quỳ tím. Kết quả đổi màu quỳ tím tương ứng lần lượt là',
      'không đổi màu; hóa xanh; hóa đỏ (hồng).',
      ['hóa xanh; không đổi màu; hóa đỏ (hồng).',
       'hóa đỏ (hồng); hóa xanh; không đổi màu.',
       'cả ba mẩu giấy quỳ tím đều không đổi màu.']),

    Q(3, 'VD',
      'Thực hiện thí nghiệm điện di một hỗn hợp gồm ba amino acid là glycine (pI ≈ 6,0), lysine (pI ≈ 9,7) và glutamic acid (pI ≈ 3,2) trên băng giấy thấm tẩm dung dịch đệm ở pH = 6,0 dưới điện trường một chiều. Kết quả dịch chuyển của các amino acid là',
      'lysine di chuyển về cực âm (cathode); glutamic acid di chuyển về cực dương (anode); glycine hầu như đứng yên.',
      ['glutamic acid di chuyển về cực âm (cathode); lysine di chuyển về cực dương (anode); glycine đứng yên.',
       'cả ba amino acid cùng di chuyển nhanh về cực âm (cathode).',
       'cả ba amino acid cùng đứng yên ở vạch xuất phát do đều là ion lưỡng cực.']),

    Q(3, 'NB',
      'Để thực hiện thí nghiệm phản ứng màu biuret với dung dịch lòng trắng trứng (albumin) trong phòng thí nghiệm, cần sử dụng cặp hóa chất nào sau đây?',
      'Dung dịch CuSO~4~ loãng và dung dịch NaOH.',
      ['Dung dịch AgNO~3~ và dung dịch NH~3~.',
       'Dung dịch HNO~3~ đặc và dung dịch H~2~SO~4~ đặc.',
       'Dung dịch I~2~ và dung dịch HCl loãng.']),

    Q(3, 'TH',
      'Tiến hành thí nghiệm phản ứng màu biuret ở nhiệt độ thường: ống (1) đựng dung dịch dipeptide Gly–Ala; ống (2) đựng dung dịch lòng trắng trứng (albumin). Thêm vào mỗi ống nghiệm một lượng bằng nhau Cu(OH)~2~ trong môi trường kiềm rồi lắc đều. Hiện tượng quan sát được là',
      'ống (1) không xuất hiện màu tím; ống (2) xuất hiện màu tím đặc trưng.',
      ['cả hai ống nghiệm đều xuất hiện màu tím đậm giống nhau.',
       'ống (1) xuất hiện màu tím; ống (2) xuất hiện kết tủa màu vàng.',
       'cả hai ống nghiệm đều xuất hiện kết tủa đỏ gạch ngay ở nhiệt độ thường.']),

    Q(3, 'NB',
      'Nhỏ từ từ vài giọt dung dịch HCl đặc (hoặc ethanol 96^o^) vào ống nghiệm chứa 2 mL dung dịch lòng trắng trứng (albumin) rồi lắc nhẹ. Hiện tượng quan sát được là',
      'lòng trắng trứng bị đông tụ thành chất rắn màu trắng đục.',
      ['lòng trắng trứng tan hoàn toàn tạo dung dịch màu đỏ gạch.',
       'có khí không màu có mùi trứng thối thoát ra dữ dội.',
       'dung dịch không có bất kì sự thay đổi trạng thái nào.']),

    Q(3, 'NB',
      'Trong thí nghiệm minh họa phản ứng trung hòa amine: nhỏ vài giọt dung dịch phenolphthalein vào ống nghiệm chứa 2 mL dung dịch methylamine (CH~3~NH~2~) loãng thấy xuất hiện màu hồng; sau đó nhỏ từ từ đến dư dung dịch HCl loãng vào và lắc đều. Hiện tượng quan sát được là',
      'màu hồng của dung dịch nhạt dần rồi mất màu hoàn toàn do CH~3~NH~2~ phản ứng hết với HCl.',
      ['màu hồng của dung dịch chuyển sang màu xanh tím đậm hơn.',
       'xuất hiện kết tủa trắng mịn không tan lắng xuống đáy ống nghiệm.',
       'màu hồng của dung dịch không thay đổi dù thêm lượng dư HCl.']),

    Q(3, 'VD',
      'Có ba lọ hóa chất mất nhãn đựng riêng biệt ba dung dịch không màu: glucose, glycerol và lòng trắng trứng. Thuốc thử duy nhất nào sau đây có thể dùng để phân biệt cả ba dung dịch trên?',
      'Cu(OH)~2~ trong môi trường kiềm (ở nhiệt độ thường, sau đó đun nóng).',
      ['Dung dịch iodine (I~2~) ở nhiệt độ thường.',
       'Nước bromine (Br~2~) ở nhiệt độ thường.',
       'Giấy quỳ tím ở nhiệt độ thường.']),

    # =========================================================================
    # CHƯƠNG 4: THÍ NGHIỆM NHẬN BIẾT & TÍNH CHẤT POLYMER (5 CÂU: Câu 146 -> Câu 150)
    # =========================================================================
    Q(4, 'NB',
      'Trong thí nghiệm đốt mẫu để phân biệt tơ tự nhiên (tơ tằm, len lông cừu) với tơ tổng hợp (như tơ nylon-6,6), dấu hiệu đặc trưng giúp nhận ra mẫu tơ tằm hoặc len lông cừu là',
      'cháy có mùi khét như mùi tóc cháy và tàn tro đen bóp dễ vỡ vụn.',
      ['cháy không có mùi, để lại cục nhựa cứng màu trắng không bóp vỡ được.',
       'không bắt cháy dù đưa trực tiếp vào ngọn lửa đèn cồn.',
       'cháy cho ngọn lửa màu xanh lam và có mùi thơm dễ chịu như mùi hoa quả.']),

    Q(4, 'TH',
      'Trong thí nghiệm thử tính bền hóa học của vật liệu polymer, khi đun nóng mảnh tơ nylon-6,6 trong dung dịch HCl đặc hoặc dung dịch NaOH đặc thì sợi tơ bị mủn và tan dần, còn mảnh nhựa PE trong cùng điều kiện hầu như không bị biến đổi. Nguyên nhân là do',
      'tơ nylon-6,6 chứa các liên kết amide (–CO–NH–) dễ bị thủy phân, còn mạch PE chỉ gồm các liên kết C–C và C–H rất bền.',
      ['nhựa PE có cấu trúc mạng không gian bền vững hơn tơ nylon-6,6.',
       'tơ nylon-6,6 bị phản ứng lưu hóa khi gặp acid mạnh và kiềm mạnh.',
       'nhựa PE phản ứng với HCl và NaOH tạo lớp màng bảo vệ không tan.']),

    Q(4, 'TH',
      'Đốt một mẩu nhựa PVC (poly(vinyl chloride)) trên ngọn lửa đèn cồn, đồng thời đưa một mẩu giấy quỳ tím ẩm lại gần luồng khí sinh ra thấy giấy quỳ tím chuyển sang màu đỏ. Khí nào sinh ra gây ra hiện tượng trên?',
      'Khí HCl.',
      ['Khí NH~3~.', 'Khí SO~2~.', 'Khí H~2~S.']),

    Q(4, 'TH',
      'Trong thí nghiệm so sánh độ bền với dung môi hữu cơ của cao su thiên nhiên chưa lưu hóa và cao su đã lưu hóa khi ngâm vào xăng (hoặc benzene), hiện tượng quan sát được là',
      'cao su chưa lưu hóa bị trương phồng rồi tan dần; cao su lưu hóa có cấu trúc mạng không gian nên chỉ trương nhẹ và không tan.',
      ['cả hai mẫu cao su đều tan hoàn toàn ngay lập tức tạo dung dịch đồng nhất.',
       'cao su lưu hóa tan nhanh hơn nhiều so với cao su chưa lưu hóa.',
       'cả hai mẫu cao su đều phản ứng với xăng tạo kết tủa trắng lắng xuống đáy.']),

    Q(4, 'TH',
      'Trong thí nghiệm tổng hợp nhựa phenol-formaldehyde (nhựa novolac), người ta đun nóng hỗn hợp phenol, dung dịch formalin (HCHO 37 – 40%) và vài giọt dung dịch HCl đặc trong ống nghiệm. Hiện tượng quan sát được sau vài phút đun nóng là',
      'hỗn hợp bị đục dần rồi tách ra khối chất rắn dẻo (nhựa novolac) không tan trong nước.',
      ['dung dịch chuyển sang màu tím sẫm trong suốt và có mùi khai.',
       'xuất hiện lớp bạc sáng bóng bám đều lên thành trong ống nghiệm.',
       'hỗn hợp tách thành hai lớp chất lỏng trong suốt có mùi thơm chuối chín.']),
]


def assign_balanced_answers_custom(questions, target_counts, seed=20261229):
    rng = random.Random(seed)
    fixed_counts = Counter(q['ans'] for q in questions if q['keep_order'])

    pool = []
    for L in 'ABCD':
        rem = target_counts[L] - fixed_counts[L]
        assert rem >= 0, f"Too many fixed answers for {L}"
        pool.extend([L] * rem)

    best_seq = None
    for _ in range(1000):
        rng.shuffle(pool)
        seq = []
        pi = 0
        for q in questions:
            if q['keep_order']:
                seq.append(q['ans'])
            else:
                seq.append(pool[pi])
                pi += 1
        max_run = 1
        cur = 1
        for i in range(1, len(seq)):
            if seq[i] == seq[i - 1]:
                cur += 1
                if cur > max_run:
                    max_run = cur
            else:
                cur = 1
        if max_run <= 2:
            best_seq = seq
            break
        if best_seq is None:
            best_seq = seq

    final_qs = []
    for idx, (q, ans_letter) in enumerate(zip(questions, best_seq), 1):
        if q['keep_order']:
            opts = {L: txt for L, txt in zip('ABCD', q['opts_list'])}
            ans = q['ans']
        else:
            dists = list(q['distractors'])
            rng.shuffle(dists)
            pos = 'ABCD'.index(ans_letter)
            arr = dists[:pos] + [q['correct']] + dists[pos:]
            opts = {L: txt for L, txt in zip('ABCD', arr)}
            ans = ans_letter

        final_qs.append({
            'num': idx,
            'ch': q['ch'],
            'level': q['level'],
            'stem': q['stem'],
            'opts': opts,
            'answer': ans,
        })
    return final_qs


def validate_qs(qs, expected_total):
    assert len(qs) == expected_total, f"Expected {expected_total}, got {len(qs)}"
    seen = set()
    for q in qs:
        assert q['answer'] in ('A', 'B', 'C', 'D')
        key = q['stem'].lower()
        assert key not in seen, f"Duplicate stem at Q{q['num']}: {q['stem']}"
        seen.add(key)
        for fn, txt in [('stem', q['stem'])] + [(k, q['opts'][k]) for k in 'ABCD']:
            assert txt, f"Empty {fn} at Q{q['num']}"
            assert txt.count('~') % 2 == 0, f"Unbalanced ~ at Q{q['num']} {fn}: {txt}"
            assert txt.count('^') % 2 == 0, f"Unbalanced ^ at Q{q['num']} {fn}: {txt}"
        opt_vals = [q['opts'][k].lower() for k in 'ABCD']
        assert len(set(opt_vals)) == 4, f"Duplicate options at Q{q['num']}: {opt_vals}"


def build_azota_docx(qs, out_main, out_bank):
    doc = docx.Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(1.5)
        sec.bottom_margin = Cm(1.5)
        sec.left_margin = Cm(1.8)
        sec.right_margin = Cm(1.8)

    n = len(qs)
    p_sec = doc.add_paragraph()
    p_sec.paragraph_format.space_before = Pt(4)
    p_sec.paragraph_format.space_after = Pt(6)
    r_s1 = p_sec.add_run('PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ')
    r_s1.bold = True
    r_s1.font.name = 'Times New Roman'
    r_s1.font.size = Pt(12)
    r_s2 = p_sec.add_run(f'Thí sinh trả lời từ câu 1 đến câu {n}. Mỗi câu hỏi thí sinh chỉ chọn một phương án.')
    r_s2.font.name = 'Times New Roman'
    r_s2.font.size = Pt(12)

    for idx, q in enumerate(qs, 1):
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(6)
        p_q.paragraph_format.space_after = Pt(3)
        r_num = p_q.add_run(f"Câu {idx}. ")
        r_num.bold = True
        r_num.font.name = 'Times New Roman'
        r_num.font.size = Pt(12)
        r_num.font.color.rgb = COLOR_AZOTA_BLUE

        add_marked_runs(p_q, q['stem'], size=12)
        add_azota_options(doc, q['opts'], q['answer'])

    os.makedirs(os.path.dirname(out_main), exist_ok=True)
    os.makedirs(os.path.dirname(out_bank), exist_ok=True)
    doc.save(out_main)
    shutil.copy2(out_main, out_bank)


def verify_docx_azota(path, qs):
    d = docx.Document(path)
    assert len(d.tables) == 0, f"Found {len(d.tables)} tables!"
    for s in d.sections:
        assert not s.header.paragraphs[0].text.strip(), "Non-empty header!"
        assert not s.footer.paragraphs[0].text.strip(), "Non-empty footer!"

    q_count = 0
    underlined_per_q = []
    cur_u = None
    leaks = 0
    sub_cnt = 0
    sup_cnt = 0
    for p in d.paragraphs:
        if '~' in p.text or '^' in p.text:
            leaks += 1
        for r in p.runs:
            if r.font.subscript:
                sub_cnt += 1
            if r.font.superscript:
                sup_cnt += 1
        txt = p.text.strip()
        if re.match(r'^Câu\s+\d+\.', txt):
            if cur_u is not None:
                underlined_per_q.append(cur_u)
            q_count += 1
            cur_u = []
        elif cur_u is not None:
            for r in p.runs:
                if r.underline:
                    cur_u.append(r.text.strip())
    if cur_u is not None:
        underlined_per_q.append(cur_u)

    assert leaks == 0, f"Found {leaks} markup leaks in {path}!"
    assert q_count == len(qs), f"Expected {len(qs)} questions in DOCX, got {q_count}"
    for idx, (u_list, q) in enumerate(zip(underlined_per_q, qs), 1):
        expected = [f"{q['answer']}."]
        assert u_list == expected, f"Mismatch underline at Q{idx}: got {u_list}, expected {expected}"
    print(f"VERIFIED OK: {os.path.basename(path)} -> {q_count} câu, 0 bảng, 0 leaks, sub={sub_cnt}, sup={sup_cnt}")


def main():
    # 1) Giữ nguyên 100 câu phản ứng (Câu 1 -> Câu 100) với đúng seed cũ để khớp hoàn toàn
    qs_100 = assign_100(REACTION_QUESTIONS_100, seed=20261228)

    # 2) Gán đáp án cân bằng cho 50 câu thí nghiệm (A:13, B:12, C:13, D:12)
    qs_50 = assign_balanced_answers_custom(
        EXPERIMENT_QUESTIONS_50,
        target_counts={'A': 13, 'B': 12, 'C': 13, 'D': 12},
        seed=20261229,
    )

    # 3) Kết hợp thành trọn bộ 150 câu (Câu 1-100: phản ứng, Câu 101-150: thí nghiệm)
    qs_150 = []
    for idx, q in enumerate(qs_100 + qs_50, 1):
        q_copy = dict(q)
        q_copy['num'] = idx
        qs_150.append(q_copy)

    validate_qs(qs_50, 50)
    validate_qs(qs_150, 150)

    print("=== 50 CÂU THÍ NGHIỆM ===")
    print("Chapters:", dict(sorted(Counter(q['ch'] for q in qs_50).items())))
    print("Levels  :", dict(Counter(q['level'] for q in qs_50)))
    print("Answers :", dict(sorted(Counter(q['answer'] for q in qs_50).items())))

    print("\n=== TRỌN BỘ 150 CÂU (100 PHẢN ỨNG + 50 THÍ NGHIỆM) ===")
    print("Chapters:", dict(sorted(Counter(q['ch'] for q in qs_150).items())))
    print("Levels  :", dict(Counter(q['level'] for q in qs_150)))
    print("Answers :", dict(sorted(Counter(q['answer'] for q in qs_150).items())))

    os.makedirs(os.path.dirname(OUT_AUDIT_50), exist_ok=True)
    with open(OUT_AUDIT_50, 'w', encoding='utf-8') as f:
        for i, q in enumerate(qs_50, 101):
            f.write(f"Câu {i:03d} (TN-{i-100:02d}) [Ch{q['ch']} | {q['level']} | ĐA={q['answer']}]\n")
            f.write(f"  {q['stem']}\n")
            for k in 'ABCD':
                mark = '*' if k == q['answer'] else ' '
                f.write(f"   {mark}{k}. {q['opts'][k]}\n")

    build_azota_docx(qs_150, OUT_150_MAIN, OUT_150_BANK)
    build_azota_docx(qs_50, OUT_50_MAIN, OUT_50_BANK)

    verify_docx_azota(OUT_150_MAIN, qs_150)
    verify_docx_azota(OUT_50_MAIN, qs_50)

    print(f"\nSaved 150-q main: {OUT_150_MAIN}")
    print(f"Saved 150-q bank: {OUT_150_BANK}")
    print(f"Saved  50-q main: {OUT_50_MAIN}")
    print(f"Saved  50-q bank: {OUT_50_BANK}")


if __name__ == '__main__':
    main()
