# -*- coding: utf-8 -*-
"""
Soạn 100 câu hỏi trắc nghiệm 4 phương án lựa chọn chuẩn upload AZOTA
Chuyên đề: CÁC PHẢN ỨNG HÓA HỌC TỪ CHƯƠNG 1 ĐẾN CHƯƠNG 4 – HÓA HỌC 12 (CT GDPT 2018)
  - Câu 1  – 25 : Chương 1 – Ester – Lipid (25 câu)
  - Câu 26 – 50 : Chương 2 – Carbohydrate (25 câu)
  - Câu 51 – 75 : Chương 3 – Hợp chất chứa Nitrogen (25 câu)
  - Câu 76 – 100: Chương 4 – Polymer (25 câu)

Quy cách chuẩn upload Azota:
  - Khổ A4, font Times New Roman 12pt, không header/footer, không bảng.
  - Dòng đầu: PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ...
  - Nhãn "Câu X. " và "A.", "B.", "C.", "D." in đậm màu xanh dương (#0000FF).
  - CHỈ gạch chân nhãn đáp án đúng (ví dụ A. gạch chân, nội dung phương án màu đen không gạch chân).
  - Xử lý triệt để chỉ số dưới (~...~) và chỉ số trên (^...^) cho toàn bộ công thức hóa học.
"""

import os
import re
import sys
import json
import shutil
import random
from collections import Counter

import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

OUT_MAIN = r'c:\Antigravity_Thanh\San_Pham\100_Cau_Phan_Ung_Hoa_Hoc_Chuong_1_4_Hoa_12_Azota.docx'
OUT_BANK = r'c:\Antigravity_Thanh\San_Pham\Ngan_Hang_Hoa_12\100_Cau_Phan_Ung_Hoa_Hoc_Chuong_1_4_Hoa_12_Azota.docx'
OUT_AUDIT = r'C:\Users\Admin\.gemini\antigravity\brain\ce0f38e0-cef3-44d8-aa5c-333957a7d3b3\scratch\audit_100_cau_pu_c1_c4.txt'

COLOR_AZOTA_BLUE = RGBColor(0, 0, 255)


def Q(ch, level, stem, correct_text, distractors, keep_order=False, ordered_opts=None, ordered_ans=None):
    """
    Tạo 1 bản ghi câu hỏi chuẩn.
    - Nếu keep_order=False: correct_text + 3 distractors sẽ được xáo cân bằng đáp án A/B/C/D.
    - Nếu keep_order=True : dùng ordered_opts = [A, B, C, D] và ordered_ans in 'ABCD'
      (dành cho các phương án dạng số tăng dần 1, 2, 3, 4...).
    """
    if keep_order:
        assert ordered_opts and len(ordered_opts) == 4
        assert ordered_ans in ('A', 'B', 'C', 'D')
        return {
            'ch': ch, 'level': level, 'stem': stem.strip(),
            'keep_order': True,
            'opts_list': [o.strip() for o in ordered_opts],
            'ans': ordered_ans,
        }
    else:
        assert len(distractors) == 3
        return {
            'ch': ch, 'level': level, 'stem': stem.strip(),
            'keep_order': False,
            'correct': correct_text.strip(),
            'distractors': [d.strip() for d in distractors],
        }


QUESTIONS = [
    # =========================================================================
    # CHƯƠNG 1: ESTER – LIPID (25 CÂU: Câu 1 -> Câu 25)
    # =========================================================================
    Q(1, 'NB',
      'Đun nóng acetic acid (CH~3~COOH) với ethanol (C~2~H~5~OH) có mặt H~2~SO~4~ đặc làm xúc tác thu được ester có công thức cấu tạo là',
      'CH~3~COOC~2~H~5~.',
      ['C~2~H~5~COOCH~3~.', 'HCOOC~2~H~5~.', 'CH~3~COOCH~3~.']),

    Q(1, 'NB',
      'Trong phản ứng ester hóa giữa carboxylic acid và alcohol, dung dịch H~2~SO~4~ đặc có vai trò là',
      'chất xúc tác và chất hút nước để chuyển dịch cân bằng theo chiều thuận.',
      ['chất oxi hóa giúp phản ứng xảy ra hoàn toàn theo một chiều.',
       'chất trung hòa carboxylic acid dư sau khi kết thúc phản ứng.',
       'dung môi hòa tan ester để tách ester ra khỏi hỗn hợp phản ứng.']),

    Q(1, 'NB',
      'Đặc điểm của phản ứng ester hóa giữa acetic acid và ethanol (xúc tác H~2~SO~4~ đặc, đun nóng) là',
      'phản ứng thuận nghịch.',
      ['phản ứng một chiều xảy ra hoàn toàn.',
       'phản ứng oxi hóa – khử tỏa nhiệt mạnh.',
       'phản ứng cộng hợp không tạo sản phẩm phụ.']),

    Q(1, 'NB',
      'Thủy phân hoàn toàn ethyl acetate (CH~3~COOC~2~H~5~) trong dung dịch NaOH đun nóng thu được sản phẩm là',
      'CH~3~COONa và C~2~H~5~OH.',
      ['CH~3~COOH và C~2~H~5~ONa.',
       'CH~3~COONa và CH~3~OH.',
       'C~2~H~5~COONa và CH~3~OH.']),

    Q(1, 'NB',
      'Đun nóng methyl formate (HCOOCH~3~) với dung dịch KOH dư thu được hai sản phẩm hữu cơ là',
      'HCOOK và CH~3~OH.',
      ['CH~3~COOK và CH~3~OH.',
       'HCOOK và C~2~H~5~OH.',
       'HCOOH và CH~3~OK.']),

    Q(1, 'NB',
      'Thủy phân ester C~2~H~5~COOCH~3~ trong dung dịch H~2~SO~4~ loãng, đun nóng thu được hai sản phẩm hữu cơ là',
      'C~2~H~5~COOH và CH~3~OH.',
      ['CH~3~COOH và C~2~H~5~OH.',
       'C~2~H~5~COOH và C~2~H~5~OH.',
       'HCOOH và C~3~H~7~OH.']),

    Q(1, 'NB',
      'Xà phòng hóa hoàn toàn bất kì chất béo (triglyceride) nào bằng dung dịch NaOH dư, đun nóng luôn thu được muối của acid béo và alcohol nào sau đây?',
      'Glycerol.',
      ['Ethylene glycol.', 'Ethanol.', 'Methanol.']),

    Q(1, 'NB',
      'Đun nóng tristearin ((C~17~H~35~COO)~3~C~3~H~5~) với dung dịch NaOH dư thu được muối có công thức là',
      'C~17~H~35~COONa.',
      ['C~17~H~33~COONa.', 'C~15~H~31~COONa.', 'C~17~H~31~COONa.']),

    Q(1, 'NB',
      'Thủy phân hoàn toàn tripalmitin ((C~15~H~31~COO)~3~C~3~H~5~) trong dung dịch KOH dư, đun nóng thu được muối là',
      'C~15~H~31~COOK.',
      ['C~17~H~35~COOK.', 'C~17~H~33~COOK.', 'C~15~H~29~COOK.']),

    Q(1, 'NB',
      'Trong công nghiệp thực phẩm, để chuyển hóa chất béo lỏng (chứa gốc acid béo không no) thành chất béo rắn làm bơ nhân tạo, người ta thực hiện phản ứng nào sau đây?',
      'Phản ứng hydrogen hóa (cộng H~2~, xúc tác Ni, t^o^).',
      ['Phản ứng xà phòng hóa với dung dịch NaOH đặc, đun nóng.',
       'Phản ứng thủy phân trong môi trường acid loãng, đun nóng.',
       'Phản ứng oxi hóa bằng oxygen không khí ở nhiệt độ thường.']),

    Q(1, 'NB',
      'Ester nào sau đây tham gia phản ứng tráng bạc với thuốc thử Tollens ([Ag(NH~3~)~2~]OH, đun nóng)?',
      'HCOOC~2~H~5~.',
      ['CH~3~COOCH~3~.', 'CH~3~COOC~2~H~5~.', 'C~2~H~5~COOCH~3~.']),

    Q(1, 'NB',
      'Chất béo nào sau đây làm mất màu dung dịch nước bromine (Br~2~) ở điều kiện thường?',
      'Triolein.',
      ['Tristearin.', 'Tripalmitin.', 'Trilaurin.']),

    Q(1, 'TH',
      'Đun nóng vinyl acetate (CH~3~COOCH=CH~2~) với dung dịch NaOH dư thu được hai sản phẩm hữu cơ là',
      'CH~3~COONa và CH~3~CHO.',
      ['CH~3~COONa và CH~2~=CH–OH.',
       'CH~3~COONa và C~2~H~5~OH.',
       'CH~2~=CH–COONa và CH~3~OH.']),

    Q(1, 'TH',
      'Thủy phân hoàn toàn phenyl acetate (CH~3~COOC~6~H~5~) trong dung dịch NaOH dư, đun nóng thu được các sản phẩm là',
      'CH~3~COONa, C~6~H~5~ONa và H~2~O.',
      ['CH~3~COONa và C~6~H~5~OH.',
       'C~6~H~5~COONa và CH~3~OH.',
       'CH~3~COOH, C~6~H~5~ONa và H~2~O.']),

    Q(1, 'TH',
      'Thủy phân ester X (C~4~H~8~O~2~) trong dung dịch NaOH đun nóng thu được muối sodium propionate (C~2~H~5~COONa) và alcohol Y. Công thức cấu tạo của X là',
      'C~2~H~5~COOCH~3~.',
      ['CH~3~COOC~2~H~5~.', 'HCOOC~3~H~7~.', 'C~3~H~7~COOCH~3~.']),

    Q(1, 'TH',
      'Để chuyển hóa hoàn toàn 1 mol triolein ((C~17~H~33~COO)~3~C~3~H~5~) thành tristearin cần phản ứng vừa đủ với bao nhiêu mol H~2~ (xúc tác Ni, t^o^)?',
      None, None, keep_order=True,
      ordered_opts=['1 mol.', '2 mol.', '3 mol.', '6 mol.'], ordered_ans='C'),

    Q(1, 'TH',
      'Để hydrogen hóa hoàn toàn 1 mol trilinolein ((C~17~H~31~COO)~3~C~3~H~5~) thành tristearin cần phản ứng vừa đủ với bao nhiêu mol H~2~ (xúc tác Ni, t^o^)?',
      None, None, keep_order=True,
      ordered_opts=['2 mol.', '3 mol.', '4 mol.', '6 mol.'], ordered_ans='D'),

    Q(1, 'TH',
      'Dầu mỡ động thực vật để lâu ngày trong không khí thường có mùi khó chịu (hiện tượng ôi thiu) chủ yếu là do phản ứng nào sau đây?',
      'Các gốc acid béo không no bị oxi hóa chậm bởi oxygen không khí tạo ra các hợp chất có mùi khó chịu.',
      ['Chất béo bị hydrogen hóa tự phát thành các chất béo rắn bão hòa.',
       'Chất béo phản ứng với khí nitrogen trong không khí tạo hợp chất có mùi khai.',
       'Chất béo bị trùng hợp thành polymer không tan trong nước.']),

    Q(1, 'TH',
      'Ester nào sau đây vừa làm mất màu nước bromine (Br~2~), vừa tham gia phản ứng tráng bạc với thuốc thử Tollens?',
      'HCOOCH=CH~2~.',
      ['CH~2~=CH–COOCH~3~.', 'HCOOC~2~H~5~.', 'CH~3~COOCH=CH~2~.']),

    Q(1, 'TH',
      'Đun nóng ester X với dung dịch NaOH dư thu được sodium formate (HCOONa) và acetone (CH~3~COCH~3~). Công thức cấu tạo của X là',
      'HCOOC(CH~3~)=CH~2~.',
      ['CH~3~COOCH=CH~2~.', 'HCOOCH=CH–CH~3~.', 'HCOOCH(CH~3~)~2~.']),

    Q(1, 'TH',
      'Isoamyl acetate (CH~3~COOCH~2~CH~2~CH(CH~3~)~2~) có mùi chuối chín được điều chế bằng phản ứng ester hóa giữa acetic acid và alcohol nào sau đây?',
      '3-methylbutan-1-ol.',
      ['2-methylpropan-1-ol.', 'Pentan-1-ol.', '2-methylbutan-2-ol.']),

    Q(1, 'TH',
      'Ester nào sau đây phản ứng với dung dịch NaOH dư (đun nóng) theo đúng tỉ lệ mol 1 : 2?',
      'HCOOC~6~H~5~.',
      ['CH~3~COOC~2~H~5~.', 'C~6~H~5~COOCH~3~.', 'CH~3~COOCH~2~C~6~H~5~.']),

    Q(1, 'TH',
      'Đốt cháy hoàn toàn một ester no, đơn chức, mạch hở bất kì (C~n~H~2n~O~2~, n ≥ 2) luôn thu được sản phẩm cháy có tỉ lệ số mol n~CO2~ : n~H2O~ bằng',
      None, None, keep_order=True,
      ordered_opts=['1 : 1.', '1 : 2.', '2 : 1.', '2 : 3.'], ordered_ans='A'),

    Q(1, 'VD',
      'Xà phòng hóa hoàn toàn 1 mol ester X bằng dung dịch NaOH dư, đun nóng thu được 2 mol CH~3~COONa và 1 mol ethylene glycol (HOCH~2~CH~2~OH). Công thức cấu tạo của X là',
      'CH~3~COOCH~2~CH~2~OOCCH~3~.',
      ['CH~3~OOC–COOCH~3~.',
       'CH~3~OOC–CH~2~–COOCH~3~.',
       'C~2~H~5~OOC–COOC~2~H~5~.']),

    Q(1, 'VD',
      'Cho các ester sau: (1) CH~3~COOC~2~H~5~; (2) CH~3~COOCH=CH~2~; (3) HCOOC~6~H~5~; (4) C~2~H~5~COOCH~3~; (5) (C~17~H~35~COO)~3~C~3~H~5~. Khi thủy phân hoàn toàn từng ester trong dung dịch NaOH dư, đun nóng, số trường hợp thu được alcohol là',
      None, None, keep_order=True,
      ordered_opts=['2.', '3.', '4.', '5.'], ordered_ans='B'),

    # =========================================================================
    # CHƯƠNG 2: CARBOHYDRATE (25 CÂU: Câu 26 -> Câu 50)
    # =========================================================================
    Q(2, 'NB',
      'Ở nhiệt độ thường, khi cho dung dịch glucose tác dụng với Cu(OH)~2~ trong môi trường kiềm thì Cu(OH)~2~ tan tạo thành dung dịch có màu gì?',
      'Màu xanh lam.',
      ['Màu tím.', 'Màu đỏ gạch.', 'Màu vàng đậm.']),

    Q(2, 'NB',
      'Đun nóng dung dịch glucose với Cu(OH)~2~ trong môi trường kiềm thu được kết tủa có công thức và màu sắc là',
      'Cu~2~O, màu đỏ gạch.',
      ['CuO, màu đen.', 'Cu, màu đỏ đồng.', 'Cu(OH)~2~, màu xanh nhạt.']),

    Q(2, 'NB',
      'Khi đun nóng dung dịch glucose với thuốc thử Tollens ([Ag(NH~3~)~2~]OH), phản ứng tạo ra lớp kim loại sáng bóng bám trên thành ống nghiệm là',
      'Ag.',
      ['Cu.', 'Hg.', 'Al.']),

    Q(2, 'NB',
      'Cho dung dịch glucose tác dụng với nước bromine (Br~2~), màu vàng nâu của nước bromine bị mất đi và thu được sản phẩm hữu cơ là',
      'gluconic acid (HOCH~2~[CHOH]~4~COOH).',
      ['sorbitol (HOCH~2~[CHOH]~4~CH~2~OH).',
       'ammonium gluconate (HOCH~2~[CHOH]~4~COONH~4~).',
       'acetic acid (CH~3~COOH).']),

    Q(2, 'NB',
      'Thuốc thử nào sau đây dùng để phân biệt dung dịch glucose và dung dịch fructose ở điều kiện thường?',
      'Nước bromine (Br~2~).',
      ['Thuốc thử Tollens ([Ag(NH~3~)~2~]OH, t^o^).',
       'Cu(OH)~2~ trong môi trường kiềm ở nhiệt độ thường.',
       'Cu(OH)~2~ trong môi trường kiềm khi đun nóng.']),

    Q(2, 'NB',
      'Phản ứng lên men rượu glucose nhờ xúc tác enzyme (C~6~H~12~O~6~ → 2C~2~H~5~OH + 2X) giải phóng chất khí X là',
      'CO~2~.',
      ['H~2~.', 'O~2~.', 'CH~4~.']),

    Q(2, 'NB',
      'Khi lên men lactic glucose dưới tác dụng của vi khuẩn lactic (như trong quá trình làm sữa chua), sản phẩm thu được là',
      'lactic acid (CH~3~CH(OH)COOH).',
      ['ethanol (C~2~H~5~OH).',
       'gluconic acid (HOCH~2~[CHOH]~4~COOH).',
       'formic acid (HCOOH).']),

    Q(2, 'NB',
      'Thủy phân hoàn toàn saccharose trong môi trường acid (đun nóng) hoặc nhờ enzyme thích hợp thu được hai monosaccharide là',
      'glucose và fructose.',
      ['chỉ có glucose.',
       'chỉ có fructose.',
       'glucose và galactose.']),

    Q(2, 'NB',
      'Thủy phân hoàn toàn tinh bột hoặc cellulose trong môi trường acid đun nóng chỉ thu được sản phẩm hữu cơ duy nhất là',
      'glucose.',
      ['fructose.', 'saccharose.', 'maltose.']),

    Q(2, 'NB',
      'Nhỏ vài giọt dung dịch iodine (I~2~) vào ống nghiệm chứa hồ tinh bột ở nhiệt độ thường, hiện tượng quan sát được là dung dịch chuyển sang màu',
      'xanh tím.',
      ['đỏ gạch.', 'vàng chanh.', 'hồng cánh sen.']),

    Q(2, 'NB',
      'Carbohydrate nào sau đây không tham gia phản ứng thủy phân trong dung dịch acid loãng, đun nóng?',
      'Glucose.',
      ['Saccharose.', 'Tinh bột.', 'Cellulose.']),

    Q(2, 'NB',
      'Khi đun nóng cellulose với hỗn hợp HNO~3~ đặc và H~2~SO~4~ đặc, sản phẩm chính thu được dùng để chế tạo thuốc súng không khói có tên gọi là',
      'cellulose trinitrate.',
      ['cellulose triacetate.', 'glucose trinitrate.', 'ammonium nitrate.']),

    Q(2, 'NB',
      'Cellulose không tan trong nước và các dung môi hữu cơ thông thường, nhưng tan được trong thuốc thử nào sau đây?',
      'Nước Schweizer ([Cu(NH~3~)~4~](OH)~2~).',
      ['Dung dịch NaOH loãng ở nhiệt độ thường.',
       'Dung dịch HCl loãng ở nhiệt độ thường.',
       'Nước bromine (Br~2~).']),

    Q(2, 'TH',
      'Fructose có nhóm chức ketone nhưng vẫn tham gia phản ứng tráng bạc với thuốc thử Tollens và tạo kết tủa đỏ gạch với Cu(OH)~2~/OH^-^ (t^o^) là vì',
      'trong môi trường kiềm, fructose chuyển hóa thuận nghịch thành glucose.',
      ['nhóm chức ketone của fructose có tính khử mạnh hơn nhóm aldehyde.',
       'fructose bị thủy phân trong môi trường kiềm tạo thành hai phân tử aldehyde.',
       'fructose có nhiều nhóm –OH liền kề nên khử trực tiếp được Ag^+^.']),

    Q(2, 'TH',
      'Đun nóng 1 mol glucose với lượng dư thuốc thử Tollens ([Ag(NH~3~)~2~]OH), lượng kim loại Ag tối đa thu được là',
      None, None, keep_order=True,
      ordered_opts=['1 mol.', '2 mol.', '3 mol.', '4 mol.'], ordered_ans='B'),

    Q(2, 'TH',
      'Phản ứng của glucose với CH~3~OH (có mặt khí HCl khan) tạo thành methyl α-glucoside và methyl β-glucoside chứng minh trong phân tử glucose dạng mạch vòng có',
      'nhóm –OH hemiacetal.',
      ['nhóm chức aldehyde (–CHO).',
       'nhóm chức carboxyl (–COOH).',
       'liên kết đôi C=C trong vòng.']),

    Q(2, 'TH',
      'Phản ứng nào sau đây chứng minh phân tử saccharose có nhiều nhóm –OH liền kề nhau?',
      'Hòa tan Cu(OH)~2~ ở nhiệt độ thường tạo dung dịch màu xanh lam.',
      ['Thủy phân trong môi trường acid đun nóng thu được glucose và fructose.',
       'Đun nóng với Cu(OH)~2~ trong môi trường kiềm tạo kết tủa đỏ gạch.',
       'Phản ứng với dung dịch iodine (I~2~) tạo hợp chất màu xanh tím.']),

    Q(2, 'TH',
      'Thủy phân hoàn toàn maltose (C~12~H~22~O~11~) trong môi trường acid đun nóng thu được sản phẩm duy nhất là',
      'glucose.',
      ['fructose.', 'glucose và fructose.', 'saccharose.']),

    Q(2, 'TH',
      'Chất nào sau đây không tham gia phản ứng tráng bạc với thuốc thử Tollens khi đun nóng?',
      'Saccharose.',
      ['Glucose.', 'Fructose.', 'Maltose.']),

    Q(2, 'TH',
      'Trong phản ứng quang hợp tạo tinh bột ở cây xanh (6nCO~2~ + 5nH~2~O → (C~6~H~10~O~5~)~n~ + 6nX, xúc tác ánh sáng và chất diệp lục), khí X được giải phóng ra môi trường là',
      'O~2~.',
      ['H~2~.', 'N~2~.', 'CO.']),

    Q(2, 'TH',
      'Thủy phân hoàn toàn 1 mol saccharose trong môi trường acid, trung hòa acid dư rồi cho toàn bộ sản phẩm tác dụng với lượng dư thuốc thử Tollens (đun nóng). Số mol Ag tối đa thu được là',
      None, None, keep_order=True,
      ordered_opts=['1 mol.', '2 mol.', '3 mol.', '4 mol.'], ordered_ans='D'),

    Q(2, 'TH',
      'Carbohydrate nào sau đây vừa hòa tan Cu(OH)~2~ ở nhiệt độ thường tạo dung dịch xanh lam, vừa bị thủy phân trong môi trường acid, vừa làm mất màu nước bromine?',
      'Maltose.',
      ['Saccharose.', 'Glucose.', 'Fructose.']),

    Q(2, 'TH',
      'Nhỏ vài giọt dung dịch iodine (I~2~) vào ống nghiệm chứa hồ tinh bột thấy xuất hiện màu xanh tím. Nếu đun nóng ống nghiệm rồi sau đó để nguội thì hiện tượng quan sát được là',
      'khi đun nóng màu xanh tím mất dần; khi để nguội màu xanh tím xuất hiện trở lại.',
      ['khi đun nóng màu xanh tím đậm hơn; khi để nguội màu biến mất hoàn toàn.',
       'màu xanh tím không thay đổi cả khi đun nóng lẫn khi để nguội.',
       'khi đun nóng xuất hiện kết tủa đỏ gạch; khi để nguội kết tủa tan lại.']),

    Q(2, 'VD',
      'Cho dãy các chất: glucose, fructose, saccharose, maltose, tinh bột, cellulose. Số chất trong dãy tham gia phản ứng thủy phân trong dung dịch H~2~SO~4~ loãng, đun nóng là',
      None, None, keep_order=True,
      ordered_opts=['2.', '3.', '4.', '5.'], ordered_ans='C'),

    Q(2, 'VD',
      'Cho sơ đồ các phản ứng sinh hóa (có xúc tác enzyme thích hợp): Tinh bột → X → Y → CH~3~COOH. Hai chất hữu cơ X và Y lần lượt là',
      'glucose và ethanol.',
      ['saccharose và glucose.',
       'fructose và ethanol.',
       'glucose và ethanal.']),

    # =========================================================================
    # CHƯƠNG 3: HỢP CHẤT CHỨA NITROGEN (25 CÂU: Câu 51 -> Câu 75)
    # =========================================================================
    Q(3, 'NB',
      'Dung dịch chất nào sau đây làm quỳ tím chuyển sang màu xanh?',
      'Methylamine (CH~3~NH~2~).',
      ['Aniline (C~6~H~5~NH~2~).',
       'Glycine (H~2~N–CH~2~–COOH).',
       'Ethanol (C~2~H~5~OH).']),

    Q(3, 'NB',
      'Khi cho ethylamine (C~2~H~5~NH~2~) tác dụng với dung dịch HCl thu được muối có công thức là',
      'C~2~H~5~NH~3~Cl.',
      ['C~2~H~5~NH~2~Cl.', 'CH~3~NH~3~Cl.', 'C~2~H~5~Cl.']),

    Q(3, 'NB',
      'Nhỏ vài giọt nước bromine (Br~2~) vào ống nghiệm đựng dung dịch aniline (C~6~H~5~NH~2~), hiện tượng quan sát được là',
      'xuất hiện kết tủa trắng (2,4,6-tribromoaniline).',
      ['xuất hiện kết tủa màu vàng nhạt.',
       'có bọt khí không màu thoát ra mạnh.',
       'không có hiện tượng gì xảy ra.']),

    Q(3, 'NB',
      'Để rửa sạch ống nghiệm dính aniline (C~6~H~5~NH~2~), người ta thường dùng dung dịch nào sau đây rồi tráng lại bằng nước?',
      'Dung dịch HCl.',
      ['Dung dịch NaOH.', 'Dung dịch NaCl.', 'Dung dịch Na~2~CO~3~.']),

    Q(3, 'NB',
      'Nhỏ dung dịch methylamine (CH~3~NH~2~) vào ống nghiệm chứa dung dịch FeCl~3~ thấy xuất hiện kết tủa có màu nào sau đây?',
      'Màu nâu đỏ.',
      ['Màu trắng xanh.', 'Màu xanh lam.', 'Màu vàng tươi.']),

    Q(3, 'NB',
      'Nhỏ từ từ đến dư dung dịch methylamine (CH~3~NH~2~) vào ống nghiệm chứa dung dịch CuSO~4~, hiện tượng quan sát được là',
      'xuất hiện kết tủa xanh nhạt, sau đó kết tủa tan tạo dung dịch màu xanh lam thẫm.',
      ['xuất hiện kết tủa xanh nhạt và không tan dù thêm dư methylamine.',
       'xuất hiện kết tủa màu đỏ gạch ngay ở nhiệt độ thường.',
       'dung dịch không đổi màu và không có kết tủa tạo thành.']),

    Q(3, 'NB',
      'Để khử mùi tanh của cá (gây ra chủ yếu bởi trimethylamine và một số amine dễ bay hơi), trong chế biến thực phẩm người ta thường dùng',
      'giấm ăn hoặc nước cốt chanh (chứa carboxylic acid).',
      ['dung dịch nước vôi trong (Ca(OH)~2~).',
       'dung dịch xút loãng (NaOH).',
       'nước muối ăn bão hòa (NaCl).']),

    Q(3, 'NB',
      'Khi cho ethylamine (C~2~H~5~NH~2~) tác dụng với nitrous acid (HNO~2~) ở nhiệt độ thường thu được ethanol (C~2~H~5~OH), nước và khí nào sau đây?',
      'N~2~.',
      ['NH~3~.', 'NO~2~.', 'H~2~.']),

    Q(3, 'NB',
      'Cho aniline (C~6~H~5~NH~2~) phản ứng với hỗn hợp NaNO~2~ và dung dịch HCl dư ở nhiệt độ thấp (0 – 5^o^C) thu được muối diazonium có công thức là',
      '[C~6~H~5~N~2~]^+^Cl^-^.',
      ['C~6~H~5~NH~3~Cl.', 'C~6~H~5~NO~2~.', 'C~6~H~5~OH.']),

    Q(3, 'NB',
      'Cho glycine (H~2~N–CH~2~–COOH) tác dụng hoàn toàn với dung dịch NaOH thu được muối có công thức là',
      'H~2~N–CH~2~–COONa.',
      ['NaHN–CH~2~–COOH.',
       'H~2~N–CH~2~–CH~2~–COONa.',
       'NaHN–CH~2~–COONa.']),

    Q(3, 'NB',
      'Cho alanine (CH~3~–CH(NH~2~)–COOH) tác dụng với dung dịch HCl dư thu được sản phẩm là',
      'ClH~3~N–CH(CH~3~)–COOH.',
      ['H~2~N–CH(CH~3~)–COCl.',
       'ClH~3~N–CH~2~–COOH.',
       'CH~3~–CH(NH~2~)–COONa.']),

    Q(3, 'NB',
      'Phản ứng hóa học nào sau đây thể hiện tính chất lưỡng tính của amino acid?',
      'Vừa tác dụng với dung dịch HCl, vừa tác dụng với dung dịch NaOH.',
      ['Vừa tác dụng với Na kim loại, vừa tác dụng với alcohol.',
       'Vừa tham gia phản ứng tráng bạc, vừa tham gia phản ứng trùng ngưng.',
       'Vừa tác dụng với nước bromine, vừa tác dụng với dung dịch CuSO~4~.']),

    Q(3, 'NB',
      'Chất nào sau đây có phản ứng màu biuret với Cu(OH)~2~ trong môi trường kiềm tạo thành phức chất màu tím đặc trưng?',
      'Gly–Ala–Val.',
      ['Gly–Ala.', 'Glycine.', 'Alanine.']),

    Q(3, 'NB',
      'Nhỏ vài giọt dung dịch HNO~3~ đặc vào ống nghiệm chứa dung dịch lòng trắng trứng (albumin), hiện tượng quan sát được là',
      'xuất hiện chất rắn kết tủa màu vàng.',
      ['dung dịch chuyển sang màu xanh lam trong suốt.',
       'xuất hiện kết tủa màu tím sẫm.',
       'lòng trắng trứng tan hoàn toàn thành dung dịch không màu.']),

    Q(3, 'NB',
      'Khi đun nóng dung dịch lòng trắng trứng hoặc nhỏ thêm dung dịch acid mạnh vào, protein tách ra thành chất rắn màu trắng. Hiện tượng này được gọi là',
      'sự đông tụ protein.',
      ['sự thủy phân protein.', 'sự xà phòng hóa protein.', 'sự trùng hợp protein.']),

    Q(3, 'TH',
      'Cho dung dịch NaOH dư vào ống nghiệm chứa dung dịch phenylammonium chloride (C~6~H~5~NH~3~Cl) trong suốt, hiện tượng quan sát được là',
      'dung dịch bị vẩn đục và tách lớp chất lỏng không tan do tái tạo aniline (C~6~H~5~NH~2~).',
      ['xuất hiện kết tủa trắng mịn không tan của 2,4,6-tribromoaniline.',
       'có khí mùi khai bay ra làm xanh giấy quỳ tím ẩm.',
       'dung dịch vẫn trong suốt, không có sự biến đổi nào.']),

    Q(3, 'TH',
      'Thực hiện phản ứng ester hóa giữa glycine (H~2~N–CH~2~–COOH) và ethanol (C~2~H~5~OH) khi có mặt khí HCl bão hòa làm xúc tác thu được sản phẩm hữu cơ chính là',
      'ClH~3~N–CH~2~–COOC~2~H~5~.',
      ['H~2~N–CH~2~–COOC~2~H~5~.',
       'ClH~3~N–CH~2~–COOH.',
       'C~2~H~5~NH–CH~2~–COOH.']),

    Q(3, 'TH',
      'Amino acid nào sau đây phản ứng tối đa với dung dịch NaOH theo tỉ lệ mol 1 : 2?',
      'Glutamic acid.',
      ['Glycine.', 'Alanine.', 'Lysine.']),

    Q(3, 'TH',
      'Amino acid nào sau đây phản ứng tối đa với dung dịch HCl theo tỉ lệ mol 1 : 2?',
      'Lysine.',
      ['Glycine.', 'Valine.', 'Glutamic acid.']),

    Q(3, 'TH',
      'Monosodium glutamate (mì chính / bột ngọt) được sản xuất từ phản ứng giữa glutamic acid (HOOC–CH~2~–CH~2~–CH(NH~2~)–COOH) và dung dịch NaOH theo đúng tỉ lệ mol là',
      None, None, keep_order=True,
      ordered_opts=['1 : 1.', '1 : 2.', '2 : 1.', '1 : 3.'], ordered_ans='A'),

    Q(3, 'TH',
      'Thủy phân hoàn toàn 1 mol tripeptide Gly–Ala–Val trong dung dịch NaOH dư, đun nóng cần vừa đủ bao nhiêu mol NaOH?',
      None, None, keep_order=True,
      ordered_opts=['1 mol.', '2 mol.', '3 mol.', '4 mol.'], ordered_ans='C'),

    Q(3, 'TH',
      'Thủy phân hoàn toàn dipeptide Ala–Gly trong dung dịch HCl dư, đun nóng thu được hỗn hợp gồm hai muối là',
      'ClH~3~N–CH(CH~3~)–COOH và ClH~3~N–CH~2~–COOH.',
      ['H~2~N–CH(CH~3~)–COONa và H~2~N–CH~2~–COONa.',
       'H~2~N–CH(CH~3~)–COOH và H~2~N–CH~2~–COOH.',
       'ClH~3~N–CH(CH~3~)–COCl và ClH~3~N–CH~2~–COCl.']),

    Q(3, 'TH',
      'Khi thủy phân không hoàn toàn tetrapeptide Gly–Ala–Val–Gly nhờ xúc tác enzyme thích hợp, không thể thu được dipeptide nào sau đây?',
      'Val–Ala.',
      ['Gly–Ala.', 'Ala–Val.', 'Val–Gly.']),

    Q(3, 'VD',
      'Ở pH = 2, alanine (có điểm đẳng điện pI ≈ 6,0) tồn tại chủ yếu ở dạng ion H~3~N^+^–CH(CH~3~)–COOH. Khi đặt dung dịch này vào điện trường một chiều, dạng ion này sẽ',
      'di chuyển về phía cực âm (cathode).',
      ['di chuyển về phía cực dương (anode).',
       'đứng yên ở vị trí ban đầu, không di chuyển.',
       'bị phân hủy thành khí N~2~ và propanoic acid.']),

    Q(3, 'VD',
      'Cho dãy các chất sau: CH~3~NH~2~, C~6~H~5~NH~2~, Gly–Ala, Gly–Ala–Gly, lòng trắng trứng (albumin). Số chất trong dãy có phản ứng màu biuret với Cu(OH)~2~ trong môi trường kiềm tạo màu tím là',
      None, None, keep_order=True,
      ordered_opts=['1.', '2.', '3.', '4.'], ordered_ans='B'),

    # =========================================================================
    # CHƯƠNG 4: POLYMER (25 CÂU: Câu 76 -> Câu 100)
    # =========================================================================
    Q(4, 'NB',
      'Polyethylene (PE) được tổng hợp trực tiếp bằng phản ứng trùng hợp monomer nào sau đây?',
      'CH~2~=CH~2~.',
      ['CH~2~=CH–CH~3~.', 'CH~2~=CHCl.', 'CH≡CH.']),

    Q(4, 'NB',
      'Poly(vinyl chloride) (PVC) được điều chế bằng phản ứng trùng hợp monomer có công thức là',
      'CH~2~=CHCl.',
      ['CH~2~=CH–CH~2~Cl.', 'CH~3~–CH~2~Cl.', 'CF~2~=CF~2~.']),

    Q(4, 'NB',
      'Polystyrene (PS) được tổng hợp bằng phản ứng trùng hợp monomer nào sau đây?',
      'C~6~H~5~–CH=CH~2~.',
      ['CH~2~=CH–CH=CH~2~.', 'CH~2~=CH–CN.', 'CH~2~=CH–COOCH~3~.']),

    Q(4, 'NB',
      'Polypropylene (PP) được điều chế bằng phản ứng trùng hợp monomer nào sau đây?',
      'CH~2~=CH–CH~3~.',
      ['CH~2~=CH~2~.', 'CH~2~=C(CH~3~)~2~.', 'CH~2~=CH–CH=CH~2~.']),

    Q(4, 'NB',
      'Thủy tinh hữu cơ Plexiglas (PMMA) được tổng hợp bằng phản ứng trùng hợp monomer nào sau đây?',
      'CH~2~=C(CH~3~)–COOCH~3~.',
      ['CH~2~=CH–COOCH~3~.', 'CH~3~COOCH=CH~2~.', 'CH~2~=CH–COOH.']),

    Q(4, 'NB',
      'Tơ nitron (hay tơ olon) được tổng hợp bằng phản ứng trùng hợp monomer nào sau đây?',
      'Acrylonitrile (CH~2~=CH–CN).',
      ['Vinyl chloride (CH~2~=CHCl).',
       'Styrene (C~6~H~5~–CH=CH~2~).',
       'Methyl methacrylate (CH~2~=C(CH~3~)–COOCH~3~).']),

    Q(4, 'NB',
      'Teflon (polytetrafluoroethylene – PTFE, dùng phủ chảo chống dính) được điều chế bằng phản ứng trùng hợp monomer nào sau đây?',
      'CF~2~=CF~2~.',
      ['CH~2~=CHF.', 'CCl~2~=CCl~2~.', 'CH~2~=CF~2~.']),

    Q(4, 'NB',
      'Cao su buna (polybutadiene) được điều chế bằng phản ứng trùng hợp monomer nào sau đây (có xúc tác Na)?',
      'Buta-1,3-diene (CH~2~=CH–CH=CH~2~).',
      ['Isoprene (CH~2~=C(CH~3~)–CH=CH~2~).',
       'Chloroprene (CH~2~=C(Cl)–CH=CH~2~).',
       'But-1-ene (CH~2~=CH–CH~2~–CH~3~).']),

    Q(4, 'NB',
      'Phản ứng đồng trùng hợp giữa buta-1,3-diene (CH~2~=CH–CH=CH~2~) và styrene (C~6~H~5~–CH=CH~2~) tạo thành loại cao su nào?',
      'Cao su buna-S.',
      ['Cao su buna-N.', 'Cao su isoprene.', 'Cao su chloroprene.']),

    Q(4, 'NB',
      'Phản ứng đồng trùng hợp giữa buta-1,3-diene và acrylonitrile (CH~2~=CH–CN) tạo thành loại cao su có tính chống dầu cao là',
      'cao su buna-N.',
      ['cao su buna-S.', 'cao su buna.', 'cao su thiên nhiên.']),

    Q(4, 'NB',
      'Tơ nylon-6,6 được tổng hợp bằng phản ứng trùng ngưng giữa adipic acid (HOOC–[CH~2~]~4~–COOH) và monomer nào sau đây?',
      'Hexamethylenediamine (H~2~N–[CH~2~]~6~–NH~2~).',
      ['Ethylenediamine (H~2~N–CH~2~–CH~2~–NH~2~).',
       '6-aminohexanoic acid (H~2~N–[CH~2~]~5~–COOH).',
       'Ethylene glycol (HO–CH~2~–CH~2~–OH).']),

    Q(4, 'NB',
      'Thực hiện phản ứng trùng ngưng 6-aminohexanoic acid (ε-aminocaproic acid: H~2~N–[CH~2~]~5~–COOH) thu được H~2~O và polymer nào sau đây?',
      'Polycaproamide (tơ nylon-6 / tơ capron).',
      ['Polyenanthamide (tơ nylon-7).',
       'Poly(hexamethylene adipamide) (tơ nylon-6,6).',
       'Poly(ethylene terephthalate) (tơ lapsan).']),

    Q(4, 'NB',
      'Tơ lapsan (poly(ethylene terephthalate) – PET) được tổng hợp bằng phản ứng trùng ngưng giữa ethylene glycol và acid nào sau đây?',
      'Terephthalic acid (p-HOOC–C~6~H~4~–COOH).',
      ['Adipic acid (HOOC–[CH~2~]~4~–COOH).',
       'Oxalic acid (HOOC–COOH).',
       'Acrylic acid (CH~2~=CH–COOH).']),

    Q(4, 'NB',
      'Trong phản ứng lưu hóa cao su thiên nhiên bằng lưu huỳnh (S) ở nhiệt độ thích hợp, các mạch polyisoprene liên kết với nhau tạo mạng không gian nhờ',
      'cầu nối disulfide (–S–S–).',
      ['liên kết ester (–COO–).',
       'liên kết peptide (–CO–NH–).',
       'liên kết hydrogen liên phân tử.']),

    Q(4, 'NB',
      'Phản ứng nào sau đây thuộc loại phản ứng tăng mạch (khâu mạch) polymer?',
      'Lưu hóa cao su thiên nhiên bằng lưu huỳnh.',
      ['Thủy phân tinh bột trong môi trường acid đun nóng.',
       'Nhiệt phân polystyrene tạo thành styrene.',
       'Thủy phân poly(vinyl acetate) trong dung dịch NaOH.']),

    Q(4, 'NB',
      'Phản ứng nào sau đây thuộc loại phản ứng cắt mạch polymer?',
      'Thủy phân tinh bột trong dung dịch H~2~SO~4~ loãng, đun nóng.',
      ['Lưu hóa cao su thiên nhiên tạo cao su lưu hóa.',
       'Cộng HCl vào liên kết đôi của polyisoprene.',
       'Thủy phân poly(vinyl acetate) thành poly(vinyl alcohol).']),

    Q(4, 'TH',
      'Phản ứng nào sau đây thuộc loại phản ứng giữ nguyên mạch polymer?',
      'Thủy phân poly(vinyl acetate) trong dung dịch NaOH tạo poly(vinyl alcohol).',
      ['Thủy phân tơ nylon-6,6 trong dung dịch HCl đun nóng.',
       'Thủy phân hoàn toàn cellulose trong môi trường acid.',
       'Lưu hóa cao su buna bằng lưu huỳnh.']),

    Q(4, 'TH',
      'Đun nóng polystyrene (PS) ở nhiệt độ thích hợp xảy ra phản ứng nhiệt phân tạo thành monomer styrene (C~6~H~5~–CH=CH~2~). Phản ứng này thuộc loại nào?',
      'Phản ứng cắt mạch polymer (giải trùng hợp).',
      ['Phản ứng tăng mạch polymer.',
       'Phản ứng giữ nguyên mạch polymer.',
       'Phản ứng trùng ngưng polymer.']),

    Q(4, 'TH',
      'Polymer nào sau đây được điều chế bằng phản ứng trùng ngưng?',
      'Nylon-6,6.',
      ['Polyethylene (PE).', 'Poly(vinyl chloride) (PVC).', 'Polystyrene (PS).']),

    Q(4, 'TH',
      'Polymer nào sau đây có thể được tổng hợp bằng cả phản ứng trùng hợp (từ caprolactam) lẫn phản ứng trùng ngưng (từ 6-aminohexanoic acid)?',
      'Tơ nylon-6 (tơ capron).',
      ['Tơ nylon-6,6.', 'Tơ nitron (olon).', 'Tơ lapsan (PET).']),

    Q(4, 'TH',
      'Monomer nào sau đây có khả năng tham gia phản ứng trùng ngưng tạo thành polymer?',
      'H~2~N–[CH~2~]~6~–COOH.',
      ['CH~2~=CH–CH~3~.', 'CH~2~=CHCl.', 'C~6~H~5~–CH=CH~2~.']),

    Q(4, 'TH',
      'Quần áo làm từ tơ nylon-6,6 hoặc tơ tằm không nên giặt bằng xà phòng có độ kiềm cao hay ngâm trong dung dịch acid mạnh vì trong môi trường này dễ xảy ra phản ứng',
      'thủy phân các liên kết amide (–CO–NH–) làm cắt mạch polymer.',
      ['trùng hợp tiếp nối làm sợi tơ trở nên cứng giòn.',
       'lưu hóa mạch polymer làm sợi tơ bị co rút mạnh.',
       'cộng hợp nước vào liên kết đôi C=C làm hỏng sợi tơ.']),

    Q(4, 'TH',
      'Phản ứng trùng hợp 2-chlorobuta-1,3-diene (CH~2~=C(Cl)–CH=CH~2~) tạo thành loại cao su tổng hợp bền với dầu và khó cháy là',
      'cao su chloroprene.',
      ['cao su buna.', 'cao su buna-S.', 'cao su isoprene.']),

    Q(4, 'VD',
      'Để điều chế nhựa phenol-formaldehyde (nhựa novolac), người ta thực hiện phản ứng trùng ngưng (có xúc tác acid) giữa formaldehyde (HCHO) với chất nào sau đây?',
      'Phenol (C~6~H~5~OH).',
      ['Aniline (C~6~H~5~NH~2~).',
       'Benzoic acid (C~6~H~5~COOH).',
       'Styrene (C~6~H~5~–CH=CH~2~).']),

    Q(4, 'VD',
      'Cho các polymer sau: (1) PE; (2) PVC; (3) nylon-6,6; (4) tơ nitron; (5) poly(ethylene terephthalate); (6) cao su buna-S. Số polymer được điều chế bằng phản ứng trùng hợp là',
      None, None, keep_order=True,
      ordered_opts=['2.', '3.', '4.', '5.'], ordered_ans='C'),
]


def add_marked_runs(p, text, size=12, bold=False, color=None, underline=False):
    tokens = re.split(r'(~[^~]+~|\^[^\^]+\^)', text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run()
        r.font.name = 'Times New Roman'
        r.font.size = Pt(size)
        r.bold = bold
        r.underline = underline
        if color:
            r.font.color.rgb = color
        if tok.startswith('~') and tok.endswith('~') and len(tok) > 2:
            r.text = tok[1:-1]
            r.font.subscript = True
        elif tok.startswith('^') and tok.endswith('^') and len(tok) > 2:
            r.text = tok[1:-1]
            r.font.superscript = True
        else:
            r.text = tok


def add_azota_options(doc, opts, correct_ans):
    plain_lens = [len(re.sub(r'[~^]', '', opts[k])) for k in 'ABCD']
    max_len = max(plain_lens)

    def render_opt(p, letter, txt, prefix_tab=False):
        if prefix_tab:
            p.add_run('\t')
        is_corr = (letter == correct_ans)
        r_lbl = p.add_run(f"{letter}.")
        r_lbl.bold = True
        r_lbl.underline = is_corr
        r_lbl.font.name = 'Times New Roman'
        r_lbl.font.size = Pt(12)
        r_lbl.font.color.rgb = COLOR_AZOTA_BLUE

        r_sp = p.add_run(' ')
        r_sp.font.name = 'Times New Roman'
        r_sp.font.size = Pt(12)

        add_marked_runs(p, txt, size=12, bold=False, color=None, underline=False)

    if max_len <= 36:
        for pair in [('A', 'B'), ('C', 'D')]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(8.5), WD_TAB_ALIGNMENT.LEFT)
            render_opt(p, pair[0], opts[pair[0]], False)
            render_opt(p, pair[1], opts[pair[1]], True)
    else:
        for letter in 'ABCD':
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            render_opt(p, letter, opts[letter], False)


def assign_balanced_answers(questions, seed=20261228):
    """Phân bổ đáp án A/B/C/D đều 25/25/25/25 và tránh lặp cùng 1 đáp án quá 2 câu liên tiếp."""
    rng = random.Random(seed)
    fixed_counts = Counter(q['ans'] for q in questions if q['keep_order'])
    target_per_letter = {'A': 25, 'B': 25, 'C': 25, 'D': 25}

    pool = []
    for L in 'ABCD':
        rem = target_per_letter[L] - fixed_counts[L]
        assert rem >= 0, f"Too many fixed answers for {L}"
        pool.extend([L] * rem)

    # Try shuffles until no 3 consecutive identical letters
    best_seq = None
    for attempt in range(500):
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


def validate_questions(final_qs):
    assert len(final_qs) == 100, f"Expected 100 questions, got {len(final_qs)}"
    ch_counts = Counter(q['ch'] for q in final_qs)
    assert ch_counts == {1: 25, 2: 25, 3: 25, 4: 25}, f"Bad chapter counts: {ch_counts}"

    seen_stems = set()
    for q in final_qs:
        assert q['answer'] in ('A', 'B', 'C', 'D')
        assert q['stem'] not in seen_stems, f"Duplicate stem at Q{q['num']}"
        seen_stems.add(q['stem'])

        # Check balanced ~ and ^
        for field_name, txt in [('stem', q['stem'])] + [(k, q['opts'][k]) for k in 'ABCD']:
            assert txt, f"Empty {field_name} at Q{q['num']}"
            assert txt.count('~') % 2 == 0, f"Unbalanced ~ at Q{q['num']} {field_name}: {txt}"
            assert txt.count('^') % 2 == 0, f"Unbalanced ^ at Q{q['num']} {field_name}: {txt}"

        # Check 4 distinct options
        opt_vals = [q['opts'][k].lower() for k in 'ABCD']
        assert len(set(opt_vals)) == 4, f"Duplicate options at Q{q['num']}: {opt_vals}"


def build_docx(final_qs):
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

    p_sec = doc.add_paragraph()
    p_sec.paragraph_format.space_before = Pt(4)
    p_sec.paragraph_format.space_after = Pt(6)
    r_s1 = p_sec.add_run('PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. ')
    r_s1.bold = True
    r_s1.font.name = 'Times New Roman'
    r_s1.font.size = Pt(12)
    r_s2 = p_sec.add_run('Thí sinh trả lời từ câu 1 đến câu 100. Mỗi câu hỏi thí sinh chỉ chọn một phương án.')
    r_s2.font.name = 'Times New Roman'
    r_s2.font.size = Pt(12)

    for q in final_qs:
        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = Pt(6)
        p_q.paragraph_format.space_after = Pt(3)
        r_num = p_q.add_run(f"Câu {q['num']}. ")
        r_num.bold = True
        r_num.font.name = 'Times New Roman'
        r_num.font.size = Pt(12)
        r_num.font.color.rgb = COLOR_AZOTA_BLUE

        add_marked_runs(p_q, q['stem'], size=12)
        add_azota_options(doc, q['opts'], q['answer'])

    os.makedirs(os.path.dirname(OUT_MAIN), exist_ok=True)
    os.makedirs(os.path.dirname(OUT_BANK), exist_ok=True)
    doc.save(OUT_MAIN)
    shutil.copy2(OUT_MAIN, OUT_BANK)


def verify_docx_azota(path, final_qs):
    d = docx.Document(path)
    assert len(d.tables) == 0, f"Found {len(d.tables)} tables in Azota file!"
    for s in d.sections:
        assert not s.header.paragraphs[0].text.strip(), "Header is not empty!"
        assert not s.footer.paragraphs[0].text.strip(), "Footer is not empty!"

    q_count = 0
    underlined_per_q = []
    cur_u = None
    for p in d.paragraphs:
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

    assert q_count == 100, f"Expected 100 Câu in DOCX, got {q_count}"
    assert len(underlined_per_q) == 100
    for idx, (u_list, q) in enumerate(zip(underlined_per_q, final_qs), 1):
        expected = [f"{q['answer']}."]
        assert u_list == expected, f"Mismatch underline at Q{idx}: got {u_list}, expected {expected}"
    print("DOCX Azota verification PASSED: 100/100 câu, 0 bảng, 0 header/footer, gạch chân chuẩn xác 100%!")


def main():
    final_qs = assign_balanced_answers(QUESTIONS)
    validate_questions(final_qs)

    print("Chapter distribution:", dict(sorted(Counter(q['ch'] for q in final_qs).items())))
    print("Level distribution  :", dict(Counter(q['level'] for q in final_qs)))
    print("Answer distribution :", dict(sorted(Counter(q['answer'] for q in final_qs).items())))

    os.makedirs(os.path.dirname(OUT_AUDIT), exist_ok=True)
    with open(OUT_AUDIT, 'w', encoding='utf-8') as f:
        for q in final_qs:
            f.write(f"Câu {q['num']:03d} [Ch{q['ch']} | {q['level']} | ĐA={q['answer']}]\n")
            f.write(f"  {q['stem']}\n")
            for k in 'ABCD':
                mark = '*' if k == q['answer'] else ' '
                f.write(f"   {mark}{k}. {q['opts'][k]}\n")

    build_docx(final_qs)
    verify_docx_azota(OUT_MAIN, final_qs)
    print(f"Saved main : {OUT_MAIN}")
    print(f"Saved bank : {OUT_BANK}")
    print(f"Saved audit: {OUT_AUDIT}")


if __name__ == '__main__':
    main()
