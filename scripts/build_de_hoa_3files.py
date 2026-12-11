import os
import re
import sys
import json
import time
import shutil
import datetime
from collections import defaultdict

import docx
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = r'c:\Antigravity_Thanh\San_Pham'
OUT_DIR = os.path.join(ROOT, 'de_hoa')

RED_HEXES = {
    'C62828', 'D32F2F', 'FF0000', 'B71C1C', 'E53935', 'DC143C',
    'CC0000', 'C00000', 'D50000', 'E60000', 'A00000', 'B00020',
    '990000', 'AA0000', 'E00000', 'F44336'
}


def is_red(run):
    if not run.font or not run.font.color or not run.font.color.rgb:
        return False
    hex_str = str(run.font.color.rgb).upper()
    if hex_str in RED_HEXES:
        return True
    try:
        r = int(hex_str[0:2], 16)
        g = int(hex_str[2:4], 16)
        b = int(hex_str[4:6], 16)
        return r >= 150 and g <= 80 and b <= 80
    except Exception:
        return False


def iter_block_paragraphs(doc):
    """Yield (Paragraph, in_table) in true document order."""
    body = doc.element.body
    for child in body.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, doc), False
        elif isinstance(child, CT_Tbl):
            tbl = Table(child, doc)
            seen_cells = set()
            for row in tbl.rows:
                for cell in row.cells:
                    if id(cell._tc) in seen_cells:
                        continue
                    seen_cells.add(id(cell._tc))
                    for p in cell.paragraphs:
                        yield p, True


def collect_exams():
    entries = []
    for dirpath, dirnames, filenames in os.walk(ROOT):
        rel = os.path.relpath(dirpath, ROOT)
        if any(rel.startswith(p) for p in [
            'images_', 'So_Do_', 'Thi_Nghiem_', 'Cong_Thuc_',
            'Ban_Kinh_', 'Bang_Do_', 'de_hoa'
        ]):
            continue
        if 'images_' in rel:
            continue
        by_stem = defaultdict(dict)
        for f in filenames:
            if f.startswith('~$'):
                continue
            if not f.endswith(('.docx', '.pdf', '.tex')):
                continue
            if any(k in f for k in [
                'TrinhChieu', 'DayTrenManHinh', 'Ngan_Hang_', 'Azota',
                'BANG_DAP_AN', 'Bang_Dap_An', 'Bang_Cham', 'Tong_Hop_',
                'KHTN', 'Chuyen_De_', 'Slide_', 'Huong_Dan_Cham',
                'Tron_Bo_10_De', 'CapNhat', 'De_To36_Hoa12_PinDien_DienPhan'
            ]):
                continue
            m_grade = re.search(r'Hoa[\s_]*(10|11|12)', f, re.I) or re.search(r'Hoa[\s_]*(10|11|12)', rel, re.I)
            if not m_grade:
                continue
            grade = m_grade.group(1)
            base, ext = os.path.splitext(f)
            if base.endswith('_GiaoVien'):
                stem = base[:-9]
                kind = 'GV' + ext
            elif base.endswith('_HocSinh'):
                stem = base[:-8]
                kind = 'HS' + ext
            else:
                stem = base
                kind = 'RAW' + ext
            by_stem[(grade, stem)][kind] = os.path.join(dirpath, f)
        for (grade, stem), files in sorted(by_stem.items()):
            entries.append((grade, rel, stem, files))

    # Deduplicate preferring root '.' over subfolders
    entries.sort(key=lambda x: (0 if x[1] == '.' else 1, x[0], x[2]))
    seen = set()
    unique = []
    for grade, rel, stem, files in entries:
        if (grade, stem) in seen:
            continue
        seen.add((grade, stem))
        unique.append((grade, rel, stem, files))
    unique.sort(key=lambda x: (int(x[0]), x[2]))
    return unique


def detect_part_header(text, in_table=False):
    if in_table:
        return None
    raw = text.strip()
    if not raw:
        return None
    # Ignore bulleted body lines like "- Phần 2 nguyên tử H..."
    if re.match(r'^[\-\*\+•]\s+', raw):
        return None
    t = re.sub(r'^[\u25a0\u25aa\u25ba\u25cf\s]+', '', raw)
    if not t:
        return None
    if re.match(r'^(?:BẢNG\s+ĐÁP\s+ÁN|TÓM\s+TẮT\s+ĐÁP\s+ÁN|ĐÁP\s+ÁN\s+THAM\s+KHẢO|ĐÁP\s+ÁN\s+RÚT\s+GỌN)', t, re.I):
        return 'SUMMARY'
    if re.match(r'^\d+\.\s*(?:Đáp án\s+)?(?:PHẦN|Phần|TÓM TẮT)', t, re.I):
        return 'SUMMARY_LINE'
    if re.match(r'^Phần\s+(?:I|II|III)\s*\([^\)]+\)\s*:\s*(?:1\.|Câu\s+1)', t, re.I):
        return 'SUMMARY_LINE'
    if re.match(r'^---+\s*HẾT\s*---+', t, re.I) or re.match(r'^HẾT\s*$', t, re.I):
        return 'END'
    # Essay section headers
    if re.match(r'^(?:[A-Z]\.\s*)?(?:PHẦN\s+)?TỰ\s+LUẬN\b', t, re.I):
        return 4
    if re.match(r'^(?:PHẦN|Phần)\s+(?:IV|4)(?:\s*[\.:\(\[]|\s*$)', t):
        return 4
    if re.match(r'^IV\.\s*', t):
        return 4
    # Part III
    if re.match(r'^(?:PHẦN|Phần)\s+(?:III|3)(?:\s*[\.:\(\[]|\s*$)', t) or re.match(r'^III\.\s*(?:TRẮC NGHIỆM|CÂU TRẮC NGHIỆM|TRẢ LỜI|TỰ LUẬN)', t, re.I):
        if re.search(r'tự\s*luận', t, re.I) and not re.search(r'trả\s*lời\s*ngắn', t, re.I):
            return 4
        return 3
    # Part II
    if re.match(r'^(?:PHẦN|Phần)\s+(?:II|2)(?:\s*[\.:\(\[]|\s*$)', t) or re.match(r'^II\.\s*(?:TRẮC NGHIỆM|CÂU TRẮC NGHIỆM|ĐÚNG)', t, re.I):
        return 2
    # Part I
    if re.match(r'^(?:PHẦN|Phần)\s+(?:I|1)(?:\s*[\.:\(\[]|\s*$)', t) or re.match(r'^I\.\s*(?:TRẮC NGHIỆM|CÂU TRẮC NGHIỆM)', t, re.I):
        return 1
    if re.match(r'^A\.\s*PHẦN\s+TRẮC\s+NGHIỆM\s*\(\d+\s*CÂU', t, re.I):
        return 1
    return None


def has_real_questions(plist):
    return any(re.match(r'^Câu\s+\d+\s*[\.:]', p.text.strip()) for p, in_tbl in plist if not in_tbl)


def split_into_parts(doc):
    parts = {1: [], 2: [], 3: [], 4: []}
    part_headers = {}
    cur_part = 0
    in_summary = False

    for p, in_tbl in iter_block_paragraphs(doc):
        t = p.text.strip()
        if not t:
            continue
        ph = detect_part_header(t, in_table=in_tbl)
        has_any_real_q = any(has_real_questions(parts[k]) for k in (1, 2, 3))
        if ph in ('SUMMARY', 'SUMMARY_LINE'):
            if has_any_real_q:
                break
            else:
                in_summary = True
                continue
        if ph == 'END':
            if has_any_real_q:
                break
            continue
        if ph in (1, 2, 3, 4):
            if has_real_questions(parts[ph]):
                break
            parts[ph] = []
            cur_part = ph
            part_headers[ph] = t
            in_summary = False
            continue
        if in_summary and not has_any_real_q:
            continue
        if cur_part in parts:
            parts[cur_part].append((p, in_tbl))
    return parts, part_headers


def group_questions(plist, stop_on_essay_marker=False):
    blocks = []
    cur_q = None
    for p, in_tbl in plist:
        t = p.text.strip()
        if stop_on_essay_marker and not in_tbl:
            if re.match(r'^(?:[A-Z]\.\s*)?(?:PHẦN\s+)?TỰ\s+LUẬN\b', t, re.I):
                break
        m_q = None if in_tbl else re.match(r'^Câu\s+(\d+)\s*[\.:]', t)
        if m_q:
            q_idx = int(m_q.group(1))
            if stop_on_essay_marker and re.search(r'\(\d+[,\.]\d+\s*điểm\)', t) and (q_idx == 1 and (len(blocks) > 0 or cur_q is not None)):
                break
            if cur_q is not None:
                blocks.append(cur_q)
            cur_q = (q_idx, [(p, in_tbl)])
        elif cur_q is not None:
            cur_q[1].append((p, in_tbl))
    if cur_q is not None:
        blocks.append(cur_q)
    return blocks


def extract_answers(gv_docx_path):
    doc = docx.Document(gv_docx_path)
    parts, part_headers = split_into_parts(doc)

    # Top/bottom summary fallback for Part 3
    summary_p3 = {}
    for p, in_tbl in iter_block_paragraphs(doc):
        t = p.text.strip()
        if re.search(r'Câu\s+1\s*[:\-].*Câu\s+2\s*[:\-]', t):
            for m in re.finditer(r'Câu\s+(\d+)\s*[:\-]\s*([\-+]?\d+(?:[,\.]\d+)?)', t):
                summary_p3[int(m.group(1))] = m.group(2)

    # ---- Part 1 ----
    part1 = []
    for qnum, plist in group_questions(parts[1]):
        ans = None
        for p, in_tbl in plist:
            t = p.text.strip()
            for pat in [
                r'(?:Đáp án đúng|Đáp án|Chọn đáp án|Chọn|ĐA)\s*[:\-]?\s*\(?([A-D])\)?(?:\b|\.)',
                r'\(Chọn\s+([A-D])\)',
                r'[➔→⇒]\s*(?:Chọn|Đáp án(?:\s+đúng)?)\s*[:\-]?\s*([A-D])\b',
            ]:
                m = re.search(pat, t)
                if m:
                    ans = m.group(1)
        if not ans:
            red_opts = []
            for p, in_tbl in plist:
                for r in p.runs:
                    if is_red(r):
                        m = re.search(r'(?:^|\t|\s)([A-D])\.(?:\s|$)', r.text)
                        if m:
                            red_opts.append(m.group(1))
            if red_opts:
                ans = red_opts[0]
        if not ans:
            for p, in_tbl in plist:
                for r in p.runs:
                    if r.underline and r.bold:
                        m = re.search(r'(?:^|\t|\s)([A-D])\.(?:\s|$)', r.text)
                        if m:
                            ans = m.group(1)
                            break
        part1.append(ans)

    # ---- Part 2 ----
    part2 = []
    for qnum, plist in group_questions(parts[2]):
        stmt_map = {}
        last_stmt_key = None
        for p, in_tbl in plist:
            t = p.text.strip()
            m_st = re.match(r'^(?:[•\-\*]\s*)?(?:Ý\s+)?([a-d])\s*[\)\.]\s*(.+)', t)
            if m_st:
                key = m_st.group(1)
                rest = m_st.group(2)
                last_stmt_key = key
                m_start = re.match(r'^(?:\[\s*(ĐÚNG|SAI|Đ|S)(?:\s*\|[^\]]*)?\s*\]|\*?(Đúng|Sai)\*?[\.:;\-\s])', rest, re.I)
                if m_start:
                    val = (m_start.group(1) or m_start.group(2)).upper()
                    stmt_map[key] = val.startswith('Đ')
                    continue
                m_end = re.search(r'(?:(?:[➔→⇒]|-->|->)\s*)?[\(\[]?\s*(Đúng|Sai|Đ|S)\s*[\)\]]?\s*\.?$', rest, re.I)
                if m_end and re.search(r'(?:[➔→⇒]|-->|->|\(|\[\s*(?:ĐÚNG|SAI))', rest[-25:], re.I):
                    val = m_end.group(1).upper()
                    stmt_map[key] = val.startswith('Đ')
                    continue
                red_txt = ''.join(r.text for r in p.runs if is_red(r)).strip()
                m_red = re.search(r'\b(Đúng|Sai|Đ|S)\b', red_txt, re.I)
                if m_red and key not in stmt_map:
                    stmt_map[key] = m_red.group(1).upper().startswith('Đ')
                    continue
            else:
                m_g = re.match(r'^Giải thích\s+ý\s+([a-d])\s*[\)\.:]\s*(Đúng|Sai)\b', t, re.I)
                if m_g:
                    stmt_map[m_g.group(1)] = m_g.group(2).upper().startswith('Đ')
                    continue
                m_next = re.match(r'^(?:->|-->|➔|→|⇒)\s*(Đúng|Sai)\b', t, re.I)
                if m_next and last_stmt_key and last_stmt_key not in stmt_map:
                    stmt_map[last_stmt_key] = m_next.group(1).upper().startswith('Đ')
                    continue
            if len(stmt_map) < 4:
                for m_inline in re.finditer(r'\b([a-d])\s*[\)\.\-:]\s*(Đúng|Sai|Đ|S)\b', t):
                    k, v = m_inline.group(1), m_inline.group(2)
                    if k not in stmt_map:
                        stmt_map[k] = v.upper().startswith('Đ')
        ordered = {k: stmt_map[k] for k in ('a', 'b', 'c', 'd') if k in stmt_map}
        part2.append(ordered)

    # ---- Part 3 ----
    p3_header = part_headers.get(3, '')
    is_mixed_essay = bool(re.search(r'tự\s*luận', p3_header, re.I))
    part3 = []
    for qnum, plist in group_questions(parts[3], stop_on_essay_marker=True):
        if is_mixed_essay:
            has_sub_ab = any(re.match(r'^[ab][\.\)]\s+', p.text.strip()) for p, _ in plist[:6])
            if has_sub_ab:
                break
        ans = None
        candidates = []
        for p, in_tbl in plist:
            t = p.text.strip()
            for pat in [
                r'(?:►\s*|➔\s*|→\s*|⇒\s*|-->\s*)?(?:Đáp án|Đáp số|Kết quả|Dãy số|Trả lời)\s*[:\-]\s*([\-+]?\d+(?:[,\.]\d+)?)',
                r'(?:►\s*|➔\s*|→\s*|⇒\s*|-->\s*)?(?:Đáp án|Đáp số|Trả lời)\s*[:\-]\s*([A-Za-z0-9,\.\-\+]+)',
            ]:
                m = re.search(pat, t, re.I)
                if m:
                    val = m.group(1).strip().rstrip('.')
                    if val and not set(val).issubset({'.', '_', '-'}):
                        candidates.append(val)
                        break
        if candidates:
            num_cands = [c for c in candidates if re.match(r'^[\-+]?\d+(?:[,\.]\d+)?$', c)]
            ans = num_cands[0] if num_cands else candidates[0]
        if not ans:
            for p, in_tbl in plist:
                red_txt = ''.join(r.text for r in p.runs if is_red(r)).strip()
                m = re.search(r'(?:Đáp án|Đáp số|Kết quả|Trả lời)?\s*[:\-]?\s*([\-+]?\d+(?:[,\.]\d+)?)\s*\.?$', red_txt)
                if m:
                    ans = m.group(1)
                    break
        if not ans and qnum in summary_p3:
            ans = summary_p3[qnum]
        if not ans:
            last_lines = [p.text.strip() for p, _ in plist[-3:]]
            for lt in reversed(last_lines):
                for pat in [
                    r'(?:là|tương ứng|dãy số)\s*[:\-]?\s*(\(\d\)(?:\s*,\s*\(\d\))+)',
                    r'dãy số\s*[:\-]?\s*(\d+(?:\s*,\s*\d+)+)',
                    r'(?:Vậy|Kết luận|Suy ra|=>|->|➔)[^\n]*?(?:là|có|bằng|=)\s*([\-+]?\d+(?:[,\.]\d+)?)\b',
                    r'=\s*([\-+]?\d+(?:[,\.]\d+)?)\s*(?:%|\(|$|\.)',
                ]:
                    m = re.search(pat, lt, re.I)
                    if m:
                        raw_v = m.group(1)
                        if '(' in raw_v or ', ' in raw_v or len(re.findall(r',', raw_v)) >= 2:
                            ans = re.sub(r'[\s,\(\)]+', '', raw_v)
                        else:
                            ans = raw_v
                        break
                if ans:
                    break
        if ans is not None:
            ans = ans.strip().rstrip('.,;')
        part3.append(ans)

    return part1, part2, part3


def infer_topic(stem):
    s = stem.upper()
    if 'GK1' in s or 'GIUA_HK1' in s:
        return 'Giữa HK1'
    if 'CK1' in s or 'CUOI_HK1' in s:
        return 'Cuối HK1'
    if 'GK2' in s or 'GIUA_HK2' in s:
        return 'Giữa HK2'
    if 'CK2' in s or 'CUOI_HK2' in s:
        return 'Cuối HK2'
    if 'ON_TAP' in s:
        return 'Ôn tập'
    if 'THI_THU' in s:
        return 'Thi thử'
    return ''


def make_readable_title(stem):
    # Clean title derived from stem (matching sample style without trailing _De)
    return stem.replace('_', ' ')


def convert_docx_batch(jobs):
    """Convert list of (docx_path, pdf_path) using a single persistent Word COM instance."""
    if not jobs:
        return
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        total = len(jobs)
        for idx, (src_docx, dst_pdf) in enumerate(jobs, 1):
            src_abs = os.path.abspath(src_docx)
            dst_abs = os.path.abspath(dst_pdf)
            os.makedirs(os.path.dirname(dst_abs), exist_ok=True)
            doc = None
            try:
                doc = word.Documents.Open(src_abs, ReadOnly=True, ConfirmConversions=False, AddToRecentFiles=False)
                # 17 = wdExportFormatPDF
                doc.ExportAsFixedFormat(
                    OutputFileName=dst_abs,
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                    CreateBookmarks=0
                )
            finally:
                if doc is not None:
                    doc.Close(SaveChanges=0)
            if idx % 10 == 0 or idx == total:
                print(f'  [Word->PDF] {idx}/{total} converted ({os.path.basename(dst_abs)})', flush=True)
    finally:
        try:
            word.Quit(SaveChanges=0)
        except Exception:
            pass
        pythoncom.CoUninitialize()


def main():
    t0 = time.time()
    unique = collect_exams()
    print(f'Collected {len(unique)} unique Chemistry exams.')

    # Step 1: Parse and validate all answers first
    parsed = []
    errors = []
    for grade, rel, stem, files in unique:
        gv_docx = files.get('GV.docx')
        if not gv_docx:
            errors.append((grade, stem, 'Missing GV.docx'))
            continue
        p1, p2, p3 = extract_answers(gv_docx)
        bad1 = [i + 1 for i, a in enumerate(p1) if a not in ('A', 'B', 'C', 'D')]
        bad2 = [i + 1 for i, m in enumerate(p2) if set(m.keys()) != {'a', 'b', 'c', 'd'}]
        bad3 = [i + 1 for i, a in enumerate(p3) if not a]
        if bad1 or bad2 or bad3 or (not p1 and not p2 and not p3):
            errors.append((grade, stem, f'P1={len(p1)} bad:{bad1} | P2={len(p2)} bad:{bad2} | P3={len(p3)} bad:{bad3}'))
        else:
            parsed.append((grade, rel, stem, files, p1, p2, p3))

    if errors:
        print(f'ABORT: Found {len(errors)} answer extraction errors:')
        for e in errors:
            print(' ', e)
        sys.exit(1)

    print(f'All {len(parsed)}/{len(unique)} exams extracted with 100% valid answers!')

    # Step 2: Prepare output folders & copy existing PDFs, queue DOCX->PDF conversions
    for g in ('10', '11', '12'):
        os.makedirs(os.path.join(OUT_DIR, f'lop_{g}'), exist_ok=True)

    convert_jobs = []
    copied_pdfs = 0

    for grade, rel, stem, files, p1, p2, p3 in parsed:
        g_dir = os.path.join(OUT_DIR, f'lop_{grade}')
        de_pdf = os.path.join(g_dir, f'{stem}_De.pdf')
        hdg_pdf = os.path.join(g_dir, f'{stem}_HDG.pdf')
        ans_json = os.path.join(g_dir, f'{stem}_answers.json')

        # Write answers JSON
        ans_payload = {
            'title': stem,
            'part1': p1,
            'part2': p2,
            'part3': p3,
        }
        with open(ans_json, 'w', encoding='utf-8') as f:
            json.dump(ans_payload, f, ensure_ascii=False, indent=2)

        # Student PDF (_De.pdf)
        if 'HS.pdf' in files:
            shutil.copy2(files['HS.pdf'], de_pdf)
            copied_pdfs += 1
        else:
            src_hs = files.get('HS.docx') or files.get('RAW.docx')
            if not src_hs:
                raise RuntimeError(f'No student source for {stem}')
            if not (os.path.exists(de_pdf) and os.path.getsize(de_pdf) > 1000):
                convert_jobs.append((src_hs, de_pdf))

        # Teacher PDF (_HDG.pdf)
        force_docx_hdg = stem in ('De_Kiem_Tra_Hoa_12_Ma104', 'De_Kiem_Tra_Hoa_12_Ma1011')
        if 'GV.pdf' in files and not force_docx_hdg:
            shutil.copy2(files['GV.pdf'], hdg_pdf)
            copied_pdfs += 1
        else:
            src_gv = files.get('GV.docx')
            if not src_gv:
                raise RuntimeError(f'No teacher source for {stem}')
            if not (os.path.exists(hdg_pdf) and os.path.getsize(hdg_pdf) > 1000):
                convert_jobs.append((src_gv, hdg_pdf))

    print(f'Copied {copied_pdfs} existing PDFs. Converting {len(convert_jobs)} DOCX files to PDF via Word COM...', flush=True)
    convert_docx_batch(convert_jobs)

    # Step 3: Build catalog.json
    grades_dict = {'10': [], '11': [], '12': []}
    for grade, rel, stem, files, p1, p2, p3 in parsed:
        de_pdf = os.path.join(OUT_DIR, f'lop_{grade}', f'{stem}_De.pdf')
        size_kb = max(1, round(os.path.getsize(de_pdf) / 1024))
        grades_dict[grade].append({
            'title': make_readable_title(stem),
            'fileName': f'{stem}_De.pdf',
            'topic': infer_topic(stem),
            'sizeKb': size_kb,
            'url': f'./de_hoa/lop_{grade}/{stem}_De.pdf',
            'hdgUrl': f'./de_hoa/lop_{grade}/{stem}_HDG.pdf',
            'answersUrl': f'./de_hoa/lop_{grade}/{stem}_answers.json',
        })

    catalog = {
        'updatedAt': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'grades': grades_dict,
    }
    catalog_path = os.path.join(OUT_DIR, 'catalog.json')
    with open(catalog_path, 'w', encoding='utf-8') as f:
        json.dump(catalog, f, ensure_ascii=False, indent=2)

    elapsed = time.time() - t0
    print(f'DONE in {elapsed:.1f}s!')
    print(f"Summary: Lop 10 = {len(grades_dict['10'])}, Lop 11 = {len(grades_dict['11'])}, Lop 12 = {len(grades_dict['12'])}, Total = {len(parsed)} exams ({len(parsed)*3} files + catalog.json)")


if __name__ == '__main__':
    main()
