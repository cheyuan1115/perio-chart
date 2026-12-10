#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""牙菌斑控制紀錄表 — 點選填表小工具。

用法：  python3 plaque_tool.py        （會自動開瀏覽器）
瀏覽器裡把病人的 xlsx 拖進去 → 點格子標牙菌斑 → 匯出 xlsx。
分數自己算，表格樣式沿用原檔，不會動到你的原始檔案。
"""
import base64, io, json, os, sys, threading, webbrowser
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler

import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill, Font

HERE  = os.path.dirname(os.path.abspath(__file__))
PORT  = int(os.environ.get('PORT', 8765))
SHEET = '牙菌斑控制紀錄表'
SHEET_A = '牙周病檢查紀錄表（版本A）'

# 版本A（牙周病檢查紀錄表）的列號。pd/fur/mob 都是 (術前, 術後)
A_UP = dict(tooth=12, mob=(5,6), fur=(8,9), fur_lbl=7, pd_out=(10,11), pd_in=(13,14), note=15)
A_LO = dict(tooth=19, mob=(25,26), fur=(22,23), fur_lbl=24, pd_out=(20,21), pd_in=(17,18), note=27)
A_HDR = dict(name='C2', id='Q2', sex='C3', age='Q3',
             pre_date='AD2', pre_doctor='AR2', post_date='AD3', post_doctor='AR3')
A_STATS = dict(total='D30', deep='T30', improved='L31', rate='U31')
# 這三格原本只有一個窄欄，放兩位數會變成 ###；照底線範圍合併起來才放得下
A_STATS_MERGE = ['T30:X30', 'L31:P31', 'U31:X31']

UPPER = [18,17,16,15,14,13,12,11,21,22,23,24,25,26,27,28]
LOWER = [48,47,46,45,44,43,42,41,31,32,33,34,35,36,37,38]
# 每個區塊（一次紀錄）在表上的列號
BLOCKS = [dict(hdr=4,  up_out=6,  up_tooth=7,  up_in=8,  lo_in=10, lo_tooth=11, lo_out=12),
          dict(hdr=14, up_out=16, up_tooth=17, up_in=18, lo_in=20, lo_tooth=21, lo_out=22),
          dict(hdr=24, up_out=26, up_tooth=27, up_in=28, lo_in=30, lo_tooth=31, lo_out=32)]
COL_DOCTOR, COL_DATE, COL_SCORE = 4, 18, 40      # D / R / AN
PATIENT = dict(name='D2', id='R2', sex='AE2', age='AQ2')

MARK = 'FFE8313A'                                 # 有牙菌斑
GRAY = 'FFD9D9D9'                                 # 缺牙，不計分
mark_fill, gray_fill = PatternFill('solid', fgColor=MARK), PatternFill('solid', fgColor=GRAY)
thin = Side(style='thin', color='FF000000')


def surf_order(t):
    """表格一律由患者右側排到左側：2x/3x 象限是 近-中-遠，1x/4x 是 遠-中-近。"""
    return ['M','C','D'] if 21 <= t <= 38 else ['D','C','M']


def tooth_cols(ws, row, teeth):
    out = {}
    for c in range(2, ws.max_column + 1):
        v = ws.cell(row=row, column=c).value
        if isinstance(v, int) and v in teeth:
            out[v] = c
    return out


def rows_of(ws, b):
    """[(齒列, {齒號:起始欄}, 外側列, 內側列)]，上顎外側=頰，下顎外側=頰。"""
    return [(UPPER, tooth_cols(ws, b['up_tooth'], UPPER), b['up_out'], b['up_in'], b['up_tooth']),
            (LOWER, tooth_cols(ws, b['lo_tooth'], LOWER), b['lo_out'], b['lo_in'], b['lo_tooth'])]


def rgb(cell):
    try:
        v = cell.fill.fgColor.rgb
        return v if isinstance(v, str) else ''
    except Exception:
        return ''


def parse(data):
    wb = openpyxl.load_workbook(io.BytesIO(data))
    if SHEET not in wb.sheetnames:
        raise ValueError('這個檔裡找不到「%s」工作表' % SHEET)
    ws = wb[SHEET]
    patient = {k: (ws[v].value if ws[v].value is not None else '') for k, v in PATIENT.items()}

    missing, visits = set(), []
    for b in BLOCKS:
        v = {'doctor': ws.cell(row=b['hdr'], column=COL_DOCTOR).value or '',
             'date':   ws.cell(row=b['hdr'], column=COL_DATE).value or '', 'marks': []}
        if not isinstance(v['date'], str):
            v['date'] = str(v['date'])
        for teeth, cols, r_out, r_in, trow in rows_of(ws, b):
            lower = teeth is LOWER
            for t, c0 in cols.items():
                if ws.cell(row=trow, column=c0).border.diagonalUp:
                    missing.add(t)
                    continue
                for row, side in ((r_out, 'I' if lower else 'B'), (r_in, 'B' if lower else 'I')):
                    for i, s in enumerate(surf_order(t)):
                        if rgb(ws.cell(row=row, column=c0 + i)) == MARK:
                            v['marks'].append('%d|%s|%s' % (t, side, s))
        visits.append(v)
    out = {'patient': patient, 'missing': sorted(missing), 'visits': visits,
           'chartA': None, 'furcation': {}}
    if SHEET_A in wb.sheetnames:
        wa = wb[SHEET_A]
        out['chartA'] = parse_a(wa)
        out['furcation'] = {str(t): {str(k): v for k, v in m.items()}
                            for t, m in furcation_map(wa).items()}
        for t, c0 in list(tooth_cols(wa, A_UP['tooth'], UPPER).items()) + \
                     list(tooth_cols(wa, A_LO['tooth'], LOWER).items()):
            if wa.cell(row=(A_UP if t in UPPER else A_LO)['tooth'], column=c0).border.diagonalUp:
                missing.add(t)
        out['missing'] = sorted(missing)
    return out


def fill(data, spec):
    wb = openpyxl.load_workbook(io.BytesIO(data))
    ws = wb[SHEET]
    missing = set(int(t) for t in spec.get('missing', []))
    present = 32 - len(missing)
    total = present * 6
    done = []

    for i, b in enumerate(BLOCKS):
        v = (spec.get('visits') or [{}] * 3)[i] if i < len(spec.get('visits', [])) else {}
        if not (v.get('date') or '').strip():
            continue                                    # 沒日期的區塊留白
        dc = ws.cell(row=b['hdr'], column=COL_DOCTOR)
        dc.value = v.get('doctor', '')
        dc.font = Font(name=dc.font.name, sz=dc.font.sz, b=dc.font.b, color='FF000000')  # 範本這格字是白的
        ws.cell(row=b['hdr'], column=COL_DATE).value = v['date'].strip()

        marks = v.get('marks') or {}
        n = 0
        for teeth, cols, r_out, r_in, trow in rows_of(ws, b):
            lower = teeth is LOWER
            for t, c0 in cols.items():
                if t in missing:                        # 齒號打對角叉、六面塗灰
                    for k in range(3):
                        c = ws.cell(row=trow, column=c0 + k); bd = c.border
                        c.border = Border(left=bd.left, right=bd.right, top=bd.top, bottom=bd.bottom,
                                          diagonal=thin, diagonalUp=True, diagonalDown=True)
                        ws.cell(row=r_out, column=c0 + k).fill = gray_fill
                        ws.cell(row=r_in,  column=c0 + k).fill = gray_fill
                    continue
                m = marks.get(str(t)) or marks.get(t) or {}
                for row, side in ((r_out, 'I' if lower else 'B'), (r_in, 'B' if lower else 'I')):
                    hit = (m.get(side) or '').upper()
                    for k, s in enumerate(surf_order(t)):
                        if s in hit:
                            ws.cell(row=row, column=c0 + k).fill = mark_fill
                            n += 1
        score = round(n / total * 100, 1) if total else 0
        ws.cell(row=b['hdr'], column=COL_SCORE).value = score
        done.append('第%d次 %s：%d/%d 面 → %s%%' % (i + 1, v['date'].strip(), n, total, score))

    if spec.get('chartA') and SHEET_A in wb.sheetnames:
        patient = {k: (ws[v].value if ws[v].value is not None else '') for k, v in PATIENT.items()}
        line = fill_a(wb[SHEET_A], spec, missing, patient)
        if line:
            done.append(line)

    buf = io.BytesIO(); wb.save(buf)
    name = spec.get('filename') or 'plaque.xlsx'
    base = name[:-5] if name.lower().endswith('.xlsx') else name
    if not base.endswith('_已填'):
        base += '_已填'
    return buf.getvalue(), base + '.xlsx', '；'.join(done) or '沒有填入任何一次'


# ---------- 版本A：牙周病檢查紀錄表 ----------

def a_sides(arch):
    """上顎 out=頰(B) in=腭(I)；下顎 out=頰(B) in=舌(I)。回傳 [(列對, 標記)]"""
    return [(arch['pd_out'], 'B'), (arch['pd_in'], 'I')]


def furcation_map(ws):
    """從表上的 D/B/M、L/B 標示列反推：{齒號: {欄位位移: 字母}}，不硬編碼。"""
    out = {}
    for arch, teeth in ((A_UP, UPPER), (A_LO, LOWER)):
        cols = tooth_cols(ws, arch['tooth'], teeth)
        for t, c0 in cols.items():
            sites = {}
            for k in range(3):
                v = ws.cell(row=arch['fur_lbl'], column=c0 + k).value
                if isinstance(v, str) and v.strip():
                    sites[k] = v.strip()
            if sites:
                out[t] = sites
    return out


def _txt(v):
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def _num(v):
    v = (v or '').strip()
    if not v:
        return None
    try:
        return int(v)
    except ValueError:
        try:
            return float(v)
        except ValueError:
            return v


def parse_a(ws):
    A = {'pre': {}, 'post': {}, 'pd': {}, 'mob': {}, 'fur': {}, 'note': {}, 'stats': {}}
    A['pre']  = {'date': _txt(ws[A_HDR['pre_date']].value),  'doctor': _txt(ws[A_HDR['pre_doctor']].value)}
    A['post'] = {'date': _txt(ws[A_HDR['post_date']].value), 'doctor': _txt(ws[A_HDR['post_doctor']].value)}
    for arch, teeth in ((A_UP, UPPER), (A_LO, LOWER)):
        cols = tooth_cols(ws, arch['tooth'], teeth)
        for t, c0 in cols.items():
            k = str(t)
            pd = {'pre': {'B': ['','',''], 'I': ['','','']}, 'post': {'B': ['','',''], 'I': ['','','']}}
            for rows, side in a_sides(arch):
                for w, when in enumerate(('pre', 'post')):
                    for i in range(3):
                        pd[when][side][i] = _txt(ws.cell(row=rows[w], column=c0 + i).value)
            A['pd'][k] = pd
            A['mob'][k] = {when: _txt(ws.cell(row=arch['mob'][w], column=c0).value)
                           for w, when in enumerate(('pre', 'post'))}
            fur = {'pre': {}, 'post': {}}
            for w, when in enumerate(('pre', 'post')):
                for i in range(3):
                    fur[when][str(i)] = _txt(ws.cell(row=arch['fur'][w], column=c0 + i).value)
            A['fur'][k] = fur
            A['note'][k] = _txt(ws.cell(row=arch['note'], column=c0).value)
    A['stats'] = {'auto': True, 'denom': 'deep',
                  'total': _txt(ws[A_STATS['total']].value), 'deep': _txt(ws[A_STATS['deep']].value),
                  'improved': _txt(ws[A_STATS['improved']].value), 'rate': _txt(ws[A_STATS['rate']].value)}
    return A


def a_summary(A, missing):
    """從 PD 值算：總齒數、術前囊袋≧5mm 齒數、術後至少一面改善 2mm 齒數。"""
    total = 32 - len(missing)
    deep = improved = 0
    for t in [x for x in UPPER + LOWER if x not in missing]:
        pd = (A.get('pd') or {}).get(str(t)) or {}
        pre, post = pd.get('pre') or {}, pd.get('post') or {}
        hit_deep = hit_imp = False
        for side in ('B', 'I'):
            for i in range(3):
                a = _num((pre.get(side) or ['','',''])[i])
                b = _num((post.get(side) or ['','',''])[i])
                if isinstance(a, (int, float)):
                    if a >= 5:
                        hit_deep = True
                    if isinstance(b, (int, float)) and a - b >= 2:
                        hit_imp = True
        deep += hit_deep
        improved += hit_imp
    return total, deep, improved


def fill_a(ws, spec, missing, patient):
    A = spec.get('chartA') or {}
    if not A:
        return ''
    for key, val in ((A_HDR['name'], patient.get('name')), (A_HDR['id'], patient.get('id')),
                     (A_HDR['sex'], patient.get('sex')), (A_HDR['age'], patient.get('age'))):
        if val not in (None, '') and ws[key].value in (None, ''):
            ws[key] = val                                   # 版本A 的基本資料從牙菌斑那張帶過來
    for when, dk, pk in (('pre', 'pre_date', 'pre_doctor'), ('post', 'post_date', 'post_doctor')):
        w = A.get(when) or {}
        if (w.get('date') or '').strip():
            ws[A_HDR[dk]] = w['date'].strip()
        if (w.get('doctor') or '').strip():
            ws[A_HDR[pk]] = w['doctor'].strip()

    for arch, teeth in ((A_UP, UPPER), (A_LO, LOWER)):
        cols = tooth_cols(ws, arch['tooth'], teeth)
        for t, c0 in cols.items():
            k = str(t)
            if t in missing:                                 # 缺牙：齒號打叉、該牙欄位塗灰
                for i in range(3):
                    c = ws.cell(row=arch['tooth'], column=c0 + i); bd = c.border
                    c.border = Border(left=bd.left, right=bd.right, top=bd.top, bottom=bd.bottom,
                                      diagonal=thin, diagonalUp=True, diagonalDown=True)
                rows = list(arch['mob']) + list(arch['fur']) + list(arch['pd_out']) + list(arch['pd_in']) + [arch['note']]
                for r in rows:
                    for i in range(3):
                        ws.cell(row=r, column=c0 + i).fill = gray_fill
                continue
            pd = (A.get('pd') or {}).get(k) or {}
            for rows, side in a_sides(arch):
                for w, when in enumerate(('pre', 'post')):
                    vals = ((pd.get(when) or {}).get(side)) or ['', '', '']
                    for i in range(3):
                        v = _num(vals[i])
                        if v is not None:
                            ws.cell(row=rows[w], column=c0 + i).value = v
            mob = (A.get('mob') or {}).get(k) or {}
            for w, when in enumerate(('pre', 'post')):
                v = _num(mob.get(when))
                if v is not None:
                    ws.cell(row=arch['mob'][w], column=c0).value = v
            fur = (A.get('fur') or {}).get(k) or {}
            for w, when in enumerate(('pre', 'post')):
                for i in range(3):
                    v = ((fur.get(when) or {}).get(str(i)) or '').strip()
                    if v:
                        ws.cell(row=arch['fur'][w], column=c0 + i).value = v
            note = ((A.get('note') or {}).get(k) or '').strip()
            if note:
                ws.cell(row=arch['note'], column=c0).value = note

    for rng in A_STATS_MERGE:
        if rng not in [str(x) for x in ws.merged_cells.ranges]:
            try:
                ws.merge_cells(rng)
            except Exception:
                pass
    st = A.get('stats') or {}
    total, deep, improved = a_summary(A, missing)
    if not st.get('auto', True):                             # 手動覆寫
        total    = _num(st.get('total'))    if (st.get('total')    or '').strip() else total
        deep     = _num(st.get('deep'))     if (st.get('deep')     or '').strip() else deep
        improved = _num(st.get('improved')) if (st.get('improved') or '').strip() else improved
    base = deep if st.get('denom', 'deep') == 'deep' else total
    rate = round(improved / base * 100, 1) if isinstance(base, (int, float)) and base else 0
    if not st.get('auto', True) and (st.get('rate') or '').strip():
        rate = _num(st['rate'])
    for key, val in (('total', total), ('deep', deep), ('improved', improved), ('rate', rate)):
        c = ws[A_STATS[key]]
        c.value = val
        c.alignment = Alignment(horizontal='center', vertical='center')
    return '版本A：總齒數 %s／術前≧5mm %s 顆／改善 %s 顆 → 改善率 %s%%' % (total, deep, improved, rate)


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=HERE, **kw)

    def log_message(self, *a):
        pass

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self):
        try:
            n = int(self.headers.get('Content-Length', 0))
            req = json.loads(self.rfile.read(n) or b'{}')
            data = base64.b64decode(req.get('file', ''))
            if self.path == '/api/parse':
                return self._json(parse(data))
            if self.path == '/api/fill':
                blob, fname, summary = fill(data, req)
                print('  匯出 %s — %s' % (fname, summary))
                return self._json({'file': base64.b64encode(blob).decode(),
                                   'filename': fname, 'summary': summary})
            self._json({'error': 'unknown endpoint'}, 404)
        except Exception as e:
            self._json({'error': '%s: %s' % (type(e).__name__, e)}, 400)


if __name__ == '__main__':
    url = 'http://127.0.0.1:%d/' % PORT
    print('牙菌斑控制紀錄表工具 →', url, '\n（要結束按 Ctrl-C）')
    threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        ThreadingHTTPServer(('127.0.0.1', PORT), Handler).serve_forever()
    except KeyboardInterrupt:
        print('\n結束。')
