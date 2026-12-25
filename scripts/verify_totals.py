# -*- coding: utf-8 -*-
"""Cổng đối chiếu: so output với file NGUỒN theo đúng quy tắc parse thuế suất của skill.
Cách chạy: python -I verify_totals.py <SRC.xlsx> <OUT.xlsx> <sheet:m|r|a> ...
  m = cột thuế suất, a = cột thành tiền (số thứ tự 1-based, tại vị trí SAU khi chèn: với br/mv M=13, L=12)
Ví dụ: python -I verify_totals.py src.xlsx out.xlsx br22:13:12 br23:13:12 mv22:13:12
Cột thuế trong output luôn là N (14). In bảng OK/CHECH từng sheet; exit 1 nếu có CHECH.
"""
import sys, re, openpyxl
sys.stdout.reconfigure(encoding='utf-8')

SRC, OUT = sys.argv[1], sys.argv[2]
cfg = {}
for arg in sys.argv[3:]:
    s, m, a = arg.split(':')
    cfg[s] = (int(m), int(a))

def rate_val(v):
    if v is None or v == '': return 0.0
    if isinstance(v, (int, float)): return float(v)
    digits = re.sub(r'[^0-9.]', '', str(v).replace('KHAC:', ''))
    try: return float(digits) / 100
    except: return 0.0

wsrc = openpyxl.load_workbook(SRC, read_only=True)
wout = openpyxl.load_workbook(OUT, data_only=True)
wbf = openpyxl.load_workbook(OUT, data_only=False)
allok = True
for s, (i_rate, i_tt) in cfg.items():
    rows = list(wsrc[s].iter_rows(values_only=True))
    exp_tt = exp_tax = 0.0
    n = 0
    for r in rows[1:]:
        tt = r[i_tt - 1]
        if tt is None: continue
        n += 1
        exp_tt += float(tt)
        exp_tax += float(tt) * rate_val(r[i_rate - 1])
    wo = wout[s]
    got_tt = got_tax = 0.0
    cnt_rows = cnt_f = 0
    for r in range(2, wo.max_row + 1):
        lv = wo.cell(r, 12).value   # output luôn: cột mới chèn tại N nên L (Thành tiền) không shift
        nv = wo.cell(r, 14).value
        fv = wbf[s].cell(r, 14).value
        if lv is not None: got_tt += float(lv); cnt_rows += 1
        if nv is not None: got_tax += float(nv)
        if isinstance(fv, str) and fv.startswith('='): cnt_f += 1
    n1 = wout[s]['N1'].value
    ok = (cnt_rows == n and cnt_f == wo.max_row - 1
          and abs(got_tt - exp_tt) < 1 and abs(got_tax - exp_tax) < 1 and n1 is not None)
    allok &= ok
    print(f'{s}: {"OK" if ok else "CHECH"} | dong={cnt_rows}/{n} | sumTT={got_tt:,.0f} (exp {exp_tt:,.0f}) '
          f'| sumThue={got_tax:,.0f} (exp {exp_tax:,.0f}) | N1={n1!r}')
print('KET LUAN:', 'PASS 100%' if allok else 'CO CHECH')
sys.exit(0 if allok else 1)