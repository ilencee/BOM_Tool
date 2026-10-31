# -*- coding: utf-8 -*-
"""只读: 探查新增的微信回单与抖音 PDF。"""
import os, sys
from collections import Counter
from datetime import datetime, timedelta
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

import openpyxl
wx = os.path.join(BASE, '回单', '微信')
for fn in sorted(os.listdir(wx)):
    if not fn.lower().endswith('.xlsx'):
        continue
    wb = openpyxl.load_workbook(os.path.join(wx, fn), read_only=True, data_only=True)
    vals = list(wb.active.iter_rows(values_only=True))
    wb.close()
    hi = next((i for i, v in enumerate(vals) if v and any(str(x) == '交易时间' for x in v if x)), None)
    print('=' * 70)
    print(fn, '| 行数', len(vals), '| 表头行', hi)
    if hi is None:
        continue
    h = [str(x) if x is not None else '' for x in vals[hi]]
    print('  表头:', h[:9])
    body = [v for v in vals[hi + 1:] if v and isinstance(v[0], (datetime, int, float))]
    print('  数据行', len(body))
    c_io = h.index('收/支') if '收/支' in h else None
    if body:
        print('  时间范围', body[0][0], '~', body[-1][0])
    if c_io is not None:
        print('  收/支分布', Counter(str(v[c_io]) for v in body))

print('\n' + '=' * 70)
dy = os.path.join(BASE, '回单', '抖音')
for fn in sorted(os.listdir(dy)):
    p = os.path.join(dy, fn)
    print(fn, os.path.getsize(p), 'B')
