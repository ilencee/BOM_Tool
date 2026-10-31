# -*- coding: utf-8 -*-
"""逐笔核对: 账本账户=支付宝/微信钱包 的行, 其对应平台单的付款方式是什么(只读)。"""
import os, sys, csv
from collections import Counter, defaultdict
from datetime import datetime, timedelta
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
LIST = os.path.join(BASE, '清单')
BOOK = os.path.join(BASE, '数据', '账本.xlsx')
D0, D1 = '2025-10-01', '2026-09-30'

rows = fastbook.read_sheet(BOOK, 'Records',
                          keep_names=['日期', '时间', '金额', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
I = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'acc': '账户',
                               'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
books = []
for r in rows[1:]:
    g = lambda k: (str(r[I[k]]) if I[k] < len(r) and r[I[k]] is not None else '')
    if not g('d'):
        continue
    try:
        a = round(float(g('a').strip()), 2)
    except Exception:
        continue
    books.append({'d': g('d'), 't': g('t').rstrip('Z'), 'a': a, 'acc': g('acc'),
                  'io': g('io'), 'n': g('n'), 'u': g('u')})

with open(os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv'), encoding='gbk', newline='') as f:
    ar = list(csv.reader(f))
hi = next(i for i, r in enumerate(ar) if r and r[0] == '交易时间')
P = []
for r in ar[hi + 1:]:
    if len(r) < 9 or not r[0].strip() or r[5] != '支出':
        continue
    d, _, t = r[0].strip().partition(' ')
    y, m, dd = d.split('/')
    P.append({'plat': '支付宝', 'd': '%04d-%02d-%02d' % (int(y), int(m), int(dd)), 't': t.strip(),
              'a': round(float(r[6]), 2), 'pay': r[7].strip(), 'st': r[8].strip()})
w = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx'), 'Sheet1')
hdr, s = None, 0
for i, row in enumerate(w):
    if row and str(row[0]).strip() == '交易时间':
        hdr = [('' if x is None else str(x)) for x in row]
        s = i + 1
        break
ix = {n: hdr.index(n) for n in ['交易时间', '收/支', '金额(元)', '支付方式', '当前状态']}
for row in w[s:]:
    g = lambda k: (row[ix[k]] if ix[k] < len(row) else None)
    if not row or g('收/支') is None or str(g('收/支')).strip() != '支出':
        continue
    v = g('交易时间')
    dt = (datetime(1899, 12, 30) + timedelta(days=float(v))) if isinstance(v, (int, float)) \
        else datetime.strptime(str(v).strip()[:19], '%Y-%m-%d %H:%M:%S')
    loc = dt + timedelta(hours=8)
    P.append({'plat': '微信', 'd': loc.strftime('%Y-%m-%d'), 't': loc.strftime('%H:%M:%S'),
              'a': round(float(g('金额(元)')), 2), 'pay': str(g('支付方式')).strip(),
              'st': str(g('当前状态')).strip()})
print('平台行 %d' % len(P))

for target, non in [('支付宝', ('微信钱包', '现金')), ('微信钱包', ('支付宝', '现金', '蚂蚁花呗'))]:
    idx = defaultdict(list)
    for b in books:
        if b['acc'] in non or b['acc'] != target:
            continue
        idx[(b['d'], b['a'])].append(b)
    used = set()
    payc = Counter()
    matched = 0
    inwin = [b for b in books if b['acc'] == target and b['io'] == '支出' and D0 <= b['d'] <= D1]
    for r in P:
        cands = idx.get((r['d'], r['a']), [])
        cands = [b for b in cands if id(b) not in used]
        if not cands:
            continue
        used.add(id(cands[0]))
        matched += 1
        payc[(r['plat'], r['pay'])] += 1
    print('\n账本账户「%s」窗口内支出 %d 笔; 其中与平台单配对 %d 笔, 平台付款方式分布:' % (target, len(inwin), matched))
    for k, v in payc.most_common(12):
        print('    %-6s %-42s %d' % (k[0], k[1][:40], v))
    un = [b for b in inwin if id(b) not in used]
    print('    平台无对应(非该渠道) %d 笔 / %.2f 元' % (len(un), sum(b['a'] for b in un)))
    for b in sorted(un, key=lambda x: -x['a'])[:8]:
        print('        %s %8.2f %s' % (b['d'], b['a'], b['n'][:30]))
