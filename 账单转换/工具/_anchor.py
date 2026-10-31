# -*- coding: utf-8 -*-
"""以账本为锚: 每笔账本支出若在平台回单里"同日期+同额"唯一命中, 则核对 账本账户 vs 付款方式(只读)。"""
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


def expect(pay):
    p = pay or ''
    if '花呗' in p:
        return '蚂蚁花呗'
    if '余额宝' in p or '账户余额' in p:
        return '支付宝'
    for b in ('招商银行', '建设银行', '工商银行', '网商银行', '农业银行'):
        if b in p:
            return b
    if '零钱' in p:
        return '微信钱包'
    return ''


rows = fastbook.read_sheet(BOOK, 'Records',
                          keep_names=['日期', '金额', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
I = {k: h.index(v) for k, v in {'d': '日期', 'a': '金额', 'acc': '账户',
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
    books.append({'d': g('d'), 'a': a, 'acc': g('acc'), 'io': g('io'), 'n': g('n'), 'u': g('u')})

P = defaultdict(list)
with open(os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv'), encoding='gbk', newline='') as f:
    ar = list(csv.reader(f))
hi = next(i for i, r in enumerate(ar) if r and r[0] == '交易时间')
for r in ar[hi + 1:]:
    if len(r) < 9 or not r[0].strip() or r[5] != '支出':
        continue
    d, _, t = r[0].strip().partition(' ')
    y, m, dd = d.split('/')
    d = '%04d-%02d-%02d' % (int(y), int(m), int(dd))
    P[(d, round(float(r[6]), 2))].append({'plat': '支付宝', 'pay': r[7].strip(), 'st': r[8].strip(),
                                          'd': d, 't': t.strip()})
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
    a = round(float(g('金额(元)')), 2)
    rec = {'plat': '微信', 'pay': str(g('支付方式')).strip(), 'st': str(g('当前状态')).strip(),
           'd': loc.strftime('%Y-%m-%d'), 't': loc.strftime('%H:%M:%S')}
    P[(loc.strftime('%Y-%m-%d'), a)].append(rec)
    P[(dt.strftime('%Y-%m-%d'), a)].append(rec)

flag = Counter()
samples = []
uniq = amb = 0
for b in books:
    if b['io'] != '支出' or not (D0 <= b['d'] <= D1):
        continue
    cands = P.get((b['d'], b['a']), [])
    if not cands:
        continue
    if len(cands) > 1:
        # 只看付款方式推导账户唯一的
        exps = {expect(c['pay']) for c in cands if expect(c['pay'])}
        if len(exps) != 1:
            amb += 1
            continue
        e = exps.pop()
    else:
        uniq += 1
        e = expect(cands[0]['pay'])
    if not e or not b['acc'] or b['acc'] == e:
        continue
    flag[(b['acc'], e)] += 1
    samples.append((b['d'], b['a'], b['acc'], e, cands[0]['plat'], cands[0]['pay'][:34], b['n'][:20], b['u']))

print('唯一命中 %d 笔 / 多候选但付款方式一致 %d 笔' % (uniq, amb))
print('账本账户 与 平台付款方式 不一致:')
for k, v in flag.most_common():
    print('   %-8s -> 应为 %-8s : %d 笔' % (k[0], k[1], v))
print('合计不一致 %d 笔' % sum(flag.values()))
for s in sorted(samples, key=lambda x: -x[1])[:25]:
    print('   %s %8.2f 账本=%s 应为=%s ← %s %s | %s' % (s[0], s[1], s[2], s[3], s[4], s[5], s[6]))
