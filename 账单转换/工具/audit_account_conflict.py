# -*- coding: utf-8 -*-
"""高置信冲突: 平台单为成功状态, 且账本/平台两侧"日期+金额"均唯一时, 账本账户 vs 付款方式(只读)。"""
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
OK_ALI = {'交易成功', '支付成功', '充值成功', '代付成功', '等待确认收货'}
OK_WX = {'支付成功'}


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
                                          'd': d, 't': t.strip(), 'peer': r[2].strip()})
w = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx'), 'Sheet1')
hdr, s = None, 0
for i, row in enumerate(w):
    if row and str(row[0]).strip() == '交易时间':
        hdr = [('' if x is None else str(x)) for x in row]
        s = i + 1
        break
ix = {n: hdr.index(n) for n in ['交易时间', '收/支', '金额(元)', '支付方式', '当前状态', '交易对方']}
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
           'd': loc.strftime('%Y-%m-%d'), 't': loc.strftime('%H:%M:%S'),
           'peer': str(g('交易对方')).strip()}
    P[(loc.strftime('%Y-%m-%d'), a)].append(rec)
    if dt.strftime('%Y-%m-%d') != loc.strftime('%Y-%m-%d'):
        P[(dt.strftime('%Y-%m-%d'), a)].append(rec)

book_key = Counter((b['d'], b['a']) for b in books if b['io'] == '支出')
flag = []
for b in books:
    if b['io'] != '支出' or not (D0 <= b['d'] <= D1):
        continue
    cands = P.get((b['d'], b['a']), [])
    if not cands or book_key[(b['d'], b['a'])] != 1:
        continue
    # 平台侧唯一 且 成功状态 且 付款方式唯一
    if len({id(c) for c in cands}) != 1:
        continue
    c = cands[0]
    if c['st'] not in (OK_ALI if c['plat'] == '支付宝' else OK_WX):
        continue
    e = expect(c['pay'])
    if not e or not b['acc'] or b['acc'] == e:
        continue
    flag.append((b, c, e))

print('高置信冲突 %d 笔' % len(flag))
agg = Counter((b['acc'], e) for b, c, e in flag)
for k, v in agg.most_common():
    print('   %-8s -> 应为 %-8s : %d' % (k[0], k[1], v))
print()
for b, c, e in sorted(flag, key=lambda x: (x[1]['plat'], -x[0]['a'])):
    print('   %s %9.2f 账本=%-8s 应为=%-8s | %s %s %-30s | 备注 %s | %s' % (
        b['d'], b['a'], b['acc'], e, c['plat'], c['st'], c['pay'][:28], b['n'][:22], b['u'][:20]))
open(os.path.join(BASE, '工具', '_anchor2.txt'), 'w', encoding='utf-8').write(
    '\n'.join('%s|%.2f|%s|%s|%s|%s|%s|%s|%s' % (b['d'], b['a'], b['acc'], e, c['plat'], c['st'], c['pay'], b['n'], b['u'])
              for b, c, e in flag))
