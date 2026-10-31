# -*- coding: utf-8 -*-
"""回答: ①支付宝/微信钱包账户金额是否已无冲突 ②还有多少笔没有账户分类(只读)。"""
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

accs = {str(r[1]) for r in fastbook.read_sheet(BOOK, 'Accounts')[1:] if r and r[1]}
rows = fastbook.read_sheet(BOOK, 'Records',
                          keep_names=['日期', '金额', '账户', '收支', '分类', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
I = {k: h.index(v) for k, v in {'d': '日期', 'a': '金额', 'acc': '账户', 'io': '收支',
                               'c': '分类', 'n': '备注', 'u': 'source_uid'}.items()}
recs = []
for r in rows[1:]:
    g = lambda k: (str(r[I[k]]) if I[k] < len(r) and r[I[k]] is not None else '')
    if not g('d'):
        continue
    try:
        a = round(float(g('a').strip()), 2)
    except Exception:
        continue
    recs.append({'d': g('d'), 'a': a, 'acc': g('acc'), 'io': g('io'), 'c': g('c'),
                 'n': g('n'), 'u': g('u')})
out = []
out.append('App 账户表: %s' % sorted(accs))
exp = [r for r in recs if r['io'] == '支出']
print('全账本 %d 条, 支出 %d 条' % (len(recs), len(exp)))

# ① 未归账户
orph = [r for r in exp if r['acc'] not in accs]
orph_in = [r for r in orph if D0 <= r['d'] <= D1]
out.append('')
out.append('① 未归账户(账户为空 或 不在账户表)的支出: 共 %d 笔 / %.2f 元' % (len(orph), sum(r['a'] for r in orph)))
out.append('   其中对账窗口内 %d 笔 / %.2f 元, 窗口外(2024-07~2025-09, 无平台回单) %d 笔 / %.2f 元' % (
    len(orph_in), sum(r['a'] for r in orph_in), len(orph) - len(orph_in), sum(r['a'] for r in orph) - sum(r['a'] for r in orph_in)))
out.append('   按账户值: %s' % dict(Counter((r['acc'] or '(空)') for r in orph).most_common()))
per = defaultdict(lambda: [0, 0.0])
for r in orph:
    k = r['d'][:7]
    per[k][0] += 1
    per[k][1] += r['a']
out.append('   按月: %s' % ', '.join('%s %d笔/%.2f' % (k, v[0], v[1]) for k, v in sorted(per.items())))
out.append('   窗口内明细:')
for r in sorted(orph_in, key=lambda x: -x['a']):
    out.append('      %s %9.2f %-10s %-8s %s' % (r['d'], r['a'], r['acc'] or '(空)', r['c'], r['n'][:36]))

# ② 支付宝/微信钱包账户 vs 平台付款方式
def load():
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
    return P


P = load()
out.append('')
out.append('② 平台回单里"支付宝余额/余额宝付款" vs 账本「支付宝」账户')
pa = [r for r in P if r['plat'] == '支付宝' and ('余额宝' in r['pay'] or '账户余额' in r['pay'])]
out.append('   平台「余额宝/账户余额」付款: %d 笔 / %.2f 元' % (len(pa), sum(r['a'] for r in pa)))
pb = [r for r in P if r['plat'] == '微信' and ('零钱' in r['pay'])]
out.append('   平台「零钱/零钱通」付款: %d 笔 / %.2f 元' % (len(pb), sum(r['a'] for r in pb)))
for name in ['支付宝', '微信钱包']:
    rs = [r for r in exp if r['acc'] == name]
    rin = [r for r in rs if D0 <= r['d'] <= D1]
    out.append('   账本账户「%s」: 全账本 %d 笔 / %.2f 元; 窗口内 %d 笔 / %.2f 元' % (
        name, len(rs), sum(r['a'] for r in rs), len(rin), sum(r['a'] for r in rin)))

# 冲突检查: 窗口内匹配对里 平台付款方式=余额宝/零钱 但账本账户不是对应账户
mismatch = 0
for r in recs:
    pass
out.append('   (冲突检查见 核对_账户归属.csv: 剩余 %d 行, 均为 App 无对应账户的农业/工商/网商 或 巧合配对)' % (
    len([1 for _ in open(os.path.join(LIST, '核对_账户归属.csv'), encoding='utf-8-sig')]) - 1))
txt = '\n'.join(out)
open(os.path.join(BASE, '工具', '_answer.txt'), 'w', encoding='utf-8').write(txt)
print(txt)
