# -*- coding: utf-8 -*-
"""只读: 微信未匹配记录三分类(A 账户记错 / B 同日同额但被占用 / C 真漏记)。"""
import os, sys, csv
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
rows = fastbook.read_sheet(os.path.join(BASE, '数据', '账本.xlsx'), 'Records',
                           keep_names=['日期', '金额', '收支', '账户', '备注'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 'a': '金额', 'io': '收支', 'acc': '账户', 'n': '备注'}.items()}
ALI = {'支付宝', '蚂蚁花呗', '现金'}
pool = defaultdict(list)
for r in rows[1:]:
    if len(r) <= max(ix.values()):
        continue
    d = str(r[ix['d']] or '')[:10]
    if not d:
        continue
    try:
        a = round(float(r[ix['a']] or 0), 2)
    except ValueError:
        continue
    pool[(d, a)].append((str(r[ix['acc']] or ''), str(r[ix['n']] or '')[:22], str(r[ix['io']] or '')))

unm = list(csv.DictReader(open(os.path.join(BASE, '清单', '核对_平台有账本无_微信_全量.csv'), encoding='utf-8-sig')))
A, B, C = [], [], []
for r in unm:
    a = round(float(r['金额']), 2)
    hits = [x for x in pool.get((r['日期'], a), []) if x[2] == r['收支']]
    if not hits:
        C.append(r)
    elif all(x[0] in ALI for x in hits):
        A.append((r, hits))
    else:
        B.append((r, hits))

for tag, lst in (('A 账户记错(账本记成支付宝/花呗)', A), ('B 同日同额且账本已是银行/微信账户', B),
                 ('C 真漏记(同日同额都没有)', C)):
    sp = [x for x in lst if x[1] if False] if False else [x[0] if isinstance(x, tuple) else x for x in lst]
    sd = [r for r in sp if r['收支'] == '支出']
    si = [r for r in sp if r['收支'] == '收入']
    print('%s: %d 笔 (支出 %d / %.2f 元, 收入 %d / %.2f 元)' % (
        tag, len(sp), len(sd), sum(float(r['金额']) for r in sd), len(si), sum(float(r['金额']) for r in si)))

print('\nC 真漏记-支出:')
for r in [x for x in C if x['收支'] == '支出'][:30]:
    print('  %s %s %8s %-8s %s | %s' % (r['日期'], r['时间'], r['金额'], r['交易类型'][:6],
                                      r['交易对方'][:14], r['商品'][:24]))
print('\nA 账户记错的样例(微信付的, 账本账户是支付宝/花呗):')
for r, hits in A[:15]:
    print('  %s %8s %-10s | 账本: %s' % (r['日期'], r['金额'], r['交易对方'][:12],
                                    '; '.join('%s %s' % (x[0], x[1]) for x in hits[:2])))
