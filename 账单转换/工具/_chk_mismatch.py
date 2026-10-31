# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook
from collections import Counter

recs = fastbook.read_sheet('数据/账本.xlsx', 'Records',
    keep_names=['分类', 'category_name', '子分类', 'subcategory_name',
                '账户', 'account_name', 'account_id', 'source_uid', '日期'])
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')

c = Counter()
tot = 0
samples = {'cat': [], 'sub': [], 'acc': [], 'accid': []}
for r in recs[1:]:
    if not g(r, '日期'):
        continue
    tot += 1
    a, b = g(r, '分类'), g(r, 'category_name')
    s, t = g(r, '子分类'), g(r, 'subcategory_name')
    ac, an, ai = g(r, '账户'), g(r, 'account_name'), g(r, 'account_id')
    u = g(r, 'source_uid')
    if a and b and a != b:
        c['cat'] += 1
        if len(samples['cat']) < 8:
            samples['cat'].append((u, a, b))
    if s and t and s != t:
        c['sub'] += 1
        if len(samples['sub']) < 8:
            samples['sub'].append((u, s, t))
    if ac and an and ac != an:
        c['acc'] += 1
        if len(samples['acc']) < 8:
            samples['acc'].append((u, ac, an))
    if ac and not ai:
        c['accid'] += 1
        if len(samples['accid']) < 8:
            samples['accid'].append((u, ac, ''))

print('真实账本 类型计数:', dict(c), '| 总记录', tot)
for k in ('cat', 'sub', 'acc', 'accid'):
    print('  [%s] %d 例:' % (k, c[k]))
    for x in samples[k]:
        print('    ', x)
