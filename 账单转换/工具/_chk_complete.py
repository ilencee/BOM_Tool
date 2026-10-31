# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

recs = fastbook.read_sheet('数据/账本.xlsx', 'Records')
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')
from collections import Counter
c = Counter()
for r in recs[1:]:
    u = g(r, 'source_uid')
    if u in ('', 'source_uid'):
        continue
    cn, cid, cdn = g(r, '分类'), g(r, 'category_id'), g(r, 'category_name')
    sn, sid, sdn = g(r, '子分类'), g(r, 'subcategory_id'), g(r, 'subcategory_name')
    an, aid = g(r, '账户'), g(r, 'account_id')
    if cn and not cid: c['cat_no_id'] += 1
    if cn and not cdn: c['cat_no_name'] += 1
    if sn and not sid: c['sub_no_id'] += 1
    if sn and not sdn: c['sub_no_name'] += 1
    if an and not aid: c['acc_no_id'] += 1
print('完整度缺口:', dict(c) if c else '无(全齐)')
