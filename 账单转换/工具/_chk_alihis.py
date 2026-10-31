# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

recs = fastbook.read_sheet('数据/账本.xlsx', 'Records')
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')

subs = fastbook.read_sheet('数据/账本.xlsx', 'Subcategories')
sh = [('' if x is None else str(x)) for x in subs[0]]
si = {c: sh.index(c) for c in ('source_uid', 'category_name', 'name')}
SUB_VALID = {}
for r in subs[1:]:
    cn, sn = r[si['category_name']], r[si['name']]
    if cn and sn:
        SUB_VALID.setdefault((str(cn), str(sn)), str(r[si['source_uid']]))

cats = fastbook.read_sheet('数据/账本.xlsx', 'Categories')
ch = [('' if x is None else str(x)) for x in cats[0]]
ci = {c: ch.index(c) for c in ('source_uid', 'name')}
CAT_ID = {str(r[ci['name']]): str(r[ci['source_uid']]) for r in cats[1:] if r[ci['name']]}

for r in recs[1:]:
    u = g(r, 'source_uid')
    if u == 'alihis126___defaultOwner__':
        cn, sn = g(r, '分类'), g(r, '子分类')
        print('alihis126: 分类=%r 子分类=%r' % (cn, sn))
        print('  CAT_ID 含分类?', cn in CAT_ID, ' id=', CAT_ID.get(cn))
        print('  SUB_VALID 含(分类,子分类)?', (cn, sn) in SUB_VALID, ' id=', SUB_VALID.get((cn, sn)))
