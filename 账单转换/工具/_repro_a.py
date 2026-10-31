# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

recs = fastbook.read_sheet('数据/账本.xlsx', 'Records',
    keep_names=['日期', '分类', '子分类', '账户', 'source_uid', 'account_id',
                'account_name', 'category_id', 'category_name',
                'subcategory_id', 'subcategory_name', 'modified_at_utc'])
h = [('' if x is None else str(x)) for x in recs[0]]
print('header:', h)
IX = {c: h.index(c) for c in h if c}
g = lambda r, c: (r[IX[c]] if c in IX and IX[c] < len(r) and r[IX[c]] is not None else None)
n_uid = 0
accid_empty = 0
for r in recs[1:]:
    u = str(r[IX['source_uid']]) if IX['source_uid'] < len(r) and r[IX['source_uid']] is not None else ''
    if not u:
        continue
    n_uid += 1
    aname = g(r, '账户')
    aid = g(r, 'account_id')
    if aname and not aid:
        accid_empty += 1
print('n_uid=%d, 账户有但account_id空(此读)=%d' % (n_uid, accid_empty))
