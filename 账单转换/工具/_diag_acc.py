# -*- coding: utf-8 -*-
import sys, collections
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

accs = fastbook.read_sheet('数据/账本.xlsx', 'Accounts')
ah = [('' if x is None else str(x)) for x in accs[0]]
ai = {c: ah.index(c) for c in ('source_uid', 'name')}
ACC_ID = {}
for r in accs[1:]:
    if r and r[ai['name']]:
        ACC_ID[str(r[ai['name']])] = str(r[ai['source_uid']])
print('账户名集合:', sorted(ACC_ID.keys()))

recs = fastbook.read_sheet('数据/账本.xlsx', 'Records', keep_names=['账户', 'account_id', 'source_uid', '日期'])
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')

cnt = collections.Counter()
samples = []
for r in recs[1:]:
    if not g(r, '日期'):
        continue
    aname, aid = g(r, '账户'), g(r, 'account_id')
    if aname and not aid:
        inmap = aname in ACC_ID
        cnt[('in_map' if inmap else 'NOT_in_map')] += 1
        if not inmap and len(samples) < 20:
            samples.append(aname)
print('账户有但account_id空: in_map=%d, NOT_in_map=%d' % (cnt['in_map'], cnt['NOT_in_map']))
print('NOT_in_map 的账户值样本(去重):', sorted(set(samples)))
