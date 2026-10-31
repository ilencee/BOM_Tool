# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

def count(path):
    recs = fastbook.read_sheet(path, 'Records', keep_names=['账户', 'account_id', 'source_uid'])
    h = [('' if x is None else str(x)) for x in recs[0]]
    I = {c: h.index(c) for c in h if c}
    g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')
    tot = 0
    withid = 0
    for r in recs[1:]:
        if not g(r, 'source_uid'):
            continue
        tot += 1
        if g(r, 'account_id'):
            withid += 1
    print('%s -> 总=%d 有account_id=%d' % (path, tot, withid))

# 备份(未动过, 22 笔缺 account_id) vs 我的副本(已写)
count(r'数据\备份\账本_20261017_分类修正前.xlsx')
count(r'数据\_t_norm.xlsx')
