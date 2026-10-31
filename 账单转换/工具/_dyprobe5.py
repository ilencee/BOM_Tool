# -*- coding: utf-8 -*-
"""账本 source_uid 前缀分布 + 18 笔疑似配对的账本条目来源"""
import os, sys, csv
from collections import Counter
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

rows = fastbook.read_sheet(os.path.join('数据', '账本.xlsx'), 'Records',
                           keep_names=['日期', '时间', '金额', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'acc': '账户',
                                 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
g = lambda r, k: (str(r[ix[k]]) if ix[k] < len(r) and r[ix[k]] is not None else '')
pre = Counter()
for r in rows[1:]:
    if r and g(r, 'u'):
        u = g(r, 'u')
        pre[u[:6].split('___')[0][:6]] += 1
out = ['账本 uid 前缀分布(前 20): %s' % pre.most_common(20), '', '18 笔疑似配对的账本条目来源:']
for line in open('清单/核对_疑似时间不符_抖音_20250101-20260930.csv', encoding='utf-8-sig').read().split('\n')[1:]:
    if line.strip():
        p = list(csv.reader([line]))[0]
        out.append('  回单 %s %s %s <-> 账本 %s %s %s %s uid=%s 备注=%s' % (
            p[0], p[1], p[2], p[6], p[7], p[8], p[9], p[10], p[9][:24]))
open('清单/_dy_img/_uid.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
