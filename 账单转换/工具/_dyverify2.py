# -*- coding: utf-8 -*-
import sys, os
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook
BAK = os.path.join('数据', '备份', '账本_20261017_抖音核对前.xlsx')
out = []
for label, path in [('备份(改前)', BAK), ('当前', os.path.join('数据', '账本.xlsx'))]:
    recs = fastbook.read_sheet(path, 'Records', keep_names=['日期', '时间', '金额', '分类', '账户', '收支', '备注', 'source_uid'])
    h = [('' if x is None else str(x)) for x in recs[0]]
    ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 'acc': '账户',
                                     'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
    g = lambda r, k: (str(r[ix[k]]) if ix[k] < len(r) and r[ix[k]] is not None else '')
    rows = [r for r in recs[1:] if r and g(r, 'd')]
    und = [r for r in recs[1:] if r and not g(r, 'd')]
    out.append('%s: 有日期 %d, 无日期 %d' % (label, len(rows), len(und)))
    for r in und:
        out.append('   无日期: ' + ' | '.join([('%s=%s' % (k, g(r, k)[:16])) for k in ('t', 'a', 'c', 'acc', 'io', 'n', 'u')]))
open('清单/_dy_img/_verify2.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
