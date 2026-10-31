# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook
BOOK = '数据/账本.xlsx'
recs = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '时间', '金额', '分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in recs[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 'acc': '账户',
                                     'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
g = lambda r, k: (str(r[ix[k]]) if ix[k] < len(r) and r[ix[k]] is not None else '')
out = ['=== 账本里 2025-12-11 的 11.90 / 退款 相关 ===']
for r in recs[1:]:
    if r and g(r, 'd') == '2025-12-11' and (g(r, 'a') == '11.90' or '退款' in g(r, 'n') or g(r, 'io') == '收入'):
        out.append('  %s %s %s %s %s | %s | %s' % (g(r, 'd'), g(r, 't'), g(r, 'io'), g(r, 'a'),
                    g(r, 'acc'), g(r, 'n')[:20], g(r, 'u')[:16]))
out.append('=== MISS CSV 里 2025-12-11 退款行 ===')
import csv
for r in csv.reader(open('清单/核对_平台有账本无_抖音_20250101-20260930.csv', encoding='utf-8-sig')):
    if r and r[0] == '2025-12-11' and r[3] == '收入':
        out.append('  ' + ' | '.join(r))
out.append('=== 抖音回单 2025-12-11 全部 ===')
for p in ('清单/回单_抖音_20250101-20250930.csv', '清单/回单_抖音_20251001-20260930.csv'):
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        if r['交易时间'][:10] == '2025-12-11':
            out.append('  %s %s %s %s %s' % (r['交易时间'], r['收支'], r['金额（元）'], r['收/付款方式'], r['交易对方']))
open('清单/_dy_img/_1211.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
