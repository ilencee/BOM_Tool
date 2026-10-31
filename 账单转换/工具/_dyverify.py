# -*- coding: utf-8 -*-
import sys, os, collections
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook
BOOK = os.path.join('数据', '账本.xlsx')
out = []
# 账户
acc = fastbook.read_sheet(BOOK, 'Accounts')
out.append('账户数(含表头): %d' % len(acc))
for r in acc[1:]:
    if r and r[1]:
        out.append('  账户: %s | type=%s | in_assets=%s | zero=%s' % (r[1], r[4], r[12], r[11]))
# 记录
recs = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in recs[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                 'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
g = lambda r, k: (str(r[ix[k]]) if ix[k] < len(r) and r[ix[k]] is not None else '')
rows = [r for r in recs[1:] if r and g(r, 'd')]
undated = [r for r in recs[1:] if r and not g(r, 'd')]
out.append('\n记录(有日期) %d; 无日期行 %d' % (len(rows), len(undated)))
out.append('抖音相关(source_uid 以 dyhis 开头) 新增数: %d' % sum(1 for r in rows if g(r, 'u').startswith('dyhis')))
# 抽查新增抖音记录
dy = [r for r in rows if g(r, 'u').startswith('dyhis')]
c = collections.Counter(g(r, 'acc') for r in dy)
out.append('新增按账户: %s' % dict(c))
out.append('新增按分类: %s' % dict(collections.Counter(g(r, 'c') for r in dy)))
out.append('新增样例:')
for r in sorted(dy, key=lambda x: g(x, 'd'))[:10]:
    try:
        am = '%8.2f' % float(g(r, 'a'))
    except Exception:
        am = str(g(r, 'a'))
    out.append('  %s %s %s %s %s/%s %s | %s | %s' % (
        g(r, 'd'), g(r, 't'), g(r, 'io'), am, g(r, 'c'), g(r, 's'),
        g(r, 'acc'), g(r, 'n')[:18], g(r, 'u')[:16]))
# 账户校正检查: 建设银行现在应有被改的
fixed = [r for r in rows if g(r, 'u') in (
    '2026-08-23 15:25 19.9 支出'.replace(' ', ''),) or ('2026-08-03' in g(r, 'd') and g(r, 'a') == '12.6')]
out.append('\n无日期行内容:')
for r in undated:
    out.append('  ' + [('' if x is None else str(x))[:20] for x in r[:14]])
open('清单/_dy_img/_verify.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
