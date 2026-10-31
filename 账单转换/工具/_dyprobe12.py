# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook
out = []
cats = fastbook.read_sheet('数据/账本.xlsx', 'Categories')
out.append('Categories: name | type?')
for r in cats[1:]:
    if r and r[3]:
        out.append('  %s | col1=%s col2=%s col4=%s' % (r[3], r[1], r[2], r[4] if len(r) > 4 else ''))
subs = fastbook.read_sheet('数据/账本.xlsx', 'Subcategories')
out.append('\nSubcategories 含 红包:')
for r in subs[1:]:
    if r and r[2] == '红包':
        out.append('  %s / %s (uid=%s)' % (r[2], r[3], r[0]))
# 现有记录里 红包 有没有空子分类的
recs = fastbook.read_sheet('数据/账本.xlsx', 'Records', keep_names=['分类', '子分类'])
h = [('' if x is None else str(x)) for x in recs[0]]
i = {k: h.index(v) for k, v in {'c': '分类', 's': '子分类'}.items()}
g = lambda r, k: (str(r[i[k]]) if i[k] < len(r) and r[i[k]] is not None else '')
red = [(g(r, 'c'), g(r, 's')) for r in recs[1:] if r and g(r, 'c') == '红包']
from collections import Counter
out.append('\n现有 红包 子分类分布: %s' % Counter(red))
out.append('是否存在 红包/空: %s' % any(c == '' for c in red))
open('清单/_dy_img/_cat2.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
