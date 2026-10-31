# -*- coding: utf-8 -*-
import sys, os, csv, collections
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

# 1) 账本里「已匹配/疑似已记」的抖音相关手动记录, 看用户怎么分类的
rows = fastbook.read_sheet(os.path.join('数据', '账本.xlsx'), 'Records',
                           keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                 'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
g = lambda r, k: (str(r[ix[k]]) if ix[k] < len(r) and r[ix[k]] is not None else '')
manual = [r for r in rows[1:] if r and g(r, 'u')[:1].isdigit()]
# 按 交易对方(备注关键词) 聚合分类
peer_cat = collections.defaultdict(collections.Counter)
for r in manual:
    blob = g(r, 'n') + g(r, 'c')
    for kw in ('抖音生活服务', '抖音电商', '亲友付', '丰巢', '微博视界', '抖极', '基石泰来', '生活服务'):
        if kw in blob:
            peer_cat[kw][(g(r, 'c'), g(r, 's'))] += 1
            break
out = ['--- 账本手动记录中各抖音商户的分类分布 ---']
for k, c in peer_cat.items():
    out.append('%s: %s' % (k, dict(c)))

# 全局存在哪些 分类/子分类 (取前若干)
cats = collections.Counter((g(r, 'c'), g(r, 's')) for r in manual if g(r, 'c'))
out.append('\n--- 账本现有 (分类,子分类) Top 30 ---')
for (c, s), n in cats.most_common(30):
    out.append('  %s/%s : %d' % (c, s, n))

# 2) 已匹配 CSV 看同额匹配里用户怎么分
out.append('\n--- 核对_已匹配 (12 笔) ---')
p = '清单/核对_已匹配_抖音_20250101-20260930.csv'
for r in csv.reader(open(p, encoding='utf-8-sig')):
    out.append('  ' + ' | '.join(r[:6] + [r[8] if len(r) > 8 else '']) + ' | ' + (r[9][:20] if len(r) > 9 else ''))

open('清单/_dy_img/_cat.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
