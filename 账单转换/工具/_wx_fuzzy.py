# -*- coding: utf-8 -*-
"""只读: 微信未匹配的记录, 在账本里有没有「同额±3天」的近似记录(判断是漏记还是日期漂移)。"""
import os, sys, csv
from collections import defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
rows = fastbook.read_sheet(os.path.join(BASE, '数据', '账本.xlsx'), 'Records',
                           keep_names=['日期', '金额', '收支', '账户', '备注'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 'a': '金额', 'io': '收支', 'acc': '账户', 'n': '备注'}.items()}
by = defaultdict(list)
for r in rows[1:]:
    if len(r) <= max(ix['d'], ix['a'], ix['acc'], ix['n']):
        continue
    d = str(r[ix['d']] or '')[:10]
    if not d:
        continue
    try:
        by[round(float(r[ix['a']] or 0), 2)].append((d, str(r[ix['acc']] or ''), str(r[ix['n']] or '')[:20]))
    except ValueError:
        continue

unm = list(csv.DictReader(open(os.path.join(BASE, '清单', '核对_平台有账本无_微信_全量.csv'), encoding='utf-8-sig')))
near, far = [], []
for r in unm:
    a = round(float(r['金额']), 2)
    d0 = datetime.strptime(r['日期'], '%Y-%m-%d')
    hit = [x for x in by.get(a, []) if abs((datetime.strptime(x[0], '%Y-%m-%d') - d0).days) <= 3]
    (near if hit else far).append((r, hit))

print('微信未匹配 %d 笔: 同额±3天在账本有候选 %d 笔, 完全没有 %d 笔' % (len(unm), len(near), len(far)))
print('\n有近似候选的 (可能只是日期/金额记账偏差):')
for r, hit in near[:20]:
    print('  %s %8s %-4s %-12s | 账本: %s' % (r['日期'], r['金额'], r['收支'], r['交易对方'][:12],
                                          ' ; '.join('%s %s %s' % h for h in hit[:2])))
print('\n完全没有同额候选的(真漏记):')
for r, _ in far[:25]:
    print('  %s %s %8s %-4s %-8s | %s | %s' % (r['日期'], r['时间'], r['金额'], r['收支'],
                                          r['交易类型'][:6], r['交易对方'][:16], r['商品'][:24]))
print('\n小计: 真漏记 %d 笔, 合计 %.2f' % (len(far), sum(float(r['金额']) for r, _ in far if r['收支'] == '支出')))
