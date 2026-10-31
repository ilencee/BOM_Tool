# -*- coding: utf-8 -*-
"""只读: 复查 wxhis* 补录行是否与账本既有记录「同额 ±3 天」撞车(日期漂移导致的重复)。"""
import os, sys
from datetime import datetime
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(BASE, '数据', '账本.xlsx')
rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '收支', '账户', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'io': '收支',
                                 'acc': '账户', 'n': '备注', 'u': 'source_uid'}.items()}
recs = []
for r in rows[1:]:
    if len(r) <= max(ix.values()) or not r[ix['d']]:
        continue
    try:
        a = round(float(r[ix['a']] or 0), 2)
    except ValueError:
        continue
    recs.append(dict(d=str(r[ix['d']])[:10], t=str(r[ix['t']] or ''), a=a,
                     io=str(r[ix['io']] or ''),
                     acc=str(r[ix['acc']] or ''), n=str(r[ix['n']] or ''),
                     u=str(r[ix['u']] or '')))

import csv, glob
matched = {r['账本uid'] for r in csv.DictReader(open(
    os.path.join(BASE, '清单', '核对_已匹配_微信_全量.csv'), encoding='utf-8-sig'))}
for _f in glob.glob(os.path.join(BASE, '清单', '核对_已匹配_支付宝*.csv')) + \
        glob.glob(os.path.join(BASE, '清单', '核对_已匹配_抖音*.csv')):
    for _r in csv.DictReader(open(_f, encoding='utf-8-sig')):
        if _r.get('账本uid'):
            matched.add(_r['账本uid'])
ALI = ('支付宝', '蚂蚁花呗', '现金')
new = [x for x in recs if x['u'].startswith('wxhis')]
old = [x for x in recs if not x['u'].startswith('wxhis')]
print('补录行 %d, 既有行 %d' % (len(new), len(old)))
byd = defaultdict(list)
for x in old:
    byd[(x['a'], x['io'])].append(x)

hits = []
for x in new:
    d0 = datetime.strptime(x['d'], '%Y-%m-%d')
    near = [y for y in byd.get((x['a'], x['io']), [])
            if abs((datetime.strptime(y['d'], '%Y-%m-%d') - d0).days) <= 3]
    if near:
        hits.append((x, near))
print('同额±3天撞车 %d 笔:' % len(hits))
free_cnt = 0
for x, near in hits:
    free = [y for y in near if y['u'] not in matched and y['acc'] not in ALI]
    if free:
        free_cnt += 1
    print('%s %s %8.2f %-6s %-14s | 既有%s: %s' % (
        '!!' if free else '  ', x['d'], x['a'], x['io'], x['n'][:14],
        '(%d 行疑似同一笔)' % len(free) if free else '(均已配对/其他渠道)',
        ' ; '.join('%s %s %s' % (y['d'], y['acc'] or '(空)', y['n'][:16]) for y in near[:3])))
print('\n其中「邻近同额行未被任何平台配对且非支付宝/花呗」= 日期漂移风险: %d 笔' % free_cnt)

with open(os.path.join(BASE, '清单', '待办_微信历史_疑似日期漂移_明细.csv'), 'w',
          newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['补录uid', '补录日期', '补录时间', '金额', '收支', '补录备注', '补录账户',
                '邻近uid', '邻近账本日期', '邻近时间', '邻近账户', '邻近备注',
                '邻近行是否已被平台配对', '风险'])
    for x, near in hits:
        for y in near:
            suspect = y['u'] not in matched and y['acc'] not in ALI
            w.writerow([x['u'], x['d'], x['t'], x['a'], x['io'], x['n'][:30], x['acc'],
                        y['u'], y['d'], y['t'], y['acc'] or '(空)', y['n'][:30],
                        '否' if y['u'] not in matched else '是',
                        '高' if suspect else '低'])
print('明细 -> 清单\\待办_微信历史_疑似日期漂移_明细.csv')
