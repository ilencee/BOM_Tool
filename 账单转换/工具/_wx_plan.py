# -*- coding: utf-8 -*-
"""只读: 微信全量未匹配 193 笔 -> 可执行处置清单(账户校正/无需处理/补录/中性待定)。

产出 清单\核对_微信全量_分类.csv
"""
import os, sys, csv
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIST = os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(BASE, '数据', '账本.xlsx')

rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '收支', '账户', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'io': '收支',
                                 'acc': '账户', 'n': '备注', 'u': 'source_uid'}.items()}

pool = defaultdict(list)
for r in rows[1:]:
    if len(r) <= max(ix.values()):
        continue
    d = str(r[ix['d']] or '')[:10]
    if not d:
        continue
    try:
        a = round(float(r[ix['a']] or 0), 2)
    except ValueError:
        continue
    io = str(r[ix['io']] or '')
    if io not in ('支出', '收入'):
        continue
    pool[(d, a, io)].append(dict(acc=str(r[ix['acc']] or ''), n=str(r[ix['n']] or '')[:30],
                                 t=str(r[ix['t']] or ''), u=str(r[ix['u']] or '')))

ALI = {'支付宝', '蚂蚁花呗', '现金'}
NEUTRAL_TYPE = {'转账', '微信红包', '微信红包（单发）', '二维码收款', '零钱充值', '提现', '信用卡还款'}

unm = list(csv.DictReader(open(os.path.join(LIST, '核对_平台有账本无_微信_全量.csv'),
                              encoding='utf-8-sig')))
matched_uid = {x['账本uid'] for x in csv.DictReader(open(
    os.path.join(LIST, '核对_已匹配_微信_全量.csv'), encoding='utf-8-sig'))}

out = []
for r in unm:
    a = round(float(r['金额']), 2)
    io = r['收支']
    tp = r['交易类型']
    hits = pool.get((r['日期'], a, io), [])
    free = [x for x in hits if x['u'] not in matched_uid]
    if hits and not free:
        cat, act = 'D 同额行已被占用', '待人工'
    elif not hits:
        cat = 'C 真漏记'
        if io == '收入' or tp in NEUTRAL_TYPE:
            act = '中性/收入-待定不补'
        else:
            act = '补录'
    elif all(x['acc'] in ALI for x in free):
        if len(free) == 1:
            cat, act = 'A 账户记错', '账户改微信钱包'
        else:
            cat, act = 'A 账户记错', '多候选-待人工'
    else:
        cat, act = 'B 已记其他账户', '无需处理'
    out.append({
        '类别': cat, '建议': act, '日期': r['日期'], '时间': r['时间'], '金额': a, '收支': io,
        '交易类型': tp, '交易对方': r['交易对方'], '商品': r['商品'][:40],
        '支付方式': r['支付方式'], '交易单号': r['交易单号'],
        '账本命中': ' | '.join('%s %s %s' % (x['t'][:5], x['acc'] or '(空)', x['n']) for x in hits[:3]),
    })

out.sort(key=lambda x: (x['类别'], x['日期'], x['时间']))
with open(os.path.join(LIST, '核对_微信全量_分类.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=list(out[0].keys()))
    w.writeheader()
    w.writerows(out)

print('总计 %d 笔' % len(out))
for k, v in sorted(Counter(x['类别'] for x in out).items()):
    print('  %-14s %3d 笔' % (k, v))
print()
for k, v in sorted(Counter(x['建议'] for x in out).items(), key=lambda x: -x[1]):
    sp = [x for x in out if x['建议'] == k]
    print('  %-16s %3d 笔  支出 %3d/%.2f  收入 %3d/%.2f' % (
        k, len(sp),
        sum(1 for x in sp if x['收支'] == '支出'),
        sum(x['金额'] for x in sp if x['收支'] == '支出'),
        sum(1 for x in sp if x['收支'] == '收入'),
        sum(x['金额'] for x in sp if x['收支'] == '收入')))
print('\n补录候选 按交易类型:', dict(Counter(x['交易类型'] for x in out if x['建议'] == '补录')))
print('中性/收入待定 按类型:', dict(Counter((x['收支'], x['交易类型']) for x in out
                                       if x['建议'] == '中性/收入-待定不补')))
print('\nA 账户记错明细:')
for x in out:
    if x['类别'].startswith('A'):
        print('  %s %-8s %8.2f %-12s | %s' % (x['日期'], x['时间'], x['金额'], x['交易对方'][:12], x['账本命中']))
print('\nB 明细:')
for x in out:
    if x['类别'].startswith('B'):
        print('  %s %-8s %8.2f %-12s | %s' % (x['日期'], x['时间'], x['金额'], x['交易对方'][:12], x['账本命中']))
print('\nC 支出 补录候选 前 25:')
for x in [y for y in out if y['建议'] == '补录'][:25]:
    print('  %s %-8s %8.2f %-10s %-14s %s' % (x['日期'], x['时间'], x['金额'],
                                          x['交易类型'][:10], x['交易对方'][:14], x['商品'][:26]))
print('\n明细 -> 清单\\核对_微信全量_分类.csv')
