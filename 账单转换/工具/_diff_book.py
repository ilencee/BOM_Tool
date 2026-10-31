# -*- coding: utf-8 -*-
"""对账本备份(抖音核对前) 与 当前账本 做差异, 产出可追溯改动明细。"""
import sys, csv
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

BAK = '数据/备份/账本_20261017_抖音核对前.xlsx'
CUR = '数据/账本.xlsx'

KEEP_R = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid',
          'account_id', 'account_name', 'modified_at_utc']
KEEP_A = ['source_uid', 'name']

def load_book(path, keep):
    rows = fastbook.read_sheet(path, 'Records', keep_names=keep)
    h = [('' if x is None else str(x)) for x in rows[0]]
    ix = {c: h.index(c) for c in keep}
    g = lambda r, c: (str(r[ix[c]]) if ix[c] < len(r) and r[ix[c]] is not None else '')
    d = {}
    for r in rows[1:]:
        if not r or not g(r, 'source_uid'):
            continue
        d[g(r, 'source_uid')] = {c: g(r, c) for c in keep}
    return d

def load_acc(path):
    rows = fastbook.read_sheet(path, 'Accounts', keep_names=KEEP_A)
    h = [('' if x is None else str(x)) for x in rows[0]]
    ix = {c: h.index(c) for c in KEEP_A}
    g = lambda r, c: (str(r[ix[c]]) if ix[c] < len(r) and r[ix[c]] is not None else '')
    d = {}
    for r in rows[1:]:
        if r and g(r, 'name'):
            d[g(r, 'name')] = g(r, 'source_uid')
    return d

bk_r, cu_r = load_book(BAK, KEEP_R), load_book(CUR, KEEP_R)
bk_a, cu_a = load_acc(BAK), load_acc(CUR)

rows_out = [['类型', 'source_uid', '日期', '时间', '账户(旧)', '账户(新)', '金额', '收支', '分类/子分类', '备注']]
# 账户新增
for name in cu_a:
    if name not in bk_a:
        rows_out.append(['新增账户', cu_a[name], '', '', '(无)', name, '', '', '', '抖音支付专属账户'])
# 记录: 新增(补录) + 账户校正
for uid, rec in cu_r.items():
    if uid not in bk_r:
        cs = rec['分类'] + '/' + (rec['子分类'] or '-')
        rows_out.append(['补录', uid, rec['日期'], rec['时间'], '(无)', rec['账户'],
                        rec['金额'], rec['收支'], cs, rec['备注']])
    else:
        old = bk_r[uid]
        if old['账户'] != rec['账户']:
            cs = rec['分类'] + '/' + (rec['子分类'] or '-')
            rows_out.append(['账户校正', uid, rec['日期'], rec['时间'], old['账户'], rec['账户'],
                            rec['金额'], rec['收支'], cs, rec['备注']])

# 汇总
from collections import Counter
cnt = Counter(r[0] for r in rows_out[1:])
print('=== 改动汇总 ===')
for k in ('新增账户', '账户校正', '补录'):
    print('  %s: %d' % (k, cnt.get(k, 0)))
print('  合计 %d 条' % (len(rows_out) - 1))
print()
print('=== 账户校正明细 ===')
for r in rows_out[1:]:
    if r[0] == '账户校正':
        print('  %s %s %s %s %s -> %s' % (r[1], r[2], r[3], r[7], r[4], r[5]))
print('=== 补录明细 ===')
for r in rows_out[1:]:
    if r[0] == '补录':
        print('  %s %s %s %s %s %s | %s' % (r[1], r[2], r[3], r[7], r[6], r[5], r[9][:20]))

with open('清单/报告_抖音核对_改动明细.csv', 'w', newline='', encoding='utf-8-sig') as f:
    csv.writer(f).writerows(rows_out)
print('\n明细 -> 清单/报告_抖音核对_改动明细.csv')
