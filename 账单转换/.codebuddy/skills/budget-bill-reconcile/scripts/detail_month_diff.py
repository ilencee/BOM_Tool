# -*- coding: utf-8 -*-
"""只读: 某个月的「原始 vs 修正」逐笔差异明细。用法: python _detail_month.py 2026-07"""
import os, sys
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MONTH = sys.argv[1] if len(sys.argv) > 1 else '2026-07'
KEEP = ['日期', '时间', '金额', '收支', '账户', '分类', '子分类', '备注', 'source_uid']


def load(fn):
    rows = fastbook.read_sheet(os.path.join(BASE, '数据', fn), 'Records', keep_names=KEEP)
    hdr = rows[0]
    ix = {n: hdr.index(n) for n in KEEP if n in hdr}

    def g(r, n):
        i = ix.get(n)
        return '' if i is None or i >= len(r) or r[i] is None else str(r[i])

    d = defaultdict(list)
    for r in rows[1:]:
        date = g(r, '日期')[:10]
        if not date:
            continue
        try:
            a = float(g(r, '金额') or 0)
        except ValueError:
            a = 0.0
        d[g(r, 'source_uid')].append(dict(d=date, ym=date[:7], t=g(r, '时间'), a=a,
                                          io=g(r, '收支'), 账户=g(r, '账户'), 分类=g(r, '分类'),
                                          子分类=g(r, '子分类'), 备注=g(r, '备注')[:36]))
    return d


raw, fix = load('Budget_无图.xlsx'), load('账本.xlsx')
print('== %s 差异明细 ==' % MONTH)
total = 0.0

add, rm, chg = [], [], []
for uid, lst in fix.items():
    if uid not in raw:
        for x in lst:
            if x['ym'] == MONTH and x['io'] == '支出':
                add.append((uid, x))
    else:
        r_in = [x for x in raw[uid] if x['ym'] == MONTH and x['io'] == '支出']
        f_in = [x for x in lst if x['ym'] == MONTH and x['io'] == '支出']
        if r_in or f_in:
            sm_r, sm_f = sum(x['a'] for x in r_in), sum(x['a'] for x in f_in)
            if abs(sm_f - sm_r) > 0.004 or [x['d'] for x in r_in] != [x['d'] for x in f_in]:
                chg.append((uid, r_in, f_in))
for uid, lst in raw.items():
    if uid not in fix:
        for x in lst:
            if x['ym'] == MONTH and x['io'] == '支出':
                rm.append((uid, x))

print('\n-- 新增(原始没有, 修正有): %d 笔' % len(add))
for uid, x in sorted(add, key=lambda y: -y[1]['a']):
    total += x['a']
    print('  %s %s %9.2f %-6s %s/%s | %s | %s' % (x['d'], x['t'], x['a'], x['账户'] or '空',
                                                 x['分类'], x['子分类'], x['备注'] or '-', uid[:18]))

print('\n-- 删除(原始有, 修正没有): %d 笔' % len(rm))
for uid, x in sorted(rm, key=lambda y: -y[1]['a']):
    total -= x['a']
    print('  %s %s %9.2f %-6s %s/%s | %s | %s' % (x['d'], x['t'], x['a'], x['账户'] or '空',
                                                 x['分类'], x['子分类'], x['备注'] or '-', uid[:18]))

print('\n-- 同 uid 变化(金额或日期被改): %d 笔' % len(chg))
for uid, r_in, f_in in chg:
    dr, df = sum(x['a'] for x in r_in), sum(x['a'] for x in f_in)
    total += df - dr
    rd = ','.join('%s %s %.2f' % (x['d'], x['t'], x['a']) for x in r_in) or '(该月无)'
    fd = ','.join('%s %s %.2f' % (x['d'], x['t'], x['a']) for x in f_in) or '(该月无)'
    note = (f_in or r_in)[0]['备注'] or '-'
    print('  原始[%s] -> 修正[%s]  %+.2f  | %s | %s' % (rd, fd, df - dr, note, uid[:18]))

print('\n合计差异: %+.2f' % total)
