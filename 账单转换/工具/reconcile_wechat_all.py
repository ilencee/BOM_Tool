# -*- coding: utf-8 -*-
r"""微信全量核对: 回单\微信\*.xlsx（三段账单）vs 账本，支出/收入都核。

微信账单的「交易时间」是本地时间（不再 +8h；2026-10-18 用 App 原始记录验证过）。
匹配键: 日期 + 金额 + 方向，一对一消耗；同分钟优先。

产出:
  清单\核对_平台有账本无_微信_全量.csv
  清单\核对_已匹配_微信_全量.csv
  清单\核对_账本有平台无_微信_全量.csv
  清单\报告_微信核对_全量.txt

用法: python reconcile_wechat_all.py
"""
import os, re, sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
WXDIR = os.path.join(BASE, '回单', '微信')
D0, D1 = '2024-07-01', '2026-09-30'
NON_WX = {'支付宝', '现金', '蚂蚁花呗'}
OK = {'支付成功', '已支付', '付款成功', '成功', '已存入零钱', '已到账', '对方已收钱',
      '已转账', '朋友已收钱', '已收钱', '充值完成', '已退款'}


def amt(v):
    try:
        return round(float(str(v).replace('¥', '').replace('￥', '').strip()), 2)
    except Exception:                                  # noqa: BLE001
        return None


def cell_dt(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, (int, float)):
        return datetime(1899, 12, 30) + timedelta(days=float(v))
    try:
        return datetime.strptime(str(v)[:19], '%Y-%m-%d %H:%M:%S')
    except ValueError:
        return None


# ---------- 账本 ----------
rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类',
                                 's': '子分类', 'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}


def g(r, k):
    i = ix[k]
    return r[i] if i < len(r) else None


books = []
for r in rows[1:]:
    d = str(g(r, 'd') or '')[:10]
    if not d or not (D0 <= d <= D1):
        continue
    books.append(dict(d=d, t=str(g(r, 't') or ''), a=amt(g(r, 'a')), c=g(r, 'c'), s=g(r, 's'),
                      acc=str(g(r, 'acc') or ''), io=g(r, 'io'), n=str(g(r, 'n') or ''), u=g(r, 'u')))

# ---------- 微信 ----------
wx, files = [], []
for fn in sorted(os.listdir(WXDIR)):
    if not fn.lower().endswith('.xlsx'):
        continue
    wr = fastbook.read_sheet(os.path.join(WXDIR, fn), 'Sheet1', cache=False)
    hi = next((i for i, r in enumerate(wr) if r and str(r[0]).strip() == '交易时间'), None)
    if hi is None:
        print('跳过(无表头):', fn)
        continue
    hd = [('' if x is None else str(x)) for x in wr[hi]]
    ixw = {n: hd.index(n) for n in ['交易时间', '交易类型', '交易对方', '商品', '收/支', '金额(元)',
                                    '支付方式', '当前状态', '交易单号'] if n in hd}
    n = 0
    for r in wr[hi + 1:]:
        if not r or ixw['收/支'] >= len(r):
            continue
        io = str(r[ixw['收/支']] or '').strip()
        if io not in ('支出', '收入'):
            continue
        dt = cell_dt(r[ixw['交易时间']])
        a = amt(r[ixw['金额(元)']])
        if dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        if not (D0 <= d <= D1):
            continue
        wx.append(dict(file=fn, d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                       type=str(r[ixw['交易类型']] or '').strip(),
                       peer=str(r[ixw['交易对方']] or '').strip(),
                       desc=str(r[ixw['商品']] or '').strip(),
                       pay=str(r[ixw['支付方式']] or '').strip(),
                       status=str(r[ixw['当前状态']] or '').strip(),
                       order=str(r[ixw['交易单号']] or '').strip()))
        n += 1
    files.append((fn, n))

print('微信文件:', files)
print('账本 %d 条(区间内); 微信 %d 笔(区间内, 支出 %d / 收入 %d)' % (
    len(books), len(wx), sum(1 for x in wx if x['io'] == '支出'), sum(1 for x in wx if x['io'] == '收入')))

# ---------- 匹配 ----------
idx = defaultdict(list)
for b in books:
    if b['acc'] in NON_WX or b['io'] not in ('支出', '收入'):
        continue
    idx[(b['d'], b['a'], b['io'])].append(b)

used, pairs, unm = set(), [], []
for r in sorted(wx, key=lambda x: (x['d'], x['t'])):
    if r['status'] not in OK:
        continue
    cands = [b for b in idx.get((r['d'], r['a'], r['io']), []) if id(b) not in used]
    if not cands:
        unm.append(r)
        continue
    exact = [b for b in cands if b['t'][:8] >= r['t'] and b['t'][:5] == r['t'][:5]]
    pick = exact[0] if exact else cands[0]
    used.add(id(pick))
    pairs.append((r, pick))

unmatched_books = [b for b in books if id(b) not in used and b['acc'] not in NON_WX
                   and b['io'] in ('支出', '收入')]
time_diff = [(r, b) for r, b in pairs if b['t'][:5] != r['t'][:5]]

print('匹配 %d; 微信多 %d; 账本多 %d; 时间不一致 %d' % (len(pairs), len(unm), len(unmatched_books), len(time_diff)))
print('微信多 按方向:', dict(Counter(r['io'] for r in unm)))
print('微信多 按交易类型:', dict(Counter((r['io'], r['type']) for r in unm).most_common()))

import csv


def dump(fn, header, data):
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(data)


dump('核对_平台有账本无_微信_全量.csv',
     ['日期', '时间', '金额', '收支', '交易类型', '交易对方', '商品', '支付方式', '当前状态', '交易单号', '来源文件'],
     [[r['d'], r['t'], r['a'], r['io'], r['type'], r['peer'], r['desc'][:50], r['pay'],
       r['status'], r['order'][:30], r['file']] for r in sorted(unm, key=lambda x: (x['d'], x['t']))])
dump('核对_已匹配_微信_全量.csv',
     ['账本uid', '账本日期', '账本时间', '账本金额', '账本账户', '账本分类', '账本备注',
      '微信日期', '微信时间', '微信金额', '微信收支', '微信对方', '微信商品', '微信状态'],
     [[b['u'], b['d'], b['t'], b['a'], b['acc'], b['c'], b['n'][:60],
       r['d'], r['t'], r['a'], r['io'], r['peer'], r['desc'][:60], r['status']] for r, b in pairs])
dump('核对_账本有平台无_微信_全量.csv',
     ['日期', '时间', '金额', '收支', '账本分类', '账户', '备注', 'source_uid'],
     [[b['d'], b['t'], b['a'], b['io'], b['c'], b['acc'], b['n'][:50], b['u']]
      for b in sorted(unmatched_books, key=lambda x: x['d'])])

lines = ['微信全量核对（%s ~ %s）' % (D0, D1), '']
for fn, n in files:
    lines.append('  %s: %d 笔' % (fn, n))
lines += ['', '微信合计 %d 笔, 账本区间内 %d 条' % (len(wx), len(books)),
          '匹配 %d 笔; 微信多 %d 笔; 账本多 %d 条; 时间不一致 %d 笔' % (
              len(pairs), len(unm), len(unmatched_books), len(time_diff)),
          '', '微信多 按方向: %s' % dict(Counter(r['io'] for r in unm)),
          '微信多 按类型: %s' % dict(Counter((r['io'], r['type']) for r in unm).most_common())]
open(os.path.join(LIST, '报告_微信核对_全量.txt'), 'w', encoding='utf-8').write('\n'.join(lines))
print('明细 -> 清单\\核对_平台有账本无_微信_全量.csv 等')
