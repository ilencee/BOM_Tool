# -*- coding: utf-8 -*-
r"""对比 _dry2.xlsx 与原账本, 列出本轮被改的账户行明细(供人工抽检)。"""
import os, sys, csv
from collections import defaultdict
from datetime import datetime, timedelta
def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, LIST, DATA = os.path.join(BASE, '工具'), os.path.join(BASE, '清单'), os.path.join(BASE, '数据')
sys.path.insert(0, TOOLS)
import fastbook

cols = ['日期', '金额', '账户', '收支', '备注', 'source_uid']
f_old = sys.argv[1] if len(sys.argv) > 1 else os.path.join(DATA, '账本.xlsx')
f_new = sys.argv[2] if len(sys.argv) > 2 else os.path.join(TOOLS, '_dry2.xlsx')
print('OLD:', f_old)
print('NEW:', f_new)
old = fastbook.read_sheet(f_old, 'Records', keep_names=cols)
new = fastbook.read_sheet(f_new, 'Records', keep_names=cols)
h = [('' if x is None else str(x)) for x in old[0]]
ih = {k: h.index(v) for k, v in {'d': '日期', 'a': '金额', 'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}

# 平台单(日期+金额) -> 摘要, 用于核对
plat = defaultdict(list)
with open(os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv'), encoding='gbk', newline='') as f:
    ar = list(csv.reader(f))
hi = next(i for i, r in enumerate(ar) if r and r[0] == '交易时间')
for r in ar[hi + 1:]:
    if len(r) < 9 or not r[0].strip() or r[5] != '支出':
        continue
    d, _, t = r[0].strip().partition(' ')
    y, m, dd = d.split('/')
    plat[('%04d-%02d-%02d' % (int(y), int(m), int(dd)), round(float(r[6]), 2))].append(
        '支付宝|%s|%s|%s|%s' % (r[7].strip(), r[8].strip(), r[9].strip() if len(r) > 9 else '', t.strip()))
w = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx'), 'Sheet1')
hdr2, s0 = None, 0
for i, row in enumerate(w):
    if row and str(row[0]).strip() == '交易时间':
        hdr2 = [('' if x is None else str(x)) for x in row]
        s0 = i + 1
        break
ix = {n: hdr2.index(n) for n in ['交易时间', '收/支', '金额(元)', '支付方式', '当前状态', '交易对方', '商品']}
for row in w[s0:]:
    g = lambda k: (row[ix[k]] if ix[k] < len(row) else None)
    if not row or g('收/支') is None or str(g('收/支')).strip() != '支出':
        continue
    v = g('交易时间')
    dt = (datetime(1899, 12, 30) + timedelta(days=float(v))) if isinstance(v, (int, float)) \
        else datetime.strptime(str(v).strip()[:19], '%Y-%m-%d %H:%M:%S')
    loc = dt + timedelta(hours=8)
    a = round(float(g('金额(元)')), 2)
    rec = '微信|%s|%s|%s|%s|%s' % (g('支付方式'), g('当前状态'), g('交易对方'), g('商品'), loc.strftime('%H:%M:%S'))
    plat[(loc.strftime('%Y-%m-%d'), a)].append(rec)
    if dt.strftime('%Y-%m-%d') != loc.strftime('%Y-%m-%d'):
        plat[(dt.strftime('%Y-%m-%d'), a)].append(rec)

n = 0
for ro, rw in zip(old[1:], new[1:]):
    go = lambda k: (ro[ih[k]] if ih[k] < len(ro) else None)
    gw = lambda k: (rw[ih[k]] if ih[k] < len(rw) else None)
    if str(go('acc') or '') == str(gw('acc') or ''):
        continue
    n += 1
    d, a = str(go('d')), go('a')
    key = (d, round(float(a), 2))
    print('%2d %s %8s %-6s -> %-6s | 备注:%s | 平台:%s' % (
        n, d, ('%.2f' % float(a)), go('acc'), gw('acc'), str(go('n') or '')[:26], ' ;; '.join(plat.get(key, [])) or '(未命中)'))
print('共 %d 笔账户变动' % n)
