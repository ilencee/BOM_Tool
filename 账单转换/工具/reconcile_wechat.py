# -*- coding: utf-8 -*-
r"""
账本 vs 微信支付账单核对
账本: 数据\账本.xlsx (基准文件)
微信: 清单\微信支付账单流水文件(20251001-20260930)_*.xlsx (UTC+0, Sheet1)
匹配: 日期+金额 相同即视为同一笔(时间作优先校验, 一对一消耗)
只核对支出(收/支=支出, 当前状态=支付成功), 不含收入与中性交易
产出(清单\):
  核对_平台有账本无_微信.csv   微信有但账本没记 -> 待补录/核实
  核对_账本有平台无_微信.csv   账本记了但微信查不到 -> 其他渠道(先不管)
  核对_已匹配_支付宝.csv     逐笔匹配对照
  核对_时间不一致_支付宝.csv     匹配上但记账时间与微信不同(微信/账本均为UTC, 直接比)
  报告_支付宝核对.txt            汇总
"""
import os, sys
from collections import Counter, defaultdict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA = os.path.join(BASE, '数据')
LIST = os.path.join(BASE, '清单')
BOOK = os.path.join(DATA, '账本.xlsx')
WX = os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx')
D0, D1 = '2025-10-01', '2026-09-30'

def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None

# ---------- 1. 读账本 (fastbook 直读 XML, 比 openpyxl 快约5倍) ----------
_rows = fastbook.read_sheet(BOOK, 'Records',
                            keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in _rows[0]]
ix = {k: h.index(v) for k, v in
      {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类', 'acc': '账户',
       'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
def _g(row, i):
    return row[i] if i < len(row) else None
books = []
for row in _rows[1:]:
    if not row or _g(row, ix['d']) is None:
        continue
    d = str(_g(row, ix['d']))
    if not (D0 <= d <= D1):
        continue
    books.append({'d': d, 't': str(_g(row, ix['t']) or ''), 'a': amt(_g(row, ix['a'])),
                  'c': _g(row, ix['c']), 's': _g(row, ix['s']), 'acc': str(_g(row, ix['acc']) or ''),
                  'io': _g(row, ix['io']), 'n': str(_g(row, ix['n']) or ''), 'u': _g(row, ix['u'])})

# ---------- 2. 读微信 (fastbook 直读) ----------
wrows = fastbook.read_sheet(WX, 'Sheet1')
hdr = None
start = 0
for i, row in enumerate(wrows):
    if row and len(row) > 0 and str(row[0]).strip() == '交易时间':
        hdr = [('' if x is None else str(x)) for x in row]; start = i + 1; break
hi = {name: hdr.index(name) for name in
      ['交易时间', '交易类型', '交易对方', '商品', '收/支', '金额(元)', '支付方式', '当前状态', '交易单号', '商户单号', '备注']}
def wg(row, i):
    return row[i] if i < len(row) else None
def cell_dt(v):
    # 微信表格的交易时间是 Excel 日期序列号(数字), 需转为本地字符串
    if isinstance(v, (int, float)):
        from datetime import datetime as _dt, timedelta as _td
        return (_dt(1899, 12, 30) + _td(days=float(v))).strftime('%Y-%m-%d %H:%M:%S')
    return str(v).strip()
wx = []
status_counter = Counter()
for row in wrows[start:]:
    if not row or wg(row, hi['收/支']) is None:
        continue
    io = str(wg(row, hi['收/支'])).strip()
    status = str(wg(row, hi['当前状态'])).strip()
    status_counter[(io, status)] += 1
    if io != '支出':
        continue
    a = amt(wg(row, hi['金额(元)']))
    if a is None:
        continue
    # 微信时间 UTC+0; 账本时间带 Z(也是UTC). 直接用账单日期, 并算本地(+8h)做容错匹配
    dt = cell_dt(wg(row, hi['交易时间']))
    dpart, _, tpart = dt.partition(' ')
    y, m, dd = dpart.split('-')
    utc_date = '%04d-%02d-%02d' % (int(y), int(m), int(dd))
    # 本地日期(防账单日期是UTC而账本是本地)
    try:
        H, M = (tpart.split(':') + ['0', '0'])[:2]
        from datetime import datetime, timedelta
        loc = datetime(int(y), int(m), int(dd), int(H), int(M)) + timedelta(hours=8)
        loc_date = '%04d-%02d-%02d' % (loc.year, loc.month, loc.day)
    except Exception:
        loc_date = utc_date
    wx.append({'d': utc_date, 'loc': loc_date, 't': tpart, 'type': str(wg(row, hi['交易类型'])).strip(),
               'peer': str(wg(row, hi['交易对方'])).strip(), 'desc': str(wg(row, hi['商品'])).strip(),
               'io': io, 'a': a, 'pay': str(wg(row, hi['支付方式'])).strip(),
               'status': status, 'order': str(wg(row, hi['交易单号'])).strip(),
               'note': str(wg(row, hi['备注'])).strip()})

OK_STATUS = {'支付成功', '已支付', '付款成功', '成功'}
wx_io = [r for r in wx if r['status'] in OK_STATUS]            # 支出且成功 = 真实花了钱
wx_match_pool = [r for r in wx if True]                        # 支出全部进匹配池(含退款, 消假性差异)
print('账本 %d 条; 微信支出(成功) %d 条, 支出匹配池 %d 条' % (len(books), len(wx_io), len(wx_match_pool)))
print('微信(收/支,状态)分布:', dict(status_counter))

# ---------- 3. 匹配 ----------
NON_WX = {'支付宝', '现金', '蚂蚁花呗'}   # 这些不是微信平台的钱, 不参与微信匹配
book_idx = defaultdict(list)
for b in books:
    if b['acc'] in NON_WX:
        continue
    book_idx[(b['d'], b['a'])].append(b)

matched_pairs = []
wx_unmatched = []
used = set()
for r in wx_match_pool:
    cands = []
    for dkey in (r['d'], r['loc']):
        cands += [b for b in book_idx.get((dkey, r['a']), []) if id(b) not in used]
    if not cands:
        if r['status'] in OK_STATUS:
            wx_unmatched.append(r)
        continue
    exact = [b for b in cands if b['t'] == r['t']]
    pick = exact[0] if exact else cands[0]
    used.add(id(pick))
    matched_pairs.append((r, pick))

matched_books = {id(b) for _, b in matched_pairs}
book_unmatched = [b for b in books if id(b) not in matched_books and b['acc'] not in NON_WX]
book_unmatched_nonwx = [b for b in books if id(b) not in matched_books and b['acc'] in NON_WX]
time_diff = [(r, b) for r, b in matched_pairs if r['t'] != b['t']]

# ---------- 4. 汇总 ----------
zero_n = sum(1 for r in wx_unmatched if r['a'] == 0)
tiny_n = sum(1 for r in wx_unmatched if 0 < r['a'] < 1)
real_miss = [r for r in wx_unmatched if r['a'] >= 1]
refund_in_pool = sum(1 for r, _ in matched_pairs if r['status'] in ('已退款', '退款'))
out = []
w = out.append
w('账本 vs 微信支付账单核对报告')
w('核对区间: %s ~ %s' % (D0, D1))
w('基准账本: 数据\\账本.xlsx')
w('=' * 72)
w('')
w('一、总量')
w('-' * 72)
w('  账本记录(区间内)        %d 条 (支出%d 收入%d 退款%d)' % (
    len(books), sum(1 for b in books if b['io'] == '支出'),
    sum(1 for b in books if b['io'] == '收入'), sum(1 for b in books if b['io'] == '退款')))
w('  微信支出(成功)          %d 笔, 金额 %.2f 元' % (len(wx_io), sum(r['a'] for r in wx_io)))
w('  微信支出匹配池(含退款)  %d 笔' % len(wx_match_pool))
w('')
w('二、匹配结果')
w('-' * 72)
w('  成功匹配(日期+金额)     %d 笔' % len(matched_pairs))
w('    其中时间也一致        %d 笔' % (len(matched_pairs) - len(time_diff)))
w('    时间不一致            %d 笔(微信/账本均UTC, 见 核对_时间不一致_支付宝.csv)' % len(time_diff))
w('')
w('三、待补录/核实(微信花了钱、账本没记)')
w('-' * 72)
w('  剩余 %d 笔 = 0元单 %d 笔 + 1元以下 %d 笔 + 1元以上 %d 笔' % (
    len(wx_unmatched), zero_n, tiny_n, len(real_miss)))
w('  >>> 真正需关注: %d 笔, 合计 %.2f 元 (见 核对_平台有账本无_微信.csv)' % (
    len(real_miss), sum(r['a'] for r in real_miss)))
w('')
w('四、账本有、微信查不到(其他渠道, 先不管)')
w('-' * 72)
w('  剩余 %d 条 -> 核对_账本有平台无_微信.csv' % len(book_unmatched))
w('  已排除支付宝/现金/花呗 %d 条(不走微信)' % len(book_unmatched_nonwx))
w('')
w('五、说明')
w('-' * 72)
w('  - 匹配键 日期+金额; 微信日期为UTC+0, 账本时间带Z(UTC), 直接对齐; 并容错+8h本地日期')
w('  - 匹配池排除 支付宝/现金/蚂蚁花呗, 避免跨平台假匹配')
w('  - 只核对支出, 不含收入与中性交易(充值/提现/理财通)')

# ---------- 5. 落盘 ----------
def dump(fn, header, rows):
    import csv
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        cw = csv.writer(f)
        cw.writerow(header)
        cw.writerows(rows)

dump('核对_平台有账本无_微信.csv',
     ['日期(UTC)', '本地日期', '时间', '金额', '交易类型', '交易对方', '商品', '支付方式', '当前状态', '交易单号'],
     [[r['d'], r['loc'], r['t'], r['a'], r['type'], r['peer'], r['desc'][:50], r['pay'], r['status'], r['order'][:30]]
      for r in sorted(wx_unmatched, key=lambda x: (x['d'], x['t']))])
dump('核对_账本有平台无_微信.csv',
     ['日期', '时间', '金额', '账本分类', '账本子分类', '账户', '收支', '备注', 'source_uid'],
     [[b['d'], b['t'], b['a'], b['c'], b['s'] or '', b['acc'], b['io'], b['n'][:50], b['u']]
      for b in sorted(book_unmatched, key=lambda x: (x['d'], x['t']))])
dump('核对_已匹配_微信.csv',
     ['账本uid', '账本日期', '账本时间', '账本金额', '账本账户', '账本分类', '账本备注',
      '微信日期', '微信时间', '微信金额', '微信对方', '微信商品', '微信状态', '微信支付方'],
     [[b['u'], b['d'], b['t'], b['a'], b['acc'], b['c'], b['n'][:60],
       r['d'], r['t'], r['a'], r['peer'], r['desc'][:60], r['status'], r['pay']]
      for r, b in sorted(matched_pairs, key=lambda x: x[1]['d'])])
dump('核对_时间不一致_微信.csv',
     ['日期', '微信时间', '账本时间', '金额', '微信对方', '账本备注', '账本分类'],
     [[r['d'], r['t'], b['t'], r['a'], r['peer'], b['n'][:40], b['c']]
      for r, b in sorted(time_diff, key=lambda x: x[0]['d'])])

open(os.path.join(LIST, '报告_微信核对.txt'), 'w', encoding='utf-8').write('\n'.join(out))
print('核对完成: 匹配%d, 微信多%d(0元%d/分币%d/≥1元%d), 账本多%d, 时间不符%d' % (
    len(matched_pairs), len(wx_unmatched), zero_n, tiny_n, len(real_miss),
    len(book_unmatched), len(time_diff)))
