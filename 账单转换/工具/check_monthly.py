# -*- coding: utf-8 -*-
"""
月度消费累计核对: 账本 vs 支付宝
- 复用 reconcile_alipay 的解析与匹配口径
- 按月聚合 支出(消费), 做 tie-out 校验
产出 清单/核对_月度累计.txt (临时)
"""
import os, csv, sys
from collections import defaultdict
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
ALI = os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv')
D0, D1 = '2025-10-01', '2026-09-30'

def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None

def norm_date_ali(dt):
    d, _, t = dt.partition(' ')
    y, m, dd = d.split('/')
    return '%04d-%02d-%02d' % (int(y), int(m), int(dd)), t.strip()

def month(d):
    return d[:7]

# ---------- 账本 (fastbook 直读 XML; 补齐短行使行为与 openpyxl 一致) ----------
rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '账户', '收支', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in
      {'d': '日期', 't': '时间', 'a': '金额', 'acc': '账户', 'io': '收支', 'u': 'source_uid'}.items()}
books = []
for row in (r + [None] * (len(h) - len(r)) for r in rows[1:]):
    if not row or row[ix['d']] is None:
        continue
    d = str(row[ix['d']])
    if not (D0 <= d <= D1):
        continue
    books.append({'d': d, 't': str(row[ix['t']] or ''), 'a': amt(row[ix['a']]),
                  'acc': str(row[ix['acc']] or ''), 'io': row[ix['io']], 'u': row[ix['u']]})

# ---------- 支付宝 ----------
with open(ALI, encoding='gbk', newline='') as f:
    rows = list(csv.reader(f))
hi = next(i for i, r in enumerate(rows) if r and r[0] == '交易时间')
ali = []
for r in rows[hi + 1:]:
    if not r or not r[0].strip():
        continue
    d, t = norm_date_ali(r[0].strip())
    a = amt(r[6])
    if a is None:
        continue
    ali.append({'d': d, 't': t, 'io': r[5].strip(), 'a': a, 'status': r[8].strip()})

OK_STATUS = {'交易成功', '支付成功', '充值成功', '代付成功'}
ali_match_pool = [r for r in ali if r['io'] in ('支出', '收入')]

# ---------- 匹配(同 reconcile) ----------
book_idx = defaultdict(list)
for b in books:
    book_idx[(b['d'], b['a'])].append(b)
matched_pairs = []
ali_unmatched = []
used = set()
for r in ali_match_pool:
    cands = [b for b in book_idx.get((r['d'], r['a']), []) if id(b) not in used]
    if not cands:
        if r['status'] in OK_STATUS:
            ali_unmatched.append(r)
        continue
    exact = [b for b in cands if b['t'] == r['t']]
    pick = exact[0] if exact else cands[0]
    used.add(id(pick))
    matched_pairs.append((r, pick))
matched_books = {id(b) for _, b in matched_pairs}
NON_ALI = {'微信钱包', '现金'}
book_unmatched2 = [b for b in books
                   if id(b) not in matched_books and b['acc'] not in NON_ALI]

# ---------- 按月聚合(仅 支出=消费) ----------
# 支付宝"真实消费"只算成功交易(交易成功/支付成功); 交易关闭/退款不计消费
ali_exp = defaultdict(float)          # 支付宝支出(成功交易, 真实消费)
ali_raw = defaultdict(float)          # 支付宝支出(全部, 含关闭/退款, 用于解释异常)
ali_closed_refund = defaultdict(float)  # 关闭/退款造成的"虚高"
matched_ali_exp = defaultdict(float)  # 支付宝支出且"成功"匹配
matched_book_exp = defaultdict(float) # 账本支出且对应"成功"匹配
closed_matched_book = defaultdict(float)  # 账本支出但对应支付宝"交易关闭/退款"(疑似多记)
ali_only_exp = defaultdict(float)     # 支付宝有账本无(支出, 成功交易)
book_only_exp = defaultdict(float)    # 账本有支付宝无(支出, 非微信现金)
wechat_cash_exp = defaultdict(float)  # 账本微信/现金支出

for r in ali:
    if r['io'] == '支出':
        ali_raw[month(r['d'])] += r['a']
        if r['status'] in OK_STATUS:
            ali_exp[month(r['d'])] += r['a']
        else:
            ali_closed_refund[month(r['d'])] += r['a']
for r, b in matched_pairs:
    if r['io'] != '支出':
        continue
    if r['status'] in OK_STATUS:
        matched_ali_exp[month(r['d'])] += r['a']
        matched_book_exp[month(b['d'])] += b['a']
    else:  # 支付宝侧是交易关闭/退款, 但账本记了支出 -> 账本可能多记
        closed_matched_book[month(b['d'])] += b['a']
for r in ali_unmatched:
    if r['io'] == '支出':
        ali_only_exp[month(r['d'])] += r['a']
for b in book_unmatched2:
    if b['io'] == '支出':
        book_only_exp[month(b['d'])] += b['a']
for b in books:
    if b['io'] == '支出' and b['acc'] in NON_ALI:
        wechat_cash_exp[month(b['d'])] += b['a']

months = sorted(set(list(ali_exp) + list(matched_book_exp) + list(book_only_exp) + list(wechat_cash_exp) + list(closed_matched_book)))

# 账本支出全部 = 成功匹配 + 关闭匹配 + 账本多(非微信现金) + 微信现金
book_exp_all = defaultdict(float)
for b in books:
    if b['io'] == '支出':
        book_exp_all[month(b['d'])] += b['a']

# ---------- 输出 ----------
out = []
w = out.append
w('账本 vs 支付宝 月度消费(支出)累计核对')
w('区间 %s ~ %s' % (D0, D1))
w('口径: 支付宝消费 = 交易成功/支付成功 的支出(不含交易关闭/退款); 账本消费 = 收支=支出')
w('=' * 140)
w('月份    | 支付宝消费(成功) | (含关闭/退款) | 账本支出(全部) | 账本对应支付宝(成功匹配) | 其中:账本对应关闭(疑多记) | 支付宝有账本无 | 账本有支付宝无 | 微信/现金 | 成功匹配差额')
w('-' * 140)
tot = defaultdict(float)
for m in months:
    a = ali_exp[m]; raw = ali_raw[m]; ba = book_exp_all[m]; mb = matched_book_exp[m]
    cm = closed_matched_book[m]; ao = ali_only_exp[m]; bo = book_only_exp[m]; wc = wechat_cash_exp[m]
    ma = matched_ali_exp[m]
    diff = round(mb - ma, 2)
    w('%s | %14.2f | %13.2f | %13.2f | %22.2f | %22.2f | %12.2f | %13.2f | %10.2f | %+10.2f' % (
        m, a, raw, ba, mb, cm, ao, bo, wc, diff))
    for k, v in [('ali', a), ('ba', ba), ('mb', mb), ('ma', ma), ('cm', cm), ('ao', ao), ('bo', bo), ('wc', wc)]:
        tot[k] += v
w('-' * 140)
w('合计    | %14.2f |              | %13.2f | %22.2f | %22.2f | %12.2f | %13.2f | %10.2f' % (
    tot['ali'], tot['ba'], tot['mb'], tot['cm'], tot['ao'], tot['bo'], tot['wc']))
w('')
w('校验A: 支付宝消费(成功) = 成功匹配(支付宝侧) + 支付宝有账本无  (逐月应成立)')
for m in months:
    lhs = round(ali_exp[m], 2)
    rhs = round(matched_ali_exp[m] + ali_only_exp[m], 2)
    flag = '' if abs(lhs - rhs) < 0.01 else '  <-- 不吻合!'
    w('  %s: %.2f = 匹配 %.2f + 未记 %.2f%s' % (m, lhs, matched_ali_exp[m], ali_only_exp[m], flag))
w('校验B: 成功匹配差额(账本-支付宝) 全局 = %.2f 元 (应≈0)' % (tot['mb'] - tot['ma']))
w('支付宝"支出"虚高(交易关闭/退款) 全局 = %.2f 元 (这些不是真实消费, 账本未记才正确)' % sum(ali_closed_refund.values()))
w('账本支出对应支付宝"交易关闭"(疑多记) 全局 = %.2f 元 (账本记了支出, 但支付宝侧该笔已关闭/退款)' % tot['cm'])
w('')
w('=== 异常月份拆解(支付宝含关闭/退款 远大于 账本) ===')
for m in months:
    if ali_closed_refund[m] >= 100:
        recs = [r for r in ali if r['io'] == '支出' and month(r['d']) == m and r['status'] not in OK_STATUS]
        w('  %s: 关闭/退款合计 %.2f, %d 笔, 示例:' % (m, ali_closed_refund[m], len(recs)))
        for r in sorted(recs, key=lambda x: -x['a'])[:5]:
            w('      %.2f [%s] %s %s' % (r['a'], r['status'], r.get('peer', ''), r.get('desc', '')[:30]))
open(os.path.join(LIST, '核对_月度累计.txt'), 'w', encoding='utf-8').write('\n'.join(out))
print('\n'.join(out))
