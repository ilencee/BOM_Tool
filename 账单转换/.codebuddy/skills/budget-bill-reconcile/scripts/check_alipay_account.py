# -*- coding: utf-8 -*-
"""只核对账本[支付宝]子账户 vs 支付宝CSV, 微信/银行卡正确排除在外"""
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
BOOK = os.path.join(BASE, '数据', '账本.xlsx')
ALI = os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv')
D0, D1 = '2025-10-01', '2026-09-30'
OK = {'交易成功', '支付成功', '充值成功', '代付成功'}

def amt(s):
    try: return round(float(str(s).strip()), 2)
    except: return None

def norm_ali(dt):
    d, _, t = dt.partition(' '); y, m, dd = d.split('/')
    return '%04d-%02d-%02d' % (int(y), int(m), int(dd)), t.strip()

def month(d): return d[:7]

# --- 账本 (fastbook 直读 XML; 补齐短行使行为与 openpyxl 一致) ---
rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '账户', '收支', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d':'日期','t':'时间','a':'金额','acc':'账户','io':'收支','u':'source_uid'}.items()}
books = []
acc_counter = defaultdict(int)
for row in (r + [None] * (len(h) - len(r)) for r in rows[1:]):
    if not row or row[ix['d']] is None: continue
    d = str(row[ix['d']])
    if not (D0 <= d <= D1): continue
    a = amt(row[ix['a']]); io = row[ix['io']]; acc = str(row[ix['acc']] or '')
    books.append({'d':d,'t':str(row[ix['t']] or ''),'a':a,'acc':acc,'io':io,'u':row[ix['u']]})
    acc_counter[acc] += 1
print('=== 账本[支出] 账户分布(D0~D1) ===')
for acc, c in sorted(acc_counter.items(), key=lambda x:-x[1]):
    print('  %-20s %d 笔' % (acc, c))

# --- 支付宝 ---
with open(ALI, encoding='gbk', newline='') as f:
    rows = list(csv.reader(f))
hi = next(i for i, r in enumerate(rows) if r and r[0] == '交易时间')
ali = []
for r in rows[hi+1:]:
    if not r or not r[0].strip(): continue
    d, t = norm_ali(r[0].strip()); a = amt(r[6])
    if a is None: continue
    ali.append({'d':d,'t':t,'io':r[5].strip(),'a':a,'status':r[8].strip()})

# 账户是否为"支付宝"子账户
def is_ali_acc(acc): return '支付宝' in acc

# --- 匹配(同reconcile, 但账本侧限定支付宝子账户) ---
book_idx = defaultdict(list)
for b in books:
    if b['io'] == '支出' and is_ali_acc(b['acc']):
        book_idx[(b['d'], b['a'])].append(b)
matched = []; ali_unmatched = []; used = set()
for r in ali:
    if r['io'] not in ('支出','收入'): continue
    cands = [b for b in book_idx.get((r['d'], r['a']), []) if id(b) not in used]
    if not cands:
        if r['status'] in OK: ali_unmatched.append(r)
        continue
    exact = [b for b in cands if b['t'] == r['t']]
    pick = exact[0] if exact else cands[0]
    used.add(id(pick)); matched.append((r, pick))

# --- 聚合 ---
ali_exp = defaultdict(float)              # 支付宝CSV 成功消费
matched_ali = defaultdict(float)          # 匹配到 账本[支付宝]子账户
ledger_ali_exp = defaultdict(float)       # 账本[支付宝]子账户 全部支出
for r in ali:
    if r['io'] == '支出' and r['status'] in OK:
        ali_exp[month(r['d'])] += r['a']
for r, b in matched:
    if r['io'] == '支出':
        matched_ali[month(r['d'])] += r['a']
for b in books:
    if b['io'] == '支出' and is_ali_acc(b['acc']):
        ledger_ali_exp[month(b['d'])] += b['a']

months = sorted(set(list(ali_exp)+list(ledger_ali_exp)))
book_only_ali = {m: round(ledger_ali_exp[m]-matched_ali[m],2) for m in months}  # 账本[支付宝]有, 支付宝无
ali_only     = {m: round(ali_exp[m]-matched_ali[m],2) for m in months}          # 支付宝有, 账本[支付宝]无

out = []
w = out.append
w('账本[支付宝]子账户 vs 支付宝CSV 月度消费核对 (区间 %s~%s)' % (D0, D1))
w('='*96)
w('月份    | 支付宝CSV成功消费 | 账本[支付宝]支出 | 其中已匹配 | 账本多(支付宝有账本无) | 支付宝多(有账本无)')
w('-'*96)
for m in months:
    w('%s | %15.2f | %14.2f | %10.2f | %20.2f | %16.2f' % (
        m, ali_exp[m], ledger_ali_exp[m], matched_ali[m], book_only_ali[m], ali_only[m]))
w('-'*96)
ta=sum(ali_exp.values()); tl=sum(ledger_ali_exp.values()); tm=sum(matched_ali.values())
w('合计    | %15.2f | %14.2f | %10.2f | %20.2f | %16.2f' % (
    ta, tl, tm, sum(book_only_ali.values()), sum(ali_only.values())))
w('')
w('校验: 支付宝CSV成功消费 = 已匹配 + 支付宝多(有账本无)  逐月应成立')
ok_all = True
for m in months:
    lhs=round(ali_exp[m],2); rhs=round(matched_ali[m]+ali_only[m],2)
    flag='' if abs(lhs-rhs)<0.01 else '  <-- 不吻合'
    if flag: ok_all=False
    w('  %s: %.2f = %.2f + %.2f%s' % (m, lhs, matched_ali[m], ali_only[m], flag))
w('校验: 账本[支付宝]支出 = 已匹配 + 账本多(支付宝有账本无)  逐月应成立')
for m in months:
    lhs=round(ledger_ali_exp[m],2); rhs=round(matched_ali[m]+book_only_ali[m],2)
    flag='' if abs(lhs-rhs)<0.01 else '  <-- 不吻合'
    if flag: ok_all=False
    w('  %s: %.2f = %.2f + %.2f%s' % (m, lhs, matched_ali[m], book_only_ali[m], flag))
w('')
w('结论: 账本[支付宝]子账户总额 %.2f  vs 支付宝CSV成功消费 %.2f  -> 差 %.2f' % (tl, ta, tl-ta))
w('  (差 = 账本多(支付宝有账本无) %+.2f  + 支付宝多(有账本无) %+.2f)' % (sum(book_only_ali.values()), sum(ali_only.values())))
w('  全部逐月校验通过: %s' % ok_all)
open(os.path.join(BASE,'清单','核对_支付宝子账户.txt'),'w',encoding='utf-8').write('\n'.join(out))
print('\n'.join(out))
