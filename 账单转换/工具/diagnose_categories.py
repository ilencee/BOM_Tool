# -*- coding: utf-8 -*-
"""诊断当前一级分类体系的实际使用质量（只读，不改账本）。

输出:
  一级分类 × 支出金额/笔数/占比/在用子类数/覆盖月数
  长尾分类（1 笔、金额极小）
  其他支出 内部构成
  未分类 / 口径不一致（Records 有但 Categories 没有）
"""
import sys, os, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

BOOK = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '数据', '账本.xlsx')

rec = fastbook.read_sheet(BOOK, 'Records')
hdr = rec[0]
I = {n: i for i, n in enumerate(hdr)}


def g(row, name):
    i = I.get(name)
    return None if i is None else row[i]


cats = fastbook.read_sheet(BOOK, 'Categories')
cat_names = {}
for r in cats[1:]:
    if not r or not r[0]:
        continue
    cat_names[r[0]] = r[3]

subs = fastbook.read_sheet(BOOK, 'Subcategories')
sub_of_cat = collections.defaultdict(set)
sub_name = {}
for r in subs[1:]:
    if not r or not r[0]:
        continue
    sub_of_cat[r[1]].add(r[3])
    sub_name[r[0]] = r[3]

# ---- 记录侧统计 ----
# 支出: record_type=expense 且非 transfer；收入: is_income 为真
stat = collections.defaultdict(lambda: {'cnt': 0, 'amt': 0.0, 'in_cnt': 0, 'in_amt': 0.0,
                                        'subs': set(), 'months': collections.Counter(),
                                        'tr_cnt': 0, 'tr_amt': 0.0})
months_all = set()
unknown_cat = collections.Counter()
unknown_sub = collections.Counter()
total_exp = 0.0
total_in = 0.0

for r in rec[1:]:
    if not r or not r[0]:
        continue
    date = (g(r, '日期') or '')[:7]
    months_all.add(date)
    amt = float(g(r, '金额') or 0)
    cid = g(r, 'category_id')
    cname = g(r, 'category_name') or '(空)'
    rtype = (g(r, 'record_type') or '').strip()
    is_inc = g(r, 'is_income')
    is_inc = bool(is_inc) and str(is_inc) not in ('0', 'False', 'false')
    scid = g(r, 'subcategory_id')
    sname = g(r, 'subcategory_name')

    if cid not in cat_names:
        unknown_cat[(cname, rtype)] += 1

    s = stat[cname]
    if rtype == 'transfer':
        s['tr_cnt'] += 1
        s['tr_amt'] += amt
        continue
    if is_inc:
        s['in_cnt'] += 1
        s['in_amt'] += amt
        total_in += amt
    else:
        s['cnt'] += 1
        s['amt'] += amt
        total_exp += amt
    if sname:
        s['subs'].add(sname)
    s['months'][date] += 1

print('=' * 96)
print('当前一级分类: %d 个 | 子分类: %d 个 | 记录 %d 条 | 账期 %s ~ %s (%d 个月)'
      % (len(cat_names), len(sub_name), sum(1 for r in rec[1:] if r and r[0]),
         min(months_all), max(months_all), len(months_all)))
print('支出合计 %.2f | 收入合计 %.2f' % (total_exp, total_in))
print('=' * 96)
print('%-14s %10s %6s %7s %6s %6s %6s %8s %8s' %
      ('一级分类', '支出金额', '占支出', '笔数', '子类', '在用', '覆盖月', '收入金额', '转账金额'))
print('-' * 96)

rows = []
for name, s in stat.items():
    rows.append((s['amt'], name, s))
rows.sort(reverse=True)
for amt, name, s in rows:
    pct = amt / total_exp * 100 if total_exp else 0
    n_sub = len(sub_of_cat.get(next((k for k, v in cat_names.items() if v == name), ''), set()))
    print('%-14s %10.2f %6.1f%% %7d %6d %6d %6d %8.2f %8.2f' %
          (name, amt, pct, s['cnt'], n_sub, len(s['subs']), len(s['months']),
           s['in_amt'], s['tr_amt']))

print('-' * 96)
print('分类表里注册但 0 笔支出的:')
used = {n for _, n, s in rows if s['cnt'] or s['in_cnt'] or s['tr_cnt']}
for cid, nm in cat_names.items():
    if nm not in used:
        print('   ', nm, '(子类 %d)' % len(sub_of_cat.get(cid, set())))

print()
print('长尾（支出 <= 3 笔）:')
for amt, name, s in rows:
    if 0 < s['cnt'] <= 3:
        print('    %-14s %8.2f 元 / %d 笔' % (name, amt, s['cnt']))

print()
print('口径不一致（Records 的 category_id 不在 Categories 中，按名称聚合）:')
for (nm, rt), c in unknown_cat.most_common():
    print('    %-14s type=%-9s %d 条' % (nm, rt, c))
