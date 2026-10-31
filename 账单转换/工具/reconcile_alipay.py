# -*- coding: utf-8 -*-
r"""
账本 vs 支付宝交易明细核对
账本: 数据\账本.xlsx (基准文件)
支付宝: 回单\支付宝\回单_支付宝_20251001-20260930.csv (GBK)
匹配: 日期+金额 相同即视为同一笔(时间作优先校验, 一对一消耗)
产出(清单\):
  核对_平台有账本无_支付宝.csv   支付宝有但账本没记 -> 待补录
  核对_账本有平台无_支付宝.csv   账本记了但支付宝查不到 -> 待核实
  核对_时间不一致_支付宝.csv       匹配上但记账时间与支付宝不同
  报告_支付宝核对.txt              汇总
"""
import os, csv, sys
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
ALI = os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv')
D0, D1 = '2025-10-01', '2026-09-30'

def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None

def norm_date_ali(dt):
    # '2026/9/30 11:50' -> ('2026-09-30', '11:50')
    d, _, t = dt.partition(' ')
    y, m, dd = d.split('/')
    return '%04d-%02d-%02d' % (int(y), int(m), int(dd)), t.strip()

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

# ---------- 2. 读支付宝 ----------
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
    ali.append({'d': d, 't': t, 'cat': r[1].strip(), 'peer': r[2].strip(),
                'desc': r[4].strip(), 'io': r[5].strip(), 'a': a,
                'pay': r[7].strip(), 'status': r[8].strip(), 'order': r[9].strip()})

OK_STATUS = {'交易成功', '支付成功'}
# 补录候选: 只有成功交易才算"花了钱没记账"
ali_io = [r for r in ali if r['io'] in ('支出', '收入') and r['status'] in OK_STATUS]
# 匹配池: 含交易关闭(当时没付成,走了其他渠道,但流水里有这笔)和退款成功(对应账本退款)
ali_match_pool = [r for r in ali if r['io'] in ('支出', '收入')]
print('账本 %d 条; 支付宝支出/收入(成功) %d 条, 匹配池(含关闭/退款) %d 条' % (
    len(books), len(ali_io), len(ali_match_pool)))

# ---------- 3. 匹配(日期+金额, 时间优先, 一对一) ----------
NON_ALI = {'微信钱包', '现金'}   # 微信/现金 不是支付宝平台的钱, 不参与支付宝匹配
book_idx = defaultdict(list)
for b in books:
    if b['acc'] in NON_ALI:     # 排除微信/现金, 避免与支付宝记录假匹配
        continue
    book_idx[(b['d'], b['a'])].append(b)

matched_pairs = []       # (ali, book)
ali_unmatched = []       # 支付宝有账本无(仅成功交易)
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
# 账本有支付宝无: 只查可能走支付宝的账户(排除微信/现金)
book_unmatched = [b for b in books
                  if id(b) not in matched_books and b['acc'] not in NON_ALI]
book_unmatched_nonali = [b for b in books
                         if id(b) not in matched_books and b['acc'] in NON_ALI]

# 时间不一致
time_diff = [(r, b) for r, b in matched_pairs if r['t'] != b['t']]

# 分类对照(匹配上的对)
def ali_cat_group(c):
    m = {'餐饮美食': '餐饮美食', '日用百货': '日常购物', '家居家装': '日常购物/住房物业',
         '数码电器': '日常购物-电子数码', '服饰装扮': '日常购物-服饰鞋包',
         '充值缴费': '固定支出', '酒店旅游': '娱乐休闲-旅游度假', '美容美发': '固定支出/个人护理',
         '爱车养车': '出行交通', '文化休闲': '娱乐休闲', '信用借还': '其他杂项',
         '退款': '退款', '商业服务': '工作办公', '投资理财': '投资', '母婴亲子': '日常购物',
         '运动户外': '娱乐休闲', '宠物生活': '其他杂项', '医疗健康': '医疗教育'}
    return m.get(c, c)
cat_diff = []
for r, b in matched_pairs:
    g = ali_cat_group(r['cat'])
    if g not in str(b['c']):
        cat_diff.append((r, b))

# ---------- 3.5 二轮模糊匹配: 同日期 + 商户文本相似(金额可能因立减/红包不同) ----------
def lcs_len(a, b):
    """最长公共子串长度(简易实现, 够用)"""
    if not a or not b:
        return 0
    best = 0
    for i in range(len(a)):
        for j in range(len(b)):
            k = 0
            while i + k < len(a) and j + k < len(b) and a[i + k] == b[j + k]:
                k += 1
            if k > best:
                best = k
                if best >= 6:
                    return best
    return best

fuzzy_pairs = []          # (ali, book, 相似度)
used_f = set()
for r in ali_unmatched:
    if id(r) in used_f:
        continue
    best, best_score = None, 0
    for b in book_unmatched:
        if id(b) in used_f or b['d'] != r['d'] or b['io'] == '退款':
            continue
        score = lcs_len(r['peer'] + r['desc'], b['n'])
        if score > best_score:
            best, best_score = b, score
    if best is not None and best_score >= 4:
        used_f.add(id(r))
        used_f.add(id(best))
        fuzzy_pairs.append((r, best, best_score))

ali_unmatched2 = [r for r in ali_unmatched if id(r) not in used_f]
book_unmatched2 = [b for b in book_unmatched if id(b) not in used_f]

# ---------- 4. 汇总 ----------
zero_n = sum(1 for r in ali_unmatched2 if r['a'] == 0)
tiny_n = sum(1 for r in ali_unmatched2 if 0 < r['a'] < 1)
real_miss = [r for r in ali_unmatched2 if r['a'] >= 1]
closed_matched = sum(1 for r, _ in matched_pairs if r['status'] not in OK_STATUS)
refund_matched = sum(1 for r, _ in matched_pairs if r['status'] == '退款成功')
out = []
w = out.append
w('账本 vs 支付宝核对报告')
w('核对区间: %s ~ %s (支付宝回单范围)' % (D0, D1))
w('基准账本: 数据\\账本.xlsx')
w('=' * 72)
w('')
w('一、总量')
w('-' * 72)
w('  账本记录(区间内)        %d 条 (支出%d 收入%d 退款%d)' % (
    len(books), sum(1 for b in books if b['io'] == '支出'),
    sum(1 for b in books if b['io'] == '收入'), sum(1 for b in books if b['io'] == '退款')))
w('  支付宝支出/收入(成功)    %d 笔, 金额 %.2f 元' % (
    len(ali_io), sum(r['a'] for r in ali_io)))
w('  支付宝不计收支(余额宝等) %d 笔, 不参与核对' % sum(1 for r in ali if r['io'] == '不计收支'))
w('')
w('二、匹配结果')
w('-' * 72)
w('  成功匹配(日期+金额)      %d 笔' % len(matched_pairs))
w('    其中时间也一致         %d 笔' % (len(matched_pairs) - len(time_diff)))
w('    时间不一致             %d 笔(记账未记精确时间, 见 核对_时间不一致_支付宝.csv)' % len(time_diff))
w('    含支付宝交易关闭       %d 笔(当时没付成走了其他渠道, 流水里有这笔)' % closed_matched)
w('    含支付宝退款成功       %d 笔(与账本退款记录对应)' % refund_matched)
w('  二轮模糊匹配(同日+商户相似, 金额因立减/红包不同) %d 对 -> 核对_金额不符疑似同笔.csv' % len(fuzzy_pairs))
w('')
w('三、待补录(支付宝花了钱、账本没记)')
w('-' * 72)
w('  精确匹配后剩余 %d 笔, 经模糊匹配再排除 %d 笔(金额不符的疑似同笔)' % (
    len(ali_unmatched), len(ali_unmatched) - len(ali_unmatched2)))
w('  最终剩余 %d 笔 = 0元单 %d 笔(0元购, 无需记账) + 1元以下 %d 笔 + 1元以上 %d 笔' % (
    len(ali_unmatched2), zero_n, tiny_n, len(real_miss)))
w('  >>> 真正需要补录: %d 笔, 合计 %.2f 元 (见 核对_平台有账本无_支付宝.csv)' % (
    len(real_miss), sum(r['a'] for r in real_miss)))
w('  漏记集中在: 2026-09-14~09-30 个体张金贝食堂多日 9.5/8.5/6.5 元等(下半月整段未记账),')
w('  以及 2026-07-29 电信话费200元、2026-09-04 会员收入41元、外卖/零食若干')
w('')
w('四、账本有、支付宝查不到(待核实)')
w('-' * 72)
w('  剩余 %d 条 -> 核对_账本有平台无_支付宝.csv' % len(book_unmatched2))
w('  已排除微信钱包/现金账户 %d 条(不走支付宝)' % len(book_unmatched_nonali))
w('  主要构成:')
w('    - 退款记录 %d 条(支付宝退款时间与记账时间常差数周, 如耳机12-11退/1-17记)' % (
        sum(1 for b in book_unmatched2 if b['io'] == '退款')))
w('    - 大额订单在支付宝为"交易关闭"(如1709.1/1249/347元, 当时没付成改走其他渠道)')
w('    - 银行代扣(医保800/400元)、微信支付(549.03元备注"微信")')
w('    - 少量其他渠道消费')
w('')
w('五、分类对照(参考)')
w('-' * 72)
w('  匹配上的 %d 笔中, 账本分类与支付宝分类归属不一致 %d 笔' % (
    len(matched_pairs), len(cat_diff)))
w('  (支付宝自有分类体系与App不同, 仅作参考, 见 核对_分类差异.csv)')
w('')
w('六、说明')
w('-' * 72)
w('  - 匹配键为 日期+金额; 同一(日期,金额)有多笔时按时间优先配对, 一对一消耗')
w('  - 补录候选只含交易成功/支付成功; 匹配池含交易关闭与退款成功(消除假性差异)')
w('  - 支付宝"不计收支"(余额宝/理财转入转出)不参与核对')

# ---------- 5. 落盘 ----------
def dump(fn, header, rows):
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)

dump('核对_平台有账本无_支付宝.csv',
     ['日期', '时间', '金额', '支付宝分类', '交易对方', '商品说明', '收/付款方式', '交易状态', '交易订单号'],
     [[r['d'], r['t'], r['a'], r['cat'], r['peer'], r['desc'][:50], r['pay'], r['status'], r['order'][:30]]
      for r in sorted(ali_unmatched2, key=lambda x: (x['d'], x['t']))])
dump('核对_账本有平台无_支付宝.csv',
     ['日期', '时间', '金额', '账本分类', '账本子分类', '账户', '收支', '备注', 'source_uid'],
     [[b['d'], b['t'], b['a'], b['c'], b['s'] or '', b['acc'], b['io'], b['n'][:50], b['u']]
      for b in sorted(book_unmatched2, key=lambda x: (x['d'], x['t']))])
dump('核对_金额不符疑似同笔.csv',
     ['日期', '支付宝时间', '支付宝金额', '支付宝对方', '商品说明', '账本时间', '账本金额',
      '账本分类', '账本备注', '差额', '文本相似度'],
     [[r['d'], r['t'], r['a'], r['peer'], r['desc'][:40], b['t'], b['a'], b['c'], b['n'][:40],
       round(r['a'] - b['a'], 2), sc]
      for r, b, sc in sorted(fuzzy_pairs, key=lambda x: x[0]['d'])])
dump('核对_已匹配_支付宝.csv',
     ['账本uid', '账本日期', '账本时间', '账本金额', '账本分类', '账本备注',
      '支付宝日期', '支付宝时间', '支付宝金额', '支付宝对方', '支付宝商品说明', '支付宝状态'],
     [[b['u'], b['d'], b['t'], b['a'], b['c'], b['n'][:60],
       r['d'], r['t'], r['a'], r['peer'], r['desc'][:60], r['status']]
      for r, b in sorted(matched_pairs, key=lambda x: x[1]['d'])])
dump('核对_时间不一致_支付宝.csv',
     ['日期', '支付宝时间', '账本时间', '金额', '支付宝对方', '账本备注', '账本分类'],
     [[r['d'], r['t'], b['t'], r['a'], r['peer'], b['n'][:40], b['c']]
      for r, b in sorted(time_diff, key=lambda x: x[0]['d'])])
dump('核对_分类差异.csv',
     ['日期', '金额', '支付宝分类', '账本分类', '账本子分类', '交易对方', '账本备注'],
     [[r['d'], r['a'], r['cat'], b['c'], b['s'] or '', r['peer'], b['n'][:40]]
      for r, b in sorted(cat_diff, key=lambda x: x[0]['d'])])

open(os.path.join(LIST, '报告_支付宝核对.txt'), 'w', encoding='utf-8').write('\n'.join(out))
print('核对完成: 匹配%d(含关闭/退款), 模糊配对%d, 支付宝多%d, 账本多%d, 时间不符%d, 分类差异%d' % (
    len(matched_pairs), len(fuzzy_pairs), len(ali_unmatched2), len(book_unmatched2),
    len(time_diff), len(cat_diff)))
