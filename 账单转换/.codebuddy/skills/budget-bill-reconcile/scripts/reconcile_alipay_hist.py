# -*- coding: utf-8 -*-
r"""账本 vs 支付宝历史回单核对(只读, 不写账本)  —— 区间 2024-07-01 ~ 2025-09-30

背景: 账本只覆盖 2024-07-01 起; 主核对脚本 reconcile_alipay.py 覆盖 2025-10-01~2026-09-30。
      本脚本处理用户 2026-10-17 提供的两份历史回单:
        回单\支付宝\回单_支付宝_20231001-20240930.csv
        回单\支付宝\回单_支付宝_20241001-20250930.csv   (GBK, 时间为 ISO 'YYYY-MM-DD HH:MM:SS')
      其中 2023-10-01~2024-06-30 账本无覆盖 -> 单独统计, 不参与补录判定。

匹配: 日期+金额 (时间优先, 一对一贪心消耗), 与 reconcile_alipay.py 同口径; 微信/现金账户不参与支付宝匹配。
缺口判定: 跨**全账户**按「日期+秒级时间+同额」查账本 -> 命中=重复(跳过); 否则=真漏记(补录)。

产出(清单\):
  核对_平台有账本无_支付宝_20240701-20250930.csv
  核对_账本有平台无_支付宝_20240701-20250930.csv
  核对_已匹配_支付宝_20240701-20250930.csv
  核对_时间不一致_支付宝_20240701-20250930.csv
  核对_金额不符疑似同笔_20240701-20250930.csv
  核对_分类差异_20240701-20250930.csv
  核对_缺口判定_支付宝_20240701-20250930.csv
  报告_支付宝核对_20240701-20250930.txt
"""
import os, csv, sys
from collections import Counter, defaultdict
from datetime import datetime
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
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
BILLS = [os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20231001-20240930.csv'),
         os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20241001-20250930.csv')]
D0, D1 = '2024-07-01', '2025-09-30'
SUF = '_20240701-20250930'
OK_STATUS = {'交易成功', '支付成功', '充值成功', '代付成功', '等待确认收货'}
NON_ALI = {'微信钱包', '现金'}          # 不是支付宝平台的钱, 不参与支付宝匹配
GENERIC = ('招商银行', '建设银行', '工商银行', '微信', '现金', '收钱码', '转账', '支付宝',
           '花呗', '余额宝', '抖音', '信用卡', '零钱', '农信', '农业银行', '网商银行', '退款')


def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None


def parse_dt(s):
    """回单时间 -> (date, time)。历史回单为 '2024-09-30 12:04:56'; 旧回单为 '2026/9/30 11:50'。"""
    s = s.strip()
    dpart, _, tpart = s.partition(' ')
    if '/' in dpart:
        y, m, dd = dpart.split('/')
        d = '%04d-%02d-%02d' % (int(y), int(m), int(dd))
    else:
        d = dpart
    return d, tpart.strip()


def mm(t):
    """账本时间只有 'HH:MM'(5位, 无秒); 支付宝回单 'HH:MM:SS'。取分精度做同刻判定。"""
    return str(t or '').rstrip('Z')[:5]


NEUTRAL_CATS = {'转账红包', '信用借还', '账户存取'}
NEUTRAL_KW = ('还款', '提现', '转账', '零钱通', '笔笔攒', '余额宝-转', '信用卡还款')


def is_neutral(r):
    """转账/还款/提现/钱包充值等中性交易 —— 不算消费, 不补录(见 skill 硬性规则)。"""
    if r['cat'] in NEUTRAL_CATS:
        return True
    t = r['peer'] + ' ' + r['desc']
    return any(k in t for k in NEUTRAL_KW)


def lcs_len(a, b, cap=6):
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
                if best >= cap:
                    return best
    return best


def compat(note, peer, desc):
    note = note or ''
    for kw in (peer, desc):
        kw = (kw or '').strip()
        if len(kw) >= 2 and kw in note:
            return 'same'
    if lcs_len(peer + desc, note) >= 4:
        return 'same'
    if any(g in note for g in GENERIC):
        return 'weak'
    return 'no'


# ---------- 1. 读账本 ----------
_rows = fastbook.read_sheet(BOOK, 'Records',
                            keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in _rows[0]]
ix = {k: h.index(v) for k, v in
      {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类', 'acc': '账户',
       'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}


def _g(row, i):
    return row[i] if i < len(row) else None


books_all = []      # 全账户
for row in _rows[1:]:
    if not row or _g(row, ix['d']) is None:
        continue
    books_all.append({'d': str(_g(row, ix['d'])), 't': str(_g(row, ix['t']) or ''),
                      'a': amt(_g(row, ix['a'])), 'c': str(_g(row, ix['c']) or ''),
                      's': str(_g(row, ix['s']) or ''), 'acc': str(_g(row, ix['acc']) or ''),
                      'io': str(_g(row, ix['io']) or ''), 'n': str(_g(row, ix['n']) or ''),
                      'u': _g(row, ix['u'])})
books = [b for b in books_all if D0 <= b['d'] <= D1]
all_dates = sorted(b['d'] for b in books_all)

# ---------- 2. 读支付宝历史回单 ----------
ali, ali_pre = [], []
n_raw = 0
for p in BILLS:
    with open(p, encoding='gbk', newline='') as f:
        rows = list(csv.reader(f))
    hi = next(i for i, r in enumerate(rows) if r and r[0] == '交易时间')
    for r in rows[hi + 1:]:
        if len(r) < 10 or not r[0].strip():
            continue
        d, t = parse_dt(r[0])
        a = amt(r[6])
        if a is None:
            continue
        if not (D0 <= d <= D1):
            if r[5].strip() in ('支出', '收入') and r[8].strip() in OK_STATUS:
                ali_pre.append({'d': d, 't': t, 'a': a, 'cat': r[1].strip(), 'peer': r[2].strip(),
                                'desc': r[4].strip(), 'io': r[5].strip(), 'pay': r[7].strip(),
                                'status': r[8].strip()})
            continue
        n_raw += 1
        ali.append({'d': d, 't': t, 'cat': r[1].strip(), 'peer': r[2].strip(),
                    'desc': r[4].strip(), 'io': r[5].strip(), 'a': a,
                    'pay': r[7].strip(), 'status': r[8].strip(), 'order': r[9].strip()})

ali_io = [r for r in ali if r['io'] in ('支出', '收入') and r['status'] in OK_STATUS]
ali_pool = [r for r in ali if r['io'] in ('支出', '收入')]
print('账本(全) %d 条, 区间内 %d 条; 支付宝区间内 %d 笔(在核对池 %d), 区间外成功 %d 笔' % (
    len(books_all), len(books), n_raw, len(ali_pool), len(ali_pre)))
print('账本覆盖 %s ~ %s' % (all_dates[0], all_dates[-1]))

# ---------- 3. 匹配(日期+金额, 时间优先, 一对一) ----------
book_idx = defaultdict(list)
for b in books:
    if b['acc'] in NON_ALI:
        continue
    book_idx[(b['d'], b['a'])].append(b)

matched_pairs, ali_unmatched, used = [], [], set()
for r in ali_pool:
    cands = [b for b in book_idx.get((r['d'], r['a']), []) if id(b) not in used]
    if not cands:
        if r['status'] in OK_STATUS:
            ali_unmatched.append(r)
        continue
    exact = [b for b in cands if mm(b['t']) == mm(r['t'])]
    pick = exact[0] if exact else cands[0]
    used.add(id(pick))
    matched_pairs.append((r, pick))

matched_books = {id(b) for _, b in matched_pairs}
book_unmatched = [b for b in books if id(b) not in matched_books and b['acc'] not in NON_ALI]
book_unmatched_nonali = [b for b in books if id(b) not in matched_books and b['acc'] in NON_ALI]

time_diff = [(r, b) for r, b in matched_pairs if mm(r['t']) != mm(b['t'])]

# 二轮模糊匹配(同日 + 商户文本相似, 金额因立减/红包不同)
fuzzy_pairs, used_f = [], set()
for r in ali_unmatched:
    if id(r) in used_f:
        continue
    best, best_score = None, 0
    for b in book_unmatched:
        if id(b) in used_f or b['d'] != r['d'] or b['io'] == '退款':
            continue
        sc = lcs_len(r['peer'] + r['desc'], b['n'])
        if sc > best_score:
            best, best_score = b, sc
    if best is not None and best_score >= 4:
        used_f.add(id(r))
        used_f.add(id(best))
        fuzzy_pairs.append((r, best, best_score))
ali_unmatched2 = [r for r in ali_unmatched if id(r) not in used_f]
book_unmatched2 = [b for b in book_unmatched if id(b) not in used_f]

# ---------- 3.5 缺口判定: 跨全账户「日期+秒级时间+同额」 ----------
rank = {'same': 2, 'weak': 1, 'no': 0}
gap_rows, verdict_cnt = [], Counter()
skipped = set()          # id(r): 判定为重复 / 0元, 不补录
for r in ali_unmatched2:
    same = [b for b in books_all if b['a'] == r['a'] and b['d'] == r['d'] and mm(b['t']) == mm(r['t'])]
    if r['a'] == 0:
        verdict = '零元购->补录(仅留痕)'   # 用户口径: 0元购也要入账(金额0, 仅留痕)
    elif same:
        verdict = '重复->跳过'
        skipped.add(id(r))
    elif is_neutral(r):
        verdict = '中性交易(转账/还款)->不补录'
        skipped.add(id(r))
    else:
        verdict = '真漏记->补录'
    verdict_cnt[verdict] += 1
    ctx = [b for b in books_all if abs((b['a'] or 0) - r['a']) < 0.005
           and abs((datetime.strptime(b['d'], '%Y-%m-%d') - datetime.strptime(r['d'], '%Y-%m-%d')).days) <= 3]
    ctx.sort(key=lambda b: -rank[compat(b['n'], r['peer'], r['desc'])])
    row_head = [r['d'], r['t'], r['a'], r['peer'], r['desc'][:40], r['pay'], r['status'],
                r['order'][:30], verdict]
    if ctx:
        for b in ctx:
            gap_rows.append(row_head + [compat(b['n'], r['peer'], r['desc']), b['d'], b['t'], b['a'],
                                        b['acc'], b['c'], b['s'], b['n'][:40], b['u']])
    else:
        gap_rows.append(row_head + ['', '', '', '', '', '', '', '', ''])

# ---------- 4. 分类对照(参考) ----------
def ali_cat_group(c):
    m = {'餐饮美食': '餐饮美食', '日用百货': '日常购物', '家居家装': '日常购物/住房物业',
         '数码电器': '日常购物-电子数码', '服饰装扮': '日常购物-服饰鞋包',
         '充值缴费': '固定支出', '酒店旅游': '娱乐休闲-旅游度假', '美容美发': '固定支出/个人护理',
         '爱车养车': '出行交通', '文化休闲': '娱乐休闲', '信用借还': '其他杂项',
         '退款': '退款', '商业服务': '工作办公', '投资理财': '投资', '母婴亲子': '日常购物',
         '运动户外': '娱乐休闲', '宠物生活': '其他杂项', '医疗健康': '医疗教育'}
    return m.get(c, c)


cat_diff = [(r, b) for r, b in matched_pairs if ali_cat_group(r['cat']) not in str(b['c'])]

# ---------- 5. 汇总 ----------
to_add = [r for r in ali_unmatched2 if id(r) not in skipped]
zero_n = sum(1 for r in to_add if r['a'] == 0)
tiny_n = sum(1 for r in to_add if 0 < r['a'] < 1)
real_miss = [r for r in to_add if r['a'] >= 1]
neutral = [r for r in ali_unmatched2 if is_neutral(r) and id(r) in skipped
           and r['a'] > 0 and not [b for b in books_all
                                   if b['a'] == r['a'] and b['d'] == r['d'] and mm(b['t']) == mm(r['t'])]]
closed_matched = sum(1 for r, _ in matched_pairs if r['status'] not in OK_STATUS)
acc_counter = Counter(b['acc'] for b in books)
pre_sum = sum(r['a'] for r in ali_pre if r['io'] == '支出')

out = []
w = out.append
w('账本 vs 支付宝(历史回单)核对报告')
w('核对区间: %s ~ %s   账本: 数据\\账本.xlsx (覆盖 %s ~ %s)' % (D0, D1, all_dates[0], all_dates[-1]))
w('回单: ' + ', '.join(os.path.basename(p) for p in BILLS))
w('=' * 72)
w('')
w('一、总量')
w('-' * 72)
w('  账本记录(区间内)        %d 条 (支出 %d / 收入 %d / 退款 %d)' % (
    len(books), sum(1 for b in books if b['io'] == '支出'),
    sum(1 for b in books if b['io'] == '收入'), sum(1 for b in books if b['io'] == '退款')))
w('  支付宝支出/收入(成功)    %d 笔, 合计 %.2f 元' % (len(ali_io), sum(r['a'] for r in ali_io)))
w('  支付宝不计收支(余额宝等) %d 笔, 不参与核对' % sum(1 for r in ali if r['io'] == '不计收支'))
w('  账本账户分布: %s' % dict(acc_counter.most_common()))
w('')
w('二、匹配结果')
w('-' * 72)
w('  成功匹配(日期+金额)      %d 笔; 其中时间一致 %d, 时间不一致 %d' % (
    len(matched_pairs), len(matched_pairs) - len(time_diff), len(time_diff)))
w('    含支付宝交易关闭       %d 笔' % closed_matched)
w('  二轮模糊匹配(同日+商户相似, 金额因立减/红包不同) %d 对' % len(fuzzy_pairs))
w('')
w('三、缺口判定(支付宝有, 账本无)')
w('-' * 72)
w('  精确匹配后剩余 %d 笔; 模糊匹配排除 %d 笔; 最终 %d 笔' % (
    len(ali_unmatched), len(ali_unmatched) - len(ali_unmatched2), len(ali_unmatched2)))
w('  判定分布: %s' % dict(verdict_cnt))
w('  >>> 需补录 %d 笔, 合计 %.2f 元 (0元单 %d + 1元以下 %d + 1元及以上 %d)' % (
    len(to_add), sum(r['a'] for r in to_add), zero_n, tiny_n, len(real_miss)))
w('  >>> 中性交易(转账/还款/提现/钱包充值)不补录 %d 笔, 合计 %.2f 元 -> 见 待办_转账类_支付宝%s.csv' % (
    len(neutral), sum(r['a'] for r in neutral), SUF))
w('  需补录明细按分类: %s' % dict(Counter(r['cat'] for r in to_add).most_common()))
w('  需补录明细按账户(由收/付款方式推导): %s' % dict(Counter(r['pay'] for r in to_add).most_common(8)))
w('')
w('四、账本有、支付宝查不到(待核实)')
w('-' * 72)
w('  剩余 %d 条 (已排除微信钱包/现金 %d 条, 不走支付宝)' % (len(book_unmatched2), len(book_unmatched_nonali)))
w('  构成: 退款 %d 条, 其余 %d 条' % (
    sum(1 for b in book_unmatched2 if b['io'] == '退款'), sum(1 for b in book_unmatched2 if b['io'] != '退款')))
for k, v in Counter(b['acc'] for b in book_unmatched2).most_common(8):
    w('    %-10s %d' % (k or '(空)', v))
w('')
w('五、分类对照(参考): 匹配上的 %d 笔中分类归属不一致 %d 笔' % (len(matched_pairs), len(cat_diff)))
w('')
w('六、区间外(账本无覆盖 %s 之前) 支付宝成功支出/收入' % D0)
w('-' * 72)
w('  共 %d 笔, 支出合计 %.2f 元 —— 账本在 %s 之前无任何记录, 本脚本不做补录判定' % (
    len(ali_pre), pre_sum, all_dates[0]))
for k, v in sorted(Counter(r['d'][:7] for r in ali_pre).items()):
    s = sum(x['a'] for x in ali_pre if x['d'][:7] == k and x['io'] == '支出')
    n = sum(1 for x in ali_pre if x['d'][:7] == k and x['io'] == '支出')
    w('    %s  支出 %3d 笔  %.2f 元' % (k, n, s))


def dump(fn, header, rows):
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        cw = csv.writer(f)
        cw.writerow(header)
        cw.writerows(rows)


dump('核对_平台有账本无_支付宝' + SUF + '.csv',
     ['日期', '时间', '金额', '收支', '支付宝分类', '交易对方', '商品说明', '收/付款方式', '交易状态', '交易订单号'],
     [[r['d'], r['t'], r['a'], r['io'], r['cat'], r['peer'], r['desc'][:50], r['pay'], r['status'], r['order'][:30]]
      for r in sorted(to_add, key=lambda x: (x['d'], x['t']))])
dump('待办_转账类_支付宝' + SUF + '.csv',
     ['日期', '时间', '金额', '收支', '支付宝分类', '交易对方', '商品说明', '收/付款方式', '交易状态', '交易订单号'],
     [[r['d'], r['t'], r['a'], r['io'], r['cat'], r['peer'], r['desc'][:50], r['pay'], r['status'], r['order'][:30]]
      for r in sorted(neutral, key=lambda x: (x['d'], x['t']))])
dump('核对_平台有账本无_重复跳过_支付宝' + SUF + '.csv',
     ['日期', '时间', '金额', '支付宝分类', '交易对方', '商品说明', '收/付款方式', '交易状态', '交易订单号', '判定'],
     [[r['d'], r['t'], r['a'], r['cat'], r['peer'], r['desc'][:50], r['pay'], r['status'],
       r['order'][:30], '重复(同日同刻同额)->跳过'] for r in sorted(
         [x for x in ali_unmatched2 if id(x) in skipped and x['a'] > 0 and not is_neutral(x)],
         key=lambda x: (x['d'], x['t']))])
dump('核对_账本有平台无_支付宝' + SUF + '.csv',
     ['日期', '时间', '金额', '账本分类', '账本子分类', '账户', '收支', '备注', 'source_uid'],
     [[b['d'], b['t'], b['a'], b['c'], b['s'], b['acc'], b['io'], b['n'][:50], b['u']]
      for b in sorted(book_unmatched2, key=lambda x: (x['d'], x['t']))])
dump('核对_已匹配_支付宝' + SUF + '.csv',
     ['账本uid', '账本日期', '账本时间', '账本金额', '账本分类', '账本备注',
      '支付宝日期', '支付宝时间', '支付宝金额', '支付宝对方', '支付宝商品说明', '支付宝状态'],
     [[b['u'], b['d'], b['t'], b['a'], b['c'], b['n'][:60],
       r['d'], r['t'], r['a'], r['peer'], r['desc'][:60], r['status']]
      for r, b in sorted(matched_pairs, key=lambda x: x[1]['d'])])
dump('核对_时间不一致_支付宝' + SUF + '.csv',
     ['日期', '支付宝时间', '账本时间', '金额', '支付宝对方', '账本备注', '账本分类', 'uid'],
     [[r['d'], r['t'], b['t'], r['a'], r['peer'], b['n'][:40], b['c'], b['u']]
      for r, b in sorted(time_diff, key=lambda x: x[0]['d'])])
dump('核对_金额不符疑似同笔' + SUF + '.csv',
     ['日期', '支付宝时间', '支付宝金额', '支付宝对方', '商品说明', '账本时间', '账本金额',
      '账本分类', '账本备注', '差额', '文本相似度', 'uid'],
     [[r['d'], r['t'], r['a'], r['peer'], r['desc'][:40], b['t'], b['a'], b['c'], b['n'][:40],
       round(r['a'] - b['a'], 2), sc, b['u']]
      for r, b, sc in sorted(fuzzy_pairs, key=lambda x: x[0]['d'])])
dump('核对_分类差异' + SUF + '.csv',
     ['日期', '金额', '支付宝分类', '账本分类', '账本子分类', '交易对方', '账本备注'],
     [[r['d'], r['a'], r['cat'], b['c'], b['s'], r['peer'], b['n'][:40]]
      for r, b in sorted(cat_diff, key=lambda x: x[0]['d'])])
dump('核对_缺口判定_支付宝' + SUF + '.csv',
     ['平台日期', '平台时间', '金额', '交易对方', '商品说明', '付款方式', '状态', '订单号', '判定',
      '商户相符', '账本日期', '账本时间', '账本金额', '账本账户', '账本分类', '账本子分类', '账本备注', 'uid'],
     gap_rows)
dump('核对_账本无覆盖期_支付宝' + SUF + '.csv',
     ['日期', '时间', '金额', '分类', '交易对方', '商品说明', '收/付款方式', '状态', '收支'],
     [[r['d'], r['t'], r['a'], r['cat'], r['peer'], r['desc'][:50], r['pay'], r['status'], r['io']]
      for r in sorted(ali_pre, key=lambda x: (x['d'], x['t']))])

open(os.path.join(LIST, '报告_支付宝核对' + SUF + '.txt'), 'w', encoding='utf-8').write('\n'.join(out))
print('\n'.join(out))
print('\n核对完成: 匹配 %d, 模糊 %d, 支付宝多 %d(需补录 %d), 账本多 %d, 时间不符 %d, 分类差异 %d' % (
    len(matched_pairs), len(fuzzy_pairs), len(ali_unmatched2), len(to_add),
    len(book_unmatched2), len(time_diff), len(cat_diff)))
