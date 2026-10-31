# -*- coding: utf-8 -*-
r"""
支付宝/微信 平台账目二次核对(只读, 不写账本)

产出(清单\):
  核对_缺口判定.csv      平台有账本无 -> 跨全账户 ±3天同额反查 + 商户相符判定 + 结论
  核对_账户归属.csv      匹配上的对 -> 平台付款方式推导的应有账户 vs 账本账户
  核对_时间不一致_微信_复判.csv 修正版(微信 UTC+8 后再与账本本地时间比)
  核对_分类复判.csv      平台交易(匹配上的)按 analyze_budget 规则表复判 vs 账本分类
  报告_核对汇总.txt          汇总
"""
import os, sys, csv, zipfile
from collections import Counter, defaultdict
from datetime import datetime, timedelta
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook
import analyze_budget as AB

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA = os.path.join(BASE, '数据')
LIST = os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
ALI = os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv')
WX = os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx')
D0, D1 = '2025-10-01', '2026-09-30'
OK_ALI = {'交易成功', '支付成功'}
OK_WX = {'支付成功', '已支付', '付款成功', '成功'}
GENERIC = ('招商银行', '建设银行', '工商银行', '微信', '现金', '收钱码', '转账', '支付宝',
           '花呗', '余额宝', '抖音', '信用卡', '零钱', '农信', '农业银行', '网商银行', '退款')


def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None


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
    """返回 'same' / 'weak' / 'no'"""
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


def expect_account(pay):
    p = pay or ''
    if '花呗' in p:
        return '蚂蚁花呗'
    if '余额宝' in p or '账户余额' in p:
        return '支付宝'
    for bank in ('招商银行', '建设银行', '工商银行', '网商银行', '农业银行', '安徽农信', '农村信用社'):
        if bank in p:
            return bank
    if '零钱' in p:
        return '微信钱包'
    return ''


# ---------------- 1. 账本 ----------------
_rows = fastbook.read_sheet(BOOK, 'Records',
                            keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in _rows[0]]
ix = {k: h.index(v) for k, v in
      {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类', 'acc': '账户',
       'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
books = []
for row in _rows[1:]:
    g = lambda i: (row[i] if i < len(row) else None)
    if not row or g(ix['d']) is None:
        continue
    d = str(g(ix['d']))
    if not (D0 <= d <= D1):
        continue
    books.append({'d': d, 't': str(g(ix['t']) or ''), 'a': amt(g(ix['a'])),
                  'c': str(g(ix['c']) or ''), 's': str(g(ix['s']) or ''),
                  'acc': str(g(ix['acc']) or ''), 'io': str(g(ix['io']) or ''),
                  'n': str(g(ix['n']) or ''), 'u': g(ix['u'])})
acc_counter = Counter(b['acc'] for b in books)

# ---------------- 2. 平台数据 ----------------
with open(ALI, encoding='gbk', newline='') as f:
    arows = list(csv.reader(f))
hi = next(i for i, r in enumerate(arows) if r and r[0] == '交易时间')
ali = []
for r in arows[hi + 1:]:
    if not r or not r[0].strip():
        continue
    dpart, _, tpart = r[0].strip().partition(' ')
    y, m, dd = dpart.split('/')
    d = '%04d-%02d-%02d' % (int(y), int(m), int(dd))
    a = amt(r[6])
    if a is None:
        continue
    ali.append({'plat': '支付宝', 'd': d, 'dutc': d, 't': tpart.strip(), 'tutc': tpart.strip(),
                'a': a, 'cat': r[1].strip(),
                'peer': r[2].strip(), 'desc': r[4].strip(), 'io': r[5].strip(),
                'pay': r[7].strip(), 'status': r[8].strip(), 'order': r[9].strip(),
                'expect': expect_account(r[7])})
ali = [r for r in ali if r['io'] in ('支出', '收入')]

wrows = fastbook.read_sheet(WX, 'Sheet1')
hdr = None
start = 0
for i, row in enumerate(wrows):
    if row and str(row[0]).strip() == '交易时间':
        hdr = [('' if x is None else str(x)) for x in row]
        start = i + 1
        break
wix = {name: hdr.index(name) for name in ['交易时间', '交易类型', '交易对方', '商品', '收/支',
                                          '金额(元)', '支付方式', '当前状态', '交易单号']}
wx = []
for row in wrows[start:]:
    g = lambda i: (row[i] if i < len(row) else None)
    if not row or g(wix['收/支']) is None:
        continue
    io = str(g(wix['收/支'])).strip()
    if io != '支出':
        continue
    a = amt(g(wix['金额(元)']))
    if a is None:
        continue
    v = g(wix['交易时间'])
    if isinstance(v, (int, float)):
        dt = datetime(1899, 12, 30) + timedelta(days=float(v))
    else:
        dt = datetime.strptime(str(v).strip()[:19], '%Y-%m-%d %H:%M:%S')
    loc = dt + timedelta(hours=8)          # 微信回单为 UTC -> 本地
    pay = str(g(wix['支付方式'])).strip()
    wx.append({'plat': '微信', 'd': loc.strftime('%Y-%m-%d'), 'dutc': dt.strftime('%Y-%m-%d'),
               't': loc.strftime('%H:%M:%S'), 'tutc': dt.strftime('%H:%M:%S'),
               'a': a, 'type': str(g(wix['交易类型'])).strip(), 'peer': str(g(wix['交易对方'])).strip(),
               'desc': str(g(wix['商品'])).strip(), 'io': io, 'pay': pay,
               'status': str(g(wix['当前状态'])).strip(), 'order': str(g(wix['交易单号'])).strip(),
               'expect': expect_account(pay)})

# ---------------- 3. 匹配(与 reconcile_* 同口径) ----------------
NON_ALI = {'微信钱包', '现金'}
NON_WX = {'支付宝', '现金', '蚂蚁花呗'}


def match(pool, non_set):
    idx = defaultdict(list)
    for b in books:
        if b['acc'] in non_set:
            continue
        idx[(b['d'], b['a'])].append(b)
    used, pairs, unmatched = set(), [], []
    for r in pool:
        cands = []
        for dk in (r['d'], r.get('dutc')):
            cands += [b for b in idx.get((dk, r['a']), []) if id(b) not in used]
        if not cands:
            if r['status'] in (OK_ALI if r['plat'] == '支付宝' else OK_WX):
                unmatched.append(r)
            continue
        exact = [b for b in cands if b['t'] == r['t']]
        pick = exact[0] if exact else cands[0]
        used.add(id(pick))
        pairs.append((r, pick))
    return pairs, unmatched, {id(b) for _, b in pairs}


ali_pairs, ali_un, ali_mb = match(ali, NON_ALI)
wx_pairs, wx_un, wx_mb = match(wx, NON_WX)

# ---------------- 4. 缺口判定(跨全账户 ±3天 同额) ----------------
def judge(r):
    """用户 2026-10-16 定死的硬规则: 秒级时间相同 + 金额相同 ⇒ 必然重复(跳过);
    时间对不上(哪怕隔几天同额) ⇒ 不是重复 ⇒ 真漏记, 直接补录。不再输出"歧义待人工"。"""
    rank = {'same': 2, 'weak': 1, 'no': 0}
    keys = {(r['d'], r['t'][:8]), (r['dutc'], (r.get('tutc') or r['t'])[:8])}
    same = [b for b in books if b['a'] == r['a'] and (b['d'], b['t'].rstrip('Z')[:8]) in keys]
    ctx = [b for b in books if abs(b['a'] - r['a']) < 0.005
           and abs((datetime.strptime(b['d'], '%Y-%m-%d')
                    - datetime.strptime(r['d'], '%Y-%m-%d')).days) <= 3]
    ctx.sort(key=lambda b: -rank[compat(b['n'], r['peer'], r['desc'])])
    if r['a'] == 0:
        return '零元购->补录(仅留痕)', ctx
    if same:
        return '重复->跳过', ctx
    return '真漏记->补录', ctx


gap_rows = []
for r in ali_un + wx_un:
    verdict, ctx = judge(r)
    if ctx:
        for b in ctx:
            gap_rows.append([r['plat'], r['d'], r['t'], r['a'], r['peer'], r['desc'][:30],
                             r['pay'], r['status'], r['order'][:26], verdict,
                             compat(b['n'], r['peer'], r['desc']),
                             b['d'], b['t'], b['a'], b['acc'], b['c'], b['s'], b['n'][:30], b['u']])
    else:
        gap_rows.append([r['plat'], r['d'], r['t'], r['a'], r['peer'], r['desc'][:30],
                         r['pay'], r['status'], r['order'][:26], verdict, '',
                         '', '', '', '', '', '', '', ''])

# ---------------- 5. 账户归属核对(匹配上的对) ----------------
acc_rows = []
for r, b in ali_pairs + wx_pairs:
    exp = r['expect']
    if r['io'] != '支出':
        continue
    if not exp or exp == b['acc']:
        continue
    acc_rows.append([r['plat'], r['d'], r['t'], r['a'], r['peer'], r['desc'][:30], r['pay'],
                     exp, b['acc'], b['c'], b['s'], b['n'][:40], b['u'],
                     compat(b['n'], r['peer'], r['desc'])])

# ---------------- 6. 时间不一致(修正微信时区) ----------------
t_wx = [[r['d'], r['t'], b['t'], r['a'], r['peer'], b['n'][:40], b['c'], b['u']]
        for r, b in wx_pairs
        if b['t'].rstrip('Z') != r['t'] and b['t'][:5] != r['t'][:5]]
t_ali = [[r['d'], r['t'], b['t'], r['a'], r['peer'], b['n'][:40], b['c'], b['u']]
         for r, b in ali_pairs if b['t'].rstrip('Z') != r['t']]

# ---------------- 7. 分类核对(平台匹配上的对, 用项目规则表复判) ----------------
cat_rows = []
for r, b in ali_pairs + wx_pairs:
    text = b['n'] if b['io'] != '收入' else b['n']
    i = AB.pick_rule(text, b['c'], b['io'])
    if i is None:
        continue
    _, ecat, esub, conf, why, _, _ = AB.R[i]
    if ecat and (ecat != b['c'] or (esub and esub != b['s'])):
        cat_rows.append([r['plat'], b['d'], b['a'], b['c'], b['s'], ecat, esub, conf, why,
                         r['peer'], r['desc'][:24], b['n'][:40], b['u']])

# ---------------- 8. 落盘 ----------------
def dump(fn, header, rows):
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


dump('核对_缺口判定.csv',
     ['平台', '平台日期', '平台时间', '金额', '交易对方', '商品说明', '付款方式', '状态', '订单号',
      '判定', '商户相符', '账本日期', '账本时间', '账本金额', '账本账户', '账本分类', '账本子分类', '账本备注', 'uid'],
     gap_rows)
dump('核对_账户归属.csv',
     ['平台', '日期', '时间', '金额', '交易对方', '商品说明', '平台付款方式', '应有账户', '账本账户',
      '账本分类', '账本子分类', '账本备注', 'uid', '商户相符'],
     acc_rows)
dump('核对_时间不一致_微信_复判.csv', ['日期', '微信本地时间', '账本时间', '金额', '交易对方', '账本备注', '账本分类', 'uid'], t_wx)
dump('核对_时间不一致_支付宝_复判.csv', ['日期', '支付宝时间', '账本时间', '金额', '交易对方', '账本备注', '账本分类', 'uid'], t_ali)
dump('核对_分类复判.csv',
     ['平台', '日期', '金额', '现分类', '现子分类', '建议分类', '建议子分类', '置信度', '依据',
      '平台对方', '平台商品', '账本备注', 'uid'],
     cat_rows)

vc = Counter(x[9] for x in gap_rows)
acc_m = Counter((x[6], x[7], x[8]) for x in acc_rows if x[13] == 'same')
acc_conf = Counter(x[13] for x in acc_rows)
out = []
w = out.append
w('支付宝/微信 平台账目二次核对(只读)')
w('区间 %s ~ %s | 账本 %d 条' % (D0, D1, len(books)))
w('=' * 76)
w('一、账本账户分布(区间内)')
w('-' * 76)
for k, v in acc_counter.most_common():
    w('  %-12s %d' % (k or '(空)', v))
w('')
w('二、平台匹配')
w('-' * 76)
w('  支付宝: 成功支出/收入 %d, 匹配 %d, 缺口 %d, 账户不符 %d' % (
    sum(1 for r in ali if r['status'] in OK_ALI), len(ali_pairs), len(ali_un), 0))
w('  微信  : 成功支出 %d, 匹配 %d, 缺口 %d' % (
    sum(1 for r in wx if r['status'] in OK_WX), len(wx_pairs), len(wx_un)))
w('  缺口判定分布: %s' % dict(vc))
w('')
w('三、缺口明细(见 核对_缺口判定.csv)')
w('-' * 76)
for r in gap_rows:
    if r[10] != 'same' or True:
        pass
seen = set()
for r in gap_rows:
    k = (r[0], r[1], r[2], r[3], r[4])
    if k in seen:
        continue
    seen.add(k)
    w('  [%s] %s %s %8.2f %-14s -> %s' % (r[0], r[1], r[2], r[3], r[4][:14], r[9]))
w('')
w('四、账户归属不符(见 核对_账户归属.csv): %d 笔  商户相符度 %s' % (len(acc_rows), dict(acc_conf)))
w('-' * 76)
for (plat, exp, act), n in acc_m.most_common(30):
    w('  [%s] 应有 %-8s / 账本记 %-8s : %d 笔(商户相符)' % (plat, exp, act, n))
w('')
w('四点五、平台付款方式分布(支出, 区间内)')
w('-' * 76)
pd_ali = Counter(r['expect'] for r in ali if r['io'] == '支出' and r['status'] in OK_ALI)
pd_wx = Counter(r['expect'] for r in wx if r['status'] in OK_WX)
w('  支付宝: %s' % dict(pd_ali))
w('  微信  : %s' % dict(pd_wx))
w('')
w('五、时间不一致: 支付宝 %d 笔, 微信 %d 笔(已按 UTC+8 修正)' % (len(t_ali), len(t_wx)))
w('六、分类核对(规则表复判): %d 笔(见 核对_分类复判.csv)' % len(cat_rows))
open(os.path.join(LIST, '报告_核对汇总.txt'), 'w', encoding='utf-8').write('\n'.join(out))
print('\n'.join(out))
print('\nzip ok:', zipfile.ZipFile(BOOK).testzip() is None)
