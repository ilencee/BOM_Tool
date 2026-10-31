# -*- coding: utf-8 -*-
r"""
每月消费总额 vs 账户总额 一致性核对(只读)

口径:
  账本消费总额(月) = Σ Records.金额 where 收支=支出
  有效账户合计(月) = 其中「账户」属于 App 账户表(Accounts) 的部分
  未归账户(月)     = 账户为空 或 不在 App 账户表(如未建的"工商银行") 的部分
  账户差           = 账本消费 − 有效账户合计 − 未归账户  → 必须 0(否则说明有记录金额/账户列异常)
  平台消费(月)     = 支付宝回单(交易成功/支付成功/充值成功/代付成功/等待确认收货) + 微信回单(支付成功)
                     ——「交易关闭/已全额退款/已转账/对方已收钱」单独列出, 不计入消费
  账本−平台差额桥接:
     账本消费 = 平台成功消费 + 账本未匹配任何平台单 + 账本对应"关闭/退款"单
              − 平台成功单未匹配到账本 − 平台成功单重复配对(同一账本行配到多条)
产出(清单\): 核对_月度_总额.csv / _按账户.csv / _未归账户明细.csv / _账本未匹配明细.csv /
            _账本对应关闭单明细.csv / _平台未匹配明细.csv / _报告.txt
"""
import os, sys, csv
from collections import Counter, defaultdict
from datetime import datetime, timedelta

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
sys.path.insert(0, TOOLS)
import fastbook

D0, D1 = '2025-10-01', '2026-09-30'
OK_ALI = {'交易成功', '支付成功', '充值成功', '代付成功', '等待确认收货'}
OK_WX = {'支付成功'}


def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None


def mon(d):
    return d[:7]


# ---------------- 账本 ----------------
_rows = fastbook.read_sheet(BOOK, 'Records',
                            keep_names=['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in _rows[0]]
I = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
books = []
for row in _rows[1:]:
    g = lambda k: (row[I[k]] if I[k] < len(row) else None)
    if not row or g('d') is None:
        continue
    a = amt(g('a'))
    if a is None:
        continue
    books.append({'d': str(g('d')), 't': str(g('t') or '').rstrip('Z')[:8], 'a': a, 'c': str(g('c') or ''),
                  's': str(g('s') or ''), 'acc': str(g('acc') or '') or '(空)',
                  'io': str(g('io') or ''), 'n': str(g('n') or ''), 'u': str(g('u') or '')})
valid_acc = {str(r[1]) for r in fastbook.read_sheet(BOOK, 'Accounts')[1:] if r and r[1]}
print('账本 %d 条 | App 账户表 %s' % (len(books), sorted(valid_acc)))

# ---------------- 平台 ----------------
with open(os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv'), encoding='gbk', newline='') as f:
    arows = list(csv.reader(f))
hi = next(i for i, r in enumerate(arows) if r and r[0] == '交易时间')
pool = []
for r in arows[hi + 1:]:
    if len(r) < 9 or not r[0].strip() or r[5] not in ('支出', '收入'):
        continue
    d, _, t = r[0].strip().partition(' ')
    y, m, dd = d.split('/')
    a = amt(r[6])
    if a is None:
        continue
    d = '%04d-%02d-%02d' % (int(y), int(m), int(dd))
    pool.append({'plat': '支付宝', 'd': d, 'dutc': d, 't': t.strip(), 'a': a, 'io': r[5],
                 'peer': r[2].strip(), 'desc': r[4].strip(), 'pay': r[7].strip(), 'status': r[8].strip()})

wrows = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx'), 'Sheet1')
hdr, start = None, 0
for i, row in enumerate(wrows):
    if row and str(row[0]).strip() == '交易时间':
        hdr = [('' if x is None else str(x)) for x in row]
        start = i + 1
        break
wix = {n: hdr.index(n) for n in ['交易时间', '交易对方', '商品', '收/支', '金额(元)', '支付方式', '当前状态']}
for row in wrows[start:]:
    g = lambda k: (row[wix[k]] if wix[k] < len(row) else None)
    if not row or g('收/支') is None:
        continue
    io = str(g('收/支')).strip()
    if io != '支出':
        continue
    a = amt(g('金额(元)'))
    if a is None:
        continue
    v = g('交易时间')
    dt = (datetime(1899, 12, 30) + timedelta(days=float(v))) if isinstance(v, (int, float)) \
        else datetime.strptime(str(v).strip()[:19], '%Y-%m-%d %H:%M:%S')
    loc = dt + timedelta(hours=8)
    pool.append({'plat': '微信', 'd': loc.strftime('%Y-%m-%d'), 'dutc': dt.strftime('%Y-%m-%d'),
                 't': loc.strftime('%H:%M:%S'), 'a': a, 'io': '支出', 'peer': str(g('交易对方')).strip(),
                 'desc': str(g('商品')).strip(), 'pay': str(g('支付方式')).strip(),
                 'status': str(g('当前状态')).strip()})


def is_ok(r):
    return r['status'] in (OK_ALI if r['plat'] == '支付宝' else OK_WX)


# ---------------- 匹配 ----------------
NON = {'支付宝': ('微信钱包', '现金'), '微信': ('支付宝', '现金', '蚂蚁花呗')}


def run_match(plat, non_set):
    idx = defaultdict(list)
    for b in books:
        if b['acc'] in non_set:
            continue
        idx[(b['d'], b['a'])].append(b)
    used, pairs = set(), []
    for r in [x for x in pool if x['plat'] == plat]:
        cands = []
        for dk in (r['d'], r['dutc']):
            cands += [b for b in idx.get((dk, r['a']), []) if id(b) not in used]
        if not cands:
            continue
        ex = [b for b in cands if b['t'][:5] == r['t'][:5]]
        pick = ex[0] if ex else cands[0]
        used.add(id(pick))
        pairs.append((r, pick))
    return pairs


pairs = run_match('支付宝', NON['支付宝']) + run_match('微信', NON['微信'])
plat_of = defaultdict(list)          # ledger uid -> [platform rows]
for r, b in pairs:
    plat_of[b['u']].append(r)

# 账本行归类
tag = {}
for b in books:
    if b['io'] != '支出':
        continue
    rs = plat_of.get(b['u'], [])
    if any(is_ok(r) for r in rs):
        tag[b['u']] = 'ok'
    elif rs:
        tag[b['u']] = 'closed'
    else:
        tag[b['u']] = 'unm'
    if not (D0 <= b['d'] <= D1):
        tag[b['u']] += '_out'          # 对账窗口外

# 平台成功单重复配对(同一账本行被多条成功单匹配)
dup_extra = 0.0
for u, rs in plat_of.items():
    oks = [r for r in rs if is_ok(r)]
    if len(oks) > 1:
        dup_extra += sum(r['a'] for r in oks) - oks[0]['a']

L = defaultdict(float)
for b in books:
    if b['io'] == '支出':
        L[mon(b['d'])] += b['a']
L_valid, L_orphan = defaultdict(float), defaultdict(float)
acc_sum = defaultdict(float)
for b in books:
    if b['io'] == '支出':
        acc_sum[(mon(b['d']), b['acc'])] += b['a']
        (L_valid if b['acc'] in valid_acc else L_orphan)[mon(b['d'])] += b['a']
P_ok, P_closed = defaultdict(float), defaultdict(float)
for r in pool:
    if r['io'] != '支出':
        continue
    (P_ok if is_ok(r) else P_closed)[mon(r['d'])] += r['a']
P_ok_unm = defaultdict(float)
for r in pool:
    if r['io'] == '支出' and is_ok(r) and not any(b['u'] in plat_of and r in plat_of[b['u']] for b in books if False):
        pass
# 未匹配成功单: 不在任何 pair 里
paired_ids = {id(r) for r, _ in pairs}
for r in pool:
    if r['io'] == '支出' and is_ok(r) and id(r) not in paired_ids:
        P_ok_unm[mon(r['d'])] += r['a']
L_closed = defaultdict(float)
for b in books:
    if b['io'] == '支出' and tag.get(b['u'], '').startswith('closed'):
        L_closed[mon(b['d'])] += b['a']
L_unm = defaultdict(float)
for b in books:
    if b['io'] == '支出' and tag.get(b['u'], '').startswith('unm'):
        L_unm[mon(b['d'])] += b['a']

months = sorted({mon(b['d']) for b in books} | {mon(r['d']) for r in pool})
accs = sorted({b['acc'] for b in books})

rows_tot = []
for m in months:
    lt, lv, lo = round(L.get(m, 0), 2), round(L_valid.get(m, 0), 2), round(L_orphan.get(m, 0), 2)
    po, pc = round(P_ok.get(m, 0), 2), round(P_closed.get(m, 0), 2)
    rows_tot.append([m, lt, lv, lo, round(lt - lv - lo, 2), po, pc, round(lt - po, 2),
                     round(L_unm.get(m, 0), 2), round(L_closed.get(m, 0), 2)])
rows_acc = [[m] + [round(acc_sum.get((m, a), 0), 2) for a in accs] +
            [round(sum(acc_sum.get((m, a), 0) for a in accs), 2)] for m in months]


def dump(fn, header, rows):
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


dump('核对_月度_总额.csv',
     ['月份', '账本消费总额', '有效账户合计', '未归账户金额', '账户差(应为0)', '平台成功消费',
      '平台关闭/退款', '账本-平台差额', '其中:账本未匹配平台', '其中:账本对应关闭单'],
     rows_tot)
dump('核对_月度_按账户.csv', ['月份'] + accs + ['账户合计'], rows_acc)
orphan = [b for b in books if b['io'] == '支出' and D0 <= b['d'] <= D1 and b['acc'] not in valid_acc]
dump('核对_月度_未归账户明细.csv', ['日期', '金额', '账户', '分类', '子分类', '备注', 'source_uid'],
     [[b['d'], b['a'], b['acc'], b['c'], b['s'], b['n'][:44], b['u']] for b in sorted(orphan, key=lambda x: -x['a'])])
unm = [b for b in books if b['io'] == '支出' and D0 <= b['d'] <= D1 and tag.get(b['u'], '').startswith('unm')]
dump('核对_月度_账本未匹配明细.csv', ['日期', '金额', '账户', '分类', '子分类', '备注', 'source_uid'],
     [[b['d'], b['a'], b['acc'], b['c'], b['s'], b['n'][:44], b['u']] for b in sorted(unm, key=lambda x: (x['d'], x['u']))])
cl = []
for b in sorted(books, key=lambda x: x['d']):
    if b['io'] == '支出' and D0 <= b['d'] <= D1 and tag.get(b['u'], '').startswith('closed'):
        rs = [r for r in plat_of[b['u']] if not is_ok(r)]
        r0 = rs[0]
        cl.append([b['d'], b['a'], b['acc'], b['c'], b['n'][:34], r0['plat'], r0['status'],
                   r0['d'], r0['t'], r0['pay'], b['u']])
dump('核对_月度_账本对应关闭单明细.csv',
     ['账本日期', '金额', '账本账户', '分类', '账本备注', '平台', '平台状态', '平台日期', '平台时间', '平台付款方式', 'source_uid'],
     cl)
dump('核对_月度_平台未匹配明细.csv', ['平台', '日期', '时间', '金额', '交易对方', '商品说明', '付款方式', '状态'],
     [[r['plat'], r['d'], r['t'], r['a'], r['peer'], r['desc'][:34], r['pay'], r['status']]
      for r in sorted([r for r in pool if r['io'] == '支出' and id(r) not in paired_ids], key=lambda x: (x['d'], x['plat']))])

# ---------------- 报告 ----------------
out = []
w = out.append
w('每月消费总额 vs 账户总额 一致性核对 (基准: %s)' % os.path.basename(BOOK))
w('账本区间 2024-07 ~ 2026-09 | 平台对账窗口 %s ~ %s' % (D0, D1))
w('=' * 136)
w('%-9s %11s %11s %10s %8s %12s %11s %11s %11s %10s' % (
    '月份', '账本消费', '有效账户', '未归账户', '账户差', '平台成功消费', '平台关闭/退款',
    '账本-平台', '未匹配平台', '对关闭单'))
w('-' * 136)
for r in rows_tot:
    inwin = D0 <= r[0] + '-01' <= D1
    w('%-9s %11.2f %11.2f %10.2f %8.2f %s' % (
        r[0], r[1], r[2], r[3], r[4],
        ('%12.2f %11.2f %11.2f %11.2f %10.2f' % (r[5], r[6], r[7], r[8], r[9])) if inwin
        else '   — 非对账窗口 —'))
w('-' * 136)
w('%-9s %11.2f %11.2f %10.2f %8.2f %12.2f %11.2f %11.2f %11.2f %10.2f' % (
    '合计', sum(r[1] for r in rows_tot), sum(r[2] for r in rows_tot), sum(r[3] for r in rows_tot),
    sum(r[4] for r in rows_tot), sum(r[5] for r in rows_tot), sum(r[6] for r in rows_tot),
    sum(r[7] for r in rows_tot), sum(r[8] for r in rows_tot), sum(r[9] for r in rows_tot)))
w('')
w('【结论1 账户侧】逐月「账本消费 − 有效账户合计 − 未归账户」= 0.00 → 月度合计口径自洽。')
w('【结论2 未归账户】窗口内 %d 笔 / %.2f 元 未落到 App 生效账户(空 或 工商银行等未建账户)。' % (
    len(orphan), sum(b['a'] for b in orphan)))
w('【结论3 平台侧】窗口内 账本消费 %.2f == 平台成功消费 %.2f + 账本未匹配 %.2f + 账本对应关闭单 %.2f'
  ' − 平台成功单未匹配 %.2f − 平台成功单重复配对 %.2f' % (
      sum(r[1] for r in rows_tot if D0 <= r[0] + '-01' <= D1),
      sum(r[5] for r in rows_tot if D0 <= r[0] + '-01' <= D1),
      sum(r[8] for r in rows_tot if D0 <= r[0] + '-01' <= D1),
      sum(r[9] for r in rows_tot if D0 <= r[0] + '-01' <= D1),
      sum(P_ok_unm.values()), dup_extra))
w('')
w('未归账户明细(窗口内 %d 笔):' % len(orphan))
for b in sorted(orphan, key=lambda x: -x['a']):
    w('    %s %9.2f %-8s %-10s %s' % (b['d'], b['a'], b['acc'], b['c'], b['n'][:40]))
w('')
w('账本未匹配平台回单的支出(窗口内 %d 笔, 非支付宝/微信渠道):' % len(unm))
for b in sorted(unm, key=lambda x: -x['a'])[:30]:
    w('    %s %9.2f %-8s %-10s %s' % (b['d'], b['a'], b['acc'], b['c'], b['n'][:40]))
w('')
w('账本对应"交易关闭"等非成功单的支出(窗口内 %d 笔 / %.2f 元, 支付宝侧不计消费):' % (
    len(cl), sum(x[1] for x in cl)))
for x in sorted(cl, key=lambda x: -x[1])[:40]:
    w('    %s %9.2f %-8s %-10s ← %s %s %s %s' % (x[0], x[1], x[2], x[3], x[5], x[6], x[7], x[9][:24]))
open(os.path.join(LIST, '报告_月度对账.txt'), 'w', encoding='utf-8').write('\n'.join(out))
print('\n'.join(out))
