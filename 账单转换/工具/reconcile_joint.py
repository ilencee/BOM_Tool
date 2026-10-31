# -*- coding: utf-8 -*-
r"""联合核对（只读）: 支付宝 + 微信 + 抖音 回单并入同一池，按「日期+金额+收支」一对一全局匹配。

为什么不用各平台各跑一遍：招行/建行卡同时绑在微信和支付宝上，单看账本「账户」分不出渠道，
各平台独立贪心会出现「同一账本行被两个平台同时认领」，从而掩盖真缺口。

匹配打分(同一 日期+金额+收支 桶内, 全局按分降序一对一占用):
  +50 时间同分   +30 账户与回单付款方式一致   +10 账本账户空/未知   -20 账户不一致
  +20 备注含对方名称
产出(清单\):
  联合核对_回单未匹配.csv   回单有、账本没被认领的(按平台)
  联合核对_账本未匹配.csv   账本有、三平台回单都没有的(云闪付/美团/饿了么/现金等)
  联合核对_匹配明细.csv     逐对匹配(含分数/渠道/账户是否一致)
  报告_联合核对.txt
"""
import os, sys, csv, glob
from collections import Counter, defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
D0, D1 = '2024-07-01', '2026-09-30'

NEUTRAL = ('转账', '红包', '提现', '还款', '充值', '零钱通', '余额宝-转', '信用借还', '账户存取')
WX_OK = {'支付成功', '已支付', '付款成功', '成功', '已存入零钱', '已到账', '对方已收钱',
         '已转账', '朋友已收钱', '已收钱', '充值完成', '已退款'}
ALI_BAD = {'交易关闭', '等待付款', '已关闭', '支付失败', '交易失败'}


def amt(v):
    try:
        return round(float(str(v).replace('¥', '').replace('￥', '').replace(',', '')
                           .replace('元', '').strip()), 2)
    except Exception:
        return None


def cell_dt(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, (int, float)):
        return datetime(1899, 12, 30) + timedelta(days=float(v))
    s = str(v).strip()
    if not s:
        return None
    s = s.replace('/', '-')
    try:
        return datetime.strptime(s[:19], '%Y-%m-%d %H:%M:%S')
    except ValueError:
        try:
            return datetime.strptime(s[:16], '%Y-%m-%d %H:%M')
        except ValueError:
            return None


def expected_acc(pay):
    """回单「收/付款方式」-> 账本应记的资金账户集合(空集=未知, 不限制)"""
    p = (pay or '').strip()
    if not p:
        return set()
    if '&' in p:                       # 组合支付(如 抖音零钱&建行卡)
        return set()
    if '花呗' in p:
        return {'蚂蚁花呗'}
    if '抖音零钱' in p:
        return {'抖音零钱'}
    if '抖音月付' in p:
        return {'抖音月付'}
    if '零钱' in p:
        return {'微信钱包'}
    if '余额宝' in p or p in ('账户余额', '余额'):
        return {'支付宝'}
    for bank in ('招商银行', '建设银行', '工商银行', '农业银行', '网商银行', '邮储银行'):
        if bank in p:
            return {bank}
    return set()


def is_neutral(rec):
    text = rec['type'] + ' ' + rec['peer'] + ' ' + rec['desc']
    return any(k in text for k in NEUTRAL)


# ---------------- 账本 ----------------
rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '分类', '子分类', '账户',
                                       '收支', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类',
                                 's': '子分类', 'acc': '账户', 'io': '收支',
                                 'n': '备注', 'u': 'source_uid'}.items()}


def g(r, k):
    i = ix[k]
    return r[i] if i < len(r) else None


books = []
for r in rows[1:]:
    d = str(g(r, 'd') or '')[:10]
    if not d or not (D0 <= d <= D1):
        continue
    a = amt(g(r, 'a'))
    io_raw = str(g(r, 'io') or '')
    io = '收入' if io_raw == '退款' else io_raw      # 账本「退款」按收入参与匹配
    if a is None or io not in ('支出', '收入'):
        continue
    books.append({'u': str(g(r, 'u') or ''), 'd': d, 't': str(g(r, 't') or '').rstrip('Z'),
                  'a': a, 'io': io, 'io_raw': io_raw, 'acc': str(g(r, 'acc') or '').strip(),
                  'c': str(g(r, 'c') or ''), 's': str(g(r, 's') or ''),
                  'n': str(g(r, 'n') or '')})

# ---------------- 微信 ----------------
plat = []
for fn in sorted(os.listdir(os.path.join(BASE, '回单', '微信'))):
    if not fn.lower().endswith('.xlsx'):
        continue
    wr = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', fn), 'Sheet1', cache=False)
    hi = next((i for i, r in enumerate(wr) if r and str(r[0]).strip() == '交易时间'), None)
    if hi is None:
        continue
    hd = [('' if x is None else str(x)) for x in wr[hi]]
    ixw = {n: hd.index(n) for n in ['交易时间', '交易类型', '交易对方', '商品', '收/支',
                                    '金额(元)', '支付方式', '当前状态', '交易单号'] if n in hd}
    for r in wr[hi + 1:]:
        if not r or ixw['收/支'] >= len(r):
            continue
        io = str(r[ixw['收/支']] or '').strip()
        if io not in ('支出', '收入'):
            continue
        dt, a = cell_dt(r[ixw['交易时间']]), amt(r[ixw['金额(元)']])
        if dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        if not (D0 <= d <= D1) or str(r[ixw['当前状态']] or '').strip() not in WX_OK:
            continue
        plat.append(dict(src='微信', d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                         type=str(r[ixw['交易类型']] or '').strip(),
                         peer=str(r[ixw['交易对方']] or '').strip(),
                         desc=str(r[ixw['商品']] or '').strip(),
                         pay=str(r[ixw['支付方式']] or '').strip(),
                         order=str(r[ixw['交易单号']] or '').strip()))

# ---------------- 支付宝 ----------------
for fn in sorted(glob.glob(os.path.join(BASE, '回单', '支付宝', '*.csv'))):
    raw = list(csv.reader(open(fn, encoding='gbk', newline='')))
    hi = next((i for i, r in enumerate(raw) if r and r[0].strip() == '交易时间'), None)
    if hi is None:
        continue
    for r in raw[hi + 1:]:
        if len(r) < 9 or not r[0].strip():
            continue
        dt, a = cell_dt(r[0]), amt(r[6])
        if dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        if not (D0 <= d <= D1):
            continue
        io = r[5].strip()
        if io not in ('支出', '收入'):
            continue
        status = r[8].strip()
        if status in ALI_BAD:
            continue
        plat.append(dict(src='支付宝', d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                         type=r[1].strip(), peer=r[2].strip(), desc=r[4].strip(),
                         pay=r[7].strip(), order=r[9].strip() if len(r) > 9 else ''))

# ---------------- 抖音 ----------------
for fn in ['回单_抖音_20250101-20250930.csv', '回单_抖音_20251001-20260930.csv']:
    p = os.path.join(LIST, fn)
    if not os.path.exists(p):
        continue
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        dt, a = cell_dt(r.get('交易时间')), amt(r.get('金额（元）'))
        if dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        io = str(r.get('收支') or '').strip()
        if not (D0 <= d <= D1) or io not in ('支出', '收入'):
            continue
        plat.append(dict(src='抖音', d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                         type='抖音订单', peer=str(r.get('交易对方') or '').strip(),
                         desc=str(r.get('备注') or '').strip(),
                         pay=str(r.get('收/付款方式') or '').strip(),
                         order=str(r.get('交易单号') or '').strip()))

# ---------------- 同一份回单内的重复行（除订单号外全同） ----------------
seen_key, uniq, intra = {}, [], []
for p in plat:
    k = (p['src'], p['d'], p['t'], p['a'], p['io'], p['peer'], p['desc'], p['pay'])
    if k in seen_key:
        intra.append(p)
        continue
    seen_key[k] = p
    uniq.append(p)
if intra:
    print('同平台重复行(除订单号外全同): %d 条, 已合并' % len(intra))
    for p in intra[:5]:
        print('  %s %s %s %8.2f %s' % (p['src'], p['d'], p['t'], p['a'], p['peer'][:18]))
plat = uniq

# ---------------- 跨平台去重：同一笔可能同时出现在「抖音单」和「支付宝单」 ----------------
dy_keys = defaultdict(list)
for p in plat:
    if p['src'] == '抖音':
        dy_keys[(p['d'], p['a'], p['io'])].append(p)

dup = []
for p in list(plat):
    if p['src'] == '支付宝' and '抖音' in (p['peer'] + p['desc']):
        bucket = dy_keys.get((p['d'], p['a'], p['io']), [])
        if bucket:
            dy_keys[(p['d'], p['a'], p['io'])] = bucket[1:]
            dup.append(p)
            plat.remove(p)
if dup:
    print('跨平台去重: %d 条支付宝记录与抖音回单是同一笔, 已合并' % len(dup))
    for p in dup[:8]:
        print('  %s %s %8.2f %s' % (p['d'], p['t'], p['a'], p['peer'][:18]))

print('账本 %d 条; 回单 %d 条 (%s)' % (
    len(books), len(plat), dict(Counter(p['src'] for p in plat))))

# ---------------- 全局匹配 ----------------
idx = defaultdict(list)
for b in books:
    idx[(b['d'], b['a'], b['io'])].append(b)

cands = []
for p in plat:
    exp = expected_acc(p['pay'])
    for b in idx.get((p['d'], p['a'], p['io']), []):
        acc_ok = None
        if not exp or not b['acc'] or b['acc'] == '未知':
            acc_ok = '未知'
        elif b['acc'] in exp:
            acc_ok = '一致'
        else:
            acc_ok = '不一致'
        score = 10
        if p['t'][:5] == b['t'][:5]:
            score += 50
        score += {'一致': 30, '未知': 10, '不一致': -20}[acc_ok]
        note = b['n']
        if len(p['peer']) >= 2 and p['peer'] in note:
            score += 20
        elif len(p['desc']) >= 3 and p['desc'][:3] in note:
            score += 6
        cands.append((score, p, b, acc_ok))

cands.sort(key=lambda x: -x[0])
used_p, used_b, pairs = set(), set(), []
for score, p, b, acc_ok in cands:
    if id(p) in used_p or id(b) in used_b:
        continue
    used_p.add(id(p))
    used_b.add(id(b))
    pairs.append((p, b, score, acc_ok))

p_unm = [p for p in plat if id(p) not in used_p]
b_unm = [b for b in books if id(b) not in used_b]

# ---------------- 输出 ----------------
def dump(fn, header, data):
    with open(os.path.join(LIST, fn), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(data)


dump('联合核对_回单未匹配.csv',
     ['平台', '日期', '时间', '金额', '收支', '交易类型', '交易对方', '商品/备注', '付款方式',
      '中性', '交易单号'],
     [[p['src'], p['d'], p['t'], p['a'], p['io'], p['type'], p['peer'], p['desc'][:50],
       p['pay'], '是' if is_neutral(p) else '否', p['order'][:30]]
      for p in sorted(p_unm, key=lambda x: (x['d'], x['t']))])

dump('联合核对_账本未匹配.csv',
     ['日期', '时间', '金额', '收支', '账户', '分类', '备注', 'source_uid'],
     [[b['d'], b['t'], b['a'], b['io_raw'], b['acc'], b['c'], b['n'][:50], b['u']]
      for b in sorted(b_unm, key=lambda x: (x['d'], x['t']))])

dump('联合核对_匹配明细.csv',
     ['平台', '平台分类', '回单日期', '回单时间', '金额', '收支', '回单对方', '商品说明', '付款方式',
      '账本日期', '账本时间', '账本账户', '账本分类', '账本子分类', '账本备注', '账本uid',
      '分数', '账户一致', '同分'],
     [[p['src'], p['type'], p['d'], p['t'], p['a'], p['io'], p['peer'][:24], p['desc'][:40],
       p['pay'], b['d'], b['t'], b['acc'], b['c'], b['s'], b['n'][:30], b['u'], score, acc_ok,
       '是' if p['t'][:5] == b['t'][:5] else '否']
      for p, b, score, acc_ok in sorted(pairs, key=lambda x: (x[0]['d'], x[0]['t']))])

gap = [p for p in p_unm if not is_neutral(p)]
neutral = [p for p in p_unm if is_neutral(p)]
print('\n匹配 %d 对; 回单未匹配 %d 条(消费 %d / 中性 %d); 账本未匹配 %d 条' % (
    len(pairs), len(p_unm), len(gap), len(neutral), len(b_unm)))
print('回单未匹配 按平台:', dict(Counter(p['src'] for p in p_unm)))
print('消费缺口 按平台/方向:', dict(Counter((p['src'], p['io']) for p in gap)))
print('消费缺口 金额:', dict(Counter(p['src'] for p in gap)),
      {s: round(sum(p['a'] for p in gap if p['src'] == s), 2) for s in {p['src'] for p in gap}})
print('账户不一致的匹配:', sum(1 for *_, ok in pairs if ok == '不一致'))

lines = ['联合核对（支付宝+微信+抖音 同一池，一对一）  %s ~ %s' % (D0, D1), '',
         '账本 %d 条 / 回单 %d 条 %s' % (len(books), len(plat),
                                    dict(Counter(p['src'] for p in plat))),
         '匹配 %d 对；回单未匹配 %d（消费 %d / 中性 %d）；账本未匹配 %d' % (
             len(pairs), len(p_unm), len(gap), len(neutral), len(b_unm)),
         '', '消费缺口按平台/方向: %s' % dict(Counter((p['src'], p['io']) for p in gap)),
         '消费缺口金额: %s' % {s: round(sum(p['a'] for p in gap if p['src'] == s), 2)
                          for s in sorted({p['src'] for p in gap})},
         '中性未匹配: %s' % dict(Counter(p['src'] for p in neutral)),
         '账本未匹配按账户: %s' % dict(Counter(b['acc'] or '(空)' for b in b_unm).most_common()),
         '账户不一致的匹配: %d' % sum(1 for *_, ok in pairs if ok == '不一致')]
open(os.path.join(LIST, '报告_联合核对.txt'), 'w', encoding='utf-8').write('\n'.join(lines))
print('\n明细 -> 清单\\联合核对_*.csv / 报告_联合核对.txt')
