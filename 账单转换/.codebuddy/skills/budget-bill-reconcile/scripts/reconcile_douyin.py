# -*- coding: utf-8 -*-
r"""抖音(抖音支付)回单 vs 账本 只读核对 —— 区分支付渠道的版本。

核心事实(2026-10-17 实测):
  * 抖音订单有两种支付轨道, 且两份流水**互不重叠**(100 笔里只有 4 处分钟碰撞, 其中 3 处卡号对不上):
      1) 抖音支付直付(银行卡/抖音月付/抖音零钱) -> 本回单(抖音支付流水)
      2) 支付宝代收(支付宝回单里「交易对方=抖音生活服务商家/抖音电商商家」, 资金仍是银行卡/花呗) -> 已在支付宝核对中入账
  * 因此: 抖音回单的每一笔, 要么对应账本里一条**手动记录**(App 原生数字 uid),
    要么就是漏记; 它绝不可能对应账本里来自支付宝回单的记录(那是另一轨道的另一笔)。
  * 「手动记录已被支付宝轨道占用」的判据: 同日+同额(+同收支)存在支付宝回单行
    (与支付宝核对时的匹配口径一致) —— 此时该手动记录是支付宝那笔的账本载体。

匹配:
  抖音行 <-> 账本**手动记录**(数字 uid, 且未被支付宝同日同额占用):
    同日+同到分钟+同额            -> 已匹配
    同日同额(分钟不同)            -> 已匹配(时间不符)
    ±3天同额                      -> 疑似已记(默认不补录, 交用户确认)
    其余                          -> 平台有账本无(缺口)
产出: 清单\核对_平台有账本无_抖音_20250101-20260930.csv
      清单\核对_疑似已记_抖音_20250101-20260930.csv
      清单\核对_已匹配_抖音_20250101-20260930.csv
      清单\核对_账本有平台无_抖音_20250101-20260930.csv
只读, 不写账本。
"""
import os, sys, csv, glob
from collections import Counter, defaultdict
import datetime as dt

sys.stdout.reconfigure(encoding='utf-8', errors='replace')
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(BASE, '工具'))
import fastbook                                    # noqa: E402

LIST = os.path.join(BASE, '清单')
BOOK = os.path.join(BASE, '数据', '账本.xlsx')
D0, D1 = '2025-01-01', '2026-09-30'
SUF = '_20250101-20260930'

# 收/付款方式 -> App 账户(App 账户表只有 建设银行/招商银行/蚂蚁花呗/支付宝/微信钱包/现金;
# 信用卡与借记卡不分户; 抖音月付/抖音零钱 在 App 里没有对应账户)
ACC = {'建设银行信用卡（9710）': '建设银行',
       '招商银行信用卡（4255）': '招商银行',
       '招商银行借记卡（4312）': '招商银行',
       '抖音零钱&建设银行信用卡（9710）': '建设银行(组合支付)',
       '抖音月付': '(App无此账户)',
       '抖音零钱': '(App无此账户)',
       '退款': '(按原支付渠道)'}


def amt(s):
    s = str(s or '').replace(',', '').replace('￥', '').replace('元', '').strip()
    try:
        return round(float(s), 2)
    except Exception:
        return None


def mm(t):
    """账本 'HH:MM'/'HH:MM:SSZ' / 回单 'HH:MM:SS' -> 'HH:MM'"""
    return str(t or '').rstrip('Z')[:5]


# ---------- 抖音回单 ----------
dy = []
for p in [os.path.join(LIST, '回单_抖音_20250101-20250930.csv'),
          os.path.join(LIST, '回单_抖音_20251001-20260930.csv')]:
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        a = amt(r['金额（元）'])
        if a is None:
            continue
        t = str(r['交易时间']).strip()
        dy.append({'d': t[:10], 't': mm(t[11:]), 'a': a, 'io': str(r['收支']).strip(),
                   'pay': str(r['收/付款方式']).strip(), 'peer': str(r['交易对方']).strip(),
                   'note': str(r.get('备注') or '').strip()})
dy = [r for r in dy if D0 <= r['d'] <= D1]

# ---------- 支付宝回单 -> (日, 分, 额, 收支) 集合, 用于判断手动记录是否被支付宝轨道占用 ----------
# 支付宝 CSV 有前置导出信息行, 真表头在后面; 先读成列表再定位表头行。
ali_keys, ali_dy_rows = set(), 0
for p in sorted(glob.glob(os.path.join(BASE, '回单', '支付宝', '*.csv'))):
    allrows = list(csv.reader(open(p, encoding='gbk', newline='')))
    hpos = next((k for k, r in enumerate(allrows) if r and r[0] == '交易时间'), None)
    if hpos is None:
        continue
    hdr = allrows[hpos]
    i = {n: hdr.index(n) for n in ('交易时间', '收/支', '金额', '收/付款方式', '交易对方')}
    for r in allrows[hpos + 1:]:
        if len(r) <= max(i.values()):
            continue
        d = r[i['交易时间']].replace('/', '-')[:10]
        a = amt(r[i['金额']])
        if not d or a is None:
            continue
        ali_keys.add((d, mm(r[i['交易时间']][11:]), a, r[i['收/支']].strip()))
        if '抖音' in (r[i['交易对方']] + r[i['收/付款方式']]):
            ali_dy_rows += 1

# ---------- 账本 ----------
KEEP = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=KEEP)
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类',
                                 's': '子分类', 'acc': '账户', 'io': '收支',
                                 'n': '备注', 'u': 'source_uid'}.items()}
g = lambda r, k: (str(r[ix[k]]) if ix[k] < len(r) and r[ix[k]] is not None else '')

manual, derived_n = [], 0
for r in rows[1:]:
    if not r or not g(r, 'd'):
        continue
    d = g(r, 'd')[:10]
    if not (D0 <= d <= D1):
        continue
    a = amt(g(r, 'a'))
    if a is None:
        continue
    u = g(r, 'u')
    rec = {'d': d, 't': mm(g(r, 't')), 'a': round(abs(a), 2), 'c': g(r, 'c'), 's': g(r, 's'),
           'acc': g(r, 'acc'), 'io': g(r, 'io'), 'n': g(r, 'n'), 'u': u[:26]}
    # 手动记录(数字uid) 与 本脚本的抖音补录(dyhis*) 都算"账本已有"的候选。
    # 但 dyhis* 是本脚本专为抖音补录的, 永远归抖音轨道, 绝不被支付宝轨道"占用"判据误吞。
    if u[:1].isdigit() or u.startswith('dyhis'):
        rec['claimed'] = u[:1].isdigit() and \
            (d, round(abs(a), 2), g(r, 'io')) in {(k[0], k[2], k[3]) for k in ali_keys}
        manual.append(rec)
    else:
        derived_n += 1

# ---------- 匹配(只对手动记录) ----------
used = set()
matched, near, missing = [], [], []
day_diff = lambda a, b: abs((dt.date.fromisoformat(a) - dt.date.fromisoformat(b)).days)
for r in dy:
    cands = [b for b in manual if id(b) not in used and not b['claimed']
             and b['a'] == r['a'] and b['io'] == r['io']]
    ex = [b for b in cands if b['d'] == r['d'] and b['t'] == r['t']]
    if ex:
        used.add(id(ex[0]))
        matched.append((r, ex[0], '同日同刻'))
        continue
    sd = [b for b in cands if b['d'] == r['d']]
    if sd:
        pick = sorted(sd, key=lambda b: abs(int(b['t'][:2]) * 60 + int(b['t'][3:]) -
                                            int(r['t'][:2]) * 60 - int(r['t'][3:])))[0]
        used.add(id(pick))
        matched.append((r, pick, '同日同额(分钟不同)'))
        continue
    # 只认「同日 + 同额」为已记(与项目既定口径一致); ±3 天不同日视为独立购买 -> 缺口
    missing.append(r)

book_dy = [b for b in manual if id(b) not in used
           and any(k in (b['n'] + b['c'] + b['s']) for k in ('抖音', '生活服务', '抖极', '基石泰来', '微博视界'))]


def dump(name, head, rows_):
    with open(os.path.join(LIST, name), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(head)
        w.writerows(rows_)
    print('  写 %s (%d 行)' % (name, len(rows_)))


dump('核对_平台有账本无_抖音' + SUF + '.csv',
     ['日期', '时间', '金额', '收支', '收/付款方式', '交易对方', '对应App账户', '备注'],
     [[r['d'], r['t'], r['a'], r['io'], r['pay'], r['peer'], ACC.get(r['pay'], '(App无此账户)'), r['note']]
      for r in sorted(missing, key=lambda x: (x['d'], x['t']))])

dump('核对_疑似已记_抖音' + SUF + '.csv',
     ['日期', '回单时间', '金额', '收支', '收/付款方式', '交易对方', '账本日期', '账本时间',
      '账本账户', '账本分类', '账本备注', '账本uid', '账本备注'],
     [[r['d'], r['t'], r['a'], r['io'], r['pay'], r['peer'], b['d'], b['t'], b['acc'],
       b['c'] + '/' + (b['s'] or '-'), b['n'][:34], b['u'],
       '账户应为:' + ACC.get(r['pay'], '?') if b['acc'] != ACC.get(r['pay'], b['acc']) else '账户一致']
      for r, b in near])

dump('核对_已匹配_抖音' + SUF + '.csv',
     ['日期', '回单时间', '金额', '收支', '收/付款方式', '交易对方', '账本日期', '账本时间',
      '账本账户', '账本备注', '账本uid', '匹配方式'],
     [[r['d'], r['t'], r['a'], r['io'], r['pay'], r['peer'], b['d'], b['t'], b['acc'],
       b['n'][:34], b['u'], how] for r, b, how in matched])

dump('核对_账本有平台无_抖音' + SUF + '.csv',
     ['日期', '时间', '金额', '收支', '分类', '账户', '备注', 'source_uid'],
     [[b['d'], b['t'], b['a'], b['io'], b['c'] + '/' + (b['s'] or '-'), b['acc'],
       b['n'][:40], b['u']] for b in sorted(book_dy, key=lambda x: x['d'])])

# ---------- 汇总 ----------
print()
print('抖音回单 %d 笔 (%s ~ %s); 支付宝回单含抖音行 %d 笔(另一轨道, 已入账); 账本平台导入记录 %d 条不参与匹配'
      % (len(dy), D0, D1, ali_dy_rows, derived_n))
print('  抖音支出 %d 笔 %.2f 元 / 收入(退款/奖励) %d 笔 %.2f 元' % (
    sum(1 for r in dy if r['io'] == '支出'), sum(r['a'] for r in dy if r['io'] == '支出'),
    sum(1 for r in dy if r['io'] == '收入'), sum(r['a'] for r in dy if r['io'] == '收入')))
print()
print('匹配(对手动记录): 已匹配 %d / 疑似已记(±3天) %d / 平台有账本无 %d' % (
    len(matched), len(near), len(missing)))
mz = [r for r in missing if r['io'] == '支出']
print('  缺口: 支出 %d 笔 %.2f 元 + 收入 %d 笔 %.2f 元' % (
    len(mz), sum(r['a'] for r in mz),
    len(missing) - len(mz), sum(r['a'] for r in missing if r['io'] != '支出')))
print('  缺口按对应App账户:', dict(Counter(ACC.get(r['pay'], '?') for r in missing)))
print('  缺口按收/付款方式:', dict(Counter(r['pay'] for r in missing)))
print('  缺口按交易对方:', dict(Counter(r['peer'] for r in missing).most_common()))
print('  疑似已记里 账本账户与回单渠道不一致的: %d 笔' % sum(
    1 for r, b in near if b['acc'] != ACC.get(r['pay'], b['acc'])))
print('  账本有抖音特征但两份回单都没有: %d 笔' % len(book_dy))
print()
print('--- 平台有账本无 (全部) ---')
for r in sorted(missing, key=lambda x: (x['d'], x['t'])):
    print('  %s %s %8.2f %-4s %-20s %s' % (r['d'], r['t'], r['a'], r['io'], r['pay'], r['peer']))
print('--- 疑似已记 ---')
for r, b in near:
    print('  回单 %s %s %7.2f %-4s <-> 账本 %s %s %s %s | %s' % (
        r['d'], r['t'], r['a'], r['io'], b['d'], b['t'], b['acc'], b['c'] + '/' + (b['s'] or '-'), b['n'][:24]))
print()
print('核对完成')
