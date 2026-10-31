# -*- coding: utf-8 -*-
r"""「账本记了支出但支付宝显示交易关闭」定性（只读）。

背景: audit_platform / reconcile_monthly 会把账本行配到支付宝的「交易关闭」单上。
       关闭单说明这笔没成交，但账本行可能是①真买了(支付宝里有另一笔成功单)②走了别的渠道
       (微信/抖音/现金)③压根没买(重复或误记)。

判定(同日优先, 其次 ±3 天):
  A 另有成功单   同额+同向, 支付宝里存在非关闭的成功单 → 账本行真实, 保留
  B 其他平台有   微信/抖音存在同额同向流水 → 真实, 保留(只是渠道不是支付宝)
  C 仅关闭单     三平台都没有成功流水 → 疑似账本多, 需人工确认后删/保留
产出: 清单\核对_关闭单定性.csv
"""
import os, sys, csv, glob
from collections import defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
SRC = os.path.join(LIST, '核对_账本匹配到关闭单_支付宝.csv')
OUT = os.path.join(LIST, '核对_关闭单定性.csv')
BAD = {'交易关闭', '等待付款', '已关闭', '支付失败', '交易失败'}
WX_OK = {'支付成功', '已支付', '付款成功', '成功', '已存入零钱', '已到账', '对方已收钱',
         '已转账', '朋友已收钱', '已收钱', '充值完成', '已退款'}
ALI_OK = {'交易成功', '支付成功', '已全额退款', '退款成功', '交易完成'}
WIN = 3


def amt(v):
    try:
        return round(float(str(v).replace('¥', '').replace('￥', '').replace(',', '').strip()), 2)
    except Exception:
        return None


def dt(v):
    s = str(v).strip().replace('/', '-').rstrip('Z')
    for n, f in ((19, '%Y-%m-%d %H:%M:%S'), (16, '%Y-%m-%d %H:%M'), (10, '%Y-%m-%d')):
        try:
            return datetime.strptime(s[:n], f)
        except ValueError:
            continue
    return None


# 支付宝成功单 + 微信 + 抖音, 按 (日期,金额,方向) 建桶
ok = defaultdict(list)
for fn in sorted(glob.glob(os.path.join(BASE, '回单', '支付宝', '*.csv'))):
    raw = list(csv.reader(open(fn, encoding='gbk', newline='')))
    hi = next((i for i, r in enumerate(raw) if r and r[0].strip() == '交易时间'), None)
    if hi is None:
        continue
    for r in raw[hi + 1:]:
        if len(r) < 9 or not r[0].strip():
            continue
        a, io = amt(r[6]), r[5].strip()
        if a is None or io != '支出' or r[8].strip() in BAD:
            continue
        d = r[0][:10].replace('/', '-')
        ok[(d, a, io)].append(('支付宝', r[2].strip(), r[4].strip()[:30]))

for fn in sorted(os.listdir(os.path.join(BASE, '回单', '微信'))):
    if not fn.lower().endswith('.xlsx'):
        continue
    wr = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', fn), 'Sheet1', cache=False)
    hi = next((i for i, r in enumerate(wr) if r and str(r[0]).strip() == '交易时间'), None)
    if hi is None:
        continue
    hd = [('' if x is None else str(x)) for x in wr[hi]]
    iw = {n: hd.index(n) for n in ['交易时间', '收/支', '金额(元)', '当前状态', '商品'] if n in hd}
    for r in wr[hi + 1:]:
        if not r or iw['收/支'] >= len(r):
            continue
        io = str(r[iw['收/支']] or '').strip()
        a = amt(r[iw['金额(元)']])
        if io != '支出' or a is None or str(r[iw['当前状态']] or '').strip() not in WX_OK:
            continue
        d = str(dt(r[iw['交易时间']]))[:10]
        ok[(d, a, io)].append(('微信', '', str(r[iw['商品']] or '')[:30]))

for fn in ('回单_抖音_20250101-20250930.csv', '回单_抖音_20251001-20260930.csv'):
    p = os.path.join(LIST, fn)
    if not os.path.exists(p):
        continue
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        a = amt(r.get('金额（元）'))
        if a is None or str(r.get('收支') or '').strip() != '支出':
            continue
        d = str(dt(r.get('交易时间')))[:10]
        ok[(d, a, '支出')].append(('抖音', r.get('交易对方', ''), str(r.get('备注') or '')[:30]))

# 账本里的退款 / 同额笔, 用来判断"买了又退"还是"根本没买"
LED = ['日期', '金额', '收支', '账户', '备注', 'source_uid']
lrows = fastbook.read_sheet(BOOK, 'Records', keep_names=LED)
lh = lrows[0]
lix = {n: lh.index(n) for n in LED}


def lg(r, n):
    i = lix[n]
    return '' if i >= len(r) or r[i] is None else str(r[i])


ledger = [dict(d=lg(r, '日期')[:10], a=amt(lg(r, '金额')), io=lg(r, '收支'),
               acc=lg(r, '账户'), n=lg(r, '备注'), u=lg(r, 'source_uid'))
          for r in lrows[1:] if lg(r, '日期')]
acc_of = {x['u']: x['acc'] for x in ledger}

rows = list(csv.DictReader(open(SRC, encoding='utf-8-sig')))
out = []
for r in rows:
    d, a = (r['日期'] or '').strip(), amt(r['金额'])
    base = dt(d)
    if base is None:
        print('!! 日期无法解析:', repr(d), r.get('账本uid'))
        continue
    found, how = [], ''
    for off in range(0, WIN + 1):
        for sign in ((0,) if off == 0 else (1, -1)):
            dd = (base + timedelta(days=off * sign)).strftime('%Y-%m-%d')
            hits = [x for x in ok.get((dd, a, '支出'), [])
                    if not (x[0] == '支付宝' and x[1] and x[1] == r['支付宝对方'])]
            if hits:
                found, how = hits, ('同日' if off == 0 else '±%d天' % off)
                break
        if found:
            break
    if not found:
        verdict = 'C 仅关闭单'
    elif any(x[0] == '支付宝' for x in found):
        verdict = 'A 另有成功单'
    else:
        verdict = 'B 其他平台有'

    # 账本里是否有同额退款(买了又退) / 同额另一笔支出(重复记)
    refunds = [x for x in ledger if x['a'] == a and x['io'] == '退款'
               and 0 <= (dt(x['d']) - base).days <= 20]
    dup = [x for x in ledger if x['a'] == a and x['io'] == '支出' and x['d'] != d
           and abs((dt(x['d']) - base).days) <= 3]
    acc = acc_of.get(r['账本uid'], '')
    if verdict.startswith('C') and refunds:
        verdict = 'D 已退款(真实购买)'
    elif verdict.startswith('C') and dup:
        verdict = 'E 账本同额多笔'
    elif verdict.startswith('C') and acc not in ('', '支付宝', '蚂蚁花呗'):
        verdict = 'F 非支付宝付款(保留)'
    out.append(dict(日期=d, 金额=r['金额'], 账户=acc, 支付宝对方=r['支付宝对方'],
                    商品说明=r['商品说明'], 支付宝状态=r['支付宝状态'], 命中=how,
                    命中明细='; '.join('%s %s %s' % x for x in found[:2]),
                    退款=refunds[0]['d'] if refunds else '',
                    同额支出=','.join(x['d'] for x in dup[:2]),
                    定性=verdict, source_uid=r['账本uid']))

cnt = defaultdict(int)
tot = defaultdict(float)
for o in out:
    cnt[o['定性']] += 1
    tot[o['定性']] += amt(o['金额']) or 0
print('关闭单匹配 %d 笔' % len(out))
for k in sorted(cnt):
    print('  %-10s %3d 笔  %8.2f 元' % (k, cnt[k], tot[k]))

with open(OUT, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=['日期', '金额', '账户', '支付宝对方', '商品说明', '支付宝状态',
                                      '命中', '命中明细', '退款', '同额支出', '定性', 'source_uid'])
    w.writeheader()
    w.writerows(out)
print('明细 ->', OUT)

print('\nC 类(疑似账本多)前 20 条:')
for o in [x for x in out if x['定性'].startswith('C')][:20]:
    print('  %s %8s %-14s %s' % (o['日期'], o['金额'], o['支付宝对方'][:14], o['商品说明'][:26]))
