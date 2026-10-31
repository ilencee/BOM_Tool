# -*- coding: utf-8 -*-
r"""收支方向核对（只读）: 账本的「支出/收入」是否与平台回单一致。

平台匹配只看「日期 + 金额」，不看方向，所以「支出记成收入」这类错误核对不出来。
本脚本按 (日期, 金额) 建桶，只在该桶内平台方向唯一时比对，避免同额多笔的误报。

产出: 清单\核对_收支方向.csv（逐条可疑记录 + 平台证据）

用法: python audit_direction.py
"""
import os, sys, csv, re
from collections import defaultdict, Counter
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
OUT = os.path.join(LIST, '核对_收支方向.csv')

plat = defaultdict(list)          # (date, amount) -> [dict(平台, 方向, 对方, 状态, 时间)]


def add(platform, date, amount, direction, peer, status, t):
    plat[(date, round(amount, 2))].append(dict(平台=platform, 方向=direction, 对方=peer,
                                               状态=status, 时间=t))


# ---------- 支付宝 ----------
ali_dir = os.path.join(BASE, '回单', '支付宝')
for fn in sorted(os.listdir(ali_dir)):
    if not fn.lower().endswith('.csv'):
        continue
    lines = open(os.path.join(ali_dir, fn), encoding='gbk', errors='replace').read().splitlines()
    hi = next((i for i, l in enumerate(lines) if l.startswith('交易时间')), None)
    if hi is None:
        continue
    for l in lines[hi + 1:]:
        c = [x.strip().strip('"') for x in l.split(',')]
        if len(c) < 9:
            continue
        m = re.match(r'(\d{4})/(\d{1,2})/(\d{1,2})\s+(\d{1,2}):(\d{2})', c[0])
        if not m:
            continue
        try:
            amt = float(c[6])
        except ValueError:
            continue
        date = '%s-%02d-%02d' % (m.group(1), int(m.group(2)), int(m.group(3)))
        add('支付宝', date, amt, c[5], c[2], c[8], '%s:%s' % (m.group(4), m.group(5)))

# ---------- 抖音 ----------
for fn in sorted(os.listdir(LIST)):
    if not re.match(r'回单_抖音_.*\.csv$', fn):
        continue
    for r in csv.DictReader(open(os.path.join(LIST, fn), encoding='utf-8-sig')):
        t = (r.get('交易时间') or '')[:16]
        m = re.match(r'(\d{4}-\d{2}-\d{2})\s+(\d{1,2}:\d{2})', t)
        if not m:
            continue
        try:
            amt = float(r.get('金额（元）') or r.get('金额') or 0)
        except ValueError:
            continue
        add('抖音', m.group(1), amt, r.get('收支'), r.get('交易对方'), '', m.group(2))

# ---------- 微信(UTC → +8h) ----------
wx_dir = os.path.join(BASE, '回单', '微信')
if os.path.isdir(wx_dir):
    try:
        import openpyxl
        for fn in os.listdir(wx_dir):
            if not fn.lower().endswith('.xlsx'):
                continue
            wb = openpyxl.load_workbook(os.path.join(wx_dir, fn), read_only=True, data_only=True)
            vals = list(wb.active.iter_rows(values_only=True))
            wb.close()
            hi = next((i for i, v in enumerate(vals) if v and any(str(x) == '交易时间' for x in v if x)), None)
            if hi is None:
                continue
            h = [str(x) if x is not None else '' for x in vals[hi]]
            try:
                c_io, c_amt, c_peer, c_st = h.index('收/支'), h.index('金额(元)'), h.index('交易对方'), h.index('当前状态')
            except ValueError:
                continue
            for v in vals[hi + 1:]:
                if not v or len(v) <= max(c_io, c_amt):
                    continue
                t = v[0]
                if isinstance(t, (int, float)):
                    dt = datetime(1899, 12, 30) + timedelta(days=float(t)) + timedelta(hours=8)
                else:
                    try:
                        dt = datetime.strptime(str(t)[:19], '%Y-%m-%d %H:%M:%S') + timedelta(hours=8)
                    except ValueError:
                        continue
                amt = str(v[c_amt]).replace('¥', '').replace('￥', '').strip()
                try:
                    amt = float(amt)
                except ValueError:
                    continue
                add('微信', dt.strftime('%Y-%m-%d'), amt, str(v[c_io]),
                    str(v[c_peer] or ''), str(v[c_st] or ''), dt.strftime('%H:%M'))
    except ImportError:
        pass

# ---------- 账本 ----------
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '时间', '金额', '收支', '账户', '分类', '备注', 'source_uid'])
hdr = rows[0]
ix = {n: hdr.index(n) for n in ['日期', '时间', '金额', '收支', '账户', '分类', '备注', 'source_uid'] if n in hdr}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


print('平台索引: %d 个 (日期,金额) 桶' % len(plat))
stat = Counter()
sus = []
for r in rows[1:]:
    d = g(r, '日期')[:10]
    io = g(r, '收支')
    if not d or io not in ('支出', '收入'):
        continue
    try:
        amt = round(float(g(r, '金额') or 0), 2)
    except ValueError:
        continue
    hits = plat.get((d, amt))
    if not hits:
        stat['无平台记录'] += 1
        continue
    dirs = {h['方向'] for h in hits}
    if len(dirs) > 1:
        stat['同额方向混合(跳过)'] += 1
        continue
    pd = next(iter(dirs))
    if pd not in ('支出', '收入'):
        stat['平台非收支(跳过)'] += 1
        continue
    stat['方向一致'] += 1
    if pd != io:
        h = hits[0]
        sus.append(dict(账本日期=d, 账本时间=g(r, '时间'), 金额='%.2f' % amt, 账本方向=io,
                        平台=h['平台'], 平台方向=pd, 平台时间=h['时间'], 平台对方=h['对方'],
                        平台状态=h['状态'], 账本账户=g(r, '账户'), 账本分类=g(r, '分类'),
                        备注=g(r, '备注')[:40], source_uid=g(r, 'source_uid'), 同额平台笔数=len(hits)))

print('比对结果:', dict(stat))
print('\n方向不一致 %d 笔:' % len(sus))
for s in sus:
    print('  %s %s %8s  账本[%s] vs %s[%s] %s | %s | %s' % (
        s['账本日期'], s['账本时间'], s['金额'], s['账本方向'], s['平台'], s['平台方向'],
        s['平台时间'], s['平台对方'][:18], s['备注'] or '-'))

# ---- 账本「退款」行: 平台同额只有支出 → 疑把普通消费记成了退款 ----
ref = []
for r in rows[1:]:
    if g(r, '收支') != '退款':
        continue
    d = g(r, '日期')[:10]
    try:
        amt = round(float(g(r, '金额') or 0), 2)
    except ValueError:
        continue
    hits = plat.get((d, amt))
    if hits and {h['方向'] for h in hits} == {'支出'}:
        h = hits[0]
        ref.append(dict(账本日期=d, 账本时间=g(r, '时间'), 金额='%.2f' % amt, 账本方向='退款',
                        平台=h['平台'], 平台方向=h['方向'], 平台时间=h['时间'], 平台对方=h['对方'],
                        平台状态=h['状态'], 账本账户=g(r, '账户'), 账本分类=g(r, '分类'),
                        备注=g(r, '备注')[:40], source_uid=g(r, 'source_uid'), 同额平台笔数=len(hits)))
print('\n账本记「退款」但平台只有支出 %d 笔:' % len(ref))
for s in ref:
    print('  %s %s %8s  %s[支出] %s | %s' % (s['账本日期'], s['账本时间'], s['金额'],
                                             s['平台'], s['平台对方'][:18], s['备注'] or '-'))
sus += ref
if sus:
    with open(OUT, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=list(sus[0].keys()))
        w.writeheader()
        w.writerows(sus)
    print('\n明细 ->', OUT)
