# -*- coding: utf-8 -*-
r"""原始 App 账本(Budget.xlsx, 已去图) vs 修正后账本, 按月对比支出总额。

只读两个 xlsx, 不改任何账本。只比「修正账本覆盖区间」(默认 2024-07~2026-09),
区间外(原始更早的月份)单独统计, 避免把"没有覆盖"当成"差额"。

产出:
  清单\对比_月度_原始Budget_vs_账本.csv   每月: 原始/修正支出、差额、笔数
  清单\对比_月度差额构成.csv              每月 × 差异来源(补录/删除/调整)
  报告\图_月度总额差异_瀑布.svg           上=每月差额 下=累计差额阶梯(手写 SVG, 零依赖)

用法: python compare_monthly_budget.py [原始.xlsx] [修正后.xlsx]
"""
import os, re, sys, csv
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA, LIST, REP = os.path.join(BASE, '数据'), os.path.join(BASE, '清单'), os.path.join(BASE, '报告')
RAW = sys.argv[1] if len(sys.argv) > 1 else os.path.join(DATA, 'Budget_无图.xlsx')
FIX = sys.argv[2] if len(sys.argv) > 2 else os.path.join(DATA, '账本.xlsx')
CSV_OUT = os.path.join(LIST, '对比_月度_原始Budget_vs_账本.csv')
SVG_OUT = os.path.join(REP, '图_月度总额差异_瀑布.svg')

KEEP = ['日期', '金额', '收支', '账户', '分类', '备注', 'source_uid']
PREFIX = {'alihis': '支付宝历史补录', 'alihtr': '转账类补录', 'alijms': '支付宝小额/0元',
          'dyhis': '抖音补录', 'recon': '支付宝补录', 'wxrec': '微信补录',
          'wxhis': '微信历史补录', 'joint': '联合核对补录',
          'wxfen': '微信零头', 'gapfix': '缺口补录', 'wxfix': '微信修正'}


def load(path):
    rows = fastbook.read_sheet(path, 'Records', keep_names=KEEP)
    hdr = rows[0]
    ix = {n: hdr.index(n) for n in KEEP if n in hdr}

    def g(r, n):
        i = ix.get(n)
        return '' if i is None or i >= len(r) or r[i] is None else str(r[i])

    out = []
    for r in rows[1:]:
        d = g(r, '日期')[:10]
        if not d or d == 'None':
            continue
        try:
            a = float(g(r, '金额') or 0)
        except ValueError:
            a = 0.0
        out.append(dict(d=d, ym=d[:7], a=a, io=g(r, '收支'), uid=g(r, 'source_uid'),
                        备注=g(r, '备注'), 分类=g(r, '分类'), 账户=g(r, '账户')))
    return out


raw, fix = load(RAW), load(FIX)
win = (min(x['ym'] for x in fix), max(x['ym'] for x in fix))


def spend(recs):
    return sum(x['a'] for x in recs if x['io'] == '支出')


def per_month(recs):
    m = defaultdict(lambda: [0.0, 0])
    for x in recs:
        if x['io'] != '支出':
            continue
        m[x['ym']][0] += x['a']
        m[x['ym']][1] += 1
    return m


raw_w = [x for x in raw if win[0] <= x['ym'] <= win[1]]
fix_w = [x for x in fix if win[0] <= x['ym'] <= win[1]]
raw_pre = [x for x in raw if x['ym'] < win[0]]
raw_post = [x for x in raw if x['ym'] > win[1]]

pm_raw, pm_fix = per_month(raw_w), per_month(fix_w)
months = sorted(set(pm_raw) | set(pm_fix))
rows = []
for ym in months:
    a, ca = pm_raw.get(ym, [0.0, 0])
    b, cb = pm_fix.get(ym, [0.0, 0])
    rows.append(dict(月份=ym, 原始支出=round(a, 2), 修正支出=round(b, 2),
                     差额=round(b - a, 2), 原始笔数=ca, 修正笔数=cb))

with open(CSV_OUT, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
    w.writeheader()
    w.writerows(rows)

ta, tb = spend(raw_w), spend(fix_w)
print('对比区间 %s ~ %s（修正账本覆盖区间）' % win)
print('%-9s %11s %11s %11s %10s' % ('月份', '原始支出', '修正支出', '差额', '笔数'))
for r in rows:
    print('%-9s %11.2f %11.2f %+11.2f %3d→%3d%s' % (
        r['月份'], r['原始支出'], r['修正支出'], r['差额'], r['原始笔数'], r['修正笔数'],
        '   <<<' if abs(r['差额']) >= 300 else ''))
print('-' * 60)
print('合计      %11.2f %11.2f %+11.2f  %d→%d' % (
    ta, tb, tb - ta, sum(v[1] for v in pm_raw.values()), sum(v[1] for v in pm_fix.values())))
print('（笔数列 = 支出笔数；两账本全部记录数 %d → %d，含收入/退款）' % (len(raw_w), len(fix_w)))
print('另: 退款 %0.2f → %0.2f（未计入上表）；收入笔数 %d → %d' % (
    sum(x['a'] for x in raw_w if x['io'] == '退款'), sum(x['a'] for x in fix_w if x['io'] == '退款'),
    sum(1 for x in raw_w if x['io'] == '收入'), sum(1 for x in fix_w if x['io'] == '收入')))

# ---------- 差额构成(按 source_uid 对齐), 同时按月份拆分 ----------
def by_uid(recs):
    d = defaultdict(list)
    for x in recs:
        if x['io'] == '支出':
            d[x['uid']].append(x)
    return d


def kind_of(uid, fallback):
    m = re.match(r'([a-z]+)', uid)
    return PREFIX.get(m.group(1) if m else '', fallback)


br, bf = by_uid(raw_w), by_uid(fix_w)


def any_uid(recs):
    d = defaultdict(list)
    for x in recs:
        d[x['uid']].append(x)
    return d


ar, af = any_uid(raw_w), any_uid(fix_w)
cat_total = defaultdict(float)
cat_month = defaultdict(lambda: defaultdict(float))


def bucket(kind, lst, sign):
    for x in lst:
        cat_month[kind][x['ym']] += sign * x['a']
    cat_total[kind] += sign * sum(x['a'] for x in lst)


for uid, lst in bf.items():
    if uid in br:
        bucket('同 uid 金额调整', lst, 1)
        bucket('同 uid 金额调整', br[uid], -1)
    elif uid in ar:
        # 原始记收入/退款，修正后记成支出
        bucket('收支方向修正', lst, 1)
    else:
        bucket(kind_of(uid, 'App 手工新增'), lst, 1)
for uid, lst in br.items():
    if uid not in bf:
        if uid in af:
            # 原始记支出，修正后改成收入/退款
            bucket('收支方向修正', lst, -1)
        else:
            bucket('去重/删除-' + kind_of(uid, 'App 原生'), lst, -1)

print('\n差额构成:')
for k, v in sorted(cat_total.items(), key=lambda x: x[1]):
    print('  %-22s %+11.2f' % (k, v))
print('  %-22s %+11.2f  (应等于 修正-原始)' % ('合计', sum(cat_total.values())))

kinds = sorted(cat_total)
with open(os.path.join(LIST, '对比_月度差额构成.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['月份'] + kinds + ['合计'])
    for r in rows:
        ym = r['月份']
        vals = [round(cat_month[k].get(ym, 0.0), 2) for k in kinds]
        w.writerow([ym] + vals + [round(sum(vals), 2)])

print('\n差额最大的月份构成:')
for r in sorted(rows, key=lambda x: -abs(x['差额']))[:5]:
    ym = r['月份']
    detail = ', '.join('%s %+.0f' % (k, cat_month[k][ym]) for k in kinds if abs(cat_month[k].get(ym, 0)) >= 1)
    print('  %s  %+.2f   ← %s' % (ym, r['差额'], detail))

pre_sum = spend(raw_pre)
if raw_pre:
    print('\n区间外: 原始账本在 %s 之前还有 %d 条、支出 %.2f 元；修正账本该段无覆盖（既定口径不补）。' % (
        win[0], len(raw_pre), pre_sum))
if raw_post:
    print('区间外: 原始账本在 %s 之后还有 %d 条（修正账本无）。' % (win[1], len(raw_post)))

# ---------------- 图: 上=每月差额, 下=累计阶梯(手写 SVG) ----------------
steps = [(r['月份'], r['差额']) for r in rows]
n = len(steps)
W = 1240
L, R = 96, 46
pw = W - L - R
slot = pw / n
bw = slot * 0.62

# 上面板: 每月差额(2024-08 为离群值, 截断)
deltas = [d for _, d in steps]
outlier = max(steps, key=lambda x: abs(x[1]))
cap = max(abs(d) for _, d in steps if _ != outlier[0]) * 1.18
hA, TA = 300, 92
# 下面板: 累计
cum, acc = [], 0.0
for _, d in steps:
    acc += d
    cum.append(acc)
hB, TB = 250, TA + hA + 96
H = TB + hB + 86
end = cum[-1]


def YA(v):
    return TA + hA - max(0.0, min(v, cap)) / cap * hA


def YB(v):
    lo2 = min(0.0, min(cum)) * 1.08
    hi2 = max(cum + [0.0]) * 1.08
    return TB + hB - (v - lo2) / (hi2 - lo2) * hB


svg = []
svg.append('<svg xmlns="http://www.w3.org/2000/svg" width="%d" height="%d" viewBox="0 0 %d %d" '
           'font-family="Microsoft YaHei, Segoe UI, sans-serif">' % (W, H, W, H))
svg.append('<rect width="100%%" height="100%%" fill="#ffffff"/>')
svg.append('<text x="%d" y="30" font-size="18" font-weight="bold" fill="#222">原始 App 账本 → 修正账本：月度支出差额（%s ~ %s）</text>' % (L, win[0], win[1]))
svg.append('<text x="%d" y="50" font-size="11" fill="#777">单位：元。红=修正后变多，绿=变少。下图 = 逐月累计差额（梯形）。</text>' % L)

# --- 上面板 ---
svg.append('<text x="%d" y="%d" font-size="13" font-weight="bold" fill="#333">① 每月差额</text>' % (L, TA - 22))
svg.append('<text x="%d" y="%d" font-size="11" fill="#999">y 轴截断：%s 的 %+.0f 元超出刻度，柱顶标注实际值</text>' % (
    L + 90, TA - 22, outlier[0], outlier[1]))
for i in range(5):
    v = cap * i / 4
    y = YA(v)
    svg.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#efefef"/>' % (L, y, L + pw, y))
    svg.append('<text x="%d" y="%.1f" font-size="10.5" fill="#999" text-anchor="end">%.0f</text>' % (L - 8, y + 4, v))
svg.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#aaa"/>' % (L, YA(0), L + pw, YA(0)))
for i, (ym, d) in enumerate(steps):
    x = L + slot * i + (slot - bw) / 2
    truncated = abs(d) > cap
    top = cap if truncated else abs(d)
    color = '#d9534f' if d > 0.005 else ('#3c9d6a' if d < -0.005 else '#d0d0d0')
    h = max(1.0, abs(YA(top) - YA(0)))
    svg.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s" rx="1.5"/>' % (
        x, YA(top), bw, h, color))
    if truncated:
        svg.append('<path d="M%.1f %.1f l%.1f -6 l%.1f 6 z" fill="%s"/>' % (x + bw / 2 - 5, YA(cap) - 1, 5, 5, color))
        svg.append('<text x="%.1f" y="%.1f" font-size="10" font-weight="bold" fill="%s">%+.0f ↑</text>' % (
            x + bw / 2, YA(cap) - 8, color, d))
    elif abs(d) >= 60:
        svg.append('<text x="%.1f" y="%.1f" font-size="9" fill="#555" text-anchor="middle">%+.0f</text>' % (
            x + bw / 2, YA(abs(d)) - 4, d))

# --- 下面板 ---
svg.append('<text x="%d" y="%d" font-size="13" font-weight="bold" fill="#333">② 累计差额（梯形图）</text>' % (L, TB - 22))
svg.append('<text x="%d" y="%d" font-size="11" fill="#999">从 0 起，每级台阶 = 该月差额，末柱 = 合计 %+.2f 元</text>' % (
    L + 150, TB - 22, end))
lo2 = min(0.0, min(cum)) * 1.08
hi2 = max(cum + [0.0]) * 1.08
for i in range(5):
    v = lo2 + (hi2 - lo2) * i / 4
    y = YB(v)
    svg.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#efefef"/>' % (L, y, L + pw, y))
    svg.append('<text x="%d" y="%.1f" font-size="10.5" fill="#999" text-anchor="end">%.0f</text>' % (L - 8, y + 4, v))
prev = 0.0
for i, (ym, d) in enumerate(steps):
    x = L + slot * i + (slot - bw) / 2
    y1, y2 = YB(prev), YB(prev + d)
    color = '#d9534f' if d > 0.005 else ('#3c9d6a' if d < -0.005 else '#d0d0d0')
    svg.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s" rx="1.5"/>' % (
        x, min(y1, y2), bw, max(1.2, abs(y2 - y1)), color))
    if i + 1 < n:
        svg.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="#c9c9c9" stroke-dasharray="2,2"/>' % (
            x + bw, YB(prev + d), x + slot, YB(prev + d)))
    prev += d
# 末柱(合计)
x = L + slot * (n - 1) + (slot - bw) / 2 + slot * 0.9
svg.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="#2f6f4e" rx="1.5"/>' % (
    x, YB(end), bw * 0.9, max(1.5, abs(YB(end) - YB(0)))))
svg.append('<text x="%.1f" y="%.1f" font-size="10" font-weight="bold" fill="#2f6f4e" text-anchor="middle">合计 %+.0f</text>' % (
    x + bw * 0.45, YB(end) - 6, end))
svg.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#aaa"/>' % (L, YB(0), L + pw, YB(0)))

# 月份轴标签(两图共用)
for i, (ym, d) in enumerate(steps):
    cx = L + slot * (i + 0.5)
    svg.append('<text x="%.1f" y="%.1f" font-size="9" fill="#666" text-anchor="end" transform="rotate(-45 %.1f %.1f)">%s</text>' % (
        cx + 3, TB + hB + 14, cx + 3, TB + hB + 14, ym[2:]))
svg.append('</svg>')
open(SVG_OUT, 'w', encoding='utf-8').write('\n'.join(svg))
print('\nCSV -> %s\nSVG -> %s' % (CSV_OUT, SVG_OUT))
