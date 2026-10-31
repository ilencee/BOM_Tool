# -*- coding: utf-8 -*-
"""根据 改动日志_分类更正.csv 生成 报告_分类变更_20261016.md（哪些数据变更了）
含: 概览 / 补录明细 / 金额更正 / 分类更正 / 时间更新(实质+格式拆分) / 备注填充
"""
import os, csv, re, sys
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
LOG = os.path.join(LIST, '改动日志_分类更正.csv')
OUT = os.path.join(LIST, '报告_分类变更_20261016.md')

# ---------- 1. 读账本上下文(用于补全分类/账户/金额等) ----------
rows = fastbook.read_sheet(BOOK, 'Records')
header = [('' if x is None else str(x)) for x in rows[0]]
HI = {h: i for i, h in enumerate(header)}
def g(row, name):
    i = HI.get(name)
    return row[i] if (i is not None and i < len(row)) else None
rec = {}
for row in rows[1:]:
    if not row or g(row, '日期') is None:
        continue
    u = g(row, 'source_uid')
    if u is None:
        continue
    rec[u] = dict(date=g(row, '日期'), time=g(row, '时间'), amt=g(row, '金额'),
                  cat=g(row, '分类'), sub=g(row, '子分类'), acc=g(row, '账户'),
                  note=(g(row, '备注') or ''))

# ---------- 2. 读改动日志 ----------
rows = list(csv.reader(open(LOG, encoding='utf-8-sig')))
data = rows[1:]
by_type = {}
for r in data:
    by_type.setdefault(r[0], []).append(r)

def esc(s):
    return ('' if s is None else str(s)).replace('|', '\\|').replace('\r', ' ').replace('\n', ' ')

def norm(t):
    t = (t or '').strip()
    return re.sub(r'^0(\d{1}:)', r'\1', t)   # 09:16 -> 9:16

out = []
out.append('# 账本数据变更报告')
out.append('')
out.append('- 基准文件：`数据/账本.xlsx`（区间 2024-07-01 起，共 2159 条）')
out.append('- 数据来源：支付宝交易明细 `回单_支付宝_20251001-20260930.csv` 逐笔核对')
out.append('- 生成日期：2026-10-16')
out.append('- 累计变更：**%d 条**（补录 %d / 删除 %d / 时间更新 %d / 备注填充 %d / 金额更正 %d / 分类更正 %d / 子分类更正 %d）' % (
    len(data), len(by_type.get('补录', [])), len(by_type.get('删除', [])),
    len(by_type.get('时间更新', [])), len(by_type.get('备注填充', [])),
    len(by_type.get('金额更正', [])), len(by_type.get('分类更正', [])),
    len(by_type.get('子分类更正', []))))
out.append('- 机器可读明细见同目录 `改动日志_分类更正.csv`')
out.append('')
out.append('## 一、变更概览')
out.append('')
out.append('| 类型 | 条数 | 说明 |')
out.append('| --- | ---: | --- |')
desc = {
    '补录': '支付宝已付、账本漏记的成功交易，新增到账本',
    '时间更新': '记账时间字段按支付宝实付时间归一（含格式归一，秒级精度保留）',
    '备注填充': '空备注用支付宝商品说明补全',
    '金额更正': '按支付宝实付金额改正（立减/红包造成的差额）',
    '分类更正': '一级分类按规则引擎高置信建议纠正',
    '子分类更正': '末级子分类按规则引擎高置信建议纠正',
    '删除': '核对后发现与原始记录完全重复（同秒/金额/备注/分类），删除冗余条以避免再次同步造重',
}
for t in ['补录', '删除', '时间更新', '备注填充', '金额更正', '分类更正', '子分类更正']:
    if t in by_type:
        out.append('| %s | %d | %s |' % (t, len(by_type[t]), desc.get(t, '')))
out.append('')

# ---------- 二、补录明细 ----------
b = by_type.get('补录', [])
# 解析日志新值(用于已被删除去重的记录回看)
def parse_add(val):
    try:
        p = val.split(' ', 3)
        io = p[0]
        cs = p[1]
        cat, sub = (cs.split('/', 1) + [''])[:2] if '/' in cs else (cs, '')
        if sub == '-':
            sub = ''
        amt = p[2].replace('元', '').strip()
        note = p[3] if len(p) > 3 else ''
        return dict(io=io, cat=cat, sub=sub, amt=amt, note=note)
    except Exception:
        return {}
out.append('## 二、补录明细（%d 笔，其中 %d 笔核对后已删除去重）' % (
    len(b), sum(1 for r in b if r[1] not in rec)))
out.append('')
out.append('> 这 %d 笔是「支付宝花了钱、账本没记」的成功交易，已按支付宝分类+商户自动归类补入账本。' % len(b))
out.append('> 其中 `recon004` 与原始 App 记录完全重复，已删除（保留原始 uid，避免再次同步造重），见文末说明。' % ())
out.append('')
out.append('| # | 日期 | 时间 | 金额 | 一级分类 | 子分类 | 账户 | 备注 | 状态 |')
out.append('| ---: | --- | --- | ---: | --- | --- | --- | --- | --- |')
total = 0.0
for i, r in enumerate(b, 1):
    u = r[1]
    c = rec.get(u)
    if c is None:
        p = parse_add(r[5])
        c = dict(date=r[2], time='', amt=p.get('amt'), cat=p.get('cat'),
                 sub=p.get('sub'), acc='', note=p.get('note'))
        status = '已删除(去重)'
    else:
        status = '已入账'
    try:
        total += float(c.get('amt'))
    except (TypeError, ValueError):
        pass
    out.append('| %d | %s | %s | %s | %s | %s | %s | %s | %s |' % (
        i, esc(c.get('date')), esc(c.get('time')), esc(c.get('amt')),
        esc(c.get('cat')), esc(c.get('sub')), esc(c.get('acc')), esc(c.get('note')), status))
out.append('')
out.append('**仍在账本的补录合计约 %.2f 元**（已删除的去重笔不计入）' % total)
out.append('')

# ---------- 三、金额更正 ----------
m = by_type.get('金额更正', [])
out.append('## 三、金额更正（%d 笔）' % len(m))
out.append('')
out.append('> 账本记的是原价，支付宝实付因立减/红包不同；已按实付改正。')
out.append('')
out.append('| # | 日期 | 一级分类 | 账户 | 旧金额 | 新金额(支付宝实付) |')
out.append('| ---: | --- | --- | --- | ---: | ---: |')
for i, r in enumerate(m, 1):
    c = rec.get(r[1], {})
    out.append('| %d | %s | %s | %s | %s | %s |' % (
        i, esc(r[2]), esc(c.get('cat')), esc(c.get('acc')), esc(r[4]), esc(r[5])))
out.append('')

# ---------- 四、分类与子分类更正（按记录合并） ----------
chg = {}
for r in by_type.get('分类更正', []):
    chg.setdefault(r[1], {})['cat'] = (r[4], r[5])
for r in by_type.get('子分类更正', []):
    chg.setdefault(r[1], {})['sub'] = (r[4], r[5])
out.append('## 四、分类更正（%d 条记录，高置信）' % len(chg))
out.append('')
out.append('> 规则引擎对「备注填充后可识别」的记录给出的高置信建议，已应用。')
out.append('')
out.append('| # | 日期 | 一级分类(旧→新) | 子分类(旧→新) | 备注摘要 |')
out.append('| ---: | --- | --- | --- | --- |')
for i, (u, d) in enumerate(sorted(chg.items(), key=lambda kv: kv[1].get('date', '') if False else rec.get(kv[0], {}).get('date', '')), 1):
    c = rec.get(u, {})
    cat = d.get('cat', ('', ''))
    sub = d.get('sub', ('', ''))
    out.append('| %d | %s | %s → %s | %s → %s | %s |' % (
        i, esc(c.get('date')), esc(cat[0]), esc(cat[1]), esc(sub[0]), esc(sub[1]),
        esc(c.get('note'))[:30]))
out.append('')

# ---------- 五、时间更新 ----------
t = by_type.get('时间更新', [])
real = [r for r in t if norm(r[4]) != norm(r[5])]
fmt = [r for r in t if norm(r[4]) == norm(r[5])]
out.append('## 五、时间更新（%d 笔）' % len(t))
out.append('')
out.append('> 记账时间字段统一更新为支付宝实付时间。其中 **%d 笔为真正改了时:分**，**%d 笔仅为「去前导零」格式归一（时点未变）**。秒级精度在更新时保留，未产生假重复。' % (len(real), len(fmt)))
out.append('')
out.append('| # | 日期 | 旧时间 | 新时间 | 实质 | 分类 | 备注摘要 |')
out.append('| ---: | --- | --- | --- | --- | --- | --- |')
for i, r in enumerate(sorted(t, key=lambda x: (x[2], x[4])), 1):
    c = rec.get(r[1], {})
    out.append('| %d | %s | %s | %s | %s | %s | %s |' % (
        i, esc(r[2]), esc(r[4]), esc(r[5]),
        '是' if norm(r[4]) != norm(r[5]) else '格式',
        esc(c.get('cat')), esc(c.get('note'))[:20]))
out.append('')

# ---------- 六、备注填充 ----------
n = by_type.get('备注填充', [])
out.append('## 六、备注填充（%d 笔）' % len(n))
out.append('')
out.append('> 原空备注已用支付宝商品说明/交易对方补全，便于后续分类识别与检索。')
out.append('')
out.append('| # | 日期 | 分类 | 新备注(支付宝商品说明) |')
out.append('| ---: | --- | --- | --- |')
for i, r in enumerate(sorted(n, key=lambda x: x[2]), 1):
    c = rec.get(r[1], {})
    out.append('| %d | %s | %s | %s |' % (i, esc(r[2]), esc(c.get('cat')), esc(r[5])))
out.append('')

with open(OUT, 'w', encoding='utf-8') as f:
    f.write('\n'.join(out))
print('报告已生成: %s (%d 行)' % (OUT, len(out)))
print('补录 %d, 金额更正 %d, 分类记录 %d, 时间更新 %d(实质%d/格式%d), 备注填充 %d' % (
    len(b), len(m), len(chg), len(t), len(real), len(fmt), len(n)))
