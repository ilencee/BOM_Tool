# -*- coding: utf-8 -*-
r"""把账本「时间」能精确到秒的都补到秒（只改时间列）。

数据源里带秒的: 支付宝 2023-10~2025-09 历史导出、微信、抖音。
支付宝 2025-10~2026-09 的导出只有分钟, 补不了。

匹配口径: 同日期 + 同金额 + 同方向, 且平台候选的 HH:MM 与账本一致;
候选唯一才写, 多笔候选(同分钟同额)跳过不猜。

目标格式: HH:MM:SSZ（本地时间 + 字面 Z, 与既有脚本写入格式一致）。

用法:
    python apply_seconds.py            # 预览
    set APPLY=1 && python apply_seconds.py
"""
import os, re, sys, csv, zipfile, shutil, time
from collections import defaultdict
from datetime import datetime, timedelta
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS
COL_TIME = 8            # I 列

# (日期, 金额) -> set[(HH:MM:SS, 方向)]；用日期+金额建桶, 里面再按分钟和方向筛
pool = defaultdict(set)


def add(date, hms, amount, direction):
    if direction in ('支出', '收入'):
        pool[(date, round(float(amount), 2))].add((hms, direction))


# ---------- 支付宝(带秒的历史导出) ----------
ali = os.path.join(BASE, '回单', '支付宝')
for fn in sorted(os.listdir(ali)):
    if not fn.lower().endswith('.csv'):
        continue
    txt = open(os.path.join(ali, fn), encoding='gbk', errors='replace').read()
    n = 0
    for line in txt.splitlines():
        m = re.match(r'(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2}),', line)
        if not m:
            continue
        c = [x.strip().strip('"').strip('\t') for x in line.split(',')]
        if len(c) < 7:
            continue
        try:
            amt = float(c[6])
        except ValueError:
            continue
        add(m.group(1), m.group(2), amt, c[5])
        n += 1
    if n:
        print('支付宝 %s: 带秒 %d 行' % (fn, n))

# ---------- 抖音 ----------
for fn in sorted(os.listdir(LIST)):
    if not re.match(r'回单_抖音_.*\.csv$', fn):
        continue
    n = 0
    for r in csv.DictReader(open(os.path.join(LIST, fn), encoding='utf-8-sig')):
        t = str(r.get('交易时间') or '')
        m = re.match(r'(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2})', t)
        if not m:
            continue
        try:
            amt = float(r.get('金额（元）') or r.get('金额') or 0)
        except ValueError:
            continue
        add(m.group(1), m.group(2), amt, r.get('收支'))
        n += 1
    print('抖音 %s: 带秒 %d 行' % (fn, n))

# ---------- 微信(UTC → +8h) ----------
try:
    import openpyxl
    wx = os.path.join(BASE, '回单', '微信')
    for fn in os.listdir(wx):
        if not fn.lower().endswith('.xlsx'):
            continue
        wb = openpyxl.load_workbook(os.path.join(wx, fn), read_only=True, data_only=True)
        vals = list(wb.active.iter_rows(values_only=True))
        wb.close()
        hi = next((i for i, v in enumerate(vals) if v and any(str(x) == '交易时间' for x in v if x)), None)
        if hi is None:
            continue
        h = [str(x) if x is not None else '' for x in vals[hi]]
        c_io, c_amt = h.index('收/支'), h.index('金额(元)')
        n = 0
        for v in vals[hi + 1:]:
            if not v or len(v) <= max(c_io, c_amt):
                continue
            t = v[0]
            if isinstance(t, (int, float)):
                dt = datetime(1899, 12, 30) + timedelta(days=float(t)) + timedelta(hours=8)
            elif isinstance(t, datetime):
                dt = t + timedelta(hours=8)
            else:
                try:
                    dt = datetime.strptime(str(t)[:19], '%Y-%m-%d %H:%M:%S') + timedelta(hours=8)
                except ValueError:
                    continue
            try:
                amt = float(str(v[c_amt]).replace('¥', '').replace('￥', '').strip())
            except ValueError:
                continue
            add(dt.strftime('%Y-%m-%d'), dt.strftime('%H:%M:%S'), amt, str(v[c_io]))
            n += 1
        print('微信 %s: 带秒 %d 行' % (fn, n))
except ImportError:
    pass

print('\n平台秒级索引: %d 个 (日期,金额) 桶, %d 个时间点' % (
    len(pool), sum(len(v) for v in pool.values())))

# ---------- 账本 ----------
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '时间', '金额', '收支', 'source_uid'])
hdr = rows[0]
ix = {n: hdr.index(n) for n in ['日期', '时间', '金额', '收支', 'source_uid']}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


plan, ambiguous, none, already, malformed = [], [], 0, 0, []
for idx, r in enumerate(rows[1:], start=2):
    d, t, io = g(r, '日期')[:10], g(r, '时间'), g(r, '收支')
    if not d:
        continue
    m = re.fullmatch(r'(\d{1,2}):(\d{2})(?::(\d{2}))?Z?', t)
    if not m:
        malformed.append((d, t, g(r, 'source_uid')[:12]))
        continue
    hh, mm, ss = int(m.group(1)), m.group(2), m.group(3)
    hm = '%02d:%s' % (hh, mm)
    try:
        amt = round(float(g(r, '金额') or 0), 2)
    except ValueError:
        continue
    cands = [hms for (hms, dir_) in pool.get((d, amt), ()) if hms[:5] == hm and dir_ == io]
    if len(cands) == 1:                      # 平台有秒 → 用平台
        new = cands[0]
    elif ss is not None:                     # 已有秒 → 只规范格式(去 Z / 补前导零)
        new = '%s:%s' % (hm, ss)
    elif hh < 10:                            # 无秒, 但小时是单位数 → 补零
        new = hm
    else:
        new = None
        none += 1
    if len(cands) > 1:
        ambiguous.append((d, t, amt, len(cands)))
    if new and new != t:
        if ss is not None:
            already += 1
        plan.append((d, t, new, amt, g(r, 'source_uid'), idx))

print('账本: 可写入 %d 笔(其中原已有秒、仅规范化 %d), 同分钟多候选 %d, 无秒级来源 %d, 格式异常 %d' % (
    len(plan), already, len(ambiguous), none, len(malformed)))
for x in plan[:15]:
    print('  %s %s → %s  %8.2f  %s' % (x[0], x[1], x[2], x[3], x[4][:14]))
if len(plan) > 15:
    print('  ... 共 %d 笔' % len(plan))
if malformed:
    print('格式异常:', malformed[:10])

if not APPLY:
    print('\n(预览; 写账本: set APPLY=1 && python apply_seconds.py)')
    sys.exit(0)

# ---------- 写 ----------
# 这个账本的字符串全是 inlineStr(没有 sharedStrings.xml), 所以直接改 <is><t>。
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find(U + 'sheetData')
rows_el = sd.findall(U + 'row')
# 读出来的 rows 与 XML <row> 一一对应(表头=第 1 行) → 直接用行号定位, 最稳
assert len(rows_el) == len(rows), '行数不一致: XML %d / 读取 %d' % (len(rows_el), len(rows))

for p in plan:
    rn = p[5]
    row = rows_el[rn - 1]
    assert row.get('r') == str(rn), '行号错位 r=%s 期望 %s' % (row.get('r'), rn)
    c = row.find('%sc[@r="I%s"]' % (U, rn))
    if c is None:
        c = etree.SubElement(row, '%sc' % U)
        c.set('r', 'I%d' % rn)
    for ch in list(c):
        c.remove(ch)
    c.set('t', 'inlineStr')
    is_el = etree.SubElement(c, U + 'is')
    t_el = etree.SubElement(is_el, U + 't')
    t_el.text = p[2]

if BOOK == REAL:
    bak = os.path.join(DATA, '账本.xlsx.bak_秒_%s' % time.strftime('%Y%m%d_%H%M%S'))
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
})
print('已写入时间 %d 笔' % len(plan))
