# -*- coding: utf-8 -*-
r"""修正被多加 8 小时的记录（微信回单时间本来就是本地时间，不需要 +8）。

判定: 账本某行 (日期+时间) 减去 8 小时, 恰好等于微信回单里同金额同方向的一条记录。
满足且候选唯一才改。改 日期 + 时间 两列(时间取微信的秒级值)。

用法:
    python apply_wx_tz.py            # 预览
    set APPLY=1 && python apply_wx_tz.py
"""
import os, sys, zipfile, shutil, time
from collections import defaultdict
from datetime import datetime, timedelta
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(BASE, '数据')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS
COL_DATE, COL_TIME = 7, 8

# 微信回单: (金额, 方向) -> [datetime(本地)]
try:
    import openpyxl
except ImportError:
    sys.exit('需要 openpyxl')
wx = os.path.join(BASE, '回单', '微信')
pool = defaultdict(list)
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
    for v in vals[hi + 1:]:
        if not v or len(v) <= max(c_io, c_amt):
            continue
        t = v[0]
        if isinstance(t, datetime):
            dt = t
        elif isinstance(t, (int, float)):
            dt = datetime(1899, 12, 30) + timedelta(days=float(t))
        else:
            try:
                dt = datetime.strptime(str(t)[:19], '%Y-%m-%d %H:%M:%S')
            except ValueError:
                continue
        try:
            amt = round(float(str(v[c_amt]).replace('¥', '').replace('￥', '').strip()), 2)
        except ValueError:
            continue
        io = str(v[c_io])
        if io in ('支出', '收入'):
            pool[(amt, io)].append(dt)
print('微信回单: %d 个 (金额,方向) 桶, %d 条' % (len(pool), sum(len(v) for v in pool.values())))

rows = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '时间', '金额', '收支', '备注', 'source_uid'])
hdr = rows[0]
ix = {n: hdr.index(n) for n in ['日期', '时间', '金额', '收支', '备注', 'source_uid']}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


plan, amb, no = [], 0, 0
for idx, r in enumerate(rows[1:], start=2):
    d, t, io = g(r, '日期')[:10], g(r, '时间'), g(r, '收支')
    if not d or io not in ('支出', '收入'):
        continue
    try:
        amt = round(float(g(r, '金额') or 0), 2)
    except ValueError:
        continue
    try:
        cur = datetime.strptime('%s %s' % (d, t[:8]), '%Y-%m-%d %H:%M:%S')
    except ValueError:
        continue
    expect = cur - timedelta(hours=8)
    cands = [x for x in pool.get((amt, io), ()) if x == expect]
    if len(cands) == 1:
        plan.append((d, t, expect.strftime('%Y-%m-%d'), expect.strftime('%H:%M:%S'), amt, g(r, 'source_uid'), idx))
    elif len(cands) > 1:
        amb += 1
    else:
        no += 1

print('可修正 %d 笔, 多候选 %d, 不符合 %d' % (len(plan), amb, no))
for p in plan[:12]:
    print('  %s %s → %s %s  %8.2f  %s' % (p[0], p[1], p[2], p[3], p[4], p[5][:14]))
if len(plan) > 12:
    print('  ... 共 %d 笔' % len(plan))
if not APPLY:
    print('\n(预览; 写账本: set APPLY=1 && python apply_wx_tz.py)')
    sys.exit(0)

# ---------- 写 ----------
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
rows_el = root.find(U + 'sheetData').findall(U + 'row')
assert len(rows_el) == len(rows), '行数不一致 %d/%d' % (len(rows_el), len(rows))


def set_text(row, col, rn, val):
    letter = ''
    i = col + 1
    while i:
        i, r = divmod(i - 1, 26)
        letter = chr(65 + r) + letter
    c = row.find('%sc[@r="%s%s"]' % (U, letter, rn))
    if c is None:
        c = etree.SubElement(row, '%sc' % U)
        c.set('r', '%s%s' % (letter, rn))
    for ch in list(c):
        c.remove(ch)
    c.set('t', 'inlineStr')
    is_el = etree.SubElement(c, U + 'is')
    t_el = etree.SubElement(is_el, U + 't')
    t_el.text = val


for p in plan:
    rn = p[6]
    row = rows_el[rn - 1]
    assert row.get('r') == str(rn), '行号错位 %s/%s' % (row.get('r'), rn)
    set_text(row, COL_DATE, rn, p[2])
    set_text(row, COL_TIME, rn, p[3])

bak = os.path.join(DATA, '账本.xlsx.bak_微信时区_%s' % time.strftime('%Y%m%d_%H%M%S'))
if BOOK == REAL:
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('已修正 %d 笔' % len(plan))
