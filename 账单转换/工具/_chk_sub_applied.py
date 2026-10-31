# -*- coding: utf-8 -*-
import sys, re, zipfile, csv
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
PATH = r'数据\账本.xlsx'

def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n - 1

# 复核 CSV: uid, 现分类, 建议子分类, 复核结论, 理由
rows = list(csv.reader(open(r'清单\建议_子分类补全_复核.csv', encoding='utf-8-sig')))
applied = [(r[0], r[1], r[2]) for r in rows[1:] if r[3].startswith('采纳')]
print('复核CSV中采纳条数:', len(applied))

# 当前账本: 建 uid -> (子分类, 分类)
z = zipfile.ZipFile(PATH)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
uid2 = {}
row2 = {}
for row in sd.findall('{%s}row' % NS):
    cells = {}
    for c in row.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m:
            ci = colnum(m.group(1))
            t = c.get('t')
            if t == 'inlineStr':
                v = c.find('{%s}is' % NS)
                val = ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
            else:
                v = c.find('{%s}v' % NS)
                val = v.text if v is not None else ''
            cells[ci] = val
    uid2[cells.get(12)] = (cells.get(2), cells.get(1))   # 子分类(col2), 分类(col1)
    row2[cells.get(12)] = cells

ok = wrong = missing = 0
for uid, exp_cat, exp_sub in applied:
    cur = uid2.get(uid)
    if cur is None:
        missing += 1
        continue
    cur_sub, cur_cat = cur
    if cur_sub == exp_sub:
        ok += 1
    else:
        wrong += 1
        if wrong <= 10:
            print('  错/缺: uid=%s 期望子=%s 实际子=%r 分类=%r' % (uid[:12], exp_sub, cur_sub, cur_cat))
print('结果: 正确=%d 错或空=%d uid缺失=%d' % (ok, wrong, missing))
