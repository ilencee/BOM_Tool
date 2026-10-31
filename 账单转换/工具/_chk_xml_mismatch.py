# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

PATH = sys.argv[1] if len(sys.argv) > 1 else r'数据\_t_norm.xlsx'
z = zipfile.ZipFile(PATH)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)

def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1

def cell_val(c):
    t = c.get('t')
    if t == 'inlineStr':
        v = c.find('{%s}is' % NS)
        return ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
    v = c.find('{%s}v' % NS)
    return v.text if v is not None else ''

def read_row(row):
    cells = {}
    for c in row.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m:
            cells[colnum(m.group(1))] = cell_val(c)
    return cells

from collections import Counter
c = Counter()
tot = 0
for row in sd.findall('{%s}row' % NS):
    d = read_row(row)
    if not d.get(0):   # 日期(col0) 空 -> 跳过非记录行
        continue
    tot += 1
    a, b = d.get(3), d.get(18)      # 分类 / category_name
    s, t = d.get(4), d.get(20)      # 子分类 / subcategory_name
    ac, an, ai = d.get(5), d.get(23), d.get(22)  # 账户 / account_name / account_id
    if a and b and a != b:
        c['cat'] += 1
    if s and t and s != t:
        c['sub'] += 1
    if ac and an and ac != an:
        c['acc'] += 1
    if ac and not ai:
        c['accid'] += 1
print('文件 %s' % PATH)
print('总记录(有日期):', tot, '| 类型计数:', dict(c))
