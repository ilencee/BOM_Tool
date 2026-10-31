# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
sys.path.insert(0, '工具')
import fastbook

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
PATH = r'数据\_t_norm.xlsx'
TARGET = None  # 找一条被 fastbook 漏掉 account_id 的记录

def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1

# direct xml
z = zipfile.ZipFile(PATH)
raw = z.read('xl/worksheets/sheet2.xml')
root = etree.fromstring(raw)
sd = root.find('{%s}sheetData' % NS)
xml_uid = {}
xml_aid = {}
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
    xml_uid[cells.get(12)] = row.get('r')
    xml_aid[cells.get(12)] = cells.get(22)

# fastbook
recs = fastbook.read_sheet(PATH, 'Records', keep_names=['source_uid', '账户', 'account_id'])
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')

dropped = []
for r in recs[1:]:
    u = g(r, 'source_uid')
    if not u:
        continue
    fb = g(r, 'account_id')
    xm = xml_aid.get(u)
    if xm and not fb:
        dropped.append((u, xml_uid.get(u), xm))
print('fastbook 漏掉 account_id 的记录数:', len(dropped))
for u, rn, xm in dropped[:5]:
    print('  uid=%s row_r=%s xml_aid=%s' % (u, rn, xm[:25]))
