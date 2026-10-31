# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
sys.path.insert(0, '工具')
import fastbook

TARGET = '950840086398763009___defaultOwner__'
PATH = r'数据\_t_norm.xlsx'

# --- fastbook read ---
recs = fastbook.read_sheet(PATH, 'Records', keep_names=['source_uid', '账户', 'account_id'])
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')
for r in recs[1:]:
    if g(r, 'source_uid') == TARGET:
        print('fastbook: 账户=%r account_id=%r' % (g(r, '账户'), g(r, 'account_id')))
        break

# --- direct xml read ---
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1
z = zipfile.ZipFile(PATH)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
def cell_val(c):
    t = c.get('t')
    if t == 'inlineStr':
        v = c.find('{%s}is' % NS)
        return ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
    v = c.find('{%s}v' % NS)
    return v.text if v is not None else ''
for row in sd.findall('{%s}row' % NS):
    cells = {}
    for c in row.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m:
            cells[colnum(m.group(1))] = cell_val(c)
    if cells.get(12) == TARGET:
        print('directXML: 账户=%r account_id=%r' % (cells.get(5), cells.get(22)))
        break
