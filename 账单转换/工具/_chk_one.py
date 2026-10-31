# -*- coding: utf-8 -*-
import sys, re
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import zipfile
from lxml import etree
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

TARGET = '950840086398763009___defaultOwner__'
z = zipfile.ZipFile(r'数据\_t_norm.xlsx')
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
# 列: 12=source_uid(M), 22=account_id(W), 5=账户(F)
def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1
found = 0
for row in sd.findall('{%s}row' % NS):
    cells = {}
    for c in row.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m:
            col = colnum(m.group(1))
            t = c.get('t')
            if t == 'inlineStr':
                v = c.find('{%s}is' % NS)
                val = ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
            else:
                v = c.find('{%s}v' % NS)
                val = v.text if v is not None else ''
            cells[col] = val
    if cells.get(12) == TARGET:
        found += 1
        print('找到行 r=%s: 账户=%r account_id=%r' % (row.get('r'), cells.get(5), cells.get(22)))
        break
print('命中行数:', found)
