# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
PATH = r'数据\_t_norm.xlsx'
z = zipfile.ZipFile(PATH)
raw = z.read('xl/worksheets/sheet2.xml')

# 我的 _dump_row 方式
root = etree.fromstring(raw)
sd = root.find(NS + 'sheetData')
for row in sd.findall(NS + 'row'):
    refs = [c.get('r') for c in row.findall(NS + 'c')]
    if 'M1197' in refs:
        print('我的findall refs count =', len(refs))
        print('最后5个 refs =', refs[-5:])
        print('含 W1197?', 'W1197' in refs)
        break

# 模仿 fastbook: sd.iter(row) + findall(_C)
print('--- fastbook 方式 ---')
for row in sd.iter(NS + 'row'):
    refs = [c.get('r') for c in row.findall(NS + 'c')]
    if 'M1197' in refs:
        print('fastbook findall refs count =', len(refs))
        print('最后5个 refs =', refs[-5:])
        print('含 W1197?', 'W1197' in refs)
        break
