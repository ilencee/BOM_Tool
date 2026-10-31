# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
TARGET = '950840086398763009___defaultOwner__'
def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1
for PATH in (r'数据\_t_norm.xlsx', r'数据\备份\账本_20261017_分类修正前.xlsx'):
    z = zipfile.ZipFile(PATH)
    root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
    sd = root.find('{%s}sheetData' % NS)
    for row in sd.findall('{%s}row' % NS):
        cells = {}
        for c in row.findall('{%s}c' % NS):
            m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
            if m:
                cells[colnum(m.group(1))] = c
        if cells.get(12) is not None and cells[12].find('{%s}is' % NS) is not None:
            t = ''.join(x.text or '' for x in cells[12].iter('{%s}t' % NS))
            if t == TARGET:
                print('=== %s row r=%s ===' % (PATH, row.get('r')))
                # 打印所有 cell 的 r 与内容(截断)
                for ci in sorted(cells):
                    c = cells[ci]
                    ref = c.get('r')
                    is_ = c.find('{%s}is' % NS)
                    v = c.find('{%s}v' % NS)
                    val = (''.join(x.text or '' for x in is_.iter('{%s}t' % NS)) if is_ is not None else (v.text if v is not None else ''))
                    print('  col%d r=%s t=%s val=%r' % (ci, ref, c.get('t'), val[:30]))
                break
