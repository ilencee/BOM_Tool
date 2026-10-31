# -*- coding: utf-8 -*-
"""
修复单元格引用: 行重编号后, 单元格 r 属性的行号部分必须与所在行一致
(repair.py 重编号了行但漏了单元格引用, 导致严格解析器按引用定位时错位)
"""
import os, sys, zipfile, shutil, re
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TARGET = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, '数据', '账本_历史_秒级去重_2625条.xlsx')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

z = zipfile.ZipFile(TARGET)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
fixed = 0
for row in sd.findall('{%s}row' % NS):
    rn = row.get('r')
    for c in row.findall('{%s}c' % NS):
        ref = c.get('r')
        if not ref:
            continue
        m = re.fullmatch(r'([A-Z]+)(\d+)', ref)
        if m and m.group(2) != rn:
            c.set('r', '%s%s' % (m.group(1), rn))
            fixed += 1
print('单元格引用修正: %d 个' % fixed)

new_sheet = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
tmp = TARGET + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = new_sheet if item.filename == 'xl/worksheets/sheet2.xml' else z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, TARGET)
print('已写回:', TARGET)
