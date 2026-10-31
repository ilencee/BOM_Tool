# -*- coding: utf-8 -*-
"""
结构修复: 使 账本_历史_秒级去重_2625条.xlsx 与原始导出结构一致(可被App导入)
1. Records 行号重编号为连续(消除删行断点)
2. 修正 dimension
3. 同步 _Manifest.records_count
4. 重映射 Attachments.cell_reference (BA<old> -> BA<new>)
5. 重映射 drawing1.xml 图片锚点行号
用法: python repair.py [文件路径]
"""
import sys, os, zipfile, shutil, re
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TARGET = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, '数据', '账本_历史_秒级去重_2625条.xlsx')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'

z = zipfile.ZipFile(TARGET)

# ---------- 1. Records 重编号 + 建立映射 ----------
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
rows = sd.findall('{%s}row' % NS)
old2new = {}
for i, row in enumerate(rows, start=1):
    old = int(row.get('r'))
    old2new[old] = i
    row.set('r', str(i))
n_records = len(rows) - 1          # 去掉表头
# dimension
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % len(rows))
print('Records 重编号: %d 行(表头+%d 记录), 断点已消除' % (len(rows), n_records))

# ---------- 2. Attachments cell_reference 重映射 ----------
root16 = etree.fromstring(z.read('xl/worksheets/sheet16.xml'))
remapped = 0
for row in root16.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    for c in row.findall('{%s}c' % NS):
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        if t is not None and t.text:
            m = re.fullmatch(r'BA(\d+)', t.text.strip())
            if m:
                old_rn = int(m.group(1))
                new_rn = old2new.get(old_rn)
                if new_rn and new_rn != old_rn:
                    t.text = 'BA%d' % new_rn
                    remapped += 1
print('Attachments 引用重映射: %d 个' % remapped)

# ---------- 3. drawing 锚点行号重映射 ----------
draw = etree.fromstring(z.read('xl/drawings/drawing1.xml'))
anchor_fixed = 0
for anchor in draw.findall('{%s}twoCellAnchor' % XDR):
    for tag in ('from', 'to'):
        el = anchor.find('{%s}%s' % (XDR, tag))
        if el is None:
            continue
        row_el = el.find('{%s}row' % XDR)
        if row_el is not None and row_el.text is not None:
            old0 = int(row_el.text)               # 0-based
            old1 = old0 + 1
            new1 = old2new.get(old1)
            if new1 is None:                       # 指向已删行: 吸附到 from 行
                frm = anchor.find('{%s}from/{%s}row' % (XDR, XDR))
                new1 = old2new.get(int(frm.text) + 1, old1)
            if new1 - 1 != old0:
                row_el.text = str(new1 - 1)
                anchor_fixed += 1
print('drawing 锚点行号修正: %d 个' % anchor_fixed)

# ---------- 4. _Manifest.records_count 同步 ----------
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
count_updated = False
for row in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = row.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(n_records)
                count_updated = True
print('_Manifest.records_count -> %d %s' % (n_records, 'OK' if count_updated else '未找到!'))

# ---------- 5. 重打包 ----------
new_parts = {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet16.xml': etree.tostring(root16, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/drawings/drawing1.xml': etree.tostring(draw, xml_declaration=True, encoding='UTF-8', standalone=True),
}
tmp = TARGET + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = new_parts.get(item.filename) or z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, TARGET)
print('已写回:', TARGET)
