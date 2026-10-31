# -*- coding: utf-8 -*-
"""修正 2 笔金额差额: 账本记原价, 支付宝实付(立减/红包)不同
源: 核对_金额不符疑似同笔.csv (日期, 支付宝金额, 账本金额, 账本分类)
目标: 数据\账本.xlsx 中对应记录的 金额/原始金额/系统金额
"""
import os, csv, re, zipfile, shutil
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA = os.path.join(BASE, '数据')
LIST = os.path.join(BASE, '清单')
BOOK = os.path.join(DATA, '账本.xlsx')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

fuzzy = list(csv.reader(open(os.path.join(LIST, '核对_金额不符疑似同笔.csv'), encoding='utf-8-sig')))[1:]
# 列: 日期,支付宝时间,支付宝金额,支付宝对方,商品说明,账本时间,账本金额,账本分类,账本备注,差额,相似度

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)

def col_of(r):
    m = re.fullmatch(r'([A-Z]+)(\d+)', r or '')
    if not m:
        return None, None
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col - 1, int(m.group(2))

# 索引: (date, cat, amount_str) -> 行元素, 同时记录候选数以便冲突告警
idx = {}
for row in sd.findall('{%s}row' % NS):
    d = cat = amt = None
    for c in row.findall('{%s}c' % NS):
        col, _ = col_of(c.get('r'))
        if col is None:
            continue
        v = c.find('{%s}is/{%s}t' % (NS, NS))
        if v is None:
            v = c.find('{%s}v' % NS)
        t = v.text if v is not None else None
        if col == 7:
            d = t
        elif col == 1:
            cat = t
        elif col == 4:
            amt = t
    if d is not None:
        idx.setdefault((d, cat, amt), []).append(row)

def set_num(c, val):
    for child in list(c):
        c.remove(child)
    if 't' in c.attrib:
        del c.attrib['t']
    vv = etree.SubElement(c, '{%s}v' % NS)
    vv.text = val

def set_str(c, val):
    for child in list(c):
        c.remove(child)
    c.set('t', 'inlineStr')
    isel = etree.SubElement(c, '{%s}is' % NS)
    tt = etree.SubElement(isel, '{%s}t' % NS)
    tt.text = val

fixed = 0
for f in fuzzy:
    fd = f[0]
    fnew = '%g' % float(f[2])          # 支付宝实付
    famt_b = '%g' % float(f[6])        # 账本原价
    fcat = f[7]
    key = (fd, fcat, famt_b)
    rows = idx.get(key)
    if not rows:
        print('未找到:', key)
        continue
    if len(rows) > 1:
        print('冲突(多条):', key, '跳过')
        continue
    row = rows[0]
    for c in row.findall('{%s}c' % NS):
        col, _ = col_of(c.get('r'))
        if col == 4:
            set_str(c, fnew)
        elif col == 31:
            set_num(c, fnew)
        elif col == 33:
            set_num(c, fnew)
    fixed += 1
    print('已修正 %s %s -> %s (%s)' % (fd, famt_b, fnew, fcat))

new_sheet = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
tmp = BOOK + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = new_sheet if item.filename == 'xl/worksheets/sheet2.xml' else z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, BOOK)
print('完成, 修正 %d 笔' % fixed)
