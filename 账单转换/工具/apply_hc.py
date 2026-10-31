# -*- coding: utf-8 -*-
"""应用 建议_分类修正.csv 中 置信度=high 的分类更正(按 source_uid 精确匹配)
只改 分类(B) 与 子分类(C); 同时记入 改动日志_分类更正.csv
"""
import os, csv, zipfile, shutil, re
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
SUG = os.path.join(BASE, '_tmp', '建议_分类修正.csv')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

def col_letter(idx):
    s = ''
    idx += 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s

def cmatch(r):
    m = re.fullmatch(r'([A-Z]+)(\d+)', r or '')
    if not m:
        return None, None
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col - 1, int(m.group(2))

rows = list(csv.reader(open(SUG, encoding='utf-8-sig')))[1:]
hc = [r for r in rows if len(r) > 9 and r[9] == 'high']
print('高置信建议 %d 条' % len(hc))

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)

uid2row = {}
for row in sd.findall('{%s}row' % NS):
    for c in row.findall('{%s}c' % NS):
        col, _ = cmatch(c.get('r'))
        if col == 12:  # M = source_uid
            v = c.find('{%s}is/{%s}t' % (NS, NS))
            if v is None:
                v = c.find('{%s}v' % NS)
            uid2row[v.text if v is not None else None] = row

def get_cell(row, col):
    for c in row.findall('{%s}c' % NS):
        cc, _ = cmatch(c.get('r'))
        if cc == col:
            v = c.find('{%s}is/{%s}t' % (NS, NS))
            if v is None:
                v = c.find('{%s}v' % NS)
            return c, (v.text if v is not None else None)
    return None, None

def set_cell(row, col, val):
    c, old = get_cell(row, col)
    if c is None:
        c = etree.SubElement(row, '{%s}c' % NS)
        c.set('r', col_letter(col) + row.get('r'))
    for child in list(c):
        c.remove(child)
    c.set('t', 'inlineStr')
    isel = etree.SubElement(c, '{%s}is' % NS)
    tt = etree.SubElement(isel, '{%s}t' % NS)
    tt.text = val

log = []
applied = 0
for r in hc:
    uid, new_cat, new_sub = r[0], r[7], r[8]
    row = uid2row.get(uid)
    if row is None:
        print('未找到 uid:', uid)
        continue
    c1, old_cat = get_cell(row, 1)
    c2, old_sub = get_cell(row, 2)
    changed = False
    if old_cat != new_cat:
        set_cell(row, 1, new_cat)
        log.append(['分类更正', uid, r[1], '分类', old_cat, new_cat])
        changed = True
    if (old_sub or '') != (new_sub or ''):
        set_cell(row, 2, new_sub)
        log.append(['子分类更正', uid, r[1], '子分类', old_sub, new_sub])
        changed = True
    if changed:
        applied += 1
        print('已更正 %s %s/%s -> %s/%s' % (r[1], old_cat, old_sub, new_cat, new_sub))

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

with open(os.path.join(LIST, '改动日志_分类更正.csv'), 'a', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerows(log)
print('实际更正 %d 条, 日志追加 %d 行' % (applied, len(log)))
