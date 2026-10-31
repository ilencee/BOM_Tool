# -*- coding: utf-8 -*-
r"""
修复时间更新副作用: occurred_at_utc 的秒数被抹成:00, 导致同分钟不同秒的记录碰撞成假重复
修复: 对改动日志中的286条, 用"支付宝的时:分 + 原始记录秒"重组 occurred_at_utc
原始秒数来源: 数据\账本_历史_秒级去重_2625条.xlsx (过滤前文件, 记录未被改过)
"""
import os, csv, re, zipfile, shutil
from datetime import datetime, timedelta
from lxml import etree
import openpyxl

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA = os.path.join(BASE, '数据')
LIST = os.path.join(BASE, '清单')
BOOK = os.path.join(DATA, '账本.xlsx')
ORIG = os.path.join(DATA, '账本_历史_秒级去重_2625条.xlsx')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

# 1. 改动日志中时间更新的 uid -> (日期, 新时间)
updates = {}
for r in csv.reader(open(LIST + r'\改动日志_分类更正.csv', encoding='utf-8-sig')):
    if r and r[0] == '时间更新':
        updates[r[1]] = (r[2], r[5])
print('时间更新记录 %d 条' % len(updates))

# 2. 原始 occurred_at_utc(从未改动的过滤前文件取)
wb = openpyxl.load_workbook(ORIG, read_only=True, data_only=True)
ws = wb['Records']
it = ws.iter_rows(values_only=True)
h = list(next(it))
UI, OI = h.index('source_uid'), h.index('occurred_at_utc')
orig_occ = {}
for row in it:
    if row and row[UI] is not None:
        orig_occ[str(row[UI])] = str(row[OI] or '')
wb.close()
print('原始occurred_at_utc索引 %d 条' % len(orig_occ))

# 3. XML 修复
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
hdr_cols = None
fixed = missing = 0
for row in sd.findall('{%s}row' % NS):
    # 找 source_uid 单元格
    uid = None
    occ_cell = None
    for c in row.findall('{%s}c' % NS):
        ref = c.get('r') or ''
        m = re.fullmatch(r'([A-Z]+)(\d+)', ref)
        if not m:
            continue
        col = 0
        for ch in m.group(1):
            col = col * 26 + ord(ch) - 64
        col -= 1
        if col == 12:      # source_uid
            t = c.find('{%s}is/{%s}t' % (NS, NS))
            uid = t.text if t is not None else None
        elif col == 28:    # occurred_at_utc
            occ_cell = c
    if uid is None or uid not in updates:
        continue
    d, newt = updates[uid]
    orig = orig_occ.get(uid, '')
    om = re.match(r'(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2}):(\d{2})', orig)
    if not om or not newt:
        missing += 1
        continue
    sec = om.group(4)
    # 新本地时间(日期+时:分) -8h -> UTC, 秒用原始值
    hh, mm = newt.split(':')
    local = datetime.strptime('%s %s:%s' % (d, hh, mm), '%Y-%m-%d %H:%M') - timedelta(hours=8)
    new_occ = local.strftime('%Y-%m-%dT%H:%M:') + sec + '.000Z'
    # 写回
    if occ_cell is None:
        occ_cell = etree.SubElement(row, '{%s}c' % NS)
        occ_cell.set('r', 'AC%s' % row.get('r'))
    for child in list(occ_cell):
        occ_cell.remove(child)
    if 't' in occ_cell.attrib:
        del occ_cell.attrib['t']
    occ_cell.set('t', 'inlineStr')
    is_el = etree.SubElement(occ_cell, '{%s}is' % NS)
    t = etree.SubElement(is_el, '{%s}t' % NS)
    t.text = new_occ
    fixed += 1
print('occurred_at_utc 秒数修复 %d 条, 跳过 %d 条' % (fixed, missing))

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
print('已写回:', BOOK)
