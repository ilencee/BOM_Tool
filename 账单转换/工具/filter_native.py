# -*- coding: utf-8 -*-
r"""
生成 App 原生格式的日期过滤版: 只保留 2024-07-01 及以后的记录
源: 数据\账本_历史_秒级去重_2625条.xlsx (2625条, 53列完整导出格式)
出: 数据\账本.xlsx
完整结构维护: 删行->重编号->单元格引用同步->dimension->_Manifest计数
            ->附件引用重映射->图片锚点重映射->孤儿标签清理
"""
import os, re, csv, zipfile, shutil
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
SRC = os.path.join(DATA, '账本_历史_秒级去重_2625条.xlsx')
DST = os.path.join(DATA, '账本.xlsx')
CUTOFF = '2024-07-01'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

# ---------- 1. 分析: 待删行 / 附件重叠 / 标签重叠 ----------
wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
ws = wb['Records']
it = ws.iter_rows(values_only=True)
h = list(next(it))
i = {k: h.index(v) for k, v in {'d': '日期', 'u': 'source_uid'}.items()}
del_rows = set()
del_uids = set()
keep = 0
rn = 1
for row in it:
    rn += 1
    if not row or row[i['d']] is None:
        continue
    if str(row[i['d']]) < CUTOFF:
        del_rows.add(rn)
        del_uids.add(str(row[i['u']]))
    else:
        keep += 1
# 附件重叠
att_del = []
for r in wb['Attachments'].iter_rows(min_row=2, values_only=True):
    if r and r[2] and str(r[2]) in del_uids:
        att_del.append(str(r[2]))
# 标签重叠
lab_del = []
for r in wb['RecordLabels'].iter_rows(min_row=2, values_only=True):
    if r and r[0] and str(r[0]) in del_uids:
        lab_del.append(str(r[0]))
wb.close()
print('待删 %d 行, 保留 %d 行; 附件重叠 %d, 标签重叠 %d' % (
    len(del_rows), keep, len(att_del), len(lab_del)))

# ---------- 2. XML 手术 ----------
z = zipfile.ZipFile(SRC)

# 2a. Records: 删行 + 重编号 + 单元格引用同步
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
old2new = {}
new_rn = 0
for row in list(sd.findall('{%s}row' % NS)):
    old = int(row.get('r'))
    if old in del_rows:
        sd.remove(row)
        continue
    new_rn += 1
    old2new[old] = new_rn
    row.set('r', str(new_rn))
    for c in row.findall('{%s}c' % NS):
        ref = c.get('r')
        if ref:
            m = re.fullmatch(r'([A-Z]+)(\d+)', ref)
            if m:
                c.set('r', '%s%d' % (m.group(1), new_rn))
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % new_rn)
n_records = new_rn - 1
print('Records 重编号: %d 行(表头+%d 记录)' % (new_rn, n_records))

# 2b. Attachments: 删孤儿行 + cell_reference 重映射
root16 = etree.fromstring(z.read('xl/worksheets/sheet16.xml'))
sd16 = root16.find('{%s}sheetData' % NS)
att_kept = -1          # 减去表头行
for row in list(sd16.findall('{%s}row' % NS)):
    cells = row.findall('{%s}c' % NS)
    uid = None
    for c in cells:
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt and str(txt) in del_uids:
            uid = str(txt)
    if uid:
        sd16.remove(row)
        continue
    att_kept += 1
    for c in cells:
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        if t is not None and t.text:
            m = re.fullmatch(r'BA(\d+)', t.text.strip())
            if m:
                new = old2new.get(int(m.group(1)))
                if new:
                    t.text = 'BA%d' % new
print('Attachments: 保留 %d 行, 引用已重映射' % att_kept)

# 2c. drawing 锚点: 删孤儿 + 行号重映射
draw = etree.fromstring(z.read('xl/drawings/drawing1.xml'))
kept_anchors = 0
for anchor in list(draw.findall('{%s}twoCellAnchor' % XDR)):
    cnv = anchor.find('.//{%s}cNvPr' % XDR)
    descr = cnv.get('descr') if cnv is not None else None
    if descr and descr in {u.replace('___defaultOwner__', '') for u in del_uids}:
        draw.remove(anchor)
        continue
    kept_anchors += 1
    for tag in ('from', 'to'):
        el = anchor.find('{%s}%s' % (XDR, tag))
        if el is None:
            continue
        row_el = el.find('{%s}row' % XDR)
        if row_el is not None and row_el.text is not None:
            new1 = old2new.get(int(row_el.text) + 1)
            if new1 is None:
                frm = anchor.find('{%s}from/{%s}row' % (XDR, XDR))
                new1 = old2new.get(int(frm.text) + 1, int(row_el.text) + 1)
            row_el.text = str(new1 - 1)
print('drawing 锚点: 保留 %d 个, 行号已重映射' % kept_anchors)

# 2d. RecordLabels: 删孤儿行 + 重编号
root15 = etree.fromstring(z.read('xl/worksheets/sheet15.xml'))
sd15 = root15.find('{%s}sheetData' % NS)
lab_kept = 0
for row in list(sd15.findall('{%s}row' % NS)):
    cells = row.findall('{%s}c' % NS)
    uid = None
    for c in cells:
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt and str(txt) in del_uids:
            uid = str(txt)
    if uid:
        sd15.remove(row)
    else:
        lab_kept += 1
print('RecordLabels: 保留 %d 行' % lab_kept)

# 2e. _Manifest: records_count / attachments_count / record_labels_count
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
for row in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = row.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt in ('records_count', 'attachments_count', 'record_labels_count') and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                val = {'records_count': n_records, 'attachments_count': att_kept,
                       'record_labels_count': lab_kept - 1}[txt]   # 去掉表头
                nv.text = str(val)
                print('_Manifest.%s -> %d' % (txt, val))

# ---------- 3. 重打包 ----------
parts = {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet15.xml': etree.tostring(root15, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet16.xml': etree.tostring(root16, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/drawings/drawing1.xml': etree.tostring(draw, xml_declaration=True, encoding='UTF-8', standalone=True),
}
tmp = DST + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = parts.get(item.filename) or z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, DST)
print('已生成:', DST)

# ---------- 4. 自验 ----------
v = zipfile.ZipFile(DST)
assert not v.testzip()
r2 = etree.fromstring(v.read('xl/worksheets/sheet2.xml'))
rows2 = r2.find('{%s}sheetData' % NS).findall('{%s}row' % NS)
numb = [int(r.get('r')) for r in rows2]
assert numb == list(range(1, len(rows2) + 1)), '行号不连续'
# 单元格引用一致性
bad = 0
for r in rows2:
    for c in r.findall('{%s}c' % NS):
        m = re.fullmatch(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m and int(m.group(2)) != int(r.get('r')):
            bad += 1
assert bad == 0, '单元格引用不同步: %d' % bad
v.close()
print('自验通过: 行号连续, 单元格引用同步, zip OK')
