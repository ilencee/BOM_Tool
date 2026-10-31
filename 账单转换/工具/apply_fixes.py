# -*- coding: utf-8 -*-
"""
批量修正器: 按 CSV 建议回写 账本_历史_原始导出_2792条.xlsx -> 账本_历史_分类修正_2792条.xlsx
- XML 级修改(保留嵌入图片等所有附件, openpyxl 保存会丢)
- 同步更新 名称列 + ID列(分类/子分类, category_id/subcategory_id, *_name)
用法: python apply_fixes.py [源xlsx] [输出xlsx]
产出: 账本_历史_分类修正_2792条.xlsx + 改动日志_分类修正.csv
"""
import sys, os, csv, zipfile, shutil
from lxml import etree
import openpyxl
from openpyxl.utils import get_column_letter

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
LIST = os.path.join(BASE, '清单')
DATA = os.path.join(BASE, '数据')
SRC = os.path.join(DATA, '账本_历史_原始导出_2792条.xlsx')
DST = os.path.join(DATA, '账本_历史_分类修正_2792条.xlsx')

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

def load_csv(fn):
    with open(os.path.join(LIST, fn), encoding='utf-8-sig') as f:
        return list(csv.reader(f))[1:]

# ---------- 1. 读取列位与 ID 映射 ----------
wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
hdr = [c.value for c in next(wb['Records'].iter_rows(min_row=1, max_row=1))]
COL = {name: hdr.index(name) for name in
       ['分类', '子分类', 'source_uid', 'category_id', 'subcategory_id',
        'category_name', 'subcategory_name', '收支']}
UID_C = COL['source_uid']

# 分类名 -> [(id, is_income)]
cat_ids = {}
for row in wb['Categories'].iter_rows(min_row=2, values_only=True):
    if row and row[0]:
        cat_ids.setdefault(row[3], []).append((row[0], bool(row[4])))
# (分类名, 子分类名) -> [(id, 分类是否收入)]
sub_ids = {}
cat_income = {cid: inc for cid, inc in
              [(r[0], bool(r[4])) for r in wb['Categories'].iter_rows(min_row=2, values_only=True) if r and r[0]]}
for row in wb['Subcategories'].iter_rows(min_row=2, values_only=True):
    if row and row[0]:
        sub_ids.setdefault((row[2], row[3]), []).append((row[0], cat_income.get(row[1], False)))
# 每个分类的合法子分类集合(用于判断清除)
tax = {}
for (cn, sn), lst in sub_ids.items():
    tax.setdefault(cn, set()).add(sn)
wb.close()

def pick_cat_id(name, is_income):
    lst = cat_ids.get(name, [])
    for cid, inc in lst:
        if inc == is_income:
            return cid
    return lst[0][0] if lst else None

def pick_sub_id(cat_name, sub_name, is_income):
    lst = sub_ids.get((cat_name, sub_name), [])
    for sid, inc in lst:
        if inc == is_income:
            return sid
    return lst[0][0] if lst else None

# ---------- 2. 汇总修正指令 ----------
# uid -> (新分类 or None, 新子分类 or None, 来源)
plan = {}
for fn in ['建议_分类修正.csv', '建议_越界子分类.csv']:
    for r in load_csv(fn):
        uid, ncat, nsub = r[0], (r[7] or '').strip(), (r[8] or '').strip()
        if uid in plan:      # 重复 uid 以后出现的为准(不应发生)
            pass
        plan[uid] = (ncat, nsub, fn)
for r in load_csv('建议_子分类补全.csv'):   # 只补子分类, 不动一级
    uid, nsub = r[0], (r[8] or '').strip()
    if uid not in plan:
        plan[uid] = ('', nsub, '建议_子分类补全.csv')
print('修正指令 %d 条 (修正+越界 %d, 补全 %d)' % (
    len(plan), len(load_csv('建议_分类修正.csv')) + len(load_csv('建议_越界子分类.csv')),
    len(load_csv('建议_子分类补全.csv'))))

# ---------- 3. 定位 Records sheet XML ----------
z = zipfile.ZipFile(SRC)
wbxml = etree.fromstring(z.read('xl/workbook.xml'))
rels = etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
rid2target = {r.get('Id'): r.get('Target') for r in rels}
sheet_path = None
for sh in wbxml.find('{%s}sheets' % NS):
    if sh.get('name') == 'Records':
        t = rid2target[sh.get('{%s}id' % RNS)]
        sheet_path = 'xl/' + t if not t.startswith('/') else t.lstrip('/')
print('Records sheet:', sheet_path)
sheet_xml = z.read(sheet_path)
root = etree.fromstring(sheet_xml)
sd = root.find('{%s}sheetData' % NS)

def col_of(ref):
    return ''.join(ch for ch in ref if ch.isalpha())

def set_cell(row, col_idx, value):
    """写入单元格; value=None 表示清空; 单元格不存在则按列序插入"""
    letter = get_column_letter(col_idx + 1)
    cells = row.findall('{%s}c' % NS)
    target = None
    for c in cells:
        if col_of(c.get('r')) == letter:
            target = c
            break
    if target is None:
        target = etree.SubElement(row, '{%s}c' % NS)
        target.set('r', '%s%d' % (letter, int(row.get('r'))))
        # 按列序重排
        def keyf(c):
            r = c.get('r') or ''
            n = 0
            for ch in col_of(r):
                n = n * 26 + (ord(ch) - 64)
            return n
        cells.append(target)
        for c in sorted(cells, key=keyf):
            row.append(c)
    # 清空旧内容
    for child in list(target):
        target.remove(child)
    if 't' in target.attrib:
        del target.attrib['t']
    if value is None or value == '':
        return
    target.set('t', 'inlineStr')
    is_el = etree.SubElement(target, '{%s}is' % NS)
    t_el = etree.SubElement(is_el, '{%s}t' % NS)
    t_el.text = str(value)

def cell_text(c):
    """读取单元格文本(inlineStr 或 共享字符串); 注意 lxml 元素真值陷阱: 只有文本的元素是 falsy"""
    v = c.find('{%s}is/{%s}t' % (NS, NS))
    if v is None:
        v = c.find('{%s}v' % NS)
    return v.text if v is not None else None

# ---------- 4. 遍历行并应用 ----------
applied, cleared_sub, miss_id = 0, [], []
uid_row = {}
for row in sd.findall('{%s}row' % NS):
    for c in row.findall('{%s}c' % NS):
        if col_of(c.get('r')) == get_column_letter(UID_C + 1):
            t = cell_text(c)
            if t:
                uid_row[t] = row
            break
print('索引到 %d 行' % len(uid_row))

for uid, (ncat, nsub, src) in plan.items():
    row = uid_row.get(uid)
    if row is None:
        continue
    # 读当前收支(判断收入分类歧义)
    io = None
    cur_cat = cur_sub = None
    for c in row.findall('{%s}c' % NS):
        L = col_of(c.get('r'))
        txt = cell_text(c)
        if L == get_column_letter(COL['收支'] + 1):
            io = txt
        elif L == get_column_letter(COL['分类'] + 1):
            cur_cat = txt
        elif L == get_column_letter(COL['子分类'] + 1):
            cur_sub = txt
    is_income = (io == '收入')
    # 目标分类
    tcat = ncat if ncat else cur_cat
    if not tcat:
        continue
    # 目标子分类: 显式给了就用; 没给且原子在目标分类下合法则保留; 否则清除
    tsub = nsub
    if not tsub and ncat and cur_sub:
        if cur_sub in tax.get(tcat, set()):
            tsub = cur_sub
        else:
            cleared_sub.append((uid, cur_cat, cur_sub, tcat))
            tsub = None
    # 写名称列
    set_cell(row, COL['分类'], tcat)
    set_cell(row, COL['子分类'], tsub or None)
    # 写 ID 列
    cid = pick_cat_id(tcat, is_income)
    if cid is None:
        miss_id.append((uid, tcat, ''))
    set_cell(row, COL['category_id'], cid)
    set_cell(row, COL['category_name'], tcat)
    sid = pick_sub_id(tcat, tsub, is_income) if tsub else None
    if tsub and sid is None:
        miss_id.append((uid, tcat, tsub))
    set_cell(row, COL['subcategory_id'], sid)
    set_cell(row, COL['subcategory_name'], tsub or None)
    applied += 1
print('已应用 %d 行; 清除失效子分类 %d; ID未匹配 %d' % (applied, len(cleared_sub), len(miss_id)))

# ---------- 5. 重打包(其余条目原样复制) ----------
new_sheet = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
tmp = DST + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = new_sheet if item.filename == sheet_path else z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, DST)
print('输出:', DST)

with open(os.path.join(LIST, '改动日志_分类修正.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['类型', 'source_uid', '原分类', '原子分类', '新分类'])
    for uid, c, s, t in cleared_sub:
        w.writerow(['子分类已清除', uid, c, s, t])
    for uid, c, s in miss_id:
        w.writerow(['ID未匹配', uid, c, s, ''])
