# -*- coding: utf-8 -*-
"""
秒级精度去重(最终规则): occurred_at_utc 完全相同 + 金额相同 + 收支方向相同 -> 判重
- 同时秒但金额不同: 同时刻多笔不同交易, 保留
- 同时秒同额但收支方向不同(一收一支): 保留, 不做判定
每组保留备注最全的一条
用法: python dedup3.py [源xlsx] [输出xlsx]
"""
import sys, os, csv, zipfile, shutil
from collections import defaultdict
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
SRC = os.path.join(DATA, '账本_历史_分类修正_2792条.xlsx')
DST = os.path.join(DATA, '账本_历史_秒级去重_2625条.xlsx')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
ws = wb['Records']
it = ws.iter_rows(values_only=True)
h = list(next(it))
idx = {k: h.index(v) for k, v in
       {'d': '日期', 't': '时间', 'o': 'occurred_at_utc', 'a': '金额', 'n': '备注',
        'c': '分类', 'io': '收支', 'u': 'source_uid'}.items()}
groups = defaultdict(list)
rownum = 1
for row in it:
    rownum += 1
    if not row or row[idx['d']] is None:
        continue
    occ = str(row[idx['o']] or (str(row[idx['d']]) + 'T' + str(row[idx['t']] or '')))
    key = (occ, str(row[idx['a']]), row[idx['io']])      # 秒级时间 + 金额 + 收支方向
    groups[key].append({'rn': rownum, 'n': str(row[idx['n']] or '').strip(),
                        'c': row[idx['c']], 'u': row[idx['u']],
                        'd': str(row[idx['d']]), 't': str(row[idx['t']] or ''),
                        'a': str(row[idx['a']]), 'io': row[idx['io']]})
wb.close()

del_rows, log = set(), []
for key, lst in groups.items():
    if len(lst) < 2:
        continue
    lst_sorted = sorted(lst, key=lambda x: -len(x['n']))   # 保留备注最全的
    keep = lst_sorted[0]
    for x in lst_sorted[1:]:
        del_rows.add(x['rn'])
        log.append([x['rn'], x['u'], x['d'], x['t'], key[0], x['a'], x['io'], x['c'],
                    x['n'][:50], keep['rn'], keep['u'], keep['n'][:50]])
print('秒级重复组 %d, 删除 %d 行 (源 %d 行 -> %d 行)' % (
    sum(1 for v in groups.values() if len(v) > 1), len(del_rows),
    rownum - 1, rownum - 1 - len(del_rows)))

z = zipfile.ZipFile(SRC)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
removed = 0
for row in list(sd.findall('{%s}row' % NS)):
    if int(row.get('r')) in del_rows:
        sd.remove(row)
        removed += 1
assert removed == len(del_rows), '删除数量不一致'
new_sheet = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
tmp = DST + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = new_sheet if item.filename == 'xl/worksheets/sheet2.xml' else z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, DST)
print('输出:', DST)

with open(os.path.join(LIST, '待办_按秒级规则删除.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['删除行号', '删除uid', '日期', '时间', 'occurred_at_utc', '金额', '收支',
                '分类', '删除备注', '保留行号', '保留uid', '保留备注'])
    w.writerows(sorted(log))
