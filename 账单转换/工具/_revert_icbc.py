# -*- coding: utf-8 -*-
"""把回填成「工商银行」(App 无此账户) 的那一行恢复为空账户, 保持名称/ID 一致。"""
import os, sys, re, zipfile, shutil
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BOOK = os.path.join(BASE, '数据', '账本.xlsx')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
UID = '875124259364536320___defaultOwner__'


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def cell_val(row_el, col):
    letter = col_letter(col)
    for c in row_el.findall('{%s}c' % NS):
        if re.fullmatch(letter + r'\d+', c.get('r') or ''):
            t = c.find('{%s}is/{%s}t' % (NS, NS))
            return (t.text if t is not None else None) or ''
    return ''


def clear(row_el, col):
    letter = col_letter(col)
    for c in list(row_el.findall('{%s}c' % NS)):
        if re.fullmatch(letter + r'\d+', c.get('r') or ''):
            row_el.remove(c)


shutil.copy2(BOOK, os.path.join(BASE, '数据',
                                '账本.xlsx.bak_回滚工商_%s' % datetime.now().strftime('%Y%m%d_%H%M%S')))
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find('{%s}sheetData' % NS)
hit = 0
for el in sd.findall('{%s}row' % NS):
    if cell_val(el, 12) == UID:
        print('找到:', el.get('r'), cell_val(el, 5), cell_val(el, 7), cell_val(el, 10)[:20])
        for col in (5, 22, 23):
            clear(el, col)
        hit += 1
print('清理行数:', hit)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('已保存')
