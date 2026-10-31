# -*- coding: utf-8 -*-
r"""缓存安全性验证: ①同内容重写 -> 继续用缓存且值不变 ②内容变了 -> 必须重解析出新值"""
import os, shutil, sys, time, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
TOOLS = r'd:\86249\Desktop\账单转换\工具'
sys.path.insert(0, TOOLS)
BOOK = r'd:\86249\Desktop\账单转换\数据\账本.xlsx'
import fastbook
from lxml import etree

W = os.path.join(TOOLS, '_wt_inv.xlsx')
shutil.copy2(BOOK, W)
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

r1 = fastbook.read_sheet(W, 'Records', keep_names=['日期', '备注'])
print('① 首读 %d 行, 第2行备注=%r' % (len(r1), r1[1][10] if len(r1[1]) > 10 else None))
t = time.perf_counter(); r2 = fastbook.read_sheet(W, 'Records', keep_names=['日期', '备注'])
print('   再读(缓存) %.3fs 一致=%s' % (time.perf_counter() - t, r1 == r2))

# 改一个单元格的备注(第2行 G 列 -> 备注是第 11 列 = K)
root = etree.fromstring(zipfile.ZipFile(W).read('xl/worksheets/sheet2.xml'))
row = [x for x in root.iter(NS + 'row')][5]
cell = [c for c in row.findall(NS + 'c') if (c.get('r') or '').startswith('K')][0]
for ch in list(cell):
    cell.remove(ch)
is_ = etree.SubElement(cell, NS + 'is')
etree.SubElement(is_, NS + 't').text = '缓存失效测试标记'
cell.set('t', 'inlineStr')
fastbook.save_xlsx(W, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})

r3 = fastbook.read_sheet(W, 'Records', keep_names=['日期', '备注'])
print('② 改后备注(第6行)= %r  -> %s' % (
    [x for x in r3[5] if x is not None][-1] if r3[5] else None,
    'OK 读到新值' if '缓存失效测试标记' in [str(v) for v in r3[5]] else 'FAIL 读到旧值!'))
os.remove(W)
print('清理完毕')
