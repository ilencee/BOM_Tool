# -*- coding: utf-8 -*-
r"""剥离账本 xlsx 里的备注照片, 只留文本。

做法(逐部件, 保留其余一切字节):
  drop : xl/media/* 与 xl/drawings/*
  mod  : xl/worksheets/_rels/sheetN.xml.rels 去掉 drawing 关系(该关系没了就删文件)
         xl/worksheets/sheetN.xml 去掉指向已删关系表的 <drawing r:id=.../>
         [Content_Types].xml 去掉 drawing/图片的 Override 与 Default 声明
单元格内容一律不动(含 source_has_image 标记)。

用法:  python strip_images.py            # 直接改 数据\账本.xlsx
        set DRY=1 && python strip_images.py   # 只打印计划, 不写
        set BOOK=xxx.xlsx && python strip_images.py
"""
import os, sys, re, time, zipfile, shutil
from lxml import etree
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA = os.path.join(BASE, '数据')
BOOK = os.environ.get('BOOK') or os.path.join(DATA, '账本.xlsx')
PHOTO_BAK = os.path.join(DATA, '备份', '账本_20261017_轮2账户校正前_含照片.xlsx')
DRY = os.environ.get('DRY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PNS = 'http://schemas.openxmlformats.org/package/2006/relationships'
_t0 = time.perf_counter()


def mark(s):
    print('  [%5.2fs] %s' % (time.perf_counter() - _t0, s))


z = zipfile.ZipFile(BOOK)
names = z.namelist()
drop = [n for n in names if n.startswith('xl/media/') or n.startswith('xl/drawings/')]
print('待删: media/drawings 共 %d 个 (%.1f MB 原始)' % (
    len(drop), sum(z.getinfo(n).file_size for n in drop) / 1048576))

replace = {}
CT = '[Content_Types].xml'
xml = etree.XMLParser(remove_blank_text=False)

# 1) worksheet rels: 摘掉 drawing 关系
for n in names:
    if not (n.startswith('xl/worksheets/_rels/') and n.endswith('.rels')):
        continue
    root = etree.fromstring(z.read(n), xml)
    rels = [r for r in root.findall('{%s}Relationship' % PNS)]
    keep = [r for r in rels if not (r.get('Type') or '').endswith('/drawing')]
    if len(keep) == len(rels):
        continue
    print('  %s: drawing 关系 %d -> %d' % (n, len(rels), len(keep)))
    if not keep:
        drop.append(n)
    else:
        for r in rels:
            if r not in keep:
                root.remove(r)
        replace[n] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

# 2) worksheet xml: 摘掉 <drawing r:id=.../>
dropped_rels = set(drop)
for n in names:
    if not (n.startswith('xl/worksheets/sheet') and n.endswith('.xml')):
        continue
    root = etree.fromstring(z.read(n), xml)
    dws = [d for d in root.iter('{%s}drawing' % NS)]
    if not dws:
        continue
    for d in dws:
        print('  %s: 移除 <drawing r:id=%s>' % (n, d.get('{%s}id' % RNS)))
        d.getparent().remove(d)
    replace[n] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

# 3) Content_Types: 去掉已无部件的声明
ct = z.read(CT).decode('utf-8')
new = re.sub(r'<Override[^>]*PartName="/(?:xl/media|xl/drawings)/[^"]*"[^>]*/>', '', ct)
media_left = [n for n in names if n.startswith('xl/media/') and n not in drop]
if not media_left:
    new = re.sub(r'<Default[^>]*Extension="(?:png|jpe?g|gif|bmp|tiff?|emf|wmf)"[^>]*/>', '', new)
if new != ct:
    print('  %s: 移除图片相关声明 %d 处' % (CT, len(ct) - len(new) and ct.count('<') - new.count('<')))
    replace[CT] = new.encode('utf-8')

print('改写部件: %s' % sorted(replace))
print('删除条目: %d 个' % len(drop))
mark('扫描完成')

# ---- 安全性: 确认照片已在既有备份里且字节一致 ----
if os.path.exists(PHOTO_BAK):
    zb = zipfile.ZipFile(PHOTO_BAK)
    same = all(n in zb.namelist() and zb.getinfo(n).CRC == z.getinfo(n).CRC
               for n in names if n.startswith('xl/media/'))
    print('照片备份核对: %s 含全部 media 且 CRC 一致 = %s' % (os.path.basename(PHOTO_BAK), same))
    zb.close()
    if not same and not DRY:
        sys.exit('中止: 备份里的照片与当前不符, 先自行备份再跑')

if DRY:
    print('DRY=1: 未写文件')
    sys.exit(0)

z.close()                      # Windows: 不关掉读取句柄就替换不了目标文件
if os.path.exists(BOOK + '.tmp'):
    os.remove(BOOK + '.tmp')   # 清掉上次失败留下的半成品
before = fastbook.read_sheet(BOOK, 'Records')
mark('读改前 Records')

fastbook.save_xlsx(BOOK, replace, drop=drop)
mark('剥离并按新结构写回')

after = fastbook.read_sheet(BOOK, 'Records')
assert len(before) == len(after), '行数变了! %d -> %d' % (len(before), len(after))
diff = [(i + 1, j) for i, (ra, rb) in enumerate(zip(before, after))
        for j in range(max(len(ra), len(rb)))
        if (ra[j] if j < len(ra) else None) != (rb[j] if j < len(rb) else None)]
print('单元格差异: %d 处 %s' % (len(diff), diff[:5]))
z2 = zipfile.ZipFile(BOOK)
print('产物: %d 条目 | %.2f MB | 完整性 %s' % (
    len(z2.namelist()), os.path.getsize(BOOK) / 1048576, z2.testzip() is None))
print('剩余 media/drawings:', [n for n in z2.namelist() if 'media' in n or 'drawings' in n])
z2.close()
mark('TOTAL')
