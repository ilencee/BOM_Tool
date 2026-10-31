# -*- coding: utf-8 -*-
r"""按人工决定修正 分类/子分类（默认只算不写）。

输入: 清单\决定_分类修正.csv
      列: source_uid,日期,金额,内容,现分类,现子分类,新分类,新子分类,决定
      只处理 决定 非空且 新分类 与现值不同的行。
写入: 6 列同步 —— 分类/子分类/category_id/category_name/subcategory_id/subcategory_name
      id 与 name 从账本里已有的 (分类,子分类) 组合复制, 保证 App 引用一致。

用法:
    python apply_category_fix.py            # 只预览
    set APPLY=1 && python apply_category_fix.py  # 真写(先备份)
产出: 清单\改动日志_分类修正.csv
"""
import os, sys, csv, shutil, time, zipfile
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
CSV_IN = os.path.join(LIST, '决定_分类修正.csv')
LOG = os.path.join(LIST, '改动日志_分类修正.csv')
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS

COLS = ['分类', '子分类', 'category_id', 'category_name', 'subcategory_id', 'subcategory_name']
LEDGER = ['分类', '子分类', 'category_id', 'category_name', 'subcategory_id', 'subcategory_name',
          'source_uid', '日期', '金额']
COLIDX = {'分类': 1, '子分类': 2, 'category_id': 17, 'category_name': 18,
          'subcategory_id': 19, 'subcategory_name': 20}


def colname(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


rows = fastbook.read_sheet(BOOK, 'Records', keep_names=LEDGER)
hdr = rows[0]
ix = {n: hdr.index(n) for n in LEDGER}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


# (分类, 子分类) -> (cid, cname, sid, sname)
tax = {}
uid_row = {}
for i, r in enumerate(rows[1:]):
    if not g(r, '日期'):
        continue
    key = (g(r, '分类'), g(r, '子分类'))
    if g(r, 'category_id') and key not in tax:
        tax[key] = (g(r, 'category_id'), g(r, 'category_name'),
                    g(r, 'subcategory_id'), g(r, 'subcategory_name'))
    uid_row[g(r, 'source_uid')] = (i + 2, r)

targets, problems = [], []
for t in csv.DictReader(open(CSV_IN, encoding='utf-8-sig')):
    uid = (t.get('source_uid') or '').strip()
    nc, ns = (t.get('新分类') or '').strip(), (t.get('新子分类') or '').strip()
    if not uid or not (t.get('决定') or '').strip():
        continue
    if not nc and not ns:
        continue
    hit = uid_row.get(uid)
    if not hit:
        problems.append(('找不到 uid', uid))
        continue
    rn, r = hit
    oc, os_ = g(r, '分类'), g(r, '子分类')
    if (oc, os_) == (nc, ns):
        continue
    if (nc, ns) not in tax or not tax[(nc, ns)][0]:
        problems.append(('账本里没有该分类组合', uid, (nc, ns)))
        continue
    targets.append(dict(rn=rn, uid=uid, d=g(r, '日期'), a=g(r, '金额'),
                        oc=oc, os=os_, nc=nc, ns=ns, tax=tax[(nc, ns)]))

print('待改 %d 条:' % len(targets))
for t in targets:
    print('  r%-5d %s %8s  %s/%s → %s/%s' % (t['rn'], t['d'], t['a'],
                                            t['oc'] or '-', t['os'] or '-', t['nc'], t['ns'] or '-'))
for p in problems:
    print('  跳过:', p)
if not targets:
    sys.exit(0)
if not APPLY:
    print('\n(预览; 确认后 set APPLY=1 && python apply_category_fix.py)')
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find(U + 'sheetData')
rowsx = {int(x.get('r')): x for x in sd.findall(U + 'row')}

for t in targets:
    rowx = rowsx[t['rn']]
    vals = dict(zip(COLS, (t['nc'], t['ns'], *t['tax'])))
    for key, val in vals.items():
        ref = '%s%d' % (colname(COLIDX[key]), t['rn'])
        c = rowx.find('%sc[@r="%s"]' % (U, ref))
        if c is None:
            c = etree.SubElement(rowx, U + 'c')
            c.set('r', ref)
        for ch in list(c):
            c.remove(ch)
        if val:
            c.set('t', 'inlineStr')
            isx = etree.SubElement(c, U + 'is')
            etree.SubElement(isx, U + 't').text = val
        else:
            c.attrib.pop('t', None)

if BOOK == REAL:
    bak = os.path.join(DATA, '账本.xlsx.bak_分类_%s' % time.strftime('%Y%m%d_%H%M%S'))
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})

with open(LOG, 'a', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    if f.tell() == 0:
        w.writerow(['日期', '金额', 'source_uid', '旧分类', '旧子分类', '新分类', '新子分类'])
    for t in targets:
        w.writerow([t['d'], t['a'], t['uid'], t['oc'], t['os'], t['nc'], t['ns']])
print('改动日志 ->', LOG)

z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
print('已修正 %d 条' % len(targets))
