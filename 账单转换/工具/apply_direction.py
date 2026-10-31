# -*- coding: utf-8 -*-
r"""按平台回单方向修正账本的「收支」(只改方向, 不动金额/日期/分类)。

读取 `清单\核对_收支方向.csv`（由 audit_direction.py 产出）, 对每一行:
  账本 支出 ↔ 平台 收入  → 改成收入
  账本 收入 ↔ 平台 支出  → 改成支出
同步改 record_type(expense/income) 与 is_income(0/1)。退款行不动。

用法:
    python apply_direction.py            # 只预览
    set APPLY=1 && python apply_direction.py   # 真写(先备份)
"""
import os, sys, zipfile, shutil, time, csv
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
CSV_IN = os.path.join(LIST, '核对_收支方向.csv')
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS

COL = {'收支': 11, 'record_type': 13, 'source_uid': 12, 'is_income': 39}


def colname(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


if not os.path.exists(CSV_IN):
    sys.exit('缺少 %s, 先跑 audit_direction.py' % CSV_IN)
targets = [r for r in csv.DictReader(open(CSV_IN, encoding='utf-8-sig'))
           if r['账本方向'] in ('支出', '收入') and r['平台方向'] in ('支出', '收入')
           and r['账本方向'] != r['平台方向']]
if not targets:
    sys.exit('没有需要修正的行')
print('待修正 %d 笔:' % len(targets))
for t in targets:
    print('  %s %s %8s  %s → %s  (%s)' % (t['账本日期'], t['账本时间'], t['金额'],
                                          t['账本方向'], t['平台方向'], t['备注'][:24]))
if not APPLY:
    print('\n(预览; 确认后 set APPLY=1 && python apply_direction.py)')
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find(U + 'sheetData')


def get_text(c):
    if c is None:
        return ''
    t = c.get('t')
    v = c.find(U + 'v')
    if t == 'inlineStr':
        return ''.join(x.text or '' for x in c.findall(U + 'is/' + U + 't'))
    if v is None or v.text is None:
        return ''
    return v.text


def set_text(c, val):
    """账本没有 sharedStrings, 统一写 inlineStr"""
    for ch in list(c):
        c.remove(ch)
    c.set('t', 'inlineStr')
    isx = etree.SubElement(c, U + 'is')
    etree.SubElement(isx, U + 't').text = val


done = 0
for t in targets:
    uid = t['source_uid']
    for row in sd.findall(U + 'row'):
        uid_cell = row.find('%sc[@r="M%s"]' % (U, row.get('r')))
        if not uid_cell or not get_text(uid_cell).startswith(uid):
            continue
        new_io = t['平台方向']
        for key, val in (('收支', new_io), ('record_type', 'income' if new_io == '收入' else 'expense')):
            c = row.find('%sc[@r="%s%s"]' % (U, colname(COL[key]), row.get('r')))
            if c is None:
                continue
            set_text(c, val)
        c = row.find('%sc[@r="%s%s"]' % (U, colname(COL['is_income']), row.get('r')))
        if c is not None:
            c.set('t', 'b')
            v = c.find(U + 'v')
            if v is None:
                v = etree.SubElement(c, U + 'v')
            v.text = '1' if new_io == '收入' else '0'
        done += 1
        print('  改: %s %s %s → %s' % (t['账本日期'], t['金额'], t['账本方向'], new_io))
        break

assert done == len(targets), '只改到 %d / %d 笔' % (done, len(targets))
if BOOK == REAL:
    bak = os.path.join(DATA, '账本.xlsx.bak_方向_%s' % time.strftime('%Y%m%d_%H%M%S'))
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
print('已修正 %d 笔' % done)
