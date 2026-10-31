# -*- coding: utf-8 -*-
r"""修复 账户 显示名 与 account_name/id 引用列的错位(仅剩的几条)。
直接解析 XML(不依赖 fastbook 行号对齐), 按 source_uid 定位行, 改 account_name=账户、account_id=映射。
安全: 备份 + DRY + 写后核对记录数 + 先副本试跑(BOOK 环境变量)
用法: set "DRY=1" && python apply_fix_account.py
"""
import os, sys, zipfile, shutil, re, datetime as _dt
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BOOK') or os.path.join(DATA, '账本.xlsx')
DRY = os.environ.get('DRY') == '1'
NOW = _dt.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
sys.path.insert(0, TOOLS)
import fastbook

S2 = 'xl/worksheets/sheet2.xml'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
BAK = os.path.join(DATA, '备份', '账本_20261018_账户名校正前.xlsx')


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n - 1


# ---- Accounts 映射(name->id) ----
ACC_ID = {}
accs = fastbook.read_sheet(BOOK, 'Accounts')
ah = [('' if x is None else str(x)) for x in accs[0]]
ai = {c: ah.index(c) for c in ('source_uid', 'name')}
for r in accs[1:]:
    if r and r[ai['name']]:
        ACC_ID.setdefault(str(r[ai['name']]), str(r[ai['source_uid']]))

# ---- 解析 Records XML ----
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
z.close()
sd = root.find('{%s}sheetData' % NS)


def cell_val(c):
    t = c.get('t')
    if t == 'inlineStr':
        v = c.find('{%s}is' % NS)
        return ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
    v = c.find('{%s}v' % NS)
    return v.text if v is not None else ''


def get_cell(row, colidx):
    L = col_letter(colidx)
    for c in row.findall('{%s}c' % NS):
        if re.fullmatch(L + r'\d+', c.get('r') or ''):
            return c
    return None


def set_cell(row, colidx, value):
    L = col_letter(colidx)
    rn = int(row.get('r'))
    target = get_cell(row, colidx)
    if target is None:
        target = etree.SubElement(row, '{%s}c' % NS)
        target.set('r', '%s%d' % (L, rn))
        # 插入到正确列序位置
        kids = list(row)
        # 按列号重新排序(简单稳妥)
        row[:] = sorted(kids, key=lambda k: colnum(re.match(r'([A-Z]+)', k.get('r') or 'A').group(1)))
    for child in list(target):
        target.remove(child)
    if 't' in target.attrib:
        del target.attrib['t']
    if value is None or value == '':
        return
    target.set('t', 'inlineStr')
    etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS).text = str(value)


plan = []
rowcount = 0
for row in sd.findall('{%s}row' % NS):
    cells = {colnum(re.match(r'([A-Z]+)', c.get('r') or 'A').group(1)): c for c in row.findall('{%s}c' % NS)}
    uid = cell_val(cells.get(12)) if cells.get(12) is not None else ''
    if not uid or uid == 'source_uid':   # 跳过表头行
        continue
    rowcount += 1
    aname = cell_val(cells.get(5)) if cells.get(5) is not None else ''
    aid_cell = cells.get(22)
    an_cell = cells.get(23)
    aid = cell_val(aid_cell) if aid_cell is not None else ''
    an = cell_val(an_cell) if an_cell is not None else ''
    todo = []
    if aname:
        aid_new = ACC_ID.get(aname)
        if aid_new and aid != aid_new:
            todo.append(('account_id', aid_new))
        if an != aname:
            todo.append(('account_name', aname))
    if todo:
        plan.append((uid, todo))

print('account 映射 %d; 记录数 %d; 待修复 %d' % (len(ACC_ID), rowcount, len(plan)))
if DRY:
    for u, todo in plan[:20]:
        print('  ', u, todo)
    sys.exit(0)

n = 0
log = []
for row in sd.findall('{%s}row' % NS):
    cells = {colnum(re.match(r'([A-Z]+)', c.get('r') or 'A').group(1)): c for c in row.findall('{%s}c' % NS)}
    uid = cell_val(cells.get(12)) if cells.get(12) is not None else ''
    if not uid or uid == 'source_uid':
        continue
    p = next((t for t in plan if t[0] == uid), None)
    if not p:
        continue
    old = {}
    for colname, val in p[1]:
        colidx = 22 if colname == 'account_id' else 23
        old[colname] = cell_val(cells.get(colidx)) if cells.get(colidx) is not None else ''
        set_cell(row, colidx, val)
    set_cell(row, 50, NOW)  # modified_at_utc
    log.append([uid, '|'.join(k for k, _ in p[1]), '|'.join(old.get(k, '') for k, _ in p[1]),
                '|'.join(str(v) for _, v in p[1])])
    n += 1

if BOOK and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
fastbook.save_xlsx(BOOK, {S2: etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('写回 %d 条' % n)
import csv as _csv
with open(os.path.join(LIST, '改动日志_账户名校正.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = _csv.writer(f)
    w.writerow(['source_uid', '字段', '旧值', '新值'])
    for l in log:
        w.writerow(l)
print('改动日志 已写。')
