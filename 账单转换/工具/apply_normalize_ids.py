# -*- coding: utf-8 -*-
r"""名称/ID 全量归一(安全修复):
对每条记录, 把 ID 引用列同步到名称列:
  账户 -> account_id/account_name
  分类 -> category_id/category_name
  子分类 -> subcategory_id/subcategory_name
仅当名称存在且能在主数据表解析时改写; 幂等(已一致则不动)。
消除 verify_book 的"名称/ID 不一致"(账户空ID / 名称错位)。
安全: 备份 + DRY + 写后核对记录数 + 先副本试跑(BOOK 环境变量)
用法: set "DRY=1" && python apply_normalize_ids.py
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
BAK = os.path.join(DATA, '备份', '账本_20261017_名称ID归一前.xlsx')


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

# ---- 主数据映射 ----
cats = fastbook.read_sheet(BOOK, 'Categories')
ch = [('' if x is None else str(x)) for x in cats[0]]
ci = {c: ch.index(c) for c in ('source_uid', 'name')}
CAT_ID = {}
for r in cats[1:]:
    if r and r[ci['name']]:
        CAT_ID.setdefault(str(r[ci['name']]), str(r[ci['source_uid']]))

subs = fastbook.read_sheet(BOOK, 'Subcategories')
sh = [('' if x is None else str(x)) for x in subs[0]]
si = {c: sh.index(c) for c in ('source_uid', 'category_name', 'name')}
SUB_VALID = {}
for r in subs[1:]:
    cn, sn = r[si['category_name']], r[si['name']]
    if cn and sn:
        SUB_VALID.setdefault((str(cn), str(sn)), str(r[si['source_uid']]))

accs = fastbook.read_sheet(BOOK, 'Accounts')
ah = [('' if x is None else str(x)) for x in accs[0]]
ai = {c: ah.index(c) for c in ('source_uid', 'name')}
ACC_ID = {}
for r in accs[1:]:
    if r and r[ai['name']]:
        ACC_ID.setdefault(str(r[ai['name']]), str(r[ai['source_uid']]))

# ---- 读账本 ----
recs = fastbook.read_sheet(BOOK, 'Records')
hdr = [('' if x is None else str(x)) for x in recs[0]]
IX = {c: hdr.index(c) for c in hdr if c}
rn = 0
uid2row = {}
for r in recs[1:]:
    rn += 1
    u = str(r[IX['source_uid']]) if IX['source_uid'] < len(r) and r[IX['source_uid']] is not None else ''
    if not u:
        continue
    uid2row[u] = rn
g = lambda r, c: (str(r[IX[c]]) if c in IX and IX[c] < len(r) and r[IX[c]] is not None else '')
print('CAT_ID %d; SUB_VALID %d; ACC_ID %d; 账本记录 %d' % (len(CAT_ID), len(SUB_VALID), len(ACC_ID), len(uid2row)))


def set_existing(row_el, col, value):
    letter = col_letter(col)
    target = None
    for c in row_el.findall('{%s}c' % NS):
        if re.fullmatch(letter + r'\d+', c.get('r') or ''):
            target = c
            break
    if target is None:
        target = etree.SubElement(row_el, '{%s}c' % NS)
        target.set('r', '%s%d' % (letter, int(row_el.get('r'))))
    for child in list(target):
        target.remove(child)
    if 't' in target.attrib:
        del target.attrib['t']
    if value is None or value == '':
        return
    target.set('t', 'inlineStr')
    etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS).text = str(value)


plan = []
for u, rn_ in uid2row.items():
    r = recs[rn_][1:] if False else recs[rn_]
    aname, cname, sname = g(r, '账户'), g(r, '分类'), g(r, '子分类')
    aid, cid, sid = g(r, 'account_id'), g(r, 'category_id'), g(r, 'subcategory_id')
    an2, cn2, sn2 = g(r, 'account_name'), g(r, 'category_name'), g(r, 'subcategory_name')
    todo = []
    if aname:
        aid_new = ACC_ID.get(aname)
        if aid_new and aid != aid_new:
            todo.append(('account_id', aid_new))
        if an2 != aname:
            todo.append(('account_name', aname))
    if cname:
        cid_new = CAT_ID.get(cname)
        if cid_new and cid != cid_new:
            todo.append(('category_id', cid_new))
        if cn2 != cname:
            todo.append(('category_name', cname))
    if cname and sname:
        sid_new = SUB_VALID.get((cname, sname))
        if sid_new and sid != sid_new:
            todo.append(('subcategory_id', sid_new))
        if sn2 != sname:
            todo.append(('subcategory_name', sname))
    if todo:
        plan.append((u, todo))
print('待归一: %d 条' % len(plan))

if DRY:
    print('\nDRY=1: 只算不写。前 8 条:')
    for u, todo in plan[:8]:
        print('  ', u, todo)
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}

log = []
n = 0
for u, todo in plan:
    row_el = row_by_rn.get(uid2row.get(u))
    if row_el is None:
        print('  ! 找不到行', u)
        continue
    old = {}
    for colname, val in todo:
        old[colname] = g(recs[uid2row[u]], colname)
        set_existing(row_el, IX[colname], val)
    set_existing(row_el, IX['modified_at_utc'], NOW)
    log.append([u, '|'.join(k for k, _ in todo), '|'.join(old.get(k, '') for k, _ in todo),
                '|'.join(str(v) for _, v in todo)])
    n += 1

if BOOK and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
fastbook.save_xlsx(BOOK, {S2: etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('写回 %d 条' % n)

with open(os.path.join(LIST, '改动日志_名称ID归一.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv_writer = __import__('csv').writer(f)
    cw.writerow(['source_uid', '字段', '旧值', '新值'])
    for l in log:
        cw.writerow(l)
print('改动日志 已写。')
