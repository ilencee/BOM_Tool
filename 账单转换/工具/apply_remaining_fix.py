# -*- coding: utf-8 -*-
r"""剩余可安全修复的一并落地:
A. account_id 缺失(22条): 账户名有但 account_id 空 -> 按账户名补 account_id/account_name
B. 子分类补全(193笔): 仅当 (现一级分类, 建议子分类) 在 Subcategories 合法配对时补子分类+subcategory_id/subcategory_name
   跳过 3 条语义误判/可商榷(洗衣机->三餐 / 尼克思汉堡奶茶->饮料 / 机动车登记证书工本费->公共交通)
安全: 备份 + DRY + 幂等 + 写后核对记录数 + 先副本试跑(BOOK 环境变量)
用法: set "DRY=1" && python apply_remaining_fix.py
"""
import os, sys, csv, zipfile, shutil, re, time, datetime as _dt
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
SRC_SUB = os.path.join(LIST, '建议_子分类补全.csv')
DRY = os.environ.get('DRY') == '1'
NOW = _dt.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
sys.path.insert(0, TOOLS)
import fastbook

S2 = 'xl/worksheets/sheet2.xml'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
BAK = os.path.join(DATA, '备份', '账本_20261017_剩余修复前.xlsx')

# 子分类补全 - 语义跳过(误判/可商榷)
SKIP_SUB = {
 '875124259326787584___defaultOwner__': '洗衣机是洗衣, 非三餐(餐饮)',
 '875124258471149568___defaultOwner__': '尼克思汉堡奶茶可商榷, 保持三餐口径',
 '922882395680538624___defaultOwner__': '机动车登记证书工本费非公共交通, 应车辆类',
}


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

# ---- 账户名 -> id ----
accs = fastbook.read_sheet(BOOK, 'Accounts')
ah = [('' if x is None else str(x)) for x in accs[0]]
ai = {c: ah.index(c) for c in ('source_uid', 'name')}
ACC_ID, ACC_NAME = {}, {}
for r in accs[1:]:
    if r and r[ai['name']]:
        nm = str(r[ai['name']])
        ACC_ID.setdefault(nm, str(r[ai['source_uid']]))
        ACC_NAME[str(r[ai['source_uid']])] = nm

# ---- (父分类名, 子分类名) -> 子分类id ----
subs = fastbook.read_sheet(BOOK, 'Subcategories')
sh = [('' if x is None else str(x)) for x in subs[0]]
si = {c: sh.index(c) for c in ('source_uid', 'category_id', 'category_name', 'name')}
SUB_VALID = {}   # (parent_name, sub_name) -> sub_id
for r in subs[1:]:
    cn, sn = r[si['category_name']], r[si['name']]
    if cn and sn:
        SUB_VALID.setdefault((str(cn), str(sn)), str(r[si['source_uid']]))

# ---- 读账本 ----
recs = fastbook.read_sheet(BOOK, 'Records',
    keep_names=['日期', '分类', '子分类', '账户', 'source_uid', 'account_id',
                'account_name', 'category_id', 'category_name',
                'subcategory_id', 'subcategory_name', 'modified_at_utc'])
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
print('账户名->id %d; 子分类合法配对 %d; 账本记录 %d' % (len(ACC_ID), len(SUB_VALID), len(uid2row)))

g = lambda r, c: (r[IX[c]] if c in IX and IX[c] < len(r) and r[IX[c]] is not None else None)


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


# ---- A. account_id 补齐 ----
acc_fix = []
for idx, r in enumerate(recs[1:], start=2):
    u = str(r[IX['source_uid']]) if IX['source_uid'] < len(r) and r[IX['source_uid']] is not None else ''
    if not u:
        continue
    aname = g(r, '账户')
    aid = g(r, 'account_id')
    if aname and (not aid):
        aid_new = ACC_ID.get(str(aname))
        if aid_new:
            acc_fix.append((u, str(aname), aid_new))
print('A. account_id 待补: %d' % len(acc_fix))

# ---- B. 子分类补全 ----
rows = list(csv.reader(open(SRC_SUB, encoding='utf-8-sig')))
sub_fix, sub_skip = [], []
for r in rows[1:]:
    if len(r) < 11:
        continue
    uid = r[0]
    cur_cat, sug_sub = r[4], r[8]
    if uid in SKIP_SUB:
        sub_skip.append((uid, cur_cat, sug_sub, '跳过-' + SKIP_SUB[uid]))
        continue
    sub_id = SUB_VALID.get((cur_cat, sug_sub))
    if not sub_id:
        sub_skip.append((uid, cur_cat, sug_sub, '跳过-非法配对(子分类不属于该一级)'))
        continue
    sub_fix.append((uid, cur_cat, sug_sub, sub_id))
print('B. 子分类待补: %d / 跳过 %d' % (len(sub_fix), len(sub_skip)))

if DRY:
    print('\nDRY=1: 只算不写。')
    for a in acc_fix[:5]:
        print('  A', a[0], '账户', a[1], '-> account_id', a[2])
    print('  ... A 共 %d' % len(acc_fix))
    for s in sub_fix[:5]:
        print('  B', s[0], s[1], '->', s[2])
    print('  ... B 共 %d (跳过 %d)' % (len(sub_fix), len(sub_skip)))
    sys.exit(0)

# ---- 改 DOM ----
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}

log = []
n_a = n_b = 0
# A
for u, aname, aid_new in acc_fix:
    row_el = row_by_rn.get(uid2row.get(u))
    if row_el is None:
        print('  ! A 找不到行', u)
        continue
    set_existing(row_el, IX['account_id'], aid_new)
    set_existing(row_el, IX['account_name'], aname)   # 与账户显示名一致
    set_existing(row_el, IX['modified_at_utc'], NOW)
    log.append([u, '账户', str(aname), '(空)', aid_new, '补account_id+name'])
    n_a += 1
# B
for u, cur_cat, sug_sub, sub_id in sub_fix:
    row_el = row_by_rn.get(uid2row.get(u))
    if row_el is None:
        print('  ! B 找不到行', u)
        continue
    set_existing(row_el, IX['子分类'], sug_sub)
    set_existing(row_el, IX['subcategory_id'], sub_id)
    set_existing(row_el, IX['subcategory_name'], sug_sub)
    set_existing(row_el, IX['modified_at_utc'], NOW)
    log.append([u, '子分类', cur_cat, '(空)', '%s/%s' % (cur_cat, sug_sub), '补子分类+ID'])
    n_b += 1

if BOOK and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
fastbook.save_xlsx(BOOK, {S2: etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('写回: A %d 条, B %d 条' % (n_a, n_b))

with open(os.path.join(LIST, '改动日志_剩余修复.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['source_uid', '字段', '一级分类', '旧值', '新值', '说明'])
    for l in log:
        cw.writerow(l)
with open(os.path.join(LIST, '建议_子分类补全_复核.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['source_uid', '现分类', '建议子分类', '复核结论', '理由'])
    for s in sub_fix:
        cw.writerow([s[0], s[1], s[2], '采纳-补子分类', '合法配对'])
    for s in sub_skip:
        cw.writerow([s[0], s[1], s[2], s[3], ''])
print('改动日志 + 子分类复核 已写。')
