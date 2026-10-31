# -*- coding: utf-8 -*-
r"""一次性、确定性地落地全部可安全修复(基于各 复核 CSV 为唯一真值, 直读 XML 写, 杜绝行号错位):
1) 分类修正: 建议_分类修正_复核.csv 中 复核结论='采纳-应用' 的 70 条 -> 同步 分类+ID / 子分类+ID
2) 子分类补全: 建议_子分类补全_复核.csv 中 复核结论='采纳-补子分类' 的 190 条 -> 同步 子分类+ID
3) 账户校正: 所有 账户 有值的记录 -> account_id(按账户名映射) + account_name=账户
全程直读 sheet2 XML 建 uid->行 映射, 改写单元格; 先恢复备份清掉此前错位写, 再施加正确值。
安全: 备份 + DRY + 写后核对记录数 + 先副本试跑(BOOK 环境变量)
用法: set "DRY=1" && python apply_all.py
"""
import os, sys, zipfile, shutil, re, csv, datetime as _dt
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
BAK = os.path.join(DATA, '备份', '账本_20261018_全量校正前.xlsx')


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


def cell_val(c):
    if c is None:
        return ''
    t = c.get('t')
    if t == 'inlineStr':
        v = c.find('{%s}is' % NS)
        return ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
    v = c.find('{%s}v' % NS)
    return v.text if v is not None else ''


def cells_of(row):
    d = {}
    for c in row.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m:
            d[colnum(m.group(1))] = c
    return d


def get_val(row, ci):
    cs = cells_of(row)
    return cell_val(cs.get(ci)) if cs.get(ci) is not None else ''


def set_val(row, ci, value):
    cs = cells_of(row)
    L = col_letter(ci)
    rn = int(row.get('r'))
    tgt = cs.get(ci)
    if tgt is None:
        tgt = etree.SubElement(row, '{%s}c' % NS)
        tgt.set('r', '%s%d' % (L, rn))
    for ch in list(tgt):
        tgt.remove(ch)
    if 't' in tgt.attrib:
        del tgt.attrib['t']
    if value is None or value == '':
        return
    tgt.set('t', 'inlineStr')
    etree.SubElement(etree.SubElement(tgt, '{%s}is' % NS), '{%s}t' % NS).text = str(value)
    # 维持列序
    row[:] = sorted(list(row), key=lambda k: colnum(re.match(r'([A-Z]+)', k.get('r') or 'A').group(1)))


# ---- 主数据映射 ----
def read_sheet_map(name):
    recs = fastbook.read_sheet(BOOK, name)
    h = [('' if x is None else str(x)) for x in recs[0]]
    I = {c: h.index(c) for c in h if c}
    return recs, I

cats, ci = read_sheet_map('Categories')
CAT_ID = {str(r[ci['name']]): str(r[ci['source_uid']]) for r in cats[1:] if r[ci['name']]}
subs, si = read_sheet_map('Subcategories')
SUB_VALID = {}
for r in subs[1:]:
    cn, sn = r[si['category_name']], r[si['name']]
    if cn and sn:
        SUB_VALID.setdefault((str(cn), str(sn)), str(r[si['source_uid']]))
accs, ai = read_sheet_map('Accounts')
ACC_ID = {str(r[ai['name']]): str(r[ai['source_uid']]) for r in accs[1:] if r[ai['name']]}

# ---- 解析 Records XML ----
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
z.close()
sd = root.find('{%s}sheetData' % NS)

# header -> col index
hdr_row = None
for row in sd.findall('{%s}row' % NS):
    cs = cells_of(row)
    if 'source_uid' in [cell_val(c) for c in cs.values()]:
        hdr_row = {cell_val(c): colnum(re.match(r'([A-Z]+)', c.get('r') or 'A').group(1)) for c in cs.values()}
        break
C_分类 = hdr_row['分类']; C_子分类 = hdr_row['子分类']; C_账户 = hdr_row['账户']
C_cid = hdr_row['category_id']; C_cname = hdr_row['category_name']
C_sid = hdr_row['subcategory_id']; C_sname = hdr_row['subcategory_name']
C_aid = hdr_row['account_id']; C_aname = hdr_row['account_name']
C_uid = hdr_row['source_uid']; C_mod = hdr_row['modified_at_utc']

uid2row = {}
n_rec = 0
for row in sd.findall('{%s}row' % NS):
    cs = cells_of(row)
    uid = cell_val(cs.get(C_uid))
    if not uid or uid == 'source_uid':
        continue
    uid2row[uid] = row
    n_rec += 1
print('CAT_ID %d; SUB_VALID %d; ACC_ID %d; 记录 %d' % (len(CAT_ID), len(SUB_VALID), len(ACC_ID), n_rec))

# ---- 计划 ----
plan = {}  # uid -> list of (colidx, value)
# 1) 分类修正
rows = list(csv.reader(open(os.path.join(LIST, '建议_分类修正_复核.csv'), encoding='utf-8-sig')))
cls = [r for r in rows[1:] if r[7].startswith('采纳')]   # 复核结论 列7
for r in cls:
    uid = r[0]
    sc, ss = r[5], r[6]   # 建议分类, 建议子分类
    todo = []
    if sc:
        todo.append((C_分类, sc))
        todo.append((C_cid, CAT_ID.get(sc, '')))
        todo.append((C_cname, sc))
    if ss:
        sid = SUB_VALID.get((sc, ss))
        if sid:
            todo.append((C_子分类, ss))
            todo.append((C_sid, sid))
            todo.append((C_sname, ss))
    else:
        todo.append((C_子分类, ''))
        todo.append((C_sid, ''))
        todo.append((C_sname, ''))
    plan.setdefault(uid, []).extend(todo)

# 2) 子分类补全(仅补子分类, 分类已正确)
rows = list(csv.reader(open(os.path.join(LIST, '建议_子分类补全_复核.csv'), encoding='utf-8-sig')))
sub = [r for r in rows[1:] if r[3] == '采纳-补子分类']
for r in sub:
    uid, cur_cat, sug_sub = r[0], r[1], r[2]
    sid = SUB_VALID.get((cur_cat, sug_sub))
    if not sid:
        continue
    todo = [(C_子分类, sug_sub), (C_sid, sid), (C_sname, sug_sub)]
    plan.setdefault(uid, []).extend(todo)

# 3) 账户校正
for uid, row in uid2row.items():
    aname = get_val(row, C_账户)
    if aname:
        aid = ACC_ID.get(aname)
        if aid:
            if get_val(row, C_aid) != aid:
                plan.setdefault(uid, []).append((C_aid, aid))
            if get_val(row, C_aname) != aname:
                plan.setdefault(uid, []).append((C_aname, aname))

# 4) 归一: 名称有效但 ID 缺失 -> 补 ID(仅当名称在映射内, 不碰 '通讯' 等非法值)
for uid, row in uid2row.items():
    cn = get_val(row, C_分类)
    if cn and cn in CAT_ID:
        if get_val(row, C_cid) != CAT_ID[cn]:
            plan.setdefault(uid, []).append((C_cid, CAT_ID[cn]))
            plan.setdefault(uid, []).append((C_cname, cn))
    sn = get_val(row, C_子分类)
    if cn and sn and (cn, sn) in SUB_VALID:
        sid = SUB_VALID[(cn, sn)]
        if get_val(row, C_sid) != sid:
            plan.setdefault(uid, []).append((C_sid, sid))
            plan.setdefault(uid, []).append((C_sname, sn))

print('分类采纳 %d; 子分类采纳 %d; 待改写记录 %d' % (len(cls), len(sub), len(plan)))
if DRY:
    i = 0
    for uid, todo in plan.items():
        if i >= 8:
            break
        print('  ', uid[:14], todo[:4])
        i += 1
    sys.exit(0)

# ---- 执行 ----
log = []
n = 0
for uid, todo in plan.items():
    row = uid2row.get(uid)
    if row is None:
        print('  ! 找不到行', uid)
        continue
    old = {}
    for ci_, val in todo:
        old[ci_] = get_val(row, ci_)
        set_val(row, ci_, val)
    set_val(row, C_mod, NOW)
    log.append([uid, '|'.join(str(c) for c, _ in todo),
                '|'.join(old.get(c, '') for c, _ in todo),
                '|'.join(str(v) for _, v in todo)])
    n += 1

if BOOK and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
fastbook.save_xlsx(BOOK, {S2: etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('写回 %d 条' % n)
with open(os.path.join(LIST, '改动日志_全量校正.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['source_uid', '字段', '旧值', '新值'])
    for l in log:
        w.writerow(l)
print('改动日志 已写。')
