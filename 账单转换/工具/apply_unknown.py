# -*- coding: utf-8 -*-
r"""把账本里「账户为空」的未归记录统一归到新建的「未知」账户, 后面再补充。

① 新建「未知」账户(钱包类, in_assets=False 不计入真实资产) —— 无则建, 有则跳过
② 核对_月度_未归账户明细.csv 中「账户为空」的行 -> 账户/account_id/account_name 设为 未知

安全: 写前备份; 只改单元格; 更新 accounts_count; 写后同进程校验; 出改动日志。
用法: set "DRY=1" && python apply_unknown.py   # 只算不写
"""
import os, sys, csv, zipfile, shutil, re, time
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
DRY = os.environ.get('DRY') == '1'
S7, S2, S1 = 'xl/worksheets/sheet7.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet1.xml'
UNASSIGN_CSV = os.path.join(LIST, '核对_月度_未归账户明细.csv')
BAK = os.path.join(DATA, '备份', '账本_20261017_未知账户前.xlsx')
UNKNOWN = '未知'
sys.path.insert(0, TOOLS)
import fastbook

_t0 = time.perf_counter()
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NCOL = 53
import datetime as _dt
NOW = _dt.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
EPOCH = time.time()


def mark(name):
    print('  [%6.2fs] %s' % (time.perf_counter() - _t0, name))


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def esc(s):
    return ''.join(c if ord(c) < 128 else '&#%d;' % ord(c) for c in str(s))


C = {'账户': 5, 'account_id': 22, 'account_name': 23, 'modified_at_utc': 50}


# ---------------- 读账本 ----------------
_cols = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
hdr = [('' if x is None else str(x)) for x in _recs[0]]
I = {k: hdr.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                  'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
rn = 1
uid2row = {}
for row in _recs[1:]:
    rn += 1
    g = lambda k: (row[I[k]] if I[k] < len(row) and row[I[k]] is not None else None)
    if not row or g('d') is None:
        continue
    u = str(g('u') or '')
    uid2row[u] = rn
mark('读账本 %d 行' % (len(uid2row)))


# ---------------- ① 新建未知账户 ----------------
acc_rows = list(fastbook.read_sheet(BOOK, 'Accounts')[1:])
ACC_ID = {str(r[1]): r[0] for r in acc_rows if r and r[0]}
NEW_ACC = {}
if UNKNOWN in ACC_ID:
    print('① 账户已存在: %s (%s)' % (UNKNOWN, ACC_ID[UNKNOWN]))
else:
    _uid_base = int(EPOCH * 1000)
    uid = '108%013d0___defaultOwner__' % _uid_base
    while uid in ACC_ID or uid in NEW_ACC.values():
        _uid_base += 1
        uid = '108%013d0___defaultOwner__' % _uid_base
    NEW_ACC[UNKNOWN] = uid
    ACC_ID[UNKNOWN] = uid
print('① 现有账户 %d 个; 新建: %s' % (len(ACC_ID) - len(NEW_ACC), NEW_ACC))


def acct_xml(rid, uid, name, atype, zero_mode, in_assets, color):
    cells = []
    def s(col, v):
        cells.append('<c r="%s%d" t="inlineStr"><is><t>%s</t></is></c>' % (col_letter(col), rid, esc(v)))
    def n(col, v):
        cells.append('<c r="%s%d" t="n"><v>%s</v></c>' % (col_letter(col), rid, v))
    def b(col, v):
        cells.append('<c r="%s%d" t="b"><v>%d</v></c>' % (col_letter(col), rid, v))
    s(0, uid); s(1, name); s(2, name); s(3, 'CNY')
    n(4, atype); n(5, 2)
    n(7, 0); n(8, 0)
    s(9, NOW); s(10, NOW)
    b(11, zero_mode); b(12, in_assets); b(13, 0)
    n(14, 0)
    b(16, 0); n(17, 0); b(18, 0); b(19, 0)
    s(20, NOW); n(21, 0); b(22, 0)
    n(23, '%.6f' % EPOCH)
    s(24, NOW); s(25, NOW); s(26, 'icon_add_account_2'); s(27, color)
    return '<row r="%d">%s</row>' % (rid, ''.join(cells))


ACC_XML = []
rid = len(acc_rows) + 1
if UNKNOWN in NEW_ACC:
    ACC_XML.append(acct_xml(rid, NEW_ACC[UNKNOWN], UNKNOWN, 1, 0, 0, '9E9E9E'))
    rid += 1
n_new = len(ACC_XML)
print('① 待写账户行 %d' % n_new)


# ---------------- ② 空账户 -> 未知 ----------------
targets = []
for r in list(csv.reader(open(UNASSIGN_CSV, encoding='utf-8-sig')))[1:]:
    if len(r) < 7:
        continue
    uid, aname = r[6], str(r[2]).strip()
    if not uid:
        continue
    if aname and aname != '(空)':   # 已有真实账户(含已建账户)的不在此处理
        continue
    targets.append(uid)
print('② 空账户待归未知 %d 笔' % len(targets))


if DRY:
    print('\nDRY=1: 只算不写。')
    print('  新增账户: %s' % NEW_ACC)
    print('  空账户->未知: %s' % targets)
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
root1 = etree.fromstring(z.read(S1))
root7 = etree.fromstring(z.read(S7))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}


def set_existing(row_el, col, value, kind='s'):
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
    if kind == 's':
        target.set('t', 'inlineStr')
        etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS).text = str(value)
    elif kind == 'n':
        etree.SubElement(target, '{%s}v' % NS).text = str(value)


log = []
# ① 账户行 -> sheet7
if ACC_XML:
    sd7 = root7.find('{%s}sheetData' % NS)
    max7 = max(int(r.get('r')) for r in sd7.findall('{%s}row' % NS))
    for xml in ACC_XML:
        sd7.append(etree.fromstring(xml))
    new_max7 = max7 + n_new
    dim7 = root7.find('{%s}dimension' % NS)
    if dim7 is not None:
        dim7.set('ref', 'A1:AB%d' % new_max7)
    for name, uid in NEW_ACC.items():
        log.append(['新增账户', uid, '', '账户', '(无)', name, '空账户暂存, 待补充'])

# ② 空账户 -> 未知
n_set = 0
for uid in targets:
    row_el = row_by_rn.get(uid2row.get(uid))
    if row_el is None:
        print('  ! 找不到行: %s' % uid)
        continue
    set_existing(row_el, C['账户'], UNKNOWN)
    set_existing(row_el, C['account_id'], ACC_ID[UNKNOWN])
    set_existing(row_el, C['account_name'], UNKNOWN)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['空账户归未知', uid, '', '账户', '(空)', UNKNOWN, '暂存未知, 后续补充'])
    n_set += 1
mark('改DOM')

dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % max(int(r.get('r')) for r in sd.findall('{%s}row' % NS)))
for rowx in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = rowx.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        tt = c.find('{%s}is/{%s}t' % (NS, NS))
        vv = c.find('{%s}v' % NS)
        tx = (tt.text if tt is not None else None) or (vv.text if vv is not None else None)
        if tx == 'accounts_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(int(nv.text) + n_new)
                print('_Manifest.accounts_count -> %s (+%d)' % (nv.text, n_new))

if BOOK == REAL and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
mark('备份')
fastbook.save_xlsx(BOOK, {S1: etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
                        S2: etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
                        S7: etree.tostring(root7, xml_declaration=True, encoding='UTF-8', standalone=True)})
mark('写回xlsx')

chk = zipfile.ZipFile(BOOK)
print('zip testzip is None:', chk.testzip() is None)
s7 = etree.fromstring(chk.read(S7))
print('账户行数 %d (原 %d + 新增 %d)' % (len(s7.find('{%s}sheetData' % NS).findall('{%s}row' % NS)), max7 if ACC_XML else len(acc_rows), n_new))
chk.close()

LOGP = os.path.join(LIST, '改动日志_未知账户.csv')
with open(LOGP, 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值', '说明'])
    cw.writerows(log)
print('改动日志 %d 条 -> 清单\\改动日志_未知账户.csv' % len(log))
print('汇总: 新增账户 %d / 空账户归未知 %d' % (n_new, n_set))
mark('TOTAL')
