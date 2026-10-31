# -*- coding: utf-8 -*-
r"""账户归属修正 + 缺失账户新建 (抖音核对后的收尾)。

两件事:
  ① 新建缺失账户: 农业银行 / 工商银行 / 网商银行 (银行类, 仿建设银行)
                  微信零钱通 (钱包类, 仿微信钱包) —— 无则建, 有则跳过
  ② 账户校正: 核对_账户归属.csv 里「账本账户≠应有账户」的 11 笔 -> 改成应有账户
              (含 3 笔 no 的商户, 渠道本身确实不符, 一并改)
     另: 核对_月度_未归账户明细.csv 中「账户已存在但 account_id 缺失」的 -> 补 account_id
        (如 recon017 工商银行)

安全: 写前备份; 只改单元格; 更新 accounts_count; 写后同进程校验; 出改动日志。
用法: set "DRY=1" && python apply_account_fix.py   # 只算不写
"""
import os, sys, csv, zipfile, shutil, re, time
from datetime import datetime, timedelta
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
ACC_CSV = os.path.join(LIST, '核对_账户归属.csv')
UNASSIGN_CSV = os.path.join(LIST, '核对_月度_未归账户明细.csv')
BAK = os.path.join(DATA, '备份', '账本_20261017_账户修正前.xlsx')
sys.path.insert(0, TOOLS)
import fastbook

_t0 = time.perf_counter()
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
C = {'账本': 0, '分类': 1, '子分类': 2, '货币': 3, '金额': 4, '账户': 5, '记录人': 6, '日期': 7,
     '时间': 8, '标签': 9, '备注': 10, '收支': 11, 'source_uid': 12, 'record_type': 13,
     'ledger_id': 15, 'ledger_name': 16, 'category_id': 17, 'category_name': 18, 'subcategory_id': 19,
     'subcategory_name': 20, 'account_id': 22, 'account_name': 23, 'occurred_at_utc': 28,
     'timezone': 29, 'original_currency': 30, 'original_amount': 31, 'system_currency': 32,
     'system_amount': 33, 'account_amount': 35, 'ledger_amount': 37, 'note': 38, 'is_income': 39,
     'has_been_debited': 45, 'status': 46, 'source_has_image': 47, 'created_at_utc': 49,
     'modified_at_utc': 50}
NCOL = 53
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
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


# ---------------- 读账本 ----------------
_cols = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
hdr = [('' if x is None else str(x)) for x in _recs[0]]
I = {k: hdr.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                  'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
rn = 1
uid2row, books = {}, []
for row in _recs[1:]:
    rn += 1
    g = lambda k: (row[I[k]] if I[k] < len(row) and row[I[k]] is not None else None)
    if not row or g('d') is None:
        continue
    u = str(g('u') or '')
    uid2row[u] = rn
    books.append({'u': u, 'acc': str(g('acc') or '')})
mark('读账本 %d 行' % len(books))


# ---------------- ① 新建缺失账户 ----------------
acc_rows = list(fastbook.read_sheet(BOOK, 'Accounts')[1:])
ACC_ID = {str(r[1]): r[0] for r in acc_rows if r and r[0]}
NEW_ACC = {}
_uid_base = int(EPOCH * 1000)
# (name, atype, zero_mode, in_assets, color)
SPEC = [('农业银行', 0, 0, 0, '1A6B3C'),
        ('工商银行', 0, 0, 0, 'B8232F'),
        ('网商银行', 0, 0, 0, 'FF6A00'),
        ('微信零钱通', 1, 0, 1, '07C160')]
for name, atype, zero_mode, in_assets, color in SPEC:
    if name in ACC_ID:
        print('① 账户已存在: %s (%s)' % (name, ACC_ID[name]))
    else:
        uid = '108%013d%d___defaultOwner__' % (_uid_base, len(NEW_ACC))
        while uid in ACC_ID or uid in NEW_ACC.values():
            _uid_base += 1
            uid = '108%013d%d___defaultOwner__' % (_uid_base, len(NEW_ACC))
        NEW_ACC[name] = uid
        ACC_ID[name] = uid
print('① 现有账户 %d 个; 新建: %s' % (len(ACC_ID) - len(NEW_ACC), NEW_ACC))


def acct_xml(rid, uid, name, atype, zero_mode, in_assets, icon, color):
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
for name, atype, zero_mode, in_assets, color in SPEC:
    if name in NEW_ACC:
        ACC_XML.append(acct_xml(rid, NEW_ACC[name], name, atype, zero_mode, in_assets, 'icon_add_account_2', color))
        rid += 1
n_new = len(ACC_XML)
print('① 待写账户行 %d' % n_new)


# ---------------- ② 账户校正(读账户归属 CSV) ----------------
acc_hits = []
for m in list(csv.reader(open(ACC_CSV, encoding='utf-8-sig')))[1:]:
    if len(m) < 13:
        continue
    uid, want, have = m[12], str(m[7]).strip(), str(m[8]).strip()
    if not uid or not want:
        continue
    if want not in ACC_ID:
        print('  ! 应有账户无对应账户(跳过): %s -> %s' % (uid, want))
        continue
    if want == have:                      # 已正确(含原账户为空时进入下方修正)
        continue
    acc_hits.append((uid, have, want))
print('② 账户校正 %d 笔' % len(acc_hits))


# ---------------- ③ 未归账户补 account_id ----------------
unassign_fix = []
for r in list(csv.reader(open(UNASSIGN_CSV, encoding='utf-8-sig')))[1:]:
    if len(r) < 7:
        continue
    uid, aname = r[6], str(r[2]).strip()
    if not uid or not aname:
        continue
    if aname in ACC_ID:
        unassign_fix.append((uid, aname))
print('③ 未归账户补 account_id %d 笔' % len([x for x in unassign_fix if x[1] in ACC_ID]))


# ---------------- 改 DOM ----------------
if DRY:
    print('\nDRY=1: 只算不写。')
    print('  新增账户: %s' % NEW_ACC)
    print('  账户校正样例:')
    for uid, h, w in acc_hits[:12]:
        print('    %s %s -> %s' % (uid, h, w))
    print('  未归补ID样例:')
    for uid, a in unassign_fix:
        print('    %s -> %s' % (uid, a))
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
sd7 = root7.find('{%s}sheetData' % NS)
max7 = max(int(r.get('r')) for r in sd7.findall('{%s}row' % NS))
for xml in ACC_XML:
    sd7.append(etree.fromstring(xml))
new_max7 = max7 + n_new
dim7 = root7.find('{%s}dimension' % NS)
if dim7 is not None:
    dim7.set('ref', 'A1:AB%d' % new_max7)
for name, uid in NEW_ACC.items():
    log.append(['新增账户', uid, '', '账户', '(无)', name, '账户归属修正所需账户'])

# ② 账户校正
n_hit = 0
for uid, have, want in acc_hits:
    row_el = row_by_rn.get(uid2row.get(uid))
    if row_el is None:
        continue
    set_existing(row_el, C['账户'], want)
    set_existing(row_el, C['account_id'], ACC_ID[want])
    set_existing(row_el, C['account_name'], want)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['账户校正', uid, '', '账户', have, want, '按平台回单应有账户'])
    n_hit += 1

# ③ 未归账户补 account_id
n_una = 0
for uid, aname in unassign_fix:
    row_el = row_by_rn.get(uid2row.get(uid))
    if row_el is None:
        continue
    set_existing(row_el, C['account_id'], ACC_ID[aname])
    set_existing(row_el, C['account_name'], aname)
    log.append(['补account_id', uid, '', 'account_id', '(缺失)', aname, '未归账户补齐'])
    n_una += 1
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

# 写后校验
chk = zipfile.ZipFile(BOOK)
print('zip testzip is None:', chk.testzip() is None)
s7 = etree.fromstring(chk.read(S7))
print('账户行数 %d (原 %d + 新增 %d)' % (len(s7.find('{%s}sheetData' % NS).findall('{%s}row' % NS)), max7, n_new))
chk.close()

LOGP = os.path.join(LIST, '改动日志_账户修正.csv')
with open(LOGP, 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值', '说明'])
    cw.writerows(log)
print('改动日志 %d 条 -> 清单\\改动日志_账户修正.csv' % len(log))
print('汇总: 新增账户 %d / 账户校正 %d / 补account_id %d' % (n_new, n_hit, n_una))
mark('TOTAL')
