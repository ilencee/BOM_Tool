# -*- coding: utf-8 -*-
r"""把抖音(抖音支付)核对结果落盘到 数据\账本.xlsx。

三件事(全部限定在 2025-01-01~2026-09-30, 不动更早):
  ① 新增账户: 抖音月付(信用类, 仿花呗) / 抖音零钱(钱包类, 仿支付宝) —— 无则建, 有则跳过
  ② 账户校正: 已匹配但账本账户≠回单收/付款方式的 -> 改成回单渠道(双向唯一, 不借改)
  ③ 补录: 核对_平台有账本无_抖音_*.csv 里的笔(含 0 元购, 仅留痕)
        - 收/付款方式 建行/招行 -> 建设银行/招商银行
        - 抖音月付/抖音零钱 -> 新建的对应账户
        - 退款(收入) -> 按回单里同额更早的支出推断原渠道(查不到原路则跳过)
        - 组合支付(抖音零钱&建行) -> 记抖音零钱(不放大信用卡负债)

安全: 写前备份; 只追加/改单元格; 更新 dimension / records_count; 写后同进程校验。
用法: DRY=1 python apply_douyin.py   # 只算不写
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
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')  # 与 reconcile_douyin.py 同一份 清单
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
DRY = os.environ.get('DRY') == '1'
SUF = '_20250101-20260930'
D0, D1 = '2025-01-01', '2026-09-30'
S7, S2, S1 = 'xl/worksheets/sheet7.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet1.xml'
MISS = os.path.join(LIST, '核对_平台有账本无_抖音' + SUF + '.csv')
MATCH = os.path.join(LIST, '核对_已匹配_抖音' + SUF + '.csv')
DY1 = os.path.join(LIST, '回单_抖音_20250101-20250930.csv')
DY2 = os.path.join(LIST, '回单_抖音_20251001-20260930.csv')
BAK = os.path.join(DATA, '备份', '账本_20261017_抖音核对前.xlsx')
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
LEDGER_ID = '634178915107078144___defaultOwner__'
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
EPOCH = time.time()


def mark(name):
    print('  [%6.2fs] %s' % (time.perf_counter() - _t0, name))


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1,26)
        s = chr(65 + r) + s
    return s


def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None


def mm(t):
    return str(t or '').rstrip('Z')[:5]


def to_utc(d, t):
    t2 = t if len(str(t).split(':')) == 3 else str(t) + ':00'
    dt = datetime.strptime(d + ' ' + t2, '%Y-%m-%d %H:%M:%S') - timedelta(hours=8)
    return dt.strftime('%Y-%m-%dT%H:%M:%S.000Z')


def esc(s):
    return ''.join(c if ord(c) < 128 else '&#%d;' % ord(c) for c in str(s))


# ---------------- 读账本 ----------------
_cols = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
hdr = [('' if x is None else str(x)) for x in _recs[0]]
I = {k: hdr.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                  'acc': '账户', 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
rn, uid2row = 1, {}
books = []
for row in _recs[1:]:
    rn += 1
    g = lambda k: (row[I[k]] if I[k] < len(row) and row[I[k]] is not None else None)
    if not row or g('d') is None:
        continue
    u = str(g('u') or '')
    uid2row[u] = rn
    books.append({'u': u, 'd': str(g('d')), 't': str(g('t') or ''), 'a': amt(g('a')),
                  'c': str(g('c') or ''), 's': str(g('s') or ''), 'acc': str(g('acc') or ''),
                  'io': str(g('io') or ''), 'n': str(g('n') or '')})
_seen = set(uid2row)
cat_id, sub_id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and r[0]:
        cat_id[r[3]] = r[0]
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and r[0]:
        sub_id[(r[2], r[3])] = r[0]
mark('读账本 %d 行' % len(books))


# ---------------- 现有账户 + 新增抖音账户 ----------------
acc_rows = list(fastbook.read_sheet(BOOK, 'Accounts')[1:])
ACC_ID = {str(r[1]): r[0] for r in acc_rows if r and r[0]}
NEW_ACC = {}
_uid_base = int(EPOCH * 1000)
for _i, name in enumerate(('抖音月付', '抖音零钱')):
    if name in ACC_ID:
        print('① 账户已存在: %s (%s)' % (name, ACC_ID[name]))
    else:
        uid = '108%013d%d___defaultOwner__' % (_uid_base, _i)
        while uid in ACC_ID or uid in NEW_ACC.values():
            _uid_base += 1
            uid = '108%013d%d___defaultOwner__' % (_uid_base, _i)
        NEW_ACC[name] = uid
        ACC_ID[name] = uid
print('① 现有账户 %d 个; 新增抖音账户: %s' % (len(ACC_ID) - len(NEW_ACC), NEW_ACC))

# 账户行 XML (仿现有模板)
def acct_xml(rid, uid, name, atype, zero_mode, in_assets, icon, color):
    cells = []
    def s(col, v):
        cells.append('<c r="%s%d" t="inlineStr"><is><t>%s</t></is></c>' % (col_letter(col), rid, esc(v)))
    def n(col, v):
        cells.append('<c r="%s%d" t="n"><v>%s</v></c>' % (col_letter(col), rid, v))
    def b(col, v):
        cells.append('<c r="%s%d" t="b"><v>%d</v></c>' % (col_letter(col), rid, v))
    s(0, uid); s(1, name); s(2, name); s(3, 'CNY')
    n(4, atype); n(5, 2)                       # account_type, bank_type
    n(7, 0); n(8, 0)                            # credit_limit, liability
    s(9, NOW); s(10, NOW)
    b(11, zero_mode); b(12, in_assets); b(13, 0) # zero_mode, in_assets, hidden_assets
    n(14, 0)                                    # statement_day
    b(16, 0); n(17, 0); b(18, 0); b(19, 0)      # has_reminder, bill_day, include_bill_day, has_migrated_data
    s(20, NOW); n(21, 0); b(22, 0)              # changelog_start, status, is_default
    n(23, '%.6f' % EPOCH)                        # sort_order
    s(24, NOW); s(25, NOW); s(26, icon); s(27, color)
    return '<row r="%d">%s</row>' % (rid, ''.join(cells))

ACC_XML = []
rid = len(acc_rows) + 1
for name, uid in NEW_ACC.items():
    if name == '抖音月付':
        ACC_XML.append(acct_xml(rid, uid, name, 0, 0, 0, 'icon_add_account_2', 'FE2C55'))
    else:  # 抖音零钱
        ACC_XML.append(acct_xml(rid, uid, name, 1, 1, 1, 'icon_add_account_2', 'FE2C55'))
    rid += 1
n_new = len(ACC_XML)
print('① 待写账户行 %d' % n_new)


# ---------------- ② 账户校正(读已匹配 CSV) ----------------
def acc_of(pay):
    if '建设银行' in (pay or ''):
        return '建设银行'
    if '招商银行' in (pay or ''):
        return '招商银行'
    if '抖音月付' in (pay or ''):
        return '抖音月付'
    if '抖音零钱' in (pay or ''):
        return '抖音零钱'
    return None

acc_hits = []
for m in list(csv.reader(open(MATCH, encoding='utf-8-sig')))[1:]:
    if not (D0 <= m[0] <= D1):
        continue
    pay, bacc, buid = m[4], m[8], m[11]
    e = acc_of(pay)
    if not e or e not in ACC_ID or e == bacc or bacc not in ACC_ID:
        continue
    acc_hits.append((buid, bacc, e, pay))
print('② 账户校正 %d 笔(迁移: %s)' % (len(acc_hits),
      dict(sorted(__import__('collections').Counter((b, e) for _, b, e, _ in acc_hits).items()))))


# ---------------- ③ 补录(读缺口 CSV) ----------------
# 退款 -> 原渠道推断: 回单里同额且更早的支出
stmts = []
for p in (DY1, DY2):
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        a = amt(r['金额（元）'])
        if a is None:
            continue
        stmts.append({'d': str(r['交易时间'])[:10], 'a': a, 'io': r['收支'].strip(), 'pay': r['收/付款方式'].strip()})
exp_by_amt = __import__('collections').defaultdict(list)
for s in stmts:
    if s['io'] == '支出':
        exp_by_amt[s['a']].append(s)

# 账本里已有的「退款/收入」占用的 (日,额,账户) —— 推断原渠道时须避开,
# 否则同一天同额的两笔退款(招行/建行各一笔)会被推断成同一个渠道而漏加。
_refund_taken = {(b['d'], b['a'], b['acc']) for b in books
                 if b['io'] == '收入' and b['a'] is not None}

def refund_acc(rdate, ramt, taken=None):
    cands = [s for s in exp_by_amt.get(ramt, []) if s['d'] <= rdate]
    if not cands:
        return None
    taken_acc = set(taken or ())
    taken_acc |= {acc for (d, a, acc) in _refund_taken if d == rdate and a == ramt}
    free = [s for s in cands if acc_of(s['pay']) not in taken_acc]
    c = max(free if free else cands, key=lambda s: s['d'])   # 取最近一笔「未被占用」的支出
    return acc_of(c['pay'])

to_add, skipped, _taken_refund = [], [], set()
for r in list(csv.reader(open(MISS, encoding='utf-8-sig')))[1:]:
    ad, at, ramt, rio, pay, peer = r[0], r[1], amt(r[2]), r[3], r[4], r[5]
    if D0 <= ad <= D1 and ramt is not None:
        if pay == '退款':
            acc = refund_acc(ad, ramt, taken=_taken_refund)
            if acc is not None:
                _taken_refund.add((ad, ramt, acc))    # 本批内同额退款也错开账户
        else:
            acc = acc_of(pay)
            if '组合' in pay:                 # 抖音零钱&建设银行 -> 记抖音零钱(不放大信用卡负债)
                acc = '抖音零钱'
        if acc is None or acc not in ACC_ID:
            skipped.append((ad, ramt, ('退款 查不到原路' if pay == '退款' else '账户=%s 无对应' % pay), peer))
            continue
        to_add.append((ad, at, ramt, rio, peer, acc))
print('③ 补录 %d 笔 (含 0 元购 %d 笔); 跳过 %d 笔: %s' % (
    len(to_add), sum(1 for x in to_add if x[2] == 0), len(skipped), skipped[:6]))
print('   账户分布: %s' % dict(__import__('collections').Counter(x[5] for x in to_add)))


# ---------------- 改 DOM ----------------
if DRY:
    print('\nDRY=1: 只算不写。')
    print('  新增账户: %s' % NEW_ACC)
    print('  账户校正样例:')
    for buid, b, e, pay in acc_hits[:8]:
        print('    %s %s -> %s  (%s)' % (buid, b, e, pay))
    print('  补录样例:')
    for ad, at, ramt, rio, peer, acc in to_add[:14]:
        print('    %s %s %8.2f %s | %-12s %s' % (ad, at, ramt, rio, acc, peer[:16]))
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
root1 = etree.fromstring(z.read(S1))
root7 = etree.fromstring(z.read(S7))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}
max_rn = max(row_by_rn)


def cell_xml(parent, col, value, kind='s'):
    c = etree.SubElement(parent, '{%s}c' % NS)
    c.set('r', '%s%d' % (col_letter(col), int(parent.get('r'))))
    if kind == 's':
        c.set('t', 'inlineStr')
        etree.SubElement(etree.SubElement(c, '{%s}is' % NS), '{%s}t' % NS).text = str(value)
    elif kind == 'n':
        etree.SubElement(c, '{%s}v' % NS).text = str(value)
    elif kind == 'b':
        c.set('t', 'b')
        etree.SubElement(c, '{%s}v' % NS).text = '1' if value else '0'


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
        for cc in sorted(row_el.findall('{%s}c' % NS), key=lambda cc: sum((ord(ch) - 64) * 26 ** i
                     for i, ch in enumerate(re.match(r'([A-Z]+)', cc.get('r') or '').group(1)[::-1]))):
            row_el.append(cc)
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
    elif kind == 'b':
        target.set('t', 'b')
        etree.SubElement(target, '{%s}v' % NS).text = '1' if value else '0'


log = []
# ① 账户行 -> sheet7
sd7 = root7.find('{%s}sheetData' % NS)
max7 = max(int(r.get('r')) for r in sd7.findall('{%s}row' % NS))
for xml in ACC_XML:
    el = etree.fromstring(xml)
    sd7.append(el)
new_max7 = max7 + n_new
dim7 = root7.find('{%s}dimension' % NS)
if dim7 is not None:
    dim7.set('ref', 'A1:AB%d' % new_max7)
for name, uid in NEW_ACC.items():
    log.append(['新增账户', uid, '', '账户', '(无)', name, '抖音支付专属账户'])

# ② 账户校正
for buid, bacc, e, pay in acc_hits:
    row_el = row_by_rn.get(uid2row.get(buid))
    if row_el is None:
        continue
    set_existing(row_el, C['账户'], e)
    set_existing(row_el, C['account_id'], ACC_ID[e])
    set_existing(row_el, C['account_name'], e)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['账户校正', buid, '', '账户', bacc, e, '按抖音回单 %s' % pay])

# ③ 补录  (去重: 秒级精确 + 本脚本曾补录的 dyhis* 分钟级; 不与普通手动记录分钟级相撞,
#          避免「不同商户同日同分同额同账户」被误判重复而漏补 —— 缺口以 reconcile MISS 为准)
pre_min = {(b['d'], b['a'], b['acc'], mm(b['t'])) for b in books if b['u'].startswith('dyhis')}
exist_sec = set()
added, n_dup, seq = 0, 0, 0
for ad, at, aa, rio, peer, acc in sorted(to_add, key=lambda x: (x[0], x[1])):
    sec = at if str(at).count(':') == 2 else str(at) + ':00'
    if (ad, aa, acc, sec) in exist_sec:
        n_dup += 1
        continue
    if (ad, aa, acc, mm(at)) in pre_min:      # 与既有记录同分同额同账户(含跨轨道) -> 同一笔, 跳过
        n_dup += 1
        continue
    exist_sec.add((ad, aa, acc, sec))
    if rio == '收入':
        ecat, esub = '红包', None
    elif '抖音生活服务' in peer:
        ecat, esub = '餐饮美食', '三餐'
    elif '亲友付' in peer:
        ecat, esub = '人情往来', None
    elif '抖音电商' in peer:
        ecat, esub = '日常购物', '居家日用'
    elif '丰巢' in peer:
        ecat, esub = '工作办公', '快递寄件'
    elif '微博视界' in peer or '直播' in peer:
        ecat, esub = '娱乐休闲', '休闲观影'
    else:
        ecat, esub = '其他杂项', None
    seq += 1
    uid = 'dyhis%03d___defaultOwner__' % seq
    while uid in _seen:
        seq += 1
        uid = 'dyhis%03d___defaultOwner__' % seq
    _seen.add(uid)
    added += 1
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + added))
    t2 = sec
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'),
        C['子分类']: (esub, 's') if esub else None, C['货币']: ('CNY', 's'),
        C['金额']: ('%g' % aa, 's'), C['账户']: (acc, 's'),
        C['记录人']: ('明天', 's'), C['日期']: (ad, 's'), C['时间']: (t2 + 'Z', 's'),
        C['备注']: (peer, 's'), C['收支']: (rio, 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('income' if rio == '收入' else 'expense', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get(ecat), 's'),
        C['category_name']: (ecat, 's'),
        C['subcategory_id']: (sub_id.get((ecat, esub)), 's') if esub else None,
        C['subcategory_name']: (esub, 's') if esub else None,
        C['account_id']: (ACC_ID[acc], 's'), C['account_name']: (acc, 's'),
        C['occurred_at_utc']: (to_utc(ad, t2), 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (aa, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (aa, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'), C['note']: (peer, 's'),
        C['is_income']: (rio == '收入', 'b'), C['has_been_debited']: (True, 'b'),
        C['status']: (0, 'n'), C['source_has_image']: (0, 'n'),
        C['created_at_utc']: (NOW, 's'), C['modified_at_utc']: (NOW, 's'),
    }
    for col in range(NCOL):
        v = vals.get(col)
        if v is None:
            continue
        val, kind = v
        if val is None or val == '':
            continue
        cell_xml(row_el, col, val, kind)
    log.append(['补录', uid, ad, '新增', '-',
                '%s %s/%s %s元 %s' % (rio, ecat, esub or '-', aa, peer[:30])])
mark('改DOM')

new_max = max_rn + added
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % new_max)
for rowx in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = rowx.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        tx = None
        tt = c.find('{%s}is/{%s}t' % (NS, NS))
        vv = c.find('{%s}v' % NS)
        tx = (tt.text if tt is not None else None) or (vv.text if vv is not None else None)
        if tx == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(len(uid2row) + added)
                print('_Manifest.records_count -> %s' % nv.text)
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

# ---------------- 写后校验 ----------------
chk = zipfile.ZipFile(BOOK)
print('zip testzip is None:', chk.testzip() is None)
s2 = etree.fromstring(chk.read(S2))
rows2 = s2.find('{%s}sheetData' % NS).findall('{%s}row' % NS)
print('实体行数 %d (原 %d + 补录 %d), dimension %s' % (len(rows2), len(row_by_rn), added,
      s2.find('{%s}dimension' % NS).get('ref')))
s7 = etree.fromstring(chk.read(S7))
print('账户行数 %d (原 %d + 新增 %d)' % (len(s7.find('{%s}sheetData' % NS).findall('{%s}row' % NS)),
      max7, n_new))
chk.close()

LOGP = os.path.join(LIST, '改动日志_抖音核对.csv')
with open(LOGP, 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值', '说明'])
    cw.writerows(log)
print('改动日志 %d 条 -> 清单\\改动日志_抖音核对.csv' % len(log))
print('汇总: 新增账户 %d / 账户校正 %d / 补录 %d (防重复跳过 %d, 退款查无原路跳过 %d)' % (
    n_new, len(acc_hits), added, n_dup, len(skipped)))
mark('TOTAL')
