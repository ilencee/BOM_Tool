# -*- coding: utf-8 -*-
r"""把联合核对剩下的待办一次处理完（默认 DRY，只打印）:

1) 抖音重复 3 行删除 + 1 行账户校正（2025-12-11 / 12-20，依据抖音回单付款方式）
2) 账户不一致 4 笔按回单付款方式校正（支付宝 8.19、抖音 13.60/9.90/12.60）
3) 空账户回填：已被平台匹配到的空账户行，按回单「收/付款方式」写账户
4) 收支方向修正 1 笔（2025-10-21 0.12 淘金币提现：支出 -> 收入）
5) 日期修正 1 笔（2026-08-17 0.01 花呗 抽纸 -> 08-18，回单成功日在 18 日）
6) 收入缺口 6 笔补录（微信活动补贴金/签到现金，分类=红包）

用法: set "APPLY=1" && python finalize_pending.py
"""
import os, sys, csv, re, zipfile, shutil
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
C = {'账本': 0, '分类': 1, '子分类': 2, '货币': 3, '金额': 4, '账户': 5, '记录人': 6,
     '日期': 7, '时间': 8, '备注': 10, '收支': 11, 'source_uid': 12, 'record_type': 13,
     'ledger_id': 15, 'ledger_name': 16, 'category_id': 17, 'category_name': 18,
     'subcategory_id': 19, 'subcategory_name': 20, 'account_id': 22, 'account_name': 23,
     'occurred_at_utc': 28, 'timezone': 29, 'original_currency': 30, 'original_amount': 31,
     'system_currency': 32, 'system_amount': 33, 'account_amount': 35, 'ledger_amount': 37,
     'note': 38, 'is_income': 39, 'has_been_debited': 45, 'status': 46,
     'source_has_image': 47, 'created_at_utc': 49, 'modified_at_utc': 50}
NCOL = 53
ACC_ID = {'招商银行': '927667971113877504___defaultOwner__',
          '建设银行': '1055220970240868373___defaultOwner__',
          '蚂蚁花呗': '927668583914274816___defaultOwner__',
          '支付宝': '585902493062397952___defaultOwner__',
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__'}
LEDGER_ID = '634178915107078144___defaultOwner__'
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')


def map_account(pay):
    p = (pay or '').strip()
    if not p or '&' in p:
        return None
    for key, name in [('花呗', '蚂蚁花呗'), ('抖音零钱', '抖音零钱'), ('抖音月付', '抖音月付'),
                      ('零钱', '微信钱包'), ('余额宝', '支付宝'), ('账户余额', '支付宝'),
                      ('招商银行', '招商银行'), ('建设银行', '建设银行'),
                      ('工商银行', '工商银行'), ('农业银行', '农业银行'),
                      ('网商银行', '网商银行')]:
        if key in p:
            return name
    return None


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def cell_val(row_el, col):
    letter = col_letter(col)
    for c in row_el.findall('{%s}c' % NS):
        if re.fullmatch(letter + r'\d+', c.get('r') or ''):
            t = c.find('{%s}is/{%s}t' % (NS, NS))
            v = c.find('{%s}v' % NS)
            return (t.text if t is not None else None) or (v.text if v is not None else '') or ''
    return ''


def set_existing(row_el, col, value, kind='s'):
    letter = col_letter(col)
    target = next((c for c in row_el.findall('{%s}c' % NS)
                   if re.fullmatch(letter + r'\d+', c.get('r') or '')), None)
    if target is None:
        target = etree.SubElement(row_el, '{%s}c' % NS)
        target.set('r', '%s%d' % (letter, int(row_el.get('r'))))
        cells = row_el.findall('{%s}c' % NS)
        for cc in sorted(cells, key=lambda cc: len(re.match(r'([A-Z]+)', cc.get('r')).group(1))):
            row_el.append(cc)
    for ch in list(target):
        target.remove(ch)
    target.attrib.pop('t', None)
    if value is None or value == '':
        return
    if kind == 's':
        target.set('t', 'inlineStr')
        t = etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS)
        t.text = str(value)
    elif kind == 'n':
        etree.SubElement(target, '{%s}v' % NS).text = str(value)
    elif kind == 'b':
        target.set('t', 'b')
        etree.SubElement(target, '{%s}v' % NS).text = '1' if value else '0'


def cell_xml(parent, col, value, kind='s'):
    c = etree.SubElement(parent, '{%s}c' % NS)
    c.set('r', '%s%d' % (col_letter(col), int(parent.get('r'))))
    if kind == 's':
        c.set('t', 'inlineStr')
        t = etree.SubElement(etree.SubElement(c, '{%s}is' % NS), '{%s}t' % NS)
        t.text = str(value)
    elif kind == 'n':
        etree.SubElement(c, '{%s}v' % NS).text = str(value)
    elif kind == 'b':
        c.set('t', 'b')
        etree.SubElement(c, '{%s}v' % NS).text = '1' if value else '0'


# ---------- 读账本 ----------
COLS = ['日期', '时间', '金额', '收支', '账户', '备注', '分类', '子分类', 'source_uid']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=COLS)
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'io': '收支',
                                 'acc': '账户', 'n': '备注', 'c': '分类', 's': '子分类',
                                 'u': 'source_uid'}.items()}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


uid2rn = {}
for i, r in enumerate(rows[1:], start=2):
    u = g(r, 'u')
    if u:
        uid2rn[u] = i
cat_id = {r[3]: r[0] for r in fastbook.read_sheet(BOOK, 'Categories')[1:] if r and len(r) > 3 and r[0]}
sub_id = {(r[2], r[3]): r[0] for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:] if r and len(r) > 3 and r[0]}

pairs = list(csv.DictReader(open(os.path.join(LIST, '联合核对_匹配明细.csv'), encoding='utf-8-sig')))

# ---------- 计划 ----------
DEL = ['dyhis085___defaultOwner__', 'dyhis084___defaultOwner__', 'dyhis087___defaultOwner__']
ACC_FIX = []
for r in pairs:
    if r['账户一致'] != '不一致':
        continue
    key = (r['平台'], r['回单日期'], float(r['金额']))
    if key in {('支付宝', '2025-10-13', 8.19), ('抖音', '2026-06-23', 13.6),
               ('抖音', '2026-07-30', 9.9), ('抖音', '2026-08-03', 12.6)}:
        acc = map_account(r['付款方式'])
        if acc:
            ACC_FIX.append((r['账本uid'], acc, '%s %s %.2f' % (r['平台'], r['回单日期'], float(r['金额']))))
ACC_FIX.append(('1021133548091867137___defaultOwner__', '招商银行', '抖音 2025-12-11 20:27 11.90'))

FILL = []
for r in pairs:
    if r['账本账户'].strip() not in ('', '未知'):
        continue
    acc = map_account(r['付款方式'])
    if acc and r['账本uid'] not in DEL:
        FILL.append((r['账本uid'], acc, '%s %s %.2f' % (r['平台'], r['回单日期'], float(r['金额']))))

# 实际方向错误: 2025-10-21 0.12 支出 -> 收入
DIR_UID = None
for r in rows[1:]:
    if str(g(r, 'd'))[:10] == '2025-10-21' and abs(float(g(r, 'a') or 0) - 0.12) < 0.001 \
            and '淘金币' in g(r, 'n'):
        DIR_UID = g(r, 'u')
        break

DATE_FIX = None
for r in rows[1:]:
    if str(g(r, 'd'))[:10] == '2026-08-17' and abs(float(g(r, 'a') or 0) - 0.01) < 0.001 \
            and '抽纸' in g(r, 'n'):
        DATE_FIX = g(r, 'u')
        break

INC = [r for r in csv.DictReader(open(os.path.join(LIST, '联合核对_回单未匹配.csv'),
                                      encoding='utf-8-sig'))
       if r['收支'] == '收入' and r['中性'] == '否']

print('删除重复行 %d' % len(DEL))
print('账户校正 %d' % len(ACC_FIX))
for u, acc, why in ACC_FIX:
    print('   %s -> %s  (%s)' % (u[:22], acc, why))
print('空账户回填 %d 行' % len(FILL))
print('方向修正: %s (2025-10-21 0.12 支出->收入)' % (DIR_UID or '未找到'))
print('日期修正: %s (2026-08-17 0.01 -> 08-18)' % (DATE_FIX or '未找到'))
print('收入补录 %d 笔:' % len(INC))
for r in INC:
    print('   %s %s %8.2f %s' % (r['日期'], r['时间'], float(r['金额']), r['交易对方'][:16]))

if not APPLY:
    print('\n(未写账本; set "APPLY=1" && python finalize_pending.py)')
    sys.exit(0)

# ---------- 写 ----------
bak = os.path.join(DATA, '账本.xlsx.bak_收尾_%s' % datetime.now().strftime('%Y%m%d_%H%M%S'))
shutil.copy2(BOOK, bak)
print('备份 ->', os.path.basename(bak))

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(el.get('r')): el for el in sd.findall('{%s}row' % NS)}

log = []


def row_of(uid):
    rn = uid2rn.get(uid)
    if rn is None:
        return None
    el = row_by_rn.get(rn)
    if el is None or cell_val(el, C['source_uid']) != uid:
        return None          # 行号映射不可信 -> 跳过, 不冒险
    return el


for uid, acc, why in ACC_FIX:
    el = row_of(uid)
    if el is None:
        print('  跳过(映射失败):', uid[:24], why)
        continue
    old_acc = cell_val(el, C['账户'])
    set_existing(el, C['账户'], acc)
    set_existing(el, C['account_id'], ACC_ID.get(acc, ''))
    set_existing(el, C['account_name'], acc)
    set_existing(el, C['modified_at_utc'], NOW)
    log.append(['账户校正', uid, why, '账户', old_acc, acc])

n_fill = 0
for uid, acc, why in FILL:
    el = row_of(uid)
    if el is None:
        continue
    set_existing(el, C['账户'], acc)
    set_existing(el, C['account_id'], ACC_ID.get(acc, ''))
    set_existing(el, C['account_name'], acc)
    set_existing(el, C['modified_at_utc'], NOW)
    log.append(['空账户回填', uid, why, '账户', '(空)', acc])
    n_fill += 1

if DIR_UID:
    el = row_of(DIR_UID)
    if el is not None:
        set_existing(el, C['收支'], '收入')
        set_existing(el, C['record_type'], 'income')
        set_existing(el, C['is_income'], True, 'b')
        set_existing(el, C['modified_at_utc'], NOW)
        log.append(['收支方向修正', DIR_UID, '2025-10-21', '收支', '支出', '收入'])

if DATE_FIX:
    el = row_of(DATE_FIX)
    if el is not None:
        t = (cell_val(el, C['时间']) or '00:00')[:8]
        if len(t) == 5:
            t += ':00'
        utc = (datetime.strptime('2026-08-18 ' + t, '%Y-%m-%d %H:%M:%S') - timedelta(hours=8)
               ).strftime('%Y-%m-%dT%H:%M:%S.000Z')
        set_existing(el, C['日期'], '2026-08-18')
        set_existing(el, C['occurred_at_utc'], utc)
        set_existing(el, C['modified_at_utc'], NOW)
        log.append(['日期修正', DATE_FIX, '2026-08-18', '日期', '2026-08-17', '2026-08-18'])

# 收入补录
max_rn = max(row_by_rn)
added = 0
seen = set(uid2rn)
for seq, r in enumerate(INC, start=1):
    uid = 'incfix%03d___defaultOwner__' % seq
    while uid in seen:
        seq += 1
        uid = 'incfix%03d___defaultOwner__' % seq
    seen.add(uid)
    a = round(float(r['金额']), 2)
    d, t = r['日期'], (r['时间'] or '00:00:00')[:8]
    utc = (datetime.strptime(d + ' ' + t, '%Y-%m-%d %H:%M:%S') - timedelta(hours=8)
           ).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    note = (r['交易对方'] + ' ' + r['商品/备注']).strip()[:60]
    el = etree.SubElement(sd, '{%s}row' % NS)
    el.set('r', str(max_rn + added + 1))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: ('红包', 's'),
        C['货币']: ('CNY', 's'), C['金额']: ('%g' % a, 's'),
        C['账户']: ('微信钱包', 's'), C['account_id']: (ACC_ID['微信钱包'], 's'),
        C['account_name']: ('微信钱包', 's'), C['记录人']: ('明天', 's'),
        C['日期']: (d, 's'), C['时间']: (t, 's'), C['备注']: (note, 's'),
        C['收支']: ('收入', 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('income', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get('红包'), 's') if cat_id.get('红包') else None,
        C['category_name']: ('红包', 's') if cat_id.get('红包') else None,
        C['occurred_at_utc']: (utc, 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (a, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (a, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'),
        C['note']: (note, 's'), C['is_income']: (True, 'b'),
        C['has_been_debited']: (True, 'b'), C['status']: (0, 'n'),
        C['source_has_image']: (0, 'n'),
        C['created_at_utc']: (NOW, 's'), C['modified_at_utc']: (NOW, 's'),
    }
    for col in range(NCOL):
        v = vals.get(col)
        if v is None or v[0] is None or v[0] == '':
            continue
        cell_xml(el, col, v[0], v[1])
    added += 1
    log.append(['收入补录', uid, d, '新增', '-', '%s %.2f' % (note[:30], a)])

# 删重复行 + 重排
del_rns = {uid2rn[u] for u in DEL if u in uid2rn}
removed = 0
for el in list(sd.findall('{%s}row' % NS)):
    if int(el.get('r')) in del_rns:
        sd.remove(el)
        removed += 1
for i, el in enumerate(sd.findall('{%s}row' % NS), start=1):
    el.set('r', str(i))
    for c in el.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)\d+$', c.get('r') or '')
        if m:
            c.set('r', '%s%d' % (m.group(1), i))
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % len(sd.findall('{%s}row' % NS)))
for u in DEL:
    log.append(['删除重复', u, '', '删除', '-', '-'])

valid = sum(1 for r in rows[1:] if g(r, 'd'))
new_count = valid - removed + added
for el in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = el.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        tt = c.find('{%s}is/{%s}t' % (NS, NS))
        vv = c.find('{%s}v' % NS)
        if ((tt.text if tt is not None else None) or (vv.text if vv is not None else None)) == 'records_count' \
                and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(new_count)

fastbook.save_xlsx(BOOK, {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True,
                                               encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True,
                                               encoding='UTF-8', standalone=True)})
print('账户校正 %d / 空账户回填 %d / 收入补录 %d / 删重复 %d / records_count -> %d'
      % (len(ACC_FIX), n_fill, added, removed, new_count))

logf = os.path.join(LIST, '改动日志_联合核对.csv')
is_new = not os.path.exists(logf) or os.path.getsize(logf) == 0
with open(logf, 'a', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    if is_new:
        w.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值'])
    w.writerows(log)

z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
print('复读记录数:', len(fastbook.read_sheet(BOOK, 'Records', keep_names=['日期'], cache=False)) - 1)
