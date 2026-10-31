# -*- coding: utf-8 -*-
r"""联合核对落盘: ①补录 4 笔真缺口 ②修正 1 笔收支方向(8.00 花呗记成收入)。

只处理 清单\联合核对_回单未匹配.csv 里「支出 + 非中性」且确认无同额记录的笔；
8.00 花呗那笔在账本里存在但记成了收入 -> 改方向，不重复补录。
用法: DRY=1(默认只打印)  set "APPLY=1" && python apply_joint.py
"""
import os, sys, csv, re, zipfile, shutil
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
from analyze_budget import pick_rule, R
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


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def map_account(pay):
    p = pay or ''
    for key, name in [('零钱', '微信钱包'), ('微信', '微信钱包'), ('余额宝', '支付宝'),
                      ('账户余额', '支付宝'), ('花呗', '蚂蚁花呗'),
                      ('招商银行', '招商银行'), ('建设银行', '建设银行'),
                      ('工商银行', '工商银行')]:
        if key in p:
            return name, ACC_ID.get(name)
    return '微信钱包', ACC_ID['微信钱包']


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


# ---------- 账本 ----------
rows = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '时间', '金额', '收支', '账户', '备注',
                                       '分类', '子分类', 'source_uid'])
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'io': '收支',
                                 'acc': '账户', 'n': '备注', 'c': '分类', 's': '子分类',
                                 'u': 'source_uid'}.items()}


def g(r, k):
    i = ix[k]
    return r[i] if i < len(r) else None


cat_id = {r[3]: r[0] for r in fastbook.read_sheet(BOOK, 'Categories')[1:] if r and len(r) > 3 and r[0]}
sub_id = {(r[2], r[3]): r[0] for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:] if r and len(r) > 3 and r[0]}

# ---------- 待处理 ----------
gaps = [r for r in csv.DictReader(open(os.path.join(LIST, '联合核对_回单未匹配.csv'),
                                       encoding='utf-8-sig'))
        if r['收支'] == '支出' and r['中性'] == '否']

DIR_FIX = ('2026-07-29', 8.0, '杂粮煎饼')
fix_row = None
for rn, r in enumerate(rows[1:], start=2):
    if str(g(r, 'd') or '')[:10] == DIR_FIX[0] and abs(float(g(r, 'a') or 0) - DIR_FIX[1]) < 0.001 \
            and DIR_FIX[2] in str(g(r, 'n') or '') and str(g(r, 'io') or '') == '收入':
        fix_row = (rn, r)
        break
if fix_row is None:
    print('警告: 未找到 8.00 花呗方向错误的行')

adds = []
for g_ in gaps:
    if g_['日期'] == DIR_FIX[0] and abs(float(g_['金额']) - DIR_FIX[1]) < 0.001:
        continue
    text = (g_['交易对方'] + ' ' + g_['商品/备注']).strip()
    i = pick_rule(text, '', '支出')
    cat = sub = None
    if i is not None:
        _, cat, sub, *_ = R[i]
    if cat is None:
        cat, sub = '其他杂项', None
    if cat == '其他杂项' and any(k in text for k in ('淘宝', '天猫', '京东', '拼多多')):
        cat, sub = '日常购物', None
    acc, accid = map_account(g_['付款方式'])
    adds.append((g_, cat, sub, acc, accid, text))

print('方向修正 1 笔: %s %s 元 %s -> 支出' % (DIR_FIX[0], DIR_FIX[1], DIR_FIX[2]))
print('补录 %d 笔:' % len(adds))
for g_, cat, sub, acc, accid, text in adds:
    print('  %s %s %8.2f %-8s %s/%s | %s' % (g_['平台'], g_['日期'], float(g_['金额']), acc,
                                          cat, sub, text[:30]))
if not APPLY:
    print('\n(未写账本; 确认后: set "APPLY=1" && python apply_joint.py)')
    sys.exit(0)

# ---------- 写 ----------
bak = os.path.join(DATA, '账本.xlsx.bak_联合核对_%s' % datetime.now().strftime('%Y%m%d_%H%M%S'))
shutil.copy2(BOOK, bak)
print('备份 ->', os.path.basename(bak))

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(el.get('r')): el for el in sd.findall('{%s}row' % NS)}
max_rn = max(row_by_rn)

log = []
if fix_row is not None:
    rn, r = fix_row
    el = row_by_rn[rn]
    set_existing(el, C['收支'], '支出')
    set_existing(el, C['record_type'], 'expense')
    set_existing(el, C['is_income'], False, 'b')
    set_existing(el, C['modified_at_utc'], NOW)
    log.append(['收支方向修正', str(g(r, 'u')), DIR_FIX[0], '收支', '收入', '支出'])

seen = {str(g(r, 'u') or '') for r in rows[1:]}
added = 0
for seq, (g_, cat, sub, acc, accid, text) in enumerate(adds, start=1):
    uid = 'joint%03d___defaultOwner__' % seq
    while uid in seen:
        seq += 1
        uid = 'joint%03d___defaultOwner__' % seq
    seen.add(uid)
    a = round(float(g_['金额']), 2)
    d = g_['日期']
    t = (g_['时间'] or '00:00:00')[:8]
    utc = (datetime.strptime(d + ' ' + t, '%Y-%m-%d %H:%M:%S')
           - timedelta(hours=8)).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    note = text[:60]
    el = etree.SubElement(sd, '{%s}row' % NS)
    el.set('r', str(max_rn + added + 1))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (cat, 's'),
        C['子分类']: (sub, 's') if sub else None,
        C['货币']: ('CNY', 's'), C['金额']: ('%g' % a, 's'),
        C['账户']: (acc, 's'), C['account_id']: (accid, 's') if accid else None,
        C['account_name']: (acc, 's'), C['记录人']: ('明天', 's'),
        C['日期']: (d, 's'), C['时间']: (t, 's'), C['备注']: (note, 's'),
        C['收支']: ('支出', 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('expense', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get(cat), 's') if cat_id.get(cat) else None,
        C['category_name']: (cat, 's') if cat_id.get(cat) else None,
        C['subcategory_id']: (sub_id.get((cat, sub)), 's') if sub and sub_id.get((cat, sub)) else None,
        C['subcategory_name']: (sub, 's') if sub and sub_id.get((cat, sub)) else None,
        C['occurred_at_utc']: (utc, 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (a, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (a, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'),
        C['note']: (note, 's'), C['is_income']: (False, 'b'),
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
    log.append(['补录', uid, d, '新增', '-', '%s/%s %s %s' % (cat, sub or '-', a, note[:30])])

dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % (max_rn + added))
valid_cnt = sum(1 for r in rows[1:] if g(r, 'd'))
new_count = valid_cnt + added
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
print('已补录 %d 笔, 方向修正 1 笔, records_count -> %d' % (added, new_count))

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
