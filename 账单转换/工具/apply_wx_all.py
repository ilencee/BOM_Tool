# -*- coding: utf-8 -*-
"""微信全量(2024-07-01~2025-09-30 历史段)落盘:
  1) A 类 15 笔: 账本账户记成支付宝/花呗 -> 按微信「支付方式」改成 微信钱包/招商银行(三列同步)
  2) C 类 支出消费 71 笔: 追加补录(微信钱包/招行, 分类走 pick_rule)
  3) 中性/收入(转账/红包/收款)默认不补, 只导出待办

用法: DRY=1 python apply_wx_all.py   # 只算不写
      python apply_wx_all.py          # 写账本(自动备份)
"""
import os, sys, csv, re, glob, zipfile, shutil
from datetime import datetime, timedelta
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
from analyze_budget import pick_rule, R
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据'))
                                           and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA, LIST, TOOLS = (os.path.join(BASE, x) for x in ('数据', '清单', '工具'))
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
PLAN = os.path.join(LIST, '核对_微信全量_分类.csv')
DRY = os.environ.get('DRY', '') == '1'

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
C = {'账本': 0, '分类': 1, '子分类': 2, '货币': 3, '金额': 4, '账户': 5, '记录人': 6,
     '日期': 7, '时间': 8, '标签': 9, '备注': 10, '收支': 11, 'source_uid': 12,
     'record_type': 13, 'ledger_id': 15, 'ledger_name': 16, 'category_id': 17,
     'category_name': 18, 'subcategory_id': 19, 'subcategory_name': 20,
     'account_id': 22, 'account_name': 23, 'occurred_at_utc': 28, 'timezone': 29,
     'original_currency': 30, 'original_amount': 31, 'system_currency': 32,
     'system_amount': 33, 'account_amount': 35, 'ledger_amount': 37, 'note': 38,
     'is_income': 39, 'has_been_debited': 45, 'status': 46, 'source_has_image': 47,
     'created_at_utc': 49, 'modified_at_utc': 50}
NCOL = 53
ACC_ID = {'招商银行': '927667971113877504___defaultOwner__',
          '建设银行': '1055220970240868373___defaultOwner__',
          '蚂蚁花呗': '927668583914274816___defaultOwner__',
          '支付宝': '585902493062397952___defaultOwner__',
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__',
          '工商银行': '927665952406540288___defaultOwner__'}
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
    """微信支付方式 -> (账户名, account_id)"""
    base = (pay or '').split('&')[0].strip()
    for key, name in [('零钱', '微信钱包'), ('微信', '微信钱包'), ('余额宝', '支付宝'),
                      ('账户余额', '支付宝'), ('花呗', '蚂蚁花呗'),
                      ('招商银行', '招商银行'), ('建设银行', '建设银行'),
                      ('工商银行', '工商银行')]:
        if key in base:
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
    target = None
    for c in row_el.findall('{%s}c' % NS):
        if re.fullmatch(letter + r'\d+', c.get('r') or ''):
            target = c
            break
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


# ---------- 读账本 ----------
recs = fastbook.read_sheet(BOOK, 'Records',
                           keep_names=['日期', '金额', '收支', '账户', '备注', 'source_uid'])
h = [('' if x is None else str(x)) for x in recs[0]]
ix = {k: h.index(v) for k, v in {'d': '日期', 'a': '金额', 'io': '收支', 'acc': '账户',
                                 'n': '备注', 'u': 'source_uid'}.items()}


def g(r, k):
    i = ix[k]
    return r[i] if i < len(r) else None


led, uid2row, pool = [], {}, defaultdict(list)
rn = 1
for r in recs[1:]:
    rn += 1
    if r and g(r, 'd') is not None:
        u = str(g(r, 'u') or '')
        uid2row[u] = rn
        try:
            a = round(float(g(r, 'a') or 0), 2)
        except ValueError:
            a = 0.0
        rec = dict(u=u, d=str(g(r, 'd'))[:10], a=a, io=str(g(r, 'io') or ''),
                   acc=str(g(r, 'acc') or ''), n=str(g(r, 'n') or ''), rn=rn)
        led.append(rec)
        pool[(rec['d'], a, rec['io'])].append(rec)

# 已被支付宝/抖音回单匹配的 uid -> 说明那行是真实的其他渠道交易, A 类不可改
other_matched = set()
for f in glob.glob(os.path.join(LIST, '核对_已匹配_支付宝*.csv')) + \
        glob.glob(os.path.join(LIST, '核对_已匹配_抖音*.csv')):
    for row in csv.DictReader(open(f, encoding='utf-8-sig')):
        for k in ('账本uid', 'uid'):
            if row.get(k):
                other_matched.add(row[k])
wx_matched = {row['账本uid'] for row in csv.DictReader(
    open(os.path.join(LIST, '核对_已匹配_微信_全量.csv'), encoding='utf-8-sig'))}

cat_id, sub_id, cat_name, sub_name = {}, {}, {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and len(r) > 3 and r[0]:
        cat_id[r[3]] = r[0]
        cat_name[r[0]] = r[3]
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and len(r) > 3 and r[0]:
        sub_id[(r[2], r[3])] = r[0]
        sub_name[r[0]] = r[3]

free_pool = defaultdict(list)
for k, recs_ in pool.items():
    fr = [r for r in recs_ if r['u'] not in wx_matched and r['u'] not in other_matched]
    if fr:
        free_pool[k] = fr

plan = list(csv.DictReader(open(PLAN, encoding='utf-8-sig')))
A = [x for x in plan if x['建议'] == '账户改微信钱包']
ADD = [x for x in plan if x['建议'] == '补录']
WAIT = [x for x in plan if x['建议'] not in ('账户改微信钱包', '补录', '无需处理')]

# ---------- A 类: 逐笔复查 ----------
fixes, hold = [], []
for x in A:
    d, a, io = x['日期'], round(float(x['金额']), 2), x['收支']
    hits = pool.get((d, a, io), [])
    if len(hits) != 1:
        hold.append((x, '同日同额候选 %d 个' % len(hits)))
        continue
    hit = hits[0]
    if hit['acc'] not in ('支付宝', '蚂蚁花呗', '现金'):
        hold.append((x, '账本账户已是 %s' % (hit['acc'] or '(空)')))
        continue
    if hit['u'] in wx_matched:
        hold.append((x, '该账本行已被另一笔微信配对'))
        continue
    if hit['u'] in other_matched:
        ADD.append(x)          # 账本那行是真实支付宝/抖音交易 -> 微信这笔记为漏记
        continue
    acc, accid = map_account(x['支付方式'])
    fixes.append((x, hit, acc, accid))

# ---------- C 类: 补录前防重复(只和「未被任何平台配对」的行比) ----------
adds, skip_add = [], []
for x in ADD:
    d, a, io = x['日期'], round(float(x['金额']), 2), x['收支']
    if free_pool.get((d, a, io)):
        skip_add.append((x, '同日同额已有未配对记录: %s' % free_pool[(d, a, io)][0]['n'][:16]))
        continue
    adds.append(x)

WAIT = [x for x in WAIT if all(x is not y for y in adds)]

print('A 待改账户 %d 笔 / 待人工 %d 笔' % (len(fixes), len(hold)))
for x, hit, acc, _ in fixes:
    print('  改 %s %8.2f %-12s %s -> %s' % (x['日期'], float(x['金额']), x['交易对方'][:12],
                                        hit['acc'], acc))
for x, why in hold:
    print('  留 %s %8.2f %-12s %s' % (x['日期'], float(x['金额']), x['交易对方'][:12], why))
print('\n补录 %d 笔 / 跳过 %d 笔' % (len(adds), len(skip_add)))
for x, why in skip_add:
    print('  跳 %s %8.2f %s' % (x['日期'], float(x['金额']), why))

# 分类预览
preview = []
for x in adds:
    text = x['交易对方'] + ' ' + x['商品']
    i = pick_rule(text, '', '支出')
    ecat = esub = None
    if i is not None:
        _, ecat, esub, *_ = R[i]
    if ecat is None:
        ecat, esub = '其他杂项', None
    acc, accid = map_account(x['支付方式'])
    preview.append((x, ecat, esub, acc, accid, text))
from collections import Counter
print('补录分类分布:', dict(Counter((p[1], p[2]) for p in preview)))
print('补录账户分布:', dict(Counter(p[3] for p in preview)))
for p in preview[:8]:
    print('  %s %8.2f %-10s %s/%s -> %s' % (p[0]['日期'], float(p[0]['金额']),
                                          p[3], p[1], p[2], p[5][:34]))

# 待办导出
with open(os.path.join(LIST, '待办_微信中性_待定.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=['日期', '时间', '金额', '收支', '交易类型', '交易对方',
                                      '商品', '建议'])
    w.writeheader()
    for x in WAIT:
        w.writerow({k: x[k] for k in w.fieldnames[:-1]} | {'建议': x['建议']})
print('\n待办(中性/收入/占用) %d 笔 -> 清单\\待办_微信中性_待定.csv' % len(WAIT))

if DRY:
    print('\n[DRY] 未写账本。去掉 DRY=1 执行。')
    sys.exit(0)

# ---------- 写账本 ----------
bak = os.path.join(DATA, '账本.xlsx.bak_微信历史_%s' % datetime.now().strftime('%Y%m%d_%H%M%S'))
shutil.copy2(BOOK, bak)
print('\n已备份 ->', os.path.basename(bak))

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
sd = root.find('{%s}sheetData' % NS)
rows = sd.findall('{%s}row' % NS)
max_rn = max(int(r.get('r')) for r in rows)
row_by_rn = {int(r.get('r')): r for r in rows}

log = []
for x, hit, acc, accid in fixes:
    row_el = row_by_rn.get(hit['rn'])
    if row_el is None:
        continue
    set_existing(row_el, C['账户'], acc)
    set_existing(row_el, C['account_id'], accid)
    set_existing(row_el, C['account_name'], acc)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['账户校正', hit['u'], x['日期'], '账户', hit['acc'], acc])

added = 0
seq = 0
seen = set(uid2row)
for x, ecat, esub, acc, accid, text in preview:
    seq += 1
    uid = 'wxhis%03d___defaultOwner__' % seq
    while uid in seen:
        seq += 1
        uid = 'wxhis%03d___defaultOwner__' % seq
    seen.add(uid)
    a = round(float(x['金额']), 2)
    d = x['日期']
    t = (x['时间'] or '00:00:00')[:8]
    utc = (datetime.strptime(d + ' ' + t, '%Y-%m-%d %H:%M:%S')
           - timedelta(hours=8)).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    note = (x['交易对方'] + ' ' + x['商品']).strip()[:60]
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + added + 1))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'),
        C['子分类']: (esub, 's') if esub else None,
        C['货币']: ('CNY', 's'), C['金额']: ('%g' % a, 's'),
        C['账户']: (acc, 's'), C['account_id']: (accid, 's') if accid else None,
        C['account_name']: (acc, 's'),
        C['记录人']: ('明天', 's'), C['日期']: (d, 's'), C['时间']: (t, 's'),
        C['备注']: (note, 's'), C['收支']: ('支出', 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('expense', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get(ecat), 's') if cat_id.get(ecat) else None,
        C['category_name']: (ecat, 's') if cat_id.get(ecat) else None,
        C['subcategory_id']: (sub_id.get((ecat, esub)), 's') if esub and sub_id.get((ecat, esub)) else None,
        C['subcategory_name']: (esub, 's') if esub and sub_id.get((ecat, esub)) else None,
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
        cell_xml(row_el, col, v[0], v[1])
    added += 1
    log.append(['补录', uid, d, '新增', '-', '%s/%s %s %s' % (ecat, esub or '-', a, note[:30])])

new_max = max_rn + added
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % new_max)
for row in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = row.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(len(uid2row) + added)
                print('_Manifest.records_count -> %s' % nv.text)

parts = {'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True,
                                                    encoding='UTF-8', standalone=True),
         'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True,
                                                    encoding='UTF-8', standalone=True)}
tmp = BOOK + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = parts.get(item.filename) or z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, BOOK)

logf = os.path.join(LIST, '改动日志_微信历史.csv')
new_file = not os.path.exists(logf)
with open(logf, 'a', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    if new_file:
        cw.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值'])
    cw.writerows(log)
print('已写回: 账户校正 %d 笔, 补录 %d 笔' % (len(fixes), added))
print('改动日志 ->', os.path.basename(logf))
