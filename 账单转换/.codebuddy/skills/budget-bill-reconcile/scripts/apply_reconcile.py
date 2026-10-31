# -*- coding: utf-8 -*-
"""
按支付宝核对结果更新基准账本 数据\账本.xlsx:
1. 补录: 支付宝有、账本无的成功交易(金额>=1元), 分类按规则表推断, 账户按收付款方式映射
2. 时间全面更新: 已匹配但记账时间与支付宝不同的, 改为支付宝时间(同步occurred_at_utc)
3. 备注更新: 已匹配但账本备注为空的, 用支付宝商品说明填充
4. 金额更正: 模糊匹配上的2笔(立减/分币差), 按支付宝实付改
结构维护: 新行追加在末尾(不动现有行号->附件/锚点不受影响), 更新dimension与records_count
产出: 覆盖基准文件 + 清单\改动日志_分类更正.csv
"""
import os, sys, csv, zipfile, shutil, re
from datetime import datetime, timedelta
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS = os.path.join(BASE, '工具')
DATA = os.path.join(BASE, '数据')
LIST = os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
sys.path.insert(0, TOOLS)
from analyze_budget import pick_rule, R          # 规则表复用
import fastbook

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'

# 列索引(0基)
C = {'账本': 0, '分类': 1, '子分类': 2, '货币': 3, '金额': 4, '账户': 5, '记录人': 6,
     '日期': 7, '时间': 8, '标签': 9, '备注': 10, '收支': 11, 'source_uid': 12,
     'record_type': 13, 'ledger_id': 15, 'ledger_name': 16, 'category_id': 17,
     'subcategory_id': 19, 'account_id': 22, 'occurred_at_utc': 28, 'timezone': 29,
     'original_currency': 30, 'original_amount': 31, 'system_currency': 32,
     'system_amount': 33, 'account_amount': 35, 'ledger_amount': 37, 'note': 38,
     'is_income': 39, 'has_been_debited': 45, 'status': 46, 'source_has_image': 47,
     'created_at_utc': 49, 'modified_at_utc': 50}
NCOL = 53
INCOME_CATS = {'工资', '奖金', '兼职', '红包', '报销', '投资'}
ACC_ID = {'招商银行': '927667971113877504___defaultOwner__',
          '建设银行': '1055220970240868373___defaultOwner__',
          '蚂蚁花呗': '927668583914274816___defaultOwner__',
          '支付宝': '585902493062397952___defaultOwner__',
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__'}
LEDGER_ID = '634178915107078144___defaultOwner__'
RECORDER_ID = '_e7df5b9b10d5188dad42484925840596'
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')

def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

def to_utc(d, t):
    """本地时间(Asia/Shanghai) -> UTC ISO"""
    if not t:
        t = '00:00'
    dt = datetime.strptime(d + ' ' + t, '%Y-%m-%d %H:%M') - timedelta(hours=8)
    return dt.strftime('%Y-%m-%dT%H:%M:%S.000Z')

def map_account(pay):
    if not pay:
        return None, None
    base = pay.split('&')[0].strip()
    for key, name in [('招商银行', '招商银行'), ('建设银行', '建设银行'), ('花呗', '蚂蚁花呗'),
                      ('余额宝', '支付宝'), ('账户余额', '支付宝')]:
        if key in base:
            return name, ACC_ID[name]
    for bank in ['工商银行', '网商银行', '农业银行', '安徽农信', '农村信用社']:
        if bank in base:
            return bank, None          #  App 无此账户, 只写名称
    return None, None

# ---------- 读账本 (fastbook 直读, 比 openpyxl 快~2倍) ----------
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', 'source_uid'])
_hdr = [('' if x is None else str(x)) for x in _recs[0]]
UI = _hdr.index('source_uid'); DI = _hdr.index('日期')
def _g(row, i):
    return row[i] if i < len(row) else None
uid2row = {}
rn = 1
for row in _recs[1:]:
    rn += 1
    if row and _g(row, DI) is not None:
        uid2row[str(_g(row, UI))] = rn
_seen = set(uid2row)
cat_id, sub_id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and _g(r, 0):
        cat_id[_g(r, 3)] = _g(r, 0)
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and _g(r, 0):
        sub_id[(_g(r, 2), _g(r, 3))] = _g(r, 0)

# ---------- 读核对结果 ----------
missing = [r for r in csv.reader(open(LIST + r'\核对_平台有账本无_支付宝.csv', encoding='utf-8-sig'))][1:]
to_add = [r for r in missing if float(r[2]) >= 1]
matched = list(csv.reader(open(LIST + r'\核对_已匹配_支付宝.csv', encoding='utf-8-sig')))[1:]
fuzzy = list(csv.reader(open(LIST + r'\核对_金额不符疑似同笔.csv', encoding='utf-8-sig')))[1:]
print('待补录 %d 笔, 已匹配 %d 对, 金额更正 %d 笔' % (len(to_add), len(matched), len(fuzzy)))

# ---------- XML ----------
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
rows = sd.findall('{%s}row' % NS)
max_rn = max(int(r.get('r')) for r in rows)
log = []

def cell_xml(parent, col, value, kind='s'):
    """kind: s=inlineStr, n=number, b=bool"""
    c = etree.SubElement(parent, '{%s}c' % NS)
    c.set('r', '%s%d' % (col_letter(col), int(parent.get('r'))))
    if kind == 's':
        c.set('t', 'inlineStr')
        is_el = etree.SubElement(c, '{%s}is' % NS)
        t = etree.SubElement(is_el, '{%s}t' % NS)
        t.text = str(value)
    elif kind == 'n':
        v = etree.SubElement(c, '{%s}v' % NS)
        v.text = str(value)
    elif kind == 'b':
        c.set('t', 'b')
        v = etree.SubElement(c, '{%s}v' % NS)
        v.text = '1' if value else '0'

def set_existing(row_el, col, value, kind='s'):
    """改现有行的单元格(不存在则创建, 按列序插入)"""
    letter = col_letter(col)
    target = None
    for c in row_el.findall('{%s}c' % NS):
        if (c.get('r') or '')[:len(letter)] == letter and re.fullmatch(letter + r'\d+', c.get('r') or ''):
            target = c
            break
    if target is None:
        target = etree.SubElement(row_el, '{%s}c' % NS)
        target.set('r', '%s%d' % (letter, int(row_el.get('r'))))
        def keyf(cc):
            m = re.match(r'([A-Z]+)', cc.get('r') or '')
            n = 0
            for ch in m.group(1):
                n = n * 26 + ord(ch) - 64
            return n
        cells = row_el.findall('{%s}c' % NS)
        for cc in sorted(cells, key=keyf):
            row_el.append(cc)
    for child in list(target):
        target.remove(child)
    if 't' in target.attrib:
        del target.attrib['t']
    if value is None or value == '':
        return
    if kind == 's':
        target.set('t', 'inlineStr')
        is_el = etree.SubElement(target, '{%s}is' % NS)
        t = etree.SubElement(is_el, '{%s}t' % NS)
        t.text = str(value)
    elif kind == 'n':
        v = etree.SubElement(target, '{%s}v' % NS)
        v.text = str(value)
    elif kind == 'b':
        target.set('t', 'b')
        v = etree.SubElement(target, '{%s}v' % NS)
        v.text = '1' if value else '0'

row_by_rn = {int(r.get('r')): r for r in rows}

# ---------- 1. 时间全面更新 + 备注填充 ----------
t_up = n_up = 0
for m in matched:
    buid, bd, bt, ba, bc, bn = m[0], m[1], m[2], m[3], m[4], m[5]
    ad, at, aa, apeer, adesc = m[6], m[7], float(m[8]), m[9], m[10]
    rn = uid2row.get(buid)
    if rn is None:
        continue
    row_el = row_by_rn.get(rn)
    if row_el is None:
        continue
    if at and at != bt:
        set_existing(row_el, C['时间'], at)
        set_existing(row_el, C['occurred_at_utc'], to_utc(bd, at))
        set_existing(row_el, C['modified_at_utc'], NOW)
        t_up += 1
        log.append(['时间更新', buid, bd, '时间', bt, at])
    if not bn.strip() and (adesc.strip() or apeer.strip()):
        note = adesc.strip() or apeer.strip()
        set_existing(row_el, C['备注'], note)
        set_existing(row_el, C['note'], note)
        set_existing(row_el, C['modified_at_utc'], NOW)
        n_up += 1
        log.append(['备注填充', buid, bd, '备注', '(空)', note[:50]])
print('时间更新 %d 笔, 备注填充 %d 笔' % (t_up, n_up))

# ---------- 2. 金额更正(模糊匹配的实付差额) ----------
a_up = 0
for f in fuzzy:
    # 模糊CSV无uid, 用 日期+账本金额+账本备注 反查
    fd, ft, fa, fpeer, fdesc, fbt, fba, fbc, fbn = f[0], f[1], float(f[2]), f[3], f[4], f[5], float(f[6]), f[7], f[8]
    for m in matched:
        if m[1] == fd and float(m[3]) == fba and m[4] == fbc:
            rn = uid2row.get(m[0])
            row_el = row_by_rn.get(rn)
            if row_el is not None:
                set_existing(row_el, C['金额'], ('%g' % fa))
                set_existing(row_el, C['original_amount'], fa, 'n')
                set_existing(row_el, C['system_amount'], fa, 'n')
                set_existing(row_el, C['modified_at_utc'], NOW)
                a_up += 1
                log.append(['金额更正', m[0], fd, '金额', '%g' % fba, '%g(支付宝实付)' % fa])
            break
print('金额更正 %d 笔' % a_up)

# ---------- 3. 补录新记录 ----------
added = 0
unknown_acc = []
seq = 0
for r in to_add:
    ad, at, aa = r[0], r[1], float(r[2])
    acat, apeer, adesc, apay = r[3], r[4], r[5], r[6]
    aio = '收入' if acat == '收入' else '支出'
    text = apeer + ' ' + adesc
    # 分类推断
    i = pick_rule(text, '', aio)
    ecat = esub = None
    if i is not None:
        _, ecat, esub, conf, why, skip, rio = R[i]
    if aio == '收入' and (ecat is None or ecat not in INCOME_CATS):
        ecat = '红包'
        esub = '支付宝' if '支付宝' in text else ('微信' if '微信' in text else None)
    if ecat is None:
        ecat, esub = '其他杂项', None
    # 特殊: 转账红包类的物流单
    if '物流' in text or '菜鸟' in text:
        ecat, esub = '工作办公', '快递寄件'
    acc, accid = map_account(apay)
    if acc and accid is None:
        unknown_acc.append((ad, acc, adesc[:30]))
    note = adesc.strip() or apeer.strip()
    seq += 1
    uid = 'recon%03d___defaultOwner__' % seq
    while uid in _seen:                   # 防撞号: 重跑时旧的 recon* 已存在
        seq += 1
        uid = 'recon%03d___defaultOwner__' % seq
    _seen.add(uid)
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + seq))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'),
        C['子分类']: (esub, 's') if esub else None,
        C['货币']: ('CNY', 's'), C['金额']: ('%g' % aa, 's'),
        C['账户']: (acc, 's') if acc else None, C['记录人']: ('明天', 's'),
        C['日期']: (ad, 's'), C['时间']: (at, 's') if at else None,
        C['备注']: (note, 's'), C['收支']: (aio, 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('income' if aio == '收入' else 'expense', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get(ecat), 's'),
        C['subcategory_id']: (sub_id.get((ecat, esub)), 's') if esub else None,
        C['account_id']: (accid, 's') if accid else None,
        C['occurred_at_utc']: (to_utc(ad, at), 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (aa, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (aa, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'),
        C['note']: (note, 's'), C['is_income']: (aio == '收入', 'b'),
        C['has_been_debited']: (True, 'b'), C['status']: (0, 'n'),
        C['source_has_image']: (0, 'n'),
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
    added += 1
    log.append(['补录', uid, ad, '新增', '-', '%s %s/%s %s元 %s' % (aio, ecat, esub or '-', aa, note[:40])])
print('补录 %d 笔' % added)

# ---------- 4. dimension + records_count ----------
new_max = max_rn + added
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % new_max)
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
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

# ---------- 5. 重打包 ----------
parts = {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
}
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
print('已写回:', BOOK)

with open(LIST + r'\改动日志_分类更正.csv', 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值'])
    w.writerows(log)
print('改动日志: %d 条 -> 清单\\改动日志_分类更正.csv' % len(log))
if unknown_acc:
    print('注意: %d 笔的付款银行不在App账户表中(已写银行名, 无账户ID):' % len(unknown_acc))
    for x in unknown_acc:
        print('  ', x)
