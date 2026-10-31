# -*- coding: utf-8 -*-
"""
按微信核对结果更新基准账本 数据\账本.xlsx:
1. 补录: 微信有、账本无(全账本±3天同额都查不到)的成功支出, 账户按支付方式映射, 分类按规则表推断
2. 校正: 微信有、账本也有(单候选且商户相符)但日期差1-3天 -> 改账本日期/时间为微信本地时间(同步occurred_at_utc)
结构维护: 新行追加在末尾(不动现有行号), 更新dimension与records_count
产出: 覆盖基准文件 + 清单\改动日志_微信核对.csv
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
WXCSV = os.path.join(LIST, '核对_平台有账本无_微信.csv')
sys.path.insert(0, TOOLS)
from analyze_budget import pick_rule, R
import fastbook

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'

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
    s = ''; i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

def wx_dt(d, t):
    """微信账单(UTC+0) -> (本地日期, 本地时间Z, UTC_ISO)"""
    if not t:
        t = '00:00'
    t2 = t if len(t.split(':')) == 3 else (t + ':00')
    dtu = datetime.strptime(d + ' ' + t2, '%Y-%m-%d %H:%M:%S')
    dtl = dtu + timedelta(hours=8)
    return (dtl.strftime('%Y-%m-%d'), dtl.strftime('%H:%M:%S') + 'Z',
            dtu.strftime('%Y-%m-%dT%H:%M:%S.000Z'))

def map_account(pay):
    if not pay:
        return '微信钱包', ACC_ID['微信钱包']
    base = pay.split('&')[0].strip()
    for key, name in [('零钱', '微信钱包'), ('微信', '微信钱包'), ('余额宝', '支付宝'),
                      ('账户余额', '支付宝'), ('花呗', '蚂蚁花呗'),
                      ('招商银行', '招商银行'), ('建设银行', '建设银行'), ('工商银行', '工商银行')]:
        if key in base:
            return name, ACC_ID.get(name)
    return '微信钱包', ACC_ID['微信钱包']

def amt(s):
    try: return round(float(str(s).strip()), 2)
    except: return None
def dm(d):
    y, m, dd = map(int, str(d).split('-')); return datetime(y, m, dd).date()

# ---------- 读账本 (fastbook 直读, 比 openpyxl 快~2倍) ----------
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '金额', '备注', '账户', 'source_uid'])
_hdr = [('' if x is None else str(x)) for x in _recs[0]]
UI = _hdr.index('source_uid'); DI = _hdr.index('日期'); AI = _hdr.index('金额')
NI = _hdr.index('备注'); ACI = _hdr.index('账户')
def _g(row, i):
    return row[i] if i < len(row) else None
uid2row, led = {}, []
rn = 1
for row in _recs[1:]:
    rn += 1
    if row and _g(row, DI) is not None:
        u = str(_g(row, UI)); uid2row[u] = rn
        led.append({'u': u, 'd': str(_g(row, DI)), 'a': amt(_g(row, AI)),
                    'n': str(_g(row, NI) or ''), 'acc': str(_g(row, ACI) or ''), 'rn': rn})
_seen = set(uid2row)
cat_id, sub_id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and _g(r, 0): cat_id[_g(r, 3)] = _g(r, 0)
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and _g(r, 0): sub_id[(_g(r, 2), _g(r, 3))] = _g(r, 0)

# ---------- 读微信有账本无 ----------
wxmiss = list(csv.reader(open(WXCSV, encoding='utf-8-sig')))[1:]
# 列: 日期(UTC),本地日期,时间,金额,交易类型,交易对方,商品,支付方式,当前状态,交易单号

GENERIC = ('招商银行', '建设银行', '工商银行', '收钱码', '微信', '现金', '支付宝',
           '零钱', '转账', '经营码', '农业银行', '网商银行')
def compatible(w, l):
    text = (w[5] + ' ' + w[6]).lower()
    note = l['n'].lower()
    # 对方/商品关键词出现在账本备注
    for tok in ['石化', '石油', '职工食堂', '食堂', '无人售货机', '售货机', '刘荣', '喜事多',
                '超市', '停车场', '医院', '京东', '拼多多', '华住', '港荣', '美妆', '嘉伊',
                '电信', '充值', '程久付', '妈']:
        if tok in text and tok in note:
            return True
    # 账本备注是通用账户/支付标签 -> 视为同一笔(商户名未记)
    if any(g in note for g in GENERIC):
        return True
    return False

to_add, to_fix, skipped = [], [], []
for w in wxmiss:
    wa = amt(w[3])
    if wa is None or wa < 1:
        continue
    wd = w[0]
    near = [l for l in led if l['a'] == wa and abs((dm(l['d']) - dm(wd)).days) <= 3]
    if not near:
        to_add.append(w)                       # 全账本无 -> 真漏记
    elif len(near) == 1:
        if compatible(w, near[0]):
            to_fix.append((w, near[0]))        # 单候选且商户相符 -> 校正
        else:
            to_add.append(w)                   # 单候选但商户不符(不同店) -> 漏记
    else:
        skipped.append((w, near))              # 多候选歧义 -> 跳过待人工

print('分类结果: 待补录 %d 笔, 待校正 %d 笔, 跳过(歧义) %d 组' % (len(to_add), len(to_fix), len(skipped)))

# ---------- XML ----------
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
rows = sd.findall('{%s}row' % NS)
max_rn = max(int(r.get('r')) for r in rows)
log = []

def cell_xml(parent, col, value, kind='s'):
    c = etree.SubElement(parent, '{%s}c' % NS)
    c.set('r', '%s%d' % (col_letter(col), int(parent.get('r'))))
    if kind == 's':
        c.set('t', 'inlineStr'); t = etree.SubElement(etree.SubElement(c, '{%s}is' % NS), '{%s}t' % NS); t.text = str(value)
    elif kind == 'n':
        etree.SubElement(c, '{%s}v' % NS).text = str(value)
    elif kind == 'b':
        c.set('t', 'b'); etree.SubElement(c, '{%s}v' % NS).text = '1' if value else '0'

def set_existing(row_el, col, value, kind='s'):
    letter = col_letter(col); target = None
    for c in row_el.findall('{%s}c' % NS):
        if (c.get('r') or '')[:len(letter)] == letter and re.fullmatch(letter + r'\d+', c.get('r') or ''):
            target = c; break
    if target is None:
        target = etree.SubElement(row_el, '{%s}c' % NS); target.set('r', '%s%d' % (letter, int(row_el.get('r'))))
        cells = row_el.findall('{%s}c' % NS)
        for cc in sorted(cells, key=lambda cc: [ord(ch) - 64 for ch in re.match(r'([A-Z]+)', cc.get('r') or '').group(1)]):
            row_el.append(cc)
    for child in list(target): target.remove(child)
    if 't' in target.attrib: del target.attrib['t']
    if value is None or value == '': return
    if kind == 's':
        target.set('t', 'inlineStr'); t = etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS); t.text = str(value)
    elif kind == 'n':
        etree.SubElement(target, '{%s}v' % NS).text = str(value)
    elif kind == 'b':
        target.set('t', 'b'); etree.SubElement(target, '{%s}v' % NS).text = '1' if value else '0'

row_by_rn = {int(r.get('r')): r for r in rows}

# ---------- 校正(改日期/时间/occurred_at_utc) ----------
n_fix = 0
for w, l in to_fix:
    rn = uid2row.get(l['u'])
    row_el = row_by_rn.get(rn)
    if row_el is None: continue
    ld, lt, lu = wx_dt(w[0], w[2])
    set_existing(row_el, C['日期'], ld)
    set_existing(row_el, C['时间'], lt)
    set_existing(row_el, C['occurred_at_utc'], lu)
    set_existing(row_el, C['modified_at_utc'], NOW)
    n_fix += 1
    log.append(['校正', l['u'], w[0], '日期/时间', '%s %s' % (l['d'], l['n'][:20]), '%s %s' % (ld, w[5][:20])])
print('校正 %d 笔' % n_fix)

# ---------- 补录新记录 ----------
added = 0; unknown_acc = []; seq = 0
for w in to_add:
    wd, wt, wa = w[0], w[2], amt(w[3])
    aio = '支出'
    text = w[5] + ' ' + w[6]
    i = pick_rule(text, '', aio)
    ecat = esub = None
    if i is not None:
        _, ecat, esub, conf, why, skip, rio = R[i]
    if ecat is None:
        ecat, esub = '其他杂项', None
    if '物流' in text or '菜鸟' in text:
        ecat, esub = '工作办公', '快递寄件'
    acc, accid = map_account(w[7])
    if acc and accid is None:
        unknown_acc.append((wd, acc, (w[6] or w[5])[:30]))
    note = (w[6] or w[5]).strip()
    ld, lt, lu = wx_dt(wd, wt)
    seq += 1
    uid = 'wxrec%03d___defaultOwner__' % seq
    while uid in _seen:                   # 防撞号: 重跑时旧的 wxrec* 已存在
        seq += 1
        uid = 'wxrec%03d___defaultOwner__' % seq
    _seen.add(uid)
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + added + 1))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'),
        C['子分类']: (esub, 's') if esub else None,
        C['货币']: ('CNY', 's'), C['金额']: ('%g' % wa, 's'),
        C['账户']: (acc, 's') if acc else None, C['记录人']: ('明天', 's'),
        C['日期']: (ld, 's'), C['时间']: (lt, 's'),
        C['备注']: (note, 's'), C['收支']: (aio, 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('expense', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get(ecat), 's'),
        C['subcategory_id']: (sub_id.get((ecat, esub)), 's') if esub else None,
        C['account_id']: (accid, 's') if accid else None,
        C['occurred_at_utc']: (lu, 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (wa, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (wa, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'),
        C['note']: (note, 's'), C['is_income']: (False, 'b'),
        C['has_been_debited']: (True, 'b'), C['status']: (0, 'n'),
        C['source_has_image']: (0, 'n'),
        C['created_at_utc']: (NOW, 's'), C['modified_at_utc']: (NOW, 's'),
    }
    for col in range(NCOL):
        v = vals.get(col)
        if v is None: continue
        val, kind = v
        if val is None or val == '': continue
        cell_xml(row_el, col, val, kind)
    added += 1
    log.append(['补录', uid, ld, '新增', '-', '%s/%s %s元 %s' % (ecat, esub or '-', wa, note[:40])])
print('补录 %d 笔' % added)

# ---------- dimension + records_count ----------
new_max = max_rn + added
dim = root.find('{%s}dimension' % NS)
if dim is not None: dim.set('ref', 'A1:BA%d' % new_max)
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
for row in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = row.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        t = c.find('{%s}is/{%s}t' % (NS, NS)); v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(len(uid2row) + added)
                print('_Manifest.records_count -> %s' % nv.text)

# ---------- 备份 + 重打包 ----------
shutil.copy2(BOOK, os.path.join(DATA, '备份', '账本_20261016_微信核对落盘前.xlsx'))
parts = {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
}
tmp = BOOK + '.tmp'
with zipfile.ZipFile(tmp, 'w') as zo:
    for item in z.infolist():
        data = parts.get(item.filename) or z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED; zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
shutil.move(tmp, BOOK)
print('已写回:', BOOK, ' (备份: 账本_20261016_微信核对落盘前.xlsx)')

with open(LIST + r'\改动日志_微信核对.csv', 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f); cw.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值']); cw.writerows(log)
print('改动日志: %d 条 -> 清单\\改动日志_微信核对.csv' % len(log))
if unknown_acc:
    print('注意: %d 笔付款银行不在App账户表(已写银行名,无账户ID):' % len(unknown_acc))
    for x in unknown_acc: print('  ', x)
if skipped:
    print('跳过(歧义,需人工): %d 组:' % len(skipped))
    for w, near in skipped:
        print('  微信 %s %.2f %s %s -> 账本:%s' % (w[0], amt(w[3]), w[5], w[6][:16],
              '; '.join('%s/%s/%s' % (l['d'], l['acc'], l['n'][:12]) for l in near[:3])))
