# -*- coding: utf-8 -*-
r"""
按用户 2026-10-16 硬规则补录剩余缺口:
  「秒级时间相同 + 金额相同 ⇒ 必然重复; 时间不同 ⇒ 不是重复 ⇒ 补录」
对 核对_缺口判定_改前.csv 逐笔判定, 只补录账本里查不到「同日期+同一秒+同额」的笔。
账户 = 平台付款方式(资金来源); 分类 = 账本同商户既有记录的众数, 无则用规则表。
产出: 覆盖基准文件(先备份) + 追加日志到 清单\改动日志_二次核对.csv
"""
import os, sys, csv, zipfile, shutil, re
from datetime import datetime, timedelta
from collections import Counter
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS = os.path.join(BASE, '工具')
LIST = os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(BASE, '数据', '账本.xlsx')
BAK = os.path.join(DATA, '备份', '账本_20261016_二次核对落盘前.xlsx')
sys.path.insert(0, TOOLS)
from analyze_budget import pick_rule, R
import fastbook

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
          '微信钱包': '604682006843883520___defaultOwner__'}
LEDGER_ID = '634178915107078144___defaultOwner__'
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
# 人工确认的备注/分类(商户名 -> 备注) 覆盖表; 未列出则自动取商户名
NOTE_OVERRIDE = {}
CAT_OVERRIDE = {('支付宝', '2025-12-03', '7:38'): ('餐饮美食', '三餐'),   # 盼盼早点(早餐店)
                ('支付宝', '2025-11-24', '7:50'): ('餐饮美食', '三餐')}   # 土豆丝鸡蛋饼


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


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


def expect_account(pay):
    p = pay or ''
    if '花呗' in p:
        return '蚂蚁花呗'
    if '余额宝' in p or '账户余额' in p:
        return '支付宝'
    for bank in ('招商银行', '建设银行', '工商银行', '网商银行', '农业银行'):
        if bank in p:
            return bank
    if '零钱' in p:
        return '微信钱包'
    return ''


def amt(s):
    try:
        return round(float(str(s).strip()), 2)
    except Exception:
        return None


def parse_dt(d, t):
    p = [int(x) for x in str(t).strip().rstrip('Z').split(':')]
    while len(p) < 3:
        p.append(0)
    return datetime(int(d[:4]), int(d[5:7]), int(d[8:10]), p[0], p[1], p[2])


def tkey(t):
    """返回 (时, 分, 秒或None)。支付宝回单只到分钟 -> 秒为 None, 按分钟比较(可用最高精度)。"""
    p = str(t).strip().rstrip('Z').split(':')
    h, m = int(p[0]), int(p[1])
    s = int(p[2]) if len(p) > 2 else None
    return (h, m, s)


def same_time(a, b):
    ha, ma, sa = tkey(a)
    hb, mb, sb = tkey(b)
    if (ha, ma) != (hb, mb):
        return False
    return sa is None or sb is None or sa == sb


# ---------------- 账本现状 ----------------
_cols = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
hdr = [('' if x is None else str(x)) for x in _recs[0]]
I = {k: hdr.index(v) for k, v in {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类',
                                  'acc': '账户', 'n': '备注', 'u': 'source_uid'}.items()}
books, _seen, rn = [], set(), 1
for row in _recs[1:]:
    rn += 1
    v = lambda k: (str(row[I[k]]) if I[k] < len(row) and row[I[k]] is not None else '')
    if not row or not v('d'):
        continue
    a = amt(v('a'))
    if a is None:
        continue
    books.append({'d': v('d'), 't': v('t').rstrip('Z')[:8], 'a': a, 'c': v('c'), 's': v('s'),
                  'acc': v('acc'), 'n': v('n'), 'u': v('u')})
    _seen.add(v('u'))
cat_id, sub_id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and r[0]:
        cat_id[str(r[3])] = str(r[0])
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and r[0]:
        sub_id[(str(r[2]), str(r[3]))] = str(r[0])
print('账本 %d 条' % len(books))

# ---------------- 逐笔判定 ----------------
gaps = list(csv.DictReader(open(os.path.join(LIST, '核对_缺口判定_改前.csv'), encoding='utf-8-sig')))
seenk, uniq = set(), []
for g in gaps:
    k = (g['平台'], g['平台日期'], g['平台时间'], g['金额'], g['交易对方'])
    if k not in seenk:
        seenk.add(k)
        uniq.append(g)

to_add, skipped = [], []
for g in uniq:
    a = amt(g['金额'])
    d, t = g['平台日期'], g['平台时间'].rstrip('Z')
    cands = [(d, t)]
    if g['平台'] == '微信':                       # 兼容账本用了回单 UTC 值的写法
        dl = parse_dt(d, t) - timedelta(hours=8)
        cands.append((dl.strftime('%Y-%m-%d'), dl.strftime('%H:%M:%S')))
    hit = [b for b in books if b['a'] == a and any(b['d'] == cd and same_time(b['t'], ct) for cd, ct in cands)]
    if hit:
        skipped.append((g['平台'], d, t, a, g['交易对方'], '重复: %s' % [(x['d'], x['t'], x['u'][:12]) for x in hit]))
        continue
    to_add.append((g, a, d, t))
print('判定: 应补录 %d 笔, 判为重复跳过 %d 笔' % (len(to_add), len(skipped)))
for x in skipped:
    print('   跳过:', x)

# ---------------- 生成新行 ----------------
root = etree.fromstring(zipfile.ZipFile(BOOK).read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
rows = sd.findall('{%s}row' % NS)
max_rn = max(int(r.get('r')) for r in rows)
log = []
for n, (g, a, d, t) in enumerate(sorted(to_add, key=lambda x: (x[2], x[3])), 1):
    peer = g['交易对方'].strip()
    desc = (g['商品说明'] or '').strip()
    note = NOTE_OVERRIDE.get(peer) or (desc if ('*' in peer or peer.isdigit()) else peer) or peer
    if not note:
        note = peer or desc
    key = (g['平台'], d, t)
    if key in CAT_OVERRIDE:
        ecat, esub = CAT_OVERRIDE[key]
    else:
        kw = peer[:6] if '*' not in peer else (desc[:6] if desc else peer)
        same = [b for b in books if kw and kw in b['n']]
        cc = Counter((b['c'], b['s']) for b in same if b['c'])
        if cc:
            ecat, esub = cc.most_common(1)[0][0]
        else:
            i = pick_rule(note, '', '支出')
            _, ecat, esub, _, _, _, _ = R[i] if i is not None else (None, '其他杂项', '', '', '', '', '')
            ecat = ecat or '其他杂项'
    exp = expect_account(g['付款方式'])
    if exp not in ACC_ID:
        print('   ! %s %s 付款方式 %s 无对应账户, 跳过' % (d, a, g['付款方式']))
        continue
    dtl = parse_dt(d, t)
    lu = (dtl - timedelta(hours=8)).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    tstr = dtl.strftime('%H:%M:%S') + 'Z'
    seq = 1
    uid = 'gapfix%03d___defaultOwner__' % seq
    while uid in _seen:
        seq += 1
        uid = 'gapfix%03d___defaultOwner__' % seq
    _seen.add(uid)
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + n))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'), C['子分类']: (esub or None, 's'),
        C['货币']: ('CNY', 's'), C['金额']: (str(a), 's'), C['账户']: (exp, 's'),
        C['记录人']: ('明天', 's'), C['日期']: (d, 's'), C['时间']: (tstr, 's'),
        C['备注']: (note, 's'), C['收支']: ('支出', 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('expense', 's'), C['ledger_id']: (LEDGER_ID, 's'),
        C['ledger_name']: ('日常账本', 's'), C['category_id']: (cat_id.get(ecat), 's'),
        C['category_name']: (ecat, 's'), C['subcategory_id']: (sub_id.get((ecat, esub)), 's'),
        C['subcategory_name']: (esub or None, 's'), C['account_id']: (ACC_ID[exp], 's'),
        C['account_name']: (exp, 's'), C['occurred_at_utc']: (lu, 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (a, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (a, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'), C['note']: (note, 's'),
        C['is_income']: (False, 'b'), C['has_been_debited']: (True, 'b'),
        C['status']: (0, 'n'), C['source_has_image']: (0, 'n'),
        C['created_at_utc']: (NOW, 's'), C['modified_at_utc']: (NOW, 's'),
    }
    for col in range(NCOL):
        v = vals.get(col)
        if v is None or v[0] is None or v[0] == '':
            continue
        cell_xml(row_el, col, v[0], v[1])
    log.append(['补录', uid, d, '新增', '-', '%s/%s %s元 %s (回单 %s %s, 付款=%s)' % (
        ecat, esub or '-', a, note[:24], g['平台'], t, g['付款方式'])])
    print('   + %s %s %s元 %s/%s 账户=%s 备注=%s' % (d, t, a, ecat, esub, exp, note[:20]))

# ---------------- dimension / records_count ----------------
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % (max_rn + len(log)))
root1 = etree.fromstring(zipfile.ZipFile(BOOK).read('xl/worksheets/sheet1.xml'))
rc = None
for r_ in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = r_.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        tnode = c.find('{%s}is/{%s}t' % (NS, NS))
        vnode = c.find('{%s}v' % NS)
        txt = (tnode.text if tnode is not None else None) or (vnode.text if vnode is not None else None)
        if txt == 'records_count' and j + 1 < len(cells):
            nvv = cells[j + 1].find('{%s}v' % NS)
            if nvv is not None:
                rc = nvv.text
                nvv.text = str(len(books) + len(log))
print('records_count: %s -> %s' % (rc, len(books) + len(log)))

# ---------------- 备份 + 重打包 ----------------
z = zipfile.ZipFile(BOOK)
if not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
parts = {'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
         'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)}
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
print('已写回:', BOOK, '(备份:', os.path.basename(BAK), ')')

if BOOK == os.path.join(BASE, '数据', '账本.xlsx'):
    with open(os.path.join(LIST, '改动日志_二次核对.csv'), 'a', newline='', encoding='utf-8-sig') as f:
        csv.writer(f).writerows(log)
    print('日志追加 %d 条' % len(log))
else:
    print('试跑模式, 未写日志')
