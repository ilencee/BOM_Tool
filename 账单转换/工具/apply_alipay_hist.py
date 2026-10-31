# -*- coding: utf-8 -*-
r"""把历史区间(2024-07-01~2025-09-30)的支付宝核对结果落盘到 数据\账本.xlsx。

四件事(全部限定在该区间内, 不动 2025-10 及以后):
  ① 补录: 核对_平台有账本无_支付宝_20240701-20250930.csv 里的笔(含 0 元购, 仅留痕)
  ② 账户校正: 以账本为锚 + 双向唯一性(账本「日期+金额」唯一 & 回单唯一命中 & 成功状态)
              → 按回单「收/付款方式」定账户; 只写 App 有 account_id 的账户
  ③ 时间订正: 已匹配但「时:分」与支付宝不一致的 -> 改成支付宝时间(账本格式 'HH:MM')
  ④ 备注填充: 已匹配但账本备注为空的 -> 用支付宝商品说明

安全: 写前备份; 只追加/改单元格, 不动行号; 更新 dimension 与 records_count; 写后同进程校验。
用法: DRY=1 python apply_alipay_hist.py   # 只算不写
"""
import os, sys, csv, zipfile, shutil, re, time
from datetime import datetime, timedelta
from collections import Counter, defaultdict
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
_TR = os.environ.get('INCLUDE_TRANSFER') == '1'
BAK = os.path.join(DATA, '备份', '账本_%s_%s.xlsx' % (
    time.strftime('%Y%m%d_%H%M%S'), '转账类补录前' if _TR else '支付宝历史区间核对前'))
os.makedirs(os.path.dirname(BAK), exist_ok=True)
DRY = os.environ.get('DRY') == '1'
SUF = '_20240701-20250930'
D0, D1 = '2024-07-01', '2025-09-30'
BILLS = [os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20231001-20240930.csv'),
         os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20241001-20250930.csv')]
MISS = os.path.join(LIST, '核对_平台有账本无_支付宝' + SUF + '.csv')
MATCH = os.path.join(LIST, '核对_已匹配_支付宝' + SUF + '.csv')
sys.path.insert(0, TOOLS)
from analyze_budget import pick_rule, R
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
ACC_ID = {'招商银行': '927667971113877504___defaultOwner__',
          '建设银行': '1055220970240868373___defaultOwner__',
          '蚂蚁花呗': '927668583914274816___defaultOwner__',
          '支付宝': '585902493062397952___defaultOwner__',
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__'}
LEDGER_ID = '634178915107078144___defaultOwner__'
INCOME_CATS = {'工资', '奖金', '兼职', '红包', '报销', '投资'}
OK_ALI = {'交易成功', '支付成功', '充值成功', '代付成功', '等待确认收货'}
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')


def mark(name):
    print('  [%6.2fs] %s' % (time.perf_counter() - _t0, name))


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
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


def expect(pay):
    p = pay or ''
    if '花呗' in p:
        return '蚂蚁花呗'
    if '余额宝' in p or '账户余额' in p:
        return '支付宝'
    for b in ('招商银行', '建设银行', '工商银行', '网商银行', '农业银行', '安徽农信', '农村信用社'):
        if b in p:
            return b
    if '零钱' in p:
        return '微信钱包'
    return ''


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
    g = lambda k: (row[I[k]] if I[k] < len(row) else None)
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

# ---------------- 读回单(建 日期+金额 索引) ----------------
P = defaultdict(list)
for p in BILLS:
    with open(p, encoding='gbk', newline='') as f:
        ar = list(csv.reader(f))
    hi = next(i for i, r in enumerate(ar) if r and r[0] == '交易时间')
    for r in ar[hi + 1:]:
        if len(r) < 10 or not r[0].strip() or r[5] not in ('支出', '收入'):
            continue
        d, _, t = r[0].strip().partition(' ')
        if not (D0 <= d <= D1):
            continue
        a = amt(r[6])
        if a is None:
            continue
        P[(d, a)].append({'io': r[5], 'pay': r[7].strip(), 'st': r[8].strip(),
                          'd': d, 't': t.strip(), 'peer': r[2].strip(), 'desc': r[4].strip()})
mark('读回单 %d 键' % len(P))

# ---------------- ① 账户校正(双向唯一性) ----------------
book_key = Counter((b['d'], b['a']) for b in books if b['d'] >= D0 and b['d'] <= D1)
acc_hits, acc_skip = [], []
for b in books:
    if b['io'] != '支出' or not (D0 <= b['d'] <= D1):
        continue
    cands = P.get((b['d'], b['a']), [])
    if not cands or book_key[(b['d'], b['a'])] != 1 or len({id(c) for c in cands}) != 1:
        continue
    c = cands[0]
    if c['st'] not in OK_ALI or c['io'] != '支出':
        continue
    e = expect(c['pay'])
    if not e or e == b['acc']:
        continue
    (acc_hits if e in ACC_ID else acc_skip).append((b, c, e))
print('① 账户校正 %d 笔 (App 无对应账户跳过 %d 笔: %s)' % (
    len(acc_hits), len(acc_skip), dict(Counter(e for _, _, e in acc_skip))))
print('   迁移矩阵: %s' % dict(Counter((b['acc'] or '(空)', e) for b, _, e in acc_hits).most_common(12)))

# ---------------- ② 时间订正 / ③ 备注填充(仅双向唯一的匹配对) ----------------
matched = list(csv.reader(open(MATCH, encoding='utf-8-sig')))[1:]
t_up, n_up = [], []
for m in matched:
    buid, bd, bt, ba, bc, bn = m[0], m[1], m[2], amt(m[3]), m[4], m[5]
    ad, at, aa, apeer, adesc = m[6], m[7], amt(m[8]), m[9], m[10]
    if not (D0 <= bd <= D1):
        continue
    cands = P.get((bd, ba), [])
    if book_key[(bd, ba)] != 1 or len({id(c) for c in cands}) != 1:
        continue                       # 不唯一 -> 宁可不改
    if at and mm(at) != mm(bt):
        t_up.append((buid, bd, bt, at))
    if not bn.strip() and (adesc.strip() or apeer.strip()):
        n_up.append((buid, bd, (adesc.strip() or apeer.strip())))
print('② 时间订正(时:分不一致, 且双向唯一) %d 笔 / 已匹配 %d 笔' % (len(t_up), len(matched)))
print('③ 备注填充(备注为空) %d 笔' % len(n_up))

# ---------------- ④ 补录 ----------------
# 默认只补"消费型"漏记; INCLUDE_TRANSFER=1 时把 待办_转账类_*.csv 里的
# 转账/还款(中性交易)也补进来 —— 用户 2026-10-17 明确要求"转账类的要补"。
# 分类沿用支付宝同名分类(转账红包 / 信用借还, App 里都存在且 id 有效)。
# 分类不沿用支付宝的"导入分类"(转账红包/信用借还), 而按项目规则表的 IMPORT_MAP
# (analyze_budget.py) 映射到 App 自有分类 —— 否则会重新引入"导入分类"行(此前为 0 条)。
TRANSFER_CAT = {'转账红包': ('人情往来', '红包礼金'),
                '信用借还': ('其他杂项', '零星支出'),
                '账户存取': ('其他杂项', '零星支出')}
TRANSFER = os.path.join(LIST, '待办_转账类_支付宝' + SUF + '.csv')
to_add = [(r, None) for r in list(csv.reader(open(MISS, encoding='utf-8-sig')))[1:]]
n_tr = 0
if os.environ.get('INCLUDE_TRANSFER') == '1':
    for r in list(csv.reader(open(TRANSFER, encoding='utf-8-sig')))[1:]:
        to_add.append((r, TRANSFER_CAT.get(r[4], ('其他杂项', '零星支出'))))
        n_tr += 1
print('④ 补录 %d 笔 (含 0 元购 %d 笔, 转账/还款类 %d 笔%s)' % (
    len(to_add), sum(1 for r, _ in to_add if amt(r[2]) == 0), n_tr,
    ', 合计 %.2f 元' % sum(amt(r[2]) for r, f in to_add if f) if n_tr else ''))

# ---------------- 改 DOM ----------------
if DRY:
    print('\nDRY=1: 只算不写。')
    print('  账户迁移: %s' % dict(Counter((b['acc'] or '(空)', e) for b, _, e in acc_hits).most_common(20)))
    print('  账户校正样例(按迁移类型):')
    bym = defaultdict(list)
    for b, c, e in acc_hits:
        bym[(b['acc'] or '(空)', e)].append((b, c))
    for k, v in sorted(bym.items(), key=lambda x: -len(x[1]))[:6]:
        print('    %s -> %s  (%d 笔)' % (k[0], k[1], len(v)))
        for b, c in sorted(v, key=lambda x: x[0]['d'])[:3]:
            print('       %s %8.2f 账本备注=%-18s | %s %s' % (
                b['d'], b['a'], b['n'][:18] or '(空)', c['peer'][:14], c['desc'][:30]))
    print('  补录样例:')
    for r, fc in to_add[:12]:
        print('    %s %s %8.2f %s | %-24s | %s | %s' % (
            r[0], r[1], amt(r[2]), r[3], (('/'.join(fc)) if fc else r[4]), r[5][:14], r[7]))
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
z.close()          # Windows: os.replace 前必须放掉自己的读句柄, 否则 WinError 5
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

        def keyf(cc):
            n = 0
            for ch in re.match(r'([A-Z]+)', cc.get('r') or '').group(1):
                n = n * 26 + ord(ch) - 64
            return n
        for cc in sorted(row_el.findall('{%s}c' % NS), key=keyf):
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

# ① 账户
for b, c, e in acc_hits:
    row_el = row_by_rn.get(uid2row.get(b['u']))
    if row_el is None:
        continue
    set_existing(row_el, C['账户'], e)
    set_existing(row_el, C['account_id'], ACC_ID[e])
    set_existing(row_el, C['account_name'], e)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['账户校正', b['u'], b['d'], '账户', b['acc'] or '(空)', e,
                '%s %s元 %s' % (c['pay'], b['a'], c['desc'][:26])])
for b, c, e in acc_skip:
    log.append(['账户校正-跳过(App无此账户)', b['u'], b['d'], '账户', b['acc'] or '(空)', e,
                '%s %s元 %s' % (c['pay'], b['a'], c['desc'][:26])])

# ② 时间
for buid, bd, bt, at in t_up:
    row_el = row_by_rn.get(uid2row.get(buid))
    if row_el is None:
        continue
    nt = mm(at)
    set_existing(row_el, C['时间'], nt)
    set_existing(row_el, C['occurred_at_utc'], to_utc(bd, at))
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['时间订正', buid, bd, '时间', bt, nt, '按支付宝 %s' % at])

# ③ 备注
for buid, bd, note in n_up:
    row_el = row_by_rn.get(uid2row.get(buid))
    if row_el is None:
        continue
    set_existing(row_el, C['备注'], note)
    set_existing(row_el, C['note'], note)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['备注填充', buid, bd, '备注', '(空)', note[:40], ''])

# ④ 补录
# 防重复(幂等): 账本已有「同日 + 同到分钟 + 同额」的笔 -> 跳过(用户 2026-10-16 定死的判据)
exist_keys = {(b['d'], b['a'], mm(b['t'])) for b in books}
added, n_dup, seq_h, seq_t = 0, 0, 0, 0
for r, forced_cat in to_add:
    ad, at, aa = r[0], r[1], amt(r[2])
    aio, acat, apeer, adesc, apay = r[3], r[4], r[5], r[6], r[7]
    if aa is None:
        continue
    text = apeer + ' ' + adesc
    if forced_cat:
        # 转账/还款类(用户 2026-10-17 要求补): 分类按 IMPORT_MAP, 备注写对方+说明
        ecat, esub = forced_cat
        note = (apeer + ' ' + adesc).strip()[:40]
        ltype, prefix = '补录(转账类)', 'alihtr'
    else:
        i = pick_rule(text, '', aio or '支出')
        ecat = esub = None
        if i is not None:
            _, ecat, esub, conf, why, skip, rio = R[i]
        if aio == '收入' and (ecat is None or ecat not in INCOME_CATS):
            ecat = '红包'
            esub = '支付宝' if '支付宝' in text else ('微信' if '微信' in text else None)
        if ecat is None:
            ecat, esub = '其他杂项', None
        if '物流' in text or '菜鸟' in text:
            ecat, esub = '工作办公', '快递寄件'
        if '充值' in text or '话费' in text:
            ecat, esub = '通讯', '手机话费'
        note = (adesc or apeer).strip()
        ltype, prefix = '补录', 'alihis'
    acc = expect(apay)
    if acc and acc not in ACC_ID:
        acc, accid = acc, None
    elif acc:
        accid = ACC_ID[acc]
    else:
        acc, accid = None, None
    t2 = at if len(str(at).split(':')) == 3 else str(at) + ':00'
    if (ad, aa, mm(at)) in exist_keys:
        n_dup += 1
        continue
    exist_keys.add((ad, aa, mm(at)))
    if forced_cat:
        seq_t += 1
        uid = '%s%03d___defaultOwner__' % (prefix, seq_t)
        while uid in _seen:
            seq_t += 1
            uid = '%s%03d___defaultOwner__' % (prefix, seq_t)
    else:
        seq_h += 1
        uid = '%s%03d___defaultOwner__' % (prefix, seq_h)
        while uid in _seen:
            seq_h += 1
            uid = '%s%03d___defaultOwner__' % (prefix, seq_h)
    _seen.add(uid)
    added += 1
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + added))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'),
        C['子分类']: (esub, 's') if esub else None, C['货币']: ('CNY', 's'),
        C['金额']: ('%g' % aa, 's'), C['账户']: (acc, 's') if acc else None,
        C['记录人']: ('明天', 's'), C['日期']: (ad, 's'), C['时间']: (t2, 's'),
        C['备注']: (note, 's'), C['收支']: (aio or '支出', 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('income' if aio == '收入' else 'expense', 's'),
        C['ledger_id']: (LEDGER_ID, 's'), C['ledger_name']: ('日常账本', 's'),
        C['category_id']: (cat_id.get(ecat), 's'),
        C['category_name']: (ecat, 's'),
        C['subcategory_id']: (sub_id.get((ecat, esub)), 's') if esub else None,
        C['subcategory_name']: (esub, 's') if esub else None,
        C['account_id']: (accid, 's') if accid else None,
        C['account_name']: (acc, 's') if acc else None,
        C['occurred_at_utc']: (to_utc(ad, t2), 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (aa, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (aa, 'n'),
        C['account_amount']: (0, 'n'), C['ledger_amount']: (0, 'n'), C['note']: (note, 's'),
        C['is_income']: (aio == '收入', 'b'), C['has_been_debited']: (True, 'b'),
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
    log.append([ltype, uid, ad, '新增', '-',
                '%s %s/%s %s元 %s' % (aio or '支出', ecat, esub or '-', aa, note[:36])])
mark('改DOM')

new_max = max_rn + added
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % new_max)
for rowx in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = rowx.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        tt = c.find('{%s}is/{%s}t' % (NS, NS))
        vv = c.find('{%s}v' % NS)
        tx = (tt.text if tt is not None else None) or (vv.text if vv is not None else None)
        if tx == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(len(uid2row) + added)
                print('_Manifest.records_count -> %s' % nv.text)

if BOOK == REAL and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
mark('备份')
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet1.xml': etree.tostring(
    root1, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
mark('写回xlsx')

# ---------------- 写后校验(同进程) ----------------
chk = zipfile.ZipFile(BOOK)
print('zip testzip is None:', chk.testzip() is None)
s2 = etree.fromstring(chk.read('xl/worksheets/sheet2.xml'))
rows2 = s2.find('{%s}sheetData' % NS).findall('{%s}row' % NS)
print('实体行数 %d (原 %d + 补录 %d), dimension %s' % (
    len(rows2), len(row_by_rn), added, s2.find('{%s}dimension' % NS).get('ref')))
chk.close()

LOGP = os.path.join(LIST, '改动日志_支付宝历史核对.csv')
append = os.environ.get('INCLUDE_TRANSFER') == '1' and os.path.exists(LOGP)
with open(LOGP, 'a' if append else 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    if not append:
        cw.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值', '说明'])
    cw.writerows(log)
print('改动日志 %s %d 条 -> 清单\\改动日志_支付宝历史核对.csv' % ('追加' if append else '写入', len(log)))
print('汇总: 账户校正 %d / 时间订正 %d / 备注填充 %d / 补录 %d (其中转账类 %d, 防重复跳过 %d)' % (
    len(acc_hits), len(t_up), len(n_up), added, n_tr, n_dup))
mark('TOTAL')
