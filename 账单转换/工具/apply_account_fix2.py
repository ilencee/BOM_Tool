# -*- coding: utf-8 -*-
r"""
账户校正 第二轮(以账本为锚的高置信冲突):
  条件 = ①账本行(窗口内支出)的「日期+金额」在账本里唯一
         ②平台回单里「日期(+UTC日期) + 金额」唯一命中
         ③平台单状态为成功(交易成功/支付成功/充值成功/代付成功/等待确认收货; 微信=支付成功)
         ④推导账户 ≠ 账本账户
  只改账户(5)/account_id(22)/account_name(23); App 无对应账户(农业/工商/网商)的跳过。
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
TOOLS, LIST, DATA = os.path.join(BASE, '工具'), os.path.join(BASE, '清单'), os.path.join(BASE, '数据')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
REAL = os.path.join(DATA, '账本.xlsx')
BAK = os.path.join(DATA, '备份', '账本_20261017_轮2账户校正前_含照片.xlsx')
DRY = os.environ.get('DRY') == '1'   # DRY=1: 只算不写(含试跑), 不需要先拷贝 146MB 账本
sys.path.insert(0, TOOLS)
import fastbook

_t0 = time.perf_counter()


def mark(name):
    print('  [%6.2fs] %s' % (time.perf_counter() - _t0, name))

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
D0, D1 = '2025-10-01', '2026-09-30'
OK_ALI = {'交易成功', '支付成功', '充值成功', '代付成功', '等待确认收货'}
OK_WX = {'支付成功'}
C = {'分类': 1, '子分类': 2, '金额': 4, '账户': 5, '日期': 7, '时间': 8, '备注': 10,
     'source_uid': 12, 'category_id': 17, 'category_name': 18, 'subcategory_id': 19,
     'subcategory_name': 20, 'account_id': 22, 'account_name': 23, 'modified_at_utc': 50}
ACC_ID = {'招商银行': '927667971113877504___defaultOwner__',
          '建设银行': '1055220970240868373___defaultOwner__',
          '蚂蚁花呗': '927668583914274816___defaultOwner__',
          '支付宝': '585902493062397952___defaultOwner__',
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__'}
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def set_existing(row_el, col, value):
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
    target.set('t', 'inlineStr')
    etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS).text = str(value)


def expect(pay):
    p = pay or ''
    if '花呗' in p:
        return '蚂蚁花呗'
    if '余额宝' in p or '账户余额' in p:
        return '支付宝'
    for b in ('招商银行', '建设银行', '工商银行', '网商银行', '农业银行'):
        if b in p:
            return b
    if '零钱' in p:
        return '微信钱包'
    return ''


# ---------------- 读账本 ----------------
_cols = ['日期', '金额', '账户', '收支', '备注', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
hdr = [('' if x is None else str(x)) for x in _recs[0]]
I = {k: hdr.index(v) for k, v in {'d': '日期', 'a': '金额', 'acc': '账户',
                                 'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}
rn, uid2row, cur, books = 1, {}, {}, []
for row in _recs[1:]:
    rn += 1
    g = lambda k: (row[I[k]] if I[k] < len(row) else None)
    if not row or g('d') is None:
        continue
    u = str(g('u') or '')
    uid2row[u] = rn
    try:
        a = round(float(str(g('a')).strip()), 2)
    except Exception:
        continue
    b = {'d': str(g('d')), 'a': a, 'acc': str(g('acc') or ''), 'io': str(g('io') or ''),
         'n': str(g('n') or ''), 'u': u}
    cur[u] = b
    books.append(b)

# ---------------- 平台 ----------------
mark('读账本 %d行' % len(books))
P = defaultdict(list)
with open(os.path.join(BASE, '回单', '支付宝', '回单_支付宝_20251001-20260930.csv'), encoding='gbk', newline='') as f:
    ar = list(csv.reader(f))
hi = next(i for i, r in enumerate(ar) if r and r[0] == '交易时间')
for r in ar[hi + 1:]:
    if len(r) < 9 or not r[0].strip() or r[5] != '支出':
        continue
    d, _, t = r[0].strip().partition(' ')
    y, m, dd = d.split('/')
    d = '%04d-%02d-%02d' % (int(y), int(m), int(dd))
    P[(d, round(float(r[6]), 2))].append({'plat': '支付宝', 'pay': r[7].strip(), 'st': r[8].strip(),
                                          'd': d, 't': t.strip()})
w = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', '回单_微信_20251001-20260930_导出20261016.xlsx'), 'Sheet1')
hdr2, s = None, 0
for i, row in enumerate(w):
    if row and str(row[0]).strip() == '交易时间':
        hdr2 = [('' if x is None else str(x)) for x in row]
        s = i + 1
        break
ix = {n: hdr2.index(n) for n in ['交易时间', '收/支', '金额(元)', '支付方式', '当前状态']}
for row in w[s:]:
    g = lambda k: (row[ix[k]] if ix[k] < len(row) else None)
    if not row or g('收/支') is None or str(g('收/支')).strip() != '支出':
        continue
    v = g('交易时间')
    dt = (datetime(1899, 12, 30) + timedelta(days=float(v))) if isinstance(v, (int, float)) \
        else datetime.strptime(str(v).strip()[:19], '%Y-%m-%d %H:%M:%S')
    loc = dt + timedelta(hours=8)
    a = round(float(g('金额(元)')), 2)
    rec = {'plat': '微信', 'pay': str(g('支付方式')).strip(), 'st': str(g('当前状态')).strip(),
           'd': loc.strftime('%Y-%m-%d'), 't': loc.strftime('%H:%M:%S')}
    P[(loc.strftime('%Y-%m-%d'), a)].append(rec)
    if dt.strftime('%Y-%m-%d') != loc.strftime('%Y-%m-%d'):
        P[(dt.strftime('%Y-%m-%d'), a)].append(rec)

mark('读平台单')
book_key = Counter((b['d'], b['a']) for b in books if b['io'] == '支出')
hits, skipped = [], []
for b in books:
    if b['io'] != '支出' or not (D0 <= b['d'] <= D1):
        continue
    cands = P.get((b['d'], b['a']), [])
    if not cands or book_key[(b['d'], b['a'])] != 1 or len({id(c) for c in cands}) != 1:
        continue
    c = cands[0]
    if c['st'] not in (OK_ALI if c['plat'] == '支付宝' else OK_WX):
        continue
    e = expect(c['pay'])
    if not e or not b['acc'] or b['acc'] == e:
        continue
    (hits if e in ACC_ID else skipped).append((b, c, e))
print('高置信冲突 %d 笔 (其中 App 无对应账户跳过 %d 笔: %s)' % (
    len(hits) + len(skipped), len(skipped), dict(Counter(e for _, _, e in skipped))))
for b, c, e in sorted(skipped, key=lambda x: x[0]['d']):
    print('  [跳过] %s %8.2f %s -> %s | %s %s %s %s' % (
        b['d'], b['a'], b['acc'], e, c['plat'], c['st'], c['pay'], b['n'][:20]))

# ---------------- 改 ----------------
mark('匹配完成')
root = etree.fromstring(zipfile.ZipFile(BOOK).read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}
log = []
for b, c, e in sorted(hits, key=lambda x: x[0]['d']):
    row_el = row_by_rn.get(uid2row.get(b['u']))
    if row_el is None:
        continue
    set_existing(row_el, C['账户'], e)
    set_existing(row_el, C['account_id'], ACC_ID[e])
    set_existing(row_el, C['account_name'], e)
    set_existing(row_el, C['modified_at_utc'], NOW)
    log.append(['账户校正(轮2)', b['u'], b['d'], '账户', b['acc'], e,
                '%s %s元 %s %s' % (c['plat'], b['a'], c['st'], c['pay'][:22])])
print('本轮改动 %d 笔: %s' % (len(log), dict(Counter((x[4], x[5]) for x in log))))
mark('改DOM')

# ---------------- 备份 + 写回 ----------------
if DRY:
    print('DRY=1: 只算不改, 未写文件')
elif not log:
    print('无改动, 跳过写回')
else:
    if BOOK == REAL and not os.path.exists(BAK):
        shutil.copy2(BOOK, BAK)
    mark('备份')
    fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
        root, xml_declaration=True, encoding='UTF-8', standalone=True)})
    mark('写回xlsx')
    if BOOK == REAL:
        with open(os.path.join(LIST, '改动日志_二次核对.csv'), 'a', newline='', encoding='utf-8-sig') as f:
            csv.writer(f).writerows(log)
        print('日志追加 %d 条' % len(log))
    else:
        print('试跑模式, 未写日志')
mark('TOTAL')
