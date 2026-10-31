# -*- coding: utf-8 -*-
r"""按平台回单的「收/付款方式」回填空账户（默认只算不写）。

分级依据（置信度从高到低）:
  退款链  账本 uid 形如 r<数字>_0, 且账本里存在 uid 以该数字开头、账户非空的原始记录 → 直接继承
  同日唯一 回单(支付宝/微信/抖音) 同日+同额+同方向, 且付款方式唯一指向同一个 App 内账户
  窗口唯一 同上, 但允许回单日期与账本日期差 1~3 天; 要求该金额+方向在窗口内只有这一条空账户行
  待定     付款方式为空 / 指向 App 内不存在的账户 / 同额同向出现多个不同付款方式

只改 账户(F) / account_id(W) / account_name(X) 三列, 不动金额/日期/方向/分类。
用法:
    python apply_empty_accounts.py            # 只算, 写 清单\核对_空账户回填.csv
    set APPLY=1 && python apply_empty_accounts.py   # 真写(先备份)
    set DAYS=0 && ...                         # 关闭 ±天数窗口, 只做同日唯一
"""
import os, sys, re, csv, glob, shutil, time, zipfile
from collections import defaultdict
from datetime import datetime, timedelta
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
OUT = os.path.join(LIST, '核对_空账户回填.csv')
APPLY = os.environ.get('APPLY') == '1'
DAYS = int(os.environ.get('DAYS') or 3)
D0, D1 = '2024-07-01', '2026-09-30'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS

WX_OK = {'支付成功', '已支付', '付款成功', '成功', '已存入零钱', '已到账', '对方已收钱',
         '已转账', '朋友已收钱', '已收钱', '充值完成', '已退款'}
ALI_BAD = {'交易关闭', '等待付款', '已关闭', '支付失败', '交易失败'}

# App 内已存在的账户三元组（来自账本现有记录，勿凭平台名新建）
ACCOUNTS = {
    '招商银行': ('927667971113877504___defaultOwner__', '招商银行'),
    '建设银行': ('1055220970240868373___defaultOwner__', '建设银行'),
    '蚂蚁花呗': ('927668583914274816___defaultOwner__', '蚂蚁花呗'),
    '微信钱包': ('604682006843883520___defaultOwner__', '微信钱包'),
    '支付宝': ('585902493062397952___defaultOwner__', '支付宝'),
    '网商银行': ('10817922326194702___defaultOwner__', '网商银行'),
    '工商银行': ('10817922326194701___defaultOwner__', '工商银行'),
    '农业银行': ('10817922326194700___defaultOwner__', '农业银行'),
    '抖音零钱': ('10817922134679581___defaultOwner__', '抖音零钱'),
    '抖音月付': ('10817922134679580___defaultOwner__', '抖音月付'),
    '现金': ('702584528652206080___defaultOwner__', '现金'),
}


def amt(v):
    try:
        return round(float(str(v).replace('¥', '').replace('￥', '').replace(',', '')
                           .replace('元', '').strip()), 2)
    except Exception:
        return None


def cell_dt(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, (int, float)):
        return datetime(1899, 12, 30) + timedelta(days=float(v))
    s = str(v).strip()
    if not s:
        return None
    s = s.replace('/', '-')
    try:
        return datetime.strptime(s[:19], '%Y-%m-%d %H:%M:%S')
    except ValueError:
        try:
            return datetime.strptime(s[:16], '%Y-%m-%d %H:%M')
        except ValueError:
            return None


def pay_account(pay):
    """回单付款方式 -> App 账户名（唯一才返回, 否则 None）。"""
    p = (pay or '').strip()
    if not p:
        return None
    accs = set()
    for part in re.split(r'[&+]', p):
        part = part.strip()
        if not part:
            continue
        if '花呗' in part:
            accs.add('蚂蚁花呗')
        elif '抖音零钱' in part:
            accs.add('抖音零钱')
        elif '抖音月付' in part:
            accs.add('抖音月付')
        elif '零钱' in part:
            accs.add('微信钱包')
        elif '余额宝' in part or part in ('账户余额', '余额'):
            accs.add('支付宝')
        else:
            hit = [b for b in ('招商银行', '建设银行', '工商银行', '农业银行',
                               '网商银行', '邮储银行', '中信银行', '交通银行', '中国银行')
                   if b in part]
            if len(hit) != 1:
                return None
            accs.add(hit[0])
    return accs.pop() if len(accs) == 1 else None


# ---------------- 账本 ----------------
COLS = ['日期', '时间', '金额', '收支', '账户', '分类', '备注', 'source_uid',
        'account_id', 'account_name']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=COLS)
hdr = rows[0]
ix = {n: hdr.index(n) for n in COLS}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


books, uid_row = [], {}
for i, r in enumerate(rows[1:]):
    d = g(r, '日期')[:10]
    if not d:
        continue
    b = dict(rn=i + 2, u=g(r, 'source_uid'), d=d, t=g(r, '时间').rstrip('Z'),
             a=amt(g(r, '金额')), io_raw=g(r, '收支'), acc=g(r, '账户').strip(),
             n=g(r, '备注'))
    b['io'] = '收入' if b['io_raw'] == '退款' else b['io_raw']
    books.append(b)
    uid_row[b['u']] = b

# ---------------- 回单池 ----------------
plat = []
for fn in sorted(os.listdir(os.path.join(BASE, '回单', '微信'))):
    if not fn.lower().endswith('.xlsx'):
        continue
    wr = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', fn), 'Sheet1', cache=False)
    hi = next((i for i, r in enumerate(wr) if r and str(r[0]).strip() == '交易时间'), None)
    if hi is None:
        continue
    hd = [('' if x is None else str(x)) for x in wr[hi]]
    iw = {n: hd.index(n) for n in ['交易时间', '收/支', '金额(元)', '支付方式', '当前状态'] if n in hd}
    for r in wr[hi + 1:]:
        if not r or iw['收/支'] >= len(r):
            continue
        io = str(r[iw['收/支']] or '').strip()
        dt, a = cell_dt(r[iw['交易时间']]), amt(r[iw['金额(元)']])
        if io not in ('支出', '收入') or dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        if not (D0 <= d <= D1) or str(r[iw['当前状态']] or '').strip() not in WX_OK:
            continue
        plat.append(dict(src='微信', d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                         pay=str(r[iw['支付方式']] or '').strip()))

for fn in sorted(glob.glob(os.path.join(BASE, '回单', '支付宝', '*.csv'))):
    raw = list(csv.reader(open(fn, encoding='gbk', newline='')))
    hi = next((i for i, r in enumerate(raw) if r and r[0].strip() == '交易时间'), None)
    if hi is None:
        continue
    for r in raw[hi + 1:]:
        if len(r) < 9 or not r[0].strip():
            continue
        dt, a = cell_dt(r[0]), amt(r[6])
        if dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        io = r[5].strip()
        if not (D0 <= d <= D1) or io not in ('支出', '收入') or r[8].strip() in ALI_BAD:
            continue
        plat.append(dict(src='支付宝', d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                         pay=r[7].strip()))

for fn in ['回单_抖音_20250101-20250930.csv', '回单_抖音_20251001-20260930.csv']:
    p = os.path.join(LIST, fn)
    if not os.path.exists(p):
        continue
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        dt, a = cell_dt(r.get('交易时间')), amt(r.get('金额（元）'))
        if dt is None or a is None:
            continue
        d = dt.strftime('%Y-%m-%d')
        io = str(r.get('收支') or '').strip()
        if not (D0 <= d <= D1) or io not in ('支出', '收入'):
            continue
        plat.append(dict(src='抖音', d=d, t=dt.strftime('%H:%M:%S'), a=a, io=io,
                         pay=str(r.get('收/付款方式') or '').strip()))

# 同平台重复行去重（除订单号外全同）
seen, uniq = set(), []
for p in plat:
    k = (p['src'], p['d'], p['t'], p['a'], p['io'], p['pay'])
    if k in seen:
        continue
    seen.add(k)
    uniq.append(p)
plat = uniq
bucket = defaultdict(list)
for p in plat:
    bucket[(p['d'], p['a'], p['io'])].append(p)

# ---------------- 人工指定（决定_账户.csv，最高优先级） ----------------
MANUAL = {}
_m = os.path.join(LIST, '决定_账户.csv')
if os.path.exists(_m):
    for r in csv.DictReader(open(_m, encoding='utf-8-sig')):
        u = (r.get('source_uid') or '').strip()
        if u and (r.get('新账户') or '').strip():
            MANUAL[u] = ((r.get('新账户') or '').strip(), (r.get('说明') or '').strip())

# ---------------- 逐条判定 ----------------
empty = [b for b in books if not b['acc'] or b['acc'] == '未知']
plan = []
for b in empty:
    new, why, ion = None, '', None
    if b['u'] in MANUAL:
        new, why = MANUAL[b['u']][0], '人工决定: ' + (MANUAL[b['u']][1] or '')

    # 1) 退款链: r<数字>_0 → 原记录账户
    m = re.match(r'r(\d+)_', b['u'])
    if not new and m and b['u'].startswith('r'):
        for u2, b2 in uid_row.items():
            if u2.startswith(m.group(1)) and b2['acc'] and b2['acc'] != '未知':
                new, ion, why = b2['acc'], b2, '退款链'
                break

    # 2) 同日同额同向, 付款方式唯一
    if not new:
        ps = bucket.get((b['d'], b['a'], b['io']), [])
        if ps:
            accs = {pay_account(p['pay']) for p in ps}
            if len(accs) == 1 and None not in accs:
                new = accs.pop()
                why = '同日唯一(%d笔回单同付款方式)' % len(ps)
                ion = ps[0]
            elif accs == {None} and all(p['src'] == '支付宝' and not p['pay'].strip() for p in ps):
                # 支付宝导出里「收/付款方式」空 = 账户余额; 已配对样本 24/24 账本记「支付宝」
                new, ion, why = '支付宝', ps[0], '支付宝付款方式空(余额)'
            elif None in accs:
                ion = ps[0]
                why = '待定: 回单付款方式为空或无法映射 %r' % sorted({p['pay'] for p in ps})[:3]
            else:
                ion = ps[0]
                why = '待定: 同额同向出现多个付款方式 %s' % sorted(x for x in accs if x)

    # 3) ±DAYS 窗口: 该回单在自己那天没被任何账本行认领, 且本行是窗口内唯一同额同向空账户行
    if not new and not why and DAYS > 0:
        bd = datetime.strptime(b['d'], '%Y-%m-%d')
        book_keys = {(x['d'], x['a'], x['io']) for x in books}
        cand = []
        for k, ps in bucket.items():
            if k[1] != b['a'] or k[2] != b['io'] or k in book_keys:
                continue                      # 该回单当天已有账本行 → 不是这笔的, 不借用
            if abs((datetime.strptime(k[0], '%Y-%m-%d') - bd).days) <= DAYS:
                cand.extend(ps)
        accs = {pay_account(p['pay']) for p in cand}
        peers = [x for x in empty if x['a'] == b['a'] and x['io'] == b['io']
                 and abs((datetime.strptime(x['d'], '%Y-%m-%d') - bd).days) <= DAYS]
        if len(accs) == 1 and None not in accs and len(peers) == 1:
            new = accs.pop()
            why = '窗口唯一(±%d天, 回单 %s)' % (DAYS, cand[0]['d'])
            ion = cand[0]
        elif not why:
            why = '待定: 无同日回单' if not cand else '待定: 窗口内歧义'
    if not new and not why:
        why = '待定: 无同日回单'

    if new and new not in ACCOUNTS:
        why, new = '待定: App 内无该账户(%s)' % new, None

    plan.append(dict(日期=b['d'], 时间=b['t'], 金额='%.2f' % b['a'], 收支=b['io_raw'],
                     备注=b['n'][:40], source_uid=b['u'], 原账户=b['acc'],
                     回单平台=(ion or {}).get('src', '') if ion else '',
                     回单日期=(ion or {}).get('d', '') if ion else '',
                     付款方式=(ion or {}).get('pay', '') if ion else '',
                     新账户=new or '', 依据=why,
                     状态='回填' if new else '待定', rn=b['rn']))

# 用户口径(2026-10-18): 无据可推的空账户一律落「现金」兜底, 仅限账户为空的; 「未知」不动
if os.environ.get('FORCE_CASH') == '1':
    n = 0
    for p in plan:
        if p['状态'] == '待定' and not p['原账户'].strip():
            p.update(新账户='现金', 依据='现金兜底(用户口径)', 状态='回填')
            n += 1
    print('现金兜底: %d 条' % n)

ok = [p for p in plan if p['状态'] == '回填']
cnt = defaultdict(int)
for p in ok:
    cnt[p['依据'].split('(')[0]] += 1
print('空账户 %d 条: 可回填 %d, 待定 %d' % (len(plan), len(ok), len(plan) - len(ok)))
print('  按依据:', dict(cnt))
print('  按账户:', dict(sorted(__import__('collections').Counter(p['新账户'] for p in ok).items(),
                            key=lambda x: -x[1])))
rs = defaultdict(int)
for p in plan:
    if p['状态'] == '待定':
        rs[p['依据'].split(':')[0] if ':' in p['依据'] else p['依据']] += 1
print('  待定原因:', dict(rs))

with open(OUT, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=['日期', '时间', '金额', '收支', '备注', 'source_uid', '原账户',
                                      '回单平台', '回单日期', '付款方式', '新账户', '依据', '状态'])
    w.writeheader()
    w.writerows([{k: v for k, v in p.items() if k != 'rn'} for p in plan])
print('明细 ->', OUT)

if not ok:
    sys.exit(0)
if not APPLY:
    print('\n(预览; 确认后 set APPLY=1 && python apply_empty_accounts.py)')
    sys.exit(0)

# ---------------- 写账本 ----------------
COL = {'账户': 5, 'account_id': 22, 'account_name': 23}


def colname(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find(U + 'sheetData')
rowsx = {int(x.get('r')): x for x in sd.findall(U + 'row')}

done = 0
for p in ok:
    rowx = rowsx.get(p['rn'])
    assert rowx is not None, '找不到行 %d' % p['rn']
    acc, aid, aname = p['新账户'], ACCOUNTS[p['新账户']][0], ACCOUNTS[p['新账户']][1]
    for key, val in (('账户', acc), ('account_id', aid), ('account_name', aname)):
        ref = '%s%s' % (colname(COL[key]), p['rn'])
        c = rowx.find('%sc[@r="%s"]' % (U, ref))
        if c is None:
            c = etree.SubElement(rowx, U + 'c')
            c.set('r', ref)
        for ch in list(c):
            c.remove(ch)
        c.set('t', 'inlineStr')
        isx = etree.SubElement(c, U + 'is')
        t = etree.SubElement(isx, U + 't')
        t.text = val
    done += 1
assert done == len(ok)

if BOOK == REAL:
    bak = os.path.join(DATA, '账本.xlsx.bak_空账户_%s' % time.strftime('%Y%m%d_%H%M%S'))
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
print('已回填 %d 条账户' % done)
