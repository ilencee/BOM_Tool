# -*- coding: utf-8 -*-
r"""
支付宝/微信 二次核对落盘(用户 2026-10-16 确认范围):
 1. 账户校正: 平台付款方式(资金来源)为准 -> 改 账户(5)/account_id(22)/account_name(23)
 2. 一级分类更正: 仅"外卖/饮品被记成娱乐休闲/其他杂项"的明确错误(人工白名单)
 3. 子分类补全: 177+ 笔缺失子分类按规则表补全(剔除人工确认的规则误判)
 4. 补录: 微信 2025-11-28 0.5 元丰巢(低额撞额被误判的真漏记)
 5. 微信时间归一: 账本时间录了回单 UTC 时刻的 8 小时偏差 -> 本地时间(日期/时间/occurred_at_utc)
结构维护: 只在末尾追加新行, 不动现有行号; 更新 dimension 与 records_count
产出: 覆盖基准文件(先备份) + 清单\改动日志_二次核对.csv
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
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__'}
LEDGER_ID = '634178915107078144___defaultOwner__'
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')

# 人工确认的规则误判(不改): 备注关键词 -> 说明
EXCLUDE_SUB = {
    '2025-10-21|32.79': '平板拖把非电子平板',
    '2026-02-21|255.9': '电脑椅非数码',
    '2026-02-27|0.01': '卷尺非服饰',
    '2026-04-20|89.0': '被子非服饰',
    '2026-04-20|115.2': '被子非服饰',
    '2026-01-17|7.21': '草莓牛奶非水果',
}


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
        if (c.get('r') or '')[:len(letter)] == letter and re.fullmatch(letter + r'\d+', c.get('r') or ''):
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
        t = etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS)
        t.text = str(value)
    elif kind == 'n':
        etree.SubElement(target, '{%s}v' % NS).text = str(value)
    elif kind == 'b':
        target.set('t', 'b')
        etree.SubElement(target, '{%s}v' % NS).text = '1' if value else '0'


# ---------------- 读账本 ----------------
_cols = ['日期', '时间', '金额', '分类', '子分类', '账户', '收支', '备注', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
hdr = [('' if x is None else str(x)) for x in _recs[0]]
I = {k: hdr.index(v) for k, v in
     {'d': '日期', 't': '时间', 'a': '金额', 'c': '分类', 's': '子分类', 'acc': '账户',
      'io': '收支', 'n': '备注', 'u': 'source_uid'}.items()}


def g(row, i):
    return row[i] if i < len(row) else None


uid2row, cur = {}, {}
rn = 1
for row in _recs[1:]:
    rn += 1
    if row and g(row, I['d']) is not None:
        u = str(g(row, I['u']))
        uid2row[u] = rn
        cur[u] = {k: str(g(row, I[kk]) or '') for k, kk in
                  [('d', 'd'), ('t', 't'), ('a', 'a'), ('c', 'c'), ('s', 's'),
                   ('acc', 'acc'), ('io', 'io'), ('n', 'n')]}
_seen = set(uid2row)
cat_id, sub_id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and g(r, 0):
        cat_id[g(r, 3)] = g(r, 0)
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and g(r, 0):
        sub_id[(g(r, 2), g(r, 3))] = g(r, 0)
print('账本记录 %d 条 -> uid2row %d' % (len(_recs) - 1, len(uid2row)))

# ---------------- XML ----------------
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
rows = sd.findall('{%s}row' % NS)
max_rn = max(int(r.get('r')) for r in rows)
row_by_rn = {int(r.get('r')): r for r in rows}
log = []


def R_(u):
    return row_by_rn.get(uid2row.get(u))


# ---------------- 1. 账户校正 ----------------
acc_rows = list(csv.DictReader(open(os.path.join(LIST, '核对_账户归属.csv'), encoding='utf-8-sig')))
n_acc, skip_acc = 0, []
for r in acc_rows:
    if r['商户相符'] != 'same':
        continue
    exp = r['应有账户']
    if exp not in ACC_ID:                      # App 无该账户(农业/工商/网商) -> 保持原样
        skip_acc.append((r['日期'], r['金额'], exp, r['账本账户']))
        continue
    u = r['uid']
    row_el = R_(u)
    if row_el is None:
        continue
    old = cur[u]['acc']
    if old == exp:
        continue
    set_existing(row_el, C['账户'], exp)
    set_existing(row_el, C['account_id'], ACC_ID[exp])
    set_existing(row_el, C['account_name'], exp)
    set_existing(row_el, C['modified_at_utc'], NOW)
    n_acc += 1
    log.append(['账户校正', u, r['日期'], '账户', old or '(空)', exp,
                '%s %s元 %s' % (r['平台'], r['金额'], r['账本备注'][:30])])
print('账户校正 %d 笔 (跳过App无对应账户 %d 笔)' % (n_acc, len(skip_acc)))

# ---------------- 2. 一级分类更正(人工白名单) ----------------
cat_rows = list(csv.DictReader(open(os.path.join(LIST, '核对_分类复判.csv'), encoding='utf-8-sig')))
n_l1 = 0
for r in cat_rows:
    if r['现分类'] == r['建议分类']:
        continue
    u = r['uid']
    if u not in cur or cur[u]['io'] != '支出':
        continue
    ok = ((r['现分类'] == '娱乐休闲' and r['建议分类'] == '餐饮美食' and r['依据'] == '三餐商户')
          or (r['现分类'] == '其他杂项' and r['建议分类'] == '餐饮美食' and r['依据'] == '饮品'))
    if not ok:
        continue
    row_el = R_(u)
    if row_el is None:
        continue
    nc, ns = r['建议分类'], r['建议子分类']
    set_existing(row_el, C['分类'], nc)
    set_existing(row_el, C['category_id'], cat_id.get(nc))
    set_existing(row_el, C['category_name'], nc)
    set_existing(row_el, C['子分类'], ns)
    set_existing(row_el, C['subcategory_id'], sub_id.get((nc, ns)))
    set_existing(row_el, C['subcategory_name'], ns)
    set_existing(row_el, C['modified_at_utc'], NOW)
    n_l1 += 1
    log.append(['一级分类更正', u, r['日期'], '分类',
                '%s/%s' % (r['现分类'], r['现子分类'] or '-'), '%s/%s' % (nc, ns), r['账本备注'][:30]])
print('一级分类更正 %d 笔' % n_l1)

# ---------------- 3. 子分类补全 ----------------
n_sub, excl = 0, []
for r in cat_rows:
    if r['现分类'] != r['建议分类'] or r['现子分类'].strip():
        continue
    u = r['uid']
    if u not in cur or cur[u]['io'] != '支出':
        continue
    key = '%s|%s' % (r['日期'], r['金额'])
    if key in EXCLUDE_SUB:
        excl.append((r['日期'], r['金额'], r['账本备注'][:24], EXCLUDE_SUB[key]))
        continue
    if not r['建议子分类'].strip():
        continue
    row_el = R_(u)
    if row_el is None:
        continue
    nc = r['现分类']
    ns = r['建议子分类']
    set_existing(row_el, C['子分类'], ns)
    set_existing(row_el, C['subcategory_id'], sub_id.get((nc, ns)))
    set_existing(row_el, C['subcategory_name'], ns)
    set_existing(row_el, C['modified_at_utc'], NOW)
    n_sub += 1
    log.append(['子分类补全', u, r['日期'], '子分类', '(空)', '%s/%s' % (nc, ns), r['账本备注'][:30]])
print('子分类补全 %d 笔 (剔除规则误判 %d 笔)' % (n_sub, len(excl)))

# ---------------- 3.5 名称归一(上一轮只改了 id, category_name 遗留旧值) ----------------
id2cat, id2sub = {}, {}
cat_name2id, sub_name2id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and g(r, 0):
        id2cat[str(g(r, 0))] = str(g(r, 3) or '')
        cat_name2id[str(g(r, 3) or '')] = str(g(r, 0))
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and g(r, 0):
        id2sub[str(g(r, 0))] = str(g(r, 3) or '')
        sub_name2id[(str(g(r, 2) or ''), str(g(r, 3) or ''))] = str(g(r, 0))
_all = fastbook.read_sheet(BOOK, 'Records')
_h = [('' if x is None else str(x)) for x in _all[0]]
J = {k: _h.index(v) for k, v in {'u': 'source_uid', 'c': '分类', 'cn': 'category_name',
                                 's': '子分类', 'sn': 'subcategory_name',
                                 'ci': 'category_id', 'si': 'subcategory_id', 'd': '日期'}.items()}
n_nm = 0
unmapped = []
for row in _all[1:]:
    if not row or not g(row, J['d']):
        continue
    u = str(g(row, J['u']))
    row_el = uid2row.get(u) and row_by_rn.get(uid2row[u])
    if row_el is None:
        continue
    c, cn = str(g(row, J['c']) or ''), str(g(row, J['cn']) or '')
    ci = str(g(row, J['ci']) or '')
    s, sn = str(g(row, J['s']) or ''), str(g(row, J['sn']) or '')
    si = str(g(row, J['si']) or '')
    # 文本列(分类/子分类)为准: 回填/校正 id 与 name(上一轮改文本未同步 id)
    if c:
        if c not in cat_name2id:
            unmapped.append(('分类', u, c))
        else:
            good = cat_name2id[c]
            if ci != good or cn != c:
                set_existing(row_el, C['category_id'], good)
                set_existing(row_el, C['category_name'], c)
                log.append(['名称/ID归一', u, str(g(row, J['d'])), '分类',
                            '%s/%s' % (id2cat.get(ci, ci) or '(空)', cn or '(空)'), '%s/%s' % (c, c)])
                n_nm += 1
    if s:
        key = (c, s)
        if key not in sub_name2id:
            unmapped.append(('子分类', u, '%s/%s' % (c, s)))
        else:
            good = sub_name2id[key]
            if si != good or sn != s:
                set_existing(row_el, C['subcategory_id'], good)
                set_existing(row_el, C['subcategory_name'], s)
                log.append(['名称/ID归一', u, str(g(row, J['d'])), '子分类',
                            '%s/%s' % (id2sub.get(si, si) or '(空)', sn or '(空)'), '%s/%s' % (s, s)])
                n_nm += 1
if n_nm:
    for u in {x[1] for x in log if x[0] == '名称归一'}:
        row_el = row_by_rn.get(uid2row.get(u))
        if row_el is not None:
            set_existing(row_el, C['modified_at_utc'], NOW)
print('名称/ID归一 %d 处' % n_nm)
if unmapped:
    print('  未匹配到分类表(未改) %d 处: %s' % (len(unmapped), unmapped[:10]))

# ---------------- 4. 补录 微信 0.5 丰巢 ----------------
added = 0
wxmiss = list(csv.DictReader(open(os.path.join(LIST, '核对_平台有账本无_微信.csv'), encoding='utf-8-sig')))
for r in wxmiss:
    if float(r['金额']) != 0.5 or '丰巢' not in r['交易对方']:
        continue
    dtu = datetime.strptime(r['日期(UTC)'] + ' ' + r['时间'], '%Y-%m-%d %H:%M:%S')
    dtl = dtu + timedelta(hours=8)
    ld, lt = dtl.strftime('%Y-%m-%d'), dtl.strftime('%H:%M:%S') + 'Z'
    lu = dtu.strftime('%Y-%m-%dT%H:%M:%S.000Z')
    note = (r['商品'] or r['交易对方']).strip()
    ecat, esub = '工作办公', '快递寄件'
    acc, accid = '微信钱包', ACC_ID['微信钱包']
    seq = 1
    uid = 'wxfix%03d___defaultOwner__' % seq
    while uid in _seen:
        seq += 1
        uid = 'wxfix%03d___defaultOwner__' % seq
    _seen.add(uid)
    row_el = etree.SubElement(sd, '{%s}row' % NS)
    row_el.set('r', str(max_rn + 1))
    vals = {
        C['账本']: ('日常账本', 's'), C['分类']: (ecat, 's'), C['子分类']: (esub, 's'),
        C['货币']: ('CNY', 's'), C['金额']: ('0.5', 's'), C['账户']: (acc, 's'),
        C['记录人']: ('明天', 's'), C['日期']: (ld, 's'), C['时间']: (lt, 's'),
        C['备注']: (note, 's'), C['收支']: ('支出', 's'), C['source_uid']: (uid, 's'),
        C['record_type']: ('expense', 's'), C['ledger_id']: (LEDGER_ID, 's'),
        C['ledger_name']: ('日常账本', 's'), C['category_id']: (cat_id.get(ecat), 's'),
        C['category_name']: (ecat, 's'), C['subcategory_id']: (sub_id.get((ecat, esub)), 's'),
        C['subcategory_name']: (esub, 's'), C['account_id']: (accid, 's'),
        C['account_name']: (acc, 's'),
        C['occurred_at_utc']: (lu, 's'), C['timezone']: ('Asia/Shanghai', 's'),
        C['original_currency']: ('CNY', 's'), C['original_amount']: (0.5, 'n'),
        C['system_currency']: ('CNY', 's'), C['system_amount']: (0.5, 'n'),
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
    added += 1
    log.append(['补录', uid, ld, '新增', '-', '%s/%s 0.5元 %s (微信回单UTC %s %s)' % (
        ecat, esub, note, r['日期(UTC)'], r['时间'])])
print('补录 %d 笔' % added)

# ---------------- 5. 微信时间归一(+8h) ----------------
wxt = list(csv.DictReader(open(os.path.join(LIST, '核对_时间不一致_微信_复判.csv'), encoding='utf-8-sig')))
n_ts, ts_skip = 0, []
for r in wxt:
    u = r['uid']
    if u not in cur:
        continue
    lt_local = r['微信本地时间']                     # 回单UTC+8
    lh, lm = [int(x) for x in lt_local.split(':')[:2]]
    old = cur[u]['t'].rstrip('Z')
    oh, om = [int(x) for x in (old.split(':') + ['0', '0'])[:2]]
    if (lh * 60 + lm - 480) % 1440 != (oh * 60 + om) % 1440:
        ts_skip.append((r['日期'], r['金额'], old, lt_local, r['交易对方'][:12]))
        continue
    row_el = R_(u)
    if row_el is None:
        continue
    ld = r['日期']
    dtl = datetime.strptime(ld + ' ' + lt_local, '%Y-%m-%d %H:%M:%S')
    utc_d = (dtl - timedelta(hours=8)).strftime('%Y-%m-%d')
    if cur[u]['d'] not in (ld, utc_d):          # 账本日期既非本地也非UTC -> 不动
        ts_skip.append((r['日期'], r['金额'], cur[u]['d'], lt_local, r['交易对方'][:12]))
        continue
    lu = (dtl - timedelta(hours=8)).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    set_existing(row_el, C['日期'], ld)
    set_existing(row_el, C['时间'], lt_local + 'Z')
    set_existing(row_el, C['occurred_at_utc'], lu)
    set_existing(row_el, C['modified_at_utc'], NOW)
    n_ts += 1
    log.append(['微信时间归一', u, cur[u]['d'], '日期/时间',
                '%s %s' % (cur[u]['d'], old), '%s %s+8h' % (ld, lt_local)])
print('微信时间归一 %d 笔 (时序不符跳过 %d 笔)' % (n_ts, len(ts_skip)))
for x in ts_skip:
    print('   跳过(疑似巧合匹配):', x)

# ---------------- 6. dimension + records_count ----------------
new_max = max_rn + added
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % new_max)
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
rc_old = None
for r_ in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = r_.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        t = c.find('{%s}is/{%s}t' % (NS, NS))
        v = c.find('{%s}v' % NS)
        txt = (t.text if t is not None else None) or (v.text if v is not None else None)
        if txt == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                rc_old = nv.text
                nv.text = str(len(uid2row) + added)
print('_Manifest.records_count: %s -> %s' % (rc_old, len(uid2row) + added))

# ---------------- 7. 备份 + 重打包 ----------------
if not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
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
print('已写回:', BOOK, '(备份:', os.path.basename(BAK) + ')')

with open(os.path.join(LIST, '改动日志_二次核对.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值', '备注'])
    w.writerows(log)
print('改动日志 %d 条 -> 清单\\改动日志_二次核对.csv' % len(log))
print('剔除的规则误判 %d 笔:' % len(excl))
for x in excl:
    print('   ', x)
print('App 无对应账户、保持原样 %d 笔: %s' % (len(skip_acc), skip_acc[:8]))
