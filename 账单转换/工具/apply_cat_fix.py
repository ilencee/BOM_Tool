# -*- coding: utf-8 -*-
r"""
分类/子分类修正落盘（用户 2026-10-17 指示：「分类不对的直接修正，子分类能填写的都要写上，都要改」）

输入（只读）:
  清单\建议_分类修正.csv    (analyze_budget 规则表复判: 一级/子分类修正)
  清单\建议_子分类补全.csv  (子分类缺失补全)

行为:
  - 逐条按 source_uid 定位 Records 行，改：分类/子分类 文本 + category_id/name + subcategory_id/name
  - 规则表明显误判的条目走 OVERRIDE(替代值)/SKIP(不改)，全部写进日志与报告，可追溯
  - 不改任何现有行号；写前备份；写后可用 工具\audit_all.py 复跑核对

用法:
  set DRY=1 & set PYTHONIOENCODING=utf-8 & python apply_cat_fix.py    # 只预览，不落盘
  set PYTHONIOENCODING=utf-8 & python apply_cat_fix.py               # 落盘
  可用 BUDGET_BOOK 环境变量指向副本做演练。
"""
import os, sys, csv, re, shutil
from datetime import datetime
from lxml import etree
import fastbook

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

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
STAMP = '20261017'
BAK = os.path.join(DATA, '备份', '账本_%s_分类复判落盘前.xlsx' % STAMP)
LOG_CSV = os.path.join(LIST, '改动日志_分类复判.csv')
MD = os.path.join(LIST, '报告_分类修正_%s.md' % STAMP)
DRY = bool(os.environ.get('DRY'))

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
C = {'账本': 0, '分类': 1, '子分类': 2, '货币': 3, '金额': 4, '账户': 5, '记录人': 6,
     '日期': 7, '时间': 8, '标签': 9, '备注': 10, '收支': 11, 'source_uid': 12,
     'record_type': 13, 'ledger_id': 15, 'ledger_name': 16, 'category_id': 17,
     'category_name': 18, 'subcategory_id': 19, 'subcategory_name': 20,
     'account_id': 22, 'account_name': 23, 'occurred_at_utc': 28, 'timezone': 29,
     'modified_at_utc': 50}
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')

# 规则表明显误判 -> 替代值（一级, 子分类, 理由）
OVERRIDE = {
    '1055215049078997000___defaultOwner__':
        ('日常购物', '电子数码', '原建议 娱乐休闲/旅游度假 系"旅行转换器"关键词误判（公牛插头转换器）'),
    '988539325815717894___defaultOwner__':
        ('日常购物', '居家日用', '原建议 住房物业/房屋维修 系"工地"关键词误判（油性记号笔）'),
    '988539325782163458___defaultOwner__':
        ('日常购物', '居家日用', '原建议 餐饮美食/饮料 系"饮料杯"关键词误判（一次性纸杯）'),
    '988539325832495109___defaultOwner__':
        ('日常购物', '居家日用', '原建议 餐饮美食/三餐 系"餐厅/饭店"关键词误判（陶瓷汤勺）'),
    '1055215048965750784___defaultOwner__':
        ('日常购物', '居家日用', '原建议 服饰鞋包 错（被芯床品属居家日用）'),
    '1055215048965750788___defaultOwner__':
        ('日常购物', '居家日用', '原建议 服饰鞋包 错（被芯床品属居家日用）'),
    '1055215049276129284___defaultOwner__':
        ('日常购物', '居家日用', '原建议 电子数码 系"电脑椅"关键词误判（人体工学椅属家具）'),
    '988539325798940678___defaultOwner__':
        ('日常购物', '居家日用', '原建议 数码整机 系"平板"关键词误判（平板拖把）'),
    '1055215049452290052___defaultOwner__':
        ('餐饮美食', '饮料', '原建议 水果 系"草莓"关键词误判（草莓牛奶是饮料）'),
}
# 不适用 -> 保持原样
SKIP = {
    '1074871818755506177___defaultOwner__':
        '现已是 日常购物/服饰鞋包（冰丝长裤），原建议 个人护理 错误，无需改动',
    'recon011___defaultOwner__':
        '该笔为收入（41 元红包），分类"红包"本身合法，不改支出分类',
}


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
    if value is None or value == '':
        return
    target.set('t', 'inlineStr')
    t = etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS)
    t.text = str(value)


# ---------- 1. 汇总计划 ----------
def load(fn):
    with open(os.path.join(LIST, fn), encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))


plan = {}          # uid -> {new_cat, new_sub, src, suggest_cat, suggest_sub, note, 备注}
for fn in ('建议_分类修正.csv', '建议_子分类补全.csv'):
    for r in load(fn):
        u = r['source_uid']
        sc, ss = (r['建议分类'] or '').strip(), (r['建议子分类'] or '').strip()
        e = plan.setdefault(u, {'uid': u, 'cur_cat': (r['现分类'] or '').strip(),
                                'cur_sub': (r['现子分类'] or '').strip(),
                                'note': (r.get('备注') or '').strip(),
                                'd': r['日期'], 'io': r['收支'], 'amt': r['金额'], 'src': []})
        e['src'].append(fn)
        if fn == '建议_分类修正.csv':
            e['nc'], e['ns'] = sc, ss
        else:                                    # 补全只补子分类
            e['nc'] = e.get('nc') or sc
            e['ns'] = e.get('ns') or ss
rows = []
for u, e in plan.items():
    if u in SKIP:
        e['action'], e['note2'] = '跳过', SKIP[u]
    elif u in OVERRIDE:
        e['nc'], e['ns'] = OVERRIDE[u][0], OVERRIDE[u][1]
        e['action'], e['note2'] = '修正(规则误判已替代)', OVERRIDE[u][2]
    else:
        e['action'], e['note2'] = '修正', ''
    if e['cur_cat'] == e['nc'] and e['cur_sub'] == e['ns']:
        e['action'], e['note2'] = '跳过', e.get('note2') or '目标值与现值一致'
    rows.append(e)
rows.sort(key=lambda x: (x['d'], x['uid']))
print('计划 %d 条: 修正 %d, 跳过 %d' % (
    len(rows), sum(1 for x in rows if x['action'].startswith('修正')),
    sum(1 for x in rows if x['action'] == '跳过')))
for x in rows:
    print('  %s %s %8s %s/%s -> %s/%s %s' % (
        x['action'], x['d'], x['amt'], x['cur_cat'], x['cur_sub'] or '-',
        x['nc'], x['ns'] or '-', ('| ' + x['note2']) if x['note2'] else ''))

# ---------- 2. 读账本（校验 + 定位行号） ----------
_cols = ['日期', '金额', '分类', '子分类', '收支', 'source_uid']
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=_cols)
_h = [('' if v is None else str(v)) for v in _recs[0]]
I = {k: _h.index(v) for k, v in {'d': '日期', 'a': '金额', 'c': '分类', 's': '子分类',
                                 'io': '收支', 'u': 'source_uid'}.items()}


def g(row, i):
    return row[i] if i < len(row) else None


uid2rn, cur = {}, {}
rn = 1
for row in _recs[1:]:
    rn += 1
    if row and g(row, I['d']) is not None:
        u = str(g(row, I['u']))
        uid2rn[u] = rn
        cur[u] = {k: str(g(row, I[kk]) or '') for k, kk in
                  [('c', 'c'), ('s', 's'), ('io', 'io'), ('a', 'a')]}
print('账本 %d 条' % len(uid2rn))

cat_id, sub_id = {}, {}
for r in fastbook.read_sheet(BOOK, 'Categories')[1:]:
    if r and g(r, 0):
        cat_id[str(g(r, 3))] = str(g(r, 0))
for r in fastbook.read_sheet(BOOK, 'Subcategories')[1:]:
    if r and g(r, 0):
        sub_id[(str(g(r, 2)), str(g(r, 3)))] = str(g(r, 0))

miss, stale = [], []
for x in rows:
    if x['action'] == '跳过':
        continue
    u = x['uid']
    if u not in cur:
        miss.append((x['d'], x['amt'], u))
        continue
    if cur[u]['c'] != x['cur_cat'] or cur[u]['s'] != x['cur_sub']:
        stale.append((x['d'], x['amt'], '%s/%s' % (x['cur_cat'], x['cur_sub'] or '-'),
                      '%s/%s' % (cur[u]['c'], cur[u]['s'] or '-')))
    if x['nc'] not in cat_id:
        miss.append(('分类表无', x['nc'], u))
    elif (x['nc'], x['ns']) not in sub_id:
        miss.append(('子分类表无', '%s/%s' % (x['nc'], x['ns']), u))
for m in miss:
    print('  [目标缺失] %s' % (m,))
for s in stale:
    print('  [现值与建议表不一致] %s' % (s,))
if miss:
    raise SystemExit('存在无法写入的目标分类/子分类，已中止')

if DRY:
    print('DRY=1 预览结束，未写盘')
    raise SystemExit(0)

# ---------- 3. 写 XML ----------
import zipfile
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}

log, n = [], 0
for x in rows:
    if x['action'] == '跳过':
        log.append(['跳过', x['uid'], x['d'], '分类/子分类', '%s/%s' % (x['cur_cat'], x['cur_sub'] or '-'),
                    '%s/%s' % (x['nc'], x['ns'] or '-'), x['note2']])
        continue
    row_el = row_by_rn.get(uid2rn[x['uid']])
    if row_el is None:
        continue
    set_existing(row_el, C['分类'], x['nc'])
    set_existing(row_el, C['子分类'], x['ns'])
    set_existing(row_el, C['category_id'], cat_id[x['nc']])
    set_existing(row_el, C['category_name'], x['nc'])
    set_existing(row_el, C['subcategory_id'], sub_id[(x['nc'], x['ns'])])
    set_existing(row_el, C['subcategory_name'], x['ns'])
    set_existing(row_el, C['modified_at_utc'], NOW)
    n += 1
    log.append(['分类修正', x['uid'], x['d'], '分类/子分类',
                '%s/%s' % (x['cur_cat'], x['cur_sub'] or '-'),
                '%s/%s' % (x['nc'], x['ns'] or '-'),
                (x['note2'] + ' | ' if x['note2'] else '') + x['note'][:40]])
print('已改 %d 行' % n)

# ---------- 4. 备份 + 写回 ----------
if not os.path.isdir(os.path.dirname(BAK)):
    os.makedirs(os.path.dirname(BAK), exist_ok=True)
if not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
z.close()          # 必须先关掉本进程持有的 BOOK 读句柄，否则 os.replace 会 WinError 5
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': xml})
print('已写回 %s（备份 %s）' % (BOOK, os.path.basename(BAK)))

with open(LOG_CSV, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['类型', 'source_uid', '日期', '字段', '旧值', '新值', '说明'])
    w.writerows(log)
print('改动日志 %d 条 -> %s' % (len(log), os.path.basename(LOG_CSV)))

# ---------- 5. MD 报告 ----------
nmode = [x for x in rows if x['action'] == '修正']
nover = [x for x in rows if x['action'].startswith('修正(规则')]
nskip = [x for x in rows if x['action'] == '跳过']
with open(MD, 'w', encoding='utf-8') as f:
    f.write('# 账本分类/子分类修正报告\n\n')
    f.write('- 基准文件：`数据/账本.xlsx`（共 %d 条）\n' % len(uid2rn))
    f.write('- 依据：`清单/建议_分类修正.csv`（规则表复判）+ `清单/建议_子分类补全.csv`\n')
    f.write('- 生成日期：2026-10-17\n')
    f.write('- 落盘：**%d 条**（按建议表直接修正 %d 条 + 规则表误判按常识替代 %d 条；另跳过 %d 条）\n'
            % (n, len(nmode), len(nover), len(nskip)))
    f.write('- 机器可读明细见同目录 `改动日志_分类复判.csv`\n\n')
    f.write('## 一、按建议表直接修正（%d 条）\n\n' % len(nmode))
    f.write('| # | 日期 | 金额 | 分类/子分类（旧 → 新） | 备注 |\n| ---: | --- | ---: | --- | --- |\n')
    for i, x in enumerate(nmode, 1):
        f.write('| %d | %s | %s | %s → %s | %s |\n' % (
            i, x['d'], x['amt'],
            '%s/%s' % (x['cur_cat'], x['cur_sub'] or '-'),
            '%s/%s' % (x['nc'], x['ns'] or '-'),
            (x['note'][:34].replace('|', '\\|'))))
    f.write('\n## 二、规则表误判、已按常识替代（%d 条）\n\n' % len(nover))
    for i, x in enumerate(nover, 1):
        f.write('%d. %s %s 元「%s」：%s\n' % (i, x['d'], x['amt'], x['note'][:28], x['note2']))
        f.write('   → 实际写入 `%s/%s`\n' % (x['nc'], x['ns']))
    f.write('\n## 三、跳过未改（%d 条）\n\n' % len(nskip))
    for i, x in enumerate(nskip, 1):
        f.write('%d. %s %s 元「%s」：%s（现 `%s/%s`）\n' % (
            i, x['d'], x['amt'], x['note'][:28], x['note2'], x['cur_cat'], x['cur_sub'] or '-'))
print('报告 -> %s' % os.path.basename(MD))
