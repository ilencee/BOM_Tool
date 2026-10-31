# -*- coding: utf-8 -*-
r"""按语义复核结果落地分类修正(完整版: 同步更新名称列 + ID 引用列):
- 建议_分类修正.csv 中 复核通过 的行 -> 账本 分类/子分类 + category_id/category_name/
  subcategory_id/subcategory_name 全部改为建议值(名称与 ID 必须一致, 否则审计报"名称/ID 不一致")
- 误判 / 结构错误(收入套支出子类) / 可商榷 的行 -> 跳过(写进复核清单标注)
产出: 清单/建议_分类修正_复核.csv + 清单/改动日志_分类修正.csv
安全: 备份 + DRY + 幂等(按固定 70 uid 集合全量设置)
用法: set "DRY=1" && python apply_class_fix.py
"""
import os, sys, csv, zipfile, shutil, re, time, datetime as _dt
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BOOK') or os.path.join(DATA, '账本.xlsx')
SRC = os.path.join(LIST, '建议_分类修正.csv')
DRY = os.environ.get('DRY') == '1'
NOW = _dt.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
sys.path.insert(0, TOOLS)
import fastbook

_t0 = time.perf_counter()
S2 = 'xl/worksheets/sheet2.xml'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
BAK = os.path.join(DATA, '备份', '账本_20261017_分类修正前.xlsx')


def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

# ---------------- 语义复核结论 (uid -> (结论, 理由)) ----------------
REJECT = {
 '1074871818755506177___defaultOwner__': ('误判', '冰丝裤子是服饰, 非个人护理'),
 '1055215048965750784___defaultOwner__': ('误判', '冬被是寝具(居家日用), 非服饰鞋包'),
 '1055215048965750788___defaultOwner__': ('误判', '棉被是寝具(居家日用), 非服饰鞋包'),
 '1055215049078997000___defaultOwner__': ('误判', '旅行转换插头是配件, "旅行"误命中→旅游度假'),
 '1055215049276129284___defaultOwner__': ('误判', '办公椅/电竞椅是家具(居家日用), 非电子数码'),
 '1055215049452290052___defaultOwner__': ('误判', '草莓牛奶是乳制品饮品, 非水果'),
 '988539325782163458___defaultOwner__': ('误判', '一次性纸杯是厨具(居家日用), 非饮料'),
 '988539325798940678___defaultOwner__': ('误判', '平板拖把是清洁用具(居家日用), 非电子数码'),
 '988539325815717894___defaultOwner__': ('误判', '记号笔是文具(居家日用), 非房屋维修'),
 '988539325832495109___defaultOwner__': ('误判', '陶瓷汤勺是餐具(居家日用), 非三餐'),
 '875124259037380608___defaultOwner__': ('误判', '自助洗衣机是洗衣, 非三餐(餐饮)'),
 '875124259129655296___defaultOwner__': ('误判', '自助洗衣机是洗衣, 非三餐(餐饮)'),
 '875124259213541376___defaultOwner__': ('误判', '自助洗衣机是洗衣, 非三餐(餐饮)'),
 '875124259276455936___defaultOwner__': ('误判', '自助洗衣机是洗衣, 非三餐(餐饮)'),
 'recon011___defaultOwner__': ('结构错误', '收入记录(优酷/芒果会员)套用支出子类休闲观影'),
 'alihis001___defaultOwner__': ('结构错误', '收入记录(运费险理赔)套用支出子类意外损耗'),
 'alihis010___defaultOwner__': ('结构错误', '收入记录(运费险理赔)套用支出子类意外损耗'),
 'alihis062___defaultOwner__': ('结构错误', '收入记录(88VIP权益)套用支出子类软件订阅'),
}
BORDER = {
 '1021133553968087041___defaultOwner__': '尼克思汉堡奶茶店既售餐也售饮, 现归三餐不算错, 建议仅取饮料偏窄',
 '1021133554110693377___defaultOwner__': '尼克思汉堡奶茶店既售餐也售饮, 现归三餐不算错, 建议仅取饮料偏窄',
 '1021133557088649217___defaultOwner__': '尼克思汉堡奶茶店既售餐也售饮, 现归三餐不算错, 建议仅取饮料偏窄',
 '1021133560297291776___defaultOwner__': '尼克思汉堡奶茶店既售餐也售饮, 现归三餐不算错, 建议仅取饮料偏窄',
 '1021133561085820929___defaultOwner__': '尼克思汉堡奶茶店既售餐也售饮, 现归三餐不算错, 建议仅取饮料偏窄',
 '1021133562314752001___defaultOwner__': '尼克思汉堡奶茶店既售餐也售饮, 现归三餐不算错, 建议仅取饮料偏窄',
}

# ---------------- 分类/子分类 -> ID 映射 ----------------
cats = fastbook.read_sheet(BOOK, 'Categories')
ch = [('' if x is None else str(x)) for x in cats[0]]
ci = {c: ch.index(c) for c in ('source_uid', 'name')}
cat_name2id = {}
for r in cats[1:]:
    if r and r[ci['name']]:
        cat_name2id.setdefault(str(r[ci['name']]), str(r[ci['source_uid']]))

subs = fastbook.read_sheet(BOOK, 'Subcategories')
sh = [('' if x is None else str(x)) for x in subs[0]]
si = {c: sh.index(c) for c in ('source_uid', 'category_id', 'category_name', 'name')}
sub_name2id = {}
for r in subs[1:]:
    cn = r[si['category_name']]
    sn = r[si['name']]
    if cn and sn:
        sub_name2id.setdefault((str(cn), str(sn)), str(r[si['source_uid']]))

# ---------------- 读账本 (uid->行号) ----------------
_recs = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '分类', '子分类', 'source_uid'])
hdr = [('' if x is None else str(x)) for x in _recs[0]]
IX = {c: hdr.index(c) for c in ('日期', '分类', '子分类', 'source_uid', 'category_id',
                                'category_name', 'subcategory_id', 'subcategory_name', 'modified_at_utc')}
rn = 1
uid2row = {}
for r in _recs[1:]:
    rn += 1
    if not r or (r[IX['日期']] if IX['日期'] < len(r) and r[IX['日期']] is not None else None) is None:
        continue
    u = str(r[IX['source_uid']] or '')
    uid2row[u] = rn
print('读账本 %d 行; 分类名->id %d; 子类->id %d' % (len(uid2row), len(cat_name2id), len(sub_name2id)))

# ---------------- 决策 ----------------
rows = list(csv.reader(open(SRC, encoding='utf-8-sig')))
apply_list, skip_list = [], []
for r in rows[1:]:
    if len(r) < 11:
        continue
    uid = r[0]
    cur_c, cur_s = r[4], r[5]
    sug_c, sug_s = r[7], r[8]
    if uid in REJECT:
        skip_list.append((uid, r[1], r[3], cur_c, cur_s, sug_c, sug_s, '跳过-' + REJECT[uid][0], REJECT[uid][1]))
    elif uid in BORDER:
        skip_list.append((uid, r[1], r[3], cur_c, cur_s, sug_c, sug_s, '跳过-可商榷', BORDER[uid]))
    else:
        apply_list.append((uid, r[1], r[3], cur_c, cur_s, sug_c, sug_s))
print('待应用 %d / 跳过 %d' % (len(apply_list), len(skip_list)))

if DRY:
    print('\nDRY=1: 只算不写。前 5 条:')
    for a in apply_list[:5]:
        print('  应用', a[1], a[3], a[4], '->', a[5], a[6])
    print('  ... 共 %d 条应用; %d 条跳过' % (len(apply_list), len(skip_list)))
    sys.exit(0)

# ---------------- 改 DOM ----------------
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read(S2))
z.close()
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(r.get('r')): r for r in sd.findall('{%s}row' % NS)}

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
    for child in list(target):
        target.remove(child)
    if 't' in target.attrib:
        del target.attrib['t']
    if value is None or value == '':
        return
    if kind == 's':
        target.set('t', 'inlineStr')
        etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS).text = str(value)

log = []
n_set = 0
miss = 0
for uid, date, amt, cc, cs, sc, ss in apply_list:
    row_el = row_by_rn.get(uid2row.get(uid))
    if row_el is None:
        print('  ! 找不到行', uid)
        continue
    cat_id = cat_name2id.get(sc)
    sub_id = sub_name2id.get((sc, ss))
    if cat_id is None:
        print('  ! 分类无 id(跳过):', sc)
        miss += 1
        continue
    set_existing(row_el, IX['分类'], sc)
    set_existing(row_el, IX['子分类'], ss)
    set_existing(row_el, IX['category_id'], cat_id)
    set_existing(row_el, IX['category_name'], sc)
    if sub_id is not None:
        set_existing(row_el, IX['subcategory_id'], sub_id)
        set_existing(row_el, IX['subcategory_name'], ss)
    else:
        print('  ! 子类无 id(仅设名):', sc, ss)
    set_existing(row_el, IX['modified_at_utc'], NOW)
    log.append([uid, date, amt, '%s/%s' % (cc, cs), '%s/%s' % (sc, ss), '应用建议分类(含ID)'])
    n_set += 1

if BOOK and not os.path.exists(BAK):
    shutil.copy2(BOOK, BAK)
    print('备份 -> %s' % BAK)
fastbook.save_xlsx(BOOK, {S2: etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)})
print('写回 %d 条 (id缺失跳过 %d)' % (n_set, miss))

with open(os.path.join(LIST, '建议_分类修正_复核.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['source_uid', '日期', '金额', '现分类', '现子分类', '建议分类', '建议子分类', '复核结论', '复核理由'])
    for a in apply_list:
        cw.writerow([a[0], a[1], a[2], a[3], a[4], a[5], a[6], '采纳-应用', '语义复核通过'])
    for s in skip_list:
        cw.writerow([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8]])
with open(os.path.join(LIST, '改动日志_分类修正.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerow(['source_uid', '日期', '金额', '字段', '旧值', '新值', '说明'])
    for l in log:
        cw.writerow([l[0], l[1], l[2], '分类/子分类+ID', l[3], l[4], l[5]])
print('复核清单 + 改动日志 已写。应用 %d / 跳过 %d' % (len(apply_list), len(skip_list)))
