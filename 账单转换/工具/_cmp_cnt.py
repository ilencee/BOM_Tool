# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
sys.path.insert(0, '工具')
import fastbook
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
PATH = r'数据\_t_all.xlsx'

def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n - 1

# direct xml
z = zipfile.ZipFile(PATH)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
def cval(c):
    if c is None: return ''
    t = c.get('t')
    if t == 'inlineStr':
        v = c.find('{%s}is' % NS)
        return ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
    v = c.find('{%s}v' % NS)
    return v.text if v is not None else ''
dx = {}
for r in sd.findall('{%s}row' % NS):
    cs = {}
    for c in r.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m: cs[colnum(m.group(1))] = c
    u = cval(cs.get(12))
    if u and u != 'source_uid':
        dx[u] = (cval(cs.get(1)), cval(cs.get(17)), cval(cs.get(2)), cval(cs.get(19)))

# fastbook
recs = fastbook.read_sheet(PATH, 'Records')
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
g = lambda r, c: (str(r[I[c]]) if c in I and I[c] < len(r) and r[I[c]] is not None else '')
fb_cat_no_id = []
for r in recs[1:]:
    u = g(r, 'source_uid')
    if not u or u == 'source_uid': continue
    cn, cid = g(r, '分类'), g(r, 'category_id')
    if cn and not cid:
        fb_cat_no_id.append(u)

dx_cat_no_id = [u for u,(cn,cid,sn,sid) in dx.items() if cn and not cid]
print('fastbook cat_no_id:', len(fb_cat_no_id))
print('directXML cat_no_id:', len(dx_cat_no_id))
print('directXML 列表:', dx_cat_no_id)
print('fastbook 多出的(仅fb):', [u for u in fb_cat_no_id if u not in dx_cat_no_id])
# 看一个 fastbook 多出的记录, 直接 XML 里它的 cid 到底有没有
for u in [x for x in fb_cat_no_id if x not in dx_cat_no_id][:5]:
    print('  %s dx(分类,cid)=%r' % (u[:14], dx.get(u, 'MISSING')))
