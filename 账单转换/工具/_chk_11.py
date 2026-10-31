# -*- coding: utf-8 -*-
import sys, re, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
PATH = r'数据\_t_all.xlsx'

def colnum(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n - 1

z = zipfile.ZipFile(PATH)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd = root.find('{%s}sheetData' % NS)
def cval(c):
    if c is None:
        return ''
    t = c.get('t')
    if t == 'inlineStr':
        v = c.find('{%s}is' % NS)
        return ''.join(x.text or '' for x in v.iter('{%s}t' % NS)) if v is not None else ''
    v = c.find('{%s}v' % NS)
    return v.text if v is not None else ''
def cells(r):
    d = {}
    for c in r.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m:
            d[colnum(m.group(1))] = c
    return d

# header
hdr = None
for r in sd.findall('{%s}row' % NS):
    cs = cells(r)
    if 'source_uid' in [cval(c) for c in cs.values()]:
        hdr = {cval(c): colnum(re.match(r'([A-Z]+)', c.get('r') or 'A').group(1)) for c in cs.values()}
        break
C_cat=hdr['分类']; C_sub=hdr['子分类']; C_uid=hdr['source_uid']; C_cid=hdr['category_id']; C_sid=hdr['subcategory_id']

sys.path.insert(0,'工具')
import fastbook
cats=fastbook.read_sheet(PATH,'Categories'); ch=[('' if x is None else str(x)) for x in cats[0]]; I={c:ch.index(c) for c in ch if c}
CAT_ID={str(r[I['name']]):1 for r in cats[1:] if r[I['name']]}
subs=fastbook.read_sheet(PATH,'Subcategories'); sh=[('' if x is None else str(x)) for x in subs[0]]; J={c:sh.index(c) for c in sh if c}
SUB={}
for r in subs[1:]:
    cn,rn=r[J['category_name']],r[J['name']]
    if cn and rn: SUB.setdefault((str(cn),str(rn)),1)

cnt=0
for r in sd.findall('{%s}row' % NS):
    cs=cells(r)
    uid=cval(cs.get(C_uid))
    if not uid or uid=='source_uid': continue
    cn=cval(cs.get(C_cat)); sn=cval(cs.get(C_sub)); cid=cval(cs.get(C_cid)); sid=cval(cs.get(C_sid))
    if cn and not cid:
        cnt+=1
        print('cat_no_id uid=%s 分类=%r 子分类=%r 分类在CAT_ID? %s' % (uid[:14], cn, sn, cn in CAT_ID))
    if sn and not sid:
        print('   (sub_no_id 同记录) 子分类=%r (分类,子分类)在SUB? %s' % (sn, (cn,sn) in SUB))
print('共', cnt)
