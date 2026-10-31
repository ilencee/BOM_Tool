# -*- coding: utf-8 -*-
"""补录微信账单中 <1元 的零头(丰巢寄存费等): 独立uid前缀避免与wxrec碰撞, 先核账本防重复."""
import os, sys, csv, zipfile, shutil, re
from datetime import datetime, timedelta
from lxml import etree

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS = os.path.join(BASE, '工具'); DATA = os.path.join(BASE, '数据'); LIST = os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
WXCSV = os.path.join(LIST, '核对_平台有账本无_微信.csv')
sys.path.insert(0, TOOLS)
from analyze_budget import pick_rule, R
import fastbook

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
C = {'账本':0,'分类':1,'子分类':2,'货币':3,'金额':4,'账户':5,'记录人':6,'日期':7,'时间':8,
     '标签':9,'备注':10,'收支':11,'source_uid':12,'record_type':13,'ledger_id':15,'ledger_name':16,
     'category_id':17,'subcategory_id':19,'account_id':22,'occurred_at_utc':28,'timezone':29,
     'original_currency':30,'original_amount':31,'system_currency':32,'system_amount':33,
     'account_amount':35,'ledger_amount':37,'note':38,'is_income':39,'has_been_debited':45,
     'status':46,'source_has_image':47,'created_at_utc':49,'modified_at_utc':50}
NCOL = 53
ACC_ID = {'招商银行':'927667971113877504___defaultOwner__','建设银行':'1055220970240868373___defaultOwner__',
          '蚂蚁花呗':'927668583914274816___defaultOwner__','支付宝':'585902493062397952___defaultOwner__',
          '微信钱包':'604682006843883520___defaultOwner__','现金':'702584528652206080___defaultOwner__'}
LEDGER_ID = '634178915107078144___defaultOwner__'
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')

def col_letter(i):
    s='';i+=1
    while i: i,r=divmod(i-1,26); s=chr(65+r)+s
    return s
def wx_dt(d,t):
    if not t: t='00:00'
    t2=t if len(t.split(':'))==3 else t+':00'
    dtu=datetime.strptime(d+' '+t2,'%Y-%m-%d %H:%M:%S'); dtl=dtu+timedelta(hours=8)
    return dtl.strftime('%Y-%m-%d'),dtl.strftime('%H:%M:%S')+'Z',dtu.strftime('%Y-%m-%dT%H:%M:%S.000Z')
def map_account(pay):
    if not pay: return '微信钱包',ACC_ID['微信钱包']
    base=pay.split('&')[0].strip()
    for k,n in [('零钱','微信钱包'),('微信','微信钱包'),('余额宝','支付宝'),('账户余额','支付宝'),
                ('花呗','蚂蚁花呗'),('招商银行','招商银行'),('建设银行','建设银行'),('工商银行','工商银行')]:
        if k in base: return n,ACC_ID.get(n)
    return '微信钱包',ACC_ID['微信钱包']
def amt(s):
    try: return round(float(str(s).strip()),2)
    except: return None
def dm(d):
    y,m,dd=map(int,str(d).split('-'));return datetime(y,m,dd).date()

_recs=fastbook.read_sheet(BOOK,'Records',keep_names=['日期','金额','备注','账户','source_uid'])
_hdr=[('' if x is None else str(x)) for x in _recs[0]]
UI=_hdr.index('source_uid');DI=_hdr.index('日期');AI=_hdr.index('金额');NI=_hdr.index('备注');ACI=_hdr.index('账户')
def _g(row,i): return row[i] if i<len(row) else None
led=[];uid2row={};rn=1
for row in _recs[1:]:
    rn+=1
    if row and _g(row,DI) is not None:
        u=str(_g(row,UI));uid2row[u]=rn
        led.append({'u':u,'d':str(_g(row,DI)),'a':amt(_g(row,AI)),'n':str(_g(row,NI) or ''),'acc':str(_g(row,ACI) or ''),'rn':rn})
_seen=set(uid2row)
cat_id,sub_id={},{}
for r in fastbook.read_sheet(BOOK,'Categories')[1:]:
    if r and _g(r,0): cat_id[_g(r,3)]=_g(r,0)
for r in fastbook.read_sheet(BOOK,'Subcategories')[1:]:
    if r and _g(r,0): sub_id[(_g(r,2),_g(r,3))]=_g(r,0)

wxmiss=list(csv.reader(open(WXCSV,encoding='utf-8-sig')))[1:]
to_add=[]
for w in wxmiss:
    wa=amt(w[3])
    if wa is None or wa>=1: continue         # 只处理<1元零头(本次仅丰巢0.5x2)
    # 防重复: 账本±3天同额若存在则跳过
    if [l for l in led if l['a']==wa and abs((dm(l['d'])-dm(w[0])).days)<=3]:
        print('跳过(账本已有同额近匹配):',w[0],wa,w[5],w[6][:20]); continue
    to_add.append(w)
print('待补录零头 %d 笔'%len(to_add))

z=zipfile.ZipFile(BOOK)
root=etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
sd=root.find('{%s}sheetData'%NS)
rows=sd.findall('{%s}row'%NS);max_rn=max(int(r.get('r')) for r in rows)
def cell_xml(parent,col,value,kind='s'):
    c=etree.SubElement(parent,'{%s}c'%NS);c.set('r','%s%d'%(col_letter(col),int(parent.get('r'))))
    if kind=='s': c.set('t','inlineStr');t=etree.SubElement(etree.SubElement(c,'{%s}is'%NS),'{%s}t'%NS);t.text=str(value)
    elif kind=='n': etree.SubElement(c,'{%s}v'%NS).text=str(value)
    elif kind=='b': c.set('t','b');etree.SubElement(c,'{%s}v'%NS).text='1' if value else '0'
row_by_rn={int(r.get('r')):r for r in rows}

added=0;log=[];seq=0
for w in to_add:
    wd,wt,wa=w[0],w[2],amt(w[3]);aio='支出';text=w[5]+' '+w[6]
    i=pick_rule(text,'',aio);ecat=esub=None
    if i is not None: _,ecat,esub,conf,why,skip,rio=R[i]
    if ecat is None: ecat,esub='其他杂项',None
    if '物流' in text or '菜鸟' in text: ecat,esub='工作办公','快递寄件'
    acc,accid=map_account(w[7]);note=(w[6] or w[5]).strip();ld,lt,lu=wx_dt(wd,wt)
    seq+=1;uid='wxfen%03d___defaultOwner__'%seq
    while uid in _seen:
        seq+=1;uid='wxfen%03d___defaultOwner__'%seq
    _seen.add(uid)
    row_el=etree.SubElement(sd,'{%s}row'%NS);row_el.set('r',str(max_rn+added+1))
    vals={C['账本']:('日常账本','s'),C['分类']:(ecat,'s'),C['子分类']:(esub,'s') if esub else None,
          C['货币']:('CNY','s'),C['金额']:('%g'%wa,'s'),C['账户']:(acc,'s') if acc else None,
          C['记录人']:('明天','s'),C['日期']:(ld,'s'),C['时间']:(lt,'s'),C['备注']:(note,'s'),
          C['收支']:(aio,'s'),C['source_uid']:(uid,'s'),C['record_type']:('expense','s'),
          C['ledger_id']:(LEDGER_ID,'s'),C['ledger_name']:('日常账本','s'),
          C['category_id']:(cat_id.get(ecat),'s'),C['subcategory_id']:(sub_id.get((ecat,esub)),'s') if esub else None,
          C['account_id']:(accid,'s') if accid else None,C['occurred_at_utc']:(lu,'s'),C['timezone']:('Asia/Shanghai','s'),
          C['original_currency']:('CNY','s'),C['original_amount']:(wa,'n'),C['system_currency']:('CNY','s'),
          C['system_amount']:(wa,'n'),C['account_amount']:(0,'n'),C['ledger_amount']:(0,'n'),
          C['note']:(note,'s'),C['is_income']:(False,'b'),C['has_been_debited']:(True,'b'),C['status']:(0,'n'),
          C['source_has_image']:(0,'n'),C['created_at_utc']:(NOW,'s'),C['modified_at_utc']:(NOW,'s')}
    for col in range(NCOL):
        v=vals.get(col)
        if v is None: continue
        val,kind=v
        if val is None or val=='': continue
        cell_xml(row_el,col,val,kind)
    added+=1;log.append(['补录零头',uid,ld,'新增','-','%s/%s %s元 %s'%(ecat,esub or '-',wa,note[:40])])
print('补录 %d 笔'%added)

new_max=max_rn+added
dim=root.find('{%s}dimension'%NS)
if dim is not None: dim.set('ref','A1:BA%d'%new_max)
root1=etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
for row in root1.find('{%s}sheetData'%NS).findall('{%s}row'%NS):
    cells=row.findall('{%s}c'%NS)
    for j,c in enumerate(cells):
        t=c.find('{%s}is/{%s}t'%(NS,NS));v=c.find('{%s}v'%NS)
        txt=(t.text if t is not None else None) or (v.text if v is not None else None)
        if txt=='records_count' and j+1<len(cells):
            nv=cells[j+1].find('{%s}v'%NS)
            if nv is not None: nv.text=str(len(uid2row)+added);print('_Manifest.records_count -> %s'%nv.text)

shutil.copy2(BOOK,os.path.join(DATA, '备份', '账本_20261016_微信零头补录前.xlsx'))
parts={'xl/worksheets/sheet1.xml':etree.tostring(root1,xml_declaration=True,encoding='UTF-8',standalone=True),
       'xl/worksheets/sheet2.xml':etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)}
tmp=BOOK+'.tmp'
with zipfile.ZipFile(tmp,'w') as zo:
    for item in z.infolist():
        data=parts.get(item.filename) or z.read(item.filename)
        zi=zipfile.ZipInfo(item.filename,date_time=item.date_time);zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED;zi.external_attr=item.external_attr
        zo.writestr(zi,data)
z.close();shutil.move(tmp,BOOK)
print('已写回:',BOOK)

with open(LIST+r'\改动日志_微信零头.csv','w',newline='',encoding='utf-8-sig') as f:
    cw=csv.writer(f);cw.writerow(['类型','source_uid','日期','字段','旧值','新值']);cw.writerows(log)
print('改动日志: %d 条'%len(log))
