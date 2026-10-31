# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, '工具')
import fastbook

PATH = r'数据\_t_norm.xlsx'
recs = fastbook.read_sheet(PATH, 'Records')  # 全读
h = [('' if x is None else str(x)) for x in recs[0]]
I = {c: h.index(c) for c in h if c}
print('header len:', len(h), 'account_id idx:', I.get('account_id'), '账户 idx:', I.get('账户'), 'uid idx:', I.get('source_uid'))
for r in recs[1:]:
    if len(r) > I['source_uid'] and r[I['source_uid']] == '950840086398763009___defaultOwner__':
        print('len(r)=', len(r))
        print('uid=', r[I['source_uid']])
        print('账户=', r[I['账户']])
        print('account_id=', repr(r[I['account_id']]) if len(r) > I['account_id'] else 'OUT-OF-RANGE')
        break
