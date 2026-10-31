# -*- coding: utf-8 -*-
import sys, glob, os
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
out = []
for p in sorted(glob.glob(os.path.join('回单', '支付宝', '*.csv'))):
    out.append('== ' + p)
    try:
        with open(p, encoding='gbk', newline='') as f:
            for j, ln in enumerate(f):
                if j < 3:
                    out.append(repr(ln[:140]))
    except Exception as e:
        out.append('ERR ' + str(e))
open('清单/_dy_img/_alihdr.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
