# -*- coding: utf-8 -*-
import os, glob, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
d = r'工具\_cache'
n = 0
for f in glob.glob(os.path.join(d, '*.pkl')):
    os.remove(f)
    n += 1
print('cleared %d cache files' % n)
