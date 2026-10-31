# -*- coding: utf-8 -*-
import zipfile, re, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
z = zipfile.ZipFile('数据/账本.xlsx')
s7 = z.read('xl/worksheets/sheet7.xml').decode('utf-8')
m = re.search(r'<dimension ref="([^"]+)"', s7)
print('sheet7 dimension:', m.group(1) if m else None)
sd = re.search(r'<sheetData>(.*)</sheetData>', s7, re.S).group(1)
rows = re.findall(r'<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', sd, re.S)
print('sheet7 data rows:', len(rows))
print('header row (r=1) cells:')
for c in re.findall(r'<c [^>]*r="([A-Z]+\d+)"[^>]*>(.*?)</c>', rows[0][1], re.S):
    print('  ', c[0], c[1][:60])
print('\none data row (r=2) first 8 cells:')
for c in re.findall(r'<c [^>]*r="([A-Z]+\d+)"[^>]*>(.*?)</c>', rows[1][1], re.S)[:8]:
    print('  ', c[0], c[1][:80])
# _Manifest: look for account count
man = z.read('xl/worksheets/sheet1.xml').decode('utf-8')
for kw in ('accounts_count', 'account_count', 'records_count'):
    for mm in re.finditer(r'<c[^>]*r="[A-Z]+\d+"[^>]*>(<is>.*?</is>|<v>.*?</v>)</c>', man, re.S):
        pass
# print all key-like cells in manifest
keys = re.findall(r'<c[^>]*r="[A-Z]+1"[^>]*>(.*?)</c>', man, re.S)
print('\n_Manifest col A (keys) sample:', [re.sub(r'<[^>]+>', '', k)[:30] for k in keys[:40]])
z.close()
