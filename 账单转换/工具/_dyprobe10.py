# -*- coding: utf-8 -*-
import zipfile, re, sys, html
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
z = zipfile.ZipFile('数据/账本.xlsx')
s7 = z.read('xl/worksheets/sheet7.xml').decode('utf-8')
sd = re.search(r'<sheetData>(.*)</sheetData>', s7, re.S).group(1)
rows = re.findall(r'<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', sd, re.S)
out = []
# 找 name=建设银行(信用卡) 与 name=支付宝(钱包) 的行
for rid, body in rows:
    if '&#24314;&#35774;&#38134;&#34892;' in body and '<v>0</v>' in body.split('</c>')[4]:  # 建行 account_type=0
        out.append('=== 建行模板 (r=%s) ===' % rid)
        out.append(body)
        break
for rid, body in rows:
    if '&#25903;&#23567;&#38134;&#34892;' in body:  # 招商银行 is account_type 0 too; skip
        continue
    if '&#25903;&#23567;&#38134;&#34892;' not in body and '支付宝' in html.unescape(body):  # 支付宝 wallet
        out.append('=== 支付宝模板 (r=%s) ===' % rid)
        out.append(body)
        break
open('清单/_dy_img/_acctpl.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out[:40]))
