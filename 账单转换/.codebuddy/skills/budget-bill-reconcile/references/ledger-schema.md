# 账本 xlsx 结构（数据\账本.xlsx）

Budget app 导出的工作簿。**Records 表在 zip 里的物理路径是 `xl/worksheets/sheet2.xml`**，清单/元数据在 `xl/worksheets/sheet1.xml`。补录 = 改这两个 XML 后重打包整个 zip（其余部件原样复制，保留 `date_time`/`external_attr`/`compress_type`）。

## Records 列索引（0 基）

写入新记录时的关键列与取值：

| 列索引 | 列名 | 新记录取值 |
|---:|---|---|
| 0 | 账本 | `日常账本` |
| 1 | 分类 | 一级分类（如 `餐饮美食`） |
| 2 | 子分类 | 子分类或空 |
| 3 | 货币 | `CNY` |
| 4 | 金额 | 字符串，`'%g' % amount` |
| 5 | 账户 | 账户名（如 `微信钱包`/`招商银行`），无则空 |
| 6 | 记录人 | `明天` |
| 7 | 日期 | `YYYY-MM-DD`（本地） |
| 8 | 时间 | `HH:MM:SSZ`（**本地时间 + 字面 Z**，非真 UTC） |
| 9 | 标签 | 空 |
| 10 | 备注 | 商品说明或交易对方 |
| 11 | 收支 | `支出` / `收入` |
| 12 | source_uid | 新记录自造，**用新前缀避免撞号**（如 `recon%03d`/`wxfen%03d`/`alijms%03d`，后缀 `___defaultOwner__`） |
| 13 | record_type | `expense` / `income` |
| 15 | ledger_id | `634178915107078144___defaultOwner__` |
| 16 | ledger_name | `日常账本` |
| 17 | category_id | 由一级分类中文名查 `Categories` 表的 id |
| 19 | subcategory_id | 由 (一级,子分类) 查 `Subcategories` 表的 id |
| 22 | account_id | 账户 ID（见下表），无账户则空 |
| 28 | occurred_at_utc | 真 UTC：`本地时间 − 8h` 的 `...T%H:%M:%S.000Z` |
| 29 | timezone | `Asia/Shanghai` |
| 30 | original_currency | `CNY` |
| 31 | original_amount | 数值 |
| 32 | system_currency | `CNY` |
| 33 | system_amount | 数值 |
| 35 | account_amount | `0` |
| 37 | ledger_amount | `0` |
| 38 | note | 同备注 |
| 39 | is_income | bool |
| 45 | has_been_debited | `true` |
| 46 | status | `0` |
| 47 | source_has_image | `0` |
| 49 | created_at_utc | 当前 UTC |
| 50 | modified_at_utc | 当前 UTC |

共 `NCOL = 53` 列。未列出的列留空（不生成单元格）。

## App 账户 ID（account_id）

| 账户名 | account_id |
|---|---|
| 招商银行 | `927667971113877504___defaultOwner__` |
| 建设银行 | `1055220970240868373___defaultOwner__` |
| 蚂蚁花呗 | `927668583914274816___defaultOwner__` |
| 支付宝 | `585902493062397952___defaultOwner__` |
| 微信钱包 | `604682006843883520___defaultOwner__` |
| 现金 | `702584528652206080___defaultOwner__` |

付款方式 → 账户名 映射（`map_account`）：`花呗`→蚂蚁花呗、`余额宝`/`账户余额`→支付宝、`招商银行`/`建设银行`→同名；`工商银行/网商银行/农业银行/安徽农信/农村信用社` App 无此账户 → **只写账户名、account_id 留空**；微信零钱 → 微信钱包。

## 单元格 XML 写法

- 字符串列：`<c r="A12" t="inlineStr"><is><t>文本</t></is></c>`
- 数字列：`<c r="E12"><v>12.5</v></c>`
- 布尔列：`<c r="AN12" t="b"><v>1</v></c>`

### 追加新行（补录）
- `row_el = etree.SubElement(sheetData, '{ns}row'); row_el.set('r', str(max_rn + seq))`
- 逐个 `cell_xml(row_el, col, val, kind)`。**只在末尾追加**，现有行号不动。
- 结尾更新 `dimension ref="A1:BA<new_max>"`。

### 改现有行（校正/改标）
- `row_by_rn[int(r.get('r'))]` 定位行；`set_existing(row_el, col, value, kind)` 改单元格（不存在则按列序插入），并更新 `modified_at_utc`。

### ⚠ 改分类/账户必须三列同步（2026-10-16 踩坑）
每条记录的名称是**冗余存储**的：只改文本列会造成「文本 vs id vs name」不一致，App 侧仍按 id/name 显示旧值。
| 改什么 | 必须同时写的列 |
|---|---|
| 一级分类 | `分类`(1) + `category_id`(17) + `category_name`(18) |
| 子分类 | `子分类`(2) + `subcategory_id`(19) + `subcategory_name`(20) |
| 账户 | `账户`(5) + `account_id`(22) + `account_name`(23) |

历史遗留：更早的「分类更正」只重写了文本列，留下 **11 笔 id 不符 + 3 笔子分类 id 不符**，另有 **106+91 处 name 为空**；已由 `apply_audit.py` 的「名称/ID 归一」环节以**文本列为准**回填。改动前先跑 `verify_book.py` 自查一致性。

### 同步 `_Manifest.records_count`
在 `sheet1.xml` 里找到文本为 `records_count` 的单元格，紧邻的下一个单元格 `<v>` 改为 `len(uid2row) + added`。

## 重打包

```python
z = zipfile.ZipFile(BOOK)
parts = {'xl/worksheets/sheet1.xml': tostring(root1), 'xl/worksheets/sheet2.xml': tostring(root)}
with zipfile.ZipFile(BOOK+'.tmp', 'w', zipfile.ZIP_DEFLATED) as zo:
    for item in z.infolist():
        data = parts.get(item.filename) or z.read(item.filename)
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = item.compress_type
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
shutil.move(BOOK+'.tmp', BOOK)
```

`etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)` 保持原声明。

## 分类 ID 反查

- `Categories` 表：用第 4 列（中文一级分类名）查第 1 列的 id。
- `Subcategories` 表：用 (第 3 列一级分类, 第 4 列子分类) 查第 1 列 id。
