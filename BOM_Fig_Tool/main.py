import openpyxl
from openpyxl.utils import column_index_from_string
import os
import shutil

# ==================== 全局配置区域 ====================
# 请在这里修改以下参数：

EXCEL_PATH = r"C:\Users\86249\Desktop\小天鹅3D位移模块BOM-E1.0.xlsx"  # Excel文件路径
SOURCE_COLUMN = "G"          # 要处理的列（如：A, B, C...）
START_ROW = 6                # 开始处理的行号
END_ROW = 100                # 结束处理的行号
TARGET_COLUMN = "W"          # 输出结果的列（如：B, C, D...）

# 高级选项：
REPLACE_CHAR = " "           # 替换成的字符（默认空格）
BACKUP_ORIGINAL = True       # 是否备份原文件

# ======================================================

def validate_config():
    """验证配置是否合法"""
    errors = []

    if not os.path.exists(EXCEL_PATH):
        errors.append(f"文件不存在: {EXCEL_PATH}")

    if not EXCEL_PATH.endswith(('.xlsx', '.xlsm', '.xltx', '.xltm')):
        errors.append("文件必须是 .xlsx 或 .xlsm 格式")

    try:
        column_index_from_string(SOURCE_COLUMN)
    except:
        errors.append(f"源列名无效: {SOURCE_COLUMN}")

    try:
        column_index_from_string(TARGET_COLUMN)
    except:
        errors.append(f"目标列名无效: {TARGET_COLUMN}")

    if START_ROW < 1:
        errors.append("开始行号必须 >= 1")

    if END_ROW < START_ROW:
        errors.append("结束行号必须 >= 开始行号")

    if errors:
        print("配置错误：")
        for err in errors:
            print(f"  ❌ {err}")
        return False
    return True

def process_excel():
    """
    处理Excel文件：将指定列的中文逗号替换为空格，输出到目标列
    """
    # 先验证配置
    if not validate_config():
        return

    try:
        # 1. 打开Excel文件
        print(f"📂 正在打开文件: {EXCEL_PATH}")
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb.active
        print(f"📋 当前工作表: {ws.title}")

        # 2. 获取列索引
        source_col_idx = column_index_from_string(SOURCE_COLUMN)
        target_col_idx = column_index_from_string(TARGET_COLUMN)

        print(f"""
┌─────────────────────────────────────────┐
│           处理配置确认                   │
├─────────────────────────────────────────┤
│ 源列:      列 {SOURCE_COLUMN:<3} (第 {source_col_idx} 列)       │
│ 目标列:    列 {TARGET_COLUMN:<3} (第 {target_col_idx} 列)       │
│ 行范围:    第 {START_ROW} 行 到 第 {END_ROW} 行            │
│ 替换:      中文逗号 -> "{REPLACE_CHAR}"                  │
└─────────────────────────────────────────┘
        """)

        # 3. 处理数据
        processed_count = 0
        replaced_count = 0

        print("🔄 开始处理数据...")
        print("-" * 60)

        for row in range(START_ROW, END_ROW + 1):
            source_cell = ws.cell(row=row, column=source_col_idx)
            source_value = source_cell.value

            # 跳过空单元格
            if source_value is None or str(source_value).strip() == "":
                continue

            text = str(source_value)

            # 替换中文逗号（同时处理英文逗号）
            processed_text = text.replace('，', REPLACE_CHAR).replace(',', REPLACE_CHAR)

            # 检查是否真的替换了内容
            if processed_text != text:
                replaced_count += 1

            # 写入目标列（同行对应）
            target_cell = ws.cell(row=row, column=target_col_idx)
            target_cell.value = processed_text

            # 显示进度（每10行显示一次，以及前3后3）
            total_rows = END_ROW - START_ROW + 1
            if (row - START_ROW) % 10 == 0 or row <= START_ROW + 2 or row >= END_ROW - 2:
                display_text = text[:25] + "..." if len(text) > 25 else text
                print(f"行 {row:4d}: {display_text}")
            elif (row - START_ROW) == 3:
                print("       ...")

            processed_count += 1

        print("-" * 60)
        print(f"✅ 处理完成！")
        print(f"   处理单元格数: {processed_count}")
        print(f"   发生替换的数: {replaced_count}")

        # 4. 保存文件
        if BACKUP_ORIGINAL:
            # 备份原文件
            backup_path = EXCEL_PATH.replace('.xlsx', '_backup.xlsx')
            shutil.copy2(EXCEL_PATH, backup_path)
            print(f"💾 原文件已备份至: {backup_path}")

        # 保存结果
        save_path = EXCEL_PATH.replace('.xlsx', '_processed.xlsx')
        wb.save(save_path)
        print(f"💾 结果已保存至: {save_path}")
        print("\n🎉 全部完成！")

    except PermissionError:
        print("❌ 错误：文件被占用，请关闭Excel后重试")
    except Exception as e:
        print(f"❌ 处理过程中出现错误: {e}")

# 运行程序
if __name__ == "__main__":
    process_excel()