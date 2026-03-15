import pandas as pd
from collections import defaultdict
from Platform.standardization import convert_type 


class Rule:
    def __init__(self, rule_type, value, policy, line_no=None):
        self.type = rule_type.strip()  # 确保大写
        self.value = value.strip()             # 确保没空格
        self.policy = policy.strip()
        self.line_no = line_no

    def __repr__(self):
        # 定义它打印出来长什么样
        return f"{self.type},{self.value},{self.policy}"




# 读取Excel
from pathlib import Path
# 读取Excel
BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "Source_Rules" / "rules.xlsx"
if not EXCEL_PATH.exists():
    print(f"文件 {EXCEL_PATH} 不存在，请检查路径是否正确。")
    exit(1)
df = pd.read_excel(EXCEL_PATH)

target_platform = "QX"


def process_rules(df, target_platform):
    results = []
    # 注意遍历的缩进
    for index, row in df.iterrows():
        try:
            cn_name = row["类型"]
            val = row["内容"]
            plc = row["策略组"]
            
            rule_type = convert_type(cn_name, target_platform)
            rule_obj = Rule(rule_type, val, plc, line_no=index+2)
            
            print(f"行 {rule_obj.line_no}: {rule_obj}")
            results.append(rule_obj)
            
        except Exception as e:
            print(f"第 {index+2} 行转换出错: {e}")
            
    # return 必须在 for 循环结束后，且在 def 内部
    return results 


# 调用函数
all_rules = process_rules(df, "QX")
# 转换完成后去重
unique_rules = list(set(all_rules))

print(unique_rules)