import re

def dianrongRutiqu(text):
    """
    提取电容值（原始提取）
    """
    match = re.search(r'\d+\.?\d*\s*[pnuµum]F?', text, re.IGNORECASE)
    if match:
        result = match.group()
    else:
        match = re.search(r'\d{1,3}', text)
        if match:
            result = match.group()
        else:
            result = text
    return result


def pf_to_daima(pf_value):
    """
    将pF值转换为电容数字表示法（如100nF=100000pF→104）
    """
    if pf_value < 1000:
        return None  # 不足1nF，不能用数字法
    
    # 转换为科学计数法形式
    # 例如：100000pF = 10 * 10^4 → 104
    # 10000pF = 10 * 10^3 → 103
    # 1000pF = 10 * 10^2 → 102 或 1 * 10^3 → 102
    
    # 找到合适的指数
    for power in range(1, 10):
        base = pf_value / (10 ** power)
        if 1 <= base < 100:
            # 取前两位有效数字
            if base == int(base):
                return f"{int(base)}{power}"
            else:
                # 处理小数情况，如4.7uF=4700000pF → 475
                base_int = int(round(base))
                return f"{base_int}{power}"
    
    return None


def biaozhunhua_dianrong(text):
    """
    电容值标准化（修正版）
    规则：
    - 102及以上（≥1000pF）→ 转换为数字表示法（如104, 103, 102）
    - 100pF及以下（≤100pF）→ 保留pF单位
    """
    value = dianrongRutiqu(text)
    
    # 解析已有单位的情况
    match = re.match(r'(\d+\.?\d*)\s*([pnuµum])F?', value, re.IGNORECASE)
    if match:
        num = float(match.group(1))
        unit = match.group(2).lower()
        
        # 统一转换为pF
        unit_to_pf = {
            'p': 1,
            'n': 1000,
            'u': 1000000,
            'µ': 1000000,
            'm': 1000000000
        }
        pf_value = num * unit_to_pf.get(unit, 1)
        
        # 判断标准化方式
        if pf_value <= 100:  # 100pF及以下
            result = f"{int(pf_value)}pF" if pf_value == int(pf_value) else f"{pf_value}pF"
        else:  # >100pF，尝试转数字法
            daima = pf_to_daima(pf_value)
            if daima:
                result = daima
            else:
                # 转不了数字法的，保留nF单位
                nf_value = pf_value / 1000
                result = f"{int(nf_value)}nF" if nf_value == int(nf_value) else f"{nf_value:.2f}nF"
                result = result.rstrip('0').rstrip('.').replace('.00', '')
        
        return result
    
    # 处理纯数字（已经是数字法）
    if re.match(r'^\d{1,3}$', value):
        num = int(value)
        if num >= 102:  # 已经是数字法，保持原样
            return value
        else:  # 101及以下，视为pF
            return f"{num}pF"
    
    return value


# ============ 测试示例 ============
test_cases = [
    "100nF",         # → 104
    "10nF",          # → 103
    "1nF",           # → 102
    "1000pF",        # → 102
    "100pF",         # → 100pF
    "22pF",          # → 22pF
    "0.1uF",         # → 104
    "4.7uF",         # → 475
    "1uF",           # → 105
    "10uF",          # → 106
    "104",           # → 104（已经是数字法）
    "101",           # → 101pF
    "100",           # → 100pF
    "220",           # → 220pF？不对，220是22pF
    "330nF",         # → 334
    "2.2nF",         # → 222
    "0.47uF",        # → 474
    "0.0000005F",         # → 474
]

print("电容提取与标准化测试（修正版）：")
print("-" * 60)
for text in test_cases:
    raw = dianrongRutiqu(text)
    std = biaozhunhua_dianrong(text)
    print(f"输入: '{text:12s}' → 提取: '{raw:8s}' → 标准化: '{std}'")