# -*- coding: utf-8 -*-
"""
账本_历史_原始导出_2792条.xlsx 全量分类校对器（一级 + 末级子分类）
用法: python analyze_budget.py [xlsx路径] [输出目录]
产出:
  建议_分类修正.csv    一级/子分类修正(高置信)
  建议_子分类补全.csv    子分类缺失补全(高置信)
  建议_越界子分类.csv  子分类挂在错误一级分类下
  待办_疑似重复.csv    同日同额同备注
架构: 流式读取 -> 单遍分析(母正则筛选+优先级回查+记忆缓存) -> CSV 落盘
"""
import sys, os, csv, re, time
from collections import Counter, defaultdict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

# ============ 规则表 ============
# (正则, 一级分类, 子分类, 置信度, 依据[, 跳过分类集合, 限定收支])
# 顺序即优先级(越靠前越优先); 母正则只做筛选, 命中后回查更高优先级规则
R = []
def rule(p, cat, sub, conf, why, skip=(), io=None):
    R.append((p, cat, sub, conf, why, set(skip), io))

# ---------- 高优先级修正区(商户/易误伤词, 必须压在泛规则之前) ----------
rule(r'刘荣', '餐饮美食', '饮料', 'high', '刘荣=饮料摊(用户确认)')
rule(r'洗衣服|洗衣店|洗衣服务|干洗|擦鞋|缝补|织补', '其他杂项', '零星支出', 'mid', '生活服务')
rule(r'削皮刀|刮皮器|刨刀|水果刀|削苹果|削皮器', '日常购物', '居家日用', 'mid', '厨房刀具')
rule(r'破壁机|榨汁机|料理机|豆浆机', '日常购物', '居家日用', 'mid', '厨房电器')
rule(r'美工刀|裁纸刀|开箱刀|快递刀|拆快递', '日常购物', '居家日用', 'mid', '刀具')
rule(r'饭盒|餐盒|保鲜盒|碗筷|锅具|锅盖|菜板|砧板|盆子|水桶', '日常购物', '居家日用', 'mid', '厨具餐具')
rule(r'话费|手机充值|充值卡|中国电信|中国移动|中国联通', '固定支出', '话费', 'high', '话费')
rule(r'iCloud|icloud', '固定支出', 'icloud', 'high', '苹果订阅')
rule(r'医保|养老.{0,4}保险|医疗保险|社保', '医疗教育', '医疗保险', 'high', '医保养老缴费',
     skip=('固定支出', '居家', '工资', '奖金', '报销'))
rule(r'手机|平板|笔记本电脑|台式机', '日常购物', '电子数码', 'mid', '数码整机')

# ---------- 餐饮美食 ----------
rule(r'夜宵|宵夜|深夜食堂', '餐饮美食', '夜宵', 'mid', '夜宵')
rule(r'奶茶|茶饮|沪上阿姨|古茗|茶百道|瑞幸|星巴克|蜜雪|饮料|果汁|脉动|柠檬水|可乐|营养快线|矿泉水|汽水|王老吉|苏打水|咖啡', '餐饮美食', '饮料', 'mid', '饮品')
rule(r'零食|瓜子|干货|糖果|巧克力|薯片|辣条|好想来|零食乐园|糕点|饼干|面包', '餐饮美食', '零食', 'mid', '零食')
rule(r'水果|西瓜|香蕉|橘子|橙子|葡萄|草莓|果切|果盘|桃子|梨|水果捞', '餐饮美食', '水果', 'mid', '水果')
rule(r'买菜|生鲜|乐辰|盒马|果蔬|包菜|菜市场|海鲜|美团买菜|永辉|土鸡|土鸡蛋', '餐饮美食', '生鲜买菜', 'mid', '生鲜')
rule(r'外卖|拉面|黄焖鸡|火锅|烧烤|炸串|煎饼|包子|早餐店|早点|餐饮部|食堂|吃饭|米饭|炒饭|蛋炒饭|盖浇饭|拌饭|猪脚饭|煲仔饭|焗饭|饭团|稀饭|面馆|粥|炒粉|米粉|面粉|粉条|粉丝|酸辣粉|馄饨|砂锅|米线|酸菜|沙县|兰州|麻辣|香锅|披萨|寿司|自助|宴|手抓饼|杂粮|盖浇|炒面|快餐|便当|小吃|烤鱼|烤肉|炸鸡|汉堡|鸡肉|牛肉面|凉皮|年糕|水饺|饺子|锅贴|烧饼|油条|豆浆|豆腐脑|胡辣汤|淮南牛肉汤', '餐饮美食', '三餐', 'mid', '三餐商户')

# ---------- 出行交通 ----------
rule(r'加油|中石化|中国石化|石化钱包|乙醇汽油|汽油|柴油|充电桩', '出行交通', '油费', 'mid', '能源补给')
rule(r'车险|交强险|车辆保险|太平洋财产保险|年检|车检', '出行交通', '车检车险', 'mid', '车险车检')
rule(r'补胎|轮胎|保养|汽修|钣金|喷漆|4S店|四轮定位', '出行交通', '维修保养', 'mid', '车辆维修')
rule(r'违章|罚款|罚单|违停|滞纳金', '出行交通', '汽车罚款', 'mid', '交通违章')
rule(r'过路|高速公路|ETC|通行费', '出行交通', '过路费', 'mid', '过路费')
rule(r'停车|车位|停车场|临停', '出行交通', '停车费', 'mid', '停车')
rule(r'公交|地铁|合肥通|淮南交通|哈罗|哈啰|青桔|单车|电单车|火车票|高铁|动车|机票|飞机|机场|航空|滴滴|打车|出租|客运|汽车票', '出行交通', '公共交通', 'mid', '公共交通')

# ---------- 日常购物 ----------
rule(r'牙刷|牙膏|漱口|沐浴露|洗发|护发|洗面奶|面膜|护肤|剃须|护理|化妆品|口红|防晒|洗手液|香皂|电动牙刷|口罩|花露水|风油精', '日常购物', '个人护理', 'mid', '个人护理')
rule(r'纸巾|抽纸|卷纸|卫生纸|垃圾袋|日用百货|日杂|百货|收纳|置物架|毛巾|雨伞|水杯|杯子|枕套|枕头|枕芯|床单|被套|蚊香|驱蚊|清洁|漂白|洗洁精|厨具|不粘锅|电压力锅|电炖锅|衣架|挂钩|剪刀|美工刀|刀架|镊子|夹子|刷子|卡尺|螺丝|保温杯|暖宝宝|热水袋|吹风机|风扇|电子秤|闹钟|水壶|门把手|油烟机|扫把|拖把|抹布|洗衣液|洗衣粉|柔顺剂|洗碗|保鲜膜|密封袋|灯泡|灯芯|吸顶灯|插排|插线板', '日常购物', '居家日用', 'mid', '居家日用')
rule(r'蓝牙|耳机|耳塞|数据线|充电器|充电宝|充电头|内存卡|存储卡|读卡器|U盘|硬盘|鼠标|键盘|显卡|CPU|cpu|主板|散热器|电源|机箱|内存条|手机壳|保护套|保护壳|钢化膜|手机膜|typec|TypeC|usb|USB|HDMI|hdmi|DP\.?线|网线|示波器|打印机|记录仪|电脑|音响|音箱|摄像头|麦克风|投影仪|显示器|屏幕|路由器|光猫|交换机|NAS|显卡支架|激活码|显卡坞|扩展坞|转接头|接线|电阻|元器件|SD卡|TF卡', '日常购物', '电子数码', 'mid', '电子数码')
rule(r'袜子|衬衫|衣服|服饰|裤子|短裤|冰丝裤|速干裤|外套|T恤|羽绒|内衣|内裤|皮鞋|运动鞋|靴|帽子|围巾|手套|皮带|睡衣|班尼路|猫人|优衣库|南极人|耳钉|黄金|饰品|项链|手链', '日常购物', '服饰鞋包', 'mid', '服饰鞋包')

# ---------- 娱乐休闲 ----------
rule(r'App ?Store|apple ?music|苹果id|礼品卡|giftcard', '娱乐休闲', '软件订阅', 'mid', '苹果商店')
rule(r'ChatGPT|GPT|Claude|midjourney|Copilot|大模型|AI绘画', '工作办公', 'AI', 'mid', 'AI服务')
rule(r'steam|Steam|文明6|黑神话|哈迪斯|欧卡|地平线|起点|王者|荣耀|吃鸡|LOL|原神|氪金|抽卡|抖币|元宝|游戏|桌游|剧本杀|密室|台球|游戏机|弹珠|软弹枪|玻璃球', '娱乐休闲', '游戏娱乐', 'mid', '游戏')
rule(r'旅游|旅行|度假|团费|景点|门票|携程|飞猪|去哪儿|酒店|民宿|住宿|宾馆', '娱乐休闲', '旅游度假', 'mid', '旅游住宿')
rule(r'电影|观影|影院|爱奇艺|腾讯视频|优酷|芒果TV|哔哩哔哩|B站|大会员|追剧|KTV|唱歌|棋牌|扑克|麻将|演唱会|演出', '娱乐休闲', '休闲观影', 'mid', '影音娱乐')
rule(r'会员|订阅|vip|VIP|网盘|百度网盘|emby|infuse|fileball|加速器|梯子|quicker|网飞|Netflix|Spotify|音乐会员|视频会员|阅读会员|SenPlayer', '娱乐休闲', '软件订阅', 'mid', '订阅会员')

# ---------- 医疗教育 ----------
rule(r'挂号|门诊|诊所|医院|急诊|看病|口腔|牙科|体检|化验|B超|CT|核磁', '医疗教育', '挂号门诊', 'mid', '就医')
rule(r'感冒灵|胃泰|消食|药房|药膏|创可贴|冲剂|颗粒|栓剂|洗剂|壬二酸|眼药水|棉签|体温计|血压计|血糖仪|药品|买药|药店', '医疗教育', '日常用药', 'mid', '药品')
rule(r'考试|CET|NCRE|学杂费|培训|报名费|学费|网课|课程|辅导', '医疗教育', '培训考试', 'mid', '教育培训')
rule(r'教辅|教材|试卷|练习册|图书|书本|读物', '医疗教育', '教辅书籍', 'mid', '书籍')

# ---------- 住房物业 ----------
rule(r'水费|水卡|水务', '住房物业', '水费', 'high', '水费')
rule(r'电费|国家电网|南方电网', '住房物业', '电费', 'high', '电费')
rule(r'燃气|煤气|天然气', '住房物业', '燃气费', 'high', '燃气')
rule(r'宽带|网费|WiFi|wifi|光纤', '住房物业', '宽带网络', 'mid', '宽带')
rule(r'物业费|物业管理|小区物业', '住房物业', '物业费', 'mid', '物业')
rule(r'漏水|疏通|换锁|修门|修补|房屋维修|墙面|防水', '住房物业', '房屋维修', 'mid', '房屋维修')
rule(r'房租|租金|房贷|房款|月供|中介费', '住房物业', '房租房贷', 'mid', '房租房贷')

# ---------- 固定支出 ----------
rule(r'理发|剪头发|剪发|烫染|染发|美发', '固定支出', '理发', 'mid', '理发美发')
rule(r'养老保险|养老金', '固定支出', '养老保险', 'mid', '养老保险')
rule(r'医保|医疗保险|社保', '固定支出', '医疗保险', 'mid', '医保')

# ---------- 人情往来 ----------
rule(r'人情|礼金|上坟|随礼|份子钱|祭祖|扫墓|纸钱|香烛', '人情往来', '人情送礼', 'mid', '人情礼金')
rule(r'聚会|请客|请饭|聚餐|宴请|饭局|酒席', '人情往来', '聚会请客', 'mid', '聚会请客')
rule(r'红包|压岁钱', '人情往来', '红包礼金', 'mid', '红包', skip=('红包',))
rule(r'职场|同事|领导|客户|商务宴请|团建', '人情往来', '职场社交', 'mid', '职场社交')

# ---------- 工作办公 ----------
rule(r'菜鸟|快件|寄件|快递|近邻宝|丰巢|驿站|物流', '工作办公', '快递寄件', 'high', '快递')
rule(r'出差|差旅|商务舱|商务座|差旅费', '工作办公', '商务出行', 'mid', '商务出行')
rule(r'办公文具|文具|铅笔|红笔|中性笔|记号笔|打印|复印|A4纸|订书机|订书针|计算器|文件夹|档案袋|白板|白板笔|便签|碎纸机|考勤机|办公耗材', '工作办公', '办公文具', 'mid', '办公文具')
rule(r'版面费|论文费|审稿费|发表费', '工作办公', '', 'mid', '出版相关')

# ---------- 其他杂项 ----------
rule(r'意外|丢失|遗失|摔坏|摔碎|赔|被盗|被偷|损耗', '其他杂项', '意外损耗', 'mid', '意外损耗')
rule(r'企鹅共享|猛犸|充电服务|共享充电宝|抖音月付|月付', '其他杂项', '零星支出', 'mid', '零星服务')

# ---------- 居家(旧分类, 子分类映射) ----------
rule(r'水电燃气|水卡|电费|水费|燃气', '居家', '水电燃气', 'mid', '水电燃气(旧)')
rule(r'美容美发|理发|烫染|美发|美容', '居家', '美容美发', 'mid', '美容美发(旧)')
rule(r'房租|租金|酒店|住宿|宾馆|民宿', '居家', '住宿房租', 'mid', '住宿(旧)')
rule(r'房贷|房款|月供', '居家', '房款房贷', 'mid', '房贷(旧)')
rule(r'物业', '居家', '物业', 'mid', '物业(旧)')
rule(r'家政|保洁|打扫|保姆|月嫂', '居家', '家政服务', 'mid', '家政(旧)')
rule(r'建材|材料|装修|地板|瓷砖|涂料|水泥|沙石', '居家', '材料建材', 'mid', '建材(旧)')

# ---------- 收入类(限定 io=收入, 避免误报支出记录) ----------
rule(r'微信红包', '红包', '微信', 'mid', '微信红包', io='收入')
rule(r'支付宝红包', '红包', '支付宝', 'mid', '支付宝红包', io='收入')
rule(r'生日', '红包', '生日', 'mid', '生日红包', io='收入')
rule(r'结婚|婚礼|婚宴|喜酒', '红包', '结婚', 'mid', '结婚红包', io='收入')
rule(r'宝宝|满月|百日|周岁', '红包', '宝宝', 'mid', '宝宝红包', io='收入')
rule(r'纪念日|情人节|七夕', '红包', '纪念日', 'mid', '纪念日红包', io='收入')
rule(r'年终|年终奖', '奖金', '年终', 'mid', '年终奖', io='收入')
rule(r'绩效', '奖金', '绩效', 'mid', '绩效奖', io='收入')
rule(r'提成', '奖金', '提成', 'mid', '提成', io='收入')
rule(r'奖学金', '奖金', '奖学金', 'mid', '奖学金', io='收入')
rule(r'加班费|加班工资', '奖金', '加班费', 'mid', '加班费', io='收入')
rule(r'过节费|过节|节日补贴', '奖金', '过节费', 'mid', '过节费', io='收入')
rule(r'工资|薪资|月薪|代发|薪水', '工资', '月工资', 'mid', '工资', io='收入')
rule(r'补贴|津贴|补助', '工资', '补贴', 'mid', '补贴', io='收入')
rule(r'差旅报销|出差报销', '报销', '出差', 'mid', '差旅报销', io='收入')
rule(r'医疗报销|医保报销|药费报销', '报销', '医疗', 'mid', '医疗报销', io='收入')
rule(r'餐费报销|饭补报销', '报销', '餐费', 'mid', '餐费报销', io='收入')
rule(r'交通报销|车费报销|打车报销', '报销', '交通费', 'mid', '交通报销', io='收入')
rule(r'家教', '兼职', '家教', 'mid', '家教', io='收入')
rule(r'代课', '兼职', '代课', 'mid', '代课', io='收入')
rule(r'代理', '兼职', '代理', 'mid', '代理', io='收入')
rule(r'代购', '兼职', '代购', 'mid', '代购', io='收入')
rule(r'顺风车', '兼职', '顺风车', 'mid', '顺风车', io='收入')
rule(r'传单', '兼职', '传单', 'mid', '传单', io='收入')
rule(r'兼职|外快', '工资', '兼职', 'mid', '兼职收入', io='收入')
rule(r'基金|定投', '投资', '基金', 'mid', '基金', io='收入')
rule(r'股票|炒股|A股', '投资', '股票', 'mid', '股票', io='收入')
rule(r'p2p|P2P|借贷|出借', '投资', 'p2p', 'mid', 'p2p', io='收入')
rule(r'余额宝|零钱通', '投资', '余额宝', 'mid', '余额宝', io='收入')
rule(r'理财|结构性存款|大额存单', '投资', '理财产品', 'mid', '理财', io='收入')
rule(r'证券|期货|可转债|打新', '投资', '证券期货', 'mid', '证券期货', io='收入')
rule(r'外汇|汇率|换汇', '投资', '外汇', 'mid', '外汇', io='收入')
rule(r'银行存款|存单|存折|结息', '投资', '银行存款', 'mid', '银行存款', io='收入')

# ---- 导入分类整类映射(无备注命中时按类名映射) ----
IMPORT_MAP = {
    '微信红包': ('红包', '微信'), '二维码收款': ('红包', '支付宝'),
    '外快': ('工资', '兼职'), '转账红包': ('人情往来', '红包礼金'),
    '微信红包（单发）': ('人情往来', '红包礼金'), '充值缴费': ('固定支出', '话费'),
    '文化休闲': ('娱乐休闲', ''), '交通出行': ('出行交通', '公共交通'),
    '日用品': ('日常购物', '居家日用'), '家电': ('日常购物', '电子数码'),
    '汽车': ('出行交通', ''), '生活服务': ('其他杂项', '零星支出'),
    '商户消费': ('日常购物', ''), '投资理财': ('投资', ''),
    '美容': ('日常购物', '个人护理'), '信用借还': ('其他杂项', '零星支出'),
    '居家': ('住房物业', ''), '未分类': ('', ''),
}
IMPORT_CATS = set(IMPORT_MAP)

# ============ 母正则: 筛选 + 优先级回查 + skip/收支过滤 + 缓存 ============
_master = re.compile('|'.join('(?P<r%d>(?:%s))' % (i, p) for i, (p, *_) in enumerate(R)))
_compiled = [re.compile(p) for p, *_ in R]
_cache = {}

def _skipped(rule_, cat, io):
    _, _, _, _, _, skip, rio = rule_
    return cat in skip or (rio is not None and rio != io)

def pick_rule(text, cat='', io=''):
    """按优先级返回首个 命中且未被跳过 的规则索引; 无则 None"""
    key = (text, cat, io)
    if key in _cache:
        return _cache[key]
    i = None
    m = _master.search(text)
    if m:
        i = m.lastindex - 1
        # 1) 回查更高优先级且未跳过的规则
        for j in range(i):
            if not _skipped(R[j], cat, io) and _compiled[j].search(text):
                i = j
                break
        else:
            # 2) 母正则命中的规则被跳过时, 向后找第一个未跳过且匹配的
            if _skipped(R[i], cat, io):
                i = None
                for j in range(i if i is not None else m.lastindex - 1, len(R)):
                    pass
                base_i = m.lastindex - 1
                for j in range(base_i + 1, len(R)):
                    if not _skipped(R[j], cat, io) and _compiled[j].search(text):
                        i = j
                        break
    if len(_cache) < 300000:
        _cache[key] = i
    return i

NEED = {'date': '日期', 'io': '收支', 'cat': '分类', 'sub': '子分类', 'amount': '金额',
        'note': '备注', 'uid': 'source_uid', 'account': '账户', 'label': '标签', 'time': '时间',
        'occurred': 'occurred_at_utc'}

def _load_confirmed():
    """已定分类决策表: 人工/平台基准确认过的 uid 不再重复出建议

    两份: 已定_分类.csv(平台基准推导, 每次重算) + 已定_分类_人工.csv(逐条人工决定, 长期有效)
    """
    d = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '清单')
    out = set()
    for fn in ('已定_分类.csv', '已定_分类_人工.csv'):
        p = os.path.join(d, fn)
        if not os.path.exists(p):
            continue
        with open(p, encoding='utf-8-sig') as f:
            out |= {(r.get('source_uid') or '').strip() for r in csv.DictReader(f)}
    return out - {''}


CONFIRMED = _load_confirmed()


def analyze(rows_iter, taxonomy=None):
    t0 = time.time()
    sub2cat = {}   # 子分类 -> 一级分类集合(越界时反查归属)
    if taxonomy:
        for c, subs in taxonomy.items():
            for s in subs:
                sub2cat.setdefault(s, set()).add(c)
    n = 0
    cat_counter, io_counter = Counter(), Counter()
    fixes, fills, import_rows, orphan = [], [], [], []
    no_note = Counter()
    dup = Counter()        # (日期,时间,金额,备注,分类,收支) -> 次数; 时间也相同才算重复
    sameday = defaultdict(list)   # (日期,金额,备注,分类,收支) -> [时间...] 同日不同时
    verdict_counter = Counter()
    for r in rows_iter:
        n += 1
        cat = r['cat'] or ''; sub = r['sub'] or ''; io = r['io'] or ''
        note = r['note'] or ''
        cat_counter[cat] += 1; io_counter[io] += 1
        if not note.strip():
            no_note[cat] += 1
        tkey = (r['occurred'] or (str(r['date']) + 'T' + str(r['time'] or '')),
                str(r['amount']), note.strip()[:80], cat, io)   # 秒级时间戳+金额+备注+分类+收支
        dup[tkey] += 1
        sameday[(r['date'], str(r['amount']), note.strip()[:80], cat, io)].append(str(r['time'] or ''))
        if r['uid'] in CONFIRMED:
            verdict_counter['已定(跳过)'] += 1
            continue
        base = [r['uid'], r['date'], io, r['amount'], cat, sub, note[:60]]
        verdict = None
        if cat in IMPORT_CATS:
            # 导入分类: 内容类关键词(无收支限定)可覆盖类名映射; 收入类中置信规则不覆盖
            text = note if io != '收入' else note + ' ' + (r['account'] or '') + ' ' + (r['label'] or '')
            ecat, esub = IMPORT_MAP[cat]
            i = pick_rule(text, cat, io)
            if i is not None:
                p, rc, rs, conf, why, skip, rio = R[i]
                if conf == 'high' or rio is None:
                    ecat, esub = rc, rs
            if ecat and ecat != cat:
                import_rows.append(base + [ecat, esub, '导入分类映射'])
                fixes.append(base + [ecat, esub, 'mid', '导入分类:' + cat])
                verdict = '导入分类映射'
            elif ecat and not sub and esub:
                fills.append(base + [ecat, esub, 'mid', '导入分类补子分类'])
        else:
            text = note if io != '收入' else note + ' ' + (r['account'] or '') + ' ' + (r['label'] or '')
            i = pick_rule(text, cat, io)
            if i is not None:
                p, ecat, esub, conf, why, skip, rio = R[i]
                if ecat and ecat != cat:
                    fixes.append(base + [ecat, esub, conf, why])
                    verdict = '一级分类错误'
                elif ecat == cat and esub:
                    if sub and sub != esub:
                        fixes.append(base + [ecat, esub, conf, why + '(子分类)'])
                        verdict = '子分类错误'
                    elif not sub:
                        fills.append(base + [ecat, esub, conf, why + '(补全)'])
                        verdict = '子分类缺失'
            if verdict is None and taxonomy and cat in taxonomy and sub and sub not in taxonomy[cat]:
                parents = sub2cat.get(sub, set()) - {cat}
                sug = parents.pop() if len(parents) == 1 else ''
                orphan.append(base + [sug, sub, '子分类不属于该一级分类'])
                verdict = '子分类越界'
        if verdict:
            verdict_counter[verdict] += 1
    # 重复判定: 日期+时间+金额+备注全同才算重复; 同日不同时属正常多次消费
    strict = {k: v for k, v in dup.items() if v > 1}
    sameday_rows = []
    for (d, amt, note, cat, io), times in sameday.items():
        if len(times) < 2:
            continue
        tc = Counter(times)
        if any(v > 1 for v in tc.values()):
            verdict = '重复(时间相同)' if len(tc) == 1 else '重复(部分时间相同)'
        else:
            verdict = '同日多次(非重复)'
        sameday_rows.append((d, '|'.join(sorted(set(times))), amt, note, cat, io,
                             len(times), verdict))
    sameday_rows.sort(key=lambda x: (-x[6], x[0]))
    stats = {'total': n, 'io': dict(io_counter), 'cats': cat_counter.most_common(40),
             'no_note': sum(no_note.values()), 'dup_groups': len(strict),
             'dup_rows': sum(strict.values()), 'sameday_groups': len(sameday_rows),
             'import_rows': len(import_rows),
             'verdicts': dict(verdict_counter), 'elapsed': time.time() - t0}
    return stats, fixes, fills, import_rows, orphan, sameday_rows

def load_taxonomy(path):
    tax = {}
    for row in fastbook.read_sheet(path, 'Subcategories')[1:]:
        if len(row) > 3 and row[0]:
            tax.setdefault(row[2], set()).add(row[3])
    return tax

def stream_xlsx(path):
    rows = fastbook.read_sheet(path, 'Records')
    header = [('' if x is None else str(x)) for x in rows[0]]
    idx = {}
    for k, v in NEED.items():
        if v in header:
            idx[k] = header.index(v)
        elif k in ('account', 'label', 'time', 'occurred'):
            idx[k] = None
        else:
            raise KeyError('缺少列: %s' % v)
    def gen():
        for row in (r + [None] * (len(header) - len(r)) for r in rows[1:]):
            if not row or row[idx['date']] is None:
                continue
            yield {k: (row[i] if i is not None and i < len(row) else None) for k, i in idx.items()}
    return gen()

def main():
    path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '数据', '账本.xlsx')
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    outdir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(base, '清单')
    tax = load_taxonomy(path)
    g = stream_xlsx(path)
    stats, fixes, fills, import_rows, orphan, dups = analyze(g, tax)
    def dump(fn, header, rows):
        with open(os.path.join(outdir, fn), 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f)
            w.writerow(header)
            w.writerows(rows)
    dump('建议_分类修正.csv',
         ['source_uid', '日期', '收支', '金额', '现分类', '现子分类', '备注', '建议分类', '建议子分类', '置信度', '依据'], fixes)
    dump('建议_子分类补全.csv',
         ['source_uid', '日期', '收支', '金额', '现分类', '现子分类', '备注', '建议分类', '建议子分类', '置信度', '依据'], fills)
    dump('建议_越界子分类.csv',
         ['source_uid', '日期', '收支', '金额', '现分类', '现子分类', '备注', '建议分类', '建议子分类', '问题'], orphan)
    dump('待办_疑似重复.csv', ['日期', '时间', '金额', '备注', '分类', '收支', '条数', '判定'], dups)
    print('总数 %(total)d | 耗时 %(elapsed).2fs | 收支 %(io)s' % stats)
    print('无备注 %d 条' % stats['no_note'])
    print('校对结果: %s' % stats['verdicts'])
    print('导入分类记录 %d 条; 重复(时间也相同) %d 组 / %d 行; 同日多笔 %d 组' % (
        stats['import_rows'], stats['dup_groups'], stats['dup_rows'], stats['sameday_groups']))
    print('产出: 建议_分类修正.csv(%d) 建议_子分类补全.csv(%d) 建议_越界子分类.csv(%d) 待办_疑似重复.csv(%d)' % (
        len(fixes), len(fills), len(orphan), len(dups)))

if __name__ == '__main__':
    main()
