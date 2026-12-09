# 人员清单模板

# 用法：复制此模板，修改 APPRAISERS 列表

# ==================== 模板 1: 资产评估师 ====================

APPRAISERS_ASSESSOR = [
    # 执业年限≥10 年（2 分/人）
    "李四", "黄秀梅", "某某", "某某", "王素香",
    "陈松", "某丙", "朱洪亮", "徐龙", "段振强",
    "史晓林", "王灿", "杨月", "某某", "赵六",
    
    # 执业年限<10 年（1 分/人，备选）
    # "某某", "许冀卿", "某某",
]

TARGET_ORG_ASSESSOR = "某某资产评估土地房地产估价有限公司"
URL_ASSESSOR = "https://uimp.cas.org.cn/info/HangYeXinXiChaXun/ziChanPingGuShiSelect"


# ==================== 模板 2: 注册会计师 ====================

APPRAISERS_CPA = [
    # 在此添加注册会计师名单
    "张三", "李四", "王五",
]

TARGET_ORG_CPA = "某某评估会计师事务所"
URL_CPA = "http://cicpa.org.cn/query"


# ==================== 模板 3: 房地产估价师 ====================

APPRAISERS_REALESTATE = [
    # 在此添加房地产估价师名单
    "赵六", "钱七",
]

TARGET_ORG_REALESTATE = "某某评估房地产估价有限公司"
URL_REALESTATE = "http://www.cirea.org.cn/query"


# ==================== 使用方法 ====================

# 1. 复制需要的名单到主配置区
# 2. 修改 TARGET_ORG 为目标机构
# 3. 运行截图脚本

# 示例:
# APPRAISERS = APPRAISERS_ASSESSOR
# TARGET_ORG = TARGET_ORG_ASSESSOR
# URL = URL_ASSESSOR
