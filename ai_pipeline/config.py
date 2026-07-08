"""
AI背调+回复生成流水线 — 配置文件
"""
import os
from pathlib import Path

PIPELINE_DIR = Path(__file__).resolve().parent
PROJECT_DIR = PIPELINE_DIR.parent

# 读取项目根目录的 .env（里面放 ANTHROPIC_API_KEY）
try:
    from dotenv import load_dotenv
    load_dotenv(PROJECT_DIR / ".env")
    load_dotenv(PROJECT_DIR / "api.env")
except ImportError:
    pass

# ============================================================
# 🔌 数据源配置（指向你的 Excel 文件）
# ============================================================

# 用户数据文件路径：
# 1. 员工日常使用：把表格放到 input/待背调客户.xlsx
# 2. 临时指定：运行时加 --input /path/to/file.xlsx
# 3. 兼容旧流程：如果 input/待背调客户.xlsx 不存在，会回退读取根目录的 意向客户表.xlsx
DEFAULT_INPUT_FILE = PROJECT_DIR / "input" / "待背调客户.xlsx"
LEGACY_INPUT_FILE = PROJECT_DIR / "意向客户表.xlsx"
USER_DATA_FILE = os.getenv("USER_DATA_FILE", str(DEFAULT_INPUT_FILE))

# Sheet 名列表（None = 自动读取全部 sheet）
USER_DATA_SHEETS = None  # 例如: ["Sheet1"] 或 ["Sheet1", "Sheet2"]

# ============================================================
# 🔧 列名映射表
# 左边是你的 Excel 列名，右边是 pipeline 内部字段名
# 你的列名只要在这里配好映射，pipeline 就能自动识别
# ============================================================

COLUMN_MAP = {
    # "你的列名"                      → pipeline 内部字段
    "姓名":                            "contact_person",
    "名字":                            "contact_person",
    "联系人":                          "contact_person",
    "核心联系人":                       "contact_person",
    "主要联系人":                       "contact_person",
    "客户经理":                         "contact_person",
    "电话":                            "phone",
    "联系电话":                         "phone",
    "联系方式":                         "phone",
    "手机号":                          "phone",
    "手机号码":                         "phone",
    "手机":                            "phone",
    "WhatsApp":                        "phone",
    "Whatsapp":                        "phone",
    "邮箱":                            "email",
    "邮件":                            "email",
    "电子邮箱":                         "email",
    "Email":                           "email",
    "email":                           "email",
    "国家":                            "country",
    "地区":                            "country",
    "公司":                            "company_name",
    "公司名":                          "company_name",
    "公司名称":                        "company_name",
    "公司信息":                         "company_name",
    "客户公司":                        "company_name",
    "地址":                            "address",
    "公司地址":                        "address",
    "详细地址":                         "address",
    "备注":                            "notes",
    "跟进情况":                         "notes",
    "跟进记录":                         "notes",
    "来源":                            "source_table",
    "客户来源":                         "source_table",
    "日期":                            "transaction_date",
    "添加时间":                         "transaction_date",
    "创建时间":                         "transaction_date",
    "录入时间":                         "transaction_date",
    "提交时间":                         "transaction_date",
    "跟进日期":                         "transaction_date",
    "意向购买机器":                     "main_product",
    "意向购买的机器":                   "main_product",
    "意向产品":                        "main_product",
    "产品":                            "main_product",
    "需求产品":                        "main_product",
    # ⬆️ 上面是你已有的 3 列映射
    #
    # ⬇️ 下面是你需要补充的列 —— 用相同的列名就不需要改这里，
    #    用不同的列名就按左侧格式加映射
    #
    # 示例：如果你列名叫 "客户公司" 而不是 "公司名称"，就写：
    # "客户公司":                       "company_name",
    #
    # pipeline 识别的完整字段清单（供参考）：
    # country          — 国家
    # product_category — 产品大类
    # product_sub      — 产品小类
    # industry         — 行业
    # company_name     — 公司名称
    # contact_person   — 联系人
    # email            — 邮箱
    # phone            — 电话
    # address          — 公司地址
    # main_product     — 主要产品
    # transaction_date — 成交日期
    # transaction_amount — 成交金额
    # notes            — 备注
    # source_year      — 来源年份
    # source_table     — 来源表
}

# ============================================================
# 必需字段（至少要有其中 N 个才纳入分析，否则跳过该行）
# 当前设置适配你的数据集。补全公司名/国家/邮箱后能得到更好结果
# ============================================================
# 默认只要求“联系人/姓名”和“电话”至少有一个，以及“产品”尽量有值。
# 这样员工只拿到最初步名单也能先跑起来；信息越完整，AI 背调和回复越准。
MIN_REQUIRED_FIELDS = ["contact_person", "phone"]

# ============================================================
# 遗留数据源（保留兼容）
# ============================================================
DATA_DIR = os.getenv("DATA_DIR", str(PROJECT_DIR / "data-processing"))
CSV_EXPORTS = os.path.join(DATA_DIR, "csv_exports")
EXCEL_SOURCE = os.path.join(DATA_DIR, "2022配置统计表.xlsx")
FINAL_TABLE = os.path.join(DATA_DIR, "2022统计配置", "最终整理表.xlsx")

# === 输出路径 ===
OUTPUT_DIR = os.getenv("OUTPUT_DIR", str(PIPELINE_DIR / "output"))

# === 佰雷诺公司信息（用于AI生成回复时的背景） ===
COMPANY_PROFILE = """
佰雷诺工业技术有限公司（Baileno Industrial Technology Co., Ltd.）
主营产品：工业机械设备及配件，包括：
- 制革设备：转鼓、绷板机、真空干燥机、挤水机、磨革机、喷室、抛光机、削匀机、挂晾线、量革机、剪毛机
- 模具及耗材：花板（压花板/Embossing Plates）、刀片、毛毡、转移膜、烫印膜、夹子
- 配件：泵、轴承、胶条、仪表、回转支承
核心优势：中国制造性价比、快速交期、定制化服务、西班牙语/英语/俄语/中文多语言沟通
"""

# === AI模型配置 ===
# Claude (Anthropic) 配置
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "")
# 统一用最便宜的 Haiku（省 token / 省钱），不要用 Opus。
# 优先读 ANTHROPIC_MODEL，兼容旧的 AI_MODEL；只有你手动在 .env 里改才会变。
ANTHROPIC_MODEL = os.getenv("ANTHROPIC_MODEL") or os.getenv("AI_MODEL", "claude-haiku-4-5-20251001")

# --- 通用 AI 配置 ---
AI_API_KEY = ANTHROPIC_API_KEY or os.getenv("AI_API_KEY", "")
AI_MODEL = ANTHROPIC_MODEL

AI_TIMEOUT_SECONDS = int(os.getenv("AI_TIMEOUT_SECONDS", "120"))
AI_MAX_TOKENS = int(os.getenv("AI_MAX_TOKENS", "8000"))  # 10个模块的完整报告约需6-8k，4k会被截断
AI_TEMPERATURE = float(os.getenv("AI_TEMPERATURE", "0.2"))
AI_REPORTS_DIR = os.getenv("AI_REPORTS_DIR", str(PROJECT_DIR / "04-AI自动背调报告"))

# 联网搜索：开启后 AI 背调会真正联网检索客户公开信息（官网/社媒/注册信息/新闻）
# 设 AI_WEB_SEARCH=0 可关闭。AI_WEB_SEARCH_MAX_USES 控制每个客户最多搜索几次（控成本）。
AI_WEB_SEARCH = os.getenv("AI_WEB_SEARCH", "1").strip().lower() not in ("0", "false", "no", "")
AI_WEB_SEARCH_MAX_USES = int(os.getenv("AI_WEB_SEARCH_MAX_USES", "6"))

# === 背调模块模板 ===
BACKGROUND_MODULES = [
    "公司基础信息",
    "产品与需求分析",
    "采购意愿与动机分析",
    "关键决策人深度画像",
    "社交媒体与公开形象分析",
    "风险排查",
    "综合评估与开发策略建议",
    "深度推演与情报洞察",
    "信息来源清单",
]

# === 客户分层规则 ===
CLASSIFICATION_RULES = {
    "A": "大公司（员工>200人或年营收>$50M或有上市公司背景）",
    "B": "小公司（员工10-200人或年营收$1M-$50M）",
    "C": "个人买家（无公司注册信息或无法确认公司主体）",
}

# === 评分规则 ===
SCORING_RULES = {
    "base": 50,
    "bonus": {
        "产品高度匹配": 20,
        "近6个月海关记录": 15,
        "公司规模50-200人": 10,
        "近期招聘/扩张": 10,
        "社交媒体活跃": 5,
        "欧美市场": 5,
        "官网更新频繁": 5,
    },
    "penalty": {
        "产品无关联": -30,
        "近1年无进口记录": -15,
        "规模>1000人": -10,
        "存在负面信息": -50,
        "高风险地区": -20,
    },
}
