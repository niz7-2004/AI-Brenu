"""
AI 客户资料搜集 —— 拿已有的信息（名字/公司/电话/国家/产品）去分析/搜索，
把缺失的客户资料尽量填满（公司名、业务类型、电话、邮箱、网站、地址、社媒、简介）。

使用 Claude 内置联网搜索查询公开信息。
"""
import json
import re
import time

import pandas as pd

from config import (
    AI_API_KEY,
    AI_MODEL,
    AI_TIMEOUT_SECONDS,
    AI_WEB_SEARCH_MAX_USES,
)
from phone_enrich import enrich_phone


# 收集的字段（也就是最终表里的列）
COLLECT_FIELDS = [
    "contact_person",  # 真正的"人名"（联系人/决策人），区别于公司名
    "biz_name",    # 找到的公司/业务正式名称
    "is_company",  # yes / no —— 这个客户到底是公司主体，还是只是个人买家
    "biz_type",    # 业务类型（餐厅/炸鸡店/制革厂/贸易公司…）
    "country",     # 国家
    "city",        # 城市
    "address",     # 地址
    "phone",       # 找到/确认的电话
    "email",       # 邮箱
    "website",     # 官网
    "social",      # 社交媒体链接（Facebook/Instagram/LinkedIn…）
    "size",        # 规模/评分/评价数
    "summary",     # 一句话简介
    "product_interest",  # 客户感兴趣的产品/机器类型
    # 企业详细信息字段
    "founder",     # 创始人名字
    "founded_year",    # 企业成立年份
    "company_phone",   # 企业联系电话/WhatsApp
    "company_email",   # 企业电子邮箱
    "main_products",   # 主营产品（详细列表）
    "global_stores",   # 全球门店数量和分布地址
    "suppliers",       # 上下游供应商信息
    "social_media_list",  # 完整社交媒体列表（FB、IG、LinkedIn、Twitter等）
    "china_purchase_annual",  # 年中国采购额
    "china_suppliers",   # 中国供应商列表
    "man",         # AI 判断的 MAN，如 MAN / mAn / man（大写=强，小写=弱）
    "man_reason",  # MAN 判断依据（一句话）
    "found",       # yes / ambiguous / no
    "sources",     # 信息来源链接
]

# Claude 专用（内置 web_search 版本）
SYSTEM_PROMPT_CLAUDE = """你是一名外贸客户背调助手。任务：用 web_search 联网，把客户的公开资料尽量查全填满，特别要深度调查企业信息：创始人、成立年份、年营收、全球门店、供应商关系、社媒账号、中国采购额等。

按老板给的这套网站/检索套路来查（能用 web_search 命中的都要主动去搜）：
1. 综合确认公司是否存在：`"公司全名"` → 找到官网 → 再搜官网的 about / contact 页拿电话邮箱地址。
2. 看企业规模/地址真伪：`"公司名" 地址`（Google Maps 上的门店/厂房规模）。
3. 看决策人和公司规模：`site:linkedin.com 公司名 (CEO OR owner OR purchasing OR manager)`。
4. 看店铺和销售渠道：`site:facebook.com 公司名`、`site:instagram.com 公司名`。
5. 看采购/进出口和现有供应商：`site:panjiva.com 公司名`、`"公司名" import supplier shipment`。
6. **关键：识别客户需要的产品**：从官网、社媒、采购记录、行业信息中找出客户在做什么业务，推断他们需要什么机器/产品。
7. 看销售规模/营收/联系人：`site:zoominfo.com 公司名`、`site:dnb.com 公司名`。
8. 看企业成立年份/历史：whois 域名注册时间、web.archive.org 历年快照。
9. 看风险：`"公司名" (scam OR fraud OR lawsuit OR complaint OR sanction)`，命中的负面写进 summary。

通用规则：
- 用一切已知线索组合搜索：名字、公司名、电话（含国家区号）、国家、产品、备注。
- **找到什么填什么——公司正式名、业务类型、电话、邮箱、官网、地址、社媒、规模都要尽量抓。**
- **能查到什么就列出什么，完全扒出来！绝不因为字段不完整就标"未找到"。**
- 名字有多个同名结果时，加国家/行业/城市/产品关键词消歧，选最匹配的那个。
- 只有联网确实查不到时，才把字段留空、found 标 "no"。
- 绝不编造电话、地址、网址；查到的信息尽量在 sources 里给来源链接。

【区分"人名"和"公司名"】：
- contact_person 只填【人的名字】（例如 Maria Gomez、Andres）。
- biz_name 填公司/业务的正式名称。
- is_company：能确认是公司主体（有官网/注册/门店/进出口）填 "yes"；只是个人买家填 "no"。

【判断 MAN】——基于联网背调到的真实资料：
- M（Money）：是正经公司主体、有规模/营收/进出口记录 → 大写 M；只是个人/小散户 → 小写 m。
- A（Authority）：本人是老板/合伙人/采购/负责人/经理 → 大写 A；只是普通员工 → 小写 a。
- N（Need）：【重点】有两种情况判为大写 N：
  ① 有明确产品需求/在采购/在询价 → 大写 N
  ② 客户产业与我方产品相关（即使没有明确采购信号） → 大写 N

  【我方产品与这些行业沾边】：
  - 饮料制造、灌装、瓶装水厂
  - 食品加工、烘焙、巧克力、糖果、咖啡
  - 酒精饮料、啤酒厂、葡萄酒厂
  - 乳制品、牛奶、酸奶
  - 制冰厂、冷饮、冰淇淋店
  - 果汁厂、橙汁、鲜果汁
  - 鲜花批发、花店、园艺
  - 零食分销、便利店、自动售货运营商
  - 餐饮、咖啡厅、奶茶店、甜品店
  - 药物、化妆品、医美灌装

  只有"完全无关"或"明确只做其他产品"才判为小写 n。

- ⚠️ 特别规则：只有电话号码、查不到公司（is_company=no）→ 直接判为 "man"（全小写）。

【中文输出字段】必须用中文：summary、product_interest、man_reason、biz_type、main_products、suppliers、size

只返回 JSON，不要多余文字。"""

def _extract_json(text):
    m = re.search(r"\{[\s\S]*\}", text)
    if not m:
        return {}
    try:
        return json.loads(m.group(0))
    except json.JSONDecodeError:
        # 去掉可能的代码围栏后再试
        cleaned = re.sub(r"```(json)?", "", text)
        m2 = re.search(r"\{[\s\S]*\}", cleaned)
        if m2:
            try:
                return json.loads(m2.group(0))
            except json.JSONDecodeError:
                return {}
    return {}


_client = None


def _get_client():
    global _client
    if _client is None:
        if not AI_API_KEY:
            raise RuntimeError("未配置 Claude API Key。请在项目根目录 .env 中设置 ANTHROPIC_API_KEY。")
        from anthropic import Anthropic
        _client = Anthropic(api_key=AI_API_KEY, timeout=AI_TIMEOUT_SECONDS)
    return _client


def _build_prompt(rec, phone_region):
    name = rec.get("contact_person", "").strip()
    company = rec.get("company_name", "").strip()
    phone = rec.get("phone", "").strip()
    country = rec.get("country", "").strip() or phone_region
    product = rec.get("main_product", "").strip()
    notes = rec.get("notes", "").strip()

    known = [
        f"姓名/客户名：{name or '无'}",
        f"公司/业务名：{company or '无'}",
        f"电话：{phone or '无'}（号码归属：{phone_region or '未知'}）",
        f"国家：{country or '未知'}",
        f"产品/需求：{product or '无'}",
        f"备注：{notes[:150] or '无'}",
    ]

    return (
        "请联网搜集下面这个客户的公开资料，尽量把字段填满，特别要深度调查：创始人、成立年份、3年营业额、全球门店数量和分布、上下游供应商、社交媒体账号、中国采购额、中国供应商。并区分人名/公司名、判断 MAN：\n"
        + "\n".join("- " + k for k in known)
        + "\n\n只返回如下 JSON（找不到的字段填空字符串，sources为链接数组）：\n"
        + '{"contact_person":"","biz_name":"","is_company":"yes|no","biz_type":"","country":"","city":"",'
        + '"address":"","phone":"","email":"","website":"","social":"","size":"","summary":"",'
        + '"product_interest":"","founder":"","founded_year":"","company_phone":"","company_email":"",'
        + '"main_products":"","global_stores":"","suppliers":"","social_media_list":"",'
        + '"china_purchase_annual":"","china_suppliers":"","man":"MAN|mAn|man...","man_reason":"",'
        + '"found":"yes|ambiguous|no","sources":[]}'
    )


def collect_one(rec):
    """对单个客户搜集/分析资料，返回 COLLECT_FIELDS 字典。

    使用 Claude 内置联网搜索。
    """
    client = _get_client()
    phone_region = enrich_phone(rec.get("phone", "")).get("region", "")

    name = rec.get("contact_person", "").strip()
    company = rec.get("company_name", "").strip()
    phone = rec.get("phone", "").strip()
    country = rec.get("country", "").strip() or phone_region
    product = rec.get("main_product", "").strip()
    notes = rec.get("notes", "").strip()

    # 构建搜索提示词
    multi_search_prompt = f"""你是一名外贸客户深度背调专家。现在对这个客户进行多维度联网深查：

【已知线索】
- 姓名/客户名：{name or '无'}
- 公司/业务名：{company or '无'}
- 电话：{phone or '无'}（归属：{phone_region or '未知'}）
- 国家：{country or '未知'}
- 产品/需求：{product or '无'}
- 备注：{notes[:200] or '无'}

【必执行的搜索维度】用 web_search 多次搜索（每个维度 1-2 次）：

1. **反查确认公司**（最重要！）
   - 搜："{{phone}}" company OR business
   - 搜：{{phone}} {{country}}
   - 目标：通过电话反查出真实公司名

2. **官网 + LinkedIn 深查**
   - 搜："{{confirmed_company}}" 官网
   - 搜：site:linkedin.com "{{confirmed_company}}" (CEO OR founder OR owner OR manager)
   - 目标：官网、创始人、CEO、邮箱地址

3. **公司规模 + 财务**
   - 搜："{{confirmed_company}}" employees revenue {{country}}
   - 搜：site:dnb.com OR site:zoominfo.com "{{confirmed_company}}"

4. **采购/进出口数据库**（判断M的关键）
   - 搜：site:panjiva.com "{{confirmed_company}}"
   - 搜："{{confirmed_company}}" import export supplier shipment

5. **社交媒体 + 品牌**
   - 搜：site:facebook.com "{{confirmed_company}}"
   - 搜：site:instagram.com "{{confirmed_company}}"
   - 搜："{{confirmed_company}}" news 2025 2026

6. **产品和业务分析**（判断N的关键）
   - 搜："{{confirmed_company}}" products OR services OR offerings
   - 搜："{{confirmed_company}}" + "{{product}}" OR "{{industry}}"

【输出要求】
- **能查到什么就列出什么，完全扒出来！**
- 找到什么填什么，找不到就留空（绝不编造）
- 交叉验证信息（官网说的 vs 第三方说的）
- **found 状态**：
  - "yes" = 确认找到了真实的公司/个人
  - "ambiguous" = 有多个同名候选
  - "no" = 完全查不到
- **必须用中文输出**：summary、product_interest、man_reason、biz_type、main_products、suppliers、size

只返回JSON，不要多余文字：
{{"contact_person":"","biz_name":"","is_company":"yes|no","biz_type":"","country":"","city":"",
"address":"","phone":"","email":"","website":"","social":"","size":"","summary":"",
"product_interest":"","founder":"","founded_year":"","company_phone":"","company_email":"",
"main_products":"","global_stores":"","suppliers":"","social_media_list":"",
"china_purchase_annual":"","china_suppliers":"","man":"MAN|mAn|man...","man_reason":"",
"found":"yes|ambiguous|no","sources":[]}}"""

    system_prompt = SYSTEM_PROMPT_CLAUDE
    messages = [{"role": "user", "content": multi_search_prompt}]
    tools = [{"type": "web_search_20250305", "name": "web_search", "max_uses": min(15, AI_WEB_SEARCH_MAX_USES)}]

    resp = None
    for _ in range(8):  # 多轮对话支持多次搜索
        resp = client.messages.create(
            model=AI_MODEL, max_tokens=3000, system=system_prompt,
            tools=tools, messages=messages,
        )
        if resp.stop_reason == "pause_turn":
            messages.append({"role": "assistant", "content": resp.content})
            continue
        break

    text = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text")
    searches = sum(1 for b in resp.content if getattr(b, "type", "") == "server_tool_use")

    data = _extract_json(text)

    out = {f: "" for f in COLLECT_FIELDS}
    for f in COLLECT_FIELDS:
        v = data.get(f, "")
        if isinstance(v, list):
            v = " | ".join(str(x) for x in v)
        out[f] = str(v or "").strip()

    out["man"] = _normalize_man(out, rec)
    out["_searches"] = searches
    return out


def _normalize_man(out, rec):
    """把 AI 给的 MAN 规整成 3 个字母；并落实"只有电话且非商业客户→man"这条硬规则。"""
    raw = out.get("man", "")
    man = "".join(ch for ch in raw if ch in "manMAN")[:3]

    is_company = out.get("is_company", "").strip().lower() == "yes"
    not_business = (not is_company) and (not out.get("biz_name", "").strip())
    only_phone = (
        bool(rec.get("phone", "").strip())
        and not rec.get("company_name", "").strip()
        and not rec.get("email", "").strip()
    )
    # 硬规则：只有电话号码、且联网也确认不是商业客户 → 全部小写 man
    if only_phone and not_business:
        return "man"

    if len(man) != 3:
        m = "M" if (is_company or out.get("biz_name", "").strip()) else "m"
        n = "N" if rec.get("main_product", "").strip() else "n"
        man = f"{m}a{n}"
    return man


def run_collection(results_df, top_n=20, retries=1, sleep_seconds=1):
    """对 Top N 客户逐个联网搜集资料，返回带 collected_* 列的 DataFrame。"""
    from data_loader import prepare_customer_record

    total = min(len(results_df), top_n)
    rows = []
    for i, (_, row) in enumerate(results_df.head(total).iterrows(), start=1):
        rec = prepare_customer_record(row)
        who = rec.get("company_name") or rec.get("contact_person") or "未知客户"
        print(f"  [搜集] {i}/{total} {who}")

        collected = {f: "" for f in COLLECT_FIELDS}
        for attempt in range(retries + 1):
            try:
                collected = collect_one(rec)
                break
            except Exception as exc:
                if attempt >= retries:
                    print(f"    [FAIL] {str(exc)[:160]}")
                else:
                    wait = sleep_seconds * (attempt + 1)
                    print(f"    [RETRY] {str(exc)[:120]}，{wait}s 后重试")
                    time.sleep(wait)

        if collected.get("_searches"):
            print(f"    [联网] 搜索 {collected['_searches']} 次 | found={collected.get('found','')}")

        out_row = row.to_dict()
        for f in COLLECT_FIELDS:
            out_row[f"collected_{f}"] = collected.get(f, "")
        rows.append(out_row)

    return pd.DataFrame(rows)
