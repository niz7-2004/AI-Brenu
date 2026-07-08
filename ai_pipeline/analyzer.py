"""
分析引擎 — 客户分层、评分、排序
"""
import pandas as pd
from config import SCORING_RULES, CLASSIFICATION_RULES


def classify_customer(record):
    """
    根据数据信号自动分类 A/B/C
    判断优先级：公司名 → 官网 → 企业邮箱 → 交易金额 → 地址
    """
    company = str(record.get("company_name", "")).strip()
    email = str(record.get("email", "")).strip()
    address = str(record.get("address", "")).strip()
    product = str(record.get("main_product", "")).strip()
    amount_str = str(record.get("transaction_amount", "")).strip()

    has_company = len(company) > 3
    has_address = len(address) > 5

    # 判断是否为个人邮箱
    personal_domains = [
        "gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "live.com",
        "qq.com", "163.com", "126.com", "sina.com", "foxmail.com", "naver.com",
        "daum.net", "hanmail.net", "mail.ru", "yandex.ru", "bk.ru", "wp.pl",
        "gmx.de", "web.de", "icloud.com", "me.com", "protonmail.com", "aol.com"
    ]
    email_domain = ""
    if "@" in email:
        email_domain = email.split("@")[-1].lower()
    is_personal = email_domain in personal_domains

    # 判断是否有官网
    has_website = False
    if not is_personal and email_domain:
        has_website = True
    if "www." in address.lower() or "http" in address.lower():
        has_website = True
    if ".com" in company or ".net" in company:
        has_website = True

    # 解析金额
    amount = 0
    if amount_str:
        import re
        nums = re.findall(r"(\d+\.?\d*)", amount_str.replace(",", ""))
        if nums:
            try:
                amount = max([float(n) for n in nums])
            except:
                pass

    # 已知大企业名单
    known_large = [
        "russkaya", "kozha", "volgatannery", "miratorg", "sadesa", "zambezi",
        "al khaznah", "aktannery", "law tanning", "cortina leathers",
        "agropostavka", "leather.ru", "pt cedar", "taesan", "avecal",
        "max kaiser", "duche", "saica", "salem tannery", "sud leather",
        "nairobi tannery", "procesadora", "elimantannery", "sonbola"
    ]
    is_known_large = any(k in company.lower() for k in known_large)

    # 分类逻辑
    if not has_company:
        return "C", "无公司名称"
    if is_known_large:
        return "A", "已知大企业匹配"
    if has_website and has_address and amount >= 5000:
        return "A", "有官网+地址+大额交易"
    if has_website and has_address:
        return "B", "有公司名+官网+地址"
    if has_company and has_address:
        return "B", "有公司名+地址"
    if has_company and not is_personal:
        return "B", "有公司名+企业邮箱"
    if has_company and amount >= 10000:
        return "B", "有公司名+交易金额较大"
    return "C", "有公司名但信息不足"


def score_customer(record, classification):
    """
    根据评分规则对客户打分
    """
    score = SCORING_RULES["base"]
    bonus_items = []
    penalty_items = []

    product = str(record.get("main_product", "")).strip()
    notes = str(record.get("notes", "")).strip()
    country = str(record.get("country", "")).strip()
    source = str(record.get("source_table", "")).strip()
    amount_str = str(record.get("transaction_amount", "")).strip()

    # 加分项
    high_match = ["花板", "刀片", "转鼓", "绷板", "挤水", "磨革", "真空", "喷室",
                  "抛光", "削匀", "挂晾", "量革", "剪毛", "夹子", "毛毡", "烫印",
                  "转移膜", "泵", "皮机", "皮革", "片皮"]
    for kw in high_match:
        if kw in product:
            score += SCORING_RULES["bonus"]["产品高度匹配"]
            bonus_items.append(f"产品高度匹配(+{SCORING_RULES['bonus']['产品高度匹配']}:{kw})")
            break

    if any(y in source or y in str(record.get("transaction_date", "")) for y in ["2024", "2025"]):
        score += SCORING_RULES["bonus"]["近6个月海关记录"]
        bonus_items.append(f"近1-2年交易记录(+{SCORING_RULES['bonus']['近6个月海关记录']})")

    if classification == "A":
        score += SCORING_RULES["bonus"]["公司规模50-200人"]
        bonus_items.append(f"A类大公司(+{SCORING_RULES['bonus']['公司规模50-200人']})")

    if any(kw in notes for kw in ["扩张", "新项目", "新线", "增加", "扩大", "招人"]):
        score += SCORING_RULES["bonus"]["近期招聘/扩张"]
        bonus_items.append(f"近期扩张信号(+{SCORING_RULES['bonus']['近期招聘/扩张']})")

    premium_markets = ["美国", "德国", "法国", "英国", "意大利", "加拿大", "荷兰",
                       "西班牙", "芬兰", "瑞典", "澳大利亚", "日本"]
    if country in premium_markets:
        score += SCORING_RULES["bonus"]["欧美市场"]
        bonus_items.append(f"欧美市场(+{SCORING_RULES['bonus']['欧美市场']})")

    # 扣分项
    unrelated = ["冰激凌", "灌装", "包装食品", "饮料", "食品机械", "电源", "酒店", "伏特加"]
    for kw in unrelated:
        if kw in product:
            score += SCORING_RULES["penalty"]["产品无关联"]
            penalty_items.append(f"产品无关联({SCORING_RULES['penalty']['产品无关联']})")
            break

    high_risk = ["阿富汗", "伊朗", "叙利亚", "朝鲜", "苏丹"]
    if country in high_risk:
        score += SCORING_RULES["penalty"]["高风险地区"]
        penalty_items.append(f"高风险地区({SCORING_RULES['penalty']['高风险地区']})")

    return score, bonus_items, penalty_items


def rescore_with_collected(row, collected_data):
    """
    根据联网搜集的结果重新评分。
    规则：能查到东西（found='yes'）就给 60 分。
    """
    try:
        # 处理 pandas Series
        if hasattr(collected_data, "get"):
            found = str(collected_data.get("collected_found", "")).strip().lower()
        else:
            found = str(collected_data.get("collected_found", "")).strip().lower() if hasattr(collected_data, "get") else ""

        if not found or found == "no" or found == "" or found == "nan":
            return row.get("score", 50) if hasattr(row, "get") else row["score"]

        if found == "yes":
            # 基础 60 分 + 其他加分
            new_score = 60

            # 检查是否有关键信息
            key_fields = [
                "collected_biz_name",
                "collected_website",
                "collected_company_phone",
                "collected_company_email"
            ]
            found_keys = 0
            for f in key_fields:
                try:
                    val = collected_data.get(f, "") if hasattr(collected_data, "get") else collected_data[f]
                    if val and str(val).strip() and str(val).strip() != "nan":
                        found_keys += 1
                except:
                    pass

            # 每个关键字段 +3 分，最多 +12 分
            new_score += min(found_keys * 3, 12)

            return min(new_score, 100)

        return row.get("score", 50) if hasattr(row, "get") else row["score"]

    except Exception as e:
        return row.get("score", 50) if hasattr(row, "get") else row["score"]


def _parse_amount(value):
    import re

    nums = re.findall(r"(\d+\.?\d*)", str(value or "").replace(",", ""))
    if not nums:
        return 0
    try:
        return max(float(n) for n in nums)
    except ValueError:
        return 0


def evaluate_man(record, classification):
    """
    输出 MAN 购买力初判，供员工后续人工校准。

    M/m = Money    资金/购买力
    A/a = Authority 决策权
    N/n = Need     需求
    """
    company = str(record.get("company_name", "")).strip()
    email = str(record.get("email", "")).strip()
    address = str(record.get("address", "")).strip()
    product = str(record.get("main_product", "")).strip()
    notes = str(record.get("notes", "")).strip()
    phone = str(record.get("phone", "")).strip()
    amount = _parse_amount(record.get("transaction_amount", ""))

    has_business_signal = bool(company or address or ("@" in email and not email.lower().endswith((
        "gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "qq.com", "163.com", "icloud.com"
    ))))
    only_phone_level_info = bool(phone) and not any([company, email, address, notes])

    money = "M" if classification in ("A", "B") or amount >= 5000 or has_business_signal else "m"
    money_reason = "有公司/企业邮箱/地址/金额等商业信号" if money == "M" else "目前只有弱信息，购买力未确认"

    authority_keywords = [
        "老板", "总经理", "经理", "采购", "负责人", "owner", "ceo", "founder",
        "director", "manager", "purchase", "purchasing", "procurement", "buyer"
    ]
    authority_text = f"{notes} {record.get('contact_person', '')}".lower()
    authority = "A" if any(k.lower() in authority_text for k in authority_keywords) else "a"
    authority_reason = "联系人/备注显示可能有拍板或采购权" if authority == "A" else "暂未确认本人是否能拍板"

    # N（Need）判断：产业匹配 + 产品/采购信号
    related_industries = [
        # 饮料/灌装
        "饮料", "灌装", "灌肠", "瓶装", "水厂", "饮水", "矿泉水", "纯净水",
        # 食品
        "食品", "加工", "烘焙", "巧克力", "糖果", "咖啡", "茶", "饼干", "面包",
        # 酒精饮料
        "酒", "啤酒", "葡萄酒", "威士忌", "伏特加", "酿酒", "蒸馏",
        # 乳制品
        "乳", "牛奶", "酸奶", "奶酪", "黄油", "乳制品",
        # 冷饮/冰淇淋
        "冰淇淋", "冷饮", "冰激凌", "制冰", "冰", "雪糕", "冰棍",
        # 果汁
        "果汁", "橙汁", "鲜果", "榨汁", "果饮",
        # 花卉
        "花", "鲜花", "花束", "花店", "园艺", "园林",
        # 零食/便利
        "零食", "分销", "便利店", "售货", "贩卖", "商店", "超市",
        # 餐饮/饮料服务
        "餐饮", "咖啡厅", "奶茶", "甜品", "餐厅", "酒吧", "咖啡馆", "茶吧",
        # 医药/化妆品
        "药", "制药", "化妆品", "护肤", "美容", "医美", "医疗",
    ]

    need_keywords = ["要", "买", "询价", "报价", "采购", "需要", "意向", "urgent", "quote", "price", "buy"]
    need_text = f"{product} {notes}".lower()
    company_text = f"{company}".lower()

    # 检查产品需求或采购信号
    has_explicit_need = product or any(k.lower() in need_text for k in need_keywords)

    # 检查产业匹配
    has_industry_match = any(industry in company_text or industry in need_text
                            for industry in related_industries)

    # N 判断：有产品需求 OR 产业相关 → 大写 N
    need = "N" if (has_explicit_need or has_industry_match) else "n"

    if has_explicit_need:
        need_reason = "已有产品需求或采购信号"
    elif has_industry_match:
        need_reason = "客户产业与灌装/饮料/食品行业相关"
    else:
        need_reason = "暂未看到明确采购需求或产业匹配信号"

    man_code = f"{money}{authority}{need}"
    if only_phone_level_info:
        next_action = "只有电话且未找到公开信息时：直接发送SOP话术"
    elif has_business_signal:
        next_action = "商业账户：先调查公司和联系人，再决定SOP话术"
    else:
        next_action = "信息不足：先按SOP轻触达，同时继续补信息"

    return {
        "MAN": man_code,
        "M_money": money,
        "A_authority": authority,
        "N_need": need,
        "MAN_reason": f"M:{money_reason} | A:{authority_reason} | N:{need_reason}",
        "next_action": next_action,
    }


def analyze_customers(customers_df):
    """
    对全部客户进行分层+评分+排序，返回完整分析结果
    """
    from data_loader import prepare_customer_record

    from phone_enrich import enrich_phone

    results = []
    for _, row in customers_df.iterrows():
        rec = prepare_customer_record(row)
        classification, reason = classify_customer(rec)
        score, bonuses, penalties = score_customer(rec, classification)
        man = evaluate_man(rec, classification)
        phone_info = enrich_phone(rec.get("phone", ""))

        results.append({
            **rec,
            "classification": classification,
            "class_reason": reason,
            **man,
            "score": score,
            "bonus_items": "; ".join(bonuses),
            "penalty_items": "; ".join(penalties),
            "phone_summary": phone_info["summary"],
            "phone_suspicious": phone_info["suspicious"],
        })

    df = pd.DataFrame(results)
    df = df.sort_values("score", ascending=False).reset_index(drop=True)
    df["rank"] = df.index + 1

    # 分批
    total = len(df)
    b1 = max(1, round(total * 0.30))
    b2 = max(1, round(total * 0.40))
    df["batch"] = df["rank"].apply(
        lambda r: "第一批(深度)" if r <= b1 else ("第二批(轻量)" if r <= b1 + b2 else "第三批(极简)")
    )

    print(f"[ANALYZE] 总客户: {total}")
    print(f"  A类: {len(df[df['classification']=='A'])}")
    print(f"  B类: {len(df[df['classification']=='B'])}")
    print(f"  C类: {len(df[df['classification']=='C'])}")
    print(f"  第一批(深度): {b1} | 第二批(轻量): {b2} | 第三批(极简): {total-b1-b2}")

    return df


def export_to_excel(results_df, output_path):
    """将分析结果导出为Excel"""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # Sheet 1: 分层清单
        ab = results_df[results_df["classification"] != "C"]
        c_only = results_df[results_df["classification"] == "C"]

        ab.to_excel(writer, sheet_name="可背调客户清单(A+B)", index=False)
        c_only.to_excel(writer, sheet_name="个人买家清单(C)", index=False)

        # Sheet 3: 评分排序
        score_df = results_df[["rank", "classification", "MAN", "M_money",
                                "A_authority", "N_need", "next_action",
                                "country", "company_name",
                                "contact_person", "email", "main_product",
                                "transaction_amount", "score", "bonus_items",
                                "penalty_items", "class_reason", "MAN_reason", "batch"]]
        score_df.to_excel(writer, sheet_name="背调价值排序表", index=False)

    print(f"[EXPORT] 分析结果已导出到 {output_path}")


if __name__ == "__main__":
    from data_loader import load_and_prepare

    customers = load_and_prepare()
    if customers is not None:
        results = analyze_customers(customers)
        print(f"\nTop 5 客户:")
        for _, row in results.head(5).iterrows():
            print(f"  {row['rank']}. [{row['classification']}] {row['country']} | "
                  f"{row['company_name']} | {row['score']}分")
