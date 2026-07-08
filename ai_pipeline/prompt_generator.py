"""
AI背调提示词生成器 — 为每个客户生成结构化的研究提示词
"""
from config import COMPANY_PROFILE, BACKGROUND_MODULES


def generate_background_prompt(customer_record):
    """
    为客户生成完整的背调研究提示词
    可直接发给Claude Code或其他AI使用
    """
    company = customer_record.get("company_name", "").strip()
    country = customer_record.get("country", "").strip()
    contact = customer_record.get("contact_person", "").strip()
    email = customer_record.get("email", "").strip()
    phone = customer_record.get("phone", "").strip()
    address = customer_record.get("address", "").strip()
    product = customer_record.get("main_product", "").strip()
    notes = customer_record.get("notes", "").strip()
    source = customer_record.get("source_table", "").strip()

    # 号码识别（归属地/运营商/类型/真伪），帮助AI判断国家并识别可疑号码
    try:
        from phone_enrich import enrich_phone
        phone_intel = enrich_phone(phone)["summary"]
    except Exception:
        phone_intel = ""

    # 公司名称处理
    if not company or len(company) < 3:
        if contact:
            company_display = f"{contact}（无公司名，个人买家）"
        else:
            company_display = "未知客户"
    else:
        company_display = company

    prompt = f"""请帮我做一份关于 **{company_display}** 的深度客户背景调查报告。

【已知信息】
- 国家：{country if country else '未知'}
- 联系人：{contact if contact else '未知'}
- 邮箱：{email if email else '未知'}
- 电话：{phone if phone else '未知'}
- 号码识别：{phone_intel if phone_intel else '未识别'}
- 地址：{address if address else '未知'}
- 已购产品：{product if product else '未知'}
- 备注：{notes[:200] if notes else '无'}
- 来源：{source if source else '未知'}

【我的背景】
{COMPANY_PROFILE}

【报告要求】
请按以下十个模块输出结构化报告，每个模块用表格呈现关键数据：

模块一：公司基础信息
- 公司全称、注册国家、成立年份、注册资本、经营状态
- 注册地址、实际办公地址（Google Maps验证）
- 官方网站链接及活跃度
- 公司规模：员工人数、年营收估算
- 公司类型：上市公司/私营企业/家族企业
- 母公司/子公司/关联公司关系网
- 在行业内的定位

模块二：产品与需求分析
- 核心主营产品
- 产品线结构
- 主要市场区域
- 近12个月进口/采购记录（产品、频率、规模、供应商分布、现有供应商名称）
- 产品认证要求（CE/UL/ISO/GS等）
- 现有供应商可能存在的短板（价格/交期/质量/服务/技术）
- 采购高峰期推测
- 是否有新产品线或业务扩张计划

模块三：采购意愿与动机分析
- 当前采购活跃度（近3个月记录，同比变化）
- 供应商结构分析（集中度、更换频率、备胎采购迹象）
- 近期采购行为变化（新增/减少品类、采购量趋势）
- 切入机会判断（是否有寻找新供应商信号，是否是好时机）
- 采购决策驱动因素排序（价格/质量/交期/服务/创新/品牌）

模块四：关键决策人深度画像
- （一）职业背景：姓名、职位、任职时间、教育背景、职业履历、专业特长
- （二）性格与决策风格：决策风格类型、沟通风格类型、价值观倾向、性格类型推测及依据
- （三）个人兴趣与爱好：运动/阅读/美食酒类/旅行/艺术/慈善/其他
- （四）社交媒体活跃度：LinkedIn及其他平台动态、个人形象关键词
- （五）行业地位与影响力：行业协会职务、是否发表观点、是否担任演讲嘉宾

模块五：社交媒体与公开形象分析
- LinkedIn/Facebook/Instagram/TikTok/X/YouTube/Reddit/Google News各平台公开信息
- 品牌形象定位、企业文化特征、近期战略方向变化

模块六：风险排查
- 是否在OFAC/联合国/欧盟制裁名单
- 是否在出口管制实体清单
- 诉讼记录
- 负面新闻报道
- 第三方信用评级
- 经营异常记录
- 行业口碑

模块七：综合评估与开发策略建议
- 综合评分（1-10分）+ 评分理由
- 开发难度评估（容易/中等/困难）
- 预计成交周期（短期/中期/长期）
- 推荐切入角度（价格优势/技术亮点/交期保证/行业案例/认证齐全/创新方案）
- 推荐沟通方式（邮件/LinkedIn InMail/电话/展会/WhatsApp）+ 语气风格建议
- 见面或线上会议建议（可聊话题/绝对不要聊的话题）
- 跟进节奏建议（首次跟进时间、频率、每次侧重点、总跟进次数）

模块八：深度推演与情报洞察
- 核心产品依赖度分析（采购占比、前3种依赖产品）
- 未来采购需求预测（未来6个月最可能新增采购的2-3种产品及理由）
- 公司痛点与瓶颈推断（供应链/品质/成本/效率/市场竞争角度，列出前3大痛点及推断依据）
- 一句话价值主张（直击核心痛点+凸显独特优势）
- 挖痛提问策略（3个首次沟通的高质量问题+设计意图）

模块九：信息来源清单
- 列出所有信息来源渠道

模块十：MAN购买力判断与下一步动作
- MAN必须用三个字母表示，并区分大小写，例如：MAN、Man、MaN、mAN、man
- M=Money（资金/购买力）：大写M=预算充足/支付能力强；小写m=预算不足/购买力弱或无法确认
- A=Authority（决策权）：大写A=本人能拍板/有采购决定权；小写a=经办人/需上报/无法确认
- N=Need（需求）：大写N=明确需求/近期采购计划；小写n=暂时无明确需求/只是咨询
- 如果只拿到电话号码，且公开搜索没有找到对方信息：不要编造背景，直接建议发送SOP基础话术
- 如果识别为商业账户/公司账户：先调查公司和联系人，再给开发策略，不要直接套通用SOP
- 请输出：MAN结果、三个字母分别的依据、推荐下一步动作、适合发送的SOP类型

【重要规则】
- 关键数据用表格
- 推断结论标注依据
- 无法获取的信息标注"未找到公开信息"
- 不要编造数据
- 优先搜索：官网→LinkedIn→Google News→海关数据库→企业注册信息"""

    return prompt


def generate_batch_prompts(customers_df, max_customers=None, output_file=None):
    """
    批量为客户生成背调提示词
    """
    from data_loader import prepare_customer_record

    prompts = []
    total = len(customers_df) if max_customers is None else min(len(customers_df), max_customers)

    for i, (_, row) in enumerate(customers_df.head(total).iterrows()):
        rec = prepare_customer_record(row)
        prompt = generate_background_prompt(rec)
        prompts.append({
            "index": i + 1,
            "company": rec.get("company_name", "未知"),
            "country": rec.get("country", ""),
            "prompt": prompt,
        })
        print(f"[GEN] {i+1}/{total}: {rec.get('company_name', '未知')[:40]}")

    if output_file:
        import json
        with open(output_file, "w", encoding="utf-8") as f:
            json.dump(prompts, f, ensure_ascii=False, indent=2)
        print(f"[SAVE] 提示词已保存到 {output_file}")

    return prompts


def generate_reply_prompt(customer_name, back_investigation_result, contact_person=""):
    """
    基于背调结果生成客户回复/开发信提示词
    """
    prompt = f"""根据以下背调报告，帮我起草一封给 **{customer_name}** 的开发信。

【背调摘要】
{back_investigation_result[:3000]}

【我的背景】
{COMPANY_PROFILE}

【要求】
1. 写一封专业开发信（英文/西班牙语/俄语根据客户国家决定）
2. 邮件主题要吸引人且个性化
3. 正文：开头引用对客户的了解→中间展示我们能提供的价值→结尾呼吁行动
4. 长度：150-250词
5. 语气：根据客户决策人画像调整
6. 避免模板化语言，每封信要体现对客户的独特研究

请输出：
- 推荐语言：[语言]
- 邮件主题：[Subject]
- 正文：[邮件正文]
- 跟进建议：[3天后/1周后的跟进要点]"""

    return prompt


if __name__ == "__main__":
    from data_loader import load_and_prepare

    customers = load_and_prepare()
    if customers is not None:
        # 生成前3个客户的提示词样例
        prompts = generate_batch_prompts(customers, max_customers=3)
        print(f"\n===== 样例提示词 =====")
        print(prompts[0]["prompt"][:500])
