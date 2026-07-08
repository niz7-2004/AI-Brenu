"""
回复生成器 — 基于背调结果生成个性化客户开发信/回复话术
"""
from config import COMPANY_PROFILE


def generate_reply(customer_name, country, contact_person, back_investigation_summary,
                   score, classification, key_insight=""):
    """
    根据背调数据自动生成开发信草稿
    """
    # 判断语言
    lang_map = {
        "墨西哥": "es", "西班牙": "es", "阿根廷": "es", "哥伦比亚": "es",
        "巴西": "pt", "葡萄牙": "pt",
        "俄罗斯": "ru",
        "美国": "en", "英国": "en", "加拿大": "en", "澳大利亚": "en",
        "阿联酋": "en", "印度": "en", "巴基斯坦": "en", "埃及": "en",
        "德国": "de", "法国": "fr", "意大利": "it",
        "韩国": "en", "日本": "en", "泰国": "en", "印尼": "en",
        "土耳其": "en", "黎巴嫩": "en", "津巴布韦": "en",
        "马来西亚": "en", "菲律宾": "en", "越南": "en",
    }
    lang = lang_map.get(country, "en")

    # 语气映射
    tone_map = {
        "A": "专业正式，展现对客户公司的深入了解",
        "B": "友好专业，直击痛点",
        "C": "轻松自然，以老客户回访角度切入",
    }
    tone = tone_map.get(classification, "友好专业")

    # 生成邮件主题（英文模板，实际使用时可根据语言调整）
    subjects = {
        "en": [
            f"Enhancing your {key_insight or 'production'} with our latest solutions",
            f"A quick note regarding your recent procurement needs",
            f"Partnership opportunity for {customer_name}",
            f"Following up — {key_insight or 'quality improvement'} for your operation",
        ],
        "es": [
            f"Mejorando su {key_insight or 'producción'} con nuestras últimas soluciones",
            f"Una nota rápida sobre sus necesidades de adquisición",
            f"Oportunidad de colaboración para {customer_name}",
        ],
        "pt": [
            f"Melhorando sua {key_insight or 'produção'} com nossas soluções",
            f"Oportunidade de parceria para {customer_name}",
        ],
        "ru": [
            f"Улучшение {key_insight or 'производства'} с нашими решениями",
            f"Возможность партнерства для {customer_name}",
        ],
    }

    import random
    subject_templates = subjects.get(lang, subjects["en"])
    subject = random.choice(subject_templates)

    # 生成邮件正文框架
    greeting = f"Hi {contact_person}," if contact_person else "Dear Sir/Madam,"
    if lang == "es":
        greeting = f"Hola {contact_person}," if contact_person else "Estimado/a,"
    elif lang == "pt":
        greeting = f"Olá {contact_person}," if contact_person else "Prezado/a,"
    elif lang == "ru":
        greeting = f"Здравствуйте, {contact_person}," if contact_person else "Здравствуйте,"

    body_template = f"""{greeting}

[开头：基于背调了解的个性化引入 — 提及客户公司的具体情况]
[中间：我们的产品/服务如何解决客户的痛点]
[结尾：明确呼吁行动 + 联系方式]

Best regards,
佰雷诺工业技术有限公司
Baileno Industrial Technology Co., Ltd."""

    reply = {
        "customer": customer_name,
        "country": country,
        "contact": contact_person,
        "language": lang,
        "tone": tone,
        "subject": subject,
        "body_template": body_template,
        "score": score,
        "classification": classification,
        "follow_up_3days": f"简短跟进：询问是否收到邮件，附一个相关案例",
        "follow_up_7days": f"价值跟进：发送一个行业报告或新产品信息",
        "follow_up_14days": f"最后跟进：提供一个限时样品或优惠方案",
    }

    return reply


def generate_reply_prompt_for_ai(customer_name, country, contact_person,
                                  back_investigation_summary, preferred_lang=None):
    """
    生成发给AI的回复草稿提示词
    """
    prompt = f"""根据以下客户背调信息，帮我起草一封专业的开发信。

【客户信息】
- 公司：{customer_name}
- 国家：{country}
- 联系人：{contact_person or '未知'}

【背调摘要】
{back_investigation_summary[:2000]}

【我的背景】
{COMPANY_PROFILE}

【输出要求】
1. 推荐语言：{preferred_lang or '根据国家自动选择'}
2. 邮件主题：[吸引人且个性化]
3. 正文（150-250词）：
   - 开头：用背调中了解到的客户具体情况做引入（不要泛泛的"we are a leading supplier..."）
   - 中间：精准描述我们能提供的价值（基于客户痛点）
   - 结尾：明确呼吁行动
4. 跟进计划：3天后/1周后/2周后的跟进要点

请直接输出完整邮件内容。"""

    return prompt


def batch_generate_replies(analysis_results, top_n=20):
    """
    批量为Top N客户生成回复草稿
    """
    replies = []
    for _, row in analysis_results.head(top_n).iterrows():
        company = row.get("company_name", "未知")
        if not company or len(str(company)) < 3:
            company = row.get("contact_person", "未知客户")

        ai_summary = str(row.get("ai_report_summary", "") or "").strip()
        summary = ai_summary or (
            f"国家：{row.get('country', '')} | "
            f"已购产品：{row.get('main_product', '')} | "
            f"评分：{row.get('score', 0)}分 | "
            f"分类：{row.get('classification', '')} | "
            f"加分：{row.get('bonus_items', '')}"
        )

        reply = generate_reply(
            customer_name=str(company),
            country=str(row.get("country", "")),
            contact_person=str(row.get("contact_person", "")),
            back_investigation_summary=summary,
            score=row.get("score", 0),
            classification=row.get("classification", "C"),
            key_insight=str(row.get("main_product", ""))[:30],
        )
        replies.append(reply)

    return replies


if __name__ == "__main__":
    # 演示
    demo_reply = generate_reply(
        customer_name="Al Khaznah Tannery",
        country="阿联酋",
        contact_person="Ashley Gould",
        back_investigation_summary="LWG金牌制革厂，ROX汽车项目签约，政府全资，采购活跃度高",
        score=85,
        classification="A",
        key_insight="ROX automotive project",
    )
    print("===== 样例回复 =====")
    for k, v in demo_reply.items():
        print(f"{k}: {v}")
