"""
号码识别（免费、离线）——用 Google libphonenumber 识别电话号码的：
  归属地区、运营商、号码类型（手机/固话/VoIP）、是否有效。
查不出名字（那需要付费查人库），但能填真实字段并标出可疑的 VoIP/假号。
"""
import re

try:
    import phonenumbers
    from phonenumbers import carrier, geocoder
    _AVAILABLE = True
except ImportError:  # 没装 phonenumbers 时优雅降级
    _AVAILABLE = False

_TYPE_ZH = {
    0: "固话", 1: "手机", 2: "手机/固话", 3: "免费电话", 4: "付费电话",
    5: "共享付费", 6: "网络电话(VoIP)", 7: "个人号码", 8: "寻呼机",
    9: "通用接入号", 10: "语音信箱", 99: "未知类型",
}


def _try_parse(raw):
    """解析号码；针对墨西哥 +52 1 XXXXXXXXXX 老格式去掉多余的 1 后重试。"""
    p = phonenumbers.parse(raw, None)
    if phonenumbers.is_valid_number(p):
        return p
    digits = re.sub(r"\D", "", raw)
    # 墨西哥 WhatsApp 老格式：52 + 1 + 10位 → 去掉那个 1
    if digits.startswith("521") and len(digits) == 13:
        p2 = phonenumbers.parse("+52" + digits[3:], None)
        if phonenumbers.is_valid_number(p2):
            return p2
    return p


def enrich_phone(phone):
    """
    返回 dict：
      valid, region(中文地区), carrier(运营商), type(中文号码类型),
      e164(标准格式), summary(一句话中文汇总), suspicious(是否可疑)
    """
    empty = {"valid": False, "region": "", "carrier": "", "type": "",
             "e164": "", "summary": "", "suspicious": False}
    raw = str(phone or "").strip()
    if not raw or not _AVAILABLE:
        return empty
    try:
        p = _try_parse(raw)
    except Exception:
        return {**empty, "summary": "号码格式无法解析"}

    valid = phonenumbers.is_valid_number(p)
    region = geocoder.description_for_number(p, "zh") or ""
    car = carrier.name_for_number(p, "en") or ""
    ntype = phonenumbers.number_type(p)
    type_zh = _TYPE_ZH.get(ntype, "未知类型")
    e164 = phonenumbers.format_number(p, phonenumbers.PhoneNumberFormat.E164) if valid else ""
    suspicious = (ntype == 6) or (not valid)  # VoIP 或 无效号 → 可疑

    parts = []
    if region:
        parts.append(region)
    if car:
        parts.append(car)
    parts.append(type_zh)
    parts.append("有效" if valid else "号码无效/格式异常")
    if ntype == 6:
        parts.append("⚠️疑似网络号")
    summary = " · ".join(parts)

    return {"valid": valid, "region": region, "carrier": car, "type": type_zh,
            "e164": e164, "summary": summary, "suspicious": suspicious}


if __name__ == "__main__":
    for n in ["+52 1 845 108 0774", "+1 512 415 0872", "+971 50 993 8812", "+86 138 0013 8000"]:
        print(n, "->", enrich_phone(n)["summary"])
