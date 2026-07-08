"""
AI接口调用模块 — Claude(Anthropic) 后端。

环境变量（写在项目根目录 .env 即可）：
  ANTHROPIC_API_KEY  必填，Claude API Key
  ANTHROPIC_MODEL    可选，默认 claude-haiku-4-5-20251001

示例：
  python3 main.py --top 5 --run-ai
"""
import json
import re
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

from config import (
    AI_API_KEY,
    AI_MAX_TOKENS,
    AI_MODEL,
    AI_REPORTS_DIR,
    AI_TEMPERATURE,
    AI_TIMEOUT_SECONDS,
    AI_WEB_SEARCH,
    AI_WEB_SEARCH_MAX_USES,
    OUTPUT_DIR,
)
from data_loader import prepare_customer_record
from prompt_generator import generate_background_prompt


SYSTEM_PROMPT = """你是一个谨慎的B2B客户背景调查分析员。
请基于客户提供的信息（公司名、联系人、电话、邮箱、国家、产品等）进行背景调查分析。
只基于公开信息和用户提供的信息做判断；找不到的信息写“未找到公开信息”或“无法确认”。
不要编造注册号、营收、员工数、联系人经历、采购记录或风险结论。
当一个名字对应多个不同主体、无法确定是哪一个时，要说明这点并列出最可能的候选，不要硬填。
输出中文 Markdown 报告，保留清晰表格和“推断依据”。
"""

# Claude 专用的 system prompt（带联网搜索说明）
SYSTEM_PROMPT_CLAUDE = """你是一个谨慎的B2B客户背景调查分析员。
你可以使用 web_search 工具联网检索客户的公开信息（官网、Facebook/LinkedIn等社媒、企业注册信息、海关/行业目录、新闻）。
请先尽量联网把信息查全再下结论：用客户的公司名、联系人、电话、邮箱、国家、产品等线索组合搜索。
只基于公开信息和用户提供的信息做判断；只有联网也确实找不到时，才写“未找到公开信息”或“无法确认”。
不要编造注册号、营收、员工数、联系人经历、采购记录或风险结论；查到的信息尽量给出来源。
当一个名字对应多个不同主体、无法确定是哪一个时，要说明这点并列出最可能的候选，不要硬填。
输出中文 Markdown 报告，保留清晰表格和“推断依据”。
"""


def _slugify(value, fallback="unknown"):
    text = str(value or "").strip()
    if not text:
        text = fallback
    text = re.sub(r"[\\/:*?\"<>|]+", "_", text)
    text = re.sub(r"\s+", "_", text)
    return text[:80] or fallback


_client = None


def _get_client():
    global _client
    if _client is None:
        if not AI_API_KEY:
            raise RuntimeError(
                "未配置 Claude API Key。请在项目根目录 .env 中设置 ANTHROPIC_API_KEY，或运行时不要加 --run-ai。"
            )
        from anthropic import Anthropic
        _client = Anthropic(api_key=AI_API_KEY, timeout=AI_TIMEOUT_SECONDS)
    return _client


def _chat_completion(prompt):
    client = _get_client()

    system_prompt = SYSTEM_PROMPT_CLAUDE if AI_WEB_SEARCH else SYSTEM_PROMPT
    kwargs = dict(
        model=AI_MODEL,
        max_tokens=AI_MAX_TOKENS,
        temperature=AI_TEMPERATURE,
        system=system_prompt,
    )
    if AI_WEB_SEARCH:
        kwargs["tools"] = [{
            "type": "web_search_20250305",
            "name": "web_search",
            "max_uses": AI_WEB_SEARCH_MAX_USES,
        }]

    messages = [{"role": "user", "content": prompt}]
    resp = None
    try:
        # 服务端搜索若触发 pause_turn，则继续；最多续几轮，避免死循环。
        for _ in range(5):
            resp = client.messages.create(messages=messages, **kwargs)
            if resp.stop_reason == "pause_turn":
                messages.append({"role": "assistant", "content": resp.content})
                continue
            break
    except Exception as exc:
        raise RuntimeError(f"Claude接口请求失败: {exc}") from exc

    text = "".join(block.text for block in resp.content if getattr(block, "type", "") == "text").strip()
    searches = sum(1 for b in resp.content if getattr(b, "type", "") == "server_tool_use")
    if not text:
        raise RuntimeError(f"Claude接口返回为空: {resp.model_dump()}")
    if searches:
        print(f"    [联网搜索] 本次检索 {searches} 次")
    return text, resp.model_dump()


def _extract_brief(markdown):
    lines = []
    for raw in markdown.splitlines():
        line = raw.strip()
        if not line or line.startswith("|") or set(line) <= {"-", "|", " "}:
            continue
        if line.startswith("#"):
            continue
        lines.append(re.sub(r"[*_`>]", "", line))
        if len(" ".join(lines)) >= 260:
            break
    return " ".join(lines)[:500]


def _build_report_header(row, prompt_index):
    company = row.get("company_name") or row.get("contact_person") or "未知客户"
    return f"""# {company} — AI自动背调报告

> 生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
> 排名: {row.get("rank", prompt_index)} | 分层: {row.get("classification", "")} | 评分: {row.get("score", "")}
> 国家: {row.get("country", "")} | 联系人: {row.get("contact_person", "")}

"""


def run_background_checks(analysis_results, top_n=20, retries=1, sleep_seconds=1):
    """
    调用大模型补全 Top N 客户背景。

    返回带背调字段的 DataFrame，并写出：
      - AI背调结果.xlsx
      - AI背调结果.jsonl
      - 04-AI自动背调报告/*.md
    """
    if not AI_API_KEY:
        raise RuntimeError("未配置 AI_API_KEY。请先设置环境变量后再运行 --run-ai。")

    total = min(len(analysis_results), top_n)
    reports_dir = Path(AI_REPORTS_DIR)
    reports_dir.mkdir(parents=True, exist_ok=True)
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    jsonl_path = Path(OUTPUT_DIR) / "AI背调结果.jsonl"
    if jsonl_path.exists():
        jsonl_path.unlink()
    rows = []

    for i, (_, row) in enumerate(analysis_results.head(total).iterrows(), start=1):
        rec = prepare_customer_record(row)
        company = rec.get("company_name") or rec.get("contact_person") or "未知客户"
        print(f"  [AI] {i}/{total} {company}")
        prompt = generate_background_prompt(rec)

        last_error = ""
        report_md = ""
        raw_response = {}
        for attempt in range(retries + 1):
            try:
                report_md, raw_response = _chat_completion(prompt)
                break
            except Exception as exc:
                last_error = str(exc)
                if attempt >= retries:
                    print(f"    [FAIL] {last_error[:240]}")
                else:
                    wait = sleep_seconds * (attempt + 1)
                    print(f"    [RETRY] {last_error[:160]}，{wait}s 后重试")
                    time.sleep(wait)

        out_row = row.to_dict()
        out_row["ai_status"] = "success" if report_md else "failed"
        out_row["ai_error"] = last_error if not report_md else ""
        out_row["ai_model"] = AI_MODEL
        out_row["ai_report_summary"] = _extract_brief(report_md) if report_md else ""

        if report_md:
            filename = f"{i:03d}_{_slugify(company)}.md"
            report_path = reports_dir / filename
            full_report = _build_report_header(out_row, i) + report_md.rstrip() + "\n"
            report_path.write_text(full_report, encoding="utf-8")
            out_row["ai_report_path"] = str(report_path)
            out_row["ai_report_markdown"] = report_md
        else:
            out_row["ai_report_path"] = ""
            out_row["ai_report_markdown"] = ""

        rows.append(out_row)
        with jsonl_path.open("a", encoding="utf-8") as f:
            f.write(json.dumps({
                "index": i,
                "company": company,
                "status": out_row["ai_status"],
                "error": out_row["ai_error"],
                "report_path": out_row["ai_report_path"],
                "summary": out_row["ai_report_summary"],
                "raw_response": raw_response if report_md else {},
            }, ensure_ascii=False) + "\n")

    enriched = pd.DataFrame(rows)
    excel_path = Path(OUTPUT_DIR) / "AI背调结果.xlsx"
    export_cols = [c for c in enriched.columns if c != "ai_report_markdown"]
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        enriched[export_cols].to_excel(writer, sheet_name="AI背调结果", index=False)

    print(f"[SAVE] AI背调Excel -> {excel_path}")
    print(f"[SAVE] AI背调JSONL -> {jsonl_path}")
    print(f"[SAVE] Markdown报告 -> {reports_dir}")
    return enriched
