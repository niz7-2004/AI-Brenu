"""
AI Background Check + Reply Generation Pipeline
Usage:
  python ai_pipeline/main.py
  python ai_pipeline/main.py --input input/待背调客户.xlsx --top 10
  # 在 .env 设好 ANTHROPIC_API_KEY 后：
  python ai_pipeline/main.py --run-ai
"""
import os
import sys
import json
import argparse
from config import OUTPUT_DIR

# Fix Windows console encoding
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except:
        pass

os.makedirs(OUTPUT_DIR, exist_ok=True)


def step1_load_data(filepath=None, sheets=None):
    """步骤1：加载和准备客户数据"""
    print("\n" + "=" * 60)
    print("STEP 1: 加载客户数据")
    print("=" * 60)
    from data_loader import load_and_prepare
    customers = load_and_prepare(filepath=filepath, sheets=sheets)
    return customers


def step2_analyze(customers):
    """步骤2：客户分层+评分+排序"""
    print("\n" + "=" * 60)
    print("STEP 2: 客户分层与评分排序")
    print("=" * 60)
    from analyzer import analyze_customers, export_to_excel
    results = analyze_customers(customers)

    # 导出分析结果
    excel_path = os.path.join(OUTPUT_DIR, "客户分析结果.xlsx")
    export_to_excel(results, excel_path)

    # 显示摘要
    print("\n--- Top 10 客户 ---")
    for _, row in results.head(10).iterrows():
        display_name = row.get("company_name") or row.get("contact_person") or "未知客户"
        comp = str(display_name)[:30] if str(display_name) != "nan" else "未知客户"
        batch = row.get('batch', '')
        print(f"  {row['rank']}. [{row['classification']}] {row['country']:8s} | "
              f"{comp:30s} | {row['score']:3d}pts | {batch}")

    # 保存CSV供后续使用
    csv_path = os.path.join(OUTPUT_DIR, "客户分析结果.csv")
    results.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"\n[SAVE] CSV: {csv_path}")

    return results


def step3_generate_prompts(results, top_n=20, batch_size=5):
    """步骤3：生成AI背调提示词（分批输出）"""
    print("\n" + "=" * 60)
    print("STEP 3: 生成AI背调提示词")
    print("=" * 60)
    from prompt_generator import generate_background_prompt
    from data_loader import prepare_customer_record

    total = min(len(results), top_n)
    prompts_file = os.path.join(OUTPUT_DIR, "背调提示词.json")

    all_prompts = []
    for i, (_, row) in enumerate(results.head(total).iterrows()):
        rec = prepare_customer_record(row)
        prompt = generate_background_prompt(rec)
        all_prompts.append({
            "index": i + 1,
            "company": rec.get("company_name", "未知")[:50],
            "country": rec.get("country", ""),
            "classification": row.get("classification", ""),
            "score": int(row.get("score", 0)),
            "prompt": prompt,
        })

        if (i + 1) % batch_size == 0 or i == total - 1:
            print(f"  [{(i//batch_size)*batch_size+1}-{i+1}/{total}] 提示词已生成")

    with open(prompts_file, "w", encoding="utf-8") as f:
        json.dump(all_prompts, f, ensure_ascii=False, indent=2)

    print(f"[SAVE] 全部{len(all_prompts)}个提示词 -> {prompts_file}")

    # 同时生成独立文本文件（方便复制粘贴给AI）
    txt_dir = os.path.join(OUTPUT_DIR, "背调提示词_独立文件")
    os.makedirs(txt_dir, exist_ok=True)
    for p in all_prompts[:total]:
        filename = f"{p['index']:03d}_{p['company'][:30].replace('/','_').replace(' ','_')}.txt"
        filepath = os.path.join(txt_dir, filename)
        with open(filepath, "w", encoding="utf-8") as f:
            f.write(p["prompt"])
    print(f"[SAVE] 独立提示词文件 -> {txt_dir}/")

    return all_prompts


def step4_collect_info(results, top_n=20, retries=1):
    """步骤4：AI 联网搜集客户资料（公司/电话/邮箱/网站/地址/社媒…）"""
    print("\n" + "=" * 60)
    print("STEP 4: AI 联网搜集客户资料")
    print("=" * 60)
    from info_collector import run_collection

    return run_collection(results, top_n=top_n, retries=retries)


def step5_generate_replies(results, top_n=20):
    """步骤4：基于分析结果生成回复草稿"""
    print("\n" + "=" * 60)
    print("STEP 5: 生成客户回复草稿")
    print("=" * 60)
    from reply_generator import batch_generate_replies

    replies = batch_generate_replies(results, top_n=top_n)

    # 导出
    reply_file = os.path.join(OUTPUT_DIR, "客户回复草稿.json")
    with open(reply_file, "w", encoding="utf-8") as f:
        json.dump(replies, f, ensure_ascii=False, indent=2)

    # 导出CSV
    import pandas as pd
    reply_df = pd.DataFrame(replies)
    reply_csv = os.path.join(OUTPUT_DIR, "客户回复草稿.csv")
    reply_df.to_csv(reply_csv, index=False, encoding="utf-8-sig")

    print(f"[SAVE] {len(replies)} 封回复草稿 -> {reply_file}")
    print(f"[SAVE] CSV -> {reply_csv}")

    return replies


def step5_export_table(results, collected=None):
    """步骤5：导出客户资料搜集表（分组+日期+搜集到的资料+员工评分）"""
    print("\n" + "=" * 60)
    print("STEP 5: 导出客户资料搜集表")
    print("=" * 60)
    from format_export import export_collection_table

    out_path = os.path.join(OUTPUT_DIR, "客户资料搜集表.xlsx")
    export_collection_table(results, collected, out_path)
    if collected is None:
        print("  [提示] 本次未运行 --run-ai，搜集列为空；加 --run-ai 后AI会联网把资料填进去。")
    print(f"[SAVE] 客户资料搜集表 -> {out_path}")
    return out_path


def step6_summary(results, collected=None):
    """输出执行总结"""
    print("\n" + "=" * 60)
    print("STEP 6: 执行总结")
    print("=" * 60)

    a_count = len(results[results["classification"] == "A"])
    b_count = len(results[results["classification"] == "B"])
    c_count = len(results[results["classification"] == "C"])

    found_note = ""
    if collected is not None and "collected_found" in collected.columns:
        got = (collected["collected_found"].astype(str).str.lower().isin(["yes", "ambiguous"])).sum()
        found_note = f"\n  联网搜集：{len(collected)} 个客户中 {got} 个找到了公开资料"

    summary = f"""
========================================
  佰雷诺工业技术 — AI 客户资料搜集 执行总结
========================================
总客户数: {len(results)}
  A类(大公司): {a_count}
  B类(小公司): {b_count}
  C类(个人买家): {c_count}{found_note}

产出文件:
  {os.path.join(OUTPUT_DIR, '客户资料搜集表.xlsx')}  — 最终交付表(分组+日期+联网搜集到的资料+员工评分)
  {os.path.join(OUTPUT_DIR, '客户分析结果.xlsx')}    — 分层+评分+号码识别

下一步:
  1. 员工常规操作：替换 input/待背调客户.xlsx 后运行 .venv/bin/python 开始背调.py --run-ai
  2. AI 会联网把每个客户的公司/电话/网站/地址/社媒等公开资料填进 客户资料搜集表.xlsx
  3. 录入时尽量带上国家/公司名，搜得更准（只给个人手机号往往查不到）
========================================
"""
    print(summary)

    summary_file = os.path.join(OUTPUT_DIR, "执行总结.txt")
    with open(summary_file, "w", encoding="utf-8") as f:
        f.write(summary)
    print(f"[SAVE] 总结 -> {summary_file}")


def main():
    parser = argparse.ArgumentParser(
        description="AI背调+回复生成流水线",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--input", type=str, default=None, help="客户Excel路径；不填则读取 input/待背调客户.xlsx，找不到再读 意向客户表.xlsx")
    parser.add_argument("--sheets", type=str, default=None, help="只读取指定Sheet，多个用英文逗号分隔；不填则读取全部Sheet")
    parser.add_argument("--top", type=int, default=20, help="处理前N个客户（默认20）")
    parser.add_argument("--export-only", action="store_true", help="仅导出已有数据")
    parser.add_argument("--skip-prompts", action="store_true", help="跳过提示词生成")
    parser.add_argument("--run-ai", action="store_true", help="调用AI接口生成背调报告（需要AI_API_KEY）")
    parser.add_argument("--ai-retries", type=int, default=1, help="AI接口失败重试次数（默认1）")
    args = parser.parse_args()

    print("=" * 60)
    print("  佰雷诺工业技术 — AI背调+回复生成流水线")
    print("=" * 60)
    print("日常流程：放入客户Excel -> 分层排序 -> 生成背调提示词 -> 可选调用AI自动背调 -> 生成回复草稿")
    print("提示：未加 --run-ai 时不会调用AI接口，也不会消耗额度。")

    # Step 1: 加载数据
    sheets = [s.strip() for s in args.sheets.split(",") if s.strip()] if args.sheets else None
    customers = step1_load_data(filepath=args.input, sheets=sheets)
    if customers is None:
        print("[ERROR] 无法加载数据，请检查数据源路径")
        return

    # Step 2: 分析
    results = step2_analyze(customers)

    if args.export_only:
        step5_export_table(results, collected=None)
        step6_summary(results, collected=None)
        print("\n仅导出模式完成：已生成客户分析结果。")
        return

    # Step 3: 生成背调提示词
    if not args.skip_prompts:
        step3_generate_prompts(results, top_n=args.top)

    # Step 4: AI 联网搜集客户资料（默认不调用，加 --run-ai 才联网）
    collected = None
    if args.run_ai:
        try:
            collected = step4_collect_info(results, top_n=args.top, retries=args.ai_retries)

            # 根据搜集结果重新评分
            from analyzer import rescore_with_collected
            for idx, row in results.iterrows():
                if collected is not None and idx < len(collected):
                    collected_row = collected.iloc[idx]
                    new_score = rescore_with_collected(collected_row, collected_row)
                    results.at[idx, "score"] = new_score

            # 重新排序
            results["rank"] = range(1, len(results) + 1)
            results = results.sort_values("score", ascending=False).reset_index(drop=True)
            results["rank"] = range(1, len(results) + 1)

            print(f"\n✓ 根据搜集结果重新评分完成")

        except RuntimeError as exc:
            print(f"\n[ERROR] 资料搜集未完成: {exc}")
            print("[HINT] 在项目根目录 .env 写入 ANTHROPIC_API_KEY=你的key 后，运行: .venv/bin/python 开始背调.py --top 5 --run-ai")
            return

    # Step 5: 导出客户资料搜集表
    step5_export_table(results, collected=collected)

    # Step 5.5: 为满 60 分的客户生成深度报告
    if args.run_ai and collected is not None:
        from deep_report_generator import generate_deep_report
        from pathlib import Path

        deep_report_dir = Path(OUTPUT_DIR) / "深度开发画像"
        deep_report_dir.mkdir(exist_ok=True)

        deep_count = 0
        for idx, row in results.iterrows():
            score = row.get("score", 0)
            if score >= 60:
                deep_count += 1
                company_name = row.get("company_name", "未命名客户")[:30].replace("/", "_").replace(" ", "_")
                safe_name = "".join(c if c.isalnum() or c in "_-中文" else "_" for c in company_name)
                report_path = deep_report_dir / f"{safe_name}_深度开发画像.xlsx"

                try:
                    if idx < len(collected):
                        collected_row = collected.iloc[idx]
                        generate_deep_report(row, collected_row, str(report_path))
                        print(f"  ✓ {company_name}: 深度报告已生成")
                except Exception as e:
                    print(f"  ✗ {company_name}: 深度报告生成失败 - {e}")

        if deep_count > 0:
            print(f"\n✓ 为 {deep_count} 个客户生成了深度报告，保存在 {deep_report_dir}/")

    # Step 6: 总结
    step6_summary(results, collected=collected)

    print("\n执行完毕。请查看 ai_pipeline/output/客户资料搜集表.xlsx")


if __name__ == "__main__":
    main()
