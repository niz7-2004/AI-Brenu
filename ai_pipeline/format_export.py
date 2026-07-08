"""
导出「客户资料搜集表」。

核心：把 AI 联网搜集到的客户资料填进表格——公司名、业务类型、电话、邮箱、网站、
地址、社媒、简介、来源。按 A/B/C 分组、组内按日期排序，员工评分放最后。
不再放 suggested_reply / 长报告——本程序的目的就是搜集客户资料。
"""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from phone_enrich import enrich_phone

GROUP_LABELS = {
    "A": "a 实际可详细背调组",
    "B": "b 实际可初步背调组",
    "C": "c 实际难以背调组",
}
GROUP_ORDER = ["A", "B", "C"]

# 表格列： (表头, 取值函数)。取值函数接收 (row, collected) 两个 dict。
_FOUND_ZH = {"yes": "✅ 已找到", "ambiguous": "⚠️ 多个候选", "no": "❌ 未找到", "": "❌ 未找到"}


def _subject(row):
    company = str(row.get("company_name", "") or "").strip()
    if company and company.lower() != "nan" and len(company) >= 2:
        return company
    contact = str(row.get("contact_person", "") or "").strip()
    if contact and contact.lower() != "nan":
        return contact
    return "未知客户"


def _date_str(row):
    raw = row.get("transaction_date", "")
    if raw is None or str(raw).strip() == "" or str(raw).lower() == "nan":
        return ""
    d = pd.to_datetime(raw, errors="coerce")
    return "" if pd.isna(d) else d.strftime("%Y-%m-%d")


def _phone_id(row):
    s = str(row.get("phone_summary", "") or "").strip()
    if s:
        return s
    try:
        return enrich_phone(row.get("phone", ""))["summary"]
    except Exception:
        return ""


# 列定义： (表头, key, 宽度)  —— c_ 开头表示来自联网搜集
COLUMNS = [
    ("分组", "_group", 16),
    ("主体（原始）", "_subject", 20),
    ("日期", "_date", 12),
    ("号码识别", "_phone_id", 22),
    ("是否找到", "c_found", 12),
    ("公司/业务名", "c_biz_name", 26),
    ("业务类型", "c_biz_type", 16),
    ("国家", "c_country", 12),
    ("城市", "c_city", 14),
    ("电话", "c_phone", 18),
    ("邮箱", "c_email", 24),
    ("网站", "c_website", 30),
    ("地址", "c_address", 34),
    ("社交媒体", "c_social", 34),
    ("规模/评分", "c_size", 16),
    ("简介", "c_summary", 40),
    ("信息来源", "c_sources", 40),
    ("员工评分", "score", 10),
]


def export_collection_table(results_df, collected_df, output_path):
    """
    results_df   : 全部客户分析结果（classification/score/transaction_date/phone...）
    collected_df : 跑过资料搜集后的结果（含 collected_* 列），可为 None
    """
    # rank -> 搜集结果
    collected_by_rank = {}
    if collected_df is not None and len(collected_df) > 0:
        for _, r in collected_df.iterrows():
            collected_by_rank[r.get("rank")] = {
                k.replace("collected_", "c_"): r[k]
                for k in r.index if str(k).startswith("collected_")
            }

    df = results_df.copy()
    df["_grp"] = df["classification"].apply(lambda c: GROUP_ORDER.index(c) if c in GROUP_ORDER else 99)
    if "transaction_date" in df.columns:
        df["_date_sort"] = pd.to_datetime(df["transaction_date"], errors="coerce")
        df = df.sort_values(["_grp", "_date_sort"], ascending=[True, False],
                            kind="stable", na_position="last")
    else:
        df = df.sort_values(["_grp", "rank"], kind="stable")

    wb = Workbook()
    ws = wb.active
    ws.title = "客户资料搜集表"

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    group_fill = PatternFill("solid", fgColor="DDEBF7")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap_top = Alignment(wrap_text=True, vertical="top")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    headers = [c[0] for c in COLUMNS]
    ws.append(headers)
    for col_idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    def cell_value(key, row, collected):
        if key == "_group":
            return ""  # 合并后单独填
        if key == "_subject":
            return _subject(row)
        if key == "_date":
            return _date_str(row)
        if key == "_phone_id":
            return _phone_id(row)
        if key == "score":
            return int(row.get("score", 0)) if pd.notna(row.get("score")) else ""
        if key == "c_found":
            return _FOUND_ZH.get(str(collected.get("c_found", "")).strip().lower(), "❌ 未找到")
        if key.startswith("c_"):
            return str(collected.get(key, "") or "").strip()
        return ""

    row_idx = 2
    group_spans = []
    for grp in GROUP_ORDER:
        block = df[df["classification"] == grp]
        if block.empty:
            continue
        start = row_idx
        for _, row in block.iterrows():
            collected = collected_by_rank.get(row.get("rank"), {})
            values = [cell_value(key, row, collected) for _, key, _ in COLUMNS]
            ws.append(values)
            for col_idx in range(1, len(COLUMNS) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = border
                key = COLUMNS[col_idx - 1][1]
                if key in ("_date", "score", "c_found", "c_country"):
                    cell.alignment = center
                else:
                    cell.alignment = wrap_top
            ws.row_dimensions[row_idx].height = 80
            row_idx += 1
        group_spans.append((GROUP_LABELS[grp], start, row_idx - 1))

    for label, start, end in group_spans:
        ws.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
        cell = ws.cell(row=start, column=1)
        cell.value = label
        cell.fill = group_fill
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for col_idx, (_, _, width) in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "E2"  # 冻结表头 + 左侧 分组/主体/日期/号码识别
    wb.save(output_path)
    return output_path
