r"""
数据加载模块 v2 — 通用 Excel → pipeline 连接层

使用方法：
  1. 把意向客户表.xlsx 放到 D:\project\
  2. 在 config.py 的 COLUMN_MAP 里声明「你的列名 → pipeline 字段」
  3. 运行 main.py

列名映射规则：
  - COLUMN_MAP 里找得到的 → 映射到 pipeline 内部字段
  - COLUMN_MAP 里找不到但列名和内部字段同名 → 直接匹配
  - 都匹配不上的 → 作为额外字段保留（不会丢数据）
"""
import pandas as pd
import os
from pathlib import Path
from config import (
    USER_DATA_FILE, USER_DATA_SHEETS, COLUMN_MAP,
    MIN_REQUIRED_FIELDS, CSV_EXPORTS, FINAL_TABLE, OUTPUT_DIR,
    LEGACY_INPUT_FILE,
)

# pipeline 全部内部字段清单
ALL_INTERNAL_FIELDS = [
    "country", "product_category", "product_sub", "industry",
    "company_name", "contact_person", "email", "phone", "address",
    "main_product", "transaction_date", "transaction_amount",
    "notes", "source_year", "source_table",
]


def _build_reverse_map():
    """
    构建反向映射：给定一个内部字段名，返回用户可能用的列名列表。
    用于生成缺失字段提示。
    """
    rev = {}
    for user_col, internal_col in COLUMN_MAP.items():
        rev.setdefault(internal_col, []).append(user_col)
    return rev


def _map_columns(df: pd.DataFrame, sheet_name: str = "") -> pd.DataFrame:
    """
    将用户 Excel 的列名映射为 pipeline 内部字段名。

    优先级：
      1. COLUMN_MAP 显式映射
      2. 列名本身就在 ALL_INTERNAL_FIELDS 中（同名直接用）
      3. 都不匹配 → 保留原始列名作为附加字段

    返回：列名已标准化的 DataFrame + 映射报告
    """
    reverse_map = _build_reverse_map()
    rename = {}
    extra_cols = []

    for col in df.columns:
        col_str = str(col).strip()
        if col_str in COLUMN_MAP:
            # 显式映射
            rename[col] = COLUMN_MAP[col_str]
        elif col_str in ALL_INTERNAL_FIELDS:
            # 已同名，不重命名
            pass
        else:
            # 未识别，保留为附加字段
            extra_cols.append(col_str)

    if rename:
        df = df.rename(columns=rename)

    # 检测重名列（用户两个不同列映射到了同一个内部字段）
    dupes = df.columns[df.columns.duplicated()].tolist()
    if dupes:
        print(f"  [WARN] 列名冲突：以下字段有多列映射到了同一目标 -> {dupes}")
        # 合并同名列为第一列的值
        for d in dupes:
            cols = [c for c in df.columns if c == d]
            if len(cols) > 1:
                # 保留第一个非空值
                df[d] = df[cols[0]].fillna(df[cols[1]])
                df = df.drop(columns=cols[1:])

    # 补全缺失的内部字段（填空值）
    for field in ALL_INTERNAL_FIELDS:
        if field not in df.columns:
            df[field] = ""

    return df


def _validate_and_report(df: pd.DataFrame) -> pd.DataFrame:
    """
    验证必需字段，报告数据质量，过滤无效行。
    """
    total = len(df)

    # 统计每个内部字段的填充率
    print(f"\n  📊 字段填充率 ({total} 行)：")
    for field in ALL_INTERNAL_FIELDS:
        filled = df[field].notna().sum() - (df[field] == "").sum()
        pct = filled / total * 100 if total > 0 else 0
        marker = "✅" if pct >= 80 else ("⚠️" if pct >= 30 else "❌")
        if filled > 0:
            print(f"     {marker} {field}: {filled}/{total} ({pct:.0f}%)")

    # 检查必需字段
    missing_required = [req for req in MIN_REQUIRED_FIELDS if req not in df.columns]
    if missing_required:
        print(f"\n  [ERROR] 缺少必需字段: {missing_required}")
        print(f"          请在 COLUMN_MAP 中添加字段映射。支持字段: {', '.join(ALL_INTERNAL_FIELDS)}")
        return None

    # 过滤：必需字段全为空的行
    mask_valid = pd.Series(True, index=df.index)
    for req in MIN_REQUIRED_FIELDS:
        col = df[req]
        mask_valid = mask_valid & (
            col.notna() & (col.astype(str).str.strip() != "") & (col.astype(str).str.strip() != "nan")
        )

    valid_count = mask_valid.sum()
    skipped = total - valid_count

    if skipped > 0:
        print(f"\n  [WARN] 过滤掉 {skipped} 行（{', '.join(MIN_REQUIRED_FIELDS)} 任一为空）")
        df = df[mask_valid].copy()

    if len(df) == 0:
        print("\n  [ERROR] 没有可处理的有效客户。请至少填写姓名/联系人和电话。")
        return None

    print(f"  [OK] 有效数据: {len(df)} 行")
    return df


def load_user_data(filepath=None, sheets=None):
    """
    主入口：加载用户的 Excel 数据。

    参数：
      filepath: Excel 文件路径（默认用 config.USER_DATA_FILE）
      sheets:   Sheet 名列表（默认用 config.USER_DATA_SHEETS，None=全部）

    返回：
      标准化的客户 DataFrame（列名 = pipeline 内部字段）
    """
    path = str(filepath or USER_DATA_FILE)

    if not os.path.exists(path):
        print(f"\n{'='*60}")
        print(f"[ERROR] 数据文件未找到: {path}")
        print(f"        员工日常用法：把 Excel 改名为 待背调客户.xlsx 后放进 input/ 文件夹")
        print(f"        临时用法：python ai_pipeline/main.py --input 你的文件.xlsx")
        print(f"{'='*60}")
        return None

    print(f"\n{'='*60}")
    print(f"读取数据源: {path}")
    print(f"{'='*60}")

    # 确定要读哪些 sheet
    xls = pd.ExcelFile(path)
    available_sheets = xls.sheet_names
    print(f"  可用 Sheet: {available_sheets}")

    sheets_to_read = sheets or available_sheets
    # 过滤掉不存在的 sheet 名
    sheets_to_read = [s for s in sheets_to_read if s in available_sheets]
    if not sheets_to_read:
        print(f"  ❌ 没有可读取的 Sheet（配置了 {sheets}，实际有 {available_sheets}）")
        return None

    print(f"  读取 Sheet: {sheets_to_read}")

    # 逐个 sheet 读取 + 映射
    all_dfs = []
    for sheet in sheets_to_read:
        df = pd.read_excel(path, sheet_name=sheet)
        print(f"\n  📋 [{sheet}] 原始: {df.shape[0]} 行 × {df.shape[1]} 列 -> {list(df.columns)}")
        df = _map_columns(df, sheet_name=sheet)
        df["source_table"] = sheet  # 标记来源
        all_dfs.append(df)

    # 合并所有 sheet
    result = pd.concat(all_dfs, ignore_index=True)
    print(f"\n  🔗 合并后: {len(result)} 行")

    # 去重（按联系人+电话）
    result["_dedup_key"] = (
        result["contact_person"].fillna("").astype(str).str.strip()
        + "_"
        + result["phone"].fillna("").astype(str).str.strip()
    )
    result["_dedup_key"] = result["_dedup_key"].str.lower().str.replace(r"[^\w\d_]", "", regex=True)
    before = len(result)
    result = result.drop_duplicates(subset="_dedup_key", keep="first")
    result = result.drop(columns=["_dedup_key"])
    if before > len(result):
        print(f"  🔄 去重: {before} → {len(result)} 行（按 联系人+电话）")

    # 验证
    result = _validate_and_report(result)
    if result is None:
        return None

    print(f"\n{'='*60}")
    print(f"[OK] 数据加载完成: {len(result)} 条有效记录")
    print(f"{'='*60}")
    return result


# ============================================================
# 兼容旧接口（保留 load_final_table / extract_customer_list）
# ============================================================

def load_final_table():
    """加载最终整理表（旧数据源，390行）"""
    path = FINAL_TABLE
    if not os.path.exists(path):
        print(f"[WARN] 最终整理表未找到: {path}")
        return None
    df = pd.read_excel(path, sheet_name="按国家")
    print(f"[LOAD] 最终整理表: {len(df)} rows, {len(df.columns)} cols")
    return df


def extract_customer_list(df):
    """从旧格式DataFrame中提取去重客户列表"""
    if df is None:
        return None
    result = df.copy()
    result["dedup_key"] = result.iloc[:, 5].fillna("").astype(str).str.strip()
    mask_no_company = result["dedup_key"].str.len() < 3
    result.loc[mask_no_company, "dedup_key"] = (
        result.iloc[:, 6].fillna("").astype(str) + "_" + result.iloc[:, 7].fillna("").astype(str)
    ).str.strip()
    result["dedup_key"] = result["dedup_key"].str.lower().str.replace(r"[^\w\d_]", "", regex=True)
    deduped = result.drop_duplicates(subset="dedup_key", keep="first").copy()
    print(f"[DEDUP] {len(result)} rows -> {len(deduped)} unique customers")
    return deduped


def prepare_customer_record(row):
    """
    将一行客户数据转换为结构化的字典，供后续分析使用。
    支持旧格式（按列位置）和新格式（内部字段名）。
    """
    record = {}
    for field in ALL_INTERNAL_FIELDS:
        if field in row.index:
            val = row[field]
            record[field] = str(val) if pd.notna(val) and str(val) != "nan" else ""
        else:
            record[field] = ""

    return record


def load_and_prepare(filepath=None, sheets=None):
    """
    load_and_prepare() — 自动选择数据源：
      1. 如果传入 filepath，读取该文件
      2. 否则优先读取 input/待背调客户.xlsx
      3. 如果新入口不存在，回退读取根目录 意向客户表.xlsx
      4. 最后才回退到旧数据源 FINAL_TABLE
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if filepath:
        return load_user_data(filepath=filepath, sheets=sheets)

    # 优先读新入口
    if os.path.exists(USER_DATA_FILE):
        customers = load_user_data(filepath=USER_DATA_FILE, sheets=sheets)
        if customers is not None and len(customers) > 0:
            return customers
        print("[INFO] input/待背调客户.xlsx 数据为空，尝试回退到旧入口...")

    # 兼容旧入口
    if os.path.exists(LEGACY_INPUT_FILE):
        customers = load_user_data(filepath=LEGACY_INPUT_FILE, sheets=sheets)
        if customers is not None and len(customers) > 0:
            return customers
        print("[INFO] 意向客户表.xlsx 数据为空，尝试回退到旧数据源...")

    # 回退到旧数据源
    df = load_final_table()
    if df is not None:
        customers = extract_customer_list(df)
        return customers

    return None


# ============================================================
# 自检
# ============================================================
if __name__ == "__main__":
    print("=" * 60)
    print("  数据加载层自检")
    print("=" * 60)
    customers = load_and_prepare()
    if customers is not None:
        print(f"\n样例客户记录:")
        for i, row in customers.head(3).iterrows():
            rec = prepare_customer_record(row)
            print(f"  [{rec.get('country','?')}] {rec.get('company_name','?')[:40]} | "
                  f"{rec.get('contact_person','?')[:20]} | {rec.get('main_product','?')[:30]}")
        print(f"\n✅ 自检通过，共 {len(customers)} 条记录就绪")
    else:
        print("\n❌ 未能加载任何数据")
