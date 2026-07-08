"""
深度开发画像报告生成器
为满 60 分的客户生成详细深度报告（按模版格式）
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime


def generate_deep_report(customer_row, collected_row, output_path):
    """
    根据客户数据和搜集结果生成深度开发画像报告。

    参数：
    - customer_row: 原始客户行数据
    - collected_row: 搜集的客户资料
    - output_path: 输出文件路径
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "深度开发画像报告"

    # 样式定义
    title_font = Font(name="等线", size=14, bold=True, color="1F2937")
    header_font = Font(name="等线", size=11, bold=True, color="1F2937")
    field_font = Font(name="等线", size=11, color="1F2937")
    normal_font = Font(name="等线", size=10, color="111827")

    title_fill = PatternFill(start_color="DCE9F5", end_color="DCE9F5", fill_type="solid")
    header_fill = PatternFill(start_color="EAF2F8", end_color="EAF2F8", fill_type="solid")
    field_fill = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")

    border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    # 设置列宽
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 50
    ws.column_dimensions["D"].width = 2

    # 标题
    ws.merge_cells("B1:C1")
    title_cell = ws["B1"]
    company_name = collected_row.get("collected_biz_name", customer_row.get("company_name", "未命名客户"))
    title_cell.value = f"{company_name} - 大客户深度开发画像报告"
    title_cell.font = title_font
    title_cell.fill = title_fill
    title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 25

    # 摘要行
    ws.merge_cells("B2:C2")
    summary_cell = ws["B2"]
    score = customer_row.get("score", 60)
    found = collected_row.get("collected_found", "no")
    today = datetime.now().strftime("%Y年%-m月%-d日" if "%" not in "%Y年%-m月%-d日" else "%Y年%m月%d日")
    summary_cell.value = f"调研日期: {today} | 信息完整度: 较好 | 综合评分: {score}/100"
    summary_cell.font = normal_font
    summary_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # 空行
    ws.row_dimensions[3].height = 8

    # 一、公司基础信息
    current_row = 4
    ws.merge_cells(f"B{current_row}:C{current_row}")
    section_cell = ws[f"B{current_row}"]
    section_cell.value = "一、公司基础信息"
    section_cell.font = header_font
    section_cell.fill = header_fill
    ws.row_dimensions[current_row].height = 20
    current_row += 1

    # 表头
    ws[f"B{current_row}"].value = "字段"
    ws[f"C{current_row}"].value = "内容"
    for col in ["B", "C"]:
        cell = ws[f"{col}{current_row}"]
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[current_row].height = 18
    current_row += 1

    # 基础信息字段
    info_fields = [
        ("公司全称", "collected_biz_name"),
        ("注册国家", "collected_country"),
        ("成立年份", "collected_founded_year"),
        ("创始人", "collected_founder"),
        ("经营状态", "collected_biz_type"),
        ("注册地址", "collected_address"),
        ("官方网站", "collected_website"),
        ("员工人数", "collected_size"),
        ("公司类型", "collected_is_company"),
        ("CEO/负责人", "collected_contact_person"),
        ("主要产品", "collected_main_products"),
        ("电话", "collected_company_phone"),
        ("邮箱", "collected_company_email"),
    ]

    for field_name, field_key in info_fields:
        value = collected_row.get(field_key, "") or customer_row.get(field_key, "") or "-"
        if not value or value == "-" or value == "":
            value = "-"

        ws[f"B{current_row}"].value = field_name
        ws[f"C{current_row}"].value = str(value)

        for col in ["B", "C"]:
            cell = ws[f"{col}{current_row}"]
            cell.font = normal_font
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if col == "B":
                cell.fill = field_fill

        ws.row_dimensions[current_row].height = 18
        current_row += 1

    # 空行
    current_row += 1

    # 二、产品与需求分析
    ws.merge_cells(f"B{current_row}:C{current_row}")
    section_cell = ws[f"B{current_row}"]
    section_cell.value = "二、产品与需求分析"
    section_cell.font = header_font
    section_cell.fill = header_fill
    ws.row_dimensions[current_row].height = 20
    current_row += 1

    product_data = [
        ("产品兴趣", "collected_product_interest"),
        ("采购意愿", "collected_man_reason"),
        ("社交媒体", "collected_social_media_list"),
        ("供应商信息", "collected_suppliers"),
        ("采购记录", "collected_china_purchase_annual"),
        ("中国供应商", "collected_china_suppliers"),
    ]

    for field_name, field_key in product_data:
        value = collected_row.get(field_key, "") or "-"
        if not value or value == "-" or value == "":
            value = "-"

        ws[f"B{current_row}"].value = field_name
        ws[f"C{current_row}"].value = str(value)

        for col in ["B", "C"]:
            cell = ws[f"{col}{current_row}"]
            cell.font = normal_font
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if col == "B":
                cell.fill = field_fill

        ws.row_dimensions[current_row].height = 18
        current_row += 1

    # 空行
    current_row += 1

    # 三、综合评估
    ws.merge_cells(f"B{current_row}:C{current_row}")
    section_cell = ws[f"B{current_row}"]
    section_cell.value = "三、综合评估"
    section_cell.font = header_font
    section_cell.fill = header_fill
    ws.row_dimensions[current_row].height = 20
    current_row += 1

    # MAN 分析
    man_score = collected_row.get("collected_man", "man")
    man_reason = collected_row.get("collected_man_reason", "根据搜集的公开信息判断")

    ws[f"B{current_row}"].value = "MAN 评分"
    ws[f"C{current_row}"].value = f"{man_score} ({man_reason})"
    for col in ["B", "C"]:
        cell = ws[f"{col}{current_row}"]
        cell.font = normal_font
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        if col == "B":
            cell.fill = field_fill
    ws.row_dimensions[current_row].height = 18
    current_row += 1

    # 综合评分
    ws[f"B{current_row}"].value = "综合评分"
    ws[f"C{current_row}"].value = f"{int(score)}/100"
    for col in ["B", "C"]:
        cell = ws[f"{col}{current_row}"]
        cell.font = normal_font
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        if col == "B":
            cell.fill = field_fill
    ws.row_dimensions[current_row].height = 18
    current_row += 1

    # 信息来源
    sources = collected_row.get("collected_sources", "")
    if sources and sources != "-":
        ws[f"B{current_row}"].value = "信息来源"
        ws[f"C{current_row}"].value = str(sources)[:500]  # 限制长度
        for col in ["B", "C"]:
            cell = ws[f"{col}{current_row}"]
            cell.font = normal_font
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if col == "B":
                cell.fill = field_fill
        ws.row_dimensions[current_row].height = 18

    # 保存
    wb.save(output_path)
    return output_path
