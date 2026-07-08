from __future__ import annotations

import json
import mimetypes
import base64
import os
import re
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import quote, unquote

import pandas as pd


ROOT = Path(__file__).resolve().parent
PROJECT_DIR = ROOT.parent

# 读取项目根目录 .env 里的 ANTHROPIC_API_KEY
try:
    from dotenv import load_dotenv
    load_dotenv(PROJECT_DIR / ".env")
    load_dotenv(PROJECT_DIR / "api.env")
except ImportError:
    pass
DATE_COLUMN_HINTS = (
    "日期",
    "时间",
    "添加",
    "创建",
    "录入",
    "登记",
    "跟进",
    "date",
    "time",
    "created",
    "added",
    "submit",
)
AI_MODEL = os.getenv("ANTHROPIC_MODEL") or os.getenv("AI_MODEL", "claude-haiku-4-5-20251001")
AI_API_KEY = os.getenv("ANTHROPIC_API_KEY", "") or os.getenv("AI_API_KEY", "")


def _json_response(handler: SimpleHTTPRequestHandler, payload: dict, status: int = 200) -> None:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def _extract_multipart_file(body: bytes, content_type: str) -> tuple[str, bytes]:
    match = re.search(r"boundary=(?P<boundary>[^;]+)", content_type)
    if not match:
      raise ValueError("缺少上传边界，请重新选择文件。")

    boundary = ("--" + match.group("boundary").strip('"')).encode("utf-8")
    for part in body.split(boundary):
        if b"Content-Disposition" not in part or b'name="file"' not in part:
            continue
        header_blob, _, file_blob = part.partition(b"\r\n\r\n")
        if not file_blob:
            continue
        file_blob = file_blob.rstrip(b"\r\n-")
        name_match = re.search(rb'filename="([^"]*)"', header_blob)
        filename = unquote(name_match.group(1).decode("utf-8", "ignore")) if name_match else "upload"
        return filename, file_blob

    raise ValueError("没有读取到上传文件。")


def _stringify(value) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        if value.time().isoformat() == "00:00:00":
            return value.date().isoformat()
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return str(value).strip()


def _normalize_date(value) -> str:
    if value is None or pd.isna(value):
        return ""
    try:
        parsed = pd.to_datetime(value, errors="coerce")
    except Exception:
        parsed = pd.NaT
    if pd.isna(parsed):
        return ""
    return parsed.date().isoformat()


def _detect_date_columns(columns: list[str]) -> list[str]:
    detected = []
    for column in columns:
        name = str(column).strip().lower()
        if any(hint in name for hint in DATE_COLUMN_HINTS):
            detected.append(str(column))
    return detected


def _read_table(filename: str, file_bytes: bytes) -> tuple[list[dict], list[str], list[str]]:
    suffix = Path(filename).suffix.lower()
    if suffix in (".xlsx", ".xls"):
        sheets = pd.read_excel(BytesIO(file_bytes), sheet_name=None, dtype=object)
        frames = []
        for sheet_name, frame in sheets.items():
            if frame.empty:
                continue
            frame = frame.dropna(how="all").copy()
            frame["__sheet"] = sheet_name
            frames.append(frame)
        df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    elif suffix == ".json":
        parsed = json.loads(file_bytes.decode("utf-8-sig"))
        df = pd.DataFrame(parsed if isinstance(parsed, list) else parsed.get("rows", []))
    else:
        df = pd.read_csv(BytesIO(file_bytes), dtype=object, encoding="utf-8-sig")

    if df.empty:
        return [], [], []

    df = df.dropna(how="all")
    date_columns = _detect_date_columns([str(col) for col in df.columns])
    rows = []
    available_dates = set()

    for _, source in df.iterrows():
        row = {str(column): _stringify(source[column]) for column in df.columns}
        detected_date = ""
        for column in date_columns:
            detected_date = _normalize_date(source.get(column))
            if detected_date:
                break
        row["__detected_date"] = detected_date
        if detected_date:
            available_dates.add(detected_date)
        rows.append(row)

    return rows, date_columns, sorted(available_dates, reverse=True)


def _guess_mime(filename: str) -> str:
    guessed = mimetypes.guess_type(filename)[0]
    if guessed and guessed.startswith("image/"):
        return guessed
    return "image/png"


def _extract_json_object(text: str) -> dict:
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    match = re.search(r"\{[\s\S]*\}", text)
    if not match:
        return {"raw_text": text}
    try:
        return json.loads(match.group(0))
    except json.JSONDecodeError:
        return {"raw_text": text}


def _analyze_image_with_ai(filename: str, file_bytes: bytes) -> dict:
    if not AI_API_KEY:
        raise ValueError("未配置 ANTHROPIC_API_KEY。请在项目根目录 .env 中设置，或先把截图文字手动粘贴到页面。")

    try:
        from anthropic import Anthropic
    except ImportError as exc:
        raise ValueError("未安装 anthropic 库。请运行 .venv/bin/pip install anthropic。") from exc

    client = Anthropic(api_key=AI_API_KEY, timeout=120)
    system_prompt = (
        "你是外贸客户背调图片识别助手。只返回 JSON，不要 Markdown，不要代码块。"
        "从截图、名片、聊天记录、Facebook/WhatsApp页面中提取客户信息。"
        "不要编造公开信息；没看到就留空。"
    )
    instruction = (
        "请识别图片中的客户线索，返回字段："
        "contact_person, company_name, phone, email, country, address, main_product, source_table, notes, raw_text, confidence。"
        "notes里写明从图片中看到的上下文和需要人工确认的点。"
    )
    try:
        response = client.messages.create(
            model=AI_MODEL,
            max_tokens=2048,
            temperature=0.1,
            system=system_prompt,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": instruction},
                        {
                            "type": "image",
                            "source": {
                                "type": "base64",
                                "media_type": _guess_mime(filename),
                                "data": base64.b64encode(file_bytes).decode("ascii"),
                            },
                        },
                    ],
                }
            ],
        )
    except Exception as exc:
        raise ValueError(f"AI 图片识别失败：{exc}") from exc

    content = "".join(
        block.text for block in response.content if getattr(block, "type", "") == "text"
    )
    extracted = _extract_json_object(content)
    extracted.setdefault("raw_text", content)
    return extracted


def _collect_info(rec: dict) -> dict:
    """复用 ai_pipeline 的 info_collector 联网搜集客户资料。"""
    import sys
    ai_dir = str(PROJECT_DIR / "ai_pipeline")
    if ai_dir not in sys.path:
        sys.path.insert(0, ai_dir)
    from info_collector import collect_one  # 延迟导入，避免启动开销

    fields = ["contact_person", "company_name", "phone", "country", "main_product", "notes"]
    clean = {f: str(rec.get(f, "") or "").strip() for f in fields}
    if not any(clean.values()):
        raise ValueError("没有可用于搜索的客户信息。")
    return collect_one(clean)


def _batch_collect_info(filename: str, file_bytes: bytes) -> list[dict]:
    """批量背调：读取 Excel，对每个客户运行 Firecrawl 搜集。"""
    rows, _, _ = _read_table(filename, file_bytes)

    # 字段映射
    field_map = {
        "contact_person": ["姓名", "名字", "联系人", "核心联系人", "客户经理"],
        "company_name": ["公司", "公司名", "公司名称", "公司信息"],
        "phone": ["电话", "联系电话", "联系方式", "手机号", "手机", "WhatsApp"],
        "country": ["国家", "地区"],
        "main_product": ["产品", "需求产品", "意向产品", "意向购买机器"],
        "notes": ["备注", "跟进情况", "跟进记录"],
    }

    results = []
    for i, row in enumerate(rows, start=1):
        # 规范化字段名
        clean_row = {}
        for std_field, aliases in field_map.items():
            for col in row:
                if str(col).strip() in aliases:
                    clean_row[std_field] = row[col]
                    break

        # 跳过完全空行
        if not any(str(v).strip() for v in clean_row.values()):
            continue

        # 调用搜集
        try:
            result = _collect_info(clean_row)
            result["_status"] = "success"
            result["_customer"] = clean_row.get("contact_person") or clean_row.get("company_name") or f"客户{i}"
        except Exception as exc:
            result = {
                "_status": "error",
                "_customer": clean_row.get("contact_person") or clean_row.get("company_name") or f"客户{i}",
                "_error": str(exc)
            }

        results.append(result)

    return results


def _triage_message(message: str, sop: str) -> dict:
    """判断新客户消息：没提具体产品 → 自动发SOP；提了具体产品 → 转人工。"""
    if not AI_API_KEY:
        raise ValueError("未配置 ANTHROPIC_API_KEY。请在项目根目录 .env 中设置。")
    if not str(message or "").strip():
        raise ValueError("客户消息为空。")

    try:
        from anthropic import Anthropic
    except ImportError as exc:
        raise ValueError("未安装 anthropic 库。") from exc

    client = Anthropic(api_key=AI_API_KEY, timeout=60)
    system_prompt = (
        "你是外贸客服分流助手。读客户的消息，判断他是否提出了【具体产品或特定需求】"
        "（例如点名要某台机器、某个型号、某种配件，如『鲜花机』『削匀机刀片』）。\n"
        "- 如果只是打招呼、笼统咨询、问是否做某行业、没有点名具体要什么 → action=auto_sop（自动发SOP话术）。\n"
        "- 如果点名了具体产品/特定需求 → action=human（转人工，提取出具体产品）。\n"
        "只返回JSON，不要多余文字。"
    )
    user_prompt = (
        f"客户消息：\n{message}\n\n"
        f"已设置的SOP话术模板（auto_sop时用它，可补称呼、按客户语言本地化）：\n{sop or '（未设置SOP）'}\n\n"
        '返回JSON：{"action":"auto_sop|human","has_specific_request":true/false,'
        '"product":"客户点名的具体产品(没有则空)","intent":"一句话概括客户意图",'
        '"reply":"action=auto_sop时给出要发送给客户的完整SOP话术；action=human时留空",'
        '"lang":"客户使用的语言"}'
    )
    resp = client.messages.create(
        model=AI_MODEL, max_tokens=1500, temperature=0.2,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
    )
    content = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text")
    data = _extract_json_object(content)
    # 兜底
    data.setdefault("action", "human")
    data.setdefault("product", "")
    data.setdefault("intent", "")
    data.setdefault("reply", "")
    if data.get("action") == "auto_sop" and not str(data.get("reply", "")).strip():
        data["reply"] = sop or "（请先在上方设置 SOP 话术）"
    return data


def _export_excel(rows: list[dict], export_config: dict = None) -> bytes:
    """按员工分 sheet 导出：每行一个客户，分到 详细/初步/难以 三块。
    根据 export_config 动态生成列。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from io import BytesIO

    if export_config is None:
        export_config = {}

    wb = Workbook()
    wb.remove(wb.active)

    title_font = Font(name="等线", size=12, bold=True, color="111827")
    header_font = Font(name="等线", size=10, bold=True, color="1F2937")
    text_font = Font(name="等线", size=10, color="111827")
    group_font = Font(name="等线", size=10, bold=True, color="111827")
    header_fill = PatternFill(start_color="EAF2F8", end_color="EAF2F8", fill_type="solid")
    title_fill = PatternFill(start_color="DCE9F5", end_color="DCE9F5", fill_type="solid")
    group_fills = {
        "详细背调": PatternFill(start_color="E5F6EE", end_color="E5F6EE", fill_type="solid"),
        "初步背调": PatternFill(start_color="FFF3D8", end_color="FFF3D8", fill_type="solid"),
        "难以背调": PatternFill(start_color="FFE8E8", end_color="FFE8E8", fill_type="solid"),
    }
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin", color="D9E2EC"),
        right=Side(style="thin", color="D9E2EC"),
        top=Side(style="thin", color="D9E2EC"),
        bottom=Side(style="thin", color="D9E2EC"),
    )

    found_label = {"yes": "已找到", "ambiguous": "多候选", "no": "未找到", "": "未查询"}

    def web_info_text(row: dict) -> str:
        collected = row.get("collected") or {}
        if not collected:
            return "未查询"
        if collected.get("__error"):
            return "查询失败"
        label = found_label.get(collected.get("found", ""), "未查询")
        bits = [
            collected.get("biz_type"), collected.get("website"), collected.get("email"),
            collected.get("phone"), collected.get("address"), collected.get("summary"),
        ]
        bits = [str(b).strip() for b in bits if str(b or "").strip()]
        detail = " | ".join(bits)
        return f"{label}：{detail}" if detail else label

    # 所有可能的列定义（表头, 取值函数, 对齐）
    all_columns = [
        ("客户", lambda r: r.get("contact_person", ""), "left"),
        ("国家", lambda r: r.get("country", ""), "center"),
        ("公司", lambda r: r.get("company_name", ""), "left"),
        ("产品需求", lambda r: r.get("main_product", ""), "left"),
        ("客户来源", lambda r: r.get("source_table", ""), "left"),
        ("价值", lambda r: r.get("classification", ""), "center"),
        ("分数", lambda r: r.get("score", ""), "center"),
        ("电话", lambda r: r.get("phone", ""), "left"),
        ("邮箱", lambda r: r.get("email", ""), "left"),
        ("地址", lambda r: r.get("address", ""), "left"),
        ("MAN", lambda r: r.get("MAN", ""), "center"),
        ("联网资料", web_info_text, "left"),
        ("创始人", lambda r: (r.get("collected") or {}).get("founder", ""), "left"),
        ("成立年份", lambda r: (r.get("collected") or {}).get("founded_year", ""), "center"),
        ("企业电话", lambda r: (r.get("collected") or {}).get("company_phone", ""), "left"),
        ("企业邮箱", lambda r: (r.get("collected") or {}).get("company_email", ""), "left"),
        ("主营产品", lambda r: (r.get("collected") or {}).get("main_products", ""), "left"),
        ("全球门店", lambda r: (r.get("collected") or {}).get("global_stores", ""), "left"),
        ("供应商", lambda r: (r.get("collected") or {}).get("suppliers", ""), "left"),
        ("社媒账号", lambda r: (r.get("collected") or {}).get("social_media_list", ""), "left"),
        ("年中国采购额", lambda r: (r.get("collected") or {}).get("china_purchase_annual", ""), "left"),
        ("中国供应商", lambda r: (r.get("collected") or {}).get("china_suppliers", ""), "left"),
    ]

    # 映射字段ID到列名
    field_mapping = {
        "contact": "客户",
        "company": "公司",
        "country": "国家",
        "product": "产品需求",
        "source_table": "客户来源",
        "classification": "价值",
        "score": "分数",
        "phone": "电话",
        "email": "邮箱",
        "address": "地址",
        "man": "MAN",
        "webInfo": "联网资料",
        "founder": "创始人",
        "foundedYear": "成立年份",
        "companyPhone": "企业电话",
        "companyEmail": "企业邮箱",
        "mainProducts": "主营产品",
        "globalStores": "全球门店",
        "suppliers": "供应商",
        "socialMedia": "社媒账号",
        "chinaPurchase": "年中国采购额",
        "chinaSuppliers": "中国供应商",
    }

    # 默认选中的字段
    default_fields = {"contact", "company", "country", "product", "source_table", "classification", "score", "man", "webInfo"}

    # 根据配置选择要显示的列
    columns = []
    selected_fields = set()
    for field_id, label in field_mapping.items():
        if field_id in export_config:
            is_checked = export_config[field_id]
        else:
            is_checked = field_id in default_fields

        if is_checked:
            selected_fields.add(label)
            for col_label, col_getter, col_align in all_columns:
                if col_label == label:
                    columns.append((col_label, col_getter, col_align))
                    break

    ncol = 1 + len(columns)  # 分组列 + 数据列
    col_widths = [12] + [20] * len(columns)

    def value_key(row: dict) -> str:
        v = str(row.get("classification", "")).strip()
        return {"A": "高", "B": "中", "C": "低"}.get(v, v)  # 兼容旧 A/B/C

    def employee_name(row: dict) -> str:
        for key in ("employee", "员工", "员工姓名", "业务员", "销售", "负责人", "跟进人", "客户经理"):
            value = str(row.get(key, "") or "").strip()
            if value:
                return value
        return "员工1"

    def safe_sheet_name(name: str, fallback: str) -> str:
        text = re.sub(r"[:\\/?*\[\]]+", "_", str(name or "").strip())[:31]
        return text or fallback

    group_specs = [
        ("详细背调", "高"),
        ("初步背调", "中"),
        ("难以背调", "低"),
    ]

    grouped: dict[str, list[dict]] = {}
    for row in rows:
        grouped.setdefault(employee_name(row), []).append(row)
    if not grouped:
        grouped = {"员工1": []}

    def build_sheet(ws, sheet_rows: list[dict]) -> None:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A3"
        for idx, width in enumerate(col_widths, start=1):
            ws.column_dimensions[chr(ord("A") + idx - 1)].width = width

        # 标题行（员工名字）
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
        title_cell = ws.cell(row=1, column=1, value=f"员工：{ws.title}")
        title_cell.font = title_font
        title_cell.fill = title_fill
        title_cell.alignment = center_align
        ws.row_dimensions[1].height = 26

        # 表头行
        headers = ["分组"] + [label for label, _, _ in columns]
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border

        # 按价值归桶并按分数排序
        buckets: dict[str, list[dict]] = {key: [] for _, key in group_specs}
        for r in sheet_rows:
            buckets.setdefault(value_key(r), []).append(r)
        for key in buckets:
            buckets[key].sort(key=lambda x: x.get("score", 0) or 0, reverse=True)

        current = 3
        for group_title, key in group_specs:
            block = buckets.get(key, [])
            n = max(1, len(block))  # 空组也留一行占位
            start, end = current, current + n - 1
            ws.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
            gcell = ws.cell(row=start, column=1, value=group_title)
            gcell.font = group_font
            gcell.fill = group_fills.get(group_title)
            gcell.alignment = center_align
            for row_idx in range(start, end + 1):
                ws.cell(row=row_idx, column=1).border = thin_border
                ws.row_dimensions[row_idx].height = 40
                data = block[row_idx - start] if (row_idx - start) < len(block) else None
                for col_offset, (_, getter, align) in enumerate(columns, start=2):
                    value = getter(data) if data else ""
                    cell = ws.cell(row=row_idx, column=col_offset, value=value)
                    cell.font = text_font
                    cell.alignment = center_align if align == "center" else left_align
                    cell.border = thin_border
            current = end + 1

    used_names = set()
    for index, (employee, employee_rows) in enumerate(grouped.items(), start=1):
        sheet_name = safe_sheet_name(employee, f"员工{index}")
        base_name = sheet_name
        suffix = 2
        while sheet_name in used_names:
            sheet_name = safe_sheet_name(f"{base_name}_{suffix}", f"员工{index}")
            suffix += 1
        used_names.add(sheet_name)
        ws = wb.create_sheet(sheet_name)
        build_sheet(ws, employee_rows)

    # 保存到内存
    output = BytesIO()
    wb.save(output)
    return output.getvalue()


class Handler(SimpleHTTPRequestHandler):
    def translate_path(self, path: str) -> str:
        path = path.split("?", 1)[0].split("#", 1)[0]
        path = unquote(path)
        if path == "/":
            path = "/index.html"
        return str((ROOT / path.lstrip("/")).resolve())

    def do_POST(self) -> None:
        if self.path == "/api/export":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
                rows = body.get("rows", [])
                export_config = body.get("exportConfig", {})
                excel_bytes = _export_excel(rows, export_config)
                filename = body.get("filename", "客户背调结果.xlsx")
                self.send_response(200)
                self.send_header(
                    "Content-Type",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                self.send_header(
                    "Content-Disposition",
                    f'attachment; filename="export.xlsx"; filename*=UTF-8\'\'{quote(filename)}',
                )
                self.send_header("Content-Length", str(len(excel_bytes)))
                self.end_headers()
                self.wfile.write(excel_bytes)
            except Exception as exc:
                _json_response(self, {"error": str(exc)}, 400)
            return

        if self.path in ("/api/collect-info", "/api/triage"):
            try:
                length = int(self.headers.get("Content-Length", "0"))
                body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
                if self.path == "/api/collect-info":
                    _json_response(self, {"collected": _collect_info(body)})
                else:
                    _json_response(self, {"triage": _triage_message(body.get("message", ""), body.get("sop", ""))})
            except Exception as exc:
                _json_response(self, {"error": str(exc)}, 400)
            return

        if self.path == "/api/batch-collect-info":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                filename, file_bytes = _extract_multipart_file(self.rfile.read(length), self.headers.get("Content-Type", ""))
                results = _batch_collect_info(filename, file_bytes)
                _json_response(self, {"filename": filename, "results": results})
            except Exception as exc:
                _json_response(self, {"error": str(exc)}, 400)
            return

        if self.path not in ("/api/parse-upload", "/api/analyze-image"):
            _json_response(self, {"error": "未知接口。"}, 404)
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
            filename, file_bytes = _extract_multipart_file(self.rfile.read(length), self.headers.get("Content-Type", ""))
            if self.path == "/api/analyze-image":
                extracted = _analyze_image_with_ai(filename, file_bytes)
                _json_response(self, {"filename": filename, "extracted": extracted})
                return

            rows, date_columns, available_dates = _read_table(filename, file_bytes)
            _json_response(
                self,
                {
                    "filename": filename,
                    "rows": rows,
                    "date_columns": date_columns,
                    "available_dates": available_dates,
                    "row_count": len(rows),
                },
            )
        except Exception as exc:
            _json_response(self, {"error": str(exc)}, 400)

    def end_headers(self) -> None:
        self.send_header("Cache-Control", "no-store")
        super().end_headers()


if __name__ == "__main__":
    port = 4174
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print(f"AI 客户背调工作台已启动: http://127.0.0.1:{port}")
    server.serve_forever()
