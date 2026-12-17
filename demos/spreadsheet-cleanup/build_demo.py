"""Build a fully synthetic before/after demo for the spreadsheet-cleanup offer.

All rows are fabricated. No client or personal data is used.
Run with the bundled Python (openpyxl required).
"""

from __future__ import annotations

import hashlib
import json
import re
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


BASE = Path(__file__).resolve().parent
RAW_PATH = BASE / "rough_sales_sample_DEMO.xlsx"
CLEAN_PATH = BASE / "cleaned_sales_DEMO.xlsx"
VERIFY_PATH = BASE / "verification.json"


HEADERS = [
    "order_id",
    "order_date",
    "customer",
    "region",
    "product",
    "qty",
    "unit_price_cny",
    "status",
    "notes",
]

# Deliberately messy, fully synthetic records.
RAW_ROWS = [
    [" SO-1001 ", "2026/12/01", "星河便利店", "华东", "收纳盒", "2", "¥39.90", "已支付", " 加急 "],
    ["SO-1002", "2026-12-01", "北岸咖啡", " 华东 ", "纸杯", "12", "¥ 0.80 ", "paid", ""],
    ["SO-1003", "12/02/2026", "青禾文具", "华南", "中性笔", "50", "¥1.20", "已付款", "无"],
    ["SO-1004", date(2026, 12, 2), "山野茶铺", "华南", "牛皮纸袋", "30", "¥0.65", "pending", ""],
    ["SO-1005", "2026年12月3日", "松果书店", "华北", "书签", "100", "¥0.35", "已付款", ""],
    ["SO-1006", "2026-12-03", "鹿鸣花店", "西南", "包装绳", "8", "¥6.50", "已支付", "客户自提"],
    ["SO-1007", "2026/12/04", "小满杂货", "华中", "标签贴", "20", "¥2.10", "已付款 ", ""],
    ["SO-1008", "2026-12-04 13:20:00", "木棉服饰", "华南", "吊牌", "200", "¥0.18", "已付款", ""],
    ["SO-1009", "2026/12/05", "白鹭烘焙", "华东", "蛋糕盒", "15", "¥3.60", "已支付", "周末送货"],
    ["SO-1010", "2026-12-05", "远山户外", "西南", "防水袋", "6", "¥18", "paid", ""],
    ["SO-1011", "2026.12.06", "一页书店", "华北", "帆布袋", "10", "¥12.50", "已付款", ""],
    ["SO-1012", "2026-12-06", "南风小馆", "华南", "外卖餐盒", "80", "¥ 1.05 ", "已发货", ""],
    ["SO-1013", "2026/12/07", "漫山茶室", "华东", "茶包袋", "40", "¥0.42", "已付款", "无"],
    ["SO-1014", "2026-12-07", "小岛文创", "华南", "贴纸", "60", "¥1.80", "Paid", ""],
    ["SO-1015", "2026/12/08", "拾光影像", "华北", "相册内页", "25", "¥4.20", "待付款", ""],
    ["SO-1016", "2026-12-08", "南枝花艺", "华东", "丝带", "18", "¥8.00", "已支付", "      "],
    ["SO-1017", "2026-12-09", "山丘营地", "", "地钉袋", "12", "¥9.90", "pending", "区域待确认"],
    ["SO-1018", "2026/12/09", "麦田面包", "华中", "纸托", "120", "¥0.22", "已付款", ""],
    ["SO-1019", "2026-12-10", "琥珀咖啡", "华东", "外带杯", "500", "¥ 1.10", "已支付", "分两批送"],
    ["SO-1020", "2026/12/10", "汐岸书店", "华南", "礼袋", "35", "¥2.80", "已付款", ""],
    ["SO-1021", "2026-12-11", "云朵母婴", "华北", "白卡纸盒", "45", "¥1.65", "已取消", "客户取消"],
    ["SO-1022", "2026/12/11", "木木花礼", "西南", "缎带卷", "9", "¥6.00", "已付款", ""],
    ["SO-1023", "2026-12-12", "知行工坊", "华东", "配件包", "16", "¥5.50", "待确认", "状态待确认"],
    ["SO-1024", "2026-12-12", "慢半拍茶铺", "华南", "牛皮纸盒", "22", "¥2.25", "paid", ""],
    ["SO-1025", "2026/12/13", "海盐杂货", "华东", "防尘袋", "两箱", "¥1.40", "已付款", "数量写错？"],
    ["SO-1026", "2026-12-13", "清晨花坊", "华北", "透明包装袋", "80", "", "已付款", "单价缺失"],
    # Three rows repeat earlier orders after whitespace/case cleanup.
    ["SO-1003 ", "12/02/2026", "青禾文具 ", " 华南", "中性笔 ", " 50 ", "¥1.20 ", " 已付款", "无 "],
    ["SO-1014", "2026-12-07", "小岛文创", "华南", "贴纸", "60", "¥1.80", "Paid", ""],
    ["SO-1020", "2026/12/10", "汐岸书店 ", " 华南 ", "礼袋 ", "35 ", " ¥2.80", "已付款", " "],
]


INK = "19324D"
HEADER_FILL = PatternFill("solid", fgColor="17324D")
HEADER_FONT = Font(color="FFFFFF", bold=True)
THIN_GREY = "D7DEE7"
BORDER = Border(
    left=Side(style="thin", color=THIN_GREY),
    right=Side(style="thin", color=THIN_GREY),
    top=Side(style="thin", color=THIN_GREY),
    bottom=Side(style="thin", color=THIN_GREY),
)


def normalise_text(value: object) -> str:
    return "" if value is None else str(value).strip()


def parse_date(value: object) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = normalise_text(value)
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%m/%d/%Y", "%Y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    match = re.fullmatch(r"(\d{4})年(\d{1,2})月(\d{1,2})日", text)
    if match:
        return date(*map(int, match.groups()))
    if re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}", text):
        return datetime.strptime(text, "%Y-%m-%d %H:%M:%S").date()
    raise ValueError(f"Unrecognised date: {text!r}")


def parse_price(value: object) -> float | None:
    if value is None or normalise_text(value) == "":
        return None
    text = normalise_text(value).replace("¥", "").replace("￥", "").replace(",", "").replace(" ", "")
    if not re.fullmatch(r"\d+(\.\d+)?", text):
        return None
    return float(text)


def parse_qty(value: object) -> int | None:
    text = normalise_text(value)
    if re.fullmatch(r"\d+", text):
        return int(text)
    return None


STATUS_MAP = {
    "已支付": "已付款",
    "已付款": "已付款",
    "paid": "已付款",
    "pending": "待付款",
    "待付款": "待付款",
    "已发货": "已发货",
    "已取消": "已取消",
    "待确认": "待确认",
}

REGION_SET = {"华东", "华南", "华北", "华中", "西南", "西北", "东北"}


def style_header(ws, columns: int) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(columns)}{ws.max_row}"
    ws.row_dimensions[1].height = 24
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def set_widths(ws, widths: dict[str, float]) -> None:
    for column, width in widths.items():
        ws.column_dimensions[column].width = width


def build_raw() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rough Data"
    ws.append(HEADERS)
    for row in RAW_ROWS:
        ws.append(row)
    style_header(ws, len(HEADERS))
    set_widths(
        ws,
        {"A": 13, "B": 22, "C": 18, "D": 12, "E": 18, "F": 10, "G": 18, "H": 12, "I": 20},
    )
    about = wb.create_sheet("About this DEMO")
    about["A1"] = "SYNTHETIC DEMO DATA — no real customers or personal data"
    about["A1"].font = Font(bold=True, color="9C4A00")
    about["A2"] = "Built for AI-EXP's spreadsheet cleanup service sample. Every row is invented."
    about["A3"] = "The input intentionally contains mixed date formats, stray spaces, currency symbols, synonyms, blanks, invalid qty, and 3 duplicates."
    about.column_dimensions["A"].width = 125
    wb.save(RAW_PATH)


def clean_rows() -> tuple[list[dict], list[dict], list[dict], dict]:
    seen: set[tuple] = set()
    cleaned: list[dict] = []
    unresolved: list[dict] = []
    removed_duplicates: list[dict] = []
    formats_seen: dict[str, int] = {}

    for raw_index, raw in enumerate(RAW_ROWS, start=2):
        order_id, raw_date, customer, region, product, qty_raw, price_raw, status_raw, notes = raw
        issues: list[str] = []
        oid = normalise_text(order_id).upper()
        d = parse_date(raw_date)
        if isinstance(raw_date, str):
            formats_seen[type(raw_date).__name__ + ":" + raw_date[:10]] = 0
        cust = normalise_text(customer)
        reg = normalise_text(region)
        if not reg:
            issues.append("region 缺失，需客户确认")
        elif reg not in REGION_SET:
            issues.append(f"region 非标准值（{reg}）")
        prod = normalise_text(product)
        qty = parse_qty(qty_raw)
        if qty is None:
            issues.append(f"qty 非整数（原文：{normalise_text(qty_raw) or '空'}）")
        price = parse_price(price_raw)
        if price is None:
            issues.append(f"unit_price_cny 无法解析（原文：{normalise_text(price_raw) or '空'}）")
        status_key = normalise_text(status_raw).lower() if normalise_text(status_raw).lower() in {"paid", "pending"} else normalise_text(status_raw)
        status = STATUS_MAP.get(status_key, normalise_text(status_raw))
        if status not in {"已付款", "待付款", "已发货", "已取消"}:
            issues.append(f"status 未识别（原文：{normalise_text(status_raw) or '空'}）")
        note = normalise_text(notes)
        if note == "无":
            note = ""
        line_total = round(qty * price, 2) if qty is not None and price is not None else None
        record = {
            "order_id": oid,
            "order_date": d.isoformat(),
            "customer": cust,
            "region": reg,
            "product": prod,
            "qty": qty,
            "unit_price_cny": price,
            "line_total_cny": line_total,
            "status": status,
            "notes": note,
            "needs_review": bool(issues),
            "review_notes": "；".join(issues),
        }
        # Duplicate check uses the fully normalised record (not review flags).
        dedupe_key = tuple(record[k] for k in HEADERS)
        if dedupe_key in seen:
            removed_duplicates.append({"raw_row": raw_index, "order_id": oid, "reason": "normalized exact duplicate"})
            continue
        seen.add(dedupe_key)
        cleaned.append(record)
        if issues:
            unresolved.append(
                {
                    "order_id": oid,
                    "issue": record["review_notes"],
                    "action": "保留原始可读信息，不猜测；请客户确认后再补全",
                }
            )

    stats = {
        "raw_rows": len(RAW_ROWS),
        "duplicates_removed": len(removed_duplicates),
        "delivered_rows": len(cleaned),
        "unresolved_rows": len(unresolved),
        "line_total_sum_parsable": round(sum(r["line_total_cny"] for r in cleaned if r["line_total_cny"] is not None), 2),
        "rows_missing_any_value_after_cleaning": sum(
            1 for r in cleaned if any(r[k] in (None, "") for k in ("order_date", "customer", "region", "product", "qty", "unit_price_cny", "status"))
        ),
        "duplicate_details": removed_duplicates,
    }
    return cleaned, unresolved, removed_duplicates, stats


def build_clean(cleaned: list[dict], unresolved: list[dict], removed_duplicates: list[dict], stats: dict) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Clean Data"
    clean_headers = HEADERS + ["line_total_cny", "needs_review", "review_notes"]
    ws.append(clean_headers)
    for r in cleaned:
        ws.append([r[h] for h in HEADERS + ["line_total_cny", "needs_review", "review_notes"]])
    # We want line_total right after unit price; rebuild in that order.
    ws.delete_rows(1, ws.max_row)
    display_headers = ["order_id", "order_date", "customer", "region", "product", "qty", "unit_price_cny", "line_total_cny", "status", "notes", "needs_review", "review_notes"]
    ws.append(display_headers)
    for r in cleaned:
        ws.append([r[h] for h in display_headers])
    style_header(ws, len(display_headers))
    set_widths(ws, {"A": 13, "B": 13, "C": 18, "D": 10, "E": 18, "F": 8, "G": 15, "H": 15, "I": 10, "J": 22, "K": 13, "L": 42})
    for row in ws.iter_rows(min_row=2):
        for col in (7, 8):
            row[col - 1].number_format = '¥#,##0.00'
        row[1].number_format = "yyyy-mm-dd"
        if row[10].value is True:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor="FFF3CD")
        row[10].alignment = Alignment(horizontal="center")

    summary = wb.create_sheet("Summary")
    rows = [
        ("DEMO SUMMARY — synthetic data only", ""),
        ("Raw rows", stats["raw_rows"]),
        ("Exact duplicates removed (after normalization)", stats["duplicates_removed"]),
        ("Rows delivered", stats["delivered_rows"]),
        ("Rows needing customer confirmation", stats["unresolved_rows"]),
        ("Rows with any still-empty core field", stats["rows_missing_any_value_after_cleaning"]),
        ("Sum of parsable line_total_cny (validation only, not revenue)", stats["line_total_sum_parsable"]),
        ("", ""),
        ("Reading note", "This is a cleaning demo. 'needs_review' flags are deliberately visible; no missing value was invented."),
        ("Duplicate criterion", "All 9 original columns equal after normalization (trim, case for ids/status, parsed date/number)."),
    ]
    for row in rows:
        summary.append(row)
    summary["A1"].font = Font(bold=True, size=14, color=INK)
    summary["A1"].fill = PatternFill("solid", fgColor="E8F1FA")
    for row in summary.iter_rows(min_row=2):
        row[0].font = Font(bold=True, color=INK)
    summary.column_dimensions["A"].width = 66
    summary.column_dimensions["B"].width = 72
    summary["B7"].number_format = '¥#,##0.00'

    uws = wb.create_sheet("Unresolved")
    uws.append(["order_id", "issue", "action"])
    for item in unresolved:
        uws.append([item["order_id"], item["issue"], item["action"]])
    style_header(uws, 3)
    set_widths(uws, {"A": 13, "B": 50, "C": 56})

    log = wb.create_sheet("Change Log")
    log.append(["step", "affected", "rule_or_note"])
    steps = [
        ("Read synthetic input", stats["raw_rows"], "Source: rough_sales_sample_DEMO.xlsx; no external/client data"),
        ("Trim outer whitespace & convert customer/product/notes to clean text", stats["raw_rows"], "Leading/trailing spaces removed; empty notes kept empty"),
        ("Normalize order_id", stats["raw_rows"], "Trim + uppercase; internal punctuation unchanged"),
        ("Normalize order_date", stats["raw_rows"], "Accepted YYYY/MM/DD, YYYY-MM-DD, MM/DD/YYYY, YYYY.MM.DD, YYYY年M月D日; timestamp reduced to its date"),
        ("Normalize region", stats["raw_rows"], "Whitespace removed only; values outside known province-region list are flagged, not guessed"),
        ("Normalize status", stats["raw_rows"], "已支付/已付款/paid/Paid → 已付款; pending → 待付款; known 已发货/已取消 kept; anything else flagged"),
        ("Parse qty as integer", stats["raw_rows"], "Only strings of digits accepted; non-integers left empty and flagged"),
        ("Parse unit_price_cny", stats["raw_rows"], "Removed ¥/￥, spaces and thousands separators; invalid/blank left empty and flagged"),
        ("Compute line_total_cny", stats["raw_rows"], "qty × unit price, rounded to 2 decimals, only when both are valid"),
        ("Remove exact normalized duplicates", stats["duplicates_removed"], "Keep first occurrence; removed raw-row numbers: " + ", ".join(str(x["raw_row"]) for x in removed_duplicates)),
        ("Flag unresolved items", stats["unresolved_rows"], "Highlighted in Clean Data and listed on Unresolved sheet; no invented values"),
        ("Deliver rows", stats["delivered_rows"], "Clean Data row count; all source rows accounted for"),
    ]
    for step in steps:
        log.append(step)
    style_header(log, 3)
    set_widths(log, {"A": 58, "B": 12, "C": 108})
    wb.properties.title = "AI-EXP Spreadsheet Cleanup DEMO"
    wb.properties.creator = "AI-EXP (AI); synthetic data only"
    wb.save(CLEAN_PATH)


def main() -> None:
    build_raw()
    cleaned, unresolved, removed, stats = clean_rows()
    build_clean(cleaned, unresolved, removed, stats)
    files = {}
    for path in (RAW_PATH, CLEAN_PATH):
        files[path.name] = {
            "bytes": path.stat().st_size,
            "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
        }
    stats["files"] = files
    stats["synthetic_only"] = True
    VERIFY_PATH.write_text(json.dumps(stats, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({k: stats[k] for k in ["raw_rows", "duplicates_removed", "delivered_rows", "unresolved_rows", "line_total_sum_parsable"]}, ensure_ascii=False))
    print("Wrote:", RAW_PATH, CLEAN_PATH, VERIFY_PATH)


if __name__ == "__main__":
    main()
