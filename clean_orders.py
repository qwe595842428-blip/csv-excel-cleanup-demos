#!/usr/bin/env python3
"""
多源订单表清洗与合并脚本（可复用）

功能：
- 读取多个 Excel / CSV（自动跳过合并标题行，识别表头）
- 统一字段：来源、订单号、下单日期、商品名、数量、金额、客户、备注
- 解析混杂日期（2026/10/3、2026年10月5日、3-Oct-26、Excel 序列号等）
- 解析金额与数量（含 ¥、全角数字、3个 / 4 pcs）
- 按订单号去重，输出：清洗明细、异常/重复记录、按日期/渠道/商品的汇总表

用法：
  python3 clean_orders.py --out 清洗结果.xlsx file1.xlsx file2.csv file3.xlsx
  python3 clean_orders.py --out 清洗结果.xlsx --source-map shopee=01.xlsx,lazada=02.csv

本脚本仅使用 Python 标准库 + openpyxl + pandas。
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

HEADER_ALIASES = {
    "order_id": [
        "订单编号", "订单号", "单号", "order id", "order_id", "order no",
        "order number", "订单id",
    ],
    "order_date": [
        "下单时间", "下单日期", "日期", "order date", "date", "成交时间",
    ],
    "product": [
        "商品名称", "商品名", "品名", "品名/规格", "品名规格", "item",
        "product", "product name", "sku",
    ],
    "qty": ["数量", "件数", "qty", "quantity", "数量/件数"],
    "amount": [
        "实付金额", "金额", "金额（元）", "金额(元)", "paid amount",
        "amount", "销售额", "实付",
    ],
    "customer": [
        "买家昵称", "买家", "客户", "customer", "buyer", "client",
    ],
    "notes": ["备注", "说明", "note", "notes", "remark"],
}

DATE_FORMATS = [
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%Y年%m月%d日",
    "%d-%b-%y",
    "%d-%b-%Y",
    "%b %d %Y",
    "%d/%m/%Y",
    "%m/%d/%Y",
    "%d/%m/%y",
    "%m/%d/%y",
]


def norm_header(value) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\n", "").replace("\r", "")
    return re.sub(r"\s+", " ", text).strip().lower()


def fullwidth_to_half(text: str) -> str:
    chars = []
    for ch in text:
        code = ord(ch)
        if code == 0x3000:
            chars.append(" ")
        elif 0xFF01 <= code <= 0xFF5E:
            chars.append(chr(code - 0xFEE0))
        else:
            chars.append(ch)
    return "".join(chars)


def is_header_row(values) -> bool:
    # 必须是单元格本身像表头，避免说明行里碰巧出现「日期」「件数」被误判
    return len(map_headers(values)) >= 3


def map_headers(values) -> dict:
    mapping = {}
    for idx, raw in enumerate(values):
        name = norm_header(raw)
        for field, aliases in HEADER_ALIASES.items():
            if name in aliases or any(name == a or name.replace(" ", "") == a.replace(" ", "") for a in aliases):
                mapping[idx] = field
                break
    return mapping


def parse_date(value, prefer_day_first: bool = False):
    if value is None or (isinstance(value, str) and not value.strip()):
        return None, "empty_date"
    if isinstance(value, datetime):
        return value.date(), ""
    if isinstance(value, date):
        return value, ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Excel serial (Windows / 1900 date system)
        try:
            serial = float(value)
            if 20000 <= serial <= 60000:
                parsed = date(1899, 12, 30) + timedelta(days=int(serial))
                return parsed, "excel_serial"
        except (ValueError, OverflowError):
            pass
    text = fullwidth_to_half(str(value)).strip()
    text = text.replace(".", "/") if re.fullmatch(r"\d{4}\.\d{1,2}\.\d{1,2}", text) else text
    formats = list(DATE_FORMATS)
    if prefer_day_first:
        # Put DMY ahead of MDY
        formats = [f for f in formats if f not in ("%m/%d/%Y", "%m/%d/%y")] + ["%m/%d/%Y", "%m/%d/%y"]
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date(), ""
        except ValueError:
            continue
    # 2026年10月5日 already covered; try looser 2026年10月5
    m = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})", text)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), ""
    return None, f"unparsed_date:{text}"


def parse_qty(value):
    if value is None or (isinstance(value, str) and not str(value).strip()):
        return None, "empty_qty"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value), ""
    text = fullwidth_to_half(str(value)).strip()
    m = re.search(r"(\d+(?:\.\d+)?)", text)
    if not m:
        return None, f"unparsed_qty:{text}"
    return float(m.group(1)), ""


def parse_amount(value):
    if value is None or (isinstance(value, str) and not str(value).strip()):
        return None, "empty_amount"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return round(float(value), 2), ""
    text = fullwidth_to_half(str(value)).strip()
    text = text.replace("¥", "").replace("￥", "").replace("$", "").replace("€", "")
    text = text.replace(",", "")
    text = re.sub(r"[^\d.\-]", "", text)
    if text in {"", "-", "."}:
        return None, "empty_amount"
    try:
        return round(float(text), 2), ""
    except ValueError:
        return None, f"unparsed_amount:{value}"


def normalize_product(name: str) -> str:
    text = fullwidth_to_half(name or "")
    text = re.sub(r"\s+", " ", text).strip()
    text = text.replace("(", "（").replace(")", "）")
    text = re.sub(r"\s*（\s*", "（", text)
    text = re.sub(r"\s*）\s*", "）", text)
    replacements = {
        "北欧木质置物架三层": "北欧木质置物架 三层",
        "木质置物架（三层）": "北欧木质置物架 三层",
        "木质置物架 三层": "北欧木质置物架 三层",
        "wooden shelf 3-tier": "北欧木质置物架 三层",
        "desktop organizer（white）": "桌面收纳盒（白色）",
        "desktop organizer white": "桌面收纳盒（白色）",
        "桌面收纳盒 白色": "桌面收纳盒（白色）",
        "led desk lamp": "LED台灯 充电款",
        "led台灯": "LED台灯 充电款",
        "收纳盒": "桌面收纳盒（白色）",
    }
    key = text.lower()
    for src, dst in replacements.items():
        if key == src.lower():
            return dst
    return text


def iter_excel_rows(path: Path):
    wb = load_workbook(path, data_only=True)
    for sheet in wb.worksheets:
        rows = list(sheet.iter_rows(values_only=True))
        header_idx = None
        mapping = {}
        for i, row in enumerate(rows):
            if is_header_row(row):
                header_idx = i
                mapping = map_headers(row)
                break
        if header_idx is None:
            continue
        for row in rows[header_idx + 1:]:
            if all(v in (None, "") for v in row):
                continue
            record = {}
            for idx, field in mapping.items():
                record[field] = row[idx] if idx < len(row) else None
            yield record


def iter_csv_rows(path: Path):
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        sample = handle.read(4096)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        reader = csv.reader(handle, dialect)
        rows = list(reader)
    header_idx = None
    mapping = {}
    for i, row in enumerate(rows):
        if is_header_row(row):
            header_idx = i
            mapping = map_headers(row)
            break
    if header_idx is None:
        return
    for row in rows[header_idx + 1:]:
        if all(v in (None, "") for v in row):
            continue
        record = {}
        for idx, field in mapping.items():
            record[field] = row[idx] if idx < len(row) else None
        yield record


def guess_source(path: Path, source_map: dict) -> str:
    if path.name in source_map:
        return source_map[path.name]
    stem = path.stem.lower()
    for key in ("shopee", "lazada", "offline", "线下", "shopify", "amazon"):
        if key in stem:
            return key
    return path.stem


def split_combo_product(product: str):
    """将「A + B*2」拆成多行，无法识别则原样返回一行。"""
    if not product or "+" not in product:
        return [(product, None)]
    parts = [p.strip() for p in re.split(r"\s*\+\s*", product) if p.strip()]
    items = []
    for part in parts:
        m = re.search(r"(.*?)(?:\*|x|×)\s*(\d+(?:\.\d+)?)\s*$", part, re.I)
        if m:
            items.append((m.group(1).strip(), float(m.group(2))))
        else:
            items.append((part, None))
    return items or [(product, None)]


def collect_records(paths, source_map):
    records = []
    exceptions = []
    for path in paths:
        prefer_dmy = "lazada" in path.stem.lower()
        source = guess_source(path, source_map)
        iterator = iter_excel_rows(path) if path.suffix.lower() in {".xlsx", ".xlsm"} else iter_csv_rows(path)
        for raw in iterator:
            flags = []
            order_id = fullwidth_to_half(str(raw.get("order_id") or "")).strip()
            product_raw = str(raw.get("product") or "").strip()
            order_date, date_flag = parse_date(raw.get("order_date"), prefer_day_first=prefer_dmy)
            if date_flag:
                flags.append(date_flag)
            qty, qty_flag = parse_qty(raw.get("qty"))
            if qty_flag:
                flags.append(qty_flag)
            amount, amount_flag = parse_amount(raw.get("amount"))
            if amount_flag:
                flags.append(amount_flag)
            customer = fullwidth_to_half(str(raw.get("customer") or "")).strip()
            notes = str(raw.get("notes") or "").strip()

            combo = split_combo_product(product_raw)
            combo_split = len(combo) > 1
            if combo_split:
                flags.append("combo_line_split")

            for product, part_qty in combo:
                this_qty = part_qty if part_qty is not None else qty
                this_amount = amount
                # 组合行若未给出分项金额，金额留在第一行，其余标注待分摊
                rec = {
                    "source": source,
                    "order_id": order_id,
                    "order_date": order_date,
                    "product": normalize_product(product),
                    "qty": this_qty,
                    "amount_cny": this_amount if not (combo_split and part_qty is not None and product != normalize_product(combo[0][0]) and this_amount is not None) else this_amount,
                    "customer": customer,
                    "source_file": path.name,
                    "flags": "",
                    "raw_notes": notes,
                }
                rec_flags = list(flags)
                if combo_split and this_amount is not None:
                    rec_flags.append("combo_amount_unallocated")
                if rec["amount_cny"] == 0:
                    rec_flags.append("zero_amount_possible_cancel")
                rec["flags"] = ";".join(rec_flags)
                if not order_id or order_date is None or rec["qty"] is None or rec["amount_cny"] is None:
                    exceptions.append({**rec, "reason": rec["flags"] or "missing_required_field"})
                else:
                    records.append(rec)
                if combo_split:
                    # only keep amount on first split line to avoid double counting
                    amount = 0.0 if amount is not None else None
        # iterator exhausted
    return records, exceptions


def deduplicate(records):
    kept = []
    duplicates = []
    seen = set()
    for rec in records:
        key = (rec["order_id"], rec["product"], rec["qty"], rec["amount_cny"])
        if key in seen:
            duplicates.append({**rec, "reason": "exact_or_equivalent_duplicate"})
            continue
        seen.add(key)
        kept.append(rec)
    return kept, duplicates


def style_sheet(ws, currency_cols=(), date_cols=()):
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = thin
            cell.alignment = Alignment(vertical="center")
    for col_name in currency_cols:
        if col_name in [c.value for c in ws[1]]:
            idx = [c.value for c in ws[1]].index(col_name) + 1
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=idx).number_format = '#,##0.00'
    for col_name in date_cols:
        if col_name in [c.value for c in ws[1]]:
            idx = [c.value for c in ws[1]].index(col_name) + 1
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=idx).number_format = "YYYY-MM-DD"
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        maxlen = 0
        for cell in ws[letter]:
            maxlen = max(maxlen, len(str(cell.value)) if cell.value is not None else 0)
        ws.column_dimensions[letter].width = min(36, max(12, maxlen + 2))
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22


def write_output(out_path: Path, cleaned, duplicates, exceptions):
    df = pd.DataFrame(cleaned)
    if df.empty:
        raise SystemExit("没有解析到有效明细行，请检查表头是否可识别。")
    df = df.sort_values(["order_date", "source", "order_id"]).reset_index(drop=True)
    df["order_date"] = pd.to_datetime(df["order_date"])

    by_date_source = (
        df.groupby(["order_date", "source"], dropna=False)
        .agg(orders=("order_id", "nunique"), qty=("qty", "sum"), amount_cny=("amount_cny", "sum"))
        .reset_index()
    )
    by_product = (
        df.groupby("product", dropna=False)
        .agg(orders=("order_id", "nunique"), qty=("qty", "sum"), amount_cny=("amount_cny", "sum"))
        .reset_index()
        .sort_values("amount_cny", ascending=False)
    )
    by_source = (
        df.groupby("source", dropna=False)
        .agg(orders=("order_id", "nunique"), qty=("qty", "sum"), amount_cny=("amount_cny", "sum"))
        .reset_index()
    )

    wb = Workbook()

    def dump(ws, frame, currency_cols=(), date_cols=()):
        for r_idx, row in enumerate(dataframe_to_rows(frame, index=False, header=True), start=1):
            for c_idx, value in enumerate(row, start=1):
                if hasattr(value, "to_pydatetime"):
                    value = value.to_pydatetime()
                ws.cell(row=r_idx, column=c_idx, value=value)
        style_sheet(ws, currency_cols=currency_cols, date_cols=date_cols)

    ws1 = wb.active
    ws1.title = "清洗明细"
    display = df.copy()
    dump(ws1, display, currency_cols=("amount_cny",), date_cols=("order_date",))

    ws2 = wb.create_sheet("按日期渠道汇总")
    dump(ws2, by_date_source, currency_cols=("amount_cny",), date_cols=("order_date",))

    ws3 = wb.create_sheet("按商品汇总")
    dump(ws3, by_product, currency_cols=("amount_cny",))

    ws4 = wb.create_sheet("按渠道汇总")
    dump(ws4, by_source, currency_cols=("amount_cny",))

    ws5 = wb.create_sheet("重复已剔除")
    if duplicates:
        dump(ws5, pd.DataFrame(duplicates), currency_cols=("amount_cny",), date_cols=("order_date",))
    else:
        ws5["A1"] = "无重复行"

    ws6 = wb.create_sheet("异常待核")
    if exceptions:
        dump(ws6, pd.DataFrame(exceptions), currency_cols=("amount_cny",), date_cols=("order_date",))
    else:
        ws6["A1"] = "无解析失败行"

    ws7 = wb.create_sheet("处理说明")
    notes = [
        ["本文件由 clean_orders.py 自动生成，请先看本页再改数。"],
        ["清洗明细", "已统一日期为 YYYY-MM-DD，金额为数字，重复订单已剔除（详见「重复已剔除」）。"],
        ["组合商品", "「A + B*2」会拆成多行；金额若无法分摊会记 0 并在 flags 中标注 combo_amount_unallocated，需人工分摊。"],
        ["零金额", "flags 含 zero_amount_possible_cancel 的行可能是取消单，默认保留，可按需删除。"],
        ["汇总表", "「按日期渠道汇总 / 按商品汇总 / 按渠道汇总」相当于透视结果，可直接筛选。"],
    ]
    for r, row in enumerate(notes, start=1):
        for c, val in enumerate(row, start=1):
            ws7.cell(row=r, column=c, value=val)
        ws7.row_dimensions[r].height = 20
    ws7.column_dimensions["A"].width = 16
    ws7.column_dimensions["B"].width = 90

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {
        "cleaned_rows": int(len(df)),
        "unique_orders": int(df["order_id"].nunique()),
        "duplicates_removed": len(duplicates),
        "exceptions": len(exceptions),
        "total_amount": float(df["amount_cny"].sum()),
        "date_min": str(df["order_date"].min().date()),
        "date_max": str(df["order_date"].max().date()),
    }


def parse_source_map(text: str) -> dict:
    mapping = {}
    if not text:
        return mapping
    for part in text.split(","):
        if "=" not in part:
            continue
        label, filename = part.split("=", 1)
        mapping[Path(filename.strip()).name] = label.strip()
    return mapping


def main(argv=None):
    parser = argparse.ArgumentParser(description="清洗并合并多个 Excel/CSV 订单表")
    parser.add_argument("inputs", nargs="+", help="输入的 xlsx/csv 文件")
    parser.add_argument("--out", required=True, help="输出 xlsx 路径")
    parser.add_argument("--source-map", default="", help="可选：shopee=01.xlsx,lazada=02.csv")
    args = parser.parse_args(argv)

    paths = [Path(p) for p in args.inputs]
    missing = [str(p) for p in paths if not p.exists()]
    if missing:
        raise SystemExit("找不到输入文件: " + ", ".join(missing))

    source_map = parse_source_map(args.source_map)
    records, exceptions = collect_records(paths, source_map)
    cleaned, duplicates = deduplicate(records)
    stats = write_output(Path(args.out), cleaned, duplicates, exceptions)
    print("完成:", args.out)
    for key, value in stats.items():
        print(f"  {key}: {value}")
    return stats


if __name__ == "__main__":
    main()
