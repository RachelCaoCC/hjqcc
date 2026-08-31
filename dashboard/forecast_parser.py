"""解析销售预测提报与费用预测提报工作表，输出与 SI/SO 对齐的月度 JSON。"""
from __future__ import annotations

import re
from io import BytesIO

import pandas as pd


def text(value) -> str | None:
    if value is None or pd.isna(value):
        return None
    result = str(value).strip()
    return result or None


def number(value) -> float:
    try:
        return float(value) if not pd.isna(value) else 0.0
    except (TypeError, ValueError):
        return 0.0


def find_sheet(workbook: pd.ExcelFile, *names: str) -> str:
    for name in names:
        exact = next((sheet for sheet in workbook.sheet_names if str(sheet).strip() == name), None)
        if exact:
            return exact
    for name in names:
        partial = next((sheet for sheet in workbook.sheet_names if name in str(sheet)), None)
        if partial:
            return partial
    raise ValueError("未找到 Sheet：" + " / ".join(names))


def month_from_header(value) -> int | None:
    match = re.search(r"(1[0-2]|[1-9])月", text(value) or "")
    return int(match.group(1)) if match else None


def monthly_summary(records: list[dict], month_count: int = 6) -> list[dict]:
    return [
        {
            "key": f"2026-{month:02d}",
            "label": f"26年{month}月",
            "total": round(sum(record["monthly"].get(f"2026-{month:02d}", 0) for record in records), 2),
        }
        for month in range(1, month_count + 1)
    ]


def parse_sales_forecast_sheet(raw: pd.DataFrame, sheet_name: str) -> dict:
    """解析三层表头的销售预测提报；每月仅使用“本月预测”列。"""
    if len(raw) < 4:
        raise ValueError("销售预测提报数据不足")
    header, month_header, forecast_header = raw.iloc[0], raw.iloc[1], raw.iloc[2]
    names = {text(value): index for index, value in enumerate(header) if text(value)}
    required = ["渠道", "区域", "提报人", "产品大类", "产品型号", "预测分类"]
    missing = [name for name in required if name not in names]
    if missing:
        raise ValueError("销售预测提报缺少字段：" + "、".join(missing))

    monthly_columns = {}
    current_month = None
    for column in range(len(raw.columns)):
        month = month_from_header(month_header.iloc[column])
        if month:
            current_month = month
        if text(forecast_header.iloc[column]) == "本月预测" and current_month:
            monthly_columns[current_month] = column
    if not monthly_columns:
        raise ValueError("销售预测提报中未识别到“本月预测”月度列")

    dimension_columns = {field: names[field] for field in ["渠道", "区域", "提报人", "产品大类", "产品型号"]}
    data = raw.iloc[3:].copy().reset_index(drop=True)
    data.iloc[:, list(dimension_columns.values())] = data.iloc[:, list(dimension_columns.values())].ffill()
    records = []
    for _, row in data.iterrows():
        forecast_type = text(row.iloc[names["预测分类"]])
        if forecast_type == "小计":
            continue
        if not any(not pd.isna(row.iloc[column]) for column in monthly_columns.values()):
            continue
        monthly = {f"2026-{month:02d}": number(row.iloc[column]) for month, column in sorted(monthly_columns.items())}
        records.append({
            "channel": text(row.iloc[dimension_columns["渠道"]]) or "未分类",
            "region": text(row.iloc[dimension_columns["区域"]]) or "未分类",
            "productCategory": text(row.iloc[dimension_columns["产品大类"]]) or "未分类",
            "productModel": text(row.iloc[dimension_columns["产品型号"]]) or "未分类",
            "reporter": text(row.iloc[dimension_columns["提报人"]]),
            "forecastType": forecast_type,
            "opportunitySource": text(row.iloc[names.get("商机来源")]) if names.get("商机来源") is not None else None,
            "conversionStage": text(row.iloc[names.get("商机转化进度")]) if names.get("商机转化进度") is not None else None,
            "contractDate": text(row.iloc[names.get("预估合同签署完成时间")]) if names.get("预估合同签署完成时间") is not None else None,
            "monthly": monthly,
            "annualTotal": round(sum(monthly.values()), 2),
        })
    return {
        "schemaVersion": "sales-forecast-v1", "source": "销售预测", "sheet": sheet_name,
        "headerRow": 1, "year": 2026, "recordCount": len(records),
        "annualTotal": round(sum(record["annualTotal"] for record in records), 2),
        "monthly": monthly_summary(records), "records": records,
    }


def parse_expense_forecast_sheet(raw: pd.DataFrame, sheet_name: str) -> dict:
    """解析单行表头的费用预测提报；费用包和费用科目映射为产品维度。"""
    if len(raw) < 2:
        raise ValueError("费用预测提报数据不足")
    header = {text(value): index for index, value in enumerate(raw.iloc[0]) if text(value)}
    required = ["渠道", "区域", "国家", "负责人", "费用包类型", "费用科目"]
    missing = [name for name in required if name not in header]
    if missing:
        raise ValueError("费用预测提报缺少字段：" + "、".join(missing))
    monthly_columns = {month_from_header(name): index for name, index in header.items() if month_from_header(name) and month_from_header(name) <= 6}
    if not monthly_columns:
        raise ValueError("费用预测提报中未识别到 1-6 月列")
    records = []
    for _, row in raw.iloc[1:].iterrows():
        if not any(not pd.isna(row.iloc[column]) for column in monthly_columns.values()):
            continue
        monthly = {f"2026-{month:02d}": number(row.iloc[column]) for month, column in sorted(monthly_columns.items())}
        records.append({
            "channel": text(row.iloc[header["渠道"]]) or "未分类",
            "region": text(row.iloc[header["区域"]]) or "未分类",
            "productCategory": text(row.iloc[header["费用包类型"]]) or "未分类",
            "productModel": text(row.iloc[header["费用科目"]]) or "未分类",
            "country": text(row.iloc[header["国家"]]), "owner": text(row.iloc[header["负责人"]]),
            "monthly": monthly, "annualTotal": round(sum(monthly.values()), 2),
        })
    return {
        "schemaVersion": "expense-forecast-v1", "source": "费用预测", "sheet": sheet_name,
        "headerRow": 1, "year": 2026, "recordCount": len(records),
        "annualTotal": round(sum(record["annualTotal"] for record in records), 2),
        "monthly": monthly_summary(records), "records": records,
    }


def parse_forecast_workbook(uploaded_file) -> dict:
    """一次读取同一工作簿中的销售预测提报和费用预测提报。"""
    raw_bytes = uploaded_file.read()
    uploaded_file.seek(0)
    workbook = pd.ExcelFile(BytesIO(raw_bytes))
    sales_sheet = find_sheet(workbook, "销售预测提报")
    expense_sheet = find_sheet(workbook, "费用预测提报", "费用预测")
    sales = parse_sales_forecast_sheet(pd.read_excel(workbook, sheet_name=sales_sheet, header=None), sales_sheet)
    expenses = parse_expense_forecast_sheet(pd.read_excel(workbook, sheet_name=expense_sheet, header=None), expense_sheet)
    return {"schemaVersion": "forecast-workbook-v1", "sales": sales, "expenses": expenses}
