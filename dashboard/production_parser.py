"""销售预测、库存与排产工作簿解析器。"""
from __future__ import annotations
import re
from io import BytesIO
import pandas as pd

def _text(value):
    if value is None or pd.isna(value): return None
    value = str(value).strip()
    return value or None

def _number(value):
    if value is None or pd.isna(value): return 0.0
    match = re.search(r"-?\d+(?:\.\d+)?", str(value).replace(',', ''))
    return float(match.group()) if match else 0.0

def parse_production_workbook(uploaded_file):
    raw = uploaded_file.read(); uploaded_file.seek(0)
    book = pd.ExcelFile(BytesIO(raw))
    monthly_sheets = [(int(match.group(1)), name) for name in book.sheet_names if (match := re.search(r"26年(\d{1,2})月", str(name)))]
    sheet_name = max(monthly_sheets)[1] if monthly_sheets else book.sheet_names[0]
    raw_df = pd.read_excel(book, sheet_name=sheet_name, header=None)
    if raw_df.shape[1] < 21 or len(raw_df) < 3: raise ValueError('排产工作表结构不完整')
    month_columns = {}
    for col in range(8, min(14, raw_df.shape[1])):
        match = re.search(r'(\d{1,2})月', _text(raw_df.iloc[1, col]) or '')
        if match: month_columns[int(match.group(1))] = col
    if not month_columns: raise ValueError('未识别到销售预测月份列')
    records = []
    for _, row in raw_df.iloc[2:].iterrows():
        model = _text(row.iloc[3])
        if not model: continue
        forecast = {f'2026-{month:02d}': _number(row.iloc[col]) for month, col in sorted(month_columns.items())}
        production = {f'2026-{month:02d}': _number(row.iloc[20 + index]) for index, month in enumerate(sorted(month_columns)) if 20 + index < len(row)}
        inventory = sum(_number(row.iloc[col]) for col in (15, 16, 17, 18, 19) if col < len(row))
        planned = sum(production.values())
        records.append({'region': _text(row.iloc[1]) or '未分类', 'area': _text(row.iloc[0]) or '未分类', 'productCategory': _text(row.iloc[2]) or '未分类', 'productModel': model, 'forecast': forecast, 'production': production, 'forecastTotal': round(sum(forecast.values()), 2), 'inventory': round(inventory, 2), 'plannedProduction': round(planned, 2), 'productionStatus': _text(row.iloc[20])})
    monthly = [{'key': f'2026-{month:02d}', 'label': f'26年{month}月', 'forecast': round(sum(r['forecast'].get(f'2026-{month:02d}', 0) for r in records), 2), 'production': round(sum(r['production'].get(f'2026-{month:02d}', 0) for r in records), 2)} for month in sorted(month_columns)]
    planned_rows = [r for r in records if r['plannedProduction'] > 0]
    return {'schemaVersion': 'production-v1', 'sheet': sheet_name, 'year': 2026, 'recordCount': len(records), 'summary': {'forecast': round(sum(r['forecastTotal'] for r in records), 2), 'inventory': round(sum(r['inventory'] for r in records), 2), 'plannedProduction': round(sum(r['plannedProduction'] for r in records), 2), 'plannedRows': len(planned_rows), 'totalRows': len(records)}, 'monthly': monthly, 'records': records}
