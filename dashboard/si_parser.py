"""用于解析格式不规范的 2026 年 SI 工作表。

对外只需调用 ``parse_si_workbook(uploaded_file)``。当源表的标题行、月份列位置或
表头写法变化时，优先在本文件调整识别规则，而不影响 Flask 接口和前端代码。
"""
from __future__ import annotations

import re
from io import BytesIO

import pandas as pd

DIMENSIONS = {
    "channel": ("通路", "渠道", "channel"),
    "region": ("区域", "地区", "国家", "region", "country"),
    "productCategory": ("产品大类", "产品品类", "品类", "category"),
    "productModel": ("产品型号", "型号", "model", "sku"),
}


def excel_column_name(index: int) -> str:
    """将从 0 开始的 DataFrame 列序号转换为 Excel 列名，例如 30 -> AE。"""
    result = ""
    index += 1
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def clean_header(value: object) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip()
    return re.sub(r"\.0$", "", text)


def find_si_sheet(workbook: pd.ExcelFile) -> str:
    """优先选择名为 SI 的 Sheet，避免误选“SI目标/明细”等相近工作表。"""
    exact = next((name for name in workbook.sheet_names if str(name).strip().upper() == "SI"), None)
    if exact:
        return exact
    candidates = [name for name in workbook.sheet_names if "si" in str(name).lower()]
    if not candidates:
        raise ValueError("未找到 SI 工作表")
    return candidates[0]


def find_header_row(raw: pd.DataFrame) -> int:
    """在前 20 行里定位同时包含“通路/区域/产品型号”的真实表头行。"""
    required_groups = (DIMENSIONS["channel"], DIMENSIONS["region"], DIMENSIONS["productModel"])
    for row_index in range(min(20, len(raw))):
        cells = [clean_header(value).lower() for value in raw.iloc[row_index].tolist()]
        if all(any(any(alias.lower() in cell for alias in aliases) for cell in cells) for aliases in required_groups):
            return row_index
    raise ValueError("未识别到 SI 表头，请确认存在通路、区域和产品型号列")


def find_dimension_columns(headers: list[str]) -> dict[str, int]:
    positions = {}
    for field, aliases in DIMENSIONS.items():
        position = next((index for index, header in enumerate(headers) if any(alias.lower() == header.lower() for alias in aliases)), None)
        if position is None:
            # 对“产品大类（一级）”等扩展写法容错。
            position = next((index for index, header in enumerate(headers) if any(alias.lower() in header.lower() for alias in aliases)), None)
        if position is None:
            raise ValueError(f"SI 表中缺少“{aliases[0]}”列")
        positions[field] = position
    return positions


def parse_2026_month(header: str) -> int | None:
    """识别 2601、2601.0、26年1月、2026-01 等月份表头，年度总计列不会匹配。"""
    compact = header.replace(" ", "")
    compact_match = re.fullmatch(r"(?:26|2026)(0[1-9]|1[0-2])", compact)
    if compact_match:
        return int(compact_match.group(1))
    named_match = re.fullmatch(r"(?:26|2026)年?(1[0-2]|[1-9])月?", compact)
    return int(named_match.group(1)) if named_match else None


def parse_si_workbook(uploaded_file) -> dict:
    """解析 SI 文件为前端友好的 JSON 可序列化字典。

    返回的 ``monthly`` 用于月度图表/卡片；``records`` 用于可筛选的产品明细表。
    不依赖固定 AE 列：只要表头能识别为 2026 年月份，就可适配后续列移动。
    """
    raw_bytes = uploaded_file.read()
    uploaded_file.seek(0)
    workbook = pd.ExcelFile(BytesIO(raw_bytes))
    sheet_name = find_si_sheet(workbook)
    raw = pd.read_excel(workbook, sheet_name=sheet_name, header=None)
    header_row = find_header_row(raw)
    headers = [clean_header(value) or f"__column_{index}" for index, value in enumerate(raw.iloc[header_row].tolist())]
    dimensions = find_dimension_columns(headers)
    month_columns = {month: index for index, header in enumerate(headers) if (month := parse_2026_month(header)) is not None}
    if not month_columns:
        raise ValueError("SI 表中未识别到 2026 年月度列，例如 2601 或 26年1月")

    data = raw.iloc[header_row + 1:].copy().reset_index(drop=True)
    data.columns = headers
    dimension_headers = [headers[index] for index in dimensions.values()]
    # 有些 Excel 为了美观合并了通路/区域单元格，向下填充是安全的解析兜底。
    data[dimension_headers] = data[dimension_headers].ffill()
    data = data[data[headers[dimensions["productModel"]]].notna()].copy()

    month_header_by_number = {month: headers[index] for month, index in month_columns.items()}
    for header in month_header_by_number.values():
        data[header] = pd.to_numeric(data[header], errors="coerce").fillna(0)

    records = []
    for _, row in data.iterrows():
        monthly_values = {f"2026-{month:02d}": float(row[month_header_by_number[month]]) for month in sorted(month_header_by_number)}
        records.append({
            "channel": str(row[headers[dimensions["channel"]]]).strip(),
            "region": str(row[headers[dimensions["region"]]]).strip(),
            "productCategory": str(row[headers[dimensions["productCategory"]]]).strip(),
            "productModel": str(row[headers[dimensions["productModel"]]]).strip(),
            "monthly": monthly_values,
            "annualTotal": round(sum(monthly_values.values()), 2),
        })

    monthly = []
    for month in sorted(month_header_by_number):
        key = f"2026-{month:02d}"
        monthly.append({
            "key": key,
            "label": f"26年{month}月",
            "excelColumn": excel_column_name(month_columns[month]),
            "total": round(sum(record["monthly"][key] for record in records), 2),
        })
    return {
        "schemaVersion": "si-v1",
        "source": "SI",
        "sheet": sheet_name,
        "headerRow": header_row + 1,
        "year": 2026,
        "recordCount": len(records),
        "annualTotal": round(sum(record["annualTotal"] for record in records), 2),
        "monthly": monthly,
        "records": records,
    }
