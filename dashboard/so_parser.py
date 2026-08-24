"""解析海外区域 SO 日报最后一个 Sheet，并输出与 SI 相同的 JSON 结构。"""
from __future__ import annotations

import ast
import re
from io import BytesIO

from openpyxl import load_workbook


MONTH_COLUMNS = {month: 4 + month for month in range(1, 13)}  # 0-based E:P
CELL_REFERENCE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")
SUMIF_FORMULA = re.compile(
    r'^=SUMIF\(\$?([A-Z]{1,3}):\$?([A-Z]{1,3}),(.+),\$?([A-Z]{1,3}):\$?([A-Z]{1,3})\)$'
)
RANGE_REFERENCE = re.compile(r"^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$")


def column_index(column_name: str) -> int:
    """将 Excel 列名转为从 1 开始的列序号。"""
    value = 0
    for char in column_name:
        value = value * 26 + ord(char) - 64
    return value


def numeric_value(value) -> float:
    """空值、文本备注按 0 处理；日报数据中的数字统一转为 float。"""
    if value in (None, "", "/"):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def evaluate_arithmetic(expression: str) -> float:
    """仅执行替换后的数字加减表达式，拒绝任何非算术内容。"""
    node = ast.parse(expression, mode="eval")

    def visit(current):
        if isinstance(current, ast.Expression):
            return visit(current.body)
        if isinstance(current, ast.Constant) and isinstance(current.value, (int, float)):
            return float(current.value)
        if isinstance(current, ast.UnaryOp) and isinstance(current.op, (ast.UAdd, ast.USub)):
            result = visit(current.operand)
            return result if isinstance(current.op, ast.UAdd) else -result
        if isinstance(current, ast.BinOp) and isinstance(current.op, (ast.Add, ast.Sub)):
            left, right = visit(current.left), visit(current.right)
            return left + right if isinstance(current.op, ast.Add) else left - right
        raise ValueError("存在不支持的 SO 公式")

    return visit(node)


def criterion_value(sheet, criterion: str, current_row: int) -> str:
    """取得 SUMIF/SUMIFS 条件中的固定文本或单元格文本。"""
    criterion = criterion.strip()
    if criterion.startswith('"') and criterion.endswith('"'):
        return criterion[1:-1]
    reference = CELL_REFERENCE.fullmatch(criterion)
    if reference:
        return str(sheet.cell(int(reference.group(2)), column_index(reference.group(1))).value or "").strip()
    # Excel 在 SUMIFS 中使用 $Y:$Y 作为条件时，按公式所在行隐式取交叉单元格 Y[row]。
    range_match = RANGE_REFERENCE.fullmatch(criterion)
    if range_match and range_match.group(1) == range_match.group(2):
        return str(sheet.cell(current_row, column_index(range_match.group(1))).value or "").strip()
    raise ValueError(f"暂不支持的汇总条件：{criterion}")


def range_column(range_expression: str) -> int:
    match = RANGE_REFERENCE.fullmatch(range_expression.strip())
    if not match or match.group(1) != match.group(2):
        raise ValueError(f"暂不支持的汇总范围：{range_expression}")
    return column_index(match.group(1))


def resolve_cell(sheet, row: int, column: int, cache: dict[tuple[int, int], float], stack: set[tuple[int, int]]) -> float:
    """递归读取单元格；支持 SO 明细中引用其他区域块的加减公式。"""
    key = (row, column)
    if key in cache:
        return cache[key]
    if key in stack:
        raise ValueError("SO 公式存在循环引用")
    stack.add(key)
    value = sheet.cell(row, column).value
    if not isinstance(value, str) or not value.startswith("="):
        result = numeric_value(value)
    else:
        if value.startswith("=SUMIFS(") and value.endswith(")"):
            arguments = [argument.strip() for argument in value[8:-1].split(",")]
            if len(arguments) < 3 or len(arguments) % 2 == 0:
                raise ValueError(f"格式错误的 SUMIFS 公式：{value}")
            sum_column = range_column(arguments[0])
            conditions = [(range_column(arguments[index]), criterion_value(sheet, arguments[index + 1], row)) for index in range(1, len(arguments), 2)]
            result = sum(
                resolve_cell(sheet, current_row, sum_column, cache, stack)
                for current_row in range(1, sheet.max_row + 1)
                if all(str(sheet.cell(current_row, criteria_column).value or "").strip() == target for criteria_column, target in conditions)
            )
            stack.remove(key)
            cache[key] = result
            return result

        sumif_match = SUMIF_FORMULA.match(value)
        if sumif_match:
            criteria_start, criteria_end, criteria, sum_start, sum_end = sumif_match.groups()
            if criteria_start != criteria_end or sum_start != sum_end:
                raise ValueError(f"暂不支持多列 SUMIF 公式：{value}")
            target = criterion_value(sheet, criteria, row)
            criteria_column = column_index(criteria_start)
            sum_column = column_index(sum_start)
            result = sum(
                resolve_cell(sheet, current_row, sum_column, cache, stack)
                for current_row in range(1, sheet.max_row + 1)
                if str(sheet.cell(current_row, criteria_column).value or "").strip() == target
            )
            stack.remove(key)
            cache[key] = result
            return result

        def replace_reference(match):
            reference_column = column_index(match.group(1))
            reference_row = int(match.group(2))
            return str(resolve_cell(sheet, reference_row, reference_column, cache, stack))

        expression = CELL_REFERENCE.sub(replace_reference, value[1:])
        result = evaluate_arithmetic(expression)
    stack.remove(key)
    cache[key] = result
    return result


def parse_so_workbook(uploaded_file) -> dict:
    """解析最后一个日报 Sheet，返回与 ``parse_si_workbook`` 对齐的数据结构。

    该 SO 表的最终分区域数据在 A:U：第 3 行表头、E:P 为 1 至 12 月。
    最终月度值可能是公式（例如 ``=Z4-AN4-BA4``），函数会引用右侧原始区块计算。
    """
    raw_bytes = uploaded_file.read()
    uploaded_file.seek(0)
    workbook = load_workbook(BytesIO(raw_bytes), data_only=False, read_only=False)
    sheet = workbook[workbook.sheetnames[-1]]
    if [sheet.cell(3, column).value for column in range(1, 5)] != ["国家/区域", "通路", "产品大类", "产品型号"]:
        raise ValueError("最后一个 SO Sheet 不符合预期：第 3 行应为国家/区域、通路、产品大类、产品型号")

    records, cache = [], {}
    for row in range(4, sheet.max_row + 1):
        region = sheet.cell(row, 1).value
        channel = sheet.cell(row, 2).value
        category = sheet.cell(row, 3).value
        model = sheet.cell(row, 4).value
        # “分产品情况”及其后内容缺少通路字段，属于汇总区，必须排除避免重复统计。
        if not all(value not in (None, "") for value in (region, channel, category, model)):
            continue
        monthly_values = {
            f"2026-{month:02d}": round(resolve_cell(sheet, row, column, cache, set()), 2)
            for month, column in MONTH_COLUMNS.items()
        }
        records.append({
            "channel": str(channel).strip(),
            "region": str(region).strip(),
            "productCategory": str(category).strip(),
            "productModel": str(model).strip(),
            "monthly": monthly_values,
            "annualTotal": round(sum(monthly_values.values()), 2),
            "dailyTotal": round(resolve_cell(sheet, row, 20, cache, set()), 2),
        })
    if not records:
        raise ValueError("最后一个 SO Sheet 未找到可用的分区域产品明细")

    monthly = []
    for month, column in MONTH_COLUMNS.items():
        key = f"2026-{month:02d}"
        monthly.append({
            "key": key,
            "label": f"26年{month}月",
            "excelColumn": chr(64 + column),
            "total": round(sum(record["monthly"][key] for record in records), 2),
        })
    return {
        "schemaVersion": "so-v1",
        "source": "SO",
        "sheet": sheet.title,
        "headerRow": 3,
        "year": 2026,
        "recordCount": len(records),
        "annualTotal": round(sum(record["annualTotal"] for record in records), 2),
        "dailyTotal": round(sum(record["dailyTotal"] for record in records), 2),
        "monthly": monthly,
        "records": records,
    }
