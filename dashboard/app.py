"""月度经营业绩达成看板：Excel 上传、汇总分析与 JSON API。"""
from __future__ import annotations

import math
import re
from io import BytesIO

import pandas as pd
from flask import Flask, jsonify, render_template, request

from si_parser import parse_si_workbook
from so_parser import parse_so_workbook
from forecast_parser import parse_forecast_workbook
from production_parser import parse_production_workbook

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

DATA_SOURCES = {
    "budget": {"label": "预算", "metric": "预算"},
    "forecast": {"label": "预测", "metric": "预测"},
    "si": {"label": "实际 SI", "metric": "SI"},
    "so": {"label": "实际 SO", "metric": "SO"},
}
ALLOWED_EXTENSIONS = {"xlsx", "xls", "csv"}


def api_error(message: str, status: int = 400):
    return jsonify({"status": "error", "message": message}), status


def json_safe(value):
    """递归清理 Pandas/NumPy 产生的 NaN、Infinity，确保响应可被浏览器 JSON.parse。"""
    if value is None:
        return None
    if isinstance(value, dict):
        return {key: json_safe(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_safe(item) for item in value]
    if isinstance(value, (float, int)):
        return None if isinstance(value, float) and (math.isnan(value) or math.isinf(value)) else value
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(value, "item"):
        return json_safe(value.item())
    return value


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def read_dataframe(uploaded_file, metric: str | None = None, source: str | None = None) -> tuple[pd.DataFrame, dict]:
    """读取上传文件；指定指标时遍历 Sheet/前几行表头，避免误选汇总 Sheet。"""
    raw = uploaded_file.read()
    uploaded_file.seek(0)
    suffix = uploaded_file.filename.rsplit(".", 1)[-1].lower()
    if suffix == "csv":
        frame = pd.read_csv(BytesIO(raw))
        return frame, {"sheets": 1, "sheet": "CSV"}

    workbook = pd.ExcelFile(BytesIO(raw))
    if not workbook.sheet_names:
        raise ValueError("Excel 中没有可读取的工作表")
    if metric:
        # 预算/预测等文件常在前两行放置合并标题，逐行探测真实表头。
        for sheet_name in workbook.sheet_names:
            for header_row in range(min(5, len(pd.read_excel(workbook, sheet_name=sheet_name, header=None, nrows=5)))):
                candidate = pd.read_excel(workbook, sheet_name=sheet_name, header=header_row)
                canonical_names = {canonical_column(column) for column in candidate.columns}
                if metric in canonical_names:
                    return candidate, {"sheets": len(workbook.sheet_names), "sheet": str(sheet_name), "headerRow": header_row + 1}
        if metric == "预算" and source == "budget":
            # 目标类工作簿可能没有“预算”字段，而是按 1月…12月分列。
            for sheet_name in workbook.sheet_names:
                if not any(keyword in str(sheet_name) for keyword in ("目标", "预算", "费用预测")):
                    continue
                candidate = pd.read_excel(workbook, sheet_name=sheet_name, header=0)
                month_columns = [column for column in candidate.columns if re.search(r"^(?:26年)?(?:1[0-2]|[1-9])月$", str(column).strip())]
                if not month_columns:
                    continue
                rename = {column: canonical_column(column) for column in candidate.columns}
                channel_column = next((column for column, name in rename.items() if name == "渠道"), None)
                region_column = next((column for column, name in rename.items() if name == "区域"), None)
                if channel_column is None or region_column is None:
                    continue
                budget = pd.DataFrame({
                    "渠道": candidate[channel_column].fillna("未分类"),
                    "区域": candidate[region_column].fillna("未分类"),
                    "预算": candidate[month_columns].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1),
                })
                return budget, {"sheets": len(workbook.sheet_names), "sheet": str(sheet_name), "headerRow": 1, "derivedFromMonths": True}
        raise ValueError(f"未识别到{metric}列，请确认工作簿中存在预算/目标字段")

    candidates = [(sheet_name, pd.read_excel(workbook, sheet_name=sheet_name)) for sheet_name in workbook.sheet_names]
    selected_name, selected = max(candidates, key=lambda item: item[1].dropna(how="all").shape[0])
    return selected, {"sheets": len(candidates), "sheet": str(selected_name)}


def canonical_column(name: object) -> str | None:
    value = str(name).strip().lower().replace("_", " ")
    if any(key in value for key in ("渠道", "通路", "channel")):
        return "渠道"
    if any(key in value for key in ("区域", "大区", "地区", "国家", "region", "country", "market")):
        return "区域"
    if any(key in value for key in ("预算", "budget", "target", "目标")):
        return "预算"
    if any(key in value for key in ("预测", "forecast", "fcst")):
        return "预测"
    if value in {"si", "sell in", "sell-in"} or "入库" in value:
        return "SI"
    if value in {"so", "sell out", "sell-out"} or "出库" in value:
        return "SO"
    return None


def normalize_frame(frame: pd.DataFrame, metric: str) -> pd.DataFrame:
    """标准化常见中英文列名并按 渠道/区域 聚合。"""
    rename_map = {column: canonical_column(column) for column in frame.columns}
    rename_map = {old: new for old, new in rename_map.items() if new}
    cleaned = frame.rename(columns=rename_map).copy()
    if metric not in cleaned.columns:
        raise ValueError(f"未识别到“{metric}”列，请检查表头命名")
    for key in ("渠道", "区域"):
        if key not in cleaned.columns:
            cleaned[key] = "未分类"
        cleaned[key] = cleaned[key].fillna("未分类").astype(str).str.strip().replace("", "未分类")
    cleaned[metric] = pd.to_numeric(cleaned[metric], errors="coerce").fillna(0)
    return cleaned.groupby(["渠道", "区域"], as_index=False)[metric].sum()


def number(value: object) -> float:
    if value is None or pd.isna(value):
        return 0.0
    return float(value)


def nullable_number(value: object) -> float | None:
    """将数据值转为数字；空单元格或未上传的数据源保持为空。"""
    if value is None or pd.isna(value):
        return None
    return float(value)


def percent(numerator: object, denominator: object) -> float | None:
    numerator_value = nullable_number(numerator)
    denominator_value = nullable_number(denominator)
    if numerator_value is None or denominator_value in (None, 0):
        return None
    return round(numerator_value / denominator_value * 100, 1)


def format_percent(value: float | None) -> str:
    return "—" if value is None else f"{value:.1f}%"


def build_insight(title: str, record: dict | None, metric: str, rate_key: str) -> dict:
    if not record:
        return {"title": title, "content": "暂无可用于比较的区域数据"}
    location = " / ".join(filter(None, [record.get("渠道"), record.get("区域")]))
    return {
        "title": title,
        "content": f"{location}，{metric} {record.get(metric, 0):,.0f}，预算达成 {format_percent(record.get(rate_key))}",
    }


def analyse(files: dict) -> dict:
    frames, source_meta = [], {}
    forecast_payload = None
    for source, config in DATA_SOURCES.items():
        if source not in files:
            continue
        if source == "si":
            parsed = parse_si_workbook(files[source])
            frame = pd.DataFrame([
                {"渠道": record["channel"], "区域": record["region"], "SI": record["annualTotal"]}
                for record in parsed["records"]
            ])
            normalized = frame.groupby(["渠道", "区域"], as_index=False)["SI"].sum()
            metadata = {"sheets": 1, "sheet": parsed["sheet"], "rows": parsed["recordCount"], "year": parsed["year"]}
        elif source == "so":
            parsed = parse_so_workbook(files[source])
            frame = pd.DataFrame([
                {"渠道": record["channel"], "区域": record["region"], "SO": record["annualTotal"]}
                for record in parsed["records"]
            ])
            normalized = frame.groupby(["渠道", "区域"], as_index=False)["SO"].sum()
            metadata = {"sheets": 1, "sheet": parsed["sheet"], "rows": parsed["recordCount"], "year": parsed["year"]}
        elif source == "forecast":
            forecast_payload = parse_forecast_workbook(files[source])
            parsed = forecast_payload["sales"]
            frame = pd.DataFrame([
                {"渠道": record["channel"], "区域": record["region"], "预测": record["annualTotal"]}
                for record in parsed["records"]
            ])
            normalized = frame.groupby(["渠道", "区域"], as_index=False)["预测"].sum()
            metadata = {"sheets": 2, "sheet": parsed["sheet"], "rows": parsed["recordCount"], "year": parsed["year"]}
        else:
            frame, metadata = read_dataframe(files[source], config["metric"], source=source)
            normalized = normalize_frame(frame, config["metric"])
        frames.append(normalized)
        source_meta[source] = {
            "name": files[source].filename,
            "rows": len(frame),
            **metadata,
        }

    merged = frames[0]
    for frame in frames[1:]:
        merged = merged.merge(frame, on=["渠道", "区域"], how="outer")
    for metric in ("预算", "预测", "SI", "SO"):
        if metric not in merged.columns:
            merged[metric] = pd.NA
        else:
            merged[metric] = pd.to_numeric(merged[metric], errors="coerce")

    merged["预测/预算"] = merged.apply(lambda row: percent(row["预测"], row["预算"]), axis=1)
    merged["SI达成率"] = merged.apply(lambda row: percent(row["SI"], row["预算"]), axis=1)
    merged["SO达成率"] = merged.apply(lambda row: percent(row["SO"], row["预算"]), axis=1)
    merged["SO-预测"] = merged["SO"] - merged["预测"]
    merged["SI-SO"] = merged["SI"] - merged["SO"]
    merged = merged.sort_values(["渠道", "区域"], kind="stable")

    totals = {
        metric: number(merged[metric].sum()) if metric in {item["metric"] for item in DATA_SOURCES.values() if item["metric"] in [DATA_SOURCES[key]["metric"] for key in files]} else None
        for metric in ("预算", "预测", "SI", "SO")
    }
    records = []
    for record in merged.to_dict(orient="records"):
        records.append({
            "渠道": record["渠道"], "区域": record["区域"],
            "预算": nullable_number(record["预算"]), "预测": nullable_number(record["预测"]),
            "SI": nullable_number(record["SI"]), "SO": nullable_number(record["SO"]),
            "预测/预算": record["预测/预算"], "SI达成率": record["SI达成率"], "SO达成率": record["SO达成率"],
            "SO-预测": nullable_number(record["SO-预测"]), "SI-SO": nullable_number(record["SI-SO"]),
        })

    budget_records = [item for item in records if item["SI达成率"] is not None]
    so_records = [item for item in records if item["SO达成率"] is not None]
    result = {
        "status": "success",
        "sources": source_meta,
        "summary": {
            **totals,
            "forecastRate": percent(totals["预测"], totals["预算"]),
            "siRate": percent(totals["SI"], totals["预算"]),
            "soRate": percent(totals["SO"], totals["预算"]),
        },
        "insights": [
            build_insight("SI 达成最高区域", max(budget_records, key=lambda item: item["SI达成率"], default=None), "SI", "SI达成率"),
            build_insight("SI 达成最低区域", min(budget_records, key=lambda item: item["SI达成率"], default=None), "SI", "SI达成率"),
            build_insight("SO 达成最高区域", max(so_records, key=lambda item: item["SO达成率"], default=None), "SO", "SO达成率"),
            build_insight("SO 达成最低区域", min(so_records, key=lambda item: item["SO达成率"], default=None), "SO", "SO达成率"),
        ],
        "details": records,
    }
    if forecast_payload is not None:
        result["forecast"] = forecast_payload
    return result


@app.get("/")
def index():
    return render_template("index.html")

@app.get("/predictboard")
def predictboard():
    return render_template("predictboard.html")


@app.get("/api/health")
def health():
    return jsonify({"status": "ok"})


@app.post("/api/analyse")
def analyse_uploads():
    files = {key: request.files[key] for key in DATA_SOURCES if request.files.get(key) and request.files[key].filename}
    if not files:
        return api_error("请至少上传一份预算、预测、SI 或 SO 文件")
    invalid = [file.filename for file in files.values() if not allowed_file(file.filename)]
    if invalid:
        return api_error("仅支持 .xlsx、.xls、.csv 文件：" + "、".join(invalid))
    try:
        return jsonify(json_safe(analyse(files)))
    except ValueError as error:
        return api_error(str(error))
    except Exception:
        app.logger.exception("分析文件失败")
        return api_error("文件解析失败，请确认表格未损坏且首行包含字段名称", 500)


@app.post("/api/si-preview")
def si_preview():
    """返回原始 SI 文件的 2026 年月度与产品明细 JSON，供前端图表直接使用。"""
    uploaded_file = request.files.get("file")
    if not uploaded_file or not uploaded_file.filename:
        return api_error("请在 file 字段上传 SI 文件")
    if not allowed_file(uploaded_file.filename):
        return api_error("仅支持 .xlsx、.xls、.csv 文件")
    try:
        return jsonify(json_safe({"status": "success", "data": parse_si_workbook(uploaded_file)}))
    except ValueError as error:
        return api_error(str(error))
    except Exception:
        app.logger.exception("解析 SI 文件失败")
        return api_error("SI 文件解析失败，请检查 SI Sheet 与表头结构", 500)


@app.post("/api/so-preview")
def so_preview():
    """返回最后一个 SO 日报 Sheet 的月度与产品明细 JSON。"""
    uploaded_file = request.files.get("file")
    if not uploaded_file or not uploaded_file.filename:
        return api_error("请在 file 字段上传 SO 文件")
    if not allowed_file(uploaded_file.filename):
        return api_error("仅支持 .xlsx、.xls、.csv 文件")
    try:
        return jsonify(json_safe({"status": "success", "data": parse_so_workbook(uploaded_file)}))
    except ValueError as error:
        return api_error(str(error))
    except Exception:
        app.logger.exception("解析 SO 文件失败")
        return api_error("SO 文件解析失败，请检查最后一个日报 Sheet 的公式与表头结构", 500)


@app.post("/api/forecast-preview")
def forecast_preview():
    """返回同一工作簿中的销售预测与费用预测 JSON。"""
    uploaded_file = request.files.get("file")
    if not uploaded_file or not uploaded_file.filename:
        return api_error("请在 file 字段上传预测工作簿")
    if not allowed_file(uploaded_file.filename):
        return api_error("仅支持 .xlsx、.xls、.csv 文件")
    try:
        return jsonify(json_safe({"status": "success", "data": parse_forecast_workbook(uploaded_file)}))
    except ValueError as error:
        return api_error(str(error))
    except Exception:
        app.logger.exception("解析预测工作簿失败")
        return api_error("预测工作簿解析失败，请检查销售预测提报和费用预测提报 Sheet", 500)

@app.post("/api/production-preview")
def production_preview():
    uploaded_file = request.files.get("file")
    if not uploaded_file or not uploaded_file.filename:
        return api_error("请上传销售预测、库存信息与排产数量工作簿")
    if not allowed_file(uploaded_file.filename):
        return api_error("仅支持 .xlsx、.xls、.csv 文件")
    try:
        return jsonify(json_safe({"status": "success", "data": parse_production_workbook(uploaded_file)}))
    except ValueError as error:
        return api_error(str(error))
    except Exception:
        app.logger.exception("解析排产工作簿失败")
        return api_error("排产工作簿解析失败，请检查月份与产品列", 500)


@app.errorhandler(413)
def file_too_large(_error):
    return api_error("上传文件总大小不能超过 50MB", 413)




if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
