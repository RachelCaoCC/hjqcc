# 月度经营业绩达成看板规格说明

## 1. 目标

`dashboard` 是一个本地运行的月度经营数据分析看板。用户上传预算、预测、SI、SO 中的一份或多份文件后，系统按渠道与区域汇总数据，并展示核心指标、经营洞察和区域明细。

系统应兼容现有格式较不规范的 Excel，尤其是 `SI` Sheet 的历史月度宽表。

## 2. 用户流程

1. 用户在首页任选上传预算、预测、SI、SO 文件，支持选择文件或拖拽。
2. 用户点击“生成经营分析”。至少上传一份文件才允许分析。
3. 前端将实际选择的文件以 `multipart/form-data` 提交给后端。
4. 后端解析并返回汇总 JSON。
5. 前端刷新 KPI、经营洞察与区域明细，并允许导出当前明细 CSV。

## 3. 上传规则

| 数据源 | 表单字段 | 说明 |
| --- | --- | --- |
| 预算 | `budget` | 预算/目标数据 |
| 预测 | `forecast` | 销售预测数据 |
| SI | `si` | Sell-in 实际数据 |
| SO | `so` | Sell-out 实际数据 |

- 四种数据源均为可选，但请求至少包含一份。
- 支持 `.xlsx`、`.xls`、`.csv`；请求总文件大小限制为 50MB。
- 用户可上传任意组合，后端只处理实际上传的数据源。
- 缺失数据源的 KPI、明细字段和相关比率必须返回/显示为空值（前端显示 `—`），不得以 `0` 填充。
- 当预算上传的是销售预测费用工作簿时，读取其中的 `费用预测`（兼容 `费用预测提报`）Sheet，将每条费用明细的 1–6 月金额合计作为预算，并按渠道 + 区域汇总。

## 4. 数据合并与展示规则

- 常规数据按照 `渠道 + 区域` 做外连接聚合。
- 预算、预测、SI、SO 均按数值求和。
- 计算项：预测/预算、SI 达成率、SO 达成率、SO-预测、SI-SO。
- 比率仅在分子、分母均存在且分母不为 0 时计算；否则返回 `null`。
- 经营洞察只有在相应数据与预算同时存在时才能给出达成率排名；不具备比较条件时展示“暂无可用于比较的区域数据”。

## 5. SI 特殊解析

实际 SI 文件存在多 Sheet、顶部合计行、宽表月份列等不规范情况，解析逻辑集中在 `si_parser.py` 的 `parse_si_workbook(uploaded_file)` 中。

### 5.1 已确认的源文件结构

- 实际数据 Sheet：`SI`。
- 第 2 行为表头。
- 前四个维度：通路、区域、产品大类、产品型号。
- `AE` 列为 2026 年 1 月（表头 `2601`），`AF` 为 2 月，依次至 12 月。

### 5.2 容错要求

- 优先匹配名称完全为 `SI` 的 Sheet，避免选择 `SI目标` 或 `SI明细`。
- 自动在前 20 行定位包含通路、区域、产品型号的真实表头行。
- 自动识别 `2601`、`2601.0`、`26年1月`、`2026-01` 格式的 2026 月份列；不得写死 AE/AP 的列序号。
- 维度列允许向下填充，以兼容合并单元格。
- 无法识别 Sheet、表头、维度或 2026 月份列时，返回清晰的 4xx 错误提示。

### 5.3 SI JSON 结构

`parse_si_workbook()` 返回可 JSON 序列化的结构：

```json
{
  "schemaVersion": "si-v1",
  "source": "SI",
  "sheet": "SI",
  "headerRow": 2,
  "year": 2026,
  "recordCount": 161,
  "annualTotal": 27172,
  "monthly": [
    { "key": "2026-01", "label": "26年1月", "excelColumn": "AE", "total": 8103 }
  ],
  "records": [
    {
      "channel": "线下",
      "region": "日本",
      "productCategory": "录音笔",
      "productModel": "录音笔SR302Pro",
      "monthly": { "2026-01": 229, "2026-02": 450 },
      "annualTotal": 1679
    }
  ]
}
```

`monthly` 适合图表与月度卡片；`records` 适合明细表、筛选与透视。

## 6. SO 特殊解析

SO 文件使用工作簿的**最后一个日报 Sheet**。当前样本最后一个 Sheet 为 `0406`，第 3 行 `A:U` 的“分区域情况”为最终明细：A-D 是国家/区域、通路、产品大类、产品型号；E:P 是 1 至 12 月；T 是当日 SO。

- 仅解析有完整 A-D 维度的明细行；“小计”“总计”和第 77 行后的“分产品情况”属于汇总内容，必须排除以避免重复统计。
- 月度单元格常为公式，例如 `=Z4-AN4-BA4`；解析器需要复现其加减计算，不能依赖 Excel 公式缓存。
- 右侧引用区还可能使用 `SUMIF`、`SUMIFS`；解析器支持固定文本、当前行单元格和整列隐式当前行条件。
- 返回格式与 SI 对齐，额外包含每条记录及整体的 `dailyTotal`。
- 解析实现集中于 `so_parser.py` 的 `parse_so_workbook(uploaded_file)`；详细接口见 [SO_PARSER_API.md](SO_PARSER_API.md)。

## 7. 销售预测与费用预测解析

预测工作簿由 `forecast_parser.py` 的 `parse_forecast_workbook(uploaded_file)` 统一解析，输出 `sales` 与 `expenses` 两部分。

- 销售预测提报：三层表头，1-6 月均取“本月预测”；跳过“小计”避免重复汇总，保留渠道、区域、产品、提报人和预测分类。
- 费用预测：读取费用预测/费用预测提报 Sheet 的单行表头；费用包类型、费用科目分别映射为统一记录的 `productCategory`、`productModel`。
- 两类结果均使用 `monthly`、`records`、`annualTotal` 的统一月度 JSON 格式。
- `/api/analyse` 上传字段 `forecast` 时仅以销售预测汇总看板预测指标；费用预测通过 `/api/forecast-preview` 供前端费用模块展示。
- 详细定义见 [FORECAST_PARSER_API.md](FORECAST_PARSER_API.md)。

## 8. HTTP 接口

### `GET /`

返回看板页面。

### `GET /api/health`

服务健康检查，成功时返回：

```json
{ "status": "ok" }
```

### `POST /api/analyse`

接收可选字段 `budget`、`forecast`、`si`、`so`，返回看板聚合结果。

```json
{
  "status": "success",
  "sources": {
    "si": { "name": "SI (1).xlsx", "sheet": "SI", "rows": 161, "year": 2026 }
  },
  "summary": {
    "预算": null,
    "预测": null,
    "SI": 27172,
    "SO": null,
    "forecastRate": null,
    "siRate": null,
    "soRate": null
  },
  "insights": [],
  "details": []
}
```

### `POST /api/si-preview`

接收单个字段 `file`，返回原始 SI 文件的月度与产品明细 JSON。完整定义见 [SI_PARSER_API.md](SI_PARSER_API.md)。

### `POST /api/so-preview`

接收单个字段 `file`，读取最后一个日报 Sheet 并返回 SO 月度与产品明细 JSON。完整定义见 [SO_PARSER_API.md](SO_PARSER_API.md)。

### `POST /api/forecast-preview`

接收单个字段 `file`，同时返回销售预测提报与费用预测的月度和明细 JSON。完整定义见 [FORECAST_PARSER_API.md](FORECAST_PARSER_API.md)。

## 9. 前端约定

- 页面布局：上传工作台、四张 KPI 卡、经营洞察、区域达成表、CSV 导出。
- 数据不存在时统一显示 `—`。
- 表格数值需使用千分位；负差异为红色，非负差异为绿色。
- 仅在存在明细时启用“导出 CSV”。
- 页面不应保存上传文件；分析仅在当前请求的内存中完成。

## 10. 文件职责

| 文件 | 职责 |
| --- | --- |
| `app.py` | Flask 路由、上传校验、常规聚合和错误处理 |
| `si_parser.py` | SI 宽表的独立解析与容错 |
| `so_parser.py` | SO 最后一个日报 Sheet 的公式复算与解析 |
| `forecast_parser.py` | 销售预测提报与费用预测提报的解析 |
| `templates/index.html` | 页面结构 |
| `static/style.css` | 页面视觉和响应式样式 |
| `static/script.js` | 上传、接口调用、渲染与 CSV 导出 |
| `SI_PARSER_API.md` | SI 预览接口的详细 JSON 文档 |
| `SO_PARSER_API.md` | SO 预览接口的详细 JSON 文档 |
| `FORECAST_PARSER_API.md` | 销售预测与费用预测预览接口的 JSON 文档 |

## 11. 后续变更原则

- SI 源表规则变化时，优先修改 `si_parser.py` 并为新样本增加解析验证。
- SO 公式或日报布局变化时，优先修改 `so_parser.py` 并为新样本增加解析验证。
- 预测工作簿表头或月份范围变化时，优先修改 `forecast_parser.py` 并为新样本增加解析验证。
- 修改 API 响应字段时，同步更新本文件、`SI_PARSER_API.md` 及前端渲染代码。
- 不应将第三方模型密钥、业务敏感数据或上传文件内容持久化到代码仓库。
