# SI 文件解析 API

`SI (1).xlsx` 的实际数据位于 `SI` Sheet：第 2 行为表头，前四列依次为通路、区域、产品大类、产品型号；本文件中的 2026 年 1 月从 `AE` 列（表头 `2601`）开始。

解析逻辑位于 [si_parser.py](si_parser.py)。它不会写死 AE/AP 列，而是自动识别 `2601`、`26年1月`、`2026-01` 等 2026 月份表头，以适应后续源表列移动或表头格式微调。

## 接口

`POST /api/si-preview`

使用 `multipart/form-data` 上传一个字段名为 `file` 的 Excel 文件。

```bash
curl -X POST http://127.0.0.1:5000/api/si-preview -F "file=@SI (1).xlsx"
```

## 响应格式

```json
{
  "status": "success",
  "data": {
    "schemaVersion": "si-v1",
    "source": "SI",
    "sheet": "SI",
    "headerRow": 2,
    "year": 2026,
    "recordCount": 120,
    "annualTotal": 12345,
    "monthly": [
      { "key": "2026-01", "label": "26年1月", "excelColumn": "AE", "total": 229 },
      { "key": "2026-02", "label": "26年2月", "excelColumn": "AF", "total": 450 }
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
}
```

前端可直接用 `data.monthly` 绘制趋势图或月度卡片，用 `data.records` 做产品明细、筛选和透视展示。
