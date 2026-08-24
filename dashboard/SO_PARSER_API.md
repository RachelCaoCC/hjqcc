# SO 文件解析 API

SO 数据使用工作簿的**最后一个日报 Sheet**。本样本的最后一个 Sheet 为 `0406`：第 3 行的 `A:U` 是最终“分区域情况”，其中 A-D 为国家/区域、通路、产品大类、产品型号，E:P 为 1 至 12 月，T 为当日 SO。

月度单元格包含公式，例如 `=Z4-AN4-BA4`。`so_parser.py` 会读取公式引用的数据区并执行安全的加减计算，因此不依赖 Excel 中常常为空的公式缓存值。

## 接口

`POST /api/so-preview`，以 `multipart/form-data` 上传字段 `file`。

```json
{
  "status": "success",
  "data": {
    "schemaVersion": "so-v1",
    "source": "SO",
    "sheet": "0406",
    "headerRow": 3,
    "year": 2026,
    "recordCount": 65,
    "annualTotal": 12345,
    "dailyTotal": 123,
    "monthly": [
      { "key": "2026-01", "label": "26年1月", "excelColumn": "E", "total": 1000 }
    ],
    "records": [
      {
        "channel": "电商直营",
        "region": "美加澳等",
        "productCategory": "翻译机",
        "productModel": "翻译机Jarvisen 2",
        "monthly": { "2026-01": 1 },
        "annualTotal": 1,
        "dailyTotal": 0
      }
    ]
  }
}
```

返回字段与 SI 解析结果一致；SO 额外提供 `dailyTotal`，用于展示最后一个日报 Sheet 的当日 SO。
