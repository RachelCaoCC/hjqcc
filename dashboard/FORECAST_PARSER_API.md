# 销售预测与费用预测解析 API

目标工作簿：`etc/C硬海外26年1月-26年6月销售预测&费用预测.xlsx`。

## 接口

`POST /api/forecast-preview`

使用 `multipart/form-data` 上传字段 `file`。接口会同时读取：

- `销售预测提报` Sheet（兼容名称匹配）；
- `费用预测` 或 `费用预测提报` Sheet。

## 销售预测规则

- 三层表头位于第 1 至 3 行。
- 每月有“上月预测”和“本月预测”两列；只取“本月预测”。
- 支持 2026 年 1 至 6 月。
- “小计”行不输出，避免重复统计。
- B端/行业订单和项目订单保留为 `forecastType`，产品维度从所属产品分组向下继承。

## 费用预测规则

- 第 1 行为单行表头。
- 读取 2026 年 1 至 6 月。
- `费用包类型` 映射为 `productCategory`，`费用科目` 映射为 `productModel`，从而与 SI/SO 统一维度兼容。

## 响应格式

```json
{
  "status": "success",
  "data": {
    "schemaVersion": "forecast-workbook-v1",
    "sales": {
      "schemaVersion": "sales-forecast-v1",
      "source": "销售预测",
      "sheet": "销售预测提报",
      "headerRow": 1,
      "year": 2026,
      "recordCount": 153,
      "annualTotal": 127751,
      "monthly": [
        { "key": "2026-01", "label": "26年1月", "total": 15481 }
      ],
      "records": [
        {
          "channel": "线下",
          "region": "日本",
          "productCategory": "翻译机",
          "productModel": "翻译机4.0海外版",
          "reporter": "常玉翠",
          "forecastType": "渠道提货（基本盘）",
          "monthly": { "2026-01": 0, "2026-02": 20 },
          "annualTotal": 100
        }
      ]
    },
    "expenses": {
      "schemaVersion": "expense-forecast-v1",
      "source": "费用预测",
      "sheet": "费用预测",
      "records": [
        {
          "channel": "线下",
          "region": "日本",
          "productCategory": "销售费用包",
          "productModel": "差旅费",
          "country": "日本",
          "owner": "常玉翠",
          "monthly": { "2026-01": 2000 },
          "annualTotal": 35000
        }
      ]
    }
  }
}
```

看板的 `/api/analyse` 接收到此工作簿作为 `forecast` 字段时，使用 `data.sales` 的 `annualTotal` 按渠道与区域汇总为“预测”指标；费用数据通过预览接口独立提供给费用模块或费用图表使用。
