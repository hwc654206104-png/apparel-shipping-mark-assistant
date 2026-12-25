# 合成业务数据集

数据集用于复现来源解析、混装归组、商品区容量调整与文档生成，全部标识和条码均为演示用途。

| 文件 | 内容 |
|---|---|
| `packing.xlsx` | 三箱装箱资料，商品明细 1／5／6 行，合计 370 件 |
| `barcodes.xlsx` | 六个合成 SKU 及包含文字的 Code 128 图片 |
| `colors.xlsx` | 三组中英文颜色映射 |
| `manifest.json` | 批次参数、预期结果与数据说明 |

通过 `python scripts/create_demo.py` 重建。示例条码不用于真实出货。
