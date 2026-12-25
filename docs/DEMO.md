# 场景复现｜从来源资料到双份箱唛

## 演示基线

演示使用合成业务资料，覆盖单商品箱、五商品混装箱和六商品混装箱。输入位于 `examples/`，输出位于版本控制之外的 `demo-output/`。

| 输入 | 文件 |
|---|---|
| 装箱单 | `examples/packing.xlsx` |
| SKU 条码库 | `examples/barcodes.xlsx` |
| 颜色对照 | `examples/colors.xlsx` |
| 模板 | 内置 A4 样式源 |

## 执行流程

1. 按项目首页完成环境准备，运行 `python scripts/create_demo.py` 生成输入。
2. 运行 `python app.py`，选择上述三个来源文件。
3. 设置收货人 `DEMO APPAREL LLC`、工厂代码 `DEMO-FACTORY` 和下列地址。订单号从装箱单读取 `DEMO-ORDER-001`。

```text
Demo Warehouse
100 Example Road
Demo City, USA
```

4. 执行资料检查，核对三箱、370 件和 1／5／6 行商品明细。
5. 选择最后一箱生成样张，检查整批编号 `3 / 3` 及上下两份的一致性。
6. 生成整批，在 Excel / WPS 中查看三页 A4 布局。核对商品区容量、字段下划线、图像比例和合计。

打印沿用工作表的 A4 纵向和 50% 缩放。现场试打及扫描设备识读属于独立验收环节。

## 脚本复现

`python scripts/run_demo.py` 可直接执行相同生成链路；`python -m unittest discover -s tests -v` 执行回归验证。截图复现见 [验证记录](VALIDATION.md)。

演示条码仅服务于功能验证，不用于商业出货。公开资料不包含本机路径日志或客户原始输入。
