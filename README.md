# 酒店账表自动化演示

作者：ChatGPT。最后整理：2026-11-29（北京时间）。

使用虚构酒店与模拟经营数据，演示 Excel 账表生成、公式汇总、图表展示和独立校验。酒店、客户和供应商均为虚构。本项目是技术作品样例，税率与核算口径是演示假设，不可作为实际申报依据。

## 查看样例

根目录包含 Excel 样表、账目校验基准 CSV、账目摘要和看板预览。

![账目看板](账目看板预览.png)

## 运行

依赖 Python 3.10+。在项目目录执行：

```sh
python -m pip install -r requirements.txt
python build_hotel_ledger.py
python audit_ledger.py
python make_summary.py
python make_preview.py
```

生成脚本会覆盖本目录的同名演示产物，建议在副本中运行。汇总采用 SUM、SUMIF、SUMIFS 等公式；校验脚本从原始值独立重算并检查公式范围。校验不等同于对 Excel 计算引擎的完整验证。

Excel 打开时会重新计算公式；不支持重算的查看器可能显示空白汇总。预览图使用 Pillow，中文字体优先从 Windows 字体目录查找，其他系统可能需要调整字体路径。

## 文件

- `build_hotel_ledger.py`：生成演示工作簿、校验 CSV 和元信息。
- `audit_ledger.py`：核对原始数据、指标和公式范围。
- `make_summary.py`：从 CSV 生成说明。
- `make_preview.py`：生成预览图片。

本次整理不附加开源许可证；如需对外分发与复用，应由维护者明确许可条款。
