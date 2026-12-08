# pairwise-screenshot-table-ocr

## 领域

应用开发

## 主题

截图表格识别与结构化还原

## 说明

针对财务报表截图 OCR 的六类识别缺陷，在 `ai/tableocr.py` 中实现修复与完整的
加载 → 构建 → 渲染管线，仅依赖 Python 标准库（xlsx 由标准库 `zipfile` 手写 OOXML 产出）。

| 缺陷 | 修复函数 | 做法 |
| --- | --- | --- |
| 千分位逗号被当成小数点 | `tbo_locale_number` | 按地区分隔符约定解析，支持自动判别、货币符号、括号负数、百分号、瑞士撇号 |
| 合并单元格被拆成空白格 | `tbo_merged_restore` | 按显式跨行跨列区域回填锚点值；无显式区域时做横/纵向保守自动探测 |
| 表头被识别成数据行 | `tbo_header_classify` | 按单元格值类型判定：含数值的行为数据行，纯文本行为表头/分组行 |
| “合计”未被识别为汇总 | `tbo_formula_detect` | 标签 + `SUM` 求和校验双重确认，输出 Excel 公式；合计自动跳过小计行防重复计算 |
| 日期导出成五位数字 | `tbo_date_serial` | Excel 序列值 ↔ 日期互转，兼容 1900 闰年 bug 与 1904 纪元、小数时间分量 |
| 导出列宽全部相等 | `tbo_column_autofit` | 按内容显示宽度自适应（全角字符双宽），写入 xlsx `customWidth` |

管线函数：`load_tableocr`（多形态输入归一化）、`build_tableocr`（类型化构建）、
`render_tableocr`（xlsx/csv，日期用 `numFmt 14`、汇总写真实公式、合并写 `mergeCells`）、
`validate_tableocr`、`metrics_tableocr`、`audit_tableocr`（对原始 OCR 做六类缺陷审计）、
`fallback_tableocr`（任何阶段失败都产出可用降级表）、`determinism_tableocr`、`replay_tableocr`。

## 目录

- `ai/__init__.py`
- `ai/tableocr.py`：15 个函数的完整实现
- `tests/test_tableocr.py`：15 个参数化契约用例
- `tests/test_tableocr_full.py`：六个修复点与完整管线的回归用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

当前状态：全部用例通过（15 个契约用例 + 36 个回归用例）。
