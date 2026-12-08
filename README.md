# pairwise-screenshot-table-ocr

## 领域

应用开发

## 主题

截图表格识别与结构化还原

## 说明

数值按格式、合并按还原、日期按序列。

## 目录

- `ai/__init__.py`
- `ai/tableocr.py`：15 个待实现函数，当前全部抛出 `NotImplementedError`
- `tests/test_tableocr.py`：15 个参数化用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

初始状态：15 个用例全部失败。
