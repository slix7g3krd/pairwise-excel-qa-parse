# pairwise-excel-qa-parse

## 领域

应用开发

## 主题

Excel 表格问答解析

## 说明

定位按工作表、表头按合并、数值按类型。

## 目录

- `ai/__init__.py`
- `ai/excelqa.py`：15 个待实现函数，当前全部抛出 `NotImplementedError`
- `tests/test_excelqa.py`：15 个参数化用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

初始状态：15 个用例全部失败。
