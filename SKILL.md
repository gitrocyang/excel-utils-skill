---
name: Excel Utils
slug: excel-utils
version: 1.0.0
description: "实用的 Excel 操作工具封装，基于 openpyxl。覆盖读写、格式、合并单元格、冻结窗格、自动筛选、数据验证、条件格式等高频场景。不覆盖数组公式、VBA、数据透视表创建。"
---

## 何时使用

处理 Excel 文件时，且需要以下操作中的一项或多项：
- 读取/写入单元格数据
- 批量格式设置（字体、颜色、边框、对齐）
- 数字格式（货币、百分比、日期等）
- 单元格合并/取消合并
- 冻结窗格
- 自动筛选
- 数据验证（下拉列表等）
- 条件格式
- 行列插入删除、调整宽高
- 公式写入

若仅需简单数据读取，可也用 pandas 直接处理。

## 不支持（openpyxl 限制）

- 数组公式 / 动态数组 (FILTER, XLOOKUP, SEQUENCE 等)
- 自定义函数 / VBA 宏
- 数据透视表创建（仅能保留已有的）
- 公式自动计算（写入后需用 Excel 打开才能重新计算）

## 快速开始

```python
from excel_utils import (
    open_file, save_file, get_sheet, read_data, write_data,
    apply_style, set_number_format, freeze_panes, merge_cells
)

# 打开文件
wb = open_file("data.xlsx", data_only=True)
ws = get_sheet(wb)

# 读取数据
data = read_data(ws, header_row=1)

# 写入数据
write_data(ws, [{"姓名": "张三", "年龄": 30}], start_row=ws.max_row + 1, write_header=False)

# 格式设置
apply_style(ws, "A1:D1", bold=True, bg_color="4472C4", font_color="FFFFFF", h_align="center")
set_number_format(ws, "B2:B100", "#,##0.00")
freeze_panes(ws, "A2")

# 保存
save_file(wb, "output.xlsx")
```

## 核心 API

### 文件操作
| 函数 | 说明 |
|------|------|
| `open_file(filepath, data_only=False, read_only=False)` | 打开工作簿 |
| `save_file(wb, filepath=None)` | 保存（不指定路径则覆盖原文件） |
| `get_sheet(wb, sheet_name=None)` | 获取工作表（默认活动表） |
| `list_sheets(wb)` | 列出所有工作表名 |

### 数据读写
| 函数 | 说明 |
|------|------|
| `read_data(ws, header_row=1)` | 读为 List[Dict]，第 N 行作为表头 |
| `write_data(ws, data, start_row=1, write_header=True)` | 写入字典列表 |
| `read_cell(ws, "A1")` | 读取单元格值 |
| `write_cell(ws, "A1", value, formula=False)` | 写入单元格 |
| `write_formula(ws, "B2", "=A1+A2")` | 写入公式 |
| `quick_read(filepath)` | 一步读取为字典列表 |
| `quick_export(filepath, data)` | 一步导出数据为 Excel |
| `append_data(ws, data)` | 在尾部追加数据 |

### 格式设置
| 函数 | 说明 |
|------|------|
| `apply_style(ws, "A1:D10", bold=True, bg_color="FFFF00", ...)` | 批量样式 |
| `set_number_format(ws, "B2:B10", "#,##0.00")` | 数字格式 |
| `highlight_cells(ws, "A1:A5", color="FFFF00")` | 高亮 |

apply_style 参数：`bold`, `italic`, `underline`, `font_size`, `font_color`, `font_name`, `bg_color`, `border`(粗细), `border_color`, `h_align`(左中右), `v_align`(上中下), `wrap_text`

常用数字格式：`#,##0.00` 货币、`0.00%` 百分比、`YYYY-MM-DD` 日期、`0` 整数、`#,##0.00_);(#,##0.00)` 负数红色

### 行列操作
| 函数 | 说明 |
|------|------|
| `insert_rows(ws, row_idx, count=1)` | 插入行（1-based） |
| `delete_rows(ws, row_idx, count=1)` | 删除行 |
| `set_col_width(ws, "A", 15)` | 设置列宽 |
| `set_row_height(ws, 1, 30)` | 设置行高 |
| `auto_col_width(ws)` | 根据内容自动调整列宽 |

### 功能
| 函数 | 说明 |
|------|------|
| `merge_cells(ws, "A1:B2")` | 合并单元格 |
| `unmerge_cells(ws, "A1:B2")` | 取消合并 |
| `freeze_panes(ws, "B2")` | 冻结窗格 |
| `add_auto_filter(ws, "A1:D100")` | 自动筛选 |
| `add_data_validation(ws, "A1:A10", "list", formula='"Option1,Option2"')` | 数据验证 |
| `add_conditional_formatting(ws, "B2:B10", "cellIs", operator="greaterThan", value=100, bg_color="FF0000")` | 条件格式 |

### 工作表管理
| 函数 | 说明 |
|------|------|
| `create_sheet(wb, title="New")` | 创建新表 |
| `remove_sheet(wb, "Sheet1")` | 删除表 |
| `copy_sheet(wb, "Source", "Target")` | 复制表 |

## 使用示例

### 示例 1：统计工时
```python
from excel_utils import open_file, get_sheet, read_data

wb = open_file("工时表.xlsx", data_only=True)
ws = get_sheet(wb)
data = read_data(ws, header_row=1)

# 统计已完成工时
total = sum(row["工时"] for row in data if row.get("状态") == "已完成")
print(f"已完成总工时: {total}")
```

### 示例 2：生成报表
```python
from excel_utils import open_file, get_sheet, write_data, apply_style, set_number_format, freeze_panes, save_file

wb = open_file("模板.xlsx")
ws = get_sheet(wb)

write_data(ws, report_data, start_row=2, write_header=False)
apply_style(ws, "A1:F1", bold=True, bg_color="4472C4", font_color="FFFFFF")
set_number_format(ws, "C2:E100", "#,##0.00")
freeze_panes(ws, "A2")
save_file(wb, "output.xlsx")
```

### 示例 3：添加下拉列表
```python
from excel_utils import open_file, get_sheet, add_data_validation, save_file

wb = open_file("数据表.xlsx")
ws = get_sheet(wb)
add_data_validation(ws, "B2:B100", "list", 
                   formula='"高,中,低"', 
                   error_message="请选择有效优先级")
save_file(wb)
```

## 注意事项

1. **data_only=True**: 读取时若要获取公式计算结果而非公式字符串，必须使用 `data_only=True`。但该模式下保存可能会将公式平展为静态值，读写分离处理更安全。
2. **公式计算**: openpyxl 不会计算公式，写入后需用 Excel 打开才能看到计算结果。
3. **日期处理**: Excel 存储日期为序列号，建议使用 `data_only=True` 读取时让 openpyxl 自动转换。
4. **数据类型**: 身份证号、电话等带前导零的字符串建议显式写入为文本，防止 Excel 自动转换。

## 依赖

- Python 3.8+
- openpyxl >= 3.0.0

安装: `pip install openpyxl`
