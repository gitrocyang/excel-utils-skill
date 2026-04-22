# excel-utils

Hermes Agent 的 Excel 操作工具 skill，基于 openpyxl 封装常用功能。

## 功能

- 📊 数据读写：工作表与字典列表互转，支持表头自动识别
- 🎨 格式设置：字体、颜色、边框、对齐、数字格式、自动调宽
- 🔧 单元格操作：合并/取消合并、公式写入
- 📋 功能：冻结窗格、自动筛选、数据验证、条件格式
- 📝 工作表管理：创建、删除、复制工作表
- ⚡ 快捷函数：quick_read、quick_export、append_data

## 不支持

- 数组公式 / 动态数组 (FILTER, XLOOKUP, SEQUENCE 等)
- 自定义函数 / VBA 宏
- 数据透视表创建（仅能保留已有的）

## 安装

```bash
# 方式 1：直接复制到 Hermes skills 目录
mkdir -p ~/.hermes/skills/productivity/excel-utils
cp -R . ~/.hermes/skills/productivity/excel-utils/

# 方式 2：clone 后复制
git clone https://github.com/gitrocyang/excel-utils-skill.git
cp -R excel-utils-skill/excel-utils/. ~/.hermes/skills/productivity/excel-utils/
```

## 依赖

```bash
pip install openpyxl
```

## 快速示例

```python
from excel_utils import open_file, get_sheet, read_data, write_data, apply_style, freeze_panes

# 读取
wb = open_file("data.xlsx", data_only=True)
ws = get_sheet(wb)
data = read_data(ws, header_row=1)

# 写入
write_data(ws, [{"姓名": "张三", "年龄": 30}], start_row=ws.max_row + 1, write_header=False)

# 格式
apply_style(ws, "A1:D1", bold=True, bg_color="4472C4", font_color="FFFFFF")
freeze_panes(ws, "A2")
```

## License

MIT-0
