"""
Excel 工具封装库
基于 openpyxl 的高频操作封装，覆盖读写、格式、合并、筛选等常用场景。

不支持（openpyxl 限制）：
- 数组公式 / 动态数组 (FILTER, XLOOKUP, SEQUENCE 等)
- 自定义函数 / VBA
- 数据透视表创建（仅能保留已有的）
"""

from openpyxl import load_workbook as _load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, numbers
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.utils import get_column_letter
from typing import List, Dict, Any, Optional, Union
import os


# ==================== 核心加载/保存 ====================

def open_file(filepath: str, data_only: bool = False, read_only: bool = False):
    """
    打开 Excel 文件，返回 Workbook 对象。

    Args:
        filepath: 文件路径
        data_only: True 时读取公式计算结果（而非公式字符串）
        read_only: 是否以只读模式打开（节省内存，适合大文件）
    """
    return _load_workbook(filepath, data_only=data_only, read_only=read_only)


def save_file(wb, filepath: str = None):
    """
    保存 Workbook。若不指定 filepath，覆盖原文件。
    """
    wb.save(filepath)


def get_sheet(wb, sheet_name: str = None):
    """
    获取指定工作表。若 sheet_name 为 None，返回活动工作表。
    """
    if sheet_name:
        return wb[sheet_name]
    return wb.active


def list_sheets(wb) -> List[str]:
    """
    返回工作簿中所有工作表名称列表。
    """
    return wb.sheetnames


# ==================== 数据读写 ====================

def read_data(ws, header_row: int = 1, min_row: int = None, max_row: int = None,
              min_col: int = None, max_col: int = None) -> List[Dict[str, Any]]:
    """
    将工作表读取为字典列表，第 header_row 行作为表头。

    Args:
        ws: 工作表对象
        header_row: 表头所在行号（1-based）
        min_row/max_row/min_col/max_col: 限定读取范围

    Returns:
        List[Dict[str, Any]]: 每行一个字典，键为表头名，值为单元格值
    """
    data = []
    headers = []

    _min_row = min_row if min_row is not None else header_row
    _max_row = max_row
    _min_col = min_col
    _max_col = max_col

    for row_idx, row in enumerate(ws.iter_rows(min_row=_min_row, max_row=_max_row,
                                                min_col=_min_col, max_col=_max_col,
                                                values_only=True), start=_min_row):
        if row_idx == header_row:
            headers = [str(h) if h is not None else f"Col_{i+1}"
                      for i, h in enumerate(row)]
            continue

        if not any(v is not None for v in row):
            continue  # 跳过空行

        row_dict = {}
        for i, value in enumerate(row):
            if i < len(headers):
                row_dict[headers[i]] = value
        data.append(row_dict)

    return data


def write_data(ws, data: List[Dict[str, Any]], start_row: int = 1, write_header: bool = True):
    """
    将字典列表写入工作表。

    Args:
        ws: 工作表对象
        data: 数据列表
        start_row: 开始写入的行号
        write_header: 是否写入表头
    """
    if not data:
        return

    headers = list(data[0].keys())
    current_row = start_row

    if write_header:
        for col_idx, header in enumerate(headers, 1):
            ws.cell(row=current_row, column=col_idx, value=header)
        current_row += 1

    for row_data in data:
        for col_idx, header in enumerate(headers, 1):
            ws.cell(row=current_row, column=col_idx, value=row_data.get(header))
        current_row += 1


def read_cell(ws, cell_ref: str) -> Any:
    """
    读取单个单元格值。cell_ref 支持 "A1" 或 (1, 1) 格式。
    """
    if isinstance(cell_ref, str):
        return ws[cell_ref].value
    else:
        return ws.cell(row=cell_ref[0], column=cell_ref[1]).value


def write_cell(ws, cell_ref: str, value: Any, formula: bool = False):
    """
    写入单个单元格。

    Args:
        cell_ref: "A1" 或 (row, col)
        value: 要写入的值
        formula: 是否作为公式写入（自动加 = 前缀）
    """
    if formula and isinstance(value, str) and not value.startswith('='):
        value = '=' + value

    if isinstance(cell_ref, str):
        ws[cell_ref] = value
    else:
        ws.cell(row=cell_ref[0], column=cell_ref[1], value=value)


def write_formula(ws, cell_ref: str, formula: str):
    """
    写入公式。若公式不以 = 开头，自动补充。
    """
    write_cell(ws, cell_ref, formula, formula=True)


# ==================== 行列操作 ====================

def insert_rows(ws, row_idx: int, count: int = 1):
    """在指定行前插入空行（row_idx 为 1-based）"""
    ws.insert_rows(row_idx, count)


def delete_rows(ws, row_idx: int, count: int = 1):
    """删除指定行"""
    ws.delete_rows(row_idx, count)


def insert_cols(ws, col_idx: int, count: int = 1):
    """在指定列前插入空列（col_idx 为 1-based）"""
    ws.insert_cols(col_idx, count)


def delete_cols(ws, col_idx: int, count: int = 1):
    """删除指定列"""
    ws.delete_cols(col_idx, count)


def set_col_width(ws, col: Union[str, int], width: float):
    """
    设置列宽。col 可以是 "A" 或 1。
    """
    if isinstance(col, int):
        col = get_column_letter(col)
    ws.column_dimensions[col].width = width


def set_row_height(ws, row: int, height: float):
    """设置行高"""
    ws.row_dimensions[row].height = height


def auto_col_width(ws, min_width: float = 8, max_width: float = 50):
    """
    根据内容自动调整所有列宽。
    """
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max(min_width, max_length + 2), max_width)
        ws.column_dimensions[col_letter].width = adjusted_width


# ==================== 单元格合并 ====================

def merge_cells(ws, cell_range: str):
    """合并单元格，如 A1:B2"""
    ws.merge_cells(cell_range)


def unmerge_cells(ws, cell_range: str):
    """取消合并"""
    ws.unmerge_cells(cell_range)


# ==================== 格式设置 ====================

def set_number_format(ws, cell_range: str, fmt: str):
    """
    设置数字格式。常用格式：
    - '#,##0.00' 布局数字
    - '0.00%' 百分比
    - 'YYYY-MM-DD' 日期
    - '[$-409]h:mm:ss AM/PM' 时间
    - '#,##0.00_);(#,##0.00)' 负数红色
    - '0' 整数
    """
    for row in ws[cell_range]:
        for cell in row:
            cell.number_format = fmt


def apply_style(ws, cell_range: str,
                bold: bool = None,
                italic: bool = None,
                underline: bool = None,
                font_size: int = None,
                font_color: str = None,
                font_name: str = None,
                bg_color: str = None,
                border: str = None,  # 'thin', 'medium', 'thick', 'dashed', 'dotted'
                border_color: str = '000000',
                h_align: str = None,  # 'left', 'center', 'right', 'justify'
                v_align: str = None,  # 'top', 'center', 'bottom'
                wrap_text: bool = None):
    """
    批量应用样式到单元格区域。

    Args:
        cell_range: 如 "A1:D10"
        bold/italic/underline: 字体样式
        font_size: 字号
        font_color: 字体颜色，如 "FF0000"
        font_name: 字体名，如 "Arial"
        bg_color: 背景色，如 "FFFF00"
        border: 边框粗细
        border_color: 边框颜色
        h_align/v_align: 对齐方式
        wrap_text: 是否自动换行
    """
    # 构建 Font
    font_kwargs = {}
    if bold is not None:
        font_kwargs['bold'] = bold
    if italic is not None:
        font_kwargs['italic'] = italic
    if underline is not None:
        font_kwargs['underline'] = 'single' if underline else None
    if font_size is not None:
        font_kwargs['size'] = font_size
    if font_color is not None:
        font_kwargs['color'] = font_color
    if font_name is not None:
        font_kwargs['name'] = font_name

    cell_font = Font(**font_kwargs) if font_kwargs else None

    # 构建 Fill
    cell_fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid') if bg_color else None

    # 构建 Border
    cell_border = None
    if border:
        side = Side(style=border, color=border_color)
        cell_border = Border(left=side, right=side, top=side, bottom=side)

    # 构建 Alignment
    align_kwargs = {}
    if h_align:
        align_kwargs['horizontal'] = h_align
    if v_align:
        align_kwargs['vertical'] = v_align
    if wrap_text is not None:
        align_kwargs['wrap_text'] = wrap_text
    cell_align = Alignment(**align_kwargs) if align_kwargs else None

    # 应用
    for row in ws[cell_range]:
        for cell in row:
            if cell_font:
                cell.font = cell_font
            if cell_fill:
                cell.fill = cell_fill
            if cell_border:
                cell.border = cell_border
            if cell_align:
                cell.alignment = cell_align


def highlight_cells(ws, cell_range: str, color: str = "FFFF00"):
    """
    高亮单元格（黄色背景，默认黄色）。
    """
    apply_style(ws, cell_range, bg_color=color)


# ==================== 工作表功能 ====================

def freeze_panes(ws, cell_ref: str):
    """
    冻结窗格。如 "B2" 表示冻结第一行和第一列。
    """
    ws.freeze_panes = cell_ref


def add_auto_filter(ws, cell_range: str):
    """
    添加自动筛选。cell_range 如 "A1:D100"
    """
    ws.auto_filter.ref = cell_range


def add_data_validation(ws, cell_range: str,
                        validation_type: str = "list",
                        formula: str = None,
                        allow_blank: bool = True,
                        show_error: bool = True,
                        error_message: str = None):
    """
    添加数据验证。

    Args:
        cell_range: 应用范围，如 "A1:A100"
        validation_type: 'list', 'whole', 'decimal', 'date', 'time', 'textLength', 'formula'
        formula: 对于 list 类型，如 '"Option1,Option2,Option3"'
        allow_blank: 是否允许空值
        show_error: 是否显示错误提示
        error_message: 自定义错误信息
    """
    if validation_type == "list" and formula:
        dv = DataValidation(type=validation_type, formula1=formula,
                           allow_blank=allow_blank, showErrorMessage=show_error)
    else:
        dv = DataValidation(type=validation_type, allow_blank=allow_blank,
                           showErrorMessage=show_error)

    if error_message:
        dv.error = error_message
        dv.errorTitle = "输入错误"

    ws.add_data_validation(dv)
    dv.add(cell_range)


def add_conditional_formatting(ws, cell_range: str,
                                rule_type: str = "cellIs",
                                operator: str = None,
                                formula: str = None,
                                value: Any = None,
                                bg_color: str = "FFFF00",
                                font_color: str = None):
    """
    添加条件格式。

    Args:
        cell_range: 应用范围
        rule_type: 'cellIs' 或 'formula'
        operator: 对于 cellIs，如 'greaterThan', 'lessThan', 'equal', 'between'
        formula: 对于 formula 类型
        value: 比较值
        bg_color: 满足条件时的背景色
        font_color: 满足条件时的字体色
    """
    from openpyxl.styles import PatternFill as _PF, Font as _F

    fill = _PF(start_color=bg_color, end_color=bg_color, fill_type='solid')
    font = _F(color=font_color) if font_color else None

    if rule_type == "cellIs":
        rule = CellIsRule(operator=operator, formula=[value] if value is not None else None,
                         fill=fill, font=font)
    elif rule_type == "formula":
        rule = FormulaRule(formula=[formula], fill=fill, font=font)
    else:
        raise ValueError(f"不支持的规则类型: {rule_type}")

    ws.conditional_formatting.add(cell_range, rule)


# ==================== 工作表管理 ====================

def create_sheet(wb, title: str = None, index: int = None):
    """创建新工作表"""
    return wb.create_sheet(title=title, index=index)


def remove_sheet(wb, sheet_name: str):
    """删除工作表"""
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]


def copy_sheet(wb, source: str, target: str = None):
    """复制工作表"""
    src = wb[source]
    return wb.copy_worksheet(src)


# ==================== 快捷函数 ====================

def quick_export(filepath: str, data: List[Dict[str, Any]], sheet_name: str = "Sheet1"):
    """
    快速将数据导出为 Excel 文件。
    """
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    write_data(ws, data)
    auto_col_width(ws)
    wb.save(filepath)
    return filepath


def quick_read(filepath: str, sheet_name: str = None, header_row: int = 1) -> List[Dict]:
    """
    快速读取 Excel 文件为字典列表。
    """
    wb = open_file(filepath, data_only=True)
    ws = get_sheet(wb, sheet_name)
    result = read_data(ws, header_row=header_row)
    wb.close()
    return result


def append_data(ws, data: List[Dict[str, Any]]):
    """
    在现有数据后方追加行。自动跳过表头。
    """
    max_row = ws.max_row
    write_data(ws, data, start_row=max_row + 1, write_header=False)
