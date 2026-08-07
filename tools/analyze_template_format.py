# -*- coding: utf-8 -*-
"""临时脚本：分析采购订单.xls 模板各列的单元格格式（数据类型、日期格式、对齐等）"""
import os
import sys

import xlrd

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

TEMPLATE = os.path.join(BASE_DIR, "采购订单.xls")

FOCUS_HEADERS = [
    "业务类型", "订单编号", "订单日期", "计划到货日期",
    "供应商编号", "部门编码", "主计量数量", "原币含税单价",
]


def main():
    wb = xlrd.open_workbook(TEMPLATE, formatting_info=True)
    sheet = wb.sheet_by_index(0)

    print("=" * 80)
    print(f"模板: {TEMPLATE}")
    print(f"工作表[{sheet.name}] 行数={sheet.nrows} 列数={sheet.ncols}")
    print("=" * 80)

    # xlrd 2.x: formatting_info=True 时 xf_list / format_map 直接挂在 workbook 上
    xf_list = getattr(wb, "xf_list", None)
    if xf_list is None:
        print("警告: 无法获取 xf_list（formatting_info 未生效），尝试通过 wb.formatting_info")
        fi = wb.formatting_info
        xf_list = fi.xf_list if hasattr(fi, "xf_list") else None
    format_map = getattr(wb, "format_map", None)

    for col_idx in range(sheet.ncols):
        header = str(sheet.cell_value(0, col_idx)).strip()
        if header not in FOCUS_HEADERS:
            continue

        # 表头单元格（第0行）
        cell0 = sheet.cell(0, col_idx)
        fmt0 = xf_list[cell0.xf_index].format_key if xf_list else -1
        fmt0_str = format_map[fmt0].format_str if format_map and fmt0 >= 0 else "?"

        # 数据行单元格（第1行，模板通常只有1行表头，但看是否有格式行）
        print(f"\n列[{col_idx}] {header}:")
        print(f"  表头(行0): type={cell0.ctype} value={cell0.value!r} "
              f"format_key={fmt0} format_str={fmt0_str!r}")

        # 尝试读取第1行（如果有默认格式行）以及第2行
        for row_idx in (1, 2):
            if row_idx < sheet.nrows:
                cell = sheet.cell(row_idx, col_idx)
                fmt = xf_list[cell.xf_index].format_key if xf_list else -1
                fmt_str = format_map[fmt].format_str if format_map and fmt >= 0 else "?"
                print(f"  行{row_idx}: type={cell.ctype} value={cell.value!r} "
                      f"format_key={fmt} format_str={fmt_str!r}")

    # 完整列出第0行所有列的格式（便于全面了解模板）
    print("\n" + "=" * 80)
    print("全部表头单元格格式:")
    print("=" * 80)
    for col_idx in range(sheet.ncols):
        header = str(sheet.cell_value(0, col_idx)).strip()
        cell0 = sheet.cell(0, col_idx)
        if xf_list and format_map:
            fmt0 = format_map[xf_list[cell0.xf_index].format_key].format_str
        else:
            fmt0 = "?"
        # 数据行格式看第1行
        row_fmt = "-"
        if sheet.nrows > 1:
            cell1 = sheet.cell(1, col_idx)
            if xf_list and format_map:
                row_fmt = format_map[xf_list[cell1.xf_index].format_key].format_str
        print(f"[{col_idx:>2}] {header:<20} | 表头格式: {fmt0!r:<20} | 数据行格式: {row_fmt!r}")


if __name__ == "__main__":
    main()