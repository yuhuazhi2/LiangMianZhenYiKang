# -*- coding: utf-8 -*-
"""验证真实 库存入库单.xls 通过 PurchaseOrderService 完整流程生成的文件格式"""
import os
import sys

import xlrd

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

REAL_SOURCE = os.path.join(BASE_DIR, "库存入库单.xls")


def main():
    from config import load_config
    from services.purchase_order_service import PurchaseOrderService

    svc = PurchaseOrderService(load_config())
    out_path, count, skip = svc.generate(REAL_SOURCE)
    print(f"生成文件: {out_path}")
    print(f"记录数: {count}, 跳过: {skip}")

    wb = xlrd.open_workbook(out_path, formatting_info=True)
    sheet = wb.sheet_by_index(0)
    print(f"输出行数: {sheet.nrows}, 列数: {sheet.ncols}")

    # 检查前3条记录的关键单元格格式
    def cell_info(r, c):
        cell = sheet.cell(r, c)
        fmt = wb.format_map[wb.xf_list[cell.xf_index].format_key].format_str
        return cell.ctype, cell.value, fmt

    for row in range(1, min(4, sheet.nrows)):
        print(f"\n行{row}:")
        for col, name in [(0, "业务类型"), (1, "订单编号"), (2, "订单日期"),
                          (4, "是否含税"), (57, "计划到货日期"), (41, "主计量数量")]:
            ctype, val, fmt = cell_info(row, col)
            ctype_name = {1: "文本", 2: "数值", 3: "日期"}.get(ctype, str(ctype))
            print(f"  {name}[{col}]: type={ctype_name}, 值={val!r}, 模板格式={fmt!r}")

    # 校验全部记录"是否含税"列均填列 0
    all_zero = True
    for row in range(1, sheet.nrows):
        ctype, val, fmt = cell_info(row, 4)
        if str(val).strip() != "0":
            all_zero = False
            print(f"警告: 行{row} 是否含税={val!r} 不为0")
    print(f"\n全部 {sheet.nrows - 1} 条记录 '是否含税' 均为0: {all_zero}")
    assert all_zero, "存在'是否含税'不为0的记录"


if __name__ == "__main__":
    main()