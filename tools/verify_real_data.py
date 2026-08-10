# -*- coding: utf-8 -*-
"""
【开发辅助脚本】验证真实 库存入库单.xls 通过 PurchaseOrderService 完整流程生成的文件格式
========================================================================================

用途:
  使用真实的 库存入库单.xls 数据，走一遍完整的功能1流程
  （PurchaseOrderService.generate），并验证生成的输出文件
  中关键单元格的类型与格式是否正确。

验证内容:
  1. 调用 PurchaseOrderService.generate 生成采购订单模板
     - 打印输出文件路径、记录数、跳过数
  2. 打开输出文件，检查:
     - 行数/列数
     - 前3条记录关键单元格的类型、值、模板格式
       （业务类型/订单编号/订单日期/是否含税/计划到货日期/主计量数量）
  3. 校验所有记录的"是否含税"列均填列 0（断言）

运行方式（命令行）:
    python tools/verify_real_data.py

提示:
  这是开发期验证脚本，业务运行不需要。
  需要项目根目录存在真实的 库存入库单.xls。
"""
import os
import sys

import xlrd

# 确保项目根目录在模块搜索路径中
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

# 真实源文件（项目根目录下的 库存入库单.xls）
REAL_SOURCE = os.path.join(BASE_DIR, "库存入库单.xls")


def main():
    """主函数: 验证真实数据完整流程生成的输出文件"""
    from config import load_config
    from services.purchase_order_service import PurchaseOrderService

    # 执行功能1完整流程（自动生成输出文件到 output/ 目录）
    svc = PurchaseOrderService(load_config())
    out_path, count, skip = svc.generate(REAL_SOURCE)
    print(f"生成文件: {out_path}")
    print(f"记录数: {count}, 跳过: {skip}")

    # 打开输出文件检查格式
    wb = xlrd.open_workbook(out_path, formatting_info=True)
    sheet = wb.sheet_by_index(0)
    print(f"输出行数: {sheet.nrows}, 列数: {sheet.ncols}")

    def cell_info(r, c):
        """
        读取单元格类型、值、格式字符串。

        参数:
            r: 行索引
            c: 列索引

        返回:
            (单元格类型, 值, 格式字符串)
        """
        cell = sheet.cell(r, c)
        fmt = wb.format_map[wb.xf_list[cell.xf_index].format_key].format_str
        return cell.ctype, cell.value, fmt

    # 检查前3条记录的关键单元格
    for row in range(1, min(4, sheet.nrows)):
        print(f"\n行{row}:")
        for col, name in [(0, "业务类型"), (1, "订单编号"), (2, "订单日期"),
                          (4, "是否含税"), (57, "计划到货日期"), (41, "主计量数量")]:
            ctype, val, fmt = cell_info(row, col)
            # 将 xlrd 的数值类型码转换为可读名称: 1=文本, 2=数值, 3=日期
            ctype_name = {1: "文本", 2: "数值", 3: "日期"}.get(ctype, str(ctype))
            print(f"  {name}[{col}]: type={ctype_name}, 值={val!r}, 模板格式={fmt!r}")

    # 校验全部记录"是否含税"列均填列 0（程序要求）
    all_zero = True
    for row in range(1, sheet.nrows):
        ctype, val, fmt = cell_info(row, 4)
        if str(val).strip() != "0":
            all_zero = False
            print(f"警告: 行{row} 是否含税={val!r} 不为0")
    print(f"\n全部 {sheet.nrows - 1} 条记录 '是否含税' 均为0: {all_zero}")
    assert all_zero, "存在'是否含税'不为0的记录"


# 脚本直运行时执行入口
if __name__ == "__main__":
    main()