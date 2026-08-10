# -*- coding: utf-8 -*-
"""
【开发辅助脚本】验证生成的 Excel 模板文件内容
============================================

用途:
  在开发期间检查程序生成的 Excel 文件（如 output/ 目录下的输出文件）
  内容是否正确，包括:

  1. 文件的行数与列数
  2. 前 3 行中所有非空单元格的列索引与值
     （用于快速核对数据是否写入正确、格式是否符合预期）

运行方式（命令行）:
    python tools/verify_output.py

提示:
  这是开发期验证脚本，业务运行不需要。
  默认检查 output/test_po.xls，可按需修改脚本底部的文件路径。
"""
import os
import sys

import xlrd

# 确保项目根目录在模块搜索路径中
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)


def check(file_path):
    """
    检查指定 Excel 文件的内容。

    参数:
        file_path: 待检查的 xls 文件路径
    """
    print(f"检查文件: {file_path}")
    # 打开工作簿（不需要格式信息，仅查看值）
    wb = xlrd.open_workbook(file_path, formatting_info=False)
    sheet = wb.sheet_by_index(0)  # 取第一个工作表
    print(f"  行数: {sheet.nrows}, 列数: {sheet.ncols}")

    # 打印前 3 行的非空单元格内容
    for r in range(min(3, sheet.nrows)):
        vals = []
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if v != "" and v is not None:
                vals.append(f"[{c}]{v}")  # 仅保留非空单元格
        print(f"  行{r}: {' | '.join(vals[:20])}")  # 最多展示20列


# 脚本直运行时执行入口
if __name__ == "__main__":
    # 默认检查 output/test_po.xls（可修改此路径）
    check(os.path.join(BASE_DIR, "output", "test_po.xls"))