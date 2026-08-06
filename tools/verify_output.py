# -*- coding: utf-8 -*-
"""验证生成的Excel模板文件内容"""
import os
import sys

import xlrd

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)


def check(file_path):
    print(f"检查文件: {file_path}")
    wb = xlrd.open_workbook(file_path, formatting_info=False)
    sheet = wb.sheet_by_index(0)
    print(f"  行数: {sheet.nrows}, 列数: {sheet.ncols}")
    for r in range(min(3, sheet.nrows)):
        vals = []
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if v != "" and v is not None:
                vals.append(f"[{c}]{v}")
        print(f"  行{r}: {' | '.join(vals[:20])}")


if __name__ == "__main__":
    check(os.path.join(BASE_DIR, "output", "test_po.xls"))