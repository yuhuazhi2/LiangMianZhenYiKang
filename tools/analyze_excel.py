# -*- coding: utf-8 -*-
"""
临时脚本：分析项目目录下4个Excel模板文件的结构与字段
用于了解U8导出模板的表头、行数、列数等信息
输出到 UTF-8 编码文件 tools/excel_analysis.txt
"""
import os
import xlrd

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILES = [
    "采购订单.xls",
    "销售订单.xls",
    "库存入库单.xls",
    "库存出库单.xls",
]

OUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "excel_analysis.txt")


def analyze_file(path, out):
    out.write("=" * 80 + "\n")
    out.write(f"文件: {os.path.basename(path)}\n")
    out.write("=" * 80 + "\n")
    try:
        wb = xlrd.open_workbook(path, formatting_info=False)
    except Exception as e:
        out.write(f"  打开失败: {e}\n")
        return

    for sheet in wb.sheets():
        out.write(f"\n  工作表: [{sheet.name}]  行数={sheet.nrows}  列数={sheet.ncols}\n")
        # 打印前10行内容
        for row_idx in range(min(10, sheet.nrows)):
            row_data = []
            for col_idx in range(sheet.ncols):
                cell = sheet.cell(row_idx, col_idx)
                val = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        val = xlrd.xldate_as_datetime(val, wb.datemode).strftime("%Y-%m-%d %H:%M:%S")
                    except Exception:
                        pass
                row_data.append(f"[{col_idx}]{val}")
            out.write(f"    行{row_idx}: {' | '.join(row_data)}\n")
        out.write("\n")


def main():
    with open(OUT_FILE, "w", encoding="utf-8") as out:
        for f in FILES:
            path = os.path.join(BASE_DIR, f)
            if os.path.exists(path):
                analyze_file(path, out)
            else:
                out.write(f"文件不存在: {path}\n")
    print(f"分析结果已写入: {OUT_FILE}")


if __name__ == "__main__":
    main()