# -*- coding: utf-8 -*-
"""
【开发辅助脚本】分析 Excel 模板文件结构
========================================

用途:
  在开发期间快速了解 U8 导出的 Excel 模板文件（采购订单.xls / 销售订单.xls /
  发货单.xls / 库存入库单.xls）的表头、行数、列数等结构信息，
  帮助开发人员确认字段映射规则（见 services/field_mapping.py）。

功能:
  1. 依次打开项目根目录下指定的 4 个 xls 文件
  2. 遍历每个文件的所有工作表
  3. 打印每个工作表的前 10 行内容（含表头行）
  4. 分析结果写入 tools/excel_analysis.txt（UTF-8 编码）

运行方式（命令行）:
    python tools/analyze_excel.py

输出文件:
    tools/excel_analysis.txt
"""
import os
import xlrd

# 项目根目录（本文件位于 tools/ 目录，向上两级即项目根目录）
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 需要分析的文件列表（相对项目根目录）
FILES = [
    "采购订单.xls",
    "销售订单.xls",
    "发货单.xls",
    "库存入库单.xls",
]

# 分析结果输出文件（生成在 tools/ 目录下）
OUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "excel_analysis.txt")


def analyze_file(path, out):
    """
    分析单个 Excel 文件的结构。

    参数:
        path: 待分析的 xls 文件路径
        out:  输出文件对象（需要具有 write 方法）

    说明:
      1. 用 xlrd 打开工作簿
      2. 遍历所有工作表
      3. 打印每个工作表的前 10 行数据（日期单元格会转换为可读字符串）
    """
    out.write("=" * 80 + "\n")
    out.write(f"文件: {os.path.basename(path)}\n")
    out.write("=" * 80 + "\n")
    try:
        # formatting_info=False: 分析结构不需要格式信息，加快加载速度
        wb = xlrd.open_workbook(path, formatting_info=False)
    except Exception as e:
        out.write(f"  打开失败: {e}\n")
        return

    # 遍历工作簿中的所有工作表
    for sheet in wb.sheets():
        out.write(f"\n  工作表: [{sheet.name}]  行数={sheet.nrows}  列数={sheet.ncols}\n")
        # 打印前10行内容（min(10, nrows) 防止工作表不足10行）
        for row_idx in range(min(10, sheet.nrows)):
            row_data = []
            for col_idx in range(sheet.ncols):
                cell = sheet.cell(row_idx, col_idx)
                val = cell.value
                # 日期类型单元格: 转换为 "YYYY-MM-DD HH:MM:SS" 字符串便于阅读
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        val = xlrd.xldate_as_datetime(val, wb.datemode).strftime("%Y-%m-%d %H:%M:%S")
                    except Exception:
                        pass  # 转换失败则保留原始值
                row_data.append(f"[{col_idx}]{val}")
            out.write(f"    行{row_idx}: {' | '.join(row_data)}\n")
        out.write("\n")


def main():
    """主函数: 逐个分析指定文件并写入分析结果"""
    with open(OUT_FILE, "w", encoding="utf-8") as out:
        for f in FILES:
            path = os.path.join(BASE_DIR, f)
            if os.path.exists(path):
                analyze_file(path, out)
            else:
                out.write(f"文件不存在: {path}\n")
    print(f"分析结果已写入: {OUT_FILE}")


# 脚本直运行时执行入口
if __name__ == "__main__":
    main()