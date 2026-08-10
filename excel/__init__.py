# -*- coding: utf-8 -*-
"""
Excel 读写模块包
================

本包负责与老版 .xls 格式的 Excel 文件交互，对外提供两个核心类:

  1. ExcelReader          —— 读取器
     读取 U8 导出的 .xls 文件，将每个数据行转换为字典
     （键 = 表头名，值 = 单元格内容），并自动处理日期格式。

  2. ExcelTemplateWriter  —— 模板写入器
     将整理好的数据填列进入 U8 导入模板（采购订单.xls / 销售订单.xls），
     严格按模板各列单元格格式写入，且绝不修改模板原文件。

数据流示意（功能1/功能2 的 Excel 处理环节）:

    U8导出的源文件(.xls) ──ExcelReader──▶ 字典记录列表
                                             │
                                             ▼
    模板文件(.xls) ──ExcelTemplateWriter──▶ 生成填充后的新.xls文件
                                            （保存到 output/ 目录）

用法示例（其他模块中）:
    from excel import ExcelReader, ExcelTemplateWriter

    # 读取源文件
    reader = ExcelReader("发货单.xls")
    records = reader.read_all_records()

    # 写入模板
    writer = ExcelTemplateWriter("销售订单.xls")
    out_path = writer.write_records(records)
"""
from .excel_reader import ExcelReader
from .excel_writer import ExcelTemplateWriter

# __all__ 声明本包对外公开的符号：
# 其他模块使用 `from excel import *` 时，只会导入这两个类
__all__ = ["ExcelReader", "ExcelTemplateWriter"]