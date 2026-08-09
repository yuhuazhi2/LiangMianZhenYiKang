# -*- coding: utf-8 -*-
"""
用友U8二次开发工具 - 订单数据转换系统
支持功能:
  1. 库存入库单.xls → 采购订单.xls 模板生成（不写库，手工导入）
  2. 发货单.xls → 销售订单.xls 模板生成（不写库，手工导入）
      读取发货单每行数据记录的指定列内容，增加记录填列到销售订单模板副本
      生成文件保存到 output 目录，不修改/覆盖 销售订单.xls 模板与 发货单.xls 源文件
  3. 采购订单_填充.xls → 到货单直写库
      （数据源取功能1生成的"采购订单_填充.xls"文件，不再直接读取库存入库单）

运行环境: Win7 x64 / Win10 / Win Server 2008 R2 x64
配套: 用友U8V12.5 + SQL Server 2008 R2
"""
import os
import sys

# 确保项目根目录在模块搜索路径中（兼容打包后运行）
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)


def main():
    """程序入口"""
    # Windows下启用DPI感知，避免界面模糊（Win7+支持）
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    from gui.main_window import run_app
    run_app()


if __name__ == "__main__":
    main()