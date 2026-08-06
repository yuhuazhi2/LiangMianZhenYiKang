# -*- coding: utf-8 -*-
"""
用友U8二次开发工具 - 订单数据转换系统
支持功能:
  1. 库存入库单.xls → 采购订单.xls 模板生成（不写库，手工导入）
  2. 库存出库单.xls → 销售订单.xls 模板生成（不写库，手工导入）
  3. 库存入库单.xls → 采购订单.xls 模板生成 + 到货单直写库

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