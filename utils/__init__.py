# -*- coding: utf-8 -*-
"""
工具类模块包
============

本包提供项目中各模块共用的基础辅助函数，避免重复代码。

文件结构与职责:
  helpers.py —— 通用辅助函数
    提供日期/数值/字符串的安全转换函数:
      - excel_serial_to_datetime: Excel 序列号日期 → datetime
      - format_date:              日期统一格式化为字符串
      - to_float / to_int:        安全转换为浮点数/整数
      - to_str:                   安全转换为字符串（避免科学计数法）

设计理念:
  这些函数都是"防御性"的——无论传入 None、字符串、数字还是
  日期对象，都能安全处理，无法转换时返回默认值而非抛出异常，
  让业务代码保持简洁可靠。

典型用法（其他模块中）:
    from utils.helpers import format_date, to_float

    date_str = format_date(value)   # 日期 → "2026-08-10"
    num = to_float(value)           # 任意值 → 浮点数（默认0.0）
"""
# 说明: 本包 __init__.py 无对外导出对象，
# 各辅助函数通过 `from utils.helpers import xxx` 直接导入使用。