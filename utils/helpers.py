# -*- coding: utf-8 -*-
"""
通用辅助函数模块
================

本模块提供项目各处共用的基础工具函数，主要包括:

  1. excel_serial_to_datetime —— Excel 序列号日期 → datetime 对象
  2. format_date              —— 各种日期值统一格式化为字符串
  3. to_float / to_int        —— 安全转换为浮点数/整数
  4. to_str                   —— 安全转换为字符串

这些函数设计为"防御性"的：输入值可能为 None、字符串、数字、
日期对象等各种类型，函数都会安全处理，不会抛出异常，
而是在无法转换时返回默认值。这样业务代码无需反复做类型判断。

典型用法:
    from utils.helpers import format_date, to_float, to_str

    date_str = format_date(datetime.now())   # "2026-08-10"
    num = to_float("1234.5", default=0.0)    # 1234.5
    s = to_str(2000.0)                       # "2000"（避免科学计数法）
"""
import datetime

import xlrd


def excel_serial_to_datetime(serial, datemode=0):
    """
    将 Excel 序列号日期转换为 datetime 对象。

    什么是 Excel 序列号日期?
      Excel 内部用数字表示日期，例如:
        - 1   表示 1900-01-01
        - 45123 表示约 2023-07-20
      读取 .xls 文件时，日期单元格的值就是这种序列号。

    参数:
        serial:   Excel 序列号（int 或 float）
        datemode: 日期系统模式:
                    - 0 = 1900 日期系统（Windows Excel 默认）
                    - 1 = 1904 日期系统（Mac Excel）

    返回:
        datetime 对象；转换失败返回 None

    说明:
      - 输入为空/0 时返回 None
      - 转换异常时返回 None（防御性，不抛异常）
    """
    if not serial:
        return None
    try:
        return xlrd.xldate_as_datetime(serial, datemode)
    except Exception:
        return None


def format_date(value, fmt="%Y-%m-%d"):
    """
    格式化日期值，统一输出为指定格式的字符串。

    支持的输入类型:
      - datetime.datetime 对象
      - datetime.date 对象
      - Excel 序列号（int/float）
      - 字符串（原样返回）

    参数:
        value: 日期值（任意类型）
        fmt:   输出格式（默认 "%Y-%m-%d"，如 "2026-08-10"）

    返回:
        格式化后的字符串；无法处理时返回空字符串

    典型场景:
      data_transform.py 中，把 ExcelReader 读出的 datetime 对象
      格式化为 U8 模板可识别的 "2026-08-10" 字符串。
    """
    if value is None:
        return ""
    # datetime 对象
    if isinstance(value, datetime.datetime):
        return value.strftime(fmt)
    # date 对象（datetime 是 date 的子类，但已在上方分支处理，
    # 这里处理纯 date 类型，如 date(2026, 8, 10)）
    if isinstance(value, datetime.date):
        return value.strftime(fmt)
    # Excel 序列号（数字）
    if isinstance(value, (int, float)):
        try:
            import xlrd
            dt = xlrd.xldate_as_datetime(value, 0)  # 转 datetime 再格式化
            return dt.strftime(fmt)
        except Exception:
            return ""
    # 其他类型（如字符串）原样返回
    return str(value)


def to_float(value, default=0.0):
    """
    安全转换为浮点数。

    参数:
        value:   任意类型的值
        default: 转换失败时返回的默认值（默认 0.0）

    返回:
        浮点数；处理不了的输入返回默认值

    特点:
      - None → 返回默认值
      - 布尔值 → 返回默认值（True/False 不想转成 1.0/0.0）
      - 数字 → 原样转 float
      - 字符串 → 去掉逗号后转 float（兼容 "1,234.5"）
      - 其他无法转换的 → 返回默认值
    """
    if value is None:
        return default
    # 布尔值是 int 的子类，这里显式拦截，避免 True 被转成 1.0
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return float(value)
    try:
        s = str(value).strip().replace(",", "")  # 去除千分位逗号
        if not s:
            return default
        return float(s)
    except (ValueError, TypeError):
        return default


def to_int(value, default=0):
    """
    安全转换为整数。

    参数:
        value:   任意类型的值
        default: 转换失败时返回的默认值（默认 0）

    返回:
        整数；处理不了的输入返回默认值

    特点:
      - 与 to_float 类似，额外把浮点数截断为整数
      - 字符串 "123.9" → 123（先转 float 再取整）
    """
    if value is None:
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return int(value)
    try:
        s = str(value).strip().replace(",", "")
        if not s:
            return default
        return int(float(s))  # 先转 float 再取整（兼容 "123.9" 这类字符串）
    except (ValueError, TypeError):
        return default


def to_str(value, default=""):
    """
    安全转换为字符串。

    参数:
        value:   任意类型的值
        default: 转换失败时返回的默认值（默认空字符串）

    返回:
        字符串

    特点:
      - None → 返回默认值
      - 浮点数特殊处理: 避免科学计数法
          - 2000.0     → "2000"（去掉 .0，更符合阅读习惯）
          - 12345678.5 → "12345678.5"（保留小数）
      - 其他类型 → 转字符串并去除首尾空格
    """
    if value is None:
        return default
    if isinstance(value, float):
        # 浮点转字符串避免科学计数法:
        # 若浮点值是整数（如 2000.0），转成 "2000" 更友好
        if value == int(value):
            return str(int(value))
        return str(value)
    return str(value).strip()