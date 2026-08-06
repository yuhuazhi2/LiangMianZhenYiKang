# -*- coding: utf-8 -*-
"""通用辅助函数：日期、数值、Excel单元格类型处理"""
import datetime

import xlrd


def excel_serial_to_datetime(serial, datemode=0):
    """将Excel序列号日期转换为datetime对象"""
    if not serial:
        return None
    try:
        return xlrd.xldate_as_datetime(serial, datemode)
    except Exception:
        return None


def format_date(value, fmt="%Y-%m-%d"):
    """格式化日期值（支持datetime、date、字符串、Excel序列号）"""
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime(fmt)
    if isinstance(value, datetime.date):
        return value.strftime(fmt)
    if isinstance(value, (int, float)):
        try:
            import xlrd
            dt = xlrd.xldate_as_datetime(value, 0)
            return dt.strftime(fmt)
        except Exception:
            return ""
    return str(value)


def to_float(value, default=0.0):
    """安全转换为浮点数"""
    if value is None:
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return float(value)
    try:
        s = str(value).strip().replace(",", "")
        if not s:
            return default
        return float(s)
    except (ValueError, TypeError):
        return default


def to_int(value, default=0):
    """安全转换为整数"""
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
        return int(float(s))
    except (ValueError, TypeError):
        return default


def to_str(value, default=""):
    """安全转换为字符串"""
    if value is None:
        return default
    if isinstance(value, float):
        # 浮点转字符串避免科学计数法
        if value == int(value):
            return str(int(value))
        return str(value)
    return str(value).strip()