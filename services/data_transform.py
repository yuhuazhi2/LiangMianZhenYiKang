# -*- coding: utf-8 -*-
"""
数据转换服务模块
================

本模块是三个功能模块共用的核心数据转换逻辑，
负责: 读取 Excel 源文件 → 按字段映射规则转换为目标模板数据。

核心类:
  DataTransformer —— 数据转换器
  负责批量转换、单个记录映射、过滤、规则判断等。

核心函数:
  create_purchase_order_records_with_count  —— 功能1: 构建采购订单记录（含跳过统计）
  create_sales_order_records_with_count     —— 功能2: 构建销售订单记录（含跳过统计）

数据转换流程示意:
  Excel源文件 ──ExcelReader──▶ 源记录字典列表
                                     │
                                     ▼
                        DataTransformer.map_records()
                        （映射转换 + 跳过规则 + 有效性规则）
                                     │
                                     ▼
                              目标记录字典列表
                              [ {目标列名: 值}, ... ]
"""
import logging
from datetime import datetime, date

from excel import ExcelReader
from services.field_mapping import (
    STOCK_IN_TO_PURCHASE_ORDER,
    PURCHASE_ORDER_PRESET,
    DELIVERY_TO_SALES_ORDER,
    SALES_ORDER_PRESET,
)
from utils.helpers import format_date, to_float

# 获取本模块的日志器
logger = logging.getLogger("u8_tool.service.transform")


class DataTransformer:
    """
    数据转换器: 源Excel记录 → 目标模板记录

    职责:
      1. map_records:        批量转换（读取源文件 → 映射 → 过滤 → 输出目标记录）
      2. filter_records:     按筛选条件过滤记录
      3. _map_one:           单条记录映射（支持一对多映射）
      4. _pass_skip_rules:   跳过规则判断
      5. _pass_valid_rules:  有效性规则判断
    """

    def map_records(self, source_file, field_map, preset_values=None, skip_rules=None,
                    valid_rules=None):
        """
        读取源文件并按字段映射转换为目标记录列表（核心方法）。

        参数:
            source_file:   源Excel文件路径（如 库存入库单.xls）
            field_map:     映射字典 {源列名: 目标列名}
                           （目标列名支持字符串 或 列表一对多）
            preset_values: 固定值 {目标列名: 值}
                           （这些列不从源文件读取，直接填固定值）
            skip_rules:    可选跳过规则列表
                           [ {"field": 源字段名, "values": [被舍弃的值, ...]}, ... ]
                           命中任意规则（字段值字符串化后属于该规则的舍弃值集合）
                           的记录被跳过。默认 None 表示不启用跳过过滤。
                           （功能2 用它舍弃"退货标志=1"的记录）
            valid_rules:   可选有效性规则列表
                           [ {"field": 源字段名, "operator": 条件符, "value": 值}, ... ]
                           记录必须满足全部有效性规则才被保留；
                           命中任意一条不满足（如 数量 <= 0 即不合格）的记录被跳过。
                           默认 None 表示不启用有效性过滤。
                           （功能1 用它要求"数量>0"）

        返回:
            目标记录列表 [ {目标列名: 值}, ... ]
        """
        # 1. 读取源 Excel 文件的所有记录
        reader = ExcelReader(source_file)
        source_records = reader.read_all_records()
        logger.info("源文件 %s 共 %d 条记录", source_file, len(source_records))

        result = []       # 有效（保留）的记录
        skip_count = 0    # 被跳过的记录数
        for rec in source_records:
            # 2. 跳过规则过滤：命中舍弃值集合 → 跳过该记录
            if skip_rules and not self._pass_skip_rules(rec, skip_rules):
                skip_count += 1
                continue
            # 3. 有效性规则过滤：不满足任一有效性条件 → 跳过该记录
            if valid_rules and not self._pass_valid_rules(rec, valid_rules):
                skip_count += 1
                continue
            # 4. 字段映射转换：源记录 → 目标记录
            target = self._map_one(rec, field_map, preset_values)
            if target:
                result.append(target)
            else:
                skip_count += 1

        logger.info("转换完成: %d 条有效记录, 跳过 %d 条", len(result), skip_count)
        return result

    @staticmethod
    def _pass_skip_rules(source_rec, skip_rules):
        """
        判断记录是否通过跳过规则（静态方法）。

        规则: 命中任意规则（即字段值字符串化后属于该规则的舍弃值集合）
              → 返回 False，该记录被跳过。

        参数:
            source_rec: 源记录字典
            skip_rules: 跳过规则列表

        返回:
            bool: True=通过（保留）；False=被跳过
        """
        for rule in skip_rules:
            field = rule.get("field")        # 规则针对的源字段名
            if field not in source_rec:      # 字段不存在则跳过该规则
                continue
            raw = source_rec[field]          # 字段原始值
            # 统一做字符串化、去空格比较，兼容数值型 0/1 与文本 "0"/"1"
            value_str = str(raw).strip()
            for v in rule.get("values", []): # 该规则的舍弃值集合
                if value_str == str(v).strip():
                    return False             # 命中舍弃值 → 跳过
        return True

    @staticmethod
    def _pass_valid_rules(source_rec, valid_rules):
        """
        判断记录是否满足全部有效性规则（静态方法）。

        规则: 任一规则不满足 → 返回 False，该记录被跳过。
              （即所有规则都满足才保留）

        参数:
            source_rec:   源记录字典
            valid_rules:  有效性规则列表

        返回:
            bool: True=满足全部规则（保留）；False=不满足（跳过）
        """
        for rule in valid_rules:
            field = rule.get("field")            # 规则针对的源字段名
            if field not in source_rec:          # 字段缺失视为不满足
                return False
            op = rule.get("operator", "gt")      # 比较操作符（默认 >）
            value = rule.get("value")            # 比较的阈值
            if not DataTransformer._compare(source_rec[field], op, value):
                return False                     # 任一条件不满足则整条跳过
        return True

    def _map_one(self, source_rec, field_map, preset_values):
        """
        转换单条记录: 源记录 → 目标记录（映射 + 固定值）。

        field_map 支持两种映射值:
          - 字符串: {源列名: "目标列名"}，同原逻辑，一个源列映射一个目标列
          - 列表:   {源列名: ["目标列1", "目标列2", ...]}，一个源列内容
                    同时填列到多个目标列（如 发货日期 → 订单日期/表头预发货日期等）

        参数:
            source_rec:    源记录字典 {源列名: 值}
            field_map:     映射字典
            preset_values: 固定值字典 {目标列名: 值}

        返回:
            目标记录字典 {目标列名: 值}
        """
        target = {}
        # 1. 按映射字典逐字段转换
        for src_col, tgt_col in field_map.items():
            if src_col not in source_rec:
                continue  # 源记录中没有该列 → 跳过
            value = source_rec[src_col]
            # 日期格式化成字符串，确保U8模板可识别
            # （ExcelReader 已把日期列转为 datetime，这里统一转 "YYYY-MM-DD"）
            if isinstance(value, (datetime, date)):
                value = format_date(value)

            if isinstance(tgt_col, (list, tuple)):
                # 一对多映射：同一值填列到多个目标列
                for tgt in tgt_col:
                    target[tgt] = value
            else:
                # 一对一映射
                target[tgt_col] = value

        # 2. 添加固定值项（如 "是否含税": 0、"订单状态": "未审核"）
        if preset_values:
            for k, v in preset_values.items():
                target[k] = v
        return target

    def filter_records(self, records, filters):
        """
        按筛选条件过滤记录列表。

        参数:
            records: 待过滤的记录列表 [ {列名: 值}, ... ]
            filters: 筛选条件列表 [ {field:源字段名, operator:条件符, value:值}, ... ]
                     条件符支持: eq(等于), ne(不等于), gt(大于), lt(小于), contains(包含)

        返回:
            过滤后的记录列表（保留满足全部筛选条件的记录）
        """
        if not filters:
            return records  # 无筛选条件则原样返回

        result = []
        for rec in records:
            match = True
            for f in filters:
                field = f.get("field")            # 筛选字段名
                op = f.get("operator", "eq")      # 操作符（默认等于）
                fv = f.get("value")               # 筛选值
                rv = rec.get(field)               # 记录中该字段的值
                if not self._compare(rv, op, fv):
                    match = False
                    break
            if match:
                result.append(rec)
        return result

    @staticmethod
    def _compare(rec_value, operator, filter_value):
        """
        比较单字段值是否满足条件（静态方法）。

        参数:
            rec_value:     记录中的实际值
            operator:      比较操作符（eq/ne/contains/gt/lt）
            filter_value:  比较的目标值

        返回:
            bool: True=满足条件
        """
        if operator == "eq":       # 等于（字符串化后比较，兼容不同类型）
            return str(rec_value) == str(filter_value)
        if operator == "ne":       # 不等于
            return str(rec_value) != str(filter_value)
        if operator == "contains": # 包含（子串判断）
            return str(filter_value) in str(rec_value)
        if operator in ("gt", "lt"):  # 大于 / 小于
            try:
                rv = to_float(rec_value)      # 转浮点数比较
                fv = to_float(filter_value)
                return rv > fv if operator == "gt" else rv < fv
            except Exception:
                return False  # 无法转数值则视为不满足
        return False  # 不支持的运算符 → 不满足


# ============================================================
# 功能1 专用: 有效性规则
# ============================================================
# 规则: 库存入库单 T列"数量"必须为正数(>0)才是有效合规记录，
#       否则该行跳过不处理（数量为0/负数的记录不生成采购订单）
PURCHASE_ORDER_VALID_RULES = [
    {"field": "数量", "operator": "gt", "value": 0},
]


def create_purchase_order_records_with_count(source_file):
    """
    功能1: 构建采购订单模板记录（由库存入库单转换）。

    有效性规则: T列"数量"必须为正数(>0)才是有效合规记录，
                否则该行跳过不处理。

    参数:
        source_file: 库存入库单.xls 路径

    返回:
        (目标记录列表, 被舍弃的记录数)
    """
    # 调用通用转换器：使用功能1的映射表、固定值、有效性规则
    records = DataTransformer().map_records(
        source_file, STOCK_IN_TO_PURCHASE_ORDER, PURCHASE_ORDER_PRESET,
        valid_rules=PURCHASE_ORDER_VALID_RULES,
    )

    # 单独统计"数量不为正数"被舍弃的记录数，供界面展示
    # （map_records 内统计的 skip 包含了"数量不合格"与"映射为空"两类，
    #   此处只需精确统计数量不合格的部分）
    reader = ExcelReader(source_file)
    source_records = reader.read_all_records()
    skipped = sum(
        1 for rec in source_records
        if not DataTransformer._pass_valid_rules(rec, PURCHASE_ORDER_VALID_RULES)
    )
    if skipped:
        logger.info("功能1: 跳过数量不为正数(<=0)的记录 %d 条", skipped)
    return records, skipped


def create_purchase_order_records(source_file):
    """
    功能1: 构建采购订单模板记录（由库存入库单转换），
           自动跳过数量不为正数的记录（兼容旧调用）。

    参数:
        source_file: 库存入库单.xls 路径

    返回:
        目标记录列表（不含被跳过的记录）
    """
    records, _ = create_purchase_order_records_with_count(source_file)
    return records


# ============================================================
# 功能2 专用: 跳过规则
# ============================================================
# 规则: 发货单"退货标志"为1的记录舍弃不用（仅0取用）。
#       即发货单中标记为退货的明细不生成销售订单。
SALES_ORDER_SKIP_RULES = [
    {"field": "退货标志", "values": [1, "1"]},
]


def create_sales_order_records_with_count(delivery_file):
    """
    功能2: 构建销售订单模板记录（由发货单转换）。

    自动跳过"退货标志"为1的记录（只取用退货标志为0的记录）。

    参数:
        delivery_file: 发货单.xls 路径

    返回:
        (目标记录列表, 被舍弃的记录数)
    """
    # 调用通用转换器：使用功能2的映射表、固定值、跳过规则
    records = DataTransformer().map_records(
        delivery_file, DELIVERY_TO_SALES_ORDER, SALES_ORDER_PRESET,
        skip_rules=SALES_ORDER_SKIP_RULES,
    )

    # map_records 内部统计的 skip_count 包含了"退货标志=1舍弃"与"映射为空"两类，
    # 此处只需统计被退货标志过滤掉的条数，供界面展示。
    reader = ExcelReader(delivery_file)
    source_records = reader.read_all_records()
    skipped = sum(
        1 for rec in source_records
        if not DataTransformer._pass_skip_rules(rec, SALES_ORDER_SKIP_RULES)
    )
    if skipped:
        logger.info("功能2: 跳过退货标志=1的记录 %d 条", skipped)
    return records, skipped


def create_sales_order_records(delivery_file):
    """
    功能2: 构建销售订单模板记录（由发货单转换），
           自动排除退货标志=1的记录（兼容旧调用）。

    参数:
        delivery_file: 发货单.xls 路径

    返回:
        目标记录列表（不含退货记录）
    """
    records, _ = create_sales_order_records_with_count(delivery_file)
    return records
