# -*- coding: utf-8 -*-
"""
数据转换服务 - 读取Excel源文件，按字段映射规则转换为目标模板数据
三个功能模块共用的核心数据转换逻辑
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

logger = logging.getLogger("u8_tool.service.transform")


class DataTransformer:
    """数据转换器：源Excel记录 → 目标模板记录"""

    def map_records(self, source_file, field_map, preset_values=None, skip_rules=None,
                    valid_rules=None):
        """
        读取源文件并按字段映射转换为目标记录列表。
        source_file: 源Excel文件路径（如库存入库单.xls）
        field_map: 映射字典 {源列名: 目标列名}
        preset_values: 固定值 {目标列名: 值}
        skip_rules: 可选跳过规则列表
                    [ {"field": 源字段名, "values": [被舍弃的值, ...]}, ... ]
                    命中任意规则（字段值字符串化后属于该规则的舍弃值集合）的记录被跳过。
                    默认None表示不启用跳过过滤（功能1/3不受影响）。
        valid_rules: 可选有效性规则列表
                    [ {"field": 源字段名, "operator": 条件符, "value": 值}, ... ]
                    记录必须满足全部有效性规则才被保留；
                    命中任意一条不满足（如 数量 <= 0 即不合格）的记录被跳过。
                    默认None表示不启用有效性过滤。
        返回目标记录列表 [ {目标列名: 值}, ... ]
        """
        reader = ExcelReader(source_file)
        source_records = reader.read_all_records()
        logger.info("源文件 %s 共 %d 条记录", source_file, len(source_records))

        result = []
        skip_count = 0
        for rec in source_records:
            if skip_rules and not self._pass_skip_rules(rec, skip_rules):
                skip_count += 1
                continue
            if valid_rules and not self._pass_valid_rules(rec, valid_rules):
                skip_count += 1
                continue
            target = self._map_one(rec, field_map, preset_values)
            if target:
                result.append(target)
            else:
                skip_count += 1

        logger.info("转换完成: %d 条有效记录, 跳过 %d 条", len(result), skip_count)
        return result

    @staticmethod
    def _pass_skip_rules(source_rec, skip_rules):
        """判断记录是否通过跳过规则（命中任意舍弃值则返回False，即被跳过）"""
        for rule in skip_rules:
            field = rule.get("field")
            if field not in source_rec:
                continue
            raw = source_rec[field]
            # 统一做字符串化、去空格比较，兼容数值型0/1与文本"0"/"1"
            value_str = str(raw).strip()
            for v in rule.get("values", []):
                if value_str == str(v).strip():
                    return False
        return True

    @staticmethod
    def _pass_valid_rules(source_rec, valid_rules):
        """判断记录是否满足全部有效性规则（任一不满足返回False，即被跳过）"""
        for rule in valid_rules:
            field = rule.get("field")
            if field not in source_rec:
                return False
            op = rule.get("operator", "gt")
            value = rule.get("value")
            if not DataTransformer._compare(source_rec[field], op, value):
                return False
        return True

    def _map_one(self, source_rec, field_map, preset_values):
        """转换单条记录

        field_map 支持两种映射值:
          - 字符串: {源列名: "目标列名"}，同原逻辑，一个源列映射一个目标列
          - 列表:   {源列名: ["目标列1", "目标列2", ...]}，一个源列内容
                    同时填列到多个目标列（如发货日期 → 订单日期/表头预发货日期等）
        """
        target = {}
        for src_col, tgt_col in field_map.items():
            if src_col not in source_rec:
                continue
            value = source_rec[src_col]
            # 日期格式化成字符串，确保U8模板可识别
            if isinstance(value, (datetime, date)):
                value = format_date(value)
            if isinstance(tgt_col, (list, tuple)):
                # 一对多映射：同一值填列到多个目标列
                for tgt in tgt_col:
                    target[tgt] = value
            else:
                target[tgt_col] = value
        # 添加固定值
        if preset_values:
            for k, v in preset_values.items():
                target[k] = v
        return target

    def filter_records(self, records, filters):
        """
        按筛选条件过滤记录。
        filters: [ {field:源字段名, operator:条件符, value:值}, ... ]
        条件符支持: eq(等于), ne(不等于), gt(大于), lt(小于), contains(包含)
        """
        if not filters:
            return records
        result = []
        for rec in records:
            match = True
            for f in filters:
                field = f.get("field")
                op = f.get("operator", "eq")
                fv = f.get("value")
                rv = rec.get(field)
                if not self._compare(rv, op, fv):
                    match = False
                    break
            if match:
                result.append(rec)
        return result

    @staticmethod
    def _compare(rec_value, operator, filter_value):
        """比较单字段值"""
        if operator == "eq":
            return str(rec_value) == str(filter_value)
        if operator == "ne":
            return str(rec_value) != str(filter_value)
        if operator == "contains":
            return str(filter_value) in str(rec_value)
        if operator in ("gt", "lt"):
            try:
                rv = to_float(rec_value)
                fv = to_float(filter_value)
                return rv > fv if operator == "gt" else rv < fv
            except Exception:
                return False
        return False


# 功能1有效性规则：库存入库单T列"数量"必须为正数(>0)才是有效合规记录，否则该行跳过不处理
PURCHASE_ORDER_VALID_RULES = [
    {"field": "数量", "operator": "gt", "value": 0},
]


def create_purchase_order_records_with_count(source_file):
    """
    功能1: 构建采购订单模板记录（由库存入库单转换）。
    有效性规则: T列"数量"必须为正数(>0)才是有效合规记录，否则该行跳过不处理。
    返回: (目标记录列表, 被舍弃的记录数)
    """
    records = DataTransformer().map_records(
        source_file, STOCK_IN_TO_PURCHASE_ORDER, PURCHASE_ORDER_PRESET,
        valid_rules=PURCHASE_ORDER_VALID_RULES,
    )
    # 单独统计因"数量不为正数"被舍弃的记录数，供界面展示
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
    """功能1: 构建采购订单模板记录（由库存入库单转换），自动跳过数量不为正数的记录（兼容旧调用）"""
    records, _ = create_purchase_order_records_with_count(source_file)
    return records


# 功能2专用跳过规则：发货单"退货标志"为1的记录舍弃不用（仅0取用）
SALES_ORDER_SKIP_RULES = [
    {"field": "退货标志", "values": [1, "1"]},
]


def create_sales_order_records_with_count(delivery_file):
    """
    功能2: 构建销售订单模板记录（由发货单转换）。
    自动跳过"退货标志"为1的记录（只取用退货标志为0的记录）。
    返回: (目标记录列表, 被舍弃的记录数)
    """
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
    """功能2: 构建销售订单模板记录（由发货单转换），自动排除退货标志=1的记录（兼容旧调用）"""
    records, _ = create_sales_order_records_with_count(delivery_file)
    return records
