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
    STOCK_OUT_TO_SALES_ORDER,
    SALES_ORDER_PRESET,
)
from utils.helpers import format_date, to_float

logger = logging.getLogger("u8_tool.service.transform")


class DataTransformer:
    """数据转换器：源Excel记录 → 目标模板记录"""

    def map_records(self, source_file, field_map, preset_values=None):
        """
        读取源文件并按字段映射转换为目标记录列表。
        source_file: 源Excel文件路径（如库存入库单.xls）
        field_map: 映射字典 {源列名: 目标列名}
        preset_values: 固定值 {目标列名: 值}
        返回目标记录列表 [ {目标列名: 值}, ... ]
        """
        reader = ExcelReader(source_file)
        source_records = reader.read_all_records()
        logger.info("源文件 %s 共 %d 条记录", source_file, len(source_records))

        result = []
        skip_count = 0
        for rec in source_records:
            target = self._map_one(rec, field_map, preset_values)
            if target:
                result.append(target)
            else:
                skip_count += 1

        logger.info("转换完成: %d 条有效记录, 跳过 %d 条", len(result), skip_count)
        return result

    def _map_one(self, source_rec, field_map, preset_values):
        """转换单条记录"""
        target = {}
        for src_col, tgt_col in field_map.items():
            if src_col in source_rec:
                value = source_rec[src_col]
                # 日期格式化成字符串，确保U8模板可识别
                if isinstance(value, (datetime, date)):
                    value = format_date(value)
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


def create_purchase_order_records(source_file):
    """功能1: 构建采购订单模板记录（由库存入库单转换）"""
    return DataTransformer().map_records(
        source_file, STOCK_IN_TO_PURCHASE_ORDER, PURCHASE_ORDER_PRESET
    )


def create_sales_order_records(source_file):
    """功能2: 构建销售订单模板记录（由库存出库单转换）"""
    return DataTransformer().map_records(
        source_file, STOCK_OUT_TO_SALES_ORDER, SALES_ORDER_PRESET
    )
