# -*- coding: utf-8 -*-
"""
Excel读取模块 - 读取U8导出的.xls文件（库存入库单、发货单、采购订单等）
使用xlrd读取老版.xls格式，自动识别表头行并转换为字典记录
"""
import logging

import xlrd

logger = logging.getLogger("u8_tool.excel_reader")

# 需要特殊处理的日期列（U8导出时通常以Excel序列号存储日期）
DATE_COLUMNS = [
    "单据日期", "订单日期", "生产日期", "失效日期", "有效期至",
    "计划到货日期", "录入日期", "表头预发货日期", "表头预完工日期",
    "预留失效日期", "预完工日期", "预发货日期", "需求跟踪号",
]


class ExcelReader:
    """读取.xls文件，将每行数据转换为字典（键为表头名）"""

    def __init__(self, file_path):
        self.file_path = file_path
        self.workbook = None
        self.sheet = None
        self.headers = []
        self._load()

    def _load(self):
        """加载工作簿"""
        try:
            self.workbook = xlrd.open_workbook(self.file_path, formatting_info=False)
        except Exception as e:
            raise ValueError(f"无法打开Excel文件 {self.file_path}: {e}")

        # 默认取第一个非空工作表
        for sheet in self.workbook.sheets():
            if sheet.nrows > 0:
                self.sheet = sheet
                break
        if self.sheet is None:
            raise ValueError(f"Excel文件 {self.file_path} 中没有有效数据")

        # 读取表头行（第0行）
        self.headers = [str(self.sheet.cell_value(0, c)).strip() for c in range(self.sheet.ncols)]
        logger.info("已加载文件 %s，工作表[%s]，%d行×%d列",
                    self.file_path, self.sheet.name, self.sheet.nrows, self.sheet.ncols)

    # ---------------------------------------------------------------
    # 表头相关
    # ---------------------------------------------------------------
    def get_headers(self):
        """返回表头列表"""
        return list(self.headers)

    def find_column(self, header_name):
        """按表头名称查找列索引，找不到返回-1"""
        for idx, h in enumerate(self.headers):
            if h == header_name:
                return idx
        return -1

    def has_column(self, header_name):
        """判断是否包含某列"""
        return self.find_column(header_name) >= 0

    # ---------------------------------------------------------------
    # 数据读取
    # ---------------------------------------------------------------
    def _cell_value(self, row_idx, col_idx):
        """安全读取单元格并处理日期类型"""
        cell = self.sheet.cell(row_idx, col_idx)
        if cell.ctype == xlrd.XL_CELL_DATE:
            try:
                dt = xlrd.xldate_as_datetime(cell.value, self.workbook.datemode)
                return dt
            except Exception:
                return cell.value
        if cell.ctype == xlrd.XL_CELL_EMPTY:
            return None
        return cell.value

    def read_all_records(self):
        """
        读取所有数据行（跳过表头行），返回字典列表
        字典键为表头名，键值为单元格内容（日期转为datetime）
        """
        records = []
        if self.sheet is None:
            return records

        for row_idx in range(1, self.sheet.nrows):
            record = {}
            for col_idx, header in enumerate(self.headers):
                if not header:
                    continue
                record[header] = self._cell_value(row_idx, col_idx)
            # 跳过全空行
            if any(v is not None for v in record.values()):
                records.append(record)

        logger.info("读取到 %d 条记录", len(records))
        return records

    def read_records_by_column(self, source_col, target_col, preset_values=None):
        """
        读取数据并做列映射转换
        source_col: 源列名
        target_col: 目标列名
        preset_values: 预置值 {目标列名: 固定值}
        """
        records = self.read_all_records()
        mapped = []
        for rec in records:
            new_rec = {}
            if source_col in rec:
                new_rec[target_col] = rec[source_col]
            if preset_values:
                for k, v in preset_values.items():
                    new_rec[k] = v
            mapped.append(new_rec)
        return mapped