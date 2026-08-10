# -*- coding: utf-8 -*-
"""
Excel 读取模块
==============

本模块负责读取用友U8导出的老版 .xls 格式 Excel 文件
（库存入库单、发货单、采购订单等），是三个功能模块共同的
数据源头。

核心技术:
  - 使用 xlrd 第三方库读取 .xls 格式（注意：xlrd 2.0+ 已不支持 .xlsx）
  - 自动识别第 0 行为表头行，将每一行数据转换为字典
    （键 = 表头名，值 = 单元格内容）
  - 特殊处理日期列：U8 导出时日期通常以 Excel 序列号存储，
    本模块自动将其转换为 datetime 对象，方便后续处理

典型用法:
    from excel import ExcelReader

    # 1. 创建读取器（打开文件，自动定位第一个有效工作表）
    reader = ExcelReader("库存入库单.xls")

    # 2. 获取表头
    headers = reader.get_headers()          # ['单据号', '单据日期', ...]

    # 3. 读取所有数据行（从第1行开始）
    records = reader.read_all_records()     # [{'单据号': ..., ...}, ...]

    # 4. 查找列
    col_idx = reader.find_column("数量")      # 返回列索引，找不到返回 -1

数据流转示意:
    .xls 文件 ──▶ ExcelReader ──▶ [ {表头名: 值}, ... ] 字典列表
"""
import logging

import xlrd

logger = logging.getLogger("u8_tool.excel_reader")

# ============================================================
# 需要特殊处理的日期列名列表
# ============================================================
# U8 导出时，以下列通常以 Excel 序列号（如 45123.5）存储日期。
# ExcelReader._cell_value 遇到这些列时会自动尝试转换为 datetime 对象，
# 保证日期数据格式统一，便于后续写入模板或数据库。
DATE_COLUMNS = [
    "单据日期", "订单日期", "生产日期", "失效日期", "有效期至",
    "计划到货日期", "录入日期", "表头预发货日期", "表头预完工日期",
    "预留失效日期", "预完工日期", "预发货日期", "需求跟踪号",
]


class ExcelReader:
    """
    .xls 文件读取器

    负责:
      1. 打开 .xls 文件，定位第一个非空工作表
      2. 读取第 0 行作为表头
      3. 将后续每一数据行转换为字典（键 = 表头名，值 = 单元格内容）
      4. 自动处理日期类型单元格
    """

    def __init__(self, file_path):
        """
        初始化读取器（打开文件并加载表头）。

        参数:
            file_path: .xls 文件的路径

        异常:
            ValueError: 文件无法打开、或文件中没有有效工作表/数据时抛出
        """
        self.file_path = file_path
        self.workbook = None   # xlrd 工作簿对象（整个 Excel 文件）
        self.sheet = None      # 当前选中的工作表对象
        self.headers = []      # 表头列表（第0行各列名称）
        self._load()           # 立即加载文件并解析表头

    def _load(self):
        """
        加载工作簿并解析表头（私有方法，构造函数中自动调用）。

        流程:
          1. 用 xlrd 打开文件
          2. 从所有工作表中选取第一个有数据的非空工作表
          3. 读取该工作表第 0 行作为表头（统一转为字符串并去除首尾空格）
        """
        # 打开工作簿文件
        # formatting_info=False: 不加载单元格格式信息（读取场景不需要，提升性能）
        try:
            self.workbook = xlrd.open_workbook(self.file_path, formatting_info=False)
        except Exception as e:
            raise ValueError(f"无法打开Excel文件 {self.file_path}: {e}")

        # 默认取第一个非空工作表
        # （U8 导出的文件可能包含多个工作表，通常第一个有效工作表即所需数据）
        for sheet in self.workbook.sheets():
            if sheet.nrows > 0:
                self.sheet = sheet
                break
        # 所有工作表都为空 → 抛异常提示文件无有效数据
        if self.sheet is None:
            raise ValueError(f"Excel文件 {self.file_path} 中没有有效数据")

        # 读取表头行（第0行）：
        # 每个单元格转为字符串并去除首尾空格，保证与映射配置中的列名完全一致
        self.headers = [str(self.sheet.cell_value(0, c)).strip() for c in range(self.sheet.ncols)]

        # 记录加载日志（文件路径、工作表名、行列数），便于排查问题
        logger.info("已加载文件 %s，工作表[%s]，%d行×%d列",
                    self.file_path, self.sheet.name, self.sheet.nrows, self.sheet.ncols)

    # ---------------------------------------------------------------
    # 表头相关方法
    # ---------------------------------------------------------------
    def get_headers(self):
        """
        返回表头列表（副本）。

        返回:
            表头名列表，如 ["单据号", "单据日期", "业务类型", ...]
        """
        # 返回副本，避免外部修改内部状态
        return list(self.headers)

    def find_column(self, header_name):
        """
        按表头名称查找列索引。

        参数:
            header_name: 表头名（如 "数量"）

        返回:
            列索引（从0开始）；找不到返回 -1

        说明:
            用于动态定位"某列是否存在、在第几列"，无需写死列号。
        """
        for idx, h in enumerate(self.headers):
            if h == header_name:
                return idx
        return -1

    def has_column(self, header_name):
        """
        判断表中是否包含指定名称的列。

        参数:
            header_name: 表头名

        返回:
            bool: True=存在该列
        """
        return self.find_column(header_name) >= 0

    # ---------------------------------------------------------------
    # 数据读取方法
    # ---------------------------------------------------------------
    def _cell_value(self, row_idx, col_idx):
        """
        安全读取指定单元格的值，并自动处理日期类型（私有方法）。

        参数:
            row_idx: 行索引
            col_idx: 列索引

        返回:
            单元格的值：
              - 日期类型 → datetime 对象
              - 空单元格 → None
              - 其他类型 → 原始值（str/int/float）
        """
        cell = self.sheet.cell(row_idx, col_idx)

        # 日期类型单元格：用 xlrd 将 Excel 序列号转换为 datetime 对象
        if cell.ctype == xlrd.XL_CELL_DATE:
            try:
                # datemode: 0=1900日期系统（Windows Excel 默认），1=1904日期系统（Mac）
                dt = xlrd.xldate_as_datetime(cell.value, self.workbook.datemode)
                return dt
            except Exception:
                # 转换失败（如特殊日期值）则返回原始值，交给上层自行处理
                return cell.value

        # 空单元格：统一返回 None（避免返回空串或特殊值导致后续判断混乱）
        if cell.ctype == xlrd.XL_CELL_EMPTY:
            return None

        # 其他类型（文本/数字/布尔等）：返回原始值
        return cell.value

    def read_all_records(self):
        """
        读取所有数据行（跳过表头行），返回字典列表。

        返回:
            [ {表头名: 单元格内容}, ... ] 列表
            （自动跳过整行为空的行；日期列已转为 datetime 对象）

        说明:
          这是最常用的读取方法，功能1/2/3 的数据读取都基于它。
          例如返回的一条记录形如:
            {
              "单据号": "RK0001",
              "单据日期": datetime.datetime(2026, 8, 10, 0, 0),
              "业务类型": "普通采购",
              ...
            }
        """
        records = []
        if self.sheet is None:
            # 文件未成功加载（正常情况下不会发生，防御性检查）
            return records

        # 从第 1 行开始遍历（第 0 行是表头）
        for row_idx in range(1, self.sheet.nrows):
            record = {}
            # 逐列读取，以表头名作为字典键
            for col_idx, header in enumerate(self.headers):
                if not header:
                    continue  # 表头为空的列跳过（无意义的空白列）
                record[header] = self._cell_value(row_idx, col_idx)

            # 跳过全空行：整行所有列都为空则忽略（Excel中常见的残留空行）
            if any(v is not None for v in record.values()):
                records.append(record)

        logger.info("读取到 %d 条记录", len(records))
        return records

    def read_records_by_column(self, source_col, target_col, preset_values=None):
        """
        读取数据并按列映射转换（简化版映射方法）。

        参数:
            source_col:    源列名（读取哪一列）
            target_col:    目标列名（转换后放在哪个键下）
            preset_values: 预置值字典 {目标键: 固定值}

        返回:
            [ {target_col: 源列值, ...固定值}, ... ] 列表

        说明:
            这是一个便捷方法，适用于简单的"取一列 + 加固定值"场景。
            复杂的一对多/多对一映射请使用 services.data_transform 中的
            DataTransformer.map_records。
        """
        records = self.read_all_records()  # 读取全部数据行
        mapped = []
        for rec in records:
            new_rec = {}
            # 若源列存在，则将其值放入新记录的 target_col 键下
            if source_col in rec:
                new_rec[target_col] = rec[source_col]
            # 添加预置的固定值（如 {"业务类型": "普通采购"}）
            if preset_values:
                for k, v in preset_values.items():
                    new_rec[k] = v
            mapped.append(new_rec)
        return mapped