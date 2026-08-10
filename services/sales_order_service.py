# -*- coding: utf-8 -*-
"""
功能2服务模块: 发货单.xls → 销售订单.xls 模板生成
==================================================

本模块实现功能2的完整业务流程:

  1. 读取现有用友导出的发货单记录（只读提取，不修改源文件）
  2. 取每行数据记录中的指定列内容
  3. 自动舍弃"退货标志=1"的记录（仅取用退货标志=0的合规记录）
  4. 若已连接数据库，通过 Customer 表按客户编码补填客户名称
  5. 增加记录填列进入销售订单.xls 模板副本
  6. 生成文件保存到 output 目录

不修改/覆盖项目中的 销售订单.xls 模板文件与 发货单.xls 源文件。

核心类:
  SalesOrderService —— 功能2服务类

典型用法:
    service = SalesOrderService(config, db_connector=db)
    out_path, count, skip = service.generate("发货单.xls")
    # out_path: 生成的销售订单文件路径
    # count:    有效记录数
    # skip:     被舍弃的退货记录数
"""
import logging
import os
from datetime import datetime

from excel import ExcelReader, ExcelTemplateWriter
from config import load_config
from services.data_transform import (
    create_sales_order_records_with_count,
    SALES_ORDER_SKIP_RULES,
    DataTransformer,
)
from services.field_mapping import (
    CUSTOMER_TABLE,
    CUSTOMER_CODE_FIELD,
    CUSTOMER_NAME_FIELD,
    SALES_ORDER_CUSTOMER_NAME_COL,
)

# 获取本模块的日志器
logger = logging.getLogger("u8_tool.service.sales_order")


class SalesOrderService:
    """
    发货单 → 销售订单 模板生成服务

    职责:
      - 读取发货单.xls 并转换数据（自动舍弃退货记录）
      - 可选: 通过数据库补填客户名称
      - 将转换后的记录填列进入销售订单模板
      - 生成新的销售订单_填充.xls 文件
    """

    def __init__(self, config, db_connector=None):
        """
        初始化服务。

        参数:
            config:        程序配置对象
            db_connector:  可选，账套数据库连接器（用于查询客户名称等）
        """
        self.config = config
        self.db = db_connector  # 可选：账套数据库连接器（用于查询客户名称等）

    # ---------------------------------------------------------------
    # 主流程
    # ---------------------------------------------------------------
    def set_db_connector(self, db_connector):
        """
        设置数据库连接器。

        说明:
          供 GUI 连接成功后注入，用于查询客户名称。
        """
        self.db = db_connector

    def generate(self, delivery_file, output_path=None, filters=None, preset_values=None):
        """
        执行功能2完整流程（核心方法）。

        参数:
            delivery_file:  发货单.xls 路径（只读，不修改）
            output_path:    输出销售订单文件路径；None 则自动生成
                            （默认 output/销售订单_填充_时间戳.xls）
            filters:        筛选条件列表（当前界面暂未使用，预留）
            preset_values:  追加的固定值 {目标列名: 值}（可覆盖默认固定值）

        返回:
            (输出文件路径, 记录数, 跳过的记录数)
            （跳过的记录数 = 被舍弃的"退货标志=1"记录数）
        """
        logger.info("=== 功能2: 发货单 → 销售订单 开始 ===")

        # ---- 1. 解析源文件结构 ----
        # 读取源文件表头，确认文件可正常打开
        reader = ExcelReader(delivery_file)
        headers = reader.get_headers()
        logger.info("源文件表头列数: %d", len(headers))

        # ---- 2. 转换数据（含字段映射和固定值） ----
        # 自动过滤发货单"退货标志"为1的记录（仅取用退货标志=0的记录）
        # 返回: (目标记录列表, 被舍弃的退货记录数)
        records, skipped_by_return_flag = create_sales_order_records_with_count(delivery_file)
        logger.info("转换后记录数: %d（跳过退货标志=1的记录 %d 条）",
                    len(records), skipped_by_return_flag)

        # ---- 2.1 若已连接账套数据库，查询 Customer 表按客户编码补填客户名称 ----
        # 销售订单模板的 F列"客户名称"不在发货单中，
        # 需要根据客户编码从数据库 Customer 表查询后填列
        if self.db is not None:
            self._fill_customer_names_from_db(delivery_file, records)

        # ---- 3. 应用筛选条件（如有） ----
        if filters:
            from services.data_transform import DataTransformer
            records = DataTransformer().filter_records(records, filters)
            logger.info("筛选后记录数: %d", len(records))

        # ---- 4. 应用追加固定值（覆盖默认） ----
        if preset_values:
            for rec in records:
                for k, v in preset_values.items():
                    rec[k] = v

        # ---- 5. 生成输出文件 ----
        # 未指定输出路径时，自动生成到输出目录，文件名带时间戳防重名
        if not output_path:
            output_dir = self.config.output_dir
            os.makedirs(output_dir, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = os.path.join(output_dir, f"销售订单_填充_{ts}.xls")

        # 获取销售订单模板路径
        template_path = self._get_template_path()
        # 创建模板写入器（default_output_dir: 防覆盖保护时使用）
        writer = ExcelTemplateWriter(template_path, default_output_dir=self.config.output_dir)
        # 将记录写入模板副本，返回实际输出路径
        output_path = writer.write_records(records, output_path)

        logger.info("=== 功能2完成: 生成 %s（%d条，舍弃退货标志=1 %d条）===",
                    output_path, len(records), skipped_by_return_flag)
        return output_path, len(records), skipped_by_return_flag

    # ---------------------------------------------------------------
    # 客户名称查询（销售订单F列"客户名称"）
    # ---------------------------------------------------------------
    def _fill_customer_names_from_db(self, delivery_file, records):
        """
        读取发货单合规记录（退货标志=0）的"客户编码"，
        通过账套数据库 Customer 表（cCusCode ↔ cCusName）查询客户名称，
        填入每条目标记录的"客户名称"列。

        参数:
            delivery_file: 发货单.xls 路径（用于读取客户编码）
            records:       目标记录列表（将被修改，补充客户名称）

        说明:
          若数据库不可用或编码数量不匹配，则静默跳过（不阻塞主流程）。
        """
        if not records:
            return  # 目标记录为空则无事可做
        try:
            # 读取源发货单中"合规"（退货标志=0）的记录
            reader = ExcelReader(delivery_file)
            source_records = [
                rec for rec in reader.read_all_records()
                if DataTransformer._pass_skip_rules(rec, SALES_ORDER_SKIP_RULES)
            ]
        except Exception as e:
            logger.warning("读取发货单客户编码失败: %s", e)
            return

        # 与 records 一一对应的客户编码列表（顺序一致）
        customer_codes = [rec.get("客户编码") for rec in source_records]
        # 数量必须一致，否则无法一一对应
        if len(customer_codes) != len(records):
            logger.warning("客户编码数量(%d)与转换记录数(%d)不一致，跳过客户名称查询",
                           len(customer_codes), len(records))
            return

        # 去重收集需要查询的客户编码（避免重复查询同一编码）
        unique_codes = list(dict.fromkeys(
            str(c) for c in customer_codes if str(c).strip())
        )
        if not unique_codes:
            return  # 没有有效的客户编码，无需查询

        # 构造 WHERE cCusCode IN (...) 参数化查询
        # 注意: 使用 ? 参数占位符，防止 SQL 注入
        placeholders = ",".join("?" for _ in unique_codes)
        sql = (
            f"SELECT {CUSTOMER_CODE_FIELD}, {CUSTOMER_NAME_FIELD} "
            f"FROM {CUSTOMER_TABLE} "
            f"WHERE {CUSTOMER_CODE_FIELD} IN ({placeholders})"
        )
        try:
            rows = self.db.query(sql, unique_codes)
        except Exception as e:
            logger.warning("查询Customer表客户名称失败: %s", e)
            return

        # 编码(字符串化) → 客户名称 映射（编码去空格，避免因空格无法匹配）
        name_map = {}
        for row in rows:
            code = str(row[0]).strip() if row[0] is not None else ""
            name = row[1]
            if code and name is not None:
                name_map.setdefault(code, str(name).strip())

        # 逐条为记录填入客户名称
        filled = 0
        for rec, code in zip(records, customer_codes):
            name = name_map.get(str(code).strip() if code is not None else "")
            if name:
                rec[SALES_ORDER_CUSTOMER_NAME_COL] = name  # 填到 "客户名称" 列
                filled += 1
        logger.info("功能2: 已按Customer表填入客户名称 %d 条（客户数 %d）",
                    filled, len(name_map))

    # ---------------------------------------------------------------
    # 辅助
    # ---------------------------------------------------------------
    def _get_template_path(self):
        """
        获取销售订单模板文件路径。

        查找顺序:
          1. 项目根目录下的 销售订单.xls
          2. 项目根目录 config/ 目录下的 销售订单.xls

        异常:
            FileNotFoundError: 两处都找不到模板文件时抛出
        """
        cfg = self.config.excel_template
        # 从配置读取模板文件名（默认 "销售订单.xls"）
        template_name = cfg.get("sales_order", "销售订单.xls")
        # 项目根目录
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        path = os.path.join(base_dir, template_name)
        if not os.path.exists(path):
            path = os.path.join(base_dir, "config", template_name)
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到销售订单模板文件: {path}")
        return path