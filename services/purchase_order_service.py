# -*- coding: utf-8 -*-
"""
功能1服务模块: 库存入库单.xls → 采购订单.xls 模板生成
========================================================

本模块实现功能1的完整业务流程:

  1. 读取现有用友导出的库存入库单记录
  2. 筛选整理数据（自动跳过"数量<=0"的不合规记录）
  3. 字段映射转换（见 services/field_mapping.py 的映射规则）
  4. 填列进入采购订单.xls 模板，生成新的采购订单_填充.xls

生成的文件供后续通过用友导入工具手工导入账套（不直接写库）。

核心类:
  PurchaseOrderService —— 功能1服务类

典型用法:
    service = PurchaseOrderService(config)
    out_path, count, skip = service.generate("库存入库单.xls")
    # out_path: 生成的采购订单模板文件路径
    # count:    有效记录数
    # skip:     被跳过的（数量<=0）记录数
"""
import logging
import os
from datetime import datetime

from excel import ExcelReader, ExcelTemplateWriter
from config import load_config
from services.data_transform import create_purchase_order_records_with_count

# 获取本模块的日志器
logger = logging.getLogger("u8_tool.service.purchase_order")


class PurchaseOrderService:
    """
    库存入库单 → 采购订单 模板生成服务

    职责:
      - 读取库存入库单.xls 并转换数据
      - 将转换后的记录填列进入采购订单模板
      - 生成新的采购订单_填充.xls 文件
    """

    def __init__(self, config):
        """
        初始化服务。

        参数:
            config: 程序配置对象（用于获取输出目录、模板文件名等）
        """
        self.config = config

    # ---------------------------------------------------------------
    # 主流程
    # ---------------------------------------------------------------
    def generate(self, stock_in_file, output_path=None, filters=None, preset_values=None):
        """
        执行功能1完整流程（核心方法）。

        参数:
            stock_in_file:  库存入库单.xls 路径
            output_path:    输出采购订单模板路径；None 则自动生成
                            （默认 output/采购订单_填充_时间戳.xls）
            filters:        筛选条件列表
                            [{'field':'单据类型','operator':'eq','value':'普通采购'}, ...]
                            （当前界面暂未使用，预留扩展）
            preset_values:  追加的固定值 {目标列名: 值}（可覆盖默认固定值）

        返回:
            (输出文件路径, 记录数, 跳过的记录数)

        说明:
            跳过的记录 = 源文件中"数量<=0"的不合规记录数。
        """
        logger.info("=== 功能1: 库存入库单 → 采购订单 开始 ===")

        # ---- 1. 解析源文件结构 ----
        # 读取源文件表头，确认文件可正常打开（失败会在 ExcelReader 中抛异常）
        reader = ExcelReader(stock_in_file)
        headers = reader.get_headers()
        logger.info("源文件表头列数: %d", len(headers))

        # ---- 2. 转换数据（含字段映射和固定值） ----
        # 自动跳过"数量不为正数(<=0)"的不合规记录
        # 返回: (目标记录列表, 被跳过的不合规记录数)
        records, invalid_count = create_purchase_order_records_with_count(stock_in_file)
        logger.info("转换后记录数: %d（跳过数量不为正数的不合规记录 %d 条）",
                    len(records), invalid_count)

        # ---- 3. 应用筛选条件（如有） ----
        # 当前界面未提供筛选界面，此功能为将来扩展预留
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
        # 未指定输出路径时，自动生成到输出目录，
        # 文件名带时间戳防重名: 采购订单_填充_YYYYMMDD_HHMMSS.xls
        if not output_path:
            output_dir = self.config.output_dir
            os.makedirs(output_dir, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = os.path.join(output_dir, f"采购订单_填充_{ts}.xls")

        # 获取采购订单模板路径
        template_path = self._get_template_path()
        # 创建模板写入器（default_output_dir: 防覆盖保护时使用）
        writer = ExcelTemplateWriter(template_path, default_output_dir=self.config.output_dir)
        # 将记录写入模板副本，返回实际输出路径
        output_path = writer.write_records(records, output_path)

        logger.info("=== 功能1完成: 生成 %s（%d条，跳过不合规 %d 条）===",
                    output_path, len(records), invalid_count)
        return output_path, len(records), invalid_count

    # ---------------------------------------------------------------
    # 辅助
    # ---------------------------------------------------------------
    def _get_template_path(self):
        """
        获取采购订单模板文件路径。

        查找顺序:
          1. 项目根目录下的 采购订单.xls
          2. 项目根目录 config/ 目录下的 采购订单.xls

        异常:
            FileNotFoundError: 两处都找不到模板文件时抛出
        """
        cfg = self.config.excel_template
        # 从配置读取模板文件名（默认 "采购订单.xls"）
        template_name = cfg.get("purchase_order", "采购订单.xls")
        # 项目根目录
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        # 优先查项目根目录，其次查 config/ 目录
        path = os.path.join(base_dir, template_name)
        if not os.path.exists(path):
            path = os.path.join(base_dir, "config", template_name)
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到采购订单模板文件: {path}")
        return path