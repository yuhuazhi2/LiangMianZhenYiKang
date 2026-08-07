# -*- coding: utf-8 -*-
"""
功能1服务: 库存入库单.xls → 采购订单.xls 模板生成
读取现有用友导出的库存入库单记录，筛选整理后填列进入采购订单模板，
供后续通过用友导入工具导入账套（不直接写库）
"""
import logging
import os
from datetime import datetime

from excel import ExcelReader, ExcelTemplateWriter
from config import load_config
from services.data_transform import create_purchase_order_records_with_count

logger = logging.getLogger("u8_tool.service.purchase_order")


class PurchaseOrderService:
    """库存入库单 → 采购订单 模板生成服务"""

    def __init__(self, config):
        self.config = config

    # ---------------------------------------------------------------
    # 主流程
    # ---------------------------------------------------------------
    def generate(self, stock_in_file, output_path=None, filters=None, preset_values=None):
        """
        执行完整流程:
        1. 读取库存入库单.xls
        2. 按条件筛选记录
        3. 字段映射转换
        4. 填列进入采购订单.xls模板

        stock_in_file: 库存入库单.xls路径
        output_path: 输出采购订单模板路径（None则自动生成）
        filters: 筛选条件列表 [{'field':'单据类型','operator':'eq','value':'普通采购'}, ...]
        preset_values: 追加的固定值 {目标列名: 值}
        返回: (输出文件路径, 记录数, 跳过的记录数)
        """
        logger.info("=== 功能1: 库存入库单 → 采购订单 开始 ===")

        # 1. 解析源文件结构
        reader = ExcelReader(stock_in_file)
        headers = reader.get_headers()
        logger.info("源文件表头列数: %d", len(headers))

        # 2. 转换数据（含字段映射和固定值；T列"数量"不为正数的不合规记录自动跳过）
        records, invalid_count = create_purchase_order_records_with_count(stock_in_file)
        logger.info("转换后记录数: %d（跳过数量不为正数的不合规记录 %d 条）",
                    len(records), invalid_count)

        # 3. 应用筛选条件（如有）
        if filters:
            from services.data_transform import DataTransformer
            records = DataTransformer().filter_records(records, filters)
            logger.info("筛选后记录数: %d", len(records))

        # 4. 应用追加固定值（覆盖默认）
        if preset_values:
            for rec in records:
                for k, v in preset_values.items():
                    rec[k] = v

        # 5. 生成输出文件
        if not output_path:
            output_dir = self.config.output_dir
            os.makedirs(output_dir, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = os.path.join(output_dir, f"采购订单_填充_{ts}.xls")

        template_path = self._get_template_path()
        writer = ExcelTemplateWriter(template_path, default_output_dir=self.config.output_dir)
        output_path = writer.write_records(records, output_path)

        logger.info("=== 功能1完成: 生成 %s（%d条，跳过不合规 %d 条）===",
                    output_path, len(records), invalid_count)
        return output_path, len(records), invalid_count

    # ---------------------------------------------------------------
    # 辅助
    # ---------------------------------------------------------------
    def _get_template_path(self):
        """获取采购订单模板路径（项目根目录）"""
        cfg = self.config.excel_template
        template_name = cfg.get("purchase_order", "采购订单.xls")
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        # 优先查项目根目录，其次config目录
        path = os.path.join(base_dir, template_name)
        if not os.path.exists(path):
            path = os.path.join(base_dir, "config", template_name)
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到采购订单模板文件: {path}")
        return path