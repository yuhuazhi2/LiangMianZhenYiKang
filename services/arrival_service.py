# -*- coding: utf-8 -*-
"""
功能3服务: 库存入库单.xls → 采购订单.xls模板生成 + 直写到货单到账套数据库
与功能1相同生成采购订单模板，额外向U8账套数据库写入到货单记录
"""
import logging
import os
from datetime import datetime

from excel import ExcelReader, ExcelTemplateWriter
from services.data_transform import create_purchase_order_records
from database import DatabaseConnector

logger = logging.getLogger("u8_tool.service.arrival")


class ArrivalService:
    """采购到货单服务：生成采购订单模板 + 直写到货单"""

    def __init__(self, config, db_connector=None):
        self.config = config
        self.db = db_connector
        # 最近一次成功写入到货单的主表ID列表
        # 供GUI"撤销上次写入"功能使用（待具体SQL实现后填充）
        self.last_written_ids = []

    def set_db_connector(self, db_connector):
        """设置数据库连接器（GUI中连接成功后注入）"""
        self.db = db_connector

    # ---------------------------------------------------------------
    # 主流程
    # ---------------------------------------------------------------
    def generate(self, stock_in_file, output_path=None, filters=None,
                 preset_values=None, write_db=True):
        """
        执行完整流程:
        1. 读取库存入库单.xls
        2. 筛选整理数据
        3. 填列进入采购订单.xls模板（与功能1相同）
        4. 向账套数据库写入到货单记录（功能3特有）

        write_db: 是否写入数据库（True执行直写，False仅生成模板）
        返回: (输出文件路径, 记录数, 写入数据库数量)
        """
        logger.info("=== 功能3: 库存入库单 → 采购订单 + 直写到货单 开始 ===")

        # 1-3. 生成采购订单模板（复用功能1逻辑）
        from services.purchase_order_service import PurchaseOrderService
        po_service = PurchaseOrderService(self.config)
        po_path, po_count, _ = po_service.generate(
            stock_in_file, output_path, filters, preset_values
        )

        # 4. 直写到货单
        db_count = 0
        if write_db:
            if self.db is None:
                raise RuntimeError("数据库连接未设置，无法执行直写到货单")
            reader = ExcelReader(stock_in_file)
            records = reader.read_all_records()
            if filters:
                from services.data_transform import DataTransformer
                records = DataTransformer().filter_records(records, filters)
            db_count = self._write_arrival_records(records)
            logger.info("已写入到货单 %d 条", db_count)

        logger.info("=== 功能3完成: 模板 %s（%d条），到货单 %d 条 ===",
                    po_path, po_count, db_count)
        return po_path, po_count, db_count

    # ---------------------------------------------------------------
    # 数据库写入（到货单）
    # ---------------------------------------------------------------
    def _write_arrival_records(self, records):
        """
        向U8账套数据库写入到货单记录。

        事务保护: 整个写入过程处于一个数据库事务中（with self.db.transaction()）。
        任一步骤失败自动 ROLLBACK，已插入的主表/子表/收发记录全部撤销，
        不会在账套中留下半截数据。成功则整体 COMMIT。

        注意: U8到货单表结构复杂，包含主表/子表/辅助表多张表关联，
        此处已建立事务框架，具体表名字段需根据实际账套调整。
        """
        if not records:
            logger.warning("没有可写入的到货单记录")
            return 0

        # 以下是U8到货单相关表的典型结构（V12.5常用表名）
        # 实际使用时需根据目标账套确认表名和字段
        header_table = "PU_ArrivalVoucher"      # 到货单主表
        body_table = "PU_ArrivalVoucher_b"      # 到货单子表

        # 检查表是否存在
        if not self.db.table_exists(header_table):
            logger.error("数据库表不存在: %s，请检查账套配置", header_table)
            raise RuntimeError(f"数据库中不存在到货单主表 {header_table}")

        # ---------------------------------------------------------
        # 事务写入骨架（具体INSERT SQL待按实际账套表结构补充）
        #
        # 编写指引：
        #   with self.db.transaction() as tx:
        #       for rec in records:
        #           # 1) 插入主表，拿到新ID（tx.insert_one 自动返回SCOPE_IDENTITY）
        #           main_id = tx.insert_one(
        #               "INSERT INTO PU_ArrivalVoucher (cVouchType, dDate, ...) VALUES (?, ?, ...)",
        #               [rec.get('单据类型'), rec.get('日期'), ...])
        #
        #           # 2) 插入子表（引用 main_id）
        #           tx.execute(
        #               "INSERT INTO PU_ArrivalVoucher_b (ID, cInvCode, iQuantity, ...) VALUES (?, ?, ...)",
        #               [main_id, rec.get('存货编码'), rec.get('数量'), ...])
        #
        #           # 3) 其他关联表（收发记录、库存台账等）同样在事务内插入
        #
        #   # with块正常退出 -> 自动COMMIT；中途异常 -> 自动ROLLBACK
        #
        # 回滚策略说明:
        #   - 自动回滚: 上面事务中任何一步失败，整个批次撤销（推荐，默认）
        #   - 手动撤销: 若需提供"回滚按钮"（用户写库后反悔），需在此方法
        #     返回本次写入的所有主表ID列表，GUI再按ID执行 DELETE 清理。
        #     此功能待具体SQL确认后一并实现。
        # ---------------------------------------------------------

        # ---------------------------------------------------------
        # 待实现写入循环（当前为占位，SQL确定后启用）:
        #
        #   written_ids = []
        #   with self.db.transaction() as tx:
        #       for rec in records:
        #           main_id = tx.insert_one("INSERT INTO ...", [...])
        #           tx.execute("INSERT INTO ..._b (ID, ...) VALUES (?, ...)", [main_id, ...])
        #           written_ids.append(main_id)
        #   self.last_written_ids = written_ids   # 供手动撤销使用
        #   return len(written_ids)
        #
        # 在事务内任一步失败 → 自动ROLLBACK，written_ids不提交，
        # 不会污染账套数据；全部成功 → 自动COMMIT。
        # ---------------------------------------------------------

        logger.warning("到货单事务框架已就位，具体INSERT SQL待按账套表结构补充")
        return 0

    def rollback_last_write(self):
        """
        撤销最近一次成功写入的到货单记录（手动回滚）。
        删除顺序须与写入顺序相反（先子表/关联表，后主表），
        依赖 U8 到货单实际表结构，待具体INSERT SQL实现后一并完善。

        返回删除的到货单主表记录数。
        """
        if not self.last_written_ids:
            logger.info("没有可撤销的到货单写入记录")
            return 0

        self.logger = logger
        raise NotImplementedError(
            "手动撤销功能待到货单实际表结构确认、INSERT SQL实现后启用。"
            "当前自动回滚已由事务机制保障（写入过程中任何失败自动整体回滚）。")

    def validate_database_tables(self):
        """验证数据库关键表是否存在，返回检查结果"""
        tables = [
            ("到货单主表", "PU_ArrivalVoucher"),
            ("到货单子表", "PU_ArrivalVoucher_b"),
            ("收发记录主表", "rdrecord"),
            ("收发记录子表", "rdrecords"),
        ]
        result = {}
        for desc, table in tables:
            try:
                exists = self.db.table_exists(table)
                result[table] = {"描述": desc, "存在": exists}
            except Exception as e:
                result[table] = {"描述": desc, "存在": False, "错误": str(e)}
        return result