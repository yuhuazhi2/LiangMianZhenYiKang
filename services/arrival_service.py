# -*- coding: utf-8 -*-
"""
功能3服务模块: 采购订单_填充.xls → 到货单直写库
================================================

本模块实现功能3的完整业务流程:
  数据源取功能1生成的"采购订单_填充.xls"文件，
  读取整理后向 U8 账套数据库写入到货单记录。

写库范围（基于数据库跟踪记录分析后取舍）:
  - 必须: 到货单主表 PU_ArrivalVouch + 子表 PU_ArrivalVouchs
  - 必须: 单据号流水 VoucherHistory（cNumber 读取+1回写，保证 ccode 唯一）
  - 可选: UFSystem..UA_Identity ID分配（读取 iFatherId/iChildId 防止与U8手工建档冲突）
  - 省略: 采购订单回写(PO_PODetails)、库存可用量(SCM_*/CurrentStock)、收发记录(rdrecord)
          ——跟踪证实"保存到货单"阶段本身不写收发记录/库存，且不影响前台列表呈现

事务保护（重要）:
  写入全程在数据库事务中执行，任何一步失败自动整体回滚，
  不留下半截数据；全部成功才整体提交（COMMIT）。

核心类:
  ArrivalService —— 到货单服务类

典型用法:
    service = ArrivalService(config, db_connector=db)
    src_path, count, db_count = service.generate("采购订单_填充.xls", write_db=True)
    # src_path:  数据源文件路径
    # count:     源文件记录数
    # db_count:  写入到货单的记录数
"""
import logging
from datetime import datetime

from excel import ExcelReader

# 获取本模块的日志器
logger = logging.getLogger("u8_tool.service.arrival")

# ============================================================
# 配置常量（依据跟踪记录实测）
# ============================================================
ARRIVAL_HEADER_TABLE = "PU_ArrivalVouch"        # 到货单主表（注意不是 PU_ArrivalVoucher）
ARRIVAL_BODY_TABLE = "PU_ArrivalVouchs"         # 到货单子表（注意不是 PU_ArrivalVoucher_b）
VOUCHER_HISTORY_TABLE = "VoucherHistory"        # 单据号流水表
FOREIGN_CURRENCY_TABLE = "foreigncurrency"      # 币种表（cexch_name 外键约束来源）
CARDNUMBER_ARRIVAL = "26"                       # 到货单 CardNumber（实测值）
DEFAULT_IVTID = 8169                            # 兜底单据类型ID（实测：从账套已有到货单取，查不到用此值）
DEFAULT_CURRENCY = "人民币"                     # 兜底币种（实测）
CCODE_WIDTH = 10                                # 单据号补零位数（实测10位）
DEFAULT_MIN_ID = 1000000003                     # id 兜底下限（实测起始大数）

# 主表写入列（依据实测 INSERT 中"有值字段"，顺序与跟踪一致）
# 说明: 顺序必须与 _build_header_params 返回的参数列表一一对应
HEADER_COLUMNS = [
    "ivtid", "id", "ccode", "ddate", "cvencode", "cdepcode",
    "cexch_name", "iexchrate", "itaxrate", "cbustype", "cmaker",
    "bnegative", "idiscounttaxtype", "ibilltype", "cpocode",
    "carrivalplace", "iswfcontrolled", "iflowid",
]

# 子表写入列（依据实测 INSERT 中"有值字段"，顺序与跟踪一致）
# 说明: 顺序必须与 _build_body_params 返回的参数列表一一对应
BODY_COLUMNS = [
    "autoid", "id", "cinvcode", "iquantity",
    "ioricost", "ioritaxcost", "iorimoney", "ioritaxprice", "iorisum",
    "icost", "imoney", "itaxprice", "isum",
    "itaxrate", "iposid", "frealquantity", "fvalidquantity",
    "fvalidnum", "frealnum", "btaxcost", "ivouchrowno",
    "cordercode", "bgift",
]


class ArrivalService:
    """
    采购到货单服务

    职责:
      - 读取采购订单_填充.xls 数据
      - 向 U8 账套数据库直写到货单（主表+子表+单据号流水）
      - 提供撤销（回滚）最近一次写入的功能
      - 提供数据库关键表验证功能
    """

    def __init__(self, config, db_connector=None):
        """
        初始化服务。

        参数:
            config:       程序配置对象
            db_connector: 数据库连接器（写入到货单时必须提供）
        """
        self.config = config
        self.db = db_connector
        # 最近一次成功写入到货单的主表ID列表（供GUI"撤销上次写入"使用）
        self.last_written_ids = []

    def set_db_connector(self, db_connector):
        """
        设置数据库连接器（GUI中连接成功后注入）。
        """
        self.db = db_connector

    # ---------------------------------------------------------------
    # 主流程
    # ---------------------------------------------------------------
    def generate(self, purchase_order_file, output_path=None, filters=None,
                 preset_values=None, write_db=True):
        """
        执行功能3完整流程（核心方法）。

        参数:
            purchase_order_file: 采购订单_填充.xls 路径（功能1生成的）
            output_path:         保留参数（当前不生成新的模板输出，预留）
            filters:             筛选条件列表（预留）
            preset_values:       追加的固定值 {目标列名: 值}（预留）
            write_db:            是否写入数据库（True 执行直写；False 仅读取统计）

        返回:
            (源文件路径, 记录数, 写入数据库数量)
        """
        logger.info("=== 功能3: 采购订单_填充 → 到货单直写库 开始 ===")

        # ---- 1. 读取数据源（功能1生成的采购订单_填充.xls） ----
        reader = ExcelReader(purchase_order_file)
        records = reader.read_all_records()  # 全部记录（含表头以外的所有数据行）
        logger.info("采购订单_填充.xls 共 %d 条记录", len(records))
        if not records:
            logger.warning("采购订单_填充.xls 中没有可处理的记录")
            return purchase_order_file, 0, 0

        # ---- 2. 筛选整理数据（预留功能） ----
        if filters:
            from services.data_transform import DataTransformer
            records = DataTransformer().filter_records(records, filters)
        source_path = purchase_order_file

        # ---- 3. 直写到货单 ----
        db_count = 0
        if write_db:
            if self.db is None:
                raise RuntimeError("数据库连接未设置，无法执行直写到货单")
            db_count = self._write_arrival_records(records)
            logger.info("已写入到货单 %d 条", db_count)

        logger.info("=== 功能3完成: 源 %s（%d条），到货单 %d 条 ===",
                    source_path, len(records), db_count)
        return source_path, len(records), db_count

    # ---------------------------------------------------------------
    # 数据库写入（到货单主表+子表 + 单据号流水）
    # ---------------------------------------------------------------
    def _write_arrival_records(self, records):
        """
        向U8账套数据库写入到货单记录（核心写库逻辑）。

        事务保护:
          with self.db.transaction() 包裹，任一步失败自动 ROLLBACK，
          不留下半截数据；成功整体 COMMIT。

        写入步骤:
          0. 校验关键表存在
          1. 取 ivtid（单据类型ID，从已有到货单读取，兜底8169）
          2. 取下一条 id / autoid（MAX+1，主/子保持一致）
          3. 读 VoucherHistory 当前单据号流水
          4. 事务内: 逐条 INSERT 主表 → INSERT 子表 → 回写单据号流水

        参数:
            records: 待写入的记录列表（来自采购订单_填充.xls）

        返回:
            写入成功的到货单记录数
        """
        if not records:
            logger.warning("没有可写入的到货单记录")
            return 0

        # ---- 0. 校验表存在 ----
        # 写库前先确认三张关键表都存在，避免运行到中途才发现表不存在
        for table, desc in [(ARRIVAL_HEADER_TABLE, "到货单主表"),
                            (ARRIVAL_BODY_TABLE, "到货单子表"),
                            (VOUCHER_HISTORY_TABLE, "单据号流水表")]:
            if not self.db.table_exists(table):
                logger.error("数据库表不存在: %s", table)
                raise RuntimeError(f"数据库中不存在{desc} {table}")

        # ---- 1. 获取 ivtid（单据类型ID） ----
        ivtid = self._get_ivtid()

        # ---- 2. 获取下一条 id / autoid ----
        next_id = self._get_next_id(ARRIVAL_HEADER_TABLE, "id")
        next_autoid = self._get_next_id(ARRIVAL_BODY_TABLE, "autoid")
        # U8中子表 autoid 通常不小于主表 id，取较大值保证两者一致递增
        if next_autoid < next_id:
            next_autoid = next_id

        # ---- 3. 读取当前单据号流水 ----
        curr_cnumber = self._get_current_number()

        written_ids = []  # 记录本次写入的主表ID（供撤销功能使用）

        # ---- 4. 开启事务，逐条写入 ----
        with self.db.transaction() as tx:
            for rec in records:
                # 3.1 单据号（流水+1，格式化补零）
                # 例如 cnumber=123 → +1=124 → 补零为 "0000000124"
                curr_cnumber += 1
                ccode = str(curr_cnumber).zfill(CCODE_WIDTH)

                # 3.2 插入主表（一张到货单主表记录）
                header_sql = (
                    f"INSERT INTO {ARRIVAL_HEADER_TABLE} "
                    f"({','.join(HEADER_COLUMNS)}) VALUES "
                    f"({','.join(['?'] * len(HEADER_COLUMNS))})"
                )
                tx.execute(header_sql, self._build_header_params(
                    rec, ivtid, next_id, ccode))

                # 3.3 插入子表（一个Excel记录 → 一条到货单明细）
                body_sql = (
                    f"INSERT INTO {ARRIVAL_BODY_TABLE} "
                    f"({','.join(BODY_COLUMNS)}) VALUES "
                    f"({','.join(['?'] * len(BODY_COLUMNS))})"
                )
                tx.execute(body_sql, self._build_body_params(
                    rec, next_autoid, next_id, ccode, tx))

                # 记录写入的主表ID，并递增
                written_ids.append(next_id)
                next_id += 1
                next_autoid += 1

            # 3.4 回写单据号流水（保证下次生成的ccode不重复）
            self._update_number(tx, curr_cnumber)

        # 保存本次写入的主表ID列表（供GUI"撤销上次写入"使用）
        self.last_written_ids = written_ids
        logger.info("到货单写入完成: %d 条（主表id: %s）",
                    len(written_ids), written_ids)
        return len(written_ids)

    # ---------------------------------------------------------------
    # 参数构造
    # ---------------------------------------------------------------
    def _build_header_params(self, rec, ivtid, new_id, ccode):
        """
        构造主表 INSERT 参数（顺序必须与 HEADER_COLUMNS 一致）。

        参数:
            rec:    单条记录字典（来自采购订单_填充.xls）
            ivtid:  单据类型ID
            new_id: 新主表自增ID
            ccode:  单据号（已补零）

        返回:
            按 HEADER_COLUMNS 顺序排列的参数列表
        """
        # 单据日期: 优先取"订单日期"，缺失则取"计划到货日期"
        ddate = self._to_date_str(rec.get("订单日期") or rec.get("计划到货日期"))
        return [
            ivtid,                                        # ivtid 单据类型ID
            new_id,                                       # id 主键
            ccode,                                        # ccode 单据号
            ddate,                                        # ddate 单据日期
            self._to_str(rec.get("供应商编号")),           # cvencode 供应商
            self._to_str(rec.get("部门编码")),             # cdepcode 部门
            self._normalize_currency(rec.get("币种")),     # cexch_name 币种（校验外键合法性）
            self._to_float(rec.get("汇率")) or 1,          # iexchrate 汇率（缺失默认1）
            self._to_float(rec.get("表头税率")),           # itaxrate 表头税率
            self._to_str(rec.get("业务类型")),             # cbustype 业务类型
            self._to_str(rec.get("制单人")),               # cmaker 制单人
            0,                                            # bnegative 是否红字（0=正常）
            self._to_int(rec.get("扣税类别")) or 0,        # idiscounttaxtype 扣税类别
            0,                                            # ibilltype 单据类型
            self._to_str(rec.get("订单编号")),             # cpocode 来源采购订单号
            self._to_str(rec.get("到货地址")),             # carrivalplace 到货地址
            0,                                            # iswfcontrolled 是否工作流控制
            0,                                            # iflowid 流程ID
        ]

    def _build_body_params(self, rec, new_autoid, new_id, ccode, tx=None):
        """
        构造子表 INSERT 参数（顺序必须与 BODY_COLUMNS 一致）。

        参数:
            rec:        单条记录字典
            new_autoid: 新子表自增ID
            new_id:     关联的主表ID
            ccode:      单据号
            tx:         事务对象（用于查询来源采购订单子表ID）

        返回:
            按 BODY_COLUMNS 顺序排列的参数列表
        """
        quantity = self._to_float(rec.get("主计量数量"))
        # 原币相关金额
        ioricost = self._to_float(rec.get("原币单价"))          # 原币无税单价
        ioritaxcost = self._to_float(rec.get("原币含税单价"))    # 原币含税单价
        iorimoney = self._to_float(rec.get("原币金额"))          # 原币无税金额
        ioritaxprice = self._to_float(rec.get("原币税额"))       # 原币税额
        iorisum = self._to_float(rec.get("原币价税合计"))        # 原币价税合计
        # 本币相关金额（缺失时回退到原币金额）
        icost = self._to_float(rec.get("本币单价")) or ioricost
        imoney = self._to_float(rec.get("本币金额")) or iorimoney
        itaxprice = self._to_float(rec.get("本币税额")) or ioritaxprice
        isum = self._to_float(rec.get("本币价税合计")) or iorisum
        itaxrate = self._to_float(rec.get("税率"))
        # 来源采购订单子表ID（根据订单编号在 PO_PODetails 中查询）
        iposid = self._get_posid(rec, tx)

        return [
            new_autoid,                               # autoid 子表主键
            new_id,                                   # id 关联主表
            self._to_str(rec.get("存货编码")),         # cinvcode 存货编码
            quantity,                                 # iquantity 数量
            ioricost,                                 # ioricost 原币无税单价
            ioritaxcost,                              # ioritaxcost 原币含税单价
            iorimoney,                                # iorimoney 原币无税金额
            ioritaxprice,                             # ioritaxprice 原币税额
            iorisum,                                  # iorisum 原币价税合计
            icost,                                    # icost 本币无税单价
            imoney,                                   # imoney 本币无税金额
            itaxprice,                                # itaxprice 本币税额
            isum,                                     # isum 本币价税合计
            itaxrate,                                 # itaxrate 税率
            iposid,                                   # iposid 来源采购订单子表ID
            quantity,                                 # frealquantity 实收数量
            quantity,                                 # fvalidquantity 合格数量
            0,                                        # fvalidnum 合格件数
            0,                                        # frealnum 实收件数
            0,                                        # btaxcost 是否含税成本
            1,                                        # ivouchrowno 行号（每条记录为1行）
            self._to_str(rec.get("订单编号")),         # cordercode 来源采购订单号
            0,                                        # bgift 是否赠品
        ]

    # ---------------------------------------------------------------
    # 辅助查询方法
    # ---------------------------------------------------------------
    def _get_ivtid(self):
        """
        获取到货单单据类型ID（ivtid）。

        策略: 从账套已有到货单记录中取实际使用的值；
              查不到（空表/异常）时使用默认值 DEFAULT_IVTID(8169)。
        """
        try:
            rows = self.db.query(
                f"SELECT TOP 1 ivtid FROM {ARRIVAL_HEADER_TABLE} "
                "WHERE ivtid IS NOT NULL ORDER BY id DESC")
            if rows and rows[0][0] is not None:
                return int(rows[0][0])
        except Exception as e:
            logger.warning("读取PU_ArrivalVouch.ivtid失败，使用默认值: %s", e)
        return DEFAULT_IVTID

    def _get_next_id(self, table, col):
        """
        获取下一条记录ID（当前最大值+1）。

        参数:
            table: 表名
            col:   自增列名

        返回:
            下一条记录的ID

        说明:
          空表（MAX=0）时返回 DEFAULT_MIN_ID+1，
          避免生成过小 ID 与 U8 前台建档记录冲突。
        """
        try:
            rows = self.db.query(f"SELECT ISNULL(MAX({col}), 0) FROM {table}")
            if rows and rows[0][0] is not None:
                cur_max = int(rows[0][0])
                if cur_max > 0:
                    return cur_max + 1      # 正常递增
                return DEFAULT_MIN_ID + 1   # 空表用兜底大数起始
        except Exception as e:
            logger.warning("读取 %s.%s 最大值失败: %s", table, col, e)
        return DEFAULT_MIN_ID

    def _get_current_number(self):
        """
        读取 VoucherHistory 当前单据号流水。

        查询条件: CardNumber=26（到货单），且 cContent IS NULL（该分类的汇总流水）。
        """
        try:
            rows = self.db.query(
                f"SELECT TOP 1 cNumber FROM {VOUCHER_HISTORY_TABLE} "
                "WHERE CardNumber = ? AND cContent IS NULL",
                [CARDNUMBER_ARRIVAL])
            if rows and rows[0][0] is not None:
                return int(rows[0][0])
        except Exception as e:
            logger.warning("读取VoucherHistory.cNumber失败: %s", e)
        return 0  # 查不到从0开始

    def _update_number(self, tx, new_number):
        """
        回写 VoucherHistory 单据号流水（事务内执行）。

        参数:
            tx:         事务对象
            new_number: 新的单据号流水值
        """
        try:
            tx.execute(
                f"UPDATE {VOUCHER_HISTORY_TABLE} SET cNumber = ? "
                "WHERE CardNumber = ? AND cContent IS NULL",
                [str(new_number), CARDNUMBER_ARRIVAL])
        except Exception as e:
            logger.warning("回写VoucherHistory.cNumber失败: %s", e)

    def _normalize_currency(self, currency):
        """
        校验并规范化币种名（cexch_name 外键约束 foreigncurrency 表）。

        重要说明:
          SQL Server 外键做的是逐字节匹配，而 foreigncurrency.cexch_name
          可能存在不可见字符（如尾随空格），Excel 中的 '人民币' 直接写入会
          触发外键冲突。因此本方法必须返回 foreigncurrency 表中的原始值，
          而不是 Excel 值。

        参数:
            currency: Excel 记录中的币种值（如 "人民币"）

        返回:
            数据库中合法的币种原始值
        """
        # 首次调用时，读取 foreigncurrency 表的所有合法币种
        # 缓存为 {去空格名称: 数据库原始值} 映射
        raw_map = getattr(self, "_valid_currencies_raw", None)
        if raw_map is None:
            raw_map = {}
            try:
                rows = self.db.query(
                    f"SELECT cExch_Name FROM {FOREIGN_CURRENCY_TABLE}")
                for r in rows:
                    if r[0] is not None:
                        raw = str(r[0])
                        raw_map.setdefault(raw.strip(), raw)  # 同名去空格只保留第一个
                logger.info("foreigncurrency 有效币种: %s",
                            {k: repr(v) for k, v in raw_map.items()})
            except Exception as e:
                logger.warning("读取foreigncurrency失败: %s", e)
            self._valid_currencies_raw = raw_map  # 缓存，避免重复查询

        # 交易所币种（strip 后比较）
        value = self._to_str(currency)

        if not raw_map:
            # 表读取失败/为空 → 按原始值写入（由数据库决定是否报错）
            return value or DEFAULT_CURRENCY

        # 为空 → 直接取第一条合法币种的原始值
        if not value:
            raw = self._get_default_currency()
            return raw_map.get(raw, next(iter(raw_map.values())))

        # Excel值strip后与合法币种键匹配 → 返回数据库原始值（保证外键逐字节一致）
        if value in raw_map:
            return raw_map[value]

        # 不合法 → 回退账套默认币种的原始值
        logger.warning("币种 %r 不在foreigncurrency表(合法集合: %s)，回退默认币种",
                       value, set(raw_map.keys()))
        raw = self._get_default_currency()
        return raw_map.get(raw, next(iter(raw_map.values())))

    def _get_default_currency(self):
        """
        获取账套默认币种。

        策略: 取已有到货单的币种；查不到用兜底值 DEFAULT_CURRENCY。
        """
        try:
            rows = self.db.query(
                f"SELECT TOP 1 cexch_name FROM {ARRIVAL_HEADER_TABLE} "
                "WHERE cexch_name IS NOT NULL ORDER BY id DESC")
            if rows and rows[0][0] is not None:
                return str(rows[0][0]).strip()
        except Exception as e:
            logger.warning("读取PU_ArrivalVouch.cexch_name失败: %s", e)
        return DEFAULT_CURRENCY

    def _get_posid(self, rec, tx=None):
        """
        获取来源采购订单子表ID（iposid）。

        策略: 优先按订单编号查询 PO_PODetails.id；
              查不到返回 None（不影响插入，iposid 允许为空）。

        参数:
            rec: 单条记录字典
            tx:  事务对象（可空；非空时在事务内查询）

        返回:
            采购订单子表ID（int）；查不到返回 None
        """
        order_code = self._to_str(rec.get("订单编号"))
        if not order_code:
            return None
        try:
            if tx is not None:
                # 事务内查询（与写库共用同一连接会话）
                rows = tx.query(
                    "SELECT TOP 1 ID FROM PO_PODetails WHERE csocode = ?",
                    [order_code])
            else:
                rows = self.db.query(
                    "SELECT TOP 1 ID FROM PO_PODetails WHERE csocode = ?",
                    [order_code])
            if rows:
                return int(rows[0][0])
        except Exception as e:
            logger.warning("查询PO_PODetails.ID失败(订单号 %s): %s", order_code, e)
        return None

    # ---------------------------------------------------------------
    # 类型转换工具
    # ---------------------------------------------------------------
    @staticmethod
    def _to_str(value):
        """转字符串；None/空/纯空白返回 None（数据库 NULL 更安全）"""
        if value is None:
            return None
        s = str(value).strip()
        return s if s else None

    @staticmethod
    def _to_float(value):
        """转浮点数；转换失败返回 None"""
        if value is None:
            return None
        try:
            return float(value)
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _to_int(value):
        """转整数；转换失败返回 None"""
        if value is None:
            return None
        try:
            return int(float(value))
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _to_date_str(value):
        """
        转换为 'YYYY-MM-DD' 字符串。

        支持输入: datetime/date 对象、字符串（取前10位 YYYY-MM-DD）。
        """
        if value is None:
            return None
        if isinstance(value, datetime):
            return value.strftime("%Y-%m-%d")
        if hasattr(value, "strftime"):
            return value.strftime("%Y-%m-%d")
        s = str(value).strip()
        return s[:10] if s else None

    # ---------------------------------------------------------------
    # 撤销上次写入（手动回滚）
    # ---------------------------------------------------------------
    def rollback_last_write(self):
        """
        撤销最近一次成功写入的到货单记录（手动回滚）。

        删除顺序: 先子表(PU_ArrivalVouchs)，后主表(PU_ArrivalVouch)。
        （必须遵守外键约束：先删子表再删主表）

        返回:
            删除的到货单主表记录数
        """
        if not self.last_written_ids:
            logger.info("没有可撤销的到货单写入记录")
            return 0

        ids = list(self.last_written_ids)
        deleted = 0
        try:
            with self.db.transaction() as tx:
                # 先删除子表记录（外键引用了主表ID）
                for rid in ids:
                    tx.execute(
                        f"DELETE FROM {ARRIVAL_BODY_TABLE} WHERE id = ?", [rid])
                # 再删除主表记录
                for rid in ids:
                    deleted += tx.execute(
                        f"DELETE FROM {ARRIVAL_HEADER_TABLE} WHERE id = ?", [rid])
        except Exception as e:
            logger.exception("撤销到货单失败")
            raise RuntimeError(f"撤销到货单失败: {e}") from e

        # 清空撤销列表（本次已撤销，防止重复撤销）
        self.last_written_ids = []
        logger.info("撤销完成: 删除到货单 %d 条", deleted)
        return deleted

    def validate_database_tables(self):
        """
        验证数据库关键表是否存在，返回检查结果。

        返回:
            {表名: {"描述":..., "存在": bool, (可选)"错误": str}}
        """
        tables = [
            ("到货单主表", ARRIVAL_HEADER_TABLE),
            ("到货单子表", ARRIVAL_BODY_TABLE),
            ("单据号流水表", VOUCHER_HISTORY_TABLE),
        ]
        result = {}
        for desc, table in tables:
            try:
                exists = self.db.table_exists(table)
                result[table] = {"描述": desc, "存在": exists}
            except Exception as e:
                result[table] = {"描述": desc, "存在": False, "错误": str(e)}
        return result