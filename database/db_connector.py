# -*- coding: utf-8 -*-
"""
数据库连接模块
==============

本模块负责连接 SQL Server 2008 R2（用友U8账套数据库），
提供了数据库连接的建立、查询、执行、事务管理等完整功能。

设计要点:
  1. 自动探测 ODBC 驱动: 支持多种 SQL Server ODBC 驱动，
     按优先级自动选择当前系统已安装的可用驱动。
  2. 线程安全: 内部使用可重入锁（RLock）保护连接对象，
     支持多线程场景（GUI 后台任务线程）下安全访问。
  3. 连接复用: 多次调用 connect() 不会重复建立连接，
     只有 close() 或连接失效后才会重新连接。
  4. 事务支持: 提供 execute_transaction() 与 transaction()
     两种事务机制（详见对应方法说明）。
  5. 中文错误提示: 数据库连接失败时，
     将 pyodbc 原始错误转换为带中文排查建议的提示信息。

典型用法:
    from database import DatabaseConnector

    # 1. 创建连接器（不立即连接）
    db = DatabaseConnector(
        server="127.0.0.1",
        port=1433,
        database="UFDATA_269_2017",
        username="sa",
        password="123456",
    )

    # 2. 建立连接
    db.connect()

    # 3. 执行查询（返回记录列表，每行是 pyodbc.Row 对象）
    rows = db.query("SELECT cCusCode, cCusName FROM Customer WHERE cCusCode = ?", ["C001"])

    # 4. 执行写操作（自动提交）
    db.execute("UPDATE ... SET ... WHERE ...", [param])

    # 5. 多表事务写入（任一步失败整体回滚）
    with db.transaction() as tx:
        new_id = tx.insert_one("INSERT INTO ... VALUES ...", [params])
        tx.execute("INSERT INTO ... VALUES ...", [params])

    # 6. 关闭连接
    db.close()
"""
import logging
import threading

import pyodbc

logger = logging.getLogger("u8_tool.database")

# ============================================================
# ODBC 驱动候选列表
# ============================================================
# 按优先级从高到低排列，程序会自动选择第一个已安装的驱动。
# 不同系统预装的驱动不同：
#   - Win10 通常带 ODBC Driver 17/13
#   - Win7 / Server 2008 R2 通常装 SQL Server Native Client 10.0/11.0
#   - 老系统兜底用通用 "SQL Server" 驱动
ODBC_DRIVERS = [
    "SQL Server Native Client 11.0",   # 高版本原生客户端（Win7时代主流）
    "SQL Server Native Client 10.0",   # 与 SQL Server 2008 R2 配套的驱动
    "ODBC Driver 17 for SQL Server",   # 微软新版 ODBC 驱动
    "ODBC Driver 13 for SQL Server",   # 微软新版 ODBC 驱动的早期版本
    "SQL Server",                      # 系统自带的最老通用驱动（兜底）
]


class DatabaseConnector:
    """
    SQL Server 数据库连接器（线程安全）

    负责管理数据库连接生命周期：
      - 创建连接器时并不会立刻连接数据库（懒连接）
      - 第一次调用 connect()（或 query/execute 等方法内部自动触发）时才真正连接
      - 对外提供查询、写操作、事务、表结构检查等丰富能力
    """

    def __init__(self, server, database, username=None, password=None,
                 port=1433, trusted_connection=False, driver=None, timeout=5):
        """
        初始化连接器（此阶段不连接数据库，仅保存连接参数）。

        参数说明:
            server:            SQL Server 服务器地址
                               （IP 或主机名；命名实例填 "主机名\\实例名"）
            database:          要连接的数据库名（如 UFDATA_269_2017）
            username:          登录用户名（SQL 身份验证时使用，如 sa）
            password:          登录密码
            port:              服务器端口，SQL Server 默认 1433
            trusted_connection: 是否使用 Windows 身份验证
                               （True 则忽略 username/password）
            driver:            手动指定 ODBC 驱动名
                               （None 表示自动探测）
            timeout:           连接超时秒数（默认 5 秒）
        """
        self.server = server
        self.port = port
        self.database = database
        self.username = username
        self.password = password
        self.trusted_connection = trusted_connection
        self.timeout = timeout
        self._driver = driver          # 手动指定的驱动名（内部使用）
        self._conn = None              # 实际的 pyodbc 连接对象（未连接时为 None）
        self._lock = threading.RLock() # 可重入锁，保护连接在多线程下安全使用

    # ---------------------------------------------------------------
    # 连接管理
    # ---------------------------------------------------------------
    def _build_connection_string(self, driver):
        """
        根据连接参数构建 ODBC 连接字符串。

        连接字符串是建立 ODBC 连接的核心，包含服务器、数据库、
        认证方式等信息，格式举例如下:

            SQL 身份验证:
                DRIVER={SQL Server Native Client 10.0};
                SERVER=127.0.0.1,1433;DATABASE=UFDATA_269_2017;
                UID=sa;PWD=123456;Timeout=5

            Windows 身份验证:
                DRIVER={SQL Server Native Client 10.0};
                SERVER=127.0.0.1,1433;DATABASE=UFDATA_269_2017;
                Trusted_Connection=Yes;Timeout=5

        参数:
            driver: ODBC 驱动名（已被 { } 包裹）

        返回:
            完整的连接字符串
        """
        # 服务器地址 + 端口：有端口时拼接为 "主机,端口" 格式
        server_str = f"{self.server},{self.port}" if self.port else self.server

        if self.trusted_connection:
            # Windows 身份验证：使用当前 Windows 登录身份连接数据库
            return (
                f"DRIVER={{{driver}}};SERVER={server_str};"
                f"DATABASE={self.database};Trusted_Connection=Yes;"
                f"Timeout={self.timeout}"
            )
        # SQL 身份验证：使用指定的用户名和密码
        return (
            f"DRIVER={{{driver}}};SERVER={server_str};"
            f"DATABASE={self.database};UID={self.username};PWD={self.password};"
            f"Timeout={self.timeout}"
        )

    def _resolve_driver(self):
        """
        解析并返回可用的 ODBC 驱动名。

        解析流程:
          1. 若用户手动指定了驱动（self._driver），直接使用它
          2. 否则查询当前系统已安装的驱动列表（pyodbc.drivers()）
          3. 按 ODBC_DRIVERS 中的优先级顺序，返回第一个匹配的驱动
          4. 若常用驱动都没装，兜底使用系统第一个可用驱动
          5. 一个驱动都没有 → 抛出 RuntimeError 提示安装

        返回:
            选定的驱动名字符串
        """
        # 用户手动指定了驱动 → 直接使用
        if self._driver:
            return self._driver

        # 获取系统已安装的所有 ODBC 驱动名列表
        installed = [d for d in pyodbc.drivers()]

        # 按优先级依次检查
        for name in ODBC_DRIVERS:
            if name in installed:
                return name

        # 兜底：系统有驱动但不是常用名称，取第一个（尽力而为）
        if installed:
            logger.warning("未找到常用驱动，使用系统可用驱动: %s", installed[0])
            return installed[0]

        # 系统完全没有任何 SQL Server 驱动 → 明确报错
        raise RuntimeError("系统中未安装任何SQL Server ODBC驱动，请安装SQL Server Native Client")

    def connect(self):
        """
        建立数据库连接（懒连接）。

        说明:
          - 若已有有效连接，直接返回，不会重复连接
          - 首次调用时真正建立连接
          - 线程安全（内部有锁保护）

        返回:
            pyodbc 连接对象

        异常:
            ConnectionError: 连接失败（附带中文排查建议）
        """
        with self._lock:
            # 已有连接则直接复用
            if self._conn is not None:
                return self._conn

            # 解析驱动名并构建连接字符串
            driver = self._resolve_driver()
            conn_str = self._build_connection_string(driver)
            logger.info("正在连接数据库: %s/%s (驱动: %s)", self.server, self.database, driver)

            try:
                # autocommit=False: 默认手动提交，
                # 保证 execute 系列方法能配合 commit/rollback 控制事务
                conn = pyodbc.connect(conn_str, timeout=self.timeout, autocommit=False)

                # 注意: 已移除 setencoding("utf-8")，
                # 实测 Native Client11 + SQL2008R2 下 utf-8 编码的中文参数
                # 无法与数据库数据匹配（查询返回0条/外键冲突），
                # 故使用驱动默认的 ANSI(GBK) 编码。
                self._conn = conn
                logger.info("数据库连接成功")
                return conn

            except pyodbc.Error as e:
                logger.error("数据库连接失败: %s", e)
                # 将原始错误转换为带中文排查建议的提示后抛出
                raise ConnectionError(self._format_error(e)) from e

    def _format_error(self, e):
        """
        将 pyodbc 原始错误转换为带中文排查建议的提示文案。

        根据 SQL Server 常见错误号（18456/08001/28000等）给出针对性建议，
        帮助使用者快速定位连接问题。

        参数:
            e: pyodbc 异常对象

        返回:
            面向用户的中文错误提示字符串
        """
        msg = str(e)
        base = f"无法连接数据库 {self.server}/{self.database}"

        # 错误 18456: 登录失败（账号密码错误/未启用/权限不足）
        if "18456" in msg:
            return (base + "\n\n原因: 用户'{0}'登录失败（SQL Server错误18456）\n"
                    "排查建议:\n"
                    "  1. 确认用户名/密码正确（注意区分大小写）\n"
                    "  2. 在SQL Server中检查该登录名是否启用\n"
                    "  3. 若使用sa，确认SQL Server开启了混合验证模式\n"
                    "     （SQL Server Management Studio → 服务器属性 → 安全性）\n"
                    "  4. 确认该登录名有权限访问数据库 {1}"
                    .format(self.username, self.database))

        # 错误 08001 / 无法连接: 服务器连不上（网络/实例/防火墙问题）
        if "08001" in msg or "无法打开 SQL Server" in msg or "无法连接到" in msg:
            return (base + "\n\n原因: 无法连接到SQL Server服务器（网络/实例问题）\n"
                    "排查建议:\n"
                    "  1. 确认服务器地址和端口(默认1433)填写正确\n"
                    "  2. 确认目标服务器已开启TCP/IP协议\n"
                    "     （SQL Server配置管理器 → SQL Server网络配置 → TCP/IP启用）\n"
                    "  3. 确认防火墙放行1433端口\n"
                    "  4. 若为命名实例(如\\SQLEXPRESS)，服务器地址需填\"主机名\\实例名\"")

        # 错误 28000: 认证方式不匹配
        if "28000" in msg:
            return (base + "\n\n原因: 登录认证失败\n"
                    "排查建议:\n"
                    "  1. 确认用户名/密码正确\n"
                    "  2. 若使用Windows身份验证，勾选\"使用Windows身份验证\"复选框\n"
                    "  3. 确认SQL Server认证模式允许您的登录方式")

        # 其他未知错误：直接附带原始错误信息
        return base + f"\n\n详细信息: {msg}"

    def close(self):
        """
        关闭数据库连接，释放资源。

        说明:
          - 幂等操作：无论是否连接过，调用都安全
          - 关闭后将 self._conn 置为 None，
            下次调用 connect() 会重新建立新连接
        """
        with self._lock:
            if self._conn is not None:
                try:
                    self._conn.close()
                except Exception as e:
                    logger.warning("关闭连接异常: %s", e)
                finally:
                    self._conn = None
                    logger.info("数据库连接已关闭")

    def reconnect(self):
        """
        重新连接数据库。

        流程: 先关闭现有连接（如有），再重新建立连接。

        返回:
            新的 pyodbc 连接对象
        """
        self.close()
        return self.connect()

    def is_connected(self):
        """
        检查当前连接是否仍然有效。

        通过执行最简单的 SQL "SELECT 1" 来探测连接状态：
          - 能正常执行 → 连接有效，返回 True
          - 执行报错   → 连接已失效，返回 False

        返回:
            bool: True=连接有效，False=未连接或已断开
        """
        if self._conn is None:
            return False
        try:
            self._conn.execute("SELECT 1")
            return True
        except pyodbc.Error:
            return False

    # ---------------------------------------------------------------
    # 查询与执行
    # ---------------------------------------------------------------
    def query(self, sql, params=None):
        """
        执行 SELECT 查询，返回所有结果行。

        参数:
            sql:    SQL 语句（推荐使用参数占位符 ?，防止 SQL 注入）
            params: 参数列表（按顺序对应 SQL 中的 ? 占位符）

        返回:
            记录列表 [row1, row2, ...]，每行是 pyodbc.Row 对象，
            可通过下标（row[0]）或列名（row["列名"]）取值。

        说明:
          查询失败时若连接已失效，会自动执行一次重连并重试。
        """
        conn = self.connect()  # 确保已连接
        with self._lock:
            try:
                cursor = conn.cursor()
                cursor.execute(sql, params or [])
                rows = cursor.fetchall()
                cursor.close()
                return rows
            except pyodbc.Error as e:
                logger.error("查询失败: %s\nSQL: %s", e, sql)
                # 连接失效时自动重连一次并重试
                if self._conn is not None:
                    self.close()
                    conn = self.connect()
                    cursor = conn.cursor()
                    cursor.execute(sql, params or [])
                    rows = cursor.fetchall()
                    cursor.close()
                    return rows
                raise

    def execute(self, sql, params=None):
        """
        执行写操作（INSERT/UPDATE/DELETE），自动提交事务。

        参数:
            sql:    写操作的 SQL 语句（含 ? 占位符）
            params: 参数列表

        返回:
            受影响的行数（rowcount）

        说明:
          - 单条写操作场景下自动 COMMIT，事务即时生效
          - 失败时自动 ROLLBACK 并抛出异常
          - 多条写操作需要原子性时，请改用 transaction() 事务机制
        """
        conn = self.connect()
        with self._lock:
            try:
                cursor = conn.cursor()
                cursor.execute(sql, params or [])
                rowcount = cursor.rowcount   # 受影响行数
                cursor.close()
                conn.commit()                # 自动提交
                return rowcount
            except pyodbc.Error as e:
                conn.rollback()              # 失败回滚
                logger.error("执行失败: %s\nSQL: %s", e, sql)
                raise

    def execute_many(self, sql, params_list):
        """
        批量执行同一条写操作（多条参数），自动提交事务。

        参数:
            sql:        写操作的 SQL 语句
            params_list: 参数列表的列表（每条记录对应一个参数列表）

        返回:
            受影响的行数

        说明:
          - 使用 fast_executemany 加速批量插入（大数据量时性能提升显著）
          - 适用于一次性插入大量记录的场景（如批量写单据明细）
        """
        conn = self.connect()
        with self._lock:
            cursor = conn.cursor()
            try:
                cursor.fast_executemany = True  # 开启批量快速模式（性能优化）
                cursor.executemany(sql, params_list)
                rowcount = cursor.rowcount
                cursor.close()
                conn.commit()
                return rowcount
            except pyodbc.Error as e:
                conn.rollback()
                logger.error("批量执行失败: %s\nSQL: %s", e, sql)
                raise

    def execute_transaction(self, sql_operations):
        """
        在单个事务中执行多条操作（原子性）。

        参数:
            sql_operations: 操作列表，每个元素是元组 (sql, params)
                            例如:
                                [
                                    ("INSERT INTO t1 VALUES (?)", [1]),
                                    ("UPDATE t2 SET x = ? WHERE id = ?", [10, 1]),
                                ]

        返回:
            True 表示事务成功提交

        说明:
          - 所有操作全部成功 → 整体 COMMIT
          - 任一步失败       → 整体 ROLLBACK，已执行的操作全部撤销
          - 适合需要多条 SQL 保证原子性的场景
        """
        conn = self.connect()
        with self._lock:
            try:
                cursor = conn.cursor()
                for sql, params in sql_operations:
                    cursor.execute(sql, params or [])
                cursor.close()
                conn.commit()
                return True
            except pyodbc.Error as e:
                conn.rollback()
                logger.error("事务执行失败: %s", e)
                raise

    def table_exists(self, table_name):
        """
        检查数据库中是否存在指定表。

        参数:
            table_name: 表名

        返回:
            bool: True=表存在
        """
        sql = (
            "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES "
            "WHERE TABLE_NAME = ?"
        )
        rows = self.query(sql, [table_name])
        return rows and rows[0][0] > 0

    def get_table_columns(self, table_name):
        """
        获取指定表的所有列名（按列顺序）。

        参数:
            table_name: 表名

        返回:
            列名列表，如 ["id", "ccode", "ddate", ...]
        """
        sql = (
            "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS "
            "WHERE TABLE_NAME = ? ORDER BY ORDINAL_POSITION"
        )
        rows = self.query(sql, [table_name])
        return [r[0] for r in rows]

    # ---------------------------------------------------------------
    # 显式事务管理（供业务层批量写入回滚）
    # ---------------------------------------------------------------
    def transaction(self):
        """
        显式事务上下文管理器（推荐的事务写法）。

        用法:
            with self.db.transaction() as tx:
                new_id = tx.insert_one("INSERT ...", [params])
                tx.execute("INSERT ... ", [...])   # 动态多步写库
                # 正常退出 with 块时，自动 COMMIT 提交
            # 若 with 块内抛出异常，自动 ROLLBACK，已执行的操作全部撤销

        说明:
          - 与 execute()/execute_many() 的单条自动提交不同，
            本方法将整个 with 块作为一个原子事务。
          - 适用于到货单这类"主表→子表→收发记录"多表关联写入，
            任何一步失败整体回滚，保证账套数据一致性。
          - 返回 _TransactionContext 上下文管理器对象，
            在该上下文中提供 insert_one / execute / query 三个方法
            （详见 _TransactionContext 类说明）。

        返回:
            _TransactionContext 对象（支持 with 语法）
        """
        return _TransactionContext(self)

    def begin(self):
        """
        手动开启事务（与 commit/rollback 配合使用）。

        说明:
          这是面向高级用法的基础接口。
          一般业务建议直接使用 transaction() 上下文管理器，
          更安全且不易遗漏提交/回滚。

        返回:
            pyodbc 连接对象（连接建立即代表事务会话开始）
        """
        return self.connect()

    def commit(self):
        """
        提交当前事务（自上次 commit 以来的所有操作生效）。
        """
        with self._lock:
            if self._conn is not None:
                self._conn.commit()

    def rollback(self):
        """
        回滚当前事务（撤销自上次 commit 以来所有未提交操作）。
        """
        with self._lock:
            if self._conn is not None:
                self._conn.rollback()

    def execute_many_in_tx(self, sql, params_list):
        """
        在调用方所处的事务中批量执行（不自动提交，由外层事务决定）。

        说明:
          与 execute_many 的区别:
            - execute_many:        自动 COMMIT
            - execute_many_in_tx:  不自动 COMMIT，由外层 transaction() 控制

        参数:
            sql:        写操作的 SQL 语句
            params_list: 参数列表的列表

        返回:
            受影响的行数
        """
        conn = self.connect()
        with self._lock:
            cursor = conn.cursor()
            try:
                cursor.fast_executemany = True
                cursor.executemany(sql, params_list)
                rowcount = cursor.rowcount
                cursor.close()
                return rowcount
            except pyodbc.Error as e:
                cursor.close()
                raise RuntimeError(f"事务内批量执行失败: {e}") from e


class _TransactionContext:
    """
    事务上下文管理器实现（配合 DatabaseConnector.transaction() 使用）。

    内部类，一般业务代码通过以下方式使用（无需直接实例化）:

        with db.transaction() as tx:
            tx.execute(...)       # 在事务内执行写操作
            tx.insert_one(...)    # 在事务内插入并返回自增ID
            tx.query(...)         # 在事务内查询
        # with 块正常结束 → 自动 COMMIT
        # with 块内异常   → 自动 ROLLBACK

    事务内执行的操作不会自动提交，由事务结束时统一决定：
      - 全部成功 → COMMIT（生效）
      - 任一步失败 → ROLLBACK（全部撤销）
    """

    def __init__(self, connector):
        # 保存所属的连接器引用（用于获取连接及其内部锁）
        self._connector = connector
        self._conn = None  # 事务会话使用的连接对象

    def __enter__(self):
        """进入 with 块：获取数据库连接"""
        self._conn = self._connector.connect()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """
        退出 with 块：
          - 无异常 → COMMIT 提交事务
          - 有异常 → ROLLBACK 回滚事务
        """
        if exc_type is None:
            # 正常结束: 提交事务
            with self._connector._lock:
                self._conn.commit()
            return False  # 返回 False 表示不拦截异常（正常情况）
        # 异常: 回滚事务
        with self._connector._lock:
            try:
                self._conn.rollback()
                logger.error("事务已回滚: %s", exc_val)
            except Exception:
                # 回滚本身失败时不再抛出（避免掩盖原始异常）
                pass
        return False

    # ---------------------------------------------------------------
    # 事务内执行操作（不自动提交）
    # ---------------------------------------------------------------
    def execute(self, sql, params=None):
        """
        在事务内执行写操作（不提交，由上下文退出时决定）。

        参数:
            sql:    写操作的 SQL 语句
            params: 参数列表

        返回:
            受影响的行数
        """
        cursor = self._conn.cursor()
        try:
            cursor.execute(sql, params or [])
            rowcount = cursor.rowcount
            cursor.close()
            return rowcount
        except pyodbc.Error as e:
            cursor.close()
            raise RuntimeError(f"事务内执行失败: {e}") from e

    def insert_one(self, sql, params=None):
        """
        执行一条 INSERT，返回自增主键 ID。

        典型场景: U8 到货单主表插入后，
        需要立即拿到新主表 ID 用于关联插入子表记录。

        参数:
            sql:    INSERT 语句（含 ? 占位符）
            params: 参数列表

        返回:
            新插入记录的自增主键 ID（int）；获取失败返回 None

        技术说明:
          - SQL Server 2008 R2 使用 SCOPE_IDENTITY()
            获取当前会话刚插入的自增ID（最安全，不受并发影响）
          - 不推荐 @@IDENTITY（可能被触发器覆盖）
          - 不推荐 SCOPE_IDENTITY() 以外的全局标识
        """
        # 先执行 INSERT
        rowcount = self.execute(sql, params)

        # 再查询当前会话刚插入的自增 ID
        cursor = self._conn.cursor()
        try:
            cursor.execute("SELECT SCOPE_IDENTITY()")
            row = cursor.fetchone()
            cursor.close()
            # SCOPE_IDENTITY() 返回 None 表示表中无自增列
            return int(row[0]) if row and row[0] is not None else None
        except pyodbc.Error as e:
            cursor.close()
            raise RuntimeError(f"获取自增ID失败: {e}") from e

    def query(self, sql, params=None):
        """
        在事务内查询（可用于校验、查ID等）。

        与 DatabaseConnector.query 的区别:
          - 本方法使用事务会话中的连接执行
          - 不自动提交（SELECT 无副作用，不影响事务）

        参数:
            sql:    查询 SQL
            params: 参数列表

        返回:
            记录列表（每行 pyodbc.Row）
        """
        cursor = self._conn.cursor()
        try:
            cursor.execute(sql, params or [])
            rows = cursor.fetchall()
            cursor.close()
            return rows
        except pyodbc.Error as e:
            cursor.close()
            raise RuntimeError(f"事务内查询失败: {e}") from e