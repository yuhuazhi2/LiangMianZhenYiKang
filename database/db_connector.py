# -*- coding: utf-8 -*-
"""
数据库连接模块 - 连接SQL Server 2008 R2
支持多种ODBC驱动自动探测，适配Win7/Win10/Server 2008 R2等系统
"""
import logging
import threading

import pyodbc

logger = logging.getLogger("u8_tool.database")

# 常见ODBC驱动（按优先级排列，自动探测可用驱动）
ODBC_DRIVERS = [
    "SQL Server Native Client 11.0",
    "SQL Server Native Client 10.0",
    "ODBC Driver 17 for SQL Server",
    "ODBC Driver 13 for SQL Server",
    "SQL Server",
]


class DatabaseConnector:
    """SQL Server 数据库连接器（线程安全）"""

    def __init__(self, server, database, username=None, password=None,
                 port=1433, trusted_connection=False, driver=None, timeout=5):
        self.server = server
        self.port = port
        self.database = database
        self.username = username
        self.password = password
        self.trusted_connection = trusted_connection
        self.timeout = timeout
        self._driver = driver
        self._conn = None
        self._lock = threading.RLock()

    # ---------------------------------------------------------------
    # 连接管理
    # ---------------------------------------------------------------
    def _build_connection_string(self, driver):
        """根据参数构建ODBC连接字符串"""
        server_str = f"{self.server},{self.port}" if self.port else self.server
        if self.trusted_connection:
            return (
                f"DRIVER={{{driver}}};SERVER={server_str};"
                f"DATABASE={self.database};Trusted_Connection=Yes;"
                f"Timeout={self.timeout}"
            )
        return (
            f"DRIVER={{{driver}}};SERVER={server_str};"
            f"DATABASE={self.database};UID={self.username};PWD={self.password};"
            f"Timeout={self.timeout}"
        )

    def _resolve_driver(self):
        """解析可用ODBC驱动，返回驱动名"""
        if self._driver:
            return self._driver

        installed = [d for d in pyodbc.drivers()]
        for name in ODBC_DRIVERS:
            if name in installed:
                return name
        if installed:
            # 兜底：使用第一个可用的SQL Server相关驱动
            logger.warning("未找到常用驱动，使用系统可用驱动: %s", installed[0])
            return installed[0]
        raise RuntimeError("系统中未安装任何SQL Server ODBC驱动，请安装SQL Server Native Client")

    def connect(self):
        """建立数据库连接"""
        with self._lock:
            if self._conn is not None:
                return self._conn

            driver = self._resolve_driver()
            conn_str = self._build_connection_string(driver)
            logger.info("正在连接数据库: %s/%s (驱动: %s)", self.server, self.database, driver)

            try:
                conn = pyodbc.connect(conn_str, timeout=self.timeout, autocommit=False)
                # 已移除 setencoding("utf-8"): 实测Native Client11+SQL2008R2下中文参数无法匹配(0条/外键冲突)，用驱动默认ANSI(GBK)编码
                self._conn = conn
                logger.info("数据库连接成功")
                return conn
            except pyodbc.Error as e:
                logger.error("数据库连接失败: %s", e)
                raise ConnectionError(self._format_error(e)) from e

    def _format_error(self, e):
        """将pyodbc原始错误转换为带中文排查建议的提示"""
        msg = str(e)
        base = f"无法连接数据库 {self.server}/{self.database}"
        if "18456" in msg:
            return (base + "\n\n原因: 用户'{0}'登录失败（SQL Server错误18456）\n"
                    "排查建议:\n"
                    "  1. 确认用户名/密码正确（注意区分大小写）\n"
                    "  2. 在SQL Server中检查该登录名是否启用\n"
                    "  3. 若使用sa，确认SQL Server开启了混合验证模式\n"
                    "     （SQL Server Management Studio → 服务器属性 → 安全性）\n"
                    "  4. 确认该登录名有权限访问数据库 {1}"
                    .format(self.username, self.database))
        if "08001" in msg or "无法打开 SQL Server" in msg or "无法连接到" in msg:
            return (base + "\n\n原因: 无法连接到SQL Server服务器（网络/实例问题）\n"
                    "排查建议:\n"
                    "  1. 确认服务器地址和端口(默认1433)填写正确\n"
                    "  2. 确认目标服务器已开启TCP/IP协议\n"
                    "     （SQL Server配置管理器 → SQL Server网络配置 → TCP/IP启用）\n"
                    "  3. 确认防火墙放行1433端口\n"
                    "  4. 若为命名实例(如\\SQLEXPRESS)，服务器地址需填\"主机名\\实例名\"")
        if "28000" in msg:
            return (base + "\n\n原因: 登录认证失败\n"
                    "排查建议:\n"
                    "  1. 确认用户名/密码正确\n"
                    "  2. 若使用Windows身份验证，勾选\"使用Windows身份验证\"复选框\n"
                    "  3. 确认SQL Server认证模式允许您的登录方式")
        return base + f"\n\n详细信息: {msg}"

    def close(self):
        """关闭数据库连接"""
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
        """重新连接"""
        self.close()
        return self.connect()

    def is_connected(self):
        """检查连接是否有效"""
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
        """执行查询，返回记录列表（每行是pyodbc.Row）"""
        conn = self.connect()
        with self._lock:
            try:
                cursor = conn.cursor()
                cursor.execute(sql, params or [])
                rows = cursor.fetchall()
                cursor.close()
                return rows
            except pyodbc.Error as e:
                logger.error("查询失败: %s\nSQL: %s", e, sql)
                # 连接失效时重连一次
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
        """执行写操作(INSERT/UPDATE/DELETE)，返回受影响行数"""
        conn = self.connect()
        with self._lock:
            try:
                cursor = conn.cursor()
                cursor.execute(sql, params or [])
                rowcount = cursor.rowcount
                cursor.close()
                conn.commit()
                return rowcount
            except pyodbc.Error as e:
                conn.rollback()
                logger.error("执行失败: %s\nSQL: %s", e, sql)
                raise

    def execute_many(self, sql, params_list):
        """批量执行写操作，返回受影响行数"""
        conn = self.connect()
        with self._lock:
            cursor = conn.cursor()
            try:
                cursor.fast_executemany = True  # 加速批量插入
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
        在事务中执行多个操作
        sql_operations: [(sql, params), ...]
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
        """检查表是否存在"""
        sql = (
            "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES "
            "WHERE TABLE_NAME = ?"
        )
        rows = self.query(sql, [table_name])
        return rows and rows[0][0] > 0

    def get_table_columns(self, table_name):
        """获取表的所有列名"""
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
        显式事务上下文管理器。
        用法:
            with self.db.transaction() as tx:
                new_id = tx.insert_one("INSERT ...", [params])
                tx.execute("INSERT ... ", [...])   # 动态多步写库
                # 退出with时自动 COMMIT
            # 若中途抛异常，自动 ROLLBACK，已执行的操作全部撤销

        说明:
          - 与 execute()/execute_many() 的单条自动提交不同，
            本方法将整个 with 块作为一个原子事务。
          - 适用于到货单这类“主表→子表→收发记录”多表关联写入，
            任何一步失败整体回滚，保证账套数据一致性。
        """
        return _TransactionContext(self)

    def begin(self):
        """手动开启事务（与 commit/rollback 配合使用）"""
        return self.connect()

    def commit(self):
        """提交当前事务"""
        with self._lock:
            if self._conn is not None:
                self._conn.commit()

    def rollback(self):
        """回滚当前事务（撤销自上次commit以来所有未提交操作）"""
        with self._lock:
            if self._conn is not None:
                self._conn.rollback()

    def execute_many_in_tx(self, sql, params_list):
        """
        在调用方所处事务中批量执行（不自动commit，由外层事务决定）。
        返回受影响行数。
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
    """事务上下文管理器实现"""

    def __init__(self, connector):
        self._connector = connector
        self._conn = None

    def __enter__(self):
        self._conn = self._connector.connect()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if exc_type is None:
            # 正常结束: 提交事务
            with self._connector._lock:
                self._conn.commit()
            return False
        # 异常: 回滚事务
        with self._connector._lock:
            try:
                self._conn.rollback()
                logger.error("事务已回滚: %s", exc_val)
            except Exception:
                pass
        return False

    # ---------------------------------------------------------------
    # 事务内执行操作（不自动提交）
    # ---------------------------------------------------------------
    def execute(self, sql, params=None):
        """在事务内执行写操作（不提交，由上下文退出时决定）"""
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
        执行一条 INSERT，返回自增主键ID。
        适用于U8到货单主表插入后需要获取ID关联子表的场景。
        """
        # SQL Server 2008 R2 使用 SCOPE_IDENTITY() 获取当前会话刚插入的自增ID
        rowcount = self.execute(sql, params)
        cursor = self._conn.cursor()
        try:
            cursor.execute("SELECT SCOPE_IDENTITY()")
            row = cursor.fetchone()
            cursor.close()
            return int(row[0]) if row and row[0] is not None else None
        except pyodbc.Error as e:
            cursor.close()
            raise RuntimeError(f"获取自增ID失败: {e}") from e

    def query(self, sql, params=None):
        """在事务内查询（可用于校验、查ID等）"""
        cursor = self._conn.cursor()
        try:
            cursor.execute(sql, params or [])
            rows = cursor.fetchall()
            cursor.close()
            return rows
        except pyodbc.Error as e:
            cursor.close()
            raise RuntimeError(f"事务内查询失败: {e}") from e