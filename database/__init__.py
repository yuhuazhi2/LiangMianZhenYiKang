# -*- coding: utf-8 -*-
"""
数据库模块包
============

本包负责与 SQL Server 2008 R2（用友U8账套数据库）的交互，
对外统一提供唯一核心类:

  DatabaseConnector —— SQL Server 数据库连接器

通过本包，其他业务模块可以便捷地完成:
  - 建立/关闭数据库连接
  - 执行 SELECT 查询
  - 执行 INSERT/UPDATE/DELETE 写操作
  - 使用事务保证多表写入的原子性（全部成功或全部回滚）
  - 检查表是否存在、获取表列名等元信息查询

用法示例（其他模块中）:
    from database import DatabaseConnector

    db = DatabaseConnector(server="127.0.0.1", database="UFDATA_269_2017",
                           username="sa", password="123456")
    db.connect()
    rows = db.query("SELECT * FROM Customer")
    db.close()
"""
from .db_connector import DatabaseConnector

# __all__ 声明本包对外公开的符号：
# 其他模块使用 `from database import *` 时，只会导入 DatabaseConnector
__all__ = ["DatabaseConnector"]