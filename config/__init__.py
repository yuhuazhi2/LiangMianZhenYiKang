# -*- coding: utf-8 -*-
"""
配置模块包
==========

本包负责程序的配置管理，对外统一提供两个核心对象：

  1. load_config() 函数
     从 config/settings.json 加载配置，返回 Config 对象。
     若配置文件缺失，会自动从 settings.example.json 复制生成。

  2. Config 类
     配置数据的包装对象，通过属性访问各项配置：
       - config.database        数据库连接配置
       - config.excel_template  Excel 模板配置
       - config.output_dir      输出目录（绝对路径）
       - config.log_dir         日志目录（绝对路径）

用法示例（其他模块中）:
    from config import load_config
    cfg = load_config()
    print(cfg.database.get("server"))    # 数据库服务器地址
    print(cfg.output_dir)                # 输出目录绝对路径
"""
from .config_loader import load_config, Config

# __all__ 声明本包对外公开的符号：
# 其他模块使用 `from config import *` 时，
# 只会导入 load_config 和 Config 这两个名称
__all__ = ["load_config", "Config"]