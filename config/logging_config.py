# -*- coding: utf-8 -*-
"""
日志配置模块
============

本模块负责初始化整个程序的日志系统，让程序运行时
能将运行信息（状态、错误、警告等）统一记录到日志文件中，
方便日后排查问题和追踪执行过程。

日志文件位置:
    项目根目录/logs/u8_tool.log

日志格式:
    2026-08-10 10:30:15 [INFO] u8_tool.service.arrival: 到货单写入完成

    含义说明:
      - 2026-08-10 10:30:15  日志产生时间
      - [INFO]               日志级别（DEBUG/INFO/WARNING/ERROR）
      - u8_tool.service.arrival  产生该日志的模块名（便于定位代码位置）
      - 冒号后                具体的日志内容

用法示例（其他模块中）:
    import logging
    logger = logging.getLogger("u8_tool.database")  # 获取子日志器
    logger.info("正在连接数据库...")                  # 记录普通信息
    logger.error("连接失败: %s", e)                  # 记录错误信息
"""
import logging
import os

# ============================================================
# 路径常量
# ============================================================

# 日志目录: 项目根目录下的 logs 文件夹
# （本文件位于 config/ 目录，向上两级即项目根目录）
LOG_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "logs")


def setup_logging(level=logging.INFO):
    """
    初始化日志系统。

    参数:
        level: 日志级别，默认 INFO。
               可选值（从低到高）:
                 - logging.DEBUG    调试信息（最详细，含所有中间过程）
                 - logging.INFO     普通信息（推荐日常使用）
                 - logging.WARNING  警告信息
                 - logging.ERROR    错误信息
               级别越高，记录的日志越少。

    返回:
        日志器对象（logging.Logger 实例），
        根日志器名称为 "u8_tool"，
        所有子模块通过 getLogger("u8_tool.xxx") 关联到根日志器。

    实现要点:
      1. 自动创建 logs/ 目录（若不存在）
      2. 日志同时写入文件（UTF-8 编码，避免中文乱码）
      3. 非 GUI 环境下还会同时输出到控制台（终端窗口）
      4. 使用全局唯一日志器，并防止重复添加处理器
         （多次调用本函数不会导致日志重复写入）
    """
    # 确保日志目录存在（目录不存在时 os.makedirs 会创建，exist_ok 避免已存在时报错）
    if not os.path.exists(LOG_DIR):
        os.makedirs(LOG_DIR)

    # 日志文件完整路径
    log_file = os.path.join(LOG_DIR, "u8_tool.log")

    # 获取（或创建）根日志器 "u8_tool"
    logger = logging.getLogger("u8_tool")
    logger.setLevel(level)

    # 防止重复添加处理器：
    # 若日志器已配置过处理器（本函数被多次调用），直接返回，避免日志重复写入
    if logger.handlers:
        return logger

    # ---------- 文件处理器（日志写入 u8_tool.log 文件） ----------
    # FileHandler 将日志写入指定文件，encoding="utf-8" 保证中文不乱码
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setLevel(level)  # 文件记录的日志级别

    # 定义日志格式模板（详见文件头部说明）
    file_format = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s",  # 格式字符串
        datefmt="%Y-%m-%d %H:%M:%S",                          # 时间显示格式
    )
    file_handler.setFormatter(file_format)  # 将格式应用到文件处理器
    logger.addHandler(file_handler)         # 注册到根日志器

    # ---------- 控制台处理器（终端窗口实时输出） ----------
    # 说明: 在 GUI（tkinter）环境下，控制台标准输出可能存在中文编码问题，
    #       因此通过环境变量 U8_TOOL_GUI 进行开关：
    #         - 设置了 U8_TOOL_GUI（GUI模式）  → 不输出到控制台
    #         - 未设置（命令行/脚本模式）      → 同时输出到控制台
    if not os.environ.get("U8_TOOL_GUI"):
        console_handler = logging.StreamHandler()  # 输出到标准输出（终端）
        console_handler.setLevel(level)
        console_handler.setFormatter(file_format)   # 与文件使用相同格式
        logger.addHandler(console_handler)          # 注册到根日志器

    # 返回配置好的日志器（调用方可直接使用）
    return logger