# -*- coding: utf-8 -*-
"""日志配置"""
import logging
import os

LOG_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "logs")


def setup_logging(level=logging.INFO):
    """初始化日志系统"""
    if not os.path.exists(LOG_DIR):
        os.makedirs(LOG_DIR)

    log_file = os.path.join(LOG_DIR, "u8_tool.log")

    logger = logging.getLogger("u8_tool")
    logger.setLevel(level)

    # 避免重复添加handler
    if logger.handlers:
        return logger

    # 文件处理器（UTF-8编码，写入日志文件）
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setLevel(level)
    file_format = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    file_handler.setFormatter(file_format)
    logger.addHandler(file_handler)

    # 在GUI环境下，控制台输出有编码问题，仅在无GUI时使用
    if not os.environ.get("U8_TOOL_GUI"):
        console_handler = logging.StreamHandler()
        console_handler.setLevel(level)
        console_handler.setFormatter(file_format)
        logger.addHandler(console_handler)

    return logger