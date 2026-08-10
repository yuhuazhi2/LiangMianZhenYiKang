# -*- coding: utf-8 -*-
"""
配置加载模块
============

本模块负责加载和管理整个程序运行所需的配置信息。

配置来源:
  1. 本模块有两大核心职责:
     - 读取项目根目录下 config/settings.json 配置文件（JSON格式）
     - 如果配置文件不存在，则自动从 config/settings.example.json 示例模板
       复制生成一份，方便新环境首次运行

  2. 通过 Config 类将配置数据包装成易于访问的对象，
     外部代码通过属性（如 config.database、config.output_dir）即可
     便捷地获取对应配置，而无需关心 JSON 内部结构。

配置文件结构（settings.json）示例:
    {
      "database": {          # 数据库连接配置
        "server": "...",     #   服务器地址
        "port": 1433,        #   端口号（SQL Server 默认 1433）
        "database": "...",   #   账套数据库名
        "username": "sa",    #   用户名
        "password": "",      #   密码
        "driver": "...",     #   ODBC 驱动名
        "trusted_connection": true   # 是否使用 Windows 身份验证
      },
      "excel_template": {    # Excel 模板文件配置
        "purchase_order": "采购订单.xls",   # 采购订单模板文件名
        "sales_order": "销售订单.xls"       # 销售订单模板文件名
      },
      "output": {            # 输出目录配置
        "directory": "output"
      },
      "log": {               # 日志配置
        "directory": "logs",
        "level": "INFO"
      }
    }
"""
import json
import os
import shutil

# ============================================================
# 路径常量
# ============================================================

# 项目根目录: 本文件位于 config/ 目录下，
# 向上取一级（dirname两次）即得到项目根目录
#   └─ 项目根目录/
#        ├─ config/
#        │    ├─ config_loader.py   ← 本文件
#        │    └─ settings.json      （运行时生成的实际配置文件）
#        ├─ database/  excel/  gui/  services/  ...
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 实际生效的配置文件路径（程序运行时读取/写入的就是这个文件）
CONFIG_PATH = os.path.join(BASE_DIR, "config", "settings.json")

# 示例配置文件路径（首次运行时会据此复制生成 settings.json）
EXAMPLE_CONFIG_PATH = os.path.join(BASE_DIR, "config", "settings.example.json")


class Config:
    """
    配置对象（只读包装器）

    作用:
      将原始 JSON 字典数据包装成更友好的对象，
      通过属性访问各项配置，对外隐藏 JSON 内部结构。

    用法示例:
        config = load_config()
        print(config.database)        # {'server': '...', ...}
        print(config.output_dir)      # D:/项目/output
    """

    def __init__(self, data: dict):
        # 保存原始配置字典（内部使用，外部不应直接修改）
        self._data = data

    @property
    def database(self) -> dict:
        """
        获取数据库连接配置字典。
        返回 {"server":..., "port":..., "database":..., ...}；
        若配置中缺失该节点，则返回空字典（不会报错）。
        """
        return self._data.get("database", {})

    @property
    def excel_template(self) -> dict:
        """
        获取 Excel 模板配置字典。
        返回 {"purchase_order": "采购订单.xls", "sales_order": "销售订单.xls"}；
        缺失时返回空字典。
        """
        return self._data.get("excel_template", {})

    @property
    def output_dir(self) -> str:
        """
        获取输出文件保存目录（绝对路径）。

        说明:
          - 配置文件中 output.directory 记录的是相对路径（如 "output"）
          - 此处自动拼接项目根目录，转换为绝对路径返回
          - 若配置文件未指定，则默认使用项目根目录下的 "output" 文件夹
        """
        return os.path.join(BASE_DIR, self._data.get("output", {}).get("directory", "output"))

    @property
    def log_dir(self) -> str:
        """
        获取日志文件保存目录（绝对路径）。

        说明:
          与 output_dir 类似，自动将配置中的相对路径
          拼接为项目根目录下的绝对路径，默认 "logs" 文件夹。
        """
        return os.path.join(BASE_DIR, self._data.get("log", {}).get("directory", "logs"))

    def get(self, key, default=None):
        """
        通用取值方法：按顶级键名获取配置值。

        参数:
            key:     配置中的顶级键名（如 "database"、"output" 等）
            default: 键不存在时返回的默认值（默认 None）

        说明:
            这是通用接口，正常情况下建议优先使用上面的
            具名属性（database/excel_template/output_dir/log_dir），
            语义更清晰。
        """
        return self._data.get(key, default)


def load_config(path: str = CONFIG_PATH) -> Config:
    """
    从 JSON 文件加载配置，返回 Config 对象。

    参数:
        path: 配置文件路径（默认使用项目标准配置路径 CONFIG_PATH）

    返回:
        Config 实例，可通过属性访问各项配置

    自动初始化逻辑:
        当指定的配置文件不存在时：
          1. 如果存在示例模板 settings.example.json，
             则自动复制一份为 settings.json 并给出提示，
             方便用户首次运行后直接修改实际配置。
          2. 如果示例模板也不存在（如文件被删除），
             则抛出 FileNotFoundError 异常提示用户。

    异常:
        FileNotFoundError: 配置文件与示例模板都不存在时抛出。
        json.JSONDecodeError: 配置文件内容不是合法 JSON 时抛出（由 json.load 引发）。
    """
    # 配置文件不存在时，尝试从示例模板自动创建
    if not os.path.exists(path):
        if os.path.exists(EXAMPLE_CONFIG_PATH):
            # 将示例模板复制为实际配置文件（仅首次运行执行一次）
            shutil.copyfile(EXAMPLE_CONFIG_PATH, path)
            print(f"[配置] 未找到 {path}，已从示例模板自动创建，请按需修改连接参数")
        else:
            # 示例模板也不存在：无法自动初始化，抛异常明确提示
            raise FileNotFoundError(
                f"配置文件不存在: {path}（且缺少示例模板 {EXAMPLE_CONFIG_PATH}）"
            )

    # 读取 JSON 配置文件内容（UTF-8 编码，保证中文字符正常解析）
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 将原始字典包装为 Config 对象返回
    return Config(data)