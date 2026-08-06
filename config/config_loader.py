# -*- coding: utf-8 -*-
"""配置加载模块"""
import json
import os
import shutil

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_PATH = os.path.join(BASE_DIR, "config", "settings.json")
EXAMPLE_CONFIG_PATH = os.path.join(BASE_DIR, "config", "settings.example.json")


class Config:
    """配置对象，持有数据库与Excel模板等配置"""

    def __init__(self, data: dict):
        self._data = data

    @property
    def database(self) -> dict:
        return self._data.get("database", {})

    @property
    def excel_template(self) -> dict:
        return self._data.get("excel_template", {})

    @property
    def output_dir(self) -> str:
        return os.path.join(BASE_DIR, self._data.get("output", {}).get("directory", "output"))

    @property
    def log_dir(self) -> str:
        return os.path.join(BASE_DIR, self._data.get("log", {}).get("directory", "logs"))

    def get(self, key, default=None):
        return self._data.get(key, default)


def load_config(path: str = CONFIG_PATH) -> Config:
    """
    从JSON文件加载配置。

    若配置文件不存在，自动从 settings.example.json 复制生成默认配置，
    方便克隆仓库后首次运行。
    """
    if not os.path.exists(path):
        # 配置文件缺失时自动从示例模板创建（仅首次）
        if os.path.exists(EXAMPLE_CONFIG_PATH):
            shutil.copyfile(EXAMPLE_CONFIG_PATH, path)
            print(f"[配置] 未找到 {path}，已从示例模板自动创建，请按需修改连接参数")
        else:
            raise FileNotFoundError(
                f"配置文件不存在: {path}（且缺少示例模板 {EXAMPLE_CONFIG_PATH}）"
            )
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return Config(data)