# -*- coding: utf-8 -*-
"""
数据库连接对话框 - 输入服务器、数据库、账号密码等连接信息
并测试连接、保存配置，供三个功能模块共用
"""
import logging
import os
import tkinter as tk
from tkinter import ttk, messagebox

from config.config_loader import load_config, CONFIG_PATH
from database import DatabaseConnector
from gui.check_indicator import create_check_images

logger = logging.getLogger("u8_tool.gui.db_dialog")


class DatabaseDialog(tk.Toplevel):
    """数据库连接配置对话框"""

    def __init__(self, parent, config, on_connected=None):
        super().__init__(parent)
        self.parent = parent
        self.config_data = config
        self.on_connected = on_connected  # 连接成功回调
        self.db = None  # 连接成功后的DatabaseConnector

        self.title("数据库连接设置")
        # 720x460: 高度加大，确保底部"测试连接/保存并连接/取消"按钮完整可见
        # （高DPI缩放下控件会等比放大，原360高度会截断按钮区）
        self.geometry("720x460")
        self.minsize(720, 460)
        # 允许调整大小，屏幕较小或缩放较大时可手动拖动查看全部控件
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._load_saved_config()

    # ---------------------------------------------------------------
    # 界面构建
    # ---------------------------------------------------------------
    def _build_ui(self):
        frame = ttk.Frame(self, padding=15)
        frame.grid(row=0, column=0, sticky="nsew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        # 标签列固定宽度，输入框从第1列开始，保证右边界对齐
        frame.columnconfigure(0, minsize=110)
        frame.columnconfigure(1, weight=1)
        # 行权重: 让按钮区行被推到底部且始终可见
        frame.rowconfigure(8, weight=1)

        # 服务器信息
        ttk.Label(frame, text="SQL Server 2008 R2 连接设置", font=("微软雅黑", 11, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        # 服务器
        ttk.Label(frame, text="服务器地址:").grid(row=1, column=0, sticky="w", pady=3)
        self.server_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.server_var, width=40).grid(
            row=1, column=1, sticky="we", pady=3)

        # 端口
        ttk.Label(frame, text="端口:").grid(row=2, column=0, sticky="w", pady=3)
        self.port_var = tk.StringVar(value="1433")
        ttk.Entry(frame, textvariable=self.port_var, width=40).grid(
            row=2, column=1, sticky="we", pady=3)

        # 数据库
        ttk.Label(frame, text="数据库名称:").grid(row=3, column=0, sticky="w", pady=3)
        self.db_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.db_var, width=40).grid(
            row=3, column=1, sticky="we", pady=3)

        # 用户名
        ttk.Label(frame, text="用户名:").grid(row=4, column=0, sticky="w", pady=3)
        self.user_var = tk.StringVar(value="sa")
        ttk.Entry(frame, textvariable=self.user_var, width=40).grid(
            row=4, column=1, sticky="we", pady=3)

        # 密码
        ttk.Label(frame, text="密码:").grid(row=5, column=0, sticky="w", pady=3)
        self.pwd_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.pwd_var, width=40, show="*").grid(
            row=5, column=1, sticky="we", pady=3)

        # Windows身份验证
        # 用大号自绘勾选框（clam主题下ttk复选框选中显示X，用户无法区分；
        # 用indicatoron=False + image/selectimage展示 未选中□/选中☑ 大图标）
        self.trusted_var = tk.BooleanVar(value=False)
        self._trusted_check_imgs = create_check_images()
        tk.Checkbutton(frame, text="使用Windows身份验证", variable=self.trusted_var,
                       image=self._trusted_check_imgs[0],
                       selectimage=self._trusted_check_imgs[1],
                       indicatoron=False, compound="left",
                       bg="#F0F2F5", activebackground="#F0F2F5",
                       fg="#333333", font=("微软雅黑", 9)).grid(
            row=6, column=1, sticky="w", pady=4)

        # 提示信息
        ttk.Label(frame, text="* 支持Win7/Win10/Win Server 2008 R2",
                  foreground="gray").grid(row=7, column=0, columnspan=2, sticky="w", pady=5)

        # 按钮区
        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=8, column=0, columnspan=2, sticky="e", pady=10)

        ttk.Button(btn_frame, text="测试连接", command=self.test_connection).pack(
            side="left", padx=5)
        ttk.Button(btn_frame, text="保存并连接", command=self.save_and_connect).pack(
            side="left", padx=5)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side="left", padx=5)

    # ---------------------------------------------------------------
    # 配置加载/保存
    # ---------------------------------------------------------------
    def _load_saved_config(self):
        """从配置文件加载上次保存的连接信息"""
        db_cfg = self.config_data.database
        self.server_var.set(db_cfg.get("server", "127.0.0.1"))
        self.port_var.set(str(db_cfg.get("port", 1433)))
        self.db_var.set(db_cfg.get("database", ""))
        self.user_var.set(db_cfg.get("username", "sa"))
        self.trusted_var.set(db_cfg.get("trusted_connection", False))

    def _save_to_config(self):
        """保存连接信息到配置文件"""
        try:
            config = load_config(CONFIG_PATH)
            db_cfg = config.database
            db_cfg["server"] = self.server_var.get().strip()
            db_cfg["port"] = int(self.port_var.get().strip() or 1433)
            db_cfg["database"] = self.db_var.get().strip()
            db_cfg["username"] = self.user_var.get().strip()
            db_cfg["password"] = self.pwd_var.get().strip()
            db_cfg["trusted_connection"] = self.trusted_var.get()

            import json
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(config._data, f, ensure_ascii=False, indent=2)
            logger.info("数据库连接配置已保存")
        except Exception as e:
            logger.warning("保存配置失败: %s", e)

    # ---------------------------------------------------------------
    # 连接测试
    # ---------------------------------------------------------------
    def _build_connector(self):
        """根据界面输入构建连接器（不连接）"""
        try:
            port = int(self.port_var.get().strip() or 1433)
        except ValueError:
            port = 1433
        return DatabaseConnector(
            server=self.server_var.get().strip(),
            port=port,
            database=self.db_var.get().strip(),
            username=self.user_var.get().strip(),
            password=self.pwd_var.get().strip(),
            trusted_connection=self.trusted_var.get(),
            timeout=5,
        )

    def test_connection(self):
        """测试数据库连接"""
        if not self._validate_input():
            return
        self.configure(cursor="wait")
        try:
            db = self._build_connector()
            db.connect()
            db.close()
            messagebox.showinfo("测试成功", "数据库连接成功！", parent=self)
        except Exception as e:
            messagebox.showerror("连接失败", str(e), parent=self)
        finally:
            self.configure(cursor="")

    def save_and_connect(self):
        """保存配置并建立连接"""
        if not self._validate_input():
            return
        self.configure(cursor="wait")
        try:
            self.db = self._build_connector()
            self.db.connect()
            self._save_to_config()
            if self.on_connected:
                self.on_connected(self.db)
            self.destroy()
        except Exception as e:
            messagebox.showerror("连接失败", str(e), parent=self)
        finally:
            self.configure(cursor="")

    def _validate_input(self):
        """校验输入是否完整"""
        if not self.server_var.get().strip():
            messagebox.showwarning("提示", "请输入服务器地址", parent=self)
            return False
        if not self.db_var.get().strip():
            messagebox.showwarning("提示", "请输入数据库名称", parent=self)
            return False
        if not self.trusted_var.get() and not self.user_var.get().strip():
            messagebox.showwarning("提示", "请输入用户名", parent=self)
            return False
        return True