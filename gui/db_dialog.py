# -*- coding: utf-8 -*-
"""
数据库连接对话框模块
====================

本模块实现"数据库连接设置"对话框，用于让用户输入连接
SQL Server 2008 R2 账套所需的各类信息:

  - 服务器地址（含端口）
  - 数据库名称（如 UFDATA_269_2017）
  - 用户名 / 密码（SQL 身份验证）
  - Windows 身份验证开关

主要功能:
  1. 测试连接: 按当前输入尝试连接数据库，仅测试不保存
  2. 保存并连接: 保存配置到 settings.json 并建立连接，
     连接成功后通过回调通知主窗口
  3. 自动回填: 打开对话框时自动加载上次保存的配置，方便快速修改

界面结构:
  ┌──────────────────────────────────────────────┐
  │  SQL Server 2008 R2 连接设置                  │
  │  服务器地址:  [________________________]      │
  │  端口:        [________1433__________]        │
  │  数据库名称:  [________________________]      │
  │  用户名:      [________sa____________]        │
  │  密码:        [********______________]        │
  │  [x] 使用Windows身份验证                      │
  │  * 支持Win7/Win10/Win Server 2008 R2          │
  │                        [测试连接][保存并连接][取消] │
  └──────────────────────────────────────────────┘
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
    """
    数据库连接配置对话框（模态窗口，弹出后阻塞主窗口操作）

    参数:
        parent:       父窗口（主窗口 MainWindow 实例）
        config:       程序配置对象（用于回填上次保存的配置）
        on_connected: 连接成功后的回调函数（接收 DatabaseConnector 实例）
    """

    def __init__(self, parent, config, on_connected=None):
        super().__init__(parent)
        self.parent = parent
        self.config_data = config           # 配置对象（仅用于读取数据库配置回填）
        self.on_connected = on_connected    # 连接成功回调
        self.db = None                      # 连接成功后的 DatabaseConnector
        self._driver = ""                   # 配置中指定的 ODBC 驱动名（_load_saved_config 中回填）

        self.title("数据库连接设置")
        # 720x460: 高度加大，确保底部"测试连接/保存并连接/取消"按钮完整可见
        # （高DPI缩放下控件会等比放大，原360高度会截断按钮区）
        self.geometry("720x460")
        self.minsize(720, 460)
        # 允许调整大小，屏幕较小或缩放较大时可手动拖动查看全部控件
        self.resizable(True, True)
        self.transient(parent)   # 设置父窗口关系（对话框始终显示在父窗口之上）
        self.grab_set()          # 模态：阻断父窗口操作，必须关闭本对话框才能继续

        self._build_ui()              # 构建界面
        self._load_saved_config()     # 回填上次保存的配置

    # ---------------------------------------------------------------
    # 界面构建
    # ---------------------------------------------------------------
    def _build_ui(self):
        """构建对话框界面"""
        frame = ttk.Frame(self, padding=15)
        frame.grid(row=0, column=0, sticky="nsew")
        # 让主窗口网格可以随窗体缩放
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        # 标签列固定宽度，输入框从第1列开始，保证右边界对齐
        frame.columnconfigure(0, minsize=110)
        frame.columnconfigure(1, weight=1)
        # 行权重: 让按钮区行被推到底部且始终可见
        frame.rowconfigure(8, weight=1)

        # 标题
        ttk.Label(frame, text="SQL Server 2008 R2 连接设置", font=("微软雅黑", 11, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        # 服务器地址输入框
        ttk.Label(frame, text="服务器地址:").grid(row=1, column=0, sticky="w", pady=3)
        self.server_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.server_var, width=40).grid(
            row=1, column=1, sticky="we", pady=3)

        # 端口输入框（默认 1433）
        ttk.Label(frame, text="端口:").grid(row=2, column=0, sticky="w", pady=3)
        self.port_var = tk.StringVar(value="1433")
        ttk.Entry(frame, textvariable=self.port_var, width=40).grid(
            row=2, column=1, sticky="we", pady=3)

        # 数据库名称输入框
        ttk.Label(frame, text="数据库名称:").grid(row=3, column=0, sticky="w", pady=3)
        self.db_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.db_var, width=40).grid(
            row=3, column=1, sticky="we", pady=3)

        # 用户名输入框（默认 sa）
        ttk.Label(frame, text="用户名:").grid(row=4, column=0, sticky="w", pady=3)
        self.user_var = tk.StringVar(value="sa")
        ttk.Entry(frame, textvariable=self.user_var, width=40).grid(
            row=4, column=1, sticky="we", pady=3)

        # 密码输入框（掩码显示）
        ttk.Label(frame, text="密码:").grid(row=5, column=0, sticky="w", pady=3)
        self.pwd_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.pwd_var, width=40, show="*").grid(
            row=5, column=1, sticky="we", pady=3)

        # Windows 身份验证复选框
        # 说明: clam主题下 ttk 复选框选中显示为 X，用户无法区分选中/未选中，
        # 因此用大号自绘勾选框（indicatoron=False + image/selectimage）
        # 展示 未选中□/选中☑ 的大图标（见 gui/check_indicator.py）
        self.trusted_var = tk.BooleanVar(value=False)
        self._trusted_check_imgs = create_check_images()
        tk.Checkbutton(frame, text="使用Windows身份验证", variable=self.trusted_var,
                       image=self._trusted_check_imgs[0],
                       selectimage=self._trusted_check_imgs[1],
                       indicatoron=False, compound="left",
                       bg="#F0F2F5", activebackground="#F0F2F5",
                       fg="#333333", font=("微软雅黑", 9)).grid(
            row=6, column=1, sticky="w", pady=4)

        # 底部提示信息
        ttk.Label(frame, text="* 支持Win7/Win10/Win Server 2008 R2",
                  foreground="gray").grid(row=7, column=0, columnspan=2, sticky="w", pady=5)

        # 按钮区（测试连接 / 保存并连接 / 取消）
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
        """
        从配置文件加载上次保存的连接信息并回填到输入框。
        """
        db_cfg = self.config_data.database
        self.server_var.set(db_cfg.get("server", "127.0.0.1"))   # 默认本机
        self.port_var.set(str(db_cfg.get("port", 1433)))          # 默认1433
        self.db_var.set(db_cfg.get("database", ""))
        self.user_var.set(db_cfg.get("username", "sa"))
        self.trusted_var.set(db_cfg.get("trusted_connection", False))
        # 保存配置中指定的 ODBC 驱动（如 "SQL Server Native Client 10.0"），
        # 供 _build_connector 构建连接器时使用，避免自动探测选中别的驱动
        self._driver = db_cfg.get("driver") or ""
        # 注意: 出于安全考虑，密码不回填，每次需重新输入

    def _save_to_config(self):
        """
        将当前界面输入保存到配置文件（settings.json）。

        说明:
          密码也一并保存，以便下次启动自动连接时使用。
          此操作覆盖整个配置文件（保留原有其他配置节点）。
        """
        try:
            # 重新加载配置，获取完整配置结构
            config = load_config(CONFIG_PATH)
            db_cfg = config.database
            # 将界面输入写入配置字典
            db_cfg["server"] = self.server_var.get().strip()
            db_cfg["port"] = int(self.port_var.get().strip() or 1433)
            db_cfg["database"] = self.db_var.get().strip()
            db_cfg["username"] = self.user_var.get().strip()
            db_cfg["password"] = self.pwd_var.get().strip()
            db_cfg["trusted_connection"] = self.trusted_var.get()
            # 保留配置中已有的 driver（对话框界面当前不提供手动修改入口）
            # 注意: 不要用 self._driver 覆盖，避免把有效驱动名误清空

            # 写回 JSON 文件（UTF-8 编码 + 缩进，保证中文与可读性）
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
        """
        根据界面当前输入构建连接器对象（不立即连接）。

        返回:
            DatabaseConnector 实例

        说明:
          端口输入非法时自动回退到默认值 1433。
          驱动名使用配置中保存的值（默认留空，由连接器自动探测）。
        """
        try:
            port = int(self.port_var.get().strip() or 1433)
        except ValueError:
            port = 1433   # 端口不是数字时使用默认值
        return DatabaseConnector(
            server=self.server_var.get().strip(),
            port=port,
            database=self.db_var.get().strip(),
            username=self.user_var.get().strip(),
            password=self.pwd_var.get().strip(),
            trusted_connection=self.trusted_var.get(),
            timeout=5,     # 连接超时5秒，避免长时间卡顿
            # 使用配置中保存的 ODBC 驱动（若为空则由连接器自动探测）
            driver=getattr(self, "_driver", None) or None,
        )

    def test_connection(self):
        """
        测试数据库连接（仅测试，不保存配置、不建立持久连接）。

        流程:
          1. 校验输入完整性
          2. 构建连接器并尝试连接
          3. 连接成功则弹出成功提示；失败则弹出错误提示（含中文排查建议）
        """
        if not self._validate_input():
            return
        self.configure(cursor="wait")   # 鼠标变为等待状态，提示用户正在测试
        try:
            db = self._build_connector()
            db.connect()
            db.close()                  # 测试完成后立即关闭（只验证连通性）
            messagebox.showinfo("测试成功", "数据库连接成功！", parent=self)
        except Exception as e:
            messagebox.showerror("连接失败", str(e), parent=self)  # 展示带排查建议的错误
        finally:
            self.configure(cursor="")   # 恢复鼠标样式

    def save_and_connect(self):
        """
        保存配置并建立连接（点击"保存并连接"触发）。

        流程:
          1. 校验输入完整性
          2. 构建连接器并连接
          3. 连接成功后保存配置到 settings.json
          4. 调用 on_connected 回调通知主窗口
          5. 关闭对话框
        """
        if not self._validate_input():
            return
        self.configure(cursor="wait")
        try:
            self.db = self._build_connector()
            self.db.connect()                    # 建立连接
            self._save_to_config()               # 保存配置（连接成功才保存）
            if self.on_connected:
                self.on_connected(self.db)       # 通知主窗口连接成功
            self.destroy()                       # 关闭对话框
        except Exception as e:
            messagebox.showerror("连接失败", str(e), parent=self)
        finally:
            self.configure(cursor="")

    def _validate_input(self):
        """
        校验输入是否完整（提交前检查）。

        返回:
            bool: True=输入合法可提交；False=输入不完整（已弹出提示）
        """
        if not self.server_var.get().strip():
            messagebox.showwarning("提示", "请输入服务器地址", parent=self)
            return False
        if not self.db_var.get().strip():
            messagebox.showwarning("提示", "请输入数据库名称", parent=self)
            return False
        # 非 Windows 身份验证时必须填写用户名
        if not self.trusted_var.get() and not self.user_var.get().strip():
            messagebox.showwarning("提示", "请输入用户名", parent=self)
            return False
        return True