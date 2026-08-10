# -*- coding: utf-8 -*-
"""
主窗口模块
==========

本模块实现了工具的主界面（tkinter 窗口），包含三个功能选项卡:

  功能1: 库存入库单.xls → 采购订单.xls 模板生成（不写库，手工导入）
  功能2: 发货单.xls → 销售订单.xls 模板生成（不写库，手工导入）
  功能3: 采购订单_填充.xls → 到货单直写库（需先连接数据库）

界面结构概览:
  ┌─────────────────────────────────────────────────────┐
  │ [数据库连接设置]  ● 已连接                           │  <- 顶部工具栏
  ├─────────────────────────────────────────────────────┤
  │ [功能1页签] [功能2页签] [功能3页签]                │  <- 主选项卡
  │                                                     │
  │  每个页签内: 文件选择 + 输出路径 + 执行按钮          │
  ├─────────────────────────────────────────────────────┤
  │ 运行日志区域（展示处理过程信息）                     │  <- 底部日志区
  └─────────────────────────────────────────────────────┘

技术要点:
  - 耗时业务处理（Excel转换/数据库写入）在线程中执行，
    避免阻塞界面（界面卡死）
  - 线程内不能直接操作 Tk 控件，通过 self.after(0, ...)
    将操作调度回主线程执行
  - 通过重写 ttk 样式实现三个功能页签的区别配色
"""
import logging
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config import load_config
from database import DatabaseConnector
from gui.db_dialog import DatabaseDialog
from services.purchase_order_service import PurchaseOrderService
from services.sales_order_service import SalesOrderService
from services.arrival_service import ArrivalService

# 获取本模块的日志器（日志会记录到 logs/u8_tool.log）
logger = logging.getLogger("u8_tool.gui.main")

# ttk 按钮样式枚举（下文 _setup_styles 中注册 "flat" 样式）
FLAT = "flat"


class MainWindow(tk.Tk):
    """
    工具主窗口（继承自 tk.Tk，即整个应用的主根窗口）

    职责:
      - 构建完整的三功能界面
      - 管理数据库连接状态
      - 调度后台线程执行业务处理
      - 展示运行日志
    """

    def __init__(self, config):
        """初始化主窗口"""
        super().__init__()
        self.config = config               # 程序配置对象（数据库/模板/输出路径等）
        self.db = None                     # 数据库连接器（连接成功后持有）

        self.title("用友U8二次开发工具 - 订单数据转换")
        # 窗口大小: 宽度1123、高度560（此前已多次加宽以适应更多内容）
        self.geometry("1123x560")
        self.minsize(1037, 500)

        # 搭建界面
        self._setup_styles()   # 配置全局配色样式（必须先于控件创建）
        self._build_ui()       # 构建所有界面控件

        # 启动时延迟200毫秒自动尝试用已保存配置连接数据库
        # （after 让主窗口先完成显示，再进行网络请求，体验更流畅）
        self.after(200, self._auto_connect)

    # ---------------------------------------------------------------
    # 界面构建
    # ---------------------------------------------------------------
    def _setup_styles(self):
        """
        设置界面配色样式（需在创建控件前调用）

        使用 ttk.Style 自定义各个控件的背景色/前景色/字体。
        """
        style = ttk.Style(self)
        try:
            # clam主题支持自定义背景色。
            # 注意: Windows 默认的 vista 主题会忽略大部分背景色设置，
            # 因此这里强制切换为 clam 主题（更利于自定义外观）。
            style.theme_use("clam")
        except tk.TclError:
            pass  # 切换失败时使用默认主题即可（不影响功能）

        # ---- 全局浅灰背景，保持界面清爽 ----
        style.configure("TFrame", background="#F0F2F5")
        style.configure("TLabel", background="#F0F2F5")
        style.configure("TLabelframe", background="#F0F2F5")
        style.configure("TLabelframe.Label", background="#F0F2F5")
        style.configure("TNotebook", background="#F0F2F5")
        style.configure("TNotebook.Tab", background="#DDE1E6",
                        padding=(14, 6), font=("微软雅黑", 9))

        # ---- 三个功能页签区别背景色（蓝色/绿色/橙色） ----
        # 页签级样式名: "Tab1.TNotebook.Tab" 等
        style.configure("Tab1.TNotebook.Tab", background="#C5DBFF",
                        font=("微软雅黑", 9, "bold"))
        style.configure("Tab2.TNotebook.Tab", background="#C8F0CE",
                        font=("微软雅黑", 9, "bold"))
        style.configure("Tab3.TNotebook.Tab", background="#FFDCC5",
                        font=("微软雅黑", 9, "bold"))
        # 页签选中状态的颜色
        style.map("Tab1.TNotebook.Tab", background=[("selected", "#E8F1FF")])
        style.map("Tab2.TNotebook.Tab", background=[("selected", "#E6F8EA")])
        style.map("Tab3.TNotebook.Tab", background=[("selected", "#FFF0E6")])

        # 整本 Notebook 主题色（Tk 不支持页签级样式时的降级配色，
        # 见 _build_ui 中 _per_tab_style_supported 检测逻辑）
        style.configure("Tab1.TNotebook", background="#DCE8FF")
        style.configure("Tab2.TNotebook", background="#DCF5E0")
        style.configure("Tab3.TNotebook", background="#FFE9D4")

        # ---- 各功能页顶部标题横幅（与页签主题色配套） ----
        style.configure("Banner1.TLabelframe", background="#C5DBFF")
        style.configure("Banner1.TLabelframe.Label",
                        background="#C5DBFF", foreground="#17428F",
                        font=("微软雅黑", 10, "bold"))
        style.configure("Banner2.TLabelframe", background="#C8F0CE")
        style.configure("Banner2.TLabelframe.Label",
                        background="#C8F0CE", foreground="#1B5E20",
                        font=("微软雅黑", 10, "bold"))
        style.configure("Banner3.TLabelframe", background="#FFDCC5")
        style.configure("Banner3.TLabelframe.Label",
                        background="#FFDCC5", foreground="#B35900",
                        font=("微软雅黑", 10, "bold"))

        # ---- 按钮配色 ----
        # 顶部蓝色按钮（数据库连接设置）
        style.configure("Top.TButton", background="#5B6CFF",
                        foreground="white", font=("微软雅黑", 9))
        style.map("Top.TButton",
                  background=[("active", "#4A5BEE"), ("disabled", "#B0B8FF")])

        # 灰色浏览按钮（文件选择"浏览..."）
        style.configure("Browse.TButton", background="#E3E6EB")
        style.map("Browse.TButton", background=[("active", "#D0D5DD")])

        # 功能1 蓝色执行按钮
        style.configure("Run1.TButton", background="#2979FF",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        style.map("Run1.TButton",
                  background=[("active", "#1E6FD9"), ("disabled", "#A9C7F5")])

        # 功能2 绿色执行按钮
        style.configure("Run2.TButton", background="#2E9E44",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        style.map("Run2.TButton",
                  background=[("active", "#268A39"), ("disabled", "#A8DDB4")])

        # 功能3 橙色执行按钮
        style.configure("Run3.TButton", background="#F57C00",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        style.map("Run3.TButton",
                  background=[("active", "#D96E00"), ("disabled", "#F7C08E")])

        # 红色危险按钮（撤销到货单写入）
        style.configure("Danger.TButton", background="#D32F2F",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        # disabled 状态需同时指定文字色:
        # clam主题下禁用按钮文字默认变灰，与浅色禁用背景几乎融为一体，
        # 故禁用时用深红文字保持可见对比
        style.map("Danger.TButton",
                  background=[("active", "#B71C1C"), ("disabled", "#F2B8B8")],
                  foreground=[("disabled", "#8B0000")])

    def _build_ui(self):
        """构建整个界面（工具栏 + 三个功能页 + 日志区）"""
        # ---- 顶部工具栏 ----
        toolbar = ttk.Frame(self, padding=(10, 8))
        toolbar.pack(fill="x")

        # 数据库连接设置按钮（打开连接配置对话框）
        ttk.Button(toolbar, text="数据库连接设置",
                   style="Top.TButton",
                   command=self.open_db_dialog).pack(side="left")
        # 连接状态标签（● 已连接 / ◎ 未连接）
        self.conn_status_label = ttk.Label(toolbar, text="◎ 未连接", foreground="red")
        self.conn_status_label.pack(side="left", padx=15)

        # ---- 主选项卡（三个功能页） ----
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)

        # 创建三个功能页容器
        self.tab1 = ttk.Frame(self.notebook, padding=10)
        self.tab2 = ttk.Frame(self.notebook, padding=10)
        self.tab3 = ttk.Frame(self.notebook, padding=10)

        # 将三个页签添加到选项卡中
        self.notebook.add(self.tab1, text="功能1: 入库单→采购订单模板")
        self.notebook.add(self.tab2, text="功能2: 发货单→销售订单模板")
        self.notebook.add(self.tab3, text="功能3: 采购订单_填充→到货单")

        # 为三个功能页签指定区别背景色
        # 高版本 Tk 支持页签级样式；Tk 8.6（Python 3.11 自带）不支持，
        # 降级为切换页签时整体切换 Notebook 主题色（见 _on_tab_changed）
        self._per_tab_style_supported = False
        try:
            self.notebook.tab(self.tab1, style="Tab1.TNotebook.Tab")
            self.notebook.tab(self.tab2, style="Tab2.TNotebook.Tab")
            self.notebook.tab(self.tab3, style="Tab3.TNotebook.Tab")
            self._per_tab_style_supported = True
        except tk.TclError:
            # 不支持页签级样式 → 整体切换 Notebook 主题色
            self.notebook.configure(style="Tab1.TNotebook")
            self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        # 构建三个功能页的具体内容
        self._build_tab1()
        self._build_tab2()
        self._build_tab3()

        # ---- 底部日志区 ----
        log_frame = ttk.LabelFrame(self, text=" 运行日志 ", padding=5)
        log_frame.pack(fill="both", expand=False, padx=8, pady=(0, 8))

        # 文本框（只读）展示日志；初始为禁用编辑状态
        self.log_text = tk.Text(log_frame, height=8, state="disabled",
                                font=("微软雅黑", 9))
        # 滚动条关联文本框
        log_scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        log_scroll.pack(side="right", fill="y")

    def _on_tab_changed(self, event):
        """
        页签切换时整体切换 Notebook 主题色。
        仅当 Tk 8.6 不支持页签级样式时启用（降级方案）。
        """
        if getattr(self, "_per_tab_style_supported", True):
            return  # 支持页签级样式则无需处理
        idx = self.notebook.index("current")  # 当前选中页签的索引
        styles = ["Tab1.TNotebook", "Tab2.TNotebook", "Tab3.TNotebook"]
        self.notebook.configure(style=styles[idx])

    # ---------------------------------------------------------------
    # 通用组件构建
    # ---------------------------------------------------------------
    def _build_file_selector(self, parent, row, label_text, var, btn_cmd):
        """
        构建文件选择行: 标签 + 路径输入框 + 浏览按钮

        参数:
            parent:     父容器
            row:        所在行号（grid布局）
            label_text: 标签文字（如 "库存入库单文件:"）
            var:        绑定路径的 StringVar 变量
            btn_cmd:    浏览按钮点击回调函数
        """
        ttk.Label(parent, text=label_text).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=var, width=55).grid(
            row=row, column=1, sticky="we", padx=5, pady=4)
        ttk.Button(parent, text="浏览...", style="Browse.TButton",
                   command=btn_cmd).grid(
            row=row, column=2, sticky="w", pady=4)

    def _build_filter_row(self, parent, row):
        """
        构建筛选说明行（当前版本固定展示"默认处理全部记录"）

        参数:
            parent: 父容器
            row:    所在行号
        """
        ttk.Label(parent, text="筛选条件:",
                  foreground="gray").grid(row=row, column=0, sticky="w", pady=2)
        ttk.Label(parent, text="（当前版本默认处理全部记录，高级筛选条件待配置）",
                  foreground="gray").grid(row=row, column=1, sticky="w", padx=5, pady=2)

    # ---------------------------------------------------------------
    # 功能1界面: 库存入库单 → 采购订单模板
    # ---------------------------------------------------------------
    def _build_tab1(self):
        """构建功能1界面"""
        tab = self.tab1
        # 第1列可拉伸（路径输入框随窗口宽度变化）
        tab.columnconfigure(1, weight=1)

        # 顶部标题横幅
        ttk.LabelFrame(tab, text=" 功能1：入库单→采购订单模板 ",
                       style="Banner1.TLabelframe", padding=6).grid(
            row=0, column=0, columnspan=3, sticky="we", pady=(0, 10))

        # 源文件选择（库存入库单.xls）
        self.tab1_file_var = tk.StringVar()
        self._build_file_selector(tab, 1, "库存入库单文件:", self.tab1_file_var,
                                  lambda: self._browse_excel("库存入库单", self.tab1_file_var))

        # 输出文件选择（生成的采购订单模板）
        self.tab1_out_var = tk.StringVar()
        self._build_file_selector(tab, 2, "输出采购订单模板:", self.tab1_out_var,
                                  lambda: self._browse_output("采购订单", self.tab1_out_var))

        # 筛选说明行
        self._build_filter_row(tab, 3)

        # 功能说明
        desc_frame = ttk.LabelFrame(tab, text=" 说明 ", padding=8)
        desc_frame.grid(row=4, column=0, columnspan=3, sticky="we", pady=8)
        ttk.Label(desc_frame, text=
            "流程: 选择库存入库单.xls → 自动筛选整理数据 → 填列采购订单.xls模板\n"
            "生成后通过用友导入工具手工导入账套（不直接写库）",
            foreground="gray", justify="left").pack(anchor="w")

        # 执行按钮
        ttk.Button(tab, text="执行转换", style="Run1.TButton",
                   command=self.run_tab1,
                   width=20).grid(row=5, column=1, sticky="w", padx=5, pady=10)

    # ---------------------------------------------------------------
    # 功能2界面: 发货单 → 销售订单模板
    # ---------------------------------------------------------------
    def _build_tab2(self):
        """构建功能2界面"""
        tab = self.tab2
        tab.columnconfigure(1, weight=1)

        ttk.LabelFrame(tab, text=" 功能2：发货单→销售订单模板 ",
                       style="Banner2.TLabelframe", padding=6).grid(
            row=0, column=0, columnspan=3, sticky="we", pady=(0, 10))

        # 源文件选择（发货单.xls）
        self.tab2_file_var = tk.StringVar()
        self._build_file_selector(tab, 1, "发货单文件:", self.tab2_file_var,
                                  lambda: self._browse_excel("发货单", self.tab2_file_var))

        # 输出文件选择（生成的销售订单文件）
        self.tab2_out_var = tk.StringVar()
        self._build_file_selector(tab, 2, "输出销售订单文件:", self.tab2_out_var,
                                  lambda: self._browse_output("销售订单", self.tab2_out_var))

        self._build_filter_row(tab, 3)

        desc_frame = ttk.LabelFrame(tab, text=" 说明 ", padding=8)
        desc_frame.grid(row=4, column=0, columnspan=3, sticky="we", pady=8)
        ttk.Label(desc_frame, text=
            "流程: 选择发货单.xls（只读提取，不修改源文件）→ 取每行记录指定列内容\n"
            "→ 增加记录填列到销售订单.xls模板副本，生成文件保存到 output 目录\n"
            "销售订单.xls模板文件与发货单.xls源文件均不会被修改覆盖\n"
            "生成后通过用友导入工具手工导入账套（不直接写库）",
            foreground="gray", justify="left").pack(anchor="w")

        ttk.Button(tab, text="执行转换", style="Run2.TButton",
                   command=self.run_tab2,
                   width=20).grid(row=5, column=1, sticky="w", padx=5, pady=10)

    # ---------------------------------------------------------------
    # 功能3界面: 采购订单_填充.xls → 到货单直写库
    # ---------------------------------------------------------------
    def _build_tab3(self):
        """构建功能3界面"""
        tab = self.tab3
        tab.columnconfigure(1, weight=1)

        ttk.LabelFrame(tab, text=" 功能3：采购订单_填充→到货单 ",
                       style="Banner3.TLabelframe", padding=6).grid(
            row=0, column=0, columnspan=3, sticky="we", pady=(0, 10))

        # 源文件选择（功能1生成的采购订单_填充.xls）
        self.tab3_file_var = tk.StringVar()
        self._build_file_selector(tab, 1, "采购订单_填充文件:", self.tab3_file_var,
                                  lambda: self._browse_excel("采购订单_填充", self.tab3_file_var))

        # 数据库连接状态标签（随连接状态动态更新）
        self.tab3_db_status = ttk.Label(tab, text="数据库: 未连接", foreground="red")
        self.tab3_db_status.grid(row=2, column=1, sticky="w", padx=5, pady=2)

        # "撤销上次写入"按钮（回滚最近一次成功写入的到货单记录）
        # 初始为禁用状态，成功写库后启用
        self.tab3_rollback_btn = ttk.Button(
            tab, text="撤销上次到货单写入", style="Danger.TButton",
            command=self.rollback_tab3,
            state="disabled", width=24)
        self.tab3_rollback_btn.grid(row=3, column=1, sticky="w", padx=5, pady=4)

        desc_frame = ttk.LabelFrame(tab, text=" 说明 ", padding=8)
        desc_frame.grid(row=4, column=0, columnspan=3, sticky="we", pady=8)
        ttk.Label(desc_frame, text=
            "流程: 选择功能1生成的采购订单_填充.xls → 读取整理数据\n"
            "→ 向账套数据库写入到货单记录（主表PU_ArrivalVouch + 子表PU_ArrivalVouchs）\n"
            "写入全程在数据库事务中执行，任一步失败自动整体回滚\n"
            "撤销按钮: 删除最近一次成功写入的到货单（需数据库已连接）\n"
            "注意: 写入到货单前必须先连接数据库",
            foreground="gray", justify="left").pack(anchor="w")

        ttk.Button(tab, text="执行生成到货单", style="Run3.TButton",
                   command=self.run_tab3,
                   width=24).grid(row=5, column=1, sticky="w", padx=5, pady=10)

    # ---------------------------------------------------------------
    # 文件选择对话框
    # ---------------------------------------------------------------
    def _browse_excel(self, title, var):
        """
        弹出文件选择对话框，选择 .xls 文件。

        参数:
            title: 对话框标题（如 "选择库存入库单.xls文件"）
            var:   选中的路径写入的 StringVar
        """
        path = filedialog.askopenfilename(
            title=f"选择{title}.xls文件",
            filetypes=[("Excel 97-2003", "*.xls"), ("所有文件", "*.*")]
        )
        if path:
            var.set(path)  # 将路径写入输入框

    def _browse_output(self, title, var):
        """
        弹出保存对话框，选择输出文件保存路径。

        参数:
            title: 对话框标题（如 "保存采购订单模板"）
            var:   保存路径写入的 StringVar
        """
        path = filedialog.asksaveasfilename(
            title=f"保存{title}模板",
            defaultextension=".xls",
            filetypes=[("Excel 97-2003", "*.xls")]
        )
        if path:
            var.set(path)

    # ---------------------------------------------------------------
    # 数据库连接
    # ---------------------------------------------------------------
    def open_db_dialog(self):
        """打开数据库连接配置对话框（模态窗口）"""
        # DatabaseDialog 为模态（grab_set），关闭后通过 on_connected 回调处理结果
        DatabaseDialog(self, self.config, on_connected=self._on_connected)

    def _auto_connect(self):
        """
        使用已保存的配置自动尝试连接数据库（窗口启动后调用）。

        流程:
          1. 读取配置中的数据库连接信息
          2. 配置不完整（无服务器/数据库名）则直接返回
          3. 尝试建立连接；成功则更新界面状态，失败则提示用户手动配置
        """
        cfg = self.config.database
        # 配置不完整时跳过自动连接
        if not cfg.get("server") or not cfg.get("database"):
            return
        try:
            # 根据配置创建连接器
            # 注意: 必须把配置中的 driver 字段传给连接器，
            # 否则会走自动探测优先选用别的驱动（如 Native Client 11.0）
            db = DatabaseConnector(
                server=cfg.get("server", ""),
                port=cfg.get("port", 1433),
                database=cfg.get("database", ""),
                username=cfg.get("username", "sa"),
                password=cfg.get("password", ""),
                trusted_connection=cfg.get("trusted_connection", False),
                driver=cfg.get("driver"),  # 使用配置中指定的 ODBC 驱动
            )
            db.connect()          # 建立连接
            self._on_connected(db)  # 更新界面状态
        except Exception as e:
            # 自动连接失败：记录日志并提示用户手动配置
            logger.info("自动连接失败: %s", e)
            self._update_conn_status(False)
            self.append_log(
                f"自动连接失败: {e}\n"
                "请点击顶部\"数据库连接设置\"，检查并输入正确的连接信息后点击\"保存并连接\"")

    def _on_connected(self, db):
        """
        连接成功回调（供对话框与自动连接调用）。

        参数:
            db: 已连接的 DatabaseConnector 实例
        """
        self.db = db                    # 保存连接器供后续业务使用
        self._update_conn_status(True)  # 顶部状态置为已连接
        self.append_log(f"数据库连接成功: {db.server}/{db.database}")
        # 功能3页签内的数据库状态同步更新
        self.tab3_db_status.config(
            text=f"数据库: 已连接 {db.server}/{db.database}", foreground="green")

    def _update_conn_status(self, connected):
        """更新顶部连接状态标签"""
        if connected:
            self.conn_status_label.config(text="● 已连接", foreground="green")
        else:
            self.conn_status_label.config(text="◎ 未连接", foreground="red")

    # ---------------------------------------------------------------
    # 日志显示
    # ---------------------------------------------------------------
    def append_log(self, message):
        """
        向底部日志区追加一行带时间戳的日志。

        参数:
            message: 日志内容字符串
        """
        self.log_text.config(state="normal")   # 临时允许编辑
        from datetime import datetime as _dt
        ts = _dt.now().strftime("%H:%M:%S")    # 当前时间（时:分:秒）
        self.log_text.insert("end", f"[{ts}] {message}\n")  # 追加
        self.log_text.see("end")               # 滚动到底部，显示最新日志
        self.log_text.config(state="disabled") # 恢复只读

    # ---------------------------------------------------------------
    # 功能执行（入口方法）
    # ---------------------------------------------------------------
    def run_tab1(self):
        """功能1入口：校验输入后启动后台处理"""
        source = self.tab1_file_var.get().strip()
        if not source:
            messagebox.showwarning("提示", "请选择库存入库单.xls文件")
            return
        if not os.path.exists(source):
            messagebox.showwarning("提示", "所选文件不存在")
            return
        out = self.tab1_out_var.get().strip() or None  # 输出路径（可选）
        self._run_async(self._do_tab1, source, out)    # 后台执行

    def run_tab2(self):
        """功能2入口：校验输入后启动后台处理"""
        source = self.tab2_file_var.get().strip()
        if not source:
            messagebox.showwarning("提示", "请选择发货单.xls文件")
            return
        if not os.path.exists(source):
            messagebox.showwarning("提示", "所选文件不存在")
            return
        out = self.tab2_out_var.get().strip() or None
        self._run_async(self._do_tab2, source, out)

    def run_tab3(self):
        """功能3入口：校验输入与数据库连接后启动后台处理"""
        source = self.tab3_file_var.get().strip()
        if not source:
            messagebox.showwarning("提示", "请选择采购订单_填充.xls文件（功能1生成的采购订单模板）")
            return
        if not os.path.exists(source):
            messagebox.showwarning("提示", "所选文件不存在")
            return
        # 写库时必须已连接数据库
        if self.db is None:
            messagebox.showwarning("提示", "请先连接数据库（点击顶部“数据库连接设置”）")
            return
        self._run_async(self._do_tab3, source)

    def _run_async(self, func, *args):
        """
        在后台线程中执行任务，避免阻塞界面。

        参数:
            func: 要在线程中执行的函数
            *args: 传给 func 的参数

        说明:
          - 耗时操作（Excel读写/数据库写入）在线程中执行
          - 线程内出现异常时，通过 self.after(0, ...) 弹窗提示
          - 注意: 线程内不能直接操作 Tk 控件
        """
        def worker():
            try:
                func(*args)  # 执行实际业务
            except Exception as e:
                logger.exception("任务执行失败")
                err_msg = str(e)
                # 用默认参数绑定异常信息，避免 lambda 闭包引用已释放的异常变量
                self.after(0, lambda m=err_msg: messagebox.showerror("执行失败", m))

        # 启动守护线程（daemon=True: 主窗口关闭时线程自动结束，不阻塞程序退出）
        threading.Thread(target=worker, daemon=True).start()

    # ---------------------------------------------------------------
    # 实际业务处理（在线程中运行）
    # ---------------------------------------------------------------
    def _do_tab1(self, source, out):
        """功能1实际处理：调用 PurchaseOrderService 完成转换"""
        self.append_log("功能1：开始处理库存入库单 → 采购订单模板...")
        service = PurchaseOrderService(self.config)  # 创建服务
        out_path, count, skip = service.generate(source, out)  # 执行转换
        # 构建提示信息（若有不合规记录被跳过则显示）
        skip_msg = f"\n跳过数量不为正数(<=0)的不合规记录 {skip} 条" if skip else ""
        # 用 after(0, ...) 回到主线程弹窗（线程中不能直接弹窗）
        self.after(0, lambda: messagebox.showinfo(
            "完成", f"已生成采购订单模板: {out_path}\n共 {count} 条记录{skip_msg}"))
        self.append_log(f"功能1完成：{out_path}（{count}条{skip_msg}）")

    def _do_tab2(self, source, out):
        """功能2实际处理：调用 SalesOrderService 完成转换"""
        self.append_log("功能2：开始处理发货单 → 销售订单模板...")
        service = SalesOrderService(self.config, db_connector=self.db)  # 传入数据库连接（用于客户名称查询）
        out_path, count, skip = service.generate(source, out)
        skip_msg = f"\n舍弃退货标志=1的记录 {skip} 条" if skip else ""
        self.after(0, lambda: messagebox.showinfo(
            "完成", f"已生成销售订单文件: {out_path}\n共 {count} 条记录{skip_msg}"))
        self.append_log(f"功能2完成：{out_path}（{count}条{skip_msg}）")

    def _do_tab3(self, source):
        """功能3实际处理：调用 ArrivalService 写入到货单"""
        self.append_log("功能3：开始处理采购订单_填充.xls → 写到货单...")
        service = ArrivalService(self.config, db_connector=self.db)
        out_path, count, db_count = service.generate(source, write_db=True)

        # 写库成功后启用"撤销上次写入"按钮
        if db_count > 0:
            self.after(0, lambda: self.tab3_rollback_btn.config(state="normal"))

        self.after(0, lambda: messagebox.showinfo(
            "完成", f"数据源: {out_path}\n共 {count} 条记录\n"
                    f"写入到货单: {db_count} 条"))
        self.append_log(f"功能3完成：源文件 {out_path}（{count}条）")

    # ---------------------------------------------------------------
    # 撤销上次到货单写入（手动回滚）
    # ---------------------------------------------------------------
    def rollback_tab3(self):
        """
        撤销最近一次成功写入的到货单记录（用户点击"撤销"按钮触发）。

        流程:
          1. 检查数据库是否已连接
          2. 弹出二次确认对话框（删除操作不可恢复）
          3. 确认后在线程中执行删除
        """
        if self.db is None:
            messagebox.showwarning("提示", "请先连接数据库")
            return
        # 二次确认，避免误操作
        if not messagebox.askyesno(
                "确认撤销",
                "将删除最近一次写入的到货单记录（主表/子表/收发记录）。\n"
                "此操作不可恢复，确定继续吗？"):
            return
        self._run_async(self._do_rollback_tab3)  # 后台执行

    def _do_rollback_tab3(self):
        """在线程中执行撤销操作"""
        self.append_log("撤销上次到货单写入：开始...")
        try:
            service = ArrivalService(self.config, db_connector=self.db)
            deleted = service.rollback_last_write()  # 执行删除
            self.after(0, lambda: messagebox.showinfo(
                "完成", f"已撤销 {deleted} 条到货单记录"))
            self.after(0, lambda: self.tab3_rollback_btn.config(state="disabled"))
            self.append_log(f"撤销完成：删除 {deleted} 条到货单")
        except NotImplementedError:
            # 撤销功能尚未实现（会通过异常提示）
            self.after(0, lambda: messagebox.showinfo(
                "提示", "撤销功能待到货单SQL实现后可用"))
            self.append_log("撤销功能暂未实现（待U8到货单表结构确认）")
        except Exception as e:
            logger.exception("撤销到货单失败")
            self.after(0, lambda: messagebox.showerror("撤销失败", str(e)))


def run_app(config_path=None):
    """
    启动主窗口（程序 GUI 入口函数）。

    参数:
        config_path: 配置文件路径；为 None 时使用默认配置（自动创建）

    流程:
      1. 初始化日志系统
      2. 加载程序配置
      3. 创建并运行主窗口（进入 tk 事件循环）
    """
    from config.logging_config import setup_logging
    setup_logging()  # 初始化日志（写入 logs/u8_tool.log）

    # 加载配置（有自定义路径则使用之，否则使用默认配置）
    cfg = load_config(config_path) if config_path else load_config()

    app = MainWindow(cfg)   # 创建主窗口
    app.mainloop()          # 进入 tkinter 事件循环（直到窗口关闭）