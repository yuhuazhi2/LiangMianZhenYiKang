# -*- coding: utf-8 -*-
"""
主窗口 - 包含三个功能选项卡:
  功能1: 库存入库单 → 采购订单模板
  功能2: 发货单 → 销售订单模板
  功能3: 库存入库单 → 采购订单模板 + 直写到货单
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
from gui.check_indicator import create_check_images

logger = logging.getLogger("u8_tool.gui.main")

FLAT = "flat"

class MainWindow(tk.Tk):
    """工具主窗口"""

    def __init__(self, config):
        super().__init__()
        self.config = config
        self.db = None  # 数据库连接器（连接成功后持有）

        self.title("用友U8二次开发工具 - 订单数据转换")
        # 宽度再次增加20%: 936 → 1123
        self.geometry("1123x560")
        self.minsize(1037, 500)

        self._setup_styles()
        self._build_ui()

        # 启动时默认尝试用已保存配置连接数据库
        self.after(200, self._auto_connect)

    # ---------------------------------------------------------------
    # 界面构建
    # ---------------------------------------------------------------
    def _setup_styles(self):
        """设置界面配色样式（需在创建控件前调用）"""
        style = ttk.Style(self)
        try:
            # clam主题支持自定义背景色（默认vista主题会忽略背景色设置）
            style.theme_use("clam")
        except tk.TclError:
            pass

        # 全局浅灰背景，保持界面清爽
        style.configure("TFrame", background="#F0F2F5")
        style.configure("TLabel", background="#F0F2F5")
        style.configure("TLabelframe", background="#F0F2F5")
        style.configure("TLabelframe.Label", background="#F0F2F5")
        style.configure("TNotebook", background="#F0F2F5")
        style.configure("TNotebook.Tab", background="#DDE1E6",
                        padding=(14, 6), font=("微软雅黑", 9))

        # 三个功能页签区别背景色
        style.configure("Tab1.TNotebook.Tab", background="#C5DBFF",
                        font=("微软雅黑", 9, "bold"))
        style.configure("Tab2.TNotebook.Tab", background="#C8F0CE",
                        font=("微软雅黑", 9, "bold"))
        style.configure("Tab3.TNotebook.Tab", background="#FFDCC5",
                        font=("微软雅黑", 9, "bold"))
        style.map("Tab1.TNotebook.Tab", background=[("selected", "#E8F1FF")])
        style.map("Tab2.TNotebook.Tab", background=[("selected", "#E6F8EA")])
        style.map("Tab3.TNotebook.Tab", background=[("selected", "#FFF0E6")])

        # 整本Notebook主题色（Tk不支持页签级样式时的降级配色）
        style.configure("Tab1.TNotebook", background="#DCE8FF")
        style.configure("Tab2.TNotebook", background="#DCF5E0")
        style.configure("Tab3.TNotebook", background="#FFE9D4")

        # 各功能页顶部标题横幅（与页签主题色配套，直观区分三个功能页）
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

        # 按钮配色
        style.configure("Top.TButton", background="#5B6CFF",
                        foreground="white", font=("微软雅黑", 9))
        style.map("Top.TButton",
                  background=[("active", "#4A5BEE"), ("disabled", "#B0B8FF")])

        style.configure("Browse.TButton", background="#E3E6EB")
        style.map("Browse.TButton", background=[("active", "#D0D5DD")])

        style.configure("Run1.TButton", background="#2979FF",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        style.map("Run1.TButton",
                  background=[("active", "#1E6FD9"), ("disabled", "#A9C7F5")])

        style.configure("Run2.TButton", background="#2E9E44",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        style.map("Run2.TButton",
                  background=[("active", "#268A39"), ("disabled", "#A8DDB4")])

        style.configure("Run3.TButton", background="#F57C00",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        style.map("Run3.TButton",
                  background=[("active", "#D96E00"), ("disabled", "#F7C08E")])

        style.configure("Danger.TButton", background="#D32F2F",
                        foreground="white", font=("微软雅黑", 9, "bold"))
        # disabled 状态需同时指定文字色：clam主题下禁用按钮文字默认变灰，
        # 与浅色禁用背景几乎融为一体导致看不清，故禁用时用深红文字保持对比
        style.map("Danger.TButton",
                  background=[("active", "#B71C1C"), ("disabled", "#F2B8B8")],
                  foreground=[("disabled", "#8B0000")])

    def _build_ui(self):
        # 顶部工具栏
        toolbar = ttk.Frame(self, padding=(10, 8))
        toolbar.pack(fill="x")

        ttk.Button(toolbar, text="数据库连接设置",
                   style="Top.TButton",
                   command=self.open_db_dialog).pack(side="left")
        self.conn_status_label = ttk.Label(toolbar, text="◎ 未连接", foreground="red")
        self.conn_status_label.pack(side="left", padx=15)

        # 主选项卡
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)

        # 三个功能页
        self.tab1 = ttk.Frame(self.notebook, padding=10)
        self.tab2 = ttk.Frame(self.notebook, padding=10)
        self.tab3 = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab1, text="功能1: 入库单→采购订单模板")
        self.notebook.add(self.tab2, text="功能2: 发货单→销售订单模板")
        self.notebook.add(self.tab3, text="功能3: 入库单→采购订单+到货单")

        # 为三个功能页签指定区别背景色
        # 高版本Tk支持页签级style；Tk 8.6（Python 3.11自带）不支持，
        # 降级为切换页签时整体切换Notebook主题色
        self._per_tab_style_supported = False
        try:
            self.notebook.tab(self.tab1, style="Tab1.TNotebook.Tab")
            self.notebook.tab(self.tab2, style="Tab2.TNotebook.Tab")
            self.notebook.tab(self.tab3, style="Tab3.TNotebook.Tab")
            self._per_tab_style_supported = True
        except tk.TclError:
            self.notebook.configure(style="Tab1.TNotebook")
            self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        self._build_tab1()
        self._build_tab2()
        self._build_tab3()

        # 底部日志区
        log_frame = ttk.LabelFrame(self, text=" 运行日志 ", padding=5)
        log_frame.pack(fill="both", expand=False, padx=8, pady=(0, 8))

        self.log_text = tk.Text(log_frame, height=8, state="disabled",
                                font=("微软雅黑", 9))
        log_scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        log_scroll.pack(side="right", fill="y")

    def _on_tab_changed(self, event):
        """页签切换时整体切换Notebook主题色（Tk 8.6不支持页签级样式时的降级方案）"""
        if getattr(self, "_per_tab_style_supported", True):
            return
        idx = self.notebook.index("current")
        styles = ["Tab1.TNotebook", "Tab2.TNotebook", "Tab3.TNotebook"]
        self.notebook.configure(style=styles[idx])

    # ---------------------------------------------------------------
    # 通用组件构建
    # ---------------------------------------------------------------
    def _build_file_selector(self, parent, row, label_text, var, btn_cmd):
        """构建文件选择行: 标签 + 路径输入框 + 浏览按钮"""
        ttk.Label(parent, text=label_text).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=var, width=55).grid(
            row=row, column=1, sticky="we", padx=5, pady=4)
        ttk.Button(parent, text="浏览...", style="Browse.TButton",
                   command=btn_cmd).grid(
            row=row, column=2, sticky="w", pady=4)

    def _build_filter_row(self, parent, row):
        """构建筛选说明行"""
        ttk.Label(parent, text="筛选条件:",
                  foreground="gray").grid(row=row, column=0, sticky="w", pady=2)
        ttk.Label(parent, text="（当前版本默认处理全部记录，高级筛选条件待配置）",
                  foreground="gray").grid(row=row, column=1, sticky="w", padx=5, pady=2)

    # ---------------------------------------------------------------
    # 功能1界面: 库存入库单 → 采购订单模板
    # ---------------------------------------------------------------
    def _build_tab1(self):
        tab = self.tab1
        tab.columnconfigure(1, weight=1)

        ttk.LabelFrame(tab, text=" 功能1：入库单→采购订单模板 ",
                       style="Banner1.TLabelframe", padding=6).grid(
            row=0, column=0, columnspan=3, sticky="we", pady=(0, 10))

        self.tab1_file_var = tk.StringVar()
        self._build_file_selector(tab, 1, "库存入库单文件:", self.tab1_file_var,
                                  lambda: self._browse_excel("库存入库单", self.tab1_file_var))

        self.tab1_out_var = tk.StringVar()
        self._build_file_selector(tab, 2, "输出采购订单模板:", self.tab1_out_var,
                                  lambda: self._browse_output("采购订单", self.tab1_out_var))

        self._build_filter_row(tab, 3)

        desc_frame = ttk.LabelFrame(tab, text=" 说明 ", padding=8)
        desc_frame.grid(row=4, column=0, columnspan=3, sticky="we", pady=8)
        ttk.Label(desc_frame, text=
            "流程: 选择库存入库单.xls → 自动筛选整理数据 → 填列采购订单.xls模板\n"
            "生成后通过用友导入工具手工导入账套（不直接写库）",
            foreground="gray", justify="left").pack(anchor="w")

        ttk.Button(tab, text="执行转换", style="Run1.TButton",
                   command=self.run_tab1,
                   width=20).grid(row=5, column=1, sticky="w", padx=5, pady=10)

    # ---------------------------------------------------------------
    # 功能2界面: 发货单 → 销售订单模板
    # ---------------------------------------------------------------
    def _build_tab2(self):
        tab = self.tab2
        tab.columnconfigure(1, weight=1)

        ttk.LabelFrame(tab, text=" 功能2：发货单→销售订单模板 ",
                       style="Banner2.TLabelframe", padding=6).grid(
            row=0, column=0, columnspan=3, sticky="we", pady=(0, 10))

        self.tab2_file_var = tk.StringVar()
        self._build_file_selector(tab, 1, "发货单文件:", self.tab2_file_var,
                                  lambda: self._browse_excel("发货单", self.tab2_file_var))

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
    # 功能3界面: 库存入库单 → 采购订单模板 + 直写到货单
    # ---------------------------------------------------------------
    def _build_tab3(self):
        tab = self.tab3
        tab.columnconfigure(1, weight=1)

        ttk.LabelFrame(tab, text=" 功能3：入库单→采购订单+到货单 ",
                       style="Banner3.TLabelframe", padding=6).grid(
            row=0, column=0, columnspan=3, sticky="we", pady=(0, 10))

        self.tab3_file_var = tk.StringVar()
        self._build_file_selector(tab, 1, "库存入库单文件:", self.tab3_file_var,
                                  lambda: self._browse_excel("库存入库单", self.tab3_file_var))

        self.tab3_out_var = tk.StringVar()
        self._build_file_selector(tab, 2, "输出采购订单模板:", self.tab3_out_var,
                                  lambda: self._browse_output("采购订单", self.tab3_out_var))

        self.tab3_write_db_var = tk.BooleanVar(value=True)
        # 大号自绘勾选框：clam主题下ttk复选框选中显示"X"，用户无法区分；
        # 用indicatoron=False + image/selectimage展示 未选中□/选中☑ 大图标
        self.tab3_check_imgs = create_check_images()
        tk.Checkbutton(tab, text="同时向账套数据库写入到货单记录",
                       variable=self.tab3_write_db_var,
                       image=self.tab3_check_imgs[0],
                       selectimage=self.tab3_check_imgs[1],
                       indicatoron=False, compound="left",
                       bg="#F0F2F5", activebackground="#F0F2F5",
                       fg="#333333", anchor="w", font=("微软雅黑", 10)).grid(
            row=3, column=1, sticky="w", padx=5, pady=6)

        self._build_filter_row(tab, 4)

        self.tab3_db_status = ttk.Label(tab, text="数据库: 未连接", foreground="red")
        self.tab3_db_status.grid(row=5, column=1, sticky="w", padx=5, pady=2)

        # 撤销上次写入按钮（框架预置，待到货单SQL实现后启用）
        # 功能: 删除最近一次成功写入的到货单记录（含主表/子表/收发记录）
        self.tab3_rollback_btn = ttk.Button(
            tab, text="撤销上次到货单写入", style="Danger.TButton",
            command=self.rollback_tab3,
            state="disabled", width=24)
        self.tab3_rollback_btn.grid(row=6, column=1, sticky="w", padx=5, pady=4)

        desc_frame = ttk.LabelFrame(tab, text=" 说明 ", padding=8)
        desc_frame.grid(row=7, column=0, columnspan=3, sticky="we", pady=8)
        ttk.Label(desc_frame, text=
            "流程: 选择库存入库单.xls → 筛选整理数据 → 填列采购订单.xls模板\n"
            "同时向账套数据库对应表写入到货单记录（直接写库操作）\n"
            "写入全程在数据库事务中执行，任一步失败自动整体回滚\n"
            "撤销按钮: 删除最近一次成功写入的到货单（需数据库已连接）\n"
            "注意: 写入到货单前必须先连接数据库",
            foreground="gray", justify="left").pack(anchor="w")

        ttk.Button(tab, text="执行转换并写到货单", style="Run3.TButton",
                   command=self.run_tab3,
                   width=24).grid(row=8, column=1, sticky="w", padx=5, pady=10)

    # ---------------------------------------------------------------
    # 文件选择
    # ---------------------------------------------------------------
    def _browse_excel(self, title, var):
        """选择.xls文件"""
        path = filedialog.askopenfilename(
            title=f"选择{title}.xls文件",
            filetypes=[("Excel 97-2003", "*.xls"), ("所有文件", "*.*")]
        )
        if path:
            var.set(path)

    def _browse_output(self, title, var):
        """选择输出文件保存路径"""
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
        """打开数据库连接配置对话框"""
        DatabaseDialog(self, self.config, on_connected=self._on_connected)

    def _auto_connect(self):
        """使用已保存配置自动尝试连接"""
        cfg = self.config.database
        if not cfg.get("server") or not cfg.get("database"):
            return
        try:
            db = DatabaseConnector(
                server=cfg.get("server", ""),
                port=cfg.get("port", 1433),
                database=cfg.get("database", ""),
                username=cfg.get("username", "sa"),
                password=cfg.get("password", ""),
                trusted_connection=cfg.get("trusted_connection", False),
            )
            db.connect()
            self._on_connected(db)
        except Exception as e:
            logger.info("自动连接失败: %s", e)
            self._update_conn_status(False)
            self.append_log(
                f"自动连接失败: {e}\n"
                "请点击顶部\"数据库连接设置\"，检查并输入正确的连接信息后点击\"保存并连接\"")

    def _on_connected(self, db):
        """连接成功回调"""
        self.db = db
        self._update_conn_status(True)
        self.append_log(f"数据库连接成功: {db.server}/{db.database}")
        self.tab3_db_status.config(
            text=f"数据库: 已连接 {db.server}/{db.database}", foreground="green")

    def _update_conn_status(self, connected):
        if connected:
            self.conn_status_label.config(text="● 已连接", foreground="green")
        else:
            self.conn_status_label.config(text="◎ 未连接", foreground="red")

    # ---------------------------------------------------------------
    # 日志
    # ---------------------------------------------------------------
    def append_log(self, message):
        self.log_text.config(state="normal")
        from datetime import datetime as _dt
        ts = _dt.now().strftime("%H:%M:%S")
        self.log_text.insert("end", f"[{ts}] {message}\n")
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    # ---------------------------------------------------------------
    # 功能执行
    # ---------------------------------------------------------------
    def run_tab1(self):
        """执行功能1"""
        source = self.tab1_file_var.get().strip()
        if not source:
            messagebox.showwarning("提示", "请选择库存入库单.xls文件")
            return
        if not os.path.exists(source):
            messagebox.showwarning("提示", "所选文件不存在")
            return
        out = self.tab1_out_var.get().strip() or None
        self._run_async(self._do_tab1, source, out)

    def run_tab2(self):
        """执行功能2"""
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
        """执行功能3"""
        source = self.tab3_file_var.get().strip()
        if not source:
            messagebox.showwarning("提示", "请选择库存入库单.xls文件")
            return
        if not os.path.exists(source):
            messagebox.showwarning("提示", "所选文件不存在")
            return
        # 需要写库时必须已连接数据库
        if self.tab3_write_db_var.get() and self.db is None:
            messagebox.showwarning("提示", "请先连接数据库（点击顶部“数据库连接设置”）")
            return
        out = self.tab3_out_var.get().strip() or None
        self._run_async(self._do_tab3, source, out)

    def _run_async(self, func, *args):
        """后台线程执行任务，避免阻塞界面"""
        def worker():
            try:
                func(*args)
            except Exception as e:
                logger.exception("任务执行失败")
                self.after(0, lambda: messagebox.showerror("执行失败", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    # ---------------------------------------------------------------
    # 实际业务处理（在线程中运行）
    # ---------------------------------------------------------------
    def _do_tab1(self, source, out):
        self.append_log("功能1：开始处理库存入库单 → 采购订单模板...")
        service = PurchaseOrderService(self.config)
        out_path, count, skip = service.generate(source, out)
        skip_msg = f"\n跳过数量不为正数(<=0)的不合规记录 {skip} 条" if skip else ""
        self.after(0, lambda: messagebox.showinfo(
            "完成", f"已生成采购订单模板: {out_path}\n共 {count} 条记录{skip_msg}"))
        self.append_log(f"功能1完成：{out_path}（{count}条{skip_msg}）")

    def _do_tab2(self, source, out):
        self.append_log("功能2：开始处理发货单 → 销售订单模板...")
        service = SalesOrderService(self.config, db_connector=self.db)
        out_path, count, skip = service.generate(source, out)
        skip_msg = f"\n舍弃退货标志=1的记录 {skip} 条" if skip else ""
        self.after(0, lambda: messagebox.showinfo(
            "完成", f"已生成销售订单文件: {out_path}\n共 {count} 条记录{skip_msg}"))
        self.append_log(f"功能2完成：{out_path}（{count}条{skip_msg}）")

    def _do_tab3(self, source, out):
        self.append_log("功能3：开始处理库存入库单 → 采购订单模板 + 写到货单...")
        service = ArrivalService(self.config, db_connector=self.db)
        out_path, count, db_count = service.generate(
            source, out, write_db=self.tab3_write_db_var.get())

        # 写库成功后启用"撤销上次写入"按钮（框架预置，SQL实现后生效）
        if db_count > 0:
            self.after(0, lambda: self.tab3_rollback_btn.config(state="normal"))

        self.after(0, lambda: messagebox.showinfo(
            "完成", f"已生成采购订单模板: {out_path}\n共 {count} 条记录\n"
                    f"写入到货单: {db_count} 条"))
        self.append_log(f"功能3完成：模板{out_path}（{count}条）")

    # ---------------------------------------------------------------
    # 撤销上次到货单写入（手动回滚）
    # ---------------------------------------------------------------
    def rollback_tab3(self):
        """
        撤销最近一次成功写入的到货单记录。
        待 U8 到货单实际表结构确认、INSERT SQL 实现后，
        在 ArrivalService 中实现具体的 DELETE 回滚逻辑。
        """
        if self.db is None:
            messagebox.showwarning("提示", "请先连接数据库")
            return
        if not messagebox.askyesno(
                "确认撤销",
                "将删除最近一次写入的到货单记录（主表/子表/收发记录）。\n"
                "此操作不可恢复，确定继续吗？"):
            return
        self._run_async(self._do_rollback_tab3)

    def _do_rollback_tab3(self):
        """在线程中执行撤销操作"""
        self.append_log("撤销上次到货单写入：开始...")
        try:
            service = ArrivalService(self.config, db_connector=self.db)
            deleted = service.rollback_last_write()
            self.after(0, lambda: messagebox.showinfo(
                "完成", f"已撤销 {deleted} 条到货单记录"))
            self.after(0, lambda: self.tab3_rollback_btn.config(state="disabled"))
            self.append_log(f"撤销完成：删除 {deleted} 条到货单")
        except NotImplementedError:
            self.after(0, lambda: messagebox.showinfo(
                "提示", "撤销功能待到货单SQL实现后可用"))
            self.append_log("撤销功能暂未实现（待U8到货单表结构确认）")
        except Exception as e:
            logger.exception("撤销到货单失败")
            self.after(0, lambda: messagebox.showerror("撤销失败", str(e)))


def run_app(config_path=None):
    """启动主窗口"""
    from config.logging_config import setup_logging
    setup_logging()

    cfg = load_config(config_path) if config_path else load_config()
    app = MainWindow(cfg)
    app.mainloop()