# -*- coding: utf-8 -*-
"""
┌───────────────────────────────────────────────────────────────────┐
│  用友U8二次开发工具 - 订单数据转换系统                               │
│                                                                   │
│  支持功能:                                                         │
│    1. 库存入库单.xls → 采购订单.xls 模板生成（不写库，手工导入）     │
│    2. 发货单.xls → 销售订单.xls 模板生成（不写库，手工导入）         │
│    3. 采购订单_填充.xls → 到货单直写库（需连接数据库）              │
│                                                                   │
│  运行环境: Win7 x64 / Win10 / Win Server 2008 R2 x64              │
│  配套:    用友U8V12.5 + SQL Server 2008 R2                        │
│                                                                   │
│  安全说明: 程序启动时会先弹出"密码验证"窗口，                       │
│            密码输入正确后才能进入主界面。                           │
│            默认密码为 "yuhuazhi"（见下方 APP_PASSWORD 常量）。      │
└───────────────────────────────────────────────────────────────────┘
"""
import os
import sys

# ============================================================
# 启动密码配置
# ============================================================
# 启动密码（硬编码常量）。
# 如需修改密码，直接修改此常量的值即可，例如 APP_PASSWORD = "newpass"
APP_PASSWORD = "yuhuazhi"

# 密码错误允许的最大尝试次数（防止反复暴力尝试）
MAX_PASSWORD_ATTEMPTS = 5

# 确保项目根目录在模块搜索路径中（兼容打包 exe 后运行）
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)


def verify_password():
    """
    启动密码验证函数。

    弹出一个模态密码输入窗口（输入框以 * 掩码显示），
    并根据用户输入返回验证结果：

      - 密码正确        → 返回 True，程序继续进入主界面
      - 密码错误        → 对话框内提示剩余次数，可继续尝试
      - 错误次数用尽    → 返回 False，程序退出
      - 点击"退出"/关闭 → 返回 False，程序退出

    若当前环境无法创建 GUI 窗口（如无人值守/无桌面环境），
    会自动回退为命令行 input() 方式输入密码。
    """
    try:
        # ---------- GUI 方式验证（正常情况走这里） ----------
        import tkinter as tk
        from tkinter import ttk

        # 验证结果容器：闭包内通过字典共享状态（纯布尔值无法被闭包直接修改）
        state = {"ok": False}

        # 创建一个隐藏的根窗口，只用于承载下方的对话框
        root = tk.Tk()
        root.withdraw()  # 隐藏根窗口，避免闪现空白主窗

        # 创建模态密码对话框
        dialog = tk.Toplevel(root)
        dialog.title("启动验证")
        dialog.geometry("340x170")
        dialog.resizable(False, False)  # 固定大小，不允许拖动改变

        # 将对话框居中显示在屏幕中央
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - 340) // 2
        y = (dialog.winfo_screenheight() - 170) // 2
        dialog.geometry(f"+{x}+{y}")

        # 提示标签：密码错误时会动态更新为错误提示文字
        msg_var = tk.StringVar(value="请输入启动密码：")
        ttk.Label(dialog, textvariable=msg_var, font=("微软雅黑", 10)).pack(pady=(24, 6))

        # 密码输入框：show="*" 表示输入内容以 * 掩码显示，防止旁人窥探
        pwd_var = tk.StringVar()
        pwd_entry = ttk.Entry(dialog, textvariable=pwd_var, show="*", width=28)
        pwd_entry.pack(pady=4)
        pwd_entry.focus_set()  # 自动聚焦输入框，打开窗口即可直接打字

        # 记录剩余尝试次数（初始为最大允许次数）
        remaining = {"n": MAX_PASSWORD_ATTEMPTS}

        def confirm(_event=None):
            """点击"确定"按钮或按回车键时触发的密码校验"""
            if pwd_var.get() == APP_PASSWORD:
                # 密码正确：标记验证成功并关闭对话框
                state["ok"] = True
                dialog.destroy()
            else:
                # 密码错误：剩余次数减一
                remaining["n"] -= 1
                if remaining["n"] <= 0:
                    # 次数用尽：提示后短暂停留(1.2秒)再关闭窗口
                    msg_var.set("密码错误次数过多，程序将退出。")
                    dialog.after(1200, dialog.destroy)
                else:
                    # 还有机会：提示剩余次数并清空输入框，方便继续尝试
                    msg_var.set(f"密码错误！剩余 {remaining['n']} 次机会。")
                    pwd_var.set("")
                    pwd_entry.focus_set()

        def cancel():
            """点击"退出"按钮或关闭窗口：放弃验证，退出程序"""
            dialog.destroy()

        # 按钮区：确定 / 退出
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=12)
        ttk.Button(btn_frame, text="确定", command=confirm, width=10).pack(side="left", padx=8)
        ttk.Button(btn_frame, text="退出", command=cancel, width=10).pack(side="left", padx=8)

        # 事件绑定：回车键等同点击"确定"；点击右上角 X 等同"退出"
        pwd_entry.bind("<Return>", confirm)
        dialog.protocol("WM_DELETE_WINDOW", cancel)

        # 模态运行：grab_set 使对话框独占操作，wait_window 阻塞至对话框关闭
        dialog.grab_set()
        root.wait_window(dialog)

        # 验证完毕，销毁隐藏根窗口，释放资源
        root.destroy()
        return state["ok"]

    except Exception:
        # ---------- 命令行回退方式（仅当 GUI 不可用时） ----------
        # 说明：此方式密码会以明文显示，正常情况下不会走到这里
        print("无法创建图形窗口，改用命令行方式验证密码。")
        for attempt in range(MAX_PASSWORD_ATTEMPTS):
            try:
                pwd = input("请输入启动密码: ")
            except EOFError:
                # 输入流被中断（如管道关闭），直接退出
                return False
            if pwd == APP_PASSWORD:
                return True
            remaining = MAX_PASSWORD_ATTEMPTS - attempt - 1
            if remaining <= 0:
                print("密码错误次数过多，程序将退出。")
                return False
            print(f"密码错误！剩余 {remaining} 次机会。")
        return False


def main():
    """
    程序入口（main 函数）：
      1. 启用 DPI 感知，避免高分屏下界面字体模糊（Win7+ 支持）
      2. 进行启动密码验证，验证通过才进入主界面
      3. 加载并启动 GUI 主窗口
    """
    # Windows下启用DPI感知，避免界面模糊（Win7+支持）
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        # 部分旧的 Windows 系统不支持该 API，
        # 捕获异常继续运行即可（界面可能稍模糊，但不影响功能使用）
        pass

    # 启动密码验证：验证失败则直接退出程序，不再进入主界面
    if not verify_password():
        return

    # 延迟导入 GUI 主窗口模块（先完成密码验证，再加载界面）
    from gui.main_window import run_app
    run_app()


# 脚本直运行时执行入口（被其他模块 import 时不执行此段）
if __name__ == "__main__":
    main()