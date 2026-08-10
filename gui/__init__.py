# -*- coding: utf-8 -*-
"""
GUI 界面模块包
==============

本包实现了程序的所有图形用户界面（基于 tkinter），
包含三个文件:

  1. main_window.py      —— 主窗口
     程序的主界面，包含三个功能选项卡（采购订单/销售订单/到货单），
     以及顶部工具栏、底部日志区。

  2. db_dialog.py        —— 数据库连接对话框
     弹出窗口，供用户输入 SQL Server 连接信息，
     支持测试连接、保存配置并连接。

  3. check_indicator.py  —— 大号复选框图像工具
     自绘的大号勾选框图像（□ 未选中 / ☑ 选中），
     解决 Windows 下 tkinter 复选框过小、难以辨认的问题。

程序界面启动流程:
    main.py（密码验证）
      └── gui.main_window.run_app()
            ├── setup_logging()          # 初始化日志
            ├── load_config()            # 加载配置
            └── MainWindow(cfg).mainloop()  # 创建主窗口并进入事件循环

界面交互概览:
    - 顶部"数据库连接设置"按钮 → 打开 DatabaseDialog 输入连接信息
    - 功能1/2 页: 选择源 .xls 文件与输出路径，点击"执行转换"
    - 功能3 页: 选择采购订单_填充.xls，点击"执行生成到货单"（需先连接数据库）
"""
# 说明: 本包 __init__.py 无对外导出对象，
# 因为各 GUI 类需要按需延迟导入（避免循环导入），
# 如 main_window.run_app 由 main.py 在密码验证后调用时再导入。