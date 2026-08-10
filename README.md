# 用友U8二次开发工具 - 订单数据转换系统

## 项目简介

本工具用于**用友U8V12.5**二次开发场景，运行于局域网客户端，可访问主机上的**SQL Server 2008 R2**数据库及配套Excel文件，实现以下三个功能：

| 功能 | 说明 | 是否写库 |
|------|------|---------|
| 功能1 | 库存入库单.xls → 采购订单.xls 模板生成 | 否（手工导入） |
| 功能2 | 发货单.xls → 销售订单.xls 模板生成（取发货单每行记录指定列填列） | 否（手工导入) |
| 功能3 | 采购订单_填充.xls → 到货单直写库（数据源为功能1生成的采购订单填充文件） | 是（到货单写库） |

## 运行环境

- **操作系统**：Windows 7 x64 / Windows 10 / Windows Server 2008 R2 x64
- **数据库**：SQL Server 2008 R2（U8账套数据库）
- **用友版本**：U8V12.5
- **Python**：3.8+（开发环境为3.11.9）

## 安全说明（启动密码）

程序启动时会弹出**"启动验证"**窗口，要求输入启动密码：

- **默认密码**：`yuhuazhi`（硬编码在 [`main.py`](main.py) 顶部的 `APP_PASSWORD` 常量中）
- **验证方式**：
  - 密码正确 → 进入主界面
  - 密码错误 → 对话框内提示剩余次数（最多尝试 5 次）
  - 错误次数用尽或点击"退出" → 程序直接退出
- **修改密码**：编辑 [`main.py`](main.py) 顶部的 `APP_PASSWORD = "yuhuazhi"`，改成你想要的密码即可

> **密码验证流程图**：
> ```
> 启动程序 → 弹出密码验证窗口 → 输入密码
>       │                          │
>       │ 正确                     │ 错误
>       ▼                          ▼
>   进入主界面              提示剩余次数（最多5次）
>                                   │ 次数用尽
>                                   ▼
>                             程序退出
> ```

## 目录结构

```
LiangMianZhenYiKang/
├── main.py                     # 程序入口（含启动密码验证）
├── requirements.txt            # Python依赖
├── .gitignore                  # Git忽略规则
├── config/
│   ├── settings.example.json   # 配置示例模板（提交到仓库）
│   ├── settings.json           # 实际配置（本地生成，不入库）
│   ├── config_loader.py        # 配置加载（缺失时自动从示例创建）
│   └── logging_config.py       # 日志配置
├── database/
│   └── db_connector.py         # SQL Server连接模块（支持多ODBC驱动、事务）
├── excel/
│   ├── excel_reader.py         # .xls读取
│   └── excel_writer.py         # 模板写入（保留格式，绝不覆盖模板原文件）
├── services/
│   ├── field_mapping.py        # 字段映射规则定义
│   ├── data_transform.py       # 数据转换核心
│   ├── purchase_order_service.py  # 功能1
│   ├── sales_order_service.py     # 功能2
│   └── arrival_service.py         # 功能3
├── gui/
│   ├── main_window.py          # 主窗口（三个功能选项卡）
│   ├── db_dialog.py            # 数据库连接对话框
│   └── check_indicator.py      # 大号复选框图像工具
├── utils/
│   └── helpers.py              # 日期/数值处理辅助
├── tools/                      # 开发调试工具（详见下方"开发调试"章节）
├── 采购订单.xls               # U8采购订单导入模板（程序依赖，随仓库提交）
├── 销售订单.xls               # U8销售订单导入模板（程序依赖，随仓库提交，只读不覆盖）
├── 发货单.xls                 # 功能2源数据（提取记录填列销售订单，只读不覆盖）
├── output/                     # 生成文件输出目录（不入库）
└── logs/                       # 运行日志目录（不入库）
```

> **数据文件说明**：`采购订单.xls` 与 `销售订单.xls` 为 U8 导出的空模板（仅表头），程序运行所必需，随仓库提交；`销售订单.xls` 模板文件与 `发货单.xls` 源文件程序只读取、绝不修改覆盖；`库存入库单.xls` 为功能1/3业务源数据（可能含真实数据），请在本地自行准备，不纳入版本管理。

## 代码注释说明（新手阅读指南）

本项目**所有源码文件均已添加详细中文注释**，方便初学者阅读与研究：

- **模块顶部说明**：每个文件顶部都有模块级注释，概括该模块的用途、功能与关键技术点
- **类与方法注释**：每个类、方法都有 docstring，说明其作用、参数、返回值
- **关键逻辑行内注释**：重要的业务逻辑、边界情况、实现要点均有行内中文注释
- **配置与常量注释**：所有配置项、常量均说明了含义与用途

**推荐阅读顺序（按依赖关系）**：

1. [`main.py`](main.py) —— 程序入口，了解整体启动流程与密码验证
2. [`config/config_loader.py`](config/config_loader.py) —— 配置加载
3. [`utils/helpers.py`](utils/helpers.py) —— 基础工具函数
4. [`excel/excel_reader.py`](excel/excel_reader.py) —— Excel读取
5. [`excel/excel_writer.py`](excel/excel_writer.py) —— Excel模板写入
6. [`services/field_mapping.py`](services/field_mapping.py) —— 字段映射规则
7. [`services/data_transform.py`](services/data_transform.py) —— 数据转换核心
8. [`services/purchase_order_service.py`](services/purchase_order_service.py) —— 功能1
9. [`services/sales_order_service.py`](services/sales_order_service.py) —— 功能2
10. [`services/arrival_service.py`](services/arrival_service.py) —— 功能3
11. [`gui/main_window.py`](gui/main_window.py) —— 主窗口界面

## 安装步骤

```bash
# 使用项目虚拟环境（Win7系统可能需先安装Python 3.8+）
.venv\Scripts\pip install -r requirements.txt
```

## 使用说明

### 1. 配置数据库连接（config/settings.json）

`config/settings.json` 包含本机数据库连接信息，**不随仓库提交**。首次运行程序时若该文件不存在，会自动从 `config/settings.example.json` 复制生成默认配置。请参考以下结构手动修改：

```json
{
  "database": {
    "server": "192.168.1.100",
    "port": 1433,
    "database": "UFDATA_001_2023",
    "username": "sa",
    "password": "你的密码",
    "driver": "SQL Server Native Client 10.0",
    "trusted_connection": false
  }
}
```

> **注**：`driver` 留空时程序自动探测系统可用ODBC驱动（优先Native Client 10.0/11.0），兼容Win7/Win10/Server 2008。
>
> **注意**：请勿将包含真实服务器地址/密码的 `settings.json` 提交到 Git 仓库（已在 `.gitignore` 中排除）。

### 2. 启动程序

```bash
.venv\Scripts\python main.py
```

> **提示**：启动时会先弹出**启动密码验证窗口**，输入密码 `yuhuazhi`（默认）后方可进入主界面。

### 3. 功能1: 库存入库单 → 采购订单

1. 点击顶部 **"数据库连接设置"** 配置并测试连接（可选，功能1/2不强制）
2. 切换到 **"功能1"** 选项卡
3. 点击"浏览"选择 **库存入库单.xls**
4. 点击 **"执行转换"**
5. 生成的采购订单模板保存在 `output/` 目录
6. 通过用友U8的导入工具将该文件导入账套

### 4. 功能2: 发货单 → 销售订单

1. 切换到 **"功能2"** 选项卡
2. 点击"浏览"选择 **发货单.xls**（只读提取，不修改源文件）
3. 点击 **"执行转换"**
4. 程序取发货单每行数据记录中的指定列内容，增加记录填列到 **销售订单.xls** 模板副本
5. 生成的销售订单文件保存在 `output/` 目录（`销售订单.xls` 模板文件不会被修改覆盖）
6. 通过用友U8的导入工具将该文件导入账套

### 5. 功能3: 采购订单_填充 → 到货单直写库

1. 先用 **功能1** 生成 `采购订单_填充.xls`
2. 点击顶部 **"数据库连接设置"** 连接到U8账套数据库（必须）
3. 切换到 **"功能3"** 选项卡
4. 选择功能1生成的 **采购订单_填充.xls**
5. 点击 **"执行生成到货单"**

> **写库说明**：功能3直接向账套数据库写入到货单记录（主表 `PU_ArrivalVouch` + 子表 `PU_ArrivalVouchs`），全程在数据库事务中执行，任一步失败自动整体回滚；不回写采购订单、不更新库存可用量。`撤销上次到货单写入` 按钮可删除最近一次成功写入的记录。

## 字段映射说明

程序基于对U8导出模板字段的实测分析，在 [`services/field_mapping.py`](services/field_mapping.py) 中定义了映射关系：

- **功能1**：库存入库单 → 采购订单，当前核心填列规则：
  - 单据号（B列） → 订单编号（规则2）
  - 业务类型（E列） → 业务类型（规则2）
  - 单据日期（D列） → 订单日期 + 计划到货日期（规则4，一对多）
  - 供应商编码（F列） → 供应商编号（规则5）
  - 币种 → 币种（规则7）；汇率 → 汇率（规则8）
  - 税率（AN列） → 税率 + 表头税率（规则9+10，一对多）
  - 扣税类别（N列） → 扣税类别（规则11）；制单人（P列） → 制单人（规则12）
  - 存货编码（Q列） → 存货编码（规则13）
  - 数量（T列） → 主计量数量（规则14）；换算率（V列） → 换算率（规则15）
  - 单价（AG列） → 本币单价（规则16）；金额（AH列） → 本币金额（规则17）
  - 是否含税 → 固定填列 0
  - **有效性规则**：库存入库单T列"数量"必须为**正数(>0)**才是有效合规记录，否则该行数据跳过不后续处理
  - **格式规则（规则1）**：所有数据的填列格式以 `采购订单.xls` 模板对应单元格格式为准（例如"订单日期"按模板 `m/d/yy` 日期格式写入、"计划到货日期/业务类型/订单编号"按模板 `@` 文本格式写入），确保U8导入可识别
- **功能2**：发货单 → 销售订单，当前共 **19 项填列规则**（保留"退货标志=1"的记录自动舍弃）：
  - 发货单号 → 订单号
  - 发货日期 → 订单日期 + 表头预发货日期 + 表头预完工日期 + 预完工日期 + 预发货日期
  - 业务类型 / 销售类型编号 / 客户编码 / 部门编码 / 币种 / 汇率 / 表头税率 / 制单人 / 存货编码 / 报价含税
  - 辅计量单位编码 / 单价_本币_无税 / 主计量数量 / 金额_本币_无税
  - 无税单价 / 金额_原币_无税

如需调整取数填列逻辑（源列→目标列），直接修改该文件的字典即可。

## 待完善事项（后期细化）

1. **功能3到货单扩展**：当前已按简化策略写入主表 `PU_ArrivalVouch` + 子表 `PU_ArrivalVouchs`（含单据号流水、事务回滚、撤销功能），后续如需与采购订单到货量联动或更新库存可用量可在此基础上扩展
2. **筛选条件界面化**：当前支持代码内筛选，GUI界面化筛选（按单据类型/仓库/供应商/存货）功能待加入
3. **数据校验**：增加必填字段、编码存在性（供应商/存货/部门）校验逻辑
4. **日志查看界面**：当前日志在底部文本区实时显示，可扩展为独立日志窗口
5. **打包发布**：可用 `PyInstaller` 打包为exe，供无Python环境的客户端使用
6. **U8模板自定义字段**：部分账套启用了自定义项，需按账套配置扩充映射

## 开发调试

`tools/` 目录存放开发调试脚本，每个脚本均有详细注释说明其用途。常用脚本一览：

| 脚本 | 用途 |
|------|------|
| [`tools/verify_framework.py`](tools/verify_framework.py) | 框架验证：检查模块导入、映射与模板匹配 |
| [`tools/verify_new_rule.py`](tools/verify_new_rule.py) | 新规则验证（需先运行 make_test_data.py 生成测试数据） |
| [`tools/verify_real_data.py`](tools/verify_real_data.py) | 真实 库存入库单.xls 完整流程验证 |
| [`tools/make_test_data.py`](tools/make_test_data.py) | 生成模拟 库存入库单.xls 测试数据 |
| [`tools/analyze_excel.py`](tools/analyze_excel.py) | Excel 模板结构分析 |
| [`tools/analyze_template_format.py`](tools/analyze_template_format.py) | 模板单元格格式分析 |
| [`tools/analyze_po_filled.py`](tools/analyze_po_filled.py) | 采购订单_填充.xls 内容分析 |
| [`tools/analyze_trace.py`](tools/analyze_trace.py) / [`tools/analyze_trc.py`](tools/analyze_trc.py) | U8数据库跟踪记录分析 |
| [`tools/extract_inserts.py`](tools/extract_inserts.py) / [`tools/parse_insert_mapping.py`](tools/parse_insert_mapping.py) | 提取/解析 INSERT 语句 |
| [`tools/check_data_files.py`](tools/check_data_files.py) | 检查 xls 文件是否含数据行 |
| [`tools/diagnose_db.py`](tools/diagnose_db.py) | 只读诊断数据库表结构 |
| [`tools/check_currency.py`](tools/check_currency.py) | 检查币种表原始值（排查外键冲突） |
| [`tools/test_encoding.py`](tools/test_encoding.py) / [`tools/pinpoint_encoding.py`](tools/pinpoint_encoding.py) / [`tools/verify_connector.py`](tools/verify_connector.py) / [`tools/final_check.py`](tools/final_check.py) | 中文编码问题排查验证 |
| [`tools/validate_fk.py`](tools/validate_fk.py) | 外键字段合法性校验 |
| [`tools/verify_output.py`](tools/verify_output.py) | 输出 Excel 文件内容检查 |

常用命令示例：

```bash
# 语法检查
.venv\Scripts\python -m py_compile main.py (及各模块)

# 框架验证（检查映射与模板匹配）
.venv\Scripts\python tools\verify_framework.py

# 新规则验证（单据号→订单编号/E列业务类型/单据日期→订单日期+计划到货日期、格式保持、模板不被覆盖）
.venv\Scripts\python tools\make_test_data.py   # 先生成测试数据
.venv\Scripts\python tools\verify_new_rule.py  # 再执行验证

# Excel模板结构分析
.venv\Scripts\python tools\analyze_excel.py
```

## 日志

运行日志写入 `logs/u8_tool.log`，便于排查问题。