# 用友U8二次开发工具 - 订单数据转换系统

## 项目简介

本工具用于**用友U8V12.5**二次开发场景，运行于局域网客户端，可访问主机上的**SQL Server 2008 R2**数据库及配套Excel文件，实现以下三个功能：

| 功能 | 说明 | 是否写库 |
|------|------|---------|
| 功能1 | 库存入库单.xls → 采购订单.xls 模板生成 | 否（手工导入） |
| 功能2 | 库存出库单.xls → 销售订单.xls 模板生成 | 否（手工导入） |
| 功能3 | 库存入库单.xls → 采购订单.xls 模板 + 到货单直写库 | 是（到货单写库） |

## 运行环境

- **操作系统**：Windows 7 x64 / Windows 10 / Windows Server 2008 R2 x64
- **数据库**：SQL Server 2008 R2（U8账套数据库）
- **用友版本**：U8V12.5
- **Python**：3.8+（开发环境为3.11.9）

## 目录结构

```
LiangMianZhenYiKang/
├── main.py                     # 程序入口
├── requirements.txt            # Python依赖
├── .gitignore                  # Git忽略规则
├── config/
│   ├── settings.example.json   # 配置示例模板（提交到仓库）
│   ├── settings.json           # 实际配置（本地生成，不入库）
│   ├── config_loader.py        # 配置加载（缺失时自动从示例创建）
│   └── logging_config.py       # 日志配置
├── database/
│   └── db_connector.py         # SQL Server连接模块（支持多ODBC驱动）
├── excel/
│   ├── excel_reader.py         # .xls读取
│   └── excel_writer.py         # 模板写入（保留格式）
├── services/
│   ├── field_mapping.py        # 字段映射规则定义
│   ├── data_transform.py       # 数据转换核心
│   ├── purchase_order_service.py  # 功能1
│   ├── sales_order_service.py     # 功能2
│   └── arrival_service.py         # 功能3
├── gui/
│   ├── main_window.py          # 主窗口（三个功能选项卡）
│   └── db_dialog.py            # 数据库连接对话框
├── utils/
│   └── helpers.py              # 日期/数值处理辅助
├── tools/                      # 开发调试工具
├── 采购订单.xls               # U8采购订单导入模板（程序依赖，随仓库提交）
├── 销售订单.xls               # U8销售订单导入模板（程序依赖，随仓库提交）
├── output/                     # 生成文件输出目录（不入库）
└── logs/                       # 运行日志目录（不入库）
```

> **数据文件说明**：`采购订单.xls` 与 `销售订单.xls` 为 U8 导出的空模板（仅表头），程序运行所必需，随仓库提交；`库存入库单.xls`、`库存出库单.xls` 为业务源数据（可能含真实数据），请在本地自行准备，不纳入版本管理。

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

### 3. 功能1: 库存入库单 → 采购订单

1. 点击顶部 **"数据库连接设置"** 配置并测试连接（可选，功能1/2不强制）
2. 切换到 **"功能1"** 选项卡
3. 点击"浏览"选择 **库存入库单.xls**
4. 点击 **"执行转换"**
5. 生成的采购订单模板保存在 `output/` 目录
6. 通过用友U8的导入工具将该文件导入账套

### 4. 功能2: 库存出库单 → 销售订单

操作同功能1，选择 **库存出库单.xls**，生成 **销售订单模板**。

### 5. 功能3: 入库单 → 采购订单 + 写到货单

1. 先点击 **"数据库连接设置"** 连接到U8账套数据库（必须）
2. 切换到 **"功能3"** 选项卡
3. 选择 **库存入库单.xls**，勾选"同时向账套数据库写入到货单记录"
4. 点击 **"执行转换并写到货单"**

> **重要提示**：功能3的到货单写入涉及U8复杂表结构（主表/子表/收发记录关联），当前框架为占位实现。**需根据实际账套表结构补充INSERT SQL**后方可启用（见下文"待完善事项"）。

## 字段映射说明

程序基于对U8导出模板字段的实测分析，在 [`services/field_mapping.py`](services/field_mapping.py) 中定义了映射关系：

- **功能1**：库存入库单 → 采购订单（订单日期/供应商编号/存货编码/主计量数量/原币含税单价等27个字段）
- **功能2**：库存出库单 → 销售订单（订单日期/客户编码/存货编码/主计量数量/无税单价等19个字段）

如需调整映射，直接修改该文件的字典即可。

## 待完善事项（后期细化）

1. **功能3到货单写库SQL**：需要依据目标账套实际的 `PU_ArrivalVoucher` / `PU_ArrivalVoucher_b` 表结构编写INSERT语句（含主表ID外键关联、收发记录子表写入、单据号生成规则、审核状态字段等）
2. **筛选条件界面化**：当前支持代码内筛选，GUI界面化筛选（按单据类型/仓库/供应商/存货）功能待加入
3. **数据校验**：增加必填字段、编码存在性（供应商/存货/部门）校验逻辑
4. **日志查看界面**：当前日志在底部文本区实时显示，可扩展为独立日志窗口
5. **打包发布**：可用 `PyInstaller` 打包为exe，供无Python环境的客户端使用
6. **U8模板自定义字段**：部分账套启用了自定义项，需按账套配置扩充映射

## 开发调试

```bash
# 语法检查
.venv\Scripts\python -m py_compile main.py (及各模块)

# 框架验证（检查映射与模板匹配）
.venv\Scripts\python tools\verify_framework.py

# Excel模板结构分析
.venv\Scripts\python tools\analyze_excel.py
```

## 日志

运行日志写入 `logs/u8_tool.log`，便于排查问题。