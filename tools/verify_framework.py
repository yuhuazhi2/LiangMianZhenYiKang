# -*- coding: utf-8 -*-
"""
【开发辅助脚本】框架验证脚本 - 验证核心模块能否正常加载
========================================================

用途:
  验证整个程序框架是否搭建正确: 核心模块能否正常导入、
  字段映射规则与 Excel 模板列名是否匹配、数据转换能否正确执行。

验证内容:
  1. 模块导入检查: 各核心类能否正常导入
  2. Excel 读取检查: 库存入库单.xls / 发货单.xls 能否正常读取
  3. 字段映射与模板列匹配检查:
     - 功能1映射（入库单→采购订单）的所有目标列是否存在于模板
     - 功能2映射（发货单→销售订单）的所有目标列是否存在于模板
  4. 功能1数据转换联调（库存入库单 → 采购订单记录）
  4.1 功能2数据转换联调（发货单 → 销售订单记录）
  5. 配置加载检查

结果写入 tools/verify_result.txt（UTF-8 编码）。

运行方式（命令行）:
    python tools/verify_framework.py

输出文件:
    tools/verify_result.txt

提示:
  这是开发期验证脚本，业务运行不需要。
"""
import os
import sys

# 确保项目根目录在模块搜索路径中
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

# 验证结果输出文件
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "verify_result.txt")


def log(*args):
    """
    同时向控制台与结果文件输出日志。

    参数:
        *args: 要输出的内容（自动拼接为一行）
    """
    msg = " ".join(str(a) for a in args)
    print(msg)
    with open(OUT, "a", encoding="utf-8") as f:
        f.write(msg + "\n")


def main():
    """主函数: 依次执行各项框架验证"""
    # 清空旧的结果文件（重新开始）
    if os.path.exists(OUT):
        os.remove(OUT)

    log("=" * 60)
    log("框架验证开始")
    log("=" * 60)

    # ---- 1. 模块导入检查 ----
    log("\n[1] 模块导入检查")
    try:
        from excel import ExcelReader, ExcelTemplateWriter
        from services.data_transform import DataTransformer
        from services.field_mapping import (
            STOCK_IN_TO_PURCHASE_ORDER, PURCHASE_ORDER_PRESET,
            DELIVERY_TO_SALES_ORDER, SALES_ORDER_PRESET,
        )
        from services.purchase_order_service import PurchaseOrderService
        from services.sales_order_service import SalesOrderService
        from services.arrival_service import ArrivalService
        from config import load_config
        log("  导入成功: ExcelReader/ExcelTemplateWriter/DataTransformer/各Service")
    except Exception as e:
        log("  导入失败: %s" % e)
        return  # 导入失败则直接结束（后续检查无法进行）

    # ---- 2. Excel 读取检查 ----
    log("\n[2] Excel读取检查")
    try:
        r = ExcelReader(os.path.join(BASE_DIR, "库存入库单.xls"))
        log("  库存入库单.xls 表头数: %d" % len(r.get_headers()))
        recs = r.read_all_records()
        log("  读取记录数: %d" % len(recs))
    except Exception as e:
        log("  库存入库单读取失败: %s" % e)

    try:
        r2 = ExcelReader(os.path.join(BASE_DIR, "发货单.xls"))
        log("  发货单.xls 表头数: %d" % len(r2.get_headers()))
    except Exception as e:
        log("  发货单读取失败: %s" % e)

    # ---- 3. 字段映射与模板列匹配检查 ----
    log("\n[3] 映射规则与模板列匹配检查")
    try:
        def flatten_targets(mapping):
            """
            展平映射的目标列列表（支持字符串 与 列表一对多两种形式）。

            参数:
                mapping: 字段映射字典

            返回:
                所有目标列名的扁平列表
            """
            targets = []
            for v in mapping.values():
                if isinstance(v, (list, tuple)):
                    targets.extend(v)   # 列表形式: 展开
                else:
                    targets.append(v)   # 字符串形式: 直接加入
            return targets

        # 功能1: 检查所有目标列是否存在于采购订单模板
        w_po = ExcelTemplateWriter(os.path.join(BASE_DIR, "采购订单.xls"))
        log("  采购订单.xls 模板表头数: %d" % len(w_po.get_headers()))
        missing = [t for t in flatten_targets(STOCK_IN_TO_PURCHASE_ORDER)
                   if w_po.find_column(t) < 0]
        missing += [t for t in PURCHASE_ORDER_PRESET.keys() if w_po.find_column(t) < 0]
        log("  功能1映射(入库单→采购订单) 缺失目标列: %s" % (missing if missing else "无，全部匹配"))

        # 功能2: 检查所有目标列是否存在于销售订单模板
        w_so = ExcelTemplateWriter(os.path.join(BASE_DIR, "销售订单.xls"))
        log("  销售订单.xls 模板表头数: %d" % len(w_so.get_headers()))
        missing2 = [t for t in flatten_targets(DELIVERY_TO_SALES_ORDER)
                    if w_so.find_column(t) < 0]
        missing2 += [t for t in SALES_ORDER_PRESET.keys() if w_so.find_column(t) < 0]
        log("  功能2映射(发货单→销售订单) 缺失目标列: %s" % (missing2 if missing2 else "无，全部匹配"))
    except Exception as e:
        log("  模板检查失败: %s" % e)

    # ---- 4. 数据转换联调（功能1） ----
    log("\n[4] 功能1数据转换联调（入库单→采购订单）")
    try:
        svc = PurchaseOrderService(load_config())
        # 先只转换不写文件，验证转换逻辑
        from services.data_transform import create_purchase_order_records
        records = create_purchase_order_records(os.path.join(BASE_DIR, "库存入库单.xls"))
        log("  转换记录数: %d" % len(records))
        if records:
            log("  第一条记录字段数: %d" % len(records[0]))
            log("  示例数据: %s" % {k: records[0].get(k) for k in list(records[0])[:6]})
        else:
            log("  警告: 记录为空，需检查源文件有无数据行")
    except Exception as e:
        log("  转换失败: %s" % e)

    # ---- 4.1 数据转换联调（功能2） ----
    log("\n[4.1] 功能2数据转换联调（发货单→销售订单）")
    try:
        from services.data_transform import create_sales_order_records
        records = create_sales_order_records(os.path.join(BASE_DIR, "发货单.xls"))
        log("  转换记录数: %d" % len(records))
        if records:
            log("  第一条记录字段数: %d" % len(records[0]))
            log("  示例数据: %s" % {k: records[0].get(k) for k in list(records[0])[:6]})
        else:
            log("  警告: 记录为空，需检查源文件有无数据行")
    except Exception as e:
        log("  转换失败: %s" % e)

    # ---- 5. 配置加载检查 ----
    log("\n[5] 配置加载检查")
    try:
        cfg = load_config()
        log("  输出目录: %s" % cfg.output_dir)
        log("  数据库配置: 服务器=%s 数据库=%s" % (cfg.database.get("server"), cfg.database.get("database")))
    except Exception as e:
        log("  配置加载失败: %s" % e)

    log("\n" + "=" * 60)
    log("框架验证结束，结果见 %s" % OUT)
    log("=" * 60)


# 脚本直运行时执行入口
if __name__ == "__main__":
    main()