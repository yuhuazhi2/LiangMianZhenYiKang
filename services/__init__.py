# -*- coding: utf-8 -*-
"""
核心业务功能模块包
==================

本包实现了程序的三个核心业务功能，以及共用的数据转换与字段映射。

文件结构与职责:
  1. field_mapping.py          —— 字段映射规则定义
     定义"源Excel列 → 目标模板列"的映射关系，以及固定值配置，
     是整个数据转换规则的中心配置。

  2. data_transform.py         —— 数据转换服务
     共用的核心转换逻辑: 读取源Excel → 按映射规则与过滤规则
     转换为目标模板记录。功能1/2/3 的数据转换都基于它。

  3. purchase_order_service.py —— 功能1服务
     库存入库单.xls → 采购订单.xls 模板生成（不写库，手工导入）。

  4. sales_order_service.py    —— 功能2服务
     发货单.xls → 销售订单.xls 模板生成（不写库，手工导入），
     可选通过数据库补填客户名称。

  5. arrival_service.py        —— 功能3服务
     采购订单_填充.xls → 到货单直写库（主表+子表+单据号流水），
     全程事务保护，并提供撤销（回滚）功能。

数据流转总览:
  源Excel(.xls) ──ExcelReader──▶ 源记录字典
        │
        ▼
  DataTransformer(映射/过滤)
        │
        ▼
  目标记录字典 ──ExcelTemplateWriter──▶ 生成新.xls模板（功能1/2）
        │
        ▼
  目标记录字典 ──ArrivalService──▶ 直写U8账套数据库（功能3）

典型用法（其他模块中）:
    from services.purchase_order_service import PurchaseOrderService
    service = PurchaseOrderService(config)
    out_path, count, skip = service.generate("库存入库单.xls")
"""