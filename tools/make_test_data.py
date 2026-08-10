# -*- coding: utf-8 -*-
"""
【开发辅助脚本】生成模拟的 库存入库单.xls 测试数据
==================================================

用途:
  在没有真实库存入库单数据时，生成一份模拟测试文件，
  用于验证功能1的转换逻辑（库存入库单 → 采购订单）。

功能:
  1. 生成一个带有完整表头（47列）的库存入库单.xls
  2. 写入 3 条模拟数据行:
     - 第1条: 数量=100（合规，应生成采购订单）
     - 第2条: 数量=200（合规，应生成采购订单）
     - 第3条: 数量=-50（负数，不合规，应被跳过）
  3. 文件保存到 test_data/库存入库单.xls

运行方式（命令行）:
    python tools/make_test_data.py

输出文件:
    test_data/库存入库单.xls

提示:
  这是开发期测试脚本，业务运行不需要。
  tools/verify_new_rule.py 会用它验证转换规则。
"""
import os
import sys

import xlwt
from datetime import datetime

# 确保项目根目录在模块搜索路径中
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# 输出路径: test_data 目录下
OUT = os.path.join(BASE_DIR, "test_data", "库存入库单.xls")

# 完整的表头列表（模拟用友导出的库存入库单字段结构，共47列）
HEADERS = [
    "单据类型", "单据号", "仓库编码", "单据日期", "业务类型",
    "供应商编码", "部门编码", "业务员编码", "采购类型编码", "入库类别编码",
    "生产批号", "币种", "汇率", "扣税类别", "经手人", "制单人",
    "存货编码", "应收数量", "应收件数", "数量", "辅计量单位", "换算率",
    "件数", "货位", "批号", "生产日期", "失效日期", "保质期",
    "保质期单位", "有效期推算方式", "有效期至计算项", "有效期至", "单价", "金额",
    "原币含税单价", "原币单价", "原币金额", "原币税额", "原币价税合计", "税率",
    "本币税额", "本币价税合计",
    "项目大类编码", "项目编码", "备注", "录入日期", "录入员",
]

# 模拟数据行（每行的字段含义见下方注释）
ROWS = [
    # 单据号, 单据日期, 业务类型, 供应商, 部门, 业务员, 采购类型, 币种, 汇率, 扣税类别, 制单人,
    # 存货编码, 数量(T列), 原币含税单价, 原币单价, 原币金额, 原币税额, 原币价税合计, 税率,
    # 本币税额, 本币价税合计, 单价(AG列), 金额(AH列), 备注
    ["RK20240801001", datetime(2024, 8, 1), "普通采购", "01001", "0102", "001", "01",
     "人民币", 1.0, "应税", "张三",
     "A001", 100, 5.0, 5.0, 500.0, 65.0, 565.0, 13.0, 65.0, 565.0, 4.8, 480.0, "测试1"],
    ["RK20240801002", datetime(2024, 8, 2), "委外加工", "01002", "0103", "002", "02",
     "美元", 7.2, "应税", "李四",
     "B002", 200, 3.5, 3.5, 700.0, 91.0, 791.0, 13.0, 91.0, 791.0, 3.2, 640.0, "测试2"],
    # 负数数量(不合规)行，应被跳过
    ["RK20240801003", datetime(2024, 8, 3), "普通采购", "01003", "0104", "003", "01",
     "人民币", 1.0, "应税", "王五",
     "C003", -50, 4.0, 4.0, -200.0, -26.0, -226.0, 13.0, -26.0, -226.0, 3.6, -180.0, "测试3-负数"],
]


def main():
    """主函数: 生成测试 Excel 文件"""
    # 确保输出目录存在
    os.makedirs(os.path.dirname(OUT), exist_ok=True)

    # 创建工作簿（UTF-8 编码支持中文）
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Sheet1")

    # 写入表头（第0行）
    for c, h in enumerate(HEADERS):
        ws.write(0, c, h)

    # 日期列的样式（yyyy-mm-dd 格式，模拟 U8 导出的日期列）
    date_style = xlwt.easyxf(num_format_str="yyyy-mm-dd")

    # 逐行写入数据（从第1行开始）
    # 注意列索引与 HEADERS 的对应关系（0-based）:
    #   B列=1, D列=3, E列=4, F列=5, G列=6, H列=7, I列=8, L列=11, M列=12, ...
    for r, row in enumerate(ROWS, start=1):
        ws.write(r, 1, row[0])                       # B 单据号
        ws.write(r, 3, row[1], date_style)           # D 单据日期（日期类型）
        ws.write(r, 4, row[2])                       # E 业务类型
        ws.write(r, 5, row[3])                       # F 供应商编码
        ws.write(r, 6, row[4])                       # G 部门编码
        ws.write(r, 7, row[5])                       # H 业务员编码
        ws.write(r, 8, row[6])                       # I 采购类型编码
        ws.write(r, 11, row[7])                      # L 币种
        ws.write(r, 12, row[8])                      # M 汇率
        ws.write(r, 13, row[9])                      # N 扣税类别
        ws.write(r, 15, row[10])                     # P 制单人
        ws.write(r, 16, row[11])                     # Q 存货编码
        ws.write(r, 17, row[12])                     # R 应收数量
        ws.write(r, 19, row[12])                     # T 数量
        ws.write(r, 34, row[13])                     # AI 原币含税单价
        ws.write(r, 35, row[14])                     # AJ 原币单价
        ws.write(r, 36, row[15])                     # AK 原币金额
        ws.write(r, 37, row[16])                     # AL 原币税额
        ws.write(r, 38, row[17])                     # AM 原币价税合计
        ws.write(r, 39, row[18])                     # AN 税率
        ws.write(r, 40, row[19])                     # AO 本币税额
        ws.write(r, 41, row[20])                     # AP 本币价税合计
        ws.write(r, 32, row[21])                     # AG 单价
        ws.write(r, 33, row[22])                     # AH 金额
        ws.write(r, 80, row[23])                     # CC 备注
        ws.write(r, 97, row[1], date_style)          # CT 录入日期

    # 保存工作簿
    wb.save(OUT)
    print(f"已生成测试数据: {OUT}")


# 脚本直运行时执行入口
if __name__ == "__main__":
    main()