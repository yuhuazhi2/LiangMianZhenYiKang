# -*- coding: utf-8 -*-
"""
【开发辅助脚本】验证 库存入库单.xls → 采购订单.xls 新映射规则与格式保持
========================================================================

用途:
  自动化验证功能1的转换规则与模板格式保持是否正确（含断言检查）。
  使用 tools/make_test_data.py 生成的测试数据（test_data/库存入库单.xls），
  并检查 采购订单.xls 模板原文件是否被修改。

验证内容:
  1. 记录模板原文件 MD5（用于最后对比是否被修改）
  2. 读取源测试数据文件（表头与记录）
  3. 数据转换（含有效性规则: 数量必须>0）:
     - 断言: 有效记录2条、被跳过1条（负数数量行）
     - 断言: 订单编号/业务类型/计划到货日期 映射正确
  4. 写入模板并检查输出文件单元格类型与格式:
     - 订单日期: xlrd 日期类型(3)，格式含 "d"
     - 订单编号/业务类型/计划到货日期: 文本类型(1)
     - 主计量数量/表头税率/税率/是否含税: 取值正确
     - 本币单价/本币金额/供应商编号/币种/汇率: 取值正确
  5. 断言模板原文件 MD5 未变（模板未被修改）

运行方式（命令行）:
    python tools/verify_new_rule.py

提示:
  这是开发期验证脚本，业务运行不需要。
  需先运行 tools/make_test_data.py 生成测试数据。
"""
import hashlib
import os
import sys

import xlrd

# 确保项目根目录在模块搜索路径中
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

# 测试数据文件（由 tools/make_test_data.py 生成）
TEST_SOURCE = os.path.join(BASE_DIR, "test_data", "库存入库单.xls")
# 采购订单模板文件
TEMPLATE = os.path.join(BASE_DIR, "采购订单.xls")
# 输出目录与输出文件
OUT_DIR = os.path.join(BASE_DIR, "output")
OUT_FILE = os.path.join(OUT_DIR, "采购订单_verify.xls")


def file_md5(path):
    """
    计算文件的 MD5 校验值。

    参数:
        path: 文件路径

    返回:
        MD5 十六进制字符串

    说明:
      用于验证模板原文件在处理前后是否被修改。
    """
    with open(path, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()


def main():
    """主函数: 执行完整的规则验证流程"""
    print("=" * 70)
    print("验证: 库存入库单.xls → 采购订单.xls（新规则）")
    print("=" * 70)

    # ---- 1. 记录模板原始哈希 ----
    tpl_before = file_md5(TEMPLATE)

    # ---- 2. 读取源文件 ----
    from excel import ExcelReader
    reader = ExcelReader(TEST_SOURCE)
    headers = reader.get_headers()
    print(f"\n[1] 源文件表头（前10列）: {headers[:10]}")
    print(f"    B列单据号索引={headers.index('单据号')}, D列单据日期索引={headers.index('单据日期')}, "
          f"E列业务类型索引={headers.index('业务类型')}")

    records = reader.read_all_records()
    print(f"    读取记录数: {len(records)}")
    # 打印每条记录的概要信息
    for r in records:
        print(f"      单据号={r.get('单据号')}, 单据日期={r.get('单据日期')}, 业务类型={r.get('业务类型')}")

    # ---- 3. 数据转换（含有效性规则与跳过统计） ----
    from services.data_transform import (
        create_purchase_order_records,
        create_purchase_order_records_with_count,
    )
    mapped, skipped = create_purchase_order_records_with_count(TEST_SOURCE)
    print(f"\n[2] 映射转换记录数: {len(mapped)}, 被舍弃记录数: {skipped}")
    print(f"    有效性规则: T列'数量'必须为正数(>0)，否则该行跳过不处理")

    # 断言1: 有效记录应为2条（负数数量行被跳过）
    assert len(mapped) == 2, f"应为2条有效记录(负数数量行被跳过)，实际: {len(mapped)}"
    # 断言2: 跳过的记录数应为1（那条负数数量记录）
    assert skipped == 1, f"应跳过1条数量不为正数的记录，实际: {skipped}"
    # 断言3: 负数数量行的单据号不应出现在结果中
    order_ids = [rec.get("订单编号") for rec in mapped]
    assert "RK20240801003" not in order_ids, "负数数量行 RK20240801003 不应出现在结果中"
    print("    断言通过: 数量为-50的记录 RK20240801003 已被跳过，仅保留正数数量记录")
    rec0 = mapped[0]
    print(f"    第一条记录键: {sorted(rec0.keys())}")
    print(f"    订单编号={rec0.get('订单编号')!r}")
    print(f"    业务类型={rec0.get('业务类型')!r}")
    print(f"    订单日期={rec0.get('订单日期')!r} (type={type(rec0.get('订单日期')).__name__})")
    print(f"    计划到货日期={rec0.get('计划到货日期')!r} (type={type(rec0.get('计划到货日期')).__name__})")

    # 映射规则断言
    assert rec0.get("订单编号") == "RK20240801001", "订单编号映射错误"
    assert rec0.get("业务类型") == "普通采购", "业务类型映射错误"
    assert rec0.get("计划到货日期") == "2024-08-01", "计划到货日期应为2024-08-01"
    print("    断言通过: 单据号→订单编号, E列业务类型→业务类型, 单据日期→订单日期+计划到货日期")

    # ---- 4. 写入模板 ----
    from excel import ExcelTemplateWriter
    writer = ExcelTemplateWriter(TEMPLATE, default_output_dir=OUT_DIR)
    print(f"\n[3] 模板各列格式:")
    # 打印关键列的格式（验证格式识别）
    for h in ["业务类型", "订单编号", "订单日期", "计划到货日期", "供应商编号", "主计量数量", "原币含税单价"]:
        print(f"      {h}: {writer.get_column_format(h)!r}")

    out = writer.write_records(mapped, OUT_FILE)
    print(f"    输出文件: {out}")

    # ---- 5. 验证输出文件内容与格式 ----
    print(f"\n[4] 验证输出文件格式:")
    wb = xlrd.open_workbook(out, formatting_info=True)
    sheet = wb.sheet_by_index(0)
    print(f"    行数={sheet.nrows}, 列数={sheet.ncols}")
    # 打印每行非空单元格（核对写入的数据）
    for row in range(1, sheet.nrows):
        vals = {}
        for c in range(sheet.ncols):
            v = sheet.cell_value(row, c)
            if v != "" and v is not None:
                vals[c] = v
        print(f"    行{row}(非空): {vals}")

    def cell_info(r, c):
        """
        读取单元格类型、值、格式字符串（供断言使用）。

        参数:
            r: 行索引
            c: 列索引

        返回:
            (单元格类型, 值, 格式字符串)
        """
        cell = sheet.cell(r, c)
        ctype = cell.ctype  # 1=文本, 2=数值, 3=日期
        fmt = wb.format_map[wb.xf_list[cell.xf_index].format_key].format_str
        return ctype, cell.value, fmt

    print("\n    单元格类型检查(规则1: 格式以模板对应列为准):")
    # 订单日期(列2)应为日期类型且格式含"d"
    ctype, val, fmt = cell_info(1, 2)
    print(f"      订单日期[2]: ctype={ctype}({'日期' if ctype==3 else '文本' if ctype==1 else '数值'}), "
          f"值={val!r}, 格式={fmt!r}")
    assert ctype == 3 and "d" in fmt.lower(), f"订单日期未按模板日期格式写入: ctype={ctype}, fmt={fmt}"
    # 订单编号(列1)应为文本格式
    ctype, val, fmt = cell_info(1, 1)
    print(f"      订单编号[1]: ctype={ctype}({'文本' if ctype==1 else '其他'}), 值={val!r}, 格式={fmt!r}")
    assert ctype == 1, f"订单编号未按模板文本格式写入: ctype={ctype}"
    # 业务类型(列0)应为文本格式
    ctype, val, fmt = cell_info(1, 0)
    print(f"      业务类型[0]: ctype={ctype}({'文本' if ctype==1 else '其他'}), 值={val!r}, 格式={fmt!r}")
    assert ctype == 1, f"业务类型未按模板文本格式写入: ctype={ctype}"
    # 计划到货日期(列57)应为文本格式(@)
    ctype, val, fmt = cell_info(1, 57)
    print(f"      计划到货日期[57]: ctype={ctype}({'文本' if ctype==1 else '其他'}), 值={val!r}, 格式={fmt!r}")
    assert ctype == 1, f"计划到货日期未按模板文本格式写入: ctype={ctype}"
    # 主计量数量(列41)取源文件T列"数量"，按模板@文本格式写入为 "100"
    ctype, val, fmt = cell_info(1, 41)
    print(f"      主计量数量[41]: ctype={ctype}({'文本' if ctype==1 else '数值' if ctype==2 else '其他'}), 值={val!r}, 格式={fmt!r}")
    assert str(val).strip() in ("100", "100.0"), f"主计量数量应取T列数量100，实际: {val!r}"
    # 是否含税(列4)应填列 0，按模板 @ 文本格式写入为 "0"
    ctype, val, fmt = cell_info(1, 4)
    print(f"      是否含税[4]: ctype={ctype}({'文本' if ctype==1 else '其他'}), 值={val!r}, 格式={fmt!r}")
    assert str(val).strip() == "0", f"是否含税应填列0，实际: {val!r}"
    assert ctype == 1, f"是否含税未按模板文本格式写入: ctype={ctype}"
    # 规则10: 表头税率(列16) = 源AN列税率 13
    ctype, val, fmt = cell_info(1, 16)
    print(f"      表头税率[16]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert str(val).strip() in ("13", "13.0"), f"表头税率应为13，实际: {val!r}"
    # 规则9: 税率(列49) = 源AN列税率 13
    ctype, val, fmt = cell_info(1, 49)
    print(f"      税率[49]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert str(val).strip() in ("13", "13.0"), f"税率应为13，实际: {val!r}"
    # 规则16: 本币单价(列50) = 源AG列"单价" 4.8
    ctype, val, fmt = cell_info(1, 50)
    print(f"      本币单价[50]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert abs(float(val) - 4.8) < 1e-9, f"本币单价应取AG列单价4.8，实际: {val!r}"
    # 规则17: 本币金额(列51) = 源AH列"金额" 480.0
    ctype, val, fmt = cell_info(1, 51)
    print(f"      本币金额[51]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert abs(float(val) - 480.0) < 1e-9, f"本币金额应取AH列金额480，实际: {val!r}"
    # 规则5: 供应商编号(列3) = 源F列供应商编码 01001
    ctype, val, fmt = cell_info(1, 3)
    print(f"      供应商编号[3]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert str(val).strip() == "01001", f"供应商编号应为01001，实际: {val!r}"
    # 规则7/8: 币种(列14)/汇率(列15)
    ctype, val, fmt = cell_info(1, 14)
    print(f"      币种[14]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert str(val).strip() == "人民币", f"币种应为人民币，实际: {val!r}"
    ctype, val, fmt = cell_info(1, 15)
    print(f"      汇率[15]: ctype={ctype}, 值={val!r}, 格式={fmt!r}")
    assert abs(float(val) - 1.0) < 1e-9, f"汇率应为1，实际: {val!r}"

    # ---- 6. 验证模板原文件未被修改 ----
    tpl_after = file_md5(TEMPLATE)
    print(f"\n[5] 模板原文件完整性: 修改前MD5={tpl_before[:16]}... 修改后MD5={tpl_after[:16]}...")
    assert tpl_before == tpl_after, "采购订单.xls 模板原文件被修改！"
    print("    模板原文件未被修改覆盖 [OK]")

    print("\n" + "=" * 70)
    print("全部验证通过 [OK]")
    print("=" * 70)


# 脚本直运行时执行入口
if __name__ == "__main__":
    main()