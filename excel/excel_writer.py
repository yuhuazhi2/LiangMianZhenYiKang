# -*- coding: utf-8 -*-
"""
Excel 模板写入模块
==================

本模块负责将整理好的数据填列进入 U8 导入模板文件
（如 采购订单.xls、销售订单.xls），是功能1/功能2 的输出环节。

核心技术:
  - 使用 xlutils.copy 在内存中复制模板文件，保留模板原有的
    格式设置（单元格格式、列宽、样式等）
  - 在模板第 0 行（表头）之后追加数据行
  - 严格按照模板各列单元格格式写入数据，确保生成的文件可被
    用友U8导入工具正确识别

格式规则（重要）:
  写入数据的填列格式以模板对应列的单元格格式为准。例如:
    - 业务类型/订单编号/供应商编号/计划到货日期 等列为 @ 文本格式
    - 订单日期 为 m/d/yy 日期格式
    - 金额/数量等列为 General 数值格式
  程序读取模板表头单元格格式，按各列格式转换并写入。

保护规则（重要）:
  - 本模块绝不修改模板原文件！生成的文件总是输出到 output_path
    （或默认的输出目录）
  - 如果输出路径与模板原文件相同，会自动改写为输出目录下的安全路径

典型用法:
    from excel import ExcelTemplateWriter

    writer = ExcelTemplateWriter("采购订单.xls")
    records = [{"订单编号": "CG001", "订单日期": "2026-08-10", ...}, ...]
    out_path = writer.write_records(records)
    print(out_path)  # 输出文件路径（默认 output/采购订单_filled.xls）
"""
import logging
import os
from datetime import datetime, date

import xlrd
import xlwt
from xlutils.copy import copy as xl_copy

logger = logging.getLogger("u8_tool.excel_writer")

# ============================================================
# 日期格式识别常量
# ============================================================

# 日期格式字符串中常见的格式字符。
# Excel 内部将日期格式表示为包含 y（年）/d（日）/m（月）的字符串，
# 例如 "m/d/yy"、"yyyy-mm-dd" 等。
_DATE_FORMAT_CHARS = ("y", "d", "m")

# 特殊格式：这些格式字符串虽然可能包含 m（如 0.00 的"0."），
# 但不是日期格式，需要排除在外。
#   - "@"      文本格式
#   - "general" 常规格式
#   - "0.00" / "0."  数值（两位小数/整数）格式
_DATE_EXCLUDE = ("@", "general", "0.00", "0.")


def is_date_format(fmt_str):
    """
    判断 Excel 格式字符串是否为日期格式。

    参数:
        fmt_str: Excel 单元格格式字符串（如 "m/d/yy"、"@"、"0.00"）

    返回:
        bool: True=是日期格式，False=不是

    判定逻辑:
      1. 空字符串/None → 不是日期格式
      2. 属于排除列表（@/general/0.00等）→ 不是日期格式
      3. 包含 y/d/m 任一字符 → 是日期格式
    """
    if not fmt_str:
        return False
    s = fmt_str.strip().lower()          # 统一转小写并去空格
    if s in _DATE_EXCLUDE:               # 排除明确非日期的格式
        return False
    if s == "general" or s == "@":       # 常规/文本格式（双重保险判断）
        return False
    # 只要包含 y/d/m 任一字符即认为是日期格式
    return any(c in s for c in _DATE_FORMAT_CHARS)


class ExcelTemplateWriter:
    """
    Excel 模板写入器

    负责读取模板文件，把字典列表数据按表头名填入模板副本。

    注意:
      - 本类只读取模板，绝不修改模板原文件。
      - 生成的文件总是输出到 output_path（或默认输出目录），
        并通过 _ensure_not_overwrite 防止误覆盖模板。

    写入时以模板各表头单元格的格式为准进行类型转换:
      - @ 文本格式   → 值转为字符串写入
      - 日期格式     → datetime/date 以日期类型写入（应用模板日期格式）
      - General      → 保留原始类型写入
    """

    def __init__(self, template_path, default_output_dir=None):
        """
        初始化写入器（加载模板表头及各列格式）。

        参数:
            template_path:      模板文件路径（如 采购订单.xls）
            default_output_dir: 默认输出目录；未指定输出路径时，
                                生成的文件将保存到此目录
                                （默认是项目根目录下的 output/ 文件夹）
        """
        self.template_path = template_path
        self.default_output_dir = default_output_dir
        self.headers = []              # 模板表头列表
        self._header_formats = {}      # 各列的格式字符串 {列索引: 格式}
        self._styles = {}              # 按格式字符串缓存的 xlwt 样式对象
        self._load_headers()           # 加载模板表头和各列格式

    def _load_headers(self):
        """
        加载模板表头（第0行）及每列的格式信息（私有方法）。

        说明:
          使用 formatting_info=True 打开模板，
          这一步会读取每个单元格的格式信息，
          从而拿到各表头列的格式字符串（@ / 日期格式 / General 等），
          这些格式将是后续数据写入的类型依据。
        """
        try:
            # formatting_info=True: 加载单元格格式信息（写入场景需要）
            wb = xlrd.open_workbook(self.template_path, formatting_info=True)
            sheet = wb.sheet_by_index(0)  # 取第一个工作表（U8模板通常只有一个）
            # 读取第0行作为表头（与 ExcelReader 一致的处理方式）
            self.headers = [str(sheet.cell_value(0, c)).strip() for c in range(sheet.ncols)]

            # 读取第0行各表头单元格的格式作为该列的填列格式基准
            for c in range(sheet.ncols):
                fmt_str = "General"  # 默认格式
                try:
                    # 获取单元格的格式索引，再转换为具体的格式字符串
                    cell = sheet.cell(0, c)
                    xf_index = cell.xf_index
                    if hasattr(wb, "xf_list") and wb.xf_list:
                        fmt_key = wb.xf_list[xf_index].format_key
                        fmt_str = wb.format_map[fmt_key].format_str or "General"
                except Exception:
                    # 读取格式失败时使用默认格式（不影响主流程）
                    fmt_str = "General"
                self._header_formats[c] = fmt_str

            # 记录日志：展示各列的格式识别结果，便于核对
            logger.info(
                "已加载模板 %s，共 %d 列，各列格式: %s",
                self.template_path, len(self.headers),
                {self.headers[i]: self._header_formats.get(i) for i in range(len(self.headers))},
            )
        except Exception as e:
            raise ValueError(f"无法读取模板文件 {self.template_path}: {e}")

    def get_headers(self):
        """
        返回模板表头列表（副本）。
        """
        return list(self.headers)

    def find_column(self, header_name):
        """
        按表头名查找列索引。

        参数:
            header_name: 表头名

        返回:
            列索引；找不到返回 -1
        """
        for idx, h in enumerate(self.headers):
            if h == header_name:
                return idx
        return -1

    def get_column_format(self, header_name):
        """
        获取指定表头列的模板格式字符串。

        参数:
            header_name: 表头名

        返回:
            格式字符串（如 "@"、"m/d/yy"、"General"）；找不到返回 "General"
        """
        col_idx = self.find_column(header_name)
        if col_idx < 0:
            return "General"
        return self._header_formats.get(col_idx, "General")

    # ---------------------------------------------------------------
    # 样式管理
    # ---------------------------------------------------------------
    def _get_style(self, fmt_str):
        """
        按格式字符串获取（并缓存）xlwt 样式对象。

        参数:
            fmt_str: 格式字符串（如 "m/d/yy"、"@", "General"）

        返回:
            xlwt.XFStyle 样式对象

        说明:
          同一种格式字符串只创建一次样式对象并缓存复用，
          避免大量记录写入时反复创建样式（性能优化）。
        """
        fmt_str = fmt_str or "General"
        if fmt_str in self._styles:  # 缓存命中，直接复用
            return self._styles[fmt_str]

        try:
            if is_date_format(fmt_str):
                # 日期列：应用模板日期格式，写入后按该格式显示
                # 例如模板是 "m/d/yy"，写入的日期就按 m/d/yy 显示
                style = xlwt.easyxf(num_format_str=fmt_str)
            elif fmt_str.strip() == "@":
                # 文本列：强制以文本格式写入
                style = xlwt.easyxf(num_format_str="@")
            else:
                # 常规/数值列：使用默认样式
                style = xlwt.easyxf()
        except Exception:
            # 格式字符串不合法时降级为默认样式
            style = xlwt.easyxf()

        # 缓存样式，下次同样格式直接复用
        self._styles[fmt_str] = style
        return style

    # ---------------------------------------------------------------
    # 数据写入（核心方法）
    # ---------------------------------------------------------------
    def write_records(self, records, output_path=None):
        """
        将记录列表写入模板的副本中（核心方法）。

        参数:
            records:    [ {表头名: 值}, ... ] 字典列表
            output_path: 输出文件路径；为 None 时自动生成到默认输出目录
                         （output/模板名_filled.xls）

        返回:
            实际输出文件的路径

        写入规则:
          1. 只写入记录中存在的、且模板中也存在的表头对应列
             （模板中没有的列自动忽略）
          2. 写入格式遵循模板各列单元格格式（规则详见模块顶部说明）

        保护规则:
          1. 绝不写入模板原文件（若 output_path 与模板同路径，
             将自动改为 output/ 目录）
          2. 未指定 output_path 时，自动生成到默认输出目录 output/
        """
        # ---- 1. 确定输出路径 ----
        if output_path is None:
            # 未指定输出路径：生成到默认输出目录（output/）
            out_dir = self.default_output_dir or os.path.join(
                os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output")
            os.makedirs(out_dir, exist_ok=True)
            # 默认文件名：模板名去掉扩展名 + _filled + 原扩展名
            base_name = os.path.basename(self.template_path)  # 如 "采购订单.xls"
            stem, ext = os.path.splitext(base_name)           # ("采购订单", ".xls")
            output_path = os.path.join(out_dir, f"{stem}_filled{ext}")

        # 防覆盖保护: 输出路径不得等于模板原文件路径
        output_path = self._ensure_not_overwrite(output_path)

        # ---- 2. 复制模板（保留格式） ----
        # 用 xlutils.copy 在内存中复制模板文件，
        # 原文件完全不被触碰；wb 是新文件的写入工作簿
        rb = xlrd.open_workbook(self.template_path, formatting_info=True)
        wb = xl_copy(rb)
        ws = wb.get_sheet(0)  # 取第一个工作表

        # ---- 3. 预计算列索引映射 ----
        # 将表头名 → 列索引，避免每条记录写入时重复查找
        col_map = {}
        for header in self.headers:
            idx = self.find_column(header)
            if idx >= 0:
                col_map[header] = idx

        # ---- 4. 从第1行开始写入数据 ----
        # 第0行是表头，数据行从第1行开始追加
        start_row = 1
        written = 0
        for rec in records:
            for header, value in rec.items():
                if header not in col_map:
                    continue  # 模板中不存在的列直接跳过
                col_idx = col_map[header]
                # 以模板该列格式为准转换值并获取对应样式
                fmt_str = self._header_formats.get(col_idx, "General")
                style = self._get_style(fmt_str)
                xl_value = self._to_xl_value(value, fmt_str)
                ws.write(start_row, col_idx, xl_value, style)  # 写入单元格
            start_row += 1   # 下一行
            written += 1

        # ---- 5. 保存输出文件 ----
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)  # 确保目录存在
        wb.save(output_path)
        logger.info("已生成文件 %s，共 %d 条记录", output_path, written)
        return output_path

    def _ensure_not_overwrite(self, output_path):
        """
        防覆盖保护（私有方法）: 若输出路径与模板原文件为同一物理文件，
        则自动改写到 output/ 目录，并返回安全输出路径。

        任何情况下模板原文件都不会被修改。

        参数:
            output_path: 用户期望的输出路径

        返回:
            安全的实际输出路径
        """
        try:
            # 比较规范化后的绝对路径（统一大小写、规范化分隔符）
            same = os.path.normcase(os.path.abspath(output_path)) == \
                   os.path.normcase(os.path.abspath(self.template_path))
        except Exception:
            same = False

        if same:
            warn_path = output_path  # 记录原始（危险）路径，用于日志提示
            out_dir = self.default_output_dir or os.path.join(
                os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output")
            os.makedirs(out_dir, exist_ok=True)
            base_name = os.path.basename(self.template_path)
            stem, ext = os.path.splitext(base_name)
            # 默认安全路径：output/模板名_filled.xls
            output_path = os.path.join(out_dir, f"{stem}_filled{ext}")
            # 若仍冲突（理论上不会，防御性处理）则追加时间戳
            if os.path.normcase(os.path.abspath(output_path)) == \
               os.path.normcase(os.path.abspath(self.template_path)):
                from datetime import datetime as _dt
                output_path = os.path.join(out_dir, f"{stem}_filled_{_dt.now():%Y%m%d_%H%M%S}{ext}")
            logger.warning("检测到输出路径与模板相同(%s)，已改写到安全路径: %s",
                           warn_path, output_path)
        return output_path

    def _to_xl_value(self, value, fmt_str="General"):
        """
        按模板目标列格式将 Python 值转换为 xlwt 可识别的类型。

        参数:
            value:   要写入的值（str/int/float/datetime/date/None/bool 等）
            fmt_str: 模板该列的格式字符串（@ 文本 / 日期格式 / General等）

        返回:
            转换后的 xlwt 可写值
        """
        if value is None:
            return ""  # 空值统一写为空字符串

        # 文本格式列（@）：一律转为字符串
        # 例如供应商编号、订单编号等必须为文本，防止 Excel 把长编号
        # 当作数字处理（丢失前导零、变为科学计数法等）
        if fmt_str.strip() == "@":
            return self._to_text(value)

        # 日期格式列：datetime/date 保留为日期类型，由样式控制显示格式
        if is_date_format(fmt_str):
            if isinstance(value, (datetime, date)):
                return value
            # 字符串/数值日期统一转换成日期对象，确保以模板日期格式写入
            try:
                return self._parse_date(value)
            except Exception:
                # 无法解析则按文本写入（保证数据不丢失）
                return self._to_text(value)

        # General / 其他数值格式：保持原类型
        if isinstance(value, (datetime, date)):
            return value.strftime("%Y-%m-%d")  # 日期对象转字符串写入
        if isinstance(value, bool):
            return "是" if value else "否"      # 布尔值转为中文
        return value                            # 其他类型原样写入

    @staticmethod
    def _to_text(value):
        """
        转换为字符串（浮点数避免科学计数法）。

        说明:
          - 2000.0 这种整数值浮点 → "2000"（去掉 .0）
          - 1234567890.5 带小数浮点 → "1234567890.5"
          - 防止 Python 默认 str(大浮点) 产生科学计数法
              （如 1.2345678e+12 → 会变成"1234567800000"）
        """
        if value is None:
            return ""
        if isinstance(value, (datetime, date)):
            return value.strftime("%Y-%m-%d")   # 日期统一转 "YYYY-MM-DD"
        if isinstance(value, float):
            if value == int(value):             # 浮点值恰好是整数
                return str(int(value))          # 去掉 ".0"
            return str(value)
        if isinstance(value, bool):
            return "是" if value else "否"
        return str(value).strip()

    @staticmethod
    def _parse_date(value):
        """
        将各种形式的日期值解析为 datetime/date 对象。

        支持的输入形式:
          - datetime/date 对象 → 原样返回
          - int/float          → 视为 Excel 序列号日期，转换为 datetime
          - 字符串             → 依次尝试多种常见日期格式解析

        参数:
            value: 待解析的日期值

        返回:
            datetime 对象

        异常:
            ValueError: 所有格式都解析失败时抛出
        """
        if isinstance(value, (datetime, date)):
            return value  # 本身已是日期对象，直接返回
        if isinstance(value, (int, float)):
            # Excel 序列号日期（datemode=0 表示 1900 日期系统）
            return xlrd.xldate_as_datetime(value, 0)
        # 字符串：依次尝试常见格式解析
        s = str(value).strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(s, fmt)
            except (ValueError, TypeError):
                continue
        raise ValueError(f"无法解析日期: {value}")


def append_record_to_template(template_path, record, output_path=None):
    """
    便捷函数: 向模板追加单条记录。

    参数:
        template_path: 模板文件路径
        record:        单条记录字典 {表头名: 值}
        output_path:   输出路径（None 则使用默认规则）

    返回:
        输出文件路径

    说明:
      本质是创建 ExcelTemplateWriter 并写入单条记录。
      适用于简单的一次性追加场景。
    """
    writer = ExcelTemplateWriter(template_path)
    return writer.write_records([record], output_path)