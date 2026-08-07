# -*- coding: utf-8 -*-
"""
Excel模板写入模块 - 将整理后的数据填列进入U8导入模板
使用xlutils.copy保留模板格式，在模板第1行之后追加数据行
支持填写采购订单.xls、销售订单.xls等U8导入模板

格式规则:
  写入数据的填列格式以模板对应列的单元格格式为准。
  例如 采购订单.xls 中:
    - 业务类型/订单编号/供应商编号/计划到货日期 等列为 @ 文本格式
    - 订单日期 为 m/d/yy 日期格式
    - 金额/数量等列为 General 数值格式
  程序读取模板表头单元格格式，按各列格式转换并写入，
  确保生成的模板可被用友U8导入工具正确识别。
"""
import logging
import os
from datetime import datetime, date

import xlrd
import xlwt
from xlutils.copy import copy as xl_copy

logger = logging.getLogger("u8_tool.excel_writer")

# 常见日期格式标识（用于识别模板中的日期列）
_DATE_FORMAT_CHARS = ("y", "d", "m")
_DATE_EXCLUDE = ("@", "general", "0.00", "0.")


def is_date_format(fmt_str):
    """判断Excel格式字符串是否为日期格式"""
    if not fmt_str:
        return False
    s = fmt_str.strip().lower()
    if s in _DATE_EXCLUDE:
        return False
    if s == "general" or s == "@":
        return False
    return any(c in s for c in _DATE_FORMAT_CHARS)


class ExcelTemplateWriter:
    """读取模板文件，把字典列表数据按表头名填入模板

    注意: 本类只读取模板，绝不修改模板原文件。
    生成的文件总是输出到 output_path（或默认输出目录），
    并通过 _ensure_not_overwrite 防止误覆盖模板。

    写入时以模板各表头单元格的格式为准进行类型转换：
      - @ 文本格式  → 值转为字符串写入
      - 日期格式    → datetime/date 以日期类型写入（应用模板日期格式）
      - General     → 保留原始类型写入
    """

    def __init__(self, template_path, default_output_dir=None):
        self.template_path = template_path
        self.default_output_dir = default_output_dir
        self.headers = []
        # 各列的模板格式字符串 {col_idx: format_str}
        self._header_formats = {}
        # 按格式字符串缓存的xlwt样式
        self._styles = {}
        self._load_headers()

    def _load_headers(self):
        """加载模板表头（第0行）及每列的格式信息"""
        try:
            wb = xlrd.open_workbook(self.template_path, formatting_info=True)
            sheet = wb.sheet_by_index(0)
            self.headers = [str(sheet.cell_value(0, c)).strip() for c in range(sheet.ncols)]

            # 读取第0行各表头单元格的格式作为该列的填列格式基准
            for c in range(sheet.ncols):
                fmt_str = "General"
                try:
                    cell = sheet.cell(0, c)
                    xf_index = cell.xf_index
                    if hasattr(wb, "xf_list") and wb.xf_list:
                        fmt_key = wb.xf_list[xf_index].format_key
                        fmt_str = wb.format_map[fmt_key].format_str or "General"
                except Exception:
                    fmt_str = "General"
                self._header_formats[c] = fmt_str

            logger.info(
                "已加载模板 %s，共 %d 列，各列格式: %s",
                self.template_path, len(self.headers),
                {self.headers[i]: self._header_formats.get(i) for i in range(len(self.headers))},
            )
        except Exception as e:
            raise ValueError(f"无法读取模板文件 {self.template_path}: {e}")

    def get_headers(self):
        return list(self.headers)

    def find_column(self, header_name):
        """按表头名找到列索引"""
        for idx, h in enumerate(self.headers):
            if h == header_name:
                return idx
        return -1

    def get_column_format(self, header_name):
        """获取指定表头列的模板格式字符串（找不到返回 General）"""
        col_idx = self.find_column(header_name)
        if col_idx < 0:
            return "General"
        return self._header_formats.get(col_idx, "General")

    # ---------------------------------------------------------------
    # 样式
    # ---------------------------------------------------------------
    def _get_style(self, fmt_str):
        """按格式字符串获取（并缓存）xlwt样式"""
        fmt_str = fmt_str or "General"
        if fmt_str in self._styles:
            return self._styles[fmt_str]
        try:
            if is_date_format(fmt_str):
                # 日期列：应用模板日期格式，写入后按该格式显示
                style = xlwt.easyxf(num_format_str=fmt_str)
            elif fmt_str.strip() == "@":
                # 文本列
                style = xlwt.easyxf(num_format_str="@")
            else:
                style = xlwt.easyxf()
        except Exception:
            style = xlwt.easyxf()
        self._styles[fmt_str] = style
        return style

    # ---------------------------------------------------------------
    # 数据写入
    # ---------------------------------------------------------------
    def write_records(self, records, output_path=None):
        """
        将记录列表写入模板的副本中。
        records: [ {表头名: 值}, ... ]
        仅写入记录中存在的、且模板中存在的表头对应列。
        返回输出文件路径。

        写入格式遵循模板各列单元格格式（规则: 以采购订单.xls具体数据格式为准）。

        保护规则:
          - 绝不写入模板原文件（若output_path与模板同路径，将自动改为output/目录）
          - 未指定output_path时，自动生成到默认输出目录 output/
        """
        if output_path is None:
            # 未指定输出路径：生成到默认输出目录（output/）
            out_dir = self.default_output_dir or os.path.join(
                os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output")
            os.makedirs(out_dir, exist_ok=True)
            base_name = os.path.basename(self.template_path)
            stem, ext = os.path.splitext(base_name)
            output_path = os.path.join(out_dir, f"{stem}_filled{ext}")

        # 防覆盖保护: 输出路径不得等于模板原文件路径
        output_path = self._ensure_not_overwrite(output_path)

        # 读取原模板（保留格式）
        rb = xlrd.open_workbook(self.template_path, formatting_info=True)
        wb = xl_copy(rb)
        ws = wb.get_sheet(0)

        # 预计算列索引映射 {header: col_idx}
        col_map = {}
        for header in self.headers:
            idx = self.find_column(header)
            if idx >= 0:
                col_map[header] = idx

        # 从第1行开始写入（第0行是表头）
        start_row = 1
        written = 0
        for rec in records:
            for header, value in rec.items():
                if header not in col_map:
                    continue  # 模板中不存在的列直接跳过
                col_idx = col_map[header]
                # 以模板该列格式为准转换值
                fmt_str = self._header_formats.get(col_idx, "General")
                style = self._get_style(fmt_str)
                xl_value = self._to_xl_value(value, fmt_str)
                ws.write(start_row, col_idx, xl_value, style)
            start_row += 1
            written += 1

        # 保存输出文件
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        wb.save(output_path)
        logger.info("已生成文件 %s，共 %d 条记录", output_path, written)
        return output_path

    def _ensure_not_overwrite(self, output_path):
        """
        防覆盖保护: 若输出路径与模板原文件为同一物理文件，则自动改写到 output/ 目录。
        返回安全输出路径。模板原文件在任何情况下都不被修改。
        """
        try:
            same = os.path.normcase(os.path.abspath(output_path)) == \
                   os.path.normcase(os.path.abspath(self.template_path))
        except Exception:
            same = False

        if same:
            warn_path = output_path
            out_dir = self.default_output_dir or os.path.join(
                os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output")
            os.makedirs(out_dir, exist_ok=True)
            base_name = os.path.basename(self.template_path)
            stem, ext = os.path.splitext(base_name)
            output_path = os.path.join(out_dir, f"{stem}_filled{ext}")
            # 若仍冲突则追加时间戳
            if os.path.normcase(os.path.abspath(output_path)) == \
               os.path.normcase(os.path.abspath(self.template_path)):
                from datetime import datetime as _dt
                output_path = os.path.join(out_dir, f"{stem}_filled_{_dt.now():%Y%m%d_%H%M%S}{ext}")
            logger.warning("检测到输出路径与模板相同(%s)，已改写到安全路径: %s",
                           warn_path, output_path)
        return output_path

    def _to_xl_value(self, value, fmt_str="General"):
        """
        按模板目标列格式转换值为xlwt可识别的类型。
        fmt_str: 模板该列的格式字符串（@ 文本 / 日期格式 / General等）
        """
        if value is None:
            return ""

        # 文本格式列（@）：一律转为字符串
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
                # 无法解析则按文本写入
                return self._to_text(value)

        # General / 其他数值格式：保持原类型
        if isinstance(value, (datetime, date)):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, bool):
            return "是" if value else "否"
        return value

    @staticmethod
    def _to_text(value):
        """转换为字符串（浮点数避免科学计数法）"""
        if value is None:
            return ""
        if isinstance(value, (datetime, date)):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, float):
            if value == int(value):
                return str(int(value))
            return str(value)
        if isinstance(value, bool):
            return "是" if value else "否"
        return str(value).strip()

    @staticmethod
    def _parse_date(value):
        """将各种形式的日期值解析为 datetime/date 对象"""
        if isinstance(value, (datetime, date)):
            return value
        if isinstance(value, (int, float)):
            # Excel序列号日期
            return xlrd.xldate_as_datetime(value, 0)
        s = str(value).strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(s, fmt)
            except (ValueError, TypeError):
                continue
        raise ValueError(f"无法解析日期: {value}")


def append_record_to_template(template_path, record, output_path=None):
    """便捷函数：向模板追加单条记录"""
    writer = ExcelTemplateWriter(template_path)
    return writer.write_records([record], output_path)