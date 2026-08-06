# -*- coding: utf-8 -*-
"""
Excel模板写入模块 - 将整理后的数据填列进入U8导入模板
使用xlutils.copy保留模板格式，在模板第1行之后追加数据行
支持填写采购订单.xls、销售订单.xls等U8导入模板
"""
import logging
import os
from datetime import datetime, date

import xlrd
import xlwt
from xlutils.copy import copy as xl_copy

logger = logging.getLogger("u8_tool.excel_writer")


class ExcelTemplateWriter:
    """读取模板文件，把字典列表数据按表头名填入模板

    注意: 本类只读取模板，绝不修改模板原文件。
    生成的文件总是输出到 output_path（或默认输出目录），
    并通过 _ensure_not_overwrite 防止误覆盖模板。
    """

    def __init__(self, template_path, default_output_dir=None):
        self.template_path = template_path
        self.default_output_dir = default_output_dir
        self.headers = []
        self._load_headers()

    def _load_headers(self):
        """加载模板表头（第0行）"""
        try:
            wb = xlrd.open_workbook(self.template_path, formatting_info=True)
            sheet = wb.sheet_by_index(0)
            self.headers = [str(sheet.cell_value(0, c)).strip() for c in range(sheet.ncols)]
            logger.info("已加载模板 %s，共 %d 列", self.template_path, len(self.headers))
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

    # ---------------------------------------------------------------
    # 数据写入
    # ---------------------------------------------------------------
    def write_records(self, records, output_path=None):
        """
        将记录列表写入模板的副本中。
        records: [ {表头名: 值}, ... ]
        仅写入记录中存在的、且模板中存在的表头对应列。
        返回输出文件路径。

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
                ws.write(start_row, col_idx, self._to_xl_value(value),
                         xlwt.easyxf("alignment: horiz center"))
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

    @staticmethod
    def _to_xl_value(value):
        """转换值为xlwt可识别的类型"""
        if value is None:
            return ""
        if isinstance(value, (datetime, date)):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, bool):
            return "是" if value else "否"
        return value


def append_record_to_template(template_path, record, output_path=None):
    """便捷函数：向模板追加单条记录"""
    writer = ExcelTemplateWriter(template_path)
    return writer.write_records([record], output_path)