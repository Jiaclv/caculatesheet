# -*- coding: utf-8 -*-
"""模板页行写入器。

每个量登记一个 key → 单元格地址；公式写成 "={D}/2+{c_in}" 这样的模板串，由 Sheet.F() 把 {key}
换成「采用值」单元格的绝对地址。行号只在生成时定一次，增删行不会牵连别处。

列：A 边距 | B 项目 | C 自动值 | D 手动覆盖（蓝） | E 采用值 | F 单位 | G:L 说明（合并）| M 备用
"""
import unicodedata

from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

from base import (FONT_NAME, align_number, fill_total, font_body, font_caption, font_subheader)

FMT = {"0": "#,##0", "1": "#,##0.0", "2": "0.00", "3": "0.000", "4": "0.0000", "6": "0.000000", "%": "0.0%"}

INPUT_FONT = Font(name=FONT_NAME, size=11, color="0000FF")        # 蓝 = 可改
WARN_INPUT_FONT = Font(name=FONT_NAME, size=11, color="C55A11")   # 橙 = 可改，但只有单台依据 / 无真值
CALC_FONT = Font(name=FONT_NAME, size=11, color="000000")         # 黑 = 本页公式
USE_FONT = Font(name=FONT_NAME, size=11, bold=True, color="000000")
LINK_FONT = Font(name=FONT_NAME, size=11, color="008000")         # 绿 = 引用其它页
LABEL_FONT = font_body()
NOTE_FONT = font_caption()
MISS_FONT = Font(name=FONT_NAME, size=11, color="C00000")         # 红 = 待补
SUB_FILL = fill_total()
NOTE_UNITS = 78            # 说明列（G:L 合并，6×11 字符宽，9 号字）一行大约能放的字符宽


def disp_w(text):
    """显示宽度：中文 / 全角算 2，其它算 1。"""
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text)


class _KeyMap:
    """str.format_map 用：{key} → 该量「采用值」单元格的绝对地址。"""

    def __init__(self, sheet):
        self.sheet = sheet

    def __getitem__(self, key):
        return self.sheet.ref(key)


class Sheet:
    def __init__(self, ws, start_row=6):
        self.ws = ws
        self.row = start_row
        self.row_of = {}        # key → 行号（采用值在 E 列）
        self.cells = {}         # key → 任意单元格绝对地址（表格里的合计等）
        self.pending = []       # 引用了后面表格的公式，等表格写完再回填

    # ---------------------------------------------------------------- 地址
    def ref(self, key):
        if key in self.cells:
            return self.cells[key]
        try:
            return f"$E${self.row_of[key]}"
        except KeyError:
            raise KeyError(f"未登记的 key：{key}") from None

    def F(self, expr):
        """把 {key} 换成采用值地址，返回 Excel 公式（expr 以 = 开头）。"""
        return expr.format_map(_KeyMap(self))

    def reg(self, key, col=None):
        """登记当前行；给了 col（列字母）就登记到那一列的单元格。"""
        if key in self.row_of or key in self.cells:
            raise ValueError(f"重复的 key：{key}")
        if col is None:
            self.row_of[key] = self.row
        else:
            self.cells[key] = f"${col}${self.row}"
        return self.row

    def new_row(self, height=20):
        rn = self.row
        self.ws.row_dimensions[rn].height = height
        self.row += 1
        return rn

    # ---------------------------------------------------------------- 版式
    def columns(self):
        """第 5 行的列标题。"""
        ws, rn = self.ws, self.row - 1
        for col, text in zip("BCDEFG", ("项目", "自动值", "手动覆盖（蓝）", "采用值", "单位", "说明")):
            c = ws.cell(row=rn, column="BCDEFG".index(col) + 2, value=text)
            c.font = font_subheader()
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=rn, start_column=7, end_row=rn, end_column=12)
        ws.row_dimensions[rn].height = 20

    def section(self, title):
        ws, rn = self.ws, self.new_row(24)
        ws.merge_cells(start_row=rn, start_column=2, end_row=rn, end_column=13)
        c = ws.cell(row=rn, column=2, value=title)
        c.font = font_subheader()
        c.alignment = Alignment(horizontal="left", vertical="center")
        for cc in range(2, 14):
            ws.cell(row=rn, column=cc).fill = SUB_FILL

    def sub(self, title):
        ws, rn = self.ws, self.new_row(20)
        ws.merge_cells(start_row=rn, start_column=2, end_row=rn, end_column=13)
        c = ws.cell(row=rn, column=2, value=title)
        c.font = USE_FONT
        c.alignment = Alignment(horizontal="left", vertical="center")

    def note(self, text, height=None):
        ws, rn = self.ws, self.new_row(height or 18)
        ws.merge_cells(start_row=rn, start_column=2, end_row=rn, end_column=13)
        c = ws.cell(row=rn, column=2, value=text)
        c.font = NOTE_FONT
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        if height is None and len(text) > 95:
            ws.row_dimensions[rn].height = 32

    def blank(self, height=8):
        self.new_row(height)

    # ---------------------------------------------------------------- 三种行
    def _label(self, label, unit, note):
        ws, rn = self.ws, self.row
        c = ws.cell(row=rn, column=2, value=label)
        c.font = LABEL_FONT
        c.alignment = Alignment(horizontal="left", vertical="center")
        u = ws.cell(row=rn, column=6, value=unit)
        u.font = NOTE_FONT
        u.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=rn, start_column=7, end_row=rn, end_column=12)
        n = ws.cell(row=rn, column=7, value="＝" + note[1:] if note.startswith("=") else note)   # 以 = 开头会被当成公式
        n.font = NOTE_FONT
        wide = disp_w(note) > NOTE_UNITS                    # 说明列（G:L 合并）一行放不下的折成两行
        n.alignment = Alignment(horizontal="left", vertical="center", wrap_text=wide)
        ws.row_dimensions[rn].height = 30 if wide else 20

    @staticmethod
    def _font(formula):
        return LINK_FONT if "!" in formula else CALC_FONT

    def _num(self, col, value, font, fmt):
        c = self.ws.cell(row=self.row, column=col, value=value)
        c.font = font
        c.alignment = align_number()
        if fmt:
            c.number_format = FMT.get(fmt, fmt)
        return c

    def inp(self, key, label, value, unit="", note="", fmt="2", warn=False, blank=False):
        """输入项：值直接写在 D 列（蓝），采用值 = D。blank=True 表示允许留空（留空时采用值也是空，而不是 0）。"""
        self.reg(key)
        self._label(label, unit, note)
        if value is not None:
            c = self._num(4, value, WARN_INPUT_FONT if warn else INPUT_FONT, fmt)
            if fmt is None:                                  # 文字输入（型号、牌号）：左对齐、不折行
                c.alignment = Alignment(horizontal="left", vertical="center")
        else:
            c = self.ws.cell(row=self.row, column=4)
            c.font, c.alignment, c.number_format = INPUT_FONT, align_number(), FMT.get(fmt, fmt) if fmt else "General"
        self._num(5, f'=IF(D{self.row}="","",D{self.row})' if blank else f"=D{self.row}", USE_FONT, fmt)
        self.new_row()

    def tri(self, key, label, auto, unit="", note="", fmt="2", over=None, warn=False):
        """三联格：C 自动值（公式）| D 手动覆盖（蓝，留空则用自动值）| E 采用值。"""
        self.reg(key)
        self._label(label, unit, note)
        if auto is not None:
            f = self.F(auto)
            self._num(3, f, self._font(f), fmt)
        d = self.ws.cell(row=self.row, column=4)
        d.font = WARN_INPUT_FONT if warn else INPUT_FONT
        d.alignment = align_number()
        if fmt:
            d.number_format = FMT.get(fmt, fmt)
        if over is not None:
            d.value = over
        self._num(5, f'=IF(D{self.row}="",C{self.row},D{self.row})', USE_FONT, fmt)
        self.new_row()

    def calc(self, key, label, formula, unit="", note="", fmt="2", defer=False):
        """纯计算行：公式直接写在 E 列。defer=True 时先占位，flush() 再回填（公式引用了后面才写的表格）。"""
        self.reg(key)
        self._label(label, unit, note)
        if defer:
            c = self.ws.cell(row=self.row, column=5)
            c.font = CALC_FONT
            c.alignment = align_number()
            if fmt:
                c.number_format = FMT.get(fmt, fmt)
            self.pending.append((c, formula))
        else:
            f = self.F(formula)
            self._num(5, f, self._font(f), fmt)
        self.new_row()

    def flush(self):
        for cell, formula in self.pending:
            f = self.F(formula)
            cell.value = f
            cell.font = self._font(f)
        self.pending = []

    # ---------------------------------------------------------------- 数据验证
    def dv(self, key, items):
        """给某个输入项/覆盖格加下拉。items 是字面列表，或以 = 开头的区域引用。"""
        formula = items.lstrip("=") if isinstance(items, str) else '"' + ",".join(items) + '"'
        dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
        self.ws.add_data_validation(dv)
        if key in self.row_of:
            dv.add(f"D{self.row_of[key]}")
        else:
            raise KeyError(f"未登记的 key：{key}")

    def dv_pos(self, key):
        dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
        dv.error, dv.errorTitle = "请填写大于 0 的数值", "输入有误"
        self.ws.add_data_validation(dv)
        dv.add(f"D{self.row_of[key]}")
