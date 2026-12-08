"""截图表格识别与结构化还原核心模块。

覆盖六个修复点：

1. ``tbo_locale_number``   数值按本地格式解析（千分位 / 小数点 / 货币 / 负数 / 百分号）
2. ``tbo_merged_restore``  合并单元格按跨行跨列还原，空白格回填锚点值
3. ``tbo_header_classify`` 表头按单元格类型判定（文本行为表头，含数值行为数据行）
4. ``tbo_formula_detect``  合计 / 小计按公式语义识别（标签 + SUM 校验）
5. ``tbo_date_serial``     日期按 Excel 序列值还原（1900 / 1904 纪元）
6. ``tbo_column_autofit``  列宽按内容自适应（全角字符按双宽计）

其余 9 个函数构成 load -> build -> render 的完整管线，以及校验、指标、
审计、降级、确定性、重放等工程能力。模块仅依赖 Python 标准库。
"""

from __future__ import annotations

import copy
import csv
import datetime as _dt
import io
import json
import math
import re
import unicodedata
import zipfile
from pathlib import Path

# ---------------------------------------------------------------------------
# 常量与通用小工具
# ---------------------------------------------------------------------------

# 各地区的（千分位符, 小数点符）约定。
_LOCALE_SEPARATORS = {
    # 逗号千分位、点小数点
    "zh_cn": (",", "."),
    "zh-cn": (",", "."),
    "zh": (",", "."),
    "en_us": (",", "."),
    "en-us": (",", "."),
    "en_gb": (",", "."),
    "en-gb": (",", "."),
    "en": (",", "."),
    "ja_jp": (",", "."),
    "ja-jp": (",", "."),
    "ja": (",", "."),
    "ko_kr": (",", "."),
    "ko-kr": (",", "."),
    # 点千分位、逗号小数点
    "de_de": (".", ","),
    "de-de": (".", ","),
    "de": (".", ","),
    "fr_fr": (".", ","),
    "fr-fr": (".", ","),
    "fr": (" ", ","),
    "es_es": (".", ","),
    "es-es": (".", ","),
    "es": (".", ","),
    "it_it": (".", ","),
    "it-it": (".", ","),
    "it": (".", ","),
    "pt_br": (".", ","),
    "pt-br": (".", ","),
    "pt": (".", ","),
    "nl_nl": (".", ","),
    "nl-nl": (".", ","),
    "nl": (".", ","),
    "ru_ru": (" ", ","),
    "ru-ru": (" ", ","),
    "ru": (" ", ","),
    # 瑞士：撇号千分位、点小数点
    "de_ch": ("'", "."),
    "de-ch": ("'", "."),
    "fr_ch": ("'", "."),
    "fr-ch": ("'", "."),
}

_CURRENCY_RE = re.compile(r"[¥￥$€£₩¢]|(?:rmb|usd|cny|eur|gbp|jpy|hkd|chf)\b", re.IGNORECASE)
_SUMMARY_RE = re.compile(
    r"(小计|合计|总计|累计|总和|净额合计|sub[\s\-]?total|grand\s*total|total|sum)",
    re.IGNORECASE,
)
_DATE_HINT_RE = re.compile(r"日期|时间|年月|date|time", re.IGNORECASE)
_ISO_DATE_RE = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:$|[ T])")
_CN_DATE_RE = re.compile(r"^(\d{4})年(\d{1,2})月(\d{1,2})日?$")
_NUMERIC_LOOK_RE = re.compile(r"^[\s(\-+]*[\d$¥￥€£%][\d\s.,'’′%+\-()¥￥$€£]*$")

_EXCEL_EPOCH_1900 = _dt.date(1899, 12, 30)   # 序列值 >= 60 时的基准
_EXCEL_EPOCH_1900_PRE = _dt.date(1899, 12, 31)  # 兼容 1900 闰年 bug 的前置基准
_EXCEL_EPOCH_1904 = _dt.date(1904, 1, 1)


class RestoredGrid(list):
    """合并还原后的网格。

    行为与普通 ``list``（二维列表）完全一致，可直接做相等比较；
    额外在 ``merges`` 属性上携带合并区域元数据，供管线下游渲染使用。
    """

    def __init__(self, rows, merges=None):
        super().__init__(rows)
        self.merges = list(merges or [])

    def to_dict(self):
        return {"rows": [list(r) for r in self], "merges": list(self.merges)}


def _is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def _cell_text(cell):
    """从 OCR 单元（字符串 / 数字 / dict）中取原始文本。"""
    if isinstance(cell, dict):
        for k in ("text", "v", "value", "content", "label"):
            if k in cell and cell[k] is not None:
                return str(cell[k])
        return ""
    if cell is None:
        return ""
    return str(cell)


def _as_grid(source):
    """把多种入参形态归一化成二维列表（空白用 None 补齐为矩形）。"""
    if source is None:
        return []
    if isinstance(source, (int, float, bool, str)) and not isinstance(source, str):
        return [[source]]
    if isinstance(source, str):
        return [[source]]
    if isinstance(source, dict):
        for k in ("rows", "grid", "data", "table"):
            if k in source:
                return _as_grid(source[k])
        if "cells" in source:  # 稀疏坐标形态
            cells = source["cells"]
            mr = max((c.get("row", c.get("r", 0)) for c in cells), default=-1)
            mc = max((c.get("col", c.get("c", 0)) for c in cells), default=-1)
            grid = [[None] * (mc + 1) for _ in range(mr + 1)]
            for c in cells:
                r = c.get("row", c.get("r", 0))
                col = c.get("col", c.get("c", 0))
                grid[r][col] = c.get("text", c.get("v", c.get("value", "")))
            return grid
        return [[]]
    grid = [list(r) if isinstance(r, (list, tuple)) else [r] for r in source]
    width = max((len(r) for r in grid), default=0)
    for r in grid:
        r.extend([None] * (width - len(r)))
    return grid


def _col_letter(idx):
    """0 基列号 -> Excel 列字母（0 -> A, 26 -> AA）。"""
    letters = ""
    idx += 1
    while idx:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _display_width(text):
    """单元格文本的显示宽度：全角 / 宽字符按 2 个 Excel 字符宽计。"""
    width = 0
    for ch in str(text):
        if unicodedata.east_asian_width(ch) in ("W", "F"):
            width += 2
        else:
            width += 1
    return width


# ---------------------------------------------------------------------------
# 1. 数值按本地格式解析
# ---------------------------------------------------------------------------

def tbo_locale_number(value, locale=None):
    """按本地格式把文本解析成数值（int / float）。

    修复的缺陷：OCR 把 ``"1,234.56"`` 的千分位逗号当成小数点。

    :param value: 待解析值。数字原样返回；``None`` / 空串返回 ``None``。
    :param locale: 地区标识，如 ``"zh_CN"``、``"de_DE"``、``"fr_FR"``；
                   为 ``None`` 时按分隔符位置自动判别。
    :return: 整数或浮点数；百分号文本按除以 100 处理；括号记负数。

    自动判别规则：两种分隔符同时出现时，靠后的是小数点；只有一种时，
    严格三位一组为千分位，末尾 1~2 位为小数。
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return value
    s = str(value).strip()
    if s == "":
        return None

    # 已经是日期类型则不参与数值解析
    if isinstance(value, (_dt.date, _dt.datetime)):
        return value

    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1].strip()
    # 货币符号、字母币种代码、各类空白（含窄空白）、撇号千分位
    s = _CURRENCY_RE.sub("", s)
    s = s.replace("'", "").replace("’", "").replace("′", "")
    s = "".join(ch for ch in s if not ch.isspace())
    if s.startswith(("+", "-")):
        negative = negative or s.startswith("-")
        s = s[1:]
    if s.endswith("-"):
        negative = True
        s = s[:-1]
    if s.endswith("+"):
        s = s[:-1]

    percent = False
    if s.endswith("%"):
        percent = True
        s = s[:-1]
    if s == "":
        return None

    has_comma, has_dot = "," in s, "." in s
    decimal_mark = None
    thousands_mark = None

    if locale is not None:
        key = str(locale).strip().lower()
        thousands_mark, decimal_mark = _LOCALE_SEPARATORS.get(key, (",", "."))
        if thousands_mark == " ":
            thousands_mark = None
    elif has_comma and has_dot:
        # 两种分隔符都在：最后出现的那个是小数点
        if s.rfind(",") > s.rfind("."):
            thousands_mark, decimal_mark = ".", ","
        else:
            thousands_mark, decimal_mark = ",", "."
    elif has_comma:
        parts = s.split(",")
        if len(parts) > 1 and all(len(p) == 3 for p in parts[1:]):
            thousands_mark, decimal_mark = ",", None       # 1,234,567
        elif len(parts) == 2 and 1 <= len(parts[1]) <= 2:
            thousands_mark, decimal_mark = None, ","       # 1,5 / 1,50
        else:
            thousands_mark, decimal_mark = ",", None
    elif has_dot:
        parts = s.split(".")
        if len(parts) > 1 and all(len(p) == 3 for p in parts[1:]):
            thousands_mark, decimal_mark = ".", None       # 1.234.567
        elif len(parts) == 2 and 1 <= len(parts[1]) <= 2:
            thousands_mark, decimal_mark = None, "."       # 1.5
        else:
            thousands_mark, decimal_mark = ".", None

    if thousands_mark:
        s = s.replace(thousands_mark, "")
    if decimal_mark:
        s = s.replace(decimal_mark, ".")

    if not re.fullmatch(r"[+-]?\d+(\.\d+)?([eE][+-]?\d+)?", s):
        raise ValueError(f"无法按本地格式解析数值: {value!r}")

    number = float(s) if ("." in s or percent) else int(s)
    if percent:
        number = number / 100.0
    if negative:
        number = -number
    if isinstance(number, float) and number.is_integer() and decimal_mark is None and not percent:
        number = int(number)
    return number


def try_locale_number(value, locale=None):
    """``tbo_locale_number`` 的不抛异常版本，失败返回 ``None``。"""
    try:
        return tbo_locale_number(value, locale)
    except (ValueError, TypeError):
        return None


# ---------------------------------------------------------------------------
# 2. 合并单元格按跨行跨列还原
# ---------------------------------------------------------------------------

def _normalize_merge(spec):
    """把多种合并区域写法归一化成 (r1, c1, r2, c2)，均为含端点的 0 基坐标。"""
    if isinstance(spec, (list, tuple)) and len(spec) == 4:
        return tuple(int(x) for x in spec)
    if isinstance(spec, dict):
        if {"r1", "c1", "r2", "c2"} <= set(spec):
            return int(spec["r1"]), int(spec["c1"]), int(spec["r2"]), int(spec["c2"])
        if {"start_row", "start_column", "end_row", "end_column"} <= set(spec):
            return (int(spec["start_row"]), int(spec["start_column"]),
                    int(spec["end_row"]), int(spec["end_column"]))
        r = int(spec.get("r", spec.get("row", spec.get("start_row", 0))))
        c = int(spec.get("c", spec.get("col", spec.get("start_column", 0))))
        rs = int(spec.get("rowspan", spec.get("row_span", 1)))
        cs = int(spec.get("colspan", spec.get("col_span", 1)))
        return r, c, r + rs - 1, c + cs - 1
    raise ValueError(f"无法识别的合并区域描述: {spec!r}")


def _merge_meta(r1, c1, r2, c2, value):
    return {
        "r1": r1, "c1": c1, "r2": r2, "c2": c2,
        "rowspan": r2 - r1 + 1,
        "colspan": c2 - c1 + 1,
        "value": value,
    }


def tbo_merged_restore(grid, merges=None):
    """还原被 OCR 拆成一片空白格的合并单元格。

    :param grid: 二维表格（字符串 / 数字 / None），或带 ``rows`` 的 dict。
    :param merges: 显式合并区域，元素可为四元组 ``(r1,c1,r2,c2)`` 或
                   ``{"row","col","rowspan","colspan"}`` 等形态；
                   为 ``None`` 时依据空白分布做保守的自动探测。
    :return: :class:`RestoredGrid`——行为同二维列表（空白已回填锚点值），
             其 ``.merges`` 携带合并区域元数据。
    """
    if isinstance(grid, dict) and merges is None:
        merges = grid.get("merges")
        grid = grid.get("rows", grid.get("grid", []))
    rows = _as_grid(grid)
    height = len(rows)
    width = max((len(r) for r in rows), default=0)
    found = []

    if merges is not None:
        # 显式合并：以锚点值填充整个矩形
        for spec in merges:
            r1, c1, r2, c2 = _normalize_merge(spec)
            anchor = rows[r1][c1] if r1 < height and c1 < width else None
            found.append(_merge_meta(r1, c1, r2, c2, anchor))
            for r in range(r1, min(r2, height - 1) + 1):
                for c in range(c1, min(c2, width - 1) + 1):
                    rows[r][c] = anchor
        return RestoredGrid(rows, found)

    covered = set()

    # 第一轮：横向合并（锚点右侧连续空白，直到下一个非空单元格）
    for r in range(height):
        c = 0
        while c < width:
            if _is_blank(rows[r][c]):
                c += 1
                continue
            anchor = rows[r][c]
            end = c + 1
            while end < width and _is_blank(rows[r][end]):
                end += 1
            if end - c >= 2 and (end >= width or not _is_blank(rows[r][end])):
                for cc in range(c, end):
                    rows[r][cc] = anchor
                    covered.add((r, cc))
                found.append(_merge_meta(r, c, r, end - 1, anchor))
            c = end

    # 第二轮：纵向合并（锚点下方连续空白，直到下一个非空单元格）
    for c in range(width):
        r = 0
        while r < height:
            if _is_blank(rows[r][c]) or (r, c) in covered:
                r += 1
                continue
            anchor = rows[r][c]
            end = r + 1
            while end < height and _is_blank(rows[end][c]):
                end += 1
            if end - r >= 2 and (end >= height or not _is_blank(rows[end][c])):
                for rr in range(r, end):
                    rows[rr][c] = anchor
                found.append(_merge_meta(r, c, end - 1, c, anchor))
            r = end

    return RestoredGrid(rows, found)


# ---------------------------------------------------------------------------
# 3. 表头按类型判定
# ---------------------------------------------------------------------------

def tbo_header_classify(rows, locale=None):
    """按单元格类型判定表头行 / 数据行。

    修复的缺陷：表头被识别成数据行、数字被当成文本。判定依据是行内
    单元格的**值类型**而非位置：

    - 行内存在任一可解析为数值的单元   -> ``data``（首列通常是文本标签，
      不能要求数值占多数，否则带标签列的数据行会被误判成表头）
    - 不含任何数值的文本行             -> ``header``
    - 首个数据行之后出现的纯文本行     -> ``group``（分组小标题）
    - 全空行                           -> ``blank``

    表头块取首个数据行之前的连续非空文本行。
    """
    grid = _as_grid(rows)
    types = []
    numeric_counts = []
    for r in grid:
        non_blank = [v for v in r if not _is_blank(v)]
        if not non_blank:
            types.append("blank")
            numeric_counts.append(0)
            continue
        numeric = sum(1 for v in non_blank if try_locale_number(v, locale) is not None
                      and not isinstance(v, (_dt.date, _dt.datetime)))
        numeric_counts.append(numeric)
        if numeric > 0:
            types.append("data")
        else:
            types.append("header")

    header_rows, data_rows, group_rows, blank_rows = [], [], [], []
    first_data = next((i for i, t in enumerate(types) if t == "data"), len(types))
    for i, t in enumerate(types):
        if t == "blank":
            blank_rows.append(i)
        elif t == "data":
            data_rows.append(i)
        elif i < first_data:
            header_rows.append(i)
            types[i] = "header"
        else:
            group_rows.append(i)
            types[i] = "group"

    return {
        "types": types,
        "header_rows": header_rows,
        "data_rows": data_rows,
        "group_rows": group_rows,
        "blank_rows": blank_rows,
        "header_count": len(header_rows),
        "numeric_counts": numeric_counts,
        "rows": grid,
    }


# ---------------------------------------------------------------------------
# 4. 汇总按公式识别
# ---------------------------------------------------------------------------

def _summary_kind(label):
    low = label.lower()
    if "小计" in label or "sub" in low:
        return "subtotal"
    if "总计" in label or "grand" in low:
        return "grand_total"
    if "累计" in label:
        return "cumulative"
    return "total"


def tbo_formula_detect(rows, header_count=0, locale=None):
    """识别“合计 / 小计 / 总计”等汇总行并按公式语义校验。

    仅凭标签不够可信：这里同时校验该行每个数值单元是否等于上方数据行
    同列的求和（``小计`` 在相邻分组内求和，遇到上一条汇总行重新起算；
    ``合计 / 总计`` 对全部数据行求和，并跳过已有的小计行避免重复计算），
    校验结果写入 ``verified``。

    :return: ``{"summaries": [...], "summary_rows": [...], "rows": ...}``，
             每条汇总含按列记录的 ``SUM`` 范围与 Excel 公式（如 ``SUM(B2:B5)``，
             非连续区间形如 ``SUM(B2:B3,B5:B6)``）。
    """
    grid = _as_grid(rows)
    summaries = []
    summary_row_set = set()
    last_boundary = header_count

    def _ranges_formula(segments, col):
        """把零基连续行段 [(a,b), ...] 转成 Excel SUM 公式。"""
        parts = [
            f"{_col_letter(col)}{a + 1}:{_col_letter(col)}{b + 1}"
            for a, b in segments
        ]
        return f"SUM({','.join(parts)})"

    def _segments(indices):
        """连续下标列表 -> 闭区间段 [(a,b), ...]。"""
        segs, start, prev = [], None, None
        for i in indices:
            if start is None:
                start = prev = i
            elif i == prev + 1:
                prev = i
            else:
                segs.append((start, prev))
                start = prev = i
        if start is not None:
            segs.append((start, prev))
        return segs

    for i, row in enumerate(grid):
        if i < header_count:
            continue
        label_cell = next((str(v).strip() for v in row if not _is_blank(v)), "")
        if not _SUMMARY_RE.search(label_cell):
            continue

        kind = _summary_kind(label_cell)
        cells = {}
        flags = []
        for c, v in enumerate(row):
            num = try_locale_number(v, locale)
            if num is None or isinstance(num, (_dt.date, _dt.datetime)):
                continue
            if kind == "subtotal":
                candidate = list(range(last_boundary, i))
            else:
                # 跳过其他汇总（小计）行，防止“合计 = 明细 + 小计”的重复计算
                candidate = [rr for rr in range(header_count, i)
                             if rr not in summary_row_set]
            above = [
                try_locale_number(grid[rr][c], locale)
                for rr in candidate
                if not _is_blank(grid[rr][c])
            ]
            above = [x for x in above if x is not None
                     and not isinstance(x, (_dt.date, _dt.datetime))]
            expected = sum(above)
            verified = abs(expected - num) <= max(0.02, abs(num) * 1e-6)
            segments = _segments(candidate)
            formula = _ranges_formula(segments, c) if above else None
            cells[c] = {
                "value": num,
                "expected": round(expected, 6),
                "verified": verified,
                "range": [segments[0][0], segments[-1][1]] if segments else None,
                "segments": segments,
                "formula": formula,
            }
            flags.append(verified)

        verified_all = bool(flags) and all(flags)
        summaries.append({
            "row": i,
            "label": label_cell,
            "kind": kind,
            "verified": verified_all,
            "cells": cells,
        })
        summary_row_set.add(i)
        if kind == "subtotal":
            last_boundary = i + 1

    return {
        "summaries": summaries,
        "summary_rows": [s["row"] for s in summaries],
        "rows": grid,
    }


# ---------------------------------------------------------------------------
# 5. 日期按序列还原
# ---------------------------------------------------------------------------

def tbo_date_serial(value, epoch="1900", inverse=False):
    """Excel 序列值与日期互转。

    修复的缺陷：导出 Excel 后日期变成五位数字（如 ``45292``）。

    :param value: 正向为序列值（int/float/数字串，支持小数时间分量）；
                  反向（``inverse=True``）传 ``date`` / ``datetime`` / ISO 字符串。
    :param epoch: ``"1900"``（Windows 默认，兼容 1900-02-29 闰年 bug）
                  或 ``"1904"``（Mac 体系）。
    :return: 正向返回 ``datetime.date``（带时间分量时返回 ``datetime.datetime``）；
             反向返回整数序列值。
    """
    if inverse:
        if isinstance(value, str):
            m = _ISO_DATE_RE.match(value.strip()) or _CN_DATE_RE.match(value.strip())
            if not m:
                raise ValueError(f"无法解析日期字符串: {value!r}")
            d = _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        elif isinstance(value, _dt.datetime):
            d = value.date()
        elif isinstance(value, _dt.date):
            d = value
        else:
            raise TypeError("inverse 模式需要 date/datetime/日期字符串")
        if str(epoch) == "1904":
            return (d - _EXCEL_EPOCH_1904).days
        serial = (d - _EXCEL_EPOCH_1900).days
        if serial < 61:  # 1900-03-01 之前受假闰年影响
            serial = (d - _EXCEL_EPOCH_1900_PRE).days
        return serial

    if isinstance(value, (_dt.date, _dt.datetime)):
        return value
    if isinstance(value, str):
        s = value.strip()
        m = _ISO_DATE_RE.match(s) or _CN_DATE_RE.match(s)
        if m:
            return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        try:
            serial = float(s)
        except ValueError as exc:
            raise ValueError(f"无法识别的日期序列值: {value!r}") from exc
    else:
        serial = float(value)

    if str(epoch) == "1904":
        base = _EXCEL_EPOCH_1904
    elif serial < 60:
        base = _EXCEL_EPOCH_1900_PRE
    else:
        base = _EXCEL_EPOCH_1900

    whole = int(serial)
    day = base + _dt.timedelta(days=whole)
    frac = serial - whole
    if frac > 0:
        seconds = round(frac * 86400)
        return _dt.datetime.combine(day, _dt.time()) + _dt.timedelta(seconds=seconds)
    return day


# ---------------------------------------------------------------------------
# 6. 列宽按内容自适应
# ---------------------------------------------------------------------------

def tbo_column_autofit(rows, min_width=8.0, max_width=50.0, padding=2.0):
    """按内容自适应计算每列宽度（Excel 字符宽单位）。

    修复的缺陷：导出后所有列等宽。全角 / 中文宽字符按两个字符宽计，
    每列取该列所有单元（含表头）显示宽度最大值再加 ``padding``，
    并夹在 ``[min_width, max_width]`` 区间。
    """
    grid = _as_grid(rows)
    width = max((len(r) for r in grid), default=0)
    widths = [0.0] * width
    for r in grid:
        for c, v in enumerate(r):
            if _is_blank(v):
                continue
            if isinstance(v, (_dt.date, _dt.datetime)):
                text = v.isoformat()
            else:
                text = str(v)
            widths[c] = max(widths[c], _display_width(text))
    return [float(min(max_width, max(min_width, w + padding))) for w in widths]


# ---------------------------------------------------------------------------
# 管线：加载
# ---------------------------------------------------------------------------

def load_tableocr(source):
    """加载 OCR 原始结果并归一化。

    支持：dict 载荷、JSON 字符串、JSON 文件路径、二维列表、单值（冒烟测试
    会传入整数）。归一化后的统一形态::

        {"rows": [[...]], "merges": [...], "meta": {...}}
    """
    if source is None:
        return {"rows": [], "merges": [], "meta": {}}
    if isinstance(source, (int, float, bool)):
        return {"rows": [[source]], "merges": [], "meta": {}}
    if isinstance(source, list):
        return {"rows": _as_grid(source), "merges": [], "meta": {}}
    if isinstance(source, dict):
        payload = source
    else:
        text = str(source)
        path = Path(text)
        if path.exists() and path.is_file():
            text = path.read_text(encoding="utf-8")
        try:
            payload = json.loads(text)
        except (json.JSONDecodeError, ValueError):
            return {"rows": _as_grid(text), "merges": [], "meta": {}}

    if isinstance(payload, list):
        return {"rows": _as_grid(payload), "merges": [], "meta": {}}
    rows = _as_grid(payload)
    merges = payload.get("merges", payload.get("merge_cells", [])) if isinstance(payload, dict) else []
    meta = dict(payload.get("meta", {})) if isinstance(payload, dict) else {}
    if isinstance(payload, dict) and "locale" in payload:
        meta.setdefault("locale", payload["locale"])
    return {"rows": rows, "merges": list(merges), "meta": meta}


# ---------------------------------------------------------------------------
# 管线：构建结构化表格
# ---------------------------------------------------------------------------

def _parse_date_text(text):
    m = _ISO_DATE_RE.match(text.strip()) or _CN_DATE_RE.match(text.strip())
    if not m:
        return None
    try:
        return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def build_tableocr(payload, locale=None):
    """把 OCR 载荷构建为带类型的结构化表格（幂等：已是产物时原样返回）。

    处理顺序：合并还原 -> 数值解析 -> 表头判定 -> 日期还原 ->
    汇总公式识别 -> 列类型推断 -> 列宽自适应。
    """
    if isinstance(payload, dict) and set(("headers", "data", "columns", "widths")) <= set(payload):
        return payload  # 已经是构建产物

    loaded = load_tableocr(payload)
    meta = dict(loaded["meta"])
    locale = locale or meta.get("locale")
    epoch = str(meta.get("date_epoch", "1900"))
    explicit_date_cols = set(meta.get("date_columns", []))

    # 1) 合并还原
    restored = tbo_merged_restore(loaded["rows"], loaded["merges"] or None)
    raw_grid = [list(r) for r in restored]

    # 2) 表头判定（基于原始文本的可解析性）
    classified = tbo_header_classify(raw_grid, locale=locale)
    header_rows = classified["header_rows"]
    header_count = classified["header_count"]

    # 3) 日期列线索：表头名称 + 显式配置
    date_cols = set(explicit_date_cols)
    for hr in header_rows:
        for c, v in enumerate(raw_grid[hr]):
            if not _is_blank(v) and _DATE_HINT_RE.search(str(v)):
                date_cols.add(c)

    # 4) 单元级类型化
    typed = [[None] * len(r) for r in raw_grid]
    date_records = []
    numeric_as_text = 0
    for r, row in enumerate(raw_grid):
        for c, v in enumerate(row):
            if _is_blank(v):
                continue
            if isinstance(v, (_dt.date, _dt.datetime)):
                typed[r][c] = v
                continue
            text = str(v).strip()
            parsed_date = _parse_date_text(text)
            if parsed_date is not None:
                typed[r][c] = parsed_date
                date_records.append({"row": r, "col": c, "serial": None,
                                     "date": parsed_date.isoformat()})
                continue
            num = try_locale_number(v, locale)
            if num is not None and not isinstance(num, (_dt.date, _dt.datetime)):
                if c in date_cols and isinstance(num, (int, float)):
                    # 日期线索列里的纯数字（含 OCR 给出的 int）按 Excel 序列值还原
                    converted = tbo_date_serial(num, epoch=epoch)
                    typed[r][c] = converted
                    date_records.append({"row": r, "col": c, "serial": num,
                                         "date": converted.isoformat()})
                else:
                    typed[r][c] = num
                    if isinstance(v, str):
                        numeric_as_text += 1
            else:
                typed[r][c] = text

    # 5) 汇总公式识别（在类型化网格上）
    formula = tbo_formula_detect(typed, header_count=header_count, locale=locale)

    # 6) 列类型推断（数据区多数表决）
    width = max((len(r) for r in typed), default=0)
    columns = []
    for c in range(width):
        kinds = []
        for r in classified["data_rows"]:
            v = typed[r][c]
            if isinstance(v, (_dt.date, _dt.datetime)):
                kinds.append("date")
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                kinds.append("number")
            elif not _is_blank(v):
                kinds.append("text")
        col_type = max(set(kinds), key=kinds.count) if kinds else "text"
        name = None
        if header_rows:
            hv = typed[header_rows[-1]][c]
            name = None if _is_blank(hv) else str(hv)
        columns.append({
            "index": c,
            "letter": _col_letter(c),
            "name": name or f"列{c + 1}",
            "type": col_type,
            "is_date": c in date_cols or col_type == "date",
        })

    widths = tbo_column_autofit(typed)
    headers = [[typed[r][c] for c in range(width)] for r in header_rows]
    data = [[typed[r][c] for c in range(width)]
            for r in range(len(typed)) if r not in set(header_rows)]

    return {
        "headers": headers,
        "header_rows": header_rows,
        "data": data,
        "rows": typed,
        "columns": columns,
        "merges": restored.merges,
        "summaries": formula["summaries"],
        "summary_rows": formula["summary_rows"],
        "dates": date_records,
        "widths": widths,
        "numeric_as_text_fixed": numeric_as_text,
        "meta": {**meta, "locale": locale or "auto", "date_epoch": epoch,
                 "fallback": False},
    }


# ---------------------------------------------------------------------------
# 管线：渲染（标准库实现的最小 XLSX 写出器，零三方依赖）
# ---------------------------------------------------------------------------

def _xml_escape(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _xlsx_package(sheet_xml):
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )
    # xf: 0 默认；1 加粗（表头/汇总）；2 日期（内置 numFmt 14 = yyyy-mm-dd）；3 加粗日期
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xf="0" applyFont="1"/>'
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="14" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>'
        '</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>'
    )
    return {
        "[Content_Types].xml": content_types,
        "_rels/.rels": rels,
        "xl/workbook.xml": workbook,
        "xl/_rels/workbook.xml.rels": workbook_rels,
        "xl/styles.xml": styles,
        "xl/worksheets/sheet1.xml": sheet_xml,
    }


def _sheet_xml(table):
    rows = table["rows"]
    width = max((len(r) for r in rows), default=0)
    header_set = set(table.get("header_rows", []))
    summary_set = set(table.get("summary_rows", []))
    # 汇总行公式：row -> {col: (formula, cached)}
    formula_map = {}
    for s in table.get("summaries", []):
        formula_map[s["row"]] = {
            c: (info["formula"], info["value"])
            for c, info in s["cells"].items() if info.get("formula")
        }

    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']

    # 列宽（customWidth 保证不再是等宽默认列）
    widths = table.get("widths") or []
    if widths:
        parts.append("<cols>")
        for i, w in enumerate(widths):
            parts.append(
                f'<col min="{i + 1}" max="{i + 1}" width="{float(w):.2f}" '
                f'customWidth="1"/>'
            )
        parts.append("</cols>")

    parts.append("<sheetData>")
    for r, row in enumerate(rows):
        cells_xml = []
        for c in range(width):
            v = row[c] if c < len(row) else None
            if _is_blank(v):
                continue
            ref = f"{_col_letter(c)}{r + 1}"
            is_bold = r in header_set or r in summary_set
            if isinstance(v, (_dt.date, _dt.datetime)):
                serial = tbo_date_serial(v, inverse=True)
                style = 3 if is_bold else 2
                cells_xml.append(
                    f'<c r="{ref}" s="{style}"><v>{serial}</v></c>'
                )
            elif isinstance(v, bool):
                cells_xml.append(
                    f'<c r="{ref}" t="b"{" s=\"1\"" if is_bold else ""}>'
                    f"<v>{1 if v else 0}</v></c>"
                )
            elif isinstance(v, (int, float)):
                formula = formula_map.get(r, {}).get(c)
                attr = ' s="1"' if is_bold else ""
                if formula:
                    cells_xml.append(
                        f'<c r="{ref}"{attr}><f>{_xml_escape(formula[0])}</f>'
                        f"<v>{formula[1]}</v></c>"
                    )
                else:
                    cells_xml.append(f'<c r="{ref}"{attr}><v>{v}</v></c>')
            else:
                attr = ' s="1"' if is_bold else ""
                cells_xml.append(
                    f'<c r="{ref}" t="inlineStr"{attr}>'
                    f"<is><t xml:space=\"preserve\">{_xml_escape(v)}</t></is></c>"
                )
        parts.append(f'<row r="{r + 1}">{"".join(cells_xml)}</row>')
    parts.append("</sheetData>")

    merges = table.get("merges", [])
    if merges:
        parts.append(f'<mergeCells count="{len(merges)}">')
        for m in merges:
            ref = (f"{_col_letter(m['c1'])}{m['r1'] + 1}:"
                   f"{_col_letter(m['c2'])}{m['r2'] + 1}")
            parts.append(f'<mergeCell ref="{ref}"/>')
        parts.append("</mergeCells>")

    parts.append("</worksheet>")
    return "".join(parts)


def _render_csv(table):
    buf = io.StringIO()
    writer = csv.writer(buf)
    for row in table["rows"]:
        writer.writerow([
            v.isoformat() if isinstance(v, (_dt.date, _dt.datetime))
            else ("" if v is None else v)
            for v in row
        ])
    return "﻿".encode("utf-8") + buf.getvalue().encode("utf-8")


def render_tableocr(table, path=None, fmt=None):
    """把结构化表格渲染为 Excel（默认 xlsx，标准库手写 OOXML）。

    :param table: :func:`build_tableocr` 的产物；非产物会先尝试构建。
    :param path: 给定路径则写文件并返回路径，否则返回字节串。
    :param fmt: ``"xlsx"`` 或 ``"csv"``，默认按扩展名推断、否则 xlsx。
    """
    if not isinstance(table, dict) or "rows" not in table:
        table = build_tableocr(table)
    elif "widths" not in table:
        table = build_tableocr(table)

    if fmt is None:
        fmt = "csv" if path and str(path).lower().endswith(".csv") else "xlsx"

    if fmt == "csv":
        data = _render_csv(table)
    else:
        package = _xlsx_package(_sheet_xml(table))
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for name in sorted(package):  # 固定条目顺序保证字节确定性
                info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                zf.writestr(info, package[name].encode("utf-8"))
        data = buf.getvalue()

    if path is not None:
        Path(path).write_bytes(data)
        return path
    return data


# ---------------------------------------------------------------------------
# 管线：校验 / 指标 / 审计 / 降级 / 确定性 / 重放
# ---------------------------------------------------------------------------

def validate_tableocr(table):
    """对结构化表格做结构与类型校验，返回错误 / 警告清单。"""
    errors, warnings = [], []
    if not isinstance(table, dict):
        return {"ok": False, "errors": ["产物必须是 dict"], "warnings": []}

    for key in ("rows", "columns", "widths", "merges", "summaries", "meta"):
        if key not in table:
            errors.append(f"缺少必需字段: {key}")
    if errors:
        return {"ok": False, "errors": errors, "warnings": warnings}

    rows = table["rows"]
    width = max((len(r) for r in rows), default=0)
    if any(len(r) != width for r in rows):
        errors.append("行长度不一致，网格不是矩形")

    for m in table["merges"]:
        if not (0 <= m["c1"] <= m["c2"] < width and 0 <= m["r1"] <= m["r2"] < len(rows)):
            errors.append(f"合并区域越界: {m}")

    if len(table["widths"]) != width:
        errors.append("列宽数量与列数不一致")
    elif len(set(round(w, 4) for w in table["widths"])) == 1 and width > 1:
        warnings.append("所有列宽相同，疑似未做自适应")

    for idx, s in enumerate(table["summaries"]):
        if not (0 <= s["row"] < len(rows)):
            errors.append(f"汇总行下标越界: {s['row']}")
        if not s.get("verified", False):
            warnings.append(f"第 {idx} 条汇总（{s.get('label')}）求和校验未通过")

    for d in table.get("dates", []):
        if not isinstance(d.get("date"), str):
            warnings.append(f"日期记录格式异常: {d}")

    for c in table["columns"]:
        if c["type"] not in ("text", "number", "date"):
            warnings.append(f"未知列类型: {c['type']}")

    return {"ok": not errors, "errors": errors, "warnings": warnings}


def metrics_tableocr(table, reference=None):
    """统计结构化指标；提供参考产物时额外计算单元级准确率。"""
    rows = _as_grid(table.get("rows", [])) if isinstance(table, dict) else _as_grid(table)
    total = sum(len(r) for r in rows)
    numeric = sum(isinstance(v, (int, float)) and not isinstance(v, bool)
                  for r in rows for v in r)
    dates = sum(isinstance(v, (_dt.date, _dt.datetime)) for r in rows for v in r)
    blanks = sum(_is_blank(v) for r in rows for v in r)
    texts = total - numeric - dates - blanks

    metrics = {
        "rows": len(rows),
        "columns": max((len(r) for r in rows), default=0),
        "cells": total,
        "numeric_cells": numeric,
        "text_cells": texts,
        "date_cells": dates,
        "blank_cells": blanks,
        "numeric_ratio": round(numeric / total, 4) if total else 0.0,
        "header_rows": len(table.get("header_rows", [])) if isinstance(table, dict) else 0,
        "merge_count": len(table.get("merges", [])) if isinstance(table, dict) else 0,
        "summary_count": len(table.get("summaries", [])) if isinstance(table, dict) else 0,
        "date_conversions": len(table.get("dates", [])) if isinstance(table, dict) else 0,
        "widths": table.get("widths", []) if isinstance(table, dict) else [],
        "accuracy": None,
        "reference": None,
    }

    if reference is not None:
        ref_rows = _as_grid(reference.get("rows", reference) if isinstance(reference, dict)
                            else reference)
        match = compared = 0
        for r in range(min(len(rows), len(ref_rows))):
            for c in range(min(len(rows[r]), len(ref_rows[r]))):
                a, b = rows[r][c], ref_rows[r][c]
                if _is_blank(a) and _is_blank(b):
                    continue
                compared += 1
                if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                    ok = math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-6)
                else:
                    ok = str(a) == str(b)
                match += bool(ok)
        metrics["reference"] = {"rows": len(ref_rows),
                                "columns": max((len(r) for r in ref_rows), default=0)}
        metrics["accuracy"] = round(match / compared, 4) if compared else 1.0
        metrics["matched_cells"] = match
        metrics["compared_cells"] = compared
    return metrics


def audit_tableocr(payload):
    """针对题目六类缺陷对原始 OCR 载荷做审计，输出分级发现。"""
    loaded = load_tableocr(payload)
    rows = loaded["rows"]
    grid = _as_grid(rows)
    findings = []

    # 1) 数值被存成文本（可解析但仍是字符串，且不在表头位置）
    classified = tbo_header_classify(grid, locale=loaded["meta"].get("locale"))
    header_set = set(classified["header_rows"])
    text_numbers = []
    for r, row in enumerate(grid):
        if r in header_set:
            continue
        for c, v in enumerate(row):
            if isinstance(v, str) and _NUMERIC_LOOK_RE.match(v.strip()) \
                    and try_locale_number(v) is not None:
                text_numbers.append({"row": r, "col": c, "text": v})
    if text_numbers:
        findings.append({"code": "numeric_as_text", "severity": "error",
                         "message": "数值单元以文本存储", "count": len(text_numbers),
                         "samples": text_numbers[:5]})

    # 2) 合并区域被拆成空白格
    blank_inside = 0
    for r, row in enumerate(grid):
        for c, v in enumerate(row):
            if _is_blank(v):
                neighbors = [grid[rr][cc]
                             for rr, cc in ((r - 1, c), (r + 1, c), (r, c - 1), (r, c + 1))
                             if 0 <= rr < len(grid) and 0 <= cc < len(row)]
                if any(not _is_blank(n) for n in neighbors):
                    blank_inside += 1
    if blank_inside and not loaded["merges"]:
        findings.append({"code": "merge_blank", "severity": "error",
                         "message": "存在疑似合并单元格拆解出的空白格",
                         "count": blank_inside})

    # 3) 表头未被标识（首行为纯文本但载荷没有表头信息）
    if classified["header_count"] == 0 and classified["header_rows"]:
        findings.append({"code": "header_as_data", "severity": "error",
                         "message": "文本表头行可能被当作数据行",
                         "rows": classified["header_rows"]})

    # 4) 汇总行未被公式识别
    labeled = [i for i, row in enumerate(grid)
               if any(not _is_blank(v) and _SUMMARY_RE.search(str(v)) for v in row)]
    if labeled:
        detected = tbo_formula_detect(grid, header_count=classified["header_count"],
                                      locale=loaded["meta"].get("locale"))
        missed = sorted(set(labeled) - set(detected["summary_rows"]))
        if missed:
            findings.append({"code": "total_missed", "severity": "error",
                             "message": "含合计标签的行未被识别为汇总", "rows": missed})

    # 5) 日期以五位序列值呈现
    serial_hits = []
    for r, row in enumerate(grid):
        for c, v in enumerate(row):
            try:
                n = tbo_locale_number(v)
            except (ValueError, TypeError):
                n = None
            if isinstance(n, int) and 20000 <= n <= 60000:
                serial_hits.append({"row": r, "col": c, "serial": n,
                                    "date": tbo_date_serial(n).isoformat()})
    if serial_hits:
        findings.append({"code": "date_serial", "severity": "warning",
                         "message": "疑似 Excel 日期序列值未还原",
                         "count": len(serial_hits), "samples": serial_hits[:5]})

    # 6) 列宽缺失或全部等宽
    widths = loaded["meta"].get("widths")
    if widths is None:
        findings.append({"code": "uniform_width", "severity": "warning",
                         "message": "缺少列宽信息，导出将使用统一默认列宽"})
    elif len(set(widths)) <= 1 and len(widths) > 1:
        findings.append({"code": "uniform_width", "severity": "warning",
                         "message": "所有列宽相同，未按内容自适应"})

    return {
        "ok": not any(f["severity"] == "error" for f in findings),
        "findings": findings,
        "summary": {f["code"]: f.get("count", len(f.get("rows", []))) for f in findings},
    }


def fallback_tableocr(source):
    """降级管线：任何阶段失败都产出可用的最小表格，保证不抛异常。"""
    try:
        table = build_tableocr(source)
        table["meta"]["fallback"] = False
        return table
    except Exception as exc:  #  noqa: BLE001 - 降级网兜需要捕获一切
        try:
            loaded = load_tableocr(source)
            grid = _as_grid(loaded["rows"])
            reason = f"{type(exc).__name__}: {exc}"
        except Exception as load_exc:  # noqa: BLE001 - 连加载都失败时给空网格
            grid = []
            reason = f"{type(load_exc).__name__}: {load_exc}"
        width = max((len(r) for r in grid), default=0)
        safe_rows = [[None if _is_blank(v) else (v if isinstance(v, (int, float)) else str(v))
                      for v in row] for row in grid]
        return {
            "headers": [],
            "header_rows": [],
            "data": safe_rows,
            "rows": safe_rows,
            "columns": [{"index": c, "letter": _col_letter(c), "name": f"列{c + 1}",
                         "type": "text", "is_date": False} for c in range(width)],
            "merges": [],
            "summaries": [],
            "summary_rows": [],
            "dates": [],
            "widths": [10.0] * width,
            "numeric_as_text_fixed": 0,
            "meta": {"locale": "auto", "date_epoch": "1900", "fallback": True,
                     "reason": f"{type(exc).__name__}: {exc}"},
        }


def determinism_tableocr(payload, runs=2):
    """同输入多次构建 / 渲染，校验结构化结果与 xlsx 字节是否完全一致。"""
    runs = max(2, int(runs))
    signatures, tables, diffs = [], [], []
    for _ in range(runs):
        table = fallback_tableocr(copy.deepcopy(payload))
        tables.append(table)
        signatures.append({
            "json": json.dumps(table, sort_keys=True, ensure_ascii=False, default=str),
            "xlsx": render_tableocr(table),
        })

    first = signatures[0]
    for i, sig in enumerate(signatures[1:], start=1):
        if sig["json"] != first["json"]:
            diffs.append(f"第 {i} 次构建的结构化结果不一致")
        if sig["xlsx"] != first["xlsx"]:
            diffs.append(f"第 {i} 次渲染的 xlsx 字节不一致")

    return {
        "deterministic": not diffs,
        "identical": not diffs,
        "runs": runs,
        "diff": diffs,
        "table": tables[0],
    }


def replay_tableocr(records):
    """按记录的阶段顺序重放管线，返回产物与逐步日志，用于问题复现。

    接受阶段列表 ``[{"stage": "locale|merged|header|formula|date|autofit|build",
    "input": ...}, ...]``，或带 ``steps`` 的 dict；无 stage 字段时整体走 build。
    """
    if isinstance(records, dict) and "steps" in records:
        steps = records["steps"]
    elif isinstance(records, list):
        steps = records
    else:
        steps = [{"stage": "build", "input": records}]

    log, current, table = [], None, None
    stage_fns = {
        "locale": lambda v: tbo_locale_number(v),
        "merged": lambda v: tbo_merged_restore(v).to_dict(),
        "header": lambda v: tbo_header_classify(v),
        "formula": lambda v: tbo_formula_detect(v),
        "date": lambda v: tbo_date_serial(v),
        "autofit": lambda v: tbo_column_autofit(v),
        "load": lambda v: load_tableocr(v),
        "build": lambda v: build_tableocr(v),
        "render": lambda v: render_tableocr(v),
    }
    for idx, step in enumerate(steps):
        if not isinstance(step, dict):
            step = {"stage": "build", "input": step}
        stage = str(step.get("stage", "build")).lower()
        inp = step.get("input", current)
        try:
            fn = stage_fns.get(stage, stage_fns["build"])
            current = fn(inp)
            if stage == "build":
                table = current
            log.append({"step": idx, "stage": stage, "status": "ok"})
        except Exception as exc:  # noqa: BLE001 - 重放要记录失败而不是中断
            log.append({"step": idx, "stage": stage, "status": "error",
                        "error": f"{type(exc).__name__}: {exc}"})

    if table is None:
        table = fallback_tableocr(records)
    return {"table": table, "log": log,
            "ok": all(item["status"] == "ok" for item in log)}
