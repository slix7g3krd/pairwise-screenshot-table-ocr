"""六个修复点 + 完整管线的回归测试（标准库即可运行）。"""

import datetime as dt
import io
import zipfile
from xml.etree import ElementTree as ET

import pytest

import ai.tableocr as mod


# ---------------------------------------------------------------------------
# 1. 数值按本地格式解析
# ---------------------------------------------------------------------------

class TestLocaleNumber:
    def test_thousands_comma_not_decimal(self):
        # 核心缺陷：千分位逗号不能被当成小数点
        assert mod.tbo_locale_number("1,234.56") == 1234.56
        assert mod.tbo_locale_number("1,234") == 1234
        assert isinstance(mod.tbo_locale_number("1,234"), int)

    def test_european_dot_thousands(self):
        assert mod.tbo_locale_number("1.234,56") == 1234.56
        assert mod.tbo_locale_number("1.234,56", locale="de_DE") == 1234.56
        assert mod.tbo_locale_number("1 234,56", locale="fr_FR") == 1234.56
        assert mod.tbo_locale_number("1 234,56", locale="ru_RU") == 1234.56

    def test_decimal_only(self):
        assert mod.tbo_locale_number("1,50") == 1.5
        assert mod.tbo_locale_number("1.50") == 1.5

    def test_swiss_apostrophe(self):
        assert mod.tbo_locale_number("1'234'567.89", locale="de_CH") == 1234567.89

    def test_currency_negative_percent(self):
        assert mod.tbo_locale_number("￥1,234.00") == 1234.0
        assert mod.tbo_locale_number("(1,000.00)") == -1000.0
        assert mod.tbo_locale_number("-500") == -500
        assert mod.tbo_locale_number("12%") == pytest.approx(0.12)
        assert mod.tbo_locale_number("USD 2,000") == 2000

    def test_numbers_passthrough_and_invalid(self):
        assert mod.tbo_locale_number(42) == 42
        assert mod.tbo_locale_number("") is None
        assert mod.tbo_locale_number(None) is None
        with pytest.raises(ValueError):
            mod.tbo_locale_number("abc")
        assert mod.try_locale_number("abc") is None


# ---------------------------------------------------------------------------
# 2. 合并单元格按跨行跨列还原
# ---------------------------------------------------------------------------

class TestMergedRestore:
    def test_explicit_colspan_fill(self):
        grid = [["M", None, None], ["a", "b", "c"]]
        out = mod.tbo_merged_restore(grid, [{"row": 0, "col": 0,
                                             "rowspan": 1, "colspan": 3}])
        assert out[0] == ["M", "M", "M"]
        assert out[1] == ["a", "b", "c"]
        assert out.merges[0]["colspan"] == 3
        assert out.merges[0]["rowspan"] == 1

    def test_explicit_tuple_form(self):
        grid = [["H", None], ["H", None], ["x", "y"]]
        out = mod.tbo_merged_restore(grid, [(0, 0, 1, 0)])
        assert out[0][0] == out[1][0] == "H"
        assert out.merges[0] == {"r1": 0, "c1": 0, "r2": 1, "c2": 0,
                                 "rowspan": 2, "colspan": 1, "value": "H"}

    def test_auto_detect_horizontal_and_vertical(self):
        grid = [
            ["标题", None, None],
            ["甲", "1", "2"],
            [None, "3", "4"],
        ]
        out = mod.tbo_merged_restore(grid)
        assert out[0] == ["标题", "标题", "标题"]   # 横向自动合并
        assert out[1][0] == out[2][0] == "甲"      # 纵向自动合并
        assert len(out.merges) >= 2
        # 行为保持与普通二维列表一致
        assert list(out) == [["标题", "标题", "标题"],
                             ["甲", "1", "2"], ["甲", "3", "4"]]


# ---------------------------------------------------------------------------
# 3. 表头按类型判定
# ---------------------------------------------------------------------------

class TestHeaderClassify:
    def test_text_header_numeric_data(self):
        rows = [["名称", "金额"], ["收入", "1,234.56"], ["支出", "234.56"]]
        res = mod.tbo_header_classify(rows)
        assert res["types"][0] == "header"
        assert res["types"][1:] == ["data", "data"]
        assert res["header_rows"] == [0]
        assert res["data_rows"] == [1, 2]
        assert res["header_count"] == 1

    def test_group_row_after_data(self):
        rows = [["名称", "金额"], ["A", "10"], ["分组小标题", ""], ["B", "20"]]
        res = mod.tbo_header_classify(rows)
        assert res["group_rows"] == [2]
        assert res["blank_rows"] == []

    def test_blank_row(self):
        res = mod.tbo_header_classify([["a", "b"], [None, None], ["c", "1"]])
        assert res["types"][1] == "blank"


# ---------------------------------------------------------------------------
# 4. 汇总按公式识别
# ---------------------------------------------------------------------------

class TestFormulaDetect:
    def test_total_verified_with_sum(self):
        rows = [["项目", "金额"], ["收入", "1,234.56"],
                ["支出", "234.56"], ["合计", "1,469.12"]]
        res = mod.tbo_formula_detect(rows, header_count=1)
        assert res["summary_rows"] == [3]
        s = res["summaries"][0]
        assert s["kind"] == "total"
        assert s["verified"] is True
        assert s["cells"][1]["formula"] == "SUM(B2:B3)"

    def test_wrong_total_flagged(self):
        rows = [["项目", "金额"], ["收入", "100"], ["支出", "50"], ["合计", "999"]]
        res = mod.tbo_formula_detect(rows, header_count=1)
        assert res["summaries"][0]["verified"] is False
        assert res["summaries"][0]["cells"][1]["expected"] == 150

    def test_subtotal_restarts_range(self):
        rows = [["项目", "金额"], ["a", "10"], ["b", "20"],
                ["小计", "30"], ["c", "5"], ["合计", "35"]]
        res = mod.tbo_formula_detect(rows, header_count=1)
        kinds = {s["row"]: s["kind"] for s in res["summaries"]}
        assert kinds == {3: "subtotal", 5: "total"}
        subtotal = next(s for s in res["summaries"] if s["kind"] == "subtotal")
        total = next(s for s in res["summaries"] if s["kind"] == "total")
        # 小计只在本组内行和；合计跳过小计行，避免“明细 + 小计”重复计算
        assert subtotal["cells"][1]["formula"] == "SUM(B2:B3)"
        assert total["cells"][1]["formula"] == "SUM(B2:B3,B5:B5)"
        assert all(s["verified"] for s in res["summaries"])


# ---------------------------------------------------------------------------
# 5. 日期按序列还原
# ---------------------------------------------------------------------------

class TestDateSerial:
    def test_five_digit_serial_to_date(self):
        assert mod.tbo_date_serial(45292) == dt.date(2024, 1, 1)
        assert mod.tbo_date_serial("45292") == dt.date(2024, 1, 1)

    def test_inverse_roundtrip(self):
        d = dt.date(2024, 1, 1)
        serial = mod.tbo_date_serial(d, inverse=True)
        assert serial == 45292
        assert mod.tbo_date_serial(serial) == d

    def test_datetime_fraction(self):
        out = mod.tbo_date_serial(45292.5)
        assert isinstance(out, dt.datetime)
        assert out.date() == dt.date(2024, 1, 1)
        assert out.hour == 12

    def test_1904_epoch(self):
        assert mod.tbo_date_serial(0, epoch="1904") == dt.date(1904, 1, 1)
        assert mod.tbo_date_serial(dt.date(2024, 1, 1),
                                   epoch="1904", inverse=True) == 43830

    def test_1900_leap_bug_compat(self):
        assert mod.tbo_date_serial(59) == dt.date(1900, 2, 28)
        assert mod.tbo_date_serial(61) == dt.date(1900, 3, 1)
        assert mod.tbo_date_serial(dt.date(1900, 2, 28), inverse=True) == 59

    def test_iso_and_cn_strings(self):
        assert mod.tbo_date_serial("2024-01-01") == dt.date(2024, 1, 1)
        assert mod.tbo_date_serial("2024年1月1日") == dt.date(2024, 1, 1)


# ---------------------------------------------------------------------------
# 6. 列宽按内容自适应
# ---------------------------------------------------------------------------

class TestColumnAutofit:
    def test_widths_follow_content(self):
        rows = [["short", "longercontent"], ["x", "y"]]
        widths = mod.tbo_column_autofit(rows)
        assert widths[1] > widths[0]
        assert widths[0] == 8.0  # 落在最小宽度上

    def test_cjk_double_width(self):
        widths = mod.tbo_column_autofit([["金额合计"]])
        # 4 个全角字符 = 8 显示宽 + 2 padding
        assert widths[0] == 10.0

    def test_clamped_to_max(self):
        widths = mod.tbo_column_autofit([["x" * 200]], max_width=50)
        assert widths[0] == 50.0


# ---------------------------------------------------------------------------
# 完整管线：load -> build -> render(xlsx/csv)
# ---------------------------------------------------------------------------

PAYLOAD = {
    "rows": [
        ["财务报表", None, None],
        ["项目", "金额", "日期"],
        ["收入", "1,234.56", "2024-01-01"],
        ["支出", "234.56", "2024-01-02"],
        ["合计", "1,469.12", None],
    ],
    "merges": [(0, 0, 0, 2)],
    "meta": {"locale": "zh_CN"},
}


class TestPipeline:
    def test_build_fixes_all_six_issues(self):
        table = mod.build_tableocr(PAYLOAD)

        # 合并还原
        assert table["rows"][0] == ["财务报表", "财务报表", "财务报表"]
        assert table["merges"][0]["colspan"] == 3

        # 数值本地化解析 + 数字不再是文本
        assert table["rows"][2][1] == 1234.56
        assert isinstance(table["rows"][2][1], float)
        assert table["numeric_as_text_fixed"] >= 3

        # 表头判定
        assert table["header_rows"] == [0, 1]
        assert 4 not in table["header_rows"]

        # 日期还原
        assert table["rows"][2][2] == dt.date(2024, 1, 1)
        assert isinstance(table["rows"][2][2], dt.date)

        # 汇总按公式识别且求和校验通过
        assert table["summary_rows"] == [4]
        assert table["summaries"][0]["verified"] is True
        assert table["summaries"][0]["cells"][1]["formula"] == "SUM(B3:B4)"

        # 列类型
        assert table["columns"][1]["type"] == "number"
        assert table["columns"][2]["type"] == "date"

        # 列宽不再全部相等
        assert len(set(round(w, 4) for w in table["widths"])) > 1

    def test_render_xlsx_structure(self):
        table = mod.build_tableocr(PAYLOAD)
        blob = mod.render_tableocr(table)
        assert isinstance(blob, bytes)
        with zipfile.ZipFile(io.BytesIO(blob)) as zf:
            assert zf.testzip() is None
            names = set(zf.namelist())
            assert {"[Content_Types].xml", "xl/workbook.xml",
                    "xl/worksheets/sheet1.xml", "xl/styles.xml"} <= names
            sheet = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")

        # 是合法 XML
        root = ET.fromstring(sheet)
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

        # 自适应列宽
        cols = root.find(f"{ns}cols")
        assert cols is not None
        col_widths = [c.get("width") for c in cols]
        assert len(set(col_widths)) > 1
        assert all(c.get("customWidth") == "1" for c in cols)

        # 合并区域
        merge = root.find(f"{ns}mergeCells/{ns}mergeCell")
        assert merge is not None and merge.get("ref") == "A1:C1"

        # 日期写成序列值 + 日期样式（numFmt 14），而不是五位数字文本
        date_cell = root.find(".//" + ns + "c[@r='C3']")
        assert date_cell is not None
        assert date_cell.get("s") in ("2", "3")
        assert date_cell.find(f"{ns}v").text == "45292"
        assert date_cell.get("t") != "inlineStr"

        # 汇总写成真实公式并带缓存值
        total_cell = root.find(".//" + ns + "c[@r='B5']")
        f = total_cell.find(f"{ns}f")
        assert f is not None and f.text == "SUM(B3:B4)"
        assert float(total_cell.find(f"{ns}v").text) == 1469.12

        # 数值是数值单元而非文本
        num_cell = root.find(".//" + ns + "c[@r='B3']")
        assert num_cell.get("t") != "inlineStr"
        assert num_cell.find(f"{ns}v").text == "1234.56"

    def test_render_to_file_and_csv(self, tmp_path):
        table = mod.build_tableocr(PAYLOAD)
        out = mod.render_tableocr(table, tmp_path / "report.xlsx")
        assert out.exists() and out.read_bytes()[:2] == b"PK"

        csv_blob = mod.render_tableocr(table, fmt="csv")
        text = csv_blob.decode("utf-8-sig")
        assert "2024-01-01" in text and "1234.56" in text

    def test_load_accepts_json_string_path_and_grid(self, tmp_path):
        p = tmp_path / "ocr.json"
        p.write_text('{"rows": [["a", "1.5"]]}', encoding="utf-8")
        assert mod.load_tableocr(str(p))["rows"][0] == ["a", "1.5"]
        assert mod.load_tableocr('{"rows": [["a"]]}')["rows"] == [["a"]]
        assert mod.load_tableocr([["a", None]])["rows"] == [["a", None]]

    def test_date_hint_column_converts_serial(self):
        payload = {"rows": [["业务日期", "金额"], [45292, "100"]]}
        table = mod.build_tableocr(payload)
        assert table["rows"][1][0] == dt.date(2024, 1, 1)
        assert table["columns"][0]["is_date"] is True


# ---------------------------------------------------------------------------
# 校验 / 指标 / 审计 / 降级 / 确定性 / 重放
# ---------------------------------------------------------------------------

class TestEngineering:
    def test_validate_ok_and_bad(self):
        table = mod.build_tableocr(PAYLOAD)
        report = mod.validate_tableocr(table)
        assert report["ok"] and not report["errors"]

        broken = dict(table)
        broken["widths"] = [1.0]  # 列宽数量与列数不一致
        assert mod.validate_tableocr(broken)["ok"] is False

    def test_metrics_with_reference(self):
        table = mod.build_tableocr(PAYLOAD)
        reference = {"rows": [r[:] for r in table["rows"]]}
        m = mod.metrics_tableocr(table, reference)
        assert m["accuracy"] == 1.0
        assert m["numeric_cells"] >= 3
        assert m["date_cells"] == 2
        assert m["merge_count"] == 1 and m["summary_count"] == 1

    def test_audit_finds_original_defects(self):
        raw = {"rows": [["甲", None, None], ["乙", "1,234.56", "45292"]]}
        res = mod.audit_tableocr(raw)
        codes = {f["code"] for f in res["findings"]}
        assert "numeric_as_text" in codes
        assert "merge_blank" in codes
        assert "date_serial" in codes
        assert "uniform_width" in codes
        assert res["ok"] is False

    def test_fallback_normal_and_broken_input(self):
        table = mod.fallback_tableocr(PAYLOAD)
        assert table["meta"]["fallback"] is False

        class Broken:
            def __str__(self):
                raise RuntimeError("boom")

        fb = mod.fallback_tableocr(Broken())
        assert fb["meta"]["fallback"] is True
        assert "RuntimeError" in fb["meta"]["reason"]
        assert mod.validate_tableocr(fb)["ok"]

    def test_determinism(self):
        res = mod.determinism_tableocr(PAYLOAD, runs=3)
        assert res["deterministic"] and res["runs"] == 3

    def test_replay_stages(self):
        steps = [
            {"stage": "locale", "input": "1,234.56"},
            {"stage": "date", "input": 45292},
            {"stage": "build", "input": PAYLOAD},
        ]
        res = mod.replay_tableocr(steps)
        assert res["ok"]
        assert [item["stage"] for item in res["log"]] == ["locale", "date", "build"]
        assert res["table"]["summary_rows"] == [4]

    def test_replay_records_failure_without_crash(self):
        res = mod.replay_tableocr([{"stage": "locale", "input": "abc"}])
        assert res["log"][0]["status"] == "error"
        # 失败后仍给出可用降级产物
        assert "rows" in res["table"]
