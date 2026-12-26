from __future__ import annotations

import json
from pathlib import Path
import sys
import threading
import unittest
import urllib.error
import urllib.request

BRIDGE_DIR = Path(__file__).resolve().parent.parent
if str(BRIDGE_DIR) not in sys.path:
    sys.path.insert(0, str(BRIDGE_DIR))

import actions  # noqa: F401, E402
import action_executor  # noqa: E402
import action_registry  # noqa: E402
import com_utils  # noqa: E402
import excel_ops  # noqa: E402
import server  # noqa: E402
import word_ops  # noqa: E402


class _FakeFont:
    def __init__(self):
        self.Name = ""
        self.Size = 10.0
        self.Bold = False
        self.Italic = False
        self.Color = 0


class _FakeInterior:
    def __init__(self):
        self.Color = 0
        self.ColorIndex = -4142


class _FakeBorders:
    def __init__(self):
        self.LineStyle = 0
        self.Weight = 0
        self.Color = 0


class _FakeCell:
    def __init__(self, row: int, col: int, value=None):
        self.Row = row
        self.Column = col
        self.Value = value
        self.Formula = value
        self.Font = _FakeFont()
        self.Interior = _FakeInterior()
        self.Borders = _FakeBorders()
        self.NumberFormat = "General"
        self.HorizontalAlignment = 0
        self.VerticalAlignment = 0
        self.RowHeight = 20.0
        self.Address = f"${com_utils.col_index_to_letter(col)}${row}"


class _FakeRange:
    def __init__(self, sheet, row: int, col: int, rows: int = 3, cols: int = 3, values=None):
        self._sheet = sheet
        self.Row = row
        self.Column = col
        self._rows = rows
        self._cols = cols
        self.Value = values if values is not None else ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        self.Formula = self.Value
        self.Font = _FakeFont()
        self.Interior = _FakeInterior()
        self.Borders = _FakeBorders()
        self.HorizontalAlignment = 0
        self.VerticalAlignment = 0
        self.RowHeight = 20.0
        self.Address = f"${com_utils.col_index_to_letter(col)}${row}:${com_utils.col_index_to_letter(col + cols - 1)}${row + rows - 1}"
        self.Rows = _FakeRows(rows, self)
        self.Columns = _FakeCount(cols)
        self.Cells = _FakeCells(rows, cols)
        self.EntireColumn = _FakeAutoFit()
        self.EntireRow = _FakeAutoFit()
        self.Areas = _FakeAreas(self)
        self.written_formulas: list = []

    def AutoFilter(self):
        self._sheet.AutoFilterMode = True

    def Select(self):
        return None


class _FakeCount:
    def __init__(self, n: int):
        self.Count = n
        self.CountLarge = n


class _FakeAutoFit:
    def AutoFit(self):
        return None


class _FakeAreas:
    def __init__(self, rng):
        self.Count = 1
        self._rng = rng

    def __call__(self, _idx: int):
        return self._rng


class _FakeCells:
    def __init__(self, rows: int, cols: int):
        self.CountLarge = rows * cols
        self._cache: dict[tuple[int, int], _FakeCell] = {}

    def __call__(self, r: int, c: int):
        key = (r, c)
        if key not in self._cache:
            self._cache[key] = _FakeCell(r, c)
        return self._cache[key]


class _FakeRows:
    def __init__(self, count: int, rng):
        self.Count = count
        self._rng = rng
        self._row_objs: dict[int, _FakeRangeRow] = {}

    def __call__(self, idx: int):
        if idx not in self._row_objs:
            self._row_objs[idx] = _FakeRangeRow()
        return self._row_objs[idx]


class _FakeRangeRow:
    def __init__(self):
        self.Font = _FakeFont()
        self.Interior = _FakeInterior()
        self.HorizontalAlignment = 0
        self.RowHeight = 20.0


class _FakeSheet:
    def __init__(self, name: str):
        self.Name = name
        self.AutoFilterMode = False
        self.UsedRange = _FakeRange(self, 1, 1, 3, 3)
        self._ranges: dict[str, _FakeRange] = {}
        self._cols = _FakeAutoFit()

    def Cells(self, r: int, c: int):
        return _FakeCell(r, c)

    def Range(self, ref_or_c1, c2=None):
        if c2 is not None:
            key = f"{ref_or_c1.Address}:{c2.Address}"
        else:
            key = str(ref_or_c1)
        if key not in self._ranges:
            self._ranges[key] = _FakeRange(self, 1, 1, 2, 1)
        return self._ranges[key]

    def Columns(self, _col: str):
        return _FakeAutoFit()

    def Activate(self):
        return None


class _FakeWorksheets:
    def __init__(self, sheets: list[_FakeSheet]):
        self._sheets = sheets

    @property
    def Count(self) -> int:
        return len(self._sheets)

    def __call__(self, key):
        if isinstance(key, int):
            return self._sheets[key - 1]
        for s in self._sheets:
            if s.Name == key:
                return s
        raise KeyError(key)

    def Add(self, After=None):
        _ = After
        s = _FakeSheet(f"Sheet{len(self._sheets) + 1}")
        self._sheets.append(s)
        return s


class _FakePivotField:
    def __init__(self):
        self.Orientation = 0
        self.Function = 0


class _FakePivotTable:
    def __init__(self):
        self.fields: dict[str, _FakePivotField] = {}

    def PivotFields(self, name: str):
        if name not in self.fields:
            self.fields[name] = _FakePivotField()
        return self.fields[name]


class _FakePivotCache:
    def CreatePivotTable(self, TableDestination=None, TableName: str = ""):
        _ = (TableDestination, TableName)
        return _FakePivotTable()


class _FakePivotCaches:
    def Create(self, SourceType=1, SourceData=None):
        _ = (SourceType, SourceData)
        return _FakePivotCache()


class _FakeWorkbook:
    def __init__(self, sheets: list[_FakeSheet]):
        self.Worksheets = _FakeWorksheets(sheets)
        self.Sheets = self.Worksheets

    def PivotCaches(self):
        return _FakePivotCaches()


class _FakeExcelApp:
    def __init__(self, sheet: _FakeSheet):
        self.ActiveWorkbook = _FakeWorkbook([sheet])
        self.ActiveSheet = sheet
        self.Selection = sheet.UsedRange
        self.ScreenUpdating = True
        self.DisplayAlerts = True
        self.ActiveWindow = type("Win", (), {"FreezePanes": False})()


class _FakeWordFind:
    def __init__(self):
        self.last_kwargs: dict = {}
        self.Replacement = self

    def ClearFormatting(self):
        return None

    def Execute(self, **kwargs):
        self.last_kwargs = kwargs
        return True


class _FakeWordRange:
    def __init__(self):
        self.Find = _FakeWordFind()


class _FakeWordApp:
    def __init__(self):
        self.Documents = _FakeCount(1)
        self.ScreenUpdating = True
        self.UndoRecord = None
        self.doc_range = _FakeWordRange()
        self.sel_range = _FakeWordRange()
        self.ActiveDocument = type("Doc", (), {"Name": "test.docx", "Content": self.doc_range})()
        self.Selection = type("Sel", (), {"Range": self.sel_range})()

    def ScreenRefresh(self):
        return None


class TestComUtilsAndRegistry(unittest.TestCase):
    def test_registry_contains_three_domains_and_flags_unknown(self):
        catalog = action_registry.get_action_catalog()
        domains = {item["domain"] for item in catalog}
        self.assertEqual(domains, {"excel", "word", "ppt"})
        self.assertGreaterEqual(len(catalog), 40)

        unknown = action_registry.describe_action({"type": "excel.not_a_real_action", "params": {}})
        self.assertFalse(unknown["supported"])
        self.assertEqual(unknown["risk"], "high")

        known = action_registry.describe_action({"type": "excel.format_sheet", "params": {"style": "financial"}})
        self.assertTrue(known["supported"])
        self.assertIn("financial", known["title"])

    def test_com_utils_helpers(self):
        self.assertEqual(com_utils.col_index_to_letter(1), "A")
        self.assertEqual(com_utils.col_index_to_letter(27), "AA")
        self.assertEqual(com_utils.hex_to_bgr_int("#1E3A8A"), (0x8A << 16) + (0x3A << 8) + 0x1E)
        self.assertEqual(com_utils.hex_to_bgr_int("red"), com_utils.hex_to_bgr_int("#FEE2E2"))
        self.assertEqual(com_utils.sanitize_sheet_name("a/b\\c?d*e[f]:g" + "x" * 40), "a_b_c_d_e_f__g" + "x" * 17)
        self.assertEqual(com_utils._parse_number("¥1,234.50"), 1234.5)
        self.assertAlmostEqual(com_utils._parse_number("25%") or 0.0, 0.25)
        self.assertTrue(com_utils._matches_condition("hello world", "contains", "WORLD", None, {}))
        self.assertTrue(com_utils._matches_condition(10, "below_avg", None, 20.0, {}))
        self.assertTrue(com_utils._matches_condition("dup", "duplicate", None, None, {"dup": 2}))
        self.assertTrue(com_utils._matches_condition("", "empty", None, None, {}))
        self.assertEqual(com_utils.normalize_matrix("single", 1, 1), [["single"]])


class TestBugFixRegressions(unittest.TestCase):
    def setUp(self):
        action_executor.clear_undo_stack()
        self._orig_get_excel = excel_ops.get_excel_app
        self._orig_get_word = word_ops.get_word_app

    def tearDown(self):
        excel_ops.get_excel_app = self._orig_get_excel
        word_ops.get_word_app = self._orig_get_word
        action_executor.clear_undo_stack()

    def test_excel_format_sheet_applies_style_preset(self):
        ws = _FakeSheet("Report")
        xl = _FakeExcelApp(ws)
        excel_ops.get_excel_app = lambda allow_create=False: xl

        msg, _snaps = excel_ops.execute_excel_action(
            "excel.format_sheet",
            {"range": "USED_RANGE", "style": "financial", "freezeHeader": False},
        )
        self.assertIn("financial", msg)
        hdr = ws.UsedRange.Rows(1)
        self.assertEqual(hdr.Interior.Color, com_utils.hex_to_bgr_int("#14532D"))

    def test_excel_pivot_table_does_not_collide_with_source_sheet(self):
        ws = _FakeSheet("Sales")
        xl = _FakeExcelApp(ws)
        excel_ops.get_excel_app = lambda allow_create=False: xl

        msg, snaps = excel_ops.execute_excel_action(
            "excel.create_pivot_table",
            {"sheetName": "Sales", "rowField": "区域", "valueField": "销售额"},
        )
        self.assertIn("Sales_透视分析", msg)
        self.assertEqual(snaps[0]["sheetName"], "Sales_透视分析")
        self.assertEqual(xl.ActiveWorkbook.Worksheets.Count, 2)

    def test_excel_cross_sheet_lookup_falls_back_to_index_match_on_name_error(self):
        ws = _FakeSheet("Main")
        ws.UsedRange = _FakeRange(ws, 1, 1, 3, 2)
        xl = _FakeExcelApp(ws)
        excel_ops.get_excel_app = lambda allow_create=False: xl

        # Force probe cell (C2) to simulate Excel #NAME? CVErr integer after XLOOKUP assignment
        probe_rng = ws.Range("C2")
        probe_rng.Value = -2146826259

        msg, _snaps = excel_ops.execute_excel_action(
            "excel.cross_sheet_lookup",
            {"lookupSheet": "Price Table", "keyColumn": "A", "lookupKeyColumn": "A", "returnColumn": "B"},
        )
        self.assertIn("INDEX/MATCH", msg)
        bulk_rng = ws.Range("C2:C3")
        self.assertIsInstance(bulk_rng.Formula, tuple)
        self.assertEqual(len(bulk_rng.Formula), 2)
        self.assertIn("INDEX('Price Table'!$B:$B", bulk_rng.Formula[0][0])

    def test_word_find_replace_uses_stop_wrap_for_selection(self):
        wd = _FakeWordApp()
        word_ops.get_word_app = lambda allow_create=False: wd

        word_ops.execute_word_action(
            "word.find_replace",
            {"find": "old", "replaceWith": "new", "scope": "selection"},
        )
        self.assertEqual(wd.sel_range.Find.last_kwargs.get("Wrap"), 0)

        word_ops.execute_word_action(
            "word.find_replace",
            {"find": "old", "replaceWith": "new", "scope": "document"},
        )
        self.assertEqual(wd.doc_range.Find.last_kwargs.get("Wrap"), 1)


class TestBridgeHttpServerOffline(unittest.TestCase):
    def setUp(self):
        self.token = "offline_unit_token"
        self.httpd = server.BridgeHTTPServer(("127.0.0.1", 0), server.BridgeHandler, self.token)
        self.port = int(self.httpd.server_address[1])
        self.thread = threading.Thread(target=self.httpd.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self):
        self.httpd.shutdown()
        self.httpd.server_close()
        self.thread.join(timeout=3)

    def test_health_auth_catalog_and_preview(self):
        with urllib.request.urlopen(f"http://127.0.0.1:{self.port}/health", timeout=5) as resp:
            self.assertEqual(resp.status, 200)
            self.assertTrue(json.loads(resp.read().decode("utf-8"))["ok"])

        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(f"http://127.0.0.1:{self.port}/api/actions/catalog", timeout=5)
        self.assertEqual(ctx.exception.code, 401)

        cat_req = urllib.request.Request(
            f"http://127.0.0.1:{self.port}/api/actions/catalog",
            headers={"X-Bridge-Token": self.token},
        )
        with urllib.request.urlopen(cat_req, timeout=5) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            self.assertTrue(data["ok"])
            self.assertGreaterEqual(data["count"], 40)

        prev_req = urllib.request.Request(
            f"http://127.0.0.1:{self.port}/api/actions/preview",
            data=json.dumps({
                "actions": [
                    {"type": "word.auto_typeset", "params": {"preset": "business"}},
                    {"type": "excel.unknown_op", "params": {}},
                ]
            }).encode("utf-8"),
            headers={"Content-Type": "application/json", "X-Bridge-Token": self.token},
            method="POST",
        )
        with urllib.request.urlopen(prev_req, timeout=5) as resp:
            prev = json.loads(resp.read().decode("utf-8"))
            self.assertTrue(prev["ok"])
            self.assertEqual(prev["count"], 2)
            self.assertTrue(prev["items"][0]["supported"])
            self.assertFalse(prev["items"][1]["supported"])


if __name__ == "__main__":
    unittest.main()
