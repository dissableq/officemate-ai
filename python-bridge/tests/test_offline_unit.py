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


class _FakeBorderLine:
    def __init__(self):
        self.LineStyle = 0
        self.LineWidth = 0
        self.Color = 0


class _FakeWordBorders:
    def __init__(self):
        self.Enable = False
        self.OutsideColor = 0
        self.InsideColor = 0
        self._items: dict[int, _FakeBorderLine] = {}

    def __call__(self, border_id: int) -> _FakeBorderLine:
        if border_id not in self._items:
            self._items[border_id] = _FakeBorderLine()
        return self._items[border_id]


class _FakeWordShading:
    def __init__(self):
        self.BackgroundPatternColor = 0


class _FakeWordParaFormat:
    def __init__(self):
        self.Alignment = 0
        self.LineSpacingRule = 0
        self.LineSpacing = 12.0
        self.SpaceBefore = 0.0
        self.SpaceAfter = 0.0
        self.CharacterUnitFirstLineIndent = 0.0
        self.FirstLineIndent = 0.0


class _FakeWordCellRange:
    def __init__(self, cell: _FakeWordCell):
        self._cell = cell
        self.Font = _FakeFont()
        self.ParagraphFormat = _FakeWordParaFormat()

    @property
    def Start(self) -> int:
        return self._cell._start

    @property
    def End(self) -> int:
        return self._cell._start + len(self.Text)

    @property
    def Text(self) -> str:
        return self._cell._raw_text()

    @Text.setter
    def Text(self, val: str) -> None:
        s = str(val)
        if s.endswith("\r\x07"):
            s = s[:-2]
        elif s.endswith("\x07"):
            s = s[:-1]
        self._cell._body = s
        self._cell._table._doc._recalc_offsets()


class _FakeWordCell:
    def __init__(self, table: _FakeWordTable, row_idx: int, col_idx: int, text: str = ""):
        self._table = table
        self.RowIndex = row_idx
        self.ColumnIndex = col_idx
        self._body = text
        self._start = 0
        self.VerticalAlignment = 0
        self.PreferredWidthType = 0
        self.PreferredWidth = 0.0
        self.Shading = _FakeWordShading()
        self.Range = _FakeWordCellRange(self)
        self.merged_with: list[tuple[int, int]] = []

    def _raw_text(self) -> str:
        return self._body + "\r\x07"

    def Select(self):
        return None

    def Merge(self, MergeTo=None):
        if MergeTo is not None:
            self.merged_with.append((MergeTo.RowIndex, MergeTo.ColumnIndex))
            if MergeTo._body and MergeTo._body != self._body:
                self._body = f"{self._body}\r{MergeTo._body}"

    def Split(self, NumRows: int = 1, NumColumns: int = 2, MergeBeforeSplit: bool = False):
        _ = MergeBeforeSplit
        self._table._split_cell(self.RowIndex, self.ColumnIndex, NumRows, NumColumns)


class _FakeWordRow:
    def __init__(self, table: _FakeWordTable, idx: int):
        self._table = table
        self.Index = idx
        self.AllowBreakAcrossPages = 0
        self.HeadingFormat = 0
        self.HeightRule = 0
        self.Height = 0.0
        self.Shading = _FakeWordShading()
        self.Borders = _FakeWordBorders()
        self.Range = type(
            "RowRng",
            (),
            {"Font": _FakeFont(), "ParagraphFormat": _FakeWordParaFormat()},
        )()

    def Delete(self):
        self._table._delete_row(self.Index)


class _FakeWordRows:
    def __init__(self, table: _FakeWordTable):
        self._table = table
        self.AllowBreakAcrossPages = 0

    @property
    def Count(self) -> int:
        return len(self._table._rows)

    def __call__(self, idx: int) -> _FakeWordRow:
        return self._table._row_meta[idx - 1]

    def Add(self, BeforeRow=None):
        cols = self._table._col_count()
        new_cells = [_FakeWordCell(self._table, 1, c + 1, "") for c in range(cols)]
        if BeforeRow is not None:
            pos = BeforeRow.Index - 1
            self._table._rows.insert(pos, new_cells)
            self._table._row_meta.insert(pos, _FakeWordRow(self._table, pos + 1))
        else:
            self._table._rows.append(new_cells)
            self._table._row_meta.append(_FakeWordRow(self._table, len(self._table._rows)))
        self._table._reindex()


class _FakeWordColumn:
    def __init__(self, table: _FakeWordTable, idx: int):
        self._table = table
        self.Index = idx
        self.PreferredWidthType = 0
        self.PreferredWidth = 0.0
        self.Width = 0.0

    def Delete(self):
        self._table._delete_col(self.Index)


class _FakeWordColumns:
    def __init__(self, table: _FakeWordTable):
        self._table = table

    @property
    def Count(self) -> int:
        return self._table._col_count()

    def __call__(self, idx: int) -> _FakeWordColumn:
        return self._table._col_meta[idx - 1]

    def Add(self, BeforeColumn=None):
        pos = (BeforeColumn.Index - 1) if BeforeColumn is not None else self._table._col_count()
        for r_idx, row in enumerate(self._table._rows, start=1):
            row.insert(pos, _FakeWordCell(self._table, r_idx, pos + 1, ""))
        self._table._col_meta.insert(pos, _FakeWordColumn(self._table, pos + 1))
        self._table._reindex()


class _FakeWordTableRange:
    def __init__(self, table: _FakeWordTable):
        self._table = table
        self.Font = _FakeFont()
        self.ParagraphFormat = _FakeWordParaFormat()

    @property
    def Start(self) -> int:
        return self._table._start

    @property
    def End(self) -> int:
        return self._table._end

    @property
    def Cells(self) -> list[_FakeWordCell]:
        out: list[_FakeWordCell] = []
        for row in self._table._rows:
            out.extend(row)
        return out


class _FakeWordTable:
    def __init__(self, doc: _FakeWordDocV2, data: list[list[str]]):
        self._doc = doc
        self.Uniform = True
        self.Borders = _FakeWordBorders()
        self.TopPadding = 0.0
        self.BottomPadding = 0.0
        self.LeftPadding = 0.0
        self.RightPadding = 0.0
        self.autofit_modes: list[int] = []
        self._start = 0
        self._end = 0
        self._rows: list[list[_FakeWordCell]] = []
        for r_idx, row_vals in enumerate(data, start=1):
            self._rows.append([_FakeWordCell(self, r_idx, c_idx, str(v)) for c_idx, v in enumerate(row_vals, start=1)])
        self._row_meta = [_FakeWordRow(self, r_idx) for r_idx in range(1, len(self._rows) + 1)]
        self._col_meta = [_FakeWordColumn(self, c_idx) for c_idx in range(1, self._col_count() + 1)]
        self.Rows = _FakeWordRows(self)
        self.Columns = _FakeWordColumns(self)
        self.Range = _FakeWordTableRange(self)

    def _col_count(self) -> int:
        return max((len(r) for r in self._rows), default=0)

    def _reindex(self) -> None:
        for r_idx, row in enumerate(self._rows, start=1):
            self._row_meta[r_idx - 1].Index = r_idx
            for c_idx, cell in enumerate(row, start=1):
                cell.RowIndex = r_idx
                cell.ColumnIndex = c_idx
        while len(self._col_meta) < self._col_count():
            self._col_meta.append(_FakeWordColumn(self, len(self._col_meta) + 1))
        for c_idx, cm in enumerate(self._col_meta, start=1):
            cm.Index = c_idx
        self._doc._recalc_offsets()

    def _delete_row(self, row_idx: int) -> None:
        self._rows.pop(row_idx - 1)
        self._row_meta.pop(row_idx - 1)
        self._reindex()

    def _delete_col(self, col_idx: int) -> None:
        for row in self._rows:
            if col_idx - 1 < len(row):
                row.pop(col_idx - 1)
        self._col_meta.pop(col_idx - 1)
        self._reindex()

    def _split_cell(self, row_idx: int, col_idx: int, num_rows: int, num_cols: int) -> None:
        if num_rows > 1:
            for _ in range(num_rows - 1):
                new_row = [_FakeWordCell(self, row_idx + 1, c + 1, "") for c in range(self._col_count())]
                self._rows.insert(row_idx, new_row)
                self._row_meta.insert(row_idx, _FakeWordRow(self, row_idx + 1))
        if num_cols > 1:
            for _ in range(num_cols - 1):
                for r_i, row in enumerate(self._rows, start=1):
                    row.insert(col_idx, _FakeWordCell(self, r_i, col_idx + 1, ""))
                self._col_meta.insert(col_idx, _FakeWordColumn(self, col_idx + 1))
        self._reindex()

    def Cell(self, r: int, c: int) -> _FakeWordCell:
        return self._rows[r - 1][c - 1]

    def AutoFitBehavior(self, mode: int) -> None:
        self.autofit_modes.append(mode)

    def Split(self, BeforeRow: int):
        top_rows = self._rows[: BeforeRow - 1]
        bot_rows = self._rows[BeforeRow - 1 :]
        self._rows = top_rows
        self._row_meta = self._row_meta[: BeforeRow - 1]
        self._reindex()
        new_tbl = _FakeWordTable(self._doc, [[c._body for c in row] for row in bot_rows])
        self._doc._tables.append(new_tbl)
        self._doc._recalc_offsets()
        return new_tbl

    def Delete(self):
        self._doc._tables.remove(self)
        self._doc._recalc_offsets()


class _FakeWordTables:
    def __init__(self, doc: _FakeWordDocV2):
        self._doc = doc

    @property
    def Count(self) -> int:
        return len(self._doc._tables)

    def __call__(self, idx: int) -> _FakeWordTable:
        return self._doc._tables[idx - 1]


class _FakeTextColumns:
    def __init__(self):
        self.Count = 1
        self.Spacing = 0.0
        self.LineBetween = 0

    def SetCount(self, count: int) -> None:
        self.Count = count


class _FakeWordPageSetup:
    def __init__(self):
        self.Orientation = 0
        self.PageWidth = 21.0 * com_utils.CM_TO_PT
        self.PageHeight = 29.7 * com_utils.CM_TO_PT
        self.TopMargin = 2.54 * com_utils.CM_TO_PT
        self.BottomMargin = 2.54 * com_utils.CM_TO_PT
        self.LeftMargin = 3.18 * com_utils.CM_TO_PT
        self.RightMargin = 3.18 * com_utils.CM_TO_PT
        self.DifferentFirstPageHeaderFooter = 0
        self.TextColumns = _FakeTextColumns()


class _FakeDocSliceRange:
    def __init__(self, doc: _FakeWordDocV2, start: int, end: int):
        self._doc = doc
        self.Start = start
        self.End = end
        self.breaks: list[int] = []

    @property
    def Text(self) -> str:
        return self._doc._read_slice(self.Start, self.End)

    @Text.setter
    def Text(self, val: str) -> None:
        self._doc._write_slice(self.Start, self.End, str(val))
        self.End = self.Start + len(str(val))

    def InsertBreak(self, Type: int = 7) -> None:
        self._doc.inserted_breaks.append((self.Start, Type))
        self.breaks.append(Type)


class _FakeWordParagraph:
    def __init__(self, doc: _FakeWordDocV2, text: str):
        self._doc = doc
        self._text = text
        self.Style = type("St", (), {"NameLocal": "Normal"})()
        self.Range = _FakeDocSliceRange(doc, 0, len(text))


class _FakeWordCollection:
    def __init__(self, items: list):
        self._items = items

    @property
    def Count(self) -> int:
        return len(self._items)

    def __call__(self, idx: int):
        return self._items[idx - 1]


class _FakeWordDocV2:
    def __init__(self, name: str, tables_data: list[list[list[str]]], intro: str = "Intro\r"):
        self.Name = name
        self._intro = intro
        self._tables: list[_FakeWordTable] = [_FakeWordTable(self, td) for td in tables_data]
        self.Tables = _FakeWordTables(self)
        self.PageSetup = _FakeWordPageSetup()
        self.Sections = _FakeWordCollection([type("Sec", (), {"PageSetup": self.PageSetup})()])
        self.inserted_breaks: list[tuple[int, int]] = []
        self._recalc_offsets()
        self.Content = type("DocContent", (), {"Start": 0, "End": self._content_end, "Text": self._full_text()})()
        self.Paragraphs = _FakeWordCollection([_FakeWordParagraph(self, self._intro)])

    def _recalc_offsets(self) -> None:
        pos = len(self._intro)
        for tbl in self._tables:
            tbl._start = pos
            for row in tbl._rows:
                for cell in row:
                    cell._start = pos
                    pos += len(cell._raw_text())
            tbl._end = pos
        self._content_end = pos
        if hasattr(self, "Content"):
            self.Content.End = pos
            self.Content.Text = self._full_text()

    def _full_text(self) -> str:
        parts = [self._intro]
        for tbl in self._tables:
            for row in tbl._rows:
                for cell in row:
                    parts.append(cell._raw_text())
        return "".join(parts)

    def _locate(self, pos: int):
        for tbl in self._tables:
            for row in tbl._rows:
                for cell in row:
                    raw_len = len(cell._raw_text())
                    if cell._start <= pos <= cell._start + raw_len:
                        return ("cell", cell, pos - cell._start)
        return ("intro", None, min(pos, len(self._intro)))

    def _read_slice(self, start: int, end: int) -> str:
        return self._full_text()[start:end]

    def _write_slice(self, start: int, end: int, val: str) -> None:
        kind, cell, rel_s = self._locate(start)
        if kind == "cell" and cell is not None:
            rel_e = rel_s + (end - start)
            body = cell._body
            # Never corrupt cell-end marker inside test fake
            rel_s_clamped = max(0, min(len(body), rel_s))
            rel_e_clamped = max(rel_s_clamped, min(len(body), rel_e))
            cell._body = body[:rel_s_clamped] + val + body[rel_e_clamped:]
            self._recalc_offsets()
            return
        self._intro = self._intro[:start] + val + self._intro[end:]
        self._recalc_offsets()

    def Range(self, start: int, end: int) -> _FakeDocSliceRange:
        return _FakeDocSliceRange(self, start, end)

    def ComputeStatistics(self, kind: int) -> int:
        return 1 if kind == 2 else len(self._full_text())


class _FakeWordSelectionV2:
    def __init__(self, doc: _FakeWordDocV2, start: int = 0, end: int = 0):
        self._doc = doc
        self.Start = start
        self.End = end
        self.Paragraphs = doc.Paragraphs
        self.Sections = doc.Sections

    def place_in_cell(self, table_idx: int, row: int, col: int, offset: int = 0, end_offset: int | None = None) -> None:
        cell = self._doc.Tables(table_idx).Cell(row, col)
        self.Start = cell._start + offset
        self.End = cell._start + (offset if end_offset is None else end_offset)

    @property
    def Text(self) -> str:
        return self._doc._read_slice(self.Start, self.End)

    @property
    def Range(self) -> _FakeDocSliceRange:
        return _FakeDocSliceRange(self._doc, self.Start, self.End)

    @property
    def Cells(self) -> _FakeWordCollection:
        kind, cell, _ = self._doc._locate(self.Start)
        if kind == "cell" and cell is not None:
            return _FakeWordCollection([cell])
        return _FakeWordCollection([])

    def Information(self, info_id: int) -> int:
        kind, cell, _ = self._doc._locate(self.Start)
        if info_id == 12:
            return 1 if kind == "cell" else 0
        if kind == "cell" and cell is not None:
            tbl = cell._table
            if info_id in (13, 14):
                return cell.RowIndex
            if info_id == 15:
                return tbl.Rows.Count
            if info_id in (16, 17):
                return cell.ColumnIndex
            if info_id == 18:
                return tbl.Columns.Count
        return 0


class _FakeWordAppV2:
    def __init__(self, doc: _FakeWordDocV2, sel: _FakeWordSelectionV2):
        self.Documents = _FakeCount(1)
        self.ScreenUpdating = True
        self.UndoRecord = None
        self.ActiveDocument = doc
        self.Selection = sel

    def ScreenRefresh(self):
        return None


class TestWordTableAndBreakUpgrades(unittest.TestCase):
    def setUp(self):
        action_executor.clear_undo_stack()
        word_ops.invalidate_word_cache()
        self._orig_get_word = word_ops.get_word_app

    def tearDown(self):
        word_ops.get_word_app = self._orig_get_word
        word_ops.invalidate_word_cache()
        action_executor.clear_undo_stack()

    def test_registry_includes_new_word_actions_and_risk_levels(self):
        catalog = {item["type"]: item for item in action_registry.get_action_catalog()}
        self.assertIn("word.insert_break", catalog)
        self.assertIn("word.edit_table_structure", catalog)
        self.assertIn("word.update_table_cells", catalog)

        desc_del = action_registry.describe_action(
            {"type": "word.edit_table_structure", "params": {"operation": "delete_rows", "rowIndex": 2}}
        )
        self.assertEqual(desc_del["risk"], "high")
        desc_add = action_registry.describe_action(
            {"type": "word.edit_table_structure", "params": {"operation": "add_rows", "count": 2}}
        )
        self.assertEqual(desc_add["risk"], "medium")

    def test_get_word_context_reports_active_table_cursor_and_page_layout(self):
        doc = _FakeWordDocV2("demo.docx", [[["项目", "说明"], ["甲", "第一句；第二句"]]])
        sel = _FakeWordSelectionV2(doc)
        sel.place_in_cell(1, 2, 2, offset=4)
        wd = _FakeWordAppV2(doc, sel)

        ctx = word_ops.get_word_context(app=wd, force_full=True)
        self.assertTrue(ctx["inTable"])
        self.assertEqual(ctx["activeTable"]["tableIndex"], 1)
        self.assertEqual(ctx["activeTable"]["startRow"], 2)
        self.assertEqual(ctx["activeTable"]["startCol"], 2)
        self.assertEqual(ctx["activeTable"]["cellTextWithCursor"], "第一句；│第二句")
        self.assertEqual(len(ctx["tablesPreview"]), 1)
        self.assertEqual(ctx["tablesPreview"][0]["rowCount"], 2)
        self.assertEqual(ctx["tablesPreview"][0]["colCount"], 2)
        self.assertEqual(ctx["pageLayout"]["paperSize"], "A4")
        self.assertEqual(ctx["pageLayout"]["columns"], 1)

    def test_word_insert_break_in_cell_and_anchor_across_table(self):
        doc = _FakeWordDocV2("b.docx", [[["项", "备注"], ["A", "甲；乙；丙"], ["B", "丁；戊"]]])
        sel = _FakeWordSelectionV2(doc)
        sel.place_in_cell(1, 2, 2, offset=2)
        wd = _FakeWordAppV2(doc, sel)
        word_ops.get_word_app = lambda allow_create=False: wd

        msg, _snaps = word_ops.execute_word_action("word.insert_break", {"breakType": "line", "position": "cursor"})
        self.assertIn("软换行", msg)
        self.assertEqual(doc.Tables(1).Cell(2, 2)._body, "甲；\x0b乙；丙")
        self.assertTrue(doc.Tables(1).Cell(2, 2).Range.Text.endswith("\r\x07"))

        msg2, _ = word_ops.execute_word_action(
            "word.insert_break",
            {"breakType": "line", "position": "after_text", "anchorText": "；", "replaceAll": True, "scope": "table", "tableIndex": 1},
        )
        self.assertIn("表格", msg2)
        self.assertEqual(doc.Tables(1).Cell(3, 2)._body, "丁；\x0b戊")

        word_ops.execute_word_action("word.insert_break", {"breakType": "column", "position": "cursor"})
        word_ops.execute_word_action("word.insert_break", {"breakType": "section_next", "position": "end"})
        self.assertEqual([t for _pos, t in doc.inserted_breaks], [8, 2])

    def test_word_edit_table_structure_full_suite(self):
        doc = _FakeWordDocV2("t.docx", [[["H1", "H2"], ["r2c1", "r2c2"], ["r3c1", "r3c2"], ["前半后半", "r4c2"]]])
        sel = _FakeWordSelectionV2(doc)
        wd = _FakeWordAppV2(doc, sel)
        word_ops.get_word_app = lambda allow_create=False: wd

        word_ops.execute_word_action("word.edit_table_structure", {"tableIndex": 1, "operation": "add_rows", "count": 1})
        self.assertEqual(doc.Tables(1).Rows.Count, 5)

        word_ops.execute_word_action("word.edit_table_structure", {"tableIndex": 1, "operation": "delete_rows", "rowIndices": [2, 5]})
        self.assertEqual(doc.Tables(1).Rows.Count, 3)
        self.assertEqual(doc.Tables(1).Cell(2, 1)._body, "r3c1")

        word_ops.execute_word_action("word.edit_table_structure", {"tableIndex": 1, "operation": "add_columns", "count": 2})
        self.assertEqual(doc.Tables(1).Columns.Count, 4)

        word_ops.execute_word_action("word.edit_table_structure", {"tableIndex": 1, "operation": "delete_columns", "colIndices": [4]})
        self.assertEqual(doc.Tables(1).Columns.Count, 3)

        word_ops.execute_word_action("word.edit_table_structure", {"tableIndex": 1, "operation": "resize", "targetRows": 4, "targetCols": 2})
        self.assertEqual((doc.Tables(1).Rows.Count, doc.Tables(1).Columns.Count), (4, 2))

        word_ops.execute_word_action(
            "word.edit_table_structure",
            {"tableIndex": 1, "operation": "merge_cells", "startRow": 1, "startCol": 1, "endRow": 1, "endCol": 2},
        )
        self.assertEqual(doc.Tables(1).Cell(1, 1).merged_with, [(1, 2)])

        # Split cell at cursor ("前半|后半") into 2 rows x 1 col
        sel.place_in_cell(1, 3, 1, offset=2)
        word_ops.execute_word_action(
            "word.edit_table_structure",
            {"tableIndex": 1, "operation": "split_cell", "numRows": 2, "numCols": 1, "splitAtCursor": True},
        )
        self.assertEqual(doc.Tables(1).Cell(3, 1)._body, "前半")
        self.assertEqual(doc.Tables(1).Cell(4, 1)._body, "后半")

        word_ops.execute_word_action("word.edit_table_structure", {"tableIndex": 1, "operation": "split_table", "beforeRow": 3})
        self.assertEqual(doc.Tables.Count, 2)

    def test_word_update_table_cells_and_format_and_page_setup(self):
        doc = _FakeWordDocV2("f.docx", [[["标题1", "标题2"], ["a", "b"]]])
        sel = _FakeWordSelectionV2(doc)
        wd = _FakeWordAppV2(doc, sel)
        word_ops.get_word_app = lambda allow_create=False: wd

        word_ops.execute_word_action(
            "word.update_table_cells",
            {
                "tableIndex": 1,
                "lineBreakMode": "soft",
                "cells": [{"row": 2, "col": 1, "text": "行1\n行2", "bold": True, "verticalAlign": "center", "fillColor": "#EFF6FF"}],
                "startRow": 2,
                "startCol": 2,
                "values": [["值1\n值2"]],
            },
        )
        self.assertEqual(doc.Tables(1).Cell(2, 1)._body, "行1\x0b行2")
        self.assertEqual(doc.Tables(1).Cell(2, 2)._body, "值1\x0b值2")
        self.assertEqual(doc.Tables(1).Cell(2, 1).VerticalAlignment, 1)

        word_ops.execute_word_action(
            "word.format_tables",
            {
                "tableIndex": 1,
                "borderStyle": "three_line",
                "columnWidthsPercent": [35, 65],
                "rowHeightCm": 1.0,
                "rowHeightRule": "at_least",
                "allowBreakAcrossPages": True,
                "repeatHeaderRow": True,
                "verticalAlign": "center",
                "cellPaddingCm": 0.2,
            },
        )
        tbl = doc.Tables(1)
        self.assertIn(word_ops.WD_AUTOFIT_FIXED, tbl.autofit_modes)
        self.assertEqual(tbl.Columns(1).PreferredWidth, 35.0)
        self.assertEqual(tbl.Rows.AllowBreakAcrossPages, 1)
        self.assertEqual(tbl.Rows(1).HeadingFormat, -1)
        self.assertEqual(tbl.Borders(word_ops.WD_BORDER_TOP).LineWidth, word_ops.WD_LINE_WIDTH_150PT)
        self.assertEqual(tbl.Rows(1).Borders(word_ops.WD_BORDER_BOTTOM).LineWidth, word_ops.WD_LINE_WIDTH_075PT)
        self.assertAlmostEqual(tbl.TopPadding, 0.2 * com_utils.CM_TO_PT, places=2)

        word_ops.execute_word_action(
            "word.page_setup",
            {"paperSize": "A3", "orientation": "landscape", "columns": 2, "lineBetweenColumns": True, "differentFirstPage": True},
        )
        self.assertEqual(doc.PageSetup.Orientation, word_ops.WD_ORIENT_LANDSCAPE)
        self.assertAlmostEqual(doc.PageSetup.PageWidth, 42.0 * com_utils.CM_TO_PT, places=1)
        self.assertAlmostEqual(doc.PageSetup.PageHeight, 29.7 * com_utils.CM_TO_PT, places=1)
        self.assertEqual(doc.PageSetup.TextColumns.Count, 2)
        self.assertEqual(doc.PageSetup.TextColumns.LineBetween, -1)
        self.assertEqual(doc.PageSetup.DifferentFirstPageHeaderFooter, -1)

    def test_word_replace_selection_preserves_cell_marker(self):
        doc = _FakeWordDocV2("r.docx", [[["原始内容"]]])
        sel = _FakeWordSelectionV2(doc)
        cell = doc.Tables(1).Cell(1, 1)
        sel.Start = cell._start
        sel.End = cell._start + len(cell.Range.Text)  # includes \r\x07
        wd = _FakeWordAppV2(doc, sel)
        word_ops.get_word_app = lambda allow_create=False: wd

        word_ops.execute_word_action("word.replace_selection", {"text": "新内容"})
        self.assertEqual(cell._body, "新内容")
        self.assertTrue(cell.Range.Text.endswith("\r\x07"))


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
