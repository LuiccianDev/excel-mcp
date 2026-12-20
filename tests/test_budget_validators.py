"""Tests for centralized pre-flight budget validators and sparse/bounded iteration."""

from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.chart import ScatterChart
from openpyxl.styles import Font
import pytest

from excel_mcp.core import (
    _search_outline as search_outline_module,
    builder as builder_module,
    chart as chart_module,
    data as data_module,
    pivot as pivot_module,
    ranges as ranges_module,
    search as search_module,
)
from excel_mcp.core.builder import (
    _SheetStyle,
    _write_data_rows,
    build_single_pass_workbook,
)
from excel_mcp.core.chart import _populate_chart_series, create_chart_in_sheet
from excel_mcp.core.data import (
    _write_data_to_worksheet,
    batch_write_matrix,
    write_data,
)
from excel_mcp.core.pivot import _write_pivot_sheet
from excel_mcp.core.presets import (
    compile_workbook_styles,
    get_preset_style_bundle,
)
from excel_mcp.core.ranges import delete_range_operation
from excel_mcp.core.search import (
    _outline_single_sheet,
    inspect_workbook_outline,
    profile_worksheet,
)
from excel_mcp.exceptions.exception_core import (
    InvalidDataError,
    PivotError,
    RangeError,
    ValidationError,
)
from excel_mcp.utils.cell_utils import MAX_EXCEL_COLS, MAX_EXCEL_ROWS
from excel_mcp.utils.limits import (
    validate_cell_budget,
    validate_chart_series_count,
    validate_excel_coordinates,
    validate_matrix_write_budget,
    validate_pivot_budget,
    validate_sheet_count,
)


class TestCentralBudgetValidators:
    """Unit tests for excel_mcp.utils.limits helpers."""

    def test_validate_sheet_count(self) -> None:
        assert validate_sheet_count(3, max_sheets=5, error_cls=ValidationError) == 3
        with pytest.raises(ValidationError, match="Sheet count"):
            validate_sheet_count(6, max_sheets=5, error_cls=ValidationError)

    def test_validate_excel_coordinates(self) -> None:
        validate_excel_coordinates(
            MAX_EXCEL_ROWS, MAX_EXCEL_COLS, error_cls=ValidationError
        )
        with pytest.raises(ValidationError, match="Excel row limit"):
            validate_excel_coordinates(MAX_EXCEL_ROWS + 1, 1, error_cls=ValidationError)
        with pytest.raises(ValidationError, match="Excel column limit"):
            validate_excel_coordinates(1, MAX_EXCEL_COLS + 1, error_cls=ValidationError)

    def test_validate_cell_budget(self) -> None:
        assert validate_cell_budget(10, 10, error_cls=RangeError) == 10
        with pytest.raises(RangeError, match="Cell count"):
            validate_cell_budget(11, 10, error_cls=RangeError)

    def test_validate_matrix_write_budget(self) -> None:
        rows, cols, cells = validate_matrix_write_budget(
            [[1, 2], [3, 4, 5]],
            start_row=2,
            start_col=3,
            max_rows=10,
            max_cells=10,
            error_cls=ValidationError,
        )
        assert (rows, cols, cells) == (2, 3, 5)

        with pytest.raises(ValidationError, match="Row count"):
            validate_matrix_write_budget(
                [[1], [2], [3]], max_rows=2, error_cls=ValidationError
            )
        with pytest.raises(ValidationError, match="Cell count"):
            validate_matrix_write_budget(
                [[1, 2], [3, 4]], max_cells=3, error_cls=ValidationError
            )
        with pytest.raises(ValidationError, match="Excel row limit"):
            validate_matrix_write_budget(
                [[1], [2]],
                start_row=MAX_EXCEL_ROWS,
                max_rows=10,
                max_cells=10,
                error_cls=ValidationError,
            )
        with pytest.raises(ValidationError, match="Excel column limit"):
            validate_matrix_write_budget(
                [[1, 2]],
                start_col=MAX_EXCEL_COLS,
                max_rows=10,
                max_cells=10,
                error_cls=ValidationError,
            )

    def test_validate_pivot_budget(self) -> None:
        assert validate_pivot_budget(
            10, 2, 1, 1, 3, max_cells=100, error_cls=PivotError
        ) == (11, 7)
        assert validate_pivot_budget(
            10, 1, 1, 0, 2, max_cells=100, error_cls=PivotError
        ) == (11, 3)
        with pytest.raises(PivotError, match="Pivot output"):
            validate_pivot_budget(10, 5, 1, 1, 3, max_cells=50, error_cls=PivotError)

    def test_validate_chart_series_count(self) -> None:
        assert (
            validate_chart_series_count(
                5, max_series=5, error_cls=ValidationError, chart_type="scatter"
            )
            == 5
        )
        with pytest.raises(ValidationError, match="Chart series count"):
            validate_chart_series_count(
                6, max_series=5, error_cls=ValidationError, chart_type="scatter"
            )


class TestSparseRangeShift:
    """Tests for sparse shifting and budget caps in delete_range_operation."""

    def test_sparse_shift_up_and_left_with_extreme_cell(self, tmp_path: Path) -> None:
        path = tmp_path / "sparse_shift.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Sparse"
        ws["A1"] = "A1"
        ws["B1"] = "B1"
        ws["C1"] = "C1"
        ws["A2"] = "A2"
        ws["B2"] = "B2"
        ws["B2"].font = Font(bold=True)
        ws["C2"] = "C2"
        ws["B3"] = "B3"
        ws["XFD1048576"] = "FAR"
        wb.save(path)
        wb.close()

        res_up = delete_range_operation(
            str(path), "Sparse", "B1", "B1", shift_direction="up"
        )
        assert res_up["status"] == "success"

        wb_after_up = openpyxl.load_workbook(path)
        ws_up = wb_after_up["Sparse"]
        assert ws_up["B1"].value == "B2"
        assert ws_up["B1"].font.bold is True
        assert ws_up["B2"].value == "B3"
        assert ws_up["B3"].value is None
        assert ws_up["XFD1048576"].value == "FAR"
        assert len(ws_up._cells) < 20
        wb_after_up.close()

        res_left = delete_range_operation(
            str(path), "Sparse", "A2", "A2", shift_direction="left"
        )
        assert res_left["status"] == "success"

        wb_after_left = openpyxl.load_workbook(path)
        ws_left = wb_after_left["Sparse"]
        assert ws_left["A2"].value == "B3"
        assert ws_left["B2"].value == "C2"
        assert ws_left["C2"].value is None
        assert ws_left["XFD1048576"].value == "FAR"
        assert len(ws_left._cells) < 20
        wb_after_left.close()

    def test_shift_rejects_when_populated_cells_exceed_budget(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        path = tmp_path / "shift_cap.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Data"
        for row in range(1, 6):
            ws.cell(row=row, column=1, value=f"R{row}")
        wb.save(path)
        wb.close()

        monkeypatch.setattr(ranges_module, "MAX_SHIFT_CELLS", 3)
        with pytest.raises(RangeError, match="Cell count"):
            delete_range_operation(str(path), "Data", "A1", "A1", shift_direction="up")

        wb_check = openpyxl.load_workbook(path)
        ws_check = wb_check["Data"]
        assert [ws_check[f"A{r}"].value for r in range(1, 6)] == [
            "R1",
            "R2",
            "R3",
            "R4",
            "R5",
        ]
        wb_check.close()


class TestBuilderAndDataBudgets:
    """Pre-flight budget tests for builder.py and data.py."""

    def test_build_single_pass_workbook_rejects_excess_sheets_rows_cells_and_coords(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        out_path = tmp_path / "blocked.xlsx"

        monkeypatch.setattr(builder_module, "MAX_WORKBOOK_SHEETS", 2)
        with pytest.raises(ValidationError, match="Sheet count"):
            build_single_pass_workbook(
                str(out_path),
                sheets=[{"name": "S1"}, {"name": "S2"}, {"name": "S3"}],
            )
        assert not out_path.exists()

        monkeypatch.setattr(builder_module, "MAX_WORKBOOK_SHEETS", 10)
        monkeypatch.setattr(builder_module, "MAX_WRITE_ROWS", 2)
        with pytest.raises(ValidationError, match="Row count"):
            build_single_pass_workbook(
                str(out_path),
                sheets=[
                    {"name": "S1", "rows": [[1], [2]]},
                    {"name": "S2", "rows": [[3]]},
                ],
            )
        assert not out_path.exists()

        monkeypatch.setattr(builder_module, "MAX_WRITE_ROWS", 100)
        monkeypatch.setattr(builder_module, "MAX_WRITE_CELLS", 4)
        with pytest.raises(ValidationError, match="Cell count"):
            build_single_pass_workbook(
                str(out_path),
                sheets=[
                    {"name": "S1", "headers": ["A", "B"], "rows": [[1, 2], [3, 4]]}
                ],
            )
        assert not out_path.exists()

        monkeypatch.setattr(builder_module, "MAX_WRITE_CELLS", 100_000)
        with pytest.raises(ValidationError, match="Excel column limit"):
            build_single_pass_workbook(
                str(out_path),
                sheets=[{"name": "Wide", "headers": ["H"] * (MAX_EXCEL_COLS + 1)}],
            )
        assert not out_path.exists()

    def test_write_data_rows_validates_before_mutating_worksheet(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        bundle = get_preset_style_bundle("corporate")
        style = _SheetStyle(
            bundle=bundle,
            compiled=compile_workbook_styles(ws, bundle),
        )
        monkeypatch.setattr(builder_module, "MAX_WRITE_CELLS", 2)
        with pytest.raises(ValidationError, match="Cell count"):
            _write_data_rows(ws, [[1, 2], [3, 4]], 1, set(), set(), style)
        assert len(ws._cells) == 0
        wb.close()

    def test_batch_write_matrix_and_write_data_reject_before_writing(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        existing = tmp_path / "existing.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Sheet1"
        ws["A1"] = "Keep"
        wb.save(existing)
        wb.close()

        monkeypatch.setattr(data_module, "MAX_WRITE_ROWS", 2)
        with pytest.raises(ValidationError, match="Row count"):
            batch_write_matrix(str(existing), "Sheet1", "A1", [[1], [2], [3]])

        with pytest.raises(InvalidDataError, match="Row count"):
            write_data(existing, "Sheet1", [[1], [2], [3]])

        monkeypatch.setattr(data_module, "MAX_WRITE_ROWS", 100)
        monkeypatch.setattr(data_module, "MAX_WRITE_CELLS", 3)
        with pytest.raises(ValidationError, match="Cell count"):
            batch_write_matrix(str(existing), "Sheet1", "A1", [[1, 2], [3, 4]])
        with pytest.raises(InvalidDataError, match="Cell count"):
            write_data(existing, "Sheet1", [[1, 2], [3, 4]])

        monkeypatch.setattr(data_module, "MAX_WRITE_CELLS", 100)
        with pytest.raises(ValidationError, match="Excel column limit"):
            batch_write_matrix(str(existing), "Sheet1", "XFD1", [[1, 2]])
        with pytest.raises(InvalidDataError, match="Excel row limit"):
            write_data(existing, "Sheet1", [[1], [2]], start_cell=f"A{MAX_EXCEL_ROWS}")

        wb_check = openpyxl.load_workbook(existing)
        assert wb_check["Sheet1"]["A1"].value == "Keep"
        wb_check.close()

        fresh_wb = openpyxl.Workbook()
        fresh_ws = fresh_wb.active
        assert fresh_ws is not None
        with pytest.raises(InvalidDataError, match="Excel row limit"):
            _write_data_to_worksheet(fresh_ws, [[1], [2]], MAX_EXCEL_ROWS, 1)
        assert len(fresh_ws._cells) == 0
        fresh_wb.close()


class TestSearchAndOutlineBounds:
    """Tests for bounded profile_worksheet and single-pass bounded outline."""

    def test_profile_worksheet_passes_max_col_on_sparse_sheet(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        path = tmp_path / "sparse_profile.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Sparse"
        ws["A1"] = "ColA"
        ws["B1"] = "ColB"
        ws["C1"] = "ColC"
        ws["XFD1"] = "FarHeader"
        ws["A2"] = 10
        ws["B2"] = 20
        ws["C2"] = 30
        wb.save(path)
        wb.close()

        monkeypatch.setattr(search_module, "MAX_PROFILE_COLUMNS", 3)
        res = profile_worksheet(str(path), sheet_name="Sparse")
        assert res["total_columns"] == 3
        assert res["columns_truncated"] is True
        assert [c["header"] for c in res["columns"]] == ["ColA", "ColB", "ColC"]

    def test_outline_single_sheet_executes_single_iter_rows_pass(self) -> None:
        class _CountingWorksheet:
            def __init__(self) -> None:
                self.max_row = 3
                self.max_column = 3
                self.dimensions = "A1:C3"
                self.iter_calls = 0

            def iter_rows(self, **kwargs: Any) -> Iterator[tuple[Any, ...]]:
                self.iter_calls += 1
                assert kwargs.get("values_only") is True
                yield ("Name", "Amount", "Total")
                yield ("Alpha", 10, "=B2*2")
                yield ("Beta", 20, "=B3*2")

        fake_ws = _CountingWorksheet()
        outline, populated = _outline_single_sheet(fake_ws, "Sales")
        assert fake_ws.iter_calls == 1
        assert outline.headers == ["Name", "Amount", "Total"]
        assert outline.header_row == 1
        assert outline.has_formulas is True
        assert outline.formula_count == 2
        assert populated == 9

    def test_inspect_workbook_outline_caps_sheets_with_warning(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        path = tmp_path / "many_sheets.xlsx"
        wb = openpyxl.Workbook()
        ws0 = wb.active
        assert ws0 is not None
        ws0.title = "S1"
        ws0.append(["A", "B"])
        for idx in range(2, 5):
            ws = wb.create_sheet(f"S{idx}")
            ws.append(["A", "B"])
        wb.save(path)
        wb.close()

        monkeypatch.setattr(search_outline_module, "MAX_OUTLINE_SHEETS", 2)
        outline = inspect_workbook_outline(str(path))
        assert outline.sheet_count == 4
        assert len(outline.sheets) == 2
        assert [s.name for s in outline.sheets] == ["S1", "S2"]
        assert len(outline.warnings) == 1
        assert "capped at 2 of 4 sheets" in outline.warnings[0]


class TestPivotAndChartBudgets:
    """Tests for pre-allocation pivot checks and scatter chart series caps."""

    def test_write_pivot_sheet_raises_before_building_col_headers(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        class _FailOnIterList(list[dict[str, Any]]):
            def __len__(self) -> int:
                return 500

            def __iter__(self) -> Iterator[dict[str, Any]]:
                raise AssertionError(
                    "col_combos should not be iterated when budget is exceeded"
                )

        wb = openpyxl.Workbook()
        monkeypatch.setattr(pivot_module, "MAX_PIVOT_CELLS", 100)
        with pytest.raises(PivotError, match="Pivot output"):
            _write_pivot_sheet(
                wb=wb,
                pivot_sheet_name="PivotOut",
                source_sheet_name="Source",
                data_start_row=2,
                data_end_row=10,
                field_col_letters={"Region": "A", "Quarter": "B", "Sales": "C"},
                row_fields=["Region"],
                col_fields=["Quarter"],
                value_fields=["Sales"],
                row_combos=[{"Region": "North"}, {"Region": "South"}],
                col_combos=_FailOnIterList(),
                agg_func="sum",
            )
        assert "PivotOut" not in wb.sheetnames
        wb.close()

    def test_scatter_chart_series_limit(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Data"
        ws.append(["X", "Y1", "Y2", "Y3", "Y4"])
        ws.append([1, 2, 3, 4, 5])
        path = tmp_path / "scatter_cap.xlsx"
        wb.save(path)

        monkeypatch.setattr(chart_module, "MAX_CHART_SERIES", 2)
        with pytest.raises(ValidationError, match="Chart series count"):
            _populate_chart_series(ScatterChart(), "scatter", ws, 1, 1, 2, 5)
        wb.close()

        result = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range="A1:E2",
            chart_type="scatter",
            target_cell="G2",
        )
        assert result["status"] == "error"
        assert "Chart series count" in result["message"]
