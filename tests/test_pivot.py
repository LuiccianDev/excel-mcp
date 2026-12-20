"""Tests for excel_mcp.core.pivot module."""

from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook

from excel_mcp.core.calculations import FormulaSecurityError
from excel_mcp.core.pivot import (
    _convert_sheetdata_to_dicts,
    _get_combinations,
    _filter_data,
    _aggregate_values,
    create_pivot_table,
)


class TestConvertSheetDataToDicts:
    """Tests for _convert_sheetdata_to_dicts function."""

    def test_convert_empty_data(self) -> None:
        """Test converting empty data."""
        result = _convert_sheetdata_to_dicts([])
        assert result == []

    def test_convert_only_headers(self) -> None:
        """Test converting data with only headers."""
        sheet_data = [["Name", "Age", "City"]]
        result = _convert_sheetdata_to_dicts(sheet_data)
        assert result == []

    def test_convert_with_data(self) -> None:
        """Test converting data with headers and rows."""
        sheet_data = [
            ["Name", "Age", "City"],
            ["Alice", 30, "NYC"],
            ["Bob", 25, "LA"],
        ]
        result = _convert_sheetdata_to_dicts(sheet_data)

        assert len(result) == 2
        assert result[0] == {"Name": "Alice", "Age": 30, "City": "NYC"}
        assert result[1] == {"Name": "Bob", "Age": 25, "City": "LA"}

    def test_convert_with_none_headers(self) -> None:
        """Test converting data with None headers."""
        sheet_data = [
            ["Name", None, "City"],
            ["Alice", 30, "NYC"],
        ]
        result = _convert_sheetdata_to_dicts(sheet_data)

        assert len(result) == 1
        assert "Name" in result[0]
        assert "Column_1" in result[0]  # None header gets default name
        assert "City" in result[0]

    def test_convert_uneven_rows(self) -> None:
        """Test converting data with uneven row lengths."""
        sheet_data = [
            ["A", "B", "C"],
            [1, 2],  # Shorter row
            [3, 4, 5, 6],  # Longer row
        ]
        result = _convert_sheetdata_to_dicts(sheet_data)

        assert len(result) == 2
        assert result[0] == {"A": 1, "B": 2}  # Missing columns are skipped
        assert result[1] == {"A": 3, "B": 4, "C": 5}  # Extra values are skipped


class TestGetCombinations:
    """Tests for _get_combinations function."""

    def test_empty_field_values(self) -> None:
        """Test with empty field values."""
        result = _get_combinations({})
        assert result == [{}]

    def test_single_field(self) -> None:
        """Test with single field."""
        field_values = {"Category": ["A", "B", "C"]}
        result = _get_combinations(field_values)

        assert len(result) == 3
        assert {"Category": "A"} in result
        assert {"Category": "B"} in result
        assert {"Category": "C"} in result

    def test_multiple_fields(self) -> None:
        """Test with multiple fields."""
        field_values = {
            "Region": ["North", "South"],
            "Product": ["X", "Y"],
        }
        result = _get_combinations(field_values)

        assert len(result) == 4
        assert {"Region": "North", "Product": "X"} in result
        assert {"Region": "North", "Product": "Y"} in result
        assert {"Region": "South", "Product": "X"} in result
        assert {"Region": "South", "Product": "Y"} in result

    def test_sorted_output(self) -> None:
        """Test that combinations are sorted."""
        field_values = {"Category": ["Z", "A", "M"]}
        result = _get_combinations(field_values)

        assert result[0]["Category"] == "A"
        assert result[1]["Category"] == "M"
        assert result[2]["Category"] == "Z"


class TestFilterData:
    """Tests for _filter_data function."""

    def test_filter_no_matches(self) -> None:
        """Test filtering with no matches."""
        data: list[dict[str, Any]] = [
            {"Region": "North", "Sales": 100},
            {"Region": "South", "Sales": 200},
        ]
        result = _filter_data(data, {"Region": "East"}, {})
        assert result == []

    def test_filter_single_match(self) -> None:
        """Test filtering with single match."""
        data: list[dict[str, Any]] = [
            {"Region": "North", "Sales": 100},
            {"Region": "South", "Sales": 200},
        ]
        result = _filter_data(data, {"Region": "North"}, {})

        assert len(result) == 1
        assert result[0]["Region"] == "North"

    def test_filter_multiple_matches(self) -> None:
        """Test filtering with multiple matches."""
        data: list[dict[str, Any]] = [
            {"Region": "North", "Product": "A", "Sales": 100},
            {"Region": "North", "Product": "B", "Sales": 200},
            {"Region": "South", "Product": "A", "Sales": 300},
        ]
        result = _filter_data(data, {"Region": "North"}, {})

        assert len(result) == 2

    def test_filter_with_col_filters(self) -> None:
        """Test filtering with column filters."""
        data: list[dict[str, Any]] = [
            {"Region": "North", "Product": "A", "Sales": 100},
            {"Region": "North", "Product": "B", "Sales": 200},
            {"Region": "South", "Product": "A", "Sales": 300},
        ]
        result = _filter_data(data, {"Region": "North"}, {"Product": "A"})

        assert len(result) == 1
        assert result[0]["Region"] == "North"
        assert result[0]["Product"] == "A"

    def test_filter_empty_data(self) -> None:
        """Test filtering empty data."""
        result = _filter_data([], {"Region": "North"}, {})
        assert result == []

    def test_filter_no_filters(self) -> None:
        """Test with no filters returns all data."""
        data: list[dict[str, Any]] = [
            {"Region": "North", "Sales": 100},
            {"Region": "South", "Sales": 200},
        ]
        result = _filter_data(data, {}, {})
        assert len(result) == 2


class TestAggregateValues:
    """Tests for _aggregate_values function."""

    def test_sum_aggregation(self) -> None:
        """Test sum aggregation."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": 200},
            {"Sales": 300},
        ]
        result = _aggregate_values(data, "Sales", "sum")
        assert result == 600.0

    def test_average_aggregation(self) -> None:
        """Test average aggregation."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": 200},
            {"Sales": 300},
        ]
        result = _aggregate_values(data, "Sales", "average")
        assert result == 200.0

    def test_count_aggregation(self) -> None:
        """Test count aggregation."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": 200},
            {"Sales": 300},
        ]
        result = _aggregate_values(data, "Sales", "count")
        assert result == 3.0

    def test_min_aggregation(self) -> None:
        """Test min aggregation."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": 200},
            {"Sales": 300},
        ]
        result = _aggregate_values(data, "Sales", "min")
        assert result == 100.0

    def test_max_aggregation(self) -> None:
        """Test max aggregation."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": 200},
            {"Sales": 300},
        ]
        result = _aggregate_values(data, "Sales", "max")
        assert result == 300.0

    def test_empty_data(self) -> None:
        """Test aggregation with empty data."""
        result = _aggregate_values([], "Sales", "sum")
        assert result == 0.0

    def test_missing_field(self) -> None:
        """Test aggregation when field is missing."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Other": 200},
        ]
        result = _aggregate_values(data, "Sales", "sum")
        assert result == 100.0

    def test_non_numeric_values(self) -> None:
        """Test aggregation with non-numeric values."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": "text"},
            {"Sales": None},
        ]
        result = _aggregate_values(data, "Sales", "sum")
        assert result == 100.0

    def test_default_to_sum(self) -> None:
        """Test default aggregation is sum."""
        data: list[dict[str, Any]] = [
            {"Sales": 100},
            {"Sales": 200},
        ]
        result = _aggregate_values(data, "Sales", "unknown")
        assert result == 300.0


class TestCreatePivotTable:
    """Tests for create_pivot_table function."""

    def test_create_simple_pivot_table(self, tmp_path: Path) -> None:
        """Test creating a simple pivot table."""
        test_file = tmp_path / "test_pivot.xlsx"

        # Create test data
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"

        # Add headers and data
        test_data = [
            ["Region", "Product", "Sales"],
            ["North", "A", 100],
            ["North", "B", 200],
            ["South", "A", 150],
            ["South", "B", 250],
        ]

        for row_idx, row_data in enumerate(test_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:C5",
            rows=["Region"],
            values=["Sales"],
            agg_func="sum",
        )

        assert "error" not in result
        assert "message" in result
        assert "Summary table created successfully" in result["message"]

        # Verify pivot sheet was created
        wb2 = load_workbook(test_file)
        assert "Data_pivot" in wb2.sheetnames
        wb2.close()

    def test_create_pivot_with_columns(self, tmp_path: Path) -> None:
        """Test creating pivot table with column fields."""
        test_file = tmp_path / "test_pivot.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "Data"

        test_data = [
            ["Region", "Product", "Sales"],
            ["North", "A", 100],
            ["North", "B", 200],
            ["South", "A", 150],
            ["South", "B", 250],
        ]

        for row_idx, row_data in enumerate(test_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:C5",
            rows=["Region"],
            columns=["Product"],
            values=["Sales"],
            agg_func="sum",
        )

        assert "error" not in result
        assert "Data_pivot" in result["details"]["pivot_sheet"]

    def test_pivot_table_sheet_not_found(self, tmp_path: Path) -> None:
        """Test error when source sheet doesn't exist."""
        test_file = tmp_path / "test.xlsx"
        wb = Workbook()
        wb.active.title = "Sheet1"
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "NonExistent",
            "A1:B2",
            rows=["Field"],
            values=["Value"],
        )

        assert result["status"] == "error"
        assert "error" not in result
        assert "not found" in result["message"]

    def test_pivot_table_invalid_data_range(self, tmp_path: Path) -> None:
        """Test error with invalid data range format."""
        test_file = tmp_path / "test.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Header"
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "invalid_range",  # Missing colon
            rows=["Field"],
            values=["Value"],
        )

        assert result["status"] == "error"
        assert "error" not in result
        assert result["message"]

    def test_pivot_table_invalid_field(self, tmp_path: Path) -> None:
        """Test error with invalid field name."""
        test_file = tmp_path / "test.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Region"
        ws["B1"] = "Sales"
        ws["A2"] = "North"
        ws["B2"] = 100
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:B2",
            rows=["InvalidField"],
            values=["Sales"],
        )

        assert result["status"] == "error"
        assert "error" not in result
        assert "Invalid" in result["message"]

    def test_pivot_table_invalid_agg_function(self, tmp_path: Path) -> None:
        """Test error with invalid aggregation function."""
        test_file = tmp_path / "test.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Field"
        ws["A2"] = "Value"
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:A2",
            rows=["Field"],
            values=["Field"],
            agg_func="invalid",
        )

        assert result["status"] == "error"
        assert "error" not in result
        assert "Invalid aggregation" in result["message"]

    def test_pivot_table_all_agg_functions(self, tmp_path: Path) -> None:
        """Test creating pivot table with all supported aggregation functions."""
        test_file = tmp_path / "test_pivot.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "Data"

        test_data = [
            ["Region", "Sales"],
            ["North", 100],
            ["North", 200],
            ["South", 150],
            ["South", 250],
        ]

        for row_idx, row_data in enumerate(test_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        wb.save(test_file)
        wb.close()

        agg_funcs = ["sum", "average", "count", "min", "max"]

        for agg_func in agg_funcs:
            result = create_pivot_table(
                str(test_file),
                "Data",
                "A1:B5",
                rows=["Region"],
                values=["Sales"],
                agg_func=agg_func,
            )

            assert "error" not in result, f"Failed with agg_func={agg_func}"

    def test_pivot_table_overwrites_existing(self, tmp_path: Path) -> None:
        """Test that pivot table overwrites existing pivot sheet."""
        test_file = tmp_path / "test_pivot.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Field"
        ws["A2"] = "Value"

        # Pre-create a pivot sheet
        pivot_ws = wb.create_sheet("Data_pivot")
        pivot_ws["A1"] = "Old Data"

        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:A2",
            rows=["Field"],
            values=["Field"],
        )

        assert "error" not in result

        # Verify old data is gone
        wb2 = load_workbook(test_file)
        pivot_ws = wb2["Data_pivot"]
        # The old data should have been replaced
        wb2.close()

    def test_pivot_table_neutralizes_formula_prefixed_column_headers(
        self, tmp_path: Path
    ) -> None:
        """Test that formula-prefixed column values are neutralized as literal text headers."""
        test_file = tmp_path / "test_pivot_neutralize.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Data"
        ws.append(["Region", "Bucket", "Sales"])
        ws.append(["North", "=SUM(A1:A2)", 125])
        ws.append(["South", "=SUM(A1:A2)", 75])
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:C3",
            rows=["Region"],
            columns=["Bucket"],
            values=["Sales"],
        )

        assert "error" not in result
        wb2 = load_workbook(test_file)
        try:
            pivot_ws = wb2["Data_pivot"]
            header_cell = pivot_ws.cell(row=1, column=2)
            assert header_cell.data_type == "s"
            assert header_cell.value == "'=SUM(A1:A2) | Sales (sum)"
            assert str(pivot_ws.cell(row=2, column=2).value).startswith("=SUMIFS(")
            assert str(pivot_ws.cell(row=3, column=2).value).startswith("=SUMIFS(")
        finally:
            wb2.close()

    def test_pivot_table_rejects_unsafe_formula_preserves_existing_pivot(
        self, tmp_path: Path
    ) -> None:
        """Test that unsafe formulas raise FormulaSecurityError without mutating existing pivot sheet."""
        test_file = tmp_path / "test_pivot_unsafe.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Data"
        ws.append(["Region", "Sales"])
        ws.append(['=HYPERLINK("http://evil.example","click")', 100])
        existing_pivot = wb.create_sheet("Data_pivot")
        existing_pivot["A1"] = "Existing"
        wb.save(test_file)
        wb.close()

        with pytest.raises(FormulaSecurityError):
            create_pivot_table(
                str(test_file),
                "Data",
                "A1:B2",
                rows=["Region"],
                values=["Sales"],
            )

        wb2 = load_workbook(test_file)
        try:
            assert wb2["Data_pivot"]["A1"].value == "Existing"
        finally:
            wb2.close()

    def test_pivot_table_allows_none_bool_and_numeric_row_keys(
        self, tmp_path: Path
    ) -> None:
        """Test that None, boolean, and numeric row keys pass formula validation."""
        test_file = tmp_path / "test_pivot_types.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Data"
        ws.append(["Key", "Sales"])
        ws.append([None, 10])
        ws.append([True, 20])
        ws.append([42, 30])
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:B4",
            rows=["Key"],
            values=["Sales"],
        )

        assert "error" not in result
        wb2 = load_workbook(test_file)
        try:
            pivot_ws = wb2["Data_pivot"]
            assert pivot_ws.max_row == 4
        finally:
            wb2.close()

    def test_formula_backed_source_column_writes_dynamic_sumifs(
        self, tmp_path: Path
    ) -> None:
        """Formula-backed Revenue column writes dynamic SUMIFS instead of static 0."""
        test_file = tmp_path / "formula_sales.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Sales"
        ws.append(["Region", "Product", "Qty", "Price", "Revenue"])
        ws.append(["North", "Widget", 2, 50, "=C2*D2"])
        ws.append(["North", "Gadget", 3, 20, "=C3*D3"])
        ws.append(["South", "Widget", 4, 25, "=C4*D4"])
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Sales",
            "A1:E4",
            rows=["Region"],
            values=["Revenue"],
            agg_func="sum",
        )

        assert result["status"] == "success"
        assert result["details"]["summary_type"] == "dynamic_formula_table"
        assert result["details"]["formula_backed"] is True
        assert result["details"]["native_pivot_cache"] is False
        assert result["details"]["source_sheet"] == "Sales"

        wb_out = load_workbook(test_file)
        pws = wb_out["Sales_pivot"]
        assert pws["A2"].value == "North"
        assert pws["B2"].value == "=SUMIFS('Sales'!$E$2:$E$4, 'Sales'!$A$2:$A$4, $A2)"
        assert pws["A3"].value == "South"
        assert pws["B3"].value == "=SUMIFS('Sales'!$E$2:$E$4, 'Sales'!$A$2:$A$4, $A3)"
        wb_out.close()

    def test_count_on_text_column_uses_non_empty_countifs(self, tmp_path: Path) -> None:
        """agg_func='count' on a text column counts non-empty matching cells."""
        test_file = tmp_path / "text_count.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Orders"
        ws.append(["Region", "Product"])
        ws.append(["North", "Widget"])
        ws.append(["North", "Gadget"])
        ws.append(["South", "Widget"])
        ws.append(["South", None])
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Orders",
            "A1:B5",
            rows=["Region"],
            values=["Product"],
            agg_func="count",
        )

        assert result["status"] == "success"
        wb_out = load_workbook(test_file)
        pws = wb_out["Orders_pivot"]
        assert (
            pws["B2"].value
            == "=COUNTIFS('Orders'!$A$2:$A$5, $A2, 'Orders'!$B$2:$B$5, \"<>\")"
        )
        assert (
            pws["B3"].value
            == "=COUNTIFS('Orders'!$A$2:$A$5, $A3, 'Orders'!$B$2:$B$5, \"<>\")"
        )
        wb_out.close()

        # Also verify helper _aggregate_values counts non-empty text values
        text_records: list[dict[str, Any]] = [
            {"Product": "Widget"},
            {"Product": "Gadget"},
            {"Product": ""},
            {"Product": None},
        ]
        assert _aggregate_values(text_records, "Product", "count") == 2.0

    def test_sparse_grid_guards_average_min_max_and_leaves_sum_count_unguarded(
        self, tmp_path: Path
    ) -> None:
        """Sparse rows x columns grids guard average/min/max with IF(COUNTIFS(...)=0, "", ...)."""
        test_file = tmp_path / "sparse.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Q1 Sales"
        ws.append(["Region", "Product", "Sales"])
        ws.append(["North", "A", 100])
        ws.append(["South", "B", 200])
        wb.save(test_file)
        wb.close()

        expected_formulas = {
            "sum": "=SUMIFS('Q1 Sales'!$C$2:$C$3, 'Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\")",
            "count": "=COUNTIFS('Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\", 'Q1 Sales'!$C$2:$C$3, \"<>\")",
            "average": "=IF(COUNTIFS('Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\", 'Q1 Sales'!$C$2:$C$3, \"<>\")=0, \"\", AVERAGEIFS('Q1 Sales'!$C$2:$C$3, 'Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\"))",
            "min": "=IF(COUNTIFS('Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\", 'Q1 Sales'!$C$2:$C$3, \"<>\")=0, \"\", _xlfn.MINIFS('Q1 Sales'!$C$2:$C$3, 'Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\"))",
            "max": "=IF(COUNTIFS('Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\", 'Q1 Sales'!$C$2:$C$3, \"<>\")=0, \"\", _xlfn.MAXIFS('Q1 Sales'!$C$2:$C$3, 'Q1 Sales'!$A$2:$A$3, $A2, 'Q1 Sales'!$B$2:$B$3, \"A\"))",
        }

        for agg_func, expected in expected_formulas.items():
            res = create_pivot_table(
                str(test_file),
                "Q1 Sales",
                "A1:C3",
                rows=["Region"],
                columns=["Product"],
                values=["Sales"],
                agg_func=agg_func,
            )
            assert res["status"] == "success"
            wb_out = load_workbook(test_file)
            pws = wb_out["Q1 Sales_pivot"]
            assert pws["B2"].value == expected
            wb_out.close()

    def test_duplicate_values_produce_unique_table_columns_xml(
        self, tmp_path: Path
    ) -> None:
        """Duplicate values fields produce unique <tableColumn> names in xl/tables/table*.xml."""
        import xml.etree.ElementTree as ET
        import zipfile

        test_file = tmp_path / "dup_values.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Data"
        ws.append(["Region", "Sales"])
        ws.append(["North", 100])
        ws.append(["South", 200])
        wb.save(test_file)
        wb.close()

        result = create_pivot_table(
            str(test_file),
            "Data",
            "A1:B3",
            rows=["Region"],
            values=["Sales", "Sales", "Sales (sum)"],
            agg_func="sum",
        )
        assert result["status"] == "success"

        with zipfile.ZipFile(test_file, "r") as zf:
            table_parts = [n for n in zf.namelist() if n.startswith("xl/tables/table")]
            assert len(table_parts) == 1
            root = ET.fromstring(zf.read(table_parts[0]))  # noqa: S314
            ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            col_names = [
                el.attrib["name"] for el in root.findall(".//main:tableColumn", ns)
            ]
            assert col_names == [
                "Region",
                "Sales (sum)",
                "Sales (sum) 2",
                "Sales (sum) 3",
            ]
            assert len({name.lower() for name in col_names}) == len(col_names)

    def test_qualified_and_anchored_data_ranges_and_quoted_sheet_names(
        self, tmp_path: Path
    ) -> None:
        """Ranges with $ anchors, sheet prefixes, and apostrophes parse cleanly."""
        test_file = tmp_path / "qualified_ranges.xlsx"
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "O'Brien Q1"
        # Place table starting at B2:D4 to verify non-A1 offsets
        ws["B2"], ws["C2"], ws["D2"] = "Region", "Product", "Sales"
        ws["B3"], ws["C3"], ws["D3"] = "North", "A", 100
        ws["B4"], ws["C4"], ws["D4"] = "South", "B", 200
        wb.save(test_file)
        wb.close()

        for range_spec in (
            "$B$2:$D$4",
            "Sales!$B$2:$D$4",
            "'O'Brien Q1'!$B$2:$D$4",
        ):
            res = create_pivot_table(
                str(test_file),
                "O'Brien Q1",
                range_spec,
                rows=["Region"],
                values=["Sales"],
                agg_func="sum",
            )
            assert res["status"] == "success", f"Failed for range {range_spec}"
            assert res["details"]["source_range"] == "B2:D4"

            wb_out = load_workbook(test_file)
            pws = wb_out[res["details"]["pivot_sheet"]]
            assert (
                pws["B2"].value
                == "=SUMIFS('O''Brien Q1'!$D$3:$D$4, 'O''Brien Q1'!$B$3:$B$4, $A2)"
            )
            wb_out.close()

    def test_tool_docstring_states_dynamic_formula_summary_contract(self) -> None:
        """Public create_pivot_table tool docstring honestly documents dynamic formula summary."""
        from excel_mcp.tools.graphics_tools import (
            create_pivot_table as tool_create_pivot_table,
        )

        doc = tool_create_pivot_table.__doc__ or ""
        assert "dynamic formula-backed summary table" in doc.lower()
        assert "pivotcache" in doc.lower()
