from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pytest
import xlwt

from excel_data_reader import (
    ANALYSIS_SCHEMA_VERSION,
    AnalysisRequest,
    AnalysisStatus,
    BodyPolicy,
    Capture,
    Coordinate,
    DiagnosticCode,
    ExcelReader,
    Severity,
    SkipBlank,
    StopMarkerEvidence,
    TableQuery,
    WorkbookFormat,
    analyze_workbook,
    analyze_workbook_bytes,
)

ROOT = Path(__file__).parents[1]
WORKBOOK = ROOT / "examples" / "workbooks" / "legacy_scattered.xls"


def _query() -> TableQuery:
    return TableQuery(
        ("amount", "customer id", "invoice date"),
        sheet="Legacy Orders",
    )


def test_xls_reader_finds_scattered_headers_and_preserves_coordinates() -> None:
    with ExcelReader.open(WORKBOOK) as reader:
        match = reader.query_tables(_query()).require_one()
        table = reader.extract(match)

        assert reader.workbook_format is WorkbookFormat.LEGACY_XLS
        assert reader.diagnostics[0].code is DiagnosticCode.LEGACY_XLS_LIMITED
        assert reader.diagnostics[0].severity is Severity.WARNING

    assert match.range == "A4:G8"
    assert [column.source_column for column in match.columns] == [7, 1, 4]
    assert table.rows[0].values == (1250.0, "L-001", datetime(2026, 5, 1))
    assert table.rows[2].values == (None, None, None)
    assert table.rows[0].cells[2].address == "D5"
    assert table.rows[0].cells[2].is_date is True
    assert table.rows[0].cells[2].hidden_column is True


def test_xls_reader_supports_inventory_explicit_ranges_and_sparse_reads() -> None:
    with ExcelReader.open(WORKBOOK) as reader:
        inventory = reader.inventory()
        explicit = reader.read_range("Legacy Orders", "A4:G5", header=0)
        sparse = reader.read_sheet("Legacy Orders")

    assert inventory.sheets[0].name == "Legacy Orders"
    assert inventory.sheets[0].apparent_bounds is not None
    assert inventory.sheets[0].apparent_bounds.a1 == "A1:G8"
    assert not inventory.native_tables
    assert explicit.rows[0].cells[0].value == "L-001"
    assert any(cell.address == "G8" and cell.value == 2190.0 for cell in sparse.cells)


def test_xls_reader_resolves_column_patterns(tmp_path: Path) -> None:
    path = tmp_path / "legacy-pattern.xls"
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Legacy Layout")
    sheet.write(0, 253, "Amount")
    sheet.write(1, 253, 18.5)
    sheet.write(1, 255, "ID-1")
    workbook.save(str(path))

    pattern = ("amount", SkipBlank(), Capture("id"))
    with ExcelReader.open(path) as reader:
        match = reader.query_tables(TableQuery(column_pattern=pattern)).require_one()
        table = reader.extract(match)
        outside_grid = TableQuery(column_pattern=(*pattern, Capture("outside")))
        assert not reader.query_tables(outside_grid).matches

    assert table.records() == ({"Amount": 18.5, "id": "ID-1"},)
    assert table.rows[0].cells[1].coordinate == Coordinate(2, 256)


def test_xls_reader_supports_anchor_relative_values() -> None:
    with ExcelReader.open(WORKBOOK) as reader:
        match = reader.get_value_from_anchor(
            "customer id",
            row_offset=1,
            column_offset=6,
            sheet="Legacy Orders",
            within="A1:G8",
        )

    assert match.anchor_cell.address == "A4"
    assert match.value_cell.address == "G5"
    assert match.value == 1250.0


def test_xls_reader_resolves_marker_boundaries(tmp_path: Path) -> None:
    path = tmp_path / "legacy-markers.xls"
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Legacy Markers")
    sheet.write(0, 0, "ID")
    sheet.write(0, 2, "Amount")
    sheet.write(1, 0, "L-001")
    sheet.write(1, 2, 18.5)
    sheet.write(3, 0, "L-002")
    sheet.write(3, 2, 44.0)
    sheet.write(5, 3, "\uff25\uff2e\uff24_table")
    workbook.save(str(path))

    with ExcelReader.open(path) as reader:
        before = reader.query_tables(
            TableQuery(("amount", "id"), body=BodyPolicy.stop_before("end-table"))
        ).require_one()
        at = reader.query_tables(
            TableQuery(("amount", "id"), body=BodyPolicy.stop_at("end-table", columns=("D",)))
        ).require_one()
        before_data = reader.extract(before)
        at_data = reader.extract(at)

    assert before.range == "A1:C4"
    assert before_data.values == ((18.5, "L-001"), (None, None), (44.0, "L-002"))
    assert before_data.rows[-1].cells[0].address == "C4"
    assert at.range == "A1:C6"
    assert at_data.values[-2:] == ((None, None), (None, None))
    assert (
        before.stop_marker
        == at.stop_marker
        == StopMarkerEvidence(Coordinate(6, 4), "\uff25\uff2e\uff24_table")
    )


@pytest.mark.parametrize("marker", ["=END", "#N/A"])
def test_xls_marker_matches_authored_text_that_resembles_a_formula_or_error(
    tmp_path: Path, marker: str
) -> None:
    path = tmp_path / "legacy-text-marker.xls"
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Markers")
    sheet.write(0, 0, "ID")
    sheet.write(1, 0, "L-001")
    sheet.write(2, 0, marker)
    sheet.row(3).set_cell_error(0, "#N/A!")
    workbook.save(str(path))

    with ExcelReader.open(path, value_mode="both") as reader:
        result = reader.query_tables(TableQuery(("id",), body=BodyPolicy.stop_at(marker)))
        match = result.require_one()
        table = reader.extract(match)

    assert match.stop_marker == StopMarkerEvidence(Coordinate(3, 1), marker)
    assert table.values == (("L-001",), (marker,))


def test_xls_marker_excludes_real_error_cells(tmp_path: Path) -> None:
    path = tmp_path / "legacy-error-marker.xls"
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Markers")
    sheet.write(0, 0, "ID")
    sheet.row(1).set_cell_error(0, "#N/A!")
    workbook.save(str(path))

    with ExcelReader.open(path) as reader:
        result = reader.query_tables(TableQuery(("id",), body=BodyPolicy.stop_at("#N/A")))

    assert not result.matches
    assert result.diagnostics[0].code is DiagnosticCode.STOP_MARKER_NOT_FOUND


def test_xls_path_analysis_uses_the_versioned_service_contract() -> None:
    response = analyze_workbook(
        WORKBOOK,
        AnalysisRequest.find_tables(_query(), include_rows=True),
    )

    assert response.schema_version == ANALYSIS_SCHEMA_VERSION == "1.3"
    assert response.status is AnalysisStatus.SUCCESS
    assert response.inspection is not None
    assert response.inspection.format is WorkbookFormat.LEGACY_XLS
    assert response.tables[0].total_row_count == 4
    assert response.diagnostics[0].code is DiagnosticCode.LEGACY_XLS_LIMITED


def test_xls_uploaded_bytes_are_supported_and_cleaned_up(tmp_path: Path) -> None:
    response = analyze_workbook_bytes(
        WORKBOOK.read_bytes(),
        "../../legacy-upload.xls",
        AnalysisRequest.find_tables(_query(), include_rows=True, max_output_rows=2),
        temp_dir=tmp_path,
    )

    assert response.status is AnalysisStatus.SUCCESS
    assert response.source_name == "legacy-upload.xls"
    assert response.tables[0].truncated is True
    assert len(response.tables[0].rows) == 2
    assert list(tmp_path.iterdir()) == []


def test_invalid_compound_document_is_rejected_by_the_xls_parser(tmp_path: Path) -> None:
    path = tmp_path / "invalid.xls"
    path.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"not a real compound document")

    response = analyze_workbook(path, AnalysisRequest.inventory())

    assert response.status is AnalysisStatus.REJECTED
    assert response.diagnostics[0].code is DiagnosticCode.INVALID_LEGACY_WORKBOOK
