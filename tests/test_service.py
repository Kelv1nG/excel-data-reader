from __future__ import annotations

import json
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_data_reader import (
    ANALYSIS_SCHEMA_VERSION,
    AnalysisOperation,
    AnalysisRequest,
    AnalysisStatus,
    BodyPolicy,
    DiagnosticCode,
    ExcelDataReaderError,
    ExcelReader,
    TableQuery,
    analyze_workbook,
)

ROOT = Path(__file__).parents[1]
WORKBOOKS = ROOT / "examples" / "workbooks"


@pytest.fixture
def marker_workbook(tmp_path: Path) -> Path:
    path = tmp_path / "markers.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ID", None, "Amount"])
    sheet.append(["A", None, 10])
    sheet["B3"] = "End_Table"
    sheet["A4"] = "B"
    sheet["C4"] = 20
    sheet["D6"] = "End_Table"
    sheet["A7"] = "C"
    workbook.save(path)
    workbook.close()
    return path


@pytest.fixture
def marker_candidate_limit_workbook(tmp_path: Path) -> Path:
    path = tmp_path / "marker-candidate-limit.xlsx"
    workbook = Workbook()
    first = workbook.active
    first.title = "First"
    first.append(["ID"])
    first.append(["A"])
    first.append(["End"])
    workbook.create_sheet("Missing Marker").append(["ID"])
    last = workbook.create_sheet("Beyond Limit")
    last.append(["ID"])
    last.append(["B"])
    last.append(["End"])
    workbook.save(path)
    workbook.close()
    return path


def test_inventory_analysis_has_a_versioned_path_safe_contract() -> None:
    path = WORKBOOKS / "native_table.xlsx"

    response = analyze_workbook(path, AnalysisRequest.inventory(request_id="req-101"))
    payload = json.loads(response.to_json())

    assert response.status is AnalysisStatus.SUCCESS
    assert response.schema_version == ANALYSIS_SCHEMA_VERSION
    assert response.source_name == "native_table.xlsx"
    assert response.inventory is not None
    assert response.inventory.native_tables[0].name == "OrdersTable"
    assert payload["request_id"] == "req-101"
    assert str(path.parent) not in response.to_json()


def test_find_analysis_can_include_bounded_rows_and_typed_values() -> None:
    query = TableQuery(
        ("customer id", "amount"),
        optional_headers=("invoice date",),
        sheet="Scattered Orders",
    )
    request = AnalysisRequest.find_tables(query, include_rows=True, max_output_rows=2)

    response = analyze_workbook(WORKBOOKS / "scattered_headers.xlsx", request)
    payload = json.loads(response.to_json())

    assert response.status is AnalysisStatus.SUCCESS
    assert response.discovery is not None
    assert response.tables[0].total_row_count == 4
    assert response.tables[0].truncated is True
    assert len(response.tables[0].rows) == 2
    assert payload["tables"][0]["rows"][0]["cells"][2]["value"] == {
        "$type": "datetime",
        "value": "2026-03-01T00:00:00",
    }


@pytest.mark.parametrize(
    ("policy", "mode", "expected_values"),
    [
        (
            BodyPolicy.stop_before("end-table", columns=("a", "d")),
            "stop_before",
            [[10, "A"], [None, None], [20, "B"]],
        ),
        (
            BodyPolicy.stop_at("end-table", columns=("a", "d")),
            "stop_at",
            [[10, "A"], [None, None], [20, "B"], [None, None], [None, None]],
        ),
    ],
)
def test_find_analysis_serializes_marker_policy_and_evidence(
    marker_workbook: Path, policy: BodyPolicy, mode: str, expected_values: list[list[object]]
) -> None:
    query = TableQuery(("amount", "id"), body=policy)
    request = AnalysisRequest.find_tables(query, include_rows=True)

    response = analyze_workbook(marker_workbook, request)
    payload = json.loads(response.to_json())

    assert response.status is AnalysisStatus.SUCCESS
    assert payload["status"] == "success"
    discovery = payload["discovery"]
    body = discovery["query"]["body"]
    assert body["mode"] == mode
    assert body["marker"] == "end-table"
    assert body["marker_columns"] == ["A", "D"]
    assert body["marker_header"] is None
    marker = {"coordinate": {"row": 6, "column": 4}, "raw_text": "End_Table"}
    assert discovery["candidates"][0]["stop_marker"] == marker
    assert discovery["result"]["matches"][0]["stop_marker"] == marker
    table = payload["tables"][0]
    assert table["match"]["stop_marker"] == marker
    assert [column["source_column"] for column in table["match"]["columns"]] == [3, 1]
    assert table["total_row_count"] == len(expected_values)
    assert [[cell["value"] for cell in row["cells"]] for row in table["rows"]] == expected_values
    assert payload["schema_version"] == "1.3"


def test_find_analysis_serializes_the_authored_stop_header_selector() -> None:
    query = TableQuery(
        ("order id", "amount"),
        sheet="Marker Boundaries",
        body=BodyPolicy.stop_at("ORD-102", header=" Order_ID "),
    )
    request = AnalysisRequest.find_tables(query, include_rows=True)

    response = analyze_workbook(WORKBOOKS / "marker_boundaries.xlsx", request)
    payload = json.loads(response.to_json())

    assert payload["schema_version"] == "1.3"
    assert response.status is AnalysisStatus.SUCCESS
    discovery = payload["discovery"]
    body = discovery["query"]["body"]
    assert body["marker_header"] == " Order_ID "
    assert body["marker_columns"] is None
    match = discovery["result"]["matches"][0]
    assert match["data_end_row"] == 7
    assert match["stop_marker"] == {"coordinate": {"row": 7, "column": 1}, "raw_text": "ORD-102"}
    assert payload["tables"][0]["total_row_count"] == 3


@pytest.mark.parametrize(
    ("marker", "code"),
    [
        ("absent", DiagnosticCode.STOP_MARKER_NOT_FOUND),
        ("end-table", DiagnosticCode.AMBIGUOUS_STOP_MARKER),
    ],
)
def test_find_analysis_preserves_no_match_for_unresolved_marker(
    marker_workbook: Path, marker: str, code: DiagnosticCode
) -> None:
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_before(marker))
    request = AnalysisRequest.find_tables(query, include_rows=True)

    response = analyze_workbook(marker_workbook, request)

    assert response.status is AnalysisStatus.NO_MATCH
    assert not response.tables
    assert code in {diagnostic.code for diagnostic in response.diagnostics}


def test_match_set_require_one_rejects_a_provisional_marker_match(
    marker_candidate_limit_workbook: Path,
) -> None:
    query = TableQuery(("id",), body=BodyPolicy.stop_at("End"))

    with ExcelReader.open(marker_candidate_limit_workbook, max_candidates=2) as reader:
        result = reader.query_tables(query)

    assert [match.sheet for match in result.matches] == ["First"]
    with pytest.raises(ExcelDataReaderError) as exc_info:
        result.require_one()
    assert exc_info.value.diagnostics[0].code is DiagnosticCode.SCAN_LIMIT_EXCEEDED
    assert exc_info.value.diagnostics[0].sheet == "Beyond Limit"


@pytest.mark.parametrize("include_rows", [False, True])
def test_find_analysis_returns_error_for_a_provisional_marker_match(
    marker_candidate_limit_workbook: Path, include_rows: bool
) -> None:
    query = TableQuery(("id",), body=BodyPolicy.stop_at("End"))
    request = AnalysisRequest.find_tables(query, include_rows=include_rows)

    response = analyze_workbook(marker_candidate_limit_workbook, request, max_candidates=2)

    assert response.status is AnalysisStatus.ERROR
    assert not response.tables
    assert response.discovery is not None
    assert [match.sheet for match in response.discovery.selected_matches] == ["First"]
    limit = next(d for d in response.diagnostics if d.code is DiagnosticCode.SCAN_LIMIT_EXCEEDED)
    assert limit.sheet == "Beyond Limit"
    assert limit.address == "A1"


def test_find_analysis_returns_no_match_without_throwing() -> None:
    request = AnalysisRequest.find_tables(TableQuery(("missing",), sheet="Scattered Orders"))

    response = analyze_workbook(WORKBOOKS / "scattered_headers.xlsx", request)

    assert response.status is AnalysisStatus.NO_MATCH
    assert response.discovery is not None
    assert not response.tables
    assert response.diagnostics[-1].code is DiagnosticCode.TABLE_NOT_FOUND


def test_find_analysis_reports_ambiguity_without_extracting_rows(tmp_path: Path) -> None:
    path = tmp_path / "ambiguous.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ID", "Amount"])
    sheet.append(["A", 1])
    sheet["A5"] = "ID"
    sheet["B5"] = "Amount"
    sheet["A6"] = "B"
    sheet["B6"] = 2
    workbook.save(path)
    workbook.close()

    request = AnalysisRequest.find_tables(
        TableQuery(("id", "amount")),
        include_rows=True,
    )
    response = analyze_workbook(path, request)

    assert response.status is AnalysisStatus.AMBIGUOUS
    assert response.discovery is not None
    assert len(response.discovery.selected_matches) == 2
    assert not response.tables


def test_reader_diagnostics_are_mapped_to_error_responses() -> None:
    request = AnalysisRequest.find_tables(TableQuery(("id",), sheet="Absent"))

    response = analyze_workbook(WORKBOOKS / "native_table.xlsx", request)

    assert response.status is AnalysisStatus.ERROR
    assert response.diagnostics[0].code is DiagnosticCode.SHEET_NOT_FOUND


def test_analysis_request_rejects_inconsistent_operations() -> None:
    with pytest.raises(ValueError, match="requires a TableQuery"):
        AnalysisRequest(AnalysisOperation.FIND_TABLES)
