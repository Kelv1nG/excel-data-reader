from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import cast
from xml.etree import ElementTree
from zipfile import ZipFile

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.table import Table

from excel_data_reader import (
    AnalysisControl,
    BodyPolicy,
    CandidateReason,
    Capture,
    Coordinate,
    DiagnosticCode,
    ExcelDataReaderError,
    ExcelReader,
    MatchSource,
    Rectangle,
    SkipBlank,
    StopMarkerEvidence,
    TableQuery,
    to_jsonable,
)


@pytest.mark.parametrize(
    ("pattern", "header", "data", "expected", "offset"),
    [
        (
            (Capture("id"), SkipBlank(), SkipBlank(), Capture("id2"), "col1", "col2", "col3"),
            (None, None, None, None, "col1", "col2", "col3"),
            (17, "ignored", None, 18, 30, 40, 50),
            {"id": 17, "id2": 18, "col1": 30, "col2": 40, "col3": 50},
            25,
        ),
        (
            ("col1", "col2", SkipBlank(), Capture("id"), Capture("id2")),
            ("col1", "col2", None, None, None),
            (30, 40, "ignored", 17, 18),
            {"col1": 30, "col2": 40, "id": 17, "id2": 18},
            0,
        ),
        (
            (Capture("left"), "col1", Capture("middle"), "col2", Capture("right")),
            (None, "col1", None, "col2"),
            (17, 30, 18, 40),
            {"left": 17, "col1": 30, "middle": 18, "col2": 40, "right": None},
            4,
        ),
    ],
)
def test_pattern_extracts_named_and_captured_columns_in_layout_order(
    tmp_path: Path,
    pattern: tuple[str | Capture | SkipBlank, ...],
    header: tuple[str | None, ...],
    data: tuple[str | int | None, ...],
    expected: dict[str, int | None],
    offset: int,
) -> None:
    path = tmp_path / "pattern.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    header_row = offset + 2
    for row, values in enumerate((header, data), start=header_row):
        for col, value in enumerate(values, start=offset + 1):
            if value is not None:
                sheet.cell(row, col, value)
    workbook.save(path)

    with ExcelReader.open(path) as reader:
        match = reader.query_tables(TableQuery(column_pattern=pattern)).require_one()
        table = reader.extract(match)

    assert table.records() == (expected,)
    assert tuple(table.records()[0]) == tuple(expected)
    assert match.bounds.left == offset + 1
    assert match.bounds.right == offset + len(pattern)
    for index, token in enumerate(pattern, start=offset + 1):
        if isinstance(token, Capture):
            column = next(column for column in table.columns if column.name == token.name)
            assert column.raw_header is None
            assert column.header_coordinate == Coordinate(header_row, index)
            cell = next(cell for cell in table.rows[0].cells if cell.coordinate.column == index)
            assert cell.coordinate == Coordinate(header_row + 1, index)


def test_pattern_uses_existing_query_scope_and_reports_mismatch(tmp_path: Path) -> None:
    path = tmp_path / "pattern-candidates.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    for row in (2, 7, 12):
        sheet.cell(row, 2, "Client ID")
        sheet.cell(row, 4, "Amount")
        sheet.cell(row + 1, 1, row)
    sheet["C7"] = "occupied"
    workbook.save(path)
    pattern = (Capture("row id"), "customer", SkipBlank(), "amount")
    aliases = {"customer": ("client-id",)}

    with ExcelReader.open(path) as reader:
        report = reader.explain(TableQuery(column_pattern=pattern, aliases=aliases))
        with pytest.raises(ExcelDataReaderError) as error:
            report.result.require_one()
        assert error.value.diagnostics[0].code is DiagnosticCode.AMBIGUOUS_TABLE
        rejected = next(candidate for candidate in report.candidates if candidate.header_row == 7)
        assert rejected.reasons == (CandidateReason.COLUMN_PATTERN_MISMATCH,)
        assert rejected.pattern_mismatch == Coordinate(7, 3)
        near = TableQuery(column_pattern=pattern, aliases=aliases, near="A12")
        assert reader.query_tables(near).require_one().range == "A12:D13"
        within = TableQuery(column_pattern=pattern, aliases=aliases, within="B1:D5")
        scoped = reader.explain(within)
        assert not scoped.result.matches
        assert scoped.candidates[0].pattern_mismatch == Coordinate(2, 1)
        payload = to_jsonable(scoped)
        assert payload["query"]["column_pattern"] == [{"name": "row id"}, "customer", {}, "amount"]
        assert payload["candidates"][0]["pattern_mismatch"] == {"row": 2, "column": 1}
        ordinary = to_jsonable(reader.explain(TableQuery(("client id", "amount"))))
        assert "column_pattern" not in ordinary["query"]
        assert "pattern_mismatch" not in ordinary["candidates"][0]


@pytest.mark.parametrize(
    "query",
    [
        TableQuery(column_pattern=()),
        TableQuery(column_pattern=(Capture("id"), SkipBlank())),
        TableQuery(column_pattern=("id", Capture("ID"))),
        TableQuery(column_pattern=("id", Capture("_"))),
        TableQuery(column_pattern=("id", cast(SkipBlank, None))),
        TableQuery(column_pattern=("id",), optional_headers=("name",)),
        TableQuery(("id",), column_pattern=("name",)),
        TableQuery(column_pattern=("id", Capture("record")), aliases={"id": ("record",)}),
    ],
)
def test_invalid_column_patterns_use_header_query_diagnostics(
    messy_workbook_path: Path, query: TableQuery
) -> None:
    with (
        ExcelReader.open(messy_workbook_path) as reader,
        pytest.raises(ExcelDataReaderError) as error,
    ):
        reader.query_tables(query)
    assert error.value.diagnostics[0].code is DiagnosticCode.INVALID_HEADER_QUERY


@pytest.mark.parametrize(
    ("policy", "expected_ids"),
    [
        (BodyPolicy.until_blank_rows(1), (11, 12)),
        (BodyPolicy.last_populated(), (11, 12, None, "END")),
        (BodyPolicy.through_row(4), (11, 12, None)),
        (BodyPolicy.stop_before("END", header="row id"), (11, 12)),
        (BodyPolicy.stop_at("END", header="row id"), (11, 12, None, "END")),
        (BodyPolicy.stop_before("spacer end", columns=("B",)), (11, 12, None, "END")),
    ],
)
def test_pattern_shares_body_policies_with_regular_queries(
    tmp_path: Path, policy: BodyPolicy, expected_ids: tuple[int | str | None, ...]
) -> None:
    path = tmp_path / "pattern-body.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(("name", None, None))
    sheet.append(("R1", None, 11))
    sheet.append((None, None, 12))
    sheet.append((None, "not part of the body", None))
    sheet.append((None, None, "END"))
    sheet.append((None, "spacer end", None))
    workbook.save(path)
    query = TableQuery(column_pattern=("name", SkipBlank(), Capture("row id")), body=policy)

    with ExcelReader.open(path) as reader:
        table = reader.extract(reader.query_tables(query).require_one())

    assert tuple(record["row id"] for record in table.records()) == expected_ids


def test_pattern_keeps_native_table_body_and_its_totals_boundary(tmp_path: Path) -> None:
    path = tmp_path / "pattern-native.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append((None, "id", "amount"))
    sheet.append(("row-1", 1, 10))
    sheet.append(("total", None, 10))
    sheet.add_table(Table(displayName="Orders", ref="B1:C3", totalsRowCount=1))
    workbook.save(path)
    query = TableQuery(
        column_pattern=(Capture("label"), "id", "amount"),
        body=BodyPolicy.stop_before("missing marker"),
    )

    with ExcelReader.open(path) as reader:
        match = reader.query_tables(query).require_one()
        table = reader.extract(match)

    assert match.source is MatchSource.NATIVE_TABLE
    assert match.range == "A1:C3"
    assert table.records() == ({"label": "row-1", "id": 1, "amount": 10},)


def test_pattern_rejections_count_toward_candidate_limit(tmp_path: Path) -> None:
    path = tmp_path / "pattern-limit.xlsx"
    workbook = Workbook()
    workbook.active.append(("name", "occupied", "name", "occupied", "name"))
    workbook.save(path)
    query = TableQuery(column_pattern=("name", Capture("id")))

    with ExcelReader.open(path, max_candidates=2) as reader:
        report = reader.explain(query)
        with pytest.raises(ExcelDataReaderError) as error:
            report.result.require_one()

    assert not report.scans[0].completed
    assert error.value.diagnostics[0].code is DiagnosticCode.SCAN_LIMIT_EXCEEDED
    assert error.value.diagnostics[0].address == "E1:F1"


def test_pattern_trailing_blank_capture_does_not_expand_apparent_bounds(tmp_path: Path) -> None:
    path = tmp_path / "pattern-trailing-blank.xlsx"
    workbook = Workbook()
    workbook.active.append(("name",))
    workbook.active.append(("row",))
    workbook.save(path)
    query = TableQuery(column_pattern=("name", SkipBlank(), Capture("id")))

    with ExcelReader.open(path, max_scan_cells=6) as reader:
        for _ in range(2):
            match = reader.query_tables(query).require_one()
            assert match.range == "A1:C2"
            assert reader.extract(match).records() == ({"name": "row", "id": None},)
        assert reader.inventory().sheets[0].apparent_bounds == Rectangle(1, 1, 2, 1)
        outside_grid = reader.explain(TableQuery(column_pattern=(Capture("id"), "name")))
        assert outside_grid.candidates[0].reasons == (CandidateReason.COLUMN_PATTERN_MISMATCH,)
        assert outside_grid.candidates[0].pattern_mismatch is None


def test_pattern_diagnostics_include_body_rejection_for_matching_sibling(tmp_path: Path) -> None:
    path = tmp_path / "pattern-body-rejection.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["A3"] = "name"
    sheet["B3"] = "occupied"
    sheet["D3"] = "name"
    workbook.save(path)
    query = TableQuery(column_pattern=("name", Capture("id")), body=BodyPolicy.through_row(2))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    assert not report.result.matches
    assert report.candidates[0].pattern_mismatch == Coordinate(3, 2)
    assert report.candidates[0].reasons == (
        CandidateReason.EXPLICIT_BOTTOM_BEFORE_HEADER,
        CandidateReason.COLUMN_PATTERN_MISMATCH,
    )


@pytest.fixture
def messy_workbook_path(tmp_path: Path) -> Path:
    """Build a compact corpus of awkward but common workbook layouts."""

    path = tmp_path / "messy-workbooks.xlsx"
    workbook = Workbook()

    aliases = workbook.active
    aliases.title = "Aliases"
    aliases.append(["Client No", None, "Gross Value", None, None, "Invoice Dt"])
    aliases.append(["C-001", None, 12.5, None, None, "2026-08-01"])
    aliases.append(["C-002", None, 20.0, None, None, "2026-08-02"])

    repeated = workbook.create_sheet("Repeated")
    repeated["B3"] = "ID"
    repeated["E3"] = "Amount"
    repeated["B4"] = "UP-1"
    repeated["E4"] = 10
    repeated["B5"] = "UP-2"
    repeated["E5"] = 20
    repeated["B12"] = "ID"
    repeated["E12"] = "Amount"
    repeated["B13"] = "DOWN-1"
    repeated["E13"] = 30

    tied = workbook.create_sheet("Tied")
    tied.append([])
    tied.append(["ID", "Amount"])
    tied.append(["UP", 1])
    tied["A7"] = "ID"
    tied["B7"] = "Amount"
    tied["A8"] = "DOWN"
    tied["B8"] = 2

    boundaries = workbook.create_sheet("Boundaries")
    boundaries["B2"] = "ID"
    boundaries["E2"] = "Amount"
    boundaries["B3"] = "A"
    boundaries["E3"] = 1
    boundaries["B4"] = "B"
    boundaries["E4"] = 2
    boundaries["B7"] = "C"
    boundaries["E7"] = 3
    boundaries["G12"] = "unrelated footer"

    native = workbook.create_sheet("Native")
    native.append(["ID", "Amount", "Notes"])
    native.append(["N-1", 5, "authored"])
    native.append(["N-2", 8, None])
    native.add_table(Table(displayName="NativeOrders", ref="A1:C3"))

    huge = workbook.create_sheet("Huge")
    huge["A1"] = "ID"
    huge["B1"] = "Amount"
    huge["A2"] = "H-1"
    huge["B2"] = 99
    huge["Z100"] = "inflates the apparent worksheet dimension"

    workbook.save(path)
    workbook.close()
    return path


def test_aliases_and_optional_headers_create_a_stable_logical_projection(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(
        required_headers=("customer id", "amount"),
        optional_headers=("invoice date", "owner"),
        aliases={
            "customer id": ("client no", "account number"),
            "amount": ("gross value",),
            "invoice date": ("invoice dt",),
        },
        sheet="Aliases",
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()
        table = reader.extract(match)

    assert [column.requested_header for column in match.columns] == [
        "customer id",
        "amount",
        "invoice date",
    ]
    assert [column.source_column for column in match.columns] == [1, 3, 6]
    assert table.values[0] == ("C-001", 12.5, "2026-08-01")


def test_find_tables_accepts_a_table_query(messy_workbook_path: Path) -> None:
    query = TableQuery(
        required_headers=("customer id", "amount"),
        aliases={"customer id": "client no", "amount": "gross value"},
        sheet="Aliases",
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.find_tables(query).require_one()

    assert match.range == "A1:C3"


def test_repeated_headers_remain_ambiguous_without_a_location_hint(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(("id", "amount"), sheet="Repeated")

    with ExcelReader.open(messy_workbook_path) as reader:
        matches = reader.query_tables(query)

    assert [match.header_row for match in matches.matches] == [3, 12]
    with pytest.raises(ExcelDataReaderError) as captured:
        matches.require_one()
    assert captured.value.diagnostics[0].code is DiagnosticCode.AMBIGUOUS_TABLE


def test_near_selects_the_closest_repeated_table(messy_workbook_path: Path) -> None:
    query = TableQuery(("id", "amount"), sheet="Repeated", near="A12")

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.header_row == 12
    assert match.range == "B12:E13"


def test_near_keeps_equal_distance_matches_ambiguous(messy_workbook_path: Path) -> None:
    query = TableQuery(("id", "amount"), sheet="Tied", near="A5")

    with ExcelReader.open(messy_workbook_path) as reader:
        matches = reader.query_tables(query)

    assert [match.header_row for match in matches.matches] == [2, 7]
    with pytest.raises(ExcelDataReaderError) as captured:
        matches.require_one()
    assert captured.value.diagnostics[0].code is DiagnosticCode.AMBIGUOUS_TABLE


def test_within_limits_discovery_and_body_inference(messy_workbook_path: Path) -> None:
    query = TableQuery(("id", "amount"), sheet="Repeated", within="A1:F8")

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.header_row == 3
    assert match.data_end_row == 5


def test_blank_row_policy_stops_before_later_islands(messy_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Boundaries",
        body=BodyPolicy.until_blank_rows(2),
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.data_end_row == 4
    assert match.range == "B2:E4"


def test_larger_blank_tolerance_can_bridge_a_gap(messy_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Boundaries",
        body=BodyPolicy.until_blank_rows(3),
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.data_end_row == 7


def test_last_populated_policy_ignores_unrelated_columns(messy_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Boundaries",
        body=BodyPolicy.last_populated(),
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.data_end_row == 7


def test_explicit_body_policy_preserves_requested_blank_rows(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Boundaries",
        body=BodyPolicy.through_row(8),
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()
        table = reader.extract(match)

    assert match.data_end_row == 8
    assert len(table.rows) == 6
    assert table.rows[-1].values == (None, None)


def test_native_table_keeps_authored_boundary_and_optional_columns(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(
        ("id", "amount"),
        optional_headers=("notes",),
        sheet="Native",
        body=BodyPolicy.through_row(1),
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.source is MatchSource.NATIVE_TABLE
    assert match.range == "A1:C3"
    assert match.data_end_row == 3
    assert [column.requested_header for column in match.columns] == [
        "id",
        "amount",
        "notes",
    ]


def test_within_requires_a_native_table_to_be_fully_contained(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(("id", "amount"), sheet="Native", within="A1:B5")

    with ExcelReader.open(messy_workbook_path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.source is MatchSource.HEADER
    assert match.range == "A1:B3"


def test_within_can_make_a_large_apparent_sheet_safe_to_scan(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(("id", "amount"), sheet="Huge", within="A1:B5")

    with ExcelReader.open(messy_workbook_path, max_scan_cells=10) as reader:
        match = reader.query_tables(query).require_one()

    assert match.range == "A1:B2"


@pytest.mark.parametrize(
    "query",
    [
        TableQuery((), sheet="Aliases"),
        TableQuery(("id",), aliases={"missing": ("identifier",)}, sheet="Aliases"),
        TableQuery(
            ("id", "amount"),
            aliases={"id": ("value",), "amount": ("value",)},
            sheet="Aliases",
        ),
    ],
)
def test_invalid_query_schemas_are_rejected(
    messy_workbook_path: Path,
    query: TableQuery,
) -> None:
    with (
        ExcelReader.open(messy_workbook_path) as reader,
        pytest.raises(ExcelDataReaderError) as captured,
    ):
        reader.query_tables(query)

    assert captured.value.diagnostics[0].code is DiagnosticCode.INVALID_HEADER_QUERY


def test_query_rejects_invalid_location_and_conflicting_legacy_options(
    messy_workbook_path: Path,
) -> None:
    with ExcelReader.open(messy_workbook_path) as reader:
        with pytest.raises(ExcelDataReaderError) as invalid_near:
            reader.query_tables(TableQuery(("id",), near="A1:B2"))
        with pytest.raises(ExcelDataReaderError) as conflicting:
            reader.find_tables(TableQuery(("id",)), sheet="Aliases")

    assert invalid_near.value.diagnostics[0].code is DiagnosticCode.INVALID_RANGE
    assert conflicting.value.diagnostics[0].code is DiagnosticCode.INVALID_HEADER_QUERY


def test_explicit_bottom_must_lie_inside_within(messy_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Boundaries",
        within="A1:F7",
        body=BodyPolicy.through_row(8),
    )

    with (
        ExcelReader.open(messy_workbook_path) as reader,
        pytest.raises(ExcelDataReaderError) as captured,
    ):
        reader.query_tables(query)

    assert captured.value.diagnostics[0].code is DiagnosticCode.INVALID_HEADER_QUERY


def test_explain_reports_scan_evidence_and_selected_candidate(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(
        ("customer id", "amount"),
        optional_headers=("invoice date",),
        aliases={
            "customer id": ("client no",),
            "amount": ("gross value",),
            "invoice date": ("invoice dt",),
        },
        sheet="Aliases",
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        report = reader.explain(query)

    assert report.scans[0].bounds is not None
    assert report.scans[0].bounds.a1 == "A1:F3"
    assert report.scans[0].cells_considered == 18
    assert report.candidates[0].selected is True
    assert [item.requested_header for item in report.candidates[0].evidence] == [
        "customer id",
        "amount",
        "invoice date",
    ]


def test_explain_marks_farther_candidates_after_near_disambiguation(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(("id", "amount"), sheet="Repeated", near="A12")

    with ExcelReader.open(messy_workbook_path) as reader:
        report = reader.explain(query)

    candidates = {candidate.header_row: candidate for candidate in report.candidates}
    assert candidates[3].selected is False
    assert candidates[3].reasons == (CandidateReason.FARTHER_FROM_NEAR,)
    assert candidates[12].selected is True
    assert candidates[12].distance_from_near == 1


def test_explain_records_native_table_rejected_by_within(
    messy_workbook_path: Path,
) -> None:
    query = TableQuery(("id", "amount"), sheet="Native", within="A1:B5")

    with ExcelReader.open(messy_workbook_path) as reader:
        report = reader.explain(query)

    native = next(
        candidate for candidate in report.candidates if candidate.source is MatchSource.NATIVE_TABLE
    )
    inferred = next(
        candidate for candidate in report.candidates if candidate.source is MatchSource.HEADER
    )
    assert native.reasons == (CandidateReason.OUTSIDE_WITHIN,)
    assert inferred.selected is True


def test_explain_reports_partial_headers_and_scan_limit(messy_workbook_path: Path) -> None:
    missing_query = TableQuery(("id", "missing"), sheet="Repeated")
    limited_query = TableQuery(("id", "amount"), sheet="Huge")

    with ExcelReader.open(messy_workbook_path) as reader:
        missing = reader.explain(missing_query)
    with ExcelReader.open(messy_workbook_path, max_scan_cells=10) as reader:
        limited = reader.explain(limited_query)

    assert all(
        candidate.reasons == (CandidateReason.MISSING_REQUIRED_HEADERS,)
        for candidate in missing.candidates
    )
    scan = limited.scans[0]
    assert scan.completed is False
    assert scan.bounds is not None
    assert scan.bounds.a1 == "A1:Z100"
    assert scan.cells_considered == 2_600
    assert scan.diagnostics[0].code is DiagnosticCode.SCAN_LIMIT_EXCEEDED


@pytest.fixture
def marker_workbook_path(tmp_path: Path) -> Path:
    path = tmp_path / "marker-boundaries.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Markers"
    sheet["B2"] = "ID"
    sheet["D2"] = "Amount"
    sheet["B3"] = "X-1"
    sheet["D3"] = 4
    sheet["B5"] = "X-2"
    sheet["D5"] = 7.5
    sheet["G7"] = "\uff25\uff2e\uff24_of\u00a0table"
    sheet["H8"] = "begin END of table"
    sheet["D9"] = 900
    book.save(path)
    book.close()
    return path


def test_stop_before_trims_separator_and_preserves_internal_blank(
    marker_workbook_path: Path,
) -> None:
    query = TableQuery(
        ("amount", "id"), sheet="Markers", body=BodyPolicy.stop_before("end-of-table")
    )

    with ExcelReader.open(marker_workbook_path) as reader:
        report = reader.explain(query)
        match = report.result.require_one()
        table = reader.extract(match)

    assert match.range == "B2:D5"
    assert match.data_end_row == 5
    assert table.values == ((4, "X-1"), (None, None), (7.5, "X-2"))
    assert table.rows[2].cells[0].address == "D5"
    assert match.stop_marker == StopMarkerEvidence(
        Coordinate(7, 7), "\uff25\uff2e\uff24_of\u00a0table"
    )
    assert report.candidates[0].stop_marker == match.stop_marker
    assert report.candidates[0].selected


def test_stop_at_external_column_preserves_projection(marker_workbook_path: Path) -> None:
    query = TableQuery(("id", "amount"), sheet="Markers", body=BodyPolicy.stop_at("end of table"))

    with ExcelReader.open(marker_workbook_path) as reader:
        match = reader.query_tables(query).require_one()
        table = reader.extract(match)

    assert match.range == "B2:D7"
    assert [row.source_row for row in table.rows] == [3, 4, 5, 6, 7]
    assert table.records()[-1] == {"ID": None, "Amount": None}
    assert [cell.address for cell in table.rows[-1].cells] == ["B7", "D7"]


def test_marker_column_filter_ignores_other_matching_columns(tmp_path: Path) -> None:
    path = tmp_path / "column-filter.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount"])
    sheet.append(["X-1", 4, "END"])
    sheet.append(["X-2", 5])
    sheet.append([None, None, None, "END"])
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end", columns=("d",)))

    with ExcelReader.open(path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.stop_marker == StopMarkerEvidence(Coordinate(4, 4), "END")


def test_stop_before_supports_an_empty_body(marker_workbook_path: Path) -> None:
    query = TableQuery(("id", "amount"), sheet="Markers", body=BodyPolicy.stop_before("X-1"))

    with ExcelReader.open(marker_workbook_path) as reader:
        match = reader.query_tables(query).require_one()
        table = reader.extract(match)

    assert match.range == "B2:D2"
    assert match.data_end_row == 2
    assert table.rows == ()


def test_marker_below_within_is_reported_missing(marker_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Markers",
        within="B2:G6",
        body=BodyPolicy.stop_at("end of table"),
    )

    with ExcelReader.open(marker_workbook_path) as reader:
        report = reader.explain(query)

    assert report.result.matches == ()
    assert report.candidates[0].reasons == (CandidateReason.MISSING_STOP_MARKER,)
    diagnostic = report.result.diagnostics[0]
    assert diagnostic.code is DiagnosticCode.STOP_MARKER_NOT_FOUND
    assert diagnostic.sheet == "Markers"
    assert diagnostic.address == "B2"
    assert "B3:G6" in diagnostic.message


def test_duplicate_markers_report_every_matching_coordinate(tmp_path: Path) -> None:
    path = tmp_path / "duplicate-markers.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount"])
    sheet.append(["X-1", 4, "END", "End"])
    sheet.append([None, None, None, "end"])
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_before("end", columns=("D", "C")))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    assert report.result.matches == ()
    assert report.candidates[0].reasons == (CandidateReason.AMBIGUOUS_STOP_MARKER,)
    diagnostic = report.result.diagnostics[0]
    assert diagnostic.code is DiagnosticCode.AMBIGUOUS_STOP_MARKER
    assert diagnostic.sheet == "Sheet"
    assert diagnostic.address == "C2"
    assert all(address in diagnostic.message for address in ("C2", "D2", "D3"))


@pytest.mark.parametrize(("columns", "expected_cells"), [(None, 65), (("A", "E"), 62)])
def test_marker_rejections_respect_candidate_limit(
    messy_workbook_path: Path,
    columns: tuple[str, ...] | None,
    expected_cells: int,
) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Repeated",
        body=BodyPolicy.stop_at("missing", columns=columns),
    )

    with ExcelReader.open(messy_workbook_path, max_candidates=1) as reader:
        report = reader.explain(query)

    assert report.result.matches == ()
    assert [diagnostic.code for diagnostic in report.result.diagnostics[:2]] == [
        DiagnosticCode.STOP_MARKER_NOT_FOUND,
        DiagnosticCode.SCAN_LIMIT_EXCEEDED,
    ]
    scan = report.scans[0]
    assert scan.completed is False
    assert scan.bounds is not None
    assert scan.bounds.a1 == "A1:E13"
    assert scan.cells_considered == expected_cells


def test_headers_with_the_same_ambiguous_markers_share_a_diagnostic(tmp_path: Path) -> None:
    path = tmp_path / "shared-ambiguous-markers.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount"])
    sheet.append(["ID", "Amount"])
    sheet.append([None, None, "end"])
    sheet.append(["ID", "Amount"])
    sheet.append([None, None, None, "end"])
    sheet.append([None, None, "end"])
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end"))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    assert report.result.matches == ()
    assert [candidate.reasons for candidate in report.candidates] == [
        (CandidateReason.AMBIGUOUS_STOP_MARKER,),
        (CandidateReason.AMBIGUOUS_STOP_MARKER,),
        (CandidateReason.AMBIGUOUS_STOP_MARKER,),
    ]
    first, second, third = report.result.diagnostics[:3]
    assert first is second
    assert all(address in first.message for address in ("C3", "D5", "C6"))
    assert "C3" not in third.message
    assert all(address in third.message for address in ("D5", "C6"))


def test_wide_ambiguous_marker_diagnostic_can_be_cancelled(tmp_path: Path) -> None:
    path = tmp_path / "wide-marker-row.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount"])
    sheet.append(["end"] * 1_024)
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end"))
    checkpoints = 0

    def cancel_during_discovery() -> bool:
        nonlocal checkpoints
        checkpoints += 1
        # Opening is excluded and row traversal alone checks fewer than seven times.
        return checkpoints >= 7

    budget = AnalysisControl(is_cancelled=cancel_during_discovery).start()
    with ExcelReader.open(path, checkpoint=budget.checkpoint) as reader:
        checkpoints = 0
        with pytest.raises(ExcelDataReaderError) as caught:
            reader.query_tables(query)

    assert caught.value.diagnostics[0].code is DiagnosticCode.ANALYSIS_CANCELLED


def test_marker_in_header_is_ignored(tmp_path: Path) -> None:
    path = tmp_path / "marker-in-header.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["END", "Amount"])
    sheet.append(["X-1", 4])
    sheet.append([None, None, "END"])
    book.save(path)
    book.close()
    query = TableQuery(("end", "amount"), body=BodyPolicy.stop_at("end"))

    with ExcelReader.open(path) as reader:
        match = reader.query_tables(query).require_one()

    assert match.stop_marker == StopMarkerEvidence(Coordinate(3, 3), "END")


def test_formula_result_does_not_stop_table(tmp_path: Path) -> None:
    path = tmp_path / "formula-marker.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount"])
    sheet.append(["X-1", 4, '="END"'])
    sheet.append(["X-2", 6, "END"])
    workbook_bytes = BytesIO()
    book.save(workbook_bytes)
    book.close()
    worksheet_xml = "xl/worksheets/sheet1.xml"
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(workbook_bytes) as source, ZipFile(path, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == worksheet_xml:
                root = ElementTree.fromstring(data)
                formula_cell = root.find(".//x:c[@r='C2']", ns)
                assert formula_cell is not None
                formula_cell.set("t", "str")
                cached_value = formula_cell.find("x:v", ns)
                assert cached_value is not None
                cached_value.text = "END"
                data = ElementTree.tostring(root)
            target.writestr(name, data)
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end"))

    with ExcelReader.open(path, value_mode="cached") as reader:
        assert reader.read_range("Sheet", "C2:C2", header=None).values == (("END",),)
        match = reader.query_tables(query).require_one()

    assert match.stop_marker == StopMarkerEvidence(Coordinate(3, 3), "END")


def test_marker_column_outside_within_is_invalid(marker_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Markers",
        within="B2:F8",
        body=BodyPolicy.stop_at("end of table", columns=("G",)),
    )

    with (
        ExcelReader.open(marker_workbook_path) as reader,
        pytest.raises(ExcelDataReaderError) as caught,
    ):
        reader.query_tables(query)

    diagnostic = caught.value.diagnostics[0]
    assert diagnostic.code is DiagnosticCode.INVALID_HEADER_QUERY
    assert diagnostic.sheet == "Markers"
    assert diagnostic.address == "B2:F8"


def test_native_table_bypasses_marker_lookup(messy_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"), sheet="Native", body=BodyPolicy.stop_before("missing marker")
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        report = reader.explain(query)

    match = report.result.require_one()
    assert match.source is MatchSource.NATIVE_TABLE
    assert match.data_end_row == 3
    assert match.stop_marker is None
    assert report.result.diagnostics == ()
    assert report.candidates[-1].reasons == (CandidateReason.SHADOWED_BY_NATIVE_TABLE,)


@pytest.mark.parametrize(
    ("stop_policy", "expected_ranges", "expected_values"),
    [
        (BodyPolicy.stop_before, ("B2:D5", "C2:F5"), ((4, "X-1"), (None, None), (7, "X-2"))),
        (
            BodyPolicy.stop_at,
            ("B2:D7", "C2:F7"),
            ((4, "X-1"), (None, None), (7, "X-2"), (None, None), (None, "End of table")),
        ),
    ],
)
def test_header_marker_follows_required_field_across_sheets(
    tmp_path: Path, stop_policy, expected_ranges, expected_values
) -> None:
    path = tmp_path / "moving-marker.xlsx"
    book = Workbook()
    book.active.title = "Compact"
    book.create_sheet("Wide")
    for sheet, marker_column, value_column, header in (
        (book["Compact"], 2, 4, "Order ID"),
        (book["Wide"], 6, 3, "Client No"),
    ):
        sheet.cell(2, marker_column, header)
        sheet.cell(2, value_column, "Amount")
        sheet.cell(3, marker_column, "X-1")
        sheet.cell(3, value_column, 4)
        sheet.cell(3, 8, "End of table")
        sheet.cell(5, marker_column, "X-2")
        sheet.cell(5, value_column, 7)
        sheet.cell(7, marker_column, "End of table")
        sheet.cell(8, value_column, 99)
    book.save(path)
    book.close()
    query = TableQuery(
        ("amount", "order id"),
        aliases={"order id": ("client no",)},
        body=stop_policy("end-of-table", header=" CLIENT_NO "),
    )

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)
        tables = tuple(reader.extract(match) for match in report.result.matches)

    assert tuple(match.range for match in report.result.matches) == expected_ranges
    assert tuple(table.values for table in tables) == (expected_values,) * 2
    expected_markers = (
        StopMarkerEvidence(Coordinate(7, 2), "End of table"),
        StopMarkerEvidence(Coordinate(7, 6), "End of table"),
    )
    assert tuple(match.stop_marker for match in report.result.matches) == expected_markers
    assert tuple(candidate.stop_marker for candidate in report.candidates) == expected_markers


@pytest.mark.parametrize("first_value", [None, "END"])
def test_duplicate_marker_headers_resolve_each_projection(
    tmp_path: Path, first_value: str | None
) -> None:
    path = tmp_path / "duplicate-marker-headers.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", None, "Amount", None, "ID"])
    sheet.append(["X-1", None, 4, None, "X-2"])
    sheet["A3"] = first_value
    sheet["E4"] = "end"
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end", header="ID"))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    candidate = report.candidates[0]
    later_marker = StopMarkerEvidence(Coordinate(4, 5), "end")
    if first_value is None:
        match = report.result.require_one()
        assert [column.source_column for column in match.columns] == [5, 3]
        assert candidate.produced_matches == 1
        assert match.stop_marker == candidate.stop_marker == later_marker
        assert candidate.reasons == (CandidateReason.MISSING_STOP_MARKER,)
        diagnostic = report.result.diagnostics[1]
        assert diagnostic.code is DiagnosticCode.STOP_MARKER_NOT_FOUND
        assert "A2:A4" in diagnostic.message
    else:
        assert [match.stop_marker for match in report.result.matches] == [
            StopMarkerEvidence(Coordinate(3, 1), "END"),
            later_marker,
        ]
        assert candidate.produced_matches == 2
        assert candidate.stop_marker is None
        with pytest.raises(ExcelDataReaderError) as caught:
            report.result.require_one()
        assert caught.value.diagnostics[0].code is DiagnosticCode.AMBIGUOUS_TABLE


def test_projections_sharing_header_marker_retain_candidate_evidence(tmp_path: Path) -> None:
    path = tmp_path / "shared-header-marker.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["Amount", "ID", "Amount"])
    sheet.append(["END", "X-1", 4])
    sheet.append([None, "END", None])
    book.save(path)
    book.close()
    query = TableQuery(("amount", "id"), body=BodyPolicy.stop_at("end", header="id"))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    marker = StopMarkerEvidence(Coordinate(3, 2), "END")
    assert [match.stop_marker for match in report.result.matches] == [marker, marker]
    assert report.candidates[0].stop_marker == marker


@pytest.mark.parametrize("native_farther_table", [False, True])
def test_explain_reports_proximity_and_sibling_marker_reasons(
    tmp_path: Path, native_farther_table: bool
) -> None:
    path = tmp_path / "near-header-markers.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount", "ID"])
    sheet["A2"] = "END"
    sheet["A3"] = "END"
    sheet["C4"] = "END"
    sheet["D10"] = "ID"
    sheet["E10"] = "Amount"
    sheet["D11"] = "END"
    if native_farther_table:
        sheet.add_table(Table(displayName="FartherOrders", ref="B1:C4"))
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), near="D10", body=BodyPolicy.stop_at("end", header="id"))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    match = report.result.require_one()
    assert match.range == "D10:E11"
    candidate = next(
        candidate
        for candidate in report.candidates
        if candidate.source is MatchSource.HEADER and candidate.header_row == 1
    )
    assert candidate.selected is False
    assert candidate.produced_matches == 1
    expected_reasons = (CandidateReason.AMBIGUOUS_STOP_MARKER,)
    if not native_farther_table:
        expected_reasons += (CandidateReason.FARTHER_FROM_NEAR,)
    assert candidate.reasons == expected_reasons


@pytest.mark.parametrize("native_nearer_table", [False, True])
def test_explain_uses_nearest_eligible_marker_projection_distance(
    tmp_path: Path, native_nearer_table: bool
) -> None:
    path = tmp_path / "marker-projection-distance.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "ID"
    sheet["B1"] = "Amount"
    sheet["E1"] = "ID"
    sheet["E2"] = "END"
    sheet["C5"] = "ID"
    sheet["D5"] = "Amount"
    sheet["E7"] = "Amount"
    sheet["F7"] = "ID"
    sheet["A8"] = "END"
    sheet["F8"] = "END"
    if native_nearer_table:
        sheet.add_table(Table(displayName="NearerOrders", ref="E7:F8"))
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), near="E8", body=BodyPolicy.stop_at("end", header="ID"))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    match = report.result.require_one()
    assert match.range == "E7:F8"
    assert match.source is (MatchSource.NATIVE_TABLE if native_nearer_table else MatchSource.HEADER)
    selected = next(candidate for candidate in report.candidates if candidate.selected)
    assert selected.distance_from_near == 0
    candidates = {candidate.header_row: candidate for candidate in report.candidates}
    farther = candidates[1]
    assert farther.bounds is not None
    assert farther.bounds.a1 == "A1:E8"
    assert farther.produced_matches == 2
    assert farther.reasons == (CandidateReason.FARTHER_FROM_NEAR,)
    assert farther.distance_from_near == 3  # Distance to A1:B8, the nearer projection.
    assert candidates[5].reasons == (CandidateReason.MISSING_STOP_MARKER,)
    assert candidates[5].distance_from_near == 4  # Distance to the evidence bounds C5:D5.


def test_ambiguous_header_markers_report_separate_column_addresses(tmp_path: Path) -> None:
    path = tmp_path / "ambiguous-header-markers.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Amount", "ID"])
    sheet.append(["end", 4, "end"])
    sheet["C3"] = "end"
    sheet["A4"] = "end"
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end", header="id"))

    with ExcelReader.open(path) as reader:
        report = reader.explain(query)

    assert report.result.matches == ()
    assert report.candidates[0].reasons == (CandidateReason.AMBIGUOUS_STOP_MARKER,)
    first, second = [
        diagnostic
        for diagnostic in report.result.diagnostics
        if diagnostic.code is DiagnosticCode.AMBIGUOUS_STOP_MARKER
    ]
    assert first.address == "A2"
    assert "A4" in first.message
    assert second.address == "C2"
    assert "C3" in second.message


def test_header_marker_scan_counts_distinct_columns_on_unscanned_header_rows(
    tmp_path: Path,
) -> None:
    path = tmp_path / "marker-scan-limit.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", None, "ID", "Amount", "Amount", "ID", None])
    sheet["C4"] = "end"
    sheet["F8"] = "end"
    sheet["G8"] = "last cell"
    book.save(path)
    book.close()
    query = TableQuery(("id", "amount"), body=BodyPolicy.stop_at("end", header="id"))

    with ExcelReader.open(path, max_candidates=3) as reader:
        report = reader.explain(query)

    assert [match.stop_marker for match in report.result.matches] == [
        StopMarkerEvidence(Coordinate(4, 3), "end")
    ]
    with pytest.raises(ExcelDataReaderError) as caught:
        report.result.require_one()
    assert caught.value.diagnostics[0].code is DiagnosticCode.SCAN_LIMIT_EXCEEDED
    scan = report.scans[0]
    assert scan.completed is False
    assert scan.bounds is not None
    assert scan.bounds.a1 == "A1:G8"
    # Seven header cells, then seven rows in columns A and C despite two A projections.
    assert scan.cells_considered == 21


@pytest.mark.parametrize("selector", ["unknown", "notes", "comments"])
def test_header_marker_rejects_undeclared_or_optional_field_before_native_discovery(
    messy_workbook_path: Path, selector: str
) -> None:
    query = TableQuery(
        ("id", "amount"),
        optional_headers=("notes",),
        aliases={"notes": ("comments",)},
        sheet="Native",
        within="A1:C3",
        body=BodyPolicy.stop_at("end", header=selector),
    )

    with (
        ExcelReader.open(messy_workbook_path) as reader,
        pytest.raises(ExcelDataReaderError) as caught,
    ):
        reader.query_tables(query)

    diagnostic = caught.value.diagnostics[0]
    assert diagnostic.code is DiagnosticCode.INVALID_HEADER_QUERY
    assert (diagnostic.sheet, diagnostic.address) == ("Native", "A1:C3")


def test_native_table_bypasses_header_marker_lookup(messy_workbook_path: Path) -> None:
    query = TableQuery(
        ("id", "amount"),
        sheet="Native",
        body=BodyPolicy.stop_before("missing marker", header="id"),
    )

    with ExcelReader.open(messy_workbook_path) as reader:
        report = reader.explain(query)

    match = report.result.require_one()
    assert match.source is MatchSource.NATIVE_TABLE
    assert match.range == "A1:C3"
    assert match.stop_marker is None
    assert report.result.diagnostics == ()
    assert report.candidates[-1].reasons == (CandidateReason.SHADOWED_BY_NATIVE_TABLE,)
