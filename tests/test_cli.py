from __future__ import annotations

import json
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_data_reader.cli import main

ROOT = Path(__file__).parents[1]
WORKBOOKS = ROOT / "examples" / "workbooks"


def test_inspect_command_prints_workbook_structure(capsys) -> None:
    exit_code = main(["inspect", str(WORKBOOKS / "native_table.xlsx")])
    captured = capsys.readouterr()

    assert exit_code == 0
    assert "Sheets (1):" in captured.out
    assert "OrdersTable" in captured.out


def test_inspect_command_supports_json(capsys) -> None:
    exit_code = main(["inspect", str(WORKBOOKS / "named_and_headerless.xlsx"), "--json"])
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert [sheet["name"] for sheet in payload["sheets"]] == ["Inventory", "Raw Import"]
    assert payload["named_ranges"][0]["name"] == "InventoryData"


def test_find_command_outputs_an_explainable_json_report(capsys) -> None:
    exit_code = main(
        [
            "find",
            str(WORKBOOKS / "scattered_headers.xlsx"),
            "--headers",
            "account number,amount",
            "--optional",
            "invoice date,owner,purchase order",
            "--alias",
            "account number=customer id|client no",
            "--sheet",
            "Scattered Orders",
            "--within",
            "A4:G20",
            "--near",
            "A4",
            "--json",
        ]
    )
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert payload["scans"][0]["cells_considered"] == 35
    assert payload["candidates"][0]["selected"] is True
    assert len(payload["result"]["matches"]) == 1


def test_find_command_returns_two_when_nothing_matches(capsys) -> None:
    exit_code = main(
        [
            "find",
            str(WORKBOOKS / "scattered_headers.xlsx"),
            "--headers",
            "missing header",
            "--sheet",
            "Scattered Orders",
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 2
    assert "TABLE_NOT_FOUND" in captured.out


def test_find_command_rejects_malformed_aliases(capsys) -> None:
    exit_code = main(
        [
            "find",
            str(WORKBOOKS / "scattered_headers.xlsx"),
            "--headers",
            "customer id",
            "--alias",
            "broken",
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 2
    assert "expected FIELD=ALIAS|ALIAS" in captured.err


def test_find_command_returns_three_for_ambiguity(tmp_path: Path, capsys) -> None:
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

    exit_code = main(["find", str(path), "--headers", "id,amount"])
    captured = capsys.readouterr()

    assert exit_code == 3
    assert "Matches (2):" in captured.out


def test_find_command_supports_legacy_xls(capsys) -> None:
    exit_code = main(
        [
            "find",
            str(WORKBOOKS / "legacy_scattered.xls"),
            "--headers",
            "customer id,invoice date,amount",
            "--sheet",
            "Legacy Orders",
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 0
    assert "Legacy Orders!A4:G8" in captured.out


@pytest.mark.parametrize(
    ("mode", "column_options", "last_row"),
    [("stop-before", ["--stop-columns", "a, d"], 4), ("stop-at", [], 6)],
)
def test_find_command_resolves_marker_body(
    tmp_path: Path, capsys, mode: str, column_options: list[str], last_row: int
) -> None:
    path = tmp_path / "markers.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ID", None, "Amount"])
    sheet.append(["A", None, 1])
    if column_options:
        sheet["B3"] = "End_Table"
    sheet["A4"] = "B"
    sheet["C4"] = 2
    sheet["D6"] = "End_Table"
    sheet["A7"] = "C"
    workbook.save(path)
    workbook.close()

    exit_code = main(
        [
            "find",
            str(path),
            "--headers",
            "amount,id",
            "--body",
            mode,
            "--stop-marker",
            "end-table",
            *column_options,
            "--json",
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 0
    assert not captured.err
    payload = json.loads(captured.out)
    match = payload["result"]["matches"][0]
    assert match["data_end_row"] == last_row
    assert [column["source_column"] for column in match["columns"]] == [3, 1]
    assert match["stop_marker"] == {"coordinate": {"row": 6, "column": 4}, "raw_text": "End_Table"}


def test_find_command_scopes_marker_search_to_the_stop_header(tmp_path: Path, capsys) -> None:
    path = tmp_path / "header-marker.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Amount", "Notes", "Order ID"])
    sheet.append([10, "End", "A"])
    sheet.append([20, None, "End"])
    sheet.append([30, None, "B"])
    workbook.save(path)
    workbook.close()

    exit_code = main(
        [
            "find",
            str(path),
            "--headers",
            "order id,amount",
            "--body",
            "stop-before",
            "--stop-marker",
            "end",
            "--stop-header",
            "order id",
            "--json",
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 0
    assert not captured.err
    payload = json.loads(captured.out)
    body = payload["query"]["body"]
    assert body["marker_header"] == "order id"
    assert body["marker_columns"] is None
    match = payload["result"]["matches"][0]
    assert match["data_end_row"] == 2
    assert match["stop_marker"] == {"coordinate": {"row": 3, "column": 3}, "raw_text": "End"}


@pytest.mark.parametrize("as_json", [False, True])
def test_find_command_returns_two_for_incomplete_marker_discovery(
    tmp_path: Path, capsys, as_json: bool
) -> None:
    path = tmp_path / "marker-candidate-limit.xlsx"
    workbook = Workbook()
    first = workbook.active
    first.title = "First"
    first.append(["ID"])
    first.append(["A"])
    first.append(["End"])
    missing = workbook.create_sheet("Missing Marker")
    for _ in range(99):
        missing.append(["ID"])
    last = workbook.create_sheet("Beyond Limit")
    last.append(["ID"])
    last.append(["B"])
    last.append(["End"])
    workbook.save(path)
    workbook.close()

    args = ["find", str(path), "--headers", "id", "--body", "stop-at", "--stop-marker", "end"]
    if as_json:
        args.append("--json")
    exit_code = main(args)
    captured = capsys.readouterr()

    assert not captured.err
    if as_json:
        result = json.loads(captured.out)["result"]
        assert [match["sheet"] for match in result["matches"]] == ["First"]
        limit = next(d for d in result["diagnostics"] if d["code"] == "SCAN_LIMIT_EXCEEDED")
        assert limit["sheet"] == "Beyond Limit"
    else:
        assert "Matches (1):" in captured.out
        assert "First!A1:A3" in captured.out
        assert "SCAN_LIMIT_EXCEEDED: Beyond Limit!A1" in captured.out
    assert exit_code == 2


@pytest.mark.parametrize(
    ("options", "message"),
    [
        (["--body", "stop-before"], "requires --stop-marker"),
        (["--body", "stop-at", "--stop-marker", "_ -"], "marker must be nonempty"),
        (["--stop-marker", "end"], "--stop-marker requires"),
        (["--body", "last-populated", "--stop-columns", "D"], "--stop-columns requires"),
        (["--stop-header", "id"], "--stop-header requires"),
        (
            [
                "--body",
                "stop-at",
                "--stop-marker",
                "end",
                "--stop-columns",
                "D",
                "--stop-header",
                "id",
            ],
            "--stop-header and --stop-columns are mutually exclusive",
        ),
        (
            ["--body", "stop-at", "--stop-marker", "end", "--bottom-row", "20"],
            "--bottom-row requires --body explicit",
        ),
        (
            ["--body", "stop-before", "--stop-marker", "end", "--blank-rows", "2"],
            "--blank-rows requires --body blank-rows",
        ),
        (
            ["--body", "stop-before", "--stop-marker", "end", "--stop-columns", "D1"],
            "invalid Excel marker column",
        ),
        (
            ["--body", "stop-at", "--stop-marker", "end", "--stop-columns", "A,a"],
            "marker columns must be unique",
        ),
        (
            ["--body", "stop-at", "--stop-marker", "end", "--stop-columns", "A,,D"],
            "invalid Excel marker column",
        ),
    ],
)
def test_find_command_rejects_invalid_marker_options_before_opening(
    tmp_path: Path, capsys, options: list[str], message: str
) -> None:
    exit_code = main(["find", str(tmp_path / "absent.xlsx"), "--headers", "id", *options])

    captured = capsys.readouterr()
    assert exit_code == 2
    assert message in captured.err
    assert not captured.out


def test_find_command_rejects_an_undeclared_stop_header(capsys) -> None:
    exit_code = main(
        [
            "find",
            str(WORKBOOKS / "marker_boundaries.xlsx"),
            "--headers",
            "order id,amount",
            "--body",
            "stop-at",
            "--stop-marker",
            "ORD-102",
            "--stop-header",
            "unknown",
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 2
    assert "INVALID_HEADER_QUERY" in captured.err
    assert not captured.out
