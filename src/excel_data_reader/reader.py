"""OpenPyXL adapter and public workbook reader."""

from __future__ import annotations

from bisect import bisect_right
from collections.abc import Callable, Iterable, Iterator, Sequence
from dataclasses import dataclass, replace
from functools import partial
from itertools import product
from pathlib import Path
from typing import Any, cast

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils import column_index_from_string, range_boundaries
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.worksheet import Worksheet

from excel_data_reader._multilevel import discover_sheet
from excel_data_reader._stop_markers import find_stop_markers, stop_marker_diagnostic
from excel_data_reader.diagnostics import (
    Diagnostic,
    DiagnosticCode,
    ExcelDataReaderError,
    Severity,
)
from excel_data_reader.legacy import load_legacy_workbook
from excel_data_reader.model import (
    AnchorValueMatch,
    AnchorValueMatchSet,
    BodyPolicy,
    BodyPolicyMode,
    CandidateReason,
    Capture,
    CellData,
    ColumnInfo,
    Confidence,
    Coordinate,
    DataRow,
    DiscoveryCandidate,
    DiscoveryReport,
    FormulaValue,
    HeaderEvidence,
    MatchSet,
    MatchSource,
    MatrixBoundarySource,
    MatrixData,
    MatrixHeader,
    MatrixMatch,
    MatrixMatchSet,
    MatrixQuery,
    MatrixValue,
    NamedRangeInfo,
    NativeTableInfo,
    RangeReference,
    Rectangle,
    RowBlockData,
    RowBlockMatch,
    RowBlockMatchSet,
    RowBlockQuery,
    SheetData,
    SheetInfo,
    SheetScan,
    SkipBlank,
    StopMarkerEvidence,
    TableData,
    TableMatch,
    TableQuery,
    ValueMode,
    WorkbookFormat,
    WorkbookInventory,
    _column_index,
)
from excel_data_reader.multilevel import (
    MultiLevelTableData,
    MultiLevelTableMatch,
    MultiLevelTableMatchSet,
    MultiLevelTableQuery,
)
from excel_data_reader.normalization import normalize_header

_OOXML_MAX_ROW = 1_048_576
_OOXML_MAX_COLUMN = 16_384
_XLS_MAX_ROW = 65_536
_XLS_MAX_COLUMN = 256

_MarkerScope = range | tuple[int, ...]


@dataclass(frozen=True)
class _HeaderField:
    requested: str
    normalized: str
    accepted: frozenset[str]
    required: bool


@dataclass(frozen=True)
class _ColumnPattern:
    entries: tuple[_HeaderField | Capture | SkipBlank, ...]
    first_named_offset: int
    last_named_offset: int


@dataclass(frozen=True)
class _HeaderProjection:
    bounds: Rectangle
    columns: tuple[ColumnInfo, ...]
    mismatch: Coordinate | None = None


@dataclass(frozen=True)
class _MatrixSectionField:
    requested: str
    accepted: frozenset[str]


@dataclass(frozen=True)
class _MatrixSectionAnchor:
    field: _MatrixSectionField
    raw: Any
    bounds: Rectangle


@dataclass
class _CandidateDraft:
    sheet: str
    source: MatchSource
    header_row: int | None
    bounds: Rectangle | None
    evidence: tuple[HeaderEvidence, ...]
    produced_matches: int
    reasons: list[CandidateReason]
    name: str | None = None
    stop_marker: StopMarkerEvidence | None = None
    has_match_before_near: bool = False
    match_distance_from_near: int | None = None
    pattern_mismatch: Coordinate | None = None


@dataclass
class _DiscoveryTrace:
    scans: list[SheetScan]
    candidates: list[_CandidateDraft]
    truncated_sheets: set[str]

    @classmethod
    def create(cls) -> _DiscoveryTrace:
        """Return an empty mutable trace collector for one discovery run."""

        return cls([], [], set())


class ExcelReader:
    """Discover and extract data from one workbook.

    Use :meth:`open` and a context manager so both formula and cached-value
    workbook handles are closed deterministically.
    """

    def __init__(
        self,
        path: Path,
        workbook: Any,
        cached_workbook: Any | None,
        *,
        value_mode: ValueMode,
        max_scan_cells: int,
        max_candidates: int,
        checkpoint: Callable[[], None] | None,
        workbook_format: WorkbookFormat,
        diagnostics: tuple[Diagnostic, ...],
    ) -> None:
        """Initialize a reader around already-open adapter workbooks.

        Args:
            path: Filesystem path associated with the workbook handles.
            workbook: Primary adapter workbook exposing formulas or stored values.
            cached_workbook: Optional adapter workbook exposing cached formula values.
            value_mode: Whether cells expose formulas, cached values, or both.
            max_scan_cells: Maximum worksheet cells inspected per discovery scan.
            max_candidates: Maximum discovery candidates retained per query.
            checkpoint: Optional callback invoked during long-running work.
            workbook_format: Source container format used to open the workbook.
            diagnostics: Adapter warnings attached to the reader.
        """

        self.path = path
        self._workbook = workbook
        self._cached_workbook = cached_workbook
        self.value_mode = value_mode
        self.max_scan_cells = max_scan_cells
        self.max_candidates = max_candidates
        self._checkpoint_callback = checkpoint
        self.workbook_format = workbook_format
        self.diagnostics = diagnostics
        self._closed = False

    @classmethod
    def open(
        cls,
        path: str | Path,
        *,
        value_mode: ValueMode | str = ValueMode.FORMULA,
        max_scan_cells: int = 2_000_000,
        max_candidates: int = 100,
        checkpoint: Callable[[], None] | None = None,
    ) -> ExcelReader:
        """Open a workbook for deterministic discovery and extraction.

        Args:
            path: Filesystem path to an OOXML or legacy XLS workbook.
            value_mode: Whether cells expose formulas, cached values, or both.
            max_scan_cells: Maximum worksheet cells inspected per discovery scan.
            max_candidates: Maximum discovery candidates retained per query.
            checkpoint: Optional callback invoked during long-running work to support
                cancellation and deadlines.
        """

        mode = ValueMode(value_mode)
        if max_scan_cells < 1:
            raise ValueError("max_scan_cells must be positive")
        if max_candidates < 1:
            raise ValueError("max_candidates must be positive")

        if checkpoint is not None:
            checkpoint()
        workbook_path = Path(path)
        if workbook_path.suffix.casefold() == ".xls":
            legacy = load_legacy_workbook(workbook_path, checkpoint=checkpoint)
            return cls(
                workbook_path,
                legacy.workbook,
                None,
                value_mode=mode,
                max_scan_cells=max_scan_cells,
                max_candidates=max_candidates,
                checkpoint=checkpoint,
                workbook_format=WorkbookFormat.LEGACY_XLS,
                diagnostics=legacy.diagnostics,
            )
        workbook = load_workbook(
            workbook_path,
            read_only=False,
            data_only=False,
            keep_links=False,
        )
        cached_workbook = None
        try:
            if checkpoint is not None:
                checkpoint()
            if mode in {ValueMode.CACHED, ValueMode.BOTH}:
                cached_workbook = load_workbook(
                    workbook_path,
                    read_only=False,
                    data_only=True,
                    keep_links=False,
                )
                if checkpoint is not None:
                    checkpoint()
        except BaseException:
            workbook.close()
            if cached_workbook is not None:
                cached_workbook.close()
            raise
        return cls(
            workbook_path,
            workbook,
            cached_workbook,
            value_mode=mode,
            max_scan_cells=max_scan_cells,
            max_candidates=max_candidates,
            checkpoint=checkpoint,
            workbook_format=WorkbookFormat.OOXML,
            diagnostics=(),
        )

    def __enter__(self) -> ExcelReader:
        """Return this open reader for context-managed use."""

        self._require_open()
        return self

    def __exit__(self, *_: object) -> None:
        """Close all workbook handles when leaving a context manager.

        Args:
            _: Ignored exception details supplied by the context manager protocol.
        """

        self.close()

    def close(self) -> None:
        """Close formula and cached-value workbook handles idempotently."""

        if self._closed:
            return
        self._workbook.close()
        if self._cached_workbook is not None:
            self._cached_workbook.close()
        self._closed = True

    @property
    def sheet_names(self) -> tuple[str, ...]:
        """Return worksheet names in workbook order."""

        self._require_open()
        return tuple(self._workbook.sheetnames)

    def inventory(self) -> WorkbookInventory:
        """Return workbook-authored structure without extracting table bodies."""

        self._require_open()
        sheets: list[SheetInfo] = []
        native_tables: list[NativeTableInfo] = []
        for sheet in self._workbook.worksheets:
            self._checkpoint()
            tables = tuple(self._table_info(sheet, table) for table in sheet.tables.values())
            native_tables.extend(tables)
            sheets.append(
                SheetInfo(
                    name=sheet.title,
                    state=sheet.sheet_state,
                    apparent_bounds=self._apparent_bounds(sheet),
                    dimension=sheet.calculate_dimension(),
                    table_names=tuple(table.name for table in tables),
                    auto_filter_ref=sheet.auto_filter.ref,
                    merged_ranges=tuple(str(item) for item in sheet.merged_cells.ranges),
                )
            )
        return WorkbookInventory(
            sheets=tuple(sheets),
            native_tables=tuple(native_tables),
            named_ranges=tuple(self._iter_named_range_info()),
        )

    def read_range(
        self,
        sheet: str,
        cell_range: str,
        *,
        header: int | None = 0,
    ) -> TableData:
        """Extract one explicit rectangular A1 range.

        Args:
            sheet: Exact worksheet name containing the range.
            cell_range: Rectangular A1 reference, with or without a sheet prefix.
            header: Zero-based row offset within the range to use as headers, or
                ``None`` to generate column names.
        """

        worksheet = self._sheet(sheet)
        bounds = self._parse_rectangle(cell_range, sheet=sheet)
        match = self._match_from_rectangle(
            worksheet,
            bounds,
            header=header,
            source=MatchSource.EXPLICIT_RANGE,
        )
        return self.extract(match)

    def get_value_from_anchor(
        self,
        anchor_value: str,
        *,
        row_offset: int = 0,
        column_offset: int = 1,
        sheet: str | None = None,
        within: Rectangle | str | None = None,
    ) -> AnchorValueMatch:
        """Return the cell at a signed offset from one normalized text anchor.

        Args:
            anchor_value: Text value used to locate the anchor cell.
            row_offset: Signed row delta; positive values move down.
            column_offset: Signed column delta; positive values move right.
            sheet: Optional exact worksheet name used to limit discovery.
            within: Optional finite A1 rectangle containing the anchor and target.

        Examples:
            Read the cell two columns right and one row above ``"mycell"``::

                match = reader.get_value_from_anchor(
                    "mycell",
                    row_offset=-1,
                    column_offset=2,
                    sheet="Summary",
                    within="A1:M100",
                )
                value = match.value
        """

        return self.find_values_from_anchor(
            anchor_value,
            row_offset=row_offset,
            column_offset=column_offset,
            sheet=sheet,
            within=within,
        ).require_one()

    def find_values_from_anchor(
        self,
        anchor_value: str,
        *,
        row_offset: int = 0,
        column_offset: int = 1,
        sheet: str | None = None,
        within: Rectangle | str | None = None,
    ) -> AnchorValueMatchSet:
        """Find cells at a signed offset from every normalized text anchor.

        Args:
            anchor_value: Text value used to locate anchor cells.
            row_offset: Signed row delta; positive values move down.
            column_offset: Signed column delta; positive values move right.
            sheet: Optional exact worksheet name used to limit discovery.
            within: Optional finite A1 rectangle containing anchors and targets.

        Examples:
            Inspect every occurrence instead of requiring one::

                result = reader.find_values_from_anchor("account total")
                locations = [item.anchor_cell.address for item in result.matches]
        """

        self._require_open()
        if not isinstance(anchor_value, str) or not normalize_header(anchor_value):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_ANCHOR_QUERY,
                    "anchor_value must be a non-empty string",
                    sheet=sheet,
                )
            )
        if any(
            isinstance(offset, bool) or not isinstance(offset, int)
            for offset in (row_offset, column_offset)
        ):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_ANCHOR_QUERY,
                    "row_offset and column_offset must be integers",
                    sheet=sheet,
                )
            )
        if row_offset == 0 and column_offset == 0:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_ANCHOR_QUERY,
                    "row_offset and column_offset may not both be zero",
                    sheet=sheet,
                )
            )
        normalized_anchor = normalize_header(anchor_value)
        query_bounds = self._coerce_query_rectangle(within, sheet=sheet)
        worksheets = (
            (self._sheet(sheet),) if sheet is not None else tuple(self._workbook.worksheets)
        )
        matches: list[AnchorValueMatch] = []
        diagnostics: list[Diagnostic] = []
        anchors_considered = 0
        maximum_row, maximum_column = (
            (_XLS_MAX_ROW, _XLS_MAX_COLUMN)
            if self.workbook_format is WorkbookFormat.LEGACY_XLS
            else (_OOXML_MAX_ROW, _OOXML_MAX_COLUMN)
        )
        for worksheet in worksheets:
            scan_bounds = self._query_scan_bounds(worksheet, query_bounds)
            if scan_bounds is None:
                continue
            try:
                self._enforce_scan_limit(worksheet, bounds=scan_bounds)
            except ExcelDataReaderError as error:
                diagnostics.extend(error.diagnostics)
                continue
            hidden_rows = self._hidden_rows(worksheet)
            hidden_columns = self._hidden_columns(worksheet)
            for row in worksheet.iter_rows(
                min_row=scan_bounds.top,
                max_row=scan_bounds.bottom,
                min_col=scan_bounds.left,
                max_col=scan_bounds.right,
            ):
                self._checkpoint()
                for cell in row:
                    if (
                        not isinstance(cell.value, str)
                        or cell.data_type in {"e", "f"}
                        or normalize_header(cell.value) != normalized_anchor
                    ):
                        continue
                    if anchors_considered >= self.max_candidates:
                        diagnostics.append(
                            Diagnostic(
                                DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                                f"candidate limit of {self.max_candidates} was reached",
                                sheet=worksheet.title,
                                address=cell.coordinate,
                            )
                        )
                        return AnchorValueMatchSet(tuple(matches), tuple(diagnostics))
                    anchors_considered += 1
                    target_row = cell.row + row_offset
                    target_column = cell.column + column_offset
                    if not (
                        1 <= target_row <= maximum_row and 1 <= target_column <= maximum_column
                    ):
                        diagnostics.append(
                            Diagnostic(
                                DiagnosticCode.ANCHOR_TARGET_OUT_OF_BOUNDS,
                                "offset target lies outside the worksheet grid",
                                sheet=worksheet.title,
                                address=cell.coordinate,
                            )
                        )
                        continue
                    target = Coordinate(target_row, target_column)
                    if query_bounds is not None and not query_bounds.contains(target):
                        diagnostics.append(
                            Diagnostic(
                                DiagnosticCode.ANCHOR_TARGET_OUT_OF_BOUNDS,
                                "offset target lies outside the query's within range",
                                sheet=worksheet.title,
                                address=cell.coordinate,
                            )
                        )
                        continue
                    matches.append(
                        AnchorValueMatch(
                            anchor_cell=self._cell_data(
                                worksheet,
                                cell.row,
                                cell.column,
                                hidden_rows=hidden_rows,
                                hidden_columns=hidden_columns,
                            ),
                            value_cell=self._cell_data(
                                worksheet,
                                target.row,
                                target.column,
                                hidden_rows=hidden_rows,
                                hidden_columns=hidden_columns,
                            ),
                            row_offset=row_offset,
                            column_offset=column_offset,
                        )
                    )
        if not matches and not diagnostics:
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.ANCHOR_NOT_FOUND,
                    f"anchor {anchor_value!r} was not found",
                    sheet=sheet,
                )
            )
        return AnchorValueMatchSet(tuple(matches), tuple(diagnostics))

    def find_native_tables(
        self,
        name: str | None = None,
        *,
        sheet: str | None = None,
    ) -> MatchSet:
        """Find native Excel Tables by optional name and worksheet.

        Args:
            name: Optional table name matched case-insensitively.
            sheet: Optional exact worksheet name used to limit the search.
        """

        self._require_open()
        if sheet is not None:
            self._sheet(sheet)
        matches = tuple(
            self._table_match(worksheet, table)
            for worksheet in self._workbook.worksheets
            if sheet is None or worksheet.title == sheet
            for table in worksheet.tables.values()
            if name is None or self._table_name(table).casefold() == name.casefold()
        )
        diagnostics: tuple[Diagnostic, ...] = ()
        if not matches and name is not None:
            diagnostics = (
                Diagnostic(
                    DiagnosticCode.NATIVE_TABLE_NOT_FOUND,
                    f"native Excel Table {name!r} was not found",
                    sheet=sheet,
                ),
            )
        return MatchSet(matches, diagnostics)

    def get_table(self, name: str, *, sheet: str | None = None) -> TableData:
        """Extract exactly one native Excel Table.

        Args:
            name: Table name matched case-insensitively.
            sheet: Optional exact worksheet name used to limit the search.
        """

        return self.extract(self.find_native_tables(name, sheet=sheet).require_one())

    def find_named_ranges(
        self,
        name: str | None = None,
        *,
        sheet: str | None = None,
        header: int | None = 0,
    ) -> MatchSet:
        """Find rectangular destinations of defined names.

        Args:
            name: Optional defined name matched case-insensitively.
            sheet: Optional exact worksheet name used to filter destinations.
            header: Zero-based row offset within each range to use as headers, or
                ``None`` to generate column names.
        """

        self._require_open()
        if sheet is not None:
            self._sheet(sheet)

        matching_infos = [
            item
            for item in self._iter_named_range_info()
            if name is None or item.name.casefold() == name.casefold()
        ]
        matches: list[TableMatch] = []
        diagnostics: list[Diagnostic] = []
        for item in matching_infos:
            self._checkpoint()
            if not item.is_resolvable:
                diagnostics.append(
                    Diagnostic(
                        (
                            DiagnosticCode.DYNAMIC_NAMED_RANGE_UNRESOLVED
                            if item.is_dynamic
                            else DiagnosticCode.NON_RECTANGULAR_NAMED_RANGE
                        ),
                        f"defined name {item.name!r} does not resolve to a rectangular range",
                        sheet=item.scope,
                    )
                )
                continue
            for destination in item.destinations:
                if sheet is not None and destination.sheet != sheet:
                    continue
                worksheet = self._sheet(destination.sheet)
                matches.append(
                    self._match_from_rectangle(
                        worksheet,
                        destination.bounds,
                        header=header,
                        source=MatchSource.NAMED_RANGE,
                        name=item.name,
                    )
                )

        if not matches and name is not None and not matching_infos:
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.NAMED_RANGE_NOT_FOUND,
                    f"defined name {name!r} was not found",
                    sheet=sheet,
                )
            )
        elif not matches and name is not None and not diagnostics:
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.NAMED_RANGE_NOT_FOUND,
                    f"defined name {name!r} has no destination on the requested worksheet",
                    sheet=sheet,
                )
            )
        return MatchSet(tuple(matches), tuple(diagnostics))

    def get_named_range(
        self,
        name: str,
        *,
        sheet: str | None = None,
        header: int | None = 0,
    ) -> TableData:
        """Extract exactly one rectangular defined-name destination.

        Args:
            name: Defined name matched case-insensitively.
            sheet: Optional exact worksheet name used to filter destinations.
            header: Zero-based row offset within the range to use as headers, or
                ``None`` to generate column names.
        """

        match = self.find_named_ranges(name, sheet=sheet, header=header).require_one()
        return self.extract(match)

    def find_tables(
        self,
        headers: Sequence[str] | TableQuery,
        *,
        sheet: str | None = None,
        allow_non_adjacent_columns: bool | None = None,
        max_blank_rows: int | None = None,
    ) -> MatchSet:
        """Find tables from a header list or a structured :class:`TableQuery`.

        The sequence form is the original convenience API. Passing a
        ``TableQuery`` enables aliases, optional headers, scoped searches,
        disambiguation, and explicit body-boundary policies.

        Args:
            headers: Required header names or a complete structured query.
            sheet: Optional exact worksheet name for the sequence convenience API.
            allow_non_adjacent_columns: Whether matched header columns may have gaps
                in the sequence convenience API.
            max_blank_rows: Consecutive blank rows that end an inferred body in the
                sequence convenience API.
        """

        self._require_open()
        if isinstance(headers, TableQuery):
            if (
                sheet is not None
                or allow_non_adjacent_columns is not None
                or max_blank_rows is not None
            ):
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_HEADER_QUERY,
                        "legacy keyword options cannot be combined with a TableQuery",
                    )
                )
            return self.query_tables(headers)

        adjacent = True if allow_non_adjacent_columns is None else allow_non_adjacent_columns
        blank_rows = 2 if max_blank_rows is None else max_blank_rows
        try:
            query = TableQuery(
                required_headers=(headers,) if isinstance(headers, str) else tuple(headers),
                sheet=sheet,
                allow_non_adjacent_columns=adjacent,
                body=BodyPolicy.until_blank_rows(blank_rows),
            )
        except (TypeError, ValueError) as error:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_HEADER_QUERY,
                    str(error),
                )
            ) from error
        return self.query_tables(query)

    def query_tables(self, query: TableQuery) -> MatchSet:
        """Find tables satisfying a reusable structured query.

        Args:
            query: Structured header, scope, and body-boundary requirements.
        """

        return self._query_tables(query)

    def explain(self, query: TableQuery) -> DiscoveryReport:
        """Run a query and report how every interesting candidate was handled.

        Args:
            query: Structured header, scope, and body-boundary requirements.
        """

        trace = _DiscoveryTrace.create()
        result = self._query_tables(query, trace=trace)
        near = self._coerce_query_coordinate(query.near, sheet=query.sheet)
        return self._finalize_discovery_report(query, result, trace, near)

    def find_row_blocks(self, query: RowBlockQuery) -> RowBlockMatchSet:
        """Discover ordered populated row blocks separated by declared blank runs.

        Args:
            query: Explicit shared-header, scan-range, and separator declaration.
        """

        self._require_open()
        worksheet = self._sheet(query.sheet)
        header_bounds = (
            query.header_range
            if isinstance(query.header_range, Rectangle)
            else self._parse_rectangle(query.header_range, sheet=query.sheet)
        )
        scan_bounds = (
            query.scan_range
            if isinstance(query.scan_range, Rectangle)
            else self._parse_rectangle(query.scan_range, sheet=query.sheet)
        )
        if header_bounds.height != 1:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_ROW_BLOCK_QUERY,
                    "header_range must contain exactly one worksheet row",
                    sheet=query.sheet,
                    address=header_bounds.a1,
                )
            )
        if header_bounds.bottom >= scan_bounds.top:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_ROW_BLOCK_QUERY,
                    "header_range must lie entirely above scan_range",
                    sheet=query.sheet,
                    address=scan_bounds.a1,
                )
            )
        if not (
            scan_bounds.left <= header_bounds.left and header_bounds.right <= scan_bounds.right
        ):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_ROW_BLOCK_QUERY,
                    "header_range columns must lie inside scan_range columns",
                    sheet=query.sheet,
                    address=header_bounds.a1,
                )
            )
        requested_column_names: dict[int, str] = {}
        for column_letters, requested_name in query.column_names.items():
            try:
                source_column = column_index_from_string(column_letters)
            except ValueError as error:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_ROW_BLOCK_QUERY,
                        f"column_names key {column_letters!r} is not valid Excel column letters",
                        sheet=query.sheet,
                        address=scan_bounds.a1,
                    )
                ) from error
            if not scan_bounds.left <= source_column <= scan_bounds.right:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_ROW_BLOCK_QUERY,
                        f"column_names column {column_letters!r} must lie inside scan_range",
                        sheet=query.sheet,
                        address=scan_bounds.a1,
                    )
                )
            requested_column_names[source_column] = requested_name
        self._enforce_scan_limit(worksheet, bounds=scan_bounds)

        columns = tuple(
            self._row_block_column(
                worksheet,
                header_bounds,
                source_column,
                position,
                requested_column_names.get(source_column),
            )
            for position, source_column in enumerate(
                range(scan_bounds.left, scan_bounds.right + 1),
                start=1,
            )
        )
        populated_rows: list[int] = []
        started_blocks = 0
        blank_run = 0
        in_block = False
        early_stop_limit = query.max_blocks
        if early_stop_limit is not None:
            early_stop_limit = min(early_stop_limit, self.max_candidates + 1)
        for row in range(scan_bounds.top, scan_bounds.bottom + 1):
            self._checkpoint()
            populated = any(
                worksheet.cell(row, column).value is not None
                for column in range(scan_bounds.left, scan_bounds.right + 1)
            )
            if populated:
                if not in_block:
                    started_blocks = 1
                    in_block = True
                elif blank_run >= query.separator.min_rows:
                    started_blocks += 1
                blank_run = 0
                populated_rows.append(row)
                continue

            if not in_block:
                continue
            blank_run += 1
            if (
                early_stop_limit is not None
                and started_blocks >= early_stop_limit
                and blank_run >= query.separator.min_rows
            ):
                break

        if not populated_rows:
            return RowBlockMatchSet(
                (),
                (
                    Diagnostic(
                        DiagnosticCode.ROW_BLOCK_NOT_FOUND,
                        "scan_range contained no populated row blocks",
                        sheet=query.sheet,
                        address=scan_bounds.a1,
                    ),
                ),
            )

        segments: list[tuple[int, int, Rectangle | None]] = []
        block_start = populated_rows[0]
        previous = populated_rows[0]
        for row in populated_rows[1:]:
            blank_count = row - previous - 1
            if blank_count >= query.separator.min_rows:
                segments.append(
                    (
                        block_start,
                        previous,
                        Rectangle(
                            previous + 1,
                            scan_bounds.left,
                            row - 1,
                            scan_bounds.right,
                        ),
                    )
                )
                block_start = row
            previous = row
        segments.append((block_start, previous, None))

        diagnostics: list[Diagnostic] = []
        if len(segments) > self.max_candidates:
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                    f"row-block candidate limit of {self.max_candidates} was reached",
                    sheet=query.sheet,
                    address=scan_bounds.a1,
                )
            )
        selected_limit = self.max_candidates
        if query.max_blocks is not None:
            selected_limit = min(selected_limit, query.max_blocks)
        selected_segments = segments[:selected_limit]
        edge_warning = None
        if populated_rows[-1] == scan_bounds.bottom:
            edge_warning = Diagnostic(
                DiagnosticCode.ROW_BLOCK_SCAN_BOUNDARY_REACHED,
                "scan_range ended on a populated row; the final row block may be truncated",
                severity=Severity.WARNING,
                sheet=query.sheet,
                address=scan_bounds.a1,
            )
            diagnostics.append(edge_warning)

        matches: list[RowBlockMatch] = []
        for ordinal, (top, bottom, separator_after) in enumerate(
            selected_segments,
            start=1,
        ):
            match_diagnostics = (
                (edge_warning,) if edge_warning is not None and bottom == populated_rows[-1] else ()
            )
            matches.append(
                RowBlockMatch(
                    ordinal=ordinal,
                    sheet=query.sheet,
                    header_range=header_bounds,
                    data_bounds=Rectangle(
                        top,
                        scan_bounds.left,
                        bottom,
                        scan_bounds.right,
                    ),
                    columns=columns,
                    separator_after=separator_after,
                    diagnostics=match_diagnostics,
                )
            )
        return RowBlockMatchSet(tuple(matches), tuple(diagnostics))

    def extract_row_block(self, match: RowBlockMatch) -> RowBlockData:
        """Extract coordinate-preserving rows for one discovered row block.

        Args:
            match: Discovered row block with shared physical column metadata.
        """

        worksheet = self._sheet(match.sheet)
        hidden_rows = self._hidden_rows(worksheet)
        hidden_columns = self._hidden_columns(worksheet)
        rows: list[DataRow] = []
        for row in range(match.data_bounds.top, match.data_bounds.bottom + 1):
            self._checkpoint()
            cells = tuple(
                self._cell_data(
                    worksheet,
                    row,
                    column.source_column,
                    hidden_rows=hidden_rows,
                    hidden_columns=hidden_columns,
                )
                for column in match.columns
            )
            rows.append(DataRow(row, cells))
        return RowBlockData(match, tuple(rows))

    def find_multilevel_tables(self, query: MultiLevelTableQuery) -> MultiLevelTableMatchSet:
        """Find tables with declared header depth and independently resolved body bounds.

        Args:
            query: Required labels or complete paths, header depth, scope, and body policy.
        """

        self._require_open()
        if not isinstance(query, MultiLevelTableQuery):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_MULTILEVEL_QUERY,
                    "expected a MultiLevelTableQuery",
                )
            )
        within = self._coerce_query_rectangle(query.within, sheet=query.sheet)
        near = self._coerce_query_coordinate(query.near, sheet=query.sheet)
        if query.body.marker_header is not None:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_MULTILEVEL_QUERY,
                    "marker headers are unsupported for multilevel table queries",
                    sheet=query.sheet,
                    address=within.a1 if within is not None else None,
                )
            )
        self._compile_marker_columns(
            query.body,
            within=within,
            sheet=query.sheet,
            code=DiagnosticCode.INVALID_MULTILEVEL_QUERY,
        )
        worksheets = (
            (self._sheet(query.sheet),)
            if query.sheet is not None
            else tuple(self._workbook.worksheets)
        )
        matches: list[MultiLevelTableMatch] = []
        diagnostics: list[Diagnostic] = list(self.diagnostics)
        complete = True
        candidate_count = 0
        for worksheet in worksheets:
            self._checkpoint()
            bounds = within or self._apparent_bounds(worksheet)
            if bounds is None:
                continue
            try:
                self._enforce_scan_limit(worksheet, bounds=bounds)
            except ExcelDataReaderError as error:
                diagnostics.extend(error.diagnostics)
                complete = False
                break

            def value_at(row: int, column: int, source_sheet: Worksheet = worksheet) -> Any:
                """Read a stored value without extending worksheet dimensions.

                Args:
                    row: One-based physical row to inspect.
                    column: One-based physical column to inspect.
                    source_sheet: Worksheet bound for this scan iteration.
                """

                return self._read_cell(source_sheet, row, column).value

            result = discover_sheet(
                sheet=worksheet.title,
                scan_bounds=bounds,
                merged_ranges=self._merged_rectangles(worksheet),
                value_at=value_at,
                query=query,
                max_candidates=max(0, self.max_candidates - candidate_count),
                checkpoint=self._checkpoint,
                text_at=partial(self._stop_marker_text_at, worksheet),
            )
            candidate_count += result.candidate_count
            diagnostics.extend(result.diagnostics)
            matches.extend(result.matches)
            if not result.is_complete:
                complete = False
                break
        if near is not None and matches:
            minimum = min(self._distance_to_rectangle(near, match.bounds) for match in matches)
            matches = [
                match
                for match in matches
                if self._distance_to_rectangle(near, match.bounds) == minimum
            ]
        if not matches and complete and not diagnostics:
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.TABLE_NOT_FOUND,
                    "no multilevel table matched",
                    sheet=query.sheet,
                )
            )
        return MultiLevelTableMatchSet(
            tuple(matches), tuple(diagnostics), complete, candidate_count
        )

    def extract_multilevel_table(self, match: MultiLevelTableMatch) -> MultiLevelTableData:
        """Extract typed physical cells beneath one resolved multilevel header band.

        Args:
            match: Complete header paths, selected columns, and independent body bounds.
        """

        worksheet = self._sheet(match.sheet)
        hidden_rows = self._hidden_rows(worksheet)
        hidden_columns = self._hidden_columns(worksheet)
        rows: list[DataRow] = []
        for row in range(match.data_start_row, match.data_end_row + 1):
            self._checkpoint()
            cells = tuple(
                self._cell_data(
                    worksheet,
                    row,
                    column.source_column,
                    hidden_rows=hidden_rows,
                    hidden_columns=hidden_columns,
                )
                for column in match.columns
            )
            rows.append(DataRow(row, cells))
        return MultiLevelTableData(match, tuple(rows))

    def find_matrices(self, query: MatrixQuery) -> MatrixMatchSet:
        """Discover row sections beneath shared hierarchical column headers.

        Args:
            query: Section labels, header levels, scope, and optional layout hints.
        """

        self._require_open()
        fields = self._compile_matrix_query(query)
        within = self._coerce_query_rectangle(query.within, sheet=query.sheet)
        worksheets = (
            (self._sheet(query.sheet),)
            if query.sheet is not None
            else tuple(self._workbook.worksheets)
        )
        matches: list[MatrixMatch] = []
        diagnostics: list[Diagnostic] = []
        located: dict[str, list[_MatrixSectionAnchor]] = {field.requested: [] for field in fields}

        for worksheet in worksheets:
            self._checkpoint()
            scan_bounds = self._query_scan_bounds(worksheet, within)
            if scan_bounds is None:
                continue
            try:
                self._enforce_scan_limit(worksheet, bounds=scan_bounds)
            except ExcelDataReaderError as error:
                diagnostics.extend(error.diagnostics)
                continue

            anchors = self._matrix_section_anchors(worksheet, scan_bounds, fields)
            for anchor in anchors:
                located[anchor.field.requested].append(anchor)
            ordered = sorted(anchors, key=lambda item: (item.bounds.top, item.bounds.left))
            shared_headers: tuple[tuple[int, ...], tuple[MatrixHeader, ...]] | None = None
            for index, anchor in enumerate(ordered):
                self._checkpoint()
                next_row = next(
                    (
                        candidate.bounds.top
                        for candidate in ordered[index + 1 :]
                        if candidate.bounds.top > anchor.bounds.top
                    ),
                    None,
                )
                hard_bottom = scan_bounds.bottom if next_row is None else next_row - 1
                try:
                    if shared_headers is None:
                        shared_headers = self._resolve_matrix_headers(
                            worksheet,
                            anchor,
                            query,
                            scan_bounds,
                        )
                    header_rows, headers = shared_headers
                    identifier_column = self._matrix_identifier_column(
                        worksheet,
                        anchor,
                        headers,
                        query,
                        hard_bottom,
                    )
                    bottom, boundary_source = self._matrix_section_bottom(
                        worksheet,
                        anchor,
                        identifier_column,
                        headers,
                        policy=query.body,
                        hard_bottom=hard_bottom,
                        ended_by_next_section=next_row is not None,
                    )
                except ExcelDataReaderError as error:
                    diagnostics.extend(error.diagnostics)
                    continue

                warnings = self._matrix_row_diagnostics(
                    worksheet,
                    anchor.bounds.top,
                    bottom,
                    identifier_column,
                    headers,
                )
                diagnostics.extend(warnings)
                matches.append(
                    MatrixMatch(
                        section=anchor.field.requested,
                        raw_section=anchor.raw,
                        sheet=worksheet.title,
                        anchor=anchor.bounds,
                        header_level_names=tuple(query.header_level_names),
                        header_rows=header_rows,
                        headers=headers,
                        identifier_column=identifier_column,
                        data_bounds=Rectangle(
                            anchor.bounds.top,
                            identifier_column,
                            bottom,
                            max(header.source_column for header in headers),
                        ),
                        boundary_source=boundary_source,
                        diagnostics=warnings,
                    )
                )

        for field in fields:
            anchors = located[field.requested]
            if not anchors:
                diagnostics.append(
                    Diagnostic(
                        DiagnosticCode.MATRIX_SECTION_NOT_FOUND,
                        f"matrix section {field.requested!r} was not found",
                        sheet=query.sheet,
                    )
                )
            elif len(anchors) > 1:
                locations = ", ".join(anchor.bounds.a1 for anchor in anchors)
                diagnostics.append(
                    Diagnostic(
                        DiagnosticCode.AMBIGUOUS_MATRIX_SECTION,
                        f"matrix section {field.requested!r} matched "
                        f"{len(anchors)} anchors: {locations}",
                        sheet=query.sheet,
                    )
                )
        return MatrixMatchSet(tuple(matches), tuple(diagnostics))

    def extract_matrix(self, match: MatrixMatch) -> MatrixData:
        """Extract coordinate-preserving values for one discovered matrix section.

        Args:
            match: Discovered matrix section and hierarchical value columns.
        """

        worksheet = self._sheet(match.sheet)
        hidden_rows = self._hidden_rows(worksheet)
        hidden_columns = self._hidden_columns(worksheet)
        values: list[MatrixValue] = []
        for row in range(match.data_bounds.top, match.data_bounds.bottom + 1):
            self._checkpoint()
            identifier_cell = self._cell_data(
                worksheet,
                row,
                match.identifier_column,
                hidden_rows=hidden_rows,
                hidden_columns=hidden_columns,
            )
            for header in match.headers:
                cell = self._cell_data(
                    worksheet,
                    row,
                    header.source_column,
                    hidden_rows=hidden_rows,
                    hidden_columns=hidden_columns,
                )
                values.append(
                    MatrixValue(
                        section=match.section,
                        identifier=identifier_cell.value,
                        identifier_cell=identifier_cell,
                        header=header,
                        cell=cell,
                    )
                )
        return MatrixData(match, tuple(values))

    def _query_tables(
        self,
        query: TableQuery,
        *,
        trace: _DiscoveryTrace | None = None,
    ) -> MatchSet:
        """Shared discovery implementation with optional trace collection.

        Args:
            query: Validated structured discovery query.
            trace: Optional mutable collector for explainable discovery evidence.
        """

        self._require_open()
        fields = self._compile_table_query(query)
        pattern = self._compile_column_pattern(query, fields)
        named_fields = (
            fields
            if pattern is None
            else tuple(entry for entry in pattern.entries if isinstance(entry, _HeaderField))
        )
        within = self._coerce_query_rectangle(query.within, sheet=query.sheet)
        near = self._coerce_query_coordinate(query.near, sheet=query.sheet)
        marker = query.body.marker
        marker_field_index = self._compile_marker_header(query, fields, within)
        explicit_marker_columns = self._compile_marker_columns(
            query.body, within=within, sheet=query.sheet, code=DiagnosticCode.INVALID_HEADER_QUERY
        )
        if (
            query.body.mode is BodyPolicyMode.EXPLICIT
            and within is not None
            and (
                query.body.bottom_row is None
                or not within.top <= query.body.bottom_row <= within.bottom
            )
        ):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_HEADER_QUERY,
                    "explicit bottom_row must lie inside the query's within range",
                    sheet=query.sheet,
                    address=within.a1,
                )
            )

        worksheets = (
            (self._sheet(query.sheet),)
            if query.sheet is not None
            else tuple(self._workbook.worksheets)
        )
        matches: list[TableMatch] = []
        diagnostics: list[Diagnostic] = []
        structural_signatures: set[tuple[str, int, tuple[int, ...]]] = set()
        pattern_tables: dict[tuple[str, int], list[TableMatch]] = {}

        for worksheet in worksheets:
            self._checkpoint()
            for table in worksheet.tables.values():
                self._checkpoint()
                native = self._table_match(worksheet, table)
                if pattern is not None:
                    if native.header_row is not None and (
                        within is None or within.contains_rectangle(native.bounds)
                    ):
                        pattern_tables.setdefault((worksheet.title, native.header_row), []).append(
                            native
                        )
                    continue
                evidence = self._column_evidence(fields, native.columns)
                reasons: list[CandidateReason] = []
                if within is not None and not within.contains_rectangle(native.bounds):
                    reasons.append(CandidateReason.OUTSIDE_WITHIN)
                    self._record_trace_candidate(
                        trace,
                        _CandidateDraft(
                            sheet=worksheet.title,
                            source=MatchSource.NATIVE_TABLE,
                            header_row=native.header_row,
                            bounds=native.bounds,
                            evidence=evidence,
                            produced_matches=0,
                            reasons=reasons,
                            name=native.name,
                        ),
                    )
                    continue
                projected = self._project_match(
                    native,
                    fields,
                    allow_non_adjacent_columns=query.allow_non_adjacent_columns,
                )
                if self._missing_required_evidence(evidence):
                    reasons.append(CandidateReason.MISSING_REQUIRED_HEADERS)
                elif not projected:
                    reasons.append(CandidateReason.NON_ADJACENT_COLUMNS)
                self._record_trace_candidate(
                    trace,
                    _CandidateDraft(
                        sheet=worksheet.title,
                        source=MatchSource.NATIVE_TABLE,
                        header_row=native.header_row,
                        bounds=native.bounds,
                        evidence=evidence,
                        produced_matches=len(projected),
                        reasons=reasons,
                        name=native.name,
                        has_match_before_near=bool(projected),
                        match_distance_from_near=(
                            self._distance_to_match(near, native)
                            if trace is not None and near is not None and projected
                            else None
                        ),
                    ),
                )
                for match in projected:
                    matches.append(match)
                    structural_signatures.add(self._header_signature(match))

        marker_candidates = 0
        pattern_candidates = 0
        max_column = (
            _XLS_MAX_COLUMN
            if self.workbook_format is WorkbookFormat.LEGACY_XLS
            else _OOXML_MAX_COLUMN
        )
        for worksheet in worksheets:
            self._checkpoint()
            extra_columns = (
                len(pattern.entries) - pattern.last_named_offset - 1 if pattern is not None else 0
            )
            scan_bounds = self._query_scan_bounds(
                worksheet,
                within,
                extra_columns=extra_columns,
                max_column=max_column,
            )
            if scan_bounds is None:
                if trace is not None:
                    trace.scans.append(SheetScan(worksheet.title, None, 0, True))
                continue
            try:
                self._enforce_scan_limit(worksheet, bounds=scan_bounds)
            except ExcelDataReaderError as error:
                diagnostics.extend(error.diagnostics)
                if trace is not None:
                    trace.scans.append(
                        SheetScan(
                            worksheet.title,
                            scan_bounds,
                            scan_bounds.area,
                            False,
                            error.diagnostics,
                        )
                    )
                continue
            fixed_marker_scope: _MarkerScope = range(scan_bounds.left, scan_bounds.right + 1)
            if explicit_marker_columns is not None:
                fixed_marker_scope = tuple(
                    column for column in explicit_marker_columns if column in fixed_marker_scope
                )
            marker_hits_by_scope: dict[_MarkerScope, tuple[StopMarkerEvidence, ...]] = {}
            ambiguous_marker_rejections: dict[
                tuple[_MarkerScope, int], tuple[CandidateReason, Diagnostic]
            ] = {}
            stop_sheet = False
            last_scanned_row = scan_bounds.top - 1
            for row in worksheet.iter_rows(
                min_row=scan_bounds.top,
                max_row=scan_bounds.bottom,
                min_col=scan_bounds.left,
                max_col=min(scan_bounds.right, int(worksheet.max_column)),
            ):
                self._checkpoint()
                header_row = row[0].row
                last_scanned_row = header_row
                positions: list[list[tuple[int, Any]]] = [[] for _ in named_fields]
                for cell in row:
                    if cell.value is None:
                        continue
                    canonical = normalize_header(cell.value)
                    for index, field in enumerate(named_fields):
                        if canonical in field.accepted:
                            positions[index].append((cell.column, cell.value))
                if not any(positions):
                    continue

                evidence = self._position_evidence(named_fields, positions, header_row)
                evidence_bounds = self._evidence_bounds(evidence, header_row)
                if pattern is None and self._missing_required_evidence(evidence):
                    self._record_trace_candidate(
                        trace,
                        _CandidateDraft(
                            sheet=worksheet.title,
                            source=MatchSource.HEADER,
                            header_row=header_row,
                            bounds=evidence_bounds,
                            evidence=evidence,
                            produced_matches=0,
                            reasons=[CandidateReason.MISSING_REQUIRED_HEADERS],
                        ),
                    )
                    continue

                active = tuple(
                    (field, positions[index])
                    for index, field in enumerate(named_fields)
                    if field.required or positions[index]
                )
                duplicate = any(len(found) > 1 for _, found in active)
                match_diagnostics: tuple[Diagnostic, ...] = ()
                if duplicate:
                    warning = Diagnostic(
                        DiagnosticCode.DUPLICATE_HEADER,
                        "a requested or optional header appears more than once on this row",
                        severity=Severity.WARNING,
                        sheet=worksheet.title,
                        address=Coordinate(row[0].row, scan_bounds.left).a1,
                    )
                    diagnostics.append(warning)
                    match_diagnostics = (warning,)

                produced_matches = 0
                rejected_non_adjacent = False
                rejected_explicit_bottom = False
                shadowed_by_native = False
                has_match_before_near = False
                match_distance_from_near: int | None = None
                candidate_bottom = header_row
                candidate_markers: set[StopMarkerEvidence] = set()
                fixed_stop_marker: StopMarkerEvidence | None = None
                reasons: list[CandidateReason] = []
                rejected_pattern = False
                pattern_mismatch: Coordinate | None = None
                pattern_bounds: Rectangle | None = None
                projections = (
                    ((None, selected) for selected in product(*(found for _, found in active)))
                    if pattern is None
                    else (
                        (projection, ())
                        for projection in self._column_pattern_projections(
                            row, pattern, positions[0], scan_bounds.right, max_column
                        )
                    )
                )
                if pattern is not None and not positions[0]:
                    reasons.append(CandidateReason.MISSING_REQUIRED_HEADERS)
                for projection, selected in projections:
                    if projection is None:
                        selected_columns = tuple(column for column, _ in selected)
                        if len(set(selected_columns)) != len(selected_columns):
                            continue
                        if not query.allow_non_adjacent_columns and not self._columns_are_adjacent(
                            selected_columns
                        ):
                            rejected_non_adjacent = True
                            continue
                    else:
                        assert pattern is not None
                        if pattern_candidates >= self.max_candidates:
                            diagnostics.append(
                                Diagnostic(
                                    DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                                    f"candidate limit of {self.max_candidates} was reached",
                                    sheet=worksheet.title,
                                    address=projection.bounds.a1,
                                )
                            )
                            reasons.append(CandidateReason.CANDIDATE_LIMIT)
                            stop_sheet = True
                            break
                        pattern_candidates += 1
                        if not projection.columns:
                            rejected_pattern = True
                            pattern_mismatch = pattern_mismatch or projection.mismatch
                            continue
                        selected_columns = tuple(
                            column.source_column for column in projection.columns
                        )
                        bounds = projection.bounds
                        pattern_bounds = (
                            bounds
                            if pattern_bounds is None
                            else Rectangle(
                                header_row,
                                min(bounds.left, pattern_bounds.left),
                                header_row,
                                max(bounds.right, pattern_bounds.right),
                            )
                        )
                        native_matches = self._native_pattern_matches(
                            pattern_tables.get((worksheet.title, header_row), ()),
                            pattern,
                            projection,
                            match_diagnostics,
                        )
                        for native in native_matches:
                            matches.append(native)
                            produced_matches += 1
                            candidate_bottom = max(candidate_bottom, native.data_end_row)
                            self._record_trace_candidate(
                                trace,
                                _CandidateDraft(
                                    sheet=worksheet.title,
                                    source=MatchSource.NATIVE_TABLE,
                                    header_row=header_row,
                                    bounds=native.bounds,
                                    evidence=evidence,
                                    produced_matches=1,
                                    reasons=[],
                                    name=native.name,
                                    has_match_before_near=True,
                                    match_distance_from_near=(
                                        self._distance_to_match(near, native)
                                        if trace is not None and near is not None
                                        else None
                                    ),
                                ),
                            )
                            if len(matches) >= self.max_candidates:
                                diagnostics.append(
                                    Diagnostic(
                                        DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                                        f"candidate limit of {self.max_candidates} was reached",
                                        sheet=worksheet.title,
                                    )
                                )
                                stop_sheet = True
                                break
                        if stop_sheet:
                            break
                        if native_matches:
                            shadowed_by_native = True
                            continue
                    stop_marker = fixed_stop_marker
                    if marker is not None:
                        if (worksheet.title, header_row, selected_columns) in structural_signatures:
                            shadowed_by_native = True
                            produced_matches += 1
                            continue
                        if stop_marker is None:
                            marker_scope = (
                                fixed_marker_scope
                                if marker_field_index is None
                                else (selected_columns[marker_field_index],)
                            )
                            header_anchor = Coordinate(header_row, min(selected_columns))
                            if marker_candidates >= self.max_candidates:
                                diagnostics.append(
                                    Diagnostic(
                                        DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                                        f"candidate limit of {self.max_candidates} was reached",
                                        sheet=worksheet.title,
                                        address=header_anchor.a1,
                                    )
                                )
                                reasons.append(CandidateReason.CANDIDATE_LIMIT)
                                stop_sheet = True
                                break
                            marker_candidates += 1
                            marker_hits = marker_hits_by_scope.get(marker_scope)
                            if marker_hits is None:
                                marker_hits = find_stop_markers(
                                    marker=marker,
                                    first_row=header_row + 1,
                                    last_row=scan_bounds.bottom,
                                    columns=marker_scope,
                                    text_at=partial(self._stop_marker_text_at, worksheet),
                                    checkpoint=self._checkpoint,
                                )
                                marker_hits_by_scope[marker_scope] = marker_hits
                            first_hit = bisect_right(
                                marker_hits, header_row, key=lambda hit: hit.coordinate.row
                            )
                            if len(marker_hits) - first_hit != 1:
                                rejection_key = (marker_scope, first_hit)
                                rejection = ambiguous_marker_rejections.get(rejection_key)
                                if rejection is None:
                                    rejection = self._stop_marker_rejection(
                                        hits=marker_hits[first_hit:],
                                        header=header_anchor,
                                        scan_bounds=scan_bounds,
                                        columns=marker_scope,
                                        sheet=worksheet.title,
                                    )
                                    if first_hit < len(marker_hits):
                                        ambiguous_marker_rejections[rejection_key] = rejection
                                reason, diagnostic = rejection
                                reasons.append(reason)
                                diagnostics.append(diagnostic)
                                if marker_field_index is None:
                                    break
                                continue
                            stop_marker = marker_hits[first_hit]
                            if marker_field_index is None:
                                fixed_stop_marker = stop_marker
                        candidate_markers.add(stop_marker)
                    if (
                        query.body.mode is BodyPolicyMode.EXPLICIT
                        and query.body.bottom_row is not None
                        and query.body.bottom_row < header_row
                    ):
                        rejected_explicit_bottom = True
                        continue
                    bottom = self._infer_body_bottom(
                        worksheet,
                        header_row,
                        selected_columns,
                        policy=query.body,
                        max_row=scan_bounds.bottom,
                        stop_marker=stop_marker,
                    )
                    candidate_bottom = max(candidate_bottom, bottom)
                    produced_matches += 1
                    if projection is None:
                        left, right = min(selected_columns), max(selected_columns)
                        columns = tuple(
                            ColumnInfo(
                                name=self._column_name(raw, index),
                                source_column=column,
                                raw_header=raw,
                                requested_header=field.requested,
                                header_coordinate=Coordinate(header_row, column),
                            )
                            for index, ((field, _), (column, raw)) in enumerate(
                                zip(active, selected, strict=True), start=1
                            )
                        )
                    else:
                        left, right = projection.bounds.left, projection.bounds.right
                        columns = projection.columns
                    match = TableMatch(
                        sheet=worksheet.title,
                        bounds=Rectangle(header_row, left, max(header_row, bottom), right),
                        columns=columns,
                        data_start_row=header_row + 1,
                        data_end_row=bottom,
                        source=MatchSource.HEADER,
                        confidence=Confidence.HIGH,
                        header_row=header_row,
                        diagnostics=match_diagnostics,
                        stop_marker=stop_marker,
                    )
                    if self._header_signature(match) in structural_signatures:
                        shadowed_by_native = True
                        continue
                    matches.append(match)
                    has_match_before_near = True
                    if trace is not None and near is not None:
                        distance = self._distance_to_match(near, match)
                        if match_distance_from_near is None or distance < match_distance_from_near:
                            match_distance_from_near = distance
                    if len(matches) >= self.max_candidates:
                        diagnostics.append(
                            Diagnostic(
                                DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                                f"candidate limit of {self.max_candidates} was reached",
                                sheet=worksheet.title,
                            )
                        )
                        stop_sheet = True
                        break

                if not reasons and produced_matches == 0:
                    if rejected_non_adjacent:
                        reasons.append(CandidateReason.NON_ADJACENT_COLUMNS)
                    if rejected_explicit_bottom:
                        reasons.append(CandidateReason.EXPLICIT_BOTTOM_BEFORE_HEADER)
                elif not reasons and shadowed_by_native and not has_match_before_near:
                    reasons.append(CandidateReason.SHADOWED_BY_NATIVE_TABLE)
                if rejected_pattern:
                    reasons.append(CandidateReason.COLUMN_PATTERN_MISMATCH)
                evidence_bounds = pattern_bounds or evidence_bounds
                self._record_trace_candidate(
                    trace,
                    _CandidateDraft(
                        sheet=worksheet.title,
                        source=MatchSource.HEADER,
                        header_row=header_row,
                        bounds=(
                            None
                            if evidence_bounds is None
                            else Rectangle(
                                evidence_bounds.top,
                                evidence_bounds.left,
                                candidate_bottom,
                                evidence_bounds.right,
                            )
                        ),
                        evidence=evidence,
                        produced_matches=produced_matches,
                        reasons=reasons,
                        stop_marker=(
                            next(iter(candidate_markers)) if len(candidate_markers) == 1 else None
                        ),
                        has_match_before_near=has_match_before_near,
                        match_distance_from_near=match_distance_from_near,
                        pattern_mismatch=pattern_mismatch,
                    ),
                )
                if stop_sheet:
                    break

            if trace is not None:
                completed = not stop_sheet and worksheet.title not in trace.truncated_sheets
                header_cells_considered = (
                    last_scanned_row - scan_bounds.top + 1
                ) * scan_bounds.width
                searched_marker_columns = {
                    column for scope in marker_hits_by_scope for column in scope
                }
                marker_cells_beyond_headers = (scan_bounds.bottom - last_scanned_row) * len(
                    searched_marker_columns
                )
                scanned_bounds = (
                    scan_bounds
                    if marker_cells_beyond_headers or last_scanned_row >= scan_bounds.bottom
                    else Rectangle(
                        scan_bounds.top,
                        scan_bounds.left,
                        max(scan_bounds.top, last_scanned_row),
                        scan_bounds.right,
                    )
                )
                scan_diagnostics: tuple[Diagnostic, ...] = ()
                if worksheet.title in trace.truncated_sheets:
                    scan_diagnostics = (
                        Diagnostic(
                            DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                            f"explanation candidate limit of {self.max_candidates} was reached",
                            severity=Severity.WARNING,
                            sheet=worksheet.title,
                        ),
                    )
                trace.scans.append(
                    SheetScan(
                        worksheet.title,
                        scanned_bounds,
                        header_cells_considered + marker_cells_beyond_headers,
                        completed,
                        scan_diagnostics,
                    )
                )

        matches = self._deduplicate_matches(matches)
        if near is not None and matches:
            minimum = min(self._distance_to_match(near, match) for match in matches)
            matches = [
                match for match in matches if self._distance_to_match(near, match) == minimum
            ]
        if not matches:
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.TABLE_NOT_FOUND,
                    "no table satisfied the query"
                    if marker is not None or pattern is not None
                    else "no table contained all requested headers",
                    sheet=query.sheet,
                )
            )
        return MatchSet(tuple(matches), tuple(diagnostics))

    def extract(self, match: TableMatch) -> TableData:
        """Extract the selected logical columns from a discovered match.

        Args:
            match: Discovered or explicitly constructed table boundary to extract.
        """

        worksheet = self._sheet(match.sheet)
        hidden_rows = self._hidden_rows(worksheet)
        hidden_columns = self._hidden_columns(worksheet)
        rows: list[DataRow] = []
        if not match.is_empty:
            for row_index in range(match.data_start_row, match.data_end_row + 1):
                self._checkpoint()
                cells = tuple(
                    self._cell_data(
                        worksheet,
                        row_index,
                        column.source_column,
                        hidden_rows=hidden_rows,
                        hidden_columns=hidden_columns,
                    )
                    for column in match.columns
                )
                rows.append(DataRow(row_index, cells))
        return TableData(match, tuple(rows))

    def read_sheet(
        self,
        sheet: str,
        *,
        include_styled_blanks: bool = False,
    ) -> SheetData:
        """Return a sparse, coordinate-preserving worksheet snapshot.

        Args:
            sheet: Exact worksheet name to read.
            include_styled_blanks: Whether blank cells with styles are included in
                the sparse cell collection and apparent bounds.
        """

        worksheet = self._sheet(sheet)
        self._enforce_scan_limit(worksheet)
        hidden_rows = self._hidden_rows(worksheet)
        hidden_columns = self._hidden_columns(worksheet)
        cells: list[CellData] = []
        for row in worksheet.iter_rows(
            min_row=1,
            max_row=worksheet.max_row,
            min_col=1,
            max_col=worksheet.max_column,
        ):
            self._checkpoint()
            for cell in row:
                if cell.value is None and not (include_styled_blanks and cell.has_style):
                    continue
                cells.append(
                    self._cell_data(
                        worksheet,
                        cell.row,
                        cell.column,
                        hidden_rows=hidden_rows,
                        hidden_columns=hidden_columns,
                    )
                )
        if not cells:
            bounds = None
        else:
            rows = [cell.coordinate.row for cell in cells]
            columns = [cell.coordinate.column for cell in cells]
            bounds = Rectangle(min(rows), min(columns), max(rows), max(columns))
        return SheetData(worksheet.title, tuple(cells), bounds)

    def _require_open(self) -> None:
        """Raise a stable diagnostic when an operation uses a closed reader."""

        if self._closed:
            raise ExcelDataReaderError(
                Diagnostic(DiagnosticCode.READER_CLOSED, "the workbook reader is closed")
            )

    def _checkpoint(self) -> None:
        """Invoke the configured cooperative execution checkpoint."""

        if self._checkpoint_callback is not None:
            self._checkpoint_callback()

    def _sheet(self, name: str) -> Worksheet:
        """Return one worksheet or raise a sheet-not-found diagnostic.

        Args:
            name: Exact worksheet name to resolve.
        """

        self._require_open()
        if name not in self._workbook.sheetnames:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.SHEET_NOT_FOUND,
                    f"worksheet {name!r} was not found",
                    sheet=name,
                )
            )
        return self._workbook[name]

    def _cached_sheet(self, name: str) -> Worksheet | None:
        """Return the cached-value worksheet when that workbook was opened.

        Args:
            name: Exact worksheet name to resolve in the cached workbook.
        """

        if self._cached_workbook is None:
            return None
        return self._cached_workbook[name]

    @staticmethod
    def _read_cell(worksheet: Worksheet, row: int, column: int) -> Any:
        """Return a stored cell or a detached blank without expanding dimensions.

        Args:
            worksheet: Worksheet whose physical cell store is inspected.
            row: One-based physical row index.
            column: One-based physical column index.
        """

        cells = cast(dict[tuple[int, int], Any], worksheet._cells)
        stored = cells.get((row, column))
        return stored if stored is not None else Cell(worksheet, row=row, column=column)

    def _cell_data(
        self,
        worksheet: Worksheet,
        row: int,
        column: int,
        *,
        hidden_rows: set[int],
        hidden_columns: set[int],
    ) -> CellData:
        """Build coordinate-preserving cell data in the configured value mode.

        Args:
            worksheet: Primary worksheet containing the cell.
            row: One-based physical row index.
            column: One-based physical column index.
            hidden_rows: One-based indexes of hidden rows.
            hidden_columns: One-based indexes of hidden columns.
        """

        formula_cell = self._read_cell(worksheet, row, column)
        cached_sheet = self._cached_sheet(worksheet.title)
        cached_cell = (
            self._read_cell(cached_sheet, row, column) if cached_sheet is not None else None
        )
        is_formula = formula_cell.data_type == "f"
        formula = formula_cell.value if is_formula else None
        cached_value = (
            cached_cell.value
            if cached_cell is not None
            else (None if is_formula else formula_cell.value)
        )
        if self.value_mode is ValueMode.FORMULA:
            value = formula_cell.value
        elif self.value_mode is ValueMode.CACHED:
            value = cached_value
        elif is_formula:
            value = FormulaValue(formula, cached_value)
        else:
            value = formula_cell.value
        date_cell = (
            cached_cell
            if cached_cell is not None and cached_cell.value is not None
            else formula_cell
        )
        return CellData(
            sheet=worksheet.title,
            coordinate=Coordinate(row, column),
            value=value,
            formula=formula,
            cached_value=cached_value,
            data_type=str(formula_cell.data_type),
            number_format=str(formula_cell.number_format),
            is_date=bool(getattr(date_cell, "is_date", False)),
            hidden_row=row in hidden_rows,
            hidden_column=column in hidden_columns,
        )

    def _match_from_rectangle(
        self,
        worksheet: Worksheet,
        bounds: Rectangle,
        *,
        header: int | None,
        source: MatchSource,
        name: str | None = None,
    ) -> TableMatch:
        """Build a structural table match from an explicit worksheet rectangle.

        Args:
            worksheet: Worksheet containing the rectangle.
            bounds: Inclusive physical bounds of the source range.
            header: Zero-based header offset, or ``None`` for synthetic columns.
            source: Discovery mechanism that produced the rectangle.
            name: Optional authored table or defined-range name.
        """

        if header is not None and (header < 0 or bounds.top + header > bounds.bottom):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_RANGE,
                    "header offset lies outside the selected range",
                    sheet=worksheet.title,
                    address=bounds.a1,
                )
            )
        header_row = None if header is None else bounds.top + header
        columns: list[ColumnInfo] = []
        for index, column in enumerate(range(bounds.left, bounds.right + 1), start=1):
            raw = None if header_row is None else worksheet.cell(header_row, column).value
            columns.append(
                ColumnInfo(
                    name=self._column_name(raw, index),
                    source_column=column,
                    raw_header=raw,
                    header_coordinate=(
                        None if header_row is None else Coordinate(header_row, column)
                    ),
                )
            )
        return TableMatch(
            sheet=worksheet.title,
            bounds=bounds,
            columns=tuple(columns),
            data_start_row=bounds.top if header_row is None else header_row + 1,
            data_end_row=bounds.bottom,
            source=source,
            confidence=Confidence.STRUCTURAL,
            header_row=header_row,
            name=name,
        )

    def _row_block_column(
        self,
        worksheet: Worksheet,
        header_bounds: Rectangle,
        source_column: int,
        position: int,
        requested_name: str | None,
    ) -> ColumnInfo:
        """Build shared column metadata for one row-block scan column.

        Args:
            worksheet: Worksheet containing the shared header row.
            header_bounds: Explicit one-row range supplying authored headers.
            source_column: One-based physical scan column to describe.
            position: One-based logical position used for synthetic names.
            requested_name: Explicit caller-supplied logical output name, if any.
        """

        inside_header = header_bounds.left <= source_column <= header_bounds.right
        raw = worksheet.cell(header_bounds.top, source_column).value if inside_header else None
        return ColumnInfo(
            name=requested_name or self._column_name(raw, position),
            source_column=source_column,
            raw_header=raw,
            requested_header=requested_name,
            header_coordinate=(
                Coordinate(header_bounds.top, source_column) if inside_header else None
            ),
        )

    def _table_match(self, worksheet: Worksheet, table: Table) -> TableMatch:
        """Translate an authored OpenPyXL table into a public table match.

        Args:
            worksheet: Worksheet containing the authored table.
            table: OpenPyXL table definition to translate.
        """

        bounds = self._parse_rectangle(str(table.ref), sheet=worksheet.title)
        header_count = self._optional_int(table.headerRowCount)
        totals_count = self._optional_int(table.totalsRowCount)
        if totals_count == 0 and table.totalsRowShown:
            totals_count = 1
        header_row = bounds.top if header_count else None
        table_names = tuple(str(item) for item in table.column_names)
        columns: list[ColumnInfo] = []
        for index, column in enumerate(range(bounds.left, bounds.right + 1), start=1):
            raw = None if header_row is None else worksheet.cell(header_row, column).value
            if (raw is None or not normalize_header(raw)) and index <= len(table_names):
                raw = table_names[index - 1]
            columns.append(
                ColumnInfo(
                    name=self._column_name(raw, index),
                    source_column=column,
                    raw_header=raw,
                    header_coordinate=(
                        None if header_row is None else Coordinate(header_row, column)
                    ),
                )
            )
        data_start = bounds.top + header_count
        data_end = bounds.bottom - totals_count
        return TableMatch(
            sheet=worksheet.title,
            bounds=bounds,
            columns=tuple(columns),
            data_start_row=data_start,
            data_end_row=data_end,
            source=MatchSource.NATIVE_TABLE,
            confidence=Confidence.STRUCTURAL,
            header_row=header_row,
            name=self._table_name(table),
        )

    def _project_match(
        self,
        match: TableMatch,
        fields: tuple[_HeaderField, ...],
        *,
        allow_non_adjacent_columns: bool,
    ) -> tuple[TableMatch, ...]:
        """Project a structural match onto every valid logical column selection.

        Args:
            match: Structural match whose columns are projected.
            fields: Compiled logical header fields to select.
            allow_non_adjacent_columns: Whether selected physical columns may have
                gaps.
        """

        positions: list[list[ColumnInfo]] = [[] for _ in fields]
        for column in match.columns:
            canonical = normalize_header(column.name)
            for index, field in enumerate(fields):
                if canonical in field.accepted:
                    positions[index].append(column)
        if any(field.required and not positions[index] for index, field in enumerate(fields)):
            return ()
        active = tuple(
            (field, positions[index])
            for index, field in enumerate(fields)
            if field.required or positions[index]
        )
        projected: list[TableMatch] = []
        for selected in product(*(found for _, found in active)):
            physical = tuple(column.source_column for column in selected)
            if len(set(physical)) != len(physical):
                continue
            if not allow_non_adjacent_columns and not self._columns_are_adjacent(physical):
                continue
            columns = tuple(
                replace(column, requested_header=field.requested)
                for (field, _), column in zip(active, selected, strict=True)
            )
            diagnostics = match.diagnostics
            if any(len(found) > 1 for _, found in active):
                diagnostics += (
                    Diagnostic(
                        DiagnosticCode.DUPLICATE_HEADER,
                        "a requested or optional header occurs more than once in the table",
                        severity=Severity.WARNING,
                        sheet=match.sheet,
                        address=match.range,
                    ),
                )
            projected.append(replace(match, columns=columns, diagnostics=diagnostics))
        return tuple(projected)

    def _column_pattern_projections(
        self,
        row: Sequence[Cell],
        pattern: _ColumnPattern,
        anchors: Sequence[tuple[int, Any]],
        right_limit: int,
        max_column: int,
    ) -> Iterator[_HeaderProjection]:
        """Check each anchored placement and yield its columns or first failing cell.

        Args:
            row: Scanned header cells, in worksheet order.
            pattern: Compiled contiguous layout, with fixed offsets for the named fields.
            anchors: Physical matches for the first named entry.
            right_limit: Last allowed column, including unmaterialized trailing blanks.
            max_column: Last column addressable in the workbook format.
        """

        first_column = cast(int, row[0].column)
        header_row = cast(int, row[0].row)
        for anchor, _ in anchors:
            left = anchor - pattern.first_named_offset
            right = left + len(pattern.entries) - 1
            if left < first_column or right > right_limit:
                excluded_column = left if left < first_column else right_limit + 1
                coordinate = (
                    Coordinate(header_row, excluded_column)
                    if 1 <= excluded_column <= max_column
                    else None
                )
                yield _HeaderProjection(
                    Rectangle(header_row, anchor, header_row, anchor), (), coordinate
                )
                continue
            bounds = Rectangle(header_row, left, header_row, right)
            columns: list[ColumnInfo] = []
            for column, entry in enumerate(pattern.entries, start=left):
                self._checkpoint()
                index = column - first_column
                raw = row[index].value if index < len(row) else None
                coordinate = Coordinate(header_row, column)
                if isinstance(entry, _HeaderField):
                    if raw is None or normalize_header(raw) not in entry.accepted:
                        yield _HeaderProjection(bounds, (), coordinate)
                        break
                    name = str(raw)
                    requested = entry.requested
                else:
                    if raw is not None:
                        yield _HeaderProjection(bounds, (), coordinate)
                        break
                    if isinstance(entry, SkipBlank):
                        continue
                    name = requested = entry.name
                columns.append(ColumnInfo(name, column, raw, requested, coordinate))
            else:
                yield _HeaderProjection(bounds, tuple(columns))

    @staticmethod
    def _native_pattern_matches(
        native_tables: Sequence[TableMatch],
        pattern: _ColumnPattern,
        projection: _HeaderProjection,
        diagnostics: tuple[Diagnostic, ...],
    ) -> tuple[TableMatch, ...]:
        """Apply a pattern projection to native tables supplying all named entries.

        Args:
            native_tables: Eligible authored tables on the candidate header row.
            pattern: Compiled layout locating its outermost named entries.
            projection: Matched header bounds and selected columns.
            diagnostics: Warnings attached to the matched worksheet header row.
        """

        first = projection.bounds.left + pattern.first_named_offset
        last = projection.bounds.left + pattern.last_named_offset
        return tuple(
            replace(
                native,
                bounds=Rectangle(
                    native.bounds.top,
                    min(native.bounds.left, projection.bounds.left),
                    native.bounds.bottom,
                    max(native.bounds.right, projection.bounds.right),
                ),
                columns=projection.columns,
                diagnostics=diagnostics,
            )
            for native in native_tables
            if native.bounds.left <= first <= last <= native.bounds.right
        )

    @staticmethod
    def _column_evidence(
        fields: tuple[_HeaderField, ...],
        columns: tuple[ColumnInfo, ...],
    ) -> tuple[HeaderEvidence, ...]:
        """Collect query evidence from the columns of a structural match.

        Args:
            fields: Compiled logical header fields to locate.
            columns: Physical columns exposed by the structural match.
        """

        evidence: list[HeaderEvidence] = []
        for field in fields:
            matching = tuple(
                column for column in columns if normalize_header(column.name) in field.accepted
            )
            evidence.append(
                HeaderEvidence(
                    requested_header=field.requested,
                    required=field.required,
                    coordinates=tuple(
                        column.header_coordinate
                        for column in matching
                        if column.header_coordinate is not None
                    ),
                    raw_headers=tuple(str(column.raw_header or column.name) for column in matching),
                )
            )
        return tuple(evidence)

    @staticmethod
    def _position_evidence(
        fields: tuple[_HeaderField, ...],
        positions: list[list[tuple[int, Any]]],
        header_row: int,
    ) -> tuple[HeaderEvidence, ...]:
        """Convert scanned header positions into coordinate-rich evidence.

        Args:
            fields: Compiled logical header fields represented by each position list.
            positions: Physical column and raw-value matches for every field.
            header_row: One-based worksheet row containing the evidence.
        """

        return tuple(
            HeaderEvidence(
                requested_header=field.requested,
                required=field.required,
                coordinates=tuple(Coordinate(header_row, column) for column, _ in positions[index]),
                raw_headers=tuple(str(raw) for _, raw in positions[index]),
            )
            for index, field in enumerate(fields)
        )

    @staticmethod
    def _missing_required_evidence(evidence: tuple[HeaderEvidence, ...]) -> bool:
        """Return whether any required logical field lacks physical evidence.

        Args:
            evidence: Header evidence to inspect.
        """

        return any(item.required and not item.matched for item in evidence)

    @staticmethod
    def _evidence_bounds(
        evidence: tuple[HeaderEvidence, ...],
        header_row: int,
    ) -> Rectangle | None:
        """Return the smallest header-row rectangle containing all evidence.

        Args:
            evidence: Header evidence whose coordinates define the bounds.
            header_row: One-based worksheet row containing the evidence.
        """

        columns = [coordinate.column for item in evidence for coordinate in item.coordinates]
        if not columns:
            return None
        return Rectangle(header_row, min(columns), header_row, max(columns))

    def _record_trace_candidate(
        self,
        trace: _DiscoveryTrace | None,
        candidate: _CandidateDraft,
    ) -> None:
        """Append a candidate while enforcing the explanation-size limit.

        Args:
            trace: Optional mutable discovery trace receiving the candidate.
            candidate: Mutable candidate draft to record.
        """

        if trace is None:
            return
        if len(trace.candidates) >= self.max_candidates:
            trace.truncated_sheets.add(candidate.sheet)
            return
        trace.candidates.append(candidate)

    def _finalize_discovery_report(
        self,
        query: TableQuery,
        result: MatchSet,
        trace: _DiscoveryTrace,
        near: Coordinate | None,
    ) -> DiscoveryReport:
        """Resolve trace drafts into immutable selected and rejected candidates.

        Args:
            query: Structured query associated with the trace.
            result: Final selected matches and diagnostics.
            trace: Mutable scans and candidate drafts collected during discovery.
            near: Optional normalized location used for disambiguation.
        """

        candidates: list[DiscoveryCandidate] = []
        for draft in trace.candidates:
            selected = any(
                match.sheet == draft.sheet
                and match.source is draft.source
                and (
                    (draft.source is MatchSource.NATIVE_TABLE and match.name == draft.name)
                    or (draft.source is MatchSource.HEADER and match.header_row == draft.header_row)
                )
                for match in result.matches
            )
            reasons = list(draft.reasons)
            if draft.has_match_before_near and not selected and near is not None:
                reasons.append(CandidateReason.FARTHER_FROM_NEAR)
            elif draft.produced_matches and not selected and not reasons:
                if any(
                    match.source is MatchSource.NATIVE_TABLE
                    and match.sheet == draft.sheet
                    and match.header_row == draft.header_row
                    for match in result.matches
                ):
                    reasons.append(CandidateReason.SHADOWED_BY_NATIVE_TABLE)
                else:
                    reasons.append(CandidateReason.CANDIDATE_LIMIT)
            distance = draft.match_distance_from_near
            if distance is None and near is not None and draft.bounds is not None:
                distance = self._distance_to_rectangle(near, draft.bounds)
            candidates.append(
                DiscoveryCandidate(
                    sheet=draft.sheet,
                    source=draft.source,
                    header_row=draft.header_row,
                    bounds=draft.bounds,
                    evidence=draft.evidence,
                    produced_matches=draft.produced_matches,
                    selected=selected,
                    reasons=tuple(dict.fromkeys(reasons)),
                    name=draft.name,
                    distance_from_near=distance,
                    stop_marker=draft.stop_marker,
                    pattern_mismatch=draft.pattern_mismatch,
                )
            )
        return DiscoveryReport(query, result, tuple(trace.scans), tuple(candidates))

    def _infer_body_bottom(
        self,
        worksheet: Worksheet,
        header_row: int,
        columns: tuple[int, ...],
        *,
        policy: BodyPolicy,
        max_row: int,
        stop_marker: StopMarkerEvidence | None = None,
    ) -> int:
        """Infer the final data row using the query's body-boundary policy.

        Args:
            worksheet: Worksheet containing the inferred table.
            header_row: One-based row containing table headers.
            columns: One-based selected physical column indexes.
            policy: Body-boundary policy applied to the selected columns.
            max_row: Inclusive lower scan boundary imposed by worksheet or query.
            stop_marker: Resolved marker used by an inclusive or exclusive stop policy.
        """

        if policy.mode is BodyPolicyMode.EXPLICIT:
            if policy.bottom_row is None:
                raise AssertionError("validated explicit policy has no bottom row")
            return policy.bottom_row

        if stop_marker is not None:
            if policy.mode is BodyPolicyMode.STOP_AT:
                return stop_marker.coordinate.row
            for row in range(stop_marker.coordinate.row - 1, header_row, -1):
                self._checkpoint()
                if any(
                    self._read_cell(worksheet, row, column).value is not None for column in columns
                ):
                    return row
            return header_row

        last_nonblank = header_row
        blank_run = 0
        for row in range(header_row + 1, max_row + 1):
            self._checkpoint()
            if any(self._read_cell(worksheet, row, column).value is not None for column in columns):
                last_nonblank = row
                blank_run = 0
                continue
            if policy.mode is BodyPolicyMode.LAST_POPULATED:
                continue
            blank_run += 1
            if blank_run >= policy.blank_rows:
                break
        return last_nonblank

    @staticmethod
    def _compile_marker_header(
        query: TableQuery,
        fields: tuple[_HeaderField, ...],
        within: Rectangle | None,
    ) -> int | None:
        """Find the required marker field's index, which is stable across projections.

        Args:
            query: Table query with an optional logical marker header selector.
            fields: Compiled query fields with required fields before optional ones.
            within: Optional scan rectangle used to locate an invalid selector.
        """

        selector = query.body.marker_header
        if selector is None:
            return None
        normalized = normalize_header(selector)
        for index, field in enumerate(fields):
            if field.required and normalized in field.accepted:
                return index
        raise ExcelDataReaderError(
            Diagnostic(
                DiagnosticCode.INVALID_HEADER_QUERY,
                f"marker header {selector!r} must identify a required query header or its alias",
                sheet=query.sheet,
                address=within.a1 if within is not None else None,
            )
        )

    @staticmethod
    def _compile_marker_columns(
        policy: BodyPolicy,
        *,
        within: Rectangle | None,
        sheet: str | None,
        code: DiagnosticCode,
    ) -> tuple[int, ...] | None:
        """Resolve marker column letters and reject conflicts with the query rectangle.

        Args:
            policy: Body policy holding optional physical marker columns.
            within: Optional inclusive query rectangle.
            sheet: Worksheet name when the query is confined to one sheet.
            code: Invalid-query diagnostic code for the calling query type.
        """

        if policy.marker_columns is None:
            return None
        columns = tuple(map(_column_index, policy.marker_columns))
        if within is not None and any(
            not within.left <= column <= within.right for column in columns
        ):
            raise ExcelDataReaderError(
                Diagnostic(
                    code,
                    "marker columns must lie inside the query's within range",
                    sheet=sheet,
                    address=within.a1,
                )
            )
        return columns

    def _stop_marker_text_at(self, worksheet: Worksheet, row: int, column: int) -> str | None:
        """Read eligible marker text from the primary worksheet cell.

        Args:
            worksheet: Worksheet containing the original cell or BIFF stored result.
            row: One-based row index.
            column: One-based column index.
        """

        cell = self._read_cell(worksheet, row, column)
        if cell.data_type in {"e", "f"} or not isinstance(cell.value, str):
            return None
        return cell.value

    def _stop_marker_rejection(
        self,
        *,
        hits: tuple[StopMarkerEvidence, ...],
        header: Coordinate,
        scan_bounds: Rectangle,
        columns: Sequence[int],
        sheet: str,
    ) -> tuple[CandidateReason, Diagnostic]:
        """Explain why a complete header has no unique marker boundary.

        Args:
            hits: All marker cells below the candidate's header, in physical order.
            header: Candidate's header anchor.
            scan_bounds: Inclusive rectangle containing the header and body scan.
            columns: Physical column indexes searched for marker text.
            sheet: Worksheet containing the rejected candidate.
        """

        reason = (
            CandidateReason.AMBIGUOUS_STOP_MARKER if hits else CandidateReason.MISSING_STOP_MARKER
        )
        return reason, stop_marker_diagnostic(
            hits=hits,
            header=header,
            first_row=header.row + 1,
            scan_bounds=scan_bounds,
            columns=columns,
            sheet=sheet,
            checkpoint=self._checkpoint,
        )

    def _compile_table_query(self, query: TableQuery) -> tuple[_HeaderField, ...]:
        """Normalize fields and aliases while rejecting ambiguous query definitions.

        Args:
            query: Structured query whose logical fields are compiled.
        """

        required_headers = tuple(query.required_headers)
        optional_headers = tuple(query.optional_headers)
        pattern = query.column_pattern
        captured: set[str] = set()
        if pattern is not None:
            if required_headers or optional_headers:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_HEADER_QUERY,
                        "column_pattern cannot be combined with required or optional headers",
                        sheet=query.sheet,
                    )
                )
            if not any(isinstance(entry, str) for entry in pattern) or any(
                not isinstance(entry, (str, Capture, SkipBlank))
                or (isinstance(entry, Capture) and not isinstance(entry.name, str))
                for entry in pattern
            ):
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_HEADER_QUERY,
                        "column_pattern requires a named header and supports only header strings, "
                        "Capture names, and SkipBlank entries",
                        sheet=query.sheet,
                    )
                )
            required_headers = tuple(
                entry.name if isinstance(entry, Capture) else entry
                for entry in pattern
                if not isinstance(entry, SkipBlank)
            )
            captured = {
                normalize_header(entry.name) for entry in pattern if isinstance(entry, Capture)
            }
        declared = required_headers + optional_headers
        normalized = tuple(normalize_header(header) for header in declared)
        if not required_headers or any(not header for header in normalized):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_HEADER_QUERY,
                    "at least one non-empty required header is needed, and optional headers "
                    "cannot be empty",
                )
            )
        duplicates = sorted({item for item in normalized if normalized.count(item) > 1})
        if duplicates:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_HEADER_QUERY,
                    "requested headers are not unique after normalization: "
                    + ", ".join(duplicates),
                )
            )

        field_by_name = {name: index for index, name in enumerate(normalized)}
        accepted = [{name} for name in normalized]
        owner = dict(field_by_name)
        for raw_key, raw_aliases in query.aliases.items():
            key = normalize_header(raw_key)
            if key not in field_by_name or key in captured:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_HEADER_QUERY,
                        f"alias key {raw_key!r} is not a declared header",
                    )
                )
            field_index = field_by_name[key]
            for raw_alias in raw_aliases:
                alias = normalize_header(raw_alias)
                if not alias:
                    raise ExcelDataReaderError(
                        Diagnostic(
                            DiagnosticCode.INVALID_HEADER_QUERY,
                            f"alias for {raw_key!r} cannot be empty",
                        )
                    )
                previous = owner.get(alias)
                if previous is not None and previous != field_index:
                    raise ExcelDataReaderError(
                        Diagnostic(
                            DiagnosticCode.INVALID_HEADER_QUERY,
                            f"normalized alias {alias!r} belongs to more than one header",
                        )
                    )
                owner[alias] = field_index
                accepted[field_index].add(alias)

        required_count = len(required_headers)
        return tuple(
            _HeaderField(
                requested=str(requested),
                normalized=normalized[index],
                accepted=frozenset(accepted[index]),
                required=index < required_count,
            )
            for index, requested in enumerate(declared)
        )

    @staticmethod
    def _compile_column_pattern(
        query: TableQuery, fields: tuple[_HeaderField, ...]
    ) -> _ColumnPattern | None:
        """Align compiled fields with the physical offsets of a validated layout.

        Args:
            query: Structured query containing an optional validated pattern declaration.
            fields: Compiled fields in output order, including any captures.
        """

        if query.column_pattern is None:
            return None
        entries: list[_HeaderField | Capture | SkipBlank] = []
        named_offsets: list[int] = []
        field_iter = iter(fields)
        for offset, entry in enumerate(query.column_pattern):
            if isinstance(entry, SkipBlank):
                entries.append(entry)
                continue
            field = next(field_iter)
            if isinstance(entry, Capture):
                entries.append(entry)
            else:
                entries.append(field)
                named_offsets.append(offset)
        return _ColumnPattern(tuple(entries), named_offsets[0], named_offsets[-1])

    def _compile_matrix_query(
        self,
        query: MatrixQuery,
    ) -> tuple[_MatrixSectionField, ...]:
        """Validate matrix body policies and compile section labels and aliases.

        Args:
            query: Matrix query with the body policy, section labels, and aliases.
        """

        if query.body.mode in (BodyPolicyMode.STOP_BEFORE, BodyPolicyMode.STOP_AT):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_MATRIX_QUERY,
                    "marker body policies are unsupported for matrix queries",
                    sheet=query.sheet,
                    address=query.within.a1
                    if isinstance(query.within, Rectangle)
                    else query.within,
                )
            )
        sections = tuple(str(section) for section in query.sections)
        normalized = tuple(normalize_header(section) for section in sections)
        field_by_name = {name: index for index, name in enumerate(normalized)}
        accepted = [{name} for name in normalized]
        owner = dict(field_by_name)
        for raw_key, raw_aliases in query.aliases.items():
            key = normalize_header(raw_key)
            if key not in field_by_name:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_MATRIX_QUERY,
                        f"matrix alias key {raw_key!r} is not a declared section",
                    )
                )
            field_index = field_by_name[key]
            for raw_alias in raw_aliases:
                alias = normalize_header(raw_alias)
                if not alias:
                    raise ExcelDataReaderError(
                        Diagnostic(
                            DiagnosticCode.INVALID_MATRIX_QUERY,
                            f"matrix alias for {raw_key!r} cannot be empty",
                        )
                    )
                previous = owner.get(alias)
                if previous is not None and previous != field_index:
                    raise ExcelDataReaderError(
                        Diagnostic(
                            DiagnosticCode.INVALID_MATRIX_QUERY,
                            f"normalized matrix alias {alias!r} belongs to more than one section",
                        )
                    )
                owner[alias] = field_index
                accepted[field_index].add(alias)
        return tuple(
            _MatrixSectionField(section, frozenset(accepted[index]))
            for index, section in enumerate(sections)
        )

    def _matrix_section_anchors(
        self,
        worksheet: Worksheet,
        bounds: Rectangle,
        fields: tuple[_MatrixSectionField, ...],
    ) -> tuple[_MatrixSectionAnchor, ...]:
        """Find exact normalized section anchors inside one worksheet rectangle.

        Args:
            worksheet: Worksheet scanned for requested section labels.
            bounds: Inclusive rectangle limiting the scan.
            fields: Compiled section labels and accepted aliases.
        """

        anchors: list[_MatrixSectionAnchor] = []
        seen: set[tuple[str, int, int]] = set()
        for row in worksheet.iter_rows(
            min_row=bounds.top,
            max_row=bounds.bottom,
            min_col=bounds.left,
            max_col=bounds.right,
        ):
            self._checkpoint()
            for cell in row:
                if cell.value is None:
                    continue
                normalized = normalize_header(cell.value)
                for field in fields:
                    if normalized not in field.accepted:
                        continue
                    anchor_bounds = self._merged_rectangle(worksheet, cell.row, cell.column)
                    if not bounds.contains_rectangle(anchor_bounds):
                        continue
                    signature = (field.requested, anchor_bounds.top, anchor_bounds.left)
                    if signature not in seen:
                        seen.add(signature)
                        anchors.append(_MatrixSectionAnchor(field, cell.value, anchor_bounds))
        return tuple(anchors)

    def _resolve_matrix_headers(
        self,
        worksheet: Worksheet,
        anchor: _MatrixSectionAnchor,
        query: MatrixQuery,
        scan_bounds: Rectangle,
    ) -> tuple[tuple[int, ...], tuple[MatrixHeader, ...]]:
        """Resolve shared hierarchical headers above one section anchor.

        Args:
            worksheet: Worksheet containing the matrix.
            anchor: Section anchor below the shared header band.
            query: Matrix query containing level names and optional row hints.
            scan_bounds: Inclusive query scan rectangle.
        """

        level_count = len(query.header_level_names)
        explicit_rows = None if query.header_rows is None else tuple(query.header_rows)
        leaf_row = (
            explicit_rows[-1]
            if explicit_rows is not None
            else self._infer_matrix_leaf_row(worksheet, anchor, scan_bounds)
        )
        if not scan_bounds.top <= leaf_row < anchor.bounds.top:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.MATRIX_HEADER_NOT_FOUND,
                    "matrix header rows must lie above the section anchor",
                    sheet=worksheet.title,
                    address=anchor.bounds.a1,
                )
            )

        value_columns = tuple(
            column
            for column in range(
                max(scan_bounds.left, anchor.bounds.right + 1), scan_bounds.right + 1
            )
            if self._matrix_header_value(worksheet, leaf_row, column)[0] is not None
        )
        if not value_columns:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.MATRIX_HEADER_NOT_FOUND,
                    "no populated matrix leaf headers were found above the section",
                    sheet=worksheet.title,
                    address=Coordinate(leaf_row, anchor.bounds.right + 1).a1,
                )
            )

        resolved: list[tuple[int, tuple[str | None, ...], tuple[Coordinate | None, ...]]] = []
        if explicit_rows is not None:
            for row in explicit_rows:
                labels, coordinates = self._matrix_header_vector(
                    worksheet,
                    row,
                    value_columns,
                    fill_forward=row != leaf_row,
                )
                resolved.append((row, labels, coordinates))
        else:
            leaf_labels, leaf_coordinates = self._matrix_header_vector(
                worksheet,
                leaf_row,
                value_columns,
                fill_forward=False,
            )
            resolved.append((leaf_row, leaf_labels, leaf_coordinates))
            signatures = {tuple(normalize_header(label or "") for label in leaf_labels)}
            source_rows = {leaf_row}
            for row in range(leaf_row - 1, scan_bounds.top - 1, -1):
                labels, coordinates = self._matrix_header_vector(
                    worksheet,
                    row,
                    value_columns,
                    fill_forward=True,
                )
                if all(label is None for label in labels):
                    continue
                signature = tuple(normalize_header(label or "") for label in labels)
                coordinate_rows = {
                    coordinate.row for coordinate in coordinates if coordinate is not None
                }
                source_row = min(coordinate_rows) if coordinate_rows else row
                if signature in signatures or source_row in source_rows:
                    continue
                resolved.append((source_row, labels, coordinates))
                signatures.add(signature)
                source_rows.add(source_row)
                if len(resolved) == level_count:
                    break
            resolved.reverse()

        if len(resolved) != level_count:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.MATRIX_HEADER_NOT_FOUND,
                    f"could not resolve {level_count} complete matrix header levels",
                    sheet=worksheet.title,
                    address=anchor.bounds.a1,
                )
            )

        complete_indexes = tuple(
            index
            for index in range(len(value_columns))
            if all(
                resolved[level][1][index] is not None and resolved[level][2][index] is not None
                for level in range(level_count)
            )
        )
        if not complete_indexes:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.MATRIX_HEADER_NOT_FOUND,
                    f"no value column resolved all {level_count} matrix header levels",
                    sheet=worksheet.title,
                    address=anchor.bounds.a1,
                )
            )
        header_rows = tuple(row for row, _, _ in resolved)
        headers = tuple(
            MatrixHeader(
                labels=tuple(str(resolved[level][1][index]) for level in range(level_count)),
                coordinates=tuple(
                    cast(Coordinate, resolved[level][2][index]) for level in range(level_count)
                ),
                source_column=value_columns[index],
            )
            for index in complete_indexes
        )
        return header_rows, headers

    def _infer_matrix_leaf_row(
        self,
        worksheet: Worksheet,
        anchor: _MatrixSectionAnchor,
        scan_bounds: Rectangle,
    ) -> int:
        """Infer the leaf-header row from merged parents or nearby populated rows.

        Args:
            worksheet: Worksheet containing the matrix.
            anchor: Section anchor below the candidate header band.
            scan_bounds: Inclusive query scan rectangle.
        """

        bands: dict[tuple[int, int], int] = {}
        for merged in self._merged_rectangles(worksheet):
            if (
                merged.bottom >= anchor.bounds.top
                or merged.right <= merged.left
                or merged.right <= anchor.bounds.right
                or merged.top < scan_bounds.top
                or merged.right < scan_bounds.left
            ):
                continue
            if worksheet.cell(merged.top, merged.left).value is None:
                continue
            key = (merged.top, merged.bottom)
            bands[key] = bands.get(key, 0) + merged.width
        for (_, bottom), _ in sorted(
            bands.items(),
            key=lambda item: (item[0][1], item[1]),
            reverse=True,
        ):
            leaf_row = bottom + 1
            if leaf_row >= anchor.bounds.top:
                continue
            if any(
                self._matrix_header_value(worksheet, leaf_row, column)[0] is not None
                for column in range(anchor.bounds.right + 1, scan_bounds.right + 1)
            ):
                return leaf_row

        for row in range(anchor.bounds.top - 1, scan_bounds.top - 1, -1):
            if any(
                worksheet.cell(row, column).value is not None
                for column in range(anchor.bounds.right + 1, scan_bounds.right + 1)
            ):
                return row
        raise ExcelDataReaderError(
            Diagnostic(
                DiagnosticCode.MATRIX_HEADER_NOT_FOUND,
                "no matrix leaf-header row was found above the section",
                sheet=worksheet.title,
                address=anchor.bounds.a1,
            )
        )

    def _matrix_header_vector(
        self,
        worksheet: Worksheet,
        row: int,
        columns: tuple[int, ...],
        *,
        fill_forward: bool,
    ) -> tuple[tuple[str | None, ...], tuple[Coordinate | None, ...]]:
        """Resolve one hierarchical header level across physical value columns.

        Args:
            worksheet: Worksheet containing the header level.
            row: One-based row inspected for labels.
            columns: One-based value columns requiring header labels.
            fill_forward: Whether an unmerged label applies until the next label.
        """

        labels: list[str | None] = []
        coordinates: list[Coordinate | None] = []
        previous: tuple[str, Coordinate] | None = None
        for column in columns:
            raw, coordinate = self._matrix_header_value(worksheet, row, column)
            current = None if raw is None or not normalize_header(raw) else (str(raw), coordinate)
            if current is None and fill_forward and previous is not None:
                previous_bounds = self._merged_rectangle(
                    worksheet,
                    previous[1].row,
                    previous[1].column,
                )
                if previous_bounds.width == 1:
                    current = previous
            if current is None:
                labels.append(None)
                coordinates.append(None)
                continue
            label, source = current
            labels.append(label)
            coordinates.append(source)
            previous = current
        return tuple(labels), tuple(coordinates)

    @staticmethod
    def _matrix_header_value(
        worksheet: Worksheet,
        row: int,
        column: int,
    ) -> tuple[Any | None, Coordinate]:
        """Return a header value and authored coordinate through merged cells.

        Args:
            worksheet: Worksheet containing the candidate header cell.
            row: One-based physical row index.
            column: One-based physical column index.
        """

        for merged in ExcelReader._merged_rectangles(worksheet):
            if merged.top <= row <= merged.bottom and merged.left <= column <= merged.right:
                source = Coordinate(merged.top, merged.left)
                return worksheet.cell(source.row, source.column).value, source
        return worksheet.cell(row, column).value, Coordinate(row, column)

    @staticmethod
    def _merged_rectangle(worksheet: Worksheet, row: int, column: int) -> Rectangle:
        """Return the merged rectangle containing a cell or the cell itself.

        Args:
            worksheet: Worksheet whose merged ranges are inspected.
            row: One-based physical row index.
            column: One-based physical column index.
        """

        for merged in ExcelReader._merged_rectangles(worksheet):
            if merged.top <= row <= merged.bottom and merged.left <= column <= merged.right:
                return merged
        return Rectangle(row, column, row, column)

    @staticmethod
    def _merged_rectangles(worksheet: Worksheet) -> tuple[Rectangle, ...]:
        """Return worksheet merged ranges as adapter-neutral rectangles.

        Args:
            worksheet: Worksheet whose merged ranges are converted.
        """

        rectangles: list[Rectangle] = []
        merged_ranges = cast(Iterable[Any], worksheet.merged_cells.ranges)
        for reference in (str(item) for item in merged_ranges):
            min_col, min_row, max_col, max_row = range_boundaries(reference)
            if None in {min_col, min_row, max_col, max_row}:
                continue
            rectangles.append(Rectangle(int(min_row), int(min_col), int(max_row), int(max_col)))
        return tuple(rectangles)

    def _matrix_identifier_column(
        self,
        worksheet: Worksheet,
        anchor: _MatrixSectionAnchor,
        headers: tuple[MatrixHeader, ...],
        query: MatrixQuery,
        hard_bottom: int,
    ) -> int:
        """Resolve an override or infer the uniquely densest row-identifier column.

        Args:
            worksheet: Worksheet containing the matrix section.
            anchor: Section anchor to the left of candidate identifier columns.
            headers: Resolved matrix value columns.
            query: Matrix query containing an optional identifier-column hint.
            hard_bottom: Inclusive provisional bottom used for density scoring.
        """

        first_value_column = min(header.source_column for header in headers)
        if query.identifier_column is not None:
            try:
                column = (
                    column_index_from_string(query.identifier_column)
                    if isinstance(query.identifier_column, str)
                    else query.identifier_column
                )
            except ValueError as error:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_MATRIX_QUERY,
                        f"identifier column {query.identifier_column!r} is not valid Excel letters",
                        sheet=worksheet.title,
                    )
                ) from error
            if not anchor.bounds.right < column < first_value_column:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_MATRIX_QUERY,
                        "identifier_column must lie between the section anchor and value columns",
                        sheet=worksheet.title,
                        address=Coordinate(anchor.bounds.top, column).a1,
                    )
                )
            return column

        candidates = range(anchor.bounds.right + 1, first_value_column)
        scores = {
            column: sum(
                worksheet.cell(row, column).value is not None
                for row in range(anchor.bounds.top, hard_bottom + 1)
            )
            for column in candidates
        }
        maximum = max(scores.values(), default=0)
        if maximum == 0:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.MATRIX_IDENTIFIER_NOT_FOUND,
                    "no populated identifier column was found between the section and values",
                    sheet=worksheet.title,
                    address=anchor.bounds.a1,
                )
            )
        winners = tuple(column for column, score in scores.items() if score == maximum)
        if len(winners) != 1:
            addresses = ", ".join(Coordinate(anchor.bounds.top, column).a1 for column in winners)
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.AMBIGUOUS_IDENTIFIER_COLUMN,
                    f"identifier-column inference tied across {addresses}",
                    sheet=worksheet.title,
                    address=anchor.bounds.a1,
                )
            )
        return winners[0]

    def _matrix_section_bottom(
        self,
        worksheet: Worksheet,
        anchor: _MatrixSectionAnchor,
        identifier_column: int,
        headers: tuple[MatrixHeader, ...],
        *,
        policy: BodyPolicy,
        hard_bottom: int,
        ended_by_next_section: bool,
    ) -> tuple[int, MatrixBoundarySource]:
        """Resolve one section's final data row from structural and query evidence.

        Args:
            worksheet: Worksheet containing the matrix section.
            anchor: Section anchor that supplies the starting row.
            identifier_column: One-based physical row-identifier column.
            headers: Resolved matrix value columns.
            policy: Fallback boundary policy for an unmerged section label.
            hard_bottom: Inclusive bound imposed by the next section or query window.
            ended_by_next_section: Whether ``hard_bottom`` precedes another anchor.
        """

        start = anchor.bounds.top
        if anchor.bounds.bottom > anchor.bounds.top:
            return min(anchor.bounds.bottom, hard_bottom), MatrixBoundarySource.MERGED_SECTION
        if policy.mode is BodyPolicyMode.EXPLICIT:
            if policy.bottom_row is None or not start <= policy.bottom_row <= hard_bottom:
                raise ExcelDataReaderError(
                    Diagnostic(
                        DiagnosticCode.INVALID_MATRIX_QUERY,
                        "explicit matrix bottom row must lie inside the section search bounds",
                        sheet=worksheet.title,
                        address=anchor.bounds.a1,
                    )
                )
            return policy.bottom_row, MatrixBoundarySource.EXPLICIT

        columns = (identifier_column, *(header.source_column for header in headers))
        last_nonblank = start - 1
        blank_run = 0
        stopped_on_blanks = False
        for row in range(start, hard_bottom + 1):
            self._checkpoint()
            if any(worksheet.cell(row, column).value is not None for column in columns):
                last_nonblank = row
                blank_run = 0
                continue
            if policy.mode is BodyPolicyMode.LAST_POPULATED:
                continue
            blank_run += 1
            if blank_run >= policy.blank_rows:
                stopped_on_blanks = True
                break
        bottom = max(start, last_nonblank)
        if stopped_on_blanks:
            return bottom, MatrixBoundarySource.BLANK_ROWS
        if ended_by_next_section:
            return bottom, MatrixBoundarySource.NEXT_SECTION
        return bottom, MatrixBoundarySource.LAST_POPULATED

    @staticmethod
    def _matrix_row_diagnostics(
        worksheet: Worksheet,
        start_row: int,
        bottom_row: int,
        identifier_column: int,
        headers: tuple[MatrixHeader, ...],
    ) -> tuple[Diagnostic, ...]:
        """Warn when populated matrix rows lack an individual identifier.

        Args:
            worksheet: Worksheet containing the matrix section.
            start_row: Inclusive first section row.
            bottom_row: Inclusive final section row.
            identifier_column: One-based physical row-identifier column.
            headers: Resolved matrix value columns checked for populated values.
        """

        diagnostics: list[Diagnostic] = []
        for row in range(start_row, bottom_row + 1):
            if worksheet.cell(row, identifier_column).value is not None:
                continue
            if not any(
                worksheet.cell(row, header.source_column).value is not None for header in headers
            ):
                continue
            diagnostics.append(
                Diagnostic(
                    DiagnosticCode.MISSING_ROW_IDENTIFIER,
                    "matrix row contains values but no identifier; no identifier was propagated",
                    severity=Severity.WARNING,
                    sheet=worksheet.title,
                    address=Coordinate(row, identifier_column).a1,
                )
            )
        return tuple(diagnostics)

    def _iter_named_range_info(self) -> Iterator[NamedRangeInfo]:
        """Yield workbook- and worksheet-scoped defined-name metadata."""

        for name, definition in self._workbook.defined_names.items():
            self._checkpoint()
            yield self._named_range_info(name, definition, scope=None)
        for worksheet in self._workbook.worksheets:
            self._checkpoint()
            for name, definition in worksheet.defined_names.items():
                self._checkpoint()
                yield self._named_range_info(name, definition, scope=worksheet.title)

    def _named_range_info(
        self,
        name: str,
        definition: Any,
        *,
        scope: str | None,
    ) -> NamedRangeInfo:
        """Resolve one defined name into rectangular destinations when possible.

        Args:
            name: Authored defined name.
            definition: OpenPyXL defined-name object to resolve.
            scope: Worksheet name for a local definition, or ``None`` for workbook
                scope.
        """

        destinations: list[RangeReference] = []
        unresolved = False
        try:
            raw_destinations = tuple(definition.destinations)
        except (AttributeError, TypeError, ValueError):
            raw_destinations = ()
            unresolved = True
        for sheet, cell_range in raw_destinations:
            try:
                bounds = self._parse_rectangle(str(cell_range), sheet=str(sheet))
            except ExcelDataReaderError:
                unresolved = True
                continue
            destinations.append(RangeReference(str(sheet), bounds))
        if not destinations:
            unresolved = True
        return NamedRangeInfo(
            name=str(name),
            scope=scope,
            value=str(definition.value),
            destinations=tuple(destinations),
            is_dynamic=str(getattr(definition, "type", "")).upper() == "FUNC",
            is_resolvable=bool(destinations) and not unresolved,
        )

    def _table_info(self, worksheet: Worksheet, table: Table) -> NativeTableInfo:
        """Translate authored table metadata for workbook inventory.

        Args:
            worksheet: Worksheet containing the authored table.
            table: OpenPyXL table definition to translate.
        """

        bounds = self._parse_rectangle(str(table.ref), sheet=worksheet.title)
        totals_count = self._optional_int(table.totalsRowCount)
        if totals_count == 0 and table.totalsRowShown:
            totals_count = 1
        return NativeTableInfo(
            name=self._table_name(table),
            sheet=worksheet.title,
            bounds=bounds,
            column_names=tuple(str(item) for item in table.column_names),
            header_row_count=self._optional_int(table.headerRowCount),
            totals_row_count=totals_count,
        )

    @staticmethod
    def _table_name(table: Table) -> str:
        """Return the authored display name with a stable fallback.

        Args:
            table: OpenPyXL table definition whose name is requested.
        """

        return str(table.displayName or table.name)

    @staticmethod
    def _optional_int(value: Any) -> int:
        """Coerce optional numeric workbook metadata to a concrete integer.

        Args:
            value: Optional numeric value from workbook metadata.
        """

        return 0 if value is None else int(value)

    @staticmethod
    def _column_name(raw: Any | None, position: int) -> str:
        """Return an authored header or a stable synthetic column name.

        Args:
            raw: Authored header value, if present.
            position: One-based logical position used in the synthetic fallback.
        """

        if raw is None or not normalize_header(raw):
            return f"column_{position}"
        return str(raw)

    @staticmethod
    def _columns_are_adjacent(columns: tuple[int, ...]) -> bool:
        """Return whether selected physical columns form one contiguous run.

        Args:
            columns: One-based physical column indexes to inspect.
        """

        ordered = sorted(columns)
        return ordered[-1] - ordered[0] + 1 == len(ordered)

    @staticmethod
    def _header_signature(match: TableMatch) -> tuple[str, int, tuple[int, ...]]:
        """Return the structural identity used to compare discovery matches.

        Args:
            match: Table match whose identity is computed.
        """

        return (
            match.sheet,
            match.header_row or match.bounds.top,
            tuple(column.source_column for column in match.columns),
        )

    @staticmethod
    def _deduplicate_matches(matches: list[TableMatch]) -> list[TableMatch]:
        """Deduplicate matches while preferring authored native tables.

        Args:
            matches: Candidate matches to deduplicate by structural identity.
        """

        unique: dict[tuple[str, int, tuple[int, ...]], TableMatch] = {}
        for match in matches:
            signature = ExcelReader._header_signature(match)
            existing = unique.get(signature)
            if existing is None or match.source is MatchSource.NATIVE_TABLE:
                unique[signature] = match
        return list(unique.values())

    def _parse_rectangle(self, value: str, *, sheet: str) -> Rectangle:
        """Parse one finite A1 rectangle or raise an invalid-range diagnostic.

        Args:
            value: Finite rectangular A1 reference to parse.
            sheet: Worksheet name included in any resulting diagnostic.
        """

        try:
            min_col, min_row, max_col, max_row = range_boundaries(value)
            if None in {min_col, min_row, max_col, max_row}:
                raise ValueError("range must have finite row and column bounds")
            return Rectangle(int(min_row), int(min_col), int(max_row), int(max_col))
        except (TypeError, ValueError) as error:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_RANGE,
                    f"{value!r} is not one finite rectangular A1 range",
                    sheet=sheet,
                )
            ) from error

    def _coerce_query_rectangle(
        self,
        value: Rectangle | str | None,
        *,
        sheet: str | None,
    ) -> Rectangle | None:
        """Normalize an optional query range into a rectangle.

        Args:
            value: Rectangle, A1 range, or ``None`` to normalize.
            sheet: Optional worksheet name included in diagnostics.
        """

        if value is None or isinstance(value, Rectangle):
            return value
        if not isinstance(value, str):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_RANGE,
                    "within must be a Rectangle or finite rectangular A1 range",
                    sheet=sheet,
                )
            )
        return self._parse_rectangle(value, sheet=sheet or "<query>")

    def _coerce_query_coordinate(
        self,
        value: Coordinate | str | None,
        *,
        sheet: str | None,
    ) -> Coordinate | None:
        """Normalize an optional query location into one coordinate.

        Args:
            value: Coordinate, single-cell A1 reference, or ``None`` to normalize.
            sheet: Optional worksheet name included in diagnostics.
        """

        if value is None or isinstance(value, Coordinate):
            return value
        if not isinstance(value, str):
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_RANGE,
                    "near must be a Coordinate or one A1 cell address",
                    sheet=sheet,
                )
            )
        bounds = self._parse_rectangle(value, sheet=sheet or "<query>")
        if bounds.area != 1:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.INVALID_RANGE,
                    "near must identify exactly one cell",
                    sheet=sheet,
                    address=bounds.a1,
                )
            )
        return Coordinate(bounds.top, bounds.left)

    @staticmethod
    def _query_scan_bounds(
        worksheet: Worksheet,
        within: Rectangle | None,
        *,
        extra_columns: int = 0,
        max_column: int = _OOXML_MAX_COLUMN,
    ) -> Rectangle | None:
        """Bound a query scan, including any space for trailing blank pattern entries.

        Args:
            worksheet: Worksheet whose apparent dimensions bound the scan.
            within: Optional inclusive query window.
            extra_columns: Maximum blank columns needed beyond the last populated column.
            max_column: Last physical column allowed by the workbook format.
        """

        right = int(worksheet.max_column)
        if within is not None and within.left > right:
            return None
        if extra_columns:
            right = min(right + extra_columns, max_column)
        apparent = Rectangle(1, 1, int(worksheet.max_row), right)
        if within is None:
            return apparent
        top = max(apparent.top, within.top)
        left = max(apparent.left, within.left)
        bottom = min(apparent.bottom, within.bottom)
        right = min(apparent.right, within.right)
        if bottom < top or right < left:
            return None
        return Rectangle(top, left, bottom, right)

    @staticmethod
    def _distance_to_match(coordinate: Coordinate, match: TableMatch) -> int:
        """Return Manhattan distance from a coordinate to a match rectangle.

        Args:
            coordinate: Reference worksheet coordinate.
            match: Table match whose bounds are measured.
        """

        return ExcelReader._distance_to_rectangle(coordinate, match.bounds)

    @staticmethod
    def _distance_to_rectangle(coordinate: Coordinate, bounds: Rectangle) -> int:
        """Return Manhattan distance from a coordinate to inclusive bounds.

        Args:
            coordinate: Reference worksheet coordinate.
            bounds: Inclusive rectangle to measure.
        """

        row_distance = max(
            bounds.top - coordinate.row,
            0,
            coordinate.row - bounds.bottom,
        )
        column_distance = max(
            bounds.left - coordinate.column,
            0,
            coordinate.column - bounds.right,
        )
        return row_distance + column_distance

    def _enforce_scan_limit(
        self,
        worksheet: Worksheet,
        *,
        bounds: Rectangle | None = None,
    ) -> None:
        """Reject a worksheet scan whose rectangular cell count exceeds its limit.

        Args:
            worksheet: Worksheet whose scan area is checked.
            bounds: Optional explicit scan bounds; defaults to worksheet dimensions.
        """

        scan_bounds = bounds or Rectangle(
            1,
            1,
            int(worksheet.max_row),
            int(worksheet.max_column),
        )
        apparent_cells = scan_bounds.area
        if apparent_cells > self.max_scan_cells:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.SCAN_LIMIT_EXCEEDED,
                    f"scan area is {apparent_cells:,} cells; limit is {self.max_scan_cells:,}",
                    sheet=worksheet.title,
                    address=scan_bounds.a1,
                )
            )

    @staticmethod
    def _apparent_bounds(worksheet: Worksheet) -> Rectangle | None:
        """Return worksheet dimensions unless the sheet is effectively empty.

        Args:
            worksheet: Worksheet whose apparent dimensions are inspected.
        """

        if (
            worksheet.max_row == 1
            and worksheet.max_column == 1
            and worksheet["A1"].value is None
            and not worksheet["A1"].has_style
            and not worksheet.merged_cells.ranges
        ):
            return None
        return Rectangle(1, 1, int(worksheet.max_row), int(worksheet.max_column))

    @staticmethod
    def _hidden_rows(worksheet: Worksheet) -> set[int]:
        """Return one-based indexes of rows marked hidden.

        Args:
            worksheet: Worksheet whose row dimensions are inspected.
        """

        return {
            int(index) for index, dimension in worksheet.row_dimensions.items() if dimension.hidden
        }

    @staticmethod
    def _hidden_columns(worksheet: Worksheet) -> set[int]:
        """Expand hidden column dimensions into one-based physical indexes.

        Args:
            worksheet: Worksheet whose column dimensions are inspected.
        """

        hidden: set[int] = set()
        for key, dimension in worksheet.column_dimensions.items():
            if not dimension.hidden:
                continue
            minimum = int(dimension.min or column_index_from_string(key))
            maximum = int(dimension.max or minimum)
            hidden.update(range(minimum, maximum + 1))
        return hidden
