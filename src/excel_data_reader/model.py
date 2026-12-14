"""Adapter-neutral immutable result models."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from enum import StrEnum
from types import MappingProxyType
from typing import Any

from excel_data_reader.diagnostics import (
    Diagnostic,
    DiagnosticCode,
    ExcelDataReaderError,
)
from excel_data_reader.normalization import normalize_header


class ValueMode(StrEnum):
    FORMULA = "formula"
    CACHED = "cached"
    BOTH = "both"


class WorkbookFormat(StrEnum):
    OOXML = "ooxml"
    LEGACY_XLS = "xls"


class MatchSource(StrEnum):
    EXPLICIT_RANGE = "explicit_range"
    NATIVE_TABLE = "native_table"
    NAMED_RANGE = "named_range"
    HEADER = "header"


class Confidence(StrEnum):
    STRUCTURAL = "structural"
    HIGH = "high"


class BodyPolicyMode(StrEnum):
    BLANK_ROWS = "blank_rows"
    LAST_POPULATED = "last_populated"
    EXPLICIT = "explicit"
    STOP_BEFORE = "stop_before"
    STOP_AT = "stop_at"


class CandidateReason(StrEnum):
    OUTSIDE_WITHIN = "outside_within"
    MISSING_REQUIRED_HEADERS = "missing_required_headers"
    COLUMN_PATTERN_MISMATCH = "column_pattern_mismatch"
    NON_ADJACENT_COLUMNS = "non_adjacent_columns"
    EXPLICIT_BOTTOM_BEFORE_HEADER = "explicit_bottom_before_header"
    MISSING_STOP_MARKER = "missing_stop_marker"
    AMBIGUOUS_STOP_MARKER = "ambiguous_stop_marker"
    SHADOWED_BY_NATIVE_TABLE = "shadowed_by_native_table"
    FARTHER_FROM_NEAR = "farther_from_near"
    CANDIDATE_LIMIT = "candidate_limit"


class MatrixBoundarySource(StrEnum):
    """Evidence that determined the final row of an unpivoted matrix section."""

    MERGED_SECTION = "merged_section"
    NEXT_SECTION = "next_section"
    BLANK_ROWS = "blank_rows"
    LAST_POPULATED = "last_populated"
    EXPLICIT = "explicit"


@dataclass(frozen=True)
class BodyPolicy:
    """Choose how a header-discovered table body ends.

    Native Excel Tables always keep their authored boundary. Header-scoped
    markers apply to ordinary header-inferred bodies.
    """

    mode: BodyPolicyMode = BodyPolicyMode.BLANK_ROWS
    blank_rows: int = 2
    bottom_row: int | None = None
    marker: str | None = None
    marker_columns: tuple[str, ...] | None = None
    marker_header: str | None = None

    def __post_init__(self) -> None:
        """Normalize the mode and reject inconsistent boundary settings."""

        object.__setattr__(self, "mode", BodyPolicyMode(self.mode))
        if self.mode is BodyPolicyMode.BLANK_ROWS and self.blank_rows < 1:
            raise ValueError("blank_rows must be at least one")
        if self.mode is BodyPolicyMode.EXPLICIT:
            if self.bottom_row is None or self.bottom_row < 1:
                raise ValueError("explicit body policy requires a positive bottom_row")
        elif self.bottom_row is not None:
            raise ValueError("bottom_row is only valid for the explicit body policy")

        if self.mode in (BodyPolicyMode.STOP_BEFORE, BodyPolicyMode.STOP_AT):
            if not isinstance(self.marker, str) or not normalize_header(self.marker):
                raise ValueError("marker must be nonempty text after normalization")
            if self.marker_header is not None:
                if self.marker_columns is not None:
                    raise ValueError("marker_header and marker_columns are mutually exclusive")
                if not isinstance(self.marker_header, str) or not normalize_header(
                    self.marker_header
                ):
                    raise ValueError("marker_header must be nonempty text after normalization")
            columns = self._marker_columns_tuple(self.marker_columns)
            if columns is not None:
                normalized_columns = []
                for column in columns:
                    if (
                        not isinstance(column, str)
                        or not 1 <= len(column) <= 3
                        or not column.isascii()
                        or not column.isalpha()
                        or (len(column) == 3 and column.upper() > "XFD")
                    ):
                        raise ValueError(f"invalid Excel marker column {column!r}")
                    normalized_columns.append(column.upper())
                if len(set(normalized_columns)) != len(normalized_columns):
                    raise ValueError("marker columns must be unique")
                object.__setattr__(self, "marker_columns", tuple(normalized_columns))
        elif (
            self.marker is not None
            or self.marker_columns is not None
            or self.marker_header is not None
        ):
            raise ValueError(
                "marker, marker_columns, and marker_header require a marker body policy"
            )

    @staticmethod
    def _marker_columns_tuple(columns: Sequence[str] | None) -> tuple[str, ...] | None:
        """Freeze optional marker columns and reject non-sequence or empty input.

        Args:
            columns: Physical Excel column letters, or None when no letters are specified.
        """

        if columns is None:
            return None
        if not isinstance(columns, Sequence) or isinstance(columns, (str, bytes, bytearray)):
            raise TypeError("marker columns must be a sequence of Excel column letters")
        if not columns:
            raise ValueError("marker columns must contain at least one Excel column letter")
        return tuple(columns)

    @classmethod
    def until_blank_rows(cls, count: int = 2) -> BodyPolicy:
        """Stop a discovered body after the requested consecutive blank rows.

        Args:
            count: Number of consecutive blank rows that ends the table body.
        """

        return cls(BodyPolicyMode.BLANK_ROWS, blank_rows=count)

    @classmethod
    def last_populated(cls) -> BodyPolicy:
        """Continue a discovered body through its last populated selected cell."""

        return cls(BodyPolicyMode.LAST_POPULATED)

    @classmethod
    def through_row(cls, bottom_row: int) -> BodyPolicy:
        """Use an explicit one-based bottom row for a discovered body.

        Args:
            bottom_row: One-based worksheet row at which the table body ends.
        """

        return cls(BodyPolicyMode.EXPLICIT, bottom_row=bottom_row)

    @classmethod
    def stop_before(
        cls, marker: str, *, columns: Sequence[str] | None = None, header: str | None = None
    ) -> BodyPolicy:
        """End a discovered body before the marker row and trim trailing blanks.

        Omit both scopes to search every scan column.

        Args:
            marker: Authored text to match after exact normalization.
            columns: Physical Excel columns to search, exclusive with header.
            header: Required query header or alias whose selected column to search.
        """

        return cls(
            BodyPolicyMode.STOP_BEFORE,
            marker=marker,
            marker_columns=cls._marker_columns_tuple(columns),
            marker_header=header,
        )

    @classmethod
    def stop_at(
        cls, marker: str, *, columns: Sequence[str] | None = None, header: str | None = None
    ) -> BodyPolicy:
        """End a discovered body at the marker row, including that row.

        Omit both scopes to search every scan column.

        Args:
            marker: Authored text to match after exact normalization.
            columns: Physical Excel columns to search, exclusive with header.
            header: Required query header or alias whose selected column to search.
        """

        return cls(
            BodyPolicyMode.STOP_AT,
            marker=marker,
            marker_columns=cls._marker_columns_tuple(columns),
            marker_header=header,
        )


@dataclass(frozen=True)
class Capture:
    """Select a column with a blank header under the supplied output name."""

    name: str


@dataclass(frozen=True)
class SkipBlank:
    """Match one blank header cell without selecting its column."""


@dataclass(frozen=True)
class TableQuery:
    """A reusable, deterministic header-table query."""

    required_headers: Sequence[str] = ()
    optional_headers: Sequence[str] = ()
    aliases: Mapping[str, Sequence[str]] = field(default_factory=dict)
    sheet: str | None = None
    allow_non_adjacent_columns: bool = True
    body: BodyPolicy = field(default_factory=BodyPolicy)
    near: Coordinate | str | None = None
    within: Rectangle | str | None = None
    column_pattern: Sequence[str | Capture | SkipBlank] | None = field(
        default=None, metadata={"omit_if_none": True}
    )

    def __post_init__(self) -> None:
        """Freeze header, alias, and pattern sequences into immutable values."""

        required = self._headers_tuple(self.required_headers)
        optional = self._headers_tuple(self.optional_headers)
        aliases = {
            str(header): self._headers_tuple(values) for header, values in self.aliases.items()
        }
        object.__setattr__(self, "required_headers", required)
        object.__setattr__(self, "optional_headers", optional)
        object.__setattr__(self, "aliases", MappingProxyType(aliases))
        if self.column_pattern is not None:
            pattern = self.column_pattern
            object.__setattr__(
                self, "column_pattern", (pattern,) if isinstance(pattern, str) else tuple(pattern)
            )

    @staticmethod
    def _headers_tuple(values: Sequence[str] | str) -> tuple[str, ...]:
        """Coerce one header or a header sequence into an immutable tuple.

        Args:
            values: Single header string or ordered header sequence.
        """

        if isinstance(values, str):
            return (values,)
        return tuple(values)


@dataclass(frozen=True)
class BlankRowSeparator:
    """Declare the consecutive blank-row run that separates row blocks.

    Attributes:
        min_rows: Minimum number of consecutive blank rows required to split two
            populated row blocks.
    """

    min_rows: int = 2

    def __post_init__(self) -> None:
        """Reject non-positive or non-integer separator lengths."""

        if isinstance(self.min_rows, bool) or not isinstance(self.min_rows, int):
            raise TypeError("min_rows must be an integer")
        if self.min_rows < 1:
            raise ValueError("min_rows must be at least one")


@dataclass(frozen=True)
class RowBlockQuery:
    """Describe explicit shared headers and a finite blank-separated data scan.

    Attributes:
        sheet: Exact worksheet name containing the header and data ranges.
        header_range: Finite one-row A1 range supplying authored column names.
        scan_range: Finite A1 rectangle whose populated rows may form blocks.
        separator: Blank-row run required to separate adjacent blocks.
        max_blocks: Optional maximum number of physical blocks to discover from the
            beginning of the scan range.
        column_names: Explicit logical output names keyed by physical Excel column
            letters.
    """

    sheet: str
    header_range: Rectangle | str
    scan_range: Rectangle | str
    separator: BlankRowSeparator = field(default_factory=BlankRowSeparator)
    max_blocks: int | None = None
    column_names: Mapping[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        """Freeze column names and reject invalid query fields."""

        if not isinstance(self.sheet, str) or not self.sheet:
            raise ValueError("sheet must be a non-empty string")
        for name, value in (
            ("header_range", self.header_range),
            ("scan_range", self.scan_range),
        ):
            if not isinstance(value, (Rectangle, str)):
                raise TypeError(f"{name} must be a Rectangle or finite A1 range")
            if isinstance(value, str) and not value.strip():
                raise ValueError(f"{name} must not be empty")
        if not isinstance(self.separator, BlankRowSeparator):
            raise TypeError("separator must be a BlankRowSeparator")
        if self.max_blocks is not None:
            if isinstance(self.max_blocks, bool) or not isinstance(self.max_blocks, int):
                raise TypeError("max_blocks must be an integer or None")
            if self.max_blocks < 1:
                raise ValueError("max_blocks must be at least one")
        if not isinstance(self.column_names, Mapping):
            raise TypeError("column_names must be a mapping")
        column_names: dict[str, str] = {}
        for source_column, name in self.column_names.items():
            if not isinstance(source_column, str):
                raise TypeError("column_names keys must be Excel column letters")
            normalized_source = source_column.strip().upper()
            if not normalized_source or any(
                character < "A" or character > "Z" for character in normalized_source
            ):
                raise ValueError("column_names keys must be Excel column letters")
            if normalized_source in column_names:
                raise ValueError(f"column_names contains duplicate column {normalized_source!r}")
            if not isinstance(name, str):
                raise TypeError("column_names values must be strings")
            if not normalize_header(name):
                raise ValueError("column_names values must not be empty")
            column_names[normalized_source] = name
        object.__setattr__(self, "column_names", MappingProxyType(column_names))


@dataclass(frozen=True)
class MatrixQuery:
    """A deterministic query for row-sectioned matrices with hierarchical headers.

    Attributes:
        sections: Required logical section labels matched with exact normalization.
        header_level_names: Field names assigned to the hierarchical levels in long
            records; the number of names declares the required header depth.
        aliases: Alternate exact-normalized labels keyed by a declared section.
        sheet: Optional exact worksheet name used to limit discovery.
        within: Optional finite A1 rectangle used to limit discovery and scan cost.
        body: Blank-row, last-populated, or explicit fallback for an unmerged section label.
        header_rows: Optional one-based row override with one row per header level.
        identifier_column: Optional one-based index or Excel column letters identifying
            the row-key column.
    """

    sections: Sequence[str]
    header_level_names: Sequence[str] = ("group", "attribute")
    aliases: Mapping[str, Sequence[str]] = field(default_factory=dict)
    sheet: str | None = None
    within: Rectangle | str | None = None
    body: BodyPolicy = field(default_factory=BodyPolicy)
    header_rows: Sequence[int] | None = None
    identifier_column: int | str | None = None

    def __post_init__(self) -> None:
        """Freeze sequences and reject ambiguous or inconsistent query fields."""

        sections = self._text_tuple(self.sections)
        level_names = self._text_tuple(self.header_level_names)
        normalized_sections = tuple(normalize_header(value) for value in sections)
        normalized_levels = tuple(normalize_header(value) for value in level_names)
        if not sections or any(not value for value in normalized_sections):
            raise ValueError("at least one non-empty matrix section is required")
        if len(set(normalized_sections)) != len(normalized_sections):
            raise ValueError("matrix sections must be unique after normalization")
        if not level_names or any(not value for value in normalized_levels):
            raise ValueError("at least one non-empty matrix header level name is required")
        if len(set(normalized_levels)) != len(normalized_levels):
            raise ValueError("matrix header level names must be unique after normalization")
        reserved = {
            "section",
            "identifier",
            "value",
            "source sheet",
            "source cell",
            "source row",
            "source column",
            "identifier cell",
        }
        collisions = sorted(set(normalized_levels) & reserved)
        if collisions:
            raise ValueError(
                "matrix header level names conflict with record fields: " + ", ".join(collisions)
            )

        aliases = {
            str(section): self._text_tuple(values) for section, values in self.aliases.items()
        }
        header_rows = None if self.header_rows is None else tuple(self.header_rows)
        if header_rows is not None:
            if len(header_rows) != len(level_names):
                raise ValueError("header_rows must contain one row for each header level")
            if (
                any(
                    isinstance(row, bool) or not isinstance(row, int) or row < 1
                    for row in header_rows
                )
                or tuple(sorted(header_rows)) != header_rows
                or len(set(header_rows)) != len(header_rows)
            ):
                raise ValueError("header_rows must be unique positive integers in ascending order")

        identifier_column = self.identifier_column
        if isinstance(identifier_column, str):
            identifier_column = identifier_column.strip().upper()
            if not identifier_column or not identifier_column.isalpha():
                raise ValueError("identifier_column must be a positive index or column letters")
        elif identifier_column is not None and (
            isinstance(identifier_column, bool)
            or not isinstance(identifier_column, int)
            or identifier_column < 1
        ):
            raise ValueError("identifier_column must be a positive index or column letters")
        if not isinstance(self.body, BodyPolicy):
            raise TypeError("body must be a BodyPolicy")

        object.__setattr__(self, "sections", sections)
        object.__setattr__(self, "header_level_names", level_names)
        object.__setattr__(self, "aliases", MappingProxyType(aliases))
        object.__setattr__(self, "header_rows", header_rows)
        object.__setattr__(self, "identifier_column", identifier_column)

    @staticmethod
    def _text_tuple(values: Sequence[str] | str) -> tuple[str, ...]:
        """Coerce one string or an ordered string sequence into a tuple.

        Args:
            values: Single string or ordered sequence to freeze.
        """

        if isinstance(values, str):
            return (values,)
        return tuple(str(value) for value in values)


def _column_index(letters: str) -> int:
    """Convert validated uppercase Excel letters to a one-based column index.

    Args:
        letters: Validated uppercase physical column letters.
    """

    index = 0
    for letter in letters:
        index = index * 26 + ord(letter) - ord("A") + 1
    return index


def _column_letters(index: int) -> str:
    """Convert a positive one-based column index to Excel letters.

    Args:
        index: Positive one-based worksheet column index.
    """

    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


@dataclass(frozen=True, order=True)
class Coordinate:
    row: int
    column: int

    def __post_init__(self) -> None:
        """Reject coordinates outside Excel's one-based address space."""

        if self.row < 1 or self.column < 1:
            raise ValueError("worksheet coordinates are one-based")

    @property
    def a1(self) -> str:
        """Return the coordinate in A1 notation."""

        return f"{_column_letters(self.column)}{self.row}"


@dataclass(frozen=True)
class Rectangle:
    top: int
    left: int
    bottom: int
    right: int

    def __post_init__(self) -> None:
        """Reject inverted or non-positive rectangle bounds."""

        if min(self.top, self.left) < 1 or self.bottom < self.top or self.right < self.left:
            raise ValueError("invalid worksheet rectangle")

    @property
    def height(self) -> int:
        """Return the inclusive row count."""

        return self.bottom - self.top + 1

    @property
    def width(self) -> int:
        """Return the inclusive column count."""

        return self.right - self.left + 1

    @property
    def area(self) -> int:
        """Return the number of cells in the rectangle."""

        return self.height * self.width

    @property
    def a1(self) -> str:
        """Return the rectangle in compact A1 notation."""

        start = Coordinate(self.top, self.left).a1
        end = Coordinate(self.bottom, self.right).a1
        return start if start == end else f"{start}:{end}"

    def contains(self, coordinate: Coordinate) -> bool:
        """Return whether a coordinate lies inside the inclusive bounds.

        Args:
            coordinate: Worksheet coordinate to test.
        """

        return (
            self.top <= coordinate.row <= self.bottom
            and self.left <= coordinate.column <= self.right
        )

    def contains_rectangle(self, rectangle: Rectangle) -> bool:
        """Return whether another rectangle lies fully inside these bounds.

        Args:
            rectangle: Worksheet rectangle to test.
        """

        return (
            self.top <= rectangle.top
            and self.left <= rectangle.left
            and self.bottom >= rectangle.bottom
            and self.right >= rectangle.right
        )


@dataclass(frozen=True)
class HeaderEvidence:
    requested_header: str
    required: bool
    coordinates: tuple[Coordinate, ...]
    raw_headers: tuple[str, ...]

    @property
    def matched(self) -> bool:
        """Return whether at least one physical header supplied evidence."""

        return bool(self.raw_headers)


@dataclass(frozen=True)
class StopMarkerEvidence:
    """Preserve the physical coordinate and raw authored text of a matched stop marker."""

    coordinate: Coordinate
    raw_text: str


@dataclass(frozen=True)
class SheetScan:
    sheet: str
    bounds: Rectangle | None
    cells_considered: int
    completed: bool
    diagnostics: tuple[Diagnostic, ...] = ()


@dataclass(frozen=True)
class DiscoveryCandidate:
    sheet: str
    source: MatchSource
    header_row: int | None
    bounds: Rectangle | None
    evidence: tuple[HeaderEvidence, ...]
    produced_matches: int
    selected: bool
    reasons: tuple[CandidateReason, ...] = ()
    name: str | None = None
    distance_from_near: int | None = None
    stop_marker: StopMarkerEvidence | None = None
    pattern_mismatch: Coordinate | None = field(default=None, metadata={"omit_if_none": True})


@dataclass(frozen=True)
class RangeReference:
    sheet: str
    bounds: Rectangle

    @property
    def a1(self) -> str:
        """Return the sheet-qualified range in A1 notation."""

        return f"'{self.sheet}'!{self.bounds.a1}"


@dataclass(frozen=True)
class FormulaValue:
    formula: Any
    cached: Any


@dataclass(frozen=True)
class CellData:
    sheet: str
    coordinate: Coordinate
    value: Any
    formula: Any | None
    cached_value: Any
    data_type: str
    number_format: str
    is_date: bool
    hidden_row: bool
    hidden_column: bool

    @property
    def address(self) -> str:
        """Return the source cell coordinate in A1 notation."""

        return self.coordinate.a1


@dataclass(frozen=True)
class AnchorValueMatch:
    """One text anchor and the cell selected by a signed two-axis offset.

    Attributes:
        anchor_cell: Physical cell whose normalized text matched the requested anchor.
        value_cell: Physical cell selected by the requested offsets.
        row_offset: Signed row delta from the anchor to the selected cell.
        column_offset: Signed column delta from the anchor to the selected cell.
    """

    anchor_cell: CellData
    value_cell: CellData
    row_offset: int
    column_offset: int

    @property
    def value(self) -> Any:
        """Return the typed value stored in the selected offset cell."""

        return self.value_cell.value


@dataclass(frozen=True)
class AnchorValueMatchSet:
    """All eligible matches for one anchor-relative value lookup.

    Attributes:
        matches: Eligible matches in workbook and row-major order.
        diagnostics: Stable discovery diagnostics, including incomplete scans.
    """

    matches: tuple[AnchorValueMatch, ...]
    diagnostics: tuple[Diagnostic, ...] = ()

    def require_one(self) -> AnchorValueMatch:
        """Return the sole match or raise stable not-found or ambiguity diagnostics."""

        if len(self.matches) == 1:
            incomplete = tuple(
                diagnostic
                for diagnostic in self.diagnostics
                if diagnostic.code is DiagnosticCode.SCAN_LIMIT_EXCEEDED
            )
            if incomplete:
                raise ExcelDataReaderError(incomplete)
            return self.matches[0]
        if not self.matches:
            diagnostics = self.diagnostics or (
                Diagnostic(DiagnosticCode.ANCHOR_NOT_FOUND, "no anchor value matched the query"),
            )
            raise ExcelDataReaderError(diagnostics)
        locations = ", ".join(
            f"{match.anchor_cell.sheet}!{match.anchor_cell.address}" for match in self.matches
        )
        raise ExcelDataReaderError(
            Diagnostic(
                DiagnosticCode.AMBIGUOUS_ANCHOR,
                f"anchor query matched {len(self.matches)} cells: {locations}",
            )
        )


@dataclass(frozen=True)
class ColumnInfo:
    name: str
    source_column: int
    raw_header: Any | None = None
    requested_header: str | None = None
    header_coordinate: Coordinate | None = None


@dataclass(frozen=True)
class TableMatch:
    sheet: str
    bounds: Rectangle
    columns: tuple[ColumnInfo, ...]
    data_start_row: int
    data_end_row: int
    source: MatchSource
    confidence: Confidence
    header_row: int | None = None
    name: str | None = None
    diagnostics: tuple[Diagnostic, ...] = ()
    stop_marker: StopMarkerEvidence | None = None

    @property
    def range(self) -> str:
        """Return the matched rectangle in A1 notation."""

        return self.bounds.a1

    @property
    def is_empty(self) -> bool:
        """Return whether the match contains no data rows."""

        return self.data_end_row < self.data_start_row


@dataclass(frozen=True)
class MatchSet:
    matches: tuple[TableMatch, ...]
    diagnostics: tuple[Diagnostic, ...] = ()

    def require_one(self) -> TableMatch:
        """Return the sole match from a complete scan or raise structured diagnostics."""

        incomplete = tuple(
            diagnostic
            for diagnostic in self.diagnostics
            if diagnostic.code is DiagnosticCode.SCAN_LIMIT_EXCEEDED
        )
        if incomplete:
            raise ExcelDataReaderError(incomplete)
        if len(self.matches) == 1:
            return self.matches[0]
        if not self.matches:
            diagnostics = self.diagnostics or (
                Diagnostic(DiagnosticCode.TABLE_NOT_FOUND, "no table matched the query"),
            )
            raise ExcelDataReaderError(diagnostics)
        locations = ", ".join(f"{match.sheet}!{match.range}" for match in self.matches)
        raise ExcelDataReaderError(
            Diagnostic(
                DiagnosticCode.AMBIGUOUS_TABLE,
                f"query matched {len(self.matches)} tables: {locations}",
            )
        )


@dataclass(frozen=True)
class DiscoveryReport:
    query: TableQuery
    result: MatchSet
    scans: tuple[SheetScan, ...]
    candidates: tuple[DiscoveryCandidate, ...]

    @property
    def selected_matches(self) -> tuple[TableMatch, ...]:
        """Return the final matches selected by discovery."""

        return self.result.matches

    @property
    def diagnostics(self) -> tuple[Diagnostic, ...]:
        """Return diagnostics attached to the discovery result."""

        return self.result.diagnostics


@dataclass(frozen=True)
class DataRow:
    source_row: int
    cells: tuple[CellData, ...]

    @property
    def values(self) -> tuple[Any, ...]:
        """Return cell values in logical column order."""

        return tuple(cell.value for cell in self.cells)


@dataclass(frozen=True)
class TableData:
    match: TableMatch
    rows: tuple[DataRow, ...]

    @property
    def columns(self) -> tuple[ColumnInfo, ...]:
        """Return the logical columns selected by the match."""

        return self.match.columns

    @property
    def values(self) -> tuple[tuple[Any, ...], ...]:
        """Return table values as immutable rows in logical column order."""

        return tuple(row.values for row in self.rows)

    def records(self) -> tuple[Mapping[str, Any], ...]:
        """Return immutable name-to-value rows when logical column names are unique."""

        names = tuple(column.name for column in self.columns)
        normalized = tuple(normalize_header(name) for name in names)
        duplicates = sorted({name for name in normalized if normalized.count(name) > 1})
        if duplicates:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.DUPLICATE_HEADER,
                    "normalized column names are not unique: " + ", ".join(duplicates),
                    sheet=self.match.sheet,
                    address=(
                        Coordinate(self.match.header_row, self.match.bounds.left).a1
                        if self.match.header_row is not None
                        else None
                    ),
                )
            )
        return tuple(
            MappingProxyType(dict(zip(names, row.values, strict=True))) for row in self.rows
        )


@dataclass(frozen=True)
class RowBlockMatch:
    """One ordinal blank-separated row block with shared column metadata.

    Attributes:
        ordinal: Stable one-based physical order within the query scan.
        sheet: Worksheet containing the block.
        header_range: One-row range supplying authored shared headers.
        data_bounds: Inclusive physical bounds of this block's data rows.
        columns: Shared physical and logical column metadata.
        separator_after: Blank rectangle separating this block from the next one.
        diagnostics: Warnings attached specifically to this block.
    """

    ordinal: int
    sheet: str
    header_range: Rectangle
    data_bounds: Rectangle
    columns: tuple[ColumnInfo, ...]
    separator_after: Rectangle | None = None
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def range(self) -> str:
        """Return the block's data rectangle in A1 notation."""

        return self.data_bounds.a1


@dataclass(frozen=True)
class RowBlockMatchSet:
    """Ordered row-block matches plus discovery diagnostics.

    Attributes:
        matches: Row blocks in physical top-to-bottom order.
        diagnostics: Stable discovery warnings or errors.
    """

    matches: tuple[RowBlockMatch, ...]
    diagnostics: tuple[Diagnostic, ...] = ()

    def require_count(self, expected: int) -> tuple[RowBlockMatch, ...]:
        """Return all matches when their count equals the caller's expectation.

        Args:
            expected: Required non-negative number of discovered row blocks.
        """

        if isinstance(expected, bool) or not isinstance(expected, int):
            raise TypeError("expected must be an integer")
        if expected < 0:
            raise ValueError("expected must not be negative")
        if len(self.matches) == expected:
            return self.matches
        locations = ", ".join(f"{match.sheet}!{match.range}" for match in self.matches)
        message = f"expected {expected} row blocks but discovered {len(self.matches)}"
        if locations:
            message += f": {locations}"
        sheet = self.matches[0].sheet if self.matches else None
        raise ExcelDataReaderError(
            (
                Diagnostic(
                    DiagnosticCode.ROW_BLOCK_COUNT_MISMATCH,
                    message,
                    sheet=sheet,
                ),
                *self.diagnostics,
            )
        )


@dataclass(frozen=True)
class RowBlockData:
    """Coordinate-preserving rows extracted from one row-block match.

    Attributes:
        match: Discovered row block and its shared columns.
        rows: Physical data rows, including short internal blank runs.
    """

    match: RowBlockMatch
    rows: tuple[DataRow, ...]

    @property
    def columns(self) -> tuple[ColumnInfo, ...]:
        """Return the shared logical columns applied to this block."""

        return self.match.columns

    @property
    def values(self) -> tuple[tuple[Any, ...], ...]:
        """Return block values in physical row and column order."""

        return tuple(row.values for row in self.rows)

    def records(self) -> tuple[Mapping[str, Any], ...]:
        """Return immutable name-to-value rows when column names are unique."""

        names = tuple(column.name for column in self.columns)
        normalized = tuple(normalize_header(name) for name in names)
        duplicates = sorted({name for name in normalized if normalized.count(name) > 1})
        if duplicates:
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.DUPLICATE_HEADER,
                    "normalized column names are not unique: " + ", ".join(duplicates),
                    sheet=self.match.sheet,
                    address=Coordinate(
                        self.match.header_range.top,
                        self.match.header_range.left,
                    ).a1,
                )
            )
        return tuple(
            MappingProxyType(dict(zip(names, row.values, strict=True))) for row in self.rows
        )


@dataclass(frozen=True)
class MatrixHeader:
    """One physical value column identified by an ordered hierarchical header path.

    Attributes:
        labels: Authored header labels from outermost to innermost level.
        coordinates: Source coordinates corresponding to each header label.
        source_column: One-based physical worksheet column containing matrix values.
    """

    labels: tuple[str, ...]
    coordinates: tuple[Coordinate, ...]
    source_column: int

    def flatten(self, separator: str = "__") -> str:
        """Join the hierarchical labels into one display or wide-record name.

        Args:
            separator: Text inserted between adjacent header levels.
        """

        if not separator:
            raise ValueError("matrix header separator cannot be empty")
        return separator.join(self.labels)


@dataclass(frozen=True)
class MatrixMatch:
    """A discovered matrix row section and its shared hierarchical columns.

    Attributes:
        section: Logical requested section name.
        raw_section: Authored label value found in the workbook.
        sheet: Worksheet containing the section.
        anchor: Cell or merged rectangle containing the section label.
        header_level_names: Field names assigned to hierarchical header levels.
        header_rows: One-based authored rows supplying the header levels.
        headers: Resolved hierarchical value columns in physical order.
        identifier_column: One-based physical row-identifier column.
        data_bounds: Inclusive rectangle from identifiers through matrix values.
        boundary_source: Evidence that determined the final section row.
        diagnostics: Warnings attached specifically to this section.
    """

    section: str
    raw_section: Any
    sheet: str
    anchor: Rectangle
    header_level_names: tuple[str, ...]
    header_rows: tuple[int, ...]
    headers: tuple[MatrixHeader, ...]
    identifier_column: int
    data_bounds: Rectangle
    boundary_source: MatrixBoundarySource
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def range(self) -> str:
        """Return the section's data rectangle in A1 notation."""

        return self.data_bounds.a1


@dataclass(frozen=True)
class MatrixMatchSet:
    """Discovered matrix sections plus stable missing or ambiguity diagnostics.

    Attributes:
        matches: Matrix sections discovered across the requested worksheets.
        diagnostics: Stable missing, ambiguity, resource, or malformed-layout details.
    """

    matches: tuple[MatrixMatch, ...]
    diagnostics: tuple[Diagnostic, ...] = ()

    def require_section(self, section: str) -> MatrixMatch:
        """Return one logical section or raise not-found or ambiguity diagnostics.

        Args:
            section: Requested logical section name matched after normalization.
        """

        normalized = normalize_header(section)
        matches = tuple(
            match for match in self.matches if normalize_header(match.section) == normalized
        )
        if len(matches) == 1:
            return matches[0]
        if not matches:
            raise ExcelDataReaderError(
                self.diagnostics
                or Diagnostic(
                    DiagnosticCode.MATRIX_SECTION_NOT_FOUND,
                    f"matrix section {section!r} was not found",
                )
            )
        locations = ", ".join(f"{match.sheet}!{match.anchor.a1}" for match in matches)
        raise ExcelDataReaderError(
            Diagnostic(
                DiagnosticCode.AMBIGUOUS_MATRIX_SECTION,
                f"matrix section {section!r} matched {len(matches)} anchors: {locations}",
            )
        )


@dataclass(frozen=True)
class MatrixValue:
    """One source-addressed value at a row identifier and hierarchical column path.

    Attributes:
        section: Logical section containing the value.
        identifier: Authored identifier for the value's physical row.
        identifier_cell: Coordinate-preserving identifier cell data.
        header: Hierarchical header path for the value's physical column.
        cell: Coordinate-preserving matrix value cell data.
    """

    section: str
    identifier: Any
    identifier_cell: CellData
    header: MatrixHeader
    cell: CellData


@dataclass(frozen=True)
class MatrixData:
    """Extracted values for one discovered matrix section.

    Attributes:
        match: Matrix section and hierarchical columns used for extraction.
        values: Source-addressed values in physical row-major order.
    """

    match: MatrixMatch
    values: tuple[MatrixValue, ...]

    def long_records(
        self,
        *,
        include_blank_values: bool = True,
    ) -> tuple[Mapping[str, Any], ...]:
        """Return schema-stable analytical records with one row per matrix cell.

        Args:
            include_blank_values: Whether records whose matrix value is ``None`` are
                retained.
        """

        records: list[Mapping[str, Any]] = []
        for item in self.values:
            if item.cell.value is None and not include_blank_values:
                continue
            record: dict[str, Any] = {
                "section": item.section,
                "identifier": item.identifier,
            }
            record.update(zip(self.match.header_level_names, item.header.labels, strict=True))
            record.update(
                {
                    "value": item.cell.value,
                    "source_sheet": item.cell.sheet,
                    "source_cell": item.cell.address,
                    "source_row": item.cell.coordinate.row,
                    "source_column": item.cell.coordinate.column,
                    "identifier_cell": item.identifier_cell.address,
                }
            )
            records.append(MappingProxyType(record))
        return tuple(records)

    def wide_records(self, *, separator: str = "__") -> tuple[Mapping[str, Any], ...]:
        """Return one record per identifier with flattened hierarchical headers.

        Args:
            separator: Text inserted between header levels in generated column names.
        """

        names = tuple(header.flatten(separator) for header in self.match.headers)
        normalized = tuple(normalize_header(name) for name in names)
        fixed = {
            normalize_header(name)
            for name in (
                "section",
                "identifier",
                "source_sheet",
                "source_row",
                "identifier_cell",
            )
        }
        duplicates = sorted({name for name in normalized if normalized.count(name) > 1})
        collisions = sorted(set(normalized) & fixed)
        if duplicates or collisions:
            details = duplicates + collisions
            raise ExcelDataReaderError(
                Diagnostic(
                    DiagnosticCode.DUPLICATE_MATRIX_HEADER,
                    "flattened matrix headers are not unique: " + ", ".join(details),
                    sheet=self.match.sheet,
                    address=self.match.data_bounds.a1,
                )
            )

        by_row: dict[int, dict[str, Any]] = {}
        header_names = {
            header.source_column: name
            for header, name in zip(self.match.headers, names, strict=True)
        }
        for item in self.values:
            row = item.cell.coordinate.row
            record = by_row.setdefault(
                row,
                {
                    "section": item.section,
                    "identifier": item.identifier,
                    **dict.fromkeys(names),
                    "source_sheet": item.cell.sheet,
                    "source_row": row,
                    "identifier_cell": item.identifier_cell.address,
                },
            )
            record[header_names[item.header.source_column]] = item.cell.value
        return tuple(MappingProxyType(record) for record in by_row.values())


@dataclass(frozen=True)
class SheetData:
    name: str
    cells: tuple[CellData, ...]
    bounds: Rectangle | None

    def to_matrix(self, *, fill: Any = None) -> tuple[tuple[Any, ...], ...]:
        """Materialize the sparse sheet bounds as a dense immutable matrix.

        Args:
            fill: Value used for coordinates absent from the sparse cell collection.
        """

        if self.bounds is None:
            return ()
        values = {(cell.coordinate.row, cell.coordinate.column): cell.value for cell in self.cells}
        return tuple(
            tuple(
                values.get((row, column), fill)
                for column in range(self.bounds.left, self.bounds.right + 1)
            )
            for row in range(self.bounds.top, self.bounds.bottom + 1)
        )


@dataclass(frozen=True)
class NativeTableInfo:
    name: str
    sheet: str
    bounds: Rectangle
    column_names: tuple[str, ...]
    header_row_count: int
    totals_row_count: int


@dataclass(frozen=True)
class NamedRangeInfo:
    name: str
    scope: str | None
    value: str
    destinations: tuple[RangeReference, ...]
    is_dynamic: bool
    is_resolvable: bool


@dataclass(frozen=True)
class SheetInfo:
    name: str
    state: str
    apparent_bounds: Rectangle | None
    dimension: str
    table_names: tuple[str, ...]
    auto_filter_ref: str | None
    merged_ranges: tuple[str, ...]


@dataclass(frozen=True)
class WorkbookInventory:
    sheets: tuple[SheetInfo, ...]
    native_tables: tuple[NativeTableInfo, ...]
    named_ranges: tuple[NamedRangeInfo, ...]
