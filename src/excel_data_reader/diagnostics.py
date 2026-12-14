"""Stable diagnostics exposed by the reader."""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass
from enum import StrEnum


class Severity(StrEnum):
    ERROR = "error"
    WARNING = "warning"


class DiagnosticCode(StrEnum):
    ANCHOR_NOT_FOUND = "ANCHOR_NOT_FOUND"
    AMBIGUOUS_ANCHOR = "AMBIGUOUS_ANCHOR"
    INVALID_ANCHOR_QUERY = "INVALID_ANCHOR_QUERY"
    ANCHOR_TARGET_OUT_OF_BOUNDS = "ANCHOR_TARGET_OUT_OF_BOUNDS"
    TABLE_NOT_FOUND = "TABLE_NOT_FOUND"
    AMBIGUOUS_TABLE = "AMBIGUOUS_TABLE"
    STOP_MARKER_NOT_FOUND = "STOP_MARKER_NOT_FOUND"
    AMBIGUOUS_STOP_MARKER = "AMBIGUOUS_STOP_MARKER"
    NATIVE_TABLE_NOT_FOUND = "NATIVE_TABLE_NOT_FOUND"
    NAMED_RANGE_NOT_FOUND = "NAMED_RANGE_NOT_FOUND"
    DUPLICATE_HEADER = "DUPLICATE_HEADER"
    INVALID_HEADER_QUERY = "INVALID_HEADER_QUERY"
    INVALID_RANGE = "INVALID_RANGE"
    SHEET_NOT_FOUND = "SHEET_NOT_FOUND"
    NON_RECTANGULAR_NAMED_RANGE = "NON_RECTANGULAR_NAMED_RANGE"
    DYNAMIC_NAMED_RANGE_UNRESOLVED = "DYNAMIC_NAMED_RANGE_UNRESOLVED"
    SCAN_LIMIT_EXCEEDED = "SCAN_LIMIT_EXCEEDED"
    READER_CLOSED = "READER_CLOSED"
    FILE_NOT_FOUND = "FILE_NOT_FOUND"
    UNSUPPORTED_WORKBOOK_FORMAT = "UNSUPPORTED_WORKBOOK_FORMAT"
    WORKBOOK_TOO_LARGE = "WORKBOOK_TOO_LARGE"
    INVALID_WORKBOOK_ARCHIVE = "INVALID_WORKBOOK_ARCHIVE"
    ARCHIVE_LIMIT_EXCEEDED = "ARCHIVE_LIMIT_EXCEEDED"
    ENCRYPTED_WORKBOOK = "ENCRYPTED_WORKBOOK"
    MACROS_NOT_ALLOWED = "MACROS_NOT_ALLOWED"
    EXTERNAL_LINKS_NOT_ALLOWED = "EXTERNAL_LINKS_NOT_ALLOWED"
    ANALYSIS_CANCELLED = "ANALYSIS_CANCELLED"
    ANALYSIS_TIMEOUT = "ANALYSIS_TIMEOUT"
    UPLOAD_STAGING_FAILED = "UPLOAD_STAGING_FAILED"
    INVALID_LEGACY_WORKBOOK = "INVALID_LEGACY_WORKBOOK"
    LEGACY_XLS_LIMITED = "LEGACY_XLS_LIMITED"
    MATRIX_SECTION_NOT_FOUND = "MATRIX_SECTION_NOT_FOUND"
    AMBIGUOUS_MATRIX_SECTION = "AMBIGUOUS_MATRIX_SECTION"
    MATRIX_HEADER_NOT_FOUND = "MATRIX_HEADER_NOT_FOUND"
    MATRIX_IDENTIFIER_NOT_FOUND = "MATRIX_IDENTIFIER_NOT_FOUND"
    AMBIGUOUS_IDENTIFIER_COLUMN = "AMBIGUOUS_IDENTIFIER_COLUMN"
    INVALID_MATRIX_QUERY = "INVALID_MATRIX_QUERY"
    MISSING_ROW_IDENTIFIER = "MISSING_ROW_IDENTIFIER"
    DUPLICATE_MATRIX_HEADER = "DUPLICATE_MATRIX_HEADER"
    INVALID_ROW_BLOCK_QUERY = "INVALID_ROW_BLOCK_QUERY"
    INVALID_MULTILEVEL_QUERY = "INVALID_MULTILEVEL_QUERY"
    MALFORMED_MULTILEVEL_HEADER = "MALFORMED_MULTILEVEL_HEADER"
    AMBIGUOUS_MULTILEVEL_HEADER = "AMBIGUOUS_MULTILEVEL_HEADER"
    DUPLICATE_MULTILEVEL_HEADER = "DUPLICATE_MULTILEVEL_HEADER"
    MULTILEVEL_BODY_BOUNDARY_CONFLICT = "MULTILEVEL_BODY_BOUNDARY_CONFLICT"
    ROW_BLOCK_NOT_FOUND = "ROW_BLOCK_NOT_FOUND"
    ROW_BLOCK_COUNT_MISMATCH = "ROW_BLOCK_COUNT_MISMATCH"
    ROW_BLOCK_SCAN_BOUNDARY_REACHED = "ROW_BLOCK_SCAN_BOUNDARY_REACHED"


@dataclass(frozen=True)
class Diagnostic:
    code: DiagnosticCode
    message: str
    severity: Severity = Severity.ERROR
    sheet: str | None = None
    address: str | None = None

    def __str__(self) -> str:
        """Render the diagnostic code, optional location, and message."""

        location = ""
        if self.sheet is not None:
            location = self.sheet
            if self.address is not None:
                location += f"!{self.address}"
            location += ": "
        return f"{self.code}: {location}{self.message}"


class ExcelDataReaderError(ValueError):
    """Raised when a caller asks for a result that cannot be returned safely."""

    def __init__(self, diagnostics: Diagnostic | Iterable[Diagnostic]):
        """Store one or more diagnostics and build the exception message.

        Args:
            diagnostics: One diagnostic or an iterable of diagnostics explaining
                the failure.
        """

        normalized = (diagnostics,) if isinstance(diagnostics, Diagnostic) else tuple(diagnostics)
        if not normalized:
            raise ValueError("at least one diagnostic is required")
        self.diagnostics = normalized
        super().__init__("; ".join(str(item) for item in normalized))
