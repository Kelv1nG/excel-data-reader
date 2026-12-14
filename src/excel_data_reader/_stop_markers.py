"""Adapter-neutral lookup for text body boundaries."""

from __future__ import annotations

from collections.abc import Callable, Sequence

from excel_data_reader.diagnostics import Diagnostic, DiagnosticCode
from excel_data_reader.model import Coordinate, Rectangle, StopMarkerEvidence
from excel_data_reader.normalization import normalize_header

_MARKER_ADDRESS_CHECKPOINT_INTERVAL = 256


def find_stop_markers(
    *,
    marker: str,
    first_row: int,
    last_row: int,
    columns: Sequence[int],
    text_at: Callable[[int, int], str | None],
    checkpoint: Callable[[], None],
) -> tuple[StopMarkerEvidence, ...]:
    """Return every exact normalized text match in physical row and column order.

    Args:
        marker: Authored query text to normalize and match.
        first_row: First one-based row to scan.
        last_row: Last one-based row to scan, inclusive.
        columns: One-based physical column indexes to inspect in each row.
        text_at: Callback returning eligible cell text, or None for other cells.
        checkpoint: Cooperative execution check invoked during the scan.
    """

    if not columns:
        return ()

    normalized_marker = normalize_header(marker)
    ordered_columns = sorted(columns)
    matches: list[StopMarkerEvidence] = []
    for row in range(first_row, last_row + 1):
        checkpoint()
        for column in ordered_columns:
            text = text_at(row, column)
            if text is not None and normalize_header(text) == normalized_marker:
                matches.append(StopMarkerEvidence(Coordinate(row, column), text))
    return tuple(matches)


def stop_marker_diagnostic(
    *,
    hits: tuple[StopMarkerEvidence, ...],
    header: Coordinate,
    first_row: int,
    scan_bounds: Rectangle,
    columns: Sequence[int],
    sheet: str,
    checkpoint: Callable[[], None],
) -> Diagnostic:
    """Describe the missing or ambiguous marker for a complete header candidate.

    Args:
        hits: All matching marker cells within the candidate's allowed body.
        header: Candidate's header anchor used to locate a missing marker.
        first_row: First one-based body row eligible for marker search.
        scan_bounds: Inclusive scan extent ending at the candidate's body cap.
        columns: One-based physical columns searched for marker text.
        sheet: Worksheet containing the rejected candidate.
        checkpoint: Cooperative execution check used while reporting multiple hits.
    """

    if hits:
        addresses: list[str] = []
        for index, hit in enumerate(hits):
            if index % _MARKER_ADDRESS_CHECKPOINT_INTERVAL == 0:
                checkpoint()
            addresses.append(hit.coordinate.a1)
        locations = ", ".join(addresses)
        return Diagnostic(
            DiagnosticCode.AMBIGUOUS_STOP_MARKER,
            f"multiple stop marker cells matched at {locations}",
            sheet=sheet,
            address=hits[0].coordinate.a1,
        )
    if columns and first_row <= scan_bounds.bottom:
        area = Rectangle(first_row, min(columns), scan_bounds.bottom, max(columns)).a1
    else:
        area = f"an empty range below {header.a1} within {scan_bounds.a1}"
    return Diagnostic(
        DiagnosticCode.STOP_MARKER_NOT_FOUND,
        f"no stop marker matched in {area}",
        sheet=sheet,
        address=header.a1,
    )
