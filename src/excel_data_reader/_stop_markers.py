"""Adapter-neutral lookup for text body boundaries."""

from __future__ import annotations

from collections.abc import Callable, Sequence

from excel_data_reader.model import Coordinate, StopMarkerEvidence
from excel_data_reader.normalization import normalize_header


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
