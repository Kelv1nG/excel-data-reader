# Table Column Patterns Implementation Plan

> Use the superpowers:executing-plans workflow for implementation after review. The checkboxes track implementation work.

**Goal** — Find a moving table from an ordered worksheet column layout and extract its named and explicitly captured columns using the existing table query and body APIs.

**Architecture** — Add an optional `column_pattern` to `TableQuery`. A string matches a named header and selects its column. `SkipBlank()` matches an empty header cell and drops its column. `Capture(name)` matches an empty header cell and selects its column with a caller-supplied name. Each entry occupies one physical column. Its position in the pattern determines where it goes relative to the named headers.

**Spec** — Update `SPEC.md` before implementing the public contract. Use CPython 3.12 and `uv`, with workbook format handling behind the existing adapters.

## Proposed usage

```python
from excel_data_reader import BodyPolicy, Capture, ExcelReader, SkipBlank, TableQuery

query = TableQuery(
    column_pattern=("col1", "col2", SkipBlank(), Capture("id1"), Capture("id2")),
    body=BodyPolicy.stop_before("END"),
)

with ExcelReader.open("report.xlsx") as workbook:
    table = workbook.extract(workbook.query_tables(query).require_one())

records = table.records()
```

The layout above produces `col1`, `col2`, `id1`, and `id2`. The earlier example uses `column_pattern=(Capture("id"), SkipBlank(), SkipBlank(), Capture("id2"), "col1", "col2", "col3")` and produces `id`, `id2`, `col1`, `col2`, and `col3`. Captures and blanks may appear anywhere in the pattern.

## Contract and implementation

- [x] In `SPEC.md`, define the pattern as a contiguous sequence on one header row. Require at least one named header as an anchor and use existing exact normalization and aliases for named entries. Both tokens check the header cell for absence of a stored value. A captured column is selected even when it contains no body values. A spacer is omitted even when rows below its blank header contain values. Preserve physical coordinates and typed values. Resolve only full patterns contained within the worksheet and `within` bounds.
- [x] In `src/excel_data_reader/model.py`, add frozen `Capture(name: str)` and `SkipBlank` value types and freeze `TableQuery.column_pattern` into a tuple. Export the tokens from `src/excel_data_reader/__init__.py`. Require exactly one of `required_headers` or `column_pattern`. Pattern entries fully declare the projection. Preserve `optional_headers` in the regular header-list mode and reject them with patterns. Reject empty patterns, patterns without named anchors, invalid tokens, and duplicate normalized output names. Preserve aliases for named entries and the existing `sheet`, `within`, and `near` options. A pattern fixes the physical offsets regardless of the regular adjacency option.
- [x] In `src/excel_data_reader/reader.py`, resolve a candidate pattern origin from a matching named anchor and that entry's offset. Check every entry at its declared physical offset before creating a projection. Keep the matched bounds across the full pattern and select only named and captured columns, in pattern order. Preserve ambiguity when several full layouts qualify. Record a stable pattern-mismatch reason in `explain()` with the failing cell when available. Apply existing scan, candidate, and match limits. Retain authored row boundaries and native precedence when the named entries belong to a matching native Excel Table.
- [x] Reuse existing body policies and extraction. For a worksheet-header match, `until_blank_rows` and `last_populated` use selected named and captured columns. `through_row`, `stop_before`, and `stop_at` keep their existing row rules. Marker `header=` may select a named field or a capture by its declared name. Marker `columns=` retains physical column semantics. Skipped columns can hold a marker if the existing marker scope includes them. Native Excel Tables keep their authored body rules.
- [x] Update `README.md` with the two layouts, the existing body controls, and the distinction between a blank header check and row-body selection. Scope the new declaration to the Python `TableQuery` API.

## Contract tests

- [x] In `tests/test_table_query.py`, verify patterns with captures on the left, right, on both sides, and between named fields. Exercise the two example layouts at different row and column offsets. Assert exact record keys and order, physical source addresses, blank raw headers, and integer ID values. Verify a spacer with populated body cells is omitted, an entirely empty capture stays selected, and a populated spacer header causes a mismatch.
- [x] Verify normalized aliases work, partial patterns outside `within` are excluded, two valid patterns report ambiguity, `near` disambiguates, and `explain()` identifies a failing cell. Verify invalid tokens, all-blank/capture patterns, duplicate logical names, and incompatible query declarations are rejected.
- [x] Verify `until_blank_rows` and `last_populated` keep capture-only rows according to their existing rules and ignore spacer values when finding the end. Cover `through_row`, both marker inclusion modes, a marker scoped to a capture, and a native table with totals. Confirm existing header-list tests still pass.
- [x] Run the focused cases, then `uv run pytest`, `uv run ruff check src tests examples`, `uv run ruff format --check src tests examples`, and `uv run ty check`.
