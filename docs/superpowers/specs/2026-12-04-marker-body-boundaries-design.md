# Marker-based table body boundaries

Status: proposed design, awaiting approval. `SPEC.md` remains the current public contract.

## Intent

Some worksheets contain a one-row blank gap inside a table and the same-sized gap before
the next table. Blank-row counting cannot distinguish those gaps. A workbook-authored text
marker, such as `end_of_table_1` or `table2identifier`, can identify the boundary even
when the table's data and separator gaps change length.

The caller should be able to declare an exclusive or inclusive marker boundary when
discovering a table. Marker lookup may use physical columns outside the columns
projected into the extracted table.

## Approaches considered

1. Compose the existing APIs: find the marker cell, calculate a bottom row, and pass
   `within` or `BodyPolicy.through_row()`. This works now, but callers repeat the
   lookup, ambiguity handling, and blank-row trimming.
2. Add explicit marker modes to `BodyPolicy`. This places the rule alongside existing
   body boundary policies and keeps header discovery separate from body inference.
   **Chosen in the discussion.**
3. Accept a caller predicate for every scanned row. It could express arbitrary stops,
   but it would weaken deterministic discovery and cannot be represented cleanly in
   service or CLI requests. It is outside this design.

## Public API and validation

Add two constructors and corresponding `BodyPolicyMode` values:

```python
BodyPolicy.stop_before("end_of_table_1", columns=("A", "D"))
BodyPolicy.stop_at("end_of_table_1", columns=("A", "D"))
```

`marker` is a nonempty text label. Matching uses the same full-string normalization as
headers and text anchors: NFKC, separator and whitespace normalization, and case
folding. It does not use substring, wildcard, regular-expression, or fuzzy matching.
Only text-valued cells are eligible. OOXML formula cells and numeric, date, boolean, and error
cells are ineligible. The BIFF adapter exposes stored `.xls` formula results without their
formula provenance, so a stored text result can match just like authored text.

`columns=None` (the default) searches every physical column in the query's scan
rectangle. A supplied, nonempty sequence names physical Excel columns such as `A` or
`D`, regardless of which columns the table projects. Normalize column letters to
uppercase, freeze the sequence, and reject invalid or duplicate letters. If `within`
is supplied, every explicit marker column must lie inside its horizontal bounds;
otherwise reject the query with a located diagnostic. An unconstrained query uses the
worksheet's apparent bounds, subject to the existing scan-cell limit. Marker scanning
uses the query's sheet and finite vertical scan bounds.

The marker rule applies only to header-inferred bodies. Native Excel Tables keep their
authored bounds, as they do for all current body policies. Explicit A1 ranges and
defined-name extraction retain their own authored bounds.

## Discovery and extraction semantics

For each complete header candidate, search from its first body row through its allowed
bottom scan row. A marker above or inside the header band is ineligible. A successful
candidate has exactly one matching marker cell within the searched rows and columns.
Do not silently choose the first of several marker cells. A missing or duplicate marker
rejects that candidate with a stable diagnostic; neither case falls back to blank-row
inference. Use the existing header-candidate and match limits and cooperative
cancellation checks during marker scanning.

`stop_before` excludes the entire marker row. Its final data row is the last row before
the marker with a stored value in a selected output column; this trims blank rows
immediately before the marker while retaining blank rows inside the data. If no such
row follows the header, the table body is empty.

`stop_at` includes the entire marker row. Every row from the first body row through the
marker row is returned, including intervening blank rows. Extraction still returns only
the columns selected by the table query. If the marker is in another column, its row is
included but its text is not added to `TableData.values` or `records()`. Marker search
columns do not change header matching, output order, table adjacency checks, or the
logical output schema.

The match's data end row and rectangle follow the existing selected-column projection.
The marker cell may therefore be outside the reported table rectangle. Preserve the
marker coordinate and raw authored text as optional boundary evidence on successful
matches and `explain()` candidates, without adding the marker column to output data.
This evidence also identifies why a match ended at its reported row.

`near` applies after candidate discovery and boundary resolution. If multiple table
candidates survive, existing match ambiguity rules remain in force.

## Other query types

`MultiLevelTableQuery` also accepts `BodyPolicy`, so both marker modes apply to its
header-inferred bodies. Its existing repeated-header cap remains a hard limit. A marker
must be found after the candidate's header band and before that cap; absence before the
cap rejects the candidate rather than accepting a provisional body. Its projected
columns and header paths remain unchanged.

`MatrixQuery` uses `BodyPolicy` only as a fallback after section geometry and the next
section anchor. Marker modes do not apply to that section model in this change.
Reject them explicitly with `INVALID_MATRIX_QUERY` rather than treating them as a
blank-row fallback. `RowBlockQuery` has its own separator contract and is unchanged.

## Diagnostics, surfaces, and limits

Add stable `STOP_MARKER_NOT_FOUND` and `AMBIGUOUS_STOP_MARKER` diagnostics. Locate a
missing marker at the candidate's header anchor and include the searched rectangle in
the message. Locate an ambiguous marker at a matching cell and list all matched cell
addresses in the message. Invalid marker text, columns, and mode combinations fail
model validation; `within` conflicts use the existing query-specific invalid-query
diagnostic with sheet and range. Add candidate rejection reasons so `explain()` reports
the missing or ambiguous boundary rather than merely omitting the candidate.

The CLI gains `--body stop-before|stop-at`, `--stop-marker TEXT`, and optional
`--stop-columns A,D`. Invalid option combinations fail before scanning. Service
requests continue to carry `TableQuery`; the new policy and boundary evidence are
serialized in the existing response shape, with a minor schema-version bump for the
additive fields. Update the acceptance-manifest policy parser for both new modes.

Document the behavior in `SPEC.md` before implementing it, then update `README.md`
and a runnable example. Keep OOXML and BIFF behavior identical for authored text through their
existing adapters. All scans obey the existing cell and candidate limits; service timeouts remain
cooperative.

## Verification plan

Add contract tests for both constructors and validation, exact normalized matching,
optional physical marker columns, a marker outside projected columns, an internal
one-row blank gap and a one-row separator, inclusive and exclusive row results,
empty bodies, missing and duplicate markers, scope conflicts, native-table precedence,
multilevel repeated-header caps, matrix rejection, `.xls` parity, discovery evidence,
CLI options, service JSON, and the acceptance manifest. Confirm source coordinates and
typed values in extracted rows. Run the repository's required pytest, Ruff check,
Ruff format check, and ty check commands before implementation handoff.

## Scope limits and planning calls

This design does not add dynamic header patterns, data-driven table detection, or
callback predicates. It does not insert marker columns into the table projection.

The discussion established inclusive and exclusive modes, optional physical marker
columns, a default search across the scan area, and the projected-column behavior of
`stop_at`. The following are planning calls to review: normalized full-cell text
matching, rejecting multiple markers, trimming trailing blanks only for
`stop_before`, exposing boundary evidence, supporting multilevel tables, rejecting
matrix queries, and extending the CLI and service schema.
