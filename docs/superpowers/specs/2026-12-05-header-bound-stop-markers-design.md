# Header-bound stop markers

## Intent

A table's physical columns may move between workbooks. Callers need a stop marker that follows a queried table header, while retaining the existing `columns=("A", "D")` physical-column search and the default all-column search.

## Approaches

- Have callers discover a table, read its column coordinate, and issue a second query with `columns=`. This duplicates discovery and can select a different candidate on the second pass.
- Add `header=` to `BodyPolicy.stop_before()` and `BodyPolicy.stop_at()`. Resolve the declared query field separately for each header candidate. **Chosen:** it expresses the requested relationship in one query and keeps the existing policies.
- Add separate header-specific policy methods. This increases the public API without adding a distinct boundary rule.

## Contract

`BodyPolicy.stop_before("END", header="order id")` and `stop_at` accept one logical header selector. `header` and physical `columns` are alternative, mutually exclusive scopes. Omitting both retains the all-column search. The new selector must normalize to nonempty text and identify one of a `TableQuery`'s required headers, either by its declared name or by an alias owned by that field. An undeclared or optional selector raises `INVALID_HEADER_QUERY` before discovery. Existing exact normalization applies to the selector and marker text.

For each ordinary header candidate, discovery resolves that logical field to its selected physical column, then searches only that column below the header. If a header occurs in multiple physical columns, each valid projected candidate uses its own selected column; the result may be one match, multiple ambiguous matches, or none. A marker in another column does not stop that projection. `stop_before` and `stop_at` keep their current exclusion/inclusion and blank-row behavior. A table's selected output columns and order do not change. Native Excel Tables retain their authored bounds, as they do for all body policies.

Marker hit caches are keyed by physical search scope. `SheetScan.cells_considered` counts distinct inspected coordinates when projections use different scopes. Each selected `TableMatch` retains its marker coordinate and raw text. A row-level discovery candidate carries marker evidence only when its successful projections share one marker cell; otherwise the per-match evidence remains authoritative.

`MultiLevelTableQuery` rejects `header=` with `INVALID_MULTILEVEL_QUERY`: its authored labels and paths can span multiple physical columns. Its existing all-column and physical-column marker scopes continue to work. `MatrixQuery` continues to reject marker body policies.

The CLI adds `--stop-header HEADER` for marker body modes, mutually exclusive with `--stop-columns`. The service and CLI discovery JSON include nullable `marker_header`; the analysis schema advances from `1.2` to `1.3`. Existing `marker_columns` output remains. Invalid combinations fail before workbook discovery.

## Checks

Contract tests cover a required header that moves between columns and sheets, a distractor marker outside its resolved column, both inclusive and exclusive policies, alias resolution, duplicate physical headers, unknown and optional selectors, physical-column compatibility, multilevel rejection, CLI arguments, service JSON, and checked-in workbook acceptance. Run the repository's four required `uv` checks before handoff.
