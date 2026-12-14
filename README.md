# Excel Data Reader

A Python 3.12 library for deterministic table discovery and coordinate-preserving extraction from
Excel 97-2003 `.xls` and OOXML `.xlsx`, `.xlsm`, `.xltx`, and `.xltm` workbooks.

The reader distinguishes native Excel Tables, named ranges, explicit ranges, and header-discovered
regions. It also resolves scalar cells at signed row and column offsets from normalized text
anchors. It reports ambiguity instead of choosing an arbitrary result, supports non-adjacent
columns, and provides a sparse whole-sheet fallback.

## Quick start

```python
from excel_data_reader import ExcelReader

with ExcelReader.open("orders.xlsx") as workbook:
    matches = workbook.find_tables(
        ["customer id", "invoice date", "amount"],
        sheet="Orders",
        allow_non_adjacent_columns=True,
        max_blank_rows=2,
    )
    match = matches.require_one()
    table = workbook.extract(match)

    for record in table.records():
        print(record)
```

The requested header order becomes the logical output order even if the physical worksheet
columns are scattered.

## Platform integration

Use the versioned analysis service at an upload or job boundary. It accepts either a trusted
filesystem path or uploaded bytes/a binary stream, applies an untrusted-workbook policy, and
returns one JSON-serializable response shape for success, no match, ambiguity, rejection,
cancellation, timeout, and reader errors:

```python
from excel_data_reader import (
    AnalysisControl,
    AnalysisRequest,
    AnalysisStatus,
    TableQuery,
    analyze_workbook_bytes,
)

request = AnalysisRequest.find_tables(
    TableQuery(
        required_headers=("customer id", "amount"),
        optional_headers=("invoice date",),
        allow_non_adjacent_columns=True,
    ),
    include_rows=True,
    max_output_rows=500,
    request_id="job-42",
)

response = analyze_workbook_bytes(
    uploaded_stream,
    "customer-upload.xlsx",
    request,
    control=AnalysisControl(
        timeout_seconds=10,
        is_cancelled=lambda: job_was_cancelled,
    ),
)

if response.status is AnalysisStatus.SUCCESS:
    return response.to_json()
```

`analyze_workbook(path, request, ...)` provides the same contract for an existing file. The
response includes analysis schema version `1.3`, typed-value schema version, sanitized source name,
optional workbook inventory, discovery evidence, bounded extracted rows, stable diagnostics, and
archive inspection metadata. The discovery query's body includes nullable `marker_header` and
`marker_columns` fields. Full host paths are not returned.

The default `WorkbookPolicy` permits supported Excel extensions and applies a file-size and
signature check to every input. OOXML files receive additional compressed and expanded size,
archive-entry, member-size, member-name, compression-ratio, unsafe-path, encryption, macro, and
external-link checks. Byte uploads are staged under a generated temporary directory and removed
before the function returns. Customize the policy explicitly when a trusted OOXML workflow
requires macros or external links.

Cancellation and timeouts are cooperative: they are checked while copying, inspecting, hashing,
scanning, inferring bodies, and extracting rows. They cannot preempt a blocking parse call inside
a format adapter. Run analysis in a resource-limited worker process when the platform requires a hard
wall-clock, CPU, or memory boundary. File validation is defense in depth, not malware scanning;
see the [OWASP File Upload Cheat Sheet](https://cheatsheetseries.owasp.org/cheatsheets/File_Upload_Cheat_Sheet.html),
[Python ZIP-file guidance](https://docs.python.org/3/library/zipfile.html), and
[OpenPyXL security notes](https://openpyxl.readthedocs.io/en/stable/index.html).

## Legacy `.xls` workbooks

`.xls` is the binary Excel 97-2003 BIFF format, not an `.xlsx` file with a different suffix. The
reader uses a dedicated `xlrd` adapter and then exposes the same immutable models and operations:

```python
from excel_data_reader import ExcelReader, WorkbookFormat

with ExcelReader.open("legacy-orders.xls") as workbook:
    assert workbook.workbook_format is WorkbookFormat.LEGACY_XLS
    match = workbook.find_tables(
        ["customer id", "invoice date", "amount"],
        sheet="Legacy Orders",
    ).require_one()
    table = workbook.extract(match)
```

Header discovery, aliases, optional and scattered columns, body policies, explicit/headerless
ranges, sparse sheet reads, dates, booleans, cell errors, merged ranges, hidden rows and columns,
and resolvable rectangular defined names use the normal reader contract. Path and byte-upload
service APIs both support `.xls`.

Legacy formula text is unavailable; formula cells are exposed as their last stored calculation
result. Native Excel Tables, macros, embedded objects, filters, and other BIFF features not exposed
by `xlrd` are omitted. The reader and service attach a `LEGACY_XLS_LIMITED` warning rather than
hiding this difference. Password-protected `.xls` files are rejected. See the
[xlrd compatibility documentation](https://pypi.org/project/xlrd/) for its underlying format
limits.

For an `.xls` inspection, ZIP-specific fields and macro/external-link detection are `null` because
BIFF uses an OLE compound container rather than an OOXML archive. The adapter never executes
formulas or macros. `.xlsb` is a separate binary format and remains unsupported.

## Structured queries

Use `TableQuery` when workbook producers use different labels, some fields are optional, or the
same header set appears more than once:

```python
from excel_data_reader import BodyPolicy, ExcelReader, TableQuery

query = TableQuery(
    required_headers=("customer id", "amount"),
    optional_headers=("invoice date", "owner"),
    aliases={
        "customer id": ("client no", "account number"),
        "amount": ("gross value",),
    },
    sheet="Orders",
    within="A1:M5000",
    near="A20",
    body=BodyPolicy.until_blank_rows(2),
)

with ExcelReader.open("orders.xlsx") as workbook:
    match = workbook.query_tables(query).require_one()
    table = workbook.extract(match)
```

All required headers must appear on one row. Optional headers are included when present and are
omitted otherwise. Aliases still use exact normalized matching—there is no fuzzy guessing.
`within` restricts the scan to one A1 rectangle, and `near` retains only the closest match; an
equal-distance tie remains explicit ambiguity.

Header-inferred tables support these body policies:

- `BodyPolicy.until_blank_rows(2)` stops after a consecutive blank-row run across the selected
  columns.
- `BodyPolicy.last_populated()` uses the last populated row in the selected columns.
- `BodyPolicy.through_row(500)` uses a caller-supplied bottom row.
- `BodyPolicy.stop_before("end_of_orders")` excludes the marker row and trims blank rows
  immediately before it while preserving internal blank rows.
- `BodyPolicy.stop_at("end_of_orders", columns=("D",))` includes every row through the marker,
  including blank rows, and returns only the query's selected columns.
- `BodyPolicy.stop_before("ORD-102", header="order id")` searches the column selected for
  the required `order id` field and ends before the matching row.

Marker policies match the full normalized text of exactly one cell below the header. Use
`header` to follow a required `TableQuery` field across workbooks when its physical column
moves. The selector can be the required field's name or one of its declared aliases. Use
`columns` with Excel column letters to restrict the search to fixed physical columns. A
physical marker column can lie outside the selected output columns, as column D does in
the `stop_at` example. Supply at most one scope option. Omit both to search every physical
column in the scan rectangle. See the runnable
[`examples/10_marker_boundaries.py`](examples/10_marker_boundaries.py).

Native Excel Tables always retain their authored boundaries.

### Column patterns with blank headers

Use `TableQuery(column_pattern=...)` when the table can move and its columns have a fixed layout
relative to the named headers. Each entry represents one physical column.

```python
from excel_data_reader import BodyPolicy, Capture, ExcelReader, SkipBlank, TableQuery

query = TableQuery(
    column_pattern=("col1", "col2", SkipBlank(), Capture("id1"), Capture("id2")),
    body=BodyPolicy.stop_before("END"),
)

with ExcelReader.open("report.xlsx") as workbook:
    table = workbook.extract(workbook.query_tables(query).require_one())

records = table.records()  # col1, col2, id1, id2
```

`SkipBlank()` matches an empty header cell and omits its column. `Capture("id1")` matches an
empty header cell and selects the column as `id1`. Both check the header row, so a spacer can
contain values below its header. To capture two IDs before the named columns with two spacers
between the IDs, use `(Capture("id1"), SkipBlank(), SkipBlank(), Capture("id2"), "col1", "col2")`.

The same body policies apply. For example, `BodyPolicy.until_blank_rows(2)` checks the named
and captured columns, and `BodyPolicy.stop_before("END", header="id1")` finds a marker in a
captured column. The pattern needs at least one named header, and `require_one()` reports ambiguity
if more than one layout qualifies.

## Blank-separated row blocks with shared headers

Use `RowBlockQuery` when several unlabeled row sections share one explicitly located header row
and are separated by predictable runs of empty rows. This is intentionally separate from
`TableQuery` and `MatrixQuery`: blocks receive physical ordinals, not invented semantic names.

```python
from excel_data_reader import BlankRowSeparator, ExcelReader, RowBlockQuery

query = RowBlockQuery(
    sheet="Report",
    header_range="B6:D6",
    scan_range="A8:D5000",
    separator=BlankRowSeparator(min_rows=1),
    max_blocks=3,
    column_names={"A": "row_label"},
)

with ExcelReader.open("report.xlsx") as workbook:
    matches = workbook.find_row_blocks(query)
    first, second, third = matches.require_count(3)
    blocks = tuple(
        workbook.extract_row_block(match)
        for match in (first, second, third)
    )

first_records = blocks[0].records()
```

The header range may cover fewer columns than the scan range. In this example, `column_names`
assigns the unnamed source column A the logical name `row_label`, while B through D retain their
authored headers. Without that explicit mapping, A receives the stable synthetic name `column_1`.
Every extracted block exposes `columns`, `values`, `rows`, and `records()` and retains original
worksheet coordinates. Explicit names are keyed by case-insensitive Excel column letters and must
refer to columns inside `scan_range`; source headers remain available as `ColumnInfo.raw_header`.

A row is blank only when every cell across the scan range's columns has no stored value. Runs of
at least `min_rows` split blocks and are excluded. Shorter internal blank runs remain inside the
surrounding block; leading and trailing blanks are excluded. A populated final row in
`scan_range` produces `ROW_BLOCK_SCAN_BOUNDARY_REACHED`, because more data may exist below the
caller-supplied safety boundary.

Set `max_blocks` to return only the first requested number of physical blocks. Discovery may stop
once the final requested block is closed by a separator, but `scan_range` remains required as the
finite fallback and safety boundary when fewer blocks exist. A limit deliberately ignores later
blocks: `require_count(3)` on a result limited to three validates that the requested prefix was
available, not that the worksheet contains exactly three blocks. Omit `max_blocks` when extra
blocks should instead cause an exact-count mismatch.

When an application wants tab names, validate the count before assigning them positionally:

```python
tab_names = ("tab1", "tab2", "tab3")
with ExcelReader.open("report.xlsx") as workbook:
    matches = workbook.find_row_blocks(query).require_count(len(tab_names))
    tabs = {
        name: workbook.extract_row_block(match)
        for name, match in zip(tab_names, matches, strict=True)
    }
```

## Tables with multilevel headers

Use `MultiLevelTableQuery` for ordinary tables with a declared number of header rows:

```python
from excel_data_reader import ExcelReader, MultiLevelTableQuery

with ExcelReader.open("report.xlsx") as reader:
    matches = reader.find_multilevel_tables(
        MultiLevelTableQuery(
            required_headers=("col1", "Sales Report"),
            header_depth=3,
            sheet="Report",
        )
    )
    table = reader.extract_multilevel_table(matches.require_one())
    records = table.records()
```

Authored horizontal merges define groups; vertical merges contribute their label once.
A selected group expands into its leaf columns. Output names retain all ancestor labels,
for example `Sales Report__Online__New`. Plain single-column headers with empty cells
below them and equivalent vertical merges produce the same names.

Unnamed children inside a named merged group receive `col1`, `col2`, etc., according to
their physical position inside that group. A group with `New`, blank, blank yields
`New`, `col2`, `col3`. Numbering restarts in each group and table. Fully unlabeled columns
outside named groups are excluded. Conflicting normalized names are reported instead of
overwritten.

A bare selector can match an authored label at any level; a tuple such as
`("Sales Report", "Online")` specifies a complete path. Use a full path or `within`
when a bare label fits multiple nodes or header windows. Generated `colN` names are not
search anchors. `near` selects the closest complete match and keeps ties ambiguous.

Complete repeated header patterns in the same columns produce independent matches and
end the previous body before the next header, even with no blank separator. Other body
boundaries use `BodyPolicy`. An explicit bottom that crosses the next repetition is an
error. Check `matches.is_complete` and diagnostics before deliberately selecting by index;
`require_one()` rejects incomplete or ambiguous discovery automatically.

OOXML and legacy `.xls` use the same query. Data and header parts retain their source
coordinates; synthetic parts have no invented source cell. See
[`examples/09_multilevel_tables.py`](examples/09_multilevel_tables.py). Regenerate its
public workbook with `uv run python examples/multilevel_workbook.py`.

## Sectioned matrices with repeated grouped headers

Use `MatrixQuery` when row sections share multi-level column headers and repeated leaf labels only
become unique when combined with their parent group. This is separate from `TableQuery`, whose
headers intentionally remain on one row:

```python
from excel_data_reader import ExcelReader, MatrixQuery

query = MatrixQuery(
    sections=("Country Identifier", "Sector Identifier"),
    header_level_names=("group", "attribute"),
    sheet="Sectioned Matrix",
)

with ExcelReader.open("sectioned_matrix.xlsx") as workbook:
    matches = workbook.find_matrices(query)
    country_match = matches.require_section("Country Identifier")
    country = workbook.extract_matrix(country_match)

long_records = country.long_records()
wide_records = country.wide_records()
```

The reader uses horizontally merged parent headers as authored column spans. Unmerged parent
labels are filled forward only until the next label on that header row. A vertically merged
section label supplies an exact row boundary; an ordinary section-label cell remains active until
the next requested section, the configured body boundary, or the last populated selected row.
Individual identifiers are never filled down into blank cells. Likewise, when a matrix body
crosses a merged value range, only its top-left anchor contains the authored value; other physical
coordinates in that merge remain blank in extracted results.

`MatrixQuery` arguments are:

- `sections`: required logical section labels matched with exact normalization;
- `header_level_names`: output field names for the hierarchical header levels; its length also
  declares the number of levels;
- `aliases`: accepted alternate labels keyed by a declared logical section;
- `sheet`: optional exact worksheet scope;
- `within`: optional finite A1 search rectangle;
- `body`: fallback boundary policy for unmerged section labels;
- `header_rows`: optional one-based row override, with one row per header level;
- `identifier_column`: optional one-based column index or Excel letters such as `"D"`.

`long_records()` returns one analytical record per matrix value, including section, identifier,
named header levels, value, and source coordinates. This stable shape is recommended for DuckDB
and similar analytical stores. `wide_records()` returns one record per identifier and flattens
header paths with `__`, rejecting collisions rather than silently overwriting a column.

See `examples/08_sectioned_matrix.py` and its paired workbook for merged and unmerged section
anchors under the same grouped header.

## Anchor-relative scalar values

Use `get_value_from_anchor()` for form-like worksheets where a text label identifies a nearby
scalar value:

```python
with ExcelReader.open("report.xlsx") as workbook:
    match = workbook.get_value_from_anchor(
        "mycell",
        row_offset=-1,
        column_offset=2,
        sheet="Summary",
        within="A1:M100",
    )

print(match.anchor_cell.address)
print(match.value_cell.address, match.value)
```

Offsets follow worksheet coordinates: positive rows move down, negative rows move up, positive
columns move right, and negative columns move left. The default `(row_offset=0,
column_offset=1)` selects the cell immediately to the right. `sheet` and `within` are optional;
without them, discovery scans every worksheet's apparent bounds subject to the reader's scan and
candidate limits. A supplied `within` rectangle must contain both the anchor and target.

Anchor matching uses the same exact normalization as headers, never fuzzy similarity. The result
preserves both cells and exposes the target scalar through `.value`, including `None` for a blank
target. Only ordinary text cells are anchors; numeric, boolean, date, error, and formula cells are
not coerced into labels. Blank-target reads do not expand the worksheet's apparent dimensions.
Use `find_values_from_anchor()` when the caller wants every eligible occurrence;
`get_value_from_anchor()` requires exactly one and reports not-found or ambiguity diagnostics.

## Explainable discovery

Use `explain()` when a platform needs to show why a table matched—or why it did not:

```python
with ExcelReader.open("orders.xlsx") as workbook:
    report = workbook.explain(query)

for scan in report.scans:
    print(scan.sheet, scan.bounds, scan.cells_considered, scan.completed)

for candidate in report.candidates:
    print(candidate.selected, candidate.evidence, candidate.reasons)
```

`DiscoveryReport` includes the normal `MatchSet`, worksheet scan boundaries, header evidence with
source coordinates, partial candidates, proximity distances, and stable rejection reasons. Report
candidate collection is bounded by the reader's `max_candidates` safety limit.

## Command line

The installed package includes an inspection and discovery CLI:

```powershell
excel-data-reader inspect orders.xlsx
excel-data-reader inspect orders.xlsx --json
excel-data-reader inspect legacy-orders.xls

excel-data-reader find orders.xlsx `
  --headers "customer id,amount" `
  --optional "invoice date,owner" `
  --alias "customer id=client no|account number" `
  --sheet Orders `
  --within A1:M5000 `
  --near A20 `
  --json

excel-data-reader find examples/workbooks/marker_boundaries.xlsx `
  --headers "order id,amount" `
  --sheet "Marker Boundaries" `
  --body stop-at `
  --stop-marker "end_of_orders" `
  --stop-columns D

excel-data-reader find examples/workbooks/marker_boundaries.xlsx `
  --headers "order id,amount" `
  --sheet "Marker Boundaries" `
  --body stop-before `
  --stop-marker "ORD-102" `
  --stop-header "order id"
```

`--body stop-before` and `--body stop-at` require `--stop-marker`. These modes accept either
`--stop-header` for a required header or `--stop-columns` for physical Excel columns.
Omit both to search every physical column within the scan bounds.

`find` exits with `0` for one match, `2` for no match, invalid input, or incomplete discovery,
and `3` for ambiguity. JSON output serializes the same public inventory and discovery-report
models used by Python callers.

## Other deterministic entry points

```python
with ExcelReader.open("orders.xlsx", value_mode="both") as workbook:
    inventory = workbook.inventory()

    native = workbook.get_table("SalesTable")
    named = workbook.get_named_range("InvoiceData", header=0)
    headerless = workbook.read_range("Raw", "C5:H100", header=None)
    scalar = workbook.get_value_from_anchor("Account Total", sheet="Summary")

    sparse_sheet = workbook.read_sheet("Raw")
    matrix = sparse_sheet.to_matrix()
```

`header=None` creates `column_1`, `column_2`, and so on. Every extracted value still carries its
original worksheet coordinate.

When no reliable headers exist, prefer a known range (`read_range(..., header=None)`), a defined
name, or a sparse whole-sheet read. The library deliberately does not guess a table solely from
formatting, empty-space patterns, or worksheet dimensions.

## Development

```powershell
uv sync --all-groups
uv run pytest
uv run ruff check src tests examples
uv run ruff format --check src tests examples
uv run ty check
```

See [`SPEC.md`](SPEC.md) for the behavioral contract.

## Examples

[`examples/`](examples/) contains runnable programs paired with generated example workbooks
demonstrating:

- native Excel Table extraction;
- normalized header discovery across non-adjacent columns;
- blank-row tolerance and text marker boundaries.
- explicit blank-separated row-block discovery with shared headers;
- rectangular defined names;
- headerless ranges and sparse sheet reads;
- signed two-axis scalar lookup from normalized text anchors;
- aliases, optional headers, location hints, and body policies;
- explainable discovery reports and command-line inspection.
- the versioned platform service with bounded uploaded-byte handling.
- direct Excel 97-2003 `.xls` discovery through the legacy adapter.
- hierarchical matrix extraction with merged or unmerged row-section anchors.
- reusable, function-oriented recipes spanning the main public API entry points.

Start with the [`examples usage recipes`](examples/usage.md), or run the recipe collection:

```powershell
uv run python examples/api_recipes.py
```

The smaller numbered scripts remain useful when you want one focused behavior and its paired
workbook; see [`examples/README.md`](examples/README.md).

The manifest-driven seed acceptance corpus lives under `tests/acceptance/`. A private production
corpus can be included locally through `EXCEL_DATA_READER_ACCEPTANCE_MANIFEST` without committing
its workbooks.
