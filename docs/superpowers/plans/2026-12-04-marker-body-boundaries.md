# Marker Body Boundaries Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Let header-discovered tables stop before or at a unique authored text marker, with an optional set of physical columns to search.

**Architecture:** Add marker variants to the immutable `BodyPolicy`, keeping marker search independent of projected table columns. Share a bounded, normalized text-cell search between ordinary and multilevel table discovery; keep native authored bounds and matrix section rules explicit. Preserve boundary evidence and report missing or ambiguous markers through stable diagnostics.

**Tech Stack:** CPython 3.12, `uv`, `openpyxl` at the OOXML adapter boundary, `xlrd` at the BIFF adapter boundary, pytest, Ruff, ty.

**Spec:** `docs/superpowers/specs/2026-12-04-marker-body-boundaries-design.md`

## Global Constraints

- Update `SPEC.md` before changing public discovery behavior; align README examples afterward.
- Preserve unrelated changes, source coordinates, typed values, and exact deterministic normalization.
- Do not infer table identity from formatting, blanks alone, or worksheet dimensions.
- Give every function or method under `src/excel_data_reader` a behavioral docstring and explicit parameter descriptions.
- Keep upload validation, execution control, and response serialization at the platform service boundary.
- Use stable diagnostics with worksheet and cell locations where available.
- Run `uv run pytest`, `uv run ruff check src tests examples`, `uv run ruff format --check src tests examples`, and `uv run ty check` before handoff, using the repository-local `.uv-cache` if the default cache is unwritable.

## Review Focus

- A header cell containing the marker text is not a body stopper; add `test_marker_in_header_is_ignored` in Task 2.
- A formula whose displayed result equals the marker is not a text marker; add `test_formula_result_does_not_stop_table` in Task 2.
- An explicit stopper column outside `within` fails as an invalid query; add `test_marker_column_outside_within_is_invalid` in Task 2.
- A marker row outside projected columns yields an all-blank projected row under `stop_at`; add `test_stop_at_external_column_preserves_projection` in Task 2.
- A repeated multilevel header before the marker rejects the provisional body; add `test_marker_after_repeated_header_is_not_accepted` in Task 3.

---

### Task 1: Public policy and contract

**Files:**
- Modify: `SPEC.md` (header-discovered body bounds and multilevel/matrix sections)
- Modify: `src/excel_data_reader/model.py` (`BodyPolicyMode`, `BodyPolicy`, `StopMarkerEvidence`, candidate/match evidence)
- Modify: `src/excel_data_reader/multilevel.py` (match evidence field)
- Modify: `src/excel_data_reader/diagnostics.py` (marker diagnostics)
- Modify: `src/excel_data_reader/__init__.py` (public evidence export)
- Test: `tests/test_model.py`, `tests/test_multilevel_model.py`

**Interfaces:**
- Produces: `BodyPolicy.stop_before(marker: str, *, columns: Sequence[str] | None = None) -> BodyPolicy` and `BodyPolicy.stop_at(...) -> BodyPolicy`; `marker: str | None` and `marker_columns: tuple[str, ...] | None` store the authored text and physical uppercase Excel letters.
- Produces: `StopMarkerEvidence(coordinate: Coordinate, raw_text: str)`; optional `stop_marker` fields on ordinary and multilevel matches and ordinary discovery candidates.
- Produces: `DiagnosticCode.STOP_MARKER_NOT_FOUND` and `DiagnosticCode.AMBIGUOUS_STOP_MARKER`.
- Produces: `CandidateReason.MISSING_STOP_MARKER` and `CandidateReason.AMBIGUOUS_STOP_MARKER`.

- [ ] **Step 1: Update `SPEC.md`** with exact normalized text-cell matching, scan scope, selected-column projection, exclusive/inclusive rows, missing/duplicate behavior, native and matrix exclusions, and multilevel cap precedence.
- [ ] **Step 2: Write failing model tests** for both factories, frozen uppercase column letters, invalid text/columns/mode combinations, and optional evidence fields.
- [ ] **Step 3: Run `uv run pytest tests/test_model.py tests/test_multilevel_model.py -q`** and confirm the new tests fail for missing APIs.
- [ ] **Step 4: Implement the enums, factories, validation, evidence model/fields, and diagnostic codes** with docstrings for every changed function/method and parameter.
- [ ] **Step 5: Run `uv run pytest tests/test_model.py tests/test_multilevel_model.py -q`** and confirm pass.
- [ ] **Step 6: Commit only Task 1 files** with `feat: define marker body policies`.

### Task 2: Ordinary table marker discovery

**Files:**
- Create: `src/excel_data_reader/_stop_markers.py` (adapter-neutral marker search)
- Modify: `src/excel_data_reader/reader.py` (scope validation, text-cell callback, candidate boundaries, evidence, explain)
- Test: `tests/test_table_query.py`, `tests/test_legacy.py`

**Interfaces:**
- Consumes: Task 1 policy modes, evidence, and diagnostics.
- Produces: `find_stop_markers(*, marker: str, first_row: int, last_row: int, columns: Sequence[int], text_at: Callable[[int, int], str | None], checkpoint: Callable[[], None]) -> tuple[StopMarkerEvidence, ...]`. `text_at` returns `None` for nontext, formula, and error cells.
- Produces: the existing `TableQuery`/`MatchSet`/`DiscoveryReport` APIs with marker-aware `data_end_row`, candidate reasons, and matched evidence.

- [ ] **Step 1: Write failing ordinary-table tests** for a one-row internal blank and one-row pre-marker gap; `stop_before` trimming; `stop_at` inclusive contiguous rows; marker in an unselected column; optional column filtering; normalization; missing/duplicate markers; header-row exclusion; formula exclusion; `within` conflicts; native-table authored bounds; and `.xls` parity.
- [ ] **Step 2: Run `uv run pytest tests/test_table_query.py tests/test_legacy.py -q`** and confirm the new tests fail for marker behavior.
- [ ] **Step 3: Implement the adapter-neutral marker search and ordinary reader integration**. Search only after each matched header through the query's scan bounds, validate explicit columns inside `within`, reject absent/duplicate hits with located diagnostics, and preserve marker evidence in matches and `explain()`.
- [ ] **Step 4: Run `uv run pytest tests/test_table_query.py tests/test_legacy.py -q`** and confirm pass, including the five applicable Review Focus cases.
- [ ] **Step 5: Commit only Task 2 files** with `feat: stop ordinary tables at markers`.

### Task 3: Multilevel and matrix policy handling

**Files:**
- Modify: `src/excel_data_reader/_multilevel.py`, `src/excel_data_reader/reader.py`, `src/excel_data_reader/model.py`
- Test: `tests/test_multilevel_reader.py`, `tests/test_multilevel_discovery.py`, `tests/test_matrix_query.py`

**Interfaces:**
- Consumes: Task 2 marker search and Task 1 policy/evidence types.
- Produces: `MultiLevelTableQuery` marker modes with the existing repeated-header hard cap and `MatrixQuery` marker-mode rejection via `INVALID_MATRIX_QUERY`.
- Produces: `discover_sheet(..., text_at: Callable[[int, int], str | None] | None = None) -> MultiLevelTableMatchSet` in `_multilevel.py`; production supplies a callback that excludes formulas and errors, while plain-value engine tests can use the existing value callback.

- [ ] **Step 1: Write failing tests** for inclusive/exclusive multilevel results, external marker columns, missing marker before repeated-header cap, and explicit matrix rejection.
- [ ] **Step 2: Run `uv run pytest tests/test_multilevel_reader.py tests/test_multilevel_discovery.py tests/test_matrix_query.py -q`** and confirm the new tests fail.
- [ ] **Step 3: Integrate marker scanning with the multilevel cached scan and repeated-header cap**; reject candidate bodies without a unique marker before the cap and retain marker evidence. Reject marker modes in `MatrixQuery` without falling through to blank-row handling.
- [ ] **Step 4: Run `uv run pytest tests/test_multilevel_reader.py tests/test_multilevel_discovery.py tests/test_matrix_query.py -q`** and confirm pass.
- [ ] **Step 5: Commit only Task 3 files** with `feat: support marker bounds in multilevel tables`.

### Task 4: CLI, service, acceptance, and usage

**Files:**
- Modify: `src/excel_data_reader/cli.py`, `src/excel_data_reader/service.py` (response schema `1.2`)
- Modify: `tests/test_cli.py`, `tests/test_service.py`, `tests/test_legacy.py`, `tests/test_acceptance.py`, `tests/test_examples.py`, `tests/acceptance/manifest.json`
- Modify: `README.md`, `examples/build_workbooks.py`, `examples/README.md`
- Create: `examples/workbooks/marker_boundaries.xlsx`, `examples/10_marker_boundaries.py`

**Interfaces:**
- Consumes: Tasks 1-3 public marker policies and match evidence.
- Produces: CLI `--body stop-before|stop-at`, `--stop-marker TEXT`, and `--stop-columns A,D`; service JSON with additive marker evidence and analysis schema version `1.2`.

- [ ] **Step 1: Write failing CLI, service, and acceptance tests** for both policies, option validation, boundary evidence serialization, selected-column output, and a checked-in fixture covering one internal blank row.
- [ ] **Step 2: Run `uv run pytest tests/test_cli.py tests/test_service.py tests/test_acceptance.py -q`** and confirm the new tests fail.
- [ ] **Step 3: Implement the CLI and service surface and acceptance parser**, keeping serialization at the service boundary.
- [ ] **Step 4: Update `README.md` and add a runnable example** showing both inclusive and exclusive marker behavior and optional physical columns.
- [ ] **Step 5: Run `uv run pytest tests/test_cli.py tests/test_service.py tests/test_acceptance.py tests/test_examples.py -q`** and confirm pass.
- [ ] **Step 6: Commit only Task 4 files** with `docs: expose marker table boundaries`.

### Task 5: Whole-branch verification and review

**Files:** All changed files on `marker-body-boundaries`.

**Interfaces:** Produces a verified implementation of the approved design.

- [ ] **Step 1: Review the branch diff against every design section** and confirm no unrelated changes were included.
- [ ] **Step 2: Run `uv run pytest`** and confirm zero failures.
- [ ] **Step 3: Run `uv run ruff check src tests examples`** and confirm zero errors.
- [ ] **Step 4: Run `uv run ruff format --check src tests examples`** and confirm all files formatted.
- [ ] **Step 5: Run `uv run ty check`** and confirm zero errors.
- [ ] **Step 6: Request a fresh whole-branch code review**, resolve actionable findings, and rerun affected checks.
