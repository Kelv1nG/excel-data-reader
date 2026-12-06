# Header-Bound Stop Markers Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Let marker body policies search the physical column selected by a required table header, while preserving physical-column and all-column searches.

**Architecture:** Add a mutually exclusive `header=` scope to `BodyPolicy`, resolve it against a compiled logical `TableQuery` field, and bind it per header projection during ordinary discovery. Cache marker hits by physical scope, preserve source evidence and exact scan accounting, and expose the selector through CLI and serialized service queries.

**Tech Stack:** CPython 3.12, OpenPyXL and xlrd at their existing adapter boundaries, pytest, Ruff, ty, uv.

**Spec:** `docs/superpowers/specs/2026-12-05-header-bound-stop-markers-design.md` and `SPEC.md`.

## Global Constraints

- Update `SPEC.md` before changing the public semantic contract.
- Keep exact deterministic normalization; no fuzzy header or marker matching.
- Preserve source coordinates, typed values, and native table authored bounds.
- Keep the existing `columns=("A", "D")` and omitted-scope behaviors.
- Every function and method under `src/excel_data_reader` needs a concise behavioral docstring with each explicit parameter described.
- Use stable diagnostic codes with worksheet and cell locations when available.
- Keep service validation, execution control, and serialization at the platform boundary.
- Preserve unrelated user changes, including the existing untracked `PR_DESCRIPTION.md`.

## Review Focus

- A requested header moves between physical columns: each table candidate searches its own resolved column.
- A marker appears only in another column: it must not stop a header-scoped candidate.
- Duplicate physical occurrences of the requested header: projections retain separate marker evidence and ambiguity remains explicit.
- Header aliases and invalid/optional selectors: resolution is exact and invalid queries fail before scanning.
- Multiple marker scopes and candidate limits: `SheetScan` counts distinct inspected cells and incomplete discovery never claims uniqueness.

---

### Task 1: Public policy and specification

**Files:** Modify `SPEC.md`, `src/excel_data_reader/model.py`, `tests/test_model.py`.

**Interfaces:** Produce `BodyPolicy.stop_before(marker: str, *, columns: Sequence[str] | None = None, header: str | None = None)` and the corresponding `stop_at`; append `marker_header: str | None` to `BodyPolicy`. The old positional field layout and physical-column behavior remain.

- [ ] **Step 1:** Update `SPEC.md` with the design contract, including required logical field or alias, mutually exclusive scopes, per-projection resolution, multilevel rejection, and schema `1.3`.
- [ ] **Step 2:** Write policy tests for `header="order id"`, normalized nonempty validation, mutual exclusion with `columns`, marker-mode-only use, and existing physical-column compatibility.
- [ ] **Step 3:** Run the focused tests and verify they fail because the new interface is missing.
- [ ] **Step 4:** Add `marker_header` and the keyword-only `header` factory parameters with validation and docstrings.
- [ ] **Step 5:** Run the focused tests, then the full suite; commit the specification, model, and tests.

### Task 2: Candidate-bound marker discovery

**Files:** Modify `src/excel_data_reader/reader.py`, `tests/test_table_query.py`, `tests/test_multilevel_reader.py` or `tests/test_multilevel_model.py`.

**Interfaces:** Consume `BodyPolicy.marker_header`. Resolve it against a required compiled `_HeaderField` (declared name or owned alias), then bind each header projection's selected physical column. `MultiLevelTableQuery` rejects header scope with `INVALID_MULTILEVEL_QUERY`.

- [ ] **Step 1:** Add workbook-backed tests for moving target columns, off-column decoys, both stop policies, alias selection, duplicate header projections, native table precedence, invalid/optional selectors, and per-scope scan accounting.
- [ ] **Step 2:** Run these tests and verify the expected missing behavior fails.
- [ ] **Step 3:** Implement per-projection search scopes and scope-keyed marker hit caches. Retain each match's marker evidence, use row-level candidate evidence only when shared, and count distinct searched columns below scanned header rows.
- [ ] **Step 4:** Add explicit multilevel rejection while leaving its physical and default scopes unchanged.
- [ ] **Step 5:** Run focused and full tests; commit reader behavior and tests.

### Task 3: CLI, service, and examples

**Files:** Modify `src/excel_data_reader/cli.py`, `src/excel_data_reader/service.py`, `tests/test_cli.py`, `tests/test_service.py`, `tests/test_legacy.py`, `tests/test_acceptance.py`, `tests/acceptance/manifest.json`, `README.md`, `examples/README.md` and an example if useful.

**Interfaces:** Consume the Task 1 policy interface. Add `--stop-header HEADER` for marker modes, mutually exclusive with `--stop-columns`; set analysis schema version `1.3`. Generic serialization emits nullable `marker_header` alongside the unchanged `marker_columns` field.

- [ ] **Step 1:** Add failing CLI and service contract tests for header scope and invalid combinations; add a checked-in workbook acceptance case with a marker under a declared header.
- [ ] **Step 2:** Run focused tests and verify expected failures.
- [ ] **Step 3:** Implement CLI parsing, schema bump, and acceptance-policy parsing; document Python and CLI examples plus compatibility with physical columns.
- [ ] **Step 4:** Run focused and full tests; commit public interface and documentation changes.

### Task 4: Integration and review

**Files:** All changed files.

- [ ] **Step 1:** Run `uv run pytest`, `uv run ruff check src tests examples`, `uv run ruff format --check src tests examples`, and `uv run ty check` with a writable repo-local `UV_CACHE_DIR`.
- [ ] **Step 2:** Run `git diff --check develop..HEAD` and inspect `git status --short --branch` to ensure unrelated files remain untouched.
- [ ] **Step 3:** Review the complete branch diff for public-contract consistency and resolve findings; leave merge and push to the user's explicit choice.
