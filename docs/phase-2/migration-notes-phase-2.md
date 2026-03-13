# Migration Notes Phase 2

## Scope

Phase 2 adds chart fidelity, runtime hardening, a full template binder baseline, and performance tooling.

## Template Binding Changes

`BindTemplate` now supports:
- nested dotted paths
- `#if` and `#each`
- `{{this}}`
- placeholders split across multiple DrawingML runs
- slide repeat markers
- shape repetition
- table-row repetition

Existing decks that used single-run placeholders continue to work without API changes.

## Chart Changes

Recommended chart options for editable Office charts:
- `RenderStrategy = NativePreferred`
- `EmbedWorkbookData = true`

The native path now covers the priority chart families used in Phase 2.

## Reliability Changes

`PptxDocument.Open` now validates package integrity earlier and can throw `PptxOperationException` with detail codes such as:
- `OPENXML_PART_MALFORMED`
- `PRESENTATION_DUPLICATE_SLIDE_RELATIONSHIP_ID`
- `PRESENTATION_SLIDE_RELATIONSHIP_ID_MISSING`
- `SLIDE_CHART_PART_ID_INVALID`

If you previously relied on generic Open XML exceptions, update callers to catch `PptxOperationException` first.

## Performance Workflow

A reproducible metrics mode is available in the benchmark project.

Local commands:
- `./scripts/run-benchmarks.ps1`
- `./scripts/check-perf-regression.ps1`

## Compatibility Notes

The template engine still uses a simplified expansion model.
Known limits to keep in mind:
- repeat layout uses vertical duplication for repeated text-box shapes
- table row repetition expects all repeated cells in a template row to target the same collection
- slide repetition uses an explicit marker shape
