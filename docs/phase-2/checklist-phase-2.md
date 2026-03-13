# Phase 2 Checklist (updated 2026-03-14)

## Overview

- Current test status: 135/135 tests pass.
- WS2, WS3, and WS4 foundations are implemented.
- WS1 matrix baseline + artifacts/reporting are completed.
- WS5 perf/devex baseline is completed.

## WS1 - Interop Matrix (Desktop/Web/Mac)

- [x] Baseline interop smoke tests exist for 3 profiles (desktop-windows, powerpoint-web, macos).
- [x] Package/schema assertions exist for baseline scenarios.
- [x] A full set of 10 scenarios per profile exists.
- [x] Data-driven InteropScenarioCatalog exists.
- [x] InteropReportWriter outputs markdown/json artifacts.
- [x] InteropReportWriter writes artifacts to a fixed path in repo (Artifacts/Interop/Latest).
- [x] InteropManualChecklist.md is complete for release gate.
- [x] Aggregate pass-rate gate >= 95% exists per matrix environment.
- [x] (No critical WS1 items remain open within the matrix baseline scope.)

## WS2 - Chart Native Fidelity

- [x] RenderStrategy was added (Auto, NativePreferred, FallbackOnly).
- [x] Native/fallback chart selector is implemented by strategy.
- [x] Clear error exists when NativePreferred hits unsupported native path (CHART_NO_NATIVE_RENDERER).
- [x] ChartWorkbookEmbedder was introduced (EmbeddedPackagePart + externalData).
- [x] Tests exist for render strategy and workbook embedding.
- [x] 7/7 priority chart types have native extension paths under NativePreferred.
- [x] Chart references are bound to workbook ranges in the native model.
- [x] Baseline snapshot/validator tests exist for native chart extension group.
- [x] (No critical WS2 items remain open within native-fidelity baseline scope.)

## WS3 - Reliability and Security Hardening

- [x] PptxInputPolicy and PptxRuntimeOptions were added.
- [x] PptxOperationException includes operation/context/detailCode.
- [x] Guard rails enforce image/template size, extension, and readability constraints.
- [x] Negative tests exist for input policy.
- [x] Open path is hardened for malformed OpenXml parts with clear detail codes.
- [x] Defensive checks for duplicate slide relationships were added.
- [x] Defensive checks for missing/invalid slide/chart part IDs were added for top failure modes.
- [x] (No critical WS3 items remain open within package-hardening baseline scope.)

## WS4 - Template Engine and Data Binding

- [x] BindTemplate(data, options) API exists.
- [x] StrictMode + RemoveUnresolvedPlaceholders exist.
- [x] Text placeholders support `{{key}}` and dotted paths (for example `{{customer.name}}`).
- [x] Conditional block `{{#if ...}}...{{/if}}` is supported in text nodes.
- [x] Repeat block `{{#each ...}}...{{/each}}` is supported in text nodes.
- [x] `{{this}}` is supported for primitive items in #each.
- [x] Tests exist for nested object/dictionary, strict/non-strict, and if/each behaviors.
- [x] Placeholder and block tokens split across multiple DrawingML runs in one paragraph are supported.
- [x] Slide repetition via `{{#each ...}}{{/each}}` marker on template slide is supported.
- [x] Shape expansion and table-row expansion for #each output semantics are supported.
- [x] Regex MVP was replaced by a nesting-capable parser/token-graph binder.
- [x] (No critical WS4 items remain open within template-expansion baseline scope.)

## WS5 - Performance, Tooling, Docs

- [x] SIUTeam.PPT.Benchmarks project (BenchmarkDotNet) was created and added to solution.
- [x] Benchmark scenarios exist for small/medium/large deck, chart-heavy, image-heavy, and edit-existing.
- [x] Baseline metrics for large scenarios are committed in Artifacts/Benchmarks/Baseline.
- [x] Perf regression gate >10% exists for local script and CI workflow.
- [x] Phase 2 cookbook, migration notes, and release checklist are complete.
- [x] (No critical WS5 items remain open within perf/devex baseline scope.)

## Conclusion

- Baseline is closed for WS1, WS2, WS3, and WS4; template engine includes parser/token-graph, slide repeat, shape expansion, and table-row expansion.
- Baseline is closed for WS5 with benchmark artifacts, >10% regression gate, and complete release/cookbook/migration docs.
