# SIUTeam.PPT Phase 2 Plan (Beyond Baseline)

## 1) Phase 2 Goals

Phase 2 upgrades SIUTeam.PPT from "v1 production-ready" to an "enterprise-grade PowerPoint SDK" across these pillars:

- Higher native fidelity for modern Office chart families.
- Stable interoperability across three PowerPoint environments: Desktop Windows, PowerPoint Web, and PowerPoint Mac.
- Reliability and security hardening for input/output and edge cases.
- Template engine and data binding for large data-driven deck generation.
- Performance and developer-experience gates that block regressions before release.

## Baseline Assessment (8 key areas)

1. Core document lifecycle
- Status: v1 baseline achieved.
- Includes: Create, Open, CreateFromTemplate, AddSlide, AddSlide by layout, Delete/Move/Duplicate slide.
- Evidence: SIUTeam.PPT/SIUTeam.PPT/PptxDocument.cs.
- Assessment: APIs are sufficient for stable multi-slide generation and editing.

2. Core slide content (text, table, image, shape, background, transition)
- Status: strong v1 baseline.
- Includes: rich text, table merge/split, add/replace image from multiple inputs, gradient/image background, transition.
- Evidence: SIUTeam.PPT/SIUTeam.PPT/PptxSlide.cs.
- Assessment: sufficient for standard report/sales/training decks.

3. Charts
- Status: broad API coverage, not yet full native fidelity.
- Includes: enums and builders for many chart families, including Map/Treemap/Sunburst/Histogram/BoxWhisker/Waterfall/Funnel/Stock.
- Limitation: modern Office charts still used fallback logic rather than full native chartEx in early baseline.
- Evidence: SIUTeam.PPT/SIUTeam.PPT/PptxCharts.cs.
- Assessment: functional but below top-tier native compatibility.

4. Animation
- Status: advanced v1 baseline.
- Includes: add/update/remove/reorder, broad trigger types, text animation, repeat/auto-reverse/rewind.
- Evidence: SIUTeam.PPT/SIUTeam.PPT/PptxAnimations.cs.
- Assessment: strong for common real-world use cases.

5. Theme, layout, master, template
- Status: good v1 baseline.
- Includes: ApplyTheme, AddSlideLayout, GetLayoutNames, GetThemeName, CreateFromTemplate.
- Evidence: SIUTeam.PPT/SIUTeam.PPT/PptxDocument.cs.
- Assessment: sufficient for reusable branding and layout workflows.

6. Test quality and package stability
- Status: strong.
- Includes: OpenXmlValidator checks, golden-file tests, package validity tests, and 3-profile interop baseline tests.
- Evidence: SIUTeam.PPT/SIUTeam.PPT.Tests/OpenXmlTestHelper.cs; SIUTeam.PPT/SIUTeam.PPT.Tests/PackageValidityTests.cs; SIUTeam.PPT/SIUTeam.PPT.Tests/GoldenFileTests.cs; SIUTeam.PPT/SIUTeam.PPT.Tests/InteropCompatibilityTests.cs.
- Assessment: internal regression pipeline is solid.

7. Real-world interop maturity
- Status: baseline achieved, not full production certification.
- Includes: desktop/web/mac profile tests at package/schema assertion level.
- Missing: automated open/render/roundtrip checks in real applications across all three environments.
- Evidence: SIUTeam.PPT/SIUTeam.PPT.Tests/InteropCompatibilityTests.cs.
- Assessment: not enough yet for full interop certification.

8. "Most complete" capability level for a full PowerPoint SDK
- Status: not achieved yet at start of Phase 2.
- Missing groups: chart native extensions, security hardening, template engine, perf/devex.
- Evidence: WS2, WS3, WS4, WS5 in this plan.
- Assessment: direction is correct, but enterprise-level items needed completion.

## 2) Definition of "Beyond Baseline"

The product reaches "beyond baseline" only when all conditions below are met:

1. Functional parity target dat >= 90% tren danh muc feature uu tien P2.
2. Interop pass rate >= 95% tren bo test matrix (Desktop/Web/Mac).
3. OpenXmlValidator pass 100% tren test scenarios chinh.
4. Golden/snapshot regressions: 0 unexplained mismatches.
5. No open P0/P1 issues before cutting the Phase 2 release.
6. Performance does not degrade by more than 10% versus approved baseline.

## 3) Scope and Non-goals

### In scope

- Chart native extension cho Map/Treemap/Sunburst/Histogram/BoxWhisker/Waterfall/Funnel.
- Chart workbook embedding (embedded xlsx) cho interoperability.
- Interop automation baseline + manual verification checklist.
- Error model co context + input guard rails.
- Template binding API (placeholder key, repeat, conditional).
- Benchmark/perf gate + docs/cookbook cap nhat.

### Non-goals in Phase 2

- Full parity voi tat ca hieu ung PowerPoint desktop nang cao (morph phuc tap, media timeline chi tiet).
- GUI authoring tool.
- Cross-format export ngoai PPTX (PDF, video) trong core library.

## 4) Detailed Workstreams

## WS1 - Interop Matrix (Desktop/Web/Mac)

### Deliverables

- Automated interop test profiles for three environments.
- Manual interop checklist with pass/fail results per profile.
- Interop report for each release candidate.

### Tasks

1. Standardize required interop feature lists (text, shape, image, table, chart, theme/layout, basic animation).
2. Extend package-level tests into profile-based matrix scenarios.
3. Add scripts that generate interop artifacts for manual review across all environments.
4. Publish a compatibility matrix in docs.

### Acceptance criteria

- At least 10 interop scenarios per profile (3 profiles).
- Each profile reaches >= 95% pass rate.
- A release-gate report exists with pass/fail and known limitations.

## WS2 - Chart Native Fidelity

### Deliverables

- XML chart extensions for modern Office charts (chartEx where applicable).
- Embedded workbook part for chart data.
- Regression tests and baseline snapshots for chart extensions.

### Tasks

1. Refactor existing chart builder into abstraction: native path + fallback path.
2. Implement chart extension path for 7 priority chart types.
3. Add workbook embedding (sheet + named ranges + relationship mapping).
4. Add validator and snapshot tests for extension XML and relationship graph.

### Acceptance criteria

- 7/7 priority chart types have native extension paths.
- Charts are not incorrectly downgraded when opened in PowerPoint Desktop.
- 100% of new chart tests pass and OpenXmlValidator passes.

## WS3 - Reliability and Security Hardening

### Deliverables

- Input policy (stream size, extension whitelist, relationship constraints).
- Error model with operation context.
- Negative tests for malformed payloads.

### Tasks

1. Add guard rails to AddImage/ReplaceImage/Open/CreateFromTemplate and stream handling.
2. Standardize exception messages with operation and target context.
3. Add defensive checks for duplicate relationships, missing parts, and invalid IDs.
4. Add test cases for bad input, oversized payload, and malformed OpenXml parts.

Implementation update 2026-03-13:

- [x] Runtime input policy (`PptxInputPolicy`, `PptxRuntimeOptions`) and contextual exception (`PptxOperationException`) were added.
- [x] Guard rails for image/template flows were enforced with tests.
- [ ] Advanced malformed-part hardening and relationship defensive checks were still pending at that point.

### Acceptance criteria

- 100% of main API paths have clear argument validation.
- Negative tests for the top 20 failure modes pass 100%.
- No regressions on the existing suite.

## WS4 - Template Engine and Data Binding

### Deliverables

- Placeholder key conventions and binding API.
- Repeat/conditional rendering for blocks/sections.
- Example deck and "template-to-data" docs.

### Tasks

1. Define model for placeholder keys, data context, and render options.
2. Implement binder for text/table/list sections.
3. Implement conditional hide/show and slide repetition.
4. Add template integration tests for nested objects, null values, and empty collections.

### Acceptance criteria

- Basic use case can bind model data into a template deck in <= 20 lines.
- Tests for missing key/null/empty/nested cases pass 100%.
- Output deck passes validator and opens stably.

## WS5 - Performance, Tooling, Docs

### Deliverables

- Benchmark project and baseline metrics.
- Performance budget/gates for hot paths.
- Phase 2 cookbook docs and release checklist.

### Tasks

1. [x] Added benchmarks for 50/200-slide generation, chart-heavy decks, and image-heavy decks.
2. [x] Locked perf budget for throughput and memory with committed baseline artifacts.
3. [x] Added CI/local steps to detect threshold regressions.
4. [x] Updated docs: migration notes, best practices, and known limits.

### Acceptance criteria

- [x] Baseline metrics exist for at least 3 large scenarios.
- [x] Regression > 10% fails gate or triggers merge-blocking warning (depending on branch policy).
- [x] Docs/cookbook cover >= 80% of Phase 2 priority API surface.

## 5) Sprint Implementation Plan (proposed 12 weeks)

## Sprint 1-2 (Foundation)

- Finalize interop feature matrix.
- Finalize native chart + workbook embedding architecture.
- Finalize error model and input policy.

Exit criteria:

- Design docs approved.
- Test scaffolding can execute profile matrix.

## Sprint 3-4 (Interop + Hardening)

- Expand interop tests and artifacts.
- Implement guard rails and standardized exceptions.
- Add negative tests.

Exit criteria:

- Interop baseline report v1.
- Reliability suite passes.

## Sprint 5-7 (Chart Native)

- Implement native path for priority charts.
- Add workbook embedding.
- Add snapshot/validator tests for charts.

Exit criteria:

- 7/7 priority chart types have native paths.
- Chart test suite passes.

## Sprint 8-10 (Template Engine)

- Implement binder core + repeat/conditional support.
- Integrate data-model-driven demo deck.
- Add integration tests.

Exit criteria:

- Template binder MVP is ready.
- Integration tests pass.

## Sprint 11-12 (Performance + Release Hardening)

- Finalize benchmarks and performance gates.
- Run full interop matrix and bug fixes.
- Final docs, release checklist, go/no-go.

Exit criteria:

- All gates in section 7 are met.

Implementation update 2026-03-14:

- [x] Benchmark suite expanded with medium/large deck, chart-heavy, image-heavy, and edit-existing scenarios.
- [x] Metrics runner generates JSON/Markdown artifacts in Artifacts/Benchmarks/Latest.
- [x] Baseline artifacts committed to Artifacts/Benchmarks/Baseline.
- [x] Local script and GitHub Actions workflow fail when mean time/allocation regression > 10%.
- [x] Cookbook, migration notes, and release checklist were added for Phase 2.
- No remaining P0/P1 issues.

## 6) KPIs and Tracking

- Interop pass rate by profile (Desktop/Web/Mac).
- Validator pass rate in nightly builds.
- Snapshot stability (% baseline mismatch).
- Median generation time for 3 benchmark scenarios.
- P0/P1/P2 bug counts by sprint.

## 7) Release Gates (Go/No-Go)

Phase 2 can go live only when:

1. Test suite is 100% green (unit + integration + interop automation).
2. Interop matrix >= 95% pass with remaining known limitations documented.
3. OpenXmlValidator passes 100% on release scenarios.
4. Performance regression <= 10% versus approved baseline.
5. Release documentation is complete: README, plan, cookbook, changelog.

## 8) Risks and Mitigations

1. Complex chart-extension schema risk.
- Mitigation: implement chart types in waves, keep fallback flags, and add per-wave snapshot tests.

2. Behavior mismatch risk across Desktop/Web/Mac.
- Mitigation: profile-specific compatibility tests and manual review checklist for each RC.

3. Regression risk from input hardening.
- Mitigation: backward-compatible defaults, deprecation notes, and negative test matrix.

4. Schedule risk due to broad scope.
- Mitigation: sprint scope lock, gate-first prioritization, and clear must-have vs nice-to-have split.

## 9) Definition of Done for Each Phase 2 Feature

1. Clear API with naming that matches the existing fluent style.
2. Tests exist for happy path, edge cases, and failure modes.
3. Validator passes and snapshot baseline exists where XML complexity requires it.
4. Docs/examples are updated for user-facing features.
5. Relevant interop checklist exists when rendering behavior is affected.
