# SIUTeam.PPT Detail Design Phase 2

## 1. Purpose

This document translates phase 2 roadmap into implementable engineering design.
It defines architecture, module boundaries, API contracts, validation rules, test plans,
and release gates for enterprise-grade quality.

## 2. Design Principles

1. Backward compatibility first.
- Existing v1 APIs must continue to work without behavior changes unless explicitly documented.

2. OpenXML correctness over convenience.
- Every generated package must pass OpenXmlValidator and maintain valid part relationship graphs.

3. Progressive enhancement.
- Native implementation path should coexist with fallback path behind explicit strategy selection.

4. Deterministic testing.
- Non-semantic generated IDs must be normalized in snapshot tests to avoid flaky regressions.

5. Observability and diagnosability.
- Exceptions must include operation context and target entity metadata.

## 3. Target Architecture

## 3.1 High-level layers

1. Public Fluent API layer.
- Existing entrypoints in PptxDocument and PptxSlide.
- New optional advanced options classes for phase 2 features.

2. Composition layer.
- Builders that compose slides, charts, themes, templates, and interop scenarios.

3. OpenXML serialization layer.
- Low-level part creation and element graph wiring.
- Encapsulates relationship handling and extension node insertion.

4. Validation and compatibility layer.
- Package validator adapters.
- Interop profile checks and report generation.

## 3.2 New internal components

1. ChartNativeEngine
- Responsibility: build chartEx/native nodes where available.
- Fallback: delegate to existing chart fallback implementation.

2. ChartWorkbookEmbedder
- Responsibility: embed workbook part for chart data and wire references.

3. InteropProfileRunner
- Responsibility: execute profile-specific compatibility assertions and output reports.

4. InputGuard
- Responsibility: centralized validation for streams, paths, payload sizes, extensions.

5. ErrorContextFactory
- Responsibility: produce structured exception metadata.

6. TemplateBinderEngine
- Responsibility: resolve placeholders and render repeats/conditionals.

7. PerfBenchmarkSuite
- Responsibility: benchmark hot paths and compare against baseline budgets.

## 4. Module-level design

## 4.1 WS1 Interop Matrix design

### Files to add

1. SIUTeam.PPT.Tests/Interop/
- InteropProfile.cs
- InteropScenarioCatalog.cs
- InteropReportWriter.cs
- InteropManualChecklist.md (artifact template)

### Data model

```csharp
internal enum InteropEnvironment
{
    DesktopWindows,
    PowerPointWeb,
    MacOS
}

internal sealed record InteropScenarioResult(
    string ScenarioName,
    InteropEnvironment Environment,
    bool Passed,
    string? Notes);
```

### Flow

1. Build scenario deck.
2. Run OpenXmlValidator.
3. Run package graph assertions.
4. Run profile-specific assertions.
5. Emit report artifact as markdown/json.

### Design notes

- Existing InteropCompatibilityTests remains smoke baseline.
- New matrix tests should be data-driven and scenario-catalog based.

## 4.2 WS2 Chart Native Fidelity design

### API additions

```csharp
public enum PptxChartRenderStrategy
{
    Auto,
    NativePreferred,
    FallbackOnly
}

public sealed class PptxChartOptions
{
    public PptxChartRenderStrategy RenderStrategy { get; init; } = PptxChartRenderStrategy.Auto;
    public bool EmbedWorkbookData { get; init; }
}
```

### Internal interfaces

```csharp
internal interface IChartRenderer
{
    bool CanRender(PptxChartType chartType);
    void Render(ChartRenderContext context);
}
```

### Context object

```csharp
internal sealed class ChartRenderContext
{
    public required PptxChartType ChartType { get; init; }
    public required PptxChartData Data { get; init; }
    public required PptxChartOptions Options { get; init; }
    public required ChartPart ChartPart { get; init; }
    public required uint CategoryAxisId { get; init; }
    public required uint ValueAxisId { get; init; }
}
```

### Workbook embedding design

1. Add EmbeddedPackagePart (xlsx) or SpreadsheetDocument part graph as supported path.
2. Serialize categories and series values into worksheet cells.
3. Bind chart references to workbook ranges.
4. Preserve fallback caches for compatibility.

### Compatibility behavior

- Auto: try native renderer first, fallback on unsupported schema/version.
- NativePreferred: fail with clear diagnostics if native path unavailable.
- FallbackOnly: force existing safe fallback for legacy compatibility.

## 4.3 WS3 Reliability and Security design

### Validation policy object

```csharp
public sealed class PptxInputPolicy
{
    public long MaxImageBytes { get; init; } = 50 * 1024 * 1024;
    public long MaxTemplateBytes { get; init; } = 200 * 1024 * 1024;
    public IReadOnlySet<string> AllowedImageExtensions { get; init; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".svg", ".webp", ".heic", ".heif", ".avif" };
    public bool RejectExternalRelationships { get; init; } = true;
}
```

### Error model

```csharp
public sealed class PptxOperationException : InvalidOperationException
{
    public string Operation { get; }
    public string? SlideName { get; }
    public string? TargetName { get; }
    public string? DetailCode { get; }
}
```

### Guard checkpoints

1. Stream length and seek capability checks.
2. File extension and mime consistency checks.
3. Relationship safety checks.
4. Null/missing part checks with contextual exceptions.

## 4.4 WS4 Template Engine and Data Binding design

### Placeholder conventions

- Text: {{customer.name}}
- Conditional block start/end: {{#if order.isPriority}} ... {{/if}}
- Repeat block start/end: {{#each items}} ... {{/each}}

### Public API proposal

```csharp
public sealed class PptxTemplateBindOptions
{
    public bool StrictMode { get; init; } = true;
    public bool RemoveUnresolvedPlaceholders { get; init; }
}

public sealed class PptxDocument
{
    public PptxDocument BindTemplate(object data, PptxTemplateBindOptions? options = null);
}
```

### Binder stages

1. Parse placeholders into token graph.
2. Build context stack from model object.
3. Resolve text placeholders.
4. Evaluate conditionals.
5. Expand repeat blocks (slide duplication or shape/table row expansion).
6. Cleanup unresolved placeholders according to policy.

### Failure semantics

- StrictMode true: unresolved key throws PptxOperationException with key path.
- StrictMode false: unresolved key kept or cleared based on RemoveUnresolvedPlaceholders.

## 4.5 WS5 Performance and DevEx design

### Benchmark project

- New project: SIUTeam.PPT.Benchmarks
- Framework: BenchmarkDotNet

### Benchmark scenarios

1. DeckBuildSmall: 50 slides text+shape.
2. DeckBuildChartHeavy: 30 slides with charts and labels.
3. DeckBuildImageHeavy: 30 slides with image transforms.
4. DeckEditExisting: open+modify+save 200-slide deck.

### Performance budgets (initial)

1. Throughput regression threshold: <= 10% slower than baseline median.
2. Memory regression threshold: <= 15% higher allocated bytes.
3. Startup overhead for template bind path: <= 200 ms for medium deck profile.

### DevEx outputs

1. Cookbook section per major API family.
2. Migration notes v1 to v2.
3. Troubleshooting guide for interop and validation failures.

## 5. Detailed testing strategy

## 5.1 Test pyramid

1. Unit tests
- Validation rules, mapping logic, placeholder parser, chart strategy selector.

2. Integration tests
- End-to-end package generation with OpenXmlValidator.

3. Snapshot tests
- XML snapshots for chart native nodes and template output normalization.

4. Interop profile tests
- Environment profile assertions and report generation.

## 5.2 Test naming and placement

1. SIUTeam.PPT.Tests/ChartNativeFidelityTests.cs
2. SIUTeam.PPT.Tests/ChartWorkbookEmbeddingTests.cs
3. SIUTeam.PPT.Tests/InputPolicyTests.cs
4. SIUTeam.PPT.Tests/TemplateBindingTests.cs
5. SIUTeam.PPT.Tests/InteropMatrixTests.cs

## 5.3 Required new test cases

1. Native chart render selected under Auto and NativePreferred.
2. Fallback selection when native unsupported.
3. Workbook references point to expected ranges.
4. Input guard rejects oversized stream.
5. Unresolved placeholder behavior in strict and non-strict mode.
6. Repeat blocks preserve slide order and IDs integrity.
7. Interop report generation for three profiles.

## 6. Migration and compatibility

1. No breaking changes to existing fluent API defaults.
2. New options default to backward-compatible behavior.
3. Fallback path remains available for legacy files.
4. Document all behavior differences in release notes.

## 7. Rollout strategy

## Phase A

- Implement reliability hardening and interop matrix foundations.
- Gate: no regression in existing tests.

## Phase B

- Implement chart native engine and workbook embedding behind strategy options.
- Gate: chart-specific tests and snapshots stable.

## Phase C

- Implement template binder MVP.
- Gate: strict mode and repeat/conditional integration tests pass.

## Phase D

- Performance tuning, benchmark baselines, docs completion.
- Gate: all release thresholds pass.

## 8. Engineering task map (implementation-ready)

1. Create new internal namespaces
- SIUTeam.PPT/Internal/Charts
- SIUTeam.PPT/Internal/Interop
- SIUTeam.PPT/Internal/Template
- SIUTeam.PPT/Internal/Validation

2. Introduce new models
- PptxChartRenderStrategy
- PptxInputPolicy
- PptxTemplateBindOptions
- PptxOperationException

3. Extend existing APIs
- PptxChartOptions with render strategy and workbook embed flag.
- PptxDocument with BindTemplate.

4. Add tests and baselines
- New test files in SIUTeam.PPT.Tests.
- Baselines for chart native and template outputs.

5. Add benchmark project and scripts
- benchmark run script and baseline artifact format.

## 9. Release readiness checklist

1. Functional: all phase 2 acceptance criteria are green.
2. Quality: OpenXmlValidator pass 100 percent on release scenarios.
3. Interop: matrix pass rate >= 95 percent with documented known limitations.
4. Performance: no threshold violations against baseline.
5. Docs: README, plan, detail design, cookbook, changelog updated.

## 10. Open design decisions

1. Native chart extension schema scope in first wave:
- option A: full 7 chart types at once.
- option B: 3 chart types first, then expand.

2. Workbook embedding approach:
- option A: minimal embedded workbook package.
- option B: richer workbook with formatting metadata.

3. Template repeat granularity:
- option A: slide-level repeat only in phase 2.
- option B: slide-level + table-row repeat in phase 2.

Recommended initial decisions:

1. Start with option B for native chart rollout (reduce risk).
2. Start with option A for workbook embedding (simpler relation graph).
3. Start with option A for template repeat granularity, then extend.
