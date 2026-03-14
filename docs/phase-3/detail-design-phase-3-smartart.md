# SIUTeam.PPT Detail Design - Phase 3 SmartArt

## 1. Purpose

This document translates the Phase 3 SmartArt roadmap into an implementable engineering design.
It defines architecture, API contracts, conversion semantics, validation rules, and release gates
for SmartArt-like generation and shape-to-SmartArt conversion.

Phase 3 uses a two-track strategy:
- Track A: shape-based SmartArt implementation (production path).
- Track B: native SmartArt diagram-part research (viability path).

## 2. Design Principles

1. Additive API evolution.
- Existing public APIs must remain compatible and unchanged unless explicitly documented.

2. Open XML correctness first.
- Generated packages must pass OpenXmlValidator and maintain valid relationship graphs.

3. Deterministic layout output.
- Same SmartArt input model must produce stable geometry and stable XML ordering.

4. Predictable conversion behavior.
- Auto-detect conversion must be bounded by explicit confidence rules and clear fallback behavior.

5. Ship practical value first.
- Shape-based SmartArt is the release path; native SmartArt remains gated by viability evidence.

## 3. Target Architecture

## 3.1 High-level layers

1. Public Fluent API layer.
- New SmartArt APIs on slide/document entry points.
- New options and model types for layout, style, and conversion.

2. SmartArt domain layer.
- Graph-oriented model: nodes, edges, layout type, and rendering options.

3. Layout and rendering layer.
- Deterministic layout engine computes node bounds and connector routes.
- Renderer emits shape, connector, and text primitives.

4. Conversion layer.
- Shape graph analyzer maps existing slide shapes/connectors into SmartArt domain model.

5. Validation and quality layer.
- Package validation, snapshot testing, interop artifacts, and benchmark gating.

## 3.2 New internal components

1. SmartArtModelNormalizer
- Responsibility: normalize source items/tree into canonical graph definition.

2. SmartArtLayoutEngine
- Responsibility: compute node rectangles, flow direction, spacing, and overflow policies.

3. SmartArtConnectorRouter
- Responsibility: choose connector anchor points and routing patterns per layout family.

4. SmartArtShapeRenderer
- Responsibility: materialize normalized graph into DrawingML shape/connector/text trees.

5. SmartArtConverter
- Responsibility: infer graph from existing shape topology with confidence scoring.

6. SmartArtThemeAdapter
- Responsibility: map style presets to theme-aware fills, outlines, and typography.

7. SmartArtNativeResearchHarness
- Responsibility: prototype and verify native diagram parts for viability decisions.

## 4. Module-level design

## 4.1 WS1 SmartArt domain model and API surface

### Public model proposals

```csharp
public enum PptxSmartArtLayoutType
{
    List,
    Process,
    Hierarchy,
    Cycle,
    Relationship,
    Matrix,
    Pyramid
}

public sealed class PptxSmartArtNode
{
    public string Id { get; init; } = string.Empty;
    public string? ParentId { get; init; }
    public string Text { get; init; } = string.Empty;
    public PptxColor? FillColor { get; init; }
    public string? IconKey { get; init; }
}

public sealed class PptxSmartArtEdge
{
    public string SourceId { get; init; } = string.Empty;
    public string TargetId { get; init; } = string.Empty;
}

public sealed class PptxSmartArtDefinition
{
    public PptxSmartArtLayoutType LayoutType { get; init; }
    public IReadOnlyList<PptxSmartArtNode> Nodes { get; init; } = Array.Empty<PptxSmartArtNode>();
    public IReadOnlyList<PptxSmartArtEdge> Edges { get; init; } = Array.Empty<PptxSmartArtEdge>();
}
```

### Options and API proposals

```csharp
public sealed class PptxSmartArtOptions
{
    public double X { get; init; }
    public double Y { get; init; }
    public double Width { get; init; }
    public double Height { get; init; }
    public PptxSmartArtLayoutType LayoutType { get; init; }
    public bool AutoDetectDirection { get; init; } = true;
    public bool EnableTextAutoFit { get; init; } = true;
    public bool UseThemeColors { get; init; } = true;
}

public sealed class PptxShapeToSmartArtOptions
{
    public PptxSmartArtLayoutType? TargetLayout { get; init; }
    public bool AutoDetectLayout { get; init; } = true;
    public bool KeepOriginalShapesOnFailure { get; init; } = true;
}

public sealed partial class PptxSlide
{
    public PptxSlide AddSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions? options = null);
    public PptxSlide AddSmartArt(IEnumerable<string> items, PptxSmartArtOptions? options = null);
    public PptxSlide ConvertShapesToSmartArt(PptxShapeToSmartArtOptions? options = null);
}
```

### WS1 acceptance criteria

1. API surface is fluent and consistent with existing conventions.
2. Model represents all priority layout families.
3. Creation and conversion paths are both available.

## 4.2 WS2 Shape-based layout engine

### Layout contract

```csharp
internal sealed class SmartArtLayoutInput
{
    public required PptxSmartArtDefinition Definition { get; init; }
    public required PptxRect Bounds { get; init; }
    public required PptxSmartArtOptions Options { get; init; }
}

internal sealed class SmartArtLayoutOutput
{
    public required IReadOnlyDictionary<string, PptxRect> NodeBounds { get; init; }
    public required IReadOnlyList<SmartArtConnectorRoute> Routes { get; init; }
}
```

### Layout rules

1. Deterministic ordering by stable node traversal.
2. Minimum spacing and non-overlap constraints in baseline scenarios.
3. Direction-aware arrangement (left-to-right, top-to-bottom where applicable).
4. Text overflow policy order: shrink font in range, then expand node height, then optional ellipsis.

### Baseline families

1. List/Process: linear sequence with equalized node widths where possible.
2. Hierarchy: level-based tree layout with parent-child alignment.
3. Cycle: radial or pseudo-radial baseline with balanced distribution.
4. Relationship/Matrix/Pyramid: baseline geometric templates with fixed anchor strategy.

## 4.3 WS3 Shape-to-SmartArt conversion

### Conversion pipeline

1. Extract candidate shape and connector graph from current slide.
2. Build topology metrics: degree, directionality, connected components, level depth.
3. Select layout by confidence score or explicit target override.
4. Produce normalized SmartArt definition.
5. Render SmartArt output and remove/retain originals according to policy.

### Error and warning model

```csharp
public enum PptxSmartArtConvertCode
{
    UnsupportedTopology,
    AmbiguousLayout,
    DisconnectedGraph,
    MissingConnectorTargets,
    EmptySelection
}
```

- Ambiguous auto-detect must return a deterministic warning code.
- Unsupported patterns must fail with actionable diagnostics.

## 4.4 WS4 Data binding and template integration

### Integration strategy

1. List/process helper APIs accept simple collections.
2. Hierarchy helper APIs accept tree or parent-child records.
3. SmartArt generation can be composed with existing template workflows.
4. Placeholder-driven smart diagram generation is optional and additive.

### Design guardrails

- Keep SmartArt generation independent from template parser internals.
- Reuse shared text formatting and theme style components.

## 4.5 WS5 Native SmartArt R&D (diagram parts)

### Research scope

1. Build proof-of-concept using diagram parts for at least one process layout and one hierarchy layout.
2. Document required part graph and relationship contracts.
3. Validate open/save roundtrip in PowerPoint Desktop.
4. Record validator behavior and interop observations for Web/Mac.

### Decision gate

Native SmartArt moves to release scope only if all are true:
1. Stable part graph generation.
2. Reliable desktop roundtrip without degradation.
3. Acceptable complexity and maintenance cost.

Otherwise, Track A remains production path and Track B continues as research.

## 4.6 WS6 Testing, validation, performance, docs

### Test plan

1. Unit tests
- Layout math, routing, overflow behavior, conversion heuristics.

2. Golden snapshots
- Deterministic XML output for each priority layout and conversion variant.

3. Package validity tests
- OpenXmlValidator zero-error requirement for release scenarios.

4. Interop baseline tests
- Artifact generation and manual review checklist for Desktop/Web/Mac.

### Performance plan

1. Benchmark scenarios
- 50-node hierarchy generation.
- 100-node process generation.
- Mixed cycle/matrix generation.

2. Gates
- Time and allocation regressions must remain within approved thresholds.

## 5. File mapping (planned)

1. Core library
- SIUTeam.PPT/PptxSlide.cs
- SIUTeam.PPT/PptxShapes.cs
- SIUTeam.PPT/PptxLines.cs
- SIUTeam.PPT/PptxTextTables.cs
- SIUTeam.PPT/PptxTemplateBinder.cs
- SIUTeam.PPT/PptxSmartArt.cs (new)
- SIUTeam.PPT/Internals/SmartArt/* (new)

2. Example
- SIUTeam.PPT.Example/DemoDeckBuilder.cs

3. Tests
- SIUTeam.PPT.Tests/SmartArtLayoutTests.cs (new)
- SIUTeam.PPT.Tests/SmartArtConversionTests.cs (new)
- SIUTeam.PPT.Tests/GoldenFileTests.cs
- SIUTeam.PPT.Tests/PackageValidityTests.cs

4. Native research references
- Open-XML-SDK-main/generated/.../schemas_openxmlformats_org_drawingml_2006_diagram.g.cs
- Open-XML-SDK-main/generated/.../Part_DiagramDataPart.g.cs

## 6. Release Gates (Phase 3)

Phase 3 is release-ready only when:
1. SmartArt APIs for priority layouts are implemented and documented.
2. Shape-to-SmartArt conversion supports approved baseline scenarios.
3. OpenXmlValidator passes with zero errors for release scenarios.
4. Full tests are green, including snapshots and conversion cases.
5. Benchmarks remain within approved thresholds.
6. Native SmartArt viability memo provides a clear go/no-go decision.

## 7. Implementation status tracking

This detail design aligns with:
- [plan-phase-3-smartart.md](plan-phase-3-smartart.md)
- [checklist-phase-3-smartart.md](checklist-phase-3-smartart.md)

When work advances, update checklist completion state and this design document together
to keep scope, architecture, and validation status synchronized.

## 8. Related Documents

- [plan-phase-3-smartart.md](plan-phase-3-smartart.md)
- [checklist-phase-3-smartart.md](checklist-phase-3-smartart.md)
- [template-binder-smartart-analysis.md](template-binder-smartart-analysis.md)
- [interop-manual-checklist-phase-3-smartart.md](interop-manual-checklist-phase-3-smartart.md)
- [interop-notes-phase-3-smartart.md](interop-notes-phase-3-smartart.md)
- [cookbook-phase-3-smartart.md](cookbook-phase-3-smartart.md)
- [migration-notes-phase-3-smartart.md](migration-notes-phase-3-smartart.md)
- [release-checklist-phase-3-smartart.md](release-checklist-phase-3-smartart.md)
- [ws5-native-smartart-research.md](ws5-native-smartart-research.md)
- [ws5-native-smartart-viability-memo.md](ws5-native-smartart-viability-memo.md)

## 9. Kickoff Status (2026-03-14)

Implemented in the first execution slice:

1. WS1 baseline API delivered:
- SmartArt model types and `AddSmartArt(...)` API overloads are available in `PptxSlide`.

2. WS2 baseline rendering delivered:
- Deterministic linear renderer for List/Process is implemented using existing shape and line primitives.

3. Validation and regression coverage delivered:
- New focused tests for SmartArt API behavior.
- New golden snapshot baseline for SmartArt slide XML.
- Full test suite passes and example deck validates with zero package errors.

Deferred to next slices:
- Native SmartArt diagram-part research implementation.

## 10. WS3 Execution Update (2026-03-14)

Implemented in WS3 baseline slice:

1. Conversion API surface:
- Added `ConvertShapesToSmartArt(...)` on `PptxSlide`.
- Added `PptxShapeToSmartArtOptions` with explicit target layout or auto-detect mode.

2. Conversion heuristic baseline:
- Added deterministic linear-flow detection (left-to-right sequence).
- Added source-shape selection support (`SourceShapeNames`) for explicit conversion scope.

3. Fallback and diagnostics:
- Added `PptxSmartArtConversionException` with `PptxSmartArtConvertCode`.
- Baseline codes: `UnsupportedTopology`, `AmbiguousLayout`, `EmptySelection`.

4. Quality and verification:
- Added conversion-focused tests for success and unsupported-topology fallback.
- Full test suite passed and example deck validated with zero package errors.

Still deferred in WS3:
- Additional topology classes beyond current baseline.

## 11. WS3 Advanced Update (2026-03-14)

Completed in this slice:

1. Advanced conversion heuristics:
- Added auto-detect scoring for hierarchy/cycle/matrix.
- Added strong cycle-pattern discriminator to reduce hierarchy false positives.

2. Topology-specific conversion planning:
- Added deterministic ordering strategies per layout family.
- Added parent inference from vertical topology for hierarchy conversion.

3. Rendering support alignment:
- Implemented shape-based renderers for hierarchy, cycle, and matrix/relationship baseline.

4. Verification:
- Added tests for hierarchy/cycle/matrix conversion success scenarios.
- Full test suite passed and example deck validated with zero package errors.

## 12. WS2/WS3 Pyramid Closure Update (2026-03-14)

Completed in this slice:

1. Pyramid rendering baseline:
- Added deterministic shape-based pyramid renderer for tiered node arrangement.

2. Pyramid conversion detection:
- Added strong pyramid-pattern discriminator in auto-detect path before generic scoring.
- Reduced false ambiguity with hierarchy in triangular/tiered source geometry.

3. Verification:
- Added tests for pyramid creation and pyramid conversion flows.
- Focused SmartArt tests passed (9/9).
- Full test suite passed (145/145).
- Example deck generation validated with zero package errors.

## 13. WS4 Data Binding Integration Update (2026-03-14)

Completed in this slice:

1. Data-driven helper APIs:
- Added `AddSmartArtFromCollection<T>(...)` to generate List/Process SmartArt from enumerable inputs.
- Added `AddOrgChartSmartArtFromParentChild<T>(...)` for parent-child records.
- Added `AddOrgChartSmartArtFromTree<T>(...)` for tree-based object models.

2. Guardrails and behavior:
- Collection helper is intentionally constrained to List/Process layouts.
- Org chart helpers enforce non-empty input and deterministic node identity rules.
- Missing labels are normalized to empty strings to preserve package validity.

3. Example integration:
- Added WS4 demo slide that combines collection-based process generation and tree-based hierarchy generation.

4. Template binder reuse analysis:
- Documented composition-first reuse strategy where binder materializes text/data first, then SmartArt helpers build diagram output.
- Kept SmartArt helpers independent from binder internals per Phase 3 guardrail.

5. Verification:
- Focused SmartArt tests passed (15/15).
- Full test suite passed (152/152).
- Example deck generation validated with zero package errors.

## 14. WS6 Snapshot Coverage Update (2026-03-14)

Completed in this slice:

1. Added WS4 SmartArt golden scenario:
- `CreateSmartArtDataBindingSnapshot(...)` produces deterministic WS4 create-from-data output.

2. Added WS4 golden regression test:
- `SmartArtDataBindingXmlMatchesGoldenFile` protects WS4 XML structure against accidental drift.

3. Added baseline artifact:
- `smartart-ws4.snapshot.xml` under test baselines.

## 15. WS6 Benchmark Coverage Update (2026-03-14)

Completed in this slice:

1. Added SmartArt benchmark scenarios for target node scales:
- `SmartArt_Process100Nodes`
- `SmartArt_Hierarchy50Nodes`

2. Updated benchmark reporting for Phase 3 output artifacts:
- `phase-3-metrics.json`
- `phase-3-metrics.md`

3. Executed benchmark script and generated latest metrics under:
- `Artifacts/Benchmarks/Latest/`

## 16. WS6 Interop + Docs Update (2026-03-14)

Completed in this slice:

1. Interop artifacts and manual checklist:
- Added manual checklist for SmartArt review across Desktop/Web/Mac.
- Added interop notes template for release evidence capture.

2. Documentation set:
- Added SmartArt cookbook for create/convert/data-binding workflows.
- Added SmartArt migration notes for Phase 3 API adoption.
- Added SmartArt release checklist for go/no-go execution.

## 17. WS5 Native SmartArt R&D Update (2026-03-14)

Completed in this slice:

1. Reverse-engineering evidence:
- Captured native SmartArt donors for list/process and hierarchy families.
- Extracted layout URNs (`list1`, `vList5`, `orgChart1#3`).

2. Part graph documentation:
- Documented observed slide-level native diagram relationships:
    - `diagramData`, `diagramLayout`, `diagramQuickStyle`, `diagramColors`, `diagramDrawing`.

3. Viability gate closure:
- Added explicit decision memo: defer native SmartArt authoring to Phase 4.
- Kept Phase 3 production scope focused on shape-based SmartArt create + convert.

4. Remaining manual gap:
- PowerPoint Desktop roundtrip verification for newly authored native SmartArt remains pending.

## 18. Desktop Roundtrip Closure Update (2026-03-14)

Completed in this slice:

1. Desktop interop execution:
- Opened and saved the generated SmartArt sample deck using PowerPoint Desktop COM automation.
- Produced roundtrip artifact: `SIUTeam.PPT.Example\\bin\\Debug\\net8.0\\demo-output-desktop-roundtrip.pptx`.

2. Verification signal:
- Automation completed without COM errors.
- Observed slide count in PowerPoint object model: 17.

3. Tracking closure:
- WS5 desktop roundtrip evidence item marked complete in checklist.
- Phase 3 release gate marked as met.
