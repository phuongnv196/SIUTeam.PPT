# SIUTeam.PPT Phase 3 Plan - SmartArt and Convert to SmartArt

## 1) Phase 3 Goals

The goal of Phase 3 is to move SIUTeam.PPT into the diagram/SmartArt feature area using two parallel tracks:

- Deliver shape-based SmartArt so users can quickly create and convert layouts with stable, testable, data-bindable output.
- Run native SmartArt feasibility research using Open XML diagram parts to decide whether native support should ship late in Phase 3 or move to Phase 4.

Phase 3 prioritizes practical user value first, while keeping the native direction open if research proves feasible.

## 2) Success Definition

Phase 3 is successful only when all conditions below are met:

1. Public APIs exist for SmartArt-like layout generation for priority groups: List/Process, Hierarchy/Org chart, Cycle, Relationship/Matrix/Pyramid.
2. Public APIs exist to convert existing shapes/connectors into corresponding graph/layout structures with predictable accuracy and clear fallback behavior.
3. Shape-based output passes OpenXmlValidator at 100% for core test scenarios.
4. Example decks cover each priority layout group and conversion workflow.
5. Full test suite is green, with stable golden snapshots for layout generation.
6. Benchmarks for large diagrams exist and remain within approved regression thresholds.
7. A native SmartArt viability report is delivered, even if the conclusion is to not ship native support in Phase 3.

## 3) Scope and Non-goals

### In scope

- Shape-based SmartArt builder based on existing shape + connector + text primitives.
- Convert existing shapes to SmartArt layouts for inferable patterns.
- Shared graph model for list/process/hierarchy/cycle/relationship/matrix/pyramid.
- Data-driven SmartArt generation from array/tree inputs.
- Examples, tests, validator gates, perf gates, and interop review for shape-based output.
- Native SmartArt R&D using Open XML SDK diagram parts.

### Non-goals in Phase 3

- Committing to full native parity with PowerPoint SmartArt in the first release.
- Supporting every SmartArt layout available in PowerPoint.
- Reverse-engineering all proprietary PowerPoint auto-layout logic.
- Delivering a GUI editor or visual SmartArt designer.

## 4) Baseline Assessment Before Phase 3

1. Shape/text/line foundation
- Status: strong.
- Available: broad shape catalog, connector types, rich text runs, visual effects, theme/background controls.
- Phase 3 value: sufficient to build a shape-based SmartArt engine.

2. Template/data-binding foundation
- Status: good.
- Available: `BindTemplate`, slide repeat, shape expansion, table-row expansion.
- Phase 3 value: reusable for data-driven SmartArt generation.

3. Validation/test foundation
- Status: good.
- Available: OpenXmlValidator, golden snapshots, perf baselines, interop artifacts.
- Phase 3 value: enough to enforce stronger SmartArt release gates.

4. Native SmartArt support
- Status: not implemented.
- Available: Open XML SDK generated types and packaging parts for diagram namespaces.
- Missing: builder, relationship orchestration, semantic validator, layout engine, roundtrip certainty.

## 5) Proposed Architecture

### Track A - Shape-based SmartArt (production path)

Build an internal graph model and renderer that generates shape/connector/text content on slides.

Core components:

- `PptxSmartArtLayoutType` enum.
- `PptxSmartArtNode` and `PptxSmartArtEdge` models.
- `PptxSmartArtDefinition` as normalized graph input.
- `PptxSmartArtOptions` for style, spacing, theme mapping, animation, and conversion behavior.
- `PptxSmartArtRenderer` for layout and rendering.
- `PptxSmartArtConverter` for graph inference from existing shapes/connectors.

### Track B - Native SmartArt R&D

Use `DiagramDataPart`, `DiagramLayoutDefinitionPart`, `DiagramColorsPart`, `DiagramStylePart`, and `DiagramPersistLayoutPart` to prototype native SmartArt packaging.

This track must answer three questions:

1. Can we author stable diagram part graphs?
2. Does PowerPoint Desktop open/save roundtrip without degradation?
3. Is implementation complexity reasonable for a Phase 3 release?

## 6) Detailed Workstreams

## WS1 - SmartArt Domain Model and API Surface

### Deliverables

- Shared graph model for SmartArt.
- Slide-level/document-level APIs for SmartArt creation and conversion from shapes.

### Tasks

1. Define `PptxSmartArtLayoutType`, `PptxSmartArtDefinition`, `PptxSmartArtNode`, `PptxSmartArtEdge`.
2. Define `PptxSmartArtOptions` for style, spacing, text fitting, connector mode, and animation defaults.
3. Add APIs to create SmartArt from graph inputs and from data tree/list inputs.
4. Add APIs to convert existing shapes using explicit target layout and auto-detect modes.

### Acceptance criteria

- API design is fluent and consistent with existing style.
- Model can represent all priority layouts.
- API paths are clear for both create-new and convert flows.

## WS2 - Shape-based Layout Engine

### Deliverables

- Layout engine for List/Process, Hierarchy/Org chart, Cycle, Relationship/Matrix/Pyramid.
- Predictable connector routing and spacing rules.

### Tasks

1. Implement layout algorithm for List/Process.
2. Implement layout algorithm for Hierarchy/Org chart.
3. Implement layout algorithm for Cycle.
4. Implement baseline layout algorithm for Relationship/Matrix/Pyramid.
5. Define node sizing, spacing, connector anchor, and overflow handling rules.

### Acceptance criteria

- Shape-based output opens stably in PowerPoint.
- No severe overlap in baseline scenarios.
- Validator and snapshot tests pass.

## WS3 - Convert Existing Shapes to SmartArt

### Deliverables

- Heuristic engine to infer graph structure from existing shapes/connectors.
- Clear fallback and warning model for ambiguous patterns.

### Tasks

1. Detect linear flow from horizontal/vertical shape sequences.
2. Detect hierarchy from parent-child topology.
3. Detect cycle and matrix/relationship at baseline level.
4. Add explicit override mode when auto-detect confidence is low.
5. Add error/warning codes for conversion failures.

### Acceptance criteria

- Conversion is correct for approved sample scenarios.
- Auto-detect is predictable; ambiguous patterns must fall back clearly.
- Tests cover success, partial success, and unsupported patterns.

## WS4 - Data Binding and Template Integration

### Deliverables

- SmartArt generation from array/tree models.
- Integration with template/data-binding flows where appropriate.

### Tasks

1. Add helper for process/list generation from collections.
2. Add helper for org chart generation from tree/parent-child sources.
3. Evaluate how `PptxTemplateBinder` can be reused for SmartArt workflows.
4. Add examples for create-from-data and convert-from-template-shapes.

### Acceptance criteria

- At least one org-chart/process use case is achievable in <= 20 lines.
- Tests cover tree depth, empty items, missing labels, and long text.

## WS5 - Native SmartArt R&D

### Deliverables

- Native SmartArt package prototype for at least one list/process layout and one hierarchy layout.
- Viability report and risk register.

### Tasks

1. Reverse-engineer 2-3 real PowerPoint SmartArt files.
2. Document part graphs, relationship types, IDs, URNs, and layout/style/color references.
3. Build prototype authoring with diagram parts.
4. Validate open/save roundtrip on PowerPoint Desktop.
5. Evaluate Web/Mac interop and validator gaps.

### Acceptance criteria

- Native proof-of-concept opens successfully in PowerPoint Desktop.
- Decision memo exists: keep in Phase 3 or move to Phase 4.

## WS6 - Testing, Performance, Interop, and Docs

### Deliverables

- Test suite, golden snapshots, perf baselines, interop notes, cookbook, migration notes, release checklist.

### Tasks

1. Add tests for each layout and conversion path.
2. Add snapshots for shape-based XML generation.
3. Add benchmarks for 50-node hierarchy, 100-node process, and matrix/cycle scenarios.
4. Add interop artifacts and manual review checklist.
5. Update SmartArt docs/cookbook/release checklist.

### Acceptance criteria

- Full test suite is green.
- Example outputs validate with 0 errors.
- Performance does not regress beyond budget.
- Docs cover create + convert + limitations.

## 7) Sprint Plan (proposed 10-12 weeks)

## Sprint 1-2 (Model + API Foundation)

- Finalize graph model, layout enum, options, and API surface.
- Finalize acceptance matrix for priority layouts.

Exit criteria:

- Design is approved.
- Skeleton APIs compile and placeholder tests exist.

## Sprint 3-5 (Process + Hierarchy)

- Implement List/Process.
- Implement Hierarchy/Org chart.
- Add example slides and baseline tests.

Exit criteria:

- Two priority layouts generate stably.
- Validator passes and snapshots are stable.

## Sprint 6-7 (Cycle + Matrix/Relationship + Convert)

- Implement Cycle and Relationship/Matrix/Pyramid baseline.
- Implement conversion heuristics and explicit override mode.

Exit criteria:

- Conversion paths work for sample scenarios.
- Baseline layout families have examples/tests.

## Sprint 8-9 (Data + Performance + Interop)

- Add tree/list helpers.
- Add benchmarks, perf gates, interop artifacts.
- Fix stability issues.

Exit criteria:

- Benchmarks are stable.
- Interop review includes artifacts and known limitations.

## Sprint 10-12 (Native R&D + Release Hardening)

- Native SmartArt prototype.
- Viability decision.
- Final docs/cookbook/checklist.

Exit criteria:

- Shape-based release gate is green.
- Native SmartArt has a clear decision.

## 8) Risks and Decisions to Track

1. Biggest risk: native SmartArt has complex part graphs and PowerPoint may silently degrade invalid XML.
2. Shape-based output is easier to ship, but it is not truly native SmartArt in PowerPoint UI.
3. Converting existing shapes to SmartArt requires bounded heuristics; avoid promising conversion for every arrangement.
4. Layout engine is the highest-effort area; prioritize deterministic layout over chasing 100% proprietary PowerPoint behavior.
5. Native SmartArt should ship only if viability gates pass, and must not block core Phase 3 value.

## 9) Relevant Implementation Files

- `SIUTeam.PPT/PptxSlide.cs`
- `SIUTeam.PPT/PptxShapes.cs`
- `SIUTeam.PPT/PptxLines.cs`
- `SIUTeam.PPT/PptxTextTables.cs`
- `SIUTeam.PPT/PptxTemplateBinder.cs`
- `SIUTeam.PPT.Example/DemoDeckBuilder.cs`
- `SIUTeam.PPT.Tests/ShapeApiTests.cs`
- `SIUTeam.PPT.Tests/GoldenFileTests.cs`
- `SIUTeam.PPT.Tests/PackageValidityTests.cs`
- `Open-XML-SDK-main/generated/.../schemas_openxmlformats_org_drawingml_2006_diagram.g.cs`
- `Open-XML-SDK-main/generated/.../Part_DiagramDataPart.g.cs`
- `Open-XML-SDK-main/test/DocumentFormat.OpenXml.Tests/GeneratedClass001.cs`

## 10) Related Documents

- [detail-design-phase-3-smartart.md](detail-design-phase-3-smartart.md)
- [checklist-phase-3-smartart.md](checklist-phase-3-smartart.md)