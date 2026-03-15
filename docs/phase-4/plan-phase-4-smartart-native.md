# SIUTeam.PPT Phase 4 Plan - Native SmartArt

## 1) Phase 4 Goals

The goal of Phase 4 is to productize native SmartArt authoring in SIUTeam.PPT using Open XML diagram parts,
making the library a first-class citizen for creating diagrams that PowerPoint can fully edit, re-layout,
and style after the file is generated.

Phase 3 delivered shape-based SmartArt (stable, production-quality) and completed native SmartArt feasibility research
(WS5 viability memo, donor file reverse-engineering, deferred to Phase 4). Phase 4 begins where that research ended.

Core objectives:

- Deliver a native SmartArt part-graph builder that correctly authors all five diagram-part relationships.
- Ship native layout coverage for all priority layout families: List/Process, Hierarchy/Org chart, Cycle, Matrix/Relationship, Pyramid.
- Achieve stable Desktop, Web, and Mac roundtrip for native SmartArt packages.
- Keep shape-based SmartArt as the stable fallback path; native is additive, not a replacement.

## 2) Success Definition

Phase 4 is successful only when all conditions below are met:

1. Native SmartArt can be authored for all five priority layout families using SIUTeam.PPT public APIs.
2. Generated native packages pass OpenXmlValidator at 100% for all layout families.
3. PowerPoint Desktop opens and roundtrips native SmartArt without modification or repair.
4. Web (Office Online) and Mac (PowerPoint for Mac) interop notes are captured with no P0 blockers.
5. Native path has benchmark coverage and stays within regression thresholds.
6. Tests, golden snapshots, and a perf baseline exist for the native path.
7. Cookbook, migration notes, and release checklist exist and are accurate.

## 3) Scope and Non-goals

### In scope

- Native SmartArt part-graph builder (DiagramDataPart, DiagramLayoutDefinitionPart, DiagramColorsPart, DiagramStylePart, DiagramPersistLayoutPart).
- Native relationship orchestration (correct slide part → diagram part relationships).
- Native layout coverage: List/Process, Hierarchy/Org chart, Cycle, Matrix/Relationship, Pyramid.
- Content-agnostic data rendering (node text from caller input, not hard-coded).
- Stable Desktop roundtrip with no repair dialogs.
- Web and Mac interop observation (not full parity testing, but no P0 blockers).
- New public API surface: `AddNativeSmartArt(...)` and overloads matching shape-based API patterns.
- Benchmark scenarios for native path.
- Golden snapshots for native part-graph XML.
- Updated cookbook, migration notes, release checklist.

### Non-goals in Phase 4

- Replacing or removing shape-based SmartArt. Both paths coexist.
- Supporting all SmartArt layout URNs that exist in PowerPoint (only priority families).
- Full fidelity replication of PowerPoint's auto-layout engine or animation re-mapping.
- GUI/visual SmartArt designer tooling.
- Native animation override per node (node-level timing deferred to Phase 5+).
- Transition effects or morph animations tied to native SmartArt.

## 4) Baseline Assessment Before Phase 4

### 1. Native SmartArt research (Phase 3 WS5 deliverables)

- Status: complete and actionable.
- Available: donor file reverse-engineering notes, layout URN catalog, relationship graph contracts, viability memo.
- Phase 4 value: engineering can begin directly from documented part-graph blueprints.

### 2. Shape-based SmartArt engine (Phase 3 production path)

- Status: fully shipped and stable.
- Available: all layout families, conversion, data-binding helpers, tests, benchmarks.
- Phase 4 value: coexistence reference — new native API must follow same public API patterns.

### 3. Open XML SDK generated types

- Status: complete coverage of diagram namespaces.
- Available: `DiagramDataPart`, `DiagramLayoutDefinitionPart`, `DiagramColorsPart`, `DiagramStylePart`, `DiagramPersistLayoutPart`.
- Phase 4 value: SDK covers all required part types; no raw XML authoring needed.

### 4. Validation and test infrastructure

- Status: strong.
- Available: OpenXmlValidator, golden snapshots, perf baselines, COM roundtrip automation.
- Phase 4 value: same toolchain used for Phase 3 gates applies directly to native path.

### 5. Interop baseline

- Status: Phase 3 Desktop roundtrip passed (17 slides, COM open/save). Web/Mac noted as observation-only.
- Phase 4 value: Desktop COM automation script is reusable for native SmartArt deck roundtrip.

## 5) Proposed Architecture

### Component overview

```
Public API layer
  ↓
NativeSmartArtBuilder  (orchestrates all parts)
  ├── DiagramDataPartBuilder      (nodes, connections, pt elements, cxn elements)
  ├── DiagramLayoutPartBuilder    (layout definition XML per URN family)
  ├── DiagramColorsPartBuilder    (color transform per style preset)
  ├── DiagramStylePartBuilder     (style definition per style preset)
  ├── DiagramPersistLayoutPartBuilder  (per-node geometry / extLst)
  └── DiagramRelationshipOrchestrator (wires slide → all 5 diagram parts)
```

### Part-graph relationship model (from Phase 3 WS5 research)

Each native SmartArt on a slide requires exactly 5 diagram parts in the package:

| Part | Relationship type | Notes |
|---|---|---|
| DiagramDataPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData` | Node/edge semantic model |
| DiagramLayoutDefinitionPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout` | Layout URN and rules |
| DiagramColorsPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors` | Color transform |
| DiagramStylePart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle` | Style definition |
| DiagramPersistLayoutPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramPersistLayout` | Cached geometry |

The `<p:graphicFrame>` element on the slide references these parts via `<p:nvGraphicFramePr>` and the `<a:graphicData>` element referencing the diagram namespace.

### Public API pattern

Native API mirrors shape-based API surface with an explicit `Native` qualifier to allow coexistence:

```csharp
// New in Phase 4
slide.AddNativeSmartArt(strings, PptxSmartArtLayoutType.Process, options);
slide.AddNativeSmartArt(definition, options);
slide.AddNativeSmartArtFromCollection<T>(source, selector, layout, options);
slide.AddNativeOrgChartSmartArtFromParentChild<T>(source, idSel, parentSel, labelSel, options);
slide.AddNativeOrgChartSmartArtFromTree<T>(roots, childrenSel, labelSel, idSel, options);
```

`PptxSmartArtOptions` is shared between shape-based and native paths. A new `PptxNativeSmartArtOptions` sub-type extends it with native-specific controls (layout URN override, persist-layout cache mode, color/style variant).

## 6) Detailed Workstreams

## WS1 - Native SmartArt Part-Graph Builder Infrastructure

### Goal

Build the core infrastructure that creates and wires all 5 diagram parts for a single SmartArt instance on a slide.

### Deliverables

- `NativeSmartArtBuilder` orchestrator class (internal).
- `DiagramDataPartBuilder` — encodes nodes, connections, pt/cxn elements into DiagramDataPart XML.
- `DiagramLayoutPartBuilder` — selects layout XML template by URN, embeds layout definition.
- `DiagramColorsPartBuilder` — selects color transform template by style preset.
- `DiagramStylePartBuilder` — selects quick-style definition template by style preset.
- `DiagramPersistLayoutPartBuilder` — generates initial geometry cache for node bounds.
- `DiagramRelationshipOrchestrator` — adds all 5 relationships to the slide part.
- Unit tests for builder infrastructure components.

### Acceptance criteria

- A minimal single-node SmartArt (any layout) passes OpenXmlValidator.
- Part graph relationship count is exactly 5 for a single SmartArt instance.
- Builder is internal; only public APIs touch NativeSmartArtBuilder externally.

## WS2 - Native List and Process Layouts

### Goal

Ship native SmartArt for the List and Process layout families using researched URNs (`list1`, `vList5`, etc.).

### Deliverables

- Layout definition XML for `list1` (basic block list).
- Layout definition XML for `vList5` (vertical bullet list).
- Layout definition XML for a basic horizontal process flow (target URN: `chevronList` or `process1`).
- `AddNativeSmartArt(strings, Process/List, options)` API working end-to-end.
- Tests for list/process native output (validator, snapshot).
- Golden snapshot for at least one list and one process layout.

### Acceptance criteria

- List/Process native output passes OpenXmlValidator.
- PowerPoint Desktop opens the deck without repair dialog.
- Text content is correctly mapped from caller input to node labels.

## WS3 - Native Hierarchy and Org Chart Layouts

### Goal

Ship native SmartArt for the Hierarchy and Org chart layout families using researched URN (`orgChart1`).

### Deliverables

- Layout definition XML for `orgChart1` (standard hierarchy / org chart).
- Layout definition XML for a labeled hierarchy (target URN: `hierarchy1`).
- `AddNativeOrgChartSmartArtFromParentChild(...)` and `AddNativeOrgChartSmartArtFromTree(...)` APIs working end-to-end.
- Tests for hierarchy/org-chart native output.
- Golden snapshot for hierarchy layout.

### Acceptance criteria

- Hierarchy native output passes OpenXmlValidator.
- Parent-child relationships in DiagramDataPart correctly encode the `cxn` element source/destination.
- PowerPoint Desktop renders hierarchy with correct parent-child visual ordering.

## WS4 - Native Cycle, Matrix, Relationship, and Pyramid Layouts

### Goal

Complete the full native layout coverage by shipping Cycle, Matrix, Relationship, and Pyramid families.

### Deliverables

- Layout definition XML for `cycle1` (basic cycle).
- Layout definition XML for `matrix1` (basic matrix).
- Layout definition XML for `relationship1` or `radialList1` (relationship/radial layout).
- Layout definition XML for `pyramid1` (basic pyramid).
- `AddNativeSmartArt(definition, options)` API routing to correct native layout builder.
- Tests for each layout family (validator, roundtrip, snapshot).
- Updated golden snapshots.

### Acceptance criteria

- All four layout families pass OpenXmlValidator.
- Node count is not artificially limited — test with at least 3 nodes per layout.
- PowerPoint Desktop opens all layout families in the same deck without repair.

## WS5 - Interop, Performance, and Roundtrip Gate

### Goal

Validate native SmartArt across environments and confirm performance is acceptable.

### Deliverables

- Desktop roundtrip test (COM automation, PASS/FAIL evidence).
- Web (Office Online) open and save observation notes.
- Mac (PowerPoint for Mac) open observation notes.
- Benchmark scenarios for native List/Process 100-node and Hierarchy 50-node paths.
- Phase 4 performance baseline file (`Artifacts/Benchmarks/Baseline/phase-4-baseline.json`).
- Regression gate run and PASS confirmation.
- Updated interop notes with native-specific observations.

### Acceptance criteria

- Desktop roundtrip: PASS (no repair dialog, slide count stable).
- Web + Mac: no P0 blockers (known rendering difference notes are acceptable).
- Performance regression: within 10% of baseline for all native scenarios.

## WS6 - Tests, Snapshots, Docs, and Release Gate

### Goal

Complete quality and documentation gate so Phase 4 can be formally closed.

### Deliverables

- Full test suite green (all tests including new native tests).
- Golden snapshots for native part-graph XML per layout family.
- Updated example deck with native SmartArt slides.
- Cookbook for native SmartArt API usage.
- Migration notes for users upgrading from shape-based to native API.
- Release checklist for Phase 4.
- Interop manual checklist for native SmartArt.
- All Phase 4 docs reviewed and accurate.

### Acceptance criteria

- All tests green.
- Example deck validator errors = 0.
- Cookbook covers all five layout families with code examples.
- Migration notes document API differences between shape-based and native paths.
- Release checklist signed off.

## 7) Risk Assessment

| Risk | Likelihood | Impact | Mitigation |
|---|---|---|---|
| PowerPoint Desktop rejects native part-graph for non-trivial layouts | Medium | High | Test after each layout URN is added; not batch-validate at the end |
| DiagramPersistLayoutPart geometry cache causes rendering artifacts | Medium | Medium | Use empty/minimal cache; rely on PowerPoint auto-layout on first open |
| DiagramLayoutDefinitionPart XML schema is under-documented | High | Medium | Use donor files as ground truth; validate against SDK types |
| Web/Online SmartArt rendering differs from Desktop | Medium | Low (observation only) | Document in interop notes; not a Phase 4 blocker |
| Native path performance significantly worse than shape-based | Low | Medium | Measure early; native XML authoring is expected to be faster than shape rendering |

## 8) Related Documents

- [checklist-phase-4-smartart-native.md](checklist-phase-4-smartart-native.md)
- [detail-design-phase-4-smartart-native.md](detail-design-phase-4-smartart-native.md)
- [cookbook-phase-4-smartart-native.md](cookbook-phase-4-smartart-native.md)
- [migration-notes-phase-4-smartart-native.md](migration-notes-phase-4-smartart-native.md)
- [release-checklist-phase-4-smartart-native.md](release-checklist-phase-4-smartart-native.md)
- [interop-manual-checklist-phase-4-smartart-native.md](interop-manual-checklist-phase-4-smartart-native.md)
- [interop-notes-phase-4-smartart-native.md](interop-notes-phase-4-smartart-native.md)
- [native-smartart-builder-design.md](native-smartart-builder-design.md)
- [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md)
- [phase3-to-phase4-handoff.md](phase3-to-phase4-handoff.md)
