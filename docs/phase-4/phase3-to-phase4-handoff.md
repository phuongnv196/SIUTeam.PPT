# Phase 3 → Phase 4 Handoff

## 1. Purpose

This document captures everything Phase 4 needs to know from Phase 3 before implementation begins.
It covers decisions made in Phase 3 that carry forward, research deliverables from WS5 that Phase 4
builds on, known risks documented in the viability memo, and implementation notes from the
shape-based SmartArt engine that are relevant for native API parity.

---

## 2. Phase 3 Decisions That Carry Forward

### 2.1 Shape-based SmartArt remains the stable path

Phase 3 shipped shape-based SmartArt as the production path. Phase 4 does **not** replace it.
Both paths coexist. The shape-based APIs (`AddSmartArt`, `ConvertShapesToSmartArt`, etc.) are frozen
and must not be modified by Phase 4 work.

All Phase 4 implementation is **additive only**.

### 2.2 API naming convention

Phase 3 established the naming pattern:
- `AddSmartArt(labels, layout, options)` — shape-based, no qualifier
- `ConvertShapesToSmartArt(options)` — shape-based, no qualifier

Phase 4 follows the same pattern with an explicit `Native` qualifier:
- `AddNativeSmartArt(labels, layout, options)` — native path
- `AddNativeOrgChartSmartArtFromParentChild(...)` — native hierarchy path

The `Native` qualifier must be consistent across all new method names.

### 2.3 Options inheritance

`PptxNativeSmartArtOptions` extends `PptxSmartArtOptions`.
`PptxSmartArtOptions` is shared between both paths.
Properties on `PptxSmartArtOptions` must not be interpreted differently in the native path.

### 2.4 Layout type enum is shared

`PptxSmartArtLayoutType` covers all layout families for both paths.
No new enum values are needed in Phase 4 for the priority families.
If a new layout family is added, extend the enum in a backward-compatible way.

### 2.5 Style presets are shared

`PptxSmartArtStylePreset` (`Professional`, `Natural`, `Contrast`) maps to native URNs.
See [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md) for the mapping.

---

## 3. WS5 Research Handoff

Phase 3 WS5 produced two research documents. Phase 4 engineering should read both before implementing WS1:

- `docs/phase-3/ws5-native-smartart-research.md` — donor file analysis, layout URNs, relationship graph contracts.
- `docs/phase-3/ws5-native-smartart-viability-memo.md` — viability decision, exit criteria, known risks.

### Key findings from WS5 research

**Confirmed layout URNs (from donor files):**
- `list1` — Basic Block List (confirmed working in PowerPoint Desktop)
- `vList5` — Vertical Bullet List (confirmed working in PowerPoint Desktop)
- `orgChart1#3` — Org chart variant (confirmed working in PowerPoint Desktop; note the `#3` suffix variant)

**Part-graph relationship contracts:**
- Each SmartArt requires exactly 5 diagram parts per instance.
- The `<p:graphicFrame>` element on the slide uses `<dgm:relIds>` with 4 relationship attributes:
  `r:dm` (data), `r:lo` (layout), `r:qs` (quickStyle), `r:cs` (colors).
- `DiagramPersistLayoutPart` is referenced from `DiagramDataPart`'s `extLst`, not directly from the slide.

**Prototype observations:**
- A minimal prototype with `list1` layout opened correctly in PowerPoint Desktop without repair.
- An org chart prototype with `orgChart1#3` opened correctly and activated the SmartArt editor.
- Empty `DiagramPersistLayoutPart` (no geometry cache) is safe — PowerPoint auto-populates on first save.

**What was NOT prototyped in Phase 3:**
- Cycle, Matrix, Relationship, Pyramid URN extraction from donors.
- Multi-instance SmartArt (more than one native SmartArt on the same slide).
- Slides with both shape-based and native SmartArt coexisting.

---

## 4. Known Risks from Viability Memo

The following risks were identified in `ws5-native-smartart-viability-memo.md`.
Phase 4 engineers should regard these as the initial risk register.

| Risk | Severity | Mitigation |
|---|---|---|
| Layout XML schema is under-documented | Medium | Use donor files as ground truth |
| `orgChart1#3` URN variant inconsistency | Low | Test both `orgChart1` and `orgChart1#3`; use whichever roundtrips cleanly |
| Multi-instance SmartArt relationship ID collision | Medium | Implement monotonic part-name counter in `DiagramRelationshipOrchestrator` |
| DiagramPersistLayoutPart schema differences between PowerPoint versions | Low | Ship minimal/empty cache; not version-sensitive |
| Web/Mac SmartArt rendering parity | Medium | Observation-only; not a Phase 4 release blocker |

---

## 5. Phase 3 Shape-based Engine: Notes for Native API Parity

The following behaviors in the shape-based engine should be preserved or adapted in the native path:

### 5.1 Node count guardrails

Shape-based engine throws for empty input. Native path should do the same:

```csharp
if (!nodes.Any())
    throw new ArgumentException("SmartArt definition must contain at least one node.", nameof(definition));
```

### 5.2 Label truncation

Shape-based engine truncates labels at 200 characters with a warning via `PptxSmartArtOptions.MaxLabelLength`.
Native path should honor the same `MaxLabelLength` property when encoding `<dgm:t>` text content.

### 5.3 Bounds handling

Shape-based engine uses `PptxSmartArtOptions.Bounds` (a `PptxRect` in pixels) converted to EMU.
Native path must honor `Bounds` for the `<p:xfrm>` element in the `<p:graphicFrame>`.
If `Bounds` is not set, throw `InvalidOperationException` (no default bounds for native diagrams).

### 5.4 Style preset default

Default `StylePreset` is `PptxSmartArtStylePreset.Professional` in both paths.

### 5.5 Hierarchy API semantics

- `AddOrgChartSmartArtFromParentChild`: source list may be unordered; ordering by parent-first depth traversal.
- `AddOrgChartSmartArtFromTree`: root nodes are ordered as given; children are ordered as given.
- Both behaviors carry forward to native equivalents.

---

## 6. Test Infrastructure Reuse

Phase 4 reuses all existing test infrastructure from Phase 3:

| Infrastructure | Phase 3 location | Phase 4 reuse |
|---|---|---|
| `OpenXmlTestHelper` | `SIUTeam.PPT.Tests/OpenXmlTestHelper.cs` | Direct reuse for validator calls |
| `GoldenFileScenarioBuilder` | `SIUTeam.PPT.Tests/GoldenFileScenarioBuilder.cs` | Direct reuse for snapshot generation |
| `GoldenFileTests` | `SIUTeam.PPT.Tests/GoldenFileTests.cs` | Add new native test scenarios |
| Benchmark runner | `scripts/run-benchmarks.ps1` | Add native benchmark scenarios |
| Regression gate | `scripts/check-perf-regression.ps1` | Point to phase-4-baseline.json |
| COM roundtrip automation | PowerShell inline in release checklist | Reuse verbatim |

---

## 7. Example Deck Integration

Phase 3 example deck (`SIUTeam.PPT.Example/DemoDeckBuilder.cs`) covers shape-based SmartArt.

Phase 4 must add at least one native SmartArt slide per layout family to the example deck.
New slides should be added **after** the existing Phase 3 slides to avoid reindex issues.

Suggested slide sequence to append:

1. Native List SmartArt (basic block list, 4 items)
2. Native Process SmartArt (chevron, 4 steps)
3. Native Org Chart / Hierarchy (CEO + 2 direct reports + 2 sub-reports)
4. Native Cycle SmartArt (4 phases)
5. Native Matrix SmartArt (2×2 quadrant)
6. Native Pyramid SmartArt (4 tiers)

---

## 8. Phase 4 Exit Criteria (from Viability Memo)

The following exit criteria were defined in `ws5-native-smartart-viability-memo.md` as the
conditions under which Phase 4 would be considered successful:

1. Native authoring is possible for all 5 priority layout families without manual intervention.
2. Generated packages pass OpenXmlValidator with zero errors.
3. PowerPoint Desktop opens and roundtrips without repair for all families.
4. Web and Mac interop has no P0 blockers.
5. Performance is competitive with or better than shape-based path.
6. Public API is intuitive and consistent with Phase 3 shape-based API patterns.

These criteria are formalized in [release-checklist-phase-4-smartart-native.md](release-checklist-phase-4-smartart-native.md).
