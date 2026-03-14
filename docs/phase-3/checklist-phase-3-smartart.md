# Phase 3 Checklist - SmartArt and Convert to SmartArt

## Overview

- [ ] Production path is finalized: shape-based SmartArt is the primary deliverable.
- [ ] Viability gate for native SmartArt R&D is finalized.
- [ ] Priority layout scope is finalized: List/Process, Hierarchy/Org chart, Cycle, Relationship/Matrix/Pyramid.

## WS1 - Domain Model and API Surface

### Completed

- [ ] `PptxSmartArtLayoutType` exists.
- [ ] `PptxSmartArtDefinition`, `PptxSmartArtNode`, `PptxSmartArtEdge` exist.
- [ ] `PptxSmartArtOptions` exists.
- [ ] `AddSmartArt(...)` API exists.
- [ ] `ConvertShapesToSmartArt(...)` API exists.
- [ ] Explicit mode + auto-detect mode exist.

### Pending

- [ ] WS1 baseline implementation is not complete yet.

## WS2 - Shape-based Layout Engine

### Completed

- [ ] Layout engine for List/Process exists.
- [ ] Layout engine for Hierarchy/Org chart exists.
- [ ] Layout engine for Cycle exists.
- [ ] Baseline layout engine for Relationship/Matrix/Pyramid exists.
- [ ] Stable connector routing/spacing rules exist.
- [ ] Style presets for nodes/connectors exist.

### Pending

- [ ] WS2 baseline implementation is not complete yet.

## WS3 - Convert Existing Shapes to SmartArt

### Completed

- [ ] Linear flow detection from existing shapes exists.
- [ ] Hierarchy detection from parent-child topology exists.
- [ ] Baseline cycle/matrix detection exists.
- [ ] Clear fallback behavior exists for ambiguous patterns.
- [ ] Warning/error codes exist for conversion failures.

### Pending

- [ ] WS3 baseline implementation is not complete yet.

## WS4 - Data Binding and Template Integration

### Completed

- [ ] Helper to create process/list from collections exists.
- [ ] Helper to create org chart from tree/parent-child source exists.
- [ ] Examples for SmartArt creation from data exist.
- [ ] Reuse analysis of template binder for SmartArt workflows exists.

### Pending

- [ ] WS4 baseline implementation is not complete yet.

## WS5 - Native SmartArt R&D

### Completed

- [ ] Sample PowerPoint SmartArt files were reverse-engineered.
- [ ] Part graph, URN, relationships, and layout/style/color references were documented.
- [ ] Native diagram-part prototype exists for at least one list/process layout.
- [ ] Native diagram-part prototype exists for at least one hierarchy layout.
- [ ] Roundtrip verification on PowerPoint Desktop exists.
- [ ] Viability memo exists: ship in Phase 3 or move to Phase 4.

### Pending

- [ ] WS5 baseline implementation is not complete yet.

## WS6 - Testing, Performance, Interop, Docs

### Completed

- [ ] Tests exist for each layout family.
- [ ] Tests exist for conversion scenarios.
- [ ] Snapshot/golden files for SmartArt output exist.
- [ ] Benchmarks exist for 50-node hierarchy and 100-node process.
- [ ] Interop artifacts/manual checklist for SmartArt exist.
- [ ] Cookbook/migration notes/release checklist for Phase 3 exist.

### Pending

- [ ] WS6 baseline implementation is not complete yet.

## Release Gate

- [ ] Full test suite is green.
- [ ] Example deck validates with 0 errors.
- [ ] SmartArt sample deck review is OK on PowerPoint Desktop.
- [ ] Interop notes for Web/Mac are updated.
- [ ] Performance regression remains within budget.
- [ ] Native SmartArt has a clear decision with no ambiguous scope.

## Conclusion

- [ ] Phase 3 release gate is not met yet.
- [ ] Target outcome: ship shape-based SmartArt with create + convert, plus a clear feasibility decision for native SmartArt.

## Related Documents

- [plan-phase-3-smartart.md](plan-phase-3-smartart.md)
- [detail-design-phase-3-smartart.md](detail-design-phase-3-smartart.md)