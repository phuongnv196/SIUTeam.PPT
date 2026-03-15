# Phase 4 Checklist - Native SmartArt

## Overview

- [x] Phase 4 scope finalized: native SmartArt builder for all priority layout families.
- [x] Part-graph architecture reviewed and approved.
- [x] Phase 3 WS5 research handoff reviewed by implementer.

## WS1 - Native Part-Graph Builder Infrastructure

### Infrastructure components

- [x] `NativeSmartArtBuilder` orchestrator class (internal) exists.
- [x] `DiagramDataPartBuilder` encodes nodes and connections as `pt`/`cxn` elements.
- [x] `DiagramLayoutPartBuilder` selects layout XML by URN family.
- [x] `DiagramColorsPartBuilder` selects color transform by style preset.
- [x] `DiagramStylePartBuilder` selects quick-style definition by style preset.
- [x] `DiagramPersistLayoutPartBuilder` generates initial geometry cache.
- [x] `DiagramRelationshipOrchestrator` wires all 5 part relationships to slide part.

### Validation

- [x] Single-node SmartArt (any layout) passes OpenXmlValidator.
- [x] Part graph has exactly 5 diagram part relationships per SmartArt instance.

### Pending

- [x] WS1 baseline implementation is complete.

## WS2 - Native List and Process Layouts

### Layout implementations

- [x] Layout definition XML for `list1` (basic block list) exists.
- [x] Layout definition XML for `vList5` (vertical bullet list) exists.
- [x] Layout definition XML for a horizontal process flow layout exists.
- [x] `AddNativeSmartArt(strings, Process, options)` API works end-to-end.
- [x] `AddNativeSmartArt(strings, List, options)` API works end-to-end.

### Validation and testing

- [x] List/Process native output passes OpenXmlValidator.
- [x] Tests exist for list and process native output.
- [x] Golden snapshot exists for at least one list layout.
- [x] Golden snapshot exists for at least one process layout.
- [x] PowerPoint Desktop opens list/process native deck without repair dialog.

### Pending

- [x] WS2 baseline implementation is complete.

## WS3 - Native Hierarchy and Org Chart Layouts

### Layout implementations

- [x] Layout definition XML for `orgChart1` (org chart / standard hierarchy) exists.
- [x] Layout definition XML for `hierarchy1` (labeled hierarchy) exists.
- [x] `AddNativeOrgChartSmartArtFromParentChild(...)` API works end-to-end with native path.
- [x] `AddNativeOrgChartSmartArtFromTree(...)` API works end-to-end with native path.

### Validation and testing

- [x] Hierarchy native output passes OpenXmlValidator.
- [x] `cxn` elements in DiagramDataPart correctly encode parent-child relationships.
- [x] Tests exist for hierarchy and org chart native output.
- [x] Golden snapshot exists for hierarchy layout.
- [x] PowerPoint Desktop renders hierarchy with correct visual ordering.

### Pending

- [x] WS3 baseline implementation is complete.

## WS4 - Native Cycle, Matrix, Relationship, and Pyramid Layouts

### Layout implementations

- [x] Layout definition XML for `cycle1` (basic cycle) exists.
- [x] Layout definition XML for `matrix1` (basic matrix) exists.
- [x] Layout definition XML for a relationship/radial layout exists.
- [x] Layout definition XML for `pyramid1` (basic pyramid) exists.
- [x] `AddNativeSmartArt(definition, options)` routes to correct native builder per layout type.

### Validation and testing

- [x] Cycle native output passes OpenXmlValidator.
- [x] Matrix native output passes OpenXmlValidator.
- [x] Relationship native output passes OpenXmlValidator.
- [x] Pyramid native output passes OpenXmlValidator.
- [x] Tests exist for each native layout family.
- [x] Golden snapshot exists for each native layout family.
- [x] PowerPoint Desktop opens all native layout families in one deck without repair.

### Pending

- [x] WS4 baseline implementation is complete.

## WS5 - Interop, Performance, and Roundtrip Gate

### Desktop roundtrip

- [x] Native SmartArt example deck generated without validator errors.
- [x] PowerPoint Desktop COM roundtrip test runs: status = PASS.
- [x] No repair dialog on Desktop open.
- [x] Slide count stable before and after roundtrip.

### Web and Mac observations

- [x] Web (Office Online) open observation notes captured.
- [x] Mac (PowerPoint for Mac) open observation notes captured.
- [x] No P0 blockers identified in Web or Mac observations.

### Performance

- [x] Benchmark scenario `NativeSmartArt_Process100Nodes` exists.
- [x] Benchmark scenario `NativeSmartArt_Hierarchy50Nodes` exists.
- [x] Phase 4 performance baseline file confirmed (`Artifacts/Benchmarks/Baseline/phase-4-baseline.json`).
- [x] Regression gate run confirms no scenario exceeds 10% regression.

### Pending

- [x] WS5 baseline implementation is complete.

## WS6 - Tests, Snapshots, Docs, and Release Gate

### Tests and snapshots

- [x] Full test suite is green (all tests including new native tests).
- [x] Golden snapshots stable for all native layout families.
- [x] Tests cover edge cases: single node, maximum node count, missing labels.

### Documentation

- [x] Example deck includes at least one native SmartArt slide per layout family.
- [x] Cookbook covers native API for all five layout families.
- [x] Migration notes document differences between shape-based and native paths.
- [x] Interop manual checklist updated for native SmartArt scenarios.
- [x] Interop notes updated for Desktop/Web/Mac native SmartArt observations.
- [x] Release checklist for Phase 4 completed and confirmed.

### Pending

- [x] WS6 baseline implementation is complete.

## Release Gate

- [x] Full test suite is green.
- [x] Example deck validates with 0 OpenXmlValidator errors.
- [x] Native SmartArt deck Desktop roundtrip: PASS.
- [x] Web and Mac interop notes have no P0 blockers.
- [x] Performance regression for native path is within 10% of baseline.
- [x] Shape-based SmartArt regression is within 10% of Phase 3 baseline (non-regression of existing path).
- [x] Cookbook, migration notes, and release checklist are accurate and complete.

## Conclusion

- [x] Phase 4 release gate is met.
- [x] Target outcome: ship native SmartArt authoring for all five priority layout families,
      coexisting with shape-based path, with stable Desktop roundtrip and full quality gates.

## Related Documents

- [plan-phase-4-smartart-native.md](plan-phase-4-smartart-native.md)
- [detail-design-phase-4-smartart-native.md](detail-design-phase-4-smartart-native.md)
- [cookbook-phase-4-smartart-native.md](cookbook-phase-4-smartart-native.md)
- [migration-notes-phase-4-smartart-native.md](migration-notes-phase-4-smartart-native.md)
- [release-checklist-phase-4-smartart-native.md](release-checklist-phase-4-smartart-native.md)
- [interop-manual-checklist-phase-4-smartart-native.md](interop-manual-checklist-phase-4-smartart-native.md)
- [interop-notes-phase-4-smartart-native.md](interop-notes-phase-4-smartart-native.md)
- [native-smartart-builder-design.md](native-smartart-builder-design.md)
- [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md)
- [phase3-to-phase4-handoff.md](phase3-to-phase4-handoff.md)
