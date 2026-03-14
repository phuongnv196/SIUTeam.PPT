# WS5 Native SmartArt Viability Memo (Phase 3)

## Decision

Decision: move native SmartArt authoring from Phase 3 release scope to Phase 4.

Phase 3 ships shape-based SmartArt as the production path.

## Why

1. Track A (shape-based SmartArt) is complete, validated, and benchmarked for the approved priority layout families.
2. Native SmartArt part graphs are reverse-engineered, but authoring from scratch still requires a dedicated builder for part orchestration and relationship consistency.
3. Manual PowerPoint Desktop roundtrip evidence for newly authored native SmartArt is not yet complete in this phase.
4. Shipping native SmartArt now would increase release risk and blur scope for Phase 3 readiness.

## Evidence Used

1. Reverse-engineered donor files include list/process and hierarchy native layouts:
- `Bug571679_Brownbag.pptx` (`list1`, `vList5`)
- `SmartArt_OrgChart1.pptx` (`orgChart1#3`)

2. Documented relationship contracts:
- `diagramData`
- `diagramLayout`
- `diagramQuickStyle`
- `diagramColors`
- `diagramDrawing` (including Office 2007 extension variant)

3. Phase 3 quality gates already closed on shape-based delivery:
- test coverage, snapshots, examples, benchmark scenarios, and documentation artifacts.

## Scope Clarification

1. Phase 3 includes:
- create/convert SmartArt using deterministic shape-based rendering.

2. Phase 3 does not include:
- native diagram-part authoring API as production feature.

3. Phase 4 candidate scope:
- implement dedicated native SmartArt authoring pipeline.
- add desktop roundtrip automation evidence and manual interop sign-off.

## Risk Register Update

1. High risk: invalid native relationship wiring can silently degrade in PowerPoint.
2. High risk: native layout/style/color linkage is brittle without canonical part-graph builder utilities.
3. Medium risk: interop variance across Desktop/Web/Mac for native diagrams needs separate verification budget.

## Exit Criteria to Re-open Native Scope

Native SmartArt can move back into release scope when all conditions pass:

1. Authoring prototype creates valid native list/process and hierarchy diagrams from library code.
2. PowerPoint Desktop open/save roundtrip is stable for generated native samples.
3. Interop checklist entries for Web/Mac are completed with acceptable behavior.
4. Maintenance complexity is accepted with clear API ownership.

## Status

1. Viability gate is finalized for Phase 3.
2. Decision is unambiguous: defer native authoring to Phase 4.
