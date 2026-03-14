# Interop Notes Phase 3 SmartArt

## Scope

This note tracks manual interop observations for SmartArt shape-based output in Phase 3.

## Test Inputs

- Example deck generated via:
  - `dotnet run --project .\\SIUTeam.PPT.Example\\SIUTeam.PPT.Example.csproj`
- SmartArt scenarios covered:
  - Process/List
  - Hierarchy/Org chart
  - Cycle
  - Matrix/Relationship
  - Pyramid
  - WS3 conversion output
  - WS4 data-binding helpers

## Environment Summary

### Desktop Windows (PowerPoint)

- Status: PASS (automated desktop roundtrip)
- Notes:
  - Verified with PowerPoint COM automation on 2026-03-14.
  - Opened `SIUTeam.PPT.Example\\bin\\Debug\\net8.0\\demo-output.pptx` successfully.
  - Saved roundtrip output to `SIUTeam.PPT.Example\\bin\\Debug\\net8.0\\demo-output-desktop-roundtrip.pptx`.
  - Slide count observed in PowerPoint object model: 17.
  - No COM exception observed during open/save/close flow.

### PowerPoint Web

- Status: Pending manual review
- Notes:

### MacOS (PowerPoint)

- Status: Pending manual review
- Notes:

## Known Constraints

- Current Phase 3 delivery uses shape-based SmartArt rendering, not native diagram parts.
- Visual differences between environments may occur for connector arrowheads and text autofit.

## Action Items

1. Complete manual checklist in `interop-manual-checklist-phase-3-smartart.md`.
2. Capture environment-specific screenshots and attach to release evidence.
3. Update release gate items once all three environments are reviewed.
