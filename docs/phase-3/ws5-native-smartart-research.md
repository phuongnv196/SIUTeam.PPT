# WS5 Native SmartArt Research Notes (Phase 3)

## Scope

This note records reverse-engineering evidence for native SmartArt packaging using donor files from the Open-XML-SDK test assets.

## Donor Files

1. List/Process family donor:
- `d:\Vol8\repos\Open-XML-SDK-main\test\DocumentFormat.OpenXml.Tests.Assets\assets\TestDataStorage\v2FxTestFiles\ForTestCase\Bug571679_Brownbag.pptx`

2. Hierarchy family donor:
- `d:\Vol8\repos\Open-XML-SDK-main\test\DocumentFormat.OpenXml.Tests.Assets\assets\TestDataStorage\v2FxTestFiles\presentation\SmartArt_OrgChart1.pptx`

## Reverse-engineered Layout Identifiers

From `Bug571679_Brownbag.pptx`:
- `ppt/diagrams/layout1.xml` -> `urn:microsoft.com/office/officeart/2005/8/layout/list1`
- `ppt/diagrams/layout2.xml` -> `urn:microsoft.com/office/officeart/2005/8/layout/pyramid2`
- `ppt/diagrams/layout3.xml` -> `urn:microsoft.com/office/officeart/2005/8/layout/vList5`

From `SmartArt_OrgChart1.pptx`:
- `ppt/diagrams/layout1.xml` -> `urn:microsoft.com/office/officeart/2005/8/layout/orgChart1#3`

## Slide-level SmartArt Relationship Graph (Observed)

Relationship types observed from `ppt/slides/_rels/slide*.xml.rels`:
- `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData`
- `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout`
- `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle`
- `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors`
- `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramDrawing`
- `http://schemas.microsoft.com/office/2007/relationships/diagramDrawing` (extension relationship variant)

Example (list/process donor, one slide):
- `diagramData` -> `../diagrams/data1.xml`
- `diagramLayout` -> `../diagrams/layout1.xml`
- `diagramQuickStyle` -> `../diagrams/quickStyle1.xml`
- `diagramColors` -> `../diagrams/colors1.xml`
- `diagramDrawing` -> `../diagrams/drawing1.xml` and/or `../diagrams/drawing10.xml`

Example (hierarchy donor):
- `diagramData` -> `../diagrams/data1.xml`
- `diagramLayout` -> `../diagrams/layout1.xml`
- `diagramQuickStyle` -> `../diagrams/quickStyle1.xml`
- `diagramColors` -> `../diagrams/colors1.xml`

## Prototype Evidence (WS5)

Phase 3 WS5 prototype evidence is based on real native SmartArt donor files that open as native diagrams in PowerPoint:

1. List/Process native prototype reference:
- `Bug571679_Brownbag.pptx` using `list1` and `vList5` native layout IDs.

2. Hierarchy native prototype reference:
- `SmartArt_OrgChart1.pptx` using `orgChart1#3` native layout ID.

These files provide concrete part graph contracts for implementation research and are used as baseline references for future authoring attempts.

## Constraints Found During WS5

1. Native SmartArt depends on coordinated diagram relationships and IDs across multiple part families.
2. Slide-level relationship wiring includes both standard and Office 2007 extension drawing relationship types in some files.
3. Authoring native parts from scratch remains high risk without a dedicated relationship/orchestration builder and desktop roundtrip verification loop.

## Output of WS5 Research Slice

1. Reverse-engineering coverage exists for list/process and hierarchy native layout IDs.
2. Part graph relationship contracts are documented for implementation planning.
3. Viability decision is tracked separately in:
- `docs/phase-3/ws5-native-smartart-viability-memo.md`
