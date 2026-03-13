# SIUTeam.PPT Phase 1 Plan

## Goal

Build a library for creating, editing, and exporting PPTX files on top of DocumentFormat.OpenXml, with broad feature coverage and stable output that opens correctly in PowerPoint.

## Phase 1 Scope

Phase 1 brings SIUTeam.PPT to a v1 production-ready baseline, focused on 8 core capability areas:

1. Complete Picture API.
2. Open and edit existing PPTX files.
3. PowerPoint-semantic charts.
4. Broader shape support.
5. Advanced animation.
6. Text and table features.
7. Theme, layout, and master support.
8. Test quality and package stability.

## Priority 1: Complete Picture API

- [x] Completed crop, rotate, flip, and transparency.
- [x] Completed alt text and accessibility metadata.
- [x] Completed shadow, reflection, brightness, contrast, and grayscale.
- [x] Re-evaluated rendering support for svg, heic, heif, avif, and webp in PowerPoint.
- [x] Added regression demo/tests for image path, base64, byte[], and stream.

Acceptance criteria:

- Image insertion from multiple input paths and payloads without package corruption.
- Generated images open reliably in PowerPoint.
- Tests and samples cover crop/rotate/flip/effects/accessibility.

## Priority 2: Open and Edit Existing PPTX

- [x] Added `PptxDocument.Open(...)`.
- [x] Added APIs to enumerate slides.
- [x] Added APIs to delete, reorder, and duplicate slides.
- [x] Added APIs to find and edit existing shapes, text boxes, pictures, and charts.
- [x] Added support for saving after edits.

Acceptance criteria:

- Existing PPTX files can be opened and meaningfully edited.
- Save operations preserve a valid package relationship graph.
- Regression tests cover open/edit/save workflows.

## Priority 3: PowerPoint-Semantic Charts

- [x] Replaced temporary chart aliases with real implementations.
- [x] Implemented Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, and Funnel.
- [x] Implemented stock chart semantics (high-low-open-close).
- [x] Added data labels, legend, axis options, markers, and secondary axis.
- [x] Added tests that verify each chart family opens in PowerPoint.

Acceptance criteria:

- Chart APIs can generate important chart families.
- Output passes validation and avoids unexpected downgrade behavior.
- Tests and samples cover key chart semantics.

## Priority 4: Broader Shape Support

- [x] Added Action Buttons.
- [x] Added Equation Shapes.
- [x] Added missing connector and arrow variants.
- [x] Split line/connector APIs from `AddShape(...)`.
- [x] Added line ending, dash, join, and arrow head customization.

Acceptance criteria:

- Shape APIs are broad enough for report and basic flow-diagram use cases.
- Line/connector APIs are explicit and semantically clear.
- Tests validate connector and line styling semantics.

## Priority 5: Advanced Animation

- [x] Added repeat, rewind, and auto-reverse.
- [x] Added by-word, by-letter, smooth start, and smooth end.
- [x] Added remove/update/reorder animation APIs.
- [x] Added richer trigger types.
- [x] Added regression validation for timing XML.

Acceptance criteria:

- Animation APIs are sufficient for common real-world scenarios.
- Timing XML remains valid and stable.
- Tests cover add/update/remove/reorder.

## Priority 6: Text and Table

- [x] Added rich text runs with bold, italic, underline, and font family.
- [x] Added paragraph formatting, bullets, numbering, alignment, and spacing.
- [x] Added table style, merge/split, border/fill, and rich text per cell.
- [x] Added text autofit, vertical text, and margins.

Acceptance criteria:

- TextBox and table formatting is sufficient for practical deck authoring.
- XML/validator tests cover rich text and table semantics.

## Priority 7: Theme, Layout, Master

- [x] Added custom theme APIs.
- [x] Added slide layout and placeholder APIs.
- [x] Added template import from existing PPTX files.
- [x] Added advanced image/gradient background support.

Acceptance criteria:

- Branding, placeholders, and templates can be reused effectively.
- Theme/layout operations preserve package validity.

## Priority 8: Test and Stability

- [x] Added automated package-validity test project.
- [x] Added golden-file tests for slide, chart, image, and animation.
- [x] Added OpenXmlValidator-based regression checks.
- [x] Reduced duplicate code in examples and improved sample structure.

Acceptance criteria:

- Test suite is release-ready.
- Example deck validates with zero errors.
- XML package regressions are caught early.

## Suggested Execution Order

Current status: roadmap 1 -> 8 completed.

1. [x] Complete picture options.
2. [x] Open/edit existing PPTX.
3. [x] Replace chart aliases with true implementations.
4. [x] Expand shape families.
5. [x] Add advanced animation.
6. [x] Improve text/table formatting.
7. [x] Add theme/layout/master support.
8. [x] Complete test suite.

## Conclusion

Phase 1 reached the v1 production-ready baseline for core capabilities. Enterprise-grade backlog items were moved to Phase 2.