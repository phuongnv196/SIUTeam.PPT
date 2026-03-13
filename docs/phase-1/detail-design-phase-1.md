# SIUTeam.PPT Detail Design - Phase 1

## Design Objective

Phase 1 design targets a fluent, easy-to-use core library that generates valid PPTX packages while supporting operations on slides, shapes, pictures, charts, text, tables, animations, and theme/layout assets.

## Design Principles

1. Fluent API chaining on `PptxDocument` and `PptxSlide`.
2. Package validity and PowerPoint compatibility over convenience.
3. Preserve a straightforward wrapper style above Open XML SDK primitives.
4. Add regression tests for XML-sensitive workflows.

## High-Level Architecture

### Document Layer

- `PptxDocument` manages package lifecycle (create/open/save), slide ordering, layout/theme/master operations, and template import.

### Slide Layer

- `PptxSlide` is the main entry point for adding text boxes, shapes, lines, connectors, pictures, tables, charts, backgrounds, transitions, and animations.

### Model Layer

- Models such as `PptxRect`, `PptxColor`, `PptxParagraph`, `PptxTextRun`, `PptxTableOptions`, and `PptxChartOptions` provide strongly typed APIs over Open XML primitives.

### Rendering Layer

- Each API serializes directly to the Open XML DOM and persists updates into slide/package parts.

### Validation Layer

- The test suite uses `OpenXmlValidator`, golden snapshots, and package validity assertions to catch regressions early.

## Detailed Design by Capability Area

### 1. Picture Pipeline

- Supports path, base64, byte[], and stream inputs.
- Writes image data to image parts and creates valid slide relationships.
- Maps crop/rotate/flip/transparency/effects to DrawingML.
- Writes accessibility metadata into non-visual picture properties.

### 2. Open/Edit Existing Deck

- `Open(...)` loads existing packages and exposes slide/content editing APIs.
- Slide operations (delete/move/duplicate) must update relationships and ordering safely.
- Existing shapes, text boxes, pictures, and charts are discoverable and editable via wrapper APIs.

### 3. Chart Architecture

- Unified chart API via `AddChart(...)` with options for labels, legend, axis, marker, and secondary axis.
- Chart families are mapped to semantically correct XML rather than temporary aliases.
- Stock charts and modern Office chart families are implemented at the Phase 1 semantic baseline.

### 4. Shape and Connector

- Broad shape enum maps to `PresetGeometry` values.
- Line/connector APIs are separated for clearer intent and styling.
- Arrow head, dash, and join styles are encoded in outline semantics.

### 5. Animation

- Animation APIs support add, update, remove, and reorder.
- Timing model supports `OnClick`, `WithPrevious`, `AfterPrevious`, trigger shape, repeat, rewind, auto-reverse, and text animation.
- Timing XML has dedicated regression tests.

### 6. Text and Table

- Rich text modeled through `PptxParagraph` and `PptxTextRun`.
- Paragraph support includes alignment, bullets, numbering, and spacing.
- Table support includes style, border/fill, merge/split, and rich text per cell.

### 7. Theme, Layout, Master, Template

- Theme and layout APIs support reusable branded deck generation.
- Template import enables building new decks from existing PPTX files.
- Background supports solid, gradient, and image modes.

### 8. Test Strategy

- Golden snapshots for critical XML outputs.
- Package validity tests for major slide/content scenarios.
- Example project acts as integration sample and smoke-validation target.

## Known Phase 1 Limits

1. No full Desktop/Web/Mac interop certification yet.
2. No enterprise-grade native fidelity for all modern Office chart families.
3. No full template engine/data-binding baseline.
4. No mature performance gate and benchmark pipeline.

These areas were carried forward into Phase 2.