# SIUTeam.PPT Migration Notes - Phase 1

## Scope

Phase 1 marks the point where SIUTeam.PPT reaches the v1 production-ready baseline for PPTX creation and editing on Open XML.

## Key capabilities delivered in v1

- Expanded Picture API: crop, rotate, flip, transparency, accessibility metadata, and multiple input modes.
- Open/edit existing PPTX support.
- Unified chart API with clearer chart-family semantics.
- Shape, line, connector, action button, and equation shape coverage.
- Advanced animation support.
- Rich text and table formatting, including merge/split.
- Theme, layout, master, and template import support.
- Package validity and golden snapshot regression testing.

## Notes for upgrading to Phase 1 baseline

1. If you previously generated only basic slides, you can move to the newer fluent APIs without changing your overall model.
2. Prefer the rich text model (`PptxParagraph`, `PptxTextRun`) for complex text formatting.
3. Prefer dedicated line/connector APIs instead of forcing all cases through `AddShape(...)`.
4. For existing files, use `Open(...)` and save through the same pipeline to preserve part-graph integrity.

## Compatibility and known limits

- Validator/package validity coverage is strong for core v1 scenarios.
- Real interop across Desktop/Web/Mac is at matrix baseline level, with enterprise-grade gates handled in Phase 2.
- Some enterprise capabilities such as full template engine support, chart native fidelity hardening, and perf gates are Phase 2 items.

## Migration recommendations for consumers

1. Update deck-generation code to use strongly typed chart/text/table APIs.
2. Add consumer-side regression tests for mission-critical decks.
3. If you depend heavily on templates or modern Office chart families at scale, review the Phase 2 documentation as well.