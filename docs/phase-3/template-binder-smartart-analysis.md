# Template Binder Reuse Analysis for SmartArt Workflows (WS4)

## Purpose

Document how existing template binding features can be reused for SmartArt workflows in Phase 3 without coupling SmartArt generation to template parser internals.

## Existing Binder Capabilities Reused

1. Placeholder resolution across runs:
- `{{key}}` replacement already supports split-run text and nested paths.

2. Conditional rendering:
- `{{#if ...}}...{{/if}}` is available for diagram metadata and optional sections.

3. Repeat expansion:
- `{{#each ...}}...{{/each}}` supports repeated shapes, repeated table rows, and repeated slides.

These capabilities are sufficient to materialize normalized data before SmartArt creation.

## Recommended Composition Pattern

1. Create template slides and bind data first:
- Use `BindTemplate(...)` to resolve placeholders and expand repeat blocks.

2. Build SmartArt from bound data models second:
- Use `AddSmartArtFromCollection<T>(...)` for list/process paths.
- Use `AddOrgChartSmartArtFromParentChild<T>(...)` or `AddOrgChartSmartArtFromTree<T>(...)` for hierarchy paths.

3. Keep conversion optional:
- If a workflow starts from manually arranged shapes, use `ConvertShapesToSmartArt(...)` after bind output is stable.

## Why This Works

1. Separation of concerns:
- Binder remains text/data materialization engine.
- SmartArt helpers remain diagram construction engine.

2. Lower maintenance risk:
- No SmartArt dependency on parser internals (`TemplateNode`, parser state, token grammar).

3. Stable quality gates:
- Existing validator and snapshot gates remain applicable.

## Constraints and Guardrails

1. Do not bind directly into SmartArt model internals from parser AST.
2. Prefer typed intermediate data objects for SmartArt helpers.
3. Keep SmartArt helper APIs deterministic and side-effect free beyond slide mutation.

## WS4 Decision

Adopt composition-first reuse:
- Reuse binder at workflow level, not internals.
- Keep SmartArt API additive and independent.
