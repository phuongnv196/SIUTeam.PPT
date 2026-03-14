# Migration Notes Phase 3 SmartArt

## Scope

Phase 3 introduces shape-based SmartArt creation and shape-to-SmartArt conversion with data-binding helpers.

## New APIs

- `AddSmartArt(IEnumerable<string> items, PptxSmartArtOptions? options = null)`
- `AddSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions? options = null)`
- `ConvertShapesToSmartArt(PptxShapeToSmartArtOptions? options = null)`
- `AddSmartArtFromCollection<T>(...)`
- `AddOrgChartSmartArtFromParentChild<T>(...)`
- `AddOrgChartSmartArtFromTree<T>(...)`

## Behavioral Notes

1. SmartArt output is currently shape-based.
- Native SmartArt diagram-part generation is still tracked in WS5 research.

2. Conversion has explicit failure codes.
- `PptxSmartArtConvertCode.UnsupportedTopology`
- `PptxSmartArtConvertCode.AmbiguousLayout`
- `PptxSmartArtConvertCode.EmptySelection`

3. Style presets are additive.
- `PptxSmartArtStylePreset.None` preserves existing default behavior.
- `Professional`, `Natural`, and `Contrast` provide deterministic node/connector styling.

## Upgrade Guidance

1. No breaking change required for existing callers.
2. Prefer helper APIs for typed data input (collection/tree/parent-child).
3. Keep explicit `TargetLayout` in conversion when topology is known to avoid ambiguity.

## Validation Guidance

- Run full tests and example validator before release.
- Use SmartArt golden tests to detect XML drift.
- Refresh benchmark metrics using `scripts/run-benchmarks.ps1`.
