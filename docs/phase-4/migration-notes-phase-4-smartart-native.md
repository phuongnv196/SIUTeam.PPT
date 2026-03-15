# Migration Notes - Phase 4 Native SmartArt

## Summary

Phase 4 introduces native SmartArt authoring (`AddNativeSmartArt*` APIs). This is an **additive change** —
shape-based SmartArt APIs from Phase 3 are unchanged. No existing code needs to be modified.

This document explains the differences between the two paths and provides migration guidance for
callers who want to upgrade to native SmartArt output.

---

## What Changed in Phase 4

### New APIs added

| New API | Notes |
|---|---|
| `slide.AddNativeSmartArt(labels, layout, options)` | Native equivalent of `AddSmartArt(labels, ...)` |
| `slide.AddNativeSmartArt(definition, options)` | Native equivalent of `AddSmartArt(definition, ...)` |
| `slide.AddNativeSmartArtFromCollection<T>(...)` | Native equivalent of `AddSmartArtFromCollection<T>(...)` |
| `slide.AddNativeOrgChartSmartArtFromParentChild<T>(...)` | Native equivalent of `AddOrgChartSmartArtFromParentChild<T>(...)` |
| `slide.AddNativeOrgChartSmartArtFromTree<T>(...)` | Native equivalent of `AddOrgChartSmartArtFromTree<T>(...)` |

### New types added

| New type | Notes |
|---|---|
| `PptxNativeSmartArtOptions` | Native options type with `Bounds`, `StylePreset`, and optional layout/colors/quick-style URN overrides |

### Unchanged APIs (no breaking changes)

All Phase 3 public APIs remain unchanged:

- `AddSmartArt(...)` — still produces shape-based output
- `ConvertShapesToSmartArt(...)` — shape conversion not affected
- `AddSmartArtFromCollection<T>(...)` — shape-based data helper not affected
- `AddOrgChartSmartArtFromParentChild<T>(...)` — shape-based hierarchy not affected
- `AddOrgChartSmartArtFromTree<T>(...)` — shape-based tree not affected
- `PptxSmartArtOptions` — unchanged, reused by native APIs
- `PptxSmartArtLayoutType` — unchanged enum, reused for both paths
- `PptxSmartArtStylePreset` — unchanged enum, reused for both paths

---

## Behavioral Differences: Shape-based vs. Native

| Behavior | Shape-based (Phase 3) | Native (Phase 4) |
|---|---|---|
| Output element type | `<p:sp>` shape groups + connectors | `<p:graphicFrame>` with diagram parts |
| PowerPoint editing | Shapes can be individually moved/resized | PowerPoint SmartArt editor available |
| Re-layout in PowerPoint | Manual only (move shapes) | Automatic (PowerPoint SmartArt engine) |
| Text editing in PowerPoint | Direct shape text editing | SmartArt text pane |
| Connector routing | Determined by SIUTeam.PPT layout engine | Determined by PowerPoint layout engine on open |
| Initial geometry | Set precisely by `Bounds` option | Set by `Bounds` option; PowerPoint may adjust on open |
| OpenXmlValidator | Zero errors | Zero errors |
| Desktop roundtrip | Stable, exact geometry preserved | Geometry may be re-laid out by PowerPoint on first open |
| Web / Mac compatibility | Shapes are universally supported | Diagram parts require SmartArt engine support |
| Performance | Slower (shape group XML construction) | Faster (smaller XML footprint) |
| Convert shapes → SmartArt | Supported (`ConvertShapesToSmartArt`) | Not applicable (native output only) |

---

## Upgrade Guide

### Replace AddSmartArt with AddNativeSmartArt

**Before (Phase 3 shape-based):**

```csharp
slide.AddSmartArt(
    new[] { "Step A", "Step B", "Step C" },
    PptxSmartArtLayoutType.Process,
    new PptxSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 120, 960, 180),
        StylePreset = PptxSmartArtStylePreset.Professional,
    });
```

**After (Phase 4 native):**

```csharp
slide.AddNativeSmartArt(
    new[] { "Step A", "Step B", "Step C" },
    PptxSmartArtLayoutType.Process,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 120, 960, 180),
        StylePreset = PptxSmartArtStylePreset.Professional,
    });
```

The only changes are:
1. Method name: `AddSmartArt` → `AddNativeSmartArt`
2. Options type: `PptxSmartArtOptions` → `PptxNativeSmartArtOptions`

### Replace AddSmartArtFromCollection with AddNativeSmartArtFromCollection

```csharp
// Phase 3
slide.AddSmartArtFromCollection(items, x => x.Name, PptxSmartArtLayoutType.Process, options);

// Phase 4
slide.AddNativeSmartArtFromCollection(items, x => x.Name, PptxSmartArtLayoutType.Process, options);
```

### Replace org chart helpers

```csharp
// Phase 3
slide.AddOrgChartSmartArtFromParentChild(people, x => x.Id, x => x.ParentId, x => x.Name, options);

// Phase 4
slide.AddNativeOrgChartSmartArtFromParentChild(people, x => x.Id, x => x.ParentId, x => x.Name, options);
```

---

## When to Use Shape-based vs. Native

### Use shape-based (`AddSmartArt`) when:

- You need exact, pixel-precise geometry that must not change after file generation.
- Your audience may use non-SmartArt-capable viewers (legacy parsers, non-standard renderers).
- You are using `ConvertShapesToSmartArt` (no native equivalent in Phase 4).
- You need tight control over individual connector styles or shape fills beyond SmartArt presets.

### Use native (`AddNativeSmartArt`) when:

- You want PowerPoint to be able to re-layout and edit the diagram after generation.
- You want fillers to use the SmartArt text pane and re-ordering tools in PowerPoint.
- You are generating diagrams that end users will continue to edit in PowerPoint.
- You want the smallest possible XML footprint for diagrams.

---

## Known Limitations in Phase 4

1. **No native shape-to-SmartArt conversion.** `ConvertShapesToSmartArt` remains shape-based only.
   Native conversion is a Phase 5+ consideration.

2. **Geometry may shift on first open.** DiagramPersistLayoutPart is initially empty.
   PowerPoint auto-layouts on first open. Subsequent saves preserve the auto-laid-out geometry.

3. **Default layout mapping is limited to priority families.** Advanced callers can still override the
    layout/colors/style URNs explicitly through `PptxNativeSmartArtOptions`.

4. **No node-level animation override for native diagrams.** Animation control for native SmartArt
   is deferred to Phase 5+.

5. **Web/Mac rendering may differ.** Diagram layout rendering is controlled by the SmartArt engine
   in each platform's PowerPoint version. Visual differences are expected and documented in interop notes.
   No P0 blockers are expected, but visual parity with Desktop is not guaranteed.
