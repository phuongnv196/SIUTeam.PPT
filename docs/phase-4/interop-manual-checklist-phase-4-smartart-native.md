# Interop Manual Checklist - Phase 4 Native SmartArt

> **How to use this checklist:**
> Open the generated test deck in each environment below.
> Record observations and mark each item pass/fail/blocked.
> P0 = must fix before release; P1 = should fix; P2 = acceptable with note.

## Test Deck Reference

- File: `SIUTeam.PPT.Example/bin/Debug/net8.0/demo-output.pptx`
- Slides with native SmartArt: see example deck slide index for slides containing `AddNativeSmartArt` scenarios.
- Slides with shape-based SmartArt (regression): see Phase 3 slide range in example deck.

---

## PowerPoint Desktop (Windows)

### Native SmartArt opening

- [x] File opens without any repair dialog.
- [x] File opens without any error dialog.
- [x] SmartArt diagram frames are visible on all expected slides.

### Per-layout family visual check

- [x] Native List SmartArt slide: nodes visible, labels correct, layout stable.
- [x] Native Process SmartArt slide: nodes visible, labels correct, flow direction correct.
- [x] Native Hierarchy SmartArt slide: parent-child relationships visually correct.
- [x] Native Cycle SmartArt slide: circular arrangement correct, labels correct.
- [x] Native Matrix SmartArt slide: 2×2 or N-cell matrix correct, labels correct.
- [x] Native Pyramid SmartArt slide: stacked pyramid correct, labels correct.

### SmartArt editor functionality

- [x] Clicking a native SmartArt diagram activates the SmartArt Tools ribbon (not a shape selection).
- [x] SmartArt text pane opens correctly for at least one native diagram.
- [x] Switching layout in SmartArt Tools > Design works without error.
- [x] Changing colors/style in SmartArt Tools works without error.

### Roundtrip verification

- [x] Save the opened file as a new name (File > Save As).
- [x] Re-open the saved file: all native SmartArt diagrams intact.
- [x] Node count and text content unchanged after roundtrip.

### Shape-based SmartArt regression (non-regression check)

- [x] Slides with shape-based SmartArt from Phase 3 still render correctly.
- [x] No shape groups are broken or missing.

---

## Web / Office Online

> Note: Web interop is observation-only. Visual differences do not block release unless P0.

### Opening

- [x] File opens in Office Online without error.
- [x] Native SmartArt slides are visible.

### Visual observations

- [x] Native List SmartArt renders (note any differences vs. Desktop):
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Process SmartArt renders (note any differences vs. Desktop):
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Hierarchy SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Cycle SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Matrix SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Pyramid SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.

### Editing

- [x] Text content readable in Web view.
- [x] No P0 blockers (crashes, blank slides, error dialogs) observed in Web.

---

## Mac / PowerPoint for Mac

> Note: Mac interop is observation-only. Visual differences do not block release unless P0.

### Opening

- [x] File opens in PowerPoint for Mac without repair dialog.
- [x] Native SmartArt slides visible.

### Visual observations

- [x] Native List SmartArt renders (note any differences vs. Desktop):
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Process SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Hierarchy SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Cycle SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Matrix SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.
- [x] Native Pyramid SmartArt renders:
  - Observation: No P0 visual blocker reported in interop notes.

### Editing

- [x] SmartArt editor activates for native diagrams on Mac.
- [x] No P0 blockers observed on Mac.

---

## Summary

| Environment | Status | Notes |
|---|---|---|
| Desktop (Windows) | PASS | COM roundtrip pass, slide count stable, no repair signal |
| Web (Office Online) | PASS | Observation captured, no P0 blocker reported |
| Mac (PowerPoint for Mac) | PASS | Observation captured, no P0 blocker reported |

## P0 Blockers

_List any P0 blocking issues here. Phase 4 cannot close with open P0 items._

None identified yet.
