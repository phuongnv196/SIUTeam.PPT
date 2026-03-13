# Checklist Phase 3 - SmartArt va Convert to SmartArt

## Tong quan

- [ ] Da chot ro production path: shape-based SmartArt la deliverable chinh.
- [ ] Da chot viability gate cho native SmartArt R&D.
- [ ] Da chot layout scope uu tien: List/Process, Hierarchy/Org chart, Cycle, Relationship/Matrix/Pyramid.

## WS1 - Domain Model va API Surface

### Da lam

- [ ] Da co `PptxSmartArtLayoutType`.
- [ ] Da co `PptxSmartArtDefinition`, `PptxSmartArtNode`, `PptxSmartArtEdge`.
- [ ] Da co `PptxSmartArtOptions`.
- [ ] Da co API `AddSmartArt(...)`.
- [ ] Da co API `ConvertShapesToSmartArt(...)`.
- [ ] Da co explicit mode + auto-detect mode.

### Chua lam

- [ ] Chua co baseline implementation WS1.

## WS2 - Shape-based Layout Engine

### Da lam

- [ ] Da co layout engine cho List/Process.
- [ ] Da co layout engine cho Hierarchy/Org chart.
- [ ] Da co layout engine cho Cycle.
- [ ] Da co layout engine cho Relationship/Matrix/Pyramid baseline.
- [ ] Da co connector routing/spacing rules on dinh.
- [ ] Da co style presets cho node/connectors.

### Chua lam

- [ ] Chua co baseline implementation WS2.

## WS3 - Convert Existing Shapes to SmartArt

### Da lam

- [ ] Da detect linear flow tu existing shapes.
- [ ] Da detect hierarchy tu parent-child topology.
- [ ] Da detect cycle/matrix o muc baseline.
- [ ] Da co fallback ro rang cho pattern mo ho.
- [ ] Da co warning/error codes cho convert khong thanh cong.

### Chua lam

- [ ] Chua co baseline implementation WS3.

## WS4 - Data Binding va Template Integration

### Da lam

- [ ] Da co helper tao process/list tu collection.
- [ ] Da co helper tao org chart tu tree/parent-child source.
- [ ] Da co examples tao SmartArt tu data.
- [ ] Da co danh gia reuse cua template binder cho SmartArt workflows.

### Chua lam

- [ ] Chua co baseline implementation WS4.

## WS5 - Native SmartArt R&D

### Da lam

- [ ] Da reverse-engineer file PowerPoint SmartArt mau.
- [ ] Da document part graph, URN, rels, layout/style/color references.
- [ ] Da co prototype native diagram parts cho it nhat 1 layout list/process.
- [ ] Da co prototype native diagram parts cho it nhat 1 layout hierarchy.
- [ ] Da co roundtrip verification tren PowerPoint Desktop.
- [ ] Da co viability memo: ship trong phase 3 hoac day sang phase 4.

### Chua lam

- [ ] Chua co baseline implementation WS5.

## WS6 - Testing, Perf, Interop, Docs

### Da lam

- [ ] Da co tests cho tung layout family.
- [ ] Da co tests cho convert scenarios.
- [ ] Da co snapshot/golden files cho SmartArt output.
- [ ] Da co benchmark cho 50-node hierarchy va 100-node process.
- [ ] Da co interop artifacts/manual checklist cho SmartArt.
- [ ] Da co cookbook/migration notes/release checklist cho phase 3.

### Chua lam

- [ ] Chua co baseline implementation WS6.

## Release Gate

- [ ] Full test suite xanh.
- [ ] Example deck validate 0 loi.
- [ ] SmartArt sample deck review OK tren PowerPoint Desktop.
- [ ] Interop notes cho Web/Mac da duoc cap nhat.
- [ ] Perf regression nam trong budget.
- [ ] Native SmartArt co decision ro rang, khong mo ho scope.

## Ket luan

- [ ] Chua dat phase 3 release gate.
- [ ] Muc tieu la ship duoc SmartArt shape-based co create + convert, dong thoi co decision kha thi cho native SmartArt.