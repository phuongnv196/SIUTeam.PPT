# SIUTeam.PPT Phase 3 Plan - SmartArt va Convert to SmartArt

## 1) Muc tieu Phase 3

Muc tieu cua phase 3 la dua SIUTeam.PPT tien toi nhom tinh nang diagram/SmartArt voi 2 huong song song:

- Ship duoc SmartArt theo huong shape-based de nguoi dung tao va convert layout nhanh, on dinh, de test, de bind data.
- Nghien cuu kha thi native SmartArt bang Open XML diagram parts de xac dinh co nen native hoa trong late phase 3 hay day sang phase 4.

Phase 3 tap trung vao gia tri su dung thuc te truoc, nhung khong khoa chat huong native neu nghien cuu cho thay kha thi.

## 2) Dinh nghia thanh cong

San pham dat muc tieu phase 3 khi dong thoi dat cac dieu kien sau:

1. Co API tao SmartArt-like layout cho nhom uu tien: List/Process, Hierarchy/Org chart, Cycle, Relationship/Matrix/Pyramid.
2. Co API convert tu shape/connectors hien co sang graph/layout tuong ung voi do chinh xac du doan duoc va co fallback ro rang.
3. Output shape-based pass OpenXmlValidator 100% tren test scenarios chinh.
4. Example deck co minh hoa cho tung nhom layout uu tien va convert workflow.
5. Full test suite xanh va co golden snapshots on dinh cho layout generation.
6. Co benchmark cho diagram lon va khong gay regression vuot nguong da chot.
7. Co viability report cho native SmartArt, ke ca khi ket luan la chua nen ship trong phase 3.

## 3) Scope va Non-goals

### In scope

- Shape-based SmartArt builder dua tren shape + connector + text primitives hien co.
- Convert existing shapes to SmartArt layout cho cac pattern suy luan duoc.
- Graph model chung cho list/process/hierarchy/cycle/relationship/matrix/pyramid.
- Data-driven SmartArt generation tu array/tree inputs.
- Example, tests, validator gates, perf gates, interop review cho output shape-based.
- R&D native SmartArt bang diagram parts cua Open XML SDK.

### Non-goals trong phase 3

- Cam ket full native parity voi PowerPoint SmartArt ngay trong dot dau.
- Ho tro moi layout SmartArt ma PowerPoint co san.
- Reverse-engineer toan bo logic proprietary auto-layout cua PowerPoint.
- GUI editor hoac visual designer cho SmartArt.

## 4) Baseline Assessment truoc khi vao Phase 3

1. Nen tang shape/text/line
- Trang thai: Manh.
- Co: shape catalog rong, connector types, rich text runs, them visual effects, theme/background.
- Gia tri cho phase 3: du de xay shape-based SmartArt engine.

2. Nen tang template/data binding
- Trang thai: Tot.
- Co: `BindTemplate`, repeat slide, shape expansion, table-row expansion.
- Gia tri cho phase 3: co the tai su dung cho SmartArt generation tu data.

3. Nen tang validation/test
- Trang thai: Tot.
- Co: OpenXmlValidator, golden snapshots, perf baseline, interop artifacts.
- Gia tri cho phase 3: du de dat release gate chat hon cho SmartArt.

4. Native SmartArt support
- Trang thai: Chua co.
- Co: Open XML SDK co generated types va packaging parts cho diagram namespace.
- Thieu: builder, relation orchestration, semantic validator, layout engine, roundtrip certainty.

## 5) Kien truc de xuat

### Track A - Shape-based SmartArt (production path)

Xay dung graph model noi bo va renderer sinh ra shape/connector/text tren slide.

Thanh phan chinh:

- `PptxSmartArtLayoutType` enum.
- `PptxSmartArtNode` va `PptxSmartArtEdge` model.
- `PptxSmartArtDefinition` lam normalized graph input.
- `PptxSmartArtOptions` cho style, spacing, theme mapping, animation, conversion behavior.
- `PptxSmartArtRenderer` de layout va render.
- `PptxSmartArtConverter` de suy luan graph tu existing shapes/connectors.

### Track B - Native SmartArt R&D

Dung `DiagramDataPart`, `DiagramLayoutDefinitionPart`, `DiagramColorsPart`, `DiagramStylePart`, `DiagramPersistLayoutPart` de prototype native SmartArt package.

Muc tieu cua track nay la tra loi 3 cau hoi:

1. Co the author diagram part graph on dinh khong?
2. PowerPoint Desktop co open/save roundtrip ma khong degrade khong?
3. Muc do phuc tap co hop ly de ship trong phase 3 khong?

## 6) Workstreams chi tiet

## WS1 - SmartArt Domain Model va API Surface

### Deliverables

- Model graph chung cho SmartArt.
- API slide-level/document-level de tao SmartArt va convert tu shapes.

### Tasks

1. Dinh nghia `PptxSmartArtLayoutType`, `PptxSmartArtDefinition`, `PptxSmartArtNode`, `PptxSmartArtEdge`.
2. Dinh nghia `PptxSmartArtOptions` cho style, spacing, text fitting, connector mode, animation defaults.
3. Them API de tao SmartArt tu graph va tu data tree/list.
4. Them API convert tu existing shapes theo explicit target layout va auto-detect mode.

### Acceptance criteria

- API fluently consistent voi phong cach hien co.
- Co mo hinh du de bieu dien cac layout uu tien.
- Co duong API ro rang cho create moi va convert.

## WS2 - Shape-based Layout Engine

### Deliverables

- Layout engine cho List/Process, Hierarchy/Org chart, Cycle, Relationship/Matrix/Pyramid.
- Connector routing va spacing rules co the du doan duoc.

### Tasks

1. Implement layout algorithm cho List/Process.
2. Implement layout algorithm cho Hierarchy/Org chart.
3. Implement layout algorithm cho Cycle.
4. Implement layout algorithm cho Relationship/Matrix/Pyramid baseline.
5. Tao rules cho node sizing, spacing, connector anchor, overflow handling.

### Acceptance criteria

- Output shape-based mo on dinh tren PowerPoint.
- Layout khong chong cheo nghiem trong o scenario baseline.
- Pass validator va snapshot tests.

## WS3 - Convert Existing Shapes to SmartArt

### Deliverables

- Heuristic engine suy luan graph tu existing shapes/connectors.
- Fallback va warning model ro rang cho pattern mo ho.

### Tasks

1. Detect linear flow tu chuoi shape ngang/doc.
2. Detect hierarchy tu topology parent-child.
3. Detect cycle va matrix/relationship o muc baseline.
4. Them explicit override khi auto-detect khong chac chan.
5. Them error/warning codes cho convert khong thanh cong.

### Acceptance criteria

- Convert dung cho nhom scenario mau da chot.
- Auto-detect khong doan bua; pattern mo ho phai fallback ro rang.
- Co test cho success, partial success, unsupported patterns.

## WS4 - Data Binding va Template Integration

### Deliverables

- SmartArt generation tu array/tree model.
- Tich hop voi template/data binding khi phu hop.

### Tasks

1. Them helper tao process/list tu collection.
2. Them helper tao org chart tu tree/parent-child source.
3. Danh gia muc tai su dung cua `PptxTemplateBinder` cho SmartArt workflows.
4. Them examples cho create from data va convert from template shapes.

### Acceptance criteria

- Co use case tao org chart/process trong <= 20 dong code.
- Co test cho tree depth, item empty, missing label, long text.

## WS5 - Native SmartArt R&D

### Deliverables

- Prototype native SmartArt package cho it nhat 1 layout list/process va 1 layout hierarchy.
- Bao cao viability va risk register.

### Tasks

1. Reverse-engineer 2-3 file PowerPoint SmartArt that su.
2. Document part graph, relationship types, IDs, URNs, layout/style/color references.
3. Tao prototype authoring bang diagram parts.
4. Kiem tra open/save roundtrip tren PowerPoint Desktop.
5. Danh gia kha nang interop Web/Mac va validator gap.

### Acceptance criteria

- Co proof-of-concept native mo duoc trong PowerPoint Desktop.
- Co decision memo: keep in Phase 3 hoac move to Phase 4.

## WS6 - Testing, Perf, Interop, Docs

### Deliverables

- Test suite, golden snapshots, perf baseline, interop notes, cookbook, migration notes, release checklist.

### Tasks

1. Them tests cho tung layout va tung conversion path.
2. Them snapshots cho XML generation shape-based.
3. Them benchmark cho 50-node hierarchy, 100-node process, matrix/cycle scenarios.
4. Them interop artifact va manual review checklist.
5. Cap nhat docs/cookbook/release checklist cho SmartArt.

### Acceptance criteria

- Full test suite xanh.
- Example output validate 0 loi.
- Perf khong regress vuot budget.
- Docs cover create + convert + limitations.

## 7) Ke hoach trien khai theo sprint (de xuat 10-12 tuan)

## Sprint 1-2 (Model + API Foundation)

- Chot graph model, layout enum, options, API surface.
- Chot acceptance matrix cho cac layout uu tien.

Exit criteria:

- Design duoc approve.
- Skeleton API compile va co placeholder tests.

## Sprint 3-5 (Process + Hierarchy)

- Implement List/Process.
- Implement Hierarchy/Org chart.
- Add example slides va baseline tests.

Exit criteria:

- 2 layout uu tien generate on dinh.
- Validator pass, snapshots on dinh.

## Sprint 6-7 (Cycle + Matrix/Relationship + Convert)

- Implement Cycle va Matrix/Relationship/Pyramid baseline.
- Implement convert heuristics va explicit override mode.

Exit criteria:

- Convert path chay duoc tren sample scenarios.
- Layout families baseline da co example/test.

## Sprint 8-9 (Data + Perf + Interop)

- Add tree/list helpers.
- Add benchmarks, perf gates, interop artifacts.
- Fix stability issues.

Exit criteria:

- Benchmarks on dinh.
- Interop review co artifact va known limitations.

## Sprint 10-12 (Native R&D + Release Hardening)

- Native SmartArt prototype.
- Viability decision.
- Final docs/cookbook/checklist.

Exit criteria:

- Shape-based release gate xanh.
- Native SmartArt co decision ro rang.

## 8) Risks va quyet dinh can theo doi

1. Risk lon nhat la native SmartArt co part graph phuc tap va PowerPoint co the degrade im lang neu XML sai.
2. Shape-based output de ship hon, nhung khong phai native SmartArt that su trong UI PowerPoint.
3. Convert existing shapes to SmartArt se can heuristic co gioi han; khong nen hua convert moi arrangement.
4. Layout engine la noi ton effort nhat; can uu tien deterministic layout thay vi co gang bat chuoc 100% PowerPoint proprietary behavior.
5. Native SmartArt chi nen ship neu pass viability gate, khong duoc block release gia tri chinh cua phase 3.

## 9) File lien quan de thuc thi

- `SIUTeam.PPT/PptxSlide.cs`
- `SIUTeam.PPT/PptxShapes.cs`
- `SIUTeam.PPT/PptxLines.cs`
- `SIUTeam.PPT/PptxTextTables.cs`
- `SIUTeam.PPT/PptxTemplateBinder.cs`
- `SIUTeam.PPT.Example/DemoDeckBuilder.cs`
- `SIUTeam.PPT.Tests/ShapeApiTests.cs`
- `SIUTeam.PPT.Tests/GoldenFileTests.cs`
- `SIUTeam.PPT.Tests/PackageValidityTests.cs`
- `Open-XML-SDK-main/generated/.../schemas_openxmlformats_org_drawingml_2006_diagram.g.cs`
- `Open-XML-SDK-main/generated/.../Part_DiagramDataPart.g.cs`
- `Open-XML-SDK-main/test/DocumentFormat.OpenXml.Tests/GeneratedClass001.cs`