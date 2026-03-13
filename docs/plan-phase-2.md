# SIUTeam.PPT Phase 2 Plan (Vuot Chuan)

## 1) Muc tieu Phase 2

Muc tieu cua phase 2 la nang SIUTeam.PPT tu "v1 production-ready" len "enterprise-grade PowerPoint SDK" voi cac tru cot:

- Native fidelity cao hon voi cac chart Office moi.
- Interop on dinh tren 3 moi truong PowerPoint: Desktop Windows, PowerPoint Web, PowerPoint Mac.
- Reliability va security hardening cho input/output va edge cases.
- Template engine/data binding de tao deck theo data model lon.
- Performance + DevEx gates de ngan regression truoc release.

## Baseline Assessment (8 noi dung can dat chuan)

1. Core document lifecycle
- Trang thai: Dat chuan v1.
- Co: Create, Open, CreateFromTemplate, AddSlide, AddSlide theo layout, Delete/Move/Duplicate slide.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT/PptxDocument.cs.
- Nhan xet chuan: API du de build va chinh sua deck nhieu slide on dinh.

2. Noi dung slide co ban (text, table, image, shape, background, transition)
- Trang thai: Dat chuan v1 manh.
- Co: rich text, table merge/split, add/replace image nhieu input, gradient/image background, transition.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT/PptxSlide.cs.
- Nhan xet chuan: Du cho deck bao cao/sales/training tieu chuan.

3. Charts
- Trang thai: Dat ve do phu API, chua dat full-native fidelity.
- Co: enum va builder cho nhieu chart family, ke ca Map/Treemap/Sunburst/Histogram/BoxWhisker/Waterfall/Funnel/Stock.
- Gioi han: chart Office moi hien van fallback logic thay vi chartEx native.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT/PptxCharts.cs.
- Nhan xet chuan: Chay duoc, nhung chua phai muc tuong thich native cao nhat.

4. Animation
- Trang thai: Dat v1 nang cao.
- Co: add/update/remove/reorder, trigger type phong phu, text animation, repeat/auto-reverse/rewind.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT/PptxAnimations.cs.
- Nhan xet chuan: Du manh cho use case thuc te pho bien.

5. Theme, layout, master, template
- Trang thai: Dat v1 tot.
- Co: ApplyTheme, AddSlideLayout, GetLayoutNames, GetThemeName, CreateFromTemplate.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT/PptxDocument.cs.
- Nhan xet chuan: Du cho quan ly branding/layout reusable.

6. Test quality va on dinh package
- Trang thai: Dat tot.
- Co: OpenXmlValidator, golden-file tests, package validity tests, interop baseline tests cho 3 profile.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT.Tests/OpenXmlTestHelper.cs; SIUTeam.PPT/SIUTeam.PPT.Tests/PackageValidityTests.cs; SIUTeam.PPT/SIUTeam.PPT.Tests/GoldenFileTests.cs; SIUTeam.PPT/SIUTeam.PPT.Tests/InteropCompatibilityTests.cs.
- Nhan xet chuan: Pipeline regression noi bo kha vung.

7. Interop thuc te da nen tang
- Trang thai: Dat muc baseline, chua dat chung nhan production interop day du.
- Co: test profile desktop-web-mac o muc package/schema assertions.
- Thieu: test mo/render/roundtrip tu dong tren app thuc te cua 3 moi truong.
- Bang chung: SIUTeam.PPT/SIUTeam.PPT.Tests/InteropCompatibilityTests.cs.
- Nhan xet chuan: Chua du de goi la full interop certification.

8. Kha nang "day du nhat" theo nghia full PowerPoint SDK
- Trang thai: Chua dat.
- Cac nhom thieu: chart native extensions, security hardening, template engine, perf/devex.
- Bang chung: cac workstream WS2, WS3, WS4, WS5 trong file plan nay.
- Nhan xet chuan: Dung huong, nhung chua xong cac hang muc cap enterprise.

## 2) Dinh nghia "Vuot Chuan"

San pham dat "vuot chuan" khi dong thoi dat tat ca dieu kien:

1. Functional parity target dat >= 90% tren danh muc feature uu tien P2.
2. Interop pass rate >= 95% tren bo test matrix (Desktop/Web/Mac).
3. OpenXmlValidator pass 100% tren test scenarios chinh.
4. Golden/snapshot regressions: 0 mismatch khong giai thich duoc.
5. Khong co issue P0/P1 mo truoc khi cut release phase 2.
6. Hieu nang khong giam > 10% so voi baseline da chot.

## 3) Scope va Non-goals

### In scope

- Chart native extension cho Map/Treemap/Sunburst/Histogram/BoxWhisker/Waterfall/Funnel.
- Chart workbook embedding (embedded xlsx) cho interoperability.
- Interop automation baseline + manual verification checklist.
- Error model co context + input guard rails.
- Template binding API (placeholder key, repeat, conditional).
- Benchmark/perf gate + docs/cookbook cap nhat.

### Non-goals trong phase 2

- Full parity voi tat ca hieu ung PowerPoint desktop nang cao (morph phuc tap, media timeline chi tiet).
- GUI authoring tool.
- Cross-format export ngoai PPTX (PDF, video) trong core library.

## 4) Workstreams chi tiet

## WS1 - Interop Matrix (Desktop/Web/Mac)

### Deliverables

- Interop test profile auto cho 3 moi truong.
- Interop checklist manual co ket qua pass/fail theo tung profile.
- Interop report moi release candidate.

### Tasks

1. Chuan hoa danh sach feature bat buoc interop (text, shape, image, table, chart, theme/layout, animation co ban).
2. Mo rong tests package-level (phan da co) thanh matrix scenarios theo profile.
3. Them script tao artifacts interop de review thu cong tren 3 moi truong.
4. Tao bang compatibility matrix trong docs.

### Acceptance criteria

- Co it nhat 10 scenario interop/chay profile (3 profile).
- Moi profile co ket qua pass >= 95%.
- Co file bao cao release gate: pass/fail + known limitations.

## WS2 - Chart Native Fidelity

### Deliverables

- XML chart extension cho cac chart Office moi (chartEx where applicable).
- Embedded workbook part cho chart data.
- Regression tests va baseline snapshots chart extensions.

### Tasks

1. Tach chart builder hien tai thanh abstraction: native chart + fallback chart.
2. Implement chart extension cho 7 chart type uu tien.
3. Them workbook embedding (sheet + named range + relation mapping).
4. Them validator + snapshot tests cho extension XML va relation graph.

### Acceptance criteria

- 7/7 chart type uu tien co native extension path.
- Chart khong bi downgrade sai loai khi mo tren PowerPoint Desktop.
- 100% tests chart moi pass + OpenXmlValidator pass.

## WS3 - Reliability va Security Hardening

### Deliverables

- Input policy (kich thuoc stream, extension whitelist, relation constraints).
- Error model co operation context.
- Negative tests cho malformed payload.

### Tasks

1. Them guard rails cho AddImage/ReplaceImage/Open/CreateFromTemplate va stream handling.
2. Chuan hoa exception messages (co operation, target slide/shape/table/chart).
3. Them defensive checks cho duplicate relation, missing part, invalid IDs.
4. Bo sung test cases cho bad inputs, oversized payload, malformed OpenXml part.

Implementation update 2026-03-13:

- [x] Da them runtime input policy (`PptxInputPolicy`, `PptxRuntimeOptions`) va contextual exception (`PptxOperationException`).
- [x] Da enforce guard rails cho luong image/template co test xac nhan.
- [ ] Con thieu malformed part hardening va relation defensive checks nang cao.

### Acceptance criteria

- 100% API path chinh co argument validation ro rang.
- Co test negative cho top 20 failure modes; pass rate 100%.
- Khong phat sinh regression tren suite hien co.

## WS4 - Template Engine va Data Binding

### Deliverables

- Placeholder key convention + binding API.
- Repeat/conditional rendering cho blocks/sections.
- Example deck + docs "template-to-data".

### Tasks

1. Dinh nghia model: placeholder key, data context, render options.
2. Implement binder cho text/table/list sections.
3. Implement conditional hide/show va repeat slides.
4. Add template integration tests voi nested object, null, empty collections.

### Acceptance criteria

- Co API bind model vao template deck trong <= 20 dong code cho use case co ban.
- Co test cho missing key/null/empty/nested, pass 100%.
- Output deck pass validator va mo on dinh.

## WS5 - Performance, Tooling, Docs

### Deliverables

- Benchmark project va baseline metrics.
- Perf budget/gate cho cac hot paths.
- Cookbook docs + release checklist phase 2.

### Tasks

1. [x] Them benchmark cho tao 50/200 slides, chart-heavy deck, image-heavy deck.
2. [x] Chot perf budget cho throughput va memory bang baseline artifacts commit trong repo.
3. [x] Them CI/local step phat hien regression > nguong.
4. [x] Cap nhat docs: migration notes, best practices, known limits.

### Acceptance criteria

- [x] Co baseline metrics cho it nhat 3 scenario lon.
- [x] Regression > 10% bi fail gate hoac warning blocking merge (theo branch policy).
- [x] Docs/cookbook cover >= 80% API surface uu tien phase 2.

## 5) Ke hoach trien khai theo sprint (de xuat 12 tuan)

## Sprint 1-2 (Foundation)

- Chot interop feature matrix.
- Chot architecture chart native + workbook embedding.
- Chot error model va input policy.

Exit criteria:

- Design docs approved.
- Test scaffolding co the chay profile matrix.

## Sprint 3-4 (Interop + Hardening)

- Mo rong interop tests va artifacts.
- Implement guard rails + standardized exceptions.
- Bo sung negative tests.

Exit criteria:

- Interop baseline report lan 1.
- Reliability suite pass.

## Sprint 5-7 (Chart Native)

- Implement native path cho chart uu tien.
- Them workbook embedding.
- Them snapshot/validator tests cho chart.

Exit criteria:

- 7/7 chart type uu tien da co native path.
- Chart test suite pass.

## Sprint 8-10 (Template Engine)

- Implement binder core + repeat/conditional.
- Tich hop demo deck theo data model.
- Them integration tests.

Exit criteria:

- Template binder MVP ready.
- Integration tests pass.

## Sprint 11-12 (Performance + Release Hardening)

- Chot benchmarks va perf gates.
- Chay interop matrix full + bug fix.
- Final docs, release checklist, go/no-go.

Exit criteria:

- Dat tat ca gates section 7.

Implementation update 2026-03-14:

- [x] Benchmark suite da mo rong voi medium/large deck, chart-heavy, image-heavy, edit-existing.
- [x] Da co metrics runner sinh JSON/Markdown artifacts tai Artifacts/Benchmarks/Latest.
- [x] Da commit baseline artifacts tai Artifacts/Benchmarks/Baseline.
- [x] Da co local script va GitHub Actions workflow de fail khi regression mean time hoac allocation > 10%.
- [x] Da bo sung cookbook, migration notes, release checklist cho phase 2.
- Khong con issue P0/P1.

## 6) KPI va theo doi

- Interop pass rate theo profile (Desktop/Web/Mac).
- Validator pass rate theo nightly build.
- Snapshot stability (% baseline mismatch).
- Median generation time cho 3 benchmark scenario.
- So bug P0/P1/P2 theo sprint.

## 7) Release Gates (Go/No-Go)

Release phase 2 chi duoc go-live neu:

1. Test suite xanh 100% (unit + integration + interop automation).
2. Interop matrix >= 95% pass, co ghi ro known limitations con lai.
3. OpenXmlValidator pass 100% tren bo scenario release.
4. Perf regression <= 10% so voi baseline chap nhan.
5. Documentation release hoan tat: README, plan, cookbook, changelog.

## 8) Risk va giam thieu rui ro

1. Rui ro schema chart extension phuc tap.
- Giam thieu: implement tung chart type theo wave, co fallback flag, test snapshots moi wave.

2. Rui ro khac biet behavior giua Desktop/Web/Mac.
- Giam thieu: profile-specific compatibility tests + manual review checklist trong moi RC.

3. Rui ro regression khi hardening input.
- Giam thieu: backward-compatible defaults + deprecation notes + negative test matrix.

4. Rui ro cham tien do do scope lon.
- Giam thieu: scope lock theo sprint, uu tien gates truoc, bo tri "must-have" va "nice-to-have".

## 9) Definition of Done cho moi feature phase 2

1. Co API ro rang, naming phu hop fluent style hien tai.
2. Co tests: happy path + edge cases + failure modes.
3. Co validator pass va snapshot baseline (neu co XML complexity).
4. Co cap nhat docs/example neu feature user-facing.
5. Co checklist interop lien quan neu feature anh huong rendering.
