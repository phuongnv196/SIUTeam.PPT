# Checklist Phase 2 (cap nhat 2026-03-13)

## Tong quan

- Trang thai test hien tai: 130/130 tests pass.
- Da co implementation cho nen tang WS2, WS3, WS4.
- Da hoan tat WS1 matrix baseline + artifacts/reporting.
- Chua hoan tat WS5 perf/devex.

## WS1 - Interop Matrix (Desktop/Web/Mac)

### Da lam

- [x] Co baseline interop smoke test cho 3 profile (desktop-windows, powerpoint-web, macos).
- [x] Co package/schema assertions tren cac scenario baseline.
- [x] Da co bo 10 scenario/profile theo matrix day du.
- [x] Da co InteropScenarioCatalog data-driven.
- [x] Da co InteropReportWriter xuat markdown/json artifact.
- [x] Da co InteropReportWriter xuat artifact vao path co dinh trong repo (Artifacts/Interop/Latest).
- [x] Da co InteropManualChecklist.md hoan chinh theo release gate.
- [x] Da co aggregate pass-rate gate >= 95% theo tung environment trong matrix test.

### Chua lam

- [x] (Khong con muc WS1 quan trong dang mo trong pham vi matrix baseline.)

## WS2 - Chart Native Fidelity

### Da lam

- [x] Da them RenderStrategy (Auto, NativePreferred, FallbackOnly).
- [x] Da co chart native/fallback selector thuc su theo strategy.
- [x] Da co loi ro rang khi NativePreferred gap chart khong co native path (CHART_NO_NATIVE_RENDERER).
- [x] Da bat dau ChartWorkbookEmbedder (EmbeddedPackagePart + externalData).
- [x] Da co test cho render strategy va workbook embedding.
- [x] Da dat 7/7 chart type uu tien co native extension path theo NativePreferred.
- [x] Da bind chart references toi workbook ranges theo model native day du.
- [x] Da co baseline snapshot/validator tests cho toan bo nhom chart extension native.

### Chua lam

- [x] (Khong con muc WS2 quan trong dang mo trong pham vi native fidelity baseline.)

## WS3 - Reliability va Security Hardening

### Da lam

- [x] Da them PptxInputPolicy va PptxRuntimeOptions.
- [x] Da them PptxOperationException co operation/context/detailCode.
- [x] Da enforce guard rails cho image va template size/extension/readability.
- [x] Da co negative tests cho input policy.
- [x] Da harden Open cho malformed OpenXml part voi detailCode ro rang.
- [x] Da them duplicate slide relationship defensive checks khi mo package.
- [x] Da them missing/invalid slide/chart part-id defensive checks cho top failure modes.

### Chua lam

- [x] (Khong con muc WS3 quan trong dang mo trong pham vi package hardening baseline.)

## WS4 - Template Engine va Data Binding

### Da lam

- [x] Da co API BindTemplate(data, options).
- [x] Da co StrictMode + RemoveUnresolvedPlaceholders.
- [x] Da support text placeholder {{key}} va dotted path (vd: {{customer.name}}).
- [x] Da support conditional block {{#if ...}} ... {{/if}} trong text node.
- [x] Da support repeat block {{#each ...}} ... {{/each}} trong text node.
- [x] Da support {{this}} cho primitive item trong #each.
- [x] Da co tests cho nested object/dictionary, strict/non-strict, if/each.
- [x] Da support placeholder va block token split qua nhieu DrawingML runs trong cung paragraph.

### Chua lam

- [ ] Chua support repeat slide duplication.
- [ ] Chua support shape/table-row expansion cho #each theo output layout semantics.
- [ ] Chua co parser/token-graph day du (hien tai dang regex MVP cho text node).

## WS5 - Performance, Tooling, Docs

### Da lam

- [x] Da tao project SIUTeam.PPT.Benchmarks (BenchmarkDotNet) va add vao solution.
- [x] Da co 4 benchmark scenarios khoi tao: small deck, chart-heavy, image-heavy, edit-existing.

### Chua lam

- [ ] Chua co baseline metrics cho cac scenario lon.
- [ ] Chua co perf regression gate >10% tren CI/local.
- [ ] Chua hoan tat cookbook/migration notes/release checklist phase 2.

## Ket luan

- Da xong phan nen tang quan trong: policy hardening, chart strategy selector, workbook embedding bat dau, template binder MVP (text/if/each).
- Cac phan can tiep tuc de dat release gate phase 2: WS4 expansion semantics va WS5 perf/devex.
