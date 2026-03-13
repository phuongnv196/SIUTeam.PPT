# Checklist Phase 1 (cap nhat 2026-03-14)

## Tong quan

- Trang thai hien tai: Phase 1 da dat muc v1 production-ready.
- Da hoan tat toan bo roadmap 1 -> 8.
- Test suite, example, va package validity da duoc dua vao release gate cua v1.
- Backlog enterprise va cac release gate nang cao da duoc tach rieng sang Phase 2.

## WS1 - Picture API hoan chinh

- [x] Da hoan thien crop, rotate, flip, transparency.
- [x] Da hoan thien alt text va accessibility metadata.
- [x] Da hoan thien shadow, reflection, brightness, contrast, grayscale.
- [x] Da danh gia kha nang render cua svg, heic, heif, avif, webp trong PowerPoint.
- [x] Da them regression demo/test cho image path, base64, byte[], stream.
- [x] (Khong con muc WS1 quan trong dang mo trong pham vi v1 production-ready.)

## WS2 - Open va edit file PPTX co san

- [x] Da them `PptxDocument.Open(...)`.
- [x] Da co API doc danh sach slide.
- [x] Da co API xoa, sap xep lai, duplicate slide.
- [x] Da co API tim va sua shape, text box, picture, chart hien co.
- [x] Da ho tro luu lai file sau khi chinh sua.
- [x] (Khong con muc WS2 quan trong dang mo trong pham vi v1 production-ready.)

## WS3 - Charts dung nghia PowerPoint

- [x] Da thay cac alias chart tam thoi bang implementation that su.
- [x] Da implement dung cho Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, Funnel.
- [x] Da implement stock chart dung semantics high-low-open-close.
- [x] Da them data labels, legend, axis options, marker, secondary axis.
- [x] Da them test mo file trong PowerPoint cho tung chart family.
- [x] (Khong con muc WS3 quan trong dang mo trong pham vi v1 production-ready.)

## WS4 - Shapes day du hon

- [x] Da bo sung Action Buttons.
- [x] Da bo sung Equation Shapes.
- [x] Da bo sung cac connector va arrow variants con thieu.
- [x] Da tach rieng line/connector API thay vi dung chung `AddShape(...)`.
- [x] Da them tuy chinh line ending, dash, join, arrow heads.
- [x] (Khong con muc WS4 quan trong dang mo trong pham vi v1 production-ready.)

## WS5 - Animation nang cao

- [x] Da them repeat, rewind, auto-reverse.
- [x] Da them by word, by letter, smooth start, smooth end.
- [x] Da them remove/update/reorder animation.
- [x] Da them trigger types day du hon.
- [x] Da them regression validation cho timing XML.
- [x] (Khong con muc WS5 quan trong dang mo trong pham vi v1 production-ready.)

## WS6 - Text va Table

- [x] Da co rich text runs voi bold, italic, underline, font family.
- [x] Da co paragraph formatting, bullets, numbering, alignment, spacing.
- [x] Da co table style, merge/split, border/fill, rich text per cell.
- [x] Da co text autofit, vertical text, margins.
- [x] (Khong con muc WS6 quan trong dang mo trong pham vi v1 production-ready.)

## WS7 - Theme, Layout, Master

- [x] Da co custom theme API.
- [x] Da co slide layout va placeholder API.
- [x] Da ho tro import template tu file PPTX co san.
- [x] Da co background image/gradient nang cao.
- [x] (Khong con muc WS7 quan trong dang mo trong pham vi v1 production-ready.)

## WS8 - Test va do on dinh

- [x] Da them project test tu dong cho package validity.
- [x] Da them golden-file tests cho slide, chart, image, animation.
- [x] Da kiem tra regression bang OpenXmlValidator.
- [x] Da giam duplicate code trong example va bo sung sample co cau truc ro rang.
- [x] (Khong con muc WS8 quan trong dang mo trong pham vi v1 production-ready.)

## Release Gate

- [x] Roadmap 1 -> 8 da hoan tat.
- [x] Test suite da duoc dua vao muc release-ready.
- [x] Example deck va package validity da la mot phan cua quality gate.
- [x] Backlog sau v1 da duoc tach rieng sang Phase 2.

## Ket luan

- [x] Phase 1 da dat muc v1 production-ready cho cac nhom tinh nang cot loi.
- [x] Khong con hang muc Phase 1 quan trong dang mo trong pham vi v1 release.