# SIUTeam.PPT Detail Design - Phase 1

## Muc tieu thiet ke

Thiet ke Phase 1 huong den mot core library fluent, de su dung, va tao package PPTX hop le khi thao tac tren slide, shape, picture, chart, text, table, animation, va theme/layout.

## Nguyen tac thiet ke

1. API fluently chainable tren `PptxDocument` va `PptxSlide`.
2. Uu tien package validity va output mo duoc trong PowerPoint.
3. Bao ton phong cach wrapper don gian phia tren Open XML SDK.
4. Co test regression cho nhung luong XML nhay cam.

## Kien truc tong quan

### Document layer

- `PptxDocument` quan ly lifecycle tao/mo/luu package, slide ordering, layout/theme/master, va template import.

### Slide layer

- `PptxSlide` la diem vao chinh de them text box, shape, line, connector, picture, table, chart, background, transition, va animation.

### Model layer

- Cac model nhu `PptxRect`, `PptxColor`, `PptxParagraph`, `PptxTextRun`, `PptxTableOptions`, `PptxChartOptions` tao lop API strongly-typed o tren Open XML primitives.

### Rendering layer

- Moi API shape/content render truc tiep xuong Open XML DOM va luu lai vao slide/package parts.

### Validation layer

- Test suite dung `OpenXmlValidator`, golden snapshots, va package validity assertions de bat regression som.

## Detail design theo nhom nang luc

### 1. Picture pipeline

- Ho tro input path, base64, byte[], stream.
- Anh duoc dua vao image parts va gắn quan he hop le tu slide.
- Crop/rotate/flip/transparency/effects duoc map vao DrawingML.
- Metadata accessibility duoc dua vao non-visual picture properties.

### 2. Open/Edit existing deck

- `Open(...)` mo package co san va expose slide/content editing APIs.
- He thong thao tac slide (delete/move/duplicate) phai cap nhat quan he va ordering an toan.
- Shape, text box, picture, chart hien co co the duoc tim va sua qua APIs wrapper.

### 3. Chart architecture

- Chart API thong nhat `AddChart(...)` voi options cho labels, legend, axis, marker, secondary axis.
- Cac chart family duoc map vao XML dung semantics thay vi alias tam.
- Stock chart va nhom chart Office moi duoc implement o muc chart semantics phu hop cho v1.

### 4. Shape va connector

- Shape type enum rong de map toi `PresetGeometry`.
- Line/connector duoc tach API rieng de the hien y nghia va line styling ro rang.
- Arrow head, dash, join style duoc encode vao outline semantics.

### 5. Animation

- Animation layer phai ho tro add, update, remove, reorder.
- Timing model ho tro `OnClick`, `WithPrevious`, `AfterPrevious`, trigger shape, repeat, rewind, auto-reverse, text animation.
- Timing XML phai co regression tests rieng.

### 6. Text va table

- Rich text qua `PptxParagraph` va `PptxTextRun`.
- Paragraph support alignment, bullets, numbering, spacing.
- Table support style, border/fill, merge/split, rich text tung cell.

### 7. Theme, layout, master, template

- Theme va layout APIs phai tai su dung duoc trong tao deck co branding.
- Template import cho phep build deck moi dua tren file co san.
- Background ho tro solid, gradient, image.

### 8. Test strategy

- Golden snapshots cho XML quan trong.
- Package validity tests cho slide/content scenarios chinh.
- Example project hoat dong nhu integration sample va smoke validation target.

## Gioi han co chu y cua Phase 1

1. Chua co interop certification day du Desktop/Web/Mac.
2. Chua co chart native fidelity muc enterprise cho toan bo chart Office moi.
3. Chua co template engine/data binding day du.
4. Chua co perf gate va benchmark maturity.

Nhung muc nay la dau vao cua Phase 2.