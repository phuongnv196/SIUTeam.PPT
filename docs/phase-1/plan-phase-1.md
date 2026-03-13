# SIUTeam.PPT Phase 1 Plan

## Muc tieu

Xay dung thu vien tao, sua, va xuat file PPTX dua tren DocumentFormat.OpenXml voi muc do bao phu tinh nang cao va output mo duoc on dinh trong PowerPoint.

## Pham vi Phase 1

Phase 1 la giai doan dua SIUTeam.PPT den muc v1 production-ready, tap trung vao 8 nhom nang luc cot loi:

1. Picture API hoan chinh.
2. Open va edit file PPTX co san.
3. Charts dung nghia PowerPoint.
4. Shapes day du hon.
5. Animation nang cao.
6. Text va Table.
7. Theme, Layout, Master.
8. Test va do on dinh.

## Uu tien 1: Picture API hoan chinh

- [x] Hoan thien crop, rotate, flip, transparency.
- [x] Hoan thien alt text va accessibility metadata.
- [x] Hoan thien shadow, reflection, brightness, contrast, grayscale.
- [x] Danh gia lai kha nang render cua svg, heic, heif, avif, webp trong PowerPoint.
- [x] Them regression demo/test cho image path, base64, byte[], stream.

Acceptance criteria:

- Them image tu nhieu input path hoac payload ma khong vo package.
- Anh mo duoc on dinh trong PowerPoint.
- Co test va sample cho crop/rotate/flip/effects/accessibility.

## Uu tien 2: Open va edit file PPTX co san

- [x] Them `PptxDocument.Open(...)`.
- [x] Them API doc danh sach slide.
- [x] Them API xoa, sap xep lai, duplicate slide.
- [x] Them API tim va sua shape, text box, picture, chart hien co.
- [x] Ho tro luu lai file sau khi chinh sua.

Acceptance criteria:

- Co the mo file PPTX co san va thao tac slide noi dung co y nghia.
- Khong lam hong quan he package khi luu lai.
- Co test regression cho luong open/edit/save.

## Uu tien 3: Charts dung nghia PowerPoint

- [x] Thay cac alias chart tam thoi bang implementation that su.
- [x] Implement dung cho Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, Funnel.
- [x] Implement stock chart dung semantics high-low-open-close.
- [x] Them data labels, legend, axis options, marker, secondary axis.
- [x] Them test mo file trong PowerPoint cho tung chart family.

Acceptance criteria:

- Chart API tao duoc cac chart family quan trong.
- Output deck validator sach va khong bi downgrade bat ngo trong PowerPoint.
- Co test va sample bao phu chart semantics chinh.

## Uu tien 4: Shapes day du hon

- [x] Bo sung Action Buttons.
- [x] Bo sung Equation Shapes.
- [x] Bo sung cac connector va arrow variants con thieu.
- [x] Tach rieng line/connector API thay vi dung chung `AddShape(...)`.
- [x] Them tuy chinh line ending, dash, join, arrow heads.

Acceptance criteria:

- Shape API du rong cho slide bao cao va flow diagram co ban.
- Line/connector co API ro rang, khong mo ho voi shape thuong.
- Co test cho connector va line style semantics.

## Uu tien 5: Animation nang cao

- [x] Them repeat, rewind, auto-reverse.
- [x] Them by word, by letter, smooth start, smooth end.
- [x] Them remove/update/reorder animation.
- [x] Them trigger types day du hon.
- [x] Them regression validation cho timing XML.

Acceptance criteria:

- Animation API du cho use case thuc te pho bien.
- Timing XML on dinh va pass validation.
- Co test cho add/update/remove/reorder.

## Uu tien 6: Text va Table

- [x] Rich text runs voi bold, italic, underline, font family.
- [x] Paragraph formatting, bullets, numbering, alignment, spacing.
- [x] Table style, merge/split, border/fill, rich text per cell.
- [x] Text autofit, vertical text, margins.

Acceptance criteria:

- TextBox va table co muc do formatting du cho deck thuc te.
- Co test XML/validator cho rich text va table semantics.

## Uu tien 7: Theme, Layout, Master

- [x] Custom theme API.
- [x] Slide layout va placeholder API.
- [x] Import template tu file PPTX co san.
- [x] Background image/gradient nang cao.

Acceptance criteria:

- Co the tai su dung branding, placeholder, va template deck.
- Layout/theme operations luu package hop le.

## Uu tien 8: Test va do on dinh

- [x] Them project test tu dong cho package validity.
- [x] Them golden-file tests cho slide, chart, image, animation.
- [x] Kiem tra regression bang OpenXmlValidator.
- [x] Giam duplicate code trong example va bo sung sample co cau truc ro rang.

Acceptance criteria:

- Test suite xanh o muc release.
- Example deck validate 0 loi.
- Co regression net cho XML package quan trong.

## De xuat thu tu thuc hien

Trang thai hien tai: Hoan tat toan bo roadmap 1 -> 8.

1. [x] Picture options con thieu.
2. [x] Open/edit existing PPTX.
3. [x] Chart implementations con dang alias.
4. [x] Shape families con thieu.
5. [x] Animation nang cao.
6. [x] Text/table formatting.
7. [x] Theme/layout/master.
8. [x] Test suite hoan chinh.

## Ket luan

Phase 1 da dat muc v1 production-ready cho cac nhom tinh nang cot loi. Cac backlog enterprise tiep theo duoc tach rieng sang Phase 2.