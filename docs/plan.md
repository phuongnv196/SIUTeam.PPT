# SIUTeam.PPT Plan

## Muc tieu

Xay dung thu vien tao, sua, va xuat file PPTX dua tren DocumentFormat.OpenXml voi muc do bao phu tinh nang cao va output mo duoc on dinh trong PowerPoint.

## Uu tien 1: Picture API hoan chinh

- [x] Hoan thien crop, rotate, flip, transparency.
- [x] Hoan thien alt text va accessibility metadata.
- [x] Hoan thien shadow, reflection, brightness, contrast, grayscale.
- [x] Danh gia lai kha nang render cua svg, heic, heif, avif, webp trong PowerPoint.
- [x] Them regression demo/test cho image path, base64, byte[], stream.

## Uu tien 2: Open va edit file PPTX co san

- [x] Them `PptxDocument.Open(...)`.
- [x] Them API doc danh sach slide.
- [x] Them API xoa, sap xep lai, duplicate slide.
- [x] Them API tim va sua shape, text box, picture, chart hien co.
- [x] Ho tro luu lai file sau khi chinh sua.

## Uu tien 3: Charts dung nghia PowerPoint

- [x] Thay cac alias chart tam thoi bang implementation that su.
- [x] Implement dung cho Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, Funnel.
- [x] Implement stock chart dung semantics high-low-open-close.
- [x] Them data labels, legend, axis options, marker, secondary axis.
- [x] Them test mo file trong PowerPoint cho tung chart family.

## Uu tien 4: Shapes day du hon

- [x] Bo sung Action Buttons.
- [x] Bo sung Equation Shapes.
- [x] Bo sung cac connector va arrow variants con thieu.
- [x] Tach rieng line/connector API thay vi dung chung `AddShape(...)`.
- [x] Them tuy chinh line ending, dash, join, arrow heads.

## Uu tien 5: Animation nang cao

- [x] Them repeat, rewind, auto-reverse.
- [x] Them by word, by letter, smooth start, smooth end.
- [x] Them remove/update/reorder animation.
- [x] Them trigger types day du hon.
- [x] Them regression validation cho timing XML.

## Uu tien 6: Text va Table

- [x] Rich text runs voi bold, italic, underline, font family.
- [x] Paragraph formatting, bullets, numbering, alignment, spacing.
- [x] Table style, merge/split, border/fill, rich text per cell.
- [x] Text autofit, vertical text, margins.

## Uu tien 7: Theme, Layout, Master

- [x] Custom theme API.
- [x] Slide layout va placeholder API.
- [x] Import template tu file PPTX co san.
- [x] Background image/gradient nang cao.

## Uu tien 8: Test va do on dinh

- [x] Them project test tu dong cho package validity.
- [x] Them golden-file tests cho slide, chart, image, animation.
- [x] Kiem tra regression bang OpenXmlValidator.
- [x] Giam duplicate code trong example va bo sung sample co cau truc ro rang.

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

## Backlog Giai doan 2 (sau v1)

### P2.1 Interop matrix (Desktop/Web/Mac)

- [x] Xay dung bo test interop toi thieu cho 3 moi truong: PowerPoint Desktop Windows, PowerPoint Web, PowerPoint Mac.
- [x] Chot danh sach feature bat buoc pass cho tung moi truong.

Acceptance criteria:

- Co test case rieng cho 3 moi truong trong test project.
- Moi profile interop sinh duoc file mau va pass OpenXmlValidator.
- Co assert package-level compatibility (khong external relationship ngoai y muon, part graph hop le, slide/shape/chart/table co mat).

### P2.2 Chart native fidelity

- [x] Thay fallback cho Map/Treemap/Sunburst/Histogram/BoxWhisker/Waterfall/Funnel bang extension chart semantics phu hop.
- [x] Ho tro data-sheet embedding cho chart (Workbook part) de tang office interoperability.

Acceptance criteria:

- Chart type Office moi co XML extension dung schema mong doi.
- Chart mo trong PowerPoint khong bi downgrade/fallback sai kieu.
- Co regression tests cho chart extension XML + validator pass.

### P2.3 Reliability va Security hardening

- [x] Them guard rail cho input stream/path/size.
- [x] Chuan hoa error model co context (slide name, shape name, operation).

Acceptance criteria:

- API reject input khong hop le bang exception message ro rang va on dinh.
- Co test cho edge cases: payload lon, extension khong hop le, missing part, malformed data.
- Khong co regression voi luong API chinh hien tai.

### P2.4 Template engine va data binding

- [x] Ho tro dat ten placeholder key va bind du lieu.
- [x] Ho tro repeat/conditional cho block slide/content.

Acceptance criteria:

- Co API bind data model vao template deck mau va cho output dung placeholder.
- Co test cho missing key, null value, collection empty, nested data.
- Output deck pass validator va mo duoc on dinh.

### P2.5 Performance va DevEx

- [x] Them benchmark cho cac luong nong (add shape/table/chart/edit).
- [x] Dat baseline hieu nang va nguong canh bao regression.

Acceptance criteria:

- Co benchmark project/chay benchmark trong CI hoac local script tai lap duoc.
- Co bao cao so sanh baseline cho it nhat 3 scenario tao deck.
- Regression > nguong dat ra se fail gate hoac phat canh bao ro rang.