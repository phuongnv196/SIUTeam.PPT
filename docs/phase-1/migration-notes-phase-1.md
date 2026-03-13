# SIUTeam.PPT Migration Notes - Phase 1

## Scope

Phase 1 danh dau moc SIUTeam.PPT dat muc v1 production-ready cho tao va chinh sua PPTX tren Open XML.

## Nhung nang luc chinh duoc dua vao v1

- Picture API day du hon: crop, rotate, flip, transparency, accessibility metadata, va nhieu input mode.
- Open/edit existing PPTX.
- Chart API thong nhat voi chart family semantics ro rang hon.
- Shape, line, connector, action buttons, equation shapes.
- Animation nang cao.
- Rich text, table formatting, merge/split.
- Theme, layout, master, template import.
- Package validity va golden snapshot regression tests.

## Luu y khi nang cap len Phase 1

1. Neu truoc day chi tao slide co ban, co the chuyen sang su dung fluent APIs moi ma khong can doi sang model khac.
2. Nen uu tien su dung rich text model (`PptxParagraph`, `PptxTextRun`) cho text formatting phuc tap.
3. Nen dung line/connector APIs rieng thay vi co gang model moi thu qua `AddShape(...)`.
4. Khi thao tac voi file co san, nen dung `Open(...)` va save qua cung pipeline de giu part graph on dinh.

## Tuong thich va gioi han da biet

- Validator/package validity da duoc cover tot cho v1 scenarios chinh.
- Interop thuc te tren Desktop/Web/Mac o muc matrix baseline va enterprise-grade gate nam o Phase 2.
- Mot so nang luc enterprise nhu template engine day du, chart native fidelity, perf gates, va hardening nang cao nam o Phase 2.

## Khuyen nghi migration cho consumer

1. Cap nhat code tao noi dung de tan dung chart/text/table APIs strongly-typed.
2. Them regression tests o phia consumer neu co deck quan trong.
3. Neu dang dung file template hay chart Office moi o quy mo lon, nen tham khao them tai lieu Phase 2.