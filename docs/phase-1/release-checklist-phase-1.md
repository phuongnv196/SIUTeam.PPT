# Release Checklist - Phase 1

## Go/No-Go

- [ ] Full test suite xanh.
- [ ] Example deck generate thanh cong va validator = 0.
- [ ] Golden snapshots da duoc review.
- [ ] Package validity tests pass.
- [ ] Cac sample picture/chart/text/table/animation chay dung.
- [ ] Khong con issue P0/P1 cho v1 release.

## Validation Commands

```powershell
dotnet test .\SIUTeam.PPT.Tests\SIUTeam.PPT.Tests.csproj
dotnet run --project .\SIUTeam.PPT.Example\SIUTeam.PPT.Example.csproj
```

## Manual Review

- Verify picture input modes: path, base64, byte[], stream.
- Verify open/edit/save existing deck khong vo file.
- Verify representative charts mo duoc trong PowerPoint.
- Verify line/connector va arrow head rendering.
- Verify text rich runs va table merge/split.
- Verify animation timing va trigger semantics.
- Verify theme/layout/master/template import workflow.

## Release Artifacts

- Example deck output.
- Golden snapshot baselines.
- Package validation ket qua test.

## Ket luan

- [ ] Phase 1 san sang cut release.