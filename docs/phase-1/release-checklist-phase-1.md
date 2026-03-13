# Release Checklist - Phase 1

## Go/No-Go

- [ ] Full test suite is green.
- [ ] Example deck is generated successfully and validator errors = 0.
- [ ] Golden snapshots have been reviewed.
- [ ] Package validity tests pass.
- [ ] Picture/chart/text/table/animation samples behave correctly.
- [ ] No open P0/P1 issues for the v1 release.

## Validation Commands

```powershell
dotnet test .\SIUTeam.PPT.Tests\SIUTeam.PPT.Tests.csproj
dotnet run --project .\SIUTeam.PPT.Example\SIUTeam.PPT.Example.csproj
```

## Manual Review

- Verify picture input modes: path, base64, byte[], stream.
- Verify open/edit/save on existing decks without corruption.
- Verify representative charts open correctly in PowerPoint.
- Verify line/connector rendering and arrow heads.
- Verify rich text runs and table merge/split behavior.
- Verify animation timing and trigger semantics.
- Verify theme/layout/master/template import workflow.

## Release Artifacts

- Example deck output.
- Golden snapshot baselines.
- Package validation test results.

## Conclusion

- [ ] Phase 1 is ready for release cut.