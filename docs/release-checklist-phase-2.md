# Release Checklist Phase 2

## Go/No-Go

- [ ] Full test suite green
- [ ] Example deck generated with validator errors = 0
- [ ] Interop artifacts refreshed
- [ ] Benchmark metrics refreshed in `Artifacts/Benchmarks/Latest`
- [ ] Perf regression gate passed against committed baseline
- [ ] Cookbook and migration notes reviewed
- [ ] No open P0/P1 issues

## Validation Commands

```powershell
dotnet test .\SIUTeam.PPT.Tests\SIUTeam.PPT.Tests.csproj
./scripts/run-benchmarks.ps1
./scripts/check-perf-regression.ps1
dotnet run --project .\SIUTeam.PPT.Example\SIUTeam.PPT.Example.csproj
```

## Release Artifacts

- `Artifacts/Interop/Latest`
- `Artifacts/Benchmarks/Latest`
- `docs/cookbook-phase-2.md`
- `docs/migration-notes-phase-2.md`

## Manual Review

- Verify repeated slide output order
- Verify repeated table rows preserve formatting
- Verify native charts open editable in desktop PowerPoint
- Verify malformed package errors map to expected `DetailCode`
