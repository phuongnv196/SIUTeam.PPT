# Release Checklist Phase 3 SmartArt

## Go/No-Go

- [ ] Full test suite green
- [ ] Example deck generated with validator errors = 0
- [ ] SmartArt golden snapshots validated
- [ ] SmartArt benchmark metrics refreshed (`phase-3-metrics.*`)
- [ ] Interop manual checklist completed (Desktop/Web/Mac)
- [ ] Cookbook and migration notes reviewed
- [ ] No open P0/P1 SmartArt issues

## Validation Commands

```powershell
dotnet test .\\SIUTeam.PPT.Tests\\SIUTeam.PPT.Tests.csproj -p:OutDir=bin\\Debug\\net8.0-lockfree\\
dotnet run --project .\\SIUTeam.PPT.Example\\SIUTeam.PPT.Example.csproj
./scripts/run-benchmarks.ps1 -Configuration Release
./scripts/check-perf-regression.ps1 -BaselinePath 'Artifacts/Benchmarks/Baseline/phase-3-baseline.json' -CurrentPath 'Artifacts/Benchmarks/Latest/phase-3-metrics.json' -MaxRegressionPercent 10.0
```

## Release Artifacts

- `Artifacts/Benchmarks/Latest/phase-3-metrics.json`
- `Artifacts/Benchmarks/Latest/phase-3-metrics.md`
- `Artifacts/Benchmarks/Baseline/phase-3-baseline.json`
- `docs/phase-3/interop-manual-checklist-phase-3-smartart.md`
- `docs/phase-3/interop-notes-phase-3-smartart.md`
- `docs/phase-3/cookbook-phase-3-smartart.md`
- `docs/phase-3/migration-notes-phase-3-smartart.md`

## Manual Review Focus

1. SmartArt layout families render consistently:
- Process/List, Hierarchy, Cycle, Matrix/Relationship, Pyramid.

2. Shape conversion behavior is predictable:
- Success paths for known topologies.
- Clear fallback/error behavior for unsupported patterns.

3. Data-binding helper slides are stable:
- Collection-driven process.
- Tree/parent-child org chart.
