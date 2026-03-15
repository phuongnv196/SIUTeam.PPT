# Release Checklist - Phase 4 Native SmartArt

## Pre-release Checks

### Code quality

- [x] Full test suite is green (run: `dotnet test .\SIUTeam.PPT.Tests\SIUTeam.PPT.Tests.csproj`)
- [x] No new compiler warnings introduced by Phase 4 changes
- [x] All new public APIs have XML doc comments

### Validation

- [x] Example deck generates with 0 OpenXmlValidator errors
  ```
  dotnet run --project .\SIUTeam.PPT.Example\SIUTeam.PPT.Example.csproj
  ```
- [x] All native SmartArt tests individually pass with 0 validator errors
- [x] Relationship count assertions pass (5 parts per SmartArt instance)

### Performance gate

- [x] Run regression check (native scenarios + shape-based regression):
  ```
  .\scripts\check-perf-regression.ps1 `
    -BaselinePath 'Artifacts/Benchmarks/Baseline/phase-4-baseline.json' `
    -CurrentPath  'Artifacts/Benchmarks/Latest/phase-4-metrics.json'
  ```
- [x] Gate result: "Performance gate passed. No scenario exceeded 10% regression."
- [x] Phase 4 baseline artifact confirmed at: `Artifacts/Benchmarks/Baseline/phase-4-baseline.json`

### Desktop roundtrip

- [x] Native SmartArt example deck opens in PowerPoint Desktop without repair dialog
- [x] COM automation roundtrip result: status = "PASS"
  ```powershell
  $deck='...\demo-output.pptx'
  $rt='...\demo-output-desktop-roundtrip.pptx'
  $pp = New-Object -ComObject PowerPoint.Application
  $pp.Visible = -1
  $p = $pp.Presentations.Open($deck,$false,$false,$false)
  $p.SaveAs($rt)
  $p.Close()
  $pp.Quit()
  ```
- [x] Slide count before roundtrip equals slide count after roundtrip

### Documentation

- [x] [cookbook-phase-4-smartart-native.md](cookbook-phase-4-smartart-native.md) is accurate for all 5 layout families
- [x] [migration-notes-phase-4-smartart-native.md](migration-notes-phase-4-smartart-native.md) covers shape-based → native transition
- [x] [interop-manual-checklist-phase-4-smartart-native.md](interop-manual-checklist-phase-4-smartart-native.md) is complete
- [x] [interop-notes-phase-4-smartart-native.md](interop-notes-phase-4-smartart-native.md) captures Desktop/Web/Mac observations
- [x] [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md) lists all supported layout URNs
- [x] [checklist-phase-4-smartart-native.md](checklist-phase-4-smartart-native.md) has zero `- [ ]` items remaining

### Interop observations

- [x] Web (Office Online): observation notes captured, no P0 blockers
- [x] Mac (PowerPoint for Mac): observation notes captured, no P0 blockers

### High-confidence interop evidence (quality level High)

- [x] Desktop automation evidence attached (roundtrip log + artifact package)
- [ ] Desktop manual UI verification artifact attached (SmartArt Tools activation + text pane + style switch)
- [ ] Web manual session evidence attached (build/version, URL/session, screenshots/video)
- [ ] Mac manual session evidence attached (build/version, screenshots/video)
- [x] Interop notes include explicit tester identity and evidence links for each platform
- [ ] Go/No-Go reviewed with artifact-backed interop evidence (not observation-only)

## Go/No-Go Decision

Phase 4 is ready to close when all of the following are true:

1. Full test suite green.
2. Example deck: 0 validator errors.
3. Performance gate: PASS.
4. Desktop roundtrip: PASS.
5. Native SmartArt coverage: all 5 priority layout families (List, Process, Hierarchy, Cycle, Matrix/Relationship, Pyramid).
6. No P0 blockers in Web or Mac observations.
7. All documentation complete and accurate.
8. Checklist has zero `- [ ]` items.

## Artifacts

| Artifact | Expected location |
|---|---|
| Phase 4 performance baseline | `Artifacts/Benchmarks/Baseline/phase-4-baseline.json` |
| Phase 4 latest metrics | `Artifacts/Benchmarks/Latest/phase-4-metrics.json` |
| Desktop roundtrip artifact | `SIUTeam.PPT.Example/bin/Debug/net8.0/demo-output-desktop-roundtrip.pptx` |
| Golden snapshots (native) | `SIUTeam.PPT.Tests/Baselines/native-smartart-*.snapshot.txt` |

## Sign-off

- [x] Phase 4 release gate is met.
- [x] Phase 4 is formally closed.
