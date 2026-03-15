# SIUTeam.PPT

SIUTeam.PPT is a .NET 8 library for creating and editing PowerPoint (PPTX) files using Open XML.

It provides a fluent API for core authoring workflows and advanced slide content, including charts, tables, images, animations, themes/layouts, template-driven generation, and SmartArt.

## What You Can Build

- Create new presentations and edit existing PPTX files.
- Add and manage slides (create, duplicate, move, remove).
- Add text boxes with rich text formatting and paragraph options.
- Add shapes, lines/connectors, and action-style elements.
- Add images from path, base64, byte arrays, or streams.
- Add tables with cell styling, merge/split, and rich text.
- Add charts through a unified `AddChart(...)` API.
- Apply slide backgrounds, transitions, and animations.
- Apply themes/layout/master templates.
- Generate SmartArt via shape-based and native Open XML paths (available by scenario and phase scope).

## Tech Stack

- Target framework: `net8.0`
- Core dependency: `DocumentFormat.OpenXml` `3.4.1`
- Tests: xUnit + OpenXmlValidator + snapshot baselines

## Repository Structure

- `SIUTeam.PPT/`: Core library
- `SIUTeam.PPT.Example/`: Example deck generator
- `SIUTeam.PPT.Tests/`: Test suite (API, package validity, snapshots)
- `SIUTeam.PPT.Benchmarks/`: Benchmark and performance metrics
- `docs/`: Planning, design, implementation, and release docs by phase
- `scripts/`: Performance regression and benchmark automation scripts

## Documentation Map (All Phases)

- `docs/phase-1/`: Foundation and baseline implementation notes
- `docs/phase-2/`: Reliability, interop, template, and quality hardening materials
- `docs/phase-3/`: SmartArt design and delivery planning artifacts
- `docs/phase-4/`: Native SmartArt implementation, validation, interop, and release checklist

Use these phase folders as the source of truth for decisions, scope boundaries, and acceptance gates across the whole project lifecycle.

## Quick Start

```csharp
using SIUTeam.PPT;

using var ppt = PptxDocument.Create("demo.pptx");

ppt.AddSlide()
    .SetSolidBackground(new PptxColor(245, 247, 250))
    .AddTextBox(
        PptxRect.FromPixels(80, 60, 800, 100),
        "Hello from SIUTeam.PPT",
        3200,
        "Calibri",
        new PptxColor(20, 20, 20))
    .AddRectangle(
        PptxRect.FromPixels(80, 180, 300, 180),
        new PptxColor(0, 112, 192))
    .SetTransition(PptxTransitionType.Fade, 500);

ppt.Save();
```

## Local Development Workflow

### 1. Build

```powershell
dotnet build .\SIUTeam.PPT.sln -c Release
```

### 2. Generate Example Deck

```powershell
dotnet run --project .\SIUTeam.PPT.Example\SIUTeam.PPT.Example.csproj -c Release
```

Expected output includes:

- `demo-output.pptx`
- `Validation errors: 0`

### 3. Run Tests

```powershell
dotnet test .\SIUTeam.PPT.Tests\SIUTeam.PPT.Tests.csproj -c Release
```

The suite covers:

- API behavior
- Package validity
- Golden snapshot regression
- Feature-specific structural integrity (charts, animations, SmartArt, and package relationships)

### 4. Run Benchmarks (optional)

```powershell
dotnet run --project .\SIUTeam.PPT.Benchmarks\SIUTeam.PPT.Benchmarks.csproj -c Release
```

### 5. Validate Performance Gate

```powershell
.\scripts\check-perf-regression.ps1 `
  -BaselinePath 'Artifacts/Benchmarks/Baseline/phase-4-baseline.json' `
  -CurrentPath  'Artifacts/Benchmarks/Latest/phase-4-metrics.json'
```

## Feature Areas

- Document and slide lifecycle operations
- Text and rich typography controls
- Shape and connector authoring
- Table authoring with styling and cell operations
- Chart authoring with broad chart-type coverage
- Image/media placement and transformation
- Animation and transition authoring
- Theme/layout/master operations
- SmartArt generation (shape-based and native, depending on scenario)
- Interop and package validity safeguards

## Project Status

- The project is actively maintained with phase-based delivery and verification.
- Quality gates are enforced through automated tests, Open XML validation, snapshots, and performance checks.
- Interop evidence and release readiness are tracked in the corresponding phase documents under `docs/`.

## Where to Start Reading

1. `docs/phase-1/` for baseline architecture
2. `docs/phase-2/` for hardening and reliability direction
3. `docs/phase-3/` for SmartArt planning and scope evolution
4. `docs/phase-4/` for native SmartArt implementation and release criteria
