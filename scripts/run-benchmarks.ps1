param(
    [string]$Configuration = "Release",
    [string]$OutputRoot = "Artifacts/Benchmarks/Latest"
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
Push-Location $repoRoot
try {
    New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null

    $jsonPath = Join-Path $OutputRoot "phase-4-metrics.json"
    $markdownPath = Join-Path $OutputRoot "phase-4-metrics.md"

    dotnet run -c $Configuration --project .\SIUTeam.PPT.Benchmarks\SIUTeam.PPT.Benchmarks.csproj -- --metrics-json $jsonPath --metrics-markdown $markdownPath
    if ($LASTEXITCODE -ne 0) {
        exit $LASTEXITCODE
    }

    Write-Host "Generated benchmark metrics: $jsonPath"
    Write-Host "Generated benchmark report: $markdownPath"
}
finally {
    Pop-Location
}
