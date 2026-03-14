param(
    [string]$BaselinePath = "Artifacts/Benchmarks/Baseline/phase-3-baseline.json",
    [string]$CurrentPath = "Artifacts/Benchmarks/Latest/phase-3-metrics.json",
    [double]$MaxRegressionPercent = 10.0
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path $BaselinePath)) {
    throw "Baseline file not found: $BaselinePath"
}

if (-not (Test-Path $CurrentPath)) {
    throw "Current metrics file not found: $CurrentPath"
}

$baseline = Get-Content $BaselinePath -Raw | ConvertFrom-Json
$current = Get-Content $CurrentPath -Raw | ConvertFrom-Json

$baselineMap = @{}
foreach ($scenario in $baseline.Scenarios) {
    $baselineMap[$scenario.Name] = $scenario
}

$failures = @()
foreach ($scenario in $current.Scenarios) {
    if (-not $baselineMap.ContainsKey($scenario.Name)) {
        continue
    }

    $expected = $baselineMap[$scenario.Name]

    $meanRegression = (($scenario.MeanMilliseconds - $expected.MeanMilliseconds) / $expected.MeanMilliseconds) * 100.0
    $allocRegression = (($scenario.MeanAllocatedBytes - $expected.MeanAllocatedBytes) / $expected.MeanAllocatedBytes) * 100.0

    if ($meanRegression -gt $MaxRegressionPercent) {
        $failures += "Scenario '$($scenario.Name)' mean time regressed by $([math]::Round($meanRegression, 2))% (baseline=$($expected.MeanMilliseconds), current=$($scenario.MeanMilliseconds))."
    }

    if ($allocRegression -gt $MaxRegressionPercent) {
        $failures += "Scenario '$($scenario.Name)' mean allocation regressed by $([math]::Round($allocRegression, 2))% (baseline=$($expected.MeanAllocatedBytes), current=$($scenario.MeanAllocatedBytes))."
    }
}

if ($failures.Count -gt 0) {
    $failures | ForEach-Object { Write-Error $_ }
    exit 1
}

Write-Host "Performance gate passed. No scenario exceeded $MaxRegressionPercent% regression."
