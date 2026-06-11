param(
    [ValidateSet("ToOneDrive", "ToWorkspace")]
    [string]$Direction = "ToWorkspace",

    [switch]$Preview,

    [switch]$MirrorSafe
)

$workspaceRoot = "D:\OPENCODE\HermesAI\hermes-agent\skills\stc\stc_work\task_daily_vb_den"
$oneDriveRoot = "C:\Users\VAIAGENT\OneDrive\Documents\AIAGENT-PROJECT\VPDT Project\task_daily_vb_den"

# Canonical source-of-truth:
# - OneDrive project is the primary working root.
# - Default sync direction therefore copies OneDrive -> workspace mirror.

if ($Direction -eq "ToOneDrive") {
    Write-Warning "Reverse sync requested. OneDrive is the source-of-truth; use ToOneDrive only after intentional review."
    $source = $workspaceRoot
    $target = $oneDriveRoot
}
else {
    $source = $oneDriveRoot
    $target = $workspaceRoot
}

if (-not (Test-Path $source)) {
    throw "Source not found: $source"
}
if (-not (Test-Path $target)) {
    throw "Target not found: $target"
}

$excludeDirs = @(
    ".browser_state",
    ".checkpoint_shadow",
    ".ms-playwright",
    ".ruff_cache",
    ".tmp",
    ".venv",
    "__pycache__",
    "logs",
    "processed",
    "outputs",
    "portable_build",
    "stable_point"
)

$excludeFiles = @(
    "*.log",
    "*.zip",
    "*.pyc",
    "*.pyo",
    "behavior_events.csv",
    "behavior_telemetry.json",
    "checkpoint*.json",
    "checkpoint*.json.bak",
    "dependency_doctor_report.json",
    "global_output_path.txt",
    "launcher_*.log",
    "resume_state.json",
    "run_debug_output.log",
    "tmp_version_*.txt"
)

$robocopyArgs = @(
    $source,
    $target,
    "*.*",
    "/E",
    "/R:1",
    "/W:1",
    "/FFT",
    "/XJ",
    "/NP",
    "/NDL",
    "/NFL"
)

if ($Preview) {
    $robocopyArgs += "/L"
}

if ($MirrorSafe) {
    $robocopyArgs += "/MIR"
}

if ($excludeDirs.Count -gt 0) {
    $robocopyArgs += "/XD"
    $robocopyArgs += $excludeDirs
}

if ($excludeFiles.Count -gt 0) {
    $robocopyArgs += "/XF"
    $robocopyArgs += $excludeFiles
}

Write-Host "SYNC $Direction" -ForegroundColor Cyan
Write-Host "Canonical root: $oneDriveRoot" -ForegroundColor Cyan
Write-Host "Source: $source"
Write-Host "Target: $target"
Write-Host "Preview: $($Preview.IsPresent)"
Write-Host "MirrorSafe: $($MirrorSafe.IsPresent)"
Write-Host ""
Write-Host "Excluded directories:" -ForegroundColor Yellow
$excludeDirs | ForEach-Object { Write-Host "  - $_" }
Write-Host "Excluded files/patterns:" -ForegroundColor Yellow
$excludeFiles | ForEach-Object { Write-Host "  - $_" }
Write-Host ""

& robocopy @robocopyArgs
$exitCode = $LASTEXITCODE

if ($exitCode -ge 8) {
    throw "robocopy failed with exit code $exitCode"
}

Write-Host ""
Write-Host "Sync completed with robocopy exit code $exitCode" -ForegroundColor Green
