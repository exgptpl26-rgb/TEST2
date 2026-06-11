param(
    [switch]$Worker,
    [string]$TaskId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ScriptPath = if ($PSCommandPath) { $PSCommandPath } else { $MyInvocation.MyCommand.Path }
$LauncherDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if ((Split-Path -Leaf $LauncherDir) -ieq "_internal") {
    $LaunchersDir = Split-Path -Parent $LauncherDir
    $RootDir = Split-Path -Parent $LaunchersDir
}
else {
    $LaunchersDir = $LauncherDir
    $RootDir = Split-Path -Parent $LauncherDir
}
$TaskDir = Join-Path $RootDir "logs\gui_tasks"
$ProcessedDir = Join-Path $RootDir "processed"
$BackupDir = Join-Path $RootDir "backup\operator_snapshots"
$ConfigPath = Join-Path $RootDir "config.json"
$CheckpointPath = Join-Path $RootDir "checkpoint_new_portal.json"
$ProgressStatePath = Join-Path $RootDir "logs\task_progress_state.json"
$RuntimeLogPath = Join-Path $RootDir "logs\task_runtime.log"
$RunnerLockPath = Join-Path $RootDir "logs\daily_task_vb_den.runner.lock"
$MonitorLockPath = Join-Path $RootDir "logs\task_progress_monitor.lock"
$OutputHintPath = Join-Path $RootDir "global_output_path.txt"
$AdaptiveTimingPath = Join-Path $RootDir "adaptive_timing.json"
$TelemetryPath = Join-Path $RootDir "behavior_telemetry.json"
$BehaviorEventsPath = Join-Path $RootDir "behavior_events.csv"

New-Item -ItemType Directory -Path $TaskDir -Force | Out-Null
$script:LastTaskDigest = ""
$script:LastSelectedTaskId = ""
$script:LastLogTicks = 0
$script:LastRuntimeWarningPid = 0

function Get-TaskMetaPath([string]$Id) { Join-Path $TaskDir "$Id.json" }
function Get-TaskRequestPath([string]$Id) { Join-Path $TaskDir "$Id.request.json" }
function Get-TaskLogPath([string]$Id) { Join-Path $TaskDir "$Id.log" }

function Write-TaskMeta {
    param(
        [string]$Id,
        [object]$Data
    )
    ($Data | ConvertTo-Json -Depth 8) | Set-Content -Path (Get-TaskMetaPath $Id) -Encoding UTF8
}

function Set-MetaValue {
    param(
        [object]$Meta,
        [string]$Name,
        [object]$Value
    )
    $prop = $Meta.PSObject.Properties[$Name]
    if ($prop) {
        $prop.Value = $Value
    }
    else {
        $Meta | Add-Member -NotePropertyName $Name -NotePropertyValue $Value
    }
}

function Get-ObjectValue {
    param(
        [object]$Object,
        [string]$Name,
        [object]$Default = $null
    )
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($Name)) { return $Object[$Name] }
        return $Default
    }
    $prop = $Object.PSObject.Properties[$Name]
    if ($prop) { return $prop.Value }
    return $Default
}

function Get-ObjectText {
    param(
        [object]$Object,
        [string]$Name,
        [string]$Default = ""
    )
    $value = Get-ObjectValue -Object $Object -Name $Name -Default $Default
    if ($null -eq $value) { return $Default }
    return [string]$value
}

function Get-ObjectFlag {
    param(
        [object]$Object,
        [string]$Name,
        [bool]$Default = $false
    )
    $value = Get-ObjectValue -Object $Object -Name $Name -Default $Default
    if ($null -eq $value) { return $Default }
    try { return [bool]$value } catch { return $Default }
}

function Read-JsonFile {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return $null }
    try {
        return Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    catch {
        return $null
    }
}

function Get-LiveProgressText {
    if (-not (Test-Path $ProgressStatePath)) { return "" }
    $state = Read-JsonFile $ProgressStatePath
    if (-not $state) { return "" }
    $stage = Get-ObjectText -Object $state -Name "stage"
    $summary = Get-ObjectText -Object $state -Name "summary"
    $current = Get-ObjectText -Object $state -Name "current"
    $total = Get-ObjectText -Object $state -Name "total"
    $recordId = Get-ObjectText -Object $state -Name "record_id"
    $symbol = Get-ObjectText -Object $state -Name "symbol"
    $updated = Get-ObjectText -Object $state -Name "updated_iso"
    $parts = @()
    if ($stage) { $parts += $stage }
    if ($summary) { $parts += $summary }
    if ($current -and $total) { $parts += "$current/$total" }
    if ($recordId) { $parts += $recordId }
    if ($symbol) { $parts += $symbol }
    if ($updated) { $parts += $updated }
    return ($parts -join " | ")
}

function Get-LivePidFromLock {
    param([string]$LockPath)
    $payload = Read-JsonFile $LockPath
    if (-not $payload) { return 0 }
    $pidValue = 0
    try { $pidValue = [int](Get-ObjectValue -Object $payload -Name "pid" -Default 0) } catch { $pidValue = 0 }
    if ($pidValue -le 0) { return 0 }
    $proc = Get-Process -Id $pidValue -ErrorAction SilentlyContinue
    if (-not $proc) { return 0 }
    return $pidValue
}

function Get-ActiveRuntimePid {
    return Get-LivePidFromLock -LockPath $RunnerLockPath
}

function Get-ActiveMonitorPid {
    return Get-LivePidFromLock -LockPath $MonitorLockPath
}

function Read-TaskRequest {
    param([string]$Id)
    $path = Get-TaskRequestPath $Id
    if (-not (Test-Path $path)) { throw "Missing task request: $path" }
    return Get-Content -Path $path -Raw -Encoding UTF8 | ConvertFrom-Json
}

function Append-TaskLog {
    param(
        [string]$Id,
        [string]$Line
    )
    Add-Content -Path (Get-TaskLogPath $Id) -Value $Line -Encoding UTF8
}

function Invoke-LoggedCommand {
    param(
        [string]$Id,
        [string]$FilePath,
        [string[]]$Arguments
    )
    Append-TaskLog $Id ("> " + $FilePath + " " + (($Arguments -join " ").Trim()))
    Push-Location $RootDir
    try {
        $oldEnv = @{}
        foreach ($entry in $script:WorkerEnv.GetEnumerator()) {
            $oldEnv[$entry.Key] = [Environment]::GetEnvironmentVariable($entry.Key, "Process")
            [Environment]::SetEnvironmentVariable($entry.Key, [string]$entry.Value, "Process")
        }
        & $FilePath @Arguments 2>&1 | ForEach-Object {
            Append-TaskLog $Id ([string]$_)
        }
        return $LASTEXITCODE
    }
    finally {
        foreach ($entry in $script:WorkerEnv.GetEnumerator()) {
            [Environment]::SetEnvironmentVariable($entry.Key, $oldEnv[$entry.Key], "Process")
        }
        Pop-Location
    }
}

function Sanitize-BackupLabel([string]$Raw) {
    $clean = ($Raw -replace '[^A-Za-z0-9._-]', '_').Trim(' ', '.', '_')
    if ([string]::IsNullOrWhiteSpace($clean)) { return "manual_state" }
    return $clean
}

function Run-BackupTask {
    param(
        [string]$Id,
        [pscustomobject]$Request
    )
    New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null
    $label = Sanitize-BackupLabel (Get-ObjectText -Object $Request -Name "backup_note" -Default "manual_state")
    $mode = Get-ObjectText -Object $Request -Name "backup_mode" -Default "full"
    $stamp = Get-Date -Format "dd.MM.yy"
    $clock = (Get-Date).ToString("hh.mm.tt", [System.Globalization.CultureInfo]::InvariantCulture)
    $suffix = if ($mode -eq "excel_only") { "excel_only" } else { "full_state" }
    $snapshotName = "$stamp.$label.$suffix.$clock"
    $snapshotDir = Join-Path $BackupDir $snapshotName
    New-Item -ItemType Directory -Path $snapshotDir -Force | Out-Null
    Append-TaskLog $Id "[backup] target: $snapshotDir"

    if ($mode -eq "excel_only") {
        $processedTarget = Join-Path $snapshotDir "processed"
        New-Item -ItemType Directory -Path $processedTarget -Force | Out-Null
        $copiedAny = $false
        foreach ($pattern in @("*.xlsx", "*.xlsm", "*.xls", "*.csv")) {
            Get-ChildItem -Path $ProcessedDir -Recurse -Filter $pattern -ErrorAction SilentlyContinue | ForEach-Object {
                $sourceItem = $_
                $relative = $sourceItem.FullName.Substring($ProcessedDir.Length).TrimStart('\')
                $dest = Join-Path $processedTarget $relative
                $destParent = Split-Path -Parent $dest
                New-Item -ItemType Directory -Path $destParent -Force | Out-Null
                Copy-Item -LiteralPath $sourceItem.FullName -Destination $dest -Force
                $copiedAny = $true
                Append-TaskLog $Id "[copied] processed/$relative"
            }
        }
        if (-not $copiedAny) {
            Append-TaskLog $Id "[warn] no Excel-like files found under processed/"
        }
    }
    else {
        $files = @(
            @{ src = $ConfigPath; rel = "config.json" },
            @{ src = $CheckpointPath; rel = "checkpoint_new_portal.json" },
            @{ src = $ProgressStatePath; rel = "logs/task_progress_state.json" },
            @{ src = $RuntimeLogPath; rel = "logs/task_runtime.log" },
            @{ src = $OutputHintPath; rel = "global_output_path.txt" },
            @{ src = $AdaptiveTimingPath; rel = "adaptive_timing.json" },
            @{ src = $TelemetryPath; rel = "behavior_telemetry.json" },
            @{ src = $BehaviorEventsPath; rel = "behavior_events.csv" }
        )
        foreach ($file in $files) {
            if (-not (Test-Path $file.src)) {
                Append-TaskLog $Id "[skip] missing file: $($file.rel)"
                continue
            }
            $dest = Join-Path $snapshotDir $file.rel
            $destParent = Split-Path -Parent $dest
            New-Item -ItemType Directory -Path $destParent -Force | Out-Null
            Copy-Item -LiteralPath $file.src -Destination $dest -Force
            Append-TaskLog $Id "[copied] $($file.rel)"
        }
        if (Test-Path $ProcessedDir) {
            Copy-Item -LiteralPath $ProcessedDir -Destination (Join-Path $snapshotDir "processed") -Recurse -Force
            Append-TaskLog $Id "[copied] processed/"
        }
    }

    $manifest = @{
        created_at = (Get-Date).ToString("s")
        task_id = $Id
        label = $label
        mode = $mode
        snapshot_name = $snapshotName
        snapshot_dir = $snapshotDir
        convention = "dd.mm.yy.content.hh.mm.AM or PM"
    }
    ($manifest | ConvertTo-Json -Depth 5) | Set-Content -Path (Join-Path $snapshotDir "backup_manifest.json") -Encoding UTF8
    Append-TaskLog $Id "[done] manifest written"
}

if ($Worker) {
    if ([string]::IsNullOrWhiteSpace($TaskId)) { throw "Worker mode requires -TaskId." }
    $request = Read-TaskRequest $TaskId
    $script:WorkerEnv = @{}
    $requestEnv = Get-ObjectValue -Object $request -Name "env"
    if ($requestEnv) {
        foreach ($p in $requestEnv.PSObject.Properties) {
            $script:WorkerEnv[$p.Name] = [string]$p.Value
        }
    }
    $meta = @{
        id = $TaskId
        title = Get-ObjectText -Object $request -Name "title"
        action = Get-ObjectText -Object $request -Name "action"
        status = "RUNNING"
        started = Get-ObjectText -Object $request -Name "started"
        started_at = Get-ObjectText -Object $request -Name "started_at"
        log_path = (Get-TaskLogPath $TaskId)
        request_path = (Get-TaskRequestPath $TaskId)
        pid = $PID
    }
    Write-TaskMeta -Id $TaskId -Data $meta
    Add-Content -Path (Get-TaskLogPath $TaskId) -Value ("=== START TASK [{0}] {1} ===" -f $TaskId, (Get-ObjectText -Object $request -Name "title")) -Encoding UTF8
    $exitCode = 0
    try {
        switch (Get-ObjectText -Object $request -Name "action") {
            "prepare" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "prepare") }
            "docs" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "docs") }
            "context" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "headroom-context", "--preset", (Get-ObjectText -Object $request -Name "context_preset")) }
            "run-hidden" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "run") }
            "run-watch" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "run-watch") }
            "ocr-core" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "ocr-setup") }
            "ocr-advanced" { $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments @("/c", "setup.bat", "ocr-setup-advanced") }
            "ocr-scan" {
                if ([string]::IsNullOrWhiteSpace((Get-ObjectText -Object $request -Name "ocr_input"))) { throw "OCR input folder is required." }
                $scanArgs = @("/c", "setup.bat", "ocr-scan", "--input", (Get-ObjectText -Object $request -Name "ocr_input"))
                if (Get-ObjectFlag -Object $request -Name "ocr_group") { $scanArgs += "--group" }
                if (Get-ObjectFlag -Object $request -Name "ocr_resume") { $scanArgs += "--resume" }
                $exitCode = Invoke-LoggedCommand -Id $TaskId -FilePath "cmd.exe" -Arguments $scanArgs
            }
            "backup" { Run-BackupTask -Id $TaskId -Request $request; $exitCode = 0 }
            default { throw ("Unknown action: {0}" -f (Get-ObjectText -Object $request -Name "action")) }
        }
        $meta.status = if ($exitCode -eq 0) { "DONE" } else { "ERROR" }
        $meta.exit_code = $exitCode
    }
    catch {
        $meta.status = "ERROR"
        $meta.error = $_.Exception.Message
        $meta.exit_code = 1
        Append-TaskLog $TaskId ("[error] " + $_.Exception.Message)
    }
    Write-TaskMeta -Id $TaskId -Data $meta
    Append-TaskLog $TaskId "=== TASK COMPLETE ==="
    exit $meta.exit_code
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$form = New-Object System.Windows.Forms.Form
$form.Text = "STC VB Den Control Center"
$form.StartPosition = "CenterScreen"
$form.Size = New-Object System.Drawing.Size(860, 640)
$form.MinimumSize = New-Object System.Drawing.Size(720, 520)
$form.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#eef2f5")
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$form.KeyPreview = $true

function New-Panel([string]$Title, [string]$Hint, [string]$Color, [int]$Height) {
    $panel = New-Object System.Windows.Forms.Panel
    $panel.Width = 390
    $panel.Height = $Height
    $panel.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 10)
    $panel.BackColor = [System.Drawing.Color]::White
    $panel.BorderStyle = "FixedSingle"
    $bar = New-Object System.Windows.Forms.Panel
    $bar.Dock = "Top"
    $bar.Height = 8
    $bar.BackColor = [System.Drawing.ColorTranslator]::FromHtml($Color)
    $titleLabel = New-Object System.Windows.Forms.Label
    $titleLabel.Text = $Title
    $titleLabel.Left = 12
    $titleLabel.Top = 14
    $titleLabel.Width = 360
    $titleLabel.Height = 24
    $titleLabel.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $hintLabel = New-Object System.Windows.Forms.Label
    $hintLabel.Text = $Hint
    $hintLabel.Left = 12
    $hintLabel.Top = 38
    $hintLabel.Width = 360
    $hintLabel.Height = 36
    $hintLabel.ForeColor = [System.Drawing.ColorTranslator]::FromHtml("#64748b")
    $panel.Controls.AddRange(@($bar, $titleLabel, $hintLabel))
    return $panel
}

function New-TextLabel([string]$Text, [int]$Left, [int]$Top, [int]$Width = 170) {
    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Left = $Left
    $label.Top = $Top
    $label.Width = $Width
    $label.Height = 20
    $label.ForeColor = [System.Drawing.ColorTranslator]::FromHtml("#334155")
    return $label
}

function New-ActionButton([string]$Text, [string]$Color) {
    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Text
    $button.Width = 170
    $button.Height = 34
    $button.FlatStyle = "Flat"
    $button.BackColor = [System.Drawing.ColorTranslator]::FromHtml($Color)
    $button.ForeColor = [System.Drawing.Color]::White
    $button.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    return $button
}

function Set-ForceCleanHighlight([bool]$Enabled) {
    if (-not $script:BtnForceCleanRef) { return }
    if ($Enabled) {
        $script:BtnForceCleanRef.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#dc2626")
        $script:BtnForceCleanRef.Text = "FORCE CLEAN RUNTIME !"
    }
    else {
        $script:BtnForceCleanRef.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#7f1d1d")
        $script:BtnForceCleanRef.Text = "FORCE CLEAN RUNTIME"
    }
}

$layout = New-Object System.Windows.Forms.TableLayoutPanel
$layout.Dock = "Fill"
$layout.RowCount = 2
$layout.ColumnCount = 2
$layout.Padding = New-Object System.Windows.Forms.Padding(10)
$layout.BackColor = $form.BackColor
[void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 48)))
[void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 52)))
[void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 72)))
[void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$form.Controls.Add($layout)

$header = New-Object System.Windows.Forms.Panel
$header.Dock = "Fill"
$header.Margin = New-Object System.Windows.Forms.Padding(0,0,0,10)
$header.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#0f2a43")
$title = New-Object System.Windows.Forms.Label
$title.Text = "STC VB Den Control Center"
$title.ForeColor = [System.Drawing.Color]::White
$title.Font = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
$title.Left = 16
$title.Top = 10
$title.Width = 420
$subtitle = New-Object System.Windows.Forms.Label
$subtitle.Text = "Chon flow mot lan, task chay song song, log nam ben phai."
$subtitle.ForeColor = [System.Drawing.ColorTranslator]::FromHtml("#dbeafe")
$subtitle.Left = 16
$subtitle.Top = 40
$subtitle.Width = 700
$header.Controls.AddRange(@($title, $subtitle))
$layout.Controls.Add($header, 0, 0)
$layout.SetColumnSpan($header, 2)

$leftScroll = New-Object System.Windows.Forms.FlowLayoutPanel
$leftScroll.Dock = "Fill"
$leftScroll.AutoScroll = $true
$leftScroll.FlowDirection = "TopDown"
$leftScroll.WrapContents = $false
$leftScroll.Padding = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$leftScroll.BackColor = $form.BackColor
$layout.Controls.Add($leftScroll, 0, 1)

$right = New-Object System.Windows.Forms.TableLayoutPanel
$right.Dock = "Fill"
$right.RowCount = 3
$right.ColumnCount = 1
$right.BackColor = $form.BackColor
[void]$right.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 54)))
[void]$right.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 42)))
[void]$right.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 58)))
$layout.Controls.Add($right, 1, 1)

$statusPanel = New-Object System.Windows.Forms.Panel
$statusPanel.Dock = "Fill"
$statusPanel.Margin = New-Object System.Windows.Forms.Padding(0,0,0,10)
$statusPanel.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#e0f2fe")
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Dock = "Fill"
$statusLabel.Padding = New-Object System.Windows.Forms.Padding(10, 8, 10, 6)
$statusLabel.Text = "Runtime: idle | Config: ? | Checkpoint: ?"
$statusLabel.ForeColor = [System.Drawing.ColorTranslator]::FromHtml("#075985")
$statusPanel.Controls.Add($statusLabel)
$right.Controls.Add($statusPanel, 0, 0)

$runPanel = New-Panel "1. RUN MAIN FLOW" "Chon cach chay portal. Bam Enter o bat ky dau de start flow nay." "#2563eb" 288
$comboRun = New-Object System.Windows.Forms.ComboBox
$comboRun.Left = 12
$comboRun.Top = 82
$comboRun.Width = 350
$comboRun.DropDownStyle = "DropDownList"
[void]$comboRun.Items.AddRange(@(
    "run-hidden | Chay nen khuyen dung",
    "run-watch | Mo watch/debug",
    "prepare | Cai/sua moi truong",
    "docs | Mo tai lieu",
    "context | Refresh AI context"
))
$comboRun.SelectedIndex = 0
$runPanel.Controls.Add($comboRun)
$runPanel.Controls.Add((New-TextLabel "Excel mode" 12 118 120))
$comboMode = New-Object System.Windows.Forms.ComboBox
$comboMode.Left = 12
$comboMode.Top = 140
$comboMode.Width = 108
$comboMode.DropDownStyle = "DropDownList"
[void]$comboMode.Items.AddRange(@("2","1","3","4"))
$comboMode.SelectedItem = "2"
$runPanel.Controls.Add($comboMode)
$runPanel.Controls.Add((New-TextLabel "Date days" 138 118 120))
$comboDate = New-Object System.Windows.Forms.ComboBox
$comboDate.Left = 138
$comboDate.Top = 140
$comboDate.Width = 108
$comboDate.DropDownStyle = "DropDownList"
[void]$comboDate.Items.AddRange(@("0","3","5","7","15","30"))
$comboDate.SelectedItem = "0"
$runPanel.Controls.Add($comboDate)
$runPanel.Controls.Add((New-TextLabel "After Excel" 12 174 120))
$comboDownload = New-Object System.Windows.Forms.ComboBox
$comboDownload.Left = 12
$comboDownload.Top = 196
$comboDownload.Width = 350
$comboDownload.DropDownStyle = "DropDownList"
[void]$comboDownload.Items.AddRange(@(
    "1 | Continue download",
    "2 | Save Excel only",
    "3 | Stop after Excel"
))
$comboDownload.SelectedIndex = 0
$btnRun = New-ActionButton "START RUN  (Enter)" "#2563eb"
$btnRun.Left = 12
$btnRun.Top = 238
$runPanel.Controls.AddRange(@($comboDownload, $btnRun))
$leftScroll.Controls.Add($runPanel)

$outputPanel = New-Panel "2. OUTPUT FOLDER" "De trong neu muon dung folder da luu. Doi folder truoc khi run neu can." "#0f766e" 142
$txtOutput = New-Object System.Windows.Forms.TextBox
$txtOutput.Left = 12
$txtOutput.Top = 82
$txtOutput.Width = 270
$txtOutput.Text = if (Test-Path $OutputHintPath) { (Get-Content $OutputHintPath -Raw -Encoding UTF8).Trim() } else { "" }
$btnBrowseOutput = New-Object System.Windows.Forms.Button
$btnBrowseOutput.Text = "Browse"
$btnBrowseOutput.Left = 292
$btnBrowseOutput.Top = 80
$btnBrowseOutput.Width = 70
$outputPanel.Controls.AddRange(@($txtOutput, $btnBrowseOutput))
$leftScroll.Controls.Add($outputPanel)

$ocrPanel = New-Panel "3. OCR PDF" "Cai OCR hoac quet PDF rieng. Task nay co the chay song song voi flow khac." "#7c3aed" 210
$comboOcr = New-Object System.Windows.Forms.ComboBox
$comboOcr.Left = 12
$comboOcr.Top = 82
$comboOcr.Width = 350
$comboOcr.DropDownStyle = "DropDownList"
[void]$comboOcr.Items.AddRange(@(
    "ocr-core | Cai dat OCR co ban",
    "ocr-advanced | Cai dat OCR nang cao",
    "ocr-scan | Quet PDF"
))
$comboOcr.SelectedIndex = 0
$txtOcr = New-Object System.Windows.Forms.TextBox
$txtOcr.Left = 12
$txtOcr.Top = 118
$txtOcr.Width = 270
$btnBrowseOcr = New-Object System.Windows.Forms.Button
$btnBrowseOcr.Text = "Browse"
$btnBrowseOcr.Left = 292
$btnBrowseOcr.Top = 116
$btnBrowseOcr.Width = 70
$chkResume = New-Object System.Windows.Forms.CheckBox
$chkResume.Text = "Resume"
$chkResume.Left = 12
$chkResume.Top = 150
$chkResume.Checked = $true
$chkGroup = New-Object System.Windows.Forms.CheckBox
$chkGroup.Text = "Group"
$chkGroup.Left = 100
$chkGroup.Top = 150
$btnOcr = New-ActionButton "START OCR" "#7c3aed"
$btnOcr.Left = 192
$btnOcr.Top = 146
$ocrPanel.Controls.AddRange(@($comboOcr, $txtOcr, $btnBrowseOcr, $chkResume, $chkGroup, $btnOcr))
$leftScroll.Controls.Add($ocrPanel)

$backupPanel = New-Panel "4. BACKUP NOW" "Sao luu Excel/checkpoint/log truoc khi chuyen may hoac reset." "#b45309" 194
$txtBackup = New-Object System.Windows.Forms.TextBox
$txtBackup.Left = 12
$txtBackup.Top = 82
$txtBackup.Width = 350
$txtBackup.Text = "manual_state"
$rbFull = New-Object System.Windows.Forms.RadioButton
$rbFull.Text = "Full state"
$rbFull.Left = 12
$rbFull.Top = 116
$rbFull.Checked = $true
$rbExcel = New-Object System.Windows.Forms.RadioButton
$rbExcel.Text = "Excel only"
$rbExcel.Left = 120
$rbExcel.Top = 116
$btnBackup = New-ActionButton "BACKUP NOW" "#b45309"
$btnBackup.Left = 12
$btnBackup.Top = 148
$backupPanel.Controls.AddRange(@($txtBackup, $rbFull, $rbExcel, $btnBackup))
$leftScroll.Controls.Add($backupPanel)

$taskPanel = New-Object System.Windows.Forms.Panel
$taskPanel.Dock = "Fill"
$taskPanel.Margin = New-Object System.Windows.Forms.Padding(0,0,0,10)
$taskPanel.BackColor = [System.Drawing.Color]::White
$taskPanel.BorderStyle = "FixedSingle"
$taskTitle = New-Object System.Windows.Forms.Label
$taskTitle.Text = "TASKS - mau xanh dang chay, xanh la xong, do loi"
$taskTitle.Dock = "Top"
$taskTitle.Height = 28
$taskTitle.Padding = New-Object System.Windows.Forms.Padding(8, 6, 0, 0)
$taskTitle.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$taskButtons = New-Object System.Windows.Forms.FlowLayoutPanel
$taskButtons.Dock = "Top"
$taskButtons.Height = 78
$taskButtons.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$taskButtons.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#f8fafc")
$taskButtons.WrapContents = $true
$btnStopTask = New-ActionButton "STOP SELECTED" "#dc2626"
$btnStopTask.Width = 140
$btnStopAll = New-ActionButton "STOP ALL RUNNING" "#991b1b"
$btnStopAll.Width = 150
$btnForceClean = New-ActionButton "FORCE CLEAN RUNTIME" "#7f1d1d"
$btnForceClean.Width = 170
$script:BtnForceCleanRef = $btnForceClean
$btnClearDone = New-ActionButton "CLEAR FINISHED" "#475569"
$btnClearDone.Width = 130
$btnRefreshTasks = New-ActionButton "REFRESH" "#0f766e"
$btnRefreshTasks.Width = 95
$taskButtons.Controls.AddRange(@($btnStopTask, $btnStopAll, $btnForceClean, $btnClearDone, $btnRefreshTasks))
$taskSplit = New-Object System.Windows.Forms.SplitContainer
$taskSplit.Dock = "Fill"
$taskSplit.Orientation = "Horizontal"
$taskSplit.SplitterDistance = 150
$taskSplit.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#e2e8f0")

$activePanel = New-Object System.Windows.Forms.Panel
$activePanel.Dock = "Fill"
$activeTitle = New-Object System.Windows.Forms.Label
$activeTitle.Text = "ACTIVE TASKS - dang cho / dang chay"
$activeTitle.Dock = "Top"
$activeTitle.Height = 24
$activeTitle.Padding = New-Object System.Windows.Forms.Padding(8, 4, 0, 0)
$activeTitle.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$listActiveTasks = New-Object System.Windows.Forms.ListView
$listActiveTasks.Dock = "Fill"
$listActiveTasks.View = "Details"
$listActiveTasks.FullRowSelect = $true
$listActiveTasks.GridLines = $true
$listActiveTasks.HideSelection = $false
[void]$listActiveTasks.Columns.Add("Task", 110)
[void]$listActiveTasks.Columns.Add("Flow", 210)
[void]$listActiveTasks.Columns.Add("Status", 100)
$activePanel.Controls.Add($listActiveTasks)
$activePanel.Controls.Add($activeTitle)
$taskSplit.Panel1.Controls.Add($activePanel)

$historyPanel = New-Object System.Windows.Forms.Panel
$historyPanel.Dock = "Fill"
$historyTitle = New-Object System.Windows.Forms.Label
$historyTitle.Text = "HISTORY - da xong / da dung / loi"
$historyTitle.Dock = "Top"
$historyTitle.Height = 24
$historyTitle.Padding = New-Object System.Windows.Forms.Padding(8, 4, 0, 0)
$historyTitle.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$listHistoryTasks = New-Object System.Windows.Forms.ListView
$listHistoryTasks.Dock = "Fill"
$listHistoryTasks.View = "Details"
$listHistoryTasks.FullRowSelect = $true
$listHistoryTasks.GridLines = $true
$listHistoryTasks.HideSelection = $false
[void]$listHistoryTasks.Columns.Add("Task", 110)
[void]$listHistoryTasks.Columns.Add("Flow", 210)
[void]$listHistoryTasks.Columns.Add("Status", 100)
$historyPanel.Controls.Add($listHistoryTasks)
$historyPanel.Controls.Add($historyTitle)
$taskSplit.Panel2.Controls.Add($historyPanel)

$taskPanel.Controls.Add($taskSplit)
$taskPanel.Controls.Add($taskButtons)
$taskPanel.Controls.Add($taskTitle)
$right.Controls.Add($taskPanel, 0, 1)

$logPanel = New-Object System.Windows.Forms.Panel
$logPanel.Dock = "Fill"
$logPanel.BackColor = [System.Drawing.Color]::White
$logPanel.BorderStyle = "FixedSingle"
$logTitle = New-Object System.Windows.Forms.Label
$logTitle.Text = "LOG - task dang chon"
$logTitle.Dock = "Top"
$logTitle.Height = 28
$logTitle.Padding = New-Object System.Windows.Forms.Padding(8, 6, 0, 0)
$logTitle.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Dock = "Fill"
$txtLog.Multiline = $true
$txtLog.ScrollBars = "Both"
$txtLog.WordWrap = $false
$txtLog.ReadOnly = $true
$txtLog.Font = New-Object System.Drawing.Font("Consolas", 9)
$txtLog.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#0f172a")
$txtLog.ForeColor = [System.Drawing.ColorTranslator]::FromHtml("#e2e8f0")
$logPanel.Controls.Add($txtLog)
$logPanel.Controls.Add($logTitle)
$right.Controls.Add($logPanel, 0, 2)

function New-TaskPayload {
    param(
        [string]$Action,
        [string]$Title
    )
    $envMap = @{
        STC_POPUP_MODE = "auto_default"
        STC_MODE = [string]$comboMode.SelectedItem
        STC_DATE_SCOPE_DAYS = [string]$comboDate.SelectedItem
        STC_DOWNLOAD_CHOICE = ([string]$comboDownload.SelectedItem).Split('|')[0].Trim()
        STC_AUTO_OUTPUT_DEFAULT = "1"
    }
    if (-not [string]::IsNullOrWhiteSpace($txtOutput.Text)) {
        $envMap.STC_OUTPUT_ROOT_CHOICE = $txtOutput.Text.Trim()
        $envMap.STC_AUTO_OUTPUT_DEFAULT = "0"
    }
    return @{
        id = ""
        title = $Title
        action = $Action
        started = (Get-Date).ToString("HH:mm:ss")
        started_at = (Get-Date).ToString("s")
        env = $envMap
        context_preset = "small"
        ocr_input = $txtOcr.Text.Trim()
        ocr_group = $chkGroup.Checked
        ocr_resume = $chkResume.Checked
        backup_note = $txtBackup.Text.Trim()
        backup_mode = $(if ($rbExcel.Checked) { "excel_only" } else { "full" })
    }
}

function Start-WorkerTask {
    param(
        [string]$Action,
        [string]$Title
    )
    $stamp = Get-Date -Format "HHmmss"
    $taskId = "T$stamp-" + ([guid]::NewGuid().ToString("N").Substring(0,4).ToUpperInvariant())
    $payload = New-TaskPayload -Action $Action -Title $Title
    $payload.id = $taskId
    ($payload | ConvertTo-Json -Depth 8) | Set-Content -Path (Get-TaskRequestPath $taskId) -Encoding UTF8
    $meta = @{
        id = $taskId
        title = $Title
        action = $Action
        status = "QUEUED"
        started = $payload.started
        started_at = $payload.started_at
        log_path = (Get-TaskLogPath $taskId)
    }
    Write-TaskMeta -Id $taskId -Data $meta
    Set-Content -Path (Get-TaskLogPath $taskId) -Value ("[{0}] queued" -f $taskId) -Encoding UTF8
    try {
        $psExe = Join-Path $PSHOME "powershell.exe"
        $argLine = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Worker -TaskId "{1}"' -f $ScriptPath, $taskId
        $proc = Start-Process -FilePath $psExe -ArgumentList $argLine -WindowStyle Hidden -PassThru
        Add-Content -Path (Get-TaskLogPath $taskId) -Value ("[spawned] pid={0}" -f $proc.Id) -Encoding UTF8
    }
    catch {
        $meta.status = "ERROR"
        $meta.error = "Worker spawn failed: $($_.Exception.Message)"
        Write-TaskMeta -Id $taskId -Data $meta
        Add-Content -Path (Get-TaskLogPath $taskId) -Value ("[error] " + $meta.error) -Encoding UTF8
        throw
    }
}

function Get-TaskMetaItems {
    $items = @()
    $metaFiles = Get-ChildItem -Path $TaskDir -Filter "*.json" -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike "*.request.json" }
    foreach ($file in $metaFiles) {
        try {
            $items += ,(Get-Content -Path $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json)
        }
        catch {}
    }
    return $items
}

function Find-ActiveTaskByAction {
    param([string]$Action)
    foreach ($meta in (Get-TaskMetaItems)) {
        if ((Get-ObjectText -Object $meta -Name "action") -ne $Action) { continue }
        if ((Get-ObjectText -Object $meta -Name "status") -in @("QUEUED", "RUNNING")) {
            return $meta
        }
    }
    return $null
}

function Start-GuardedTask {
    param(
        [string]$Action,
        [string]$Title
    )
    if ($Action -in @("run-hidden", "run-watch", "prepare")) {
        $runnerPid = Get-ActiveRuntimePid
        if ($runnerPid -gt 0) {
            $monitorPid = Get-ActiveMonitorPid
            $txtLog.Text = "Project runtime already active.`r`nRunner PID: $runnerPid`r`nMonitor PID: $(if ($monitorPid -gt 0) { $monitorPid } else { 'none' })`r`nStop the current runtime first before starting another run/watch."
            Refresh-TaskList -Force
            return
        }
    }
    $existing = Find-ActiveTaskByAction -Action $Action
    if ($existing) {
        $id = Get-ObjectText -Object $existing -Name "id"
        $existingStatus = Get-ObjectText -Object $existing -Name "status"
        $txtLog.Text = "Task already active: $id`r`nAction: $Action`r`nStatus: $existingStatus`r`nUse STOP SELECTED or STOP ALL RUNNING first if you want a fresh lane."
        Select-TaskById -TaskId $id
        return
    }
    Start-WorkerTask -Action $Action -Title $Title
}

function Start-SelectedRunLane {
    $selected = [string]$comboRun.SelectedItem
    if ($selected.StartsWith("run-hidden")) { Start-GuardedTask -Action "run-hidden" -Title "Run hidden" }
    elseif ($selected.StartsWith("run-watch")) { Start-GuardedTask -Action "run-watch" -Title "Run watch" }
    elseif ($selected.StartsWith("prepare")) { Start-GuardedTask -Action "prepare" -Title "Prepare env" }
    elseif ($selected.StartsWith("docs")) { Start-WorkerTask -Action "docs" -Title "Open docs" }
    elseif ($selected.StartsWith("context")) { Start-WorkerTask -Action "context" -Title "Build context" }
    Refresh-TaskList
}

function Start-SelectedOcrLane {
    $selected = [string]$comboOcr.SelectedItem
    if ($selected.StartsWith("ocr-core")) { Start-WorkerTask -Action "ocr-core" -Title "OCR core" }
    elseif ($selected.StartsWith("ocr-advanced")) { Start-WorkerTask -Action "ocr-advanced" -Title "OCR advanced" }
    elseif ($selected.StartsWith("ocr-scan")) { Start-WorkerTask -Action "ocr-scan" -Title "OCR scan" }
    Refresh-TaskList
}

function Start-SelectedBackupLane {
    Start-WorkerTask -Action "backup" -Title $(if ($rbExcel.Checked) { "Backup Excel" } else { "Backup Full" })
    Refresh-TaskList
}

function Get-SelectedTaskMeta {
    $id = Get-SelectedTaskId
    if (-not $id) { return $null }
    $metaPath = Get-TaskMetaPath $id
    if (-not (Test-Path $metaPath)) { return $null }
    try {
        return Get-Content -Path $metaPath -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    catch {
        return $null
    }
}

function Get-SelectedTaskId {
    if ($listActiveTasks.SelectedItems.Count -gt 0) {
        return [string]$listActiveTasks.SelectedItems[0].Text
    }
    if ($listHistoryTasks.SelectedItems.Count -gt 0) {
        return [string]$listHistoryTasks.SelectedItems[0].Text
    }
    return $null
}

function Select-TaskById {
    param([string]$TaskId)
    foreach ($listView in @($listActiveTasks, $listHistoryTasks)) {
        foreach ($item in $listView.Items) {
            if ($item.Text -eq $TaskId) {
                $item.Selected = $true
                $item.EnsureVisible()
                return
            }
        }
    }
}

function Stop-SelectedTask {
    $meta = Get-SelectedTaskMeta
    if (-not $meta) { return }
    $id = Get-ObjectText -Object $meta -Name "id"
    $pidValue = 0
    try { $pidValue = [int](Get-ObjectValue -Object $meta -Name "pid" -Default 0) } catch { $pidValue = 0 }
    if ($pidValue -gt 0) {
        try {
            $null = & taskkill.exe /PID $pidValue /T /F 2>&1
            Add-Content -Path (Get-TaskLogPath $id) -Value ("[killed] pid={0}" -f $pidValue) -Encoding UTF8
        }
        catch {
            Add-Content -Path (Get-TaskLogPath $id) -Value ("[warn] taskkill failed: " + $_.Exception.Message) -Encoding UTF8
        }
    } else {
        Add-Content -Path (Get-TaskLogPath $id) -Value "[stopped] queued task marked as stopped before worker pid was recorded" -Encoding UTF8
    }
    Set-MetaValue -Meta $meta -Name "status" -Value "STOPPED"
    Set-MetaValue -Meta $meta -Name "stopped_at" -Value (Get-Date).ToString("s")
    Write-TaskMeta -Id $id -Data $meta
    Refresh-TaskList -Force
}

function Stop-AllRunningTasks {
    foreach ($meta in (Get-TaskMetaItems)) {
        if ((Get-ObjectText -Object $meta -Name "status") -notin @("QUEUED", "RUNNING")) { continue }
        $id = Get-ObjectText -Object $meta -Name "id"
        $pidValue = 0
        try { $pidValue = [int](Get-ObjectValue -Object $meta -Name "pid" -Default 0) } catch { $pidValue = 0 }
        if ($pidValue -gt 0) {
            try {
                $null = & taskkill.exe /PID $pidValue /T /F 2>&1
                Add-Content -Path (Get-TaskLogPath $id) -Value ("[killed-all] pid={0}" -f $pidValue) -Encoding UTF8
            }
            catch {
                Add-Content -Path (Get-TaskLogPath $id) -Value ("[warn] taskkill-all failed: " + $_.Exception.Message) -Encoding UTF8
            }
        }
        Set-MetaValue -Meta $meta -Name "status" -Value "STOPPED"
        Set-MetaValue -Meta $meta -Name "stopped_at" -Value (Get-Date).ToString("s")
        Write-TaskMeta -Id $id -Data $meta
    }
    $runnerPid = Get-ActiveRuntimePid
    if ($runnerPid -gt 0) {
        try { $null = & taskkill.exe /PID $runnerPid /T /F 2>&1 } catch {}
    }
    $monitorPid = Get-ActiveMonitorPid
    if ($monitorPid -gt 0) {
        try { $null = & taskkill.exe /PID $monitorPid /T /F 2>&1 } catch {}
    }
    foreach ($lockPath in @($RunnerLockPath, $MonitorLockPath)) {
        if (Test-Path $lockPath) {
            Remove-Item -LiteralPath $lockPath -Force -ErrorAction SilentlyContinue
        }
    }
    Refresh-TaskList -Force
}

function Force-CleanRuntime {
    $targetPids = New-Object System.Collections.Generic.List[int]

    foreach ($pidCandidate in @((Get-ActiveRuntimePid), (Get-ActiveMonitorPid))) {
        try {
            $pidValue = [int]$pidCandidate
        }
        catch {
            $pidValue = 0
        }
        if ($pidValue -gt 0 -and -not $targetPids.Contains($pidValue)) {
            [void]$targetPids.Add($pidValue)
        }
    }

    foreach ($meta in (Get-TaskMetaItems)) {
        $pidValue = 0
        try { $pidValue = [int](Get-ObjectValue -Object $meta -Name "pid" -Default 0) } catch { $pidValue = 0 }
        if ($pidValue -gt 0 -and -not $targetPids.Contains($pidValue)) {
            [void]$targetPids.Add($pidValue)
        }
    }

    $killed = New-Object System.Collections.Generic.List[string]
    $failed = New-Object System.Collections.Generic.List[string]

    foreach ($pidValue in ($targetPids | Sort-Object -Unique -Descending)) {
        try {
            $null = & taskkill.exe /PID $pidValue /T /F 2>&1
            [void]$killed.Add([string]$pidValue)
        }
        catch {
            [void]$failed.Add(("{0}: {1}" -f $pidValue, $_.Exception.Message))
        }
    }

    foreach ($lockPath in @($RunnerLockPath, $MonitorLockPath)) {
        if (Test-Path $lockPath) {
            Remove-Item -LiteralPath $lockPath -Force -ErrorAction SilentlyContinue
        }
    }

    foreach ($meta in (Get-TaskMetaItems)) {
        if ((Get-ObjectText -Object $meta -Name "status") -in @("DONE", "ERROR", "STOPPED")) { continue }
        Set-MetaValue -Meta $meta -Name "status" -Value "STOPPED"
        Set-MetaValue -Meta $meta -Name "stopped_at" -Value (Get-Date).ToString("s")
        Set-MetaValue -Meta $meta -Name "error" -Value "Force clean runtime"
        $metaId = Get-ObjectText -Object $meta -Name "id"
        Write-TaskMeta -Id $metaId -Data $meta
        $logPath = Get-TaskLogPath $metaId
        if (Test-Path $logPath) {
            Add-Content -Path $logPath -Value "[force-clean] runtime forcibly stopped and locks cleared" -Encoding UTF8
        }
    }

    $summary = @()
    $killedItems = @($killed)
    $failedItems = @($failed)
    $summary += "FORCE CLEAN complete."
    $summary += "Killed PIDs: $(if ($killedItems.Count -gt 0) { ($killedItems -join ', ') } else { 'none' })"
    $summary += "Failed PIDs: $(if ($failedItems.Count -gt 0) { ($failedItems -join ' | ') } else { 'none' })"
    $summary += "Locks cleared: runner + monitor"
    $txtLog.Text = ($summary -join "`r`n")
    Set-ForceCleanHighlight $false
    $script:LastTaskDigest = ""
    Refresh-TaskList -Force
}

function Clear-FinishedTasks {
    $metaFiles = Get-ChildItem -Path $TaskDir -Filter "*.json" -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike "*.request.json" }
    foreach ($file in $metaFiles) {
        try {
            $meta = Get-Content -Path $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
        }
        catch {
            continue
        }
        if ((Get-ObjectText -Object $meta -Name "status") -notin @("DONE", "ERROR", "STOPPED")) { continue }
        $id = Get-ObjectText -Object $meta -Name "id"
        foreach ($path in @((Get-TaskMetaPath $id), (Get-TaskRequestPath $id), (Get-TaskLogPath $id))) {
            if (Test-Path $path) {
                Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
            }
        }
    }
    $script:LastTaskDigest = ""
    Refresh-TaskList -Force
}

function Repair-StaleTaskMeta {
    param([pscustomobject]$Meta)
    if (-not $Meta) { return $Meta }
    $status = Get-ObjectText -Object $Meta -Name "status"
    if ($status -notin @("RUNNING", "QUEUED")) { return $Meta }
    $pidValue = 0
    try { $pidValue = [int](Get-ObjectValue -Object $Meta -Name "pid" -Default 0) } catch { $pidValue = 0 }
    if ($status -eq "QUEUED") {
        $requestPath = Get-TaskRequestPath (Get-ObjectText -Object $Meta -Name "id")
        $ageSeconds = 0
        if (Test-Path $requestPath) {
            $ageSeconds = [int]((Get-Date) - (Get-Item -LiteralPath $requestPath).LastWriteTime).TotalSeconds
        }
        if ($ageSeconds -gt 20 -and $pidValue -le 0) {
            Set-MetaValue -Meta $Meta -Name "status" -Value "STOPPED"
            Set-MetaValue -Meta $Meta -Name "error" -Value "Queued too long without worker spawn"
            Write-TaskMeta -Id (Get-ObjectText -Object $Meta -Name "id") -Data $Meta
        }
        return $Meta
    }
    if ($pidValue -le 0) {
        Set-MetaValue -Meta $Meta -Name "status" -Value "STOPPED"
        Set-MetaValue -Meta $Meta -Name "error" -Value "Worker pid missing"
        Write-TaskMeta -Id (Get-ObjectText -Object $Meta -Name "id") -Data $Meta
        return $Meta
    }
    $proc = Get-Process -Id $pidValue -ErrorAction SilentlyContinue
    if (-not $proc) {
        Set-MetaValue -Meta $Meta -Name "status" -Value "STOPPED"
        Set-MetaValue -Meta $Meta -Name "error" -Value "Worker process ended"
        Write-TaskMeta -Id (Get-ObjectText -Object $Meta -Name "id") -Data $Meta
    }
    return $Meta
}

function Refresh-TaskList {
    param([switch]$Force)
    $venvReady = if (Test-Path (Join-Path $RootDir ".venv\Scripts\python.exe")) { "ready" } else { "missing" }
    $runnerPid = Get-ActiveRuntimePid
    $monitorPid = Get-ActiveMonitorPid
    $runtimeState = if ($runnerPid -gt 0) { "active pid=$runnerPid" } else { $venvReady }
    $monitorState = if ($monitorPid -gt 0) { "monitor pid=$monitorPid" } else { "monitor none" }
    $liveProgress = Get-LiveProgressText
    $statusLabel.Text = "Runtime: $runtimeState | $monitorState | Config: $(if (Test-Path $ConfigPath) { 'ready' } else { 'missing' }) | Checkpoint: $(if (Test-Path $CheckpointPath) { 'found' } else { 'none' })"
    if ($liveProgress) {
        $statusLabel.Text += " | Live: $liveProgress"
    }
    $runtimeAlive = ($runnerPid -gt 0)
    Set-ForceCleanHighlight $runtimeAlive
    if ($runtimeAlive -and (-not $script:LastRuntimeWarningPid -or $script:LastRuntimeWarningPid -ne $runnerPid)) {
        $txtLog.Text = "Runtime dang ton tai tu truoc.`r`nRunner PID: $runnerPid`r`nMonitor PID: $(if ($monitorPid -gt 0) { $monitorPid } else { 'none' })`r`nLive: $(if ($liveProgress) { $liveProgress } else { 'no snapshot yet' })`r`nNeu may dang nang hoac khong kiem soat duoc, bam FORCE CLEAN RUNTIME."
        $script:LastRuntimeWarningPid = $runnerPid
    }
    elseif (-not $runtimeAlive) {
        $script:LastRuntimeWarningPid = 0
    }
    $selectedId = Get-SelectedTaskId
    $metaFiles = @(Get-ChildItem -Path $TaskDir -Filter "*.json" -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike "*.request.json" } | Sort-Object LastWriteTime -Descending)
    $taskDigest = if ($metaFiles.Count -gt 0) {
        $latestTicks = ($metaFiles | Measure-Object -Property LastWriteTimeUtc -Maximum).Maximum.Ticks
        "$($metaFiles.Count):$latestTicks"
    }
    else {
        "0:0"
    }
    if (-not $Force -and $taskDigest -eq $script:LastTaskDigest) {
        Refresh-SelectedTaskLog
        return
    }
    $script:LastTaskDigest = $taskDigest
    $listActiveTasks.BeginUpdate()
    $listHistoryTasks.BeginUpdate()
    $listActiveTasks.Items.Clear()
    $listHistoryTasks.Items.Clear()
    try {
        $activeCount = 0
        $historyCount = 0
        foreach ($file in $metaFiles) {
            try {
                $meta = Get-Content -Path $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            } catch { continue }
            $meta = Repair-StaleTaskMeta $meta
            $metaId = Get-ObjectText -Object $meta -Name "id"
            $metaTitle = Get-ObjectText -Object $meta -Name "title"
            $metaStatus = Get-ObjectText -Object $meta -Name "status"
            $item = New-Object System.Windows.Forms.ListViewItem($metaId)
            [void]$item.SubItems.Add($metaTitle)
            [void]$item.SubItems.Add($metaStatus)
            $isActive = ($metaStatus -in @("QUEUED", "RUNNING"))
            switch ($metaStatus) {
                "RUNNING" { $item.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#dbeafe") }
                "DONE" { $item.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#dcfce7") }
                "ERROR" { $item.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#fee2e2") }
                "STOPPED" { $item.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#e5e7eb") }
                default { $item.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#fff7cc") }
            }
            if ($isActive) {
                [void]$listActiveTasks.Items.Add($item)
                $activeCount += 1
            }
            else {
                [void]$listHistoryTasks.Items.Add($item)
                $historyCount += 1
            }
            if ($selectedId -and $selectedId -eq $metaId) {
                $item.Selected = $true
            }
        }
        $activeTitle.Text = "ACTIVE TASKS - $activeCount"
        $historyTitle.Text = "HISTORY - $historyCount"
    }
    finally {
        $listActiveTasks.EndUpdate()
        $listHistoryTasks.EndUpdate()
    }
    if (-not (Get-SelectedTaskId) -and $listActiveTasks.Items.Count -gt 0) {
        $listActiveTasks.Items[0].Selected = $true
    }
    elseif (-not (Get-SelectedTaskId) -and $listHistoryTasks.Items.Count -gt 0) {
        $listHistoryTasks.Items[0].Selected = $true
    }
    Refresh-SelectedTaskLog -Force:$Force
}

function Refresh-SelectedTaskLog {
    param([switch]$Force)
    $id = Get-SelectedTaskId
    if ($id) {
        $logPath = Get-TaskLogPath $id
        if (Test-Path $logPath) {
            $logItem = Get-Item -LiteralPath $logPath -ErrorAction SilentlyContinue
            $logTicks = if ($logItem) { $logItem.LastWriteTimeUtc.Ticks } else { 0 }
            if (-not $Force -and $id -eq $script:LastSelectedTaskId -and $logTicks -eq $script:LastLogTicks) {
                return
            }
            $txtLog.Text = Get-Content -Path $logPath -Raw -Encoding UTF8
            $script:LastSelectedTaskId = $id
            $script:LastLogTicks = $logTicks
        } else {
            $txtLog.Text = "No log yet for $id"
            $script:LastSelectedTaskId = $id
            $script:LastLogTicks = 0
        }
    } else {
        $txtLog.Text = "No task selected."
        $script:LastSelectedTaskId = ""
        $script:LastLogTicks = 0
    }
}

$btnBrowseOutput.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($dlg.ShowDialog() -eq "OK") { $txtOutput.Text = $dlg.SelectedPath }
})

$btnBrowseOcr.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($dlg.ShowDialog() -eq "OK") { $txtOcr.Text = $dlg.SelectedPath }
})

$btnRun.Add_Click({
    Start-SelectedRunLane
})

$btnBackup.Add_Click({
    Start-SelectedBackupLane
})

$btnOcr.Add_Click({
    Start-SelectedOcrLane
})

$btnStopTask.Add_Click({
    Stop-SelectedTask
})

$btnStopAll.Add_Click({
    Stop-AllRunningTasks
})

$btnForceClean.Add_Click({
    Force-CleanRuntime
})

$btnClearDone.Add_Click({
    Clear-FinishedTasks
})

$btnRefreshTasks.Add_Click({
    Refresh-TaskList -Force
})

$listActiveTasks.Add_SelectedIndexChanged({
    if ($listActiveTasks.SelectedItems.Count -gt 0) { $listHistoryTasks.SelectedItems.Clear() }
    Refresh-SelectedTaskLog -Force
})

$listHistoryTasks.Add_SelectedIndexChanged({
    if ($listHistoryTasks.SelectedItems.Count -gt 0) { $listActiveTasks.SelectedItems.Clear() }
    Refresh-SelectedTaskLog -Force
})

$form.Add_KeyDown({
    param($sender, $event)
    if ($event.KeyCode -ne [System.Windows.Forms.Keys]::Enter) { return }
    $active = $form.ActiveControl
    if ($active -eq $comboOcr -or $active -eq $txtOcr -or $active -eq $chkGroup -or $active -eq $chkResume) {
        Start-SelectedOcrLane
    }
    elseif ($active -eq $txtBackup -or $active -eq $rbFull -or $active -eq $rbExcel) {
        Start-SelectedBackupLane
    }
    elseif ($active -eq $listActiveTasks -or $active -eq $listHistoryTasks -or $active -eq $txtLog) {
        Refresh-SelectedTaskLog -Force
    }
    else {
        Start-SelectedRunLane
    }
    $event.SuppressKeyPress = $true
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 3000
$timer.Add_Tick({ Refresh-TaskList })
$timer.Start()

Refresh-TaskList -Force
[void]$form.ShowDialog()
