Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version 2.0
$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$configPath = Join-Path $scriptRoot "pack-and-go-config.json"
$macroConfigPath = Join-Path $scriptRoot "pack-and-go-macro-config.txt"
$exporterPath = Join-Path $scriptRoot "Export-PackAndGoDrawings.ps1"
$logsRoot = Join-Path $scriptRoot "logs"
$appCrashLogPath = Join-Path $logsRoot "app_crash.log"
$script:currentExporterProcess = $null

function Write-AppCrashLog {
    param([string]$Message)

    try {
        if (-not (Test-Path -LiteralPath $logsRoot)) {
            New-Item -ItemType Directory -Path $logsRoot | Out-Null
        }

        @(
            "[$([DateTime]::Now.ToString('s'))]"
            $Message
            ""
        ) | Add-Content -Path $appCrashLogPath -Encoding UTF8
    }
    catch {
    }
}

[System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::CatchException)
[System.Windows.Forms.Application]::add_ThreadException({
    param($sender, $eventArgs)
    Write-AppCrashLog $eventArgs.Exception.ToString()
    [System.Windows.Forms.MessageBox]::Show($eventArgs.Exception.Message, "Exporter app error", "OK", "Error") | Out-Null
})
[AppDomain]::CurrentDomain.add_UnhandledException({
    param($sender, $eventArgs)
    Write-AppCrashLog $eventArgs.ExceptionObject.ToString()
})

function Get-DefaultConfig {
    [pscustomobject]@{
        CreatePackAndGoFirst = $false
        TopAssemblyPath = ""
        PackAndGoFolder = "C:\Con-Tek PDM Vault\Projects\3172 Greenheck - Additional Module\Solidworks"
        OutputFolder = "U:\JOB MISC\3154\Final Drawings"
        LogFolder = ".\logs"
        OverwriteExistingPdfs = $true
        SkipUpToDatePdfs = $true
        OpenSolidWorksVisible = $true
        FlattenPackAndGo = $true
        IncludeToolboxComponents = $false
        IdleTimeoutMinutes = 10
        CreateMasterPdf = $true
        PythonExecutable = Join-Path $env:USERPROFILE ".cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
        UsePowerShellFallback = $false
    }
}

function Read-Config {
    $defaults = Get-DefaultConfig

    if (Test-Path -LiteralPath $configPath) {
        $loaded = Get-Content -Raw -Path $configPath | ConvertFrom-Json
        foreach ($property in $defaults.PSObject.Properties) {
            if (-not $loaded.PSObject.Properties[$property.Name]) {
                $loaded | Add-Member -MemberType NoteProperty -Name $property.Name -Value $property.Value
            }
        }

        return $loaded
    }

    return $defaults
}

function Save-Config {
    param([pscustomobject]$Config)

    $Config |
        ConvertTo-Json -Depth 5 |
        Set-Content -Path $configPath -Encoding UTF8

    @(
        "CreatePackAndGoFirst=$($Config.CreatePackAndGoFirst)"
        "TopAssemblyPath=$($Config.TopAssemblyPath)"
        "PackAndGoFolder=$($Config.PackAndGoFolder)"
        "OutputFolder=$($Config.OutputFolder)"
        "OverwriteExistingPdfs=$($Config.OverwriteExistingPdfs)"
        "SkipUpToDatePdfs=$($Config.SkipUpToDatePdfs)"
        "IncludeToolboxComponents=$($Config.IncludeToolboxComponents)"
        "IdleTimeoutMinutes=$($Config.IdleTimeoutMinutes)"
        "CreateMasterPdf=$($Config.CreateMasterPdf)"
        "UsePowerShellFallback=$($Config.UsePowerShellFallback)"
    ) | Set-Content -Path $macroConfigPath -Encoding ASCII
}

function Add-Label {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$Text,
        [int]$X,
        [int]$Y
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Location = New-Object System.Drawing.Point($X, $Y)
    $label.Size = New-Object System.Drawing.Size(150, 22)
    $label.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $Parent.Controls.Add($label)
    return $label
}

function Add-TextBox {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$Text,
        [int]$X,
        [int]$Y,
        [int]$Width
    )

    $box = New-Object System.Windows.Forms.TextBox
    $box.Text = $Text
    $box.Location = New-Object System.Drawing.Point($X, $Y)
    $box.Size = New-Object System.Drawing.Size($Width, 24)
    $box.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $Parent.Controls.Add($box)
    return $box
}

function Add-Button {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$Text,
        [int]$X,
        [int]$Y,
        [int]$Width
    )

    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Text
    $button.Location = New-Object System.Drawing.Point($X, $Y)
    $button.Size = New-Object System.Drawing.Size($Width, 28)
    $button.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $Parent.Controls.Add($button)
    return $button
}

function Append-Log {
    param(
        [System.Windows.Forms.TextBox]$LogBox,
        [string]$Text
    )

    $LogBox.AppendText($Text + [Environment]::NewLine)
}

function Process-OutputLine {
    param(
        [string]$Line,
        [System.Windows.Forms.TextBox]$LogBox,
        [System.Windows.Forms.ProgressBar]$ProgressBar,
        [System.Windows.Forms.Label]$ProgressLabel,
        [System.Windows.Forms.Label]$StatusLabel
    )

    if ($Line -match '^EXPORT_STAGE\|(.*)$') {
        $stage = $matches[1]
        $StatusLabel.Text = $stage
        $StatusLabel.Refresh()
        Append-Log $LogBox $stage
        return
    }

    if ($Line -match '^PROGRESS_DONE\|(.*)$') {
        if ($ProgressBar.Maximum -gt 0) {
            $ProgressBar.Value = $ProgressBar.Maximum
            $ProgressLabel.Text = "$($ProgressBar.Maximum) / $($ProgressBar.Maximum) complete, 0 left"
            $ProgressLabel.Refresh()
        }

        Append-Log $LogBox $matches[1]
        return
    }

    if ($Line -match '^PROGRESS\|(\d+)\|(\d+)\|(\d+)\|([^|]*)\|(.*)$') {
        $current = [int]$matches[1]
        $total = [int]$matches[2]
        $remaining = [int]$matches[3]
        $status = $matches[4]
        $fileName = $matches[5]

        if ($total -gt 0) {
            $ProgressBar.Maximum = $total
            $ProgressBar.Value = [Math]::Min($current, $total)
            $ProgressLabel.Text = "$current / $total complete, $remaining left"
            $ProgressLabel.Refresh()
            $StatusLabel.Text = "Exporting drawings..."
            $StatusLabel.Refresh()
        }

        Append-Log $LogBox "$status $fileName"
        return
    }

    if ($Line -match '^Found (\d+) drawing') {
        $total = [int]$matches[1]
        $ProgressBar.Minimum = 0
        $ProgressBar.Maximum = [Math]::Max(1, $total)
        $ProgressBar.Value = 0
        $ProgressLabel.Text = "0 / $total complete, $total left"
        $ProgressLabel.Refresh()
    }

    Append-Log $LogBox $Line
}

function Read-CompletedLine {
    param([System.Threading.Tasks.Task[string]]$Task)

    if ($null -eq $Task -or -not $Task.IsCompleted) {
        return $null
    }

    return $Task.Result
}

function Select-Folder {
    param(
        [string]$Description,
        [string]$SelectedPath
    )

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Description
    if ($SelectedPath -and (Test-Path -LiteralPath $SelectedPath)) {
        $dialog.SelectedPath = $SelectedPath
    }

    if ($dialog.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.SelectedPath
    }

    return $null
}

function Select-AssemblyFile {
    param([string]$SelectedPath)

    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = "Select the top assembly"
    $dialog.Filter = "SolidWorks Assemblies (*.sldasm)|*.sldasm|SolidWorks Parts (*.sldprt)|*.sldprt|SolidWorks Models (*.sldasm;*.sldprt)|*.sldasm;*.sldprt|All files (*.*)|*.*"
    if ($SelectedPath -and (Test-Path -LiteralPath $SelectedPath)) {
        $dialog.InitialDirectory = Split-Path -Parent $SelectedPath
        $dialog.FileName = Split-Path -Leaf $SelectedPath
    }

    if ($dialog.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.FileName
    }

    return $null
}

$config = Read-Config

$form = New-Object System.Windows.Forms.Form
$form.Text = "Pack and Go Drawing PDF Exporter"
$form.StartPosition = "CenterScreen"
$form.Size = New-Object System.Drawing.Size(900, 650)
$form.MinimumSize = New-Object System.Drawing.Size(820, 610)
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$form.Add_FormClosing({
    param($sender, $eventArgs)

    if ($script:currentExporterProcess -and -not $script:currentExporterProcess.HasExited) {
        $answer = [System.Windows.Forms.MessageBox]::Show(
            $form,
            "An export is still running. Stop it and close the app?",
            "Export running",
            "YesNo",
            "Warning")

        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) {
            $eventArgs.Cancel = $true
            return
        }

        try {
            $script:currentExporterProcess.Kill()
        }
        catch {
            Write-AppCrashLog "Could not stop exporter process during app close: $($_.Exception.ToString())"
        }
    }
})

$createPackAndGo = New-Object System.Windows.Forms.CheckBox
$createPackAndGo.Text = "Create Pack and Go from top assembly first"
$createPackAndGo.Checked = [bool]$config.CreatePackAndGoFirst
$createPackAndGo.Location = New-Object System.Drawing.Point(170, 22)
$createPackAndGo.Size = New-Object System.Drawing.Size(310, 24)
$form.Controls.Add($createPackAndGo)

Add-Label $form "Top assembly" 18 62 | Out-Null
$topAssemblyBox = Add-TextBox $form $config.TopAssemblyPath 170 60 590
$browseTopAssemblyButton = Add-Button $form "Browse..." 775 58 88

Add-Label $form "Pack and Go folder" 18 106 | Out-Null
$packFolderBox = Add-TextBox $form $config.PackAndGoFolder 170 104 590
$browsePackFolderButton = Add-Button $form "Browse..." 775 102 88

Add-Label $form "PDF output folder" 18 150 | Out-Null
$outputBox = Add-TextBox $form $config.OutputFolder 170 148 590
$browseOutputButton = Add-Button $form "Browse..." 775 146 88

$overwriteExisting = New-Object System.Windows.Forms.CheckBox
$overwriteExisting.Text = "Overwrite existing PDFs"
$overwriteExisting.Checked = [bool]$config.OverwriteExistingPdfs
$overwriteExisting.Location = New-Object System.Drawing.Point(170, 190)
$overwriteExisting.Size = New-Object System.Drawing.Size(180, 24)
$form.Controls.Add($overwriteExisting)

$showSolidWorks = New-Object System.Windows.Forms.CheckBox
$showSolidWorks.Text = "Show SolidWorks while exporting"
$showSolidWorks.Checked = [bool]$config.OpenSolidWorksVisible
$showSolidWorks.Location = New-Object System.Drawing.Point(360, 190)
$showSolidWorks.Size = New-Object System.Drawing.Size(230, 24)
$form.Controls.Add($showSolidWorks)

$dryRun = New-Object System.Windows.Forms.CheckBox
$dryRun.Text = "Dry run only"
$dryRun.Checked = $true
$dryRun.Location = New-Object System.Drawing.Point(600, 190)
$dryRun.Size = New-Object System.Drawing.Size(120, 24)
$form.Controls.Add($dryRun)

$skipUpToDate = New-Object System.Windows.Forms.CheckBox
$skipUpToDate.Text = "Skip up-to-date PDFs"
$skipUpToDate.Checked = [bool]$config.SkipUpToDatePdfs
$skipUpToDate.Location = New-Object System.Drawing.Point(170, 220)
$skipUpToDate.Size = New-Object System.Drawing.Size(180, 24)
$form.Controls.Add($skipUpToDate)

$flattenPackAndGo = New-Object System.Windows.Forms.CheckBox
$flattenPackAndGo.Text = "Flatten Pack and Go folder"
$flattenPackAndGo.Checked = [bool]$config.FlattenPackAndGo
$flattenPackAndGo.Location = New-Object System.Drawing.Point(360, 220)
$flattenPackAndGo.Size = New-Object System.Drawing.Size(210, 24)
$form.Controls.Add($flattenPackAndGo)

$includeToolbox = New-Object System.Windows.Forms.CheckBox
$includeToolbox.Text = "Include Toolbox components"
$includeToolbox.Checked = [bool]$config.IncludeToolboxComponents
$includeToolbox.Location = New-Object System.Drawing.Point(580, 220)
$includeToolbox.Size = New-Object System.Drawing.Size(210, 24)
$form.Controls.Add($includeToolbox)

$runButton = New-Object System.Windows.Forms.Button
$runButton.Text = "Run"
$runButton.Location = New-Object System.Drawing.Point(170, 262)
$runButton.Size = New-Object System.Drawing.Size(100, 34)
$form.Controls.Add($runButton)

$saveButton = New-Object System.Windows.Forms.Button
$saveButton.Text = "Save Config"
$saveButton.Location = New-Object System.Drawing.Point(280, 262)
$saveButton.Size = New-Object System.Drawing.Size(110, 34)
$form.Controls.Add($saveButton)

$openOutputButton = New-Object System.Windows.Forms.Button
$openOutputButton.Text = "Open Output"
$openOutputButton.Location = New-Object System.Drawing.Point(400, 262)
$openOutputButton.Size = New-Object System.Drawing.Size(110, 34)
$form.Controls.Add($openOutputButton)

$openLogsButton = New-Object System.Windows.Forms.Button
$openLogsButton.Text = "Open Logs"
$openLogsButton.Location = New-Object System.Drawing.Point(520, 262)
$openLogsButton.Size = New-Object System.Drawing.Size(100, 34)
$form.Controls.Add($openLogsButton)

$openMacroButton = New-Object System.Windows.Forms.Button
$openMacroButton.Text = "Open Macro"
$openMacroButton.Location = New-Object System.Drawing.Point(630, 262)
$openMacroButton.Size = New-Object System.Drawing.Size(100, 34)
$form.Controls.Add($openMacroButton)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = "Ready"
$statusLabel.Location = New-Object System.Drawing.Point(18, 318)
$statusLabel.Size = New-Object System.Drawing.Size(845, 22)
$statusLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($statusLabel)

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(18, 346)
$progressBar.Size = New-Object System.Drawing.Size(660, 22)
$progressBar.Minimum = 0
$progressBar.Maximum = 1
$progressBar.Value = 0
$progressBar.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($progressBar)

$progressLabel = New-Object System.Windows.Forms.Label
$progressLabel.Text = "0 / 0 complete, 0 left"
$progressLabel.Location = New-Object System.Drawing.Point(690, 346)
$progressLabel.Size = New-Object System.Drawing.Size(173, 22)
$progressLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$progressLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($progressLabel)

$logBox = New-Object System.Windows.Forms.TextBox
$logBox.Multiline = $true
$logBox.ScrollBars = "Vertical"
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(18, 378)
$logBox.Size = New-Object System.Drawing.Size(845, 220)
$logBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$logBox.Font = New-Object System.Drawing.Font("Consolas", 9)
$form.Controls.Add($logBox)

function Build-ConfigFromForm {
    [pscustomobject]@{
        CreatePackAndGoFirst = $createPackAndGo.Checked
        TopAssemblyPath = $topAssemblyBox.Text.Trim()
        PackAndGoFolder = $packFolderBox.Text.Trim()
        OutputFolder = $outputBox.Text.Trim()
        LogFolder = ".\logs"
        OverwriteExistingPdfs = $overwriteExisting.Checked
        SkipUpToDatePdfs = $skipUpToDate.Checked
        OpenSolidWorksVisible = $showSolidWorks.Checked
        FlattenPackAndGo = $flattenPackAndGo.Checked
        IncludeToolboxComponents = $includeToolbox.Checked
        IdleTimeoutMinutes = [int]$config.IdleTimeoutMinutes
        CreateMasterPdf = [bool]$config.CreateMasterPdf
        PythonExecutable = [string]$config.PythonExecutable
        UsePowerShellFallback = [bool]$config.UsePowerShellFallback
    }
}

$browseTopAssemblyButton.Add_Click({
    $selected = Select-AssemblyFile $topAssemblyBox.Text
    if ($selected) {
        $topAssemblyBox.Text = $selected
    }
})

$browsePackFolderButton.Add_Click({
    $selected = Select-Folder "Select the Pack and Go folder" $packFolderBox.Text
    if ($selected) {
        $packFolderBox.Text = $selected
    }
})

$browseOutputButton.Add_Click({
    $selected = Select-Folder "Select the PDF output folder" $outputBox.Text
    if ($selected) {
        $outputBox.Text = $selected
    }
})

$saveButton.Add_Click({
    try {
        Save-Config (Build-ConfigFromForm)
        $statusLabel.Text = "Saved config to $configPath"
        Append-Log $logBox "Saved config to $configPath"
        Append-Log $logBox "Saved macro config to $macroConfigPath"
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, "Save failed", "OK", "Error") | Out-Null
    }
})

$openOutputButton.Add_Click({
    if (Test-Path -LiteralPath $outputBox.Text) {
        Start-Process explorer.exe -ArgumentList "`"$($outputBox.Text)`""
    }
})

$openLogsButton.Add_Click({
    $logFolder = Join-Path $scriptRoot "logs"
    if (Test-Path -LiteralPath $logFolder) {
        Start-Process explorer.exe -ArgumentList "`"$logFolder`""
    }
})

$openMacroButton.Add_Click({
    $macroPath = Join-Path $scriptRoot "PackAndGoPdfExporter.bas"
    if (Test-Path -LiteralPath $macroPath) {
        Start-Process notepad.exe -ArgumentList "`"$macroPath`""
    }
})

$runButton.Add_Click({
    if (-not (Test-Path -LiteralPath $exporterPath)) {
        [System.Windows.Forms.MessageBox]::Show($form, "Exporter script not found: $exporterPath", "Cannot run", "OK", "Error") | Out-Null
        return
    }

    if ($createPackAndGo.Checked -and -not (Test-Path -LiteralPath $topAssemblyBox.Text)) {
        [System.Windows.Forms.MessageBox]::Show($form, "Please select a valid top assembly before creating Pack and Go.", "Assembly required", "OK", "Warning") | Out-Null
        return
    }

    if ((-not $createPackAndGo.Checked) -and -not (Test-Path -LiteralPath $packFolderBox.Text)) {
        [System.Windows.Forms.MessageBox]::Show($form, "Please select a valid Pack and Go folder.", "Folder required", "OK", "Warning") | Out-Null
        return
    }

    try {
        Save-Config (Build-ConfigFromForm)
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, "Save failed", "OK", "Error") | Out-Null
        return
    }

    $runButton.Enabled = $false
    $saveButton.Enabled = $false
    $statusLabel.Text = "Running exporter..."
    $progressBar.Value = 0
    $progressBar.Maximum = 1
    $progressLabel.Text = "0 / 0 complete, 0 left"
    $logBox.Clear()

    $arguments = @(
        "-STA",
        "-NoProfile",
        "-ExecutionPolicy", "Bypass",
        "-File", "`"$exporterPath`"",
        "-ConfigPath", "`"$configPath`""
    )

    if ($dryRun.Checked) {
        $arguments += "-DryRun"
    }

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo.FileName = "powershell.exe"
    $process.StartInfo.Arguments = ($arguments -join " ")
    $process.StartInfo.WorkingDirectory = $scriptRoot
    $process.StartInfo.UseShellExecute = $false
    $process.StartInfo.RedirectStandardOutput = $true
    $process.StartInfo.RedirectStandardError = $true
    $process.StartInfo.CreateNoWindow = $true

    try {
        [void]$process.Start()
        $script:currentExporterProcess = $process
        $stdoutTask = $process.StandardOutput.ReadLineAsync()
        $stderrTask = $process.StandardError.ReadLineAsync()

        while (-not $process.HasExited) {
            $line = Read-CompletedLine $stdoutTask
            if ($null -ne $line) {
                Process-OutputLine $line $logBox $progressBar $progressLabel $statusLabel
                $stdoutTask = $process.StandardOutput.ReadLineAsync()
            }

            $line = Read-CompletedLine $stderrTask
            if ($null -ne $line) {
                Append-Log $logBox $line
                $stderrTask = $process.StandardError.ReadLineAsync()
            }

            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 100
        }

        $process.WaitForExit()

        while ($null -ne $stdoutTask -and $stdoutTask.IsCompleted) {
            $line = $stdoutTask.Result
            if ($null -eq $line) {
                break
            }

            Process-OutputLine $line $logBox $progressBar $progressLabel $statusLabel
            $stdoutTask = $process.StandardOutput.ReadLineAsync()
        }

        while ($null -ne $stderrTask -and $stderrTask.IsCompleted) {
            $line = $stderrTask.Result
            if ($null -eq $line) {
                break
            }

            Append-Log $logBox $line
            $stderrTask = $process.StandardError.ReadLineAsync()
        }

        if ($process.ExitCode -eq 0) {
            $statusLabel.Text = "Finished successfully"
        }
        else {
            $statusLabel.Text = "Finished with errors. See log output."
        }
    }
    catch {
        $statusLabel.Text = "Run failed"
        Append-Log $logBox $_.Exception.Message
    }
    finally {
        $script:currentExporterProcess = $null
        $runButton.Enabled = $true
        $saveButton.Enabled = $true
    }
})

[void]$form.ShowDialog()
