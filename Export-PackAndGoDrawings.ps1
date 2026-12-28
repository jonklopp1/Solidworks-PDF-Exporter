param(
    [Parameter(Mandatory = $true)]
    [string]$ConfigPath,

    [switch]$DryRun
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = "Stop"
$script:RunLogPath = $null
$script:cancelPath = [Environment]::GetEnvironmentVariable("SW_PDF_CANCEL_FILE")

function Exit-IfCancelled {
    param([int]$ChildExitCode = 0)

    if ($ChildExitCode -eq 130 -or [IO.File]::Exists($script:cancelPath)) {
        Write-RunLog "Cancelled. Completed PDFs were kept."
        Write-Host "Cancelled. Completed PDFs were kept."
        exit 130
    }
}

function Write-RunLog {
    param([string]$Message)

    if ([string]::IsNullOrWhiteSpace($script:RunLogPath)) {
        return
    }

    try {
        "[$([DateTime]::Now.ToString('s'))] $Message" | Add-Content -Path $script:RunLogPath -Encoding UTF8
    }
    catch {
    }
}

function Resolve-FullPath {
    param([string]$Path)

    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }

    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Path))
}

function New-DirectoryIfMissing {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path | Out-Null
    }
}

function Write-CsvSafe {
    param(
        [string]$Path,
        [object[]]$Rows
    )

    $dir = Split-Path -Parent $Path
    New-DirectoryIfMissing $dir

    if ($Rows -and $Rows.Count -gt 0) {
        $Rows | Export-Csv -Path $Path -NoTypeInformation
    }
    else {
        "" | Set-Content -Path $Path
    }
}

function Get-ConfigValue {
    param(
        [object]$Config,
        [string]$Name,
        [object]$DefaultValue
    )

    if ($Config.PSObject.Properties[$Name]) {
        return $Config.$Name
    }

    return $DefaultValue
}

function Get-RelativePath {
    param(
        [string]$BasePath,
        [string]$FullPath
    )

    $baseFullPath = [System.IO.Path]::GetFullPath($BasePath)
    if (-not $baseFullPath.EndsWith([System.IO.Path]::DirectorySeparatorChar)) {
        $baseFullPath += [System.IO.Path]::DirectorySeparatorChar
    }

    $baseUri = New-Object System.Uri($baseFullPath)
    $fullUri = New-Object System.Uri([System.IO.Path]::GetFullPath($FullPath))
    return [System.Uri]::UnescapeDataString($baseUri.MakeRelativeUri($fullUri).ToString()).Replace('/', [System.IO.Path]::DirectorySeparatorChar)
}

function Write-PartsWithoutDrawingsReport {
    param(
        [string]$PackAndGoFolder,
        [string]$ReportPath,
        [object[]]$Drawings
    )

    $reportFolder = Split-Path -Parent $ReportPath
    New-DirectoryIfMissing $reportFolder

    $drawingNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($drawing in $Drawings) {
        [void]$drawingNames.Add([System.IO.Path]::GetFileNameWithoutExtension($drawing.Name))
    }

    $missingParts = @(
        Get-ChildItem -LiteralPath $PackAndGoFolder -Recurse -ErrorAction SilentlyContinue |
            Where-Object {
                Exit-IfCancelled
                -not $_.PSIsContainer -and
                $_.Name -match "\.sldprt$" -and
                -not $drawingNames.Contains([System.IO.Path]::GetFileNameWithoutExtension($_.Name))
            } |
            Sort-Object Name, FullName |
            ForEach-Object { Get-RelativePath $PackAndGoFolder $_.FullName }
    )

    @(
        "Parts without drawings"
        "Pack and Go folder: $PackAndGoFolder"
        "Count: $($missingParts.Count)"
        ""
    ) + $missingParts | Set-Content -Path $ReportPath -Encoding UTF8

    Write-Host "Parts without drawings: $($missingParts.Count)"
    Write-Host "Parts without drawings list: $ReportPath"
}

function Write-AssembliesWithoutDrawingsReport {
    param(
        [string]$PackAndGoFolder,
        [string]$ReportPath,
        [object[]]$Drawings
    )

    $reportFolder = Split-Path -Parent $ReportPath
    New-DirectoryIfMissing $reportFolder

    $drawingNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($drawing in $Drawings) {
        [void]$drawingNames.Add([System.IO.Path]::GetFileNameWithoutExtension($drawing.Name))
    }

    $missingAssemblies = @(
        Get-ChildItem -LiteralPath $PackAndGoFolder -Recurse -ErrorAction SilentlyContinue |
            Where-Object {
                Exit-IfCancelled
                -not $_.PSIsContainer -and
                $_.Name -match "\.sldasm$" -and
                -not $drawingNames.Contains([System.IO.Path]::GetFileNameWithoutExtension($_.Name))
            } |
            Sort-Object Name, FullName |
            ForEach-Object { Get-RelativePath $PackAndGoFolder $_.FullName }
    )

    @(
        "Assemblies without drawings"
        "Pack and Go folder: $PackAndGoFolder"
        "Count: $($missingAssemblies.Count)"
        ""
    ) + $missingAssemblies | Set-Content -Path $ReportPath -Encoding UTF8

    Write-Host "Assemblies without drawings: $($missingAssemblies.Count)"
    Write-Host "Assemblies without drawings list: $ReportPath"
}

function Format-SwFlagNames {
    param(
        [int]$Value,
        [hashtable]$Flags
    )

    if ($Value -eq 0) {
        return "None"
    }

    $names = New-Object System.Collections.Generic.List[string]
    foreach ($key in $Flags.Keys) {
        if (($Value -band [int]$key) -eq [int]$key) {
            $names.Add([string]$Flags[$key])
        }
    }

    if ($names.Count -eq 0) {
        return "Unknown"
    }

    return ($names | Sort-Object) -join ", "
}

function Format-SwOpenResult {
    param(
        [int]$Errors,
        [int]$Warnings
    )

    $loadErrors = @{
        1 = "swGenericError"
        2 = "swFileNotFoundError"
        4 = "swIdMatchError"
        8 = "swReadOnlyWarn"
        16 = "swSharingViolationWarn"
        32 = "swDrawingANSIUpdateWarn"
        64 = "swSheetScaleUpdateWarn"
        128 = "swNeedsRegenWarn"
        256 = "swBasePartNotLoadedWarn"
        512 = "swFileAlreadyOpenWarn"
        1024 = "swInvalidFileTypeError"
        2048 = "swDrawingsOnlyRapidDraftWarn"
        4096 = "swViewOnlyRestrictions"
        8192 = "swFutureVersion"
        16384 = "swViewMissingReferencedConfig"
        32768 = "swDrawingSFSymbolConvertWarn"
        65536 = "swFileWithSameTitleAlreadyOpen"
        131072 = "swLiquidMachineDoc"
        262144 = "swLowResourcesError"
        524288 = "swNoDisplayData"
        1048576 = "swAddinInteruptError"
        2097152 = "swFileRequiresRepairError"
        4194304 = "swFileCriticalDataRepairError"
        8388608 = "swApplicationBusy"
        16777216 = "swConnectedIsOffline"
    }

    $loadWarnings = @{
        1 = "swFileLoadWarning_IdMismatch"
        2 = "swFileLoadWarning_ReadOnly"
        4 = "swFileLoadWarning_SharingViolation"
        8 = "swFileLoadWarning_DrawingANSIUpdate"
        16 = "swFileLoadWarning_SheetScaleUpdate"
        32 = "swFileLoadWarning_NeedsRegen"
        64 = "swFileLoadWarning_BasePartNotLoaded"
        128 = "swFileLoadWarning_AlreadyOpen"
        256 = "swFileLoadWarning_DrawingsOnlyRapidDraft"
        512 = "swFileLoadWarning_ViewOnlyRestrictions"
        1024 = "swFileLoadWarning_ViewMissingReferencedConfig"
        2048 = "swFileLoadWarning_DrawingSFSymbolConvert"
        4096 = "swFileLoadWarning_RevolveDimTolerance"
        8192 = "swFileLoadWarning_ModelOutOfDate"
        16384 = "swFileLoadWarning_DimensionsReferencedIncorrectlyToModels"
        32768 = "swFileLoadWarning_ComponentMissingReferencedConfig"
        65536 = "swFileLoadWarning_InvisibleDoc_LinkedDesignTableUpdateFail"
        131072 = "swFileLoadWarning_MissingDesignTable"
        262144 = "swFileLoadWarning_AutomaticRepair"
        524288 = "swFileLoadWarning_CriticalDataRepair"
        1048576 = "swFileLoadWarning_MissingExternalReferences"
    }

    return "Errors=$Errors ($(Format-SwFlagNames $Errors $loadErrors)) Warnings=$Warnings ($(Format-SwFlagNames $Warnings $loadWarnings))"
}

function Get-SwOpenFailureHelp {
    param([int]$Errors)

    if (($Errors -band 4194304) -ne 0) {
        return "SolidWorks says this file needs critical data repair. Open it manually in SolidWorks, allow repair prompts to finish, rebuild/save it, then rerun the exporter."
    }

    if (($Errors -band 2097152) -ne 0) {
        return "SolidWorks says this file requires repair. Open it manually in SolidWorks, repair/rebuild/save it, then rerun the exporter."
    }

    if (($Errors -band 8192) -ne 0) {
        return "This file was saved in a newer SolidWorks version than the installed exporter machine can open."
    }

    if (($Errors -band 2) -ne 0) {
        return "Check that the selected file path exists and is accessible from this computer."
    }

    if (($Errors -band 8388608) -ne 0) {
        return "SolidWorks reported that it is busy. Close dialogs, let SolidWorks finish processing, then rerun."
    }

    return ""
}

function Format-SwSaveResult {
    param(
        [int]$Errors,
        [int]$Warnings
    )

    $saveErrors = @{
        1 = "swGenericSaveError"
        2 = "swReadOnlySaveError"
        4 = "swFileNameEmpty"
        8 = "swFileNameContainsAtSign"
        16 = "swFileLockError"
        32 = "swFileSaveFormatNotAvailable"
        64 = "swFileSaveWithRebuildError"
        128 = "swFileSaveAsDoNotOverwrite"
        256 = "swFileSaveAsInvalidFileExtension"
        512 = "swFileSaveAsNoSelection"
        1024 = "swFileSaveAsBadEDrawingsVersion"
        2048 = "swFileSaveAsNameExceedsMaxPathLength"
        4096 = "swFileSaveAsNotSupported"
        8192 = "swFileSaveRequiresSavingReferences"
        16384 = "swFileSaveAsDetachedDrawingsNotSupported"
    }

    $saveWarnings = @{
        1 = "swFileSaveWarning_RebuildError"
        2 = "swFileSaveWarning_NeedsRebuild"
        4 = "swFileSaveWarning_ViewsNeedUpdate"
        8 = "swFileSaveWarning_AnimatorNeedToSolve"
        16 = "swFileSaveWarning_AnimatorFeatureEdits"
        32 = "swFileSaveWarning_EdrwingsBadSelection"
        64 = "swFileSaveWarning_AnimatorLightEdits"
        128 = "swFileSaveWarning_AnimatorCameraViews"
        256 = "swFileSaveWarning_AnimatorSectionViews"
        512 = "swFileSaveWarning_MissingOLEObjects"
        1024 = "swFileSaveWarning_OpenedViewOnly"
        2048 = "swFileSaveWarning_XmlInvalid"
    }

    return "Errors=$Errors ($(Format-SwFlagNames $Errors $saveErrors)) Warnings=$Warnings ($(Format-SwFlagNames $Warnings $saveWarnings))"
}

function Read-CompletedLine {
    param([System.Threading.Tasks.Task[string]]$Task)

    if ($null -eq $Task -or -not $Task.IsCompleted) {
        return $null
    }

    return $Task.Result
}

function Get-SolidWorksApplication {
    param([bool]$Visible)

    $sw = $null
    Write-Host "Starting SolidWorks. This can take a minute..."
    $sw = New-Object -ComObject "SldWorks.Application"
    Write-Host "SolidWorks started."

    try {
        $sw.Visible = $Visible
    }
    catch {
        Write-Warning "Could not set SolidWorks visibility: $($_.Exception.Message)"
    }

    return $sw
}

function Close-SolidWorksDocument {
    param(
        [object]$SolidWorks,
        [object]$Model,
        [string]$DocumentPath
    )

    $closeNames = New-Object System.Collections.Generic.List[string]

    if ($null -ne $Model) {
        try {
            $title = $Model.GetTitle()
            if ($title) {
                $closeNames.Add($title)
            }
        }
        catch {
        }
    }

    $closeNames.Add([System.IO.Path]::GetFileName($DocumentPath))
    $closeNames.Add([System.IO.Path]::GetFileNameWithoutExtension($DocumentPath))

    $closeNames |
        Where-Object { $_ } |
        Select-Object -Unique |
        ForEach-Object {
            $closeName = $_
            try {
                $SolidWorks.CloseDoc($closeName)
            }
            catch {
                Write-Warning "Could not close SolidWorks document '$closeName': $($_.Exception.Message)"
            }
        }
}

function Invoke-MasterPdfMerge {
    param(
        [string]$OutputFolder,
        [string]$TopAssemblyPath,
        [string]$PythonExecutable,
        [switch]$MasterOnly
    )

    Exit-IfCancelled
    $mergeScript = Join-Path $PSScriptRoot "Merge-DrawingPdfs.py"
    if (-not (Test-Path -LiteralPath $mergeScript)) {
        throw "Master PDF merge script not found: $mergeScript"
    }

    if (-not (Test-Path -LiteralPath $PythonExecutable)) {
        throw "Python executable for PDF merge not found: $PythonExecutable"
    }

    $assemblyBase = [System.IO.Path]::GetFileNameWithoutExtension($TopAssemblyPath)
    if ($MasterOnly -and [string]::IsNullOrWhiteSpace($assemblyBase)) {
        $assemblyBase = (Get-Item -LiteralPath $OutputFolder).Name
    }
    if ([string]::IsNullOrWhiteSpace($assemblyBase)) {
        $assemblyBase = "Drawing Package"
    }

    $dateStamp = Get-Date -Format "yyyy-MM-dd"
    $masterPdfPath = Join-Path $OutputFolder "$assemblyBase Drawing Package $dateStamp.pdf"
    $orderLogPath = Join-Path $OutputFolder "master_pdf_order.txt"
    $failureLogPath = Join-Path $OutputFolder "master_pdf_merge_failures.txt"
    $failedDrawingsLogPath = Join-Path $OutputFolder "pack_and_go_failed_exports.csv"
    $partsWithoutDrawingsPath = Join-Path $OutputFolder "parts_without_drawings.txt"
    $assembliesWithoutDrawingsPath = Join-Path $OutputFolder "assemblies_without_drawings.txt"

    if (-not $MasterOnly) {
        Write-Host "PROGRESS_DONE|Drawing export complete"
    }
    Write-Host "EXPORT_STAGE|Creating master PDF..."
    Write-Host "Creating master PDF: $masterPdfPath"
    Write-RunLog "Creating master PDF: $masterPdfPath"
    $mergeOutput = & $PythonExecutable $mergeScript `
        --pdf-folder $OutputFolder `
        --assembly-name $assemblyBase `
        --output $masterPdfPath `
        --order-log $orderLogPath `
        --failure-log $failureLogPath `
        --failed-drawings-log $failedDrawingsLogPath `
        --parts-without-drawings $partsWithoutDrawingsPath `
        --assemblies-without-drawings $assembliesWithoutDrawingsPath 2>&1

    foreach ($line in $mergeOutput) {
        Write-Host $line
        Write-RunLog "MERGE: $line"
    }

    if ($LASTEXITCODE -eq 130) { Exit-IfCancelled 130 }
    if ($LASTEXITCODE -ne 0) {
        throw "Master PDF merge failed with exit code $LASTEXITCODE."
    }

    Write-Host "EXPORT_STAGE|Master PDF complete"
    return $masterPdfPath
}

function Invoke-MasterPdfMergeSafely {
    param(
        [string]$OutputFolder,
        [string]$TopAssemblyPath,
        [string]$PythonExecutable
    )

    try {
        Invoke-MasterPdfMerge $OutputFolder $TopAssemblyPath $PythonExecutable | Out-Null
    }
    catch {
        $message = "Master PDF merge failed, but individual PDF export logs were preserved: $($_.Exception.Message)"
        Write-Warning $message
        Write-RunLog "WARNING: $message"
    }
}

function Invoke-CompiledExporter {
    param(
        [string]$PackAndGoFolder,
        [string]$OutputFolder,
        [bool]$Overwrite,
        [bool]$Visible,
        [bool]$CreatePackAndGoFirst,
        [string]$TopAssemblyPath,
        [bool]$FlattenPackAndGo,
        [bool]$SkipUpToDatePdfs,
        [bool]$IncludeToolboxComponents,
        [int]$IdleTimeoutMinutes
    )

    Exit-IfCancelled
    $exePath = Join-Path $PSScriptRoot "PackAndGoPdfConsoleExporter.exe"
    if (-not (Test-Path -LiteralPath $exePath)) {
        throw "Compiled exporter not found: $exePath"
    }

    Write-Host "Running compiled SolidWorks exporter..."
    Write-RunLog "Running compiled SolidWorks exporter: $exePath"
    $process = New-Object System.Diagnostics.Process
    $process.StartInfo.FileName = $exePath
    $process.StartInfo.Arguments = '"' + $PackAndGoFolder + '" "' + $OutputFolder + '" ' + $Overwrite.ToString().ToLowerInvariant() + ' ' + $Visible.ToString().ToLowerInvariant() + ' 0 ' + $CreatePackAndGoFirst.ToString().ToLowerInvariant() + ' "' + $TopAssemblyPath + '" ' + $FlattenPackAndGo.ToString().ToLowerInvariant() + ' ' + $SkipUpToDatePdfs.ToString().ToLowerInvariant() + ' ' + $IncludeToolboxComponents.ToString().ToLowerInvariant()
    $process.StartInfo.WorkingDirectory = $PSScriptRoot
    $process.StartInfo.UseShellExecute = $false
    $process.StartInfo.RedirectStandardOutput = $true
    $process.StartInfo.RedirectStandardError = $true
    $process.StartInfo.CreateNoWindow = $true

    [void]$process.Start()
    $stdoutTask = $process.StandardOutput.ReadLineAsync()
    $stderrTask = $process.StandardError.ReadLineAsync()
    $lastOutputUtc = [DateTime]::UtcNow
    $killedForIdleTimeout = $false

    while (-not $process.HasExited) {
        $line = Read-CompletedLine $stdoutTask
        if ($null -ne $line) {
            Write-Host $line
            Write-RunLog "OUT: $line"
            $lastOutputUtc = [DateTime]::UtcNow
            $stdoutTask = $process.StandardOutput.ReadLineAsync()
        }

        $line = Read-CompletedLine $stderrTask
        if ($null -ne $line) {
            Write-Warning $line
            Write-RunLog "ERR: $line"
            $lastOutputUtc = [DateTime]::UtcNow
            $stderrTask = $process.StandardError.ReadLineAsync()
        }

        # Leave the helper alive during cooperative cancellation so its finally blocks can run.
        if ($IdleTimeoutMinutes -gt 0 -and ([DateTime]::UtcNow - $lastOutputUtc).TotalMinutes -ge $IdleTimeoutMinutes -and
            -not [IO.File]::Exists($script:cancelPath)) {
            $timeoutMessage = "Exporter produced no output for $IdleTimeoutMinutes minute(s). Stopping the helper so the run does not hang forever."
            Write-Warning $timeoutMessage
            Write-RunLog "WARNING: $timeoutMessage"
            try {
                $process.Kill()
            }
            catch {
                Write-Warning "Could not stop helper after idle timeout: $($_.Exception.Message)"
            }

            $killedForIdleTimeout = $true
            break
        }

        Start-Sleep -Milliseconds 100
    }

    $process.WaitForExit()

    # After exit, wait for the final buffered lines, including fast all-skipped runs.
    while ($null -ne $stdoutTask) {
        $line = $stdoutTask.Result
        if ($null -eq $line) {
            break
        }

        Write-Host $line
        Write-RunLog "OUT: $line"
        $stdoutTask = $process.StandardOutput.ReadLineAsync()
    }

    while ($null -ne $stderrTask) {
        $line = $stderrTask.Result
        if ($null -eq $line) {
            break
        }

        Write-Warning $line
        Write-RunLog "ERR: $line"
        $stderrTask = $process.StandardError.ReadLineAsync()
    }

    Exit-IfCancelled $process.ExitCode
    if ($killedForIdleTimeout) {
        Write-RunLog "Compiled exporter exit code: 124"
        return 124
    }

    Write-RunLog "Compiled exporter exit code: $($process.ExitCode)"
    return $process.ExitCode
}

function Export-DrawingToPdf {
    param(
        [object]$SolidWorks,
        [string]$DrawingPath,
        [string]$PdfPath,
        [bool]$Overwrite,
        [bool]$SkipUpToDate
    )

    if ($SkipUpToDate -and (Test-Path -LiteralPath $PdfPath)) {
        $pdfInfo = Get-Item -LiteralPath $PdfPath
        $drawingInfo = Get-Item -LiteralPath $DrawingPath
        if ($pdfInfo.LastWriteTimeUtc -ge $drawingInfo.LastWriteTimeUtc) {
            return [pscustomobject]@{
                Status = "Up to date"
                Message = "PDF is newer than drawing"
            }
        }
    }

    if ((Test-Path -LiteralPath $PdfPath) -and -not $Overwrite) {
        return [pscustomobject]@{
            Status = "Skipped"
            Message = "PDF already exists"
        }
    }

    $swDocDRAWING = 3
    $swOpenDocOptions_Silent = 1
    $swOpenDocOptions_ReadOnly = 2
    $swSaveAsCurrentVersion = 0
    $swSaveAsOptions_Silent = 1
    $openOptions = $swOpenDocOptions_Silent -bor $swOpenDocOptions_ReadOnly

    $openErrors = 0
    $openWarnings = 0
    $model = $SolidWorks.OpenDoc6($DrawingPath, $swDocDRAWING, $openOptions, "", [ref]$openErrors, [ref]$openWarnings)
    if ($null -eq $model) {
        return [pscustomobject]@{
            Status = "Failed"
            Message = "OpenDoc6 failed. $(Format-SwOpenResult $openErrors $openWarnings) $(Get-SwOpenFailureHelp $openErrors)"
        }
    }

    try {
        $saveErrors = 0
        $saveWarnings = 0
        $ok = $model.Extension.SaveAs($PdfPath, $swSaveAsCurrentVersion, $swSaveAsOptions_Silent, $null, [ref]$saveErrors, [ref]$saveWarnings)

        if (-not $ok) {
            return [pscustomobject]@{
                Status = "Failed"
                Message = "SaveAs PDF failed. $(Format-SwSaveResult $saveErrors $saveWarnings)"
            }
        }

        return [pscustomobject]@{
            Status = "Exported"
            Message = "OK"
        }
    }
    catch {
        return [pscustomobject]@{
            Status = "Failed"
            Message = $_.Exception.Message
        }
    }
    finally {
        Close-SolidWorksDocument $SolidWorks $model $DrawingPath
    }
}

$configFullPath = Resolve-FullPath $ConfigPath
$config = Get-Content -Raw -Path $configFullPath | ConvertFrom-Json

if ([string]::IsNullOrWhiteSpace($config.OutputFolder)) {
    throw "Select a PDF output folder."
}
$outputFolder = Resolve-FullPath $config.OutputFolder
$logFolder = Resolve-FullPath (Get-ConfigValue $config "LogFolder" ".\logs")
$defaultPythonExecutable = Join-Path $env:USERPROFILE ".cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
$pythonExecutable = [string](Get-ConfigValue $config "PythonExecutable" $defaultPythonExecutable)
$topAssemblyPathValue = [string](Get-ConfigValue $config "TopAssemblyPath" "")

New-DirectoryIfMissing $logFolder
$script:RunLogPath = Join-Path $logFolder "last_export_wrapper.log"
"[$([DateTime]::Now.ToString('s'))] Starting export wrapper" | Set-Content -LiteralPath $script:RunLogPath -Encoding UTF8
Write-RunLog "Config: $configFullPath"
Write-RunLog "OutputFolder: $outputFolder"
Exit-IfCancelled

if (Get-ConfigValue $config "MasterListOnly" $false) {
    if (-not (Test-Path -LiteralPath $outputFolder -PathType Container)) {
        throw "PDF folder does not exist: $outputFolder"
    }
    if ($DryRun) {
        Write-Host "Dry run only: Would merge drawing PDFs in $outputFolder"
        exit 0
    }
    try {
        Invoke-MasterPdfMerge $outputFolder $topAssemblyPathValue $pythonExecutable -MasterOnly | Out-Null
        exit 0
    }
    catch {
        Write-RunLog "Master PDF merge failed: $($_.Exception.Message)"
        throw
    }
}

$packAndGoFolder = Resolve-FullPath $config.PackAndGoFolder
$createPackAndGoFirst = [bool](Get-ConfigValue $config "CreatePackAndGoFirst" $false)
$topAssemblyPath = $topAssemblyPathValue
if ($topAssemblyPathValue.Trim().Length -gt 0) {
    $topAssemblyPath = Resolve-FullPath $topAssemblyPathValue
}
$flattenPackAndGo = [bool](Get-ConfigValue $config "FlattenPackAndGo" $true)
$overwriteExistingPdfs = [bool](Get-ConfigValue $config "OverwriteExistingPdfs" $true)
$openSolidWorksVisible = [bool](Get-ConfigValue $config "OpenSolidWorksVisible" $true)
$skipUpToDatePdfs = [bool](Get-ConfigValue $config "SkipUpToDatePdfs" $true)
if ((Get-ConfigValue $config "SkipExistingPdfs" $false) -or -not $overwriteExistingPdfs) {
    $overwriteExistingPdfs = $false
    $skipUpToDatePdfs = $false
}
$includeToolboxComponents = [bool](Get-ConfigValue $config "IncludeToolboxComponents" $false)
$idleTimeoutMinutes = [int](Get-ConfigValue $config "IdleTimeoutMinutes" 10)
$createMasterPdf = [bool](Get-ConfigValue $config "CreateMasterPdf" $true)
$usePowerShellFallback = [bool](Get-ConfigValue $config "UsePowerShellFallback" $false)

if ($createPackAndGoFirst) {
    if (-not (Test-Path -LiteralPath $topAssemblyPath)) {
        throw "Top assembly does not exist: $topAssemblyPath"
    }
}
elseif (-not (Test-Path -LiteralPath $packAndGoFolder)) {
    throw "Pack and Go folder does not exist: $packAndGoFolder"
}

Write-RunLog "PackAndGoFolder: $packAndGoFolder"
Write-RunLog "CreateMasterPdf: $createMasterPdf"

if (-not $DryRun) {
    New-DirectoryIfMissing $outputFolder
}

if ($createPackAndGoFirst -and -not $DryRun) {
    Write-Host "Creating Pack and Go, then exporting drawings."
    $compiledExitCode = Invoke-CompiledExporter $packAndGoFolder $outputFolder $overwriteExistingPdfs $openSolidWorksVisible $createPackAndGoFirst $topAssemblyPath $flattenPackAndGo $skipUpToDatePdfs $includeToolboxComponents $idleTimeoutMinutes
    if ($compiledExitCode -eq 0) {
        if ($createMasterPdf) {
            Invoke-MasterPdfMergeSafely $outputFolder $topAssemblyPath $pythonExecutable
        }

        Write-Host "Done."
        Write-Host "PDF folder: $outputFolder"
        exit 0
    }

    if ($createMasterPdf) {
        Invoke-MasterPdfMergeSafely $outputFolder $topAssemblyPath $pythonExecutable
    }

    if ($compiledExitCode -eq 124) {
        throw "Compiled Pack and Go exporter was stopped after $idleTimeoutMinutes minute(s) with no output. Master PDF merge was attempted from existing PDFs."
    }

    Write-Warning "Compiled Pack and Go exporter finished with exit code $compiledExitCode. Master PDF merge was attempted from existing PDFs."
    exit $compiledExitCode
}

if ($createPackAndGoFirst -and $DryRun -and -not (Test-Path -LiteralPath $packAndGoFolder)) {
    Write-Host "Dry run only: Pack and Go would be created from $topAssemblyPath"
    Write-Host "Dry run only: Pack and Go folder does not exist yet, so there are no drawings to scan."
    Write-CsvSafe (Join-Path $logFolder "pack_and_go_export_plan.csv") @()
    exit 0
}

Write-Host "Scanning Pack and Go folder for drawings: $packAndGoFolder"
$drawings = @(
    Get-ChildItem -LiteralPath $packAndGoFolder -Recurse -ErrorAction SilentlyContinue |
        Where-Object {
            Exit-IfCancelled
            -not $_.PSIsContainer -and $_.Name -match "\.slddrw$"
        } |
        Sort-Object FullName
)

Write-Host "Found $($drawings.Count) drawing(s)."

$plan = @(
    $drawings | ForEach-Object {
        Exit-IfCancelled
        [pscustomobject]@{
            DrawingPath = $_.FullName
            PdfPath = [System.IO.Path]::Combine($outputFolder, ([System.IO.Path]::GetFileNameWithoutExtension($_.Name) + ".pdf"))
        }
    }
)

Write-CsvSafe (Join-Path $logFolder "pack_and_go_export_plan.csv") $plan
Write-PartsWithoutDrawingsReport $packAndGoFolder (Join-Path $logFolder "parts_without_drawings.txt") $drawings
Write-AssembliesWithoutDrawingsReport $packAndGoFolder (Join-Path $logFolder "assemblies_without_drawings.txt") $drawings
Exit-IfCancelled

if ($DryRun) {
    Write-Host "Dry run complete. No PDFs were exported."
    Write-Host "Export plan: $(Join-Path $logFolder 'pack_and_go_export_plan.csv')"
    exit 0
}

if ($drawings.Count -eq 0) {
    throw "No .SLDDRW files were found in the Pack and Go folder."
}

$compiledExitCode = Invoke-CompiledExporter $packAndGoFolder $outputFolder $overwriteExistingPdfs $openSolidWorksVisible $false "" $flattenPackAndGo $skipUpToDatePdfs $includeToolboxComponents $idleTimeoutMinutes
if ($compiledExitCode -eq 0) {
    if ($createMasterPdf) {
        Invoke-MasterPdfMergeSafely $outputFolder $topAssemblyPath $pythonExecutable
    }

    Write-Host "Done."
    Write-Host "PDF folder: $outputFolder"
    exit 0
}

if ($compiledExitCode -eq 124) {
    if ($createMasterPdf) {
        Invoke-MasterPdfMergeSafely $outputFolder $topAssemblyPath $pythonExecutable
    }

    throw "Compiled exporter was stopped after $idleTimeoutMinutes minute(s) with no output. Master PDF merge was attempted from existing PDFs. Check logs, restart SolidWorks, then rerun with Skip up-to-date PDFs enabled."
}

if (-not $usePowerShellFallback) {
    if ($createMasterPdf) {
        Invoke-MasterPdfMergeSafely $outputFolder $topAssemblyPath $pythonExecutable
    }

    Write-Warning "Compiled exporter finished with exit code $compiledExitCode. PowerShell COM fallback is disabled because it is less reliable on this workstation."
    Write-Host "Check the output folder logs:"
    Write-Host "  $(Join-Path $outputFolder 'pack_and_go_exported_pdfs.csv')"
    Write-Host "  $(Join-Path $outputFolder 'pack_and_go_failed_exports.csv')"
    exit $compiledExitCode
}

Write-Warning "Compiled exporter failed with exit code $compiledExitCode. Falling back to PowerShell COM exporter."

$exports = New-Object System.Collections.Generic.List[object]
$failures = New-Object System.Collections.Generic.List[object]

Exit-IfCancelled
$sw = Get-SolidWorksApplication $openSolidWorksVisible

foreach ($item in $plan) {
    if ([IO.File]::Exists($script:cancelPath)) { break }
    Write-Host "Exporting $($item.DrawingPath)"
    $result = Export-DrawingToPdf $sw $item.DrawingPath $item.PdfPath $overwriteExistingPdfs $skipUpToDatePdfs

    $row = [pscustomobject]@{
        DrawingPath = $item.DrawingPath
        PdfPath = $item.PdfPath
        Status = $result.Status
        Message = $result.Message
    }

    if ($result.Status -eq "Exported" -or $result.Status -eq "Skipped" -or $result.Status -eq "Up to date") {
        $exports.Add($row)
    }
    else {
        $failures.Add($row)
    }
}

Write-CsvSafe (Join-Path $logFolder "pack_and_go_exported_pdfs.csv") $exports.ToArray()
Write-CsvSafe (Join-Path $logFolder "pack_and_go_failed_exports.csv") $failures.ToArray()
Exit-IfCancelled

Write-Host "Done."
Write-Host "PDF folder: $outputFolder"
Write-Host "Exported log: $(Join-Path $logFolder 'pack_and_go_exported_pdfs.csv')"
Write-Host "Failures: $(Join-Path $logFolder 'pack_and_go_failed_exports.csv')"
