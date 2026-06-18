param(
    [Parameter(Mandatory = $true)]
    [string]$ConfigPath,

    [int]$WindowHandle = 0,

    [switch]$DryRun
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = "Stop"

function Register-SolidWorksAssemblyResolver {
    return
}

function Initialize-SolidWorksInterop {
    Register-SolidWorksAssemblyResolver

    $solidWorksRoot = "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS"
    $sldWorksInterop = Join-Path $solidWorksRoot "SolidWorks.Interop.sldworks.dll"
    $swConstInterop = Join-Path $solidWorksRoot "SolidWorks.Interop.swconst.dll"

    if (Test-Path -LiteralPath $sldWorksInterop) {
        [void][Reflection.Assembly]::LoadFrom($sldWorksInterop)
    }

    if (Test-Path -LiteralPath $swConstInterop) {
        [void][Reflection.Assembly]::LoadFrom($swConstInterop)
    }
}

function Initialize-ReferenceScanner {
    $scannerPath = Join-Path $PSScriptRoot "SolidWorksStringReferenceScanner.cs"
    if (-not (Test-Path -LiteralPath $scannerPath)) {
        throw "Reference scanner source file not found: $scannerPath"
    }

    if (-not ("SolidWorksStringReferenceScanner" -as [type])) {
        Add-Type -Path $scannerPath
    }
}

function Initialize-SolidWorksReferenceReader {
    $readerPath = Join-Path $PSScriptRoot "SolidWorksReferenceReader.cs"
    if (-not (Test-Path -LiteralPath $readerPath)) {
        throw "SolidWorks reference reader source file not found: $readerPath"
    }

    if ("SolidWorksReferenceReader" -as [type]) {
        return
    }

    Add-Type -Path $readerPath -ReferencedAssemblies "Microsoft.CSharp.dll"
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

function Get-PdmErrorText {
    param(
        [object]$Vault,
        [System.Exception]$Exception
    )

    try {
        $text = $Vault.GetErrorString($Exception.HResult)
        if ($text) {
            return $text
        }
    }
    catch {
    }

    return $Exception.Message
}

function New-PdmVault {
    param(
        [string]$VaultName,
        [string]$VaultPath,
        [int]$WindowHandle
    )

    $vault = New-Object -ComObject "ConisioLib.EdmVault"

    $resolvedVaultName = $null
    if ($VaultPath) {
        try {
            $resolvedVaultName = $vault.GetVaultNameFromPath($VaultPath)
        }
        catch {
        }
    }

    if ($resolvedVaultName) {
        $VaultName = $resolvedVaultName
    }

    if (-not $vault.IsLoggedIn) {
        try {
            $vault.LoginAuto($VaultName, $WindowHandle)
        }
        catch {
            $autoText = Get-PdmErrorText $vault $_.Exception

            $pdmUserName = $env:PDM_EXPORT_USERNAME
            $pdmPassword = $env:PDM_EXPORT_PASSWORD

            if ($pdmUserName -and $pdmPassword) {
                $loginText = ""
                try {
                    $credentialVault = New-Object -ComObject "ConisioLib.EdmVault"
                    $credentialVault.Login($pdmUserName, $pdmPassword, $VaultName)
                    $vault = $credentialVault
                }
                catch {
                    $loginText = Get-PdmErrorText $credentialVault $_.Exception

                    try {
                        $windowsVault = New-Object -ComObject "ConisioLib.EdmVault"
                        $windowsVault.LogInWindowsUser($pdmUserName, $pdmPassword, $VaultName)
                        $vault = $windowsVault
                    }
                    catch {
                        $windowsText = Get-PdmErrorText $windowsVault $_.Exception
                        throw "PDM login failed for vault '$VaultName'. LoginAuto message: $autoText. PDM credential login message: $loginText. Windows credential login message: $windowsText."
                    }
                }
            }
            else {
                throw "PDM login failed for vault '$VaultName'. LoginAuto message: $autoText. Enter your PDM username and password in the app, or open the exact assembly in the vault from Windows Explorer and confirm PDM is logged in."
            }
        }
    }

    return $vault
}

function Get-PdmFileFromPath {
    param(
        [object]$Vault,
        [string]$Path
    )

    $folder = $null
    $file = $Vault.GetFileFromPath($Path, [ref]$folder)
    if ($null -eq $file) {
        throw "PDM could not find file: $Path"
    }

    [pscustomobject]@{
        File = $file
        Folder = $folder
        Path = $Path
    }
}

function Get-ComProperty {
    param(
        [object]$Object,
        [string[]]$Names
    )

    foreach ($name in $Names) {
        try {
            $value = $Object.$name
            if ($null -ne $value -and "$value".Length -gt 0) {
                return $value
            }
        }
        catch {
        }
    }

    return $null
}

function Get-PdmSearchResults {
    param(
        [object]$Vault,
        [string]$FileName,
        [string[]]$SearchRoots
    )

    $results = New-Object System.Collections.Generic.List[object]

    foreach ($root in $SearchRoots) {
        $search = $Vault.CreateSearch()
        $search.FileName = $FileName
        $search.FindFiles = $true
        $search.FindFolders = $false

        if ($root) {
            try {
                $search.StartFolderID = $Vault.GetFolderFromPath($root).ID
            }
            catch {
                Write-Warning "Could not set PDM search root '$root'. Searching full vault for $FileName."
            }
        }

        $result = $search.GetFirstResult()
        while ($null -ne $result) {
            $path = Get-ComProperty $result @("Path", "FullPath")
            $name = Get-ComProperty $result @("Name")

            if ($path) {
                $results.Add([pscustomobject]@{
                    Name = $name
                    Path = $path
                })
            }

            $result = $search.GetNextResult()
        }
    }

    $results |
        Group-Object -Property Path |
        ForEach-Object { $_.Group[0] }
}

function Get-FileSystemDrawingIndex {
    param([string[]]$SearchRoots)

    $index = @{}

    foreach ($root in $SearchRoots) {
        if (-not (Test-Path -LiteralPath $root)) {
            Write-Warning "Drawing search root does not exist: $root"
            continue
        }

        Write-Host "Indexing drawings under $root..."
        Get-ChildItem -LiteralPath $root -Recurse -File -Filter "*.SLDDRW" -ErrorAction SilentlyContinue |
            ForEach-Object {
                $key = $_.Name.ToUpperInvariant()
                if (-not $index.ContainsKey($key)) {
                    $index[$key] = New-Object System.Collections.Generic.List[string]
                }

                $index[$key].Add($_.FullName)
            }
    }

    return ,$index
}

function Get-FileSystemDrawingResults {
    param(
        [hashtable]$DrawingIndex,
        [string]$FileName
    )

    $key = $FileName.ToUpperInvariant()
    if (-not $DrawingIndex.ContainsKey($key)) {
        return @()
    }

    $DrawingIndex[$key] |
        ForEach-Object {
            [pscustomobject]@{
                Name = [System.IO.Path]::GetFileName($_)
                Path = $_
            }
        }
}

function Get-ReferencePathFromPdmReference {
    param([object]$Reference)

    $path = Get-ComProperty $Reference @("FoundPath", "Path", "FullPath")
    if ($path) {
        return $path
    }

    $name = Get-ComProperty $Reference @("Name")
    if ($name) {
        return $name
    }

    return $null
}

function Get-PdmReferences {
    param(
        [object]$PdmFile,
        [object]$PdmFolder
    )

    $references = New-Object System.Collections.Generic.List[string]

    try {
        $rootRef = $PdmFile.GetReferenceTree($PdmFolder.ID, 0)

        # API signatures vary across PDM versions. This form works on common
        # EPDM API installs, but is kept isolated for quick tuning if needed.
        $position = $rootRef.GetFirstChildPosition4("", $false, $true, 0, "", 0)

        while ($null -ne $position -and -not $position.IsNull) {
            $childRef = $rootRef.GetNextChild($position)
            $childPath = Get-ReferencePathFromPdmReference $childRef

            if ($childPath) {
                $references.Add($childPath)
            }
        }
    }
    catch {
        throw "Could not read PDM reference tree. Details: $($_.Exception.Message)"
    }

    $references |
        Where-Object { $_ -match "\.sld(prt|asm)$" } |
        Sort-Object -Unique
}

function Get-DrawingFileName {
    param(
        [string]$ModelPath,
        [string]$Pattern
    )

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($ModelPath)
    return $Pattern.Replace("{ModelBaseName}", $baseName)
}

function Get-PdfFileName {
    param(
        [string]$DrawingPath,
        [string]$Pattern
    )

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($DrawingPath)
    return $Pattern.Replace("{DrawingBaseName}", $baseName)
}

function Get-SolidWorksApplication {
    param([bool]$Visible)

    Initialize-SolidWorksInterop

    Write-Host "Connecting to SolidWorks..."
    $sw = $null
    $forceNewSolidWorks = $true
    if ($env:SW_EXPORT_USE_EXISTING_SESSION -eq "1") {
        $forceNewSolidWorks = $false
    }

    if (-not $forceNewSolidWorks) {
        try {
            $sw = [Runtime.InteropServices.Marshal]::GetActiveObject("SldWorks.Application")
            Write-Host "Using existing SolidWorks session."
        }
        catch {
            Write-Host "No usable existing SolidWorks session found."
        }
    }

    if ($null -eq $sw) {
        Write-Host "Starting a fresh SolidWorks session. This can take a minute..."
        $sw = New-Object -ComObject "SldWorks.Application"
        Write-Host "SolidWorks started."
    }

    try {
        Write-Host "SolidWorks revision: $($sw.RevisionNumber())"
    }
    catch {
        Write-Warning "Connected to SolidWorks, but could not read revision number: $($_.Exception.Message)"
    }

    try {
        $sw.Visible = $Visible
    }
    catch {
        Write-Warning "Could not set SolidWorks visibility: $($_.Exception.Message)"
    }

    return $sw
}

function Get-SolidWorksDocumentDependencies {
    param(
        [object]$SolidWorks,
        [string]$TopAssemblyPath,
        [bool]$IncludePartDrawings,
        [bool]$IncludeSubassemblyDrawings
    )

    Write-Host "Reading assembly dependencies from SolidWorks..."
    try {
        $dependencyData = $SolidWorks.GetDocumentDependencies2($TopAssemblyPath, $true, $true, $false)
    }
    catch {
        Write-Warning "SolidWorks dependency reader failed: $($_.Exception.Message)"
        return @()
    }

    $paths = New-Object System.Collections.Generic.List[string]

    if ($null -eq $dependencyData) {
        return $paths
    }

    $items = @($dependencyData)
    foreach ($item in $items) {
        if (-not $item) {
            continue
        }

        $text = [string]$item
        if ($text -notmatch "\.sld(prt|asm)$") {
            continue
        }

        $extension = [System.IO.Path]::GetExtension($text).ToUpperInvariant()
        if (($extension -eq ".SLDPRT" -and $IncludePartDrawings) -or ($extension -eq ".SLDASM" -and $IncludeSubassemblyDrawings)) {
            $paths.Add($text)
        }
    }

    return $paths | Sort-Object -Unique
}

function Get-BinaryAssemblyReferences {
    param(
        [string]$TopAssemblyPath,
        [bool]$IncludePartDrawings,
        [bool]$IncludeSubassemblyDrawings
    )

    Write-Host "Scanning assembly file for embedded reference names..."
    Initialize-ReferenceScanner

    $paths = New-Object System.Collections.Generic.List[string]
    $references = [SolidWorksStringReferenceScanner]::FindReferences($TopAssemblyPath)

    foreach ($reference in $references) {
        $extension = [System.IO.Path]::GetExtension($reference).ToUpperInvariant()
        if (($extension -eq ".SLDPRT" -and $IncludePartDrawings) -or ($extension -eq ".SLDASM" -and $IncludeSubassemblyDrawings)) {
            $paths.Add($reference)
        }
    }

    return $paths | Sort-Object -Unique
}

function Get-SolidWorksAssemblyReferences {
    param(
        [object]$SolidWorks,
        [string]$TopAssemblyPath,
        [bool]$IncludePartDrawings,
        [bool]$IncludeSubassemblyDrawings
    )

    try {
        Write-Host "Reading assembly references with compiled SolidWorks helper..."
        Initialize-SolidWorksReferenceReader
        $compiledRefs = @([SolidWorksReferenceReader]::GetAssemblyReferences(
            $TopAssemblyPath,
            $IncludePartDrawings,
            $IncludeSubassemblyDrawings,
            [bool]$config.OpenSolidWorksVisible))

        if ($compiledRefs.Count -gt 0) {
            return $compiledRefs
        }

        Write-Warning "Compiled SolidWorks helper returned no references."
    }
    catch {
        Write-Warning "Compiled SolidWorks helper failed: $($_.Exception.Message)"
    }

    if ($null -eq $SolidWorks) {
        $SolidWorks = Get-SolidWorksApplication ([bool]$config.OpenSolidWorksVisible)
    }

    $swDocASSEMBLY = 2
    $swOpenDocOptions_Silent = 1

    $openErrors = 0
    $openWarnings = 0
    Write-Host "Opening assembly in SolidWorks: $TopAssemblyPath"
    try {
        $model = $SolidWorks.OpenDoc6($TopAssemblyPath, $swDocASSEMBLY, $swOpenDocOptions_Silent, "", [ref]$openErrors, [ref]$openWarnings)
    }
    catch {
        Write-Warning "OpenDoc6 failed while opening the assembly: $($_.Exception.Message)"
        $dependencies = @(Get-SolidWorksDocumentDependencies $SolidWorks $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings)
        if ($dependencies.Count -gt 0) {
            return $dependencies
        }

        return Get-BinaryAssemblyReferences $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings
    }

    if ($null -eq $model) {
        Write-Warning "SolidWorks could not open assembly '$TopAssemblyPath'. Errors=$openErrors Warnings=$openWarnings"
        $dependencies = @(Get-SolidWorksDocumentDependencies $SolidWorks $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings)
        if ($dependencies.Count -gt 0) {
            return $dependencies
        }

        return Get-BinaryAssemblyReferences $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings
    }

    try {
        $assembly = [object]$model
        try {
            Write-Host "Resolving lightweight components..."
            [void]$assembly.ResolveAllLightWeightComponents($true)
        }
        catch {
            Write-Warning "Could not resolve lightweight components: $($_.Exception.Message)"
        }

        $paths = New-Object System.Collections.Generic.List[string]
        try {
            Write-Host "Reading component list from open assembly..."
            $components = @($assembly.GetComponents($false))
        }
        catch {
            Write-Warning "Could not read components from open assembly: $($_.Exception.Message)"
            $dependencies = @(Get-SolidWorksDocumentDependencies $SolidWorks $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings)
            if ($dependencies.Count -gt 0) {
                return $dependencies
            }

            return Get-BinaryAssemblyReferences $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings
        }

        foreach ($component in $components) {
            if ($null -eq $component) {
                continue
            }

            try {
                if ($component.IsSuppressed()) {
                    continue
                }
            }
            catch {
            }

            $path = ""
            try {
                $path = $component.GetPathName()
            }
            catch {
            }

            if (-not $path) {
                continue
            }

            $extension = [System.IO.Path]::GetExtension($path).ToUpperInvariant()
            if (($extension -eq ".SLDPRT" -and $IncludePartDrawings) -or ($extension -eq ".SLDASM" -and $IncludeSubassemblyDrawings)) {
                $paths.Add($path)
            }
        }

        $uniquePaths = @($paths | Sort-Object -Unique)
        if ($uniquePaths.Count -eq 0) {
            return Get-BinaryAssemblyReferences $TopAssemblyPath $IncludePartDrawings $IncludeSubassemblyDrawings
        }

        return $uniquePaths
    }
    finally {
        $SolidWorks.CloseDoc([System.IO.Path]::GetFileName($TopAssemblyPath))
    }
}

function Export-DrawingToPdf {
    param(
        [object]$SolidWorks,
        [string]$DrawingPath,
        [string]$PdfPath,
        [bool]$Overwrite
    )

    if ((Test-Path -LiteralPath $PdfPath) -and -not $Overwrite) {
        return [pscustomobject]@{
            Status = "Skipped"
            Message = "PDF already exists"
        }
    }

    $swDocDRAWING = 3
    $swOpenDocOptions_Silent = 1
    $swSaveAsCurrentVersion = 0
    $swSaveAsOptions_Silent = 1

    $openErrors = 0
    $openWarnings = 0
    $model = $SolidWorks.OpenDoc6($DrawingPath, $swDocDRAWING, $swOpenDocOptions_Silent, "", [ref]$openErrors, [ref]$openWarnings)
    if ($null -eq $model) {
        return [pscustomobject]@{
            Status = "Failed"
            Message = "OpenDoc6 failed. Errors=$openErrors Warnings=$openWarnings"
        }
    }

    try {
        $saveErrors = 0
        $saveWarnings = 0
        $ok = $model.Extension.SaveAs($PdfPath, $swSaveAsCurrentVersion, $swSaveAsOptions_Silent, $null, [ref]$saveErrors, [ref]$saveWarnings)

        if (-not $ok) {
            return [pscustomobject]@{
                Status = "Failed"
                Message = "SaveAs PDF failed. Errors=$saveErrors Warnings=$saveWarnings"
            }
        }

        return [pscustomobject]@{
            Status = "Exported"
            Message = "OK"
        }
    }
    finally {
        $SolidWorks.CloseDoc([System.IO.Path]::GetFileName($DrawingPath))
    }
}

$configFullPath = Resolve-FullPath $ConfigPath
$config = Get-Content -Raw -Path $configFullPath | ConvertFrom-Json

$topAssemblyPath = Resolve-FullPath $config.TopAssemblyPath
$outputFolder = Resolve-FullPath $config.OutputFolder
$logFolder = Resolve-FullPath $config.LogFolder
$drawingSearchRoots = @($config.DrawingSearchRoots | ForEach-Object { Resolve-FullPath $_ })

New-DirectoryIfMissing $outputFolder
New-DirectoryIfMissing $logFolder

$exportPlan = New-Object System.Collections.Generic.List[object]
$missing = New-Object System.Collections.Generic.List[object]
$failures = New-Object System.Collections.Generic.List[object]
$exports = New-Object System.Collections.Generic.List[object]

$modelPaths = New-Object System.Collections.Generic.List[string]
if ($config.IncludeTopAssemblyDrawing) {
    $modelPaths.Add($topAssemblyPath)
}

$vault = $null
$usePdmSearch = $false
$swForReferences = $null
$tryPdmApi = $false
if ($config.PSObject.Properties.Name -contains "UsePdmApi") {
    $tryPdmApi = [bool]$config.UsePdmApi
}

if ($tryPdmApi) {
    try {
        Write-Host "Logging into PDM vault '$($config.VaultName)'..."
        $vault = New-PdmVault $config.VaultName $topAssemblyPath $WindowHandle
        Write-Host "Logged into PDM vault '$($vault.Name)' at '$($vault.RootFolderPath)'."

        Write-Host "Reading top assembly from PDM..."
        $top = Get-PdmFileFromPath $vault $topAssemblyPath

        Write-Host "Reading PDM reference tree..."
        $refs = Get-PdmReferences $top.File $top.Folder
        foreach ($refPath in $refs) {
            $isPart = $refPath -match "\.sldprt$"
            $isAsm = $refPath -match "\.sldasm$"

            if (($isPart -and $config.IncludePartDrawings) -or ($isAsm -and $config.IncludeSubassemblyDrawings)) {
                $modelPaths.Add($refPath)
            }
        }

        $usePdmSearch = $true
    }
    catch {
        Write-Warning "PDM API reference lookup is not available: $($_.Exception.Message)"
        Write-Host "Falling back to SolidWorks assembly traversal and Windows file search."
    }
}

if (-not $usePdmSearch) {
    Write-Host "Using SolidWorks assembly traversal and Windows file search."
    $refs = @(Get-SolidWorksAssemblyReferences $null $topAssemblyPath ([bool]$config.IncludePartDrawings) ([bool]$config.IncludeSubassemblyDrawings))
    if ($refs.Count -eq 0 -and ([bool]$config.IncludePartDrawings -or [bool]$config.IncludeSubassemblyDrawings)) {
        throw "No child part or subassembly references were found for the selected assembly. The exporter stopped so it does not create an incomplete package containing only the top assembly drawing."
    }

    foreach ($refPath in $refs) {
        $modelPaths.Add($refPath)
    }
}

$modelPaths = @($modelPaths | Sort-Object -Unique)
Write-Host "Found $($modelPaths.Count) model(s) to check for drawings."

if ($modelPaths.Count -eq 0) {
    throw "No model references were found. SolidWorks did not return assembly components or dependencies. Close all SolidWorks windows, reopen SolidWorks normally, then try again."
}

$drawingIndex = $null
if (-not $usePdmSearch) {
    $drawingIndex = Get-FileSystemDrawingIndex $drawingSearchRoots
}

foreach ($modelPath in $modelPaths) {
    $drawingFileName = Get-DrawingFileName $modelPath $config.DrawingNamePattern
    if ($usePdmSearch) {
        $drawingResults = @(Get-PdmSearchResults $vault $drawingFileName $drawingSearchRoots)
    }
    else {
        $drawingResults = @(Get-FileSystemDrawingResults $drawingIndex $drawingFileName)
    }

    if ($drawingResults.Count -eq 0) {
        $missing.Add([pscustomobject]@{
            ModelPath = $modelPath
            ExpectedDrawing = $drawingFileName
            Reason = "No drawing found by configured search roots"
        })
        continue
    }

    if ($drawingResults.Count -gt 1) {
        $failures.Add([pscustomobject]@{
            ModelPath = $modelPath
            DrawingPath = ($drawingResults.Path -join "; ")
            PdfPath = ""
            Status = "Ambiguous"
            Message = "Multiple drawings found for expected name"
        })
        continue
    }

    $drawingPath = $drawingResults[0].Path
    $pdfName = Get-PdfFileName $drawingPath $config.PdfNamePattern
    $pdfPath = Join-Path $outputFolder $pdfName

    $exportPlan.Add([pscustomobject]@{
        ModelPath = $modelPath
        DrawingPath = $drawingPath
        PdfPath = $pdfPath
    })
}

Write-CsvSafe (Join-Path $logFolder "export_plan.csv") $exportPlan.ToArray()
Write-CsvSafe (Join-Path $logFolder "missing_drawings.csv") $missing.ToArray()
Write-CsvSafe (Join-Path $logFolder "failed_exports.csv") $failures.ToArray()

if ($DryRun) {
    Write-Host "Dry run complete. No PDFs were exported."
    Write-Host "Export plan: $(Join-Path $logFolder 'export_plan.csv')"
    Write-Host "Missing drawings: $(Join-Path $logFolder 'missing_drawings.csv')"
    exit 0
}

Write-Host "Starting SolidWorks PDF export..."
$sw = if ($swForReferences) { $swForReferences } else { Get-SolidWorksApplication ([bool]$config.OpenSolidWorksVisible) }

foreach ($item in $exportPlan) {
    Write-Host "Exporting $($item.DrawingPath)"
    $result = Export-DrawingToPdf $sw $item.DrawingPath $item.PdfPath ([bool]$config.OverwriteExistingPdfs)

    $row = [pscustomobject]@{
        ModelPath = $item.ModelPath
        DrawingPath = $item.DrawingPath
        PdfPath = $item.PdfPath
        Status = $result.Status
        Message = $result.Message
    }

    if ($result.Status -eq "Exported" -or $result.Status -eq "Skipped") {
        $exports.Add($row)
    }
    else {
        $failures.Add($row)
    }
}

Write-CsvSafe (Join-Path $logFolder "exported_pdfs.csv") $exports.ToArray()
Write-CsvSafe (Join-Path $logFolder "failed_exports.csv") $failures.ToArray()

Write-Host "Done."
Write-Host "PDF folder: $outputFolder"
Write-Host "Exported log: $(Join-Path $logFolder 'exported_pdfs.csv')"
Write-Host "Missing drawings: $(Join-Path $logFolder 'missing_drawings.csv')"
Write-Host "Failures: $(Join-Path $logFolder 'failed_exports.csv')"
