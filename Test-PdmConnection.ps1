param(
    [string]$VaultPath = "C:\Con-Tek PDM Vault",
    [string]$AssemblyPath = "",
    [string]$UserName = "",
    [switch]$PromptForPassword
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = "Continue"

function Write-Result {
    param(
        [string]$Name,
        [string]$Value
    )

    Write-Host ("{0}: {1}" -f $Name, $Value)
}

$vault = New-Object -ComObject "ConisioLib.EdmVault"

Write-Result "PDM COM" "OK"
Write-Result "Vault path exists" (Test-Path -LiteralPath $VaultPath)

try {
    Write-Result "Vault from path" $vault.GetVaultNameFromPath($VaultPath)
}
catch {
    Write-Result "Vault from path" "FAILED - $($_.Exception.Message)"
}

if ($AssemblyPath) {
    try {
        Write-Result "Vault from assembly" $vault.GetVaultNameFromPath($AssemblyPath)
    }
    catch {
        Write-Result "Vault from assembly" "FAILED - $($_.Exception.Message)"
    }
}

try {
    $vaultName = if ($AssemblyPath) { $vault.GetVaultNameFromPath($AssemblyPath) } else { $vault.GetVaultNameFromPath($VaultPath) }
    Write-Result "Trying LoginAuto" $vaultName
    $vault.LoginAuto($vaultName, 0)
    Write-Result "Logged in" $vault.IsLoggedIn
    Write-Result "Vault name" $vault.Name
    Write-Result "Root folder" $vault.RootFolderPath
}
catch {
    Write-Result "LoginAuto" "FAILED - $($_.Exception.Message)"
    try {
        Write-Result "PDM error" $vault.GetErrorString($_.Exception.HResult)
    }
    catch {
    }
}

if (-not $vault.IsLoggedIn -and ($PromptForPassword -or $UserName)) {
    if (-not $UserName -or $UserName -eq "your-pdm-user") {
        $UserName = Read-Host "PDM username"
    }

    $password = ""
    if ($PromptForPassword) {
        $securePassword = Read-Host "PDM password" -AsSecureString
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($securePassword)
        try {
            $password = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
        }
        finally {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        }
    }

    try {
        $credentialVault = New-Object -ComObject "ConisioLib.EdmVault"
        $vaultName = if ($AssemblyPath) { $credentialVault.GetVaultNameFromPath($AssemblyPath) } else { $credentialVault.GetVaultNameFromPath($VaultPath) }
        Write-Result "Trying Login with PDM credentials" $vaultName
        $credentialVault.Login($UserName, $password, $vaultName)
        $vault = $credentialVault
        Write-Result "Logged in" $vault.IsLoggedIn
        Write-Result "Vault name" $vault.Name
        Write-Result "Root folder" $vault.RootFolderPath
    }
    catch {
        Write-Result "PDM credential Login" "FAILED - $($_.Exception.Message)"
        try {
            Write-Result "PDM error" $credentialVault.GetErrorString($_.Exception.HResult)
        }
        catch {
        }
    }
}

if (-not $vault.IsLoggedIn -and $UserName) {
    try {
        $windowsVault = New-Object -ComObject "ConisioLib.EdmVault"
        $vaultName = if ($AssemblyPath) { $windowsVault.GetVaultNameFromPath($AssemblyPath) } else { $windowsVault.GetVaultNameFromPath($VaultPath) }
        Write-Result "Trying LogInWindowsUser with credentials" $vaultName
        $windowsVault.LogInWindowsUser($UserName, $password, $vaultName)
        $vault = $windowsVault
        Write-Result "Logged in" $vault.IsLoggedIn
        Write-Result "Vault name" $vault.Name
        Write-Result "Root folder" $vault.RootFolderPath
    }
    catch {
        Write-Result "LogInWindowsUser" "FAILED - $($_.Exception.Message)"
        try {
            Write-Result "PDM error" $windowsVault.GetErrorString($_.Exception.HResult)
        }
        catch {
        }
    }
}
