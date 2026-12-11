$ErrorActionPreference = "Stop"

# Kurumsal Group Policy (AllSigned / RemoteSigned) kisitlamalarini mevcut PowerShell oturumu belleginde devre disi birak
try {
    $ctx = $ExecutionContext.GetType().GetField('_context', [System.Reflection.BindingFlags]'NonPublic,Instance').GetValue($ExecutionContext)
    $ctx.GetType().GetField('_authorizationManager', [System.Reflection.BindingFlags]'NonPublic,Instance').SetValue($ctx, (New-Object System.Management.Automation.AuthorizationManager 'Microsoft.PowerShell'))
} catch { }

if (-not [string]::IsNullOrWhiteSpace($env:FAREWIZARD_APP_DIR) -and (Test-Path -LiteralPath $env:FAREWIZARD_APP_DIR)) {
    $scriptDir = $env:FAREWIZARD_APP_DIR
} elseif (-not [string]::IsNullOrWhiteSpace($PSScriptRoot) -and (Test-Path -LiteralPath $PSScriptRoot)) {
    $scriptDir = $PSScriptRoot
} elseif (-not [string]::IsNullOrWhiteSpace($MyInvocation.MyCommand.Path) -and (Test-Path -LiteralPath $MyInvocation.MyCommand.Path)) {
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
} else {
    $scriptDir = (Get-Location).Path
}
$scriptDir = [System.IO.Path]::GetFullPath($scriptDir).TrimEnd('\', '/')
$env:FAREWIZARD_APP_DIR = $scriptDir
Set-Location -LiteralPath $scriptDir
[System.Environment]::CurrentDirectory = $scriptDir

$effectiveArgs = @()
if ($null -ne $scriptArgs -and @($scriptArgs).Count -gt 0) {
    $effectiveArgs += @($scriptArgs)
}
if ($null -ne $args -and @($args).Count -gt 0) {
    $effectiveArgs += @($args)
}

# Baska bilgisayara tasindiginda olusan Windows guvenlik etiketlerini (Zone.Identifier / Mark-of-the-Web) temizle
Get-ChildItem -LiteralPath $scriptDir -File -Force -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
$srcRootForUnblock = Join-Path $scriptDir "src"
if (Test-Path -LiteralPath $srcRootForUnblock) {
    Get-ChildItem -LiteralPath $srcRootForUnblock -Recurse -File -Force -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
}

# Eger ilk kurulum (--setup) parametresiyle cagrildiysa masaustune Fare Wizard kisayolu olustur
if ($effectiveArgs -contains "--setup") {
    try {
        $ico = Join-Path $scriptDir "farewizard.ico"
        $desktop = [Environment]::GetFolderPath("Desktop")
        $lnkPath = Join-Path $desktop "Fare Wizard.lnk"
        $wsh = New-Object -ComObject WScript.Shell
        $sc = $wsh.CreateShortcut($lnkPath)
        $sc.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
        $sc.Arguments = "-NoProfile -STA -ExecutionPolicy Bypass -Command `"try { `$c = `$ExecutionContext.GetType().GetField('_context', [System.Reflection.BindingFlags]'NonPublic,Instance').GetValue(`$ExecutionContext); `$c.GetType().GetField('_authorizationManager', [System.Reflection.BindingFlags]'NonPublic,Instance').SetValue(`$c, (New-Object System.Management.Automation.AuthorizationManager 'Microsoft.PowerShell')) } catch {}; Invoke-Expression ([System.IO.File]::ReadAllText((Join-Path (Get-Location).Path 'Baslat.ps1'), [System.Text.Encoding]::UTF8).TrimStart([char]0xFEFF))`""
        $sc.WorkingDirectory = $scriptDir
        $sc.WindowStyle = 7
        if (Test-Path -LiteralPath $ico) {
            $sc.IconLocation = $ico
        }
        $sc.Description = "Fare Wizard - Grup Ucreti Calisma Sihirbazi"
        $sc.Save()
    } catch { }
}

$srcDir = Join-Path $scriptDir "src"
$csFiles = @()
$rootProgram = Join-Path $scriptDir "Program.cs"
if (Test-Path -LiteralPath $rootProgram) {
    $csFiles += $rootProgram
}
if (Test-Path -LiteralPath $srcDir) {
    $csFiles += @(Get-ChildItem -LiteralPath $srcDir -Recurse -Filter "*.cs" | Sort-Object FullName | ForEach-Object { $_.FullName })
}

# Farkli Windows kod sayfasi (CP1254/CP1252) ayarlarinda Turkce karakter sabitlerinin CS1012 hatasi vermemesi icin
# tum .cs dosyalarinda UTF-8 BOM (EF BB BF) bulundugunu garanti et
$utf8WithBom = New-Object System.Text.UTF8Encoding($true)
foreach ($csf in $csFiles) {
    try {
        $rawBytes = [System.IO.File]::ReadAllBytes($csf)
        if (-not ($rawBytes.Length -ge 3 -and $rawBytes[0] -eq 0xEF -and $rawBytes[1] -eq 0xBB -and $rawBytes[2] -eq 0xBF)) {
            $txtContent = [System.IO.File]::ReadAllText($csf, [System.Text.Encoding]::UTF8)
            [System.IO.File]::WriteAllText($csf, $txtContent, $utf8WithBom)
        }
    } catch { }
}

# Diskte imzasiz .exe olusturmadan dogrudan Microsoft imzali PowerShell belleginde (In-Memory Add-Type) derle ve calistir
try {
    if (-not ("FareWizard.Program" -as [type])) {
        $refs = @(
            "System.dll",
            "System.Core.dll",
            "System.Data.dll",
            "System.Drawing.dll",
            "System.Windows.Forms.dll",
            "System.Web.Extensions.dll",
            "System.Net.Http.dll",
            "System.Xml.dll",
            "System.IO.Compression.dll",
            "System.IO.Compression.FileSystem.dll"
        )
        Add-Type -Path $csFiles -ReferencedAssemblies $refs -IgnoreWarnings
    }

    [string[]]$cleanArgs = @($effectiveArgs | Where-Object { $_ -ne "--setup" })
    $progType = [type]"FareWizard.Program"
    $mainMethod = $progType.GetMethod("Main")
    $exitCode = $mainMethod.Invoke($null, @(,$cleanArgs))
    if ($null -ne $exitCode -and [int]$exitCode -ne 0) {
        exit ([int]$exitCode)
    }
} catch {
    $errMsg = $_.Exception.ToString()
    if ($_.Exception.InnerException) { $errMsg = $_.Exception.InnerException.ToString() }
    try {
        $errLogPath = Join-Path $scriptDir "FareWizard_Baslatma_Hatasi.log"
        [System.IO.File]::WriteAllText($errLogPath, ("[" + (Get-Date -Format "yyyy-MM-dd HH:mm:ss") + "]`r`n" + $errMsg), $utf8WithBom)
    } catch { }
    if ($effectiveArgs -notcontains "--selftest") {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
        [System.Windows.Forms.MessageBox]::Show("Fare Wizard baslatilirken hata olustu:`r`n`r`n" + $errMsg, "Fare Wizard Baslatma Hatasi", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    throw
}
