$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$appRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location -LiteralPath $appRoot

Get-ChildItem -LiteralPath $appRoot -Filter "*.exe" -File -Force -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
Get-ChildItem -LiteralPath $appRoot -Recurse -File -Force -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue

$utf8WithBom = New-Object System.Text.UTF8Encoding($true)
Get-ChildItem -LiteralPath $appRoot -Recurse -File | Where-Object { $_.Extension -in @(".cs", ".ps1") } | ForEach-Object {
    try {
        $rb = [System.IO.File]::ReadAllBytes($_.FullName)
        if (-not ($rb.Length -ge 3 -and $rb[0] -eq 0xEF -and $rb[1] -eq 0xBB -and $rb[2] -eq 0xBF)) {
            $txt = [System.IO.File]::ReadAllText($_.FullName, [System.Text.Encoding]::UTF8)
            [System.IO.File]::WriteAllText($_.FullName, $txt, $utf8WithBom)
        }
    } catch { }
}

$tempStage = Join-Path ([System.IO.Path]::GetTempPath()) ("FareWizard_Portable_Stage_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
$stageAppDir = Join-Path $tempStage "FareWizard"
New-Item -ItemType Directory -Path $stageAppDir -Force | Out-Null

try {
    $rootFiles = Get-ChildItem -LiteralPath $appRoot -File | Where-Object {
        $_.Extension -notin @(".zip", ".exe", ".pdb", ".tmp", ".log", ".xlsx") -and $_.Name -notlike ".git*"
    }
    foreach ($f in $rootFiles) {
        Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $stageAppDir $f.Name) -Force
    }

    foreach ($rootLauncher in @("Tek_Tikla_Kur_ve_Calistir.bat", "FareWizard_Baslat.bat", "Onar_ve_Ac.bat", "KULLANIM_KILAVUZU.txt")) {
        $srcL = Join-Path $appRoot $rootLauncher
        if (Test-Path -LiteralPath $srcL) {
            Copy-Item -LiteralPath $srcL -Destination (Join-Path $tempStage $rootLauncher) -Force
        }
    }

    $stagedCfgPath = Join-Path $stageAppDir "config.json"
    if (Test-Path -LiteralPath $stagedCfgPath) {
        try {
            $cfgRaw = [System.IO.File]::ReadAllText($stagedCfgPath, [System.Text.Encoding]::UTF8)
            $cfgRaw = [System.Text.RegularExpressions.Regex]::Replace($cfgRaw, '"LastAllDataFilePath"\s*:\s*"[^"]*"', '"LastAllDataFilePath": ""')
            [System.IO.File]::WriteAllText($stagedCfgPath, $cfgRaw, $utf8WithBom)
        } catch { }
    }

    $srcDir = Join-Path $appRoot "src"
    if (Test-Path -LiteralPath $srcDir) {
        $stageSrc = Join-Path $stageAppDir "src"
        Get-ChildItem -LiteralPath $srcDir -Recurse -Filter "*.cs" | ForEach-Object {
            $rel = $_.FullName.Substring($srcDir.Length).TrimStart('\', '/')
            $dest = Join-Path $stageSrc $rel
            $destParent = Split-Path -Parent $dest
            if (-not (Test-Path -LiteralPath $destParent)) {
                New-Item -ItemType Directory -Path $destParent -Force | Out-Null
            }
            Copy-Item -LiteralPath $_.FullName -Destination $dest -Force
        }
    }

    $dataDir = Join-Path $appRoot "data"
    if (Test-Path -LiteralPath $dataDir) {
        $stageData = Join-Path $stageAppDir "data"
        New-Item -ItemType Directory -Path $stageData -Force | Out-Null
        Get-ChildItem -LiteralPath $dataDir -Recurse -File | Where-Object {
            $_.Extension -notin @(".tmp", ".lock")
        } | ForEach-Object {
            $rel = $_.FullName.Substring($dataDir.Length).TrimStart('\', '/')
            $dest = Join-Path $stageData $rel
            $destParent = Split-Path -Parent $dest
            if (-not (Test-Path -LiteralPath $destParent)) {
                New-Item -ItemType Directory -Path $destParent -Force | Out-Null
            }
            Copy-Item -LiteralPath $_.FullName -Destination $dest -Force
        }
    }

    $zipInsideApp = Join-Path $appRoot "FareWizard_Tasinabilir_Paket.zip"
    $desktopDir = [Environment]::GetFolderPath("Desktop")
    $zipOnDesktop = Join-Path $desktopDir "FareWizard_Tasinabilir_Paket.zip"

    if (Test-Path -LiteralPath $zipInsideApp) {
        Remove-Item -LiteralPath $zipInsideApp -Force
    }

    $fsOut = New-Object System.IO.FileStream($zipInsideApp, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite)
    $zipArchive = New-Object System.IO.Compression.ZipArchive($fsOut, [System.IO.Compression.ZipArchiveMode]::Create, $false)
    try {
        $allStagedFiles = Get-ChildItem -LiteralPath $tempStage -Recurse -File
        foreach ($sf in $allStagedFiles) {
            $entryName = $sf.FullName.Substring($tempStage.Length).TrimStart('\', '/').Replace('\', '/')
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zipArchive, $sf.FullName, $entryName, [System.IO.Compression.CompressionLevel]::Optimal)
        }
    }
    finally {
        $zipArchive.Dispose()
        $fsOut.Dispose()
    }

    Unblock-File -LiteralPath $zipInsideApp -ErrorAction SilentlyContinue
    Copy-Item -LiteralPath $zipInsideApp -Destination $zipOnDesktop -Force
    Unblock-File -LiteralPath $zipOnDesktop -ErrorAction SilentlyContinue

    $zipInfo = Get-Item -LiteralPath $zipInsideApp
    Write-Host ("[OK] Fare Wizard Tasinabilir Paket olusturuldu: " + $zipInsideApp + " (" + [Math]::Round($zipInfo.Length / 1KB, 1) + " KB)")
    Write-Host ("[OK] Masaustu kopyasi hazir: " + $zipOnDesktop)
}
finally {
    if (Test-Path -LiteralPath $tempStage) {
        Remove-Item -LiteralPath $tempStage -Recurse -Force -ErrorAction SilentlyContinue
    }
}
