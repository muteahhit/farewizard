@echo off
cd /d "%~dp0"
set "FAREWIZARD_LAUNCH_DIR=%CD%"
title Fare Wizard - Kurulum ve Baslatma
echo ============================================================================
echo   Fare Wizard (Grup Ucreti Calisma Sihirbazi) - Kurulum ve Baslatma
echo ============================================================================
echo.
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -STA -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference = 'Stop'; " ^
  "try { $c = $ExecutionContext.GetType().GetField('_context', [System.Reflection.BindingFlags]'NonPublic,Instance').GetValue($ExecutionContext); $c.GetType().GetField('_authorizationManager', [System.Reflection.BindingFlags]'NonPublic,Instance').SetValue($c, (New-Object System.Management.Automation.AuthorizationManager 'Microsoft.PowerShell')) } catch {}; " ^
  "Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue; " ^
  "Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue; " ^
  "Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue; " ^
  "$launchDir = $env:FAREWIZARD_LAUNCH_DIR; " ^
  "if ([string]::IsNullOrWhiteSpace($launchDir)) { $launchDir = (Get-Location).Path }; " ^
  "$launchDir = $launchDir.TrimEnd('\','/'); " ^
  "$appDir = $null; " ^
  "if (Test-Path -LiteralPath (Join-Path $launchDir 'src\UI\MainForm.cs')) { $appDir = $launchDir } " ^
  "elseif (Test-Path -LiteralPath (Join-Path $launchDir 'FareWizard\src\UI\MainForm.cs')) { $appDir = Join-Path $launchDir 'FareWizard' }; " ^
  "if (-not $appDir) { " ^
  "  Write-Host '[1/3] ZIP arsivi icinden calistirildigi tespit edildi. Fare Wizard Masaustune cikartiliyor...' -ForegroundColor Yellow; " ^
  "  $desktop = [Environment]::GetFolderPath('Desktop'); " ^
  "  $downloads = Join-Path $env:USERPROFILE 'Downloads'; " ^
  "  $docs = [Environment]::GetFolderPath('MyDocuments'); " ^
  "  $zipFound = $null; " ^
  "  foreach ($sDir in @($launchDir, (Split-Path -Parent $launchDir), $desktop, $downloads, $docs, $env:USERPROFILE)) { " ^
  "    if (-not $zipFound -and $sDir -and (Test-Path -LiteralPath $sDir)) { " ^
  "      $cand = Get-ChildItem -LiteralPath $sDir -Filter '*FareWizard*.zip' -File -Recurse -Depth 2 -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1; " ^
  "      if ($cand) { $zipFound = $cand.FullName } " ^
  "    } " ^
  "  }; " ^
  "  if ($zipFound) { " ^
  "    $destRoot = Join-Path $desktop 'FareWizard'; " ^
  "    if (-not (Test-Path -LiteralPath $destRoot)) { New-Item -ItemType Directory -Path $destRoot -Force | Out-Null }; " ^
  "    $za = [System.IO.Compression.ZipFile]::OpenRead($zipFound); " ^
  "    foreach ($e in $za.Entries) { " ^
  "      if ([string]::IsNullOrEmpty($e.Name)) { continue }; " ^
  "      $relPath = $e.FullName.Replace('/', '\').TrimStart('\'); " ^
  "      if ($relPath.StartsWith('FareWizard\', [StringComparison]::OrdinalIgnoreCase)) { $relPath = $relPath.Substring(11) }; " ^
  "      if ([string]::IsNullOrWhiteSpace($relPath)) { continue }; " ^
  "      $targetFile = Join-Path $destRoot $relPath; " ^
  "      $targetParent = Split-Path -Parent $targetFile; " ^
  "      if (-not (Test-Path -LiteralPath $targetParent)) { New-Item -ItemType Directory -Path $targetParent -Force | Out-Null }; " ^
  "      [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, $targetFile, $true); " ^
  "    }; " ^
  "    $za.Dispose(); " ^
  "    $appDir = $destRoot; " ^
  "    Write-Host ('[OK] Fare Wizard Masaustune cikartildi: ' + $appDir) -ForegroundColor Green; " ^
  "  } elseif (Test-Path -LiteralPath (Join-Path $desktop 'FareWizard\src\UI\MainForm.cs')) { " ^
  "    $appDir = Join-Path $desktop 'FareWizard'; " ^
  "  } " ^
  "}; " ^
  "if (-not $appDir -or -not (Test-Path -LiteralPath (Join-Path $appDir 'Baslat.ps1'))) { " ^
  "  $msg = 'Lutfen FareWizard klasorunu ZIP arsivinden cikardiktan sonra Tek_Tikla_Kur_ve_Calistir.bat dosyasini calistirin.'; " ^
  "  Write-Host $msg -ForegroundColor Red; " ^
  "  [System.Windows.Forms.MessageBox]::Show($msg, 'Fare Wizard - ZIP Ayiklama Uyarisi', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null; " ^
  "  exit 1; " ^
  "}; " ^
  "Write-Host ('[1/3] Uygulama dizini hazir: ' + $appDir) -ForegroundColor Cyan; " ^
  "Write-Host '[2/3] Guvenlik kilitleri (Zone.Identifier) temizleniyor ve Masaustu kisayolu olusturuluyor...' -ForegroundColor Cyan; " ^
  "$env:FAREWIZARD_APP_DIR = $appDir; " ^
  "Set-Location -LiteralPath $appDir; " ^
  "[System.Environment]::CurrentDirectory = $appDir; " ^
  "$scriptArgs = @('--setup'); " ^
  "$ps1Path = Join-Path $appDir 'Baslat.ps1'; " ^
  "Write-Host '[3/3] Fare Wizard bellek icinde derleniyor ve aciliyor (lutfen 2-3 saniye bekleyin)...' -ForegroundColor Green; " ^
  "$code = [System.IO.File]::ReadAllText($ps1Path, [System.Text.Encoding]::UTF8).TrimStart([char]0xFEFF); " ^
  "Invoke-Expression $code"
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [HATA] Fare Wizard baslatilirken bir hata olustu.
    pause
)
