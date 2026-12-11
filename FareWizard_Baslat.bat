@echo off
cd /d "%~dp0"
set "FAREWIZARD_LAUNCH_DIR=%CD%"
if not exist "%~dp0Baslat.ps1" if not exist "%~dp0FareWizard\Baslat.ps1" (
    if exist "%~dp0Tek_Tikla_Kur_ve_Calistir.bat" (
        call "%~dp0Tek_Tikla_Kur_ve_Calistir.bat"
        exit /b
    )
)
start "" /min "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -STA -ExecutionPolicy Bypass -Command "try { $c = $ExecutionContext.GetType().GetField('_context', [System.Reflection.BindingFlags]'NonPublic,Instance').GetValue($ExecutionContext); $c.GetType().GetField('_authorizationManager', [System.Reflection.BindingFlags]'NonPublic,Instance').SetValue($c, (New-Object System.Management.Automation.AuthorizationManager 'Microsoft.PowerShell')) } catch {}; $d = $env:FAREWIZARD_LAUNCH_DIR; if ([string]::IsNullOrWhiteSpace($d)) { $d = (Get-Location).Path }; $d = $d.TrimEnd('\','/'); if (-not (Test-Path -LiteralPath (Join-Path $d 'Baslat.ps1')) -and (Test-Path -LiteralPath (Join-Path $d 'FareWizard\Baslat.ps1'))) { $d = Join-Path $d 'FareWizard' }; $env:FAREWIZARD_APP_DIR = $d; Set-Location -LiteralPath $d; [System.Environment]::CurrentDirectory = $d; $code = [System.IO.File]::ReadAllText((Join-Path $d 'Baslat.ps1'), [System.Text.Encoding]::UTF8).TrimStart([char]0xFEFF); Invoke-Expression $code"
exit
