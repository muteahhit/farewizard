@echo off
cd /d "%~dp0"
echo ================================================================
echo   Fare Wizard - Bellek Ici Derleme ve Self-Test Dogrulamasi
echo ================================================================
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -STA -ExecutionPolicy Bypass -File ".\Baslat.ps1" --selftest
if %ERRORLEVEL% EQU 0 (
    echo [BASARILI] Tum Fare Wizard C# kaynak dosyalari bellekte derlendi ve self-test basariyla gecti!
) else (
    echo [HATA] Derleme veya test sirasinda hata olustu!
)
pause
