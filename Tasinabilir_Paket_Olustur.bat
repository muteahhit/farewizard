@echo off
cd /d "%~dp0"
echo ================================================================
echo   Fare Wizard - Tasinabilir Kurumsal ZIP Paketi Olusturuluyor
echo ================================================================
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -STA -ExecutionPolicy Bypass -File ".\Build_Portable_Zip.ps1"
if %ERRORLEVEL% EQU 0 (
    echo [BASARILI] FareWizard_Tasinabilir_Paket.zip olusturuldu!
) else (
    echo [HATA] Paket olusturulurken hata olustu!
)
pause
