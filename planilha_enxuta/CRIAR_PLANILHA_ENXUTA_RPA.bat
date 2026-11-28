@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo AUTOMACAO MC1 - CRIAR PLANILHA ENXUTA PARA RPA
echo ============================================================
echo.
echo A planilha original nao sera alterada.
echo Feche a planilha no Excel antes de continuar.
echo A ferramenta cria uma NOVA copia XLSB e preserva o projeto VBA.
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0CRIAR_PLANILHA_ENXUTA_RPA.ps1"
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" echo O PowerShell retornou codigo %RC%. Confira a mensagem de erro.
pause
exit /b %RC%
