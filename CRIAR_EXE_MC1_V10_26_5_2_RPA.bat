@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Automacao MC1 - RPA

echo ============================================================
echo AUTOMACAO MC1 - RPA
echo Painel CustomTkinter com rolagem
echo A automacao trabalha em uma copia temporaria da planilha.
echo ============================================================
echo.

set "SCRIPT=%~dp0AutomacaoMC1_V10_26_5_2_RPA.py"
set "APPNAME=AutomacaoMC1_RPA"

if not exist "%SCRIPT%" goto assets_error

where py >nul 2>nul
if errorlevel 1 goto try_python
set "PYLAUNCHER=py"
call :probe_launcher 3.14
call :probe_launcher 3.13
call :probe_launcher 3.12
call :probe_launcher 3.11
if defined PY_VER goto found_python

:try_python
where python >nul 2>nul
if errorlevel 1 goto no_python
python -c "import sys,tkinter,venv,struct; assert (3,11) <= sys.version_info[:2] < (3,15) and struct.calcsize('P') == 8" >nul 2>nul
if errorlevel 1 goto no_python
set "PY_VER=PATH"

:found_python
if /i "%PY_VER%"=="PATH" (
  set "BASEPY=python"
  set "VENV=%~dp0.build_venv_PATH"
) else (
  set "BASEPY=py -%PY_VER%"
  set "VENV=%~dp0.build_venv_%PY_VER%"
)
if exist "%VENV%\Scripts\python.exe" goto venv_ready
if exist "%VENV%" rmdir /s /q "%VENV%"
echo Criando ambiente virtual de compilacao com Python %PY_VER%...
%BASEPY% -m venv "%VENV%"
if errorlevel 1 goto venv_error

:venv_ready
set "PY=%VENV%\Scripts\python.exe"
if not exist "%PY%" goto venv_error
"%PY%" -c "import sys; print('Python selecionado:', sys.version)"
if errorlevel 1 goto erro

echo.
echo Atualizando ferramentas de compilacao...
"%PY%" -m pip install --upgrade pip setuptools wheel
if errorlevel 1 goto erro

echo.
echo Instalando dependencias...
"%PY%" -m pip install --upgrade pyinstaller playwright pyautogui pywinauto pyvda pywin32 pypdfium2 pillow customtkinter
if errorlevel 1 goto erro

echo.
echo Validando imports principais...
"%PY%" -c "import playwright, pyautogui, pywinauto, pyvda, win32com.client, win32print, pypdfium2, customtkinter; from PIL import Image, ImageWin; import tkinter; print('Dependencias principais OK')"
if errorlevel 1 goto erro

echo.
echo Validando sintaxe...
"%PY%" -m py_compile "%SCRIPT%"
if errorlevel 1 goto erro

if exist "build" rmdir /s /q "build"
if exist "dist\%APPNAME%" rmdir /s /q "dist\%APPNAME%"
if exist "%APPNAME%.spec" del /q "%APPNAME%.spec"

echo.
echo Compilando Automacao MC1 - RPA...
set "ASSET_ARGS="
if exist "%~dp0assets\Icone_RPA.ico" set "ASSET_ARGS=%ASSET_ARGS% --icon "%~dp0assets\Icone_RPA.ico" --add-data "%~dp0assets\Icone_RPA.ico;.""
if exist "%~dp0assets\Fundo_RPA.png" set "ASSET_ARGS=%ASSET_ARGS% --add-data "%~dp0assets\Fundo_RPA.png;.""

"%PY%" -m PyInstaller --noconfirm --clean --onedir --windowed ^
  --name "%APPNAME%" ^
  %ASSET_ARGS% ^
  --collect-all playwright ^
  --collect-all customtkinter ^
  --collect-all packaging ^
  --collect-all darkdetect ^
  --collect-submodules pywinauto ^
  --add-data "%~dp0hotpatch_engine.py;." ^
  --add-data "%~dp0ia_supervisor.py;." ^
  --hidden-import pythoncom ^
  --hidden-import pywintypes ^
  --hidden-import win32timezone ^
  --hidden-import hotpatch_engine ^
  --hidden-import ia_supervisor ^
  --hidden-import win32ui ^
  --hidden-import PIL.ImageWin ^
  "%SCRIPT%"
if errorlevel 1 goto erro

echo.
echo CONCLUIDO!
echo Executavel: dist\%APPNAME%\%APPNAME%.exe
echo Titulo da janela: Automacao MC1 - RPA
echo Mantenha toda a pasta dist\%APPNAME%, incluindo _internal.
pause
exit /b 0

:probe_launcher
if defined PY_VER exit /b 0
py -%~1 -c "import sys,tkinter,venv,struct; assert sys.version_info >= (3,11) and sys.version_info < (3,15) and struct.calcsize('P') == 8" >nul 2>nul
if not errorlevel 1 set "PY_VER=%~1"
exit /b 0

:assets_error
echo ERRO: faltam o script ou recursos necessarios.
echo Verifique se extraiu todos os arquivos do ZIP na mesma pasta.
pause
exit /b 1

:no_python
echo ERRO: nao encontrei Python 3.11-3.14 x64 com Tkinter e venv.
echo Execute py -0p para listar as instalacoes, ou instale Python x64 com Tcl/Tk e Python Launcher.
pause
exit /b 1

:venv_error
echo ERRO: nao foi possivel criar o ambiente virtual com Python %PY_VER%.
echo Apague a pasta .build_venv correspondente e tente novamente.
pause
exit /b 1

:erro
echo ERRO durante instalacao das dependencias ou compilacao. Copie o log acima.
pause
exit /b 1
