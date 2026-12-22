@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

echo ============================================================
echo   Compilador del instalador offline de Auto-Idealista
echo ============================================================
echo.

echo [1/3] Compilando guia de usuario PDF desde GUIA_USUARIO.md...
".venv\Scripts\python.exe" "compilar_guia_pdf.py"
if errorlevel 1 (
    echo [ERROR] Fallo la compilacion de Guia_AutoIdealista.pdf.
    pause
    exit /b 1
)

echo.
echo [2/3] Preparando runtime portable de Python 3.12 (firmado por PSF)...
".venv\Scripts\python.exe" "build_portable_runtime.py"
if errorlevel 1 (
    echo [ERROR] Fallo la preparacion del runtime portable de Python.
    pause
    exit /b 1
)

set "ISCC="
if exist "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" set "ISCC=C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
if exist "C:\Program Files\Inno Setup 6\ISCC.exe" set "ISCC=C:\Program Files\Inno Setup 6\ISCC.exe"
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"

if "%ISCC%"=="" (
    echo [ERROR] No se encontro Inno Setup 6 (ISCC.exe).
    echo Instalalo con: winget install -e --id JRSoftware.InnoSetup
    pause
    exit /b 1
)

echo.
echo [3/3] Generando instalador offline Setup_AutoIdealista.exe con Inno Setup...
"%ISCC%" "installer\AutoIdealista.iss"
if errorlevel 1 (
    echo [ERROR] Fallo la generacion del instalador con Inno Setup.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   COMPILACION COMPLETADA CORRECTAMENTE
echo   Instalador: %~dp0installer\output\Setup_AutoIdealista.exe
echo ============================================================
pause
endlocal
