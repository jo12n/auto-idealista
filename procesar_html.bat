@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

if not exist "html_entrada" mkdir "html_entrada"
if not exist "logs" mkdir "logs"

if not exist ".venv\Scripts\activate.bat" (
    echo [ERROR] No se encontro el entorno virtual .venv
    pause
    exit /b 1
)

call ".venv\Scripts\activate.bat"
python -u "procesar_html.py"
set "EXIT_CODE=%ERRORLEVEL%"

echo.
echo Proceso finalizado (codigo %EXIT_CODE%). Revisa la carpeta en html_entrada, obra_nueva.xlsx y logs\procesar_html.log.
pause
endlocal & exit /b %EXIT_CODE%
