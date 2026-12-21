@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

echo ============================================================
echo   Publicar actualizacion de Auto-Idealista en GitHub
echo ============================================================
echo.

git status -s
echo.
set /p "MSG=Mensaje de la actualizacion (Enter para usar fecha actual): "
if "%MSG%"=="" set "MSG=Actualizacion %DATE% %TIME:~0,5%"

git add -A
git commit -m "%MSG%"
if errorlevel 1 (
    echo.
    echo No habia cambios nuevos que publicar (o fallo el commit).
    pause
    exit /b 0
)

echo.
echo Subiendo cambios a GitHub (origin main)...
git push origin main
if errorlevel 1 (
    echo [ERROR] No se pudo hacer git push. Revisa tu conexion o credenciales de GitHub.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   ACTUALIZACION PUBLICADA EN GITHUB CORRECTAMENTE
echo   En los demas PCs solo pulsa "Actualizar app" dentro del programa.
echo ============================================================
pause
endlocal
