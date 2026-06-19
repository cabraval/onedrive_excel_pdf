@echo off
cd /d "%~dp0"

if exist config.json (
    echo Ya existe config.json.
) else (
    copy config.example.json config.json >nul
    echo Se creo config.json.
)

echo.
echo Edita las rutas reales de OneDrive, salida y firma.
notepad config.json
pause
