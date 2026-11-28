@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === 1/3 Leyendo la planilla y generando data.js ===
python actualizar.py
if errorlevel 1 (echo ERROR al leer la planilla & pause & exit /b 1)
echo === 2/3 Preparando cambios ===
git add index.html data.js actualizar.py
git commit -m "Actualizacion de datos %date% %time%"
echo === 3/3 Publicando en GitHub ===
git push
echo.
echo Listo. En 1-2 minutos la pagina muestra los datos nuevos.
pause
