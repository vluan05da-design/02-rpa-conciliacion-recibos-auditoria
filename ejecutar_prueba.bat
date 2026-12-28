@echo off
chcp 65001 >nul
title Conciliacion de Recibos y Auditoria - Demo Portafolio

echo ==================================================
echo   CONCILIACION DE RECIBOS Y AUDITORIA (DEMO)
echo ==================================================
echo.
echo   1. Regenerar datos crudos y ejecutar conciliacion
echo   2. Abrir Excel corporativo generado
echo   3. Abrir Reporte Ejecutivo PDF generado
echo   4. Correr pruebas unitarias (pytest)
echo.
set /p opcion="Elige una opcion (1, 2, 3 o 4): "

if "%opcion%"=="1" (
    python "%~dp0generar_datos_demo.py"
    python -m src.main
) else if "%opcion%"=="2" (
    start "" "%~dp0output_demo\Integracion_Recibos_Maya.xlsx"
) else if "%opcion%"=="3" (
    start "" "%~dp0output_demo\Reporte_Ejecutivo_Conciliacion.pdf"
) else if "%opcion%"=="4" (
    python -m pytest -v
) else (
    echo Opcion no valida.
)

echo.
pause
