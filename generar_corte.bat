@echo off
chcp 65001 >nul
REM ============================================================
REM  generar_corte.bat - LaCardio . Radicacion
REM  chcp 65001 fija UTF-8 para tildes en rutas.
REM  Genera el CORTE de cargue: solo las lineas del plano que NO
REM  han salido en cortes anteriores. Programado 5:00 y 17:00.
REM ============================================================

REM ----------------- CONFIGURACION (edita solo esto) ----------
set "CARPETAPLANO=C:\Users\ntafur\OneDrive - Fundacion Cardioinfantil\planos generados\plano"
set "CODIGO=C:\Radicacion"
REM Excel de relaciones de envio exportado de Servinte (n_factura, fec_envio).
REM Debe estar ACTUALIZADO antes de cada corte. Sin el no se genera corte.
set "RELACION=%CARPETAPLANO%\rln_envios.xlsx"
REM -------------------------------------------------------------

set "PLANO=%CARPETAPLANO%\radicacion_plano.txt"
set "CORTES=%CARPETAPLANO%\cortes"

if not exist "%CODIGO%\corridas" mkdir "%CODIGO%\corridas"

for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd"') do set "HOY=%%i"
set "LOGRUN=%CODIGO%\corridas\corte_%HOY%.log"

echo ============================================================>> "%LOGRUN%"
echo Corte: %date% %time%>> "%LOGRUN%"

set "PY=python"
where python >nul 2>&1 || set "PY=py"

"%PY%" "%CODIGO%\generar_corte.py" ^
    --plano "%PLANO%" ^
    --cortes "%CORTES%" ^
    --relacion "%RELACION%" >> "%LOGRUN%" 2>&1

set "CODIGOSALIDA=%ERRORLEVEL%"
echo Codigo de salida: %CODIGOSALIDA%>> "%LOGRUN%"

if /i "%1"=="" (
    echo.
    echo  Resultado del corte ^(codigo %CODIGOSALIDA%^):
    echo    0 = corte generado con registros nuevos
    echo    1 = sin novedad ^(no se genero archivo^)
    echo    2 = ERROR - revisa el log
    echo.
    echo  Log:    %LOGRUN%
    echo  Cortes: %CORTES%
    echo.
    pause
)

exit /b %CODIGOSALIDA%
