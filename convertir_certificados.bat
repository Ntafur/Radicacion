@echo off
REM ============================================================
REM  convertir_certificados.bat - LaCardio . Radicacion
REM  Entrada:  carpeta donde caen los certificados (se queda igual)
REM  Salida:   soportes procesados y plano consolidado en
REM            "planos generados", con backup diario del plano.
REM  Doble clic = corrida manual | Tarea programada = automatico
REM ============================================================

REM ----------------- CONFIGURACION (edita solo esto) ----------
set "ENTRADA=C:\Users\ntafur\OneDrive - Fundacion Cardioinfantil\Certificados de radicacion"
set "SOPORTES=C:\Users\ntafur\OneDrive - Fundacion Cardioinfantil\planos generados\soportes"
set "CARPETAPLANO=C:\Users\ntafur\OneDrive - Fundacion Cardioinfantil\planos generados\plano"
set "CODIGO=C:\Radicacion"
REM -------------------------------------------------------------

set "PLANO=%CARPETAPLANO%\radicacion_plano.txt"
set "LOGCSV=%CARPETAPLANO%\log_conversion.csv"
set "BACKUPS=%CARPETAPLANO%\backups"

REM Carpetas de trabajo (se crean solas si no existen)
if not exist "%SOPORTES%" mkdir "%SOPORTES%"
if not exist "%CARPETAPLANO%" mkdir "%CARPETAPLANO%"
if not exist "%BACKUPS%" mkdir "%BACKUPS%"
if not exist "%CODIGO%\corridas" mkdir "%CODIGO%\corridas"

REM Fecha de hoy AAAA-MM-DD (via PowerShell: independiente del formato regional)
for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd"') do set "HOY=%%i"
set "LOGRUN=%CODIGO%\corridas\corrida_%HOY%.log"

echo ============================================================>> "%LOGRUN%"
echo Corrida: %date% %time%>> "%LOGRUN%"

REM Detectar Python: primero 'python', si no existe usar el lanzador 'py'
set "PY=python"
where python >nul 2>&1 || set "PY=py"

"%PY%" "%CODIGO%\convertir_certificados.py" ^
    --entrada "%ENTRADA%" ^
    --salida "%PLANO%" ^
    --procesados "%SOPORTES%" ^
    --log "%LOGCSV%" >> "%LOGRUN%" 2>&1

set "CODIGOSALIDA=%ERRORLEVEL%"
echo Codigo de salida: %CODIGOSALIDA%>> "%LOGRUN%"

REM ---------- BACKUP DIARIO DEL PLANO (trazabilidad) ----------
REM Si la corrida agrego registros (0) y el plano existe, se copia a
REM backups\radicacion_plano_AAAA-MM-DD.txt. Si el mismo dia hay varias
REM corridas con novedad, el backup del dia se actualiza: siempre refleja
REM el estado final del plano de ese dia (lo que se va a cargar).
if "%CODIGOSALIDA%"=="0" if exist "%PLANO%" (
    copy /y "%PLANO%" "%BACKUPS%\radicacion_plano_%HOY%.txt" >nul
    echo Backup diario actualizado: radicacion_plano_%HOY%.txt>> "%LOGRUN%"
)

REM Si se ejecuto a mano (doble clic), mostrar el resultado en pantalla
if /i "%1"=="" (
    echo.
    echo  Resultado de la corrida ^(codigo %CODIGOSALIDA%^):
    echo    0 = agrego registros nuevos al plano ^(backup del dia actualizado^)
    echo    1 = corrio bien, sin novedad
    echo    2 = ERROR - revisa el log
    echo.
    echo  Log de la corrida: %LOGRUN%
    echo  Plano consolidado: %PLANO%
    echo  Backups diarios:   %BACKUPS%
    echo.
    pause
)

exit /b %CODIGOSALIDA%
