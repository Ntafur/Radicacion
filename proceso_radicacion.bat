@echo off
chcp 65001 >nul
REM ============================================================
REM  proceso_radicacion.bat - LaCardio . Radicacion
REM  ORQUESTADOR: corre en secuencia
REM     1) convertir_certificados.bat  (alimenta el plano)
REM     2) generar_corte.bat           (genera el delta para Servinte)
REM  Pensado para el Programador de tareas: 7:00 a.m. y 7:00 p.m.
REM  Se ejecuta en modo silencioso (pasa el argumento "auto" a los
REM  sub-bat para que no muestren pausa).
REM ============================================================

set "CODIGO=C:\Radicacion"

for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd"') do set "HOY=%%i"
set "LOGPROC=%CODIGO%\corridas\proceso_%HOY%.log"
if not exist "%CODIGO%\corridas" mkdir "%CODIGO%\corridas"

echo ============================================================>> "%LOGPROC%"
echo Proceso iniciado: %date% %time%>> "%LOGPROC%"

REM ---- Paso 1: conversion de certificados al plano ----
echo [1/2] Convirtiendo certificados...>> "%LOGPROC%"
call "%CODIGO%\convertir_certificados.bat" auto
set "RC_CONV=%ERRORLEVEL%"
echo     convertir_certificados.bat termino con codigo %RC_CONV%>> "%LOGPROC%"

REM Codigo 2 = error fatal en la conversion. Se detiene: no tiene
REM sentido generar un corte si el plano pudo no actualizarse.
if "%RC_CONV%"=="2" (
    echo     ERROR en conversion. No se genera corte.>> "%LOGPROC%"
    echo Proceso abortado: %date% %time%>> "%LOGPROC%"
    exit /b 2
)

REM ---- Paso 2: generar el corte para Servinte ----
echo [2/2] Generando corte...>> "%LOGPROC%"
call "%CODIGO%\generar_corte.bat" auto
set "RC_CORTE=%ERRORLEVEL%"
echo     generar_corte.bat termino con codigo %RC_CORTE%>> "%LOGPROC%"

echo Proceso finalizado: %date% %time%>> "%LOGPROC%"

REM Codigo del proceso: 0 si se genero un corte con novedad,
REM 1 si todo corrio bien pero sin registros nuevos, 2 si hubo error.
if "%RC_CORTE%"=="2" exit /b 2
if "%RC_CORTE%"=="0" exit /b 0
exit /b 1
