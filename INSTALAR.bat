@echo off
chcp 65001 >nul
rem Evita que PowerShell cargue modulos de otra version
set "PSModulePath="
set PYTHONUTF8=1
title Instalar MCP_Table_CPR
cd /d "%~dp0"
echo ============================================================
echo  MCP_Table_CPR 2.0.0
echo  Elaborado por: Ing. Carlos Alberto Caparo Challco
echo ============================================================
echo.
if not exist "server.py" goto sinextraer
if not exist "MCP_Table_CPR.extension\startup.py" goto sinextraer

:abiertos
set "ABIERTO="
tasklist /fi "imagename eq Revit.exe" 2>nul | find /i "Revit.exe" >nul && set "ABIERTO=Revit"
tasklist /fi "imagename eq Claude.exe" 2>nul | find /i "Claude.exe" >nul && set "ABIERTO=%ABIERTO% Claude"
if not defined ABIERTO goto uv
echo Todavia esta abierto: %ABIERTO%
echo Guarda tu trabajo y cierralo. A Claude cierralo tambien junto al reloj: clic derecho, Salir.
choice /c RC /m "R = volver a revisar, C = continuar de todos modos"
if errorlevel 2 goto uv
echo.
goto abiertos

:uv
set "UV=uv"
where uv >nul 2>nul && goto probar
set "UV=%USERPROFILE%\.local\bin\uv.exe"
if exist "%UV%" goto probar
echo Falta uv, el programa gratuito que instala Python y las librerias.
echo Se descarga de su pagina oficial: https://astral.sh/uv
if "%MCP_TABLE_CPR_SI%"=="1" goto traeruv
choice /c SN /m "Instalarlo ahora (S = si, N = no)"
if errorlevel 2 goto cancelado
:traeruv
powershell -NoProfile -ExecutionPolicy ByPass -Command "irm https://astral.sh/uv/install.ps1 | iex" <nul
if not exist "%UV%" goto sinuv

:probar
echo.
echo Paso 1 de 2. Preparando y probando. La primera vez puede tardar unos minutos.
"%UV%" run probar.py <nul
if errorlevel 1 goto fallo
echo.
echo Paso 2 de 2. Registrando en Claude y en pyRevit.
set "EXCEL=%USERPROFILE%\Documents\Excel-Revit"
if not exist "%EXCEL%" mkdir "%EXCEL%"
"%UV%" run registrar.py "%EXCEL%"
if errorlevel 1 goto fallo
echo.
echo INSTALACION TERMINADA.
echo No muevas ni borres esta carpeta: Claude usa el MCP desde aqui.
echo Tus Excel se guardan en: %EXCEL%
echo Ahora abre Revit con un proyecto y despues Claude Desktop.
goto fin

:sinextraer
echo Faltan archivos. Primero extrae el ZIP: clic derecho, Extraer todo. Despues abre la carpeta extraida.
goto fin
:sinuv
echo No se pudo instalar uv. Revisa tu internet o los permisos de la empresa y vuelve a intentar.
goto fin
:cancelado
echo Instalacion cancelada. No se cambio nada.
goto fin
:fallo
echo.
echo NO SE COMPLETO. Si no lo cancelaste tu, toma una captura de esta ventana.
:fin
echo.
pause
