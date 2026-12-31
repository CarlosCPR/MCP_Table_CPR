@echo off
chcp 65001 >nul
rem Evita que PowerShell cargue modulos de otra version
set "PSModulePath="
title Instalar o actualizar MCP_Table_CPR
echo ============================================================
echo  MCP_Table_CPR: instalar o actualizar desde GitHub
echo  Elaborado por: Ing. Carlos Alberto Caparo Challco
echo  https://github.com/CarlosCPR/MCP_Table_CPR
echo ============================================================
echo.
set "ORIGEN=https://github.com/CarlosCPR/MCP_Table_CPR/releases/latest/download"
if defined MCP_TABLE_CPR_ORIGEN set "ORIGEN=%MCP_TABLE_CPR_ORIGEN%"
set "DESTINO=%LOCALAPPDATA%\MCP_Table_CPR"
set "TRABAJO=%TEMP%\MCP_Table_CPR_%RANDOM%%RANDOM%"

:abiertos
set "ABIERTO="
tasklist /fi "imagename eq Revit.exe" 2>nul | find /i "Revit.exe" >nul && set "ABIERTO=Revit"
tasklist /fi "imagename eq Claude.exe" 2>nul | find /i "Claude.exe" >nul && set "ABIERTO=%ABIERTO% Claude"
if not defined ABIERTO goto bajar
echo Todavia esta abierto: %ABIERTO%
echo Guarda tu trabajo y cierralo. A Claude cierralo tambien junto al reloj: clic derecho, Salir.
choice /c RC /m "R = volver a revisar, C = continuar de todos modos"
if errorlevel 2 goto bajar
echo.
goto abiertos

:bajar
echo Descargando la ultima version...
mkdir "%TRABAJO%" 2>nul
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; [Net.ServicePointManager]::SecurityProtocol='Tls12'; $z=Join-Path $env:TRABAJO 'MCP_Table_CPR.zip'; Invoke-WebRequest -UseBasicParsing ($env:ORIGEN+'/MCP_Table_CPR.zip') -OutFile $z; Invoke-WebRequest -UseBasicParsing ($env:ORIGEN+'/MCP_Table_CPR.zip.sha256') -OutFile ($z+'.sha256')" <nul
if errorlevel 1 goto sindescarga
echo Comprobando la descarga...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $z=Join-Path $env:TRABAJO 'MCP_Table_CPR.zip'; $e=((Get-Content ($z+'.sha256') -Raw).Trim() -split '\s+')[0]; if ((Get-FileHash $z -Algorithm SHA256).Hash -ne $e) { exit 1 }" <nul
if errorlevel 1 goto danada
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $x=Join-Path $env:TRABAJO 'x'; Expand-Archive (Join-Path $env:TRABAJO 'MCP_Table_CPR.zip') $x; New-Item -ItemType Directory -Force $env:DESTINO | Out-Null; Copy-Item (Join-Path $x 'MCP_Table_CPR\*') $env:DESTINO -Recurse -Force" <nul
if errorlevel 1 goto sincopiar
rmdir /s /q "%TRABAJO%"
echo Guardado en: %DESTINO%
echo.
call "%DESTINO%\INSTALAR.bat"
exit /b

:sindescarga
echo No se pudo descargar. Revisa tu internet, o si la red de la empresa bloquea github.com
goto fin
:danada
echo La descarga llego incompleta o alterada. No se instalo nada. Vuelve a intentar.
goto fin
:sincopiar
echo No se pudieron copiar los archivos. Cierra Claude Desktop por completo y vuelve a intentar.
:fin
if exist "%TRABAJO%" rmdir /s /q "%TRABAJO%"
echo.
pause
