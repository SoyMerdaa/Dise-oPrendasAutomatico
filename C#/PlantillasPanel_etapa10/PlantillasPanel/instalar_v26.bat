@echo off
setlocal
cd /d "%~dp0"

net session >nul 2>&1
if not errorlevel 1 goto admin
powershell -NoProfile -Command "Start-Process -FilePath $env:ComSpec -ArgumentList '/c \"\"%~f0\"\"' -Verb RunAs"
exit /b

:admin
tasklist /fi "imagename eq CorelDRW.exe" | find /i "CorelDRW.exe" >nul
if errorlevel 1 goto buscar
echo Cerra CorelDRAW y volve a ejecutar este archivo.
goto fin

:buscar
set "DLL=bin\Release\net48\Plantillas.dll"
if exist "%DLL%" goto rutas
echo No encuentro %DLL%
echo Pone este .bat en la carpeta del proyecto, donde esta Plantillas.csproj
goto fin

:rutas
set "BASE=%ProgramW6432%\Corel"
set "PROG=%BASE%\CorelDRAW Graphics Suite\26\Programs64"
if exist "%PROG%\CorelDRW.exe" goto copiar
set "PROG=%BASE%\CorelDRAW Graphics Suite\2025\Programs64"
if exist "%PROG%\CorelDRW.exe" goto copiar
set "PROG=%BASE%\CorelDRAW Graphics Suite 2025\Programs64"
if exist "%PROG%\CorelDRW.exe" goto copiar
echo No encontre CorelDRAW 26. Carpetas que hay en %BASE%:
dir /s /b "%BASE%\CorelDRW.exe"
goto fin

:copiar
set "DEST=%PROG%\Addons\Plantillas"
if not exist "%DEST%" mkdir "%DEST%"
for %%F in ("%DLL%" AppUI.xslt UserUI.xslt CorelDrw.addon) do copy /y "%%~F" "%DEST%\" || goto error
echo.
echo Instalado en %DEST%
echo Abri CorelDRAW 26: Ventana - Ventanas acoplables - Plantillas
goto fin

:error
echo Fallo la copia.

:fin
echo.
pause
