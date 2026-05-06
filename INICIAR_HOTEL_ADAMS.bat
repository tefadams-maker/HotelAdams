@echo off
title Hotel Adams - Sistema de Gestion
color 0A
echo.
echo  ============================================
echo    HOTEL ADAMS — Sistema de Gestion v1.0
echo    tef.adams
echo  ============================================
echo.

SET PYDIR=%~dp0python_portable
SET PYTHON=%PYDIR%\python.exe
SET PIP=%PYDIR%\Scripts\pip.exe

:: ── Si ya esta instalado, arrancar directo ───────────────────────────────────
IF EXIST "%PYTHON%" GOTO :ARRANCAR

:: ── Primera vez: instalar Python portable automaticamente ───────────────────
echo  Primera vez detectada. Instalando Python automaticamente...
echo  (Necesitas internet solo esta vez, ~5 minutos)
echo.

:: Crear carpeta
mkdir "%PYDIR%" 2>nul

:: Descargar Python embeddable con PowerShell
echo  [1/4] Descargando Python portable...
powershell -Command "& {[Net.ServicePointManager]::SecurityProtocol='Tls12'; Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.11.9/python-3.11.9-embed-amd64.zip' -OutFile '%PYDIR%\python_embed.zip'}"
IF %ERRORLEVEL% NEQ 0 (
    echo.
    echo  ERROR: No se pudo descargar. Verifica tu conexion a internet.
    pause & EXIT /B 1
)

:: Descomprimir Python
echo  [2/4] Descomprimiendo Python...
powershell -Command "Expand-Archive -Path '%PYDIR%\python_embed.zip' -DestinationPath '%PYDIR%' -Force"
del "%PYDIR%\python_embed.zip"

:: Habilitar pip en el embeddable (editar python311._pth)
echo  [3/4] Configurando Python...
powershell -Command "(Get-Content '%PYDIR%\python311._pth') -replace '#import site','import site' | Set-Content '%PYDIR%\python311._pth'"

:: Descargar e instalar pip
powershell -Command "& {[Net.ServicePointManager]::SecurityProtocol='Tls12'; Invoke-WebRequest -Uri 'https://bootstrap.pypa.io/get-pip.py' -OutFile '%PYDIR%\get-pip.py'}"
"%PYTHON%" "%PYDIR%\get-pip.py" --quiet
del "%PYDIR%\get-pip.py"

:: Instalar dependencias del hotel
echo  [4/4] Instalando librerias de Hotel Adams...
"%PYTHON%" -m pip install flask flask-sqlalchemy sqlalchemy werkzeug openpyxl --quiet --no-warn-script-location

echo.
echo  ============================================
echo   Instalacion completada exitosamente!
echo   A partir de ahora abre directo sin internet
echo  ============================================
echo.

:ARRANCAR
echo  Iniciando Hotel Adams...
echo  Abre tu navegador en: http://localhost:8000
echo.
start http://localhost:8000
"%PYTHON%" "%~dp0app.py"

pause
