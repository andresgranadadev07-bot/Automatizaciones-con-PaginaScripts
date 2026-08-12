@echo off
chcp 65001 >nul
title Verificación de Cierres - Automatización

echo ============================================================
echo   VERIFICACION DE CIERRES X TIPO DE TRABAJO
echo   %DATE% %TIME%
echo ============================================================
echo.

:: Buscar Python
set PYTHON_CMD=
for %%p in (python python3) do (
    if not defined PYTHON_CMD (
        %%p --version >nul 2>&1
        if not errorlevel 1 set PYTHON_CMD=%%p
    )
)

if not defined PYTHON_CMD (
    echo [ERROR] Python no encontrado. Instala desde https://www.python.org
    pause
    exit /b 1
)

:: Instalar pywin32 si falta
%PYTHON_CMD% -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
    echo Instalando pywin32...
    %PYTHON_CMD% -m pip install pywin32 --quiet
)

:: Ejecutar script principal
%PYTHON_CMD% "%~dp0verificar_cierres.py"

if errorlevel 1 (
    echo [ERROR] El script terminó con errores. Revisa la carpeta logs\
) else (
    echo [OK] Verificación completada. Revisa la carpeta logs\
)

echo.
echo Logs en: %~dp0logs\