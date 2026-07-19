@echo off
cd /d "%~dp0"

echo.
echo ==================================
echo    Liquidacion de Sueldos
echo ==================================
echo.

:: Verificar que Python esta instalado
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo  Python no esta instalado.
    echo.
    echo  Descargalo de: https://www.python.org/downloads/
    echo  IMPORTANTE: durante la instalacion tilda la opcion
    echo  "Add Python to PATH"
    echo.
    pause
    exit /b 1
)

:: Instalar dependencias si faltan
echo Verificando dependencias...
pip install -r requirements.txt -q --disable-pip-version-check
echo.

:: Iniciar la app
echo Iniciando... el navegador se abrira en unos segundos.
echo Para cerrar la app, cerra esta ventana.
echo.
python app.py
