#!/bin/bash

# Ir a la carpeta donde está este script
cd "$(dirname "$0")"

echo ""
echo "=================================="
echo "   Liquidación de Sueldos"
echo "=================================="
echo ""

# Verificar que Python3 está instalado
if ! command -v python3 &> /dev/null; then
    echo "❌ Python3 no está instalado."
    echo ""
    echo "   Descargalo de: https://www.python.org/downloads/"
    echo ""
    read -p "   Presioná Enter para cerrar..."
    exit 1
fi

# Instalar dependencias si faltan (solo la primera vez, después es instantáneo)
echo "Verificando dependencias..."
pip3 install -r requirements.txt -q --disable-pip-version-check
echo ""

# Iniciar la app (el navegador se abre solo)
echo "Iniciando... el navegador se abrirá en unos segundos."
echo "Para cerrar la app, cerrá esta ventana."
echo ""
python3 app.py
