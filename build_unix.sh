#!/usr/bin/env bash
set -euo pipefail

python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt

# Usar PyInstaller; em Linux/mac use ':' como separador em --add-data caso queira usar CLI em vez do .spec
pyinstaller --noconfirm --clean --onefile --windowed \
  --add-data "controle_veiculos.xlsx:." \
  --add-data "logo.png:." \
  --add-data "contador_senha.json:." \
  controle_veiculos.py

echo "Build concluído. Verifique a pasta dist/ para o executável."
