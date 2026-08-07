@echo off
REM Ambiente e build para Windows (executar no PowerShell/Prompt)
python -m venv .venv
call .venv\Scripts\activate
pip install --upgrade pip
pip install -r requirements.txt
nREM Se preferir usar a spec ajustada:
pyinstaller --noconfirm --clean controle_veiculos.spec
necho Build concluído. Verifique a pasta dist\ para o executável.
pause
