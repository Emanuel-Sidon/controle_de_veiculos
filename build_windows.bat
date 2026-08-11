@echo off
REM Ambiente e build para Windows (executar no PowerShell/Prompt)
python -m venv .venv
call .venv\Scripts\activate
pip install --upgrade pip
pip install -r requirements.txt

REM Build com PyInstaller. Durante testes é recomendado usar --onedir (pasta),
REM depois avalie --onefile e ajuste caminhos de dados conforme implementado.
pyinstaller --noconfirm --clean controle_veiculos.spec

echo Build concluído. Verifique a pasta dist\ para o executável.
pause
