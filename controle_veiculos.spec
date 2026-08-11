# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['controle_veiculos.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('controle_veiculos.xlsx', '.'), 
        ('logo.png', '.'), 
        ('contador_senha.json', '.')
    ],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='controle_veiculos',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # icon: se quiser usar ícone no Windows, adicione logo.ico ao repositório e defina aqui
)
