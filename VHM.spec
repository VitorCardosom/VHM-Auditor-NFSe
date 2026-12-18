# -*- mode: python ; coding: utf-8 -*-
# Gera dist/VHM.exe com a tabela da Receita embutida (REF.T/tabela_reforma_receita.xlsx, dados MIT).
a = Analysis(
    ['auditor_gui.py'],
    pathex=['.'],
    binaries=[],
    datas=[('REF.T/mapa_cnae_servico.csv', 'REF.T'), ('REF.T/tabela_reforma_receita.xlsx', 'REF.T'), ('recursos/vhm.ico', 'recursos')],
    hiddenimports=['sqlite3', 'reportlab', 'reportlab.platypus', 'reportlab.lib.pagesizes', 'reportlab.lib.styles',
                   'reportlab.lib.colors', 'reportlab.lib.units'],
    hookspath=[], hooksconfig={}, runtime_hooks=[], excludes=['pygame', 'numpy', 'pandas', 'matplotlib'],
    noarchive=False, optimize=0,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name='VHM', debug=False, bootloader_ignore_signals=False, strip=False, upx=False,
    runtime_tmpdir=None, console=False, disable_windowed_traceback=False,
    icon='recursos/vhm.ico', version='installer/version_info.txt',
)
