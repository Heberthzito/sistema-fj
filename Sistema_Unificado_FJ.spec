# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = []
binaries = []
hiddenimports = ['babel.numbers', 'openpyxl', 'comtypes', 'comtypes.client',
                 'pdfplumber', 'pypdf', 'ui.aba_sst', 'ui.aba_epi', 'ui.aba_dp', 'ui.aba_lote', 'ui.aba_alocacao', 'ui.aba_epi_empresas', 'core.listas_empresas', 'core.alocacao', 'ui.aba_holerites',
                 'ui.aba_programas', 'core.programas_sst', 'core.comparador_programas', 'core.gerador_programas',
                 'ui.aba_pgr_beta', 'core.pgr_beta', 'ui.aba_pcmso_beta', 'core.pcmso_beta',
                 'ui.atualizacao', 'core.atualizador', 'core.versao',
                 'ui.menu_personalizado', 'core.menu_config', 'ui.empresas_ui', 'core.empresas']
tmp_ret = collect_all('customtkinter')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('tkcalendar')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('holidays')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
# certifi: certificados para o atualizador, caso os do Windows falhem.
tmp_ret = collect_all('certifi')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
# pypdfium2: desenha as páginas dos holerites como imagem no Word.
for _pac in ('pypdfium2', 'pypdfium2_raw'):
    tmp_ret = collect_all(_pac)
    datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Bibliotecas que o sistema não usa: deixam o .exe maior e mais lento para abrir.
    # pytesseract/pdf2image ficam de fora: o OCR é opcional e só roda no modo script.
    excludes=['matplotlib', 'scipy', 'IPython', 'jupyter', 'notebook', 'streamlit',
              'pytest', 'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'tkinter.test',
              'pytesseract', 'pdf2image', 'sqlalchemy', 'pyarrow'],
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
    name='Sistema_Unificado_FJ',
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
    icon=['icone.ico'],
)
