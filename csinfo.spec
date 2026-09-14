# -*- mode: python ; coding: utf-8 -*-

# Build onefile (arquivo único) do CSInfo.
#
# Observações de desempenho:
# - Em modo onefile o bootloader reextrai todo o conteúdo para %TEMP% a cada execução,
#   e o antivírus revarre o que foi extraído. Por isso o splash abaixo é importante:
#   ele aparece imediatamente, enquanto a extração ainda está acontecendo.
# - `excludes` remove pacotes que não são usados pelo app (nenhum é importado por
#   csinfo_gui.py nem por csinfo/_impl.py) e que só aumentavam o tamanho do bundle e,
#   consequentemente, o tempo de extração/varredura a cada início.

a = Analysis(
    ['csinfo_gui.py'],
    pathex=['.'],
    binaries=[],
    datas=[('csinfo', 'csinfo'), ('assets', 'assets')],
    hiddenimports=['csinfo', 'csinfo._impl'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'cryptography',   # ~9 MB; só seria usado pelo reportlab para CRIPTOGRAFAR PDF (não usamos)
        'setuptools',
        'pip',
        'pymupdf',        # está no requirements mas não é importado pelo app
        'fitz',
        'pdf2image',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

# Splash nativo do PyInstaller: aparece assim que o processo sobe, antes de a extração
# terminar, e é fechado pelo csinfo_gui.py (via pyi_splash) quando a janela fica pronta.
splash = Splash(
    'assets/splash.png',
    binaries=a.binaries,
    datas=a.datas,
    text_pos=None,
    minify_script=True,
    always_on_top=True,
)

# Modo onedir (EXE com exclude_binaries=True + COLLECT).
#
# Antes este build era onefile. Em onefile o bootloader reextrai ~21 MB para %TEMP%\_MEIxxxx
# a CADA execução, e o antivírus revarre tudo toda vez — medido: 11-16s de espera em todo
# início, sem nunca "esquentar". Em onedir os arquivos são gravados uma única vez: o AV
# varre na primeira execução e as seguintes abrem em ~0,4s (medido).
# Como efeito colateral positivo, a exclusão no antivírus (se necessária) passa a ser a
# pasta fixa do app, em vez de %TEMP%\_MEI* — que seria uma exclusão ampla e arriscada.
exe = EXE(
    pyz,
    a.scripts,
    splash,
    [],
    exclude_binaries=True,
    name='csinfo',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['assets\\app.ico'],
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    splash.binaries,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='csinfo',
)
