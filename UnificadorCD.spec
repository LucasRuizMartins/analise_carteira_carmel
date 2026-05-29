# UnificadorCD.spec
# ─────────────────────────────────────────────────────────────────────────────
# Arquivo de configuração do PyInstaller para o Unificador CD.
# Gera um único executável Windows sem console (GUI puro).
#
# Build:
#   pyinstaller UnificadorCD.spec
# ─────────────────────────────────────────────────────────────────────────────

from PyInstaller.utils.hooks import collect_all, collect_data_files

block_cipher = None

# Coleta todos os dados/binários necessários do pywin32 e humanize
datas_humanize = collect_data_files("humanize")

a = Analysis(
    ["main.py"],
    pathex=["."],
    binaries=[],
    datas=datas_humanize + [("config.json", ".")],
    hiddenimports=[
        # Windows COM (Outlook)
        "pythoncom",
        "pywintypes",
        "win32com",
        "win32com.client",
        "win32com.server",
        "win32api",
        "win32con",
        # Leitura de Excel
        "openpyxl",
        "pyxlsb",
        "xlrd",
        # Científico / dados
        "pandas",
        "numpy",
        "humanize",
        # Tkinter (alguns builds precisam declarar explicitamente)
        "tkinter",
        "tkinter.scrolledtext",
        "tkinter.messagebox",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "matplotlib",
        "scipy",
        "PIL",
        "IPython",
        "notebook",
        "streamlit",
        "pytest",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="UnificadorCD",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,             # UPX pode causar falsos positivos em antivírus
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,         # desabilitar console
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,             # Substitua por "icone.ico" se tiver um ícone
)
