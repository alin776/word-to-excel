"""
PyInstaller打包配置
"""

# PyInstaller构建脚本
build_script = """
# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('config.py', '.'),
        ('modules', 'modules'),
        ('resources', 'resources'),
    ],
    hiddenimports=[
        'tkinter',
        'tkinter.ttk',
        'tkinter.filedialog',
        'tkinter.messagebox',
        'tkinter.scrolledtext',
        'docx',
        'docx.document',
        'docx.shared',
        'openpyxl',
        'openpyxl.styles',
        'openpyxl.utils',
        'websockets',
        'asyncio',
        'json',
        'logging',
        'threading',
        'datetime',
        'hashlib',
        'hmac',
        'base64',
        'urllib.parse',
        'ssl',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'matplotlib',
        'numpy',
        'pandas',
        'scipy',
        'IPython',
        'jupyter',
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
    name='Word转Excel AI助手',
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
    cofile=None,
    icon='resources/icons/app.ico',
)
"""

# 保存构建脚本
def create_build_spec():
    """创建PyInstaller spec文件"""
    with open('Word转Excel AI助手.spec', 'w', encoding='utf-8') as f:
        f.write(build_script)
    print("PyInstaller配置文件已创建: Word转Excel AI助手.spec")

if __name__ == "__main__":
    create_build_spec()