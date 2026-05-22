# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller 打包配置文件
运行命令：pyinstaller docx2md.spec
"""

block_cipher = None

a = Analysis(
    ['docx2md.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[
        'docx',
        'docx.oxml',
        'docx.oxml.ns',
        'docx.enum.text',
        'docx.shared',
        'lxml',
        'lxml.etree',
        'lxml._elementpath',
        'PIL',
        'PIL.Image',
        'tkinterdnd2',
        'zipfile',
        'threading',
        're',
        'pathlib',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'pandas', 'scipy', 'IPython'],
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
    name='DocxToMarkdown',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,        # 不显示黑框命令行
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,            # 可替换为 .ico 文件路径
    version_file=None,
)
