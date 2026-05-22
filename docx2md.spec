# -*- mode: python ; coding: utf-8 -*-
"""
DocxToMd PyInstaller 打包配置
版本: v1.3.1 — 体积优化版

使用方法:
  基础打包（无 UPX）:     pyinstaller docx2md.spec
  UPX 压缩打包（需先安装 UPX）:
    1. 下载 UPX: https://github.com/upx/upx/releases
    2. 将 upx.exe 放入系统 PATH
    3. 执行: pyinstaller docx2md.spec

体积优化策略:
  - 排除大量不需要的标准库模块（节省 ~10-15MB）
  - optimize=2 删除 docstrings 和 __debug__ 代码
  - strip=True 去除二进制符号表
  - UPX 压缩（可选，需单独安装，可再减 ~40-60%）
"""

import os

block_cipher = None

# ── 排除列表：不需要的标准库和第三方模块 ──
# 这些模块不会被打入 exe，显著减小体积
EXCLUDES = [
    # ── 排除规则：仅排除确定不会用到的第三方大模块 ──
    # ⚠️ 不再排除标准库基础模块（hashlib/codecs/html/encodings 等），
    #   因为 python-docx/lxml 等依赖链会间接使用它们
    #
    # 第三方数据科学/可视化（完全不需要）
    'matplotlib', 'numpy', 'scipy', 'pandas',
    # 第三方 GUI 框架冲突
    'PyQt6', 'PyQt5', 'PySide6', 'PySide2',
    # 第三方开发工具
    'IPython', 'jupyter', 'notebook',
    # 第三方计算机视觉
    'cv2', 'opencv',
    # 标准库：大型但确实不用
    'tkinterdnd2',       # 可选拖拽，运行时检测
    'xml.parsers.expat',  # lxml 自带解析器
    'pytz', 'zoneinfo',
]

a = Analysis(
    ['docx2md.py'],
    pathex=[],
    binaries=[],
    datas=[
        # 图标文件必须打包进去
        ('DocxToMd.ico', '.'),
    ],
    hiddenimports=[
        # ── 核心依赖 ──
        'docx',
        'docx.oxml',
        'docx.oxml.ns',
        'docx.oxml.coreprops',
        'docx.enum.text',
        'docx.enum.style',
        'docx.enum.table',
        'docx.shared',
        'lxml',
        'lxml.etree',
        # ── COM 支持（.doc 转换）── 可选，运行时检测 ──
        'comtypes.client',
        'win32com.client',
        # ── 标准库子模块（被代码隐式使用）──
        'xml.etree.ElementTree',
        'collections.abc',
        'importlib.resources',
        'importlib.metadata',
        'pathlib', 'threading', 'uuid', 'json',
        'html',          # _wrap_html_document 需要
        'html.entities',  # _escape_html 需要
        'shutil', 'zipfile', 'subprocess',
        'platform', 'os', 're', 'sys', 'ctypes', 'typing',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=2,   # 0=无优化, 1=删assert, 2=删assert+docstring（推荐，减小~15%）
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='DocxToMarkdown',
    debug=False,
    bootloader_ignore_signals=False,
    strip=True,           # 去除二进制符号表
    upx=True,            # 启用 UPX 压缩（若无 UPX 会自动跳过，不影响打包）
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,       # 无控制台窗口（GUI 应用）
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='DocxToMd.ico',
)
