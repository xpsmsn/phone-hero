# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['excel2vcf.py'],
    pathex=[],
    binaries=[],
    datas=[('assets', 'assets')],
    hiddenimports=['PIL', 'PIL.Image', 'PIL.ImageTk', 'xml.etree.ElementTree', 'xml.parsers.expat'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'lxml', 'lxml.*',                         # 4MB，省掉让 openpyxl 走 stdlib
        'numpy', 'pandas', 'matplotlib', 'scipy', # 数据科学全家桶
        'PyQt5', 'PySide2', 'wx',                 # 其他 GUI 框架
        'test', 'unittest', 'doctest', 'pdb',
        'difflib', 'pkg_resources', 'setuptools', 'distutils',
        'email', 'html', 'http',
        'concurrent', 'multiprocessing', 'logging.config',  # 用不到的并发和日志配置
        'pydoc', 'doctest', 'argparse',          # 拖油瓶
        'unittest.mock', 'asyncio', 'selectors', # 用不到
        'ctypes', 'ctypes.util',                  # 拖油瓶
        'sqlite3',                                # 用不到
        'venv',                                   # 拖油瓶
        'tkinter.test',                           # tk 测试代码
        'xml.dom', 'xml.sax',                     # 拖油瓶
    ],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='excel2vcf V2.6',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=['vcruntime140.dll', 'python*.dll', 'api-ms-win-*.dll', 'ucrtbase.dll'],
    upx_args=['--best', '--lzma', '--ultra-brute'],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version='excel2vcf.version',
    icon='icon.ico',
    manifest='excel2vcf.manifest'
)