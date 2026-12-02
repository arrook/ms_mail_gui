# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配方（跨平台）

用法：
    pyinstaller --noconfirm --clean MSMailClient.spec

注意：一旦指定 .spec 文件，命令行里的 --add-data / --icon / --name /
--collect-all 等选项会被忽略，所有打包配置以本文件为准。
"""
import sys

from PyInstaller.utils.hooks import collect_all

APP_NAME = 'MSMailClient'
BUNDLE_ID = 'com.arrook.msmailclient'

# 随包携带的静态资源（相对本文件所在目录解析）
datas = [('assets/icons', 'assets/icons')]
binaries = []
hiddenimports = []

# curl_cffi 内含 libcurl 二进制，必须整体收集
_tmp = collect_all('curl_cffi')
datas += _tmp[0]
binaries += _tmp[1]
hiddenimports += _tmp[2]

# tkinterdnd2 内含各平台 tkdnd 原生库（文件拖入导入用），整体收集最稳妥
_tmp = collect_all('tkinterdnd2')
datas += _tmp[0]
binaries += _tmp[1]
hiddenimports += _tmp[2]

# 图标按平台选择：Windows 用 .ico，macOS 用 .icns，Linux 可执行文件不嵌入图标
if sys.platform == 'win32':
    ICON = 'assets/icons/app.ico'
elif sys.platform == 'darwin':
    ICON = 'assets/icons/app.icns'
else:
    ICON = None

a = Analysis(
    ['mail_gui.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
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
    [],
    exclude_binaries=True,
    name=APP_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=ICON,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name=APP_NAME,
)

# .app 外壳只在 macOS 生成；Windows / Linux 到此结束
if sys.platform == 'darwin':
    app = BUNDLE(
        coll,
        name=f'{APP_NAME}.app',
        icon=ICON,
        bundle_identifier=BUNDLE_ID,
        info_plist={
            'CFBundleName': APP_NAME,
            'CFBundleDisplayName': APP_NAME,
            'CFBundleShortVersionString': '1.0',
            'NSHighResolutionCapable': True,
            'LSMinimumSystemVersion': '11.0',
        },
    )
