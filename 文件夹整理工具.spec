# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files


datas = [('assets/icon.ico', 'assets'), ('assets/icon.png', 'assets')]
datas += collect_data_files('tkinterdnd2')

a = Analysis(
    ['folder_tidy_tool.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)


def build_executable(name, console):
    return EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name=name,
        upx=False,
        console=console,
        icon=['assets/icon.ico'],
    )


gui = build_executable('文件夹整理工具', console=False)
cli = build_executable('文件夹整理工具-cli', console=True)
