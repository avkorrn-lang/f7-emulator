# -*- mode: python ; coding: utf-8 -*-
"""Сборка портативного «Эмулятор Ф7» (PyInstaller, onedir).

Запуск из корня репозитория:  pyinstaller --noconfirm --clean build_editor.spec

Итог: dist/Эмулятор_Ф7/ — папка с exe и редактируемыми файлами
(profiles, СправочникМКБ.xlsx, Шаблон.xlsx). Правка профиля не требует
пересборки программы.
"""

import os
import shutil

a = Analysis(
    ['emulator/run.pyw'],
    pathex=[SPECPATH],
    binaries=[],
    datas=[('emulator/web', 'emulator/web')],
    hiddenimports=['xlrd'],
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
    name='Эмулятор_Ф7',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=os.path.join(SPECPATH, 'icon.ico'),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='Эмулятор_Ф7',
)

# ---- внешние файлы: кладём рядом с exe (после COLLECT) ----
DIST_DIR = os.path.join(DISTPATH, 'Эмулятор_Ф7')


def _copy(src_name):
    src = os.path.join(SPECPATH, src_name)
    dst = os.path.join(DIST_DIR, src_name)
    if os.path.isdir(src):
        if os.path.isdir(dst):
            shutil.rmtree(dst)
        shutil.copytree(src, dst)
    elif os.path.isfile(src):
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        shutil.copy2(src, dst)
    else:
        raise SystemExit('нет файла для сборки: %s' % src)


for _name in (
        'profiles', 'custom_mapping.json',
        'СправочникМКБ.xlsx', 'Шаблон.xlsx', 'icon.ico',
        'README_эмулятор.txt'):
    _copy(_name)
