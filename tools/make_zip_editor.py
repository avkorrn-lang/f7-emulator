# -*- coding: utf-8 -*-
"""Собрать portable-архив эмулятора из dist/Эмулятор_Ф7.

Итог: F7_Editor_v3.0_portable.zip (внутри одна папка Эмулятор_Ф7).
ASCII-имя архива: GitHub не искажает имя вложения релиза.
Запуск из корня: python tools/make_zip_editor.py
"""

import os
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DIST = os.path.join(ROOT, 'dist', 'Эмулятор_Ф7')
OUT = os.path.join(ROOT, 'F7_Editor_v3.0_portable.zip')

REQUIRED = (
    'Эмулятор_Ф7/profiles/Ф7-2026.json',
    'Эмулятор_Ф7/СправочникМКБ.xlsx',
    'Эмулятор_Ф7/Шаблон.xlsx',
    'Эмулятор_Ф7/custom_mapping.json',
    'Эмулятор_Ф7/README_эмулятор.txt',
)


def _exe_ok(names):
    stem = 'Эмулятор_Ф7/Эмулятор_Ф7'
    return (stem + '.exe') in names or stem in names


def main():
    if not os.path.isdir(DIST):
        raise SystemExit('нет папки dist/Эмулятор_Ф7 — сначала pyinstaller')
    if os.path.exists(OUT):
        os.remove(OUT)
    count = 0
    with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for base, _dirs, files in os.walk(DIST):
            for fn in sorted(files):
                full = os.path.join(base, fn)
                rel = 'Эмулятор_Ф7/' + os.path.relpath(
                    full, DIST).replace(os.sep, '/')
                z.write(full, rel)
                count += 1
    with zipfile.ZipFile(OUT) as z:
        names = set(z.namelist())
        missing = [n for n in REQUIRED if n not in names]
        if not _exe_ok(names):
            missing.append('Эмулятор_Ф7/Эмулятор_Ф7(.exe)')
    if missing:
        os.remove(OUT)
        raise SystemExit('в архиве не хватает: %s' % '; '.join(missing))
    print('OK: %s (%d файлов, %d МБ)'
          % (os.path.basename(OUT), count, os.path.getsize(OUT) // 1048576))


if __name__ == '__main__':
    sys.exit(main())
