# -*- coding: utf-8 -*-
"""Самотест эмулятора Ф7 (запускается в CI перед сборкой exe).

Синтетические исходники (2 файла районов с листом 2000) → полный цикл:
  конвертация → прогон реальным движком → сетка отчёта «зно»
  → происхождение ячейки → предложение правки → применение в профиль-дельту
  → пересчёт (значение изменилось) → откат.

Никаких правок core/: эмулятор гоняет штатные коллекторы.
"""

import json
import os
import sys
import tempfile
import threading
import urllib.request
import urllib.parse

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from openpyxl import Workbook

from emulator import state, bindings, profiles_edit, lineage

FAILS = []


def check(cond, msg):
    if cond:
        print('  [OK] %s' % msg)
    else:
        print('  [FAIL] %s' % msg)
        FAILS.append(msg)


def make_source(path, men, women):
    wb = Workbook()
    ws = wb.active
    ws.title = '2000'
    ws.append(list('123456'))
    ws.append(['Злокачественные', 'М', '01', 'C00-96', men, 0])
    ws.append(['новообразования -всего', 'Ж', '02', None, women, 1])
    wb.save(path)


def main():
    tmp = tempfile.mkdtemp(prefix='f7emu_test_')
    state.SETTINGS_PATH = os.path.join(tmp, 'settings.json')
    state.REPORTS_DIR = os.path.join(tmp, 'reports')
    src = os.path.join(tmp, 'src')
    os.makedirs(src)
    make_source(os.path.join(src, 'Башмаковский.xlsx'), 52, 54)
    make_source(os.path.join(src, 'Бековский.xlsx'), 21, 34)

    print('A. Прогон «зно» реальным движком + трассировка')
    profile = state.resolved_profile('Ф7-2026')
    conv = state.ConvertedFolders().prepare(src, None)
    try:
        run = state.run_report(profile, 'зно', conv, 11, 2026)
        check(run['error'] is None, 'отчёт зно построен без ошибок')
        grid = state.grid_table(profile, 'зно', run, 11, 2026)
        vals = {r['district']: r['cells'][1]['v'] for r in grid['rows']}
        check(vals.get('Башмаковский') == 106, 'Башмаковский = 106 (52+54)')
        check(vals.get('Бековский') == 55, 'Бековский = 55 (21+34)')
        check(len(grid['rows']) == 30, '30 строк (нулевые строки на месте)')
        check(len(run['trace'].indicators) >= 4,
              'трасса: не менее 4 чтений (2 файла x 2 поля)')
        raw = run['trace'].original_name('Башмаковский.xlsx')
        check(raw == 'Башмаковский.xlsx', 'имя исходника в трассе')
    finally:
        conv.cleanup()

    print('B. Происхождение ячейки (граф-«рецепт»)')
    profile = state.resolved_profile('Ф7-2026')
    conv = state.ConvertedFolders().prepare(src, None)
    try:
        run = state.run_report(profile, 'зно', conv, 11, 2026)
        row_i = next(i for i, r in enumerate(grid['rows'])
                     if r['district'] == 'Башмаковский')
        tree = lineage.cell_lineage(profile, 'зно', run,
                                    {'row': row_i, 'col': 1}, 11, 2026)
        s = json.dumps(tree, ensure_ascii=False)
        check(tree['value'] == 106.0, 'ячейка = 106')
        check('зно_2000_м' in s and 'зно_2000_ж' in s,
              'в дереве обе маски зно')
        check('лист «2000»' in s, 'в дереве лист 2000')
        check('«Злокачественные»' in s or 'Злокачественные' in s,
              'в дереве ключи строки')

        print('C. Предложения правок по клику на ячейку (как в Excel)')
        f = os.path.join(src, 'Башмаковский.xlsx')
        mask = profile['исходники']['зно_2000_м']
        prop, err = bindings.propose_row(mask, f, '2000', 1)
        check(err is None and prop['patch']['строка']['значения'] ==
              ['Злокачественные', 'М', '01'],
              'propose_row: ключи из кликнутой строки')
        prop2, err2 = bindings.propose_column(mask, 'всего', 5)
        check(err2 is None and
              prop2['patch']['колонки']['всего']['колонка'] == 5,
              'propose_column: колонка из клика')
        trial = bindings.trial_read(
            {**mask, 'колонки': {'всего': {'колонка': 5}}},
            f, '2000', 'всего')
        check(trial.get('value') == 0.0,
              'проба реальным движком: колонка 6 → значение 0')
        # единое предложение: клик по ячейке E2 (значение 52)
        cell = bindings.propose_cell(mask, f, '2000', 1, 4, 'всего')
        kinds = [p['kind'] for p in cell['предложения']]
        check(cell['адрес'] == 'E2', 'propose_cell: адрес ячейки E2')
        check('строка' in kinds and 'колонка' in kinds,
              'propose_cell: есть предложения и строки, и колонки')
        col_prop = next(p for p in cell['предложения']
                        if p['kind'] == 'колонка')
        check(col_prop['trial'].get('value') == 52,
              'propose_cell: проба колонки — 52')
        check('лист' not in kinds, 'propose_cell: лист не предлагается '
                                   'на том же листе')
        # сетка «как в Excel»: полная, без .0 у чисел
        sf = bindings.read_sheet_grid(f, '2000')
        check(sf['rows'][1][4] == '52', 'сетка Excel: 52 без .0')
        check(sf['rows'][2][4] == '54', 'сетка Excel: 54 без .0')
        check(len(sf['rows']) == 3, 'сетка листа: 3 строки')
    finally:
        conv.cleanup()

    print('D. Профиль-дельта: создание, правка, откат (пишем НЕ в базу)')
    name = 'ЭМУ-самотест'
    path = profiles_edit.profile_path(name)
    if os.path.exists(path):
        os.remove(path)
    for bak in os.listdir(state.PROFILES_DIR):
        if bak.startswith(name + '.json.bak'):
            os.remove(os.path.join(state.PROFILES_DIR, bak))
    try:
        profiles_edit.create_profile(name, 'Ф7-2026')
        check(os.path.isfile(path), 'файл-дельта создан')
        ok, resolved, error, _ = profiles_edit.apply_delta(
            'Ф7-2026', {'исходники': {}})
        check(not ok and 'БАЗОВЫЙ' in (error or ''),
              'правка базы запрещена с понятным сообщением')
        ok, resolved, error, written = profiles_edit.apply_delta(name, {
            'исходники': {'зно_2000_м': {
                'колонки': {'всего': {'колонка': 5}}}}})
        check(ok, 'правка дельты применена и валидна: %s' % (error or ''))
        d = profiles_edit.read_delta(name)
        check(d['исходники']['зно_2000_м']['колонки']['всего']
              ['колонка'] == 5, 'дельта на диске минимальна и точна')
        check(d.get('наследует') == 'Ф7-2026', 'наследование указано')
        # пересчёт с новой дельтой
        conv = state.ConvertedFolders().prepare(src, None)
        try:
            run2 = state.run_report(resolved, 'зно', conv, 11, 2026)
            grid2 = state.grid_table(resolved, 'зно', run2, 11, 2026)
            vals2 = {r['district']: r['cells'][1]['v']
                     for r in grid2['rows']}
            check(vals2.get('Башмаковский') == 54.0,
                  'после правки: мужчины=0 → ЗНО = 54')
        finally:
            conv.cleanup()
        ok2, err2 = profiles_edit.undo_last(name)
        check(ok2, 'откат работает')
        d2 = profiles_edit.read_delta(name)
        check('исходники' not in d2, 'дельта после отката чистая')
    finally:
        if os.path.exists(path):
            os.remove(path)
        for bak in os.listdir(state.PROFILES_DIR):
            if bak.startswith(name + '.json.bak'):
                os.remove(os.path.join(state.PROFILES_DIR, bak))

    print('E. HTTP-сервер (дымовой тест)')
    from emulator import server as srv
    port = srv.find_free_port(8890)
    httpd = srv.ThreadingHTTPServer(('127.0.0.1', port), srv.Handler)
    th = threading.Thread(target=httpd.serve_forever, daemon=True)
    th.start()
    base = 'http://127.0.0.1:%d' % port
    saved_settings = state.load_settings()          # вернуть после теста
    try:
        def call(p, body=None):
            if body is None:
                req = urllib.request.Request(base + p)
            else:
                req = urllib.request.Request(
                    base + p, data=json.dumps(body).encode('utf-8'),
                    headers={'Content-Type': 'application/json'})
            return json.load(urllib.request.urlopen(req, timeout=60))
        st = call('/api/state')
        check('зно' in [r['key'] for r in st['reports']],
              'GET /api/state: список отчётов')
        call('/api/settings', {'current_folder': src, 'month': 11,
                               'year': 2026, 'profile': 'Ф7-2026'})
        r = call('/api/recalc', {})
        check(r['ok'] and r['grids']['зно']['error'] is None,
              'POST /api/recalc: отчёт ЗНО построен')
        lin = call('/api/lineage?' + urllib.parse.urlencode(
            {'key': 'зно', 'row': 1, 'col': 1}))
        check(lin['tree']['value'] == 106.0,
              'GET /api/lineage: дерево происхождения')
        mc = call('/api/mask?name=' + urllib.parse.quote('зно_2000_м'))
        check(mc['mask']['лист'] == '2000', 'GET /api/mask: контекст маски')
        # предложение по клику на ячейку через HTTP
        pr = call('/api/bind/propose', {
            'mask': 'зно_2000_м', 'file': 'Башмаковский.xlsx',
            'sheet': '2000', 'row': 1, 'col': 4, 'field': 'всего'})
        kinds = [p['kind'] for p in pr['предложения']]
        check('строка' in kinds and 'колонка' in kinds,
              'POST /api/bind/propose: предложения по клику')
        colp = next(p for p in pr['предложения'] if p['kind'] == 'колонка')
        check(colp['patch_full']['исходники']['зно_2000_м']['колонки']
              ['всего']['колонка'] == 4, 'HTTP: патч колонки полный')
        b = srv.EMU
    finally:
        httpd.shutdown()
        if srv.EMU.conv is not None:
            srv.EMU.conv.cleanup()
        if saved_settings:
            state.save_settings(saved_settings)     # не портим файл юзера

    print()
    if FAILS:
        print('SELFTET EMULATOR FAILED: %d ошибок' % len(FAILS))
        for f in FAILS:
            print('  - %s' % f)
        return 1
    print('ALL EMULATOR SELFTETS PASSED: трассировка, привязки, дельты, сервер')
    return 0


if __name__ == '__main__':
    sys.exit(main())
