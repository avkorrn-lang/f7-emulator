"""Регрессии обеих выгрузок. Все книги генерируются во временных каталогах."""

import contextlib
import io
import json
import sys
import tempfile
import threading
import urllib.parse
import urllib.request
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

import cli
import converter
from core import pipeline
from core.profile import load_profile
from emulator import lineage, state
from selftest import make_workbook

ROOT = Path(__file__).resolve().parent
OLD, NEW = 'Ф7-2026', 'ФСН-7'


def profile(name):
    return load_profile(ROOT / 'profiles', name)


def make_inputs(folder, edition, annual=False):
    folder.mkdir(parents=True)
    modern = edition == NEW
    # Разные уровни и периоды. Строка области для ДД равна единственному району.
    # Городская поликлиника и её подразделение имеют разные идентификаторы.
    for label, stem, scale in [
        ('БЕКОВСКИЙ', 'беково', 1),
        ('Пензенская область', 'Пензенская_область', 1),
        ('ГБУЗ «Городская поликлиника»', 'Городская_поликлиника', 2),
        ('Городская детская поликлиника', 'Детская пол-ка', 3),
        ('Поликлиника № 13', 'Поликлиника_13', 4),
    ]:
        cases = (120 if modern else 100) * scale
        dn = (83 if modern else 43) if annual else (97 if modern else 75)
        deaths = (9 if modern else 3) if not annual else 29
        book = make_workbook([cases, 15, 20, 19, 7, 13],
                             [dn * scale, deaths * scale, 201, 107], 5,
                             d2000=(cases-41, 41), modern=modern, label=label)
        if modern:
            stem = f'ФСН 7, обр. 2026_{label}_01.01.2025-31.12.2025' if annual else \
                   f'ФСН 7, обр. 2026_{label}_01.01.2026-30.06.2026'
        book.save(folder / (stem + '.xlsx'))


def run_cli(*args):
    output = io.StringIO()
    with contextlib.redirect_stdout(output), patch.object(sys, 'argv', ['cli.py', *map(str, args)]):
        result = cli.main()
    return result, output.getvalue()


def report(folder, key):
    name = profile(OLD)['отчёты'][key]['файл'].replace('{месяц}', '6').replace('{год}', '2026')
    return folder / name


def row(folder, key, label, sheet=None):
    wb = openpyxl.load_workbook(report(folder, key), read_only=True)
    try:
        ws = wb[sheet] if sheet else wb.active
        return next(r for r in ws.values if r[0] == label)
    finally:
        wb.close()


class DualEditions(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.tmp = Path(temp.name)
        self.cur = self.tmp / 'current'
        self.yr = self.tmp / 'yearly'
        self.out = self.tmp / 'out'

    def test_all_reports_four_pairs(self):
        for edition in [OLD, NEW]:
            make_inputs(self.tmp / ('c' + edition), edition)
            make_inputs(self.tmp / ('y' + edition), edition, True)
        for current in [OLD, NEW]:
            for annual in [OLD, NEW]:
                with self.subTest(current=current, annual=annual):
                    out = self.tmp / (current + annual)
                    args = ['--current', self.tmp / ('c' + current),
                            '--yearly', self.tmp / ('y' + annual),
                            '--current-edition', current, '--yearly-edition', annual,
                            '--all', '--out', out, '--month', '6', '--year', '2026']
                    rc, log = run_cli(*args)
                    self.assertEqual(rc, 0, log[-1800:])
                    self.assertEqual(len(list(out.glob('*.xlsx'))), 8)
                    rc, log = run_cli(*args, '--verify-only')
                    self.assertEqual(rc, 0, log[-1800:])
                    n = 120 if current == NEW else 100
                    d = 9 if current == NEW else 3
                    y = 83 if annual == NEW else 43
                    # Числа по исходной синтетике, без вызова масок или коллекторов.
                    self.assertEqual(row(out, 'зно', 'Бековский')[1], n)
                    self.assertEqual(row(out, 'дд', 'Бековский')[5], 102 if current == NEW else 80)
                    self.assertEqual(row(out, 'горпол', 'Поликлиника №13')[3:5], (4*d, 4*y))
                    self.assertEqual(row(out, 'горпол', 'ГБУЗ "Городская поликлиника"')[9], 4*n)
                    self.assertEqual(row(out, 'область', 'Городская пол.')[3:5], (2*d, 2*y))
                    self.assertEqual(row(out, 'область', 'Бековский')[3:5], (d, y))
                    self.assertEqual(row(out, 'визуальная', 'Бековский')[2:5:2], (112, 55))
                    self.assertEqual(row(out, 'ол', 'Бековский')[1:3], (y, d))
                    self.assertEqual(row(out, 'ол', 'Бековский', 'Данные')[29], round(d/y*100, 1))
                    self.assertEqual(row(out, 'ол', 'Бековский')[19:21], (10, 1))
                    self.assertEqual(row(out, 'онко', 'Бековский')[19:21], (14, 4))
                    self.assertEqual(row(out, 'заболеваемость', 'Бековская УБ')[23:26:2], (14, 4))

    def test_identity(self):
        for raw, expected in converter.load_custom_mapping().items():
            self.assertEqual(converter.get_canonical_name(raw, {}), Path(expected).stem)
        for name in converter.CANONICAL_NAMES:
            self.assertEqual(converter.get_canonical_name(name + '.xlsx', {}), name)
        self.cur.mkdir()
        path = self.cur / 'ФСН 7, обр. 2026_Поликлиника № 13_01.01.2026-31.03.2026.xlsx'
        wb = make_workbook([100]*6, [1]*4, 0, modern=True)
        wb.save(path)
        self.assertEqual(converter.get_canonical_name(path, {}), 'Поликлиника_13')
        ws = wb['Параметры']
        ws['A24'], ws['B24'] = '  сРЕз: ', 'ГБУЗ «Городская поликлиника №13»'
        wb.save(path)
        self.assertEqual(converter.get_canonical_name(path, {}), 'Поликлиника_13')
        with self.assertRaisesRegex(ValueError, 'конфликт'):
            converter.get_canonical_name(path, {path.name: 'Поликлиника_1.xlsx'})
        ws['B24'] = 'Поликлиника № 1'
        wb.save(path)
        with self.assertRaisesRegex(RuntimeError, 'конфликт'):
            converter.convert_folder(self.cur, self.out, lambda *_: None, strict=True)
        ws['B24'] = 'Поликлиника №13'
        ws.append(['Срез', 'Поликлиника №13'])
        wb.save(path)
        with self.assertRaisesRegex(RuntimeError, 'повторяется'):
            converter.convert_folder(self.cur, self.out, lambda *_: None, strict=True)
        ws.delete_rows(25)
        wb.save(path)
        wb.save(self.cur / 'другая выгрузка.xlsx')
        with self.assertRaisesRegex(RuntimeError, 'дубликат'):
            converter.convert_folder(self.cur, self.out, lambda *_: None, strict=True)

    def test_empty_unknown_and_mixed(self):
        self.cur.mkdir()
        with self.assertRaisesRegex(RuntimeError, 'Нет форм'):
            converter.convert_folder(self.cur, self.out, lambda *_: None, strict=True)
        wb = make_workbook([100]*6, [1]*4, 0, modern=True)
        wb.save(self.cur / 'форма.xlsx')
        with self.assertRaisesRegex(RuntimeError, 'определить МО'):
            converter.convert_folder(self.cur, self.out, lambda *_: None, strict=True)
        (self.cur / 'форма.xlsx').rename(self.cur / 'Бековский.xlsx')
        make_workbook([100]*6, [1]*4, 0).save(self.cur / 'Вадинский.xlsx')
        for edition in (OLD, NEW):
            rc, msg = run_cli('--current', self.cur, '--edition', edition, '--reports', 'зно',
                              '--out', self.out)
            self.assertNotEqual(rc, 0)
            self.assertIn('ПРЕРВАНО', msg)
            self.assertFalse(list(self.out.glob('*.xlsx')))

    def test_required_cells_and_pairing(self):
        self.cur.mkdir()
        self.yr.mkdir()
        current = self.cur / 'Бековский.xlsx'
        annual = self.yr / 'Бековский.xlsx'

        def fresh(modern=True):
            return make_workbook([100]*6, [14, 0, 13, 12], 0, modern=modern, d2000=(0, 0))

        def run(key):
            return run_cli('--no-convert', '--current', self.cur, '--yearly', self.yr,
                           '--edition', NEW, '--yearly-edition', OLD, '--reports', key,
                           '--out', self.out, '--month', 6)

        fresh().save(current)
        for key in ('ол', 'область'):
            self.assertNotEqual(run(key)[0], 0)
        fresh(False).save(self.yr / 'Вадинский.xlsx')
        self.assertIn('нет пары', run('ол')[1])
        (self.yr / 'Вадинский.xlsx').rename(annual)
        for key in ('ол', 'область', 'зно'):
            self.assertEqual(run(key)[0], 0)
        self.assertEqual(row(self.out, 'зно', 'Бековский')[1], 0)
        for key, sheet, address, value in [
            ('ол', '2100', 'G4', None), ('ол', '2100', 'G4', 'ошибка'),
            ('ол', '2100', 'G4', 'NaN'), ('ол', '2100', 'B4', '02'),
            ('ол', '2100', 'C4', 'C00-96'), ('зно', '2000', 'B4', 'М'),
            ('зно', '2000', 'E3', False), ('зно', '2000', 'E4', -1),
            ('онко', '2200', 'C13', 'C19'), ('заболеваемость', '2200', 'J13', None),
            ('визуальная', '2200', 'G7', None), ('онко', '2200', 'J2', None),
            ('область', '2100', 'I4', 'Inf'),
        ]:
            with self.subTest(key=key, sheet=sheet, address=address):
                wb = fresh()
                wb[sheet][address] = value
                wb.save(current)
                rc, log = run(key)
                self.assertNotEqual(rc, 0, log)
        wb = fresh()
        wb['2100'].append([cell.value for cell in wb['2100'][4]])
        wb.save(current)
        self.assertIn('должна быть одна', run('ол')[1])
        fresh().save(current)
        wb = fresh(False)
        wb['2100']['E5'] = None
        wb.save(annual)
        self.assertNotEqual(run('ол')[0], 0)
        self.assertNotEqual(run('область')[0], 0)
        annual.write_bytes(b'corrupt')
        self.assertNotEqual(run('ол')[0], 0)

    def test_missing_2120_and_empty_city(self):
        make_inputs(self.cur, NEW)
        make_inputs(self.yr, OLD, True)
        path = next(self.cur.glob('*№*'))
        wb = openpyxl.load_workbook(path)
        del wb['2120']
        wb.save(path)
        args = ['--current', self.cur, '--yearly', self.yr, '--edition', NEW,
                '--yearly-edition', OLD, '--reports', 'горпол', '--out', self.out]
        self.assertIn('2120', run_cli(*args)[1])
        path.unlink()
        self.assertNotEqual(run_cli(*args)[0], 0)

    def test_independent_control_catches_shared_bad_mask(self):
        self.cur.mkdir()
        self.yr.mkdir()
        for folder, modern in ((self.cur, True), (self.yr, False)):
            make_workbook([100]*6, [14, 6, 93, 12], 0, modern=modern).save(folder / 'Бековский.xlsx')
        p, annual = profile(NEW), profile(OLD)
        # Обе стороны штатной сверки прочтут H вместо E и получат 93.
        annual['исходники']['итог_2100']['колонки']['дн_впервые']['колонка'] = 7
        result = pipeline.run_pipeline(p, ['область'], ROOT, self.cur, self.yr, 6, 2026,
                                       self.out, yearly_profile=annual, log=lambda *_: None)
        self.assertEqual(result['verdict'], 'НЕ ПРОЙДЕНА')
        self.assertIn('Контроль по ячейкам', result['results']['область'].issues[0])
        self.assertIn('93', result['results']['область'].issues[0])

    def test_late_error_cannot_be_success(self):
        self.cur.mkdir()
        make_workbook([100]*6, [4]*4, 0).save(self.cur / 'Бековский.xlsx')
        with patch('core.reporter_pivot.build_pivot_report', side_effect=OSError('test error')):
            result = pipeline.run_pipeline(profile(OLD), ['зно', 'онко'], ROOT, self.cur, None,
                                           6, 2026, self.out, log=lambda *_: None)
        self.assertEqual(result['verdict'], 'НЕ ПРОЙДЕНА')
        self.assertIn('test error', result['results']['онко'].error)

    def test_emulator_distinct_origins(self):
        self.cur.mkdir()
        self.yr.mkdir()
        make_workbook([100]*6, [81, 7, 2, 3], 0, modern=True, label='БЕКОВСКИЙ').save(
            self.cur / 'файл текущий.xlsx')
        make_workbook([100]*6, [44, 5, 2, 3], 0).save(self.yr / 'беково.xlsx')
        p, annual = profile(NEW), profile(OLD)
        conv = state.ConvertedFolders().prepare(self.cur, self.yr)
        self.addCleanup(conv.cleanup)
        with patch.object(state, 'REPORTS_DIR', str(self.out)):
            run = state.run_report(p, 'ол', conv, 6, 2026, yearly_profile=annual)
            self.assertIsNone(run['error'])
            tree = lineage.lineage_pivot(p, 'ол', run, 'Бековский', 'ЗНО всего', '%')
            origins = {h['period']: h for h in lineage.collect_highlights(tree)}
            self.assertEqual(set(origins), {'yearly', 'current'})
            self.assertEqual(origins['yearly']['cell']['file'], 'беково.xlsx')
            self.assertEqual(origins['yearly']['edition'], OLD)
            self.assertEqual(origins['yearly']['cells'], [{'row': 4, 'col': 4}])
            self.assertEqual(origins['current']['cell']['file'], 'файл текущий.xlsx')
            self.assertEqual(origins['current']['edition'], NEW)
            self.assertEqual(origins['current']['cells'], [{'row': 3, 'col': 6}])
            run = state.run_report(p, 'визуальная', conv, 6, 2026, yearly_profile=annual)
            tree = lineage.lineage_table(p, 'визуальная', run, 0, 2)
            self.assertEqual(len(lineage.collect_highlights(tree)[0]['cells']), 11)
            self.assertIn('"value": 112.0', json.dumps(tree))
            run = state.run_report(p, 'область', conv, 6, 2026, yearly_profile=annual)
            tree = lineage.lineage_table(p, 'область', run, 1, 4)
            self.assertEqual(lineage.collect_highlights(tree)[0]['period'], 'yearly')
            self.assertEqual(tree['value'], 44)


    def test_http_same_name_in_both_periods(self):
        from emulator import server
        for folder, edition, yearly in ((self.cur, NEW, False), (self.yr, OLD, True)):
            make_inputs(folder, edition, yearly)
            next(folder.glob('*БЕКОВСКИЙ*' if not yearly else 'беково.xlsx')).rename(
                folder / 'Бековский.xlsx')
        with patch.object(state, 'SETTINGS_PATH', str(self.tmp/'settings.json')), \
                patch.object(state, 'REPORTS_DIR', str(self.out)), \
                patch.object(server, 'EMU', server.EmuState()):
            httpd = server.ThreadingHTTPServer(('127.0.0.1', 0), server.Handler)
            self.addCleanup(httpd.server_close)
            threading.Thread(target=httpd.serve_forever, daemon=True).start()
            self.addCleanup(httpd.shutdown)

            def call(route, body=None, **query):
                url = f'http://127.0.0.1:{httpd.server_port}/api/{route}'
                data = json.dumps(body).encode() if body is not None else None
                with urllib.request.urlopen(url+'?'+urllib.parse.urlencode(query),
                                            data=data, timeout=60) as response:
                    return json.load(response)

            call('settings', {'profile': NEW, 'yearly_profile': OLD,
                              'current_folder': str(self.cur), 'yearly_folder': str(self.yr)})
            self.assertEqual(call('state')['settings']['yearly_profile'], OLD)
            response = call('recalc', {})
            self.assertTrue(response['ok'])
            self.assertEqual(len(response['grids']), 8)
            self.assertFalse([g['error'] for g in response['grids'].values() if g['error']])
            self.assertEqual(response['grids']['ол']['grid']['headers'][1], 'умер до 1 года')
            self.assertEqual(response['grids']['ол']['grid']['values']['Бековский']['ЗНО всего'],
                             [43, 9, 20.9])
            for measure, period, expected, code in [('м1', 'yearly', '43', 'C00-96'),
                                                     ('м2', 'current', '9', 'C00-C96')]:
                result = call('lineage', key='ол', район='Бековский', loc='ЗНО всего', мера=measure)
                h, = result['highlights']
                self.assertEqual(h['period'], period)
                self.assertEqual(h['cell']['file'], 'Бековский.xlsx')
                grid = call('sheet', file=h['cell']['file'], period=period, sheet='2100')['grid']
                cell, = h['cells']
                self.assertEqual(grid['rows'][cell['row']][cell['col']], expected)
                mask = call('mask', period=period, name='итог_2100')['mask']
                self.assertEqual(mask['строка']['значения'], ['01', code])
            # Изменение файла на диске при прежнем пути не должно оставлять старый результат.
            (self.yr / 'Бековский.xlsx').unlink()
            self.assertIn('нет пары', call('recalc', {})['grids']['ол']['error'])
            server.EMU.conv.cleanup()


class ClinicException(unittest.TestCase):
    approved = frozenset({'Поликлиника_10'})

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.tmp = Path(temp.name)
        self.cur, self.yr, self.out = [self.tmp / name for name in ('cur', 'yr', 'out')]
        self.logs = []
        for folder in (self.cur, self.yr):
            folder.mkdir()
            self.form(folder, 13, zero=False)

    def form(self, folder, number=10, zero=True, damage=None):
        wb = make_workbook([120, 15, 20, 19, 7, 13], [97, 9, 201, 107], 5,
                           modern=folder == self.cur, label=f'Поликлиника № {number}')
        if zero:
            for sheet in wb:
                for values in sheet:
                    for cell in values:
                        if isinstance(cell.value, (int, float)):
                            cell.value = 0
        if damage:
            sheet, coord, value = damage
            wb[sheet][coord] = value
        path = folder / f'Поликлиника_{number}.xlsx'
        wb.save(path)
        return path

    def execute(self, approved=frozenset(), verify=False, keys=('горпол',)):
        action = pipeline.verify_existing if verify else pipeline.run_pipeline
        return action(profile(NEW), keys, ROOT, self.cur, self.yr, 6, 2026, self.out,
                      yearly_profile=profile(OLD), log=self.logs.append, skip_clinics=approved)

    def values(self):
        book = openpyxl.load_workbook(report(self.out, 'горпол'))
        try:
            return list(book.active.values)
        finally:
            book.close()

    def test_zero_pair_and_reverification(self):
        from core.controls import clinic_candidates
        self.form(self.cur)
        annual = self.form(self.yr)
        self.assertEqual(self.execute()['verdict'], 'ПРОЙДЕНА', self.logs)
        baseline = self.values()
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРЕРВАНО')
        annual.unlink()
        self.assertIn('нет пары', str(self.execute()['sanity_issues']))
        self.assertEqual(clinic_candidates(profile(NEW), self.cur, self.yr, profile(OLD)),
                         {'Поликлиника_10': ('Поликлиника №10', 'годовая')})
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРОЙДЕНА', self.logs)
        self.assertTrue(any('ИСКЛЮЧЕНИЕ' in m and 'Поликлиника_10' in m for m in self.logs))
        self.assertEqual(self.values(), baseline)  # все строки, формулы и сумма
        zero = row(self.out, 'горпол', 'Поликлиника №10')
        self.assertEqual([zero[j-1] for j in (2, 4, 5, 7, 8, 10, 11, 12, 14, 15, 17)], [0]*11)
        for label in ('Поликлиника №13', 'ГБУЗ "Городская поликлиника"'):
            values = row(self.out, 'горпол', label)
            self.assertEqual((values[3], values[4], values[9]), (9, 97, 120))
        self.assertEqual(self.execute(verify=True)['verdict'], 'НЕ ПРОЙДЕНА')
        self.assertEqual(self.execute(self.approved, verify=True)['verdict'], 'ПРОЙДЕНА')
        self.assertEqual(self.execute()['verdict'], 'ПРЕРВАНО')
        path = report(self.out, 'горпол')
        wb = openpyxl.load_workbook(path)
        next(r for r in wb.active.rows if r[0].value == zero[0])[4].value = 1
        wb.save(path)
        issues = self.execute(self.approved, verify=True)['results']['горпол']
        self.assertTrue(any('Контроль по ячейкам' in m and '№10' in m for m in issues), issues)

    def test_full_city_total(self):
        for n in range(1, 15):
            if n != 10:
                for folder in (self.cur, self.yr):
                    self.form(folder, n, zero=False)
        self.form(self.cur)
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРОЙДЕНА', self.logs)
        total = row(self.out, 'горпол', 'ГБУЗ "Городская поликлиника"')
        self.assertEqual((total[3], total[4], total[9]), (13*9, 13*97, 13*120))
        self.assertEqual(row(self.out, 'горпол', 'Поликлиника №10')[9], 0)

    def test_invalid_or_nonzero(self):
        for damage in [('2100', 'G4', 1), ('2100', 'G5', 7), ('2200', 'D4', 9),
                       ('2200', 'E3', None), ('2100', 'E4', 'ошибка'),
                       ('2000', 'E4', 2), ('2120', 'A3', -1), ('2200', 'C3', 'C00-96'),
                       ('2200', 'G4', '=0'), ('Параметры', 'B3', 'Поликлиника № 11')]:
            with self.subTest(damage=damage):
                path = self.form(self.cur, damage=damage)
                result = self.execute(self.approved)
                self.assertEqual(result['verdict'], 'ПРЕРВАНО', self.logs)
                self.assertIn('Поликлиника_10', str(result['sanity_issues']))
        path.write_bytes(b'broken')
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРЕРВАНО')
        self.assertFalse(report(self.out, 'горпол').exists())

    def test_scope_and_reverse_direction(self):
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРЕРВАНО')  # нет обоих
        self.form(self.yr)
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРОЙДЕНА', self.logs)
        self.assertEqual(self.execute(self.approved, keys=['дд'])['verdict'], 'ПРЕРВАНО')
        self.form(self.yr, damage=('2100', 'E5', 1))
        self.assertEqual(self.execute(self.approved)['verdict'], 'ПРЕРВАНО')
        self.form(self.yr)
        self.form(self.cur, 11)
        self.assertIn('Поликлиника_11', str(self.execute(self.approved)['sanity_issues']))
        self.assertEqual(self.execute(self.approved | {'Поликлиника_11'})['verdict'], 'ПРОЙДЕНА')
        self.assertEqual(self.execute({'Пенза'})['verdict'], 'ПРЕРВАНО')

    def test_gui_approval_is_local(self):
        import runpy
        from types import SimpleNamespace
        module = runpy.run_path(str(ROOT / 'main.pyw'))
        approve = module['App']._approve_clinics
        app = SimpleNamespace(profile=profile(NEW), yearly_profile=profile(OLD),
                              log=self.logs.append, root=None)
        self.form(self.cur)
        with patch.dict(approve.__globals__, ClinicDialog=lambda *args: SimpleNamespace(
                result=next(answers))), patch.object(module['messagebox'], 'showerror') as error:
            answers = iter((True, None))
            self.assertEqual(approve(app, ['горпол'], self.cur, self.yr), self.approved)
            self.assertIsNone(approve(app, ['горпол'], self.cur, self.yr))
            error.assert_called_once()
            self.assertEqual(approve(app, ['ол'], self.cur, self.yr), frozenset())


if __name__ == '__main__':
    unittest.main()
