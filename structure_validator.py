"""Независимая проверка структуры Ф7 непосредственно по ячейкам Excel.

Паспорт отчётов правится пользователем. Здесь только контрольные признаки двух
известных выгрузок. Не используем SourceFile, pandas и коллекторы генератора.
"""

import os
import re
from contextvars import ContextVar
from contextlib import contextmanager

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


class InvalidForm(ValueError):
    pass


_books = ContextVar('control_books', default=None)


@contextmanager
def control_session():
    token = _books.set({})
    try:
        yield
    finally:
        _books.reset(token)


def _cells(path):
    cache = _books.get()
    if cache is not None and path in cache:
        return cache[path]
    wanted = {'2000', '2100', '2200', '2120', 'Параметры'}
    if path.lower().endswith('.xls'):
        import xlrd
        with xlrd.open_workbook(path, on_demand=True) as wb:
            sheets = {}
            for name in wanted.intersection(wb.sheet_names()):
                ws = wb.sheet_by_name(name)
                sheets[name] = [ws.row_values(i) for i in range(ws.nrows)]
    else:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            sheets = {name: list(wb[name].values)
                      for name in wanted.intersection(wb.sheetnames)}
        finally:
            wb.close()
    if cache is not None:
        cache[path] = sheets
    return sheets


def _text(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return '' if v is None else str(v).strip()


class ControlBook:
    """Нумерация строк и граф здесь, как на бланке, с единицы."""

    def __init__(self, path, profile):
        self.path = os.fspath(path)
        self.period = 'форма'
        self.edition = profile['редакция']
        self.modern = profile.get('формат') == 'ФСН'
        self.offset = int(profile.get('сдвиг_итога_2200', 0))
        self.sheets = _cells(self.path)
        self.headers = {}
        self.index = {}

    def header(self, sheet):
        if sheet not in self.sheets:
            raise InvalidForm(f'отсутствует лист {sheet}')
        if sheet not in self.headers:
            n = {'2000': 5, '2100': 9, '2200': 10, '2120': 6}[sheet]
            marker = [str(i) for i in range(1, n + 1)]
            rows = self.sheets[sheet]
            matches = [i for i, r in enumerate(rows) if list(map(_text, r[:n])) == marker]
            if sheet == '2000':
                # На следующих страницах бланка та же нумерация перед другими строками.
                matches = [i for i in matches if i+1 < len(rows) and
                           tuple(map(_text, rows[i+1][1:3])) == ('М', '01')]
            if len(matches) != 1:
                raise InvalidForm(f'{sheet}: ожидалась одна строка нумерации граф 1–{n}')
            self.headers[sheet] = matches[0]
            by_number = {}
            for i in range(matches[0]+1, len(rows)):
                key = _text(rows[i][2 if sheet == '2000' else 1])
                by_number.setdefault(key, []).append(i)
            self.index[sheet] = by_number
        return self.headers[sheet]

    def row(self, sheet, number, expected=None):
        header = self.header(sheet)
        if sheet == '2120':
            if header+1 >= len(self.sheets[sheet]):
                raise InvalidForm('2120: нет строки под нумерацией граф')
            return header+1
        key = f'{number:02}'
        found = self.index[sheet].get(key, [])
        if len(found) != 1:
            raise InvalidForm(f'{sheet}: строка {key} должна быть одна, найдено {len(found)}')
        i = found[0]
        cells = self.sheets[sheet][i]
        if sheet == '2000':
            if _text(cells[1]) != ('М' if number == 1 else 'Ж'):
                raise InvalidForm(f'2000: строка {key}, неверный пол')
            if number == 1 and _text(cells[3]) != 'C00-96':
                raise InvalidForm('2000: не распознан код итога в графе 4')
            if number == 2 and bool(_text(cells[0])) == self.modern:
                raise InvalidForm('2000: структура заголовка не соответствует редакции')
        else:
            if number == 1:
                expected = 'C00-C96' if self.modern else 'C00-96'
            code = ''.join(_text(cells[2]).split())
            if expected and code != expected:
                raise InvalidForm(f'{sheet}, строка {key}: код {code!r}, ожидался {expected}. '
                                  'Проверьте редакцию и состав папки')
        return i

    def value(self, sheet, number, col, expected=None):
        i = self.row(sheet, number, expected)
        if sheet == '2200' and number == 1:
            col += self.offset
        cells = self.sheets[sheet][i]
        text = _text(cells[col-1] if col <= len(cells) else None)
        text = text.replace(' ', '').replace('\xa0', '')
        if not re.fullmatch(r'\d+(?:[.,]0+)?', text):
            raise InvalidForm(f'{self.period}, {self.edition}, {sheet}!{get_column_letter(col)}{i+1}: '
                              'нужно целое неотрицательное число, получено '
                              + (repr(text) if text else 'пустое значение'))
        return int(re.split('[.,]', text)[0])

    def check_edition(self, annual=False):
        if not self.modern and 'Параметры' in self.sheets:
            raise InvalidForm('обнаружен лист «Параметры» в классической папке')
        if annual or '2100' in self.sheets:
            self.row('2100', 1)
        if '2200' in self.sheets:
            self.row('2200', 1)
        if not annual and '2000' in self.sheets:
            self.row('2000', 1)
            self.row('2000', 2)
        if not self.sheets.keys() & {'2100', '2200', '2000'}:
            raise InvalidForm('не найдены контрольные листы Ф7')

    def period_warning(self, year, annual):
        """Период может быть неполным. Пометка «обр.» вообще не задаёт период."""
        for row in self.sheets.get('Параметры', []):
            if _text(row[0]).casefold().rstrip(':') == 'период' and len(row) > 1:
                period = _text(row[1])
                dates = re.findall(r'\d{2}\.\d{2}\.\d{4}', period)
                target = year - int(annual)
                if dates and (any(int(d[-4:]) != target for d in dates) or
                              annual and dates != [f'01.01.{target}', f'31.12.{target}']):
                    return f'проверьте период «{period}», ожидается {target} г.'
        if not self.modern:
            for row in self.sheets.get('2100', [])[:4]:
                match = re.search(r'период\s*:.*?(\d{4})', _text(row[0]), re.I)
                if match and int(match[1]) != year - int(annual):
                    return f'в заголовке указан {match[1]} г., проверьте период'


def validate_file(filepath, config=None, log_callback=None, *, profile=None, annual=False):
    """Проверка целого бланка. Старый аргумент config оставлен для совместимости."""
    from core.controls import expected_cells
    profile = profile or {'редакция': 'Ф7-2026'}
    try:
        book = ControlBook(filepath, profile)
        book.check_edition(annual)
        if annual:
            expected_cells('ол', None, book, annual_only=True)
        else:
            for key in ('зно', 'дд', 'горпол', 'визуальная', 'онко', 'ол'):
                expected_cells(key, book, book)
        return []
    except Exception as exc:
        return [f'{os.path.basename(filepath)}, {profile["редакция"]}: {exc}']


def validate_folder(folder, config_path=None, log_callback=None, log_file=None, *,
                    profile=None, annual=False):
    from converter import source_files
    errors = {}
    messages = []
    for filename in source_files(folder):
        issues = validate_file(os.path.join(folder, filename), profile=profile, annual=annual)
        if issues:
            errors[filename] = issues
        messages.extend(issues or [filename + ': ОК'])
    if not messages:
        messages.append('Нет форм Excel')
        errors[folder] = messages
    if log_callback:
        for msg in messages:
            log_callback(msg)
    if log_file:
        with open(log_file, 'w', encoding='utf-8') as out:
            out.write('\n'.join(messages) + '\n')
    return errors
