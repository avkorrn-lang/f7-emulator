"""Контроль из исходных ячеек в готовый Excel, без масок и расчётов builder.

Номера строк бланка, номера граф и позиции в неизменных выходных шаблонах
зафиксированы отдельно от редактируемых масок. Так ошибка в маске или
справочнике не подменит одновременно результат и контрольный пример.
"""

import os
import re
from contextlib import contextmanager

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from structure_validator import ControlBook, InvalidForm, control_session
from .source_reader import source_session


@contextmanager
def run_session():
    with source_session(), control_session():
        yield


# Порядок групп на листе «Отчёт». В парах указаны строки 2200 и МКБ.
_GROUPS = (
    ((1, None),), ((5, 'C01-C09'),), ((6, 'C10'), (7, 'C11-C13')),
    ((8, 'C15'),), ((9, 'C16'),), ((10, 'C18'),),
    ((11, 'C19'), (12, 'C20,C21')), ((13, 'C22'),), ((14, 'C25'),),
    ((15, 'C32'),), ((16, 'C33,C34'),), ((21, 'C50'),), ((22, 'C53'),),
    ((25, 'C61'),),
)


def _sum(book, sheet, group, column):
    total = 0
    for number, code in group:
        if code == 'C20,C21' and book.modern:
            code = 'C20-C21'
        if sheet == '2100' and number != 1:
            number += 3
        total += book.value(sheet, number, column, code)
    return total


def expected_cells(key, current, yearly=None, *, annual_only=False):
    """Ожидания для одной строки отчёта, ключи — номера выходных граф."""
    if key == 'зно':
        return {2: sum(current.value('2000', n, 5) for n in (1, 2))}
    if key == 'дд':
        dn = current.value('2100', 1, 5)
        return {2: current.value('2200', 1, 4), 3: current.value('2200', 1, 5),
                5: dn, 6: dn + current.value('2120', 1, 1)}
    if key in ('горпол', 'область'):
        expected = {2: current.value('2200', 1, 5), 4: current.value('2100', 1, 7),
                    5: yearly.value('2100', 1, 5), 7: current.value('2100', 1, 8),
                    8: current.value('2100', 1, 9)}
        for out, col in zip((10, 11, 12, 14, 15), (4, 7, 8, 9, 10)):
            expected[out] = current.value('2200', 1, col)
        if key == 'горпол':
            expected[17] = current.value('2120', 1, 1)
        return expected
    if key == 'визуальная':
        shift = int(current.modern)
        group = ((4, 'C00'), (5, 'C01-C09'), (6, 'C10'), (12, 'C20,C21'),
                 (18, 'C43'), (19, 'C44'), (21, 'C50'), (22, 'C53'), (28, 'C69'),
                 (29 + shift, 'C73'), (30 + shift, 'C51,C52,C60,C62,C63.2'))
        return {2: current.value('2200', 1, 4),
                3: _sum(current, '2200', group, 4), 5: _sum(current, '2200', group, 7)}
    expected = {}
    if key == 'заболеваемость':
        for col, group in zip((4, 9, 14, 19, 24, 29, 34, 39), (0, 10, 4, 5, 6, 13, 11, 12)):
            expected[col] = _sum(current, '2200', _GROUPS[group], 4)
            expected[col+2] = _sum(current, '2200', _GROUPS[group], 10)
    elif key in ('ол', 'онко'):
        for index, group in enumerate(_GROUPS):
            col = 2 + 3 * index
            if key == 'ол':
                expected[col] = _sum(yearly, '2100', group, 5)
                if not annual_only:
                    expected[col+1] = _sum(current, '2100', group, 7)
            else:
                expected[col] = _sum(current, '2200', group, 4)
                expected[col+1] = _sum(current, '2200', group, 10)
    return expected


def _books(folder, profile, period, year, log):
    from converter import source_files, CANONICAL_NAMES
    if not folder or not os.path.isdir(folder):
        raise InvalidForm(f'{period} папка не указана или не найдена')
    result = {}
    for name in source_files(folder):
        stem = os.path.splitext(name)[0]
        if stem in result or stem not in CANONICAL_NAMES:
            raise InvalidForm(f'{period} папка: дубликат или неизвестная МО {name}')
        try:
            book = ControlBook(os.path.join(folder, name), profile)
            book.period = period
            book.check_edition(period == 'годовая')
            if year:
                warning = book.period_warning(year, period == 'годовая')
                if warning:
                    log(f'[ВНИМАНИЕ] {period}, {name}: {warning}')
        except Exception as exc:
            raise InvalidForm(f'{period}, {profile["редакция"]}, {name}: {exc}') from exc
        result[stem] = book
    if not result:
        raise InvalidForm(f'{period} папка: нет форм Ф7')
    return result


def _labels(rep, books):
    """Состав МО определяется текущим отчётом, включая и годовой период."""
    if rep['тип'] == 'шаблон':
        return {s['файл']: s['имя'] for s in rep['строки'] if s['файл'] in books}
    regions = rep['районы']
    calculated = {spec['имя'] for spec in rep.get('вычисляемые_строки', [])}
    labels = {}
    for stem in books:
        label = regions.get('соответствие_файлов', {}).get(stem, stem)
        if label in regions['порядок'] and label not in calculated:
            labels[stem] = label
    return labels


_CLINICS = tuple(f'Поликлиника_{n}' for n in range(1, 15))
_CITY_COLUMNS = (2, 4, 5, 7, 8, 10, 11, 12, 14, 15, 17)


def clinic_label(rep, stem, current, annual):
    """Допустима только одна отсутствующая сторона штатной строки Горпол."""
    if stem not in _CLINICS or (stem in current) == (stem in annual):
        raise InvalidForm(f'Горпол, {stem}: нужна ровно одна форма номерной поликлиники')
    mapping = rep['районы'].get('соответствие_файлов', {})
    label = _labels(rep, [stem]).get(stem)
    if (not rep.get('нулевые_строки') or not rep.get('годовые_поля')
            or not label or rep['районы']['порядок'].count(label) != 1
            or list(mapping.values()).count(label) != 1
            or not re.fullmatch(r'Поликлиника[. ]№' + stem.split('_')[1], label)):
        raise InvalidForm(f'Горпол, {stem}: нет однозначной штатной нулевой строки')
    return label


def _check_zero_book(book):
    from converter import get_canonical_name
    stem = os.path.splitext(os.path.basename(book.path))[0]
    if get_canonical_name(book.path, {}) != stem:
        raise InvalidForm('не подтверждена принадлежность формы поликлинике')
    # Проверить обязательные графы даже там, где в этом периоде нужна лишь одна.
    for key in ('зно', 'дд', 'горпол', 'визуальная', 'онко', 'ол'):
        if any(expected_cells(key, book, book).values()):
            raise InvalidForm(f'есть ненулевые исходные показатели для отчёта «{key}»')
    # Смотрим также подгруппы вне масок. Чтение без data_only не позволит
    # формуле без сохранённого результата выглядеть пустой ячейкой.
    wb = load_workbook(book.path, read_only=True, data_only=False)
    try:
        for sheet, first in (('2000', 5), ('2100', 4), ('2200', 4), ('2120', 1)):
            start = book.header(sheet) + 2
            end = start if sheet == '2120' else None
            rows = wb[sheet].iter_rows(min_row=start, max_row=end, values_only=True)
            for i, row in enumerate(rows, start):
                if sheet != '2120':
                    if list(map(str, row[:5])) == list('12345'):
                        continue
                    if sheet == '2000' and str(row[1]).strip().upper() not in ('М', 'Ж'):
                        # Повторные шапки возрастов между страницами формы.
                        if not str(row[2]).strip().isdigit():
                            continue
                for j, value in enumerate(row[first-1:], first):
                    text = '' if value is None else str(value).strip()
                    if text.lower() in ('', 'x', 'х') or re.fullmatch(r'0+([.,]0+)?', text):
                        continue
                    raise InvalidForm(f'{sheet}!{get_column_letter(j)}{i}: '
                                      'ненулевое или нечитаемое значение')
    finally:
        wb.close()


def _checked_skip(rep, stem, current, annual):
    label = clinic_label(rep, stem, current, annual)
    book = current.get(stem) or annual[stem]
    missing = 'годовая' if stem in current else 'текущая'
    try:
        _check_zero_book(book)
    except Exception as exc:
        raise InvalidForm(f'Горпол, {stem}: пропуск запрещён. '
                          f'{book.period} форма, {book.edition}: {exc}') from exc
    return label, missing


def clinic_candidates(profile, current_folder, yearly_folder, yearly_profile):
    """После конвертации проверяем кандидатов до показа диалога."""
    from converter import source_files

    def stems(folder):
        return {os.path.splitext(f)[0] for f in source_files(folder)}

    diff = stems(current_folder) ^ stems(yearly_folder)
    if not diff.intersection(_CLINICS):
        return {}
    current = _books(current_folder, profile, 'текущая', None, print)
    annual = _books(yearly_folder, yearly_profile or profile, 'годовая', None, print)
    return {stem: _checked_skip(profile['отчёты']['горпол'], stem, current, annual)
            for stem in _CLINICS if stem in diff}


def control_rows(profile, keys, current_folder, yearly_folder, yearly_profile,
                 *, year=None, log=print, skip_clinics=frozenset()):
    """Проверить обе папки до рендера и получить независимые контрольные числа."""
    from .pipeline import report_needs_yearly
    if skip_clinics and ('горпол' not in keys or not report_needs_yearly(profile, 'горпол')):
        raise InvalidForm('Пропуск поликлиник разрешён только для Горпол')
    current = _books(current_folder, profile, 'текущая', year, log)
    annual = {}
    if any(report_needs_yearly(profile, k) for k in keys):
        annual = _books(yearly_folder, yearly_profile or profile, 'годовая', year, log)
    for key in keys:
        rep = profile['отчёты'][key]
        labels = _labels(rep, current)
        if not labels:
            raise InvalidForm(f'«{key}»: нет подходящих текущих МО')
        if key == 'область' and 'Пенза' in current:
            needed = {'Городская_поликлиника', 'Городская_детская_поликлиника'}
            missing = needed - current.keys()
            if missing:
                raise InvalidForm('Для суммы по Пензе нет МО: ' + ', '.join(sorted(missing)))
        if report_needs_yearly(profile, key):
            others = _labels(rep, annual)
            if key == 'горпол' and skip_clinics:
                for stem in sorted(skip_clinics):
                    label, missing = _checked_skip(rep, stem, current, annual)
                    labels.pop(stem, None)
                    others.pop(stem, None)
                    log(f'[ИСКЛЮЧЕНИЕ] Горпол, {stem}: отсутствует {missing} форма. '
                        'Нулевая строка по явному исключению, данных за этот период нет.')
                    yield key, label, dict.fromkeys(_CITY_COLUMNS, 0)
                if not labels and not others:
                    raise InvalidForm('Горпол: не осталось пар поликлиник')
            if labels.keys() != others.keys():
                diff = ', '.join(sorted(labels.keys() ^ others.keys()))
                raise InvalidForm(f'«{key}»: нет пары текущая/годовая для МО {diff}')
        for stem, label in labels.items():
            try:
                values = expected_cells(key, current[stem], annual.get(stem))
            except InvalidForm as exc:
                raise InvalidForm(f'«{key}», {stem}: {exc}') from exc
            yield key, label, values


def verify_cells(profile, key, path, current, yearly, yearly_profile, *, skip_clinics=frozenset()):
    """Сверить написанные числа независимо от эталона, построенного генератором."""
    expected = control_rows(profile, [key], current, yearly, yearly_profile,
                            log=lambda *_: None, skip_clinics=skip_clinics)
    wb = load_workbook(path, read_only=True, data_only=False)
    issues = []
    try:
        ws = wb['Отчёт'] if key in ('ол', 'онко') else wb.active
        rows = {r[0]: (i, r) for i, r in enumerate(ws.values, 1) if r and r[0]}
        for _, label, values in expected:
            if label not in rows:
                issues.append(f'Контроль по ячейкам: нет строки «{label}»')
                continue
            i, row = rows[label]
            for col, required in values.items():
                actual = row[col-1] if col <= len(row) else None
                if isinstance(actual, bool) or actual != required:
                    issues.append(f'Контроль по ячейкам: {label}, {ws.title}!'
                                  f'{get_column_letter(col)}{i}: {actual!r}, '
                                  f'по исходной форме {required}')
    finally:
        wb.close()
    return issues
