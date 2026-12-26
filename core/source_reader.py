"""Чтение входных масок Ф7. Строки форм и индексы Excel не взаимозаменяемы."""

import math
import os
from contextlib import contextmanager
from contextvars import ContextVar

import pandas as pd
from openpyxl.utils import get_column_letter

from .numbers import parse_number


class SourceError(Exception):
    """Нет однозначно читаемого значения по маске."""


_cache = ContextVar('f7_sheets', default=None)


@contextmanager
def source_session():
    """Кэш существует только в пределах одного запуска (в том числе в HTTP)."""
    token = _cache.set({})
    try:
        yield
    finally:
        _cache.reset(token)


def column(spec):
    while isinstance(spec, dict):
        spec = spec['колонка']
    return spec


def code_key(value):
    return ''.join(str(value).split()).upper()


class SourceFile:
    def __init__(self, path):
        self.path = path
        self.name = os.path.basename(path)
        cache = _cache.get()
        self._sheets = {} if cache is None else cache.setdefault(os.path.abspath(path), {})
        self.code_indices = []
        self.named_indices = {}

    def sheet(self, sheet_name, skiprows=None):
        if sheet_name not in self._sheets:
            try:
                df = pd.read_excel(self.path, sheet_name=sheet_name, header=None,
                                   dtype=str, keep_default_na=False)
            except Exception as e:
                raise SourceError(f'{self.name}, лист {sheet_name} не читается: {e}') from e
            self._sheets[sheet_name] = df.fillna('').astype(str).apply(lambda x: x.str.strip())
        df = self._sheets[sheet_name]
        return df.iloc[skiprows:].reset_index(drop=True) if skiprows else df

    def _unique(self, sheet, df, columns, values, *, start=0):
        if not columns or len(columns) != len(values) or min(columns) < 0:
            raise SourceError(f'{sheet}: неверно задан ключ строки {values}')
        if max(columns) >= df.shape[1]:
            raise SourceError(f'{self.name}, {sheet}: отсутствует графа {max(columns)+1}')
        matches = [i for i in range(start, len(df))
                   if all(df.iat[i, c] == str(v).strip() for c, v in zip(columns, values))]
        if len(matches) > 1:
            raise SourceError(f'{self.name}, {sheet}: неоднозначная строка {values}, '
                              f'номера Excel {[i+1 for i in matches]}')
        return matches[0] if matches else None

    def _header(self, cfg):
        count = cfg.get('графы')
        if not count:
            return -1
        sheet = cfg['лист']
        df = self.sheet(sheet)
        if sheet == '2000':
            # В классической форме графы печатаются повторно на каждой странице.
            # Проверяем шапку непосредственно над единственной строкой М/01.
            first = self._unique(sheet, df, [1, 2], ['М', '01'])
            if not first:
                raise SourceError(f'{self.name}, 2000: не найдена строка М/01 под шапкой')
            df = df.iloc[first-1:first]
            self._unique_header(sheet, df, count)
            return first - 1
        return self._unique_header(sheet, df, count)

    def _unique_header(self, sheet, df, count):
        row = self._unique(sheet, df, list(range(count)), list(range(1, count+1)))
        if row is None:
            raise SourceError(f'{self.name}, {sheet}: нет нумерации граф 1–{count}')
        return row

    def find_row(self, sheet_name, locator, skiprows=None):
        df = self.sheet(sheet_name, skiprows)
        idx = self._unique(sheet_name, df, locator['колонки'], locator['значения'])
        if idx is not None and locator.get('тип') == 'якорь_строк':
            idx += int(locator.get('смещение_данных', 1))
        return idx

    def value_at(self, sheet_name, row_idx, column, skiprows=None):
        df = self.sheet(sheet_name, skiprows)
        if row_idx is None or not 0 <= row_idx < len(df) or not 0 <= column < df.shape[1]:
            return None
        return df.iat[row_idx, column] or None

    def _count(self, sheet, row, col, hint):
        raw = self.value_at(sheet, row, col)
        value = parse_number(raw, None)
        if value is None or not math.isfinite(value) or value < 0 or not value.is_integer():
            address = f'{sheet}!{get_column_letter(col+1)}{row+1}'
            reason = 'пусто' if raw is None else f'некорректное число {raw!r}'
            raise SourceError(f'{self.name}, {address} ({hint}): {reason}')
        return value

    def read_indicator(self, source_cfg, field_cfg, path_hint):
        sheet, loc = source_cfg['лист'], source_cfg['строка']
        header = self._header(source_cfg)
        row = self.find_row(sheet, loc)
        if row is None or row <= header:
            raise SourceError(f'{self.name}, {sheet}: нет строки {loc["значения"]} '
                              f'после шапки ({path_hint})')
        if sheet in ('2100', '2200', '2000'):
            number_col = 2 if sheet == '2000' else 1
            number = self.value_at(sheet, row, number_col)
            self._unique(sheet, self.sheet(sheet), [number_col], [number], start=header+1)
        return self._count(sheet, row, column(field_cfg), path_hint)

    def _indexed(self, cfg, keys, number_col=1, code_col=2):
        """Вычитываем только строки паспорта. Подгруппы с тем же кодом не суммируются."""
        sheet = cfg['лист']
        df = self.sheet(sheet)
        start = self._header(cfg) + 1
        if max(number_col, code_col) >= df.shape[1]:
            raise SourceError(f'{self.name}, {sheet}: нет графы номера или МКБ')
        numbers = {}
        for i in range(start, len(df)):
            numbers.setdefault(df.iat[i, number_col], []).append(i)
        for number, expected in keys:
            indices = numbers.get(number, [])
            if len(indices) != 1:
                raise SourceError(f'{self.name}, {sheet}: строка {number} ({expected}) '
                                  f'должна быть одна, найдено {len(indices)}')
            i = indices[0]
            code = df.iat[i, code_col]
            if code_key(code) != code_key(expected):
                raise SourceError(f'{self.name}, {sheet}, строка {number}: '
                                  f'ожидался код {expected}, получен {code!r}')
            yield i, number, expected

    def read_code_rows(self, source_cfg):
        cols = source_cfg['колонки']
        sheet = source_cfg['лист']
        aliases = source_cfg.get('соответствие_кодов', {})
        self.code_indices = []
        rows = []
        keys = source_cfg['ключи_строк'].items()
        for i, num, code in self._indexed(source_cfg, keys, column(cols['номер']),
                                          column(cols['код'])):
            row = {'код': aliases.get(code, code), 'номер': num}
            for name, spec in cols.items():
                if name not in ('номер', 'код'):
                    row[name] = self._count(sheet, i, column(spec), f'{num} {name}')
            rows.append(row)
            self.code_indices.append(i)
        return rows

    def read_named_rows(self, source_cfg):
        """Стабильные имена групп в профиле, привязка к номеру и коду строки."""
        sheet = source_cfg['лист']
        names = source_cfg['названия']
        keys = source_cfg['ключи_строк']
        if len(keys) != len(names) or len(set(names)) != len(keys):
            raise SourceError(f'{sheet}: не совпадают списки локализаций и ключей')
        self.named_indices = {}
        result = {}
        for name, (i, number, code) in zip(names, self._indexed(source_cfg, keys)):
            self.named_indices[name] = i
            result[name] = {field: self._count(sheet, i, column(spec), f'{number} {code}')
                            for field, spec in source_cfg['колонки'].items()}
        return result
