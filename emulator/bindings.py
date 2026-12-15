# -*- coding: utf-8 -*-
"""Редактор привязок: «тыкнул в ячейку исходника — профиль поправился».

Предложения правок (propose_*) формируют дельту-патч для профиля:
  источник <имя>:
    лист              — с какого листа читать
    строка.колонки    — в каких колонках ключи строки
    строка.значения   — какие значения искать
    колонки.<поле>    — из какой колонки брать значение

Каждое предложение возвращает человекочитаемое описание + патч + «пробное»
чтение значения по новой привязке (реальным движком SourceFile).
"""

import os

from core.source_reader import SourceFile, SourceError
from core.numbers import parse_number


def _cell_str(v):
    if v is None:
        return ''
    s = str(v).strip()
    return '' if s.lower() == 'nan' else s


def read_sheet_grid(path, sheet, max_rows=80, max_cols=14):
    """Сетка листа исходника для показа/кликов (raw-значения)."""
    import pandas as pd
    try:
        df = pd.read_excel(path, sheet_name=sheet, header=None,
                           dtype=str).astype(str)
        df = df.apply(lambda x: x.str.strip())
    except Exception as e:
        return {'error': 'лист не читается: %s' % e}
    rows = []
    for i in range(min(len(df), max_rows)):
        row = [_cell_str(v) for v in df.iloc[i, :max_cols].tolist()]
        # расширяем до max_cols
        row += [''] * (max_cols - len(row))
        rows.append(row)
    ncols = df.shape[1]
    return {'rows': rows, 'total_rows': len(df), 'total_cols': ncols}


def sheets_of(path):
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception:
        try:
            import xlrd
            return xlrd.open_workbook(path).sheet_names()
        except Exception:
            return []


def find_file(folder, raw_name):
    return os.path.join(folder, raw_name)


# ==================== предложения ====================

def propose_row(mask_cfg, path, sheet, row_idx, key_cols=None):
    """Новые значения ключей строки по кликнутой строке.

    key_cols: колонки ключей (если юзер их задал), иначе текущие из маски.
    Возвращает (описание, патч) или (None, ошибка).
    """
    loc = mask_cfg.get('строка')
    if not loc or loc.get('тип') not in ('по_полям', 'якорь_строк'):
        return None, 'у источника нет строки-локатора (по_полям/якорь)'
    if key_cols is None:
        key_cols = loc.get('колонки', [])
    try:
        sf = SourceFile(path)
        df = sf.sheet(sheet)
        if row_idx >= len(df):
            return None, 'строка за пределами листа'
        values = []
        for c in key_cols:
            v = df.iat[row_idx, c] if c < df.shape[1] else None
            values.append(_cell_str(v))
    except Exception as e:
        return None, 'лист не читается: %s' % e
    if loc.get('тип') == 'якорь_строк':
        target = 'строка.значения (якорь)'
        patch = {'строка': {'колонки': key_cols, 'значения': values}}
    else:
        target = 'строка.значения (по полям)'
        patch = {'строка': {'колонки': key_cols, 'значения': values}}
    desc = ('ключи строки %d: колонки %s = %s'
            % (row_idx + 1, key_cols, values))
    return {'desc': desc, 'target': target, 'patch': patch,
            'values': values}, None


def propose_column(mask_cfg, field_name, col_idx):
    """Новая колонка значения для поля маски."""
    if field_name not in mask_cfg.get('колонки', {}):
        return None, 'у маски нет поля %r' % field_name
    patch = {'колонки': {field_name: {'колонка': int(col_idx)}}}
    letters = 'ABCDEFGHJKLMNPQRSTUVWXYZ'
    desc = 'колонка поля «%s»: %s (индекс %d)' % (
        field_name, col_letter(col_idx), col_idx)
    return {'desc': desc, 'target': 'колонки.%s.колонка' % field_name,
            'patch': patch}, None


def propose_sheet(mask_cfg, sheet):
    patch = {'лист': sheet}
    return {'desc': 'лист чтения: «%s»' % sheet, 'target': 'лист',
            'patch': patch}, None


def propose_names(mask_cfg, row_idx, path, sheet):
    """Добавить название строки (режим строки_по_списку)."""
    if mask_cfg.get('режим') != 'строки_по_списку':
        return None, 'маска не в режиме строки_по_списку'
    try:
        sf = SourceFile(path)
        df = sf.sheet(sheet)
        name_col = mask_cfg.get('названия_в_колонке', 0)
        v = df.iat[row_idx, name_col] if name_col < df.shape[1] else None
        name = _cell_str(v)
    except Exception as e:
        return None, 'лист не читается: %s' % e
    if not name:
        return None, 'в колонке названий пусто'
    names = list(mask_cfg.get('названия', []))
    if name not in names:
        names.append(name)
    patch = {'названия': names}
    return {'desc': 'строки по списку: + %r (всего %d)'
            % (name, len(names)),
            'target': 'названия', 'patch': patch}, None


def trial_read(mask_cfg, path, sheet, field_name):
    """Пробное чтение значения по (уже обновлённой) маске — реальным движком.

    Возвращает {'value': x, 'row': idx, 'raw': s} или ошибку.
    """
    try:
        sf = SourceFile(path)
        row_idx = sf.find_row(sheet, mask_cfg.get('строка'))
        if row_idx is None:
            return {'error': 'строка по новым ключам НЕ найдена — будет 0'}
        col_cfg = mask_cfg['колонки'][field_name]
        col = col_cfg.get('колонка') if isinstance(col_cfg, dict) else col_cfg
        raw = sf.value_at(sheet, row_idx, col)
        if raw is None:
            return {'row': row_idx, 'error': 'ячейка пуста — будет 0'}
        return {'row': row_idx, 'raw': raw, 'value': parse_number(raw, 0.0)}
    except Exception as e:
        return {'error': str(e)}


def trial_code_read(mask_cfg, path, sheet, field_name, limit=5):
    """Пробное чтение кодов (режим все_строки) — показать, что найдётся."""
    try:
        sf = SourceFile(path)
        rows = sf.read_code_rows(mask_cfg)
        out = [{'код': r['код'], 'номер': r.get('номер'),
                field_name: r.get(field_name)} for r in rows[:limit]]
        return {'count': len(rows), 'примеры': out}
    except Exception as e:
        return {'error': str(e)}


def col_letter(idx):
    s = ''
    idx += 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


# ==================== контекст редактирования ====================

def mask_context(profile, mask_name):
    """Что редактируем: маска, её колонки, листы, режим."""
    mask = profile['исходники'].get(mask_name)
    if mask is None:
        return None
    return {
        'имя': mask_name,
        'лист': mask.get('лист'),
        'режим': mask.get('режим'),
        'строка': mask.get('строка'),
        'колонки': {k: (v.get('колонка') if isinstance(v, dict) else v)
                    for k, v in mask.get('колонки', {}).items()},
        'названия': mask.get('названия', []),
        'при_отсутствии': mask.get('при_отсутствии'),
    }
