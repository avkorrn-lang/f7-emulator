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


def _disp(v):
    """Показать значение ячейки как в Excel (52.0 -> 52, NaN -> '')."""
    if v is None:
        return ''
    if isinstance(v, float):
        if v != v:                       # NaN
            return ''
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
    s = str(v).strip()
    return '' if s.lower() == 'nan' else s


def read_sheet_grid(path, sheet, max_rows=200, max_cols=40):
    """Сетка листа исходника «как в Excel»: 1:1, с пустыми строками/колонками.

    rows[i][j] — значение ячейки (строкой, числа без хвоста .0).
    Плюс total_rows/total_cols всего листа и col_chars — ширина каждой
    колонки в символах (для автоширины без обрезки текста/дат).
    """
    import pandas as pd
    try:
        df = pd.read_excel(path, sheet_name=sheet, header=None)
    except Exception as e:
        return {'error': 'лист не читается: %s' % e}
    rows = []
    for i in range(min(len(df), max_rows)):
        row = [_disp(v) for v in df.iloc[i, :max_cols].tolist()]
        row += [''] * (max_cols - len(row))
        rows.append(row)
    col_chars = []
    for j in range(len(rows[0]) if rows else 0):
        w = 3
        for r in rows:
            v = r[j] if j < len(r) else ''
            w = max(w, len(str(v)))
        col_chars.append(min(w, 60))
    return {'rows': rows, 'total_rows': len(df),
            'total_cols': df.shape[1], 'col_chars': col_chars}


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
    """Ключи строки из кликнутой строки: колонки текущие, значения — новые."""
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
            values.append(_disp(v))
    except Exception as e:
        return None, 'лист не читается: %s' % e
    patch = {'строка': {'колонки': list(key_cols), 'значения': values}}
    desc = ('ключи строки: колонки %s = %s'
            % ([col_letter(c) for c in key_cols], values))
    return {'desc': desc, 'target': 'строка.значения', 'patch': patch,
            'values': values}, None


def propose_column(mask_cfg, field_name, col_idx):
    """Новая колонка значения для поля маски."""
    if field_name not in mask_cfg.get('колонки', {}):
        return None, 'у маски нет поля %r' % field_name
    patch = {'колонки': {field_name: {'колонка': int(col_idx)}}}
    desc = 'колонка поля «%s»: %s' % (field_name, col_letter(col_idx))
    return {'desc': desc, 'target': 'колонки.%s.колонка' % field_name,
            'patch': patch}, None


def propose_sheet(mask_cfg, sheet):
    patch = {'лист': sheet}
    return {'desc': 'лист чтения: «%s»' % sheet, 'target': 'лист',
            'patch': patch}, None


def propose_cell(mask_cfg, path, sheet, row_idx, col_idx, field_name=None):
    """ЕДИНСТВЕННАЯ логика выбора: клик по ячейке -> список предложений.

    Юзер кликает в сетке исходника (как в Excel). Мы сами понимаем, что
    можно поправить, и предлагаем кнопками:
      - «читать строку данных отсюда»   (ключи строки = эта строка);
      - «брать значение из этой колонки» (для выбранного поля);
      - «смена листа»                    (клик на другом листе);
      - «добавить название в список»     (режим строки_по_списку).
    В каждое предложение входит проба реальным движком по НОВОЙ маске.
    """
    out = {
        'адрес': '%s%d' % (col_letter(col_idx or 0), (row_idx or 0) + 1),
        'строка': (row_idx or 0) + 1,
        'предложения': [],
    }
    other_sheet = sheet and sheet != mask_cfg.get('лист')

    def _with_sheet(patch, desc):
        """Если клик на другом листе — патч включает и смену листа."""
        if other_sheet:
            patch = dict(patch)
            patch['лист'] = sheet
            desc = '%s (лист «%s»)' % (desc, sheet)
        return patch, desc

    if other_sheet:
        prop, _err = propose_sheet(mask_cfg, sheet)
        out['предложения'].append(_with_trial(mask_cfg, prop, path, sheet,
                                              field_name, kind='лист'))
    # строка данных
    prop, err = propose_row(mask_cfg, path, sheet, row_idx or 0)
    if prop:
        prop['patch'], prop['desc'] = _with_sheet(prop['patch'],
                                                  prop['desc'])
        out['предложения'].append(_with_trial(mask_cfg, prop, path, sheet,
                                              field_name, kind='строка'))
    elif err and mask_cfg.get('строка'):
        out['примечание'] = err
    # колонка значения
    if field_name and field_name in mask_cfg.get('колонки', {}):
        prop, _err = propose_column(mask_cfg, field_name, col_idx or 0)
        prop['patch'], prop['desc'] = _with_sheet(prop['patch'],
                                                  prop['desc'])
        out['предложения'].append(_with_trial(mask_cfg, prop, path, sheet,
                                              field_name, kind='колонка'))
    # название в список
    if mask_cfg.get('режим') == 'строки_по_списку':
        prop, _err = propose_names(mask_cfg, row_idx or 0, path, sheet)
        if prop:
            prop['patch'], prop['desc'] = _with_sheet(prop['patch'],
                                                      prop['desc'])
            out['предложения'].append(_with_trial(mask_cfg, prop, path,
                                                 sheet, field_name,
                                                 kind='названия'))
    return out


def _with_trial(mask_cfg, prop, path, sheet, field_name, kind):
    """Проба реальным движком по маске с применённым патчем."""
    import copy as _copy
    from core.profile import deep_merge as _dm
    trial = None
    try:
        mask_new = _dm(_copy.deepcopy(mask_cfg), prop['patch'])
        if kind == 'колонка' and field_name:
            if mask_new.get('режим') == 'все_строки':
                trial = trial_code_read(mask_new, path, sheet, field_name)
            elif mask_new.get('режим') == 'строки_по_списку':
                rows = SourceFile(path).read_named_rows(mask_new)
                trial = {'value': sum(r[field_name] for r in rows.values())}
            else:
                trial = trial_read(mask_new, path, sheet, field_name)
        elif kind == 'строка':
            sf = SourceFile(path)
            ri = sf.find_row(sheet, mask_new.get('строка'))
            trial = ({'найдена_строка': ri + 1} if ri is not None
                     else {'error': 'по этим ключам строка не найдётся'})
        elif kind == 'лист':
            trial = {'лист': sheet}
    except Exception as e:
        trial = {'error': str(e)}
    prop = dict(prop)
    prop['kind'] = kind
    prop['trial'] = trial
    return prop


def propose_names(mask_cfg, row_idx, path, sheet):
    """Добавить название строки (режим строки_по_списку)."""
    if mask_cfg.get('режим') != 'строки_по_списку':
        return None, 'маска не в режиме строки_по_списку'
    try:
        sf = SourceFile(path)
        df = sf.sheet(sheet)
        name_col = mask_cfg.get('названия_в_колонке', 0)
        v = df.iat[row_idx, name_col] if name_col < df.shape[1] else None
        name = _disp(v)
    except Exception as e:
        return None, 'лист не читается: %s' % e
    if not name:
        return None, 'в колонке названий пусто'
    names = list(mask_cfg.get('названия', []))
    keys = list(mask_cfg.get('ключи_строк', []))
    number, code = sf.value_at(sheet, row_idx, 1), sf.value_at(sheet, row_idx, 2)
    if not number or not code or name in names or any(n == number for n, _ in keys):
        return None, 'нужна новая строка с номером и кодом МКБ'
    names.append(name)
    keys.append([number, code])
    patch = {'названия': names, 'ключи_строк': keys}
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
            return {'error': 'строка по новым ключам не найдена'}
        col_cfg = mask_cfg['колонки'][field_name]
        col = col_cfg.get('колонка') if isinstance(col_cfg, dict) else col_cfg
        raw = sf.value_at(sheet, row_idx, col)
        if raw is None:
            return {'row': row_idx, 'error': 'ячейка пуста'}
        return {'row': row_idx, 'raw': raw,
                'value': sf.read_indicator(mask_cfg, col_cfg, field_name)}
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
