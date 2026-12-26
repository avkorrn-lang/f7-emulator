# -*- coding: utf-8 -*-
"""Происхождение каждой ячейки отчёта: дерево-«рецепт» для графа.

Функция cell_lineage(profile, report_key, run, params) возвращает дерево
узлов: отчёт-ячейка -> расчёт/поле -> источник (маска) -> файл -> лист ->
строка (ключи) -> ячейка (значение). Значения и найденные строки —
РЕАЛЬНЫЕ, из трассы движка (run['trace']).
"""

import os

from core.formulas import formula_variables
from core.reporter_zab import load_plans

from . import state


# ==================== общие узлы ====================

def _node(kind, label, value=None, details=None, status=None, children=None,
          edit=None):
    return {
        'kind': kind,
        'label': label,
        'value': value,
        'details': details or {},
        'status': status,
        'children': children or [],
        'edit': edit,
    }


def _district_of_file(filename, rep):
    """Канонический файл -> район (та же логика, что в core.builder)."""
    stem = os.path.splitext(os.path.basename(filename))[0]
    mapping = rep['районы'].get('соответствие_файлов', {})
    return mapping.get(stem, stem)


def _fmt(v):
    if v is None:
        return '—'
    if isinstance(v, float):
        return ('%g' % v)
    return str(v)


def _indicator_traces(run, rep, district, field_hint=None, mask=None):
    """Записи read_indicator по району (и опц. полю/маске)."""
    out = []
    for e in run['trace'].indicators:
        if district is not None and \
                _district_of_file(e['file'], rep) != district:
            continue
        if field_hint and e['field_hint'] != field_hint:
            continue
        if mask and e.get('mask') != mask:
            continue
        out.append(e)
    return out


def _code_traces(run, rep, district):
    out = []
    for e in run['trace'].code_rows:
        if district is None or _district_of_file(e['file'], rep) == district:
            out.append(e)
    return out


def _file_node(e, rep, tl):
    where = 'годовая папка' if e['period'] == 'yearly' else 'текущая папка'
    return _node('файл', e['raw_name'], details={
        'каноническое имя': e['name'], 'папка': where, 'редакция': e['edition']})


def _mask_node(profile, mask_name):
    mask = profile['исходники'][mask_name]
    loc = mask.get('строка')
    if loc:
        if loc.get('тип') == 'по_полям':
            how = 'строка по полям %s = %s' % (loc.get('колонки'),
                                               loc.get('значения'))
        elif loc.get('тип') == 'якорь_строк':
            how = 'якорь %s, смещение %s' % (loc.get('значения'),
                                             loc.get('смещение_данных', 1))
        else:
            how = str(loc.get('тип'))
    else:
        how = 'режим %s' % mask.get('режим', '?')
    edit = {'source': mask_name}
    cols = mask.get('колонки') or {}
    if len(cols) == 1:
        edit['field'] = next(iter(cols))
    return _node('источник', mask_name, details={'чтение': how},
                 edit=edit)


def _sheet_node(sheet):
    return _node('лист', 'лист «%s»' % sheet)


# ==================== поля таблиц ====================

def _field_tree(profile, rep, run, field, district):
    """Происхождение поля таблицы (текущая или годовая папка)."""
    поля = rep.get('поля', {})
    годовые = rep.get('годовые_поля', {})
    ref = поля.get(field) if field in поля else годовые.get(field)
    if ref is None:
        return _node('поле', field, value=0.0,
                     details={'причина': 'нет ссылки в профиле → 0'})
    if isinstance(ref, dict) and ref.get('агрегат') == 'сумма':
        return _agg_tree(run, rep, ref, district)
    src_name, _, col_name = str(ref).partition('.')
    annual = field in годовые
    sources = run['annual_sources'] if annual else profile['исходники']
    mask = sources.get(src_name)
    if mask is None:
        return _node('поле', field, value=0.0,
                     details={'причина': 'нет источника %r → 0' % src_name})
    col_cfg = mask['колонки'].get(col_name)
    col_idx = col_cfg.get('колонка') if isinstance(col_cfg, dict) else col_cfg

    period = 'yearly' if annual else 'current'
    entries = [e for e in _indicator_traces(run, rep, district, field_hint=field)
               if e['period'] == period]
    tl = run['trace']
    children = []
    for e in entries:
        raw = e['raw_name']
        f = _file_node(e, rep, tl)
        f['children'] = [_mask_col_branch(e, mask, col_name, col_idx,
                                          src_name, raw_name=raw)]
        children.append(f)
    if not entries:
        # файла нет / строка не найдена с политикой «ноль»
        pol = mask.get('при_отсутствии', 'пропустить_файл')
        return _node('поле', field, value=0.0, details={
            'причина': 'нет прочитанных данных для района',
            'при_отсутствии': pol,
        }, status='warn')
    return _node('поле', field, value=entries[0]['value'], children=children)


def _mask_col_branch(e, mask, col_name, col_idx, mask_name, raw_name=None):
    """Ветка: маска -> лист -> строка -> колонка -> значение.

    edit.cell — машиночитаемое место, откуда сейчас берутся данные
    (файл/лист/строка/колонка): фронт открывает исходник и подсвечивает его.
    """
    sheet = mask.get('лист')
    m_node = _node('источник', mask_name,
                  details={'чтение': _mask_how(mask)},
                  edit=_edit_info(mask_name, col_name, sheet,
                                  e.get('row_idx'), col_idx, raw_name, origin=e))
    s_node = _sheet_node(sheet)
    loc = mask.get('строка')
    if loc and loc.get('тип') == 'по_полям':
        cols = loc.get('колонки', [])
        vals = loc.get('значения', [])
        keys = ', '.join('%s=%r' % (c, v) for c, v in zip(cols, vals))
        if e['row_idx'] is None:
            r_node = _node('строка', 'строка НЕ найдена',
                           details={'ключи': keys, 'политика':
                                    mask.get('при_отсутствии', 'ноль')},
                           status='err')
            r_node['children'] = [_node('значение', 'тихий ноль', value=0.0,
                                        status='err')]
        else:
            r_node = _node('строка', 'строка %d (по полям)'
                           % (e['row_idx'] + 1),
                           details={'ключи': keys})
            c_node = _node('колонка', 'колонка %d%s'
                           % (col_idx + 1, ' «%s»' % col_name if col_name
                              else ''), value=e['raw'],
                           details={'сырое значение': e['raw']})
            if e['ok'] and e['value'] is not None:
                c_node['children'] = [_node(
                    'значение', 'значение', value=e['value'])]
            else:
                c_node['status'] = 'err'
            r_node['children'] = [c_node]
    elif loc and loc.get('тип') == 'якорь_строк':
        r_node = _node('строка', 'строка %d (якорь + смещение)'
                       % (e['row_idx'] + 1) if e['row_idx'] is not None
                       else 'строка НЕ найдена',
                       details={'якорь': loc.get('значения'),
                                'смещение': loc.get('смещение_данных', 1)})
        c_node = _node('колонка', 'колонка %d' % (col_idx + 1),
                       value=e['raw'])
        r_node['children'] = [c_node]
    else:
        r_node = _node('строка', 'все строки листа')
    s_node['children'] = [r_node]
    m_node['children'] = [s_node]
    return m_node


def _edit_info(mask_name, col_name, sheet, row_idx, col_idx, raw_name=None,
                cells=None, origin=None):
    """edit-информация узла: источник + точное место в исходнике.

    cell — контекст (лист/файл; для одиночной ячейки ещё row/col);
    cells — список таких ячеек (для сумм по кодам);
    file — сырое имя файла (как видит пользователь в папке МО).
    """
    e = {'source': mask_name}
    if col_name:
        e['field'] = col_name
    cell = {'sheet': sheet}
    if origin:
        e.update(period=origin['period'], edition=origin['edition'])
        cell['period'] = origin['period']
    if raw_name:
        cell['file'] = raw_name
    if row_idx is not None and col_idx is not None:
        cell['row'] = row_idx
        cell['col'] = col_idx
    e['cell'] = cell
    if cells:
        e['cells'] = cells
    return e


def _mask_how(mask):
    loc = mask.get('строка')
    if loc:
        if loc.get('тип') == 'по_полям':
            return 'строка по полям %s = %s' % (loc.get('колонки'),
                                               loc.get('значения'))
        if loc.get('тип') == 'якорь_строк':
            return 'якорь %s, смещение %s' % (loc.get('значения'),
                                             loc.get('смещение_данных', 1))
        return str(loc.get('тип'))
    if mask.get('режим'):
        return 'режим %s' % mask['режим']
    return '?'


def _mask_node_simple(mask_name, extra=None, edit=None):
    n = _node('источник', mask_name,
              details={'чтение': _mask_how(_cur_profile_mask(mask_name))},
              edit=edit or {'source': mask_name})
    return n


def _cur_profile_mask(name):
    return _CUR_PROFILE.get('исходники', {}).get(name, {})


_CUR_PROFILE = {}


def _agg_tree(run, rep, ref, district):
    """Агрегат «сумма» по списку строк (визуальные локализации)."""
    src_name = ref['из']
    col_idx = ref['колонка']
    entries = [e for e in run['trace'].named_rows
               if _district_of_file(e['file'], rep) == district]
    total = 0.0
    files = []
    for e in entries:
        names = [n for n in e['named']]
        s = sum(e['named'].get(n, {}).get(col_idx, 0.0) for n in names)
        total += s
        f = _file_node(e, rep, run['trace'])
        col = e['columns'][col_idx]['колонка']
        cells = [{'row': e['indices'][n], 'col': col} for n in names]
        f['children'] = [_node('источник', src_name, value=s,
            details={'строк по списку': len(names)},
            edit=_edit_info(src_name, col_idx, e['sheet'], None, None,
                            e['raw_name'], cells=cells, origin=e))]
        files.append(f)
    return _node('поле', 'сумма по списку строк', value=total,
                 details={'источник': src_name, 'колонка': col_idx},
                 children=files)


# ==================== расчёты ====================

def _formula_tree(profile, rep, run, name, district, seen=None):
    """Дерево расчёта: формула + переменные (каждая со своим происхождением)."""
    seen = seen or set()
    расчёты = rep.get('расчёты', {})
    spec = расчёты.get(name)
    if spec is None:
        return _field_tree(profile, rep, run, name, district)
    node = _node('расчёт', name)
    node['details']['формула'] = spec.get('формула')
    if 'округление' in spec:
        node['details']['округление'] = spec['округление']
    children = []
    for var in sorted(formula_variables(spec['формула'])):
        if var in seen:
            children.append(_node('поле', var, details={
                'цикл': 'уже раскрыт выше'}))
            continue
        seen2 = seen | {name}
        if var in расчёты:
            children.append(_formula_tree(profile, rep, run, var, district,
                                          seen2))
        else:
            children.append(_field_tree(profile, rep, run, var, district))
    node['children'] = children
    return node


# ==================== таблица ====================

def lineage_table(profile, report_key, run, row_i, col_i):
    rep = profile['отчёты'][report_key]
    rows = run.get('rows', [])
    if row_i < 0 or row_i >= len(rows):
        return None
    row = rows[row_i]
    district = row.get('район')
    col = rep['колонки'][col_i]
    global _CUR_PROFILE
    _CUR_PROFILE = profile
    cell_node = _node('ячейка', '%s / %s' % (district, col.get('имя')),
                      value=row.get(col.get('поле') or col.get('расчёт')))

    поле = col.get('поле') or col.get('расчёт')
    # откуда строка
    src_row = _row_origin_node(profile, rep, run, row, поле)
    cell_node['children'] = [src_row]
    return cell_node


def _row_origin_node(profile, rep, run, row, поле):
    district = row.get('район')
    # вычисляемая строка?
    for spec in rep.get('вычисляемые_строки', []):
        if spec['имя'] == district:
            kind = spec.get('тип')
            contrib = []
            if kind == 'сумма_остальных':
                others = [r for r in run['rows']
                          if r.get('район') != district]
            else:
                others = [r for r in run['rows']
                          if r.get('район') in spec.get('из', [])]
            for r in others:
                contrib.append(_node('район', r.get('район'), value=r.get(поле),
                                     children=[_row_origin_node(profile, rep, run, r, поле)]))
            return _node('вычислено', 'строка «%s»' % district,
                         value=row.get(поле),
                         details={'тип': kind,
                                  'из': spec.get('из', 'все остальные')},
                         children=contrib)
    # нулевая строка (файла нет)?
    entries = _indicator_traces(run, rep, district) or \
        _code_traces(run, rep, district)
    if not entries and rep.get('нулевые_строки'):
        return _node('нуль', 'файл района не найден', value=row.get(поле, 0),
                     details={'нулевые_строки': 'true — строка из нулей'},
                     status='warn')
    # обычная строка: происхождение поля
    if поле == 'район':
        fl = _node('файл', district,
                   details={'причина': 'имя из порядка районов'})
        return _node('строка', 'строка района', children=[fl])
    if поле in rep.get('расчёты', {}):
        t = _formula_tree(profile, rep, run, поле, district)
        return t
    return _field_tree(profile, rep, run, поле, district)


# ==================== свод ====================

def lineage_pivot(profile, report_key, run, district, loc, measure):
    rep = profile['отчёты'][report_key]
    data = run.get('data') or {}
    values = data.get('значения', {}).get(district, {}).get(loc)
    if values is None:
        return None
    cell_node = _node('ячейка', '%s / %s / %s' % (district, loc, measure),
                      value=values[{'м1': 0, 'м2': 1, '%': 2}[measure]]
                      if values else None)
    if measure == '%':
        f = _node('формула', 'м2 / м1 * 100',
                  details={'вычисление': 'в Excel-формуле листа «Отчёт»'})
        f['children'] = [lineage_pivot(profile, report_key, run, district, loc, m)
                         for m in ('м1', 'м2')]
        cell_node['children'] = [f]
        return cell_node

    чтение = rep['чтение']
    спец = rep.get('спец_колонка')
    if спец and loc == спец['имя']:
        # итоговая строка по маске итога (Онко «ЗНО всего»)
        mask_name = спец['маска']
        col_name = спец[measure]
        mask = profile['исходники'][mask_name]
        col_cfg = mask['колонки'][col_name]
        entries = _indicator_traces(run, rep, district,
                                    field_hint=col_name)
        tl = run['trace']
        children = []
        for e in entries:
            raw = e['raw_name']
            f = _file_node(e, rep, tl)
            f['children'] = [_mask_col_branch(e, mask, col_name,
                                              col_cfg.get('колонка'),
                                              mask_name, raw_name=raw)]
            children.append(f)
        cell_node['children'] = [_node(
            'спец', 'итоговая строка «%s»' % спец['имя'],
            children=children)]
        return cell_node

    # обычная локализация: сумма строк кодов
    mask_name = чтение['маска_кодов']
    m_def = чтение['меры'][measure]
    col_name = m_def['колонка']
    annual = m_def['папка'] == 'годовая'
    period = 'yearly' if annual else 'current'
    sources = run['annual_sources'] if annual else profile['исходники']
    mask = sources[mask_name]
    col_cfg = mask['колонки'].get(col_name)
    col_idx = col_cfg.get('колонка') if isinstance(col_cfg, dict) else col_cfg
    mkb = run.get('mkb', {})
    ex_num = чтение.get('исключить_номер_строки')

    entries = [e for e in _code_traces(run, rep, district) if e['period'] == period]
    files = []
    total = 0.0
    used_codes = sorted({c for c in mkb if mkb[c] == loc})
    tl = run['trace']
    for e in entries:
        # фильтрация как в collect_pivot (для показа); пары строка+№ в листе
        pairs = list(zip(e['rows'], e.get('row_idxs') or []))
        if ex_num:
            pairs = [p for p in pairs if p[0].get('номер') != ex_num]
        contrib = []
        cells = []
        s = 0.0
        for r, ri in pairs:
            if mkb.get(r['код']) != loc:
                continue
            v = r.get(col_name, 0.0)
            s += v
            contrib.append(_node('код', '%s (стр. %s)' % (r['код'],
                                                         r.get('номер')),
                                 value=v))
            if ri is not None:
                cells.append({'row': ri, 'col': col_idx})
        total += s
        if contrib:
            raw = e['raw_name']
            fnode = _file_node(e, rep, tl)
            sheet = _sheet_node(mask.get('лист'))
            sheet['children'] = contrib
            m_node = _mask_node_simple(mask_name,
                edit=_edit_info(mask_name, col_name, mask.get('лист'),
                                 None, None, raw_name=raw, cells=cells, origin=e))
            m_node['details'] = {'режим': mask.get('режим'),
                                 'колонка меры': '%s → колонка %d'
                                 % (col_name, col_idx)}
            m_node['children'] = [sheet]
            fnode['children'] = [m_node]
            files.append(fnode)
    mk = _node('справочник', 'СправочникМКБ: коды → «%s»' % loc,
               details={'коды локализации': ', '.join(used_codes)[:300]})
    if not files:
        # данных нет (нулевая сумма) — но маска всё равно редактируема
        m_node = _mask_node_simple(mask_name,
            edit=_edit_info(mask_name, col_name, mask.get('лист'),
                             None, None))
        m_node['details'] = {'режим': mask.get('режим'),
                             'колонка меры': '%s → колонка %d'
                             % (col_name, col_idx),
                             'данные': 'ничего не прочитано — значение 0'}
        files.append(m_node)
    src = _node('сумма', 'сумма строк кодов', value=total,
                children=[mk] + files)
    cell_node['children'] = [src]
    return cell_node


# ==================== заболеваемость (шаблон) ====================

def lineage_zab(profile, report_key, run, row_i, loc, sub, month, year):
    rep = profile['отчёты'][report_key]
    grid = state.grid_zab(profile, report_key, run, month, year)
    if not grid or row_i < 0 or row_i >= len(grid['rows']):
        return None
    g = grid['rows'][row_i]
    cell_node = _node('ячейка', '%s / %s / %s' % (g['имя'], loc, sub))
    cell = next((c for c in g['клетки']
                 if c['loc'] == loc and c['sub'] == sub), None)
    if cell is not None:
        cell_node['value'] = cell['v']

    # --- типы строк ---
    if g['тип'] == 'группа':
        cell_node['children'] = [_node(
            'профиль', 'заголовок группы из профиля',
            details={'имя': g['имя']})]
        return cell_node
    if g['тип'] == 'статическая':
        st = rep.get('статические_строки', {}).get(g['имя'], {})
        det = st.get(loc, {})
        cell_node['children'] = [_node(
            'константа', 'статическая строка профиля',
            details={'факт': det.get('факт'), 'IV': det.get('IV')})]
        return cell_node
    if g['тип'] == 'область':
        # Excel SUM по строкам МО
        mo = [r for r in grid['rows'] if r['тип'] == 'мо']
        contrib = []
        for r in mo:
            c = next((c for c in r['клетки']
                      if c['loc'] == loc and c['sub'] == sub), None)
            if c:
                contrib.append(_node('МО', r['имя'], value=c['v']))
        cell_node['children'] = [_node(
            'формула', 'Excel SUM по строкам МО', children=contrib)]
        return cell_node

    # --- строки МО ---
    file_map = rep['соответствие_файлов']
    template = file_map.get(g.get('файл'), g['имя'])
    if sub in ('план_год', 'план_мес'):
        # планы из Шаблон.xlsx
        tpl_path = os.path.join(state.BASE_DIR,
                                 rep['план'].get('файл', 'Шаблон.xlsx'))
        pcfg = rep['план']
        try:
            from openpyxl import load_workbook as _lw
            wb = _lw(tpl_path, data_only=True)
            if sub == 'план_мес':
                ws = wb[pcfg['лист_месяцы']]
                plan_map = pcfg.get('соответствие_МО', {})
                pm = plan_map.get(template) or plan_map.get(g['имя'])
                row_n = None
                for r in range(pcfg.get('строки_с', 3), ws.max_row + 1):
                    v = ws.cell(row=r, column=pcfg.get('колонка_названия', 1)).value
                    if v and str(v).strip() == pm:
                        row_n = r
                        break
                col = pcfg.get('месяцы_с', 3) + month - 1
                val = ws.cell(row=row_n or 1, column=col).value if row_n else None
                det = {'файл': 'Шаблон.xlsx', 'лист': pcfg['лист_месяцы'],
                       'строка': row_n, 'колонка': col,
                       'плановая МО': pm}
                node = _node('шаблон', 'план на %d мес. (Шаблон.xlsx)'
                             % month, value=val, details=det)
            else:
                ws = wb[pcfg['лист_годы']]
                layout = state._zab_layout(profile, report_key)
                loc_col = next(c for l, c, _n in layout if l == loc)
                row_n = None
                for r in range(pcfg.get('строки_годы_с', 9),
                               pcfg.get('строки_годы_по', 43) + 1):
                    v = ws.cell(row=r, column=1).value
                    if v and str(v).strip() == g['имя']:
                        row_n = r
                        break
                val = ws.cell(row=row_n or 1, column=loc_col).value if row_n else None
                node = _node('шаблон', 'план на год (Шаблон.xlsx)',
                             value=val, details={
                                 'файл': 'Шаблон.xlsx',
                                 'лист': pcfg['лист_годы'],
                                 'строка': row_n, 'колонка': loc_col})
            wb.close()
        except Exception as e:
            node = _node('шаблон', 'Шаблон.xlsx', status='err',
                         details={'ошибка': str(e)})
        node['details']['помощь'] = 'план меняется в самом Шаблон.xlsx'
        cell_node['children'] = [node]
        return cell_node

    if sub in ('проц', 'зап'):
        cell_node['children'] = [_node(
            'формула', 'Excel-формула листа отчёта',
            details={'проц': 'факт*100/план', 'зап': 'IV*100/факт'})]
        return cell_node

    # факт / IV
    if sub not in ('факт', 'IV'):
        return cell_node
    first_loc = rep['порядок_локализаций'][0]
    if loc == first_loc:
        # строка итогов (маска_итога): имена колонок — собственные
        # имена маски («факт»/«IV»), как в core.builder.collect_zab
        mask_name = rep['маска_итога']
        mask = profile['исходники'][mask_name]
        col_name = sub
        col_cfg = mask['колонки'].get(col_name)
        entries = _indicator_traces(run, rep, None, field_hint=col_name)
        # файл этой МО
        my_file_stem = g.get('файл')
        entries = [e for e in entries
                   if _zab_file_of(e['file']) == my_file_stem]
        tl = run['trace']
        children = []
        for e in entries:
            raw = e['raw_name']
            f = _file_node(e, rep, tl)
            f['children'] = [_mask_col_branch(e, mask, col_name,
                                              col_cfg.get('колонка')
                                              if isinstance(col_cfg, dict)
                                              else col_cfg, mask_name,
                                              raw_name=raw)]
            children.append(f)
        cell_node['children'] = [_node('итог', 'строка итогов листа',
                                       children=children)]
        return cell_node

    # суммы по кодам
    mask_name = rep['маска_кодов']
    mask = profile['исходники'][mask_name]
    col_name = rep.get('колонки_данных', {}).get(sub, sub)
    col_cfg = mask['колонки'].get(col_name)
    col_idx = col_cfg.get('колонка') if isinstance(col_cfg, dict) else col_cfg
    codes = rep['локализации'].get(loc, {}).get('коды') or []
    entries = [e for e in _code_traces(run, rep, None)
               if _zab_file_of(e['file']) == g.get('файл')]
    tl = run['trace']
    children = []
    total = 0.0
    for e in entries:
        contrib = []
        cells = []
        s = 0.0
        for r, ri in zip(e['rows'], e.get('row_idxs') or []):
            if r['код'] in codes:
                v = r.get(col_name, 0.0)
                s += v
                contrib.append(_node('код', '%s (стр. %s)'
                                    % (r['код'], r.get('номер')), value=v))
                if ri is not None:
                    cells.append({'row': ri, 'col': col_idx})
        total += s
        if contrib:
            raw = e['raw_name']
            fnode = _file_node(e, rep, tl)
            sheet = _sheet_node(mask.get('лист'))
            sheet['children'] = contrib
            m = _mask_node_simple(mask_name,
                edit=_edit_info(mask_name, col_name, mask.get('лист'),
                                 None, None, raw_name=raw, cells=cells, origin=e))
            m['details'] = {'коды локализации': ', '.join(codes)[:200]}
            m['children'] = [sheet]
            fnode['children'] = [m]
            children.append(fnode)
    cell_node['children'] = [_node('сумма', 'сумма строк кодов',
                                   value=total, children=children)]
    if not children:
        # данных нет (нуль) — маска всё равно доступна для правки
        m = _mask_node_simple(mask_name,
            edit=_edit_info(mask_name, col_name, mask.get('лист'),
                             None, None))
        m['details'] = {'коды локализации': ', '.join(codes)[:200],
                         'данные': 'ничего не прочитано — значение 0'}
        children.append(m)
    return cell_node


def _zab_file_of(path):
    """Канонический файл -> 'файл' из строк заболеваемости (без .xlsx)."""
    stem = os.path.splitext(os.path.basename(path))[0]
    return stem


# ==================== точка входа ====================

def collect_highlights(tree):
    """Собрать с дерева все edit-записи (привязки к исходникам).

    В записи может быть точное место (cell/cells) — фронт по нему открывает
    исходник нужного МО и подсвечивает ячейки. Без места — просто открывает
    лист маски.
    """
    out = []

    def walk(n):
        if n.get('edit') and n['edit'].get('source'):
            out.append(n['edit'])
        for c in (n.get('children') or []):
            walk(c)

    walk(tree)
    return out


def cell_lineage(profile, report_key, run, params, month, year):
    """params: для таблицы {row, col}; для свода {район, локализация, мера};
    для шаблона {row, loc, sub}."""
    rtype = run.get('type')
    if rtype == 'таблица':
        return lineage_table(profile, report_key, run,
                             int(params.get('row', 0)), int(params.get('col', 0)))
    if rtype == 'свод':
        return lineage_pivot(profile, report_key, run,
                              params.get('район'),
                              params.get('локализация') or params.get('loc'),
                              params.get('мера'))
    if rtype == 'шаблон':
        return lineage_zab(profile, report_key, run,
                           int(params.get('row', 0)),
                           params.get('локализация') or params.get('loc'),
                           params.get('sub'), month, year)
    return None
