# -*- coding: utf-8 -*-
"""Сбор данных по профилю: файлы -> районы -> показатели.

Выходная схема общая. Годовой профиль задаёт только маски чтения.
Помимо сверки с коллекторами есть независимые контрольные суммы в controls.

Три коллектора:
  collect_table_rows  — построчные отчёты (ДД, Горпол, Область, Визуальная)
  collect_pivot       — сводные (ОЛ, Онкозапущенность)
  collect_zab         — заболеваемость (факт/IV по локализациям из кодов)
"""

import os

import pandas as pd

from .source_reader import SourceFile, SourceError
from .formulas import evaluate_formula, formula_variables, FormulaError


class FormMismatch(Exception):
    """Исходные файлы не соответствуют редакции (маски не сработали)."""


# ==================== общие ====================

def district_of_file(filename, mapping):
    """Имя файла -> район (до расширения, потом словарь соответствия)."""
    raw = os.path.splitext(os.path.basename(filename))[0]
    return mapping.get(raw, raw)


def load_mkb(base_dir, filename):
    """Справочник МКБ: код -> локализация. Первый файл — эталон порядка."""
    path = os.path.join(base_dir, filename)
    df = pd.read_excel(path, sheet_name=0, header=0)
    mkb = {}
    for _, row in df.iterrows():
        code = row['Код_МКБ']
        loc = row['Локализация']
        if pd.notna(code) and pd.notna(loc):
            key = str(code).strip()
            if key in mkb and mkb[key] != str(loc).strip():
                raise FormMismatch(f'Неоднозначная локализация МКБ для {key}')
            mkb[key] = str(loc).strip()
    return mkb


def _compute_indicator(name, indicators, cache, work):
    """Рекурсивное вычисление расчёта с мемоизацией и контролем циклов."""
    if name in cache:
        return cache[name]
    if name in work['_вычисляется']:
        raise FormulaError(f'Циклическая зависимость показателя "{name}"')
    work['_вычисляется'].add(name)
    spec = indicators.get(name)
    if spec is None:
        # переменная — обычное поле строки (уже прочитано по маскам)
        val = work.get(name, 0.0)
    elif 'формула' not in spec:
        val = work.get(spec.get('источник', name), 0.0)
    else:
        needed = formula_variables(spec['формула'])
        try:
            ctx = {k: _compute_indicator(k, indicators, cache, work) for k in needed}
            val = evaluate_formula(spec['формула'], ctx)
        except FormulaError:
            raise
        if 'округление' in spec:
            val = float(round(val, int(spec['округление'])))
    work['_вычисляется'].discard(name)
    cache[name] = val
    return val


def apply_formulas(rows, расчёты):
    """Применить расчёты профиля к каждой строке (мемоизация на строку)."""
    for row in rows:
        work = dict(row)
        work['_вычисляется'] = set()
        cache = {}
        for name, spec in расчёты.items():
            row[name] = _compute_indicator(name, расчёты, cache, work)
        row.pop('_вычисляется', None)
    return rows


def _read_file_fields(sf, profile, fields):
    sources = profile['исходники']
    raw, groups = {}, {}
    for field_name, ref in fields.items():
        if isinstance(ref, str):
            src_name, _, col_name = ref.partition('.')
            src = sources[src_name]
            raw[field_name] = sf.read_indicator(src, src['колонки'][col_name], field_name)
        elif isinstance(ref, dict) and ref.get('агрегат') == 'сумма':
            name = ref['из']
            if name not in groups:
                groups[name] = sf.read_named_rows(sources[name])
            raw[field_name] = sum(r[ref['колонка']] for r in groups[name].values())
        else:
            raise FormMismatch(f'поле "{field_name}": непонятная ссылка {ref!r}')
    return raw


def _list_source_files(folder):
    if not folder or not os.path.isdir(folder):
        return []
    files = sorted(f for f in os.listdir(folder)
                   if f.lower().endswith(('.xlsx', '.xls')) and not f.startswith('~$'))
    stems = [os.path.splitext(f)[0].casefold() for f in files]
    if len(set(stems)) != len(stems):
        raise FormMismatch(f'{folder}: повторное имя МО')
    return files


def _paired(current, yearly):
    missing = current - yearly
    extra = yearly - current
    if missing or extra:
        details = []
        if missing:
            details.append('нет годовых для ' + ', '.join(sorted(missing)))
        if extra:
            details.append('нет текущих для ' + ', '.join(sorted(extra)))
        raise FormMismatch('Не совпадают МО двух периодов: ' + '. '.join(details))


def _input_error(period, profile, fname, error):
    return FormMismatch(f'{period} папка, редакция «{profile["редакция"]}», '
                        f'{fname}: {error}')


def collect_table_rows(profile, report_key, current_folder, yearly_folder=None,
                       log=print, quiet=False, *, yearly_profile=None,
                       source_factory=SourceFile, skip_clinics=frozenset()):
    """Пары файлов связываются по идентификатору МО до вычисления сумм."""
    rep = profile['отчёты'][report_key]
    order = rep['районы']['порядок']
    mapping = rep['районы'].get('соответствие_файлов', {})
    fields = rep.get('поля', {})
    yearly_fields = rep.get('годовые_поля', {})
    dup_policy = rep.get('дубликаты', 'отдельные_строки')
    computed = rep.get('вычисляемые_строки', [])
    targets = {item['имя'] for item in computed}
    zero_rows = rep.get('нулевые_строки', False)
    расчёты = rep.get('расчёты', {})

    def collect(folder, only_fields, edition, period):
        rows, skipped = {}, []
        for fname in _list_source_files(folder):
            district = district_of_file(fname, mapping)
            if district not in order or district in targets:
                skipped.append((fname, f'«{district}» не входит в исходные строки {report_key}'))
                continue
            try:
                sf = source_factory(os.path.join(folder, fname))
                raw = _read_file_fields(sf, edition, only_fields)
            except SourceError as exc:
                raise _input_error(period, edition, fname, exc) from exc
            raw['район'] = district
            rows[os.path.splitext(fname)[0]] = raw
            if not quiet:
                log(f'  {period}, {edition["редакция"]}: {fname} -> {district}')
        return rows, skipped

    # ---- текущие файлы ----
    current, skipped = collect(current_folder, fields, profile, 'текущая')
    if not current:
        raise FormMismatch(f'Нет подходящих текущих МО для отчёта «{report_key}»')
    if yearly_fields:
        annual, _ = collect(yearly_folder, yearly_fields, yearly_profile or profile, 'годовая')
        if report_key == 'горпол' and skip_clinics:
            from .controls import clinic_label
            for stem in sorted(skip_clinics):
                clinic_label(rep, stem, current, annual)
                raw = current.get(stem) or annual[stem]
                for field, value in raw.items():
                    if field != 'район' and value != 0:
                        raise FormMismatch(f'Горпол, {stem}: поле «{field}» не равно нулю')
                current.pop(stem, None)
                annual.pop(stem, None)
            if not current and not annual:
                raise FormMismatch('Горпол: не осталось пар поликлиник')
        _paired(current.keys(), annual.keys())
        for key, row in current.items():
            row.update(annual[key])
    rows = list(current.values())

    # ---- дубликаты районов ----
    if dup_policy == 'суммировать':
        merged = {}
        for r in rows:
            d = r['район']
            if d in merged:
                for k, v in r.items():
                    if k != 'район':
                        merged[d][k] = merged[d].get(k, 0.0) + v
            else:
                merged[d] = dict(r)
        rows = list(merged.values())
    elif dup_policy == 'отдельные_строки_с_источником':
        seen, out = set(), []
        for r in rows:
            d = r['район']
            if d in seen:
                r = dict(r)
                r['район'] = f'{d} (из файла)'   # пометка; имя файла подставит рендер
                r['_дубликат_источника'] = d
                out.append(r)
            else:
                seen.add(d)
                out.append(r)
        rows = out

    # ---- вычисляемые строки (замена данных) ----
    all_field_names = list(fields) + list(yearly_fields)
    for spec in computed:
        target = spec['имя']
        if spec.get('тип') == 'сумма_остальных':
            base = {k: 0.0 for k in all_field_names}
            for r in rows:
                if r['район'] == target:
                    continue
                for k in all_field_names:
                    base[k] += r.get(k, 0.0)
        elif spec.get('тип') == 'сумма_районов':
            src_names = spec.get('из', [])
            base = {k: 0.0 for k in all_field_names}
            for r in rows:
                if r['район'] in src_names:
                    for k in all_field_names:
                        base[k] += r.get(k, 0.0)
        else:
            raise FormMismatch(f'вычисляемая строка "{target}": неизвестный тип {spec.get("тип")!r}')
        rows = [r for r in rows if r['район'] != target] + \
               [dict(base, район=target)]

    # ---- нулевые строки для отсутствующих районов ----
    if zero_rows:
        present = {r['район'] for r in rows}
        for d in order:
            if d not in present:
                rows.append(dict({'район': d},
                                **{k: 0.0 for k in all_field_names}))

    # ---- расчёты ----
    apply_formulas(rows, расчёты)

    # ---- сортировка по порядку районов ----
    order_index = {d: i for i, d in enumerate(order)}
    def sort_key(r):
        base = r.get('_дубликат_источника', r['район'])
        if r.get('_дубликат_источника'):
            return len(order) + 1      # дубликаты — в конец (как в старой программе)
        return order_index.get(base, len(order))
    rows.sort(key=sort_key)
    return rows, skipped


# ==================== сводные (ОЛ, Онкозапущенность) ====================

def collect_pivot(profile, report_key, current_folder, yearly_folder, mkb,
                  log=print, quiet=False, *, yearly_profile=None,
                  source_factory=SourceFile):
    """Собрать матрицу район x локализация.

    Возвращает dict:
      {"районы": [...], "локализации": [...],
       "значения": {район: {локализация: [м1, м2, процент]}},
       "итог": {район: [м1, м2]} or None}    # спец-колонка «ЗНО всего» (Онко)
    """
    rep = profile['отчёты'][report_key]
    order = rep['районы']['порядок']
    mapping = rep['районы'].get('соответствие_файлов', {})
    locations = rep['локализации']
    read_cfg = rep['чтение']          # маска кодов + меры + папки
    # какая мера из какой папки: {'м1': {'папка': 'годовая', 'колонка': 'выявлено'}, ...}
    measure_defs = read_cfg['меры']
    by_folder = {'текущая': current_folder, 'годовая': yearly_folder}

    # acc[район][локализация][имя_меры] = сумма
    acc = {}
    zno_special = {}
    used = {'текущая': set(), 'годовая': set()}
    for period, folder in by_folder.items():
        measures = {k: m for k, m in measure_defs.items() if m['папка'] == period}
        if not measures:
            continue
        edition = (yearly_profile or profile) if period == 'годовая' else profile
        src = edition['исходники'][read_cfg['маска_кодов']]
        # Читаем только нужную меру периода (E годовой и G текущей для ОЛ).
        needed = {'код', 'номер'} | {m['колонка'] for m in measures.values()}
        src = dict(src, колонки={k: v for k, v in src['колонки'].items() if k in needed})
        for fname in _list_source_files(folder):
            district = district_of_file(fname, mapping)
            if district not in order:
                continue
            used[period].add(os.path.splitext(fname)[0])
            sf = source_factory(os.path.join(folder, fname))
            spec = rep.get('спец_колонка')
            try:
                if spec and spec.get('папка', 'текущая') == period:
                    mask = edition['исходники'][spec['маска']]
                    zno_special[district] = {
                        k: sf.read_indicator(mask, v, k) for k, v in mask['колонки'].items()}
                code_rows = sf.read_code_rows(src)
            except SourceError as exc:
                raise _input_error(period, edition, fname, exc) from exc

            for row in code_rows:
                if row['номер'] == read_cfg.get('исключить_номер_строки'):
                    continue
                loc = mkb.get(row['код'])
                if loc not in locations:
                    raise FormMismatch(f'{fname}: нет локализации МКБ для {row["код"]}')
                cell = acc.setdefault(district, {}).setdefault(loc, {})
                for key, m in measures.items():
                    cell[key] = cell.get(key, 0.0) + row[m['колонка']]
            if not quiet:
                log(f'  {period}, {edition["редакция"]}: {fname} -> {district}')

    if any(m['папка'] == 'годовая' for m in measure_defs.values()):
        _paired(used['текущая'], used['годовая'])

    # ---- формирование матрицы ----
    if not acc and not zno_special:
        raise FormMismatch('Не удалось собрать данные ни из одного файла — '
                           'форма не соответствует редакции?')

    # локализации: порядок из профиля; для Онко — только присутствующие в данных
    existing = set()
    for d in acc.values():
        existing.update(d.keys())
    if rep.get('только_присутствующие_локализации'):
        locs = [l for l in locations if l in existing]
    else:
        locs = list(locations)

    special_first = rep.get('спец_колонка') is not None
    values = {}
    for d in order:
        row_vals = {}
        dacc = acc.get(d, {})
        if special_first:
            sp = zno_special.get(d, {})
            row_vals[rep['спец_колонка']['имя']] = [
                sp.get(rep['спец_колонка']['м1'], 0.0),
                sp.get(rep['спец_колонка']['м2'], 0.0)]
        for l in locs:
            if special_first and l == rep['спец_колонка']['имя']:
                continue
            m1 = dacc.get(l, {}).get('м1', 0.0)
            m2 = dacc.get(l, {}).get('м2', 0.0)
            row_vals[l] = [m1, m2]
        values[d] = row_vals

    # порядок колонок: спец-колонка первой (Онко)
    if special_first:
        locs_final = [rep['спец_колонка']['имя']] + locs
    else:
        locs_final = locs

    # проценты (для листа «Данные»)
    for d in values:
        for l, pair in values[d].items():
            pct = round(pair[1] / pair[0] * 100, 1) if pair[0] != 0 else 0
            pair.append(pct)

    return {'районы': list(order), 'локализации': locs_final, 'значения': values}


def collect_zab(profile, report_key, current_folder, log=print, quiet=False, *,
                source_factory=SourceFile):
    """Собрать факт/IV по МО и локализациям (Заболеваемость).

    Возвращает (form_data, skipped):
      form_data: {template_name: {локализация: {'факт': x, 'IV': y}}}
    Повторная привязка к одной строке МО считается ошибкой.
    """
    rep = profile['отчёты'][report_key]
    file_map = rep['соответствие_файлов']
    loc_specs = rep['локализации']
    total_src = profile['исходники'][rep['маска_итога']]
    code_src = profile['исходники'][rep['маска_кодов']]

    form_data, skipped = {}, []
    for fname in _list_source_files(current_folder):
        raw = os.path.splitext(fname)[0]
        template = file_map.get(raw)
        if not template:
            skipped.append((fname, 'нет соответствия в шаблоне (пропущен)'))
            continue
        if template == rep.get('строка_области_имя', 'ОБЛАСТЬ'):
            skipped.append((fname, 'файл области пропущен — строка области '
                                    'будет вычислена как сумма МО'))
            continue
        sf = source_factory(os.path.join(current_folder, fname))
        try:
            data = {}
            # ЗНО всего — по строке итогов
            vals = {}
            for col_name, col_cfg in total_src['колонки'].items():
                vals[col_name] = sf.read_indicator(total_src, {'колонка': col_cfg}, col_name)
            first_loc = rep['порядок_локализаций'][0]
            data[first_loc] = {'факт': vals['факт'], 'IV': vals['IV']}
            # остальные локализации — суммы по кодам
            code_rows = sf.read_code_rows(code_src)
            colmap = rep.get('колонки_данных', {})
            fkey = colmap.get('факт', 'факт')
            ikey = colmap.get('IV', 'IV')
            for loc_name, spec in loc_specs.items():
                if spec.get('коды') is None:
                    continue
                fact = iv = 0.0
                for row in code_rows:
                    if row['код'] in spec['коды']:
                        fact += row[fkey]
                        iv += row[ikey]
                data[loc_name] = {'факт': fact, 'IV': iv}
        except SourceError as exc:
            raise _input_error('текущая', profile, fname, exc) from exc
        if template in form_data:
            raise FormMismatch(f'{fname}: дубликат МО «{template}»')
        form_data[template] = data
        if not quiet:
            log(f'  {fname} -> {template}')
    if not form_data:
        raise FormMismatch('Нет данных для заполнения (ни один файл не подошёл).')
    return form_data, skipped


# ==================== инварианты ====================

def check_sanity_rules(profile, rows, log=print):
    """Инварианты данных из профиля. Ловят несоответствие формы редакции
    ДО генерации (например, сдвинутую графу)."""
    issues = []
    for check in profile.get('проверки', []):
        if check.get('тип') == 'правило':
            for row in rows:
                ctx = {k: v for k, v in row.items()
                       if k not in ('район', '_дубликат_источника')}
                try:
                    ok = evaluate_formula(check['правило'], ctx) != 0
                except FormulaError as e:
                    issues.append(f'Проверка "{check.get("правило")}": {e}')
                    break
                if not ok:
                    msg = check.get('сообщение', 'нарушено правило ' + check['правило'])
                    issues.append(f'{row["район"]}: {msg}')
        elif check.get('тип') == 'сумма_районов_равна_области':
            area_name = check.get('район_области')
            allow = float(check.get('допуск', 0.001))
            area_rows = [r for r in rows if r['район'] == area_name]
            district_rows = [r for r in rows if r['район'] != area_name]
            if not area_rows:
                issues.append(f'Нет строки области "{area_name}" в исходниках')
                continue
            if not district_rows:
                issues.append('Нет ни одного районного файла для сверки с областью')
                continue
            area = area_rows[0]
            for ind in check.get('показатели', []):
                total = sum(r[ind] for r in district_rows if ind in r)
                if abs(total - area[ind]) > allow:
                    issues.append(
                        f'Сумма по районам ({total:g}) не совпадает со строкой области '
                        f'({area[ind]:g}) по показателю "{ind}" — форма может не '
                        f'соответствовать редакции "{profile.get("редакция")}"')
    for iss in issues:
        log('  [ОШИБКА] ' + iss)
    return issues
