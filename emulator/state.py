# -*- coding: utf-8 -*-
"""Состояние эмулятора: настройки, конвертация исходников, прогон отчётов.

Прогон полностью повторяет основной конвейер программы:
  сырая папка -> converter.convert_folder -> канонические .xlsx ->
  ШТАТНЫЕ коллекторы core.builder (+ трассировка) -> рендер отчёта.

Результаты последнего прогона каждого отчёта (данные + трасса) лежат
в last_runs и используются для происхождения ячеек.
"""

import json
import os
import shutil
import sys
import tempfile
import threading

import converter
from core.paths import app_dir
from core.profile import load_profile, list_editions
from core.builder import (collect_table_rows, collect_pivot, collect_zab,
                          load_mkb, FormMismatch)
from core.reporter_table import build_table_report
from core.reporter_pivot import build_pivot_report
from core.reporter_zab import build_zab_report, load_plans
from core.reporter_table import _subst

from . import trace as trace_mod

if getattr(sys, 'frozen', False):
    # exe: папка программы — рядом лежат profiles/, СправочникМКБ.xlsx
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    # исходники: .../emulator/state.py -> корень репозитория
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PROFILES_DIR = os.path.join(BASE_DIR, 'profiles')
SETTINGS_PATH = os.path.join(BASE_DIR, 'editor_settings.json')
REPORTS_DIR = os.path.join(BASE_DIR, 'Отчёты_эмулятора')

_lock = threading.Lock()


# ==================== настройки ====================

def load_settings():
    try:
        with open(SETTINGS_PATH, encoding='utf-8') as fh:
            return json.load(fh)
    except (OSError, json.JSONDecodeError):
        return {}


def save_settings(cfg):
    with _lock:
        with open(SETTINGS_PATH, 'w', encoding='utf-8') as fh:
            json.dump(cfg, fh, ensure_ascii=False, indent=2)


def default_settings():
    return {
        'current_folder': '',
        'yearly_folder': '',
        'month': 11,
        'year': 2026,
        'profile': 'Ф7-2026',
        'report': 'зно',
    }


# ==================== профили ====================

def profiles_list():
    return list_editions(PROFILES_DIR)


def resolved_profile(name):
    return load_profile(PROFILES_DIR, name)


# ==================== конвертация ====================

def compute_mapping(folder):
    """Сырое имя -> каноническое (та же логика решений, что в конвертере,
    без диалогов). Возвращает {raw_filename: canonical|None}."""
    out = {}
    try:
        custom = converter.load_custom_mapping()
    except Exception:
        custom = {}
    files = [f for f in os.listdir(folder)
             if os.path.isfile(os.path.join(folder, f))
             and f.lower().endswith(('.xls', '.xlsx'))
             and not f.startswith('~$')]
    for filename in files:
        canonical = None
        if filename in custom:
            val = custom[filename]
            canonical = val[:-5] if val.endswith('.xlsx') else val
        else:
            canonical = converter.get_canonical_name(filename, custom)
            if not canonical:
                path = os.path.join(folder, filename)
                try:
                    extracted = converter.extract_name_from_sheet(path)
                except Exception:
                    extracted = None
                if extracted:
                    cleaned = converter.sanitize_filename(extracted)
                    simplified = converter.simplify_extracted_name(cleaned)
                    proposed = converter.clean_original_filename(filename) \
                        if converter.is_bad_name(simplified) else simplified
                    proposed = converter.sanitize_filename(proposed).capitalize()
                else:
                    proposed = converter.sanitize_filename(
                        converter.clean_original_filename(filename)).capitalize()
                if proposed in converter.CANONICAL_NAMES:
                    canonical = proposed
        if canonical and canonical.endswith('.xlsx'):
            canonical = canonical[:-5]
        if canonical and canonical not in converter.CANONICAL_NAMES:
            canonical = None
        out[filename] = canonical
    return out


class ConvertedFolders:
    """Конвертированные копии папок юзера + карта имён."""

    def __init__(self):
        self.current = None
        self.yearly = None
        self.trace = None      # TraceLog с картой имён
        self.tmp_root = None

    def prepare(self, current_folder, yearly_folder):
        self.tmp_root = tempfile.mkdtemp(prefix='f7emu_')
        self.trace = trace_mod.TraceLog()

        def conv(folder, sub):
            if not folder or not os.path.isdir(folder):
                return None
            out = os.path.join(self.tmp_root, sub)
            converter.convert_folder(folder, output_folder=out,
                                     log_callback=lambda *a: None,
                                     parent_window=None, strict=False)
            mapping = compute_mapping(folder)
            for raw, canonical in mapping.items():
                if canonical:
                    self.trace.add_mapping(raw, canonical + '.xlsx')
            return out

        self.current = conv(current_folder, 'current')
        self.yearly = conv(yearly_folder, 'yearly')
        return self

    def cleanup(self):
        if self.tmp_root and os.path.isdir(self.tmp_root):
            shutil.rmtree(self.tmp_root, ignore_errors=True)


# ==================== прогон отчёта ====================

def _noop(*_a, **_k):
    pass


def run_report(profile, report_key, conv, month, year):
    """Прогнать один отчёт через реальные коллекторы и рендер.

    conv: ConvertedFolders. Возвращает dict:
      {ok, grid, rows|data|form_data, skipped, trace, file, error}
    """
    rep = profile['отчёты'][report_key]
    rtype = rep.get('тип', 'таблица')
    out_dir = os.path.join(REPORTS_DIR, '%02d_%d' % (month, year))
    os.makedirs(out_dir, exist_ok=True)

    tl = trace_mod.TraceLog()
    tl.raw_to_canonical = dict(conv.trace.raw_to_canonical)
    tl.canonical_to_raw = dict(conv.trace.canonical_to_raw)

    result = {'key': report_key, 'type': rtype, 'skipped': [],
              'trace': tl, 'file': None, 'error': None, 'profile':
                  profile.get('редакция')}
    restore = trace_mod.install(tl)
    try:
        if rtype == 'таблица':
            rows, skipped = collect_table_rows(
                profile, report_key, conv.current, conv.yearly, log=_noop)
            result['rows'] = rows
            result['skipped'] = skipped
            result['file'] = build_table_report(
                rep, rows, month, year, out_dir, log=_noop)
        elif rtype == 'свод':
            mkb = load_mkb(BASE_DIR, profile.get('справочники', {}).get(
                'мкб', 'СправочникМКБ.xlsx'))
            data = collect_pivot(profile, report_key, conv.current,
                                 conv.yearly, mkb, log=_noop)
            result['data'] = data
            result['skipped'] = []
            result['mkb'] = mkb
            result['file'] = build_pivot_report(
                rep, data, month, year, out_dir, log=_noop)
        elif rtype == 'шаблон':
            form_data, skipped = collect_zab(
                profile, report_key, conv.current, log=_noop)
            result['form_data'] = form_data
            result['skipped'] = skipped
            result['file'] = build_zab_report(
                rep, form_data, month, year, out_dir, BASE_DIR, log=_noop)
        else:
            result['error'] = 'неизвестный тип отчёта: %r' % rtype
    except FormMismatch as e:
        result['error'] = 'форма не соответствует редакции: %s' % e
    except Exception as e:
        result['error'] = '%s: %s' % (type(e).__name__, e)
    finally:
        restore()
    return result


# ==================== сетки для UI ====================

def grid_table(profile, report_key, run, month=11, year=2026):
    """Сетка табличного отчёта: {headers, rows:[{cells:[{v, поле}]}]}."""
    rep = profile['отчёты'][report_key]
    cols = rep['колонки']
    headers = [_subst(c['имя'], month, year) for c in cols]
    rows = []
    for r in run.get('rows', []):
        cells = []
        for c in cols:
            if c.get('поле'):
                v = r.get(c['поле'])
                cells.append({'v': v, 'field': c['поле']})
            elif c.get('расчёт'):
                v = r.get(c['расчёт'])
                cells.append({'v': v, 'field': c['расчёт'],
                              'formula': c.get('формула')})
            else:
                cells.append({'v': None, 'field': None})
        rows.append({'district': r.get('район'), 'cells': cells})
    title = _subst(rep.get('заголовок', ''), month, year)
    return {'title': title, 'headers': headers, 'rows': rows}


def grid_pivot(profile, report_key, run):
    """Сетка сводного отчёта: районы x (локализация, мера)."""
    data = run.get('data')
    if not data:
        return None
    sub = ['м1', 'м2', '%']
    out = {'локализации': data['локализации'],
           'районы': data['районы'],
           'values': {d: {l: v for l, v in vals.items()}
                      for d, vals in data['значения'].items()},
           'sub': sub}
    return out


def _zab_layout(profile, report_key):
    """Разметка шаблона заболеваемости — как в core.reporter_zab."""
    rep = profile['отчёты'][report_key]
    layout = []
    col = 2
    for loc_name in rep['порядок_локализаций']:
        spec = rep['локализации'][loc_name]
        layout.append((loc_name, col, spec['колонок']))
        col += spec['колонок']
    return layout


def _ensure_zab_runtime(rep):
    """Служебные ключи шаблона (те же, что выставляет reporter_zab)."""
    if '_колонки_планов' in rep and '_layout' in rep:
        return
    layout = []
    col = 2
    for loc_name in rep['порядок_локализаций']:
        spec = rep['локализации'][loc_name]
        layout.append((loc_name, col, spec['колонок']))
        col += spec['колонок']
    rep['_layout'] = layout
    rep['_колонки_планов'] = {loc: sc for loc, sc, _n in layout}


def grid_zab(profile, report_key, run, month, year):
    """Сетка отчёта «Заболеваемость»: как выглядит лист отчёта.

    Возвращает {локализации:[{имя, колонок}], строки:[{имя, тип, клетки}]}
    клетка: {sub: 'план_год'|'план_мес'|'факт'|'проц'|'IV'|'зап', v}
    """
    rep = profile['отчёты'][report_key]
    _ensure_zab_runtime(rep)
    layout = _zab_layout(profile, report_key)
    template_path = os.path.join(
        BASE_DIR, rep['план'].get('файл', 'Шаблон.xlsx'))
    monthly_plans, yearly_plans = load_plans(
        template_path, rep, month, log=_noop)
    plan_map = rep['план'].get('соответствие_МО', {})
    static = rep.get('статические_строки', {})
    form_data = run.get('form_data', {})
    file_map = rep['соответствие_файлов']

    # строки листа: МО + ОБЛАСТЬ + «в том числе» + статические
    rows_meta = [{'имя': s['имя'], 'тип': 'мо', 'файл': s['файл']}
                 for s in rep['строки']]
    rows_meta.append({'имя': rep.get('строка_области_имя', 'ОБЛАСТЬ'),
                      'тип': 'область'})
    rows_meta.append({'имя': rep.get('строка_втом_имя', 'в том числе'),
                      'тип': 'группа'})
    for name in rep.get('порядок_статических', []):
        rows_meta.append({'имя': name, 'тип': 'статическая'})

    mo_rows = [r for r in rows_meta if r['тип'] == 'мо']
    first_mo = 9
    last_mo = first_mo + len(mo_rows) - 1

    out_rows = []
    for r in rows_meta:
        cells = []
        if r['тип'] == 'группа':
            out_rows.append({'имя': r['имя'], 'тип': r['тип'], 'клетки': []})
            continue
        if r['тип'] == 'мо':
            template = file_map.get(r['файл'], r['имя'])
            data_for_row = form_data.get(template)
        elif r['тип'] == 'статическая':
            data_for_row = static.get(r['имя'], {})
        else:
            data_for_row = None
        # план: по строке шаблона
        if r['тип'] == 'мо':
            plan_mo = plan_map.get(template) or plan_map.get(r['имя'])
            plan_for_row = monthly_plans.get(plan_mo) if plan_mo else None
        else:
            plan_for_row = None
        year_plans = yearly_plans.get(r['имя'], {})

        for loc_name, start_col, n_cols in layout:
            fact = iv = 0.0
            if data_for_row and loc_name in data_for_row:
                fact = data_for_row[loc_name].get('факт', 0) or 0
                iv = data_for_row[loc_name].get('IV', 0) or 0
            plan_year = year_plans.get(loc_name, 0)
            if n_cols == 6:
                pm = plan_for_row[month - 1] if (plan_for_row
                                                 and len(plan_for_row) >= month
                                                 and plan_for_row[month - 1]) else 0
                proc = fact * 100 / pm if pm else 0
                zap = iv * 100 / fact if fact else 0
                cells.append({'sub': 'план_год', 'v': plan_year,
                              'loc': loc_name})
                cells.append({'sub': 'план_мес', 'v': pm, 'loc': loc_name})
                cells.append({'sub': 'факт', 'v': fact, 'loc': loc_name})
                cells.append({'sub': 'проц', 'v': round(proc, 1),
                              'loc': loc_name})
                cells.append({'sub': 'IV', 'v': iv, 'loc': loc_name})
                cells.append({'sub': 'зап', 'v': round(zap, 1),
                              'loc': loc_name})
            else:
                proc = fact * 100 / plan_year if plan_year else 0
                zap = iv * 100 / fact if fact else 0
                cells.append({'sub': 'план_год', 'v': plan_year,
                              'loc': loc_name})
                cells.append({'sub': 'факт', 'v': fact, 'loc': loc_name})
                cells.append({'sub': 'проц', 'v': round(proc, 1),
                              'loc': loc_name})
                cells.append({'sub': 'IV', 'v': iv, 'loc': loc_name})
                cells.append({'sub': 'зап', 'v': round(zap, 1),
                              'loc': loc_name})
        out_rows.append({'имя': r['имя'], 'тип': r['тип'],
                         'файл': r.get('файл'), 'клетки': cells})

    layout_out = [{'имя': l, 'колонок': n} for l, _c, n in layout]
    title = _subst(rep.get('заголовок', ''), month, year)
    return {'title': title, 'локализации': layout_out, 'rows': out_rows}
