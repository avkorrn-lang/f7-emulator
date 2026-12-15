# -*- coding: utf-8 -*-
"""Локальный веб-сервер эмулятора (stdlib http.server, без зависимостей).

Один поток на запрос, JSON API + статика web/. Порт подбирается свободный.
"""

import json
import os
import socket
import threading
import traceback
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

from . import state, bindings, profiles_edit, lineage

WEB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'web')


class EmuState:
    """Состояние сессии эмулятора (в памяти)."""

    def __init__(self):
        self.settings = state.default_settings()
        self.settings.update(state.load_settings())
        self.runs = {}          # key -> run
        self.conv = None        # ConvertedFolders
        self.conv_key = None    # (current, yearly) для кэша конвертации
        self.profile_name = self.settings.get('profile', 'Ф7-2026')
        self.resolved = None
        self.lock = threading.Lock()

    def ensure_profile(self):
        try:
            self.resolved = state.resolved_profile(self.profile_name)
            return None
        except Exception as e:
            self.resolved = None
            return str(e)

    def ensure_conv(self):
        cur = self.settings.get('current_folder', '')
        yrl = self.settings.get('yearly_folder', '')
        key = (cur, yrl)
        if self.conv_key == key and self.conv is not None:
            return None
        if self.conv is not None:
            self.conv.cleanup()
        if not cur or not os.path.isdir(cur):
            return 'не задана папка текущих исходников'
        self.conv = state.ConvertedFolders().prepare(cur, yrl or None)
        self.conv_key = key
        return None

    def recalc(self, report_keys=None):
        """Пересчитать отчёты (конвертация кэшируется)."""
        err = self.ensure_conv()
        if err:
            return err
        err = self.ensure_profile()
        if err:
            return err
        month = int(self.settings.get('month', 11))
        year = int(self.settings.get('year', 2026))
        keys = report_keys or list(self.resolved['отчёты'])
        self.runs = {}
        for k in keys:
            run = state.run_report(self.resolved, k, self.conv, month, year)
            self.runs[k] = run
        return None

    def grid_for(self, key):
        run = self.runs.get(key)
        if not run:
            return None
        month = int(self.settings.get('month', 11))
        year = int(self.settings.get('year', 2026))
        rtype = run['type']
        if rtype == 'таблица':
            return state.grid_table(self.resolved, key, run, month, year)
        if rtype == 'свод':
            return state.grid_pivot(self.resolved, key, run)
        if rtype == 'шаблон':
            return state.grid_zab(self.resolved, key, run, month, year)
        return None


EMU = EmuState()


class Handler(BaseHTTPRequestHandler):
    server_version = 'F7Emu/1.0'

    def log_message(self, fmt, *args):
        pass                                    # тихо; ошибки — в ответах

    # ---------- helpers ----------

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False, default=str).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def _body(self):
        n = int(self.headers.get('Content-Length') or 0)
        if not n:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode('utf-8'))
        except Exception:
            return {}

    def _static(self, name, ctype):
        path = os.path.join(WEB_DIR, name)
        if not os.path.isfile(path):
            self._json({'error': 'нет файла ' + name}, 404)
            return
        body = open(path, 'rb').read()
        self.send_response(200)
        self.send_header('Content-Type', ctype + '; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    # ---------- GET ----------

    def do_GET(self):
        try:
            u = urlparse(self.path)
            q = {k: v[0] for k, v in parse_qs(u.query).items()}
            p = u.path
            if p == '/' or p == '/index.html':
                self._static('index.html', 'text/html')
            elif p == '/app.js':
                self._static('app.js', 'application/javascript')
            elif p == '/graph.js':
                self._static('graph.js', 'application/javascript')
            elif p == '/style.css':
                self._static('style.css', 'text/css')
            elif p == '/api/state':
                self.api_state()
            elif p == '/api/lineage':
                self.api_lineage(q)
            elif p == '/api/mask':
                self.api_mask(q)
            elif p == '/api/files':
                self.api_files()
            elif p == '/api/sheet':
                self.api_sheet(q)
            elif p == '/api/profiles/delta':
                self.api_delta(q)
            elif p == '/api/browse':
                self.api_browse(q)
            else:
                self._json({'error': 'нет такого пути'}, 404)
        except Exception as e:
            self._json({'error': '%s: %s' % (type(e).__name__, e)}, 500)

    def do_POST(self):
        try:
            u = urlparse(self.path)
            b = self._body()
            if u.path == '/api/settings':
                self.api_settings(b)
            elif u.path == '/api/recalc':
                self.api_recalc(b)
            elif u.path == '/api/bind/propose':
                self.api_propose(b)
            elif u.path == '/api/bind/apply':
                self.api_apply(b)
            elif u.path == '/api/profiles/create':
                self.api_create_profile(b)
            elif u.path == '/api/profiles/undo':
                self.api_undo(b)
            elif u.path == '/api/open':
                self.api_open(b)
            elif u.path == '/api/shutdown':
                self._json({'ok': True})
                threading.Timer(0.5, self.server.shutdown).start()
            else:
                self._json({'error': 'нет такого пути'}, 404)
        except Exception as e:
            try:
                self._json({'error': '%s: %s' % (type(e).__name__, e)}, 500)
            except Exception:
                pass

    # ---------- API ----------

    def api_state(self):
        with EMU.lock:
            err = EMU.ensure_profile()
            profiles = state.profiles_list()
            reports = []
            if EMU.resolved:
                for k, rep in EMU.resolved['отчёты'].items():
                    reports.append({'key': k, 'название': rep.get('название', k),
                                    'тип': rep.get('тип', 'таблица')})
            delta = None
            if os.path.isfile(profiles_edit.profile_path(EMU.profile_name)):
                try:
                    delta = profiles_edit.read_delta(EMU.profile_name)
                except Exception:
                    delta = None
            self._json({
                'settings': EMU.settings,
                'profile': EMU.profile_name,
                'profile_error': err,
                'profiles': [{'имя': n, 'описание': d, 'база': b}
                              for n, d, b in profiles],
                'reports': reports,
                'have_runs': bool(EMU.runs),
                'delta': delta,
            })

    def api_settings(self, b):
        with EMU.lock:
            changed_data = False
            for f in ('current_folder', 'yearly_folder'):
                if f in b and b[f] is not None:
                    v = str(b[f]).strip()
                    if v != EMU.settings.get(f):
                        changed_data = True
                    EMU.settings[f] = v
            if 'month' in b and int(b['month']) != EMU.settings.get('month'):
                EMU.settings['month'] = int(b['month'])
                changed_data = True
            if 'year' in b and int(b['year']) != EMU.settings.get('year'):
                EMU.settings['year'] = int(b['year'])
                changed_data = True
            if 'profile' in b and b['profile'] and \
                    str(b['profile']) != EMU.settings.get('profile'):
                EMU.settings['profile'] = str(b['profile']).strip()
                EMU.profile_name = EMU.settings['profile']
                changed_data = True
            else:
                EMU.profile_name = EMU.settings.get('profile', 'Ф7-2026')
            if 'report' in b:
                EMU.settings['report'] = b['report']      # вкладка — не данные
            if changed_data:
                EMU.runs = {}
                if EMU.conv is not None and EMU.conv_key != (
                        EMU.settings.get('current_folder'),
                        EMU.settings.get('yearly_folder')):
                    EMU.conv.cleanup()
                    EMU.conv = None
                    EMU.conv_key = None
            state.save_settings(EMU.settings)
        self._json({'ok': True})

    def _grids_payload(self):
        """Единая форма ответа с сетками всех отчётов."""
        grids = {}
        for k, run in EMU.runs.items():
            grids[k] = {
                'type': run['type'],
                'error': run['error'],
                'skipped': run['skipped'][:8],
                'skipped_total': len(run['skipped']),
                'file': os.path.basename(run['file']) if run['file'] else None,
                'grid': EMU.grid_for(k),
            }
        return grids

    def api_recalc(self, b):
        with EMU.lock:
            err = EMU.recalc()
            if err:
                self._json({'ok': False, 'error': err})
                return
            self._json({'ok': True, 'grids': self._grids_payload(),
                        'profile': EMU.profile_name})

    def api_lineage(self, q):
        with EMU.lock:
            key = q.get('key')
            run = EMU.runs.get(key)
            if not run or not EMU.resolved:
                self._json({'error': 'отчёт не рассчитан'}, 400)
                return
            params = {}
            for f in ('row', 'col', 'район', 'локализация', 'loc', 'sub',
                      'мера'):
                if f in q:
                    params[f] = q[f]
            tree = lineage.cell_lineage(
                EMU.resolved, key, run, params,
                int(EMU.settings.get('month', 11)),
                int(EMU.settings.get('year', 2026)))
            if tree is None:
                self._json({'error': 'нет данных'}, 400)
                return
            self._json({'tree': tree})

    def api_mask(self, q):
        name = q.get('name')
        if not EMU.resolved or not name or \
                name not in EMU.resolved['исходники']:
            self._json({'error': 'маска %r не найдена' % name}, 400)
            return
        self._json({'mask': bindings.mask_context(EMU.resolved, name),
                    'edit_target': True})

    def api_files(self):
        folder = EMU.settings.get('current_folder', '')
        if not folder or not os.path.isdir(folder):
            self._json({'error': 'папка исходников не задана'}, 400)
            return
        files = sorted(f for f in os.listdir(folder)
                       if f.lower().endswith(('.xls', '.xlsx'))
                       and not f.startswith('~$'))
        yearly = EMU.settings.get('yearly_folder', '')
        yfiles = []
        if yearly and os.path.isdir(yearly):
            yfiles = sorted(f for f in os.listdir(yearly)
                            if f.lower().endswith(('.xls', '.xlsx'))
                            and not f.startswith('~$'))
        self._json({'files': files, 'yearly': yfiles})

    def api_sheet(self, q):
        fname = q.get('file')
        sheet = q.get('sheet')
        folder = EMU.settings.get('current_folder', '')
        path = os.path.join(folder, fname or '')
        if not fname or not os.path.isfile(path):
            yearly = EMU.settings.get('yearly_folder', '')
            path2 = os.path.join(yearly, fname or '')
            if yearly and os.path.isfile(path2):
                path = path2
            else:
                self._json({'error': 'файл не найден'}, 400)
                return
        names = bindings.sheets_of(path)
        if not sheet or sheet not in names:
            sheet = names[0] if names else None
        grid = bindings.read_sheet_grid(path, sheet) if sheet else {}
        self._json({'sheets': names, 'sheet': sheet,
                    'grid': grid, 'file': fname})

    def api_propose(self, b):
        mask_name = b.get('mask')
        if not EMU.resolved or mask_name not in EMU.resolved['исходники']:
            self._json({'error': 'маска %r не найдена' % mask_name}, 400)
            return
        mask = EMU.resolved['исходники'][mask_name]
        folder = EMU.settings.get('current_folder', '')
        path = os.path.join(folder, b.get('file') or '')
        yearly = EMU.settings.get('yearly_folder', '')
        if b.get('file') and not os.path.isfile(path) and yearly and \
                os.path.isfile(os.path.join(yearly, b.get('file') or '')):
            path = os.path.join(yearly, b.get('file') or '')
        sheet = b.get('sheet') or mask.get('лист')
        mode = b.get('mode')
        if mode == 'sheet':
            prop, err = bindings.propose_sheet(mask, sheet)
        elif mode == 'row':
            if not b.get('file') or not os.path.isfile(path):
                self._json({'error': 'файл исходника не найден'}, 400)
                return
            prop, err = bindings.propose_row(mask, path, sheet,
                                            int(b.get('row', 0)),
                                            b.get('key_cols'))
        elif mode == 'column':
            if not b.get('file') or not os.path.isfile(path):
                self._json({'error': 'файл исходника не найден'}, 400)
                return
            prop, err = bindings.propose_column(mask, b.get('field'),
                                                int(b.get('col', 0)))
        elif mode == 'names':
            if not b.get('file') or not os.path.isfile(path):
                self._json({'error': 'файл исходника не найден'}, 400)
                return
            prop, err = bindings.propose_names(mask, int(b.get('row', 0)),
                                               path, sheet)
        else:
            self._json({'error': 'неизвестный режим'}, 400)
            return
        if err:
            self._json({'error': err}, 400)
            return
        # пробное чтение реальным движком — по НОВОЙ (патченной) маске
        import copy as _copy
        from core.profile import deep_merge as _dm
        mask_new = _dm(_copy.deepcopy(mask), prop['patch'])
        trial = None
        try:
            if not b.get('file') or not os.path.isfile(path):
                trial = None
            elif mask_new.get('режим') == 'все_строки':
                trial = bindings.trial_code_read(mask_new, path, sheet,
                                                 b.get('field') or 'код')
            elif b.get('field'):
                trial = bindings.trial_read(mask_new, path, sheet,
                                            b.get('field'))
            elif mode == 'row' and mask_new.get('строка'):
                # проба: найдётся ли строка по новым ключам
                from core.source_reader import SourceFile as _SF
                _sf = _SF(path)
                _ri = _sf.find_row(sheet, mask_new['строка'])
                trial = {'row': _ri} if _ri is not None else {
                    'error': 'строка по новым ключам НЕ найдена — будет 0'}
        except Exception as e:
            trial = {'error': str(e)}
        patch = {'исходники': {mask_name: prop['patch']}}
        self._json({'proposal': prop, 'patch': patch, 'trial': trial,
                    'mask': bindings.mask_context(EMU.resolved, mask_name)})

    def api_apply(self, b):
        patch = b.get('patch') or {}
        profile = b.get('profile') or EMU.profile_name
        with EMU.lock:
            ok, resolved, error, written = profiles_edit.apply_delta(
                profile, patch)
            if not ok:
                self._json({'ok': False, 'error': error}, 400)
                return
            EMU.profile_name = profile
            EMU.settings['profile'] = profile
            state.save_settings(EMU.settings)
            EMU.resolved = resolved
            err = EMU.recalc()
            if err:
                self._json({'ok': False, 'error': err}, 500)
                return
            grids = self._grids_payload()
            delta = profiles_edit.read_delta(profile)
            self._json({'ok': True, 'grids': grids, 'delta': delta,
                        'profile': profile})

    def api_create_profile(self, b):
        name = str(b.get('name') or '').strip()
        base = str(b.get('base') or 'Ф7-2026').strip()
        desc = str(b.get('описание') or '').strip()
        try:
            profiles_edit.create_profile(name, base, desc)
        except Exception as e:
            self._json({'ok': False, 'error': str(e)}, 400)
            return
        with EMU.lock:
            EMU.profile_name = name
            EMU.settings['profile'] = name
            state.save_settings(EMU.settings)
            EMU.ensure_profile()
        self._json({'ok': True, 'profile': name})

    def api_delta(self, q):
        name = q.get('name') or EMU.profile_name
        try:
            self._json({'name': name, 'delta':
                        profiles_edit.delta_vs_base(name)})
        except Exception as e:
            self._json({'error': str(e)}, 400)

    def api_undo(self, b):
        name = b.get('name') or EMU.profile_name
        ok, err = profiles_edit.undo_last(name)
        if not ok:
            self._json({'ok': False, 'error': err}, 400)
            return
        with EMU.lock:
            EMU.ensure_profile()
            EMU.recalc()
        self._json({'ok': True, 'grids': self._grids_payload(),
                    'delta': profiles_edit.read_delta(name)})

    def api_browse(self, q):
        path = q.get('path') or ''
        if not path:
            if os.name == 'nt':
                roots = ['%s:\\' % c for c in 'CDEFGHIJKLMNOPQRSTUVWXYZ'
                         if os.path.exists('%s:\\' % c)]
            else:
                roots = ['/']
            self._json({'path': '', 'dirs': roots})
            return
        try:
            dirs = []
            for d in sorted(os.listdir(path)):
                full = os.path.join(path, d)
                if os.path.isdir(full) and not d.startswith('$'):
                    dirs.append(d)
            self._json({'path': path, 'dirs': dirs,
                        'parent': os.path.dirname(path.rstrip('/\\'))
                        or None})
        except Exception as e:
            self._json({'error': str(e)}, 400)

    def api_open(self, b):
        path = b.get('path') or state.REPORTS_DIR
        try:
            if os.name == 'nt':
                os.startfile(path)                      # noqa: win
            elif sys.platform == 'darwin':
                import subprocess
                subprocess.Popen(['open', path])
            else:
                import subprocess
                subprocess.Popen(['xdg-open', path])
            self._json({'ok': True})
        except Exception as e:
            self._json({'ok': False, 'error': str(e)}, 400)


def find_free_port(start=8777, count=50):
    for p in range(start, start + count):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(('127.0.0.1', p))
                return p
            except OSError:
                continue
    return start


def serve(open_browser=True):
    port = find_free_port()
    httpd = ThreadingHTTPServer(('127.0.0.1', port), Handler)
    url = 'http://127.0.0.1:%d/' % port
    print('Эмулятор Ф7: %s' % url)
    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        if EMU.conv is not None:
            EMU.conv.cleanup()
    return 0
