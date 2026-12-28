# -*- coding: utf-8 -*-
"""Генератор отчётов Ф7 (движок редакций) — графический интерфейс.

Запуск:  python main.pyw   (или двойной клик)

Порядок работы (как в старой программе, но движок один — профиль):
  1. КОНВЕРТАЦИЯ исходников: «сырые» файлы Ф7 (например,
     «F7_г. Пенза 9 мес.2026.xls») копируются во временную папку под
     каноническими именами («Пенза.xlsx», .xls -> .xlsx). Нераспознанные
     файлы предлагается назначить вручную; выбор запоминается в
     custom_mapping.json.
  2. СТРУКТУРНАЯ ПРОВЕРКА обеих папок с выбранными масками.
  3. ГЕНЕРАЦИЯ отчётов по профилю редакции + автопроверка против
     контрольных значений исходников и эталона профиля.
Результат: отчёты в папке «Отчёты/ММ_ГГГГ»; при расхождениях —
ОШИБКИ_ПРОВЕРКИ.txt рядом с ними.
"""

import os
import sys
import glob
import json
import queue
import shutil
import tempfile
import datetime
import threading
import traceback

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

from core.paths import app_dir
BASE_DIR = app_dir(__file__)
sys.path.insert(0, BASE_DIR)

from core.profile import load_profile, list_editions, ProfileError
from core import pipeline
from editor import ProfileEditor
import converter

PROFILES_DIR = os.path.join(BASE_DIR, 'profiles')
LOGS_DIR = os.path.join(BASE_DIR, 'logs')
SETTINGS_PATH = os.path.join(BASE_DIR, 'config', 'settings.json')
LAST_LOGS = 10


def cleanup_old_logs():
    try:
        os.makedirs(LOGS_DIR, exist_ok=True)
        files = sorted(glob.glob(os.path.join(LOGS_DIR, 'лог_*.txt')),
                       reverse=True)
        for f in files[LAST_LOGS:]:
            try:
                os.remove(f)
            except OSError:
                pass
    except OSError:
        pass


def load_settings():
    try:
        with open(SETTINGS_PATH, 'r', encoding='utf-8') as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


def save_settings(cfg):
    try:
        os.makedirs(os.path.dirname(SETTINGS_PATH), exist_ok=True)
        with open(SETTINGS_PATH, 'w', encoding='utf-8') as fh:
            json.dump(cfg, fh, ensure_ascii=False, indent=1)
    except OSError:
        pass


class ClinicDialog(simpledialog.Dialog):
    def __init__(self, root, label, missing):
        self.description = (
            f'Горпол • {label}\nОтсутствует {missing} форма. '
            'В имеющейся форме проверены нулевые показатели.\n\n'
            'Оставить строку с нулями только на этот запуск? '
            'Это исключение будет записано в журнал. '
            'Нули не подтверждают данные отсутствующего периода.')
        super().__init__(root, 'Нет пары форм')

    def body(self, master):
        ttk.Label(master, text=self.description, wraplength=440, padding=14).pack()

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=10)
        buttons.pack()
        ttk.Button(buttons, text='Пропустить', command=self.ok).pack(side='left', padx=8)
        cancel = ttk.Button(buttons, text='Отмена', command=self.cancel)
        cancel.pack(side='left', padx=8)
        self.initial_focus = cancel
        self.bind('<Escape>', self.cancel)

    def apply(self):
        self.result = True


def _exception_note(approved):
    if not approved:
        return ''
    return ('\n\nГорпол • Нулевая строка по явному исключению для каждой МО из списка\n'
            + ', '.join(sorted(approved)) + '\nДанных за один из периодов нет.')


class App:
    def __init__(self, root):
        self.root = root
        root.title('Генератор отчётов Ф7 — редакции')
        root.geometry('980x700')
        try:
            icon = os.path.join(BASE_DIR, 'icon.ico')
            if os.path.exists(icon):
                root.iconbitmap(icon)
        except Exception:
            pass

        self.profile = None
        self.edition_name = tk.StringVar()
        self.yearly_edition_name = tk.StringVar()
        self.yearly_profile = None
        self.current_folder = tk.StringVar()
        self.yearly_folder = tk.StringVar()
        self.month = tk.IntVar(value=11)
        self.year = tk.IntVar(value=2026)
        self.report_vars = {}
        self.report_keys = []
        self.log_lines = []
        self._log_q = queue.Queue()
        self._busy = False

        cfg = load_settings()
        self.current_folder.set(cfg.get('current_folder', ''))
        self.yearly_folder.set(cfg.get('yearly_folder', ''))
        if cfg.get('month'):
            self.month.set(int(cfg['month']))
        if cfg.get('year'):
            self.year.set(int(cfg['year']))
        if cfg.get('edition'):
            self.edition_name.set(cfg['edition'])
        self.yearly_edition_name.set(cfg.get('yearly_edition') or self.edition_name.get())
        self._saved_reports = set(cfg.get('reports', []))

        self._build_notebook()
        self._load_editions(initial=True)
        root.after(150, self._poll_log)

    # ================= вкладки =================

    def _build_notebook(self):
        nb = ttk.Notebook(self.root)
        nb.pack(fill='both', expand=True, padx=6, pady=6)

        gen = ttk.Frame(nb)
        nb.add(gen, text=' Генерация ')
        self._build_gen_tab(gen)

        ed = ttk.Frame(nb)
        nb.add(ed, text=' Редакции ')
        self._build_editions_tab(ed)

        edt = ttk.Frame(nb)
        nb.add(edt, text=' Редактор редакции ')
        self.editor = ProfileEditor(edt, app=self, profiles_dir=PROFILES_DIR)

        def _on_tab_changed(_e):
            try:
                if nb.index(nb.select()) == 2:      # вкладка редактора
                    self.editor.on_show()
            except Exception:
                pass
        nb.bind('<<NotebookTabChanged>>', _on_tab_changed)

    def _build_gen_tab(self, parent):
        pad = dict(padx=6, pady=4)

        paths = ttk.LabelFrame(parent, text=' Исходные данные ')
        paths.pack(fill='x', **pad)
        for row, (label, var) in enumerate([
                ('Текущие файлы (форма Ф7):', self.current_folder),
                ('Годовые файлы (форма Ф7):', self.yearly_folder)]):
            ttk.Label(paths, text=label).grid(row=row, column=0,
                                              sticky='w', **pad)
            ttk.Entry(paths, textvariable=var).grid(
                row=row, column=1, sticky='we', padx=4, pady=4)
            ttk.Button(paths, text='Обзор...',
                       command=lambda v=var: self._browse(v)).grid(
                row=row, column=2, padx=4)
        paths.columnconfigure(1, weight=1)
        self.current_combo = ttk.Combobox(paths, textvariable=self.edition_name,
                                          state='readonly', width=24)
        self.yearly_combo = ttk.Combobox(paths, textvariable=self.yearly_edition_name,
                                         state='readonly', width=24)
        for row, combo in enumerate((self.current_combo, self.yearly_combo)):
            ttk.Label(paths, text='Редакция:').grid(row=row, column=3, **pad)
            combo.grid(row=row, column=4, **pad)
        self.current_combo.bind('<<ComboboxSelected>>', self._switch_edition)
        self.yearly_combo.bind('<<ComboboxSelected>>', self._switch_yearly)
        ttk.Label(paths, foreground='#555', text=(
            'Ф7-2026 — классическая форма. ФСН-7 — выгрузка с листом «Параметры». '
            'В каждой папке должна быть одна редакция.')).grid(
            row=2, column=0, columnspan=5, sticky='w', padx=8, pady=(0, 4))

        period = ttk.LabelFrame(parent, text=' Период ')
        period.pack(fill='x', **pad)
        ttk.Label(period, text='Месяц:').grid(row=0, column=0, **pad)
        ttk.Spinbox(period, from_=1, to=12, textvariable=self.month,
                    width=5).grid(row=0, column=1, **pad)
        ttk.Label(period, text='Год:').grid(row=0, column=2, **pad)
        ttk.Spinbox(period, from_=2000, to=2100, textvariable=self.year,
                    width=7).grid(row=0, column=3, **pad)
        ttk.Label(period, text='Текущие / годовые:').grid(row=0, column=4, **pad)
        self.edition_label = ttk.Label(period, text='—', foreground='#00539B')
        self.edition_label.grid(row=0, column=5, padx=10, sticky='w')
        period.columnconfigure(6, weight=1)

        rep = ttk.LabelFrame(parent, text=' Отчёты ')
        rep.pack(fill='x', **pad)
        self._build_report_checks(rep)

        actions = ttk.Frame(parent)
        actions.pack(fill='x', **pad)
        self.gen_btn = ttk.Button(actions, text='Сгенерировать отчёты',
                                   command=self._generate)
        self.gen_btn.pack(side='left', padx=4)
        self.verify_btn = ttk.Button(
            actions, text='Проверить готовые отчёты',
            command=self._verify_existing)
        self.verify_btn.pack(side='left', padx=4)
        ttk.Button(actions, text='Открыть папку отчётов',
                   command=self._open_reports).pack(side='left', padx=4)
        self.progress = ttk.Progressbar(actions, mode='indeterminate',
                                        length=180)

        logf = ttk.LabelFrame(parent, text=' Журнал ')
        logf.pack(fill='both', expand=True, **pad)
        self.log_box = tk.Text(logf, height=18, wrap='none', font=(
            'Consolas', 9), state='disabled')
        ysb = ttk.Scrollbar(logf, orient='vertical', command=self.log_box.yview)
        xsb = ttk.Scrollbar(logf, orient='horizontal',
                            command=self.log_box.xview)
        self.log_box.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.log_box.grid(row=0, column=0, sticky='nsew')
        ysb.grid(row=0, column=1, sticky='ns')
        xsb.grid(row=1, column=0, sticky='we')
        logf.rowconfigure(0, weight=1)
        logf.columnconfigure(0, weight=1)

    def _build_report_checks(self, parent):
        self.checks_frame = ttk.Frame(parent)
        self.checks_frame.pack(fill='x', padx=4, pady=4)
        btns = ttk.Frame(parent)
        btns.pack(fill='x', padx=4, pady=2)
        ttk.Button(btns, text='Выбрать все',
                   command=lambda: self._set_all(True)).pack(side='left',
                                                             padx=3)
        ttk.Button(btns, text='Снять все',
                   command=lambda: self._set_all(False)).pack(side='left',
                                                              padx=3)

    def _build_editions_tab(self, parent):
        pad = dict(padx=8, pady=6)
        top = ttk.LabelFrame(parent, text=' Редакция форм ')
        top.pack(fill='x', **pad)
        ttk.Label(top, text='Текущие формы:').grid(row=0, column=0, **pad)
        self.edition_combo = ttk.Combobox(top, state='readonly', width=28,
                                           textvariable=self.edition_name)
        ttk.Label(top, text='Годовые формы:').grid(row=1, column=0, **pad)
        self.annual_combo = ttk.Combobox(top, state='readonly', width=28,
                                         textvariable=self.yearly_edition_name)
        self.annual_combo.grid(row=1, column=1, **pad)
        self.annual_combo.bind('<<ComboboxSelected>>', self._switch_yearly)
        self.yearly_desc = ttk.Label(top, text='—', wraplength=420)
        self.yearly_desc.grid(row=1, column=3, sticky='w', padx=4)
        self.edition_combo.grid(row=0, column=1, padx=6, pady=6)
        self.edition_combo.bind('<<ComboboxSelected>>', self._switch_edition)
        ttk.Label(top, text='Описание:').grid(row=0, column=2, **pad)
        self.edition_desc = ttk.Label(top, text='—', wraplength=420)
        self.edition_desc.grid(row=0, column=3, sticky='w', padx=4)
        top.columnconfigure(3, weight=1)

        acts = ttk.LabelFrame(parent, text=' Действия ')
        acts.pack(fill='both', expand=True, **pad)
        ttk.Label(acts, text=(
            'Редакция — это «паспорт формы»: где в файлах Ф7 брать данные,\n'
            'как считать показатели и как выглядят отчёты. Когда форма\n'
            'изменится (графы переедут), откройте вкладку «Редактор\n'
            'редакции»: поменяйте графы наглядно и сохраните — новая\n'
            'редакция появится здесь сама и сразу активируется.\n'
            'Ручной способ (файлом-наследником в Блокноте) описан в\n'
            'памятке «Памятка_профили_Ф7.html» рядом с программой.'),
            justify='left').grid(row=0, column=0, columnspan=4, **pad)
        ttk.Button(acts, text='Проверить профиль на исходниках',
                   command=self._test_profile).grid(row=1, column=0, **pad)
        ttk.Button(acts, text='Обновить список редакций',
                   command=lambda: self._load_editions()).grid(
            row=1, column=1, **pad)
        ttk.Button(acts, text='Открыть папку profiles',
                   command=lambda: self._open_dir(PROFILES_DIR)).grid(
            row=1, column=2, **pad)
        self.profile_status = ttk.Label(acts, text='', wraplength=520,
                                        foreground='#0a5d0a')
        self.profile_status.grid(row=2, column=0, columnspan=4, **pad)

    # ================= логика вкладок =================

    def _load_editions(self, initial=False):
        try:
            editions = list_editions(PROFILES_DIR)
        except OSError:
            editions = []
        names = [e[0] for e in editions]
        self._editions = {e[0]: e[1] for e in editions}
        for combo in (self.current_combo, self.yearly_combo, self.edition_combo, self.annual_combo):
            combo['values'] = names
        preferred = None
        if self.edition_name.get() in names:
            preferred = self.edition_name.get()
        if preferred is None and 'Ф7-2026' in names:
            preferred = 'Ф7-2026'
        elif not preferred and names:
            preferred = names[0]
        if preferred:
            if self.yearly_edition_name.get() not in names:
                self.yearly_edition_name.set(preferred)
            self._activate_edition(preferred)
            self._switch_yearly()

    def _switch_edition(self, _event=None):
        name = self.edition_combo.get()
        self._activate_edition(name)

    def _switch_yearly(self, _event=None):
        name = self.yearly_edition_name.get()
        try:
            self.yearly_profile = load_profile(PROFILES_DIR, name)
            self.yearly_desc.config(text=self._editions.get(name, '')[:300])
            self.edition_label.config(text=f'{self.edition_name.get()} / {name}')
            self.log(f'Годовые формы: {name}')
        except ProfileError as exc:
            self.yearly_profile = None
            self.yearly_desc.config(text=str(exc))
            messagebox.showerror('Годовая редакция повреждена', str(exc))

    def _activate_edition(self, name):
        try:
            self.profile = load_profile(PROFILES_DIR, name)
            self.edition_name.set(name)
            self.edition_label.config(text=f'{name} / {self.yearly_edition_name.get()}')
            self.edition_desc.config(text=self._editions.get(name, '')[:300])
            self.profile_status.config(
                text='Профиль загружен и проверен: %s' % name,
                foreground='#0a5d0a')
            self._rebuild_report_checks()
            self.log('Редакция активирована: %s' % name)
        except ProfileError as e:
            self.profile = None
            self.edition_label.config(text='ОШИБКА ПРОФИЛЯ')
            self.profile_status.config(text=str(e)[:900],
                                       foreground='#a11a1a')
            self.log('[ОШИБКА] профиль "%s" не активирован:\n%s' % (name, e))
            if self.log_box.winfo_exists():
                messagebox.showerror('Профиль повреждён', str(e)[:1200])

    def _rebuild_report_checks(self):
        if self.report_vars:
            self._saved_reports = {k for k, var in self.report_vars.items() if not var.get()}
        for w in self.checks_frame.winfo_children():
            w.destroy()
        self.report_vars.clear()
        self.report_keys = []
        if not self.profile:
            return
        for i, (rk, rep) in enumerate(self.profile['отчёты'].items()):
            var = tk.BooleanVar(value=(rk not in self._saved_reports))
            cb = ttk.Checkbutton(self.checks_frame, text=rep.get(
                'название', rk), variable=var)
            cb.grid(row=i // 4, column=i % 4, sticky='w', padx=8, pady=2)
            self.report_vars[rk] = var
            self.report_keys.append(rk)

    def _set_all(self, value):
        for var in self.report_vars.values():
            var.set(value)

    # ================= журнал (потокобезопасно) =================

    def log(self, msg):
        """Пишет в журнал из любого потока: всё через очередь,
        в текстовое поле — только из главного потока."""
        self._log_q.put(('LOG', msg))

    def _poll_log(self):
        try:
            while True:
                item = self._poll_one()
                if item is None:
                    break
        finally:
            self.root.after(150, self._poll_log)

    def _poll_one(self):
        try:
            msg = self._log_q.get_nowait()
        except queue.Empty:
            return None
        kind = msg[0]
        if kind == 'LOG':
            line = '[%s] %s' % (
                datetime.datetime.now().strftime('%H:%M:%S'), msg[1])
            self.log_lines.append(line)
            try:
                self.log_box.config(state='normal')
                self.log_box.insert('end', line + '\n')
                self.log_box.see('end')
                self.log_box.config(state='disabled')
            except Exception:
                pass
            self._flush_log()
            return 'ok'
        if kind == 'DONE':
            _, on_done, result, temp_dir = msg
            self._ui_unlock()
            if temp_dir:
                shutil.rmtree(temp_dir, ignore_errors=True)
            try:
                on_done(result)
            except Exception:
                err = traceback.format_exc()
                self.log('[АВАРИЯ] ' + err)
                messagebox.showerror('Ошибка', err[-1500:])
            return 'ok'
        if kind == 'CRASH':
            _, err, temp_dir = msg
            self._ui_unlock()
            if temp_dir:
                shutil.rmtree(temp_dir, ignore_errors=True)
            self.log('[АВАРИЯ] ' + err)
            messagebox.showerror('Ошибка', err[-1500:])
            return 'ok'
        return 'ok'

    def _flush_log(self):
        try:
            os.makedirs(LOGS_DIR, exist_ok=True)
            stamp = datetime.datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
            path = os.path.join(LOGS_DIR, 'лог_%s.txt' % stamp)
            with open(path, 'w', encoding='utf-8') as fh:
                fh.write('\n'.join(self.log_lines))
        except OSError:
            pass

    # ================= конвертация (главный поток — диалоги) =================

    def _make_temp_dir(self):
        return tempfile.mkdtemp(prefix='__f7gen2_')

    def _convert(self, folder, temp_dir, label):
        """Конвертация папки в канонические имена. Возвращает путь или None."""
        out = os.path.join(temp_dir, 'current' if label == 'текущих'
                           else 'yearly')
        self.log('— Конвертация %s файлов: %s' % (label, folder))
        try:
            converted = converter.convert_folder(
                folder, output_folder=out, log_callback=self.log,
                parent_window=self.root, strict=True)
        except RuntimeError as e:
            self.log('[ОШИБКА] ' + str(e))
            messagebox.showerror('Конвертация прервана', str(e))
            return None
        except Exception:
            err = traceback.format_exc()
            self.log('[АВАРИЯ] ' + err)
            messagebox.showerror('Ошибка конвертации', err[-1200:])
            return None
        return converted

    # ================= генерация =================

    def _browse(self, var):
        path = filedialog.askdirectory(initialdir=var.get() or BASE_DIR)
        if path:
            var.set(path)

    def _reports_folder(self):
        month, year = self.month.get(), self.year.get()
        folder = os.path.join(BASE_DIR, 'Отчёты', '%02d_%d' % (month, year))
        os.makedirs(folder, exist_ok=True)
        return folder

    def _save_state(self, selected):
        save_settings({
            'current_folder': self.current_folder.get(),
            'yearly_folder': self.yearly_folder.get(),
            'month': self.month.get(), 'year': self.year.get(),
            'edition': self.edition_name.get(),
            'yearly_edition': self.yearly_edition_name.get(),
            'reports': sorted(rk for rk in self.report_vars
                              if rk not in selected),
        })

    def _validate_selection(self):
        """Общие проверки перед генерацией/проверкой. Возвращает
        (selected, current, needs_yearly) или None."""
        if not self.profile:
            messagebox.showerror('Нет редакции',
                                'Сначала выберите рабочую редакцию форм '
                                'на вкладке «Редакции».')
            return None
        current = self.current_folder.get().strip()
        if not current or not os.path.isdir(current):
            messagebox.showerror('Нет исходников',
                                 'Укажите папку с текущими файлами Ф7.')
            return None
        selected = [rk for rk in self.report_keys if self.report_vars[rk].get()]
        if not selected:
            messagebox.showerror('Нет отчётов', 'Отметьте хотя бы один отчёт.')
            return None
        needs_yearly = any(pipeline.report_needs_yearly(self.profile, rk) for rk in selected)
        if needs_yearly and not self.yearly_profile:
            messagebox.showerror('Нет редакции', 'Выберите редакцию годовых форм.')
            return None
        if needs_yearly:
            yearly = self.yearly_folder.get().strip()
            if not yearly or not os.path.isdir(yearly):
                messagebox.showerror(
                    'Нет годовых файлов',
                    'Для выбранных отчётов нужна папка с годовыми '
                    'файлами Ф7.')
                return None
        return selected, current, needs_yearly

    def _approve_clinics(self, selected, current, yearly):
        if 'горпол' not in selected:
            return frozenset()
        from core.controls import clinic_candidates
        try:
            options = clinic_candidates(self.profile, current, yearly, self.yearly_profile)
            for stem, (label, missing) in options.items():
                if not ClinicDialog(self.root, label, missing).result:
                    raise ValueError(f'Горпол, {stem}: нет пары текущая/годовая. '
                                     'Пропуск отменён, операция остановлена.')
            return frozenset(options)
        except Exception as exc:
            self.log('[ПРЕРВАНО] ' + str(exc))
            messagebox.showerror('Проверка не пройдена', str(exc), parent=self.root)
            return None

    def _generate(self):
        checked = self._validate_selection()
        if checked is None:
            return
        selected, current, needs_yearly = checked
        self._save_state(set(selected))
        month, year = self.month.get(), self.year.get()
        out_dir = self._reports_folder()

        temp_dir = self._make_temp_dir()
        converted_current = self._convert(current, temp_dir, 'текущих')
        if not converted_current:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return
        converted_yearly = None
        if needs_yearly:
            yearly = self.yearly_folder.get().strip()
            converted_yearly = self._convert(yearly, temp_dir, 'годовых')
            if not converted_yearly:
                shutil.rmtree(temp_dir, ignore_errors=True)
                return

        self.log('')
        self.log('=' * 70)
        self.log('ГЕНЕРАЦИЯ: %s | %d мес. %d г. | отчётов: %d'
                 % (self.edition_name.get(), month, year, len(selected)))
        self.log('Исходники: %s' % current)
        if converted_yearly:
            self.log('Годовые:   %s' % self.yearly_folder.get().strip())
        self.log('Вывод:     %s' % out_dir)

        profile, annual = self.profile, self.yearly_profile
        approved = self._approve_clinics(selected, converted_current, converted_yearly)
        if approved is None:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return

        def job():
            return pipeline.run_pipeline(
                profile, selected, BASE_DIR, converted_current,
                converted_yearly, month, year, out_dir, strict=True,
                log=self.log, yearly_profile=annual,
                skip_clinics=approved)

        self._start_worker(job, temp_dir, lambda res: self._done_generate(
            res, out_dir, approved))

    def _done_generate(self, result, out_dir, approved):
        for rk, res in result['results'].items():
            if res.error:
                self.log('[ОШИБКА] %s: %s' % (rk, res.error))
            elif res.issues:
                self.log('[НЕ ПРОЙДЕНА] %s: расхождений %d'
                         % (rk, len(res.issues)))
            else:
                self.log('[ГОТОВО] %s: %s'
                         % (rk, os.path.basename(res.report_path)))
        self.log('ИТОГ: %s' % result['verdict'])
        if result['errors_file']:
            self.log('Подробности: %s' % result['errors_file'])
        if result['verdict'] == 'ПРОЙДЕНА':
            messagebox.showinfo(
                'Готово', 'Все отчёты сгенерированы и прошли проверку.\n\n'
                'Папка: %s' % out_dir + _exception_note(approved))
        elif result['verdict'] == 'ПРЕРВАНО':
            messagebox.showwarning(
                'Генерация прервана',
                'Проверка исходных данных не пройдена — отчёты '
                'не формировались.\nПодробности: %s' % result['errors_file'])
        else:
            messagebox.showwarning(
                'Проверка не пройдена',
                'Отчёты сгенерированы, но проверка НЕ ПРОЙДЕНА.\n'
                'Подробности: %s' % result['errors_file'])

    def _verify_existing(self):
        """Проверка уже сгенерированных отчётов без их пересоздания."""
        checked = self._validate_selection()
        if checked is None:
            return
        selected, current, needs_yearly = checked
        month, year = self.month.get(), self.year.get()
        out_dir = self._reports_folder()
        if not any(os.path.exists(os.path.join(
                out_dir, self._report_filename(rk, month, year)))
                for rk in selected):
            messagebox.showwarning(
                'Нет отчётов',
                'В папке нет файлов отчётов за %02d.%d:\n%s'
                % (month, year, out_dir))
            return

        temp_dir = self._make_temp_dir()
        converted_current = self._convert(current, temp_dir, 'текущих')
        if not converted_current:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return
        converted_yearly = None
        if needs_yearly:
            yearly = self.yearly_folder.get().strip()
            converted_yearly = self._convert(yearly, temp_dir, 'годовых')
            if not converted_yearly:
                shutil.rmtree(temp_dir, ignore_errors=True)
                return

        self.log('')
        self.log('=' * 70)
        self.log('ПРОВЕРКА ГОТОВЫХ ОТЧЁТОВ: %s | %d мес. %d г. | папка: %s'
                 % (self.edition_name.get(), month, year, out_dir))

        profile, annual = self.profile, self.yearly_profile
        approved = self._approve_clinics(selected, converted_current, converted_yearly)
        if approved is None:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return

        def job():
            return pipeline.verify_existing(
                profile, selected, BASE_DIR, converted_current,
                converted_yearly, month, year, out_dir, log=self.log, yearly_profile=annual,
                skip_clinics=approved)

        self._start_worker(job, temp_dir, lambda res: self._done_verify(res, approved))

    def _report_filename(self, rk, month, year):
        from core.reporter_table import _subst
        return _subst(self.profile['отчёты'][rk]['файл'], month, year)

    def _done_verify(self, result, approved):
        self.log('ИТОГ: %s' % result['verdict'])
        if result['verdict'] == 'ПРОЙДЕНА':
            messagebox.showinfo('Проверка пройдена',
                                'Выбранные отчёты совпали с исходными ячейками и эталоном.'
                                + _exception_note(approved))
        else:
            messagebox.showwarning(
                'Проверка не пройдена',
                'Есть расхождения.\nПодробности: %s' % result['errors_file'])

    def _start_worker(self, job, temp_dir, on_done):
        """Запустить тяжёлую работу в фоне; результат — в главный поток."""
        self._busy = True
        self.gen_btn.config(state='disabled')
        self.verify_btn.config(state='disabled')
        self.progress.pack(side='left', padx=10)
        self.progress.start(12)

        def worker():
            try:
                result = job()
                self._log_q.put(('DONE', on_done, result, temp_dir))
            except Exception:
                self._log_q.put(('CRASH', traceback.format_exc(), temp_dir))
        threading.Thread(target=worker, daemon=True).start()

    def _ui_unlock(self):
        self._busy = False
        try:
            self.progress.stop()
            self.progress.pack_forget()
            self.gen_btn.config(state='normal')
            self.verify_btn.config(state='normal')
        except Exception:
            pass

    def _open_reports(self):
        self._open_dir(self._reports_folder())

    def _open_dir(self, path):
        os.makedirs(path, exist_ok=True)
        if sys.platform == 'win32':
            os.startfile(path)                       # type: ignore[attr-defined]
        elif sys.platform == 'darwin':
            os.system('open "%s"' % path)
        else:
            os.system('xdg-open "%s"' % path)

    # ================= профиль на исходниках =================

    def _test_profile(self):
        checked = self._validate_selection()
        if not checked:
            return
        selected, current, needs_yearly = checked
        profile, annual = self.profile, self.yearly_profile
        name = self.edition_label['text']
        year = self.year.get()
        temp_dir = self._make_temp_dir()
        converted = self._convert(current, temp_dir, 'текущих')
        yearly = None
        if converted and needs_yearly:
            yearly = self._convert(self.yearly_folder.get().strip(), temp_dir, 'годовых')
        if not converted or (needs_yearly and not yearly):
            shutil.rmtree(temp_dir, ignore_errors=True)
            return

        def job():
            return pipeline.run_sanity_checks(
                profile, BASE_DIR, converted, yearly, log=self.log,
                report_keys=selected, yearly_profile=annual, year=year)

        def on_done(issues):
            if not issues:
                msg = ('Профиль "%s" читает исходники, инварианты '
                       'соблюдены.\nМожно генерировать.' % name)
                self.profile_status.config(text=msg, foreground='#0a5d0a')
                self.log('[OK] ' + msg)
                messagebox.showinfo('Профиль в порядке', msg)
            else:
                text = ('Форма не соответствует редакции "%s":\n\n  - %s'
                        % (name, '\n  - '.join(
                            i[:200] for i in issues[:10])))
                self.profile_status.config(
                    text='Несоответствий: %d' % len(issues),
                    foreground='#a11a1a')
                self.log('[НЕ СООТВЕТСТВУЕТ] ' + text)
                messagebox.showwarning('Форма не соответствует', text)

        self._start_worker(job, temp_dir, on_done)


def main():
    cleanup_old_logs()
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
