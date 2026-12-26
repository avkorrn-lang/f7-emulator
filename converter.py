# converter.py
import os
import re
import shutil
import json
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import openpyxl

from core.paths import app_dir

# ===== КАНОНИЧЕСКИЕ ИМЕНА (БЕЗ РАСШИРЕНИЙ) =====
CANONICAL_NAMES = [
    "Башмаковский", "Бековский", "Белинский", "Бессоновский", "Вадинский",
    "Городищенский", "Городская_детская_поликлиника", "Городская_поликлиника",
    "Земетчинский", "Иссинский", "Каменский", "Камешкирский", "Колышлейский",
    "Кузнецкий_г_кузнецк", "Лопатинский", "Лунинский", "Малосердобинский",
    "Мокшанский", "Мсч_59", "Наровчатский", "Неверкинский", "Нижнеломовский",
    "Никольский", "Пачелмский", "Пенза", "Пензенская_область", "Пензенский",
    "Сердобский", "Сосновоборский", "Спасский", "Тамалинский", "Шемышейский",
    "Поликлиника_1", "Поликлиника_2", "Поликлиника_3", "Поликлиника_4",
    "Поликлиника_5", "Поликлиника_6", "Поликлиника_7", "Поликлиника_8",
    "Поликлиника_9", "Поликлиника_10", "Поликлиника_11", "Поликлиника_12",
    "Поликлиника_13", "Поликлиника_14"
]

# ===== УНИВЕРСАЛЬНЫЙ МАППИНГ =====
UNIVERSAL_MAPPING = {
    "башмаково": "Башмаковский",
    "беково": "Бековский",
    "белинский": "Белинский",
    "бессоновка": "Бессоновский",
    "вадинск": "Вадинский",
    "городище": "Городищенский",
    "земетчино": "Земетчинский",
    "исса": "Иссинский",
    "каменка": "Каменский",
    "камешкир": "Камешкирский",
    "колышлей": "Колышлейский",
    "кузнецкий": "Кузнецкий_г_кузнецк",
    "лопатино": "Лопатинский",
    "лунино": "Лунинский",
    "малосердобинский": "Малосердобинский",
    "м-сердоба": "Малосердобинский",
    "мокшан": "Мокшанский",
    "мсч_59": "Мсч_59",
    "заречный": "Мсч_59",
    "наровчат": "Наровчатский",
    "неверкино": "Неверкинский",
    "нижнеломовский": "Нижнеломовский",
    "н-ломов": "Нижнеломовский",
    "никольский": "Никольский",
    "пачелма": "Пачелмский",
    "пенза": "Пенза",
    "пензенская_область": "Пензенская_область",
    "область": "Пензенская_область",
    "пензенский": "Пензенский",
    "сердобск": "Сердобский",
    "сосновоборск": "Сосновоборский",
    "спасск": "Спасский",
    "тамала": "Тамалинский",
    "шемышейка": "Шемышейский",
    "шмешвейка": "Шемышейский",
    "городская_поликлиника": "Городская_поликлиника",
    "городская пол-ка": "Городская_поликлиника",
    "городская п-ка": "Городская_поликлиника",
    "городская поликлиника": "Городская_поликлиника",
    "п-каа": "Городская_поликлиника",
    "городская_детская_поликлиника": "Городская_детская_поликлиника",
    "детская пол-ка": "Городская_детская_поликлиника",
    "детская п-ка": "Городская_детская_поликлиника",
    "детская поликлиника": "Городская_детская_поликлиника",
    "детска ап-ка": "Городская_детская_поликлиника",
    "поликлиника_1": "Поликлиника_1",
    "поликлиника_2": "Поликлиника_2",
    "поликлиника_3": "Поликлиника_3",
    "поликлиника_4": "Поликлиника_4",
    "поликлиника_5": "Поликлиника_5",
    "поликлиника_6": "Поликлиника_6",
    "поликлиника_7": "Поликлиника_7",
    "поликлиника_8": "Поликлиника_8",
    "поликлиника_9": "Поликлиника_9",
    "поликлиника_10": "Поликлиника_10",
    "поликлиника_11": "Поликлиника_11",
    "поликлиника_12": "Поликлиника_12",
    "поликлиника_13": "Поликлиника_13",
    "поликлиника_14": "Поликлиника_14",
    "пол1": "Поликлиника_1",
    "пол2": "Поликлиника_2",
    "пол3": "Поликлиника_3",
    "пол4": "Поликлиника_4",
    "пол5": "Поликлиника_5",
    "пол6": "Поликлиника_6",
    "пол7": "Поликлиника_7",
    "пол8": "Поликлиника_8",
    "пол9": "Поликлиника_9",
    "пол10": "Поликлиника_10",
    "пол11": "Поликлиника_11",
    "пол12": "Поликлиника_12",
    "пол13": "Поликлиника_13",
    "пол14": "Поликлиника_14",
}

CUSTOM_MAPPING_PATH = os.path.join(app_dir(__file__), "custom_mapping.json")

def load_custom_mapping():
    if os.path.exists(CUSTOM_MAPPING_PATH):
        with open(CUSTOM_MAPPING_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

def save_custom_mapping(mapping):
    with open(CUSTOM_MAPPING_PATH, 'w', encoding='utf-8') as f:
        json.dump(mapping, f, ensure_ascii=False, indent=2)

class IdentityError(ValueError):
    """Нельзя безопасно назначить форме единственный идентификатор МО."""


def normalize_filename_for_mapping(filename):
    """Удаляем только служебные части. Номер поликлиники остаётся частью ключа."""
    text = re.sub(r'\.xlsx?$', '', filename.strip(), flags=re.I).casefold().replace('ё', 'е')
    text = re.sub(r'^(было|стало)[\s_\-–—]+', '', text)
    text = re.sub(r'^(?:фсн|ф|f)\s*№?\s*7(?:\s*,?\s*обр\.?\s*\d{4})?[\s_-]*', '', text)
    text = re.sub(r'^\d{4}[\s_-]+', '', text)
    # В старых выгрузках «  _ 02» обозначает месяц, не поликлинику №2.
    text = re.sub(r'\s+_\s+\d{2}$', '', text)
    date = r'\d{2}\.\d{2}\.\d{4}'
    text = re.sub(rf'[\s_]+{date}\s*[-–—]\s*{date}$', '', text)
    text = re.sub(r'[\s_-]+(?:за\s*)?\d+\s*мес(?:яц(?:а|ев)?)?\.?\s*\d*\s*г?\.?$', '', text)
    text = re.sub(r'[\s_-]+\d{4}\s*г\.?$', '', text)
    text = re.sub(r'^(?:гбуз\s*|58\.\s*|г[.\s]+|район\s+)', '', text)
    text = re.sub(r'\s+(район|р-н)$', '', text)
    return re.sub(r'[\W_]+', '_', text).strip('_')


_ALIASES = {normalize_filename_for_mapping(k): v for k, v in UNIVERSAL_MAPPING.items()}
_ALIASES.update({normalize_filename_for_mapping(n): n for n in CANONICAL_NAMES})
_ALIASES.update({'городская_пол': 'Городская_поликлиника',
                 'гор_дет_пол': 'Городская_детская_поликлиника',
                 'пенз_область': 'Пензенская_область',
                 'м_сердобинский': 'Малосердобинский',
                 'н_ломовский': 'Нижнеломовский'})


def _canonical(text):
    key = normalize_filename_for_mapping(text)
    if key in _ALIASES:
        return _ALIASES[key]
    match = re.fullmatch(r'(?:городская_)?(?:поликлиника|пол|п_ка|пол_ка)_?0*(\d+)', key)
    if match:
        name = 'Поликлиника_' + match[1]
        if name in CANONICAL_NAMES:
            return name
    return None


def extract_name_from_sheet(filepath):
    """Срез выгрузки, либо старый заголовок. «Район=все» не идентифицирует МО."""
    with pd.ExcelFile(filepath) as book:
        if 'Параметры' in book.sheet_names:
            params = book.parse('Параметры', header=None, dtype=str, keep_default_na=False)
            values = [r[1].strip() if len(r) > 1 else ''
                      for r in params.itertuples(index=False, name=None)
                      if r[0].strip().rstrip(':').casefold() == 'срез']
            if len(values) > 1:
                raise IdentityError('повторяется ключ «Срез» на листе «Параметры»')
            if values and values[0].casefold() in ('все', 'всё', 'итого'):
                raise IdentityError('«Срез» не указывает единственную МО')
            return (values[0] if values else '') or None
        if '2100' not in book.sheet_names:
            return None
        data = book.parse('2100', header=None, nrows=4, dtype=str, keep_default_na=False)
        for idx in (3, 2):
            if idx >= len(data):
                continue
            raw = data.iat[idx, 0].strip()
            key, sep, value = raw.partition(':')
            if sep and key.casefold().strip() in (
                    'районы', 'район', 'мо', 'территория', 'медицинская организация',
                    'наблюдающая мо', 'лечащая мо', 'поликлиника', 'регион'):
                if value.strip() and value.strip().casefold() != 'все':
                    return value.strip()
            if _canonical(raw):
                return raw
    return None


def get_canonical_name(filename, custom_mapping):
    """Общий разбор сырого пути. Назначение вручную не перекрывает явный конфликт."""
    base = os.path.basename(filename)
    choices = {}
    if os.path.isfile(filename):
        label = extract_name_from_sheet(filename)
        if label:
            name = _canonical(label)
            if name:
                choices['форма'] = name
            elif base not in custom_mapping:
                # Неизвестный явный срез нельзя молча заменить именем файла.
                return None
    by_file = _canonical(base)
    if by_file:
        choices['имя файла'] = by_file
    if base in custom_mapping:
        mapped = re.sub(r'\.xlsx?$', '', custom_mapping[base], flags=re.I)
        if mapped not in CANONICAL_NAMES:
            raise IdentityError(f'неверное назначение в custom_mapping.json: {mapped}')
        choices['назначение'] = mapped
    if len(set(choices.values())) > 1:
        raise IdentityError('конфликт МО: ' + ', '.join(f'{k} = {v}' for k, v in choices.items()))
    return next(iter(choices.values()), None)


def check_canonical_folder(folder):
    """Режим --no-convert: каноническое имя всё равно сверяем с содержимым."""
    custom = load_custom_mapping()
    for filename in source_files(folder):
        raw = os.path.join(folder, filename)
        if get_canonical_name(raw, custom) != os.path.splitext(filename)[0]:
            raise IdentityError(f'{filename}: не удалось подтвердить каноническое имя')


def source_files(folder):
    return sorted(f for f in os.listdir(folder)
                  if os.path.isfile(os.path.join(folder, f))
                  and f.lower().endswith(('.xls', '.xlsx')) and not f.startswith('~$'))


# ===== ЛОГГЕР =====
KEEP_LOGS = 10  # сколько последних логов каждого вида хранить

def cleanup_old_logs(log_dir, patterns, keep=KEEP_LOGS):
    """C1: старые логи копятся бесконечно — оставляем только последние `keep`."""
    import glob as _glob
    for pattern in patterns:
        try:
            files = sorted(_glob.glob(os.path.join(log_dir, pattern)),
                           key=os.path.getmtime, reverse=True)
        except OSError:
            continue
        for old_file in files[keep:]:
            try:
                os.remove(old_file)
            except OSError:
                pass

class ConverterLogger:
    def __init__(self):
        log_dir = os.path.join(app_dir(__file__), "logs")
        os.makedirs(log_dir, exist_ok=True)
        cleanup_old_logs(log_dir, ["converter_log_*.txt"])
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.log_path = os.path.join(log_dir, f"converter_log_{timestamp}.txt")
        self.file = open(self.log_path, 'w', encoding='utf-8')
        self.write("=== ЛОГ КОНВЕРТАЦИИ ===\n")
        self.write(f"Начало: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        self.write("=" * 60 + "\n")

    def write(self, msg):
        self.file.write(msg + "\n")
        self.file.flush()

    def close(self):
        self.write("=" * 60 + "\n")
        self.write(f"Конец: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        self.file.close()

    def log_file_processing(self, filename, canonical_name, dest_path, status="ok"):
        self.write(f"Файл: {filename}")
        self.write(f"  Каноническое имя: {canonical_name}")
        self.write(f"  Путь назначения: {dest_path}")
        self.write(f"  Статус: {status}")

    def log_mapping_fail(self, filename, reason):
        self.write(f"Файл: {filename} - НЕ РАСПОЗНАН")
        self.write(f"  Причина: {reason}")

    def log_duplicate(self, canonical_name, existing_file, new_file, decision):
        self.write(f"ДУБЛИКАТ для {canonical_name}.xlsx")
        self.write(f"  Существующий файл: {existing_file}")
        self.write(f"  Новый файл: {new_file}")
        self.write(f"  Решение: {decision}")

    def log_user_mapping(self, canonical, original_file):
        self.write(f"Пользователь назначил: {original_file} -> {canonical}.xlsx")

    def log_error(self, msg):
        self.write(f"ОШИБКА: {msg}")

# ===== ДИАЛОГ НЕИЗВЕСТНОГО ФАЙЛА =====
class UnknownFileDialog(tk.Toplevel):
    def __init__(self, parent, filename, extracted_name, log_callback=None):
        super().__init__(parent)
        self.title("Неизвестный файл")
        self.geometry("600x300")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.result = None

        tk.Label(self, text="Не удалось распознать файл:", font=('Arial', 10, 'bold')).pack(pady=10)
        tk.Label(self, text=filename, font=('Arial', 10), fg='blue').pack()
        tk.Label(self, text=f"Извлечено / предложено: {extracted_name}", font=('Arial', 9), fg='gray').pack(pady=5)
        tk.Label(self, text="Выберите МО или отмените конвертацию:", font=('Arial', 9)).pack(pady=5)

        self.selected = tk.StringVar()
        combo = ttk.Combobox(self, values=sorted(CANONICAL_NAMES), textvariable=self.selected, state='readonly', width=50)
        combo.pack(pady=10)
        if extracted_name in CANONICAL_NAMES:
            combo.set(extracted_name)

        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=15)
        ttk.Button(btn_frame, text="Выбрать", command=self.on_choose, width=15).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="Отмена", command=self.on_delete, width=15).pack(side=tk.LEFT, padx=10)

        self.wait_window()

    def on_choose(self):
        choice = self.selected.get()
        if choice:
            self.result = choice
            self.destroy()
        else:
            messagebox.showwarning("Предупреждение", "Выберите имя из списка.")

    def on_delete(self):
        self.result = None
        self.destroy()

def safe_convert_file(src, dst, logger):
    temp_dir = os.path.dirname(dst)
    temp_name = f"temp_{os.getpid()}_{os.path.basename(dst)}"
    temp_path = os.path.join(temp_dir, temp_name)

    try:
        if src.lower().endswith('.xls'):
            df_dict = pd.read_excel(src, sheet_name=None, header=None, dtype=str, engine='xlrd')
            with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
                for sheet, data in df_dict.items():
                    data.to_excel(writer, sheet_name=sheet, index=False, header=False)
        else:
            shutil.copy2(src, temp_path)

        if os.path.getsize(temp_path) == 0:
            logger.write(f"Ошибка: временный файл {temp_path} имеет нулевой размер")
            os.remove(temp_path)
            return False

        try:
            wb = openpyxl.load_workbook(temp_path, read_only=True)
            wb.close()
        except Exception as e:
            logger.write(f"Ошибка при проверке временного файла {temp_path}: {e}")
            os.remove(temp_path)
            return False

        os.replace(temp_path, dst)
        return True

    except Exception as e:
        logger.write(f"Ошибка при копировании/конвертации {src} -> {dst}: {e}")
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except:
                pass
        return False

# ===== ОСНОВНАЯ ФУНКЦИЯ =====
def convert_folder(input_folder, output_folder=None, log_callback=None,
                   parent_window=None, strict=False, *, mapping=None):
    """Разрешаем все имена до записи. mapping получает только успешные преобразования."""
    log = log_callback or print
    logger = ConverterLogger()
    log(f"Лог конвертации: {logger.log_path}")
    output_folder = output_folder or os.path.join(input_folder, "converted")
    try:
        custom = load_custom_mapping()
        files = source_files(input_folder)
        if os.path.exists(output_folder) and os.listdir(output_folder):
            raise RuntimeError(f'Для конвертации нужна пустая папка: {output_folder}')
        plan, failed = {}, []
        for filename in files:
            src = os.path.join(input_folder, filename)
            try:
                name = get_canonical_name(src, custom)
                if not name and parent_window:
                    dialog = UnknownFileDialog(parent_window, filename, '', log)
                    if dialog.result:
                        custom[filename] = dialog.result + '.xlsx'
                        name = get_canonical_name(src, custom)
                        save_custom_mapping(custom)
                        logger.log_user_mapping(name, filename)
                if not name:
                    raise IdentityError('не удалось определить МО по форме, имени и справочнику')
                if name in plan:
                    raise IdentityError(f'дубликат МО {name}: также {plan[name]}')
                plan[name] = filename
            except Exception as exc:
                failed.append(f'{filename}: {exc}')
                logger.log_error(failed[-1])
                log('[ОШИБКА] ' + failed[-1])
        if strict and (failed or not plan):
            raise RuntimeError('Конвертация прервана. ' + ('\n'.join(failed) or 'Нет форм Excel.'))

        os.makedirs(output_folder, exist_ok=True)
        for name, filename in plan.items():
            src = os.path.join(input_folder, filename)
            dst = os.path.join(output_folder, name + '.xlsx')
            if not safe_convert_file(src, dst, logger):
                msg = f'Не удалось преобразовать {filename} в {name}.xlsx'
                if strict:
                    raise RuntimeError(msg)
                log('[ОШИБКА] ' + msg)
                continue
            if mapping is not None:
                mapping[filename] = name
            log(f'  {filename} → {name}.xlsx')
            logger.log_file_processing(filename, name, dst)
        missing = [n for n in CANONICAL_NAMES if n not in plan]
        if missing:
            log('Нет в папке (состав зависит от отчёта): ' + ', '.join(missing))
        return output_folder
    except (OSError, ValueError) as exc:
        raise RuntimeError(f'Ошибка конвертации {input_folder}: {exc}') from exc
    finally:
        logger.close()
