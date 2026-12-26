# -*- coding: utf-8 -*-
"""Редактирование профиля-дельты (файла-наследника).

Правки эмулятора пишутся ТОЛЬКО в дельту: базовый профиль не трогается.
Перед записью — бэкап, после записи — штатная валидация движка
(load_profile), при ошибке — откат.
"""

import copy
import glob
import json
import os
import shutil

from core.profile import deep_merge, load_profile, ProfileError

from . import state


def profile_path(name):
    return os.path.join(state.PROFILES_DIR, name + '.json')


def read_delta(name):
    """Содержимое файла-дельты (только отличия)."""
    path = profile_path(name)
    if not os.path.isfile(path):
        return {}
    with open(path, encoding='utf-8') as fh:
        return json.load(fh)


def write_delta(name, data):
    with open(profile_path(name), 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write('\n')


def create_profile(name, base, description=''):
    """Создать новый профиль-наследник. Имя — как попросил юзер."""
    if not name:
        raise ValueError('укажите имя профиля')
    path = profile_path(name)
    if os.path.exists(path):
        raise ValueError('профиль "%s" уже существует' % name)
    if not os.path.isfile(profile_path(base)):
        raise ValueError('база "%s" не найдена' % base)
    delta = {
        'редакция': name,
        'наследует': base,
        'описание': description or ('правки, сделанные в эмуляторе'),
    }
    write_delta(name, delta)
    return delta


def _backups(name):
    return sorted(glob.glob(profile_path(name) + '.bak-*'),
                  key=lambda p: p.split('-')[-1])


def apply_delta(name, patch):
    """Применить патч к дельте профиля (глубокое слияние) с проверкой.

    Возвращает (ok, resolved|None, error|None, written_delta|None).
    """
    path = profile_path(name)
    if not os.path.isfile(path):
        return False, None, 'профиль "%s" не найден' % name, None
    old = read_delta(name)
    if not old.get('наследует') or name == 'ФСН-7':
        return False, None, (
            '«%s» — БАЗОВЫЙ профиль, его править нельзя (чтобы ничего не '
            'испортить). Создайте профиль-наследник кнопкой «+ Новый» и '
            'правки запишутся в него.' % name), None
    new = deep_merge(old, patch)
    # бэкап
    n = len(_backups(name)) + 1
    shutil.copy2(path, path + '.bak-%d' % n)
    if n > 10:                                  # держим 10 последних
        os.remove(_backups(name)[0])
    write_delta(name, new)
    # штатная валидация движка: профиль должен грузиться как редакция
    try:
        resolved = load_profile(state.PROFILES_DIR, name)
        return True, resolved, None, new
    except (ProfileError, KeyError, ValueError) as e:
        write_delta(name, old)                   # откат
        return False, None, str(e), None


def undo_last(name):
    """Откатить последнюю правку (вернуть .bak)."""
    baks = _backups(name)
    if not baks:
        return False, 'нет сохранённых правок для отката'
    last = baks[-1]
    shutil.copy2(last, profile_path(name))
    os.remove(last)
    return True, None


def delta_vs_base(name):
    """Показать дельту файла (что реально отличается от базы)."""
    return read_delta(name)
