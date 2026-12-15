# -*- coding: utf-8 -*-
"""Трассировка происхождения данных: обёртка над реальным движком.

Эмулятор НЕ дублирует логику движка: он подменяет класс SourceFile в
core.builder на TracingSourceFile и запускает ШТАТНЫЕ коллекторы
(collect_table_rows / collect_pivot / collect_zab). Всё, что движок
прочитал, записывается в TraceLog — «откуда взята каждая цифра».

Ничего в core/ не меняется: подмена происходит только на время прогона.
"""

from core.source_reader import SourceFile, SourceError


class TraceLog:
    """Журнал чтений движка за один прогон."""

    def __init__(self):
        self.indicators = []      # read_indicator (по_полям/якорь)
        self.code_rows = []       # read_code_rows (все_строки)
        self.named_rows = []      # read_named_rows (строки_по_списку)
        self.raw_to_canonical = {}   # сырой файл -> каноническое имя (конвертер)
        self.canonical_to_raw = {}

    # -- служебное: соответствие имён после конвертации --
    def add_mapping(self, raw, canonical):
        self.raw_to_canonical[raw] = canonical
        self.canonical_to_raw[canonical] = raw

    def original_name(self, canonical_or_path):
        """Сырое имя файла по каноническому (для показа юзеру).

        Ищет по полному имени, стему и стему+'.xlsx': в карте ключи
        канонических имён бывают как со расширением, так и без.
        """
        base = str(canonical_or_path).replace('\\', '/').split('/')[-1]
        stem = base[:-5] if base.lower().endswith('.xlsx') else base
        for key in (base, stem, stem + '.xlsx'):
            if key in self.canonical_to_raw:
                return self.canonical_to_raw[key]
        return base


class TracingSourceFile(SourceFile):
    """SourceFile с журналированием. Вызовы идут в РЕАЛЬНЫЙ движок."""

    def __init__(self, path, trace):
        super().__init__(path)
        self.trace = trace

    # ---------- read_indicator ----------

    def read_indicator(self, source_cfg, field_cfg, path_hint):
        col = field_cfg if not isinstance(field_cfg, dict) else \
            field_cfg.get('колонка')
        if isinstance(col, dict):
            col = col.get('колонка')
        sheet = source_cfg.get('лист')
        locator = source_cfg.get('строка')
        row_idx = None
        raw = None
        ok = True
        try:
            row_idx = self.find_row(sheet, locator)
            if row_idx is not None:
                raw = self.value_at(sheet, row_idx, col)
            value = super().read_indicator(source_cfg, field_cfg, path_hint)
        except SourceError as e:
            ok = False
            value = None
            err = str(e)
        else:
            err = None
        self.trace.indicators.append({
            'file': self.path,
            'name': self.name,
            'sheet': sheet,
            'locator': locator,
            'row_idx': row_idx,
            'column': col,
            'raw': raw,
            'value': value,
            'ok': ok,
            'err': err,
            'field_hint': path_hint,
            'mask': getattr(self, 'mask_name', None),
        })
        if not ok:
            raise SourceError(err)
        return value

    # ---------- read_code_rows (все_строки) ----------

    def read_code_rows(self, source_cfg):
        rows = super().read_code_rows(source_cfg)
        # параллельный скан только для показа индексов строк (данные — из движка)
        idxs = []
        try:
            df = self.sheet(source_cfg.get('лист'),
                            source_cfg.get('пропустить_строк') or None)
            code_col = self._col_of(source_cfg['колонки'].get('код'))
            for i in range(len(df)):
                code = df.iat[i, code_col] if code_col < df.shape[1] else None
                if code is None:
                    continue
                code = str(code).strip()
                if not code or code.lower() == 'nan':
                    continue
                idxs.append(i)
        except Exception:
            idxs = []
        self.trace.code_rows.append({
            'file': self.path,
            'name': self.name,
            'sheet': source_cfg.get('лист'),
            'mask': getattr(self, 'mask_name', None),
            'rows': rows,
            'row_idxs': idxs,
            'skiprows': source_cfg.get('пропустить_строк') or None,
        })
        return rows

    # ---------- read_named_rows (строки_по_списку) ----------

    def read_named_rows(self, source_cfg):
        named = super().read_named_rows(source_cfg)
        self.trace.named_rows.append({
            'file': self.path,
            'name': self.name,
            'sheet': source_cfg.get('лист'),
            'mask': getattr(self, 'mask_name', None),
            'named': {k: dict(v) for k, v in named.items()},
        })
        return named


def install(trace):
    """Подменить SourceFile в core.builder на трассирующий. Вернуть restore."""
    import core.builder as b
    orig = b.SourceFile

    def factory(path):
        return TracingSourceFile(path, trace)
    b.SourceFile = factory

    def restore():
        b.SourceFile = orig
    return restore
