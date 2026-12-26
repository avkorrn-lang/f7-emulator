"""Журнал чтений штатного SourceFile для одного пересчёта, без глобальной подмены."""

import os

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
    def add_mapping(self, raw, canonical, period='current'):
        self.raw_to_canonical[period, raw] = canonical
        self.canonical_to_raw[period, canonical] = raw

    def original_name(self, canonical_or_path, period='current'):
        base = os.path.basename(canonical_or_path)
        return self.canonical_to_raw.get((period, base), base)


class TracingSourceFile(SourceFile):
    """SourceFile с журналированием. Вызовы идут в РЕАЛЬНЫЙ движок."""

    def __init__(self, path, trace, period, edition):
        super().__init__(path)
        self.trace = trace
        self.origin = {'period': period, 'edition': edition,
                       'raw_name': trace.original_name(self.name, period),
                       'file': self.path, 'name': self.name}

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
            **self.origin,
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
        self.trace.code_rows.append({
            **self.origin,
            'sheet': source_cfg.get('лист'),
            'mask': getattr(self, 'mask_name', None),
            'rows': rows,
            'row_idxs': list(self.code_indices),
        })
        return rows

    # ---------- read_named_rows (строки_по_списку) ----------

    def read_named_rows(self, source_cfg):
        named = super().read_named_rows(source_cfg)
        self.trace.named_rows.append({
            **self.origin,
            'sheet': source_cfg.get('лист'),
            'mask': getattr(self, 'mask_name', None),
            'named': {k: dict(v) for k, v in named.items()},
            'indices': dict(self.named_indices),
            'columns': source_cfg['колонки'],
        })
        return named
