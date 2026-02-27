from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple
import re

import pandas as pd


# ----------------------------
# transforms registry
# ----------------------------

def _to_float(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    try:
        s = str(x).replace(" ", "").replace("\u00A0", "").replace(",", ".")
        if s == "":
            return None
        return float(s)
    except Exception:
        return None


def _to_str(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    s = str(x).strip()
    return s if s != "" else None


def _to_date(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    try:
        return pd.to_datetime(x).date()
    except Exception:
        return None


TRANSFORM_REGISTRY = {
    "to_float": _to_float,
    "to_str": _to_str,
    "to_date": _to_date,
    "strip": lambda x: str(x).strip()
    if not (x is None or (isinstance(x, float) and pd.isna(x)))
    else None,
}


def _is_empty(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == ""


# ----------------------------
# diagnostics helpers
# ----------------------------

def _normalize_colname(s: Any) -> str:
    return " ".join(str(s).replace("\n", " ").replace("\r", " ").split()).strip()


def _pretty_columns(df: pd.DataFrame, max_n: int = 60) -> str:
    cols = [_normalize_colname(c) for c in df.columns.tolist()]
    if len(cols) <= max_n:
        return ", ".join(cols)
    return ", ".join(cols[:max_n]) + f", ... (total={len(cols)})"


def _outline_series(df: pd.DataFrame) -> pd.Series:
    s = pd.to_numeric(df.get("__outline_level__"), errors="coerce").fillna(0).astype(int)
    return s


def _outline_histogram(df: pd.DataFrame) -> str:
    if "__outline_level__" not in df.columns:
        return "NO __outline_level__"
    vc = _outline_series(df).value_counts().sort_index()
    return ", ".join([f"{k}:{int(v)}" for k, v in vc.items()])


# ----------------------------
# mapping (config-driven)
# ----------------------------

def _apply_mapping(df: pd.DataFrame, config: Dict[str, Any]) -> pd.DataFrame:
    """
    Применение mapping секции из YAML.

    Поддержка:
      mapping:
        rename: { "Колонка в отчете": "Каноническая колонка", ... }
        copy:  { "SRC": ["DST1","DST2"], ... }
        drop:  ["col_5", "Ненужная колонка", ...]

    Логика:
      1) rename — переименование существующих колонок
      2) drop — удаление колонок
      3) copy — копирование/дозаполнение целевых колонок значениями из src
         - если dst отсутствует: создаём dst = src
         - если dst существует: заполняем только пустые значения dst (не перетираем непустые)
    """
    mapping = config.get("mapping") or {}
    if not isinstance(mapping, dict) or not mapping:
        return df

    df2 = df.copy()

    # 1) rename
    rename_map = mapping.get("rename") or {}
    if isinstance(rename_map, dict) and rename_map:
        safe_rename: Dict[str, str] = {}
        for src, dst in rename_map.items():
            if not isinstance(src, str) or not isinstance(dst, str):
                continue
            if src in df2.columns and dst:
                safe_rename[src] = dst
        if safe_rename:
            df2 = df2.rename(columns=safe_rename)

    # 2) drop
    drop_cols = mapping.get("drop") or []
    if isinstance(drop_cols, list) and drop_cols:
        existing = [c for c in drop_cols if c in df2.columns]
        if existing:
            df2 = df2.drop(columns=existing)

    # 3) copy / coalesce fill
    copy_map = mapping.get("copy") or {}
    if isinstance(copy_map, dict) and copy_map:
        for src, dst_list in copy_map.items():
            if not isinstance(src, str) or src not in df2.columns:
                continue
            if isinstance(dst_list, str):
                dst_list = [dst_list]
            if not isinstance(dst_list, list) or not dst_list:
                continue

            src_series = df2[src]
            for dst in dst_list:
                if not isinstance(dst, str) or not dst:
                    continue

                if dst not in df2.columns:
                    df2[dst] = src_series
                    continue

                # dst exists -> fill only empty
                dst_series = df2[dst]
                try:
                    empty_mask = dst_series.isna() | dst_series.astype(str).str.strip().eq("")
                except Exception:
                    empty_mask = dst_series.isna()

                if empty_mask.any():
                    df2.loc[empty_mask, dst] = src_series.loc[empty_mask]

    return df2


# ----------------------------
# post-filters (config-driven)
# ----------------------------

def _compile_patterns(patterns: List[str], case_insensitive: bool) -> List[re.Pattern]:
    flags = re.IGNORECASE if case_insensitive else 0
    out: List[re.Pattern] = []
    for p in patterns:
        try:
            out.append(re.compile(p, flags=flags))
        except re.error:
            # если regex битый — не валим пайплайн, но игнорируем паттерн
            continue
    return out


def _row_matches_any_pattern(row: pd.Series, cols: List[str], compiled: List[re.Pattern]) -> bool:
    if not compiled:
        return False
    for c in cols:
        if c not in row.index:
            continue
        v = row.get(c)
        if _is_empty(v):
            continue
        s = str(v).strip()
        for rgx in compiled:
            if rgx.match(s):
                return True
    return False


def _apply_raw_filters_before_flatten(df: pd.DataFrame, config: Dict[str, Any]) -> pd.DataFrame:
    """
    Фильтры, которые надо применять ДО outline-flatten (чтобы не портить контекст).
    Сейчас используем для исключения "Итого" на outline уровне 0.
    """
    post_cfg = config.get("post_filters") or {}
    totals_cfg = post_cfg.get("exclude_totals") or {}
    if totals_cfg.get("enabled") is not True:
        return df

    apply_on = str(totals_cfg.get("apply_on", "raw")).lower()
    if apply_on not in ("raw", "both"):
        return df

    if "__outline_level__" not in df.columns:
        return df

    patterns = totals_cfg.get("patterns") or []
    if not isinstance(patterns, list) or not patterns:
        return df

    cols = totals_cfg.get("columns") or []
    if not isinstance(cols, list) or not cols:
        hierarchy = config.get("hierarchy") or {}
        levels = hierarchy.get("levels") or []
        cols = [c for c in levels if c in df.columns]

    if not cols:
        return df

    levels_filter = totals_cfg.get("outline_levels")
    if isinstance(levels_filter, list) and levels_filter:
        allowed_levels = set(int(x) for x in levels_filter)
    else:
        allowed_levels = {0}

    case_insensitive = bool(totals_cfg.get("case_insensitive", True))
    compiled = _compile_patterns(patterns, case_insensitive)

    s_level = _outline_series(df)
    mask_level = s_level.isin(list(allowed_levels))

    if not mask_level.any():
        return df

    sub = df.loc[mask_level]
    match_mask = sub.apply(lambda r: _row_matches_any_pattern(r, cols, compiled), axis=1)

    if match_mask.any():
        drop_idx = sub.index[match_mask]
        return df.drop(index=drop_idx).reset_index(drop=True)

    return df


def _apply_post_filters_after_measures(df: pd.DataFrame, config: Dict[str, Any]) -> pd.DataFrame:
    """
    Фильтры после мер/трансформаций (канонический датасет перед DQ).
    Здесь делаем: исключить строки без qty или qty == 0.
    Можно также включать exclude_totals apply_on=canonical/both.
    """
    post_cfg = config.get("post_filters") or {}
    df2 = df.copy()

    # (опционально) totals на канонике
    totals_cfg = post_cfg.get("exclude_totals") or {}
    if totals_cfg.get("enabled") is True:
        apply_on = str(totals_cfg.get("apply_on", "raw")).lower()
        if apply_on in ("canonical", "both"):
            patterns = totals_cfg.get("patterns") or []
            cols = totals_cfg.get("columns") or []
            if patterns and cols:
                case_insensitive = bool(totals_cfg.get("case_insensitive", True))
                compiled = _compile_patterns(patterns, case_insensitive)
                match_mask = df2.apply(lambda r: _row_matches_any_pattern(r, cols, compiled), axis=1)
                if match_mask.any():
                    df2 = df2.loc[~match_mask].copy()

    # qty filter
    zero_cfg = post_cfg.get("exclude_zero_qty") or {}
    if zero_cfg.get("enabled") is True:
        col = zero_cfg.get("column")
        drop_na = bool(zero_cfg.get("drop_na", True))
        drop_zero = bool(zero_cfg.get("drop_zero", True))
        if isinstance(col, str) and col in df2.columns:
            qty = pd.to_numeric(df2[col], errors="coerce")
            mask = pd.Series(True, index=df2.index)
            if drop_na:
                mask &= qty.notna()
            if drop_zero:
                mask &= (qty != 0)
            df2 = df2.loc[mask].copy()

    return df2.reset_index(drop=True)


# ----------------------------
# monthly measures
# ----------------------------

def _format_registry_period(registry_record: Dict[str, Any], measures_cfg: Dict[str, Any]) -> str:
    field = measures_cfg.get("registry_period_field", "Период")
    dt = registry_record.get(field)
    if dt is None:
        raise ValueError(f"В реестре нет поля '{field}' или оно NULL. Нельзя выбрать месяц для метрик.")
    ts = pd.to_datetime(dt, errors="coerce")
    if pd.isna(ts):
        raise ValueError(f"Не удалось распарсить дату периода из реестра: field={field}, value={dt!r}")
    fmt = measures_cfg.get("date_format", "%d.%m.%Y")
    return ts.strftime(fmt)


def _resolve_monthly_columns(
    df: pd.DataFrame,
    date_str: str,
    qty_sub: str,
    rev_sub: str,
) -> Tuple[str, str]:
    """
    Находит в df колонки месяца.
    Ожидаем склейку reader.py: '<date> | <subheader>'.
    Поддерживает fallback по частичному совпадению.
    """
    col_map = {c: _normalize_colname(c) for c in df.columns}
    norm_to_orig: Dict[str, str] = {}
    for orig, norm in col_map.items():
        norm_to_orig.setdefault(norm, orig)

    expected_qty = f"{date_str} | {qty_sub}"
    expected_rev = f"{date_str} | {rev_sub}"

    qty_col = norm_to_orig.get(expected_qty) or norm_to_orig.get(f"{date_str}|{qty_sub}")
    rev_col = norm_to_orig.get(expected_rev) or norm_to_orig.get(f"{date_str}|{rev_sub}")

    if qty_col and rev_col:
        return qty_col, rev_col

    date_low = date_str.lower()
    qty_low = qty_sub.lower()
    rev_low = rev_sub.lower()

    def find_partial(sub_low: str) -> Optional[str]:
        for norm, orig in norm_to_orig.items():
            nlow = norm.lower()
            if date_low in nlow and sub_low in nlow:
                return orig
        return None

    qty_col = qty_col or find_partial(qty_low)
    rev_col = rev_col or find_partial(rev_low)

    if qty_col and rev_col:
        return qty_col, rev_col

    cols_by_date = [c for c in col_map.values() if date_low in c.lower()][:60]
    cols_qty = [c for c in col_map.values() if qty_low in c.lower()][:60]
    cols_rev = [c for c in col_map.values() if rev_low in c.lower()][:60]

    raise KeyError(
        "Не найдены месячные колонки для периода из реестра.\n"
        f"Искали: '{expected_qty}' и '{expected_rev}'.\n"
        f"Доступные колонки (первые): {_pretty_columns(df)}\n\n"
        f"Подсказка — колонки с датой '{date_str}': {cols_by_date if cols_by_date else 'НЕ НАЙДЕНО'}\n"
        f"Подсказка — колонки с '{qty_sub}': {cols_qty if cols_qty else 'НЕ НАЙДЕНО'}\n"
        f"Подсказка — колонки с '{rev_sub}': {cols_rev if cols_rev else 'НЕ НАЙДЕНО'}\n"
        "Проверьте header_rows в YAML (обычно [10,11]) и формат склейки заголовков в reader.py."
    )


def _apply_measures_by_period(
    df: pd.DataFrame,
    measures_cfg: Dict[str, Any],
    registry_record: Dict[str, Any],
) -> pd.DataFrame:
    if measures_cfg.get("from_registry_period") is not True:
        return df

    date_str = _format_registry_period(registry_record, measures_cfg)
    qty_sub = str(measures_cfg.get("qty_subheader", "Количество"))
    rev_sub = str(measures_cfg.get("revenue_subheader", "Выручка"))

    map_cfg = measures_cfg.get("map") or {}
    qty_target = map_cfg.get("qty", "Отгрузки_УПАК.")
    rev_target = map_cfg.get("revenue", "Сумма РУБ. ОПТ (с НДС)")

    qty_col, rev_col = _resolve_monthly_columns(df, date_str, qty_sub, rev_sub)

    df2 = df.copy()
    df2[qty_target] = df2[qty_col]
    df2[rev_target] = df2[rev_col]
    return df2


# ----------------------------
# outline flatten
# ----------------------------

def _coalesce_row_values(row: pd.Series, cols: List[str]) -> Any:
    for c in cols:
        if c not in row.index:
            continue
        v = row[c]
        if not _is_empty(v):
            return v
    return None


def _infer_detail_level_by_measures(
    df: pd.DataFrame,
    measures_cfg: Dict[str, Any],
    registry_record: Dict[str, Any],
) -> Tuple[Optional[int], str]:
    """
    Выбираем detail outline level как уровень, где максимум непустых значений в месячной колонке "Количество"
    (и вторично по "Выручка").

    Возвращает (level or None, debug_text).
    """
    if measures_cfg.get("from_registry_period") is not True:
        return None, "measures.disabled"

    if "__outline_level__" not in df.columns:
        return None, "no.__outline_level__"

    date_str = _format_registry_period(registry_record, measures_cfg)
    qty_sub = str(measures_cfg.get("qty_subheader", "Количество"))
    rev_sub = str(measures_cfg.get("revenue_subheader", "Выручка"))

    try:
        qty_col, rev_col = _resolve_monthly_columns(df, date_str, qty_sub, rev_sub)
    except Exception as e:
        return None, f"cannot.resolve.monthly.columns: {e}"

    s_level = _outline_series(df)
    s_qty = df[qty_col]
    s_rev = df[rev_col]

    def non_empty(series: pd.Series) -> pd.Series:
        return ~series.apply(_is_empty)

    mask_qty = non_empty(s_qty)
    mask_rev = non_empty(s_rev)

    stats = []
    for lvl in sorted(set(s_level.tolist())):
        if lvl < 0:
            continue
        m = (s_level == lvl)
        qty_cnt = int((m & mask_qty).sum())
        rev_cnt = int((m & mask_rev).sum())
        total = int(m.sum())
        stats.append((lvl, qty_cnt, rev_cnt, total))

    if not stats:
        return None, "no.levels"

    stats_sorted = sorted(stats, key=lambda x: (x[1], x[2], x[3]), reverse=True)
    best = stats_sorted[0][0]

    debug = " | ".join([f"lvl={lvl}:qty={q},rev={r},rows={t}" for (lvl, q, r, t) in stats_sorted[:8]])
    return best, f"by_measures({date_str}) best={best}; top: {debug}"


def _infer_detail_level_simple(df: pd.DataFrame) -> Optional[int]:
    s = _outline_series(df)
    m = int(s.max()) if len(s) else 0
    return m if m > 0 else None


def _flatten_by_outline_to_canonical(
    df: pd.DataFrame,
    hierarchy: Dict[str, Any],
    measures_cfg: Dict[str, Any],
    registry_record: Dict[str, Any],
) -> pd.DataFrame:
    if "__outline_level__" not in df.columns:
        raise ValueError(
            "В df нет __outline_level__. Проверьте YAML hierarchy.use_outline=true и что reader.py добавляет __outline_level__."
        )

    levels = hierarchy.get("levels") or []
    if not isinstance(levels, list) or not levels:
        raise ValueError("hierarchy.levels должен быть непустым списком")

    level_to_canonical = hierarchy.get("level_to_canonical") or {}
    if not isinstance(level_to_canonical, dict) or not level_to_canonical:
        raise ValueError("hierarchy.level_to_canonical должен быть dict, например {0:'...',1:'...'}")

    auto_detail = bool(hierarchy.get("auto_detail_level", False))
    detail_lvl_cfg = hierarchy.get("detail_outline_level", None)

    detail_lvl: Optional[int] = None
    debug_choice = ""

    if auto_detail:
        detail_lvl, debug_choice = _infer_detail_level_by_measures(df, measures_cfg, registry_record)
        if detail_lvl is None:
            detail_lvl = _infer_detail_level_simple(df)
            debug_choice = debug_choice + f" ; fallback=max -> {detail_lvl}"
        if detail_lvl is None:
            raise ValueError(
                "Outline levels не обнаружены (все 0/None). "
                f"Histogram: {_outline_histogram(df)}"
            )
    else:
        if detail_lvl_cfg is None:
            raise ValueError("detail_outline_level не задан и auto_detail_level выключен")
        detail_lvl = int(detail_lvl_cfg)
        debug_choice = f"fixed={detail_lvl}"

    level_cols_present = [c for c in levels if c in df.columns]
    if not level_cols_present:
        raise ValueError(
            f"Не найдены уровневые колонки из hierarchy.levels в df. "
            f"Ожидали: {levels}. Факт: {_pretty_columns(df)}"
        )

    df_sorted = df.sort_values(by="__excel_row__", kind="stable") if "__excel_row__" in df.columns else df

    ctx_by_level: Dict[int, Any] = {}
    out_rows: List[Dict[str, Any]] = []

    for _, row in df_sorted.iterrows():
        lvl = row.get("__outline_level__")
        lvl = 0 if lvl is None or (isinstance(lvl, float) and pd.isna(lvl)) else int(lvl)

        node_value = _coalesce_row_values(row, level_cols_present)

        # контекст копим для всех уровней < detail, включая 0
        if lvl < detail_lvl:
            ctx_by_level[lvl] = node_value
            for k in list(ctx_by_level.keys()):
                if k > lvl:
                    del ctx_by_level[k]
            continue

        if lvl == detail_lvl:
            rec = row.to_dict()

            for k_raw, target_col in level_to_canonical.items():
                try:
                    k = int(k_raw)
                except Exception:
                    continue

                if k < detail_lvl:
                    val = ctx_by_level.get(k)
                    if target_col and (target_col not in rec or _is_empty(rec.get(target_col))):
                        rec[target_col] = val
                elif k == detail_lvl:
                    if target_col and (target_col not in rec or _is_empty(rec.get(target_col))):
                        rec[target_col] = node_value

            out_rows.append(rec)

    if not out_rows:
        hist = _outline_histogram(df)
        raise ValueError(
            "Outline flatten не вернул ни одной строки.\n"
            f"detail_outline_level={detail_lvl} ({debug_choice})\n"
            f"Histogram(__outline_level__): {hist}\n"
            "Возможные причины:\n"
            "- неверный detail_outline_level\n"
            "- outline не сохранился при конвертации\n"
            "- openpyxl не видит outlineLevel (все уровни 0)\n"
        )

    return pd.DataFrame(out_rows)


# ----------------------------
# main entry
# ----------------------------

def transform_dataframe(
    df: pd.DataFrame,
    config: Dict[str, Any],
    registry_record: Dict[str, Any],
) -> pd.DataFrame:

    transforms: Dict[str, List[str]] = (config.get("transforms", {}) or {})
    meta_fill: Dict[str, str] = (config.get("meta_fill", {}) or {})
    hierarchy: Dict[str, Any] = (config.get("hierarchy", {}) or {})
    measures_cfg: Dict[str, Any] = (config.get("measures", {}) or {})

    # A) raw filters that must run BEFORE flatten (to avoid poisoning outline context)
    df_in = _apply_raw_filters_before_flatten(df, config)

    # A1) mapping (rename/copy/drop) before flatten/measures
    df_in = _apply_mapping(df_in, config)

    # 0) outline flatten -> detail строки + канонический контекст
    if hierarchy.get("use_outline") is True:
        df2 = _flatten_by_outline_to_canonical(df_in, hierarchy, measures_cfg, registry_record)
    else:
        df2 = df_in.copy()

    # 1) подтянуть меры месяца из реестра (заполнит Отгрузки_УПАК. и Сумма РУБ. ОПТ (с НДС))
    df2 = _apply_measures_by_period(df2, measures_cfg, registry_record)

    # 2) transforms (после мер)
    for col, ops in transforms.items():
        if col not in df2.columns:
            continue
        for op in ops:
            func = TRANSFORM_REGISTRY.get(op)
            if func:
                df2[col] = df2[col].apply(func)

    # B) post-filters after measures/transforms, before meta_fill/DQ
    df2 = _apply_post_filters_after_measures(df2, config)

    # 3) meta_fill
    for target_col, template in meta_fill.items():
        value = str(template)
        for key, val in registry_record.items():
            placeholder = "{" + str(key) + "}"
            if placeholder in value:
                value = value.replace(placeholder, "" if val is None else str(val))
        df2[target_col] = value

    # 4) итоговые колонки
    out_cols: List[str] = []

    level_to_canonical = hierarchy.get("level_to_canonical") or {}
    if isinstance(level_to_canonical, dict):
        for _, v in level_to_canonical.items():
            if v and v not in out_cols:
                out_cols.append(v)

    if measures_cfg.get("from_registry_period") is True:
        map_cfg = measures_cfg.get("map") or {}
        qty_target = map_cfg.get("qty", "Отгрузки_УПАК.")
        rev_target = map_cfg.get("revenue", "Сумма РУБ. ОПТ (с НДС)")
        for c in [qty_target, rev_target]:
            if c and c not in out_cols:
                out_cols.append(c)

    # FIX: всегда включаем колонки, объявленные обязательными в DQ.
    # Это критично для плоских отчётов (use_outline=false, measures отключены),
    # где метрики формируются через mapping.rename и иначе могли быть "срезаны"
    # при возврате df2[out_cols].
    dq_cfg = config.get("dq") or {}
    req_cols = dq_cfg.get("required_columns") or []
    if isinstance(req_cols, list):
        for c in req_cols:
            if isinstance(c, str) and c and c not in out_cols:
                out_cols.append(c)

    for c in meta_fill.keys():
        if c and c not in out_cols:
            out_cols.append(c)

    # ВАЖНО:
    # Раньше мы "добавляли" отсутствующие колонки как None и потом отдавали df2[out_cols].
    # Это маскировало реальные проблемы конфигов:
    # - DQ видел колонку, но в ней все NULL -> получали error_rate=1.0 без явной причины
    # Вместо этого:
    # - НЕ создаём отсутствующие колонки искусственно
    # - Возвращаем только реально присутствующие колонки из out_cols (meta_fill уже созданы выше)
    # Тогда DQ корректно вернёт причину "Missing required column: <col>" если колонка не сформирована.
    present_cols = [c for c in out_cols if c in df2.columns]
    return df2[present_cols].copy()
