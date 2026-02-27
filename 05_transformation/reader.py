from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd


# =============================================================================
# Helpers: normalization
# =============================================================================

def _norm_str(x: Any) -> str:
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    s = str(x)
    s = s.replace("\n", " ").replace("\r", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _norm_col(s: Any) -> str:
    return " ".join(str(s).replace("\n", " ").replace("\r", " ").split()).strip().lower()


# =============================================================================
# Excel read helpers
# =============================================================================

def _detect_engine(file_path: str) -> Optional[str]:
    ext = Path(file_path).suffix.lower()
    if ext == ".xls":
        return "xlrd"
    if ext == ".xlsx":
        return "openpyxl"
    return None


def _list_sheets(file_path: str, engine: Optional[str]) -> List[str]:
    xf = pd.ExcelFile(file_path, engine=engine)
    return list(xf.sheet_names)


def _score_sheet_preview(df: pd.DataFrame) -> int:
    keywords = ["склад", "клиент", "номенклатура", "итого", "выручка", "количество", "адрес"]
    score = 0
    scan_rows = min(25, df.shape[0])
    scan_cols = min(12, df.shape[1])
    for r in range(scan_rows):
        for c in range(scan_cols):
            v = _norm_str(df.iat[r, c]).lower()
            if not v:
                continue
            for kw in keywords:
                if kw in v:
                    score += 2
    return score


def _read_excel_raw(file_path: str, sheet_name: Any) -> Tuple[pd.DataFrame, str]:
    """
    Читает Excel "сыро" (header=None) и возвращает (df, used_sheet_name).
    Автоподбор листа, если sheet_name не найден.
    """
    engine = _detect_engine(file_path)
    sheets = _list_sheets(file_path, engine=engine)
    if not sheets:
        raise ValueError("В Excel-файле не найдено ни одного листа")

    if sheet_name is None:
        used = sheets[0]
        df = pd.read_excel(file_path, sheet_name=used, header=None, engine=engine)
        return df, used

    if isinstance(sheet_name, int):
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine=engine)
        used = sheets[sheet_name] if 0 <= sheet_name < len(sheets) else str(sheet_name)
        return df, used

    if isinstance(sheet_name, str):
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine=engine)
            return df, sheet_name
        except ValueError:
            best_sheet = None
            best_score = -1
            for s in sheets:
                try:
                    preview = pd.read_excel(file_path, sheet_name=s, header=None, nrows=30, engine=engine)
                except Exception:
                    continue
                sc = _score_sheet_preview(preview)
                if sc > best_score:
                    best_score = sc
                    best_sheet = s
            if best_sheet is None:
                best_sheet = sheets[0]
            df = pd.read_excel(file_path, sheet_name=best_sheet, header=None, engine=engine)
            return df, best_sheet

    used = sheets[0]
    df = pd.read_excel(file_path, sheet_name=used, header=None, engine=engine)
    return df, used


# =============================================================================
# Outline read (xlsx)
# =============================================================================

def _get_outline_info_xlsx(file_path: str, sheet_name: str, max_row: int) -> Dict[int, Tuple[int, bool]]:
    """
    dict: excel_row_1based -> (outline_level:int, hidden:bool)
    Только для .xlsx.

    ВАЖНО: здесь мы возвращаем outlineLevel как есть (0..N).
    В твоём файле уровень 0 — это как раз "Склад".
    """
    from openpyxl import load_workbook  # type: ignore

    wb = load_workbook(file_path, read_only=False, data_only=True)
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb[wb.sheetnames[0]]

    out: Dict[int, Tuple[int, bool]] = {}
    for r in range(1, max_row + 1):
        rd = ws.row_dimensions[r]
        level = int(getattr(rd, "outlineLevel", 0) or 0)
        hidden = bool(getattr(rd, "hidden", False) or False)
        out[r] = (level, hidden)

    try:
        wb.close()
    except Exception:
        pass
    return out


# =============================================================================
# Multi-header
# =============================================================================

def _ffill_row(vals: List[str]) -> List[str]:
    out: List[str] = []
    last = ""
    for v in vals:
        if v:
            last = v
            out.append(v)
        else:
            out.append(last)
    return out


def _make_multi_headers(raw: pd.DataFrame, header_rows_1based: List[int]) -> List[str]:
    idxs = [r - 1 for r in header_rows_1based]
    hdr = raw.iloc[idxs, :].copy()

    # dtype object, чтобы не было предупреждений при присвоении строк
    hdr = hdr.astype(object)

    for r in range(hdr.shape[0]):
        hdr.iloc[r, :] = [_norm_str(v) for v in hdr.iloc[r, :].tolist()]

    # forward-fill верхнюю строку заголовка (обычно даты)
    first = _ffill_row(hdr.iloc[0, :].tolist())
    hdr.iloc[0, :] = first

    cols: List[str] = []
    for c in range(hdr.shape[1]):
        parts: List[str] = []
        for r in range(hdr.shape[0]):
            v = _norm_str(hdr.iat[r, c])
            if v and (not parts or v != parts[-1]):
                parts.append(v)
        name = " | ".join(parts).strip()
        cols.append(name)

    cols = [col if col else f"col_{i}" for i, col in enumerate(cols)]
    return cols


# =============================================================================
# Data cleaning helpers
# =============================================================================

def _apply_string_normalization(df: pd.DataFrame) -> pd.DataFrame:
    """
    Нормализация строковых значений.
    Важно: в df могут быть дубликаты названий колонок,
    поэтому работаем по позиции (iloc), а не через df[col].
    """
    out = df.copy()
    ncols = out.shape[1]
    for i in range(ncols):
        s = out.iloc[:, i]
        if getattr(s, "dtype", None) == "object":
            out.iloc[:, i] = s.map(_norm_str)
    return out


def _drop_service_rows_1c(df: pd.DataFrame, left_cols: List[str]) -> pd.DataFrame:
    """
    Лёгкая очистка "служебных" строк 1С, которые иногда попадают как элементы иерархии.
    """
    if not left_cols:
        return df

    service_markers = {"клиент", "заказ клиента / реализация.адрес доставки", "номенклатура"}
    right_cols = [c for c in df.columns if c not in left_cols and c not in ["__excel_row__", "__outline_level__", "__is_hidden__"]]

    def is_service_row(row: pd.Series) -> bool:
        v = _norm_str(row.get(left_cols[0], "")).lower()
        if v in service_markers:
            non_empty_right = 0
            for rc in right_cols[:10]:
                if _norm_str(row.get(rc, "")):
                    non_empty_right += 1
            return non_empty_right <= 1
        return False

    mask = df.apply(is_service_row, axis=1)
    return df.loc[~mask].reset_index(drop=True)


# =============================================================================
# Left hierarchy columns naming
# =============================================================================

def _rename_left_columns_semantic(
    df: pd.DataFrame,
    left_cols_cfg: List[str],
    search_first_n: int = 12,
) -> pd.DataFrame:
    """
    Переименование "левых" колонок уровней иерархии:
    - пытаемся сопоставить по (1) точному совпадению имени, (2) частичному,
    - если не удалось найти все — fallback: позиционное присваивание первых N колонок после __excel_row__.

    Устойчиво к смещениям/дубликатам multi-header.
    """
    if not left_cols_cfg:
        return df

    cols = list(df.columns)
    base_idx = 1 if cols and cols[0] == "__excel_row__" else 0

    data_cols = cols[base_idx:]
    window = data_cols[: max(0, int(search_first_n))]

    used: set[str] = set()
    rename_map: Dict[str, str] = {}

    # exact match
    for target in left_cols_cfg:
        t = _norm_col(target)
        found = None
        for c in window:
            if c in used:
                continue
            if _norm_col(c) == t:
                found = c
                break
        if found is not None:
            used.add(found)
            rename_map[found] = target

    # partial match
    for target in left_cols_cfg:
        if target in rename_map.values():
            continue
        t = _norm_col(target)
        found = None
        for c in window:
            if c in used:
                continue
            if t in _norm_col(c):
                found = c
                break
        if found is not None:
            used.add(found)
            rename_map[found] = target

    if len(rename_map) == len(left_cols_cfg):
        return df.rename(columns=rename_map)

    # fallback: positional rename
    n = len(left_cols_cfg)
    new_cols = list(df.columns)
    for i in range(n):
        pos = base_idx + i
        if pos < len(new_cols):
            new_cols[pos] = left_cols_cfg[i]
    df2 = df.copy()
    df2.columns = new_cols
    return df2


def _split_single_left_column_by_outline(df: pd.DataFrame, left_levels: List[str]) -> pd.DataFrame:
    """
    Кейс 1С: все значения иерархии лежат в одной левой колонке (обычно levels[0]),
    а остальные level-колонки пустые.

    Раскладываем по __outline_level__ так:
      outline_level == 0 -> left_levels[0]   (в твоём отчёте это "Склад")
      outline_level == 1 -> left_levels[1]
      outline_level == 2 -> left_levels[2]
      outline_level == 3 -> left_levels[3]
      ...

    Делается только если дополнительные колонки почти пустые.
    """
    if "__outline_level__" not in df.columns or not left_levels:
        return df

    base = left_levels[0]
    if base not in df.columns:
        return df

    total = len(df)
    if total == 0:
        return df

    # Проверяем, что остальные "левые" колонки почти пустые
    emptiness: List[float] = []
    for c in left_levels[1:]:
        if c in df.columns:
            ser = df[c]
            empty_ratio = (ser.isna() | ser.fillna("").astype(str).str.strip().eq("")).mean()
            emptiness.append(float(empty_ratio))
        else:
            emptiness.append(1.0)

    # Если хотя бы одна из дополнительных колонок НЕ пустая (меньше 95% пустоты) — не трогаем
    if emptiness and min(emptiness) < 0.95:
        return df

    src = df[base].copy()

    # Очищаем все level-колонки
    for c in left_levels:
        if c in df.columns:
            df[c] = pd.NA

    # 0-й уровень -> levels[0]
    mask0 = df["__outline_level__"] == 0
    if mask0.any() and left_levels[0] in df.columns:
        df.loc[mask0, left_levels[0]] = src.loc[mask0]

    # 1.. -> levels[1..]
    for i, col in enumerate(left_levels[1:], start=1):
        mask = df["__outline_level__"] == i
        if mask.any() and col in df.columns:
            df.loc[mask, col] = src.loc[mask]

    return df


# =============================================================================
# Public API
# =============================================================================

def read_excel_file(file_path: str, config: Dict[str, Any]) -> pd.DataFrame:
    """
    Reader по конфигу:
      - читает лист как raw
      - строит header (single или multi)
      - добавляет __excel_row__
      - нормализует строки
      - переименовывает левые уровни иерархии
      - добавляет __outline_level__/__is_hidden__ для xlsx
      - если иерархия "одной колонкой" — раскладывает её по уровням через outline (с поддержкой level=0)
    """
    input_cfg = config.get("input", {})
    sheet_name = input_cfg.get("sheet_name", None)

    header_row = input_cfg.get("header_row")
    header_rows = input_cfg.get("header_rows")

    # 1) read raw + used sheet
    raw, used_sheet = _read_excel_raw(file_path, sheet_name)

    if isinstance(sheet_name, str) and sheet_name != used_sheet:
        print(f"[WARN] sheet_name='{sheet_name}' не найден. Используем лист: '{used_sheet}'")

    # 2) определить диапазон данных и excel row номера
    if header_rows:
        data_start_0based = max(header_rows)  # 1-based строка, после которой начинаются данные
        df = raw.iloc[data_start_0based:, :].copy()
        df.columns = _make_multi_headers(raw, header_rows)
        excel_rows = list(range(data_start_0based + 1, raw.shape[0] + 1))  # 1-based
    elif header_row:
        idx = header_row - 1
        cols = [_norm_str(v) for v in raw.iloc[idx, :].tolist()]
        cols = [c if c else f"col_{i}" for i, c in enumerate(cols)]
        df = raw.iloc[idx + 1:, :].copy()
        df.columns = cols
        excel_rows = list(range((idx + 1) + 1, raw.shape[0] + 1))
    else:
        df = raw.copy()
        df.columns = [f"col_{i}" for i in range(df.shape[1])]
        excel_rows = list(range(1, raw.shape[0] + 1))

    # служебный столбец: связь DF строки с исходной строкой Excel
    df.insert(0, "__excel_row__", excel_rows[: len(df)])

    # 3) normalize strings (устойчиво к дублям колонок)
    df = _apply_string_normalization(df)

    # 4) rename left hierarchy levels + drop service rows
    hierarchy = config.get("hierarchy") or {}
    left_cols_cfg = hierarchy.get("levels")

    if isinstance(left_cols_cfg, list) and left_cols_cfg:
        df = _rename_left_columns_semantic(df, left_cols_cfg, search_first_n=12)
        df = _drop_service_rows_1c(df, left_cols_cfg)

    # 5) drop completely empty rows
    df = df.dropna(how="all").reset_index(drop=True)

    # 6) outline info (xlsx only) -> attach by __excel_row__
    ext = Path(file_path).suffix.lower()
    if ext == ".xlsx" and hierarchy.get("use_outline") is True:
        outline_map = _get_outline_info_xlsx(file_path, used_sheet, max_row=raw.shape[0])
        levels: List[int] = []
        hiddens: List[bool] = []
        for r in df["__excel_row__"].tolist():
            lvl, hid = outline_map.get(int(r), (0, False))
            levels.append(int(lvl))
            hiddens.append(bool(hid))
        df["__outline_level__"] = levels
        df["__is_hidden__"] = hiddens
    else:
        df["__outline_level__"] = None
        df["__is_hidden__"] = False

    # 7) NEW: 1C case — hierarchy values live in a single left column; split by outline (0..N)
    if hierarchy.get("use_outline") is True and isinstance(left_cols_cfg, list) and left_cols_cfg:
        df = _split_single_left_column_by_outline(df, left_cols_cfg)

    return df
