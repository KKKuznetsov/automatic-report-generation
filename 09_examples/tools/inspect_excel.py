# -*- coding: utf-8 -*-
"""
inspect_excel.py — утилита для "снятия" структуры Excel-файла поставщика.

Печатает:
- список листов
- первые N строк и M колонок (сырые значения)
- эвристику "похоже на заголовок" (включая multi-header)
- кандидаты header_rows (1-based)
- кандидаты "левых колонок" (где Склад/Клиент/Адрес/Номенклатура)

Запуск (пример):
  python inspect_excel.py --file "\\Rncs02\\ftp\\...\\выгрузка завиток 4ый квартал.xls" --rows 30 --cols 15
  python inspect_excel.py --file "...xlsx" --sheet "Лист1" --rows 40 --cols 20
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pandas as pd


LEFT_KEYWORDS = [
    "Склад",
    "Клиент",
    "Адрес",
    "Адрес доставки",
    "Заказ клиента",
    "Реализация",
    "Номенклатура",
]

# Для multi-header (месяцы/даты/Итого)
TOP_HEADER_HINTS = [
    "Итого",
]


def norm_str(x: Any) -> str:
    if x is None:
        return ""
    s = str(x)
    s = s.replace("\n", " ").replace("\r", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def try_read_excel_raw(path: str, sheet_name: str | int, nrows: int, ncols: int) -> pd.DataFrame:
    """
    Читает Excel "сыро" (без заголовков), чтобы увидеть реальные строки.
    Для .xls потребуется xlrd (старая версия, совместимая с .xls).
    Для .xlsx обычно работает openpyxl.
    """
    p = Path(path)
    ext = p.suffix.lower()

    engine = None
    if ext == ".xls":
        engine = "xlrd"  # потребуется xlrd<2.0 или совместимая сборка для .xls
    elif ext == ".xlsx":
        engine = "openpyxl"
    else:
        # пусть pandas попробует сам
        engine = None

    df = pd.read_excel(
        path,
        sheet_name=sheet_name,
        header=None,
        nrows=nrows,
        engine=engine,
    )

    # ограничим число колонок
    if df.shape[1] > ncols:
        df = df.iloc[:, :ncols]
    return df


def list_sheets(path: str) -> List[str]:
    p = Path(path)
    ext = p.suffix.lower()

    engine = None
    if ext == ".xls":
        engine = "xlrd"
    elif ext == ".xlsx":
        engine = "openpyxl"

    xls = pd.ExcelFile(path, engine=engine)
    return list(xls.sheet_names)


def score_row_as_header(row_values: Sequence[Any]) -> Dict[str, Any]:
    """
    Эвристика: строка похожа на заголовок, если:
    - много текстовых значений
    - встречаются ключевые слова "Склад/Клиент/Номенклатура"
    - мало чистых чисел
    """
    vals = [norm_str(v) for v in row_values]
    non_empty = [v for v in vals if v]
    if not non_empty:
        return {"score": 0, "hits": [], "non_empty": 0, "text": 0, "num": 0}

    text_cnt = 0
    num_cnt = 0
    hits: List[str] = []

    for v in non_empty:
        # число?
        if re.fullmatch(r"[-+]?\d+([.,]\d+)?", v):
            num_cnt += 1
        else:
            text_cnt += 1

        for kw in LEFT_KEYWORDS + TOP_HEADER_HINTS:
            if kw.lower() in v.lower():
                hits.append(kw)

    # базовый скоринг
    score = 0
    score += min(text_cnt, 10)  # текст важен
    score -= min(num_cnt, 10)   # числа в заголовке реже
    score += 5 * len(set(hits)) # ключевые слова

    # дополнительный бонус: если есть "Количество/Выручка"
    if any("колич" in v.lower() for v in non_empty):
        score += 3
    if any("выруч" in v.lower() for v in non_empty):
        score += 3

    return {"score": score, "hits": sorted(set(hits)), "non_empty": len(non_empty), "text": text_cnt, "num": num_cnt}


def detect_header_candidates(df: pd.DataFrame, top_k: int = 8) -> List[Tuple[int, Dict[str, Any]]]:
    candidates: List[Tuple[int, Dict[str, Any]]] = []
    for i in range(df.shape[0]):
        info = score_row_as_header(df.iloc[i, :].tolist())
        if info["score"] > 0:
            candidates.append((i, info))
    candidates.sort(key=lambda x: x[1]["score"], reverse=True)
    return candidates[:top_k]


def detect_left_columns(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Ищем, в каких колонках чаще встречаются 'Склад/Клиент/Номенклатура' в верхних строках.
    Возвращаем вероятные индексы колонок и примеры значений.
    """
    max_scan_rows = min(df.shape[0], 50)
    max_scan_cols = df.shape[1]

    hits_by_col = {c: 0 for c in range(max_scan_cols)}
    examples_by_col: Dict[int, List[str]] = {c: [] for c in range(max_scan_cols)}

    for r in range(max_scan_rows):
        for c in range(max_scan_cols):
            v = norm_str(df.iat[r, c])
            if not v:
                continue
            for kw in LEFT_KEYWORDS:
                if kw.lower() in v.lower():
                    hits_by_col[c] += 1
                    if len(examples_by_col[c]) < 5:
                        examples_by_col[c].append(v)
                    break

    best = sorted(hits_by_col.items(), key=lambda x: x[1], reverse=True)
    best = [(c, cnt) for c, cnt in best if cnt > 0][:6]
    return {"best": best, "examples": {c: examples_by_col[c] for c, _ in best}}


def print_df_preview(df: pd.DataFrame) -> None:
    # Печатаем компактно: индексы строк/колонок + значения
    # Чтобы не было гигантских отступов, ограничим ширину строк.
    pd.set_option("display.width", 200)
    pd.set_option("display.max_colwidth", 40)

    # заменим NaN на пустое
    out = df.copy()
    out = out.fillna("")
    # нормализуем строки
    for c in out.columns:
        out[c] = out[c].map(norm_str)
    print(out.to_string(index=True, header=True))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", required=True, help="Путь к Excel (.xls/.xlsx)")
    ap.add_argument("--sheet", default=None, help="Имя листа (если не задано — покажем все листы и возьмем первый)")
    ap.add_argument("--rows", type=int, default=30, help="Сколько первых строк показать")
    ap.add_argument("--cols", type=int, default=15, help="Сколько первых колонок показать")
    args = ap.parse_args()

    file_path = args.file

    if not Path(file_path).exists():
        print(f"[ERR] Файл не найден: {file_path}")
        return 2

    # 1) листы
    try:
        sheets = list_sheets(file_path)
    except Exception as e:
        print("[ERR] Не удалось прочитать список листов. Возможно, нет нужного движка.")
        print(f"Причина: {e}")
        print("Подсказка: для .xls обычно нужен пакет xlrd (совместимый с .xls).")
        return 3

    print("\n=== SHEETS ===")
    for i, s in enumerate(sheets, 1):
        print(f"{i}. {s}")

    sheet = args.sheet or (sheets[0] if sheets else None)
    if sheet is None:
        print("[ERR] В файле нет листов.")
        return 4

    print(f"\n=== USING SHEET ===\n{sheet}")

    # 2) сырой preview
    try:
        df = try_read_excel_raw(file_path, sheet, nrows=args.rows, ncols=args.cols)
    except Exception as e:
        print("[ERR] Не удалось прочитать preview листа.")
        print(f"Причина: {e}")
        return 5

    print("\n=== PREVIEW (raw, header=None) ===")
    print_df_preview(df)

    # 3) кандидаты заголовка
    print("\n=== HEADER CANDIDATES (row index is 0-based; row_no is 1-based Excel row) ===")
    candidates = detect_header_candidates(df, top_k=10)
    if not candidates:
        print("Кандидаты не найдены (по эвристике).")
    else:
        for idx0, info in candidates:
            print(
                f"row_index={idx0:>2} (row_no={idx0+1:>2}) "
                f"score={info['score']:>3} "
                f"non_empty={info['non_empty']:>2} text={info['text']:>2} num={info['num']:>2} "
                f"hits={info['hits']}"
            )
            # печатаем саму строку (первые cols)
            row_vals = [norm_str(v) for v in df.iloc[idx0, :].tolist()]
            print("  values:", " | ".join([v if v else "∅" for v in row_vals]))

    # 4) поиск "левых колонок"
    print("\n=== LEFT COLUMNS CANDIDATES (0-based col index) ===")
    left = detect_left_columns(df)
    if not left["best"]:
        print("Кандидаты не найдены.")
    else:
        for col_idx, cnt in left["best"]:
            print(f"col_index={col_idx} hits={cnt} examples={left['examples'].get(col_idx)}")

    print("\n=== NEXT ACTIONS ===")
    print("1) Уточнить sheet_name (если нужен другой лист)")
    print("2) Зафиксировать header_rows:")
    print("   - если multi-header (как в отчете 1С): обычно это 2 строки подряд (например 9 и 10)")
    print("3) Зафиксировать 'левые' колонки и уровни иерархии (Склад/Клиент/Адрес/Номенклатура)")
    print("4) После этого обновить YAML конфиг (sheet_name, header_rows, mapping).")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
