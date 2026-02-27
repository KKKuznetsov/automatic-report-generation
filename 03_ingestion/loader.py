# -*- coding: utf-8 -*-
"""
loader.py — выполнение SQL-запроса реестра файлов из 1С (MS SQL) и преобразование результата в модели.

SQL хранится в:
03_ingestion/sql/get_files_from_1c.sql
"""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from .db import make_connection
from .models import SupplierFileRecord


def _resolve_project_root() -> Path:
    # loader.py лежит в ...\Обработка\03_ingestion\loader.py
    return Path(__file__).resolve().parents[1]


def read_sql_file(sql_path: Optional[str] = None) -> str:
    """
    Читает SQL из файла.
    """
    if sql_path is None:
        root = _resolve_project_root()
        sql_file = root / "03_ingestion" / "sql" / "get_files_from_1c.sql"
    else:
        sql_file = Path(sql_path)

    if not sql_file.exists():
        raise FileNotFoundError(f"SQL файл не найден: {sql_file}")

    sql = sql_file.read_text(encoding="utf-8-sig")  # utf-8-sig на случай BOM
    if not sql.strip():
        raise ValueError(f"SQL файл пустой: {sql_file}")
    return sql


def _rows_to_records(columns: Sequence[str], rows: Sequence[Tuple]) -> List[SupplierFileRecord]:
    """
    Преобразует raw rows в список SupplierFileRecord.
    Ожидаются колонки строго как в SELECT из SQL.
    """
    colset = set(columns)

    # Важно: имена здесь должны 1-в-1 совпадать с алиасами в get_files_from_1c.sql
    required = [
        "ДатаСоздания",
        "Код",
        "ФайлПоставщикаДанных",
        "СтатусОбработки",
        "СтатусДанных",  # NEW — добавлено в SQL
        "ДатаСтатуса",
        "ПоставщикДанных",

        # NEW (v1 27.02.2026)
        "ПоставщикДанныхКод",
        "ПоставщикДанныхТип",
        "ОтветственныйЗаФайлИмпорта",

        "ПериодОтчета",
        "ВидДокумента",
        "Период",
        "Комментарий",
        "ПапкаДляФайлаИмпорта",
        "Предупреждение",
    ]

    missing = [c for c in required if c not in colset]
    if missing:
        raise ValueError(
            "Результат SQL не содержит ожидаемые колонки: "
            + ", ".join(missing)
            + ". Проверьте SELECT в get_files_from_1c.sql."
        )

    idx = {name: columns.index(name) for name in required}

    out: List[SupplierFileRecord] = []
    for r in rows:
        out.append(
            SupplierFileRecord(
                ДатаСоздания=_as_datetime(r[idx["ДатаСоздания"]]),
                Код=_as_int(r[idx["Код"]]),
                ФайлПоставщикаДанных=_as_str(r[idx["ФайлПоставщикаДанных"]]),

                СтатусОбработки=_as_str(r[idx["СтатусОбработки"]]),
                СтатусДанных=_as_str(r[idx["СтатусДанных"]]),  # NEW

                ДатаСтатуса=_as_datetime(r[idx["ДатаСтатуса"]]),
                ПоставщикДанных=_as_str(r[idx["ПоставщикДанных"]]),

                # NEW (v1 27.02.2026)
                ПоставщикДанныхКод=_as_str(r[idx["ПоставщикДанныхКод"]]),
                ПоставщикДанныхТип=_as_str(r[idx["ПоставщикДанныхТип"]]),
                ОтветственныйЗаФайлИмпорта=_as_str(r[idx["ОтветственныйЗаФайлИмпорта"]]),

                ПериодОтчета=_as_str(r[idx["ПериодОтчета"]]),
                ВидДокумента=_as_str(r[idx["ВидДокумента"]]),
                Период=_as_date(r[idx["Период"]]),
                Комментарий=_as_str(r[idx["Комментарий"]]),
                ПапкаДляФайлаИмпорта=_as_str(r[idx["ПапкаДляФайлаИмпорта"]]),
                Предупреждение=_as_str(r[idx["Предупреждение"]]),
            )
        )
    return out


def fetch_supplier_files(
    sql_path: Optional[str] = None,
    env_path: Optional[str] = None,
    timeout_sec: int = 120,
) -> List[SupplierFileRecord]:
    """
    Выполняет SQL-запрос (как есть, из файла) и возвращает список записей SupplierFileRecord.

    Примечание:
    - Ваш SQL сейчас содержит DECLARE и другие конструкты, поэтому параметризация на стороне Python не применяется.
    """
    sql = read_sql_file(sql_path=sql_path)

    conn = make_connection(env_path=env_path)
    try:
        # В некоторых сборках pyodbc нет cursor.timeout, зато бывает connection.timeout.
        # Ставим аккуратно, если поддерживается.
        try:
            if hasattr(conn, "timeout"):
                conn.timeout = int(timeout_sec)  # type: ignore[attr-defined]
        except Exception:
            pass

        cur = conn.cursor()
        cur.execute(sql)
        rows = cur.fetchall()

        columns = [d[0] for d in cur.description] if cur.description else []
        return _rows_to_records(columns, rows)
    finally:
        try:
            conn.close()
        except Exception:
            pass


# --- helpers cast ---

def _as_str(v) -> Optional[str]:
    if v is None:
        return None
    s = str(v)
    return s if s != "" else None


def _as_int(v) -> Optional[int]:
    if v is None:
        return None
    try:
        return int(v)
    except Exception:
        return None


def _as_datetime(v) -> Optional[datetime]:
    if v is None:
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    try:
        return datetime.fromisoformat(str(v))
    except Exception:
        return None


def _as_date(v) -> Optional[date]:
    if v is None:
        return None
    if isinstance(v, date) and not isinstance(v, datetime):
        return v
    if isinstance(v, datetime):
        return v.date()
    try:
        return date.fromisoformat(str(v)[:10])
    except Exception:
        return None
