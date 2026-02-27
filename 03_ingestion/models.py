# -*- coding: utf-8 -*-
"""
models.py — модели данных для слоя ingestion (получение реестра файлов из 1С через SQL).
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from typing import Optional


@dataclass(frozen=True)
class SupplierFileRecord:
    """
    Одна строка реестра файлов, возвращаемого SQL-запросом из 1С (MS SQL).

    Поля соответствуют SELECT в get_files_from_1c.sql.
    Имена полей должны совпадать с алиасами колонок в SQL (1-в-1).
    """

    ДатаСоздания: Optional[datetime]
    Код: Optional[int]
    ФайлПоставщикаДанных: Optional[str]

    # Статусы
    СтатусОбработки: Optional[str]
    СтатусДанных: Optional[str]  # NEW — добавлено в SQL (нужно, в т.ч. для логики имени файла: Сторно -> "FC ")

    ДатаСтатуса: Optional[datetime]
    ПоставщикДанных: Optional[str]

    # NEW (v1 27.02.2026)
    ПоставщикДанныхКод: Optional[str]
    ПоставщикДанныхТип: Optional[str]
    ОтветственныйЗаФайлИмпорта: Optional[str]

    # Метаданные документа
    ПериодОтчета: Optional[str]
    ВидДокумента: Optional[str]
    Период: Optional[date]
    Комментарий: Optional[str]
    ПапкаДляФайлаИмпорта: Optional[str]
    Предупреждение: Optional[str]
