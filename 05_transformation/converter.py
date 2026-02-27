# -*- coding: utf-8 -*-
"""
converter.py — конвертация XLS -> XLSX через Excel COM (Windows).

Требования:
- Windows
- Установленный Microsoft Excel
- Доступ на чтение к source .xls и на запись в temporary_files

Поведение:
- convert_xls_to_xlsx(...) возвращает путь к созданному xlsx
- safe_cleanup_temp_file(...) удаляет временный файл (если существует)
"""

from __future__ import annotations

import os
import time
import hashlib
from pathlib import Path
from typing import Optional


class ConversionError(RuntimeError):
    pass


def _hash_path(path: str) -> str:
    h = hashlib.sha1(path.encode("utf-8", errors="ignore")).hexdigest()
    return h[:10]


def _ensure_dir(dir_path: str) -> None:
    Path(dir_path).mkdir(parents=True, exist_ok=True)


def convert_xls_to_xlsx(
    source_xls_path: str,
    temp_dir: str,
    overwrite: bool = True,
    visible: bool = False,
    display_alerts: bool = False,
    timeout_sec: int = 120,
) -> str:
    """
    Конвертирует .xls -> .xlsx (реальный SaveAs через Excel).

    Возвращает путь к созданному .xlsx.
    """
    src = Path(source_xls_path)
    if not src.exists():
        raise FileNotFoundError(f"XLS не найден: {source_xls_path}")
    if src.suffix.lower() != ".xls":
        raise ValueError(f"Ожидался .xls, получен: {src.name}")

    _ensure_dir(temp_dir)

    # Имя временного файла делаем уникальным и стабильным
    # чтобы при повторных запусках можно было переиспользовать/перезаписывать
    stamp = time.strftime("%Y%m%d_%H%M%S")
    out_name = f"{src.stem}__{_hash_path(str(src))}__{stamp}.xlsx"
    out_path = Path(temp_dir) / out_name

    if out_path.exists() and not overwrite:
        return str(out_path)

    # Lazy import: чтобы не ломать окружение, если com не доступен
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception as e:
        raise ConversionError(
            "Не найдены зависимости для Excel COM. Установите: pip install pywin32"
        ) from e

    # Инициализация COM для текущего потока
    pythoncom.CoInitialize()

    excel = None
    wb = None

    started = time.time()
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = bool(visible)
        excel.DisplayAlerts = bool(display_alerts)

        # Open: ReadOnly=True, UpdateLinks=0 (не обновлять внешние ссылки)
        wb = excel.Workbooks.Open(str(src), ReadOnly=True, UpdateLinks=0)

        # FileFormat=51 -> xlOpenXMLWorkbook (*.xlsx)
        # https://learn.microsoft.com/en-us/office/vba/api/excel.xlfileformat
        xlOpenXMLWorkbook = 51
        wb.SaveAs(str(out_path), FileFormat=xlOpenXMLWorkbook)

        # иногда Excel "дописывает" файл асинхронно — ждём появления/размера
        while True:
            if out_path.exists() and out_path.stat().st_size > 0:
                break
            if time.time() - started > timeout_sec:
                raise ConversionError(f"Timeout при конвертации XLS->XLSX: {src}")
            time.sleep(0.2)

        return str(out_path)

    except Exception as e:
        raise ConversionError(f"Ошибка конвертации через Excel COM: {e}") from e

    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def safe_cleanup_temp_file(path: Optional[str]) -> bool:
    """
    Безопасно удаляет временный файл.
    Возвращает True если удалён, False если не удалён/не существовал.
    """
    if not path:
        return False
    try:
        p = Path(path)
        if p.exists():
            p.unlink()
            return True
    except Exception:
        return False
    return False
