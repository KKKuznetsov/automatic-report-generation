from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
import traceback
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import types
import importlib.util
import uuid


# -------------------------
# Pretty printing
# -------------------------

def _print_header(title: str) -> None:
    print("\n" + "=" * 81)
    print(title)
    print("=" * 81)


def _ok(msg: str) -> None:
    print(f"[OK]  {msg}")


def _warn(msg: str) -> None:
    print(f"[WARN] {msg}")


def _err(msg: str) -> None:
    print(f"[ERR] {msg}")


# -------------------------
# Root discovery
# -------------------------

def _resolve_root() -> Path:
    """Корень проекта = папка, где лежит main.py"""
    return Path(__file__).resolve().parent


# -------------------------
# Package alias helpers (CRITICAL for relative imports)
# -------------------------

def _ensure_namespace_package(pkg_name: str, pkg_dir: Path) -> None:
    """
    Создаёт в sys.modules "пакет" pkg_name со свойством __path__=[pkg_dir],
    чтобы внутри модулей работали относительные импорты вида: from .models import ...
    """
    pkg_dir = pkg_dir.resolve()
    if not pkg_dir.exists():
        raise FileNotFoundError(f"Package directory not found: {pkg_dir}")

    # sys.path должен содержать родителя, чтобы Python мог разрешать пакет
    parent = str(pkg_dir.parent)
    if parent not in sys.path:
        sys.path.insert(0, parent)

    # Если пакет уже создан — обновим __path__ при необходимости
    if pkg_name in sys.modules:
        mod = sys.modules[pkg_name]
        if not hasattr(mod, "__path__"):
            mod.__path__ = [str(pkg_dir)]  # type: ignore[attr-defined]
        else:
            p = list(getattr(mod, "__path__", []))
            if str(pkg_dir) not in p:
                p.append(str(pkg_dir))
                mod.__path__ = p  # type: ignore[attr-defined]
        return

    pkg = types.ModuleType(pkg_name)
    pkg.__path__ = [str(pkg_dir)]  # type: ignore[attr-defined]
    pkg.__package__ = pkg_name
    sys.modules[pkg_name] = pkg


def _import_submodule(pkg_name: str, module_name: str, file_path: Path):
    """
    Импортирует модуль по пути file_path как pkg_name.module_name.
    Важно: pkg_name должен быть заранее создан через _ensure_namespace_package().
    """
    file_path = file_path.resolve()

    if not file_path.exists():
        raise FileNotFoundError(f"Module file not found: {file_path}")

    full_name = f"{pkg_name}.{module_name}"

    # Если уже импортировали — вернем
    if full_name in sys.modules:
        return sys.modules[full_name]

    spec = importlib.util.spec_from_file_location(full_name, str(file_path))
    if spec is None or spec.loader is None:
        raise ImportError(f"Cannot build spec for module: {full_name} from {file_path}")

    mod = importlib.util.module_from_spec(spec)
    sys.modules[full_name] = mod
    spec.loader.exec_module(mod)  # type: ignore[attr-defined]
    return mod


# -------------------------
# YAML helpers
# -------------------------

def _load_yaml(path: Path) -> Dict[str, Any]:
    try:
        import yaml  # type: ignore
    except Exception as e:
        raise RuntimeError("Не установлен pyyaml. Установите: pip install pyyaml") from e

    with path.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f)

    if not isinstance(data, dict):
        raise ValueError(f"YAML должен быть объектом (dict): {path}")
    return data


def load_supplier_configs(config_dir: Path) -> List[Tuple[Path, Dict[str, Any]]]:
    if not config_dir.exists():
        raise FileNotFoundError(f"Каталог конфигов не найден: {config_dir}")

    out: List[Tuple[Path, Dict[str, Any]]] = []
    for p in sorted(config_dir.glob("*.yaml")):
        cfg = _load_yaml(p)
        out.append((p, cfg))
    return out


def match_config(
    supplier: str,
    doc_type: str,
    configs: List[Tuple[Path, Dict[str, Any]]],
) -> Optional[Tuple[Path, Dict[str, Any]]]:
    for path, cfg in configs:
        m = cfg.get("match") or {}
        if str(m.get("supplier", "")).strip() == supplier and str(m.get("doc_type", "")).strip() == doc_type:
            return (path, cfg)
    return None


# -------------------------
# CLI
# -------------------------

def build_args() -> argparse.Namespace:
    ap = argparse.ArgumentParser()
    ap.add_argument("--only-code", type=int, default=None, help="Обработать только один Код из реестра")
    ap.add_argument("--limit", type=int, default=None, help="Ограничить число записей из реестра (после фильтра)")
    ap.add_argument("--dry-run", action="store_true", help="Не писать выходной файл, только пройти чтение/трансформацию/DQ")
    ap.add_argument("--configs-dir", default=None, help="Путь к каталогу suppliers/*.yaml (по умолчанию 04_mapping_rules/suppliers)")
    ap.add_argument("--global-rules", default=None, help="Путь к global_rules.yaml (необяз.)")

    ap.add_argument("--keep-temp", action="store_true", help="Не удалять временный xlsx после успеха (для отладки)")
    ap.add_argument("--temp-dir", default=None, help="Папка для временных xlsx (по умолчанию temprorary_files в корне проекта)")

    # Diagnostics
    ap.add_argument("--debug-outline", action="store_true", help="Печать histogram outline-level и примеров строк по уровню")
    ap.add_argument("--debug-outline-level", type=int, default=3, help="Какой __outline_level__ показать в примерах")
    ap.add_argument("--debug-outline-n", type=int, default=10, help="Сколько строк показать")

    # Reporting (JSON per record)
    ap.add_argument("--json-out-dir", default=None, help=r"Куда писать JSON (по умолчанию \\rncs02\FTP\For client\$Interact)")
    ap.add_argument("--no-json", action="store_true", help="Не формировать JSON-артефакты (только лог SUMMARY)")

    return ap.parse_args()


# -------------------------
# Main pipeline
# -------------------------

def main() -> int:
    args = build_args()
    root = _resolve_root()

    # run identity (stable for the whole run)
    run_id = uuid.uuid4().hex
    run_ts = time.strftime("%Y%m%d_%H%M%S")

    _print_header("Auto-processing: end-to-end run (ingestion -> transform -> dq -> write)")

    # ---- paths
    env_path = root / ".env"
    ingestion_dir = root / "03_ingestion"
    sql_path = ingestion_dir / "sql" / "get_files_from_1c.sql"

    configs_dir = Path(args.configs_dir) if args.configs_dir else (root / "04_mapping_rules" / "suppliers")
    global_rules_path = Path(args.global_rules) if args.global_rules else (root / "04_mapping_rules" / "global_rules.yaml")
    temp_dir = Path(args.temp_dir) if args.temp_dir else (root / "temprorary_files")

    # ---- create namespace packages so relative imports work
    try:
        _ensure_namespace_package("ingestion", ingestion_dir)
        _ensure_namespace_package("transformation", root / "05_transformation")
        _ensure_namespace_package("data_quality", root / "06_data_quality")
        # NEW: reporting package for json_sink
        reporting_dir = root / "07_reporting"
        if reporting_dir.exists():
            _ensure_namespace_package("reporting", reporting_dir)
    except Exception as e:
        _err(f"Ошибка подготовки namespace packages: {e}")
        print(traceback.format_exc())
        return 1

    # ---- import ingestion modules (relative imports now OK)
    try:
        _import_submodule("ingestion", "db", ingestion_dir / "db.py")
        loader_mod = _import_submodule("ingestion", "loader", ingestion_dir / "loader.py")
        _ok("ingestion.* загружены")
    except Exception as e:
        _err(f"Ошибка импорта ingestion: {e}")
        print(traceback.format_exc())
        return 2

    # ---- import pipeline modules
    try:
        reader_mod = _import_submodule("transformation", "reader", root / "05_transformation" / "reader.py")
        transformer_mod = _import_submodule("transformation", "transformer", root / "05_transformation" / "transformer.py")
        writer_mod = _import_submodule("transformation", "writer", root / "05_transformation" / "writer.py")
        dq_mod = _import_submodule("data_quality", "dq", root / "06_data_quality" / "dq.py")
        converter_mod = _import_submodule("transformation", "converter", root / "05_transformation" / "converter.py")
        _ok("reader/transformer/writer/dq/converter загружены")
    except Exception as e:
        _err(f"Ошибка импорта модулей ETL: {e}")
        print(traceback.format_exc())
        return 3

    # ---- import json sink (optional)
    json_sink_mod = None
    json_out_dir = args.json_out_dir
    try:
        if not args.no_json:
            reporting_dir = root / "07_reporting"
            json_sink_mod = _import_submodule("reporting", "json_sink", reporting_dir / "json_sink.py")
            if json_out_dir is None:
                json_out_dir = getattr(json_sink_mod, "DEFAULT_JSON_OUT_DIR", None)
            _ok(f"json_sink загружен; out_dir={json_out_dir}")
        else:
            _ok("JSON отключен флагом --no-json")
    except Exception as e:
        # По ТЗ JSON обязателен по умолчанию. Если не удалось загрузить sink — считаем фатальным.
        _err(f"Ошибка импорта json_sink: {e}")
        print(traceback.format_exc())
        return 20

    # ---- load configs
    try:
        supplier_configs = load_supplier_configs(configs_dir)
        _ok(f"YAML-конфиги загружены: {len(supplier_configs)} шт. из {configs_dir}")

        if global_rules_path.exists():
            _ = _load_yaml(global_rules_path)
            _ok(f"global_rules.yaml загружен: {global_rules_path}")
        else:
            _warn(f"global_rules.yaml не найден (не критично): {global_rules_path}")
    except Exception as e:
        _err(f"Ошибка загрузки YAML-конфигов: {e}")
        print(traceback.format_exc())
        return 4

    # ---- fetch registry
    try:
        t0 = time.time()
        records = loader_mod.fetch_supplier_files(sql_path=str(sql_path), env_path=str(env_path), timeout_sec=180)
        _ok(f"Реестр получен: {len(records)} записей (time={time.time() - t0:.2f}s)")
    except Exception as e:
        _err(f"Ошибка получения реестра: {e}")
        print(traceback.format_exc())
        return 5

    # ---- filter
    if args.only_code is not None:
        records = [r for r in records if getattr(r, "Код", None) == args.only_code]
        _ok(f"Фильтр --only-code={args.only_code}: осталось {len(records)} записей")

    if args.limit is not None:
        records = records[: max(args.limit, 0)]
        _ok(f"Фильтр --limit={args.limit}: осталось {len(records)} записей")

    if not records:
        _warn("Нет записей для обработки (после фильтров).")
        return 0

    # ---- process loop
    results: List[Dict[str, Any]] = []
    json_write_errors = 0

    def _normalize_filename_base(name_no_ext: str) -> str:
        """
        Нормализация имени (по аналогии с 1С).
        Имя должно быть безопасным для Windows и максимально читабельным.
        """
        s = str(name_no_ext)

        # 1) Простые замены из 1С-процедуры
        s = s.replace("[", "(").replace("]", ")")
        s = s.replace("&", "и")

        # 2) Сокращения (исторически применяются в 1С)
        #    "дистрибьютор" -> "дистрб" (во всех регистрах)
        s = re.sub(r"(?i)дистрибьютор", "дистрб", s)

        # 3) Удалить недопустимые символы Windows: < > : " / \\ | ? *
        s = re.sub(r'[<>:"/\\|?*]+', " ", s)

        # 4) Схлопнуть пробелы
        s = re.sub(r"\s+", " ", s).strip()

        # 5) На всякий случай замаскировать разделители пути
        s = s.replace("/", "-").replace("\\", "-")

        return s

    def _trim_filename(full_name_with_ext: str, max_len: int = 148) -> str:
        """
        Обрезка по аналогии с 1С:
        если длина > max_len (150-2), то: первые 44 + "(~)" + хвост.
        """
        s = str(full_name_with_ext)
        if len(s) <= max_len:
            return s

        head_len = 44
        marker = "(~)"
        tail_len = max_len - head_len - len(marker)
        if tail_len <= 0:
            return s[:max_len]

        return s[:head_len] + marker + s[-tail_len:]

    def _ensure_unique_name(out_dir: str, file_name: str) -> str:
        """
        Если файл уже существует — добавляет суффикс времени HHMMSS перед расширением.
        Перезапись запрещена.
        """
        out_p = Path(out_dir)
        candidate = file_name

        cand_path = out_p / candidate
        if not cand_path.exists():
            return candidate

        stem, ext = os.path.splitext(candidate)
        ts = time.strftime("%H%M%S")
        candidate2 = f"{stem}__{ts}{ext}"
        if not (out_p / candidate2).exists():
            return candidate2

        # крайний случай: если даже с HHMMSS занято (параллельный запуск) — добавим миллисекунды
        ms = int((time.time() * 1000) % 1000)
        return f"{stem}__{ts}{ms:03d}{ext}"

    def _build_output_filename(src_path: str, rec_dict_: Dict[str, Any], out_dir: str) -> str:
        """
        Формирование итогового имени файла (по ТЗ, аналогично 1С).

        Правила:
        - базовое имя берём из исходного файла поставщика (basename без пути)
        - нормализуем
        - если СтатусДанных == "Сторно" -> префикс "FC "
        - добавляем " (Код)"
        - форсим расширение .xlsx (writer.py)
        - обеспечиваем уникальность в out_dir
        """
        base = os.path.basename(str(src_path))
        name_no_ext, _ext_in = os.path.splitext(base)

        name_no_ext = _normalize_filename_base(name_no_ext)

        # Префикс "FC " для сторно
        status_data = (rec_dict_.get("СтатусДанных") or "").strip()
        if status_data.lower() == "сторно":
            name_no_ext = "FC " + name_no_ext

        code_ = rec_dict_.get("Код")
        if code_ is not None and str(code_).strip() != "":
            name_no_ext = f"{name_no_ext} ({code_})"

        full = f"{name_no_ext}.xlsx"
        full = _trim_filename(full, max_len=148)

        full = _ensure_unique_name(out_dir, full)
        return full

    for rec in records:
        rec_dict = asdict(rec)
        code = rec_dict.get("Код")
        supplier = (rec_dict.get("ПоставщикДанных") or "").strip()
        doc_type = (rec_dict.get("ВидДокумента") or "").strip()
        src_path = rec_dict.get("ФайлПоставщикаДанных")
        out_dir = rec_dict.get("ПапкаДляФайлаИмпорта")
        warning = rec_dict.get("Предупреждение")

        _print_header(f"Processing Код={code} | {supplier} | {doc_type}")

        start = time.time()
        temp_xlsx: Optional[str] = None

        # result object (one per record)
        result: Dict[str, Any] = {
            "file_code": code,
            "supplier": supplier,
            "doc_type": doc_type,
            "status": "failed",
        }

        try:
            if warning:
                result["status"] = "skipped"
                result["reason"] = f"Предупреждение из реестра: {warning}"
                _warn(result["reason"])
            else:
                if not src_path or not Path(src_path).exists():
                    raise FileNotFoundError(f"Исходный файл не найден: {src_path}")

                if not out_dir or not Path(out_dir).exists():
                    raise FileNotFoundError(f"Папка для выгрузки не найдена: {out_dir}")

                matched = match_config(supplier, doc_type, supplier_configs)
                if not matched:
                    raise RuntimeError(f"Не найден YAML-конфиг для supplier='{supplier}', doc_type='{doc_type}'")

                cfg_path, cfg = matched
                result["config_id"] = cfg.get("id")
                result["config_path"] = str(cfg_path)
                _ok(f"Используем конфиг: {cfg.get('id')} ({cfg_path.name})")

                # ---- preprocess: XLS -> XLSX if needed
                use_path = src_path
                if str(src_path).lower().endswith(".xls"):
                    temp_dir.mkdir(parents=True, exist_ok=True)
                    temp_xlsx = converter_mod.convert_xls_to_xlsx(
                        source_xls_path=src_path,
                        temp_dir=str(temp_dir),
                        overwrite=True,
                        visible=False,
                        display_alerts=False,
                        timeout_sec=180,
                    )
                    use_path = temp_xlsx
                    _ok(f"XLS->XLSX: {src_path} -> {use_path}")

                # 1) reader
                df_raw = reader_mod.read_excel_file(use_path, cfg)
                _ok(f"Reader: df_raw shape={df_raw.shape}")

                # --- DEBUG outline samples ---
                if args.debug_outline:
                    try:
                        if "__outline_level__" in df_raw.columns:
                            vc = df_raw["__outline_level__"].value_counts().sort_index()
                            hist = ", ".join([f"{int(k)}:{int(v)}" for k, v in vc.items()])
                            print(f"[DEBUG] Histogram(__outline_level__): {hist}")
                        else:
                            print("[DEBUG] __outline_level__ MISSING (use_outline=false or outline not detected)")

                        lvl = int(args.debug_outline_level)
                        n = int(args.debug_outline_n)

                        cand_cols = ["__excel_row__", "__outline_level__", "Склад", "Клиент", "Адрес доставки", "Номенклатура"]
                        cols = [c for c in cand_cols if c in df_raw.columns]

                        if "__outline_level__" in df_raw.columns and cols:
                            sample = df_raw[df_raw["__outline_level__"] == lvl][cols].head(n)
                            print(f"[DEBUG] Sample rows where __outline_level__ == {lvl} (n={n})")
                            if sample.empty:
                                print("[DEBUG] (empty) no rows for this outline level")
                            else:
                                print(sample.to_string(index=False))
                        else:
                            print("[DEBUG] Cannot print sample (missing __outline_level__ or expected cols)")
                    except Exception as _e:
                        print(f"[DEBUG] outline debug failed: {_e}")

                # 2) transform
                df_can = transformer_mod.transform_dataframe(df_raw, cfg, rec_dict)
                _ok(f"Transformer: df_can shape={df_can.shape}")

                # 3) dq
                dq_res = dq_mod.run_dq(df_can, cfg)
                result.update(dq_res)

                if dq_res.get("status") != "success":
                    result["status"] = "failed"
                    _warn(f"DQ failed: {dq_res}")
                else:
                    # 4) write
                    if args.dry_run:
                        result["status"] = "success"
                    else:
                        file_name = _build_output_filename(str(src_path), rec_dict, str(out_dir))
                        out_path = writer_mod.write_to_template(df_can, cfg, output_dir=str(out_dir), file_name=file_name)
                        _ok(f"Writer: saved to {out_path}")
                        result["status"] = "success"
                        result["output_path"] = out_path

        except Exception as e:
            _err(f"FAILED: {e}")
            print(traceback.format_exc())
            result["status"] = "failed"
            result["reason"] = str(e)
            result["exception_class"] = e.__class__.__name__

        finally:
            result["processing_time_sec"] = round(time.time() - start, 2)
            results.append(result)

            # cleanup temp file only if success and not keep-temp
            try:
                if temp_xlsx and (not args.keep_temp) and result.get("status") == "success":
                    _ = converter_mod.safe_cleanup_temp_file(temp_xlsx)
            except Exception:
                pass

            # write per-record JSON (required unless --no-json)
            if not args.no_json and json_sink_mod is not None:
                try:
                    options = json_sink_mod.JsonSinkOptions(out_dir=str(json_out_dir))
                    json_path = json_sink_mod.write_summary_json(
                        result,
                        options=options,
                        run_id=run_id,
                        run_ts=run_ts,
                    )
                    result["json_path"] = json_path
                except Exception as je:
                    json_write_errors += 1
                    err_text = str(je)
                    result["json_error"] = err_text
                    _err(f"JSON write failed for file_code={code}: {err_text}")
                    # keep going: do not abort the whole run, but reflect in exit code

    # ---- summary
    _print_header("SUMMARY (JSON)")
    print(json.dumps(results, ensure_ascii=False, indent=2))

    _print_header("RESULT")
    success = sum(1 for r in results if r.get("status") == "success")
    failed = sum(1 for r in results if r.get("status") == "failed")
    skipped = sum(1 for r in results if r.get("status") == "skipped")
    _ok(f"success={success}, failed={failed}, skipped={skipped}")

    if not args.no_json and json_write_errors > 0:
        _err(f"JSON write errors: {json_write_errors}")
        return 20

    return 0 if failed == 0 else 10


if __name__ == "__main__":
    raise SystemExit(main())
