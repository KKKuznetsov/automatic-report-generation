from __future__ import annotations

from pathlib import Path
from typing import Dict, Any, List, Tuple

import pandas as pd
import shutil


TEMPLATE_DISTRIBUTOR = r"\\rncs06\Pood\Шапки для Excel\шапка дистров с транзитами.xlsx"
TEMPLATE_NETWORK = r"\\rncs06\Pood\Шапки для Excel\шапка сети, нтз, перемещения.xlsx"


def _pick_template(kind: str) -> str:
    if kind == "distributor":
        return TEMPLATE_DISTRIBUTOR
    if kind == "network":
        return TEMPLATE_NETWORK
    raise ValueError(f"Unknown template.kind: {kind}")


def _read_template_header(template_path: str) -> Tuple[str, List[str], Dict[str, str]]:
    """
    Возвращает:
      sheet_name, columns, default_map

    default_map — словарь {col: default_token} где default_token — значение во 2-й строке шаблона (если есть).
    Поддерживаем токены:
      "~" => пусто
      "0" => 0
    """
    # читаем 2 строки: 1-я — заголовок, 2-я — дефолтные значения (~ / 0) если присутствуют
    x = pd.read_excel(template_path, sheet_name=0, header=None, nrows=2, engine="openpyxl")
    sheet_name = pd.ExcelFile(template_path, engine="openpyxl").sheet_names[0]

    header_row = x.iloc[0].tolist()
    cols = [str(c).strip() if c is not None else "" for c in header_row]
    cols = [c for c in cols if c != ""]  # отсекаем пустые хвосты

    default_map: Dict[str, str] = {}
    if x.shape[0] >= 2:
        defaults = x.iloc[1].tolist()[: len(cols)]
        for col, val in zip(cols, defaults):
            if val is None:
                continue
            s = str(val).strip()
            if s in {"~", "0"}:
                default_map[col] = s

    return sheet_name, cols, default_map


def build_output_dataframe(
    df_can: pd.DataFrame,
    template_cols: List[str],
    default_map: Dict[str, str],
) -> pd.DataFrame:
    out = pd.DataFrame(index=df_can.index)

    for col in template_cols:
        if col in df_can.columns:
            out[col] = df_can[col]
        else:
            token = default_map.get(col)
            if token == "0":
                out[col] = 0
            elif token == "~":
                out[col] = ""
            else:
                out[col] = ""

    return out


def _get_forced_extension_from_config(cfg: Dict[str, Any]) -> str:
    """
    Глобальная настройка. Поддерживаем два варианта:
      - cfg["output"]["force_extension"]
      - cfg["global_rules"]["output"]["force_extension"]  (если когда-нибудь будут пробрасывать global_rules внутрь cfg)

    По умолчанию: ".xlsx"
    """
    forced = None

    out_cfg = cfg.get("output")
    if isinstance(out_cfg, dict):
        forced = out_cfg.get("force_extension")

    if not forced:
        glb = cfg.get("global_rules")
        if isinstance(glb, dict):
            out2 = glb.get("output")
            if isinstance(out2, dict):
                forced = out2.get("force_extension")

    if not forced:
        forced = ".xlsx"

    forced = str(forced).strip()
    if not forced.startswith("."):
        forced = "." + forced

    # жестко ограничиваем на .xlsx (по требованию)
    return ".xlsx"


def _force_xlsx_filename(file_name: str, cfg: Dict[str, Any]) -> str:
    """
    Приводит file_name к расширению .xlsx.
    """
    ext = _get_forced_extension_from_config(cfg)  # всегда ".xlsx"
    p = Path(file_name)
    # если имя без суффикса или с любым другим — заменить
    return p.with_suffix(ext).name


def write_to_template(
    df_can: pd.DataFrame,
    config: Dict[str, Any],
    output_dir: str,
    file_name: str,
) -> str:
    """
    Пишет итоговый excel в output_dir, копируя шаблон и заменяя 1-й лист данными.
    Возвращает путь к сохраненному файлу.
    """
    kind = config["template"]["kind"]
    template_path = _pick_template(kind)

    output_dir_p = Path(output_dir)
    output_dir_p.mkdir(parents=True, exist_ok=True)

    # глобально форсим .xlsx
    forced_name = _force_xlsx_filename(file_name, config)
    out_path = output_dir_p / forced_name

    # копируем шаблон в будущий итоговый файл
    shutil.copy(template_path, out_path)

    # читаем заголовки/дефолты из СКОПИРОВАННОГО файла (так надежнее при смене листов/форматов)
    sheet_name, template_cols, default_map = _read_template_header(str(out_path))

    out_df = build_output_dataframe(df_can, template_cols, default_map)

    # Пишем, заменяя лист целиком (xlsx)
    with pd.ExcelWriter(out_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        out_df.to_excel(writer, sheet_name=sheet_name, index=False)

    return str(out_path)
