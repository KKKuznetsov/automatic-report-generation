# -*- coding: utf-8 -*-
"""
json_sink.py — формирование артефактов JSON (1 запись реестра -> 1 json-файл).

Требования:
- атомарная запись: temp -> os.replace
- отсутствие перезаписи
- устойчивые имена файлов (Windows/UNC safe)
- поддержка ensure_ascii=False, indent=2
"""

from __future__ import annotations

import json
import os
import re
import socket
import time
import uuid
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Optional


# -------------------------
# Defaults (per TЗ)
# -------------------------

DEFAULT_JSON_OUT_DIR = r"\\rncs02\FTP\For client\$Interact"


# -------------------------
# Helpers
# -------------------------

_INVALID_WIN_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1F]+')
_SPACES_RE = re.compile(r"\s+")


def _now_iso() -> str:
    # ISO 8601 in UTC for stable correlation
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _slugify(s: str, max_len: int = 80) -> str:
    """
    Safe filename token:
    - remove Windows forbidden chars
    - collapse whitespace
    - replace spaces with underscore
    - trim length
    """
    s = "" if s is None else str(s)
    s = s.strip()
    if not s:
        return "na"

    s = s.replace("[", "(").replace("]", ")").replace("&", "и")
    s = _INVALID_WIN_CHARS_RE.sub(" ", s)
    s = _SPACES_RE.sub(" ", s).strip()
    s = s.replace(" ", "_")

    # keep only reasonable symbols (Cyrillic/Latin/digits/_-().,)
    s = re.sub(r"[^0-9A-Za-zА-Яа-яЁё_\-().,]+", "", s)
    if not s:
        s = "na"

    if len(s) > max_len:
        s = s[:max_len].rstrip("_-().,")
        if not s:
            s = "na"

    return s


def _ensure_dir(path: str) -> None:
    Path(path).mkdir(parents=True, exist_ok=True)


def _safe_int(x: Any) -> Optional[int]:
    try:
        if x is None:
            return None
        return int(x)
    except Exception:
        return None


def _safe_float(x: Any) -> Optional[float]:
    try:
        if x is None:
            return None
        return float(x)
    except Exception:
        return None


def _safe_str(x: Any) -> Optional[str]:
    if x is None:
        return None
    s = str(x)
    s = s.strip()
    return s if s else None


def _unique_path_no_overwrite(dir_path: str, file_name: str) -> str:
    """
    If file exists, add suffix _01, _02, ...
    """
    out_dir = Path(dir_path)
    candidate = out_dir / file_name
    if not candidate.exists():
        return str(candidate)

    stem, ext = os.path.splitext(file_name)
    for i in range(1, 1000):
        cand = out_dir / f"{stem}_{i:02d}{ext}"
        if not cand.exists():
            return str(cand)

    # very unlikely fallback
    rnd = uuid.uuid4().hex[:8]
    return str(out_dir / f"{stem}_{rnd}{ext}")


def _atomic_write_text(path: str, text: str, encoding: str = "utf-8") -> None:
    """
    Atomic write: write to temp in same dir, then os.replace.
    """
    target = Path(path)
    tmp_name = f".{target.name}.tmp_{uuid.uuid4().hex}"
    tmp_path = target.with_name(tmp_name)

    # write temp
    with tmp_path.open("w", encoding=encoding, newline="\n") as f:
        f.write(text)
        f.flush()
        os.fsync(f.fileno())

    # replace atomically
    os.replace(str(tmp_path), str(target))


# -------------------------
# Public API
# -------------------------

@dataclass(frozen=True)
class JsonSinkOptions:
    out_dir: str = DEFAULT_JSON_OUT_DIR
    include_host_fields: bool = True
    indent: int = 2


def build_json_filename(
    summary: Dict[str, Any],
    run_ts: Optional[str] = None,
) -> str:
    """
    Filename spec per TЗ:
      YYYYMMDD_HHMMSS_<file_code>_<status>.json

    run_ts: optional override timestamp in format YYYYMMDD_HHMMSS.
    """
    ts = run_ts or time.strftime("%Y%m%d_%H%M%S")
    code = _safe_int(summary.get("file_code")) or 0
    status = _slugify(_safe_str(summary.get("status")) or "unknown", max_len=24)

    return f"{ts}_{code}_{status}.json"


def normalize_summary_for_json(
    summary: Dict[str, Any],
    run_id: Optional[str] = None,
    created_at: Optional[str] = None,
    include_host_fields: bool = True,
) -> Dict[str, Any]:
    """
    Ensures required fields exist and are JSON-safe.
    Does NOT drop custom fields (keeps forward compatibility).
    """
    out: Dict[str, Any] = dict(summary)

    # required base fields
    out["file_code"] = _safe_int(out.get("file_code"))
    out["supplier"] = _safe_str(out.get("supplier"))
    out["doc_type"] = _safe_str(out.get("doc_type"))
    out["status"] = _safe_str(out.get("status")) or "unknown"

    # config info
    if "config_id" in out:
        out["config_id"] = _safe_str(out.get("config_id"))
    if "config_path" in out:
        out["config_path"] = _safe_str(out.get("config_path"))

    # dq fields
    if "rows_total" in out:
        out["rows_total"] = _safe_int(out.get("rows_total"))
    if "rows_error" in out:
        out["rows_error"] = _safe_int(out.get("rows_error"))
    if "error_rate" in out:
        out["error_rate"] = _safe_float(out.get("error_rate"))

    # output info
    if "output_path" in out:
        out["output_path"] = _safe_str(out.get("output_path"))

    if "processing_time_sec" in out:
        out["processing_time_sec"] = _safe_float(out.get("processing_time_sec"))

    # system fields per TЗ
    out["run_id"] = _safe_str(run_id) or _safe_str(out.get("run_id")) or uuid.uuid4().hex
    out["created_at"] = _safe_str(created_at) or _safe_str(out.get("created_at")) or _now_iso()

    # failure/skipped enrichment (if present)
    # main.py currently uses "reason"; TЗ prefers error_message/error_type/skip_reason.
    status = (out.get("status") or "").lower()
    if status == "failed":
        if out.get("error_message") is None and out.get("reason") is not None:
            out["error_message"] = _safe_str(out.get("reason"))
        if out.get("error_type") is None and out.get("exception_class") is not None:
            out["error_type"] = _safe_str(out.get("exception_class"))
    if status == "skipped":
        if out.get("skip_reason") is None and out.get("reason") is not None:
            out["skip_reason"] = _safe_str(out.get("reason"))

    # optional host fields
    if include_host_fields:
        out.setdefault("host", socket.gethostname())

    return out


def write_summary_json(
    summary: Dict[str, Any],
    options: Optional[JsonSinkOptions] = None,
    *,
    run_id: Optional[str] = None,
    created_at: Optional[str] = None,
    run_ts: Optional[str] = None,
) -> str:
    """
    Writes one summary as one JSON file.
    Returns full path to written json.
    """
    opts = options or JsonSinkOptions()
    out_dir = opts.out_dir

    _ensure_dir(out_dir)

    payload = normalize_summary_for_json(
        summary=summary,
        run_id=run_id,
        created_at=created_at,
        include_host_fields=opts.include_host_fields,
    )

    file_name = build_json_filename(payload, run_ts=run_ts)
    target_path = _unique_path_no_overwrite(out_dir, file_name)

    text = json.dumps(payload, ensure_ascii=False, indent=opts.indent)
    _atomic_write_text(target_path, text, encoding="utf-8")

    return target_path
