# -*- coding: utf-8 -*-
"""
dq.py — базовые проверки качества
"""

from __future__ import annotations

from typing import Dict, Any
import pandas as pd


def run_dq(df: pd.DataFrame, config: Dict[str, Any]) -> Dict[str, Any]:
    dq_cfg = config.get("dq", {})
    required_columns = dq_cfg.get("required_columns", [])
    max_error_rate = dq_cfg.get("max_error_rate", 0.05)

    rows_total = len(df)
    error_rows = set()

    for col in required_columns:
        if col not in df.columns:
            return {
                "status": "failed",
                "reason": f"Missing required column: {col}",
            }

        null_mask = df[col].isna()
        error_rows.update(df[null_mask].index.tolist())

    rows_error = len(error_rows)
    error_rate = rows_error / rows_total if rows_total else 0

    status = "success" if error_rate <= max_error_rate else "failed"

    return {
        "status": status,
        "rows_total": rows_total,
        "rows_error": rows_error,
        "error_rate": error_rate,
    }
