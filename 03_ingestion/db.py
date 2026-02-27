# -*- coding: utf-8 -*-
"""
db.py — подключение к MS SQL Server (база 1С) и чтение параметров из .env.

Файл .env расположен в корне проекта:
\\rncs02\\Специальные проекты\\Базы привязок\\Обработка\\.env

Ожидаемые переменные:
server_pood=
login_pood=
password_pood=
database_pood=
(опционально) odbc_driver=  (если не задано, используется ODBC Driver 17/18 по наличию)
(опционально) trust_server_certificate=true/false (по умолчанию true)
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Optional

import pyodbc


@dataclass(frozen=True)
class DBConfig:
    server: str
    login: str
    password: str
    database: str
    odbc_driver: str
    trust_server_certificate: bool = True


def _parse_env_file(env_path: Path) -> Dict[str, str]:
    """
    Минимальный парсер .env (без зависимостей).
    Поддерживает строки KEY=VALUE, игнорирует пустые строки и комментарии (# ...).
    """
    data: Dict[str, str] = {}
    if not env_path.exists():
        raise FileNotFoundError(f".env не найден: {env_path}")

    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if "=" not in line:
            continue
        k, v = line.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        data[k] = v
    return data


def _resolve_project_root() -> Path:
    """
    Ищем корень проекта как родительская папка, содержащая .env.
    Ожидаемо: ...\\Обработка\\.env
    """
    here = Path(__file__).resolve()
    # __file__ = ...\Обработка\03_ingestion\db.py -> корень на два уровня выше
    candidate = here.parents[1]
    env_path = candidate / ".env"
    if env_path.exists():
        return candidate
    # fallback: пробуем выше
    for p in here.parents:
        if (p / ".env").exists():
            return p
    raise FileNotFoundError("Не удалось найти корень проекта (файл .env).")


def _choose_default_driver() -> str:
    """
    Выбираем установленный драйвер ODBC для SQL Server.
    Предпочтение: 18, затем 17.
    """
    drivers = [d for d in pyodbc.drivers()]
    # точные имена обычно такие:
    preferred = ["ODBC Driver 18 for SQL Server", "ODBC Driver 17 for SQL Server"]
    for name in preferred:
        if name in drivers:
            return name
    # fallback: любой содержащий "SQL Server"
    for d in reversed(drivers):
        if "SQL Server" in d:
            return d
    raise RuntimeError(
        "Не найден ODBC драйвер для SQL Server. Установите 'ODBC Driver 17/18 for SQL Server'."
    )


def load_db_config(env_path: Optional[str] = None) -> DBConfig:
    """
    Загружает параметры подключения из .env.
    env_path можно передать явно, иначе берется из корня проекта.
    """
    if env_path is None:
        root = _resolve_project_root()
        env_file = root / ".env"
    else:
        env_file = Path(env_path)

    env = _parse_env_file(env_file)

    server = env.get("server_pood", "").strip()
    login = env.get("login_pood", "").strip()
    password = env.get("password_pood", "").strip()
    database = env.get("database_pood", "").strip()

    if not server or not login or not password or not database:
        missing = [k for k in ("server_pood", "login_pood", "password_pood", "database_pood") if not env.get(k)]
        raise ValueError(f"В .env не заполнены обязательные переменные: {', '.join(missing)}")

    driver = env.get("odbc_driver", "").strip() or _choose_default_driver()
    trust = env.get("trust_server_certificate", "true").strip().lower() in ("1", "true", "yes", "y", "on")

    return DBConfig(
        server=server,
        login=login,
        password=password,
        database=database,
        odbc_driver=driver,
        trust_server_certificate=trust,
    )


def make_connection(cfg: Optional[DBConfig] = None, env_path: Optional[str] = None) -> pyodbc.Connection:
    """
    Создает pyodbc.Connection к MS SQL Server.
    """
    if cfg is None:
        cfg = load_db_config(env_path=env_path)

    # Примечание: TrustServerCertificate часто нужен в корпоративных сетях при TLS.
    # Encrypt=Optional (для Driver 18) — безопаснее, но может потребовать настройки сертификатов.
    # Здесь используем Encrypt=yes + TrustServerCertificate=yes по умолчанию.
    encrypt = "yes"
    trust = "yes" if cfg.trust_server_certificate else "no"

    conn_str = (
        f"DRIVER={{{cfg.odbc_driver}}};"
        f"SERVER={cfg.server};"
        f"DATABASE={cfg.database};"
        f"UID={cfg.login};"
        f"PWD={cfg.password};"
        f"Encrypt={encrypt};"
        f"TrustServerCertificate={trust};"
    )

    # autocommit=True, потому что мы читаем данные (SELECT), транзакционность нам не нужна
    return pyodbc.connect(conn_str, autocommit=True)
