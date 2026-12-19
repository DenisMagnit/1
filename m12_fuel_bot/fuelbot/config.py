"""Настройки из переменных окружения (или файла .env рядом с проектом)."""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def _load_dotenv(path: Path) -> None:
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def _ids(value: str) -> set[int]:
    return {int(x) for x in value.replace(";", ",").split(",") if x.strip().lstrip("-").isdigit()}


def _bool(value: str | None, default: bool) -> bool:
    if value is None or value == "":
        return default
    return value.strip().lower() in ("1", "true", "yes", "on", "да")


@dataclass
class Settings:
    bot_token: str
    allowed_users: set[int] = field(default_factory=set)   # пусто — бот отвечает всем
    db_path: Path = ROOT / "data" / "state.sqlite3"
    route_path: Path = ROOT / "data" / "m12_route.json"
    stations_path: Path = ROOT / "data" / "m12_stations.json"
    tz_hours: int = 3
    enabled_sources: set[str] = field(default_factory=lambda: {"gdebenz", "lukoil"})
    http_proxy: str | None = None
    # Дополнительный корневой сертификат для сайтов АЗС (PEM), например «Russian Trusted Root CA»
    # Минцифры — им подписаны сайты ряда банков. Проверка TLS при этом остаётся включённой.
    extra_ca_file: Path | None = None
    eval_interval_s: int = 120        # как часто пересчитывать для активных поездок
    location_min_interval_s: int = 45  # не чаще — пересчёт по новой точке
    active_trip_s: int = 4 * 3600     # сколько после последней точки поездка «активна»
    # Честно представляемся ботом: так владельцы сайтов видят, кто к ним ходит.
    user_agent: str = "M12FuelBot/1.0 (personal, non-commercial)"

    @classmethod
    def from_env(cls) -> "Settings":
        _load_dotenv(ROOT / ".env")
        token = os.environ.get("BOT_TOKEN", "").strip()
        if not token:
            raise SystemExit("Не задан BOT_TOKEN (см. .env.example)")
        s = cls(bot_token=token)
        s.allowed_users = _ids(os.environ.get("ALLOWED_USERS", ""))
        if os.environ.get("DB_PATH"):
            s.db_path = Path(os.environ["DB_PATH"])
        elif os.environ.get("AMVERA") == "1":
            # На Amvera переживает перезапуски только постоянное хранилище /data.
            s.db_path = Path("/data/state.sqlite3")
        if os.environ.get("TZ_HOURS"):
            s.tz_hours = int(os.environ["TZ_HOURS"])
        if os.environ.get("SOURCES"):
            s.enabled_sources = {x.strip() for x in os.environ["SOURCES"].split(",") if x.strip()}
        s.http_proxy = os.environ.get("SOURCES_PROXY") or None
        if os.environ.get("EXTRA_CA_FILE"):
            s.extra_ca_file = Path(os.environ["EXTRA_CA_FILE"])
        if os.environ.get("EVAL_INTERVAL_S"):
            s.eval_interval_s = int(os.environ["EVAL_INTERVAL_S"])
        return s
