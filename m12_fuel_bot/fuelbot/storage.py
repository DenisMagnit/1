"""Хранилище: состояние пользователей и кэш отчётов источников (SQLite)."""
from __future__ import annotations

import json
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path

import aiosqlite

from .fuel import Car, FuelState
from .models import Avail, FuelReport, StationReport
from .tracker import Tracker


@dataclass
class UserState:
    chat_id: int
    car: Car = field(default_factory=Car)
    fuel: FuelState = field(default_factory=FuelState)
    tracker: Tracker = field(default_factory=Tracker)
    dashboard_msg_id: int | None = None
    dashboard_text: str | None = None
    alerts_sent: dict[str, float] = field(default_factory=dict)
    live_until: float | None = None     # до какого времени транслируется геопозиция
    live_msg_id: int | None = None
    live_warned: bool = False
    paused: bool = False
    last_eval_ts: float = 0.0
    awaiting: str | None = None          # какой ввод ждём после кнопки
    rec_key: str | None = None           # рекомендованная АЗС в прошлый раз
    rec_status: str | None = None
    car_set: bool = False

    def reset_fuel_alerts(self) -> None:
        self.alerts_sent = {k: v for k, v in self.alerts_sent.items()
                            if not k.startswith(("low:", "noconf:", "last:"))}

    def to_json(self) -> str:
        d = {
            "car": asdict(self.car),
            "fuel": asdict(self.fuel),
            "tracker": self.tracker.to_dict(),
        }
        for k in ("dashboard_msg_id", "dashboard_text", "alerts_sent", "live_until", "live_msg_id",
                  "live_warned", "paused", "last_eval_ts", "awaiting", "rec_key", "rec_status",
                  "car_set"):
            d[k] = getattr(self, k)
        return json.dumps(d, ensure_ascii=False)

    @classmethod
    def from_json(cls, chat_id: int, raw: str) -> "UserState":
        d = json.loads(raw)
        u = cls(chat_id=chat_id, car=Car(**d.get("car", {})), fuel=FuelState(**d.get("fuel", {})),
                tracker=Tracker.from_dict(d.get("tracker")))
        for k in ("dashboard_msg_id", "dashboard_text", "alerts_sent", "live_until", "live_msg_id",
                  "live_warned", "paused", "last_eval_ts", "awaiting", "rec_key", "rec_status",
                  "car_set"):
            if k in d:
                setattr(u, k, d[k])
        return u


def report_to_dict(r: StationReport) -> dict:
    d = asdict(r)
    d["fuels"] = [{"label": f.label, "status": f.status.value, "price": f.price} for f in r.fuels]
    d["observed_at"] = r.observed_at.isoformat() if r.observed_at else None
    d["fetched_at"] = r.fetched_at.isoformat()
    return d


def report_from_dict(d: dict) -> StationReport:
    d = dict(d)
    d["fuels"] = [FuelReport(f["label"], Avail(f["status"]), f.get("price")) for f in d["fuels"]]
    d["observed_at"] = datetime.fromisoformat(d["observed_at"]) if d.get("observed_at") else None
    d["fetched_at"] = datetime.fromisoformat(d["fetched_at"])
    known = StationReport.__dataclass_fields__
    return StationReport(**{k: v for k, v in d.items() if k in known})


class Storage:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.db: aiosqlite.Connection | None = None

    async def open(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.db = await aiosqlite.connect(self.path)
        await self.db.executescript("""
            CREATE TABLE IF NOT EXISTS users (
                chat_id INTEGER PRIMARY KEY,
                state TEXT NOT NULL,
                updated REAL NOT NULL
            );
            CREATE TABLE IF NOT EXISTS reports (
                source TEXT NOT NULL,
                source_id TEXT NOT NULL,
                payload TEXT NOT NULL,
                fetched REAL NOT NULL,
                PRIMARY KEY (source, source_id)
            );
        """)
        await self.db.commit()

    async def close(self) -> None:
        if self.db:
            await self.db.close()

    # --- пользователи --------------------------------------------------------
    async def get_user(self, chat_id: int) -> UserState:
        async with self.db.execute("SELECT state FROM users WHERE chat_id=?", (chat_id,)) as cur:
            row = await cur.fetchone()
        return UserState.from_json(chat_id, row[0]) if row else UserState(chat_id=chat_id)

    async def save_user(self, u: UserState) -> None:
        await self.db.execute(
            "INSERT INTO users(chat_id, state, updated) VALUES(?,?,?) "
            "ON CONFLICT(chat_id) DO UPDATE SET state=excluded.state, updated=excluded.updated",
            (u.chat_id, u.to_json(), time.time()))
        await self.db.commit()

    async def all_users(self) -> list[UserState]:
        async with self.db.execute("SELECT chat_id, state FROM users") as cur:
            rows = await cur.fetchall()
        return [UserState.from_json(cid, st) for cid, st in rows]

    # --- кэш отчётов ---------------------------------------------------------
    async def save_reports(self, reports: list[StationReport]) -> None:
        now = time.time()
        await self.db.executemany(
            "INSERT OR REPLACE INTO reports(source, source_id, payload, fetched) VALUES(?,?,?,?)",
            [(r.source, r.source_id, json.dumps(report_to_dict(r), ensure_ascii=False), now)
             for r in reports])
        await self.db.commit()

    async def load_reports(self, max_age_s: float = 24 * 3600) -> list[StationReport]:
        cutoff = time.time() - max_age_s
        async with self.db.execute("SELECT payload FROM reports WHERE fetched>=?", (cutoff,)) as cur:
            rows = await cur.fetchall()
        out = []
        for (payload,) in rows:
            try:
                out.append(report_from_dict(json.loads(payload)))
            except Exception:  # noqa: BLE001 — битую запись просто пропускаем
                continue
        return out

    async def purge_reports(self, max_age_s: float = 3 * 24 * 3600) -> None:
        await self.db.execute("DELETE FROM reports WHERE fetched<?", (time.time() - max_age_s,))
        await self.db.commit()
