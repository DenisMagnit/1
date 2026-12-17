"""Сквозной сценарий через обработчики бота с поддельным Telegram."""
import json
from datetime import datetime, timedelta, timezone
from itertools import count

import pytest
from aiogram.types import Message

from fuelbot.bot import App
from fuelbot.config import Settings
from fuelbot.models import Avail, FuelReport, StationReport, utcnow
from tests.test_core import LAT, PTS, lon_at


class FakeBot:
    def __init__(self):
        self.sent, self.edited = [], []
        self._ids = count(1000)

    async def send_message(self, chat_id, text, **kw):
        mid = next(self._ids)
        self.sent.append(text)
        return type("M", (), {"message_id": mid})()

    async def edit_message_text(self, text, chat_id=None, message_id=None, **kw):
        self.edited.append(text)


def _msg(mid, lat, lon, ts, edit_ts=None, live=None):
    d = {"message_id": mid, "date": int(ts), "chat": {"id": 42, "type": "private"},
         "from": {"id": 42, "is_bot": False, "first_name": "T"},
         "location": {"latitude": lat, "longitude": lon}}
    if live:
        d["location"]["live_period"] = live
    if edit_ts:
        d["edit_date"] = int(edit_ts)
    return Message.model_validate(d)


@pytest.fixture
def app(tmp_path):
    route = {"name": "М-12", "points": PTS, "forward_label": "от Москвы", "backward_label": "на Москву",
             "places": [{"km": 0, "name": "Москва"}, {"km": 300, "name": "Середина"}]}
    (tmp_path / "route.json").write_text(json.dumps(route), encoding="utf-8")
    s = Settings(bot_token="123456:TEST", db_path=tmp_path / "db.sqlite3",
                 route_path=tmp_path / "route.json", stations_path=tmp_path / "none.json",
                 enabled_sources=set())
    a = App(s)
    a.bot = FakeBot()
    return a


def _rep(sid, km, status, north_m=-80, age=10):
    now = utcnow()
    return StationReport(source="gdebenz", source_id=sid, lat=LAT + north_m / 111_000, lon=lon_at(km),
                         brand="lukoil", fuels=[FuelReport("АИ-95", status)],
                         observed_at=now - timedelta(minutes=age))


@pytest.mark.asyncio
async def test_live_trip(app):
    await app.storage.open()
    for r in [_rep("a", 140, Avail.YES), _rep("b", 230, Avail.NO), _rep("c", 420, Avail.YES)]:
        app.collector.reports[(r.source, r.source_id)] = r
    app.collector.rebuild()

    u = await app.user(42)
    u.car.tank_l, u.car.consumption_l100, u.car.reserve_l, u.car_set = 50, 10, 5, True
    u.fuel.set_level(30, u.car)   # 250 км без резерва

    t0 = datetime.now(timezone.utc).timestamp() - 600
    await app._on_location(_msg(1, LAT, lon_at(100), t0, live=0x7FFFFFFF), edited=False)
    assert app.bot.sent, "первая точка должна прислать сводку"
    first = app.bot.sent[-1]
    assert "Остаток" not in first and "км 140" in first

    # Едем 20 км за 12 минут (живая геопозиция приходит правками сообщения).
    await app._on_location(_msg(1, LAT, lon_at(110), t0, edit_ts=t0 + 360), edited=True)
    await app._on_location(_msg(1, LAT, lon_at(120), t0, edit_ts=t0 + 720), edited=True)
    u = await app.user(42)
    assert u.tracker.direction == 1
    assert 19 < u.fuel.odo_km < 21
    assert abs(u.fuel.current_l(u.car) - 28) < 0.2

    plan = await app.evaluate(u)
    assert plan.recommended is None or plan.recommended.st.key == "gdebenz:a"
    keys = set(u.alerts_sent)
    assert "last:gdebenz:a" in keys, keys     # дальше 95 подтверждён только за пределами запаса
    texts = "\n".join(app.bot.sent)
    assert "Последний надёжный вариант" in texts

    # Заправились полностью — предупреждения про топливо сбрасываются.
    app.users[42].fuel.refuel(u.car, full=True)
    app.users[42].reset_fuel_alerts()
    assert not [k for k in app.users[42].alerts_sent if k.startswith("last:")]
    await app.storage.close()
