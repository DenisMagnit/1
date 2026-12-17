"""ГдеБЕНЗ (gdebenz.ru) — народная карта: наличие по маркам, очереди, лимиты, время отметки.

Используется метод /api/nearby (радиус 20 км, полные данные), который вызывает сам сайт.
Внимание: в robots.txt сайта раздел /api/ закрыт для роботов — см. README («Источники»).
"""
from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone

from ..models import Avail, FuelReport, StationReport, normalize_brand, utcnow
from .base import Source

BASE = "https://gdebenz.ru"
RADIUS_KM = 20

# Очередь из карточки → минуты (середина интервала).
_QUEUE = [
    (re.compile(r"очереди нет", re.I), 0),
    (re.compile(r"очередь до 15", re.I), 10),
    (re.compile(r"очередь 15.30", re.I), 22),
    (re.compile(r"очередь 30.60", re.I), 45),
    (re.compile(r"очередь 1.2 ч", re.I), 90),
    (re.compile(r"очередь больше 2", re.I), 150),
    (re.compile(r"большая очередь", re.I), 40),
]
_LIMIT = re.compile(r"лимит\s+(\d+)\s*л", re.I)
_PREMIUM = {"95+", "98", "100"}
_GASOLINE = ("92", "95", "95+", "98", "100")


def _grid(x: float) -> str:
    """Сайт округляет координаты до 0,05° (иначе отвечает редиректом)."""
    return f"{round(x * 20) / 20:.2f}"


def _parse_time(s: str | None) -> datetime | None:
    if not s:
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc)
    except ValueError:
        return None


def _tokens(text: str) -> set[str]:
    out = set()
    for t in re.split(r"[,\s]+", text or ""):
        t = t.strip().upper().replace("АИ-", "").replace("АИ", "")
        if t in _GASOLINE or t in ("ДТ", "DT"):
            out.add("ДТ" if t == "DT" else t)
    return out


def parse_station(s: dict, now: datetime | None = None) -> StationReport | None:
    now = now or utcnow()
    try:
        lat, lon = float(s["lat"]), float(s["lon"])
    except (KeyError, TypeError, ValueError):
        return None
    status = s.get("status")
    detail = s.get("detail") or ""
    parts = [p.strip() for p in detail.split("·")]
    head = parts[0] if parts else ""
    now_tokens = _tokens(s.get("fuels_now") or "") or (_tokens(head) if not re.search(r"[а-яё]{4,}", head, re.I) else set())
    meta = {str(x).upper() for x in ((s.get("meta") or {}).get("f") or [])}
    prices = s.get("prices_now") or {}

    grades = {g for g in _GASOLINE if g in meta or g in prices or g in now_tokens}
    grades = {g for g in grades if g != "92"}
    if not grades and not meta and not prices and status in ("yes", "queue", "low"):
        grades = {"95"}

    fuels = []
    for g in sorted(grades, key=lambda x: (x.rstrip("+"), x)):
        if status is None:
            st = Avail.UNKNOWN
        elif status == "no" or s.get("dt_only"):
            st = Avail.NO
        elif now_tokens:
            if g in now_tokens:
                st = Avail.LOW if status == "low" else Avail.YES
            else:
                # Водитель перечислил, что есть. 95 нет в списке — значит нет; про премиум — не уверены.
                st = Avail.UNKNOWN if g in _PREMIUM else Avail.NO
        else:
            st = (Avail.LOW if status == "low" else Avail.YES) if g == "95" else Avail.UNKNOWN
        price = None
        pr = prices.get(g)
        if isinstance(pr, dict) and pr.get("p"):
            t = _parse_time(pr.get("t"))
            if t and now - t < timedelta(days=7):
                price = float(pr["p"])
        label = "АИ-95 премиум" if g == "95+" else f"АИ-{g}"
        fuels.append(FuelReport(label, st, price))

    queue_min = None
    queue_text = None
    for rx, minutes in _QUEUE:
        m = next((p for p in parts if rx.search(p)), None)
        if m:
            queue_min, queue_text = minutes, m
            break
    if queue_min is None and status == "queue":
        queue_min, queue_text = 40, "большая очередь"
    lim = _LIMIT.search(detail)
    note = None
    if status == "no" and head and not _tokens(head):
        note = head  # «Заправка не работает», «Перерыв до 1 ч»
    confirmations = int(s.get("confirmations") or 0)
    weight = 0.8 if confirmations <= 1 else (1.0 if confirmations == 2 else 1.2)
    if s.get("conflict") == "yes":
        weight *= 0.5
    sid = str(s.get("osm_id") or s.get("id") or f"{lat:.5f},{lon:.5f}")
    return StationReport(
        source="gdebenz", source_id=sid, lat=lat, lon=lon,
        brand=normalize_brand(s.get("brand"), s.get("name")),
        name=s.get("name") or s.get("brand") or None, address=s.get("addr") or None,
        fuels=fuels, queue_min=queue_min, queue_text=queue_text,
        limit_l=int(lim.group(1)) if lim else None,
        is_open=False if (note and "не работает" in note.lower()) else None,
        observed_at=_parse_time(s.get("last_at")) if status else None,
        weight=weight, note=note, url=f"{BASE}/?osm={sid}")


class GdebenzSource(Source):
    name = "gdebenz"
    title = "ГдеБенз"
    min_interval_s = 8 * 60
    tile_step_km = 30.0         # центр участка ± 15 км; радиус запроса 20 км покрывает коридор ±5 км
    request_delay_s = 1.5
    max_ahead_km = 300.0        # отметки водителей быстро устаревают — дальше смысла нет

    async def fetch_segment(self, route, km_from: float, km_to: float) -> list[StationReport]:
        lat, lon = route.point_at_km((km_from + km_to) / 2)
        data = await self.get_json(f"{BASE}/api/nearby", params={
            "lat": _grid(lat), "lon": _grid(lon), "radius_km": RADIUS_KM, "full": 1})
        items = data.get("stations", []) if isinstance(data, dict) else data
        now = utcnow()
        out = []
        for s in items or []:
            if isinstance(s, dict) and (s.get("kind") in (None, "fuel")):
                r = parse_station(s, now)
                if r:
                    out.append(r)
        return out
