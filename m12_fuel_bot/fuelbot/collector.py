"""Сбор данных из всех источников по участкам трассы впереди активных поездок."""
from __future__ import annotations

import asyncio
import json
import logging
import time
from pathlib import Path

from .aggregator import Station, merge_reports
from .geo import Route
from .models import Avail, FuelReport, StationReport, normalize_brand
from .sources.base import Source
from .storage import Storage

log = logging.getLogger(__name__)


def load_osm_base(path: Path) -> list[StationReport]:
    """Статичная база АЗС вдоль трассы из OpenStreetMap (собирается tools/build_route.py)."""
    if not path.exists():
        return []
    data = json.loads(path.read_text(encoding="utf-8"))
    out = []
    for s in data.get("stations", []):
        fuels = [FuelReport(f"АИ-{o}", Avail.UNKNOWN) for o in s.get("octanes", [])]
        out.append(StationReport(
            source="osm", source_id=str(s["id"]), lat=s["lat"], lon=s["lon"],
            brand=normalize_brand(s.get("brand"), s.get("name"), s.get("operator")),
            name=s.get("name") or s.get("brand"), fuels=fuels, assortment_only=True))
    return out


class Collector:
    def __init__(self, route: Route, storage: Storage, sources: list[Source],
                 osm_path: Path | None = None):
        self.route = route
        self.storage = storage
        self.sources = sources
        self.osm_path = osm_path
        self.reports: dict[tuple[str, str], StationReport] = {}
        self.stations: list[Station] = []
        self.data_ts: float | None = None
        self._tile_ts: dict[tuple[str, int], float] = {}
        self._lock = asyncio.Lock()

    async def load_cache(self) -> None:
        if self.osm_path:
            for r in load_osm_base(self.osm_path):
                self.reports[(r.source, r.source_id)] = r
        for r in await self.storage.load_reports():
            self.reports[(r.source, r.source_id)] = r
        self.rebuild()
        log.info("loaded %d cached reports, %d stations", len(self.reports), len(self.stations))

    def rebuild(self) -> None:
        self.stations = merge_reports(list(self.reports.values()), self.route)

    def station_by_key(self, key: str) -> Station | None:
        return next((s for s in self.stations if s.key == key), None)

    def _tiles_for(self, src: Source, segments: list[tuple[float, float]]) -> list[int]:
        """Участки трассы для запроса; сначала ближайшие к началу сегментов (к водителю)."""
        step = src.tile_step_km
        dist: dict[int, float] = {}
        for a, b in segments:
            if src.max_ahead_km and abs(b - a) > src.max_ahead_km:
                b = a + (src.max_ahead_km if b > a else -src.max_ahead_km)
            lo, hi = sorted((a, b))
            lo, hi = max(0.0, lo), min(self.route.length_km, hi)
            for i in range(int(lo // step), int(hi // step) + 1):
                d = abs((i + 0.5) * step - a)
                dist[i] = min(dist.get(i, d), d)
        return sorted(dist, key=dist.get)

    async def refresh(self, segments: list[tuple[float, float]], force: bool = False) -> bool:
        """Обновляет участки трассы; возвращает True, если данные изменились."""
        if not segments or not self.sources:
            return False
        async with self._lock:
            now = time.time()
            jobs = []
            for src in self.sources:
                due = [i for i in self._tiles_for(src, segments)
                       if force or now - self._tile_ts.get((src.name, i), 0) >= src.min_interval_s]
                if due:
                    jobs.append(self._refresh_source(src, due))
            if not jobs:
                return False
            results = await asyncio.gather(*jobs)
            fresh = [r for res in results for r in res]
            if not fresh:
                return False
            for r in fresh:
                self.reports[(r.source, r.source_id)] = r
            await self.storage.save_reports(fresh)
            self.rebuild()
            self.data_ts = time.time()
            return True

    async def _refresh_source(self, src: Source, tiles: list[int]) -> list[StationReport]:
        out: list[StationReport] = []
        for i in tiles:
            km_from, km_to = i * src.tile_step_km, (i + 1) * src.tile_step_km
            out.extend(await src.fetch(self.route, km_from, min(km_to, self.route.length_km)))
            self._tile_ts[(src.name, i)] = time.time()
        return out

    def health(self) -> list[dict]:
        return [{"name": s.name, "title": s.title, "last_ok": s.last_ok, "error": s.last_error,
                 "count": s.last_count} for s in self.sources]
