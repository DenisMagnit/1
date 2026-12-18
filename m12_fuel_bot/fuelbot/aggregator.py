"""Сведение отчётов разных источников в станции и вердикт «есть ли АИ-95+ прямо сейчас»."""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from datetime import datetime

from .geo import Projection, Route, haversine_m
from .models import Avail, StationReport, brand_title, utcnow

SOURCE_TITLES = {
    "gdebenz": "ГдеБенз",
    "yandex": "Яндекс Заправки",
    "gazpromneft": "Газпромнефть",
    "lukoil": "Лукойл",
    "tatneft": "Татнефть",
    "osm": "OSM",
}

# Насколько доверяем статусу из источника (до поправки на свежесть).
SOURCE_WEIGHT = {
    "yandex": 1.0,       # заказы в приложении + опросы водителей
    "gdebenz": 0.8,      # народные отметки
    "gazpromneft": 1.2,  # официальные данные сети (если отдают наличие, а не только ассортимент)
    "lukoil": 1.2,
    "tatneft": 1.2,
}
# Время «полураспада» доверия к отметке, часы.
FRESH_TAU_H = {"yandex": 1.5, "gdebenz": 1.5}
DEFAULT_TAU_H = 3.0
MAX_STATUS_AGE_H = 6.0     # старше — статус не учитываем
MAX_QUEUE_AGE_H = 1.5      # очередь быстро устаревает
CONFIRMED_MAX_AGE_MIN = 180  # «подтверждено» — отметка «есть» не старше 3 ч

# Приоритет источника для стабильного ключа станции.
_KEY_PRIORITY = ["gazpromneft", "lukoil", "tatneft", "osm", "yandex", "gdebenz"]
_RANK = {Avail.YES: 3, Avail.LOW: 2, Avail.UNKNOWN: 1, Avail.NO: 0}
MAJOR_BRANDS = {"gazpromneft", "lukoil", "tatneft", "rosneft", "bashneft", "tnk", "teboil", "taif"}


@dataclass
class Evidence:
    source: str
    status: Avail
    label: str
    age_min: int


@dataclass
class Verdict:
    status: Avail = Avail.UNKNOWN          # лучший статус среди марок 95+
    grades: dict[int, Avail] = field(default_factory=dict)   # октан -> статус
    labels: dict[int, str] = field(default_factory=dict)     # октан -> название («G-Drive 100»)
    prices: dict[int, float] = field(default_factory=dict)
    sells_target: bool = False             # 95+ есть в ассортименте хотя бы по одному источнику
    assumed_assortment: bool = False       # ассортимент неизвестен, предполагаем по бренду
    confidence: float = 0.0
    conflict: bool = False
    newest_age_min: int | None = None
    queue_min: int | None = None
    queue_text: str | None = None
    limit_l: int | None = None
    is_open: bool | None = None
    note: str | None = None
    evidence: list[Evidence] = field(default_factory=list)

    newest_yes_age_min: int | None = None  # самая свежая отметка «есть» по 95+

    @property
    def confirmed(self) -> bool:
        """«Есть» по отметке не старше CONFIRMED_MAX_AGE_MIN: на такое можно планировать заправку."""
        return (self.status == Avail.YES and not self.conflict
                and self.newest_yes_age_min is not None
                and self.newest_yes_age_min <= CONFIRMED_MAX_AGE_MIN)

    @property
    def probable(self) -> bool:
        """Нет свежих данных, но марка в ассортименте — «скорее всего есть»."""
        return self.status in (Avail.UNKNOWN, Avail.LOW) and self.sells_target


@dataclass
class Station:
    key: str
    lat: float
    lon: float
    brand: str | None
    name: str | None
    address: str | None
    reports: list[StationReport]
    proj: Projection | None = None
    verdict: Verdict = field(default_factory=Verdict)

    @property
    def title(self) -> str:
        base = brand_title(self.brand, self.name)
        if not self.brand and self.name and "азс" not in self.name.lower():
            nm = self.name.strip()
            return f"АЗС «{nm}»" if len(nm) <= 40 else "АЗС"
        if self.name and self.brand and self.name.lower() not in base.lower():
            nm = self.name.strip()
            if len(nm) <= 40:
                return f"{base} «{nm}»" if not nm.lower().startswith(base.lower()) else nm
        return base

    @property
    def sources(self) -> list[str]:
        return sorted({r.source for r in self.reports})


def _age_h(r: StationReport, now: datetime) -> float:
    t = r.observed_at or r.fetched_at
    return max(0.0, (now - t).total_seconds() / 3600.0)


def compute_verdict(reports: list[StationReport], now: datetime | None = None) -> Verdict:
    now = now or utcnow()
    v = Verdict()
    # octane -> status -> score
    scores: dict[int, dict[Avail, float]] = {}
    newest: float | None = None
    queue_best: tuple[float, StationReport] | None = None
    for r in reports:
        age = _age_h(r, now)
        if r.is_open is not None and (r.assortment_only or age <= MAX_STATUS_AGE_H):
            # Сеть (официально) — без срока давности; отметки водителей — только свежие.
            if v.is_open is None or not r.assortment_only:
                v.is_open = r.is_open
        for f in r.fuels:
            if not f.is_target:
                continue
            o = f.octane
            v.sells_target = True
            v.labels.setdefault(o, f.label)
            if f.price:
                v.prices.setdefault(o, f.price)
            if r.assortment_only or f.status == Avail.UNKNOWN:
                continue
            if age > MAX_STATUS_AGE_H:
                continue
            tau = FRESH_TAU_H.get(r.source, DEFAULT_TAU_H)
            w = SOURCE_WEIGHT.get(r.source, 0.6) * r.weight * math.exp(-age / tau)
            scores.setdefault(o, {}).setdefault(f.status, 0.0)
            scores[o][f.status] += w
            v.evidence.append(Evidence(r.source, f.status, f.label, int(age * 60)))
            newest = age if newest is None else min(newest, age)
            if f.status == Avail.YES:
                m = int(age * 60)
                v.newest_yes_age_min = m if v.newest_yes_age_min is None else min(v.newest_yes_age_min, m)
        if (r.queue_min is not None or r.queue_text) and age <= MAX_QUEUE_AGE_H:
            if queue_best is None or age < queue_best[0]:
                queue_best = (age, r)
        if r.limit_l and age <= MAX_STATUS_AGE_H and v.limit_l is None:
            v.limit_l = r.limit_l
        if r.note and age <= MAX_STATUS_AGE_H and v.note is None:
            v.note = r.note

    total_best = 0.0
    for o, sc in scores.items():
        status, best = max(sc.items(), key=lambda kv: (kv[1], _RANK[kv[0]]))
        total = sum(sc.values())
        yes, no = sc.get(Avail.YES, 0.0), sc.get(Avail.NO, 0.0)
        if yes > 0 and no > 0 and min(yes, no) / max(yes, no) > 0.5:
            v.conflict = True
            status = Avail.LOW  # противоречивые данные — считаем «под вопросом»
        v.grades[o] = status
        total_best = max(total_best, best / total * min(1.0, total))
    for o in v.labels:
        v.grades.setdefault(o, Avail.UNKNOWN)
    if v.grades:
        v.status = max(v.grades.values(), key=lambda s: _RANK[s])
    if v.is_open is False and v.status != Avail.YES:
        # Сеть пометила АЗС как неработающую, а свежих «есть» от водителей нет.
        v.status = Avail.NO
        v.grades = {o: Avail.NO for o in v.grades} or v.grades
    v.confidence = round(total_best, 2)
    v.newest_age_min = None if newest is None else int(newest * 60)
    if queue_best:
        v.queue_min = queue_best[1].queue_min
        v.queue_text = queue_best[1].queue_text
    v.evidence.sort(key=lambda e: e.age_min)
    return v


def _station_key(reports: list[StationReport]) -> str:
    best = min(reports, key=lambda r: (_KEY_PRIORITY.index(r.source)
                                       if r.source in _KEY_PRIORITY else 99, r.source_id))
    return f"{best.source}:{best.source_id}"


def merge_reports(reports: list[StationReport], route: Route | None = None,
                  now: datetime | None = None, max_offset_m: float = 6000.0) -> list[Station]:
    """Склеивает отчёты об одной и той же АЗС из разных источников."""
    # Сначала источники с точными координатами и брендом — они задают «якоря».
    order = sorted(reports, key=lambda r: (_KEY_PRIORITY.index(r.source)
                                           if r.source in _KEY_PRIORITY else 99))
    clusters: list[list[StationReport]] = []
    centers: list[tuple[float, float, str | None]] = []
    grid: dict[tuple[int, int], list[int]] = {}

    def cell(lat: float, lon: float) -> tuple[int, int]:
        return int(lat * 200), int(lon * 100)  # ~550 м x ~600 м на широте 55°

    for r in order:
        c = cell(r.lat, r.lon)
        best: tuple[float, int] | None = None
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                for idx in grid.get((c[0] + dx, c[1] + dy), ()):
                    lat, lon, brand = centers[idx]
                    d = haversine_m(lat, lon, r.lat, r.lon)
                    if brand and r.brand and brand != r.brand and d > 25:
                        continue
                    # Две разные АЗС одного источника не склеиваем.
                    if any(x.source == r.source and x.source_id != r.source_id for x in clusters[idx]):
                        continue
                    thr = 150.0 if (brand and r.brand) else 80.0
                    if d <= thr and (best is None or d < best[0]):
                        best = (d, idx)
        if best is None:
            clusters.append([r])
            centers.append((r.lat, r.lon, r.brand))
            grid.setdefault(c, []).append(len(clusters) - 1)
        else:
            idx = best[1]
            clusters[idx].append(r)
            lat, lon, brand = centers[idx]
            centers[idx] = (lat, lon, brand or r.brand)

    stations = []
    for cl, (lat, lon, brand) in zip(clusters, centers):
        name = next((r.name for r in cl if r.name and r.source not in ("osm",)), None) or \
            next((r.name for r in cl if r.name), None)
        address = next((r.address for r in cl if r.address), None)
        st = Station(key=_station_key(cl), lat=lat, lon=lon, brand=brand, name=name,
                     address=address, reports=cl)
        if route is not None:
            st.proj = route.project(lat, lon, max_offset_m=max_offset_m)
            if st.proj is None:
                continue
        st.verdict = compute_verdict(cl, now)
        if not st.verdict.labels and brand in MAJOR_BRANDS:
            # Ассортимента в данных нет, но крупные сети на трассах практически всегда продают 95.
            st.verdict.sells_target = True
            st.verdict.assumed_assortment = True
        stations.append(st)
    return stations
