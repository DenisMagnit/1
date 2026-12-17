"""Общие структуры данных: отчёты источников, станции, вердикты по топливу."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from enum import Enum


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


class Avail(str, Enum):
    YES = "yes"          # топливо есть
    LOW = "low"          # мало / лимит / перебои
    NO = "no"            # нет
    UNKNOWN = "unknown"  # данных нет (но марка числится в ассортименте)


# Октановое число, начиная с которого топливо нам подходит ("АИ-95 и выше").
MIN_OCTANE = 95

_OCTANE_RE = re.compile(r"(?<!\d)(9[2-9]|10[0-9])(?!\d)")
_DIESEL_RE = re.compile(r"(дт|диз|diesel|\bdt\b|евро\s*дт)", re.IGNORECASE)
_GAS_RE = re.compile(r"(газ|пропан|метан|lpg|cng|спбт)", re.IGNORECASE)


def octane_of(label: str) -> int | None:
    """Октановое число по названию топлива: "АИ-95", "G-Drive 100", "ЭКТО 100", "Pulsar 95".

    Для дизеля и газа возвращает None.
    """
    if not label:
        return None
    if _DIESEL_RE.search(label) or _GAS_RE.search(label):
        return None
    m = _OCTANE_RE.search(label)
    return int(m.group(1)) if m else None


@dataclass
class FuelReport:
    label: str                   # исходное название: "АИ-95", "G-Drive 100"
    status: Avail = Avail.UNKNOWN
    price: float | None = None

    @property
    def octane(self) -> int | None:
        return octane_of(self.label)

    @property
    def is_target(self) -> bool:
        o = self.octane
        return o is not None and o >= MIN_OCTANE


@dataclass
class StationReport:
    """Что один источник знает про одну АЗС."""
    source: str                  # gdebenz | yandex | gazpromneft | lukoil | tatneft | osm
    source_id: str
    lat: float
    lon: float
    brand: str | None = None     # нормализованный бренд, см. normalize_brand
    name: str | None = None
    address: str | None = None
    fuels: list[FuelReport] = field(default_factory=list)
    queue_min: int | None = None        # оценка очереди в минутах
    queue_text: str | None = None       # как источник формулирует очередь
    limit_l: int | None = None          # лимит литров в одни руки
    is_open: bool | None = None
    observed_at: datetime | None = None  # когда наблюдение сделано (для народных данных)
    fetched_at: datetime = field(default_factory=utcnow)
    # Официальный ассортимент (сайт сети) — «марка продаётся на АЗС», а не «есть прямо сейчас».
    assortment_only: bool = False
    url: str | None = None
    weight: float = 1.0                  # множитель доверия (например, по числу подтверждений)
    note: str | None = None              # пояснение источника («Перерыв до 1 ч»)


_BRANDS = [
    ("gazpromneft", ("газпромнефть", "газпром нефть", "gazpromneft", "gazprom neft", "гпн", "g-drive", "опти", "opti")),
    ("lukoil", ("лукойл", "lukoil")),
    ("tatneft", ("татнефть", "tatneft", "татнефтьазс")),
    ("rosneft", ("роснефть", "rosneft")),
    ("bashneft", ("башнефть", "bashneft")),
    ("tnk", ("тнк", "tnk")),
    ("teboil", ("teboil", "тебойл")),
    ("neste", ("neste", "несте")),
    ("shell", ("shell", "шелл")),
    ("irbis", ("ирбис", "irbis")),
    ("taif", ("таиф", "taif")),
    ("tatneft", ("tatneft",)),
]

BRAND_TITLES = {
    "gazpromneft": "Газпромнефть",
    "lukoil": "Лукойл",
    "tatneft": "Татнефть",
    "rosneft": "Роснефть",
    "bashneft": "Башнефть",
    "tnk": "ТНК",
    "teboil": "Teboil",
    "neste": "Neste",
    "shell": "Shell",
    "irbis": "Ирбис",
    "taif": "ТАИФ-НК",
}


def normalize_brand(*texts: str | None) -> str | None:
    """Бренд по любому из текстов (бренд, название, оператор)."""
    for text in texts:
        if not text:
            continue
        low = text.lower()
        for key, needles in _BRANDS:
            if any(n in low for n in needles):
                return key
    return None


def brand_title(brand: str | None, fallback: str | None = None) -> str:
    if brand and brand in BRAND_TITLES:
        return BRAND_TITLES[brand]
    return fallback or "АЗС"
