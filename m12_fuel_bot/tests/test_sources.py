import json
from datetime import datetime, timezone
from pathlib import Path

from fuelbot.models import Avail
from fuelbot.sources.gdebenz import _grid, parse_station

FIX = Path(__file__).parent / "fixtures"
NOW = datetime(2026, 12, 17, 15, 5, tzinfo=timezone.utc)


def _gdb():
    return json.loads((FIX / "gdebenz_nearby.json").read_text(encoding="utf-8"))["stations"]


def _fuel(r, octane):
    return next((f for f in r.fuels if f.octane == octane and "премиум" not in f.label), None)


def test_grid_rounding():
    assert _grid(55.76) == "55.75"
    assert _grid(37.62) == "37.60"
    assert _grid(40.9) == "40.90"


def test_gdebenz_closed_station():
    r = parse_station(_gdb()[0], NOW)
    assert r.is_open is False
    assert r.note == "Заправка не работает"
    assert _fuel(r, 95).status == Avail.NO
    assert r.observed_at.tzinfo is not None


def test_gdebenz_queue_and_limit():
    r = parse_station(_gdb()[1], NOW)
    assert _fuel(r, 95).status == Avail.YES
    assert _fuel(r, 98).status == Avail.YES
    assert r.queue_min == 10 and "до 15" in r.queue_text
    assert r.limit_l == 50


def test_gdebenz_diesel_only_means_no_95():
    r = parse_station(_gdb()[2], NOW)
    assert _fuel(r, 95).status == Avail.NO


def test_gdebenz_station_without_gasoline_has_no_target_fuels():
    r = parse_station(_gdb()[3], NOW)
    assert not [f for f in r.fuels if f.is_target]


def test_gdebenz_fuels_now_has_priority_and_queue_parsed():
    r = parse_station(_gdb()[4], NOW)
    assert _fuel(r, 95).status == Avail.YES
    assert r.queue_min == 22


def test_gdebenz_unknown_status():
    raw = {"osm_id": "1", "name": "Лукойл", "brand": "Лукойл", "lat": 56.0, "lon": 40.0,
           "status": None, "detail": "", "fuels_now": "", "meta": {"f": ["92", "95", "100"]}}
    r = parse_station(raw, NOW)
    assert r.brand == "lukoil"
    assert {f.octane for f in r.fuels} == {95, 100}
    assert all(f.status == Avail.UNKNOWN for f in r.fuels)
    assert r.observed_at is None


def test_lukoil_fixture_shape():
    obj = json.loads((FIX / "lukoil_objects.json").read_text(encoding="utf-8"))[0]
    names = [f["Name"] for f in obj["Fuels"]]
    assert any("95" in n for n in names)
    assert "GasStationStatus" in obj["GasStation"]
