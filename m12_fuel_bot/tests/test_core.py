from datetime import timedelta

import pytest

from fuelbot.aggregator import compute_verdict, merge_reports
from fuelbot.fuel import Car, FuelState, parse_level
from fuelbot.geo import Place, Route, haversine_m
from fuelbot.models import Avail, FuelReport, StationReport, normalize_brand, octane_of, utcnow
from fuelbot.planner import build_plan
from fuelbot.render import dashboard
from fuelbot.tracker import Tracker

# Синтетическая «трасса»: прямая на восток по широте 56°, ~600 км.
LAT = 56.0
PTS = [(LAT, 38.0 + i * 0.1) for i in range(97)]
ROUTE = Route(PTS, places=[Place(0, "Москва"), Place(300, "Середина"), Place(600, "Конец")],
              junctions=[0, 50, 100, 150, 200, 250, 300, 350, 400, 450, 500, 550, 600])
KM_PER_DEG = haversine_m(LAT, 38.0, LAT, 39.0) / 1000


def lon_at(km):
    return 38.0 + km / KM_PER_DEG


def rep(src, sid, km, north_m=-80, brand="lukoil", status=Avail.YES, age_min=10, label="АИ-95",
        assortment=False, queue=None):
    now = utcnow()
    return StationReport(source=src, source_id=sid, lat=LAT + north_m / 111_000, lon=lon_at(km),
                         brand=brand, fuels=[FuelReport(label, status)], queue_min=queue,
                         observed_at=now - timedelta(minutes=age_min), fetched_at=now,
                         assortment_only=assortment)


def test_octane_and_brand():
    assert octane_of("АИ-95") == 95
    assert octane_of("G-Drive 100") == 100
    assert octane_of("ЭКТО 100") == 100
    assert octane_of("Аи-92") == 92
    assert octane_of("ДТ Евро") is None
    assert octane_of("Газ пропан") is None
    assert normalize_brand("АЗС Газпромнефть №123") == "gazpromneft"
    assert normalize_brand(None, "LUKOIL") == "lukoil"


def test_projection_km_and_side():
    pr = ROUTE.project(LAT + 0.001, lon_at(120))   # ~110 м к северу = слева при движении на восток
    assert abs(pr.km - 120) < 0.5
    assert 100 < pr.offset_m < 125
    assert pr.side == 1
    assert pr.side_for(+1) == -1   # на восток: север — слева (встречка)
    assert pr.side_for(-1) == +1   # на Москву: север — справа


def test_parse_level():
    car = Car(tank_l=60, consumption_l100=10)
    assert parse_level("30", car) == 30
    assert parse_level("30 л", car) == 30
    assert parse_level("50%", car) == 30
    assert parse_level("1/2", car) == 30
    assert parse_level("полный", car) == 60
    assert parse_level("300 км", car) == 30
    with pytest.raises(ValueError):
        parse_level("много", car)


def test_fuel_learning():
    car = Car(tank_l=50, consumption_l100=8)
    f = FuelState()
    f.refuel(car, full=True)
    f.add_distance(400)
    assert abs(f.current_l(car) - 18) < 0.01
    note = f.refuel(car, liters=40, full=True)   # 40 л на 400 км = 10 л/100
    assert note and "10.0" in note
    assert f.consumption(car) > 8
    assert f.current_l(car) == 50


def test_verdict_freshness_and_conflict():
    old_no = rep("gdebenz", "1", 100, status=Avail.NO, age_min=300)
    fresh_yes = rep("yandex", "2", 100, status=Avail.YES, age_min=10)
    v = compute_verdict([old_no, fresh_yes])
    assert v.status == Avail.YES and not v.conflict
    v2 = compute_verdict([rep("gdebenz", "1", 100, status=Avail.NO, age_min=5),
                          rep("yandex", "2", 100, status=Avail.YES, age_min=5)])
    assert v2.conflict and v2.status == Avail.LOW
    v3 = compute_verdict([rep("lukoil", "3", 100, status=Avail.UNKNOWN, assortment=True)])
    assert v3.status == Avail.UNKNOWN and v3.sells_target and v3.probable
    v4 = compute_verdict([rep("gdebenz", "1", 100, status=Avail.NO, age_min=60 * 7)])
    assert v4.status == Avail.UNKNOWN  # слишком старая отметка


def test_merge_across_sources():
    reports = [rep("lukoil", "L1", 100, assortment=True, status=Avail.UNKNOWN),
               rep("gdebenz", "g1", 100.05, status=Avail.YES),
               rep("yandex", "y1", 100.02, status=Avail.YES, brand=None),
               rep("lukoil", "L2", 100.1, north_m=80, assortment=True, status=Avail.UNKNOWN)]
    st = merge_reports(reports, ROUTE)
    assert len(st) == 2
    main = next(s for s in st if s.key == "lukoil:L1")
    assert {r.source for r in main.reports} == {"lukoil", "gdebenz", "yandex"}
    assert main.verdict.status == Avail.YES


def _trip(km_now, fuel_l, stations, direction=1):
    car = Car(tank_l=50, consumption_l100=10, reserve_l=5)
    fuel = FuelState()
    fuel.set_level(fuel_l, car)
    tr = Tracker()
    tr.update(ROUTE, 1000, LAT, lon_at(km_now - 2 * direction))
    tr.update(ROUTE, 1072, LAT, lon_at(km_now))
    pos = tr.position(ROUTE, 1080)
    assert tr.direction == direction
    return build_plan(ROUTE, stations, pos, tr.effective_direction, car, fuel, tr.speed_kmh), car


def test_plan_last_chance_and_opposite():
    stations = merge_reports([
        rep("yandex", "a", 120, status=Avail.YES),                 # справа по ходу, есть
        rep("yandex", "b", 130, north_m=150, status=Avail.YES),    # встречка
        rep("gdebenz", "c", 200, status=Avail.NO),                 # нет
        rep("yandex", "e", 330, status=Avail.YES),                 # только на резерве
        rep("yandex", "d", 380, status=Avail.YES),                 # не доехать
    ], ROUTE)
    plan, car = _trip(100, 25, stations)       # 25 л: 200 км без резерва, 250 с резервом
    assert plan.opposite_count == 1
    assert [round(v.ahead_km) for v in plan.views] == [20, 100, 230, 280]
    assert [v.reach for v in plan.views] == ["ok", "ok", "reserve", "no"]
    assert plan.next_confirmed_beyond.st.key == "yandex:e"
    assert plan.last_confirmed.st.key == "yandex:a"
    keys = [a.key for a in plan.alerts]
    assert "last:yandex:a" in keys
    assert plan.recommended.st.key == "yandex:a"
    text = dashboard(plan, ROUTE, 1080)
    assert "км 120" in text and "не хватит" in text
    assert "2gis.ru/?m=" in text and "rtext=~" in text


def test_plan_no_confirmed_alert_and_reverse_direction():
    stations = merge_reports([
        rep("gdebenz", "c", 50, north_m=80, status=Avail.NO),
        rep("lukoil", "L", 30, north_m=80, status=Avail.UNKNOWN, assortment=True),
    ], ROUTE)
    plan, _ = _trip(100, 12, stations, direction=-1)   # едем к Москве; справа — север
    assert plan.direction == -1
    assert [round(v.ahead_km) for v in plan.views] == [50, 70]
    assert any(a.key.startswith("noconf:") for a in plan.alerts)
    assert any(a.key.startswith("low:") for a in plan.alerts)


def test_dead_reckoning():
    tr = Tracker()
    tr.update(ROUTE, 0, LAT, lon_at(100))
    tr.update(ROUTE, 600, LAT, lon_at(115))   # 15 км за 10 мин = 90 км/ч
    assert 80 < tr.speed_kmh < 100
    pos = tr.position(ROUTE, 600 + 1800)       # 30 мин без связи
    assert pos.estimated and 155 < pos.km < 165
    assert 40 < pos.extra_km < 50


def test_jitter_does_not_add_distance():
    tr = Tracker()
    tr.update(ROUTE, 0, LAT, lon_at(100))
    d = tr.update(ROUTE, 60, LAT + 0.0001, lon_at(100))
    assert d == 0.0


def test_undivided_tail_and_destination():
    # Та же прямая, но с 300-го км — обычная дорога, а конец маршрута — «Уфа».
    route = Route(PTS, places=[Place(0, "Москва")], junctions=[0, 100, 200, 300],
                  divided_until_km=300, origin="Москва", destination="Уфа")
    stations = merge_reports([
        rep("yandex", "m", 250, north_m=150, status=Avail.YES),   # М-12, встречка
        rep("yandex", "r", 350, north_m=150, status=Avail.YES),   # обычная дорога, «через дорогу»
        rep("yandex", "s", 340, north_m=-2500, status=Avail.YES), # в стороне от обычной дороги
    ], route)
    car = Car(tank_l=50, consumption_l100=10, reserve_l=5)
    fuel = FuelState()
    fuel.set_level(20, car)
    tr = Tracker()
    tr.update(route, 0, LAT, lon_at(198))
    tr.update(route, 80, LAT, lon_at(200))
    plan = build_plan(route, stations, tr.position(route, 90), tr.effective_direction, car, fuel)
    keys = [v.st.key for v in plan.views]
    assert "yandex:m" not in keys and plan.opposite_count == 1
    assert "yandex:r" in keys
    side = next(v for v in plan.views if v.st.key == "yandex:s")
    assert 5 < side.detour_km < 8            # без крюка через развязку: просто туда-обратно
    left = route.length_km - 200
    assert plan.end_name == "Уфа" and abs(plan.remaining_km - left) < 0.5
    assert not plan.enough_to_end            # 150 км запаса на ~400 км — не хватит

    fuel.set_level(50, car)                  # 450 км без резерва — хватит до Уфы
    plan = build_plan(route, stations, tr.position(route, 90), tr.effective_direction, car, fuel)
    assert plan.enough_to_end and plan.alerts == [] and plan.recommended is None
    assert f"До Уфы ~{left:.0f} км — топлива хватит" in dashboard(plan, route, 90)
