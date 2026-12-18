"""Собирает данные трассы М-12 из OpenStreetMap (Overpass API):

* data/m12_route.json — осевая линия в одном направлении (от Москвы), населённые пункты,
  развязки, привязка к километровым столбам;
* data/m12_stations.json — АЗС в коридоре 5 км от трассы (база, к которой цепляются живые статусы).

Запуск (нужен доступ к overpass-api.de):  python -m tools.build_route
"""
from __future__ import annotations

import argparse
import hashlib
import heapq
import json
import math
import os
import re
import statistics
import sys
import time
from pathlib import Path

import httpx

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from fuelbot.geo import Route, haversine_m  # noqa: E402

OVERPASS = ["https://overpass-api.de/api/interpreter",
            "https://overpass.private.coffee/api/interpreter",
            "https://maps.mail.ru/osm/tools/overpass/api/interpreter"]
UA = "m12-fuel-bot/1.0 (personal route builder)"


def overpass(query: str, timeout: int = 300) -> dict:
    cache_dir = os.environ.get("OVERPASS_CACHE")
    cache = None
    if cache_dir:
        cache = Path(cache_dir) / (hashlib.sha1(query.encode()).hexdigest() + ".json")
        if cache.exists():
            return json.loads(cache.read_text(encoding="utf-8"))
    data = _overpass_fetch(query, timeout)
    if cache:
        cache.parent.mkdir(parents=True, exist_ok=True)
        cache.write_text(json.dumps(data), encoding="utf-8")
    return data


def _overpass_fetch(query: str, timeout: int) -> dict:
    last = None
    for url in OVERPASS:
        for attempt in range(3):
            try:
                r = httpx.post(url, data={"data": query}, timeout=timeout + 30, headers={"User-Agent": UA})
                if r.status_code == 200:
                    try:
                        return r.json()
                    except ValueError:  # зеркало ответило ошибкой в HTML/XML
                        last = f"{url}: не JSON: {r.text[:300]}"
                else:
                    last = f"{url}: HTTP {r.status_code} {r.text[:200]}"
                print(f"overpass: {last}", file=sys.stderr)
            except httpx.HTTPError as e:
                last = f"{url}: {e}"
                print(f"overpass: {last}", file=sys.stderr)
            time.sleep(5 * (attempt + 1))
    raise SystemExit(f"Overpass недоступен: {last}")


def find_relations(ref_re: str) -> list[dict]:
    q = f"""[out:json][timeout:120];
relation["type"="route"]["route"="road"]["ref"~"{ref_re}"](50,30,62,65);
out tags;"""
    return overpass(q)["elements"]


def fetch_ways(rel_ids: list[int]) -> list[dict]:
    ids = ",".join(str(i) for i in rel_ids)
    q = f"""[out:json][timeout:300];
relation(id:{ids});
way(r);
out geom;"""
    return [e for e in overpass(q)["elements"] if e["type"] == "way"]


def build_graph(ways: list[dict], include_links: bool = False):
    coords: dict[int, tuple[float, float]] = {}
    adj: dict[int, list[tuple[int, float]]] = {}
    endpoints: set[int] = set()
    for w in ways:
        nodes, geom = w.get("nodes", []), w.get("geometry", [])
        if len(nodes) != len(geom) or len(nodes) < 2:
            continue
        tags = w.get("tags", {})
        hw = tags.get("highway", "")
        if hw.endswith("_link") and not include_links:
            continue
        oneway = tags.get("oneway") in ("yes", "1", "true") or (
            hw in ("motorway", "motorway_link") and tags.get("oneway") != "no")
        reverse = tags.get("oneway") == "-1"
        for n, g in zip(nodes, geom):
            coords[n] = (g["lat"], g["lon"])
        endpoints.update((nodes[0], nodes[-1]))
        seq = list(reversed(nodes)) if reverse else nodes
        for a, b in zip(seq, seq[1:]):
            d = haversine_m(*coords[a], *coords[b])
            adj.setdefault(a, []).append((b, d))
            if not oneway:
                adj.setdefault(b, []).append((a, d))
    # «Мостики» через разрывы в отношении: концы путей ближе 400 м соединяем со штрафом.
    ep = list(endpoints)
    cell = {}
    for n in ep:
        la, lo = coords[n]
        cell.setdefault((int(la * 200), int(lo * 100)), []).append(n)
    for n in ep:
        la, lo = coords[n]
        cx, cy = int(la * 200), int(lo * 100)
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                for m in cell.get((cx + dx, cy + dy), ()):
                    if m == n:
                        continue
                    d = haversine_m(la, lo, *coords[m])
                    if d < 400:
                        adj.setdefault(n, []).append((m, d * 3 + 50))
    return coords, adj


def shortest_path(adj, start: int, goal: int) -> list[int]:
    dist = {start: 0.0}
    prev: dict[int, int] = {}
    pq = [(0.0, start)]
    while pq:
        d, u = heapq.heappop(pq)
        if u == goal:
            break
        if d > dist.get(u, math.inf):
            continue
        for v, w in adj.get(u, ()):
            nd = d + w
            if nd < dist.get(v, math.inf):
                dist[v] = nd
                prev[v] = u
                heapq.heappush(pq, (nd, v))
    if goal not in dist:
        raise SystemExit("Не удалось связать трассу в одну линию (разрывы в данных OSM)")
    path = [goal]
    while path[-1] != start:
        path.append(prev[path[-1]])
    return path[::-1]


def multi_shortest_path(adj, starts: dict[int, float], goals: set[int]) -> list[int]:
    """Дейкстра от нескольких стартов (со стартовым штрафом) до ближайшей из целей."""
    dist = dict(starts)
    prev: dict[int, int] = {}
    pq = [(d, n) for n, d in starts.items()]
    heapq.heapify(pq)
    while pq:
        d, u = heapq.heappop(pq)
        if d > dist.get(u, math.inf):
            continue
        if u in goals:
            path = [u]
            while path[-1] in prev:
                path.append(prev[path[-1]])
            return path[::-1]
        for v, w in adj.get(u, ()):
            nd = d + w
            if nd < dist.get(v, math.inf):
                dist[v] = nd
                prev[v] = u
                heapq.heappush(pq, (nd, v))
    raise SystemExit("Не нашёл дорогу от трассы до пункта назначения")


def _nearest_nodes(coords, lat, lon, radius_m, limit=12):
    near = sorted((haversine_m(lat, lon, *c), n) for n, c in coords.items()
                  if abs(c[0] - lat) < radius_m / 90_000 and abs(c[1] - lon) < radius_m / 50_000)
    return [(n, d) for d, n in near[:limit] if d <= radius_m]


def branch_to_destination(pts: list[tuple[float, float]], exit_near: tuple[float, float],
                          dest: tuple[float, float]) -> tuple[list[tuple[float, float]], float]:
    """М-12 до съезда + путь по дорогам OSM до пункта назначения.

    Возвращает новую полилинию и км, до которого идёт трасса с разделительной полосой.
    """
    main = Route(pts)
    pe = main.project(*exit_near, max_offset_m=30_000)
    if pe is None:
        raise SystemExit("Точка съезда далеко от М-12")
    start_km = max(0.0, pe.km - 40.0)
    s_lat, s_lon = main.point_at_km(start_km)
    lats = [s_lat, exit_near[0], dest[0]]
    lons = [s_lon, exit_near[1], dest[1]]
    bbox = (min(lats) - 0.15, min(lons) - 0.2, max(lats) + 0.15, max(lons) + 0.2)
    q = f"""[out:json][timeout:300];
way["highway"~"^(motorway|motorway_link|trunk|trunk_link|primary|primary_link|secondary|secondary_link)$"]({bbox[0]:.4f},{bbox[1]:.4f},{bbox[2]:.4f},{bbox[3]:.4f});
out geom;"""
    ways = [e for e in overpass(q)["elements"] if e["type"] == "way"]
    print(f"branch ways: {len(ways)}", file=sys.stderr)
    coords, adj = build_graph(ways, include_links=True)
    # На прямых участках узлы OSM редкие (до километра) — берём кандидатов в радиусе 1,5 км.
    starts = {n: d * 2 for n, d in _nearest_nodes(coords, s_lat, s_lon, 1500, limit=20)}
    goals = {n for n, _ in _nearest_nodes(coords, *dest, 3000)}
    if not starts or not goals:
        raise SystemExit("Не нашёл узлы дорог у трассы или у пункта назначения")
    path = multi_shortest_path(adj, starts, goals)
    branch = [coords[n] for n in path]
    # Где путь уходит с М-12: первая точка дальше 80 м от оси трассы.
    exit_idx = next((i for i, c in enumerate(branch)
                     if (main.project(*c, max_offset_m=2000) or pe).offset_m > 80), len(branch) - 1)
    head = [p for p in pts if (main.project(*p, max_offset_m=10) or pe).km < start_km]
    combined = simplify(head + branch)
    divided_until = Route(simplify(head + branch[:exit_idx + 1])).length_km
    return combined, divided_until


def simplify(points: list[tuple[float, float]], tol_m: float = 15.0) -> list[tuple[float, float]]:
    """Дуглас–Пекер в локальной метрике."""
    if len(points) < 3:
        return points
    lat0 = sum(p[0] for p in points) / len(points)
    kx, ky = math.cos(math.radians(lat0)) * 111_320.0, 110_574.0
    xy = [(lo * kx, la * ky) for la, lo in points]
    keep = [False] * len(points)
    keep[0] = keep[-1] = True
    stack = [(0, len(points) - 1)]
    while stack:
        a, b = stack.pop()
        (x1, y1), (x2, y2) = xy[a], xy[b]
        dx, dy = x2 - x1, y2 - y1
        L = math.hypot(dx, dy) or 1e-9
        best, idx = 0.0, None
        for i in range(a + 1, b):
            x, y = xy[i]
            d = abs(dy * (x - x1) - dx * (y - y1)) / L
            if d > best:
                best, idx = d, i
        if idx is not None and best > tol_m:
            keep[idx] = True
            stack.extend(((a, idx), (idx, b)))
    return [p for p, k in zip(points, keep) if k]


def bbox_union(route: Route, pad_km: float) -> str:
    tiles = route.bbox_tiles(0, route.length_km, step_km=60, pad_km=pad_km)
    return "\n".join("  {stmt}(" + f"{s:.5f},{w:.5f},{n:.5f},{e:.5f}" + ");" for s, w, n, e in tiles)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--ref", default="^(М-12|M-12|М12|M12)$", help="регулярка для ref отношения")
    ap.add_argument("--relations", default="12365842",
                    help="id отношений OSM через запятую; 12365842 — М-12 «Восток». Пусто — искать по ref")
    ap.add_argument("--corridor-m", type=float, default=5000)
    ap.add_argument("--overpass", default="", help="URL зеркала Overpass, которое пробовать первым")
    ap.add_argument("--to", default="", help="пункт назначения после съезда: «Уфа:54.7388,55.9721»")
    ap.add_argument("--exit-near", default="", help="примерное место съезда с М-12: «55.485,54.870»")
    ap.add_argument("--forward-label", default="", help="подпись направления «туда», например «на Уфу»")
    ap.add_argument("--preset", choices=["ufa", "full"], default="ufa",
                    help="ufa — Москва → съезд у Дюртюлей → Уфа (по умолчанию); full — вся М-12")
    args = ap.parse_args()
    if args.preset == "ufa" and not args.to:
        args.to, args.exit_near = "Уфа:54.7388,55.9721", "55.485,54.870"
        args.forward_label = args.forward_label or "на Уфу"
    if args.overpass:
        OVERPASS.insert(0, args.overpass)

    if args.relations:
        rel_ids = [int(x) for x in args.relations.split(",")]
    else:
        rels = find_relations(args.ref)
        for r in rels:
            print("relation", r["id"], r.get("tags", {}).get("name"), file=sys.stderr)
        rel_ids = [r["id"] for r in rels]
    if not rel_ids:
        raise SystemExit("Отношение М-12 не найдено")
    ways = fetch_ways(rel_ids)
    print(f"ways: {len(ways)}", file=sys.stderr)
    coords, adj = build_graph(ways)
    start = min(coords, key=lambda n: coords[n][1])   # самая западная точка — Москва
    goal = max(coords, key=lambda n: coords[n][1])    # самая восточная — конец трассы
    path = shortest_path(adj, start, goal)
    pts = simplify([coords[n] for n in path])
    divided_until = None
    destination = None
    if args.to:
        destination, xy = args.to.split(":")
        dest = tuple(float(x) for x in xy.split(","))
        exit_near = tuple(float(x) for x in args.exit_near.split(","))
        pts, divided_until = branch_to_destination(pts, exit_near, dest)
        print(f"branch: М-12 до км {divided_until:.0f}, дальше до «{destination}»", file=sys.stderr)
    route = Route(pts)
    print(f"route: {route.length_km:.0f} km, {len(pts)} pts", file=sys.stderr)

    # Населённые пункты, развязки, километровые столбы, АЗС.
    tiles = bbox_union(route, pad_km=20)
    places_q = "[out:json][timeout:300];\n(\n" + tiles.replace("{stmt}", 'node["place"~"^(city|town)$"]') + "\n);\nout center;"
    tiles5 = bbox_union(route, pad_km=args.corridor_m / 1000 + 1)
    fuel_q = ("[out:json][timeout:300];\n(\n" + tiles5.replace("{stmt}", 'nwr["amenity"="fuel"]') +
              "\n);\nout center;")
    tiles1 = bbox_union(route, pad_km=1)
    misc_q = ("[out:json][timeout:300];\n(\n" +
              tiles1.replace("{stmt}", 'node["highway"~"^(motorway_junction|milestone)$"]') +
              "\n);\nout;")

    places = []
    for e in overpass(places_q)["elements"]:
        t = e.get("tags", {})
        name = t.get("name:ru") or t.get("name")
        if not name:
            continue
        pr = route.project(e["lat"], e["lon"], max_offset_m=25_000)
        if pr is None:
            continue
        limit = 25_000 if t.get("place") == "city" else 12_000
        at_end = pr.km < 1.0 or pr.km > route.length_km - 1.0
        if pr.offset_m <= limit and not (at_end and pr.offset_m > 3000):
            places.append({"km": round(pr.km, 1), "name": name})
    time.sleep(3)

    junctions, marks = [], []
    for e in overpass(misc_q)["elements"]:
        t = e.get("tags", {})
        pr = route.project(e["lat"], e["lon"], max_offset_m=1500)
        if pr is None:
            continue
        if t.get("highway") == "motorway_junction" and pr.offset_m < 60:
            junctions.append(round(pr.km, 2))
        elif (t.get("highway") == "milestone" and pr.offset_m < 40
              and (divided_until is None or pr.km <= divided_until)):
            m = re.match(r"^\s*(\d+(?:[.,]\d+)?)", t.get("distance", "") or t.get("pk", "") or "")
            if m:
                marks.append((pr.km, float(m.group(1).replace(",", "."))))
    time.sleep(3)

    stations = []
    for e in overpass(fuel_q)["elements"]:
        t = e.get("tags", {})
        lat = e.get("lat") or e.get("center", {}).get("lat")
        lon = e.get("lon") or e.get("center", {}).get("lon")
        if lat is None:
            continue
        pr = route.project(lat, lon, max_offset_m=args.corridor_m)
        if pr is None:
            continue
        octanes = sorted({int(k.split("_")[1]) for k, v in t.items()
                          if re.fullmatch(r"fuel:octane_\d+", k) and v in ("yes", "limited")})
        stations.append({"id": f"{e['type'][0]}{e['id']}", "lat": lat, "lon": lon,
                         "brand": t.get("brand"), "name": t.get("name"), "operator": t.get("operator"),
                         "octanes": octanes, "km": round(pr.km, 2), "offset_m": round(pr.offset_m)})

    # Привязка к столбам: только участки, где ≥4 столба в окне 50 км дают один и тот же сдвиг
    # (±1,5 км). Там, где столбов мало или они противоречат, бот покажет «~км от начала трассы».
    km_marks = []
    marks.sort()
    for w0 in range(0, int(route.length_km) + 50, 50):
        diffs = [s - k for k, s in marks if w0 <= k < w0 + 50]
        if len(diffs) < 4:
            continue
        med = statistics.median(diffs)
        good = [k for k, s in marks if w0 <= k < w0 + 50 and abs((s - k) - med) <= 1.5]
        if len(good) >= 4 and len(good) >= 0.7 * len(diffs):
            km_marks.append([round(min(good), 1), round(min(good) + med, 1)])
            km_marks.append([round(max(good), 1), round(max(good) + med, 1)])

    out = {
        "name": "М-12",
        "source": f"OpenStreetMap relations {rel_ids}, built {time.strftime('%Y-%m-%d')}",
        "forward_label": args.forward_label or "от Москвы",
        "backward_label": "на Москву",
        "destination": destination,
        "origin": "Москва",
        "divided_until_km": round(divided_until, 2) if divided_until else None,
        "length_km": round(route.length_km, 1),
        "km_marks": km_marks,
        "places": sorted(places, key=lambda p: p["km"]),
        "junctions": sorted(set(junctions)),
        "points": [[round(a, 6), round(b, 6)] for a, b in pts],
    }
    (ROOT / "data").mkdir(exist_ok=True)
    (ROOT / "data" / "m12_route.json").write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    (ROOT / "data" / "m12_stations.json").write_text(json.dumps(
        {"source": out["source"], "stations": sorted(stations, key=lambda s: s["km"])},
        ensure_ascii=False, indent=0), encoding="utf-8")
    print(f"places {len(places)}, junctions {len(set(junctions))}, milestones {len(marks)}, "
          f"stations {len(stations)}", file=sys.stderr)


if __name__ == "__main__":
    main()
