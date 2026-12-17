from tools.build_route import build_graph, shortest_path, simplify


def _way(wid, nodes, lat, lons, **tags):
    return {"id": wid, "nodes": nodes, "geometry": [{"lat": lat, "lon": lo} for lo in lons],
            "tags": {"highway": "motorway", **tags}}


def test_eastbound_carriageway_is_chosen_and_gap_is_bridged():
    # Южная проезжая часть — на восток (с разрывом 150 м), северная — на запад.
    ways = [
        _way(1, [1, 2, 3], 56.0000, [38.000, 38.010, 38.020], oneway="yes"),
        _way(2, [4, 5, 6], 56.0000, [38.0225, 38.030, 38.040], oneway="yes"),
        _way(3, [16, 15, 14, 13], 56.0004, [38.0405, 38.030, 38.020, 37.9995], oneway="yes"),
        _way(4, [20, 21], 56.0000, [38.010, 38.011], highway="motorway_link"),
    ]
    ways[3]["tags"]["highway"] = "motorway_link"
    coords, adj = build_graph(ways)
    assert 20 not in coords  # съезды не берём
    start = min(coords, key=lambda n: coords[n][1])
    goal = max(coords, key=lambda n: coords[n][1])
    path = shortest_path(adj, start, goal)
    lats = {round(coords[n][0], 4) for n in path[1:-1]}
    assert lats == {56.0}            # всё внутри — по южной (восточной) проезжей части
    assert 3 in path and 4 in path   # разрыв перекинут «мостиком»


def test_simplify_keeps_shape():
    pts = [(56.0, 38.0 + i * 0.001) for i in range(100)] + [(56.01, 38.1)]
    out = simplify(pts, tol_m=5)
    assert out[0] == pts[0] and out[-1] == pts[-1]
    assert len(out) <= 4
