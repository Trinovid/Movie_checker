import datetime as dt

from movie_checker import db
from movie_checker.demo import populate
from movie_checker.report import build_report
from movie_checker.tmdb import best_match


def test_demo_report():
    conn = db.connect(":memory:")
    populate(conn)
    report = build_report(conn, today=dt.date(2026, 12, 9), demo=True)
    s = report["stats"]
    assert s["files"] == 40 and s["unmatched"] == 2 and s["duplicates"] == 2
    assert s["collections"] == 13 and s["complete_collections"] == 6
    assert s["missing"] == 20
    assert [u["title"] for u in report["upcoming"]] == ["Dune: Part Three"]
    dune = next(c for c in report["collections"] if c["name"] == "Dune Collection")
    assert dune["complete"]   # upcoming films don't count against completeness


def test_upcoming_becomes_missing_after_release():
    conn = db.connect(":memory:")
    populate(conn)
    report = build_report(conn, today=dt.date(2027, 1, 1))
    assert "Dune: Part Three" in [m["title"] for m in report["missing"]]


def test_best_match_prefers_exact_title_and_year():
    results = [
        {"id": 1, "title": "Dune", "release_date": "1984-12-14", "popularity": 30},
        {"id": 2, "title": "Dune", "release_date": "2021-09-15", "popularity": 90},
        {"id": 3, "title": "Dune: Part Two", "release_date": "2024-02-27", "popularity": 200},
    ]
    assert best_match(results, "Dune", 1984)["id"] == 1
    assert best_match(results, "Dune", 2021)["id"] == 2
    assert best_match([], "Dune", 2021) is None


def test_search_widens_when_strict_year_has_no_exact_title():
    from movie_checker.tmdb import TMDBClient
    client = TMDBClient("dummy")
    by_step = {  # TMDB dates '300' to 2007; the file says 2006
        "primary_release_year": [{"id": 9, "title": "3000 km lidz Apsolitajai zemei", "release_date": "2006-05-01"}],
        "year": [{"id": 1271, "title": "300", "release_date": "2007-03-07", "vote_count": 14000}],
    }
    calls = []

    def fake_get(path, **params):
        step = next((k for k in by_step if k in params), None)
        calls.append(step)
        return {"results": by_step.get(step, [])}

    client._get = fake_get
    results = client.search_movie("300", 2006)
    assert calls == ["primary_release_year", "year"]   # stops once the exact title turns up
    assert best_match(results, "300", 2006)["id"] == 1271


def test_search_keeps_strict_hit_for_sequel_cut_to_base_title():
    from movie_checker.tmdb import TMDBClient
    client = TMDBClient("dummy")
    calls = []

    def fake_get(path, **params):   # guessit gives 'Friday The 13th' for 'Friday The 13th Part 2 (1981)'
        calls.append(params.get("primary_release_year"))
        return {"results": [{"id": 9725, "title": "Friday the 13th Part 2", "release_date": "1981-04-30"}]}

    client._get = fake_get
    results = client.search_movie("Friday The 13th", 1981)
    assert calls == [1981]   # no widening, so 'Friday the 13th' (1980) can't take over
    assert best_match(results, "Friday The 13th", 1981)["id"] == 9725


def test_no_year_search_does_not_add_distant_namesakes():
    from movie_checker.tmdb import TMDBClient
    client = TMDBClient("dummy")

    def fake_get(path, **params):
        if "primary_release_year" in params or "year" in params:
            return {"results": [{"id": 395, "title": "AVP: Alien vs. Predator", "release_date": "2004-08-12"}]}
        return {"results": [{"id": 1, "title": "Alien vs Predator", "release_date": "2022-01-01"}]}

    client._get = fake_get
    assert best_match(client.search_movie("Alien vs Predator", 2004), "Alien vs Predator", 2004)["id"] == 395
    assert [r["id"] for r in client.search_movie("Alien vs Predator")] == [1]   # no year: nothing filtered
