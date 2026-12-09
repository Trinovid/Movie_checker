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
