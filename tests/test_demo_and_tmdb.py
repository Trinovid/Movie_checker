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
    assert s["files"] == 41 and s["unmatched"] == 3 and s["duplicates"] == 2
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


def test_demo_flags_missing_film_that_is_really_owned():
    conn = db.connect(":memory:")
    populate(conn)
    report = build_report(conn, today=dt.date(2026, 12, 9), demo=True)
    alien3 = next(m for m in report["missing"] if m["title"] == "Alien³")
    assert alien3["maybe_owned"][0]["file_name"] == "Alien.3.1992.Assembly.Cut.1080p.mkv"
    assert alien3["maybe_owned"][0]["same_year"]
    # Unrelated missing films get no hint.
    assert not next(m for m in report["missing"] if m["title"] == "Toy Story 3")["maybe_owned"]
    assert report["stats"]["maybe_owned"] == 1


def test_collection_parts_carry_quality_and_plex_links():
    conn = db.connect(":memory:")
    populate(conn)
    report = build_report(conn, today=dt.date(2026, 12, 9), demo=True)
    toy = next(c for c in report["collections"] if c["name"] == "Toy Story Collection")
    owned = {p["title"]: p for p in toy["parts"] if p["status"] == "owned"}
    assert owned["Toy Story 2"]["needs_upgrade"]          # DVD copy
    assert not owned["Toy Story"]["needs_upgrade"]        # Blu-ray remux
    assert toy["needs_upgrade"] == 1
    assert owned["Toy Story"]["plex_url"].startswith("https://app.plex.tv/desktop/#!/server/demo/details?key=")
    # Inception has two copies: the collection-free library still links both, and the 4K copy is "best".
    inception = [r for r in report["library"] if r["title"] == "Inception"]
    assert len(inception) == 2 and all(r["plex_url"] for r in inception)


def test_maybe_owned_catches_wrong_match_but_not_other_films():
    from movie_checker.report import maybe_owned

    def row(title_guess, year_guess, tmdb_id, title, year, file_name):
        return {"title_guess": title_guess, "year_guess": year_guess, "tmdb_id": tmdb_id, "matched": bool(tmdb_id),
                "title": title, "year": year, "file_name": file_name, "path": "/f/" + file_name}

    prey_2022 = {"tmdb_id": 766507, "title": "Prey", "year": 2022}
    library = [
        row("Prey", 2022, 1111, "Prey", 2007, "Prey.2022.2160p.mkv"),      # wrong Prey picked
        row("Predator", 1987, 106, "Predator", 1987, "Predator.1987.mkv"),  # unrelated
    ]
    hits = maybe_owned(prey_2022, library)
    assert [h["file_name"] for h in hits] == ["Prey.2022.2160p.mkv"]
    assert hits[0]["matched_as"] == "Prey (2007)" and hits[0]["same_year"]

    # Owning Dune (2021) must not suggest you own Dune (1984).
    dune_1984 = {"tmdb_id": 841, "title": "Dune", "year": 1984}
    assert maybe_owned(dune_1984, [row("Dune", 2021, 438631, "Dune", 2021, "Dune.2021.mkv")]) == []
