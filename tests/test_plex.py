import json
import urllib.request

import pytest

from movie_checker import db
from movie_checker.pipeline import apply_plex_matches, sync_plex
from movie_checker.plex import PlexClient, PlexError, file_basename, parse_guids, parse_item, play_link


def test_parse_guids_new_and_legacy_agents():
    assert parse_guids({"Guid": [{"id": "imdb://tt0133093"}, {"id": "tmdb://603"}]}) == (603, "tt0133093")
    assert parse_guids({"guid": "com.plexapp.agents.themoviedb://603?lang=en"}) == (603, None)
    assert parse_guids({"guid": "com.plexapp.agents.imdb://tt0133093?lang=en"}) == (None, "tt0133093")
    assert parse_guids({"guid": "local://123"}) == (None, None)


def test_parse_item_one_row_per_file():
    item = {"ratingKey": "42", "title": "Prey", "year": 2022, "Guid": [{"id": "tmdb://766507"}],
            "Media": [{"Part": [{"file": "G:\\FILMS\\Prey (2022)\\Prey.2022.2160p.mkv", "size": 123}]},
                      {"Part": [{"file": "/mnt/films/Prey.2022.1080p.mkv", "size": 45}]}]}
    rows = parse_item(item)
    assert [r["basename"] for r in rows] == ["prey.2022.2160p.mkv", "prey.2022.1080p.mkv"]
    assert all(r["tmdb_id"] == 766507 and r["rating_key"] == "42" for r in rows)


def test_file_basename_handles_windows_paths():
    assert file_basename("G:\\FILMS\\A (2000)\\A.MKV") == "a.mkv"
    assert file_basename("/films/A.mkv") == "a.mkv"


def test_play_link():
    assert play_link("abc", "42") == "https://app.plex.tv/desktop/#!/server/abc/details?key=%2Flibrary%2Fmetadata%2F42"
    assert play_link("abc", "42", base="http://localhost:32400/web/index.html").startswith(
        "http://localhost:32400/web/index.html#!/server/abc/")


class FakePlex:
    def machine_id(self):
        return "srv1"

    def movies(self):
        return [
            {"basename": "prey.mkv", "size_bytes": 1000, "rating_key": "7", "title": "Prey", "year": 2022,
             "tmdb_id": 766507, "imdb_id": None},
            {"basename": "oldie.avi", "size_bytes": 2000, "rating_key": "8", "title": "Oldie", "year": 1950,
             "tmdb_id": None, "imdb_id": "tt0000001"},
        ]


class FakeTMDB:
    def find_by_imdb(self, imdb_id):
        return 555 if imdb_id == "tt0000001" else None


def _add_file(conn, path, size, tmdb_id=None, source=None):
    db.upsert_file(conn, {"path": path, "size_bytes": size, "mtime": 0}, "x", None)
    if tmdb_id:
        db.set_match(conn, path, tmdb_id, source)


def test_plex_matches_win_over_search_but_not_overrides():
    conn = db.connect(":memory:")
    _add_file(conn, "/films/Prey.mkv", 1000, tmdb_id=1234, source="search")     # wrong search match
    _add_file(conn, "/films/Oldie.avi", 2000)                                   # unmatched
    _add_file(conn, "/films/other/prey.mkv", 999, tmdb_id=42, source="override")
    sync_plex(conn, FakePlex())
    assert apply_plex_matches(conn, FakeTMDB()) == 2
    rows = {r["path"]: (r["tmdb_id"], r["match_source"]) for r in conn.execute("SELECT * FROM files")}
    assert rows["/films/Prey.mkv"] == (766507, "plex")
    assert rows["/films/Oldie.avi"] == (555, "plex")          # resolved via IMDb id
    assert rows["/films/other/prey.mkv"] == (42, "override")
    assert db.get_meta(conn, "plex_machine_id") == "srv1"


def test_plex_file_name_collision_needs_matching_size():
    conn = db.connect(":memory:")
    db.store_plex(conn, "srv", [
        {"basename": "movie.mkv", "size_bytes": 1, "rating_key": "1", "title": "A", "year": 1, "tmdb_id": 1, "imdb_id": None},
        {"basename": "movie.mkv", "size_bytes": 2, "rating_key": "2", "title": "B", "year": 2, "tmdb_id": 2, "imdb_id": None},
    ])
    assert db.plex_part_for(conn, "/x/movie.mkv", 2)["rating_key"] == "2"
    assert db.plex_part_for(conn, "/x/movie.mkv", 3) is None   # ambiguous: don't guess


def test_plex_token_sent_as_header_and_never_in_errors(monkeypatch):
    seen = {}

    def fake_urlopen(req, timeout=None):
        seen["url"] = req.full_url
        seen["token"] = req.get_header("X-plex-token")
        raise OSError("boom")

    monkeypatch.setattr(urllib.request, "urlopen", fake_urlopen)
    with pytest.raises(PlexError) as info:
        PlexClient("http://plex:32400", "SECRET-TOKEN").machine_id()
    assert seen["token"] == "SECRET-TOKEN"
    assert "SECRET-TOKEN" not in seen["url"]
    assert "SECRET-TOKEN" not in str(info.value)


def test_plex_client_reads_libraries(monkeypatch):
    responses = {
        "/identity": {"MediaContainer": {"machineIdentifier": "m1"}},
        "/library/sections": {"MediaContainer": {"Directory": [{"key": "1", "type": "movie"}, {"key": "2", "type": "show"}]}},
        "/library/sections/1/all": {"MediaContainer": {"Metadata": [
            {"ratingKey": "9", "title": "Alien", "year": 1979, "Guid": [{"id": "tmdb://348"}], "viewCount": 2,
             "lastViewedAt": 1700000000, "addedAt": 1600000000,
             "Media": [{"Part": [{"file": "/f/Alien.mkv", "size": 5}]}]}]}},
    }

    class Resp:
        def __init__(self, body):
            self.body = json.dumps(body).encode()

        def read(self, *a):
            return self.body

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

    def fake_urlopen(req, timeout=None):
        path = req.full_url.split("32400", 1)[1].split("?", 1)[0]
        return Resp(responses[path])

    monkeypatch.setattr(urllib.request, "urlopen", fake_urlopen)
    client = PlexClient("http://plex:32400", "t")
    assert client.machine_id() == "m1"
    assert client.movies() == [{"basename": "alien.mkv", "size_bytes": 5, "rating_key": "9", "title": "Alien",
                                "year": 1979, "tmdb_id": 348, "imdb_id": None, "view_count": 2,
                                "last_viewed_at": 1700000000, "added_at": 1600000000}]


def test_plex_libraries_setting_limits_sections(monkeypatch):
    client = PlexClient("http://plex:32400", "t")
    monkeypatch.setattr(client, "_get", lambda path, **p: {"Directory": [
        {"key": "1", "type": "movie", "title": "Films"}, {"key": "2", "type": "movie", "title": "Debrid_Movies"}]})
    monkeypatch.delenv("PLEX_LIBRARIES", raising=False)
    assert [s["key"] for s in client.movie_sections()] == ["1", "2"]
    monkeypatch.setenv("PLEX_LIBRARIES", " films ")
    assert [s["key"] for s in client.movie_sections()] == ["1"]
    monkeypatch.setenv("PLEX_LIBRARIES", "Flims")
    with pytest.raises(PlexError, match="Available: Films, Debrid_Movies"):
        client.movie_sections()
