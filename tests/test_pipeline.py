import datetime as dt
import json
import os
import shutil

import openpyxl
import pytest

from movie_checker import db
from movie_checker.dashboard import render_dashboard, write_dashboard
from movie_checker.excel import write_excel
from movie_checker.pipeline import enrich, scan
from movie_checker.report import bitrate_floor, build_report, upgrade_reasons

from test_scanner import make_video


class FakeTMDB:
    """Stands in for TMDBClient with a tiny fixed catalogue."""

    MOVIES = {
        603: {"id": 603, "title": "The Matrix", "release_date": "1999-03-31",
              "belongs_to_collection": {"id": 2344, "name": "The Matrix Collection"}},
        604: {"id": 604, "title": "The Matrix Reloaded", "release_date": "2003-05-15",
              "belongs_to_collection": {"id": 2344, "name": "The Matrix Collection"}},
        27205: {"id": 27205, "title": "Inception", "release_date": "2010-07-15", "belongs_to_collection": None},
    }
    COLLECTION = {"id": 2344, "name": "The Matrix Collection", "parts": [
        {"id": 603, "title": "The Matrix", "release_date": "1999-03-31"},
        {"id": 604, "title": "The Matrix Reloaded", "release_date": "2003-05-15"},
        {"id": 605, "title": "The Matrix Revolutions", "release_date": "2003-11-05"},
        {"id": 999, "title": "The Matrix 5", "release_date": "2099-01-01"},
    ]}

    def __init__(self):
        self.calls = []

    def search_movie(self, title, year=None):
        self.calls.append(("search", title, year))
        return [m for m in self.MOVIES.values() if m["title"].lower() == title.lower()]

    def movie(self, tmdb_id):
        self.calls.append(("movie", tmdb_id))
        return self.MOVIES.get(tmdb_id, {})

    def collection(self, cid):
        self.calls.append(("collection", cid))
        return self.COLLECTION if cid == 2344 else {}


pytestmark = pytest.mark.skipif(not shutil.which("ffmpeg"), reason="ffmpeg not installed")


@pytest.fixture
def library(tmp_path):
    root = tmp_path / "Movies"
    for folder, name in [("The Matrix (1999)", "The.Matrix.1999.1080p.mkv"),
                         ("Inception (2010)", "Inception.2010.mkv"),
                         ("_misc", "Totally.Unknown.Film.2005.mkv")]:
        (root / folder).mkdir(parents=True)
        make_video(root / folder / name, width=1280, height=720, channels=2)
    (root / "The Matrix (1999)" / "Featurettes").mkdir()
    make_video(root / "The Matrix (1999)" / "Featurettes" / "making-of.mkv")
    return root


def test_full_pipeline(library, tmp_path):
    conn = db.connect(str(tmp_path / "cache.db"))
    stats = scan(conn, [str(library)], min_size_mb=0)
    assert stats["found"] == 3 and stats["probed"] == 3 and stats["errors"] == 0

    # Rescan: nothing changed, nothing re-read.
    stats = scan(conn, [str(library)], min_size_mb=0)
    assert stats["skipped"] == 3 and stats["probed"] == 0

    overrides = tmp_path / "overrides.csv"
    overrides.write_text("match,tmdb_id\nInception.2010,27205\n")
    client = FakeTMDB()
    stats = enrich(conn, client, overrides_path=str(overrides))
    assert stats["matched"] == 1          # The Matrix by search; Inception came from the override
    assert stats["unmatched"] == 1        # Totally Unknown Film
    assert stats["collections_fetched"] == 1

    # Second enrich uses the cache: no new API calls.
    n_calls = len(client.calls)
    enrich(conn, client, overrides_path=str(overrides))
    assert len(client.calls) == n_calls

    report = build_report(conn)
    assert report["stats"]["files"] == 3
    assert report["stats"]["unmatched"] == 1
    [coll] = report["collections"]
    assert coll["name"] == "The Matrix Collection"
    assert (coll["owned"], coll["released"], coll["upcoming"]) == (1, 3, 1)
    assert [m["title"] for m in report["missing"]] == ["The Matrix Reloaded", "The Matrix Revolutions"]
    assert [m["title"] for m in report["upcoming"]] == ["The Matrix 5"]
    # All test files are 720p, so all are upgrade candidates.
    assert report["stats"]["upgrades"] == 3

    xlsx = tmp_path / "out.xlsx"
    write_excel(report, str(xlsx))
    wb = openpyxl.load_workbook(xlsx)
    assert wb.sheetnames == ["Movies", "Collections", "Missing", "Upgrades", "Unmatched"]
    assert wb["Missing"].max_row == 4     # header + 2 missing + 1 upcoming
    assert isinstance(wb["Movies"]["Q2"].value, (int, float))  # size stored as a number, not text
    ups = wb["Upgrades"]
    assert [c.value for c in ups[1]][10:] == ["Size GB", "Reasons", "File"]
    assert ups["C2"].value == "720p" and isinstance(ups["K2"].value, (int, float)) and ups["M2"].hyperlink

    html = tmp_path / "dash.html"
    write_dashboard(report, str(html))
    assert "The Matrix Revolutions" in html.read_text()
    assert "[hidden] { display: none !important; }" in html.read_text()  # demo badge stays hidden

    # Deleting a file removes it from the cache on the next scan.
    os.remove(library / "_misc" / "Totally.Unknown.Film.2005.mkv")
    stats = scan(conn, [str(library)], min_size_mb=0)
    assert stats["removed"] == 1


def test_scan_leaves_files_still_being_written_for_later(library, tmp_path):
    conn = db.connect(":memory:")
    old = os.path.getmtime(next(library.rglob("Inception.2010.mkv"))) - 3600
    for f in library.rglob("*.mkv"):
        os.utime(f, (old, old))
    fresh = next(library.rglob("Inception.2010.mkv"))
    os.utime(fresh, None)                       # just modified: maybe still copying
    stats = scan(conn, [str(library)], min_size_mb=0, settle_seconds=600)
    assert stats["settling"] == 1 and stats["probed"] == 2
    assert not conn.execute("SELECT 1 FROM files WHERE path LIKE '%Inception%'").fetchone()
    stats = scan(conn, [str(library)], min_size_mb=0)   # settled: picked up now
    assert stats["probed"] == 1 and stats["skipped"] == 2


def test_ignore_override_hides_file(library, tmp_path):
    conn = db.connect(":memory:")
    scan(conn, [str(library)], min_size_mb=0)
    overrides = tmp_path / "overrides.csv"
    overrides.write_text("match,tmdb_id\nunknown.film,ignore\n")
    enrich(conn, FakeTMDB(), overrides_path=str(overrides))
    report = build_report(conn)
    assert report["stats"]["files"] == 2
    assert report["stats"]["unmatched"] == 0


def test_dashboard_json_cannot_break_out_of_script():
    report = {"x": "</script><script>alert(1)</script>"}
    html = render_dashboard(report)
    assert "</script><script>alert(1)" not in html
    payload = html.split('type="application/json">', 1)[1].split("</script>", 1)[0]
    assert json.loads(payload) == report


def test_upgrade_reasons():
    assert upgrade_reasons({"resolution": "2160p", "video_codec": "H.265", "video_bitrate_kbps": 40000,
                            "audio_channels": "7.1"}) == []
    assert "Only SD" in upgrade_reasons({"resolution": "SD"})
    # HEVC gets a lower bitrate floor than H.264.
    assert upgrade_reasons({"resolution": "1080p", "video_codec": "H.265", "video_bitrate_kbps": 4000}) == []
    assert upgrade_reasons({"resolution": "1080p", "video_codec": "H.264", "video_bitrate_kbps": 4000})


def test_connect_creates_missing_db_folder(tmp_path):
    path = tmp_path / "new-out" / "test.db"
    db.connect(str(path)).close()
    assert path.exists()


def test_bitrate_floor():
    # The dashboard's threshold slider scales this value, so it must match what upgrade_reasons uses.
    assert bitrate_floor({"resolution": "1080p", "video_codec": "H.264"}) == 6000
    assert bitrate_floor({"resolution": "2160p", "video_codec": "H.265"}) == 7500
    assert bitrate_floor({"resolution": "SD"}) is None


def test_added_date_is_plexs_or_else_the_files():
    conn = db.connect(":memory:")
    for name in ("Alien", "Heat"):
        db.upsert_file(conn, {"path": f"/f/{name}.mkv", "size_bytes": 5, "mtime": 1_700_000_000}, name, None)
    db.store_plex(conn, "srv", [{"basename": "alien.mkv", "size_bytes": 5, "rating_key": "7", "title": "Alien",
                                 "year": 1979, "tmdb_id": None, "imdb_id": None, "added_at": 1_600_000_000}])
    added = {r["title"]: r["added_on"] for r in build_report(conn)["library"]}
    assert added == {"Alien": dt.date.fromtimestamp(1_600_000_000).isoformat(),
                     "Heat": dt.date.fromtimestamp(1_700_000_000).isoformat()}
