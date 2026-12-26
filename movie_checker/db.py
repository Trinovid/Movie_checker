"""SQLite cache: scanned files, TMDB lookups, movies and collections.

The cache is what makes rescans fast (unchanged files are skipped) and keeps TMDB traffic low
(each film and collection is fetched once and refreshed only when stale).
"""

from __future__ import annotations

import json
import os
import re
import sqlite3
import time

SCHEMA = """
CREATE TABLE IF NOT EXISTS files (
    path                 TEXT PRIMARY KEY,
    size_bytes           INTEGER NOT NULL,
    mtime                REAL NOT NULL,
    width                INTEGER,
    height               INTEGER,
    resolution           TEXT,
    video_codec          TEXT,
    video_bitrate_kbps   INTEGER,
    overall_bitrate_kbps INTEGER,
    hdr                  TEXT,
    color_depth          INTEGER,
    aspect_ratio         TEXT,
    frame_rate           REAL,
    duration_min         REAL,
    audio_codec          TEXT,
    audio_channels       TEXT,
    audio_tracks         TEXT,     -- JSON list
    subtitle_langs       TEXT,     -- JSON list
    error                TEXT,
    title_guess          TEXT,
    year_guess           INTEGER,
    tmdb_id              INTEGER,  -- NULL = not matched yet, -1 = ignored via overrides
    match_source         TEXT,     -- 'search', 'plex', 'override', 'demo'
    scanned_at           REAL
);

CREATE TABLE IF NOT EXISTS search_cache (
    title       TEXT NOT NULL,
    year        INTEGER NOT NULL,  -- 0 when unknown
    tmdb_id     INTEGER,           -- NULL = TMDB found nothing
    searched_at REAL NOT NULL,
    PRIMARY KEY (title, year)
);

CREATE TABLE IF NOT EXISTS movies (
    tmdb_id       INTEGER PRIMARY KEY,
    title         TEXT,
    original_title TEXT,
    release_date  TEXT,
    overview      TEXT,
    poster_path   TEXT,
    genres        TEXT,            -- JSON list
    runtime       INTEGER,
    vote_average  REAL,
    imdb_id       TEXT,
    collection_id INTEGER,
    fetched_at    REAL
);

CREATE TABLE IF NOT EXISTS collections (
    id            INTEGER PRIMARY KEY,
    name          TEXT,
    poster_path   TEXT,
    backdrop_path TEXT,
    fetched_at    REAL
);

CREATE TABLE IF NOT EXISTS plex_parts (
    basename   TEXT NOT NULL,        -- lower-case file name, used to pair Plex items with scanned files
    size_bytes INTEGER,
    rating_key TEXT NOT NULL,        -- Plex's id for the film, used for "Play in Plex" links
    title      TEXT,
    year       INTEGER,
    tmdb_id    INTEGER,
    imdb_id    TEXT
);
CREATE INDEX IF NOT EXISTS plex_parts_basename ON plex_parts (basename);

CREATE TABLE IF NOT EXISTS meta (
    key   TEXT PRIMARY KEY,
    value TEXT
);

CREATE TABLE IF NOT EXISTS collection_parts (
    collection_id INTEGER NOT NULL,
    tmdb_id       INTEGER NOT NULL,
    title         TEXT,
    release_date  TEXT,
    poster_path   TEXT,
    overview      TEXT,
    PRIMARY KEY (collection_id, tmdb_id)
);
"""

FILE_COLUMNS = (
    "path", "size_bytes", "mtime", "width", "height", "resolution", "video_codec",
    "video_bitrate_kbps", "overall_bitrate_kbps", "hdr", "color_depth", "aspect_ratio",
    "frame_rate", "duration_min", "audio_codec", "audio_channels", "audio_tracks",
    "subtitle_langs", "error",
)


def connect(path: str = "movie_checker.db") -> sqlite3.Connection:
    folder = os.path.dirname(path)
    if folder:  # --db can point into a folder that doesn't exist yet (e.g. a new --out-dir)
        os.makedirs(folder, exist_ok=True)
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA)
    for col in ("view_count INTEGER", "last_viewed_at INTEGER", "added_at INTEGER"):  # for caches made before these
        try:
            conn.execute(f"ALTER TABLE plex_parts ADD COLUMN {col}")
        except sqlite3.OperationalError:
            pass  # already there
    return conn


# --------------------------------------------------------------------------- files

def file_is_current(conn, path: str, size: int, mtime: float) -> bool:
    row = conn.execute("SELECT size_bytes, mtime, error FROM files WHERE path = ?", (path,)).fetchone()
    return bool(row) and row["size_bytes"] == size and abs(row["mtime"] - mtime) < 1 and not row["error"]


def upsert_file(conn, info: dict, title: str | None, year: int | None) -> None:
    values = {c: info.get(c) for c in FILE_COLUMNS}
    values["audio_tracks"] = json.dumps(info.get("audio_tracks") or [])
    values["subtitle_langs"] = json.dumps(info.get("subtitle_langs") or [])
    existing = conn.execute(
        "SELECT title_guess, year_guess, tmdb_id, match_source FROM files WHERE path = ?", (info["path"],)
    ).fetchone()
    # Keep an existing match if the guessed name has not changed (file replaced by an upgrade, say).
    keep = existing and existing["title_guess"] == title and existing["year_guess"] == year
    values.update(
        title_guess=title,
        year_guess=year,
        tmdb_id=existing["tmdb_id"] if keep else None,
        match_source=existing["match_source"] if keep else None,
        scanned_at=time.time(),
    )
    cols = ", ".join(values)
    marks = ", ".join("?" for _ in values)
    conn.execute(f"INSERT OR REPLACE INTO files ({cols}) VALUES ({marks})", tuple(values.values()))


def remove_missing_files(conn, root: str, seen: set[str]) -> int:
    """Delete rows for files under `root` that were not seen on this scan (deleted or moved)."""
    prefix = os.path.join(os.path.abspath(root), "")
    rows = conn.execute("SELECT path FROM files").fetchall()
    gone = [r["path"] for r in rows if r["path"].startswith(prefix) and r["path"] not in seen]
    conn.executemany("DELETE FROM files WHERE path = ?", [(p,) for p in gone])
    return len(gone)


def set_match(conn, path: str, tmdb_id: int | None, source: str) -> None:
    conn.execute("UPDATE files SET tmdb_id = ?, match_source = ? WHERE path = ?", (tmdb_id, source, path))


# --------------------------------------------------------------------------- TMDB cache

def cached_search(conn, title: str, year: int | None):
    """Return (hit, tmdb_id). `hit` is False if this title/year was never searched."""
    row = conn.execute(
        "SELECT tmdb_id FROM search_cache WHERE title = ? AND year = ?", (title.lower(), year or 0)
    ).fetchone()
    return (True, row["tmdb_id"]) if row else (False, None)


def store_search(conn, title: str, year: int | None, tmdb_id: int | None) -> None:
    conn.execute(
        "INSERT OR REPLACE INTO search_cache (title, year, tmdb_id, searched_at) VALUES (?, ?, ?, ?)",
        (title.lower(), year or 0, tmdb_id, time.time()),
    )


def store_movie(conn, m: dict) -> None:
    coll = m.get("belongs_to_collection") or {}
    conn.execute(
        """INSERT OR REPLACE INTO movies
           (tmdb_id, title, original_title, release_date, overview, poster_path, genres, runtime,
            vote_average, imdb_id, collection_id, fetched_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            m["id"], m.get("title"), m.get("original_title"), m.get("release_date") or None,
            m.get("overview"), m.get("poster_path"),
            json.dumps([g["name"] for g in m.get("genres", [])]), m.get("runtime"),
            m.get("vote_average"), m.get("imdb_id"), coll.get("id"), time.time(),
        ),
    )
    if coll.get("id"):
        conn.execute(
            "INSERT OR IGNORE INTO collections (id, name, poster_path, backdrop_path) VALUES (?, ?, ?, ?)",
            (coll["id"], coll.get("name"), coll.get("poster_path"), coll.get("backdrop_path")),
        )


def store_collection(conn, c: dict) -> None:
    conn.execute(
        "INSERT OR REPLACE INTO collections (id, name, poster_path, backdrop_path, fetched_at) VALUES (?, ?, ?, ?, ?)",
        (c["id"], c.get("name"), c.get("poster_path"), c.get("backdrop_path"), time.time()),
    )
    conn.execute("DELETE FROM collection_parts WHERE collection_id = ?", (c["id"],))
    conn.executemany(
        """INSERT OR REPLACE INTO collection_parts
           (collection_id, tmdb_id, title, release_date, poster_path, overview) VALUES (?, ?, ?, ?, ?, ?)""",
        [
            (c["id"], p["id"], p.get("title"), p.get("release_date") or None, p.get("poster_path"), p.get("overview"))
            for p in c.get("parts", [])
        ],
    )


def get_meta(conn, key: str) -> str | None:
    row = conn.execute("SELECT value FROM meta WHERE key = ?", (key,)).fetchone()
    return row["value"] if row else None


def set_meta(conn, key: str, value: str | None) -> None:
    conn.execute("INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)", (key, value))


def store_plex(conn, machine_id: str, rows: list[dict]) -> None:
    """Replace the Plex snapshot with a fresh one."""
    conn.execute("DELETE FROM plex_parts")
    conn.executemany(
        "INSERT INTO plex_parts (basename, size_bytes, rating_key, title, year, tmdb_id, imdb_id, view_count, "
        "last_viewed_at, added_at) VALUES (:basename, :size_bytes, :rating_key, :title, :year, :tmdb_id, :imdb_id, "
        ":view_count, :last_viewed_at, :added_at)",
        [{"view_count": 0, "last_viewed_at": None, "added_at": None, **r} for r in rows],
    )
    set_meta(conn, "plex_machine_id", machine_id)


def plex_part_for(conn, path: str, size: int | None):
    """The Plex entry for a scanned file: same file name, and the same size when Plex knows it."""
    name = re.split(r"[\\/]", path)[-1].lower()
    rows = conn.execute("SELECT * FROM plex_parts WHERE basename = ?", (name,)).fetchall()
    if not rows:
        return None
    same_size = [r for r in rows if r["size_bytes"] and size and r["size_bytes"] == size]
    if same_size:
        return same_size[0]
    if len({r["rating_key"] for r in rows}) == 1:   # only one film in Plex has this file name
        return rows[0]
    return None


def stale(fetched_at: float | None, max_age_days: float) -> bool:
    return fetched_at is None or (time.time() - fetched_at) > max_age_days * 86400
