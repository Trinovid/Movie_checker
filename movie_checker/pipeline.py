"""The scan and enrich stages of the pipeline."""

from __future__ import annotations

import csv
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor

from . import db
from .naming import guess_title_year
from .scanner import DEFAULT_MIN_SIZE_MB, find_video_files, probe
from .tmdb import TMDBClient, best_match

MOVIE_MAX_AGE_DAYS = 60       # films rarely change
COLLECTION_MAX_AGE_DAYS = 7   # collections gain new entries, so refresh weekly


def log(msg: str) -> None:
    print(msg, file=sys.stderr, flush=True)


# --------------------------------------------------------------------------- scan

def scan(conn, roots: list[str], full: bool = False, min_size_mb: float = DEFAULT_MIN_SIZE_MB,
         workers: int = 4, settle_seconds: float = 0, verbose: bool = True) -> dict:
    """Scan folders into the cache. Unchanged files are skipped unless `full` is set.

    Files modified in the last `settle_seconds` are left for a later scan: they may still be copying
    or downloading, and reading them now would record a half-written file.
    """
    stats = {"found": 0, "probed": 0, "skipped": 0, "errors": 0, "removed": 0, "settling": 0}
    say = log if verbose else (lambda msg: None)
    for root in roots:
        root = os.path.abspath(os.path.expanduser(root))
        if not os.path.isdir(root):
            log(f"! Not a folder, skipping: {root}")
            continue
        say(f"Scanning {root} ...")
        paths = list(find_video_files(root, min_size_mb))
        stats["found"] += len(paths)

        todo = []
        now = time.time()
        for path in paths:
            st = os.stat(path)
            if settle_seconds and now - st.st_mtime < settle_seconds:
                stats["settling"] += 1
            elif not full and db.file_is_current(conn, path, st.st_size, st.st_mtime):
                stats["skipped"] += 1
            else:
                todo.append(path)

        # MediaInfo is I/O-bound on network shares, so a few threads help a lot.
        with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
            for i, info in enumerate(pool.map(probe, todo), 1):
                title, year = guess_title_year(info.path)
                db.upsert_file(conn, info.as_dict(), title, year)
                stats["probed"] += 1
                if info.error:
                    stats["errors"] += 1
                    say(f"  ! {info.path}: {info.error}")
                if i % 25 == 0 or i == len(todo):
                    say(f"  probed {i}/{len(todo)}")
                    conn.commit()

        stats["removed"] += db.remove_missing_files(conn, root, set(paths))
        conn.commit()
    return stats


# --------------------------------------------------------------------------- overrides

def load_overrides(path: str | None) -> list[tuple[str, str]]:
    """Read overrides.csv: columns `match` (filename/folder text) and `tmdb_id` (number or 'ignore')."""
    if not path or not os.path.exists(path):
        return []
    with open(path, newline="", encoding="utf-8-sig") as fh:
        rows = [
            ((r.get("match") or "").strip().lower(), (r.get("tmdb_id") or "").strip().lower())
            for r in csv.DictReader(fh)
        ]
    return [(m, t) for m, t in rows if m and t and not m.startswith("#")]


def apply_overrides(conn, overrides: list[tuple[str, str]]) -> int:
    if not overrides:
        return 0
    changed = 0
    for row in conn.execute("SELECT path, tmdb_id, match_source FROM files").fetchall():
        path = row["path"].lower()
        for match, target in overrides:
            if match in path:
                new_id = -1 if target == "ignore" else int(target)
                if row["tmdb_id"] != new_id or row["match_source"] != "override":
                    db.set_match(conn, row["path"], new_id, "override")
                    changed += 1
                break
        else:
            if row["match_source"] == "override":   # override was removed from the CSV
                db.set_match(conn, row["path"], None, None)
                changed += 1
    conn.commit()
    return changed


# --------------------------------------------------------------------------- plex

def sync_plex(conn, plex) -> dict:
    """Take a fresh snapshot of the Plex movie libraries."""
    machine_id = plex.machine_id()
    rows = plex.movies()
    db.store_plex(conn, machine_id, rows)
    conn.commit()
    return {"plex_files": len(rows), "plex_films": len({r["rating_key"] for r in rows})}


def apply_plex_matches(conn, client) -> int:
    """Use Plex's identification for every scanned file Plex knows (overrides still win)."""
    if not conn.execute("SELECT 1 FROM plex_parts LIMIT 1").fetchone():
        return 0
    changed = 0
    imdb_cache: dict[str, int | None] = {}
    rows = conn.execute(
        "SELECT path, size_bytes, tmdb_id, match_source FROM files WHERE match_source IS NOT 'override'"
    ).fetchall()
    for row in rows:
        part = db.plex_part_for(conn, row["path"], row["size_bytes"])
        if not part:
            continue
        tmdb_id = part["tmdb_id"]
        if not tmdb_id and part["imdb_id"] and client is not None:
            if part["imdb_id"] not in imdb_cache:
                imdb_cache[part["imdb_id"]] = client.find_by_imdb(part["imdb_id"])
            tmdb_id = imdb_cache[part["imdb_id"]]
        if tmdb_id and (row["tmdb_id"] != tmdb_id or row["match_source"] != "plex"):
            if row["tmdb_id"] and row["tmdb_id"] != tmdb_id:
                log(f"  Plex corrects {os.path.basename(row['path'])}: TMDB {row['tmdb_id']} -> {tmdb_id}")
            db.set_match(conn, row["path"], tmdb_id, "plex")
            changed += 1
    conn.commit()
    return changed


# --------------------------------------------------------------------------- enrich

def enrich(conn, client: TMDBClient, overrides_path: str | None = None, refresh: bool = False) -> dict:
    stats = {"matched": 0, "unmatched": 0, "movies_fetched": 0, "collections_fetched": 0, "from_plex": 0}
    apply_overrides(conn, load_overrides(overrides_path))
    stats["from_plex"] = apply_plex_matches(conn, client)

    # 1. Match files to TMDB ids.
    pending = conn.execute(
        "SELECT path, title_guess, year_guess FROM files WHERE tmdb_id IS NULL AND title_guess IS NOT NULL"
    ).fetchall()
    if pending:
        log(f"Matching {len(pending)} file(s) against TMDB ...")
    for row in pending:
        title, year = row["title_guess"], row["year_guess"]
        hit, tmdb_id = db.cached_search(conn, title, year)
        if not hit:
            result = best_match(client.search_movie(title, year), title, year)
            tmdb_id = result["id"] if result else None
            db.store_search(conn, title, year, tmdb_id)
        if tmdb_id:
            db.set_match(conn, row["path"], tmdb_id, "search")
            stats["matched"] += 1
        else:
            stats["unmatched"] += 1
            log(f"  ? no match: {title} ({year or 'no year'}) <- {os.path.basename(row['path'])}")
    conn.commit()

    # 2. Fetch details for every owned film (this tells us which collection it belongs to).
    owned = [r[0] for r in conn.execute("SELECT DISTINCT tmdb_id FROM files WHERE tmdb_id > 0")]
    for tmdb_id in owned:
        row = conn.execute("SELECT fetched_at FROM movies WHERE tmdb_id = ?", (tmdb_id,)).fetchone()
        if refresh or not row or db.stale(row["fetched_at"], MOVIE_MAX_AGE_DAYS):
            data = client.movie(tmdb_id)
            if data:
                db.store_movie(conn, data)
                stats["movies_fetched"] += 1
    conn.commit()

    # 3. Fetch every collection we own at least one film from.
    coll_ids = [r[0] for r in conn.execute(
        "SELECT DISTINCT m.collection_id FROM movies m JOIN files f ON f.tmdb_id = m.tmdb_id "
        "WHERE m.collection_id IS NOT NULL"
    )]
    for cid in coll_ids:
        row = conn.execute("SELECT fetched_at FROM collections WHERE id = ?", (cid,)).fetchone()
        if refresh or not row or db.stale(row["fetched_at"], COLLECTION_MAX_AGE_DAYS):
            data = client.collection(cid)
            if data:
                db.store_collection(conn, data)
                stats["collections_fetched"] += 1
    conn.commit()
    return stats
