"""Optional Plex integration.

Plex has already identified every film in its library, so when Plex details are set we
1. borrow Plex's TMDB/IMDb id for each file (more reliable than guessing from the file name), and
2. remember each film's Plex id so the dashboard can link straight to it ("Play in Plex").

Set PLEX_URL (e.g. http://localhost:32400) and PLEX_TOKEN in .env. The token is only ever
sent in a request header; it is never written to the cache, the Excel file or the dashboard.
"""

from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request

DEFAULT_LINK_BASE = "https://app.plex.tv/desktop/"


class PlexError(RuntimeError):
    pass


class PlexClient:
    def __init__(self, url: str, token: str, timeout: float = 60):
        if not url or not token:
            raise PlexError("PLEX_URL and PLEX_TOKEN are both needed for Plex.")
        self.url = url.rstrip("/")
        self.token = token.strip()
        self.timeout = timeout

    def _get(self, path: str, **params) -> dict:
        query = f"?{urllib.parse.urlencode(params)}" if params else ""
        req = urllib.request.Request(
            f"{self.url}{path}{query}",
            headers={"Accept": "application/json", "X-Plex-Token": self.token,
                     "X-Plex-Client-Identifier": "movie-checker", "X-Plex-Product": "Movie Checker"},
        )
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                body = resp.read()
            return json.loads(body).get("MediaContainer", {}) if body.strip() else {}  # (un)scrobble replies empty
        except urllib.error.HTTPError as exc:
            if exc.code == 401:
                raise PlexError("Plex rejected the token (401). Check PLEX_TOKEN.") from None
            raise PlexError(f"Plex {path} failed: HTTP {exc.code}") from None
        except (urllib.error.URLError, OSError, ValueError) as exc:
            reason = getattr(exc, "reason", None) or type(exc).__name__
            raise PlexError(f"Could not reach Plex at {self.url}: {reason}") from None

    def machine_id(self) -> str:
        return self._get("/identity").get("machineIdentifier", "")

    def movie_sections(self) -> list[dict]:
        """Film libraries, limited to the comma-separated names in PLEX_LIBRARIES when that is set."""
        sections = [d for d in self._get("/library/sections").get("Directory", []) if d.get("type") == "movie"]
        wanted = {n.strip().casefold() for n in os.environ.get("PLEX_LIBRARIES", "").split(",") if n.strip()}
        if not wanted:
            return sections
        chosen = [d for d in sections if str(d.get("title", "")).casefold() in wanted]
        if not chosen:  # a typo must not look like an empty library
            names = ", ".join(str(d.get("title")) for d in sections)
            raise PlexError(f"PLEX_LIBRARIES matches no Plex film library. Available: {names}")
        return chosen

    def set_watched(self, rating_key: str, watched: bool) -> None:
        """Mark a film played or unplayed for the account that owns the token."""
        self._get("/:/scrobble" if watched else "/:/unscrobble", key=rating_key,
                  identifier="com.plexapp.plugins.library")

    def movies(self) -> list[dict]:
        """Every film in every movie library, flattened to one dict per media file."""
        out = []
        for section in self.movie_sections():
            data = self._get(f"/library/sections/{section['key']}/all", type=1, includeGuids=1)
            for item in data.get("Metadata", []):
                out.extend(parse_item(item))
        return out


def parse_guids(item: dict) -> tuple[int | None, str | None]:
    """Return (tmdb_id, imdb_id) from a Plex item, for both the new and the legacy agents."""
    tmdb_id = imdb_id = None
    ids = [g.get("id", "") for g in item.get("Guid", []) or []]
    ids.append(item.get("guid", "") or "")
    for gid in ids:
        if m := re.match(r"(?:tmdb|com\.plexapp\.agents\.themoviedb)://(\d+)", gid):
            tmdb_id = tmdb_id or int(m.group(1))
        elif m := re.match(r"(?:imdb|com\.plexapp\.agents\.imdb)://(tt\d+)", gid):
            imdb_id = imdb_id or m.group(1)
    return tmdb_id, imdb_id


def parse_item(item: dict) -> list[dict]:
    tmdb_id, imdb_id = parse_guids(item)
    rows = []
    for media in item.get("Media", []) or []:
        for part in media.get("Part", []) or []:
            path = part.get("file") or ""
            if not path:
                continue
            rows.append({
                "basename": file_basename(path),
                "size_bytes": part.get("size"),
                "rating_key": str(item.get("ratingKey", "")),
                "title": item.get("title"),
                "year": item.get("year"),
                "tmdb_id": tmdb_id,
                "imdb_id": imdb_id,
                "view_count": item.get("viewCount") or 0,
                "last_viewed_at": item.get("lastViewedAt"),
                "added_at": item.get("addedAt"),
            })
    return rows


def file_basename(path: str) -> str:
    """Base name that works for Windows and Unix paths (Plex may run on another machine)."""
    return re.split(r"[\\/]", path)[-1].lower()


def play_link(machine_id: str, rating_key: str, base: str | None = None) -> str:
    """Link that opens the film's page in Plex, one click from playing."""
    base = (base or os.environ.get("PLEX_LINK_BASE") or DEFAULT_LINK_BASE).rstrip("/")
    if not base.endswith(".html"):
        base += "/"
    key = urllib.parse.quote(f"/library/metadata/{rating_key}", safe="")
    return f"{base}#!/server/{machine_id}/details?key={key}"
