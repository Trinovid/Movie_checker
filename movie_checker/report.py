"""Turn the cache into one report dict that both the Excel writer and the dashboard use."""

from __future__ import annotations

import datetime as dt
import json
import os
from collections import Counter, defaultdict

from .tmdb import poster_url

# Below these H.264 video bitrates (kbps) a file is flagged as an upgrade candidate.
BITRATE_FLOOR = {"2160p": 15000, "1080p": 6000, "720p": 3000}
EFFICIENT_CODECS = ("H.265", "AV1", "VP9")
RES_ORDER = {"2160p": 4, "1080p": 3, "720p": 2, "SD": 1, "Unknown": 0}


def _year(date: str | None) -> int | None:
    return int(date[:4]) if date and date[:4].isdigit() else None


def _loads(text: str | None) -> list:
    try:
        return json.loads(text) if text else []
    except ValueError:
        return []


def upgrade_reasons(f: dict) -> list[str]:
    reasons = []
    res = f.get("resolution") or "Unknown"
    if res in ("SD", "720p"):
        reasons.append(f"Only {res}")
    floor = BITRATE_FLOOR.get(res)
    if floor and (f.get("video_codec") or "") in EFFICIENT_CODECS:
        floor //= 2   # HEVC/AV1 need roughly half the bitrate of H.264 for the same quality
    rate = f.get("video_bitrate_kbps") or f.get("overall_bitrate_kbps")
    if floor and rate and rate < floor:
        reasons.append(f"Low bitrate for {res} ({rate:,} kbps < {floor:,})")
    if (f.get("video_codec") or "") in ("MPEG-4", "MPEG Video", "VC-1", "xvid", "DivX"):
        reasons.append(f"Old codec ({f['video_codec']})")
    if f.get("audio_channels") in ("1.0", "2.0") and res in ("1080p", "2160p"):
        reasons.append("Stereo audio only")
    if f.get("error"):
        reasons.append("Unreadable file")
    return reasons


def build_report(conn, today: dt.date | None = None, demo: bool = False) -> dict:
    today = today or dt.date.today()
    iso_today = today.isoformat()

    movies = {r["tmdb_id"]: dict(r) for r in conn.execute("SELECT * FROM movies")}
    collections = {r["id"]: dict(r) for r in conn.execute("SELECT * FROM collections")}
    parts = defaultdict(list)
    for r in conn.execute("SELECT * FROM collection_parts"):
        parts[r["collection_id"]].append(dict(r))

    files = [dict(r) for r in conn.execute("SELECT * FROM files WHERE tmdb_id IS NULL OR tmdb_id >= 0")]
    owned_ids = {f["tmdb_id"] for f in files if f["tmdb_id"]}
    copies = Counter(f["tmdb_id"] for f in files if f["tmdb_id"])

    # ------------------------------------------------------------------ library rows
    library = []
    for f in files:
        m = movies.get(f["tmdb_id"]) or {}
        coll = collections.get(m.get("collection_id")) if m else None
        reasons = upgrade_reasons(f)
        library.append({
            "tmdb_id": f["tmdb_id"],
            "title": m.get("title") or f["title_guess"] or os.path.basename(f["path"]),
            "year": _year(m.get("release_date")) or f["year_guess"],
            "matched": bool(f["tmdb_id"]),
            "file_name": os.path.basename(f["path"]),
            "path": f["path"],
            "size_gb": round(f["size_bytes"] / 1024 ** 3, 2),
            "resolution": f["resolution"] or "Unknown",
            "width": f["width"],
            "height": f["height"],
            "video_codec": f["video_codec"],
            "video_bitrate_kbps": f["video_bitrate_kbps"],
            "overall_bitrate_kbps": f["overall_bitrate_kbps"],
            "hdr": f["hdr"] or "Unknown",
            "color_depth": f["color_depth"],
            "aspect_ratio": f["aspect_ratio"],
            "duration_min": f["duration_min"],
            "audio_codec": f["audio_codec"],
            "audio_channels": f["audio_channels"],
            "audio_tracks": _loads(f["audio_tracks"]),
            "subtitles": _loads(f["subtitle_langs"]),
            "genres": _loads(m.get("genres")),
            "rating": m.get("vote_average"),
            "runtime": m.get("runtime"),
            "overview": m.get("overview"),
            "poster": poster_url(m.get("poster_path")),
            "collection": coll["name"] if coll else None,
            "collection_id": coll["id"] if coll else None,
            "duplicate": bool(f["tmdb_id"]) and copies[f["tmdb_id"]] > 1,
            "upgrade_reasons": reasons,
            "error": f["error"],
        })
    library.sort(key=lambda r: (r["title"].lower(), r["year"] or 0))

    # ------------------------------------------------------------------ collections
    coll_rows, missing, upcoming = [], [], []
    for cid, coll in collections.items():
        if not parts.get(cid) or not any(p["tmdb_id"] in owned_ids for p in parts[cid]):
            continue
        entries = []
        for p in sorted(parts[cid], key=lambda p: (p["release_date"] or "9999", p["title"] or "")):
            released = bool(p["release_date"]) and p["release_date"] <= iso_today
            status = "owned" if p["tmdb_id"] in owned_ids else ("missing" if released else "upcoming")
            entry = {
                "tmdb_id": p["tmdb_id"],
                "title": p["title"],
                "year": _year(p["release_date"]),
                "release_date": p["release_date"],
                "poster": poster_url(p["poster_path"]),
                "overview": p["overview"],
                "status": status,
                "collection": coll["name"],
                "collection_id": cid,
            }
            entries.append(entry)
            if status == "missing":
                missing.append(entry)
            elif status == "upcoming":
                upcoming.append(entry)
        released_total = sum(1 for e in entries if e["status"] != "upcoming")
        owned_count = sum(1 for e in entries if e["status"] == "owned")
        coll_rows.append({
            "id": cid,
            "name": coll["name"],
            "poster": poster_url(coll.get("poster_path")),
            "owned": owned_count,
            "released": released_total,
            "upcoming": sum(1 for e in entries if e["status"] == "upcoming"),
            "complete": owned_count >= released_total,
            "parts": entries,
        })
    coll_rows.sort(key=lambda c: (c["complete"], -(c["released"] - c["owned"]), c["name"]))
    missing.sort(key=lambda e: (e["release_date"] or "", e["title"] or ""))
    upcoming.sort(key=lambda e: e["release_date"] or "9999")

    # ------------------------------------------------------------------ stats
    matched_files = [r for r in library if r["matched"]]
    n = len(library) or 1
    stats = {
        "files": len(library),
        "films": len(owned_ids) + sum(1 for r in library if not r["matched"]),
        "total_tb": round(sum(r["size_gb"] for r in library) / 1024, 2),
        "total_hours": round(sum(r["duration_min"] or 0 for r in library) / 60),
        "pct_4k": round(100 * sum(r["resolution"] == "2160p" for r in library) / n),
        "pct_hdr": round(100 * sum(r["hdr"] not in ("SDR", "Unknown") for r in library) / n),
        "pct_dv": round(100 * sum("DV" in r["hdr"] for r in library) / n),
        "pct_atmos": round(100 * sum("Atmos" in (r["audio_codec"] or "") or "DTS:X" in (r["audio_codec"] or "")
                                     for r in library) / n),
        "unmatched": len(library) - len(matched_files),
        "duplicates": sum(1 for r in library if r["duplicate"]),
        "upgrades": sum(1 for r in library if r["upgrade_reasons"]),
        "collections": len(coll_rows),
        "complete_collections": sum(c["complete"] for c in coll_rows),
        "missing": len(missing),
        "upcoming": len(upcoming),
    }

    def breakdown(key, order=None):
        counts = Counter(r[key] or "Unknown" for r in library)
        items = sorted(counts.items(), key=(lambda kv: -order.get(kv[0], 0)) if order else (lambda kv: -kv[1]))
        return [{"label": k, "count": v} for k, v in items]

    return {
        "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "today": iso_today,
        "demo": demo,
        "stats": stats,
        "breakdowns": {
            "resolution": breakdown("resolution", RES_ORDER),
            "hdr": breakdown("hdr"),
            "audio": breakdown("audio_codec"),
            "video_codec": breakdown("video_codec"),
        },
        "library": library,
        "collections": coll_rows,
        "missing": missing,
        "upcoming": upcoming,
    }
