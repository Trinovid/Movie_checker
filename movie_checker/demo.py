"""A built-in sample library so the dashboard can be previewed without a TMDB key or any video files.

Film titles, TMDB ids, collections and release dates are real; the files, their technical
specs, ratings and the short descriptions are made up for the demo.
"""

from __future__ import annotations

import time

from . import db

# collection id -> (name, [(tmdb_id, title, release_date), ...])
COLLECTIONS = {
    8091: ("Alien Collection", [
        (348, "Alien", "1979-05-25"), (679, "Aliens", "1986-07-18"), (8077, "Alien³", "1992-05-22"),
        (8078, "Alien Resurrection", "1997-11-12"), (945961, "Alien: Romulus", "2024-08-16")]),
    264: ("Back to the Future Collection", [
        (105, "Back to the Future", "1985-07-03"), (165, "Back to the Future Part II", "1989-11-22"),
        (196, "Back to the Future Part III", "1990-05-25")]),
    2344: ("The Matrix Collection", [
        (603, "The Matrix", "1999-03-31"), (604, "The Matrix Reloaded", "2003-05-15"),
        (605, "The Matrix Revolutions", "2003-11-05"), (624860, "The Matrix Resurrections", "2021-12-22")]),
    263: ("The Dark Knight Collection", [
        (272, "Batman Begins", "2005-06-15"), (155, "The Dark Knight", "2008-07-16"),
        (49026, "The Dark Knight Rises", "2012-07-17")]),
    119: ("The Lord of the Rings Collection", [
        (120, "The Lord of the Rings: The Fellowship of the Ring", "2001-12-18"),
        (121, "The Lord of the Rings: The Two Towers", "2002-12-18"),
        (122, "The Lord of the Rings: The Return of the King", "2003-12-17")]),
    10194: ("Toy Story Collection", [
        (862, "Toy Story", "1995-11-22"), (863, "Toy Story 2", "1999-11-24"),
        (10193, "Toy Story 3", "2010-06-16"), (301528, "Toy Story 4", "2019-06-19")]),
    328: ("Jurassic Park Collection", [
        (329, "Jurassic Park", "1993-06-11"), (330, "The Lost World: Jurassic Park", "1997-05-23"),
        (331, "Jurassic Park III", "2001-07-18"), (135397, "Jurassic World", "2015-06-06"),
        (351286, "Jurassic World: Fallen Kingdom", "2018-06-06"), (507086, "Jurassic World Dominion", "2022-06-01")]),
    8945: ("Mad Max Collection", [
        (9659, "Mad Max", "1979-04-12"), (8810, "Mad Max 2", "1981-12-24"),
        (9355, "Mad Max Beyond Thunderdome", "1985-06-29"), (76341, "Mad Max: Fury Road", "2015-05-13"),
        (786892, "Furiosa: A Mad Max Saga", "2024-05-22")]),
    1570: ("Die Hard Collection", [
        (562, "Die Hard", "1988-07-15"), (1573, "Die Hard 2", "1990-07-02"),
        (1572, "Die Hard: With a Vengeance", "1995-05-19"), (1571, "Live Free or Die Hard", "2007-06-21"),
        (47964, "A Good Day to Die Hard", "2013-02-06")]),
    84: ("Indiana Jones Collection", [
        (85, "Raiders of the Lost Ark", "1981-06-12"), (87, "Indiana Jones and the Temple of Doom", "1984-05-23"),
        (89, "Indiana Jones and the Last Crusade", "1989-05-24"),
        (217, "Indiana Jones and the Kingdom of the Crystal Skull", "2008-05-21"),
        (335977, "Indiana Jones and the Dial of Destiny", "2023-06-28")]),
    404609: ("John Wick Collection", [
        (245891, "John Wick", "2014-10-22"), (324552, "John Wick: Chapter 2", "2017-02-08"),
        (458156, "John Wick: Chapter 3 - Parabellum", "2019-05-15"), (603692, "John Wick: Chapter 4", "2023-03-22")]),
    726871: ("Dune Collection", [
        (438631, "Dune", "2021-09-15"), (693134, "Dune: Part Two", "2024-02-27"),
        (1170608, "Dune: Part Three", "2026-12-18")]),
    422837: ("Blade Runner Collection", [
        (78, "Blade Runner", "1982-06-25"), (335984, "Blade Runner 2049", "2017-10-04")]),
}

STANDALONE = {
    27205: ("Inception", "2010-07-15"), 157336: ("Interstellar", "2014-11-05"),
    329865: ("Arrival", "2016-11-10"), 496243: ("Parasite", "2019-05-30"),
    530915: ("1917", "2019-12-25"), 949: ("Heat", "1995-12-15"),
}

GENRES = {
    348: ["Horror", "Science Fiction"], 679: ["Action", "Science Fiction"], 105: ["Adventure", "Comedy", "Science Fiction"],
    165: ["Adventure", "Comedy", "Science Fiction"], 196: ["Adventure", "Comedy", "Western"],
    603: ["Action", "Science Fiction"], 604: ["Action", "Science Fiction"], 605: ["Action", "Science Fiction"],
    272: ["Action", "Crime", "Drama"], 155: ["Action", "Crime", "Drama"], 49026: ["Action", "Crime", "Drama"],
    120: ["Adventure", "Fantasy"], 121: ["Adventure", "Fantasy"], 122: ["Adventure", "Fantasy"],
    862: ["Animation", "Family", "Comedy"], 863: ["Animation", "Family", "Comedy"], 329: ["Adventure", "Science Fiction"],
    76341: ["Action", "Adventure", "Science Fiction"], 786892: ["Action", "Adventure", "Science Fiction"],
    562: ["Action", "Thriller"], 1573: ["Action", "Thriller"], 85: ["Adventure", "Action"], 89: ["Adventure", "Action"],
    245891: ["Action", "Thriller"], 324552: ["Action", "Thriller"], 458156: ["Action", "Thriller"],
    603692: ["Action", "Thriller"], 438631: ["Science Fiction", "Adventure"], 693134: ["Science Fiction", "Adventure"],
    78: ["Science Fiction", "Drama"], 335984: ["Science Fiction", "Drama"], 27205: ["Action", "Science Fiction"],
    157336: ["Adventure", "Drama", "Science Fiction"], 329865: ["Drama", "Science Fiction"],
    496243: ["Comedy", "Thriller", "Drama"], 530915: ["War", "Drama"], 949: ["Crime", "Drama", "Action"],
}

# Technical profiles for the made-up files.
UHD_DV = dict(width=3840, height=2160, video_codec="H.265", video_bitrate_kbps=58000, hdr="DV + HDR10",
              color_depth=10, audio_codec="TrueHD Atmos", audio_channels="7.1")
UHD_SCOPE = dict(width=3840, height=1600, video_codec="H.265", video_bitrate_kbps=52000, hdr="HDR10",
                 color_depth=10, audio_codec="TrueHD Atmos", audio_channels="7.1")
UHD_HDR10P = dict(width=3840, height=2076, video_codec="H.265", video_bitrate_kbps=45000, hdr="HDR10+",
                  color_depth=10, audio_codec="DTS:X", audio_channels="7.1")
BD_REMUX = dict(width=1920, height=1080, video_codec="H.264", video_bitrate_kbps=28000, hdr="SDR",
                color_depth=8, audio_codec="DTS-HD MA", audio_channels="5.1")
BD_SCOPE = dict(width=1920, height=800, video_codec="H.264", video_bitrate_kbps=18000, hdr="SDR",
                color_depth=8, audio_codec="DTS-HD MA", audio_channels="5.1")
WEB_1080 = dict(width=1920, height=1040, video_codec="H.264", video_bitrate_kbps=4200, hdr="SDR",
                color_depth=8, audio_codec="E-AC-3", audio_channels="5.1")
WEB_4K_DV = dict(width=3840, height=1606, video_codec="H.265", video_bitrate_kbps=16000, hdr="DV + HDR10",
                 color_depth=10, audio_codec="E-AC-3 Atmos", audio_channels="5.1")
DVD = dict(width=720, height=576, video_codec="MPEG Video", video_bitrate_kbps=5500, hdr="SDR",
           color_depth=8, audio_codec="AC-3", audio_channels="5.1")
OLD_RIP = dict(width=720, height=304, video_codec="MPEG-4", video_bitrate_kbps=1100, hdr="SDR",
               color_depth=8, audio_codec="MPEG Audio", audio_channels="2.0")
HD_720 = dict(width=1280, height=720, video_codec="H.264", video_bitrate_kbps=3500, hdr="SDR",
              color_depth=8, audio_codec="AC-3", audio_channels="5.1")

# tmdb_id -> (profile, runtime minutes, size GB, file name tail)
OWNED = {
    348: (UHD_DV, 117, 62.1, "2160p.UHD.BluRay.REMUX.DV.HDR.HEVC.TrueHD.Atmos"),
    679: (BD_REMUX, 154, 34.8, "1080p.BluRay.REMUX.AVC.DTS-HD.MA.5.1"),
    105: (UHD_DV, 116, 58.3, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD"),
    165: (UHD_DV, 108, 54.0, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD"),
    196: (UHD_DV, 118, 57.9, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD"),
    603: (UHD_DV, 136, 66.4, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    604: (UHD_DV, 138, 63.2, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    605: (WEB_1080, 129, 4.1, "1080p.WEB-DL.DDP5.1.H.264"),
    272: (UHD_SCOPE, 140, 61.7, "2160p.UHD.BluRay.REMUX.HDR.HEVC.TrueHD.Atmos"),
    155: (UHD_SCOPE, 152, 70.3, "2160p.UHD.BluRay.REMUX.HDR.HEVC.TrueHD.Atmos"),
    49026: (UHD_SCOPE, 165, 76.5, "2160p.UHD.BluRay.REMUX.HDR.HEVC.TrueHD.Atmos"),
    120: (UHD_HDR10P, 208, 88.1, "Extended.2160p.UHD.BluRay.REMUX.HDR10Plus.DTS-X"),
    121: (UHD_HDR10P, 235, 95.6, "Extended.2160p.UHD.BluRay.REMUX.HDR10Plus.DTS-X"),
    122: (UHD_HDR10P, 263, 104.2, "Extended.2160p.UHD.BluRay.REMUX.HDR10Plus.DTS-X"),
    862: (BD_REMUX, 81, 17.4, "1080p.BluRay.REMUX.AVC.DTS-HD.MA.5.1"),
    863: (DVD, 92, 6.8, "DVD.REMUX.MPEG-2.AC3"),
    329: (BD_SCOPE, 127, 24.6, "1080p.BluRay.x264.DTS-HD.MA"),
    76341: (WEB_4K_DV, 121, 15.2, "2160p.WEB-DL.DV.DDP5.1.Atmos.H.265"),
    786892: (WEB_4K_DV, 149, 18.9, "2160p.WEB-DL.DV.DDP5.1.Atmos.H.265"),
    562: (BD_REMUX, 132, 29.9, "1080p.BluRay.REMUX.AVC.DTS-HD.MA.5.1"),
    1573: (OLD_RIP, 124, 0.7, "DVDRip.XviD.MP3"),
    85: (UHD_DV, 115, 55.4, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    89: (HD_720, 127, 4.6, "720p.BluRay.x264.AC3"),
    245891: (UHD_DV, 101, 49.8, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    324552: (UHD_DV, 122, 58.8, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    458156: (UHD_DV, 131, 62.0, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    603692: (UHD_DV, 170, 79.4, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    438631: (UHD_SCOPE, 155, 67.3, "2160p.UHD.BluRay.REMUX.HDR.HEVC.TrueHD.Atmos"),
    693134: (UHD_DV, 167, 77.0, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    78: (UHD_SCOPE, 117, 55.1, "The.Final.Cut.2160p.UHD.BluRay.REMUX.HDR.HEVC.TrueHD.Atmos"),
    335984: (UHD_DV, 164, 74.7, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    27205: (UHD_SCOPE, 148, 63.9, "2160p.UHD.BluRay.REMUX.HDR.HEVC.DTS-HD.MA"),
    157336: (UHD_SCOPE, 169, 72.4, "2160p.UHD.BluRay.REMUX.HDR.HEVC.DTS-HD.MA"),
    329865: (BD_SCOPE, 116, 21.3, "1080p.BluRay.x264.DTS-HD.MA"),
    496243: (WEB_1080, 133, 4.4, "1080p.WEB-DL.H.264"),
    530915: (UHD_DV, 119, 57.1, "2160p.UHD.BluRay.REMUX.DV.HEVC.TrueHD.Atmos"),
    949: (BD_REMUX, 170, 36.2, "1080p.BluRay.REMUX.AVC.DTS-HD.MA.5.1"),
}

# An older 1080p copy of Inception that was never deleted: shows up as a duplicate.
DUPLICATES = [(27205, BD_SCOPE, 148, 14.2, "1080p.BluRay.x264")]

UNMATCHED = [
    # Looks missing from the Alien collection but is really here: the name didn't match TMDB's "Alien³".
    ("/media/Movies/Alien 3 (1992)/Alien.3.1992.Assembly.Cut.1080p.mkv", "Alien 3 Assembly Cut", 1992, BD_SCOPE, 145, 22.8),
    ("/media/Movies/_Unsorted/family.holiday.2019.mkv", "family holiday", 2019, HD_720, 42, 2.1),
    ("/media/Movies/_Unsorted/Untitled Project FINAL v3.mp4", "Untitled Project FINAL v3", None, WEB_1080, 95, 3.3),
]

RATINGS = {348: 8.2, 679: 7.9, 105: 8.3, 165: 7.8, 196: 7.5, 603: 8.2, 604: 7.0, 605: 6.7, 272: 7.7, 155: 8.5,
           49026: 7.8, 120: 8.4, 121: 8.4, 122: 8.5, 862: 8.0, 863: 7.6, 329: 7.9, 76341: 7.6, 786892: 7.5,
           562: 7.8, 1573: 6.9, 85: 7.9, 89: 7.8, 245891: 7.4, 324552: 7.3, 458156: 7.4, 603692: 7.7,
           438631: 7.8, 693134: 8.2, 78: 7.9, 335984: 7.6, 27205: 8.4, 157336: 8.4, 329865: 7.6,
           496243: 8.5, 530915: 8.0, 949: 7.9}


def _title_and_date(tmdb_id: int) -> tuple[str, str, int | None]:
    for cid, (_, parts) in COLLECTIONS.items():
        for pid, title, date in parts:
            if pid == tmdb_id:
                return title, date, cid
    title, date = STANDALONE[tmdb_id]
    return title, date, None


def _file_dict(path, profile, runtime, size_gb):
    size = int(size_gb * 1024 ** 3)
    overall = int(size * 8 / (runtime * 60) / 1000)
    channels = profile["audio_channels"]
    return {
        "path": path, "size_bytes": size, "mtime": time.time() - sum(path.encode()) % 400 * 86400, **profile,
        "resolution": _res(profile["width"], profile["height"]),
        "overall_bitrate_kbps": overall,
        "aspect_ratio": f"{profile['width'] / profile['height']:.2f}:1",
        "frame_rate": 23.976, "duration_min": float(runtime),
        "audio_tracks": [f"{profile['audio_codec']} {channels} (en)", "AC-3 2.0 (en)"],
        "subtitle_langs": ["en", "fr", "de"], "error": None,
    }


def _res(w, h):
    from .scanner import resolution_label
    return resolution_label(w, h)


def populate(conn) -> None:
    """Fill an (empty) cache with the demo library."""
    for cid, (name, parts) in COLLECTIONS.items():
        db.store_collection(conn, {
            "id": cid, "name": name,
            "parts": [{"id": pid, "title": t, "release_date": d,
                       "overview": f"Part of the {name.replace(' Collection', '')} series."} for pid, t, d in parts],
        })

    def add(tmdb_id, profile, runtime, size_gb, tail):
        title, date, cid = _title_and_date(tmdb_id)
        year = int(date[:4])
        safe = title.replace(":", " -").replace("/", "-")
        path = f"/media/Movies/{safe} ({year})/{safe.replace(' ', '.')}.{year}.{tail}.mkv"
        db.upsert_file(conn, _file_dict(path, profile, runtime, size_gb), title, year)
        db.set_match(conn, path, tmdb_id, "demo")
        db.store_movie(conn, {
            "id": tmdb_id, "title": title, "release_date": date, "runtime": runtime,
            "overview": "Demo entry: run with a TMDB key to see the real synopsis and poster.",
            "genres": [{"name": g} for g in GENRES.get(tmdb_id, [])],
            "vote_average": RATINGS.get(tmdb_id),
            "belongs_to_collection": {"id": cid, "name": COLLECTIONS[cid][0]} if cid else None,
        })

    for tmdb_id, (profile, runtime, size_gb, tail) in OWNED.items():
        add(tmdb_id, profile, runtime, size_gb, tail)
    for tmdb_id, profile, runtime, size_gb, tail in DUPLICATES:
        add(tmdb_id, profile, runtime, size_gb, tail)
    for path, title, year, profile, runtime, size_gb in UNMATCHED:
        db.upsert_file(conn, _file_dict(path, profile, runtime, size_gb), title, year)

    # Pretend every matched film is also in Plex, so the demo shows "Play in Plex" buttons.
    rows = conn.execute("SELECT path, size_bytes, tmdb_id FROM files WHERE tmdb_id IS NOT NULL").fetchall()
    db.store_plex(conn, "demo", [
        {"basename": r["path"].rsplit("/", 1)[-1].lower(), "size_bytes": r["size_bytes"],
         "rating_key": str(10000 + i), "title": None, "year": None, "tmdb_id": r["tmdb_id"], "imdb_id": None}
        for i, r in enumerate(rows)
    ])
    conn.commit()
