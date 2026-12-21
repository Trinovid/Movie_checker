"""Write the report to an Excel workbook: Movies, Collections, Missing, Upgrades, Unmatched."""

from __future__ import annotations

import pathlib

import xlsxwriter

TMDB_MOVIE = "https://www.themoviedb.org/movie/{}"


def _file_url(path: str) -> str:
    try:
        return pathlib.Path(path).as_uri()
    except ValueError:
        return "file:///" + path.replace("\\", "/")


def write_excel(report: dict, output_file: str) -> None:
    wb = xlsxwriter.Workbook(output_file)
    header = wb.add_format({"bold": True, "bg_color": "#1F2937", "font_color": "#FFFFFF", "border": 1})
    link = wb.add_format({"font_color": "#1B64BE", "underline": True})
    num = wb.add_format({"num_format": "#,##0"})
    dec = wb.add_format({"num_format": "0.00"})
    warn = wb.add_format({"bg_color": "#FFF4D6"})
    good = wb.add_format({"bg_color": "#E3F5E6"})

    def sheet(name, columns):
        ws = wb.add_worksheet(name)
        for col, (title, width) in enumerate(columns):
            ws.write(0, col, title, header)
            ws.set_column(col, col, width)
        ws.freeze_panes(1, 0)
        return ws

    # ------------------------------------------------------------------ Movies
    cols = [
        ("Title", 34), ("Year", 7), ("Collection", 28), ("Resolution", 11), ("Width", 7), ("Height", 7),
        ("Video Codec", 11), ("Video kbps", 11), ("Overall kbps", 12), ("HDR", 13), ("Bit Depth", 9),
        ("Aspect", 9), ("Audio", 16), ("Channels", 9), ("All Audio Tracks", 40), ("Subtitles", 18),
        ("Size (GB)", 10), ("Runtime (min)", 12), ("TMDB Rating", 11), ("Genres", 26),
        ("Upgrade?", 40), ("Duplicate", 9), ("TMDB", 9), ("File", 60),
    ]
    ws = sheet("Movies", cols)
    for row, m in enumerate(report["library"], 1):
        values = [
            m["title"], m["year"], m["collection"], m["resolution"], m["width"], m["height"],
            m["video_codec"], m["video_bitrate_kbps"], m["overall_bitrate_kbps"], m["hdr"], m["color_depth"],
            m["aspect_ratio"], m["audio_codec"], m["audio_channels"], "; ".join(m["audio_tracks"]),
            ", ".join(m["subtitles"]), m["size_gb"], m["duration_min"], m["rating"], ", ".join(m["genres"]),
            "; ".join(m["upgrade_reasons"]), "Yes" if m["duplicate"] else "",
        ]
        for col, value in enumerate(values):
            fmt = num if col in (7, 8) else dec if col == 16 else None
            if value is None or value == "":
                ws.write_blank(row, col, None)
            else:
                ws.write(row, col, value, fmt)
        if m["tmdb_id"]:
            ws.write_url(row, 22, TMDB_MOVIE.format(m["tmdb_id"]), link, "Open")
        ws.write_url(row, 23, _file_url(m["path"]), link, m["path"])
    last = len(report["library"])
    ws.autofilter(0, 0, max(last, 1), len(cols) - 1)
    if last:
        ws.conditional_format(1, 20, last, 20, {"type": "no_blanks", "format": warn})
        ws.conditional_format(1, 3, last, 3, {"type": "cell", "criteria": "==", "value": '"2160p"', "format": good})

    # ------------------------------------------------------------------ Collections
    ws = sheet("Collections", [("Collection", 34), ("Owned", 8), ("Released", 9), ("Upcoming", 9),
                               ("Complete", 9), ("Missing films", 80)])
    for row, c in enumerate(report["collections"], 1):
        missing = [f"{p['title']} ({p['year']})" for p in c["parts"] if p["status"] == "missing"]
        ws.write_row(row, 0, [c["name"], c["owned"], c["released"], c["upcoming"],
                              "Yes" if c["complete"] else "No", "; ".join(missing)])
        ws.write(row, 4, "Yes" if c["complete"] else "No", good if c["complete"] else warn)
    ws.autofilter(0, 0, max(len(report["collections"]), 1), 5)

    # ------------------------------------------------------------------ Missing + upcoming
    ws = sheet("Missing", [("Title", 36), ("Year", 7), ("Release Date", 12), ("Collection", 32),
                           ("Status", 10), ("TMDB", 9), ("Possibly owned (check this file)", 60)])
    rows = report["missing"] + report["upcoming"]
    for row, p in enumerate(rows, 1):
        ws.write_row(row, 0, [p["title"], p["year"], p["release_date"], p["collection"],
                              p["status"].capitalize()])
        ws.write_url(row, 5, TMDB_MOVIE.format(p["tmdb_id"]), link, "Open")
        hints = p.get("maybe_owned") or []
        if hints:
            ws.write(row, 6, "; ".join(h["file_name"] + (f" (matched as {h['matched_as']})" if h["matched_as"] else "")
                                       for h in hints), warn)
    ws.autofilter(0, 0, max(len(rows), 1), 5)

    # ------------------------------------------------------------------ Upgrades
    ws = sheet("Upgrades", [("Title", 34), ("Year", 7), ("Resolution", 11), ("HDR", 12), ("Bit Depth", 10),
                            ("Aspect Ratio", 12), ("Video Codec", 11), ("Video kbps", 11), ("Audio Codec", 14),
                            ("Channels", 9), ("Size GB", 9), ("Reasons", 60), ("File", 60)])
    ups = [m for m in report["library"] if m["upgrade_reasons"]]
    for row, m in enumerate(ups, 1):
        ws.write_row(row, 0, [m["title"], m["year"], m["resolution"], m["hdr"], m["color_depth"], m["aspect_ratio"],
                              m["video_codec"], m["video_bitrate_kbps"] or m["overall_bitrate_kbps"],
                              m["audio_codec"], m["audio_channels"], m["size_gb"], "; ".join(m["upgrade_reasons"])])
        ws.write_url(row, 12, _file_url(m["path"]), link, m["path"])
    ws.autofilter(0, 0, max(len(ups), 1), 12)

    # ------------------------------------------------------------------ Unmatched
    ws = sheet("Unmatched", [("Guessed Title", 34), ("Guessed Year", 12), ("File", 80)])
    unmatched = [m for m in report["library"] if not m["matched"]]
    for row, m in enumerate(unmatched, 1):
        ws.write_row(row, 0, [m["title"], m["year"]])
        ws.write_url(row, 2, _file_url(m["path"]), link, m["path"])
    ws.write(len(unmatched) + 2, 0, "Fix these by adding a line to overrides.csv: match,tmdb_id")

    wb.close()
