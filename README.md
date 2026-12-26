# Movie Checker

Movie Checker scans your movie folders and reads each file's technical details: resolution, HDR, codecs, bitrate and every audio track. It identifies each film on [TMDB](https://www.themoviedb.org/), then tells you:

- **what you have**: an Excel workbook and an interactive HTML dashboard of the whole library
- **what's missing**: every film in a series you've started but don't own (for example "Alien: you have 2 of 5"), plus announced sequels that aren't out yet
- **what to upgrade**: files that are SD or 720p, have a low bitrate for their resolution, use an old codec or only have stereo sound
- **what's wrong**: duplicates, unreadable files and files that couldn't be identified

## Quick start

```bash
pip install -r requirements.txt
```

See what the dashboard looks like using built-in sample data (no key or files needed):

```bash
python -m movie_checker demo
```

That writes `demo_dashboard.html` and `demo_movie_list.xlsx`. Open the HTML file in any browser.

### Run it on your own library

1. Get your own free TMDB API key: create an account, then go to **Settings → API** at https://www.themoviedb.org/settings/api. Either the "API Read Access Token" or the "API Key" works.
2. Copy `.env.example` to `.env` and put your key in it:

```
TMDB_API_KEY=your_key_here
```

3. Run:

```bash
python -m movie_checker /path/to/Movies
```

You can pass several folders, e.g. `python -m movie_checker D:\Movies E:\4K`. The old `python Movie_Checker.py` still works: it asks for the folder if you don't give one.

Without a key it still scans and writes the Excel file and dashboard, but it can't identify films or show collections.

### Keeping your key private

Everyone who uses this repo needs their own TMDB key. No key is included in the repo.

- `.env` is listed in `.gitignore`, so the key in it is never committed. Only the empty `.env.example` template is.
- You can also set `TMDB_API_KEY` as an environment variable instead. A variable that's already set takes priority over `.env`.
- Avoid `--tmdb-key` on the command line: it ends up in your shell history.
- The key is never written to the cache, the Excel file or the dashboard. Error messages never include it.
- `tests/test_secrets.py` fails if anything that looks like a TMDB key is committed, or if `.env` stops being ignored.
- If a key does get pushed by mistake, regenerate it on the TMDB API settings page. Deleting the commit isn't enough, because the old key stays in git history.

## Plex (optional, recommended if you use Plex)

If your films are in Plex, Movie Checker can use it in two ways:

- **Better matching.** Plex has already identified every film, so each file Plex knows gets Plex's TMDB id (or its IMDb id, converted to TMDB) instead of a guess from the file name. Wrongly matched films that showed up as "missing" usually go away. A line in `overrides.csv` still beats Plex.
- **Play in Plex.** A ▶ button on posters (on hover), in the film details panel and in the Library and Upgrades tables opens the film in Plex, one click from playing. It's handy for checking a file the Upgrades tab flags.
- **Recently added.** The Overview lists the newest additions, and the Library and Upgrades tables have a sortable **Added** column. The date is when Plex first saw the item, so replacing a file with a better copy doesn't make it new again. Without Plex, it's the file's own date.
- **Watched status.** Films you've watched in Plex get a **✓ Watched** tag, a Watched column in the Library and Upgrades tables, and a Watched filter in both. It's the watched status of the Plex account the token belongs to, read each time the checker runs. The Overview tab adds a **Watched** tile, a watched-vs-not-yet section by resolution and genre (with the hours left to watch), and your recently watched films.
- **Mark films watched from the dashboard.** Run `python -m movie_checker serve`. It reads the latest watched status from Plex, then opens the dashboard at `http://127.0.0.1:8765/`. Tick films in the Library table or the Upgrades table (the header box ticks every film shown), then use **Mark watched** / **Mark unwatched** in the bar at the bottom; the details panel has the same button for one film. Changes go straight to Plex. Keep the window open while you use the page and press Ctrl+C to stop it. Your token stays in that program and never goes into the page, and it only accepts changes from its own page on this PC. The `dashboard.html` file you open directly stays read-only.
- **It keeps itself up to date.** While `serve` runs, it re-checks the film folders, Plex and TMDB every 5 minutes (`--sync-every`), and the **Sync now** button in the header checks straight away. Only new or changed files are read, so a check takes seconds. Files changed in the last 10 minutes (`--settle`) are left for the next check, because they may still be copying or downloading. When something changed, the page shows a **Refresh** banner instead of reloading under you. It watches the folders your last scan used; pass folders to `serve` to change that. On Windows, double-click **Movie Dashboard.cmd** (or a desktop shortcut to it) instead of typing the command; if the dashboard is already running, it just opens it again.

Add two lines to your `.env`:

```
PLEX_URL=http://localhost:32400
PLEX_TOKEN=<your Plex token>
```

- `PLEX_URL` is your Plex server's address. Use `localhost` if Plex runs on the same PC, otherwise its IP address, e.g. `http://192.168.1.20:32400`.
- To find your token: sign in to Plex Web, open any film, choose **⋯ → Get Info → View XML**, and copy the value after `X-Plex-Token=` in the address bar. Treat it like a password: it goes only in `.env`, which git ignores.

Files are paired with Plex by file name (and size), so this works even if Plex sees the drive under a different path. If Plex can't be reached, the run carries on using the last Plex snapshot. Play links open `app.plex.tv` by default. To use your server's own web app instead, add `PLEX_LINK_BASE=http://localhost:32400/web/index.html` to `.env`. Use `--no-plex` to skip Plex for one run. By default every Plex film library is read; to use only some, list their names, e.g. `PLEX_LIBRARIES=Films`.

## Outputs

| File | What's in it |
|---|---|
| `dashboard.html` | A single self-contained page with no server needed. It fills the whole window and fits more posters on bigger screens; the **S / M / L / XL** buttons change poster size (remembered between visits). Tabs: **Overview** (headline numbers, resolution/HDR/audio breakdowns, collections closest to complete), **Collections** (each series as a poster row, with owned films in colour, missing ones greyed out and upcoming ones dated), **Missing**, **Library** (searchable and filterable poster grid or sortable table, with a detail panel per film), **Upgrades** and **Unmatched**. Follows your system's light/dark mode. |
| `movie_list.xlsx` | Sheets: **Movies** (one row per file, numeric columns so sorting and filtering work, plus TMDB and file links), **Collections**, **Missing** (including upcoming), **Upgrades** and **Unmatched**. |
| `movie_checker.db` | The cache (SQLite). Keep it: it makes later runs fast. |

## How it works

```
scan  ──▶  identify  ──▶  enrich  ──▶  report
MediaInfo   title + year   TMDB film +    Excel + HTML
            from folder/   collection     dashboard
            file name      details
                  └──── all cached in movie_checker.db ────┘
```

1. **Scan.** Walks the folders and reads each video with MediaInfo, using 4 files in parallel (useful on a NAS). Files that haven't changed since the last run are skipped. Deleted files are removed from the cache. Trailers, samples, `Extras`/`Featurettes` folders and files under 100 MB are ignored.
2. **Identify.** Gets the title and year from a tidy folder name such as `Alien (1979)` or, failing that, from the file name, using [guessit](https://github.com/guessit-io/guessit) if it's installed. It then searches TMDB and picks the best match by exact title and year.
3. **Enrich.** For each film it fetches TMDB details, which say whether the film belongs to a *collection*, then fetches that collection's full list of films. Results are cached: films are refreshed every 60 days and collections weekly, so new sequels show up.
4. **Report.** Compares each collection with what you own. Films with a future release date count as **upcoming**, not missing, and don't stop a collection from counting as complete.

### Fixing wrong matches

Copy `overrides.example.csv` to `overrides.csv` and add lines like these:

```csv
match,tmdb_id
my.weird.rip.of.the.matrix,603
Home Videos,ignore
```

`match` is any part of the file or folder name. `tmdb_id` is the number in the film's TMDB URL, or `ignore` to hide the file. Overrides are applied on every run.

## Commands and options

```bash
python -m movie_checker run FOLDER...   # everything (the default command)
python -m movie_checker scan FOLDER...  # only refresh the file cache
python -m movie_checker enrich          # only refresh TMDB data
python -m movie_checker report          # only rebuild Excel and the dashboard from the cache
python -m movie_checker demo            # sample dashboard
python -m movie_checker serve [FOLDER]  # live dashboard: auto-sync + mark watched in Plex (--sync-every, --settle, --port)
```

Useful options:

| Option | Effect |
|---|---|
| `--out-dir DIR` | Where to write the outputs |
| `--db FILE` | Cache location (default `movie_checker.db`) |
| `--full` | Re-read every file, even unchanged ones |
| `--refresh` | Re-fetch all TMDB data and retry films that weren't found |
| `--min-size-mb N` | Ignore files smaller than N MB (default 100) |
| `--workers N` | Number of files read in parallel (default 4) |
| `--language xx-XX` | TMDB language for titles (default `en-US`) |
| `--overrides FILE` | Overrides CSV (default `overrides.csv`) |
| `--no-excel` / `--no-dashboard` | Skip that output |

## What's in each column

- **Resolution** is classified by *width*, so a letterboxed 3840×1600 film counts as 2160p, not "1600p".
- **HDR** can be `DV + HDR10`, `HDR10+`, `HDR10`, `HLG` or `SDR`. Dolby Vision is detected from MediaInfo's HDR format field.
- **Audio** shows the best track in the file (TrueHD Atmos beats a stereo commentary track). All tracks are listed in *All Audio Tracks*.
- **Video kbps** comes from the video stream where available. *Overall kbps* is the whole file and is calculated from size ÷ duration if MediaInfo doesn't report it.
- **Upgrade?** lists the reasons a file is flagged. Bitrate floors are 15/6/3 Mbps for 2160p/1080p/720p H.264, and half that for HEVC and AV1. On the dashboard's **Upgrades** tab, the **Bitrate threshold** slider scales these from 0% (bitrate ignored) to 200% and updates every tab straight away. Next to it, **Flag stereo-only audio** is off by default, since stereo is no loss on TV speakers; tick it if you use a surround system. Both settings are remembered. Below them, tick boxes filter the list by **Resolution**, **Why**, **HDR** and **Audio** (ticks in one row add up, separate rows narrow the list); **Include films that aren't flagged for upgrade** applies them to the whole library. The table (and the Excel **Upgrades** sheet) lists each file's resolution, HDR, bit depth, aspect ratio, video codec and bitrate, audio codec and channels, size and location; click a column heading to sort. The Excel file always uses the defaults, which you can change in `movie_checker/report.py`.

## Development

```bash
pip install -r requirements.txt
python -m pytest
```

The tests use `ffmpeg`, if it's installed, to generate small real video files, and use a fake TMDB client, so they need no network access.

```
movie_checker/
  scanner.py      find files + MediaInfo extraction
  naming.py       title/year parsing
  tmdb.py         TMDB API client + best-match scoring
  db.py           SQLite cache
  pipeline.py     scan / enrich stages, overrides
  report.py       builds the data behind both outputs
  excel.py        Excel writer
  dashboard.py    HTML dashboard (template in dashboard_template.html)
  demo.py         built-in sample library
  cli.py          command line
```

## Notes and limits

- TMDB collections follow strict series lines, not whole shared universes. For example, the MCU is split into "Iron Man Collection", "The Avengers Collection" and so on.
- Posters load from TMDB's image server, so the dashboard needs internet access to show them. Without it, you see coloured title cards instead.
- This product uses the TMDB API but is not endorsed or certified by TMDB.
