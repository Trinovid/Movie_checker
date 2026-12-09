"""Work out a film's title and year from its file or folder name."""

from __future__ import annotations

import os
import re

YEAR_RE = re.compile(r"(?<!\d)(19[0-9]{2}|20[0-9]{2})(?!\d)")
# Anything from these tokens onwards is release info, not title.
JUNK_RE = re.compile(
    r"\b(2160p|1080p|720p|480p|4k|uhd|hdr10?\+?|dv|dolby ?vision|bluray|blu-ray|bdrip|brrip|remux|web-?dl|"
    r"webrip|hdtv|dvdrip|x264|x265|h\.?264|h\.?265|hevc|avc|truehd|atmos|dts(?:-hd)?|aac|ac3|ddp?5\.1|"
    r"proper|repack|extended|unrated|imax|criterion|remastered|directors\.?cut)\b",
    re.IGNORECASE,
)
# 'Alien (1979)'; a leading 'YYYY - ' is dropped only when it repeats the bracketed year
# ('1965 - Thunderball (1965)'), so titles such as '1917 (2019)' are kept.
FOLDER_RE = re.compile(
    r"^(?:(?P<pre>(?:19|20)\d{2})\s+-\s+(?=.*\((?P=pre)\)))?(?P<title>.+?)\s*\((?P<year>(?:19|20)\d{2})\)"
)

# Edition tags left at the end of a title ('Aliens DC (1986)', 'Wall Street REMASTERED (1987)').
EDITION_RE = re.compile(
    r"(\s+(dc|unrated|uncut|remastered|extended|theatrical|imax|criterion|director'?s cut|directors cut))+$",
    re.IGNORECASE,
)
AKA_RE = re.compile(r"\s+a\.?k\.?a\.?\s+", re.IGNORECASE)


def _clean(text: str) -> str:
    text = re.sub(r"[._]+", " ", text)
    text = re.sub(r"\[[^\]]*\]|\{[^}]*\}", " ", text)        # [group], {tmdb-123}
    text = re.sub(r"\s+-\s*$", "", text)
    return re.sub(r"\s+", " ", text).strip(" -([")


def parse_name(name: str) -> tuple[str, int | None]:
    """Regex fallback parser: 'The.Matrix.1999.1080p.BluRay.x264' -> ('The Matrix', 1999)."""
    stem = name
    folder = FOLDER_RE.match(stem)
    if folder:
        return _clean(folder.group("title")), int(folder.group("year"))

    # A year at the very start is part of the title ('1917', '2001 A Space Odyssey'), and the
    # last remaining year is the release year ('Blade Runner 2049 2017').
    junk = JUNK_RE.search(stem)
    head = stem[: junk.start()] if junk else stem
    years = [y for y in YEAR_RE.finditer(head) if y.start() > 0]
    if years:
        year_match = years[-1]
        return _clean(head[: year_match.start()]), int(year_match.group())
    return _clean(head), None


def guess_title_year(path: str) -> tuple[str, int | None]:
    """Best guess at (title, year) for a file path, without edition tags or an 'aka' alternative."""
    title, year = _guess(path)
    # 'Dalkomhan insaeng aka A Bittersweet Life': either name finds the film, so keep the first.
    title = EDITION_RE.sub("", AKA_RE.split(title)[0]).strip() or title
    return title, year


def _guess(path: str) -> tuple[str, int | None]:
    """Best guess at (title, year) for a file path.

    A tidy parent folder like 'Alien (1979)' wins; otherwise guessit is used if installed,
    falling back to the regex parser.
    """
    stem = os.path.splitext(os.path.basename(path))[0]
    parent = os.path.basename(os.path.dirname(path))

    folder = FOLDER_RE.match(parent)
    if folder:
        return _clean(folder.group("title")), int(folder.group("year"))

    try:
        from guessit import guessit  # type: ignore
    except ImportError:
        guessit = None

    if guessit is not None:
        try:
            g = guessit(os.path.basename(path), {"type": "movie"})
            title = g.get("title")
            year = g.get("year")
            if isinstance(title, list):
                title = " ".join(title)
            if title:
                if not year:
                    _, year = parse_name(parent)
                return str(title), int(year) if year else None
        except Exception:  # noqa: BLE001 - fall back to regex
            pass

    title, year = parse_name(stem)
    if not year:
        p_title, p_year = parse_name(parent)
        if p_year:
            return p_title, p_year
    return title, year
