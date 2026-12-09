import pytest

from movie_checker.naming import guess_title_year, parse_name


@pytest.mark.parametrize("name, title, year", [
    ("The.Matrix.1999.1080p.BluRay.x264-GROUP", "The Matrix", 1999),
    ("Blade.Runner.2049.2017.2160p.UHD.BluRay", "Blade Runner 2049", 2017),
    ("2001.A.Space.Odyssey.1968.1080p", "2001 A Space Odyssey", 1968),
    ("1917.2019.2160p.WEB-DL", "1917", 2019),
    ("1917.1080p.BluRay", "1917", None),
    ("Alien (1979)", "Alien", 1979),
    ("1965 - Thunderball (1965) 1080p DTS", "Thunderball", 1965),
    ("1917 (2019)", "1917", 2019),
    ("2012 - Some Film (2009)", "2012 - Some Film", 2009),
    ("Heat 1995 Remastered", "Heat", 1995),
    ("Ma.2019.1080p.WEB-DL", "Ma", 2019),
    ("some_home_video", "some home video", None),
])
def test_parse_name(name, title, year):
    assert parse_name(name) == (title, year)


def test_folder_name_wins():
    path = "/media/Movies/Alien (1979)/alien.director.cut.remux.mkv"
    assert guess_title_year(path) == ("Alien", 1979)


def test_file_name_used_without_tidy_folder():
    title, year = guess_title_year("/downloads/The.Dark.Knight.2008.1080p.BluRay.x264.mkv")
    assert (title, year) == ("The Dark Knight", 2008)
