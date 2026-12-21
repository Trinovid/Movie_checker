import http.client
import json
import socket
import threading
from http.server import ThreadingHTTPServer

import pytest

from movie_checker import db
from movie_checker.plex import PlexError
from movie_checker.serve import make_handler


class FakePlex:
    def __init__(self):
        self.calls = []

    def set_watched(self, key, watched):
        if key == "99":
            raise PlexError("Plex /:/scrobble failed: HTTP 404")
        self.calls.append((key, watched))


@pytest.fixture
def server(tmp_path):
    path = str(tmp_path / "c.db")
    conn = db.connect(path)
    db.upsert_file(conn, {"path": "/f/Alien.mkv", "size_bytes": 5, "mtime": 0}, "Alien", 1979)
    db.store_plex(conn, "srv", [{"basename": "alien.mkv", "size_bytes": 5, "rating_key": "7", "title": "Alien",
                                 "year": 1979, "tmdb_id": None, "imdb_id": None}])
    conn.commit()
    conn.close()
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
    plex = FakePlex()
    httpd = ThreadingHTTPServer(("127.0.0.1", port), make_handler(path, plex, port))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    yield port, plex, path
    httpd.shutdown()
    httpd.server_close()


def _req(port, method, path, body=None, headers=None):
    c = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
    c.request(method, path, body=json.dumps(body) if body is not None else None, headers=headers or {})
    r = c.getresponse()
    return r.status, r.read()


def test_page_is_live_and_shows_plex_key(server):
    port, _, _ = server
    status, page = _req(port, "GET", "/")
    assert status == 200 and b'"live":true' in page and b'"plex_key":"7"' in page
    assert _req(port, "GET", "/", headers={"Host": "evil.example"})[0] == 403   # DNS rebinding


def test_mark_watched_updates_plex_and_cache(server):
    port, plex, path = server
    ok = {"Content-Type": "application/json", "Origin": f"http://127.0.0.1:{port}"}
    status, body = _req(port, "POST", "/api/watched", {"keys": ["7", "7", "99"], "watched": True}, ok)
    out = json.loads(body)
    assert status == 200 and out["done"] == ["7"] and out["failed"] == ["99"] and "404" in out["error"]
    assert plex.calls == [("7", True)]
    assert db.connect(path).execute("SELECT view_count FROM plex_parts").fetchone()[0] == 1


@pytest.mark.parametrize("body,headers,code", [
    ({"keys": ["7"], "watched": True}, {"Content-Type": "application/json", "Origin": "https://evil.example"}, 403),
    ({"keys": ["7"], "watched": True}, {"Content-Type": "text/plain"}, 403),   # no Origin, simple request
    ({"keys": ["7; drop"], "watched": True}, {"Content-Type": "application/json"}, 400),
    ({"keys": ["7"], "watched": "yes"}, {"Content-Type": "application/json"}, 400),
])
def test_rejects_other_sites_and_bad_input(server, body, headers, code):
    port, plex, _ = server
    if code == 400:
        headers = {**headers, "Origin": f"http://localhost:{port}"}
    assert _req(port, "POST", "/api/watched", body, headers)[0] == code
    assert plex.calls == []
