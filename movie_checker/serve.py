"""`python -m movie_checker serve`: the dashboard from a small local server that can mark films watched in Plex.

The Plex token stays in this process; the page only ever sees Plex's film ids. The server listens on
127.0.0.1 only and accepts changes only from its own page (Host, Origin and a JSON body are checked),
so other websites open in the same browser can't use it.
"""

from __future__ import annotations

import json
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import db
from .dashboard import render_dashboard
from .pipeline import log
from .plex import PlexClient, PlexError
from .report import build_report

MAX_KEYS = 5000


def make_handler(db_path: str, plex: PlexClient, port: int):
    hosts = {f"127.0.0.1:{port}", f"localhost:{port}"}

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):  # keep the console quiet
            pass

        def _send(self, code: int, body: bytes, ctype: str) -> None:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def _json(self, code: int, data: dict) -> None:
            self._send(code, json.dumps(data).encode(), "application/json")

        def do_GET(self):
            if self.headers.get("Host") not in hosts:  # blocks DNS-rebinding pages
                return self._send(403, b"Forbidden", "text/plain")
            if self.path.split("?")[0] != "/":
                return self._send(404, b"Not found", "text/plain")
            conn = db.connect(db_path)
            try:
                report = build_report(conn)
            finally:
                conn.close()
            report["live"] = True
            self._send(200, render_dashboard(report).encode("utf-8"), "text/html; charset=utf-8")

        def do_POST(self):
            origin_ok = self.headers.get("Origin") in {f"http://{h}" for h in hosts}
            if (self.path != "/api/watched" or self.headers.get("Host") not in hosts or not origin_ok
                    or self.headers.get("Content-Type", "").split(";")[0] != "application/json"):
                return self._json(403, {"error": "Forbidden"})
            try:
                body = json.loads(self.rfile.read(int(self.headers.get("Content-Length") or 0)))
                keys = list(dict.fromkeys(str(k) for k in body["keys"]))
                watched = body["watched"]
                if not isinstance(watched, bool) or not 0 < len(keys) <= MAX_KEYS or not all(k.isdigit() for k in keys):
                    raise ValueError
            except (ValueError, KeyError, TypeError):
                return self._json(400, {"error": "Bad request"})
            done, failed = [], []
            for key in keys:
                try:
                    plex.set_watched(key, watched)
                    done.append(key)
                except PlexError as exc:
                    failed.append(key)
                    error = str(exc)
            conn = db.connect(db_path)
            try:  # keep the cache in step, so a reload shows the change before the next sync
                conn.executemany("UPDATE plex_parts SET view_count = ?, last_viewed_at = ? WHERE rating_key = ?",
                                 [(1 if watched else 0, int(time.time()) if watched else None, k) for k in done])
                conn.commit()
            finally:
                conn.close()
            self._json(200, {"done": done, "failed": failed, "error": error if failed else None})

    return Handler


def serve(db_path: str, plex: PlexClient, port: int = 8765, open_browser: bool = True) -> int:
    try:
        server = ThreadingHTTPServer(("127.0.0.1", port), make_handler(db_path, plex, port))
    except OSError as exc:
        log(f"Error: can't use port {port} ({exc}). Try --port with another number.")
        return 2
    url = f"http://127.0.0.1:{port}/"
    log(f"Dashboard with Plex controls: {url}  (Ctrl+C to stop)")
    if open_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        log("Stopped.")
    finally:
        server.server_close()
    return 0
