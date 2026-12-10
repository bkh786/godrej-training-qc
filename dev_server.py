#!/usr/bin/env python3
"""
Local Development Server for Godrej Dashboard.
Serves static HTML/CSS/JS files, clean URL rewrites (/route-map, /route_map),
routes POST /api/chat to api/chat.py, and routes GET /api/sync to api/sync.py.
Usage:
    python3 dev_server.py [port]
"""

import os
import sys
from http.server import HTTPServer, SimpleHTTPRequestHandler
from urllib.parse import urlsplit, urlunsplit

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(ROOT_DIR)

from api.chat import handler as ChatHandler  # noqa: E402
from api.sync import handler as SyncHandler  # noqa: E402

CLEAN_REWRITES = {
    "/route-map": "/route_map.html",
    "/route_map": "/route_map.html",
}


class GodrejDashboardDevHandler(SimpleHTTPRequestHandler):
    def do_OPTIONS(self):
        if self.path.startswith("/api/chat"):
            ChatHandler.do_OPTIONS(self)
        elif self.path.startswith("/api/sync"):
            SyncHandler.do_OPTIONS(self)
        else:
            super().do_OPTIONS()

    def do_GET(self):
        if self.path.startswith("/api/sync"):
            self._send_json = SyncHandler._send_json.__get__(self, self.__class__)
            SyncHandler.do_GET(self)
            return

        parts = urlsplit(self.path)
        clean_path = parts.path.rstrip("/") or "/"
        if clean_path in CLEAN_REWRITES:
            self.path = urlunsplit((parts.scheme, parts.netloc, CLEAN_REWRITES[clean_path], parts.query, parts.fragment))
        super().do_GET()

    def do_POST(self):
        if self.path.startswith("/api/chat"):
            self._send_json = ChatHandler._send_json.__get__(self, self.__class__)
            ChatHandler.do_POST(self)
        else:
            self.send_error(404, "Endpoint not found")


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8090
    server = HTTPServer(("127.0.0.1", port), GodrejDashboardDevHandler)
    print(f"Godrej Dashboard + Live SharePoint API running at http://127.0.0.1:{port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down server.")
        server.server_close()
