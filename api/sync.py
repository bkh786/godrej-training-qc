"""
Godrej Dashboard — Live SharePoint Dataset Sync Endpoint (/api/sync)
Supports /api/sync?type=mvt (aliases: route, route_map) with 5-minute TTL cache
and automatic fallback to local data_mvt.json if SharePoint is temporarily unreachable.
"""

import json
import os
import sys
import time
from http.server import BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

import sync_datasets as sd  # noqa: E402

_CACHE = {}
CACHE_TTL_SECONDS = 300  # 5 minutes


def _get_mvt_payload(force_refresh=False):
    now = time.time()
    cached = _CACHE.get("mvt")
    if not force_refresh and cached and (now - cached["ts"] < CACHE_TTL_SECONDS):
        return cached["payload"], "cache"

    try:
        opener = sd.get_opener()
        raw = sd.fetch_url_data(
            opener,
            sd.SHAREPOINT_URLS["mvt"],
            sd.LOCAL_FALLBACKS.get("mvt"),
            timeout=60,
            retries=2,
            label="MVT Route Map (API)",
        )
        payload = sd.parse_mvt_workbook(raw)
        _CACHE["mvt"] = {"ts": now, "payload": payload}
        return payload, "live"
    except Exception as live_err:
        # Fallback to static data_mvt.json snapshot on disk
        fallback_path = os.path.join(ROOT_DIR, "data_mvt.json")
        if os.path.exists(fallback_path):
            with open(fallback_path, "r", encoding="utf-8") as f:
                payload = json.load(f)
            return payload, f"snapshot-fallback ({live_err})"
        raise live_err


class handler(BaseHTTPRequestHandler):
    def _send_json(self, status_code, obj, extra_headers=None):
        body = json.dumps(obj, separators=(",", ":")).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Cache-Control", "public, max-age=60")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        qs = parse_qs(parsed.query)
        req_type = (qs.get("type", ["mvt"])[0] or "mvt").strip().lower()
        force = (qs.get("refresh", ["0"])[0] or "0").strip().lower() in ("1", "true", "yes")

        if req_type in ("mvt", "route", "route_map", "routemap"):
            try:
                payload, source = _get_mvt_payload(force_refresh=force)
                self._send_json(200, payload, {"X-Data-Source": source})
            except Exception as exc:
                self._send_json(500, {"error": f"Failed to load MVT dataset: {exc}"})
        else:
            self._send_json(400, {"error": f"Unsupported sync type: {req_type}. Use type=mvt (aliases: route, route_map)."})
