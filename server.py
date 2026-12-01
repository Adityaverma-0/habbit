import base64
import json
import os
import threading
import time
from datetime import datetime, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from zoneinfo import ZoneInfo

from excel_sync import MONTHS, read_excel_state, write_excel_state

try:
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric import ec
    from pywebpush import WebPushException, webpush
    PUSH_AVAILABLE = True
except ImportError:
    PUSH_AVAILABLE = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.environ.get("XLSX_PATH", os.path.join(BASE_DIR, "Monthly_Habit_Tracker_Dashboard.xlsx"))
DATA_DIR = os.path.dirname(os.path.abspath(XLSX_PATH))
VAPID_PATH = os.path.join(DATA_DIR, "vapid_keys.json")
SUBS_PATH = os.path.join(DATA_DIR, "push_subscriptions.json")
HTML_PATH = os.path.join(BASE_DIR, "index.html")
PORT = int(os.environ.get("PORT", 8765))
HOST = os.environ.get("HOST", "0.0.0.0")
VAPID_SUBJECT = os.environ.get("VAPID_SUBJECT", "mailto:habit-tracker@example.com")

_PUSH_LOCK = threading.Lock()
_SENT_LOCK = threading.Lock()
_SENT_NOTIFICATIONS = set()

STATIC_FILES = {
    "/logo.png": ("logo.png", "image/png"),
    "/apple-touch-icon.png": ("apple-touch-icon.png", "image/png"),
    "/icon-192.png": ("icon-192.png", "image/png"),
    "/icon-512.png": ("icon-512.png", "image/png"),
    "/manifest.json": ("manifest.json", "application/manifest+json; charset=utf-8"),
    "/sw.js": ("sw.js", "application/javascript; charset=utf-8"),
}


def _load_or_create_vapid_keys():
    if not PUSH_AVAILABLE:
        return None
    if os.path.exists(VAPID_PATH):
        with open(VAPID_PATH, "r", encoding="utf-8") as f:
            return json.load(f)

    priv = ec.generate_private_key(ec.SECP256R1())
    pub_bytes = priv.public_key().public_bytes(
        serialization.Encoding.X962,
        serialization.PublicFormat.UncompressedPoint,
    )
    public_key = base64.urlsafe_b64encode(pub_bytes).rstrip(b"=").decode("ascii")
    private_pem = priv.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.PKCS8,
        serialization.NoEncryption(),
    ).decode("utf-8")

    keys = {"publicKey": public_key, "privateKey": private_pem}
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(VAPID_PATH, "w", encoding="utf-8") as f:
        json.dump(keys, f, indent=2)
    return keys


def _load_subscriptions():
    with _PUSH_LOCK:
        if not os.path.exists(SUBS_PATH):
            return []
        try:
            with open(SUBS_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, list) else []
        except Exception:
            return []


def _save_subscriptions(subs):
    with _PUSH_LOCK:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(SUBS_PATH, "w", encoding="utf-8") as f:
            json.dump(subs, f, indent=2)


def _send_push_message(sub_entry: dict, payload: dict, vapid_keys: dict) -> bool:
    """Send a Web Push notification. Returns False if subscription is expired/invalid."""
    if not PUSH_AVAILABLE or not vapid_keys:
        return True
    try:
        webpush(
            subscription_info=sub_entry["subscription"],
            data=json.dumps(payload),
            vapid_private_key=vapid_keys["privateKey"],
            vapid_claims={"sub": VAPID_SUBJECT},
            ttl=300,
        )
        return True
    except WebPushException as ex:
        status = getattr(getattr(ex, "response", None), "status_code", None)
        if status in (404, 410):
            return False
        return True
    except Exception:
        return True


def _get_subscriber_now(sub_entry: dict) -> datetime:
    tz_name = sub_entry.get("timezone")
    if tz_name:
        try:
            return datetime.now(ZoneInfo(tz_name))
        except Exception:
            pass
    offset_min = sub_entry.get("tzOffsetMinutes")
    if isinstance(offset_min, (int, float)):
        return datetime.now(timezone(timedelta(minutes=-int(offset_min))))
    return datetime.now().astimezone()


def _push_scheduler_loop():
    vapid_keys = _load_or_create_vapid_keys()
    while True:
        try:
            if PUSH_AVAILABLE and vapid_keys:
                subs = _load_subscriptions()
                if subs and os.path.exists(XLSX_PATH):
                    state = read_excel_state(XLSX_PATH)
                    habits = state.get("habits", [])
                    state_year = state.get("year")
                    state_month = state.get("month")
                    expired_endpoints = set()

                    for sub_entry in subs:
                        sub = sub_entry.get("subscription") or {}
                        endpoint = sub.get("endpoint")
                        if not endpoint:
                            continue

                        now_local = _get_subscriber_now(sub_entry)
                        hhmm = now_local.strftime("%H:%M")
                        date_str = now_local.strftime("%Y-%m-%d")
                        is_current_month = (
                            state_year == now_local.year
                            and state_month == MONTHS[now_local.month - 1]
                        )

                        for idx, habit in enumerate(habits):
                            if (habit.get("time") or "") != hhmm:
                                continue
                            name = (habit.get("name") or "").strip()
                            if not name:
                                continue
                            if is_current_month:
                                days = habit.get("days") or []
                                if 0 <= now_local.day - 1 < len(days) and days[now_local.day - 1]:
                                    continue

                            dedup_key = (endpoint, date_str, idx, hhmm)
                            with _SENT_LOCK:
                                if dedup_key in _SENT_NOTIFICATIONS:
                                    continue
                                _SENT_NOTIFICATIONS.add(dedup_key)
                                if len(_SENT_NOTIFICATIONS) > 2000:
                                    _SENT_NOTIFICATIONS.clear()

                            ok = _send_push_message(
                                sub_entry,
                                {
                                    "title": f"Habit Reminder: {name}",
                                    "body": f"Scheduled for {hhmm}. Tap to open your tracker.",
                                    "tag": f"habit-{idx}-{date_str}-{hhmm}",
                                    "url": "/",
                                },
                                vapid_keys,
                            )
                            if not ok:
                                expired_endpoints.add(endpoint)

                    if expired_endpoints:
                        remaining = [
                            s for s in subs
                            if (s.get("subscription") or {}).get("endpoint") not in expired_endpoints
                        ]
                        _save_subscriptions(remaining)
        except Exception:
            pass
        time.sleep(15)


class HabitHandler(BaseHTTPRequestHandler):
    def _send_json(self, data: dict, status: int = 200):
        body = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, file_path: str, content_type: str, no_store: bool = False):
        with open(file_path, "rb") as f:
            body = f.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        if no_store:
            self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        if self.path == "/" or self.path == "/index.html":
            self._send_file(HTML_PATH, "text/html; charset=utf-8")
        elif self.path in STATIC_FILES:
            filename, content_type = STATIC_FILES[self.path]
            file_path = os.path.join(BASE_DIR, filename)
            if os.path.exists(file_path):
                self._send_file(file_path, content_type, no_store=(self.path == "/sw.js"))
            else:
                self.send_error(404, "Not Found")
        elif self.path == "/api/state":
            try:
                state = read_excel_state(XLSX_PATH)
                state["savedAt"] = datetime.now().strftime("%H:%M:%S")
                state["fileName"] = os.path.basename(XLSX_PATH)
                self._send_json(state)
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
        elif self.path == "/api/push/public-key":
            keys = _load_or_create_vapid_keys()
            self._send_json({
                "pushSupported": bool(PUSH_AVAILABLE and keys),
                "publicKey": keys["publicKey"] if keys else None,
            })
        elif self.path == "/api/download":
            with open(XLSX_PATH, "rb") as f:
                body = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f'attachment; filename="{os.path.basename(XLSX_PATH)}"')
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        else:
            self.send_error(404, "Not Found")

    def do_POST(self):
        if self.path == "/api/state":
            try:
                payload = self._read_json_body()
                updated = write_excel_state(payload, XLSX_PATH)
                updated["savedAt"] = datetime.now().strftime("%H:%M:%S")
                updated["fileName"] = os.path.basename(XLSX_PATH)
                self._send_json(updated)
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
        elif self.path == "/api/push/subscribe":
            try:
                payload = self._read_json_body()
                sub = payload.get("subscription")
                if not sub or not sub.get("endpoint"):
                    self._send_json({"error": "Invalid subscription"}, status=400)
                    return
                entry = {
                    "subscription": sub,
                    "timezone": payload.get("timezone"),
                    "tzOffsetMinutes": payload.get("tzOffsetMinutes"),
                }
                subs = _load_subscriptions()
                subs = [s for s in subs if (s.get("subscription") or {}).get("endpoint") != sub["endpoint"]]
                subs.append(entry)
                _save_subscriptions(subs)
                self._send_json({"ok": True})
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
        elif self.path == "/api/push/unsubscribe":
            try:
                payload = self._read_json_body()
                endpoint = payload.get("endpoint")
                if endpoint:
                    subs = _load_subscriptions()
                    subs = [s for s in subs if (s.get("subscription") or {}).get("endpoint") != endpoint]
                    _save_subscriptions(subs)
                self._send_json({"ok": True})
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
        elif self.path == "/api/push/test":
            try:
                if not PUSH_AVAILABLE:
                    self._send_json({"error": "pywebpush is not installed on server"}, status=503)
                    return
                payload = self._read_json_body()
                endpoint = payload.get("endpoint")
                keys = _load_or_create_vapid_keys()
                subs = _load_subscriptions()
                targets = [s for s in subs if not endpoint or (s.get("subscription") or {}).get("endpoint") == endpoint]
                sent = 0
                for s in targets:
                    if _send_push_message(
                        s,
                        {
                            "title": "Habit Tracker Alert Ready",
                            "body": "Background push notifications are working!",
                            "tag": "habit-test",
                            "url": "/",
                        },
                        keys,
                    ):
                        sent += 1
                self._send_json({"ok": True, "sent": sent})
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
        else:
            self.send_error(404, "Not Found")

    def log_message(self, format, *args):
        # Quiet console logging
        pass


if __name__ == "__main__":
    if not os.path.exists(XLSX_PATH):
        write_excel_state({"year": 2026, "month": "December", "habits": []}, XLSX_PATH)
    if PUSH_AVAILABLE:
        _load_or_create_vapid_keys()
    scheduler = threading.Thread(target=_push_scheduler_loop, daemon=True)
    scheduler.start()
    server = ThreadingHTTPServer((HOST, PORT), HabitHandler)
    print(f"Habit Tracker live at http://{HOST}:{PORT}")
    print(f"Syncing directly with {XLSX_PATH}")
    server.serve_forever()
