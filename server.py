import json
import os
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from excel_sync import read_excel_state, write_excel_state

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.environ.get("XLSX_PATH", os.path.join(BASE_DIR, "Monthly_Habit_Tracker_Dashboard.xlsx"))
HTML_PATH = os.path.join(BASE_DIR, "index.html")
PORT = int(os.environ.get("PORT", 8765))
HOST = os.environ.get("HOST", "0.0.0.0")


class HabitHandler(BaseHTTPRequestHandler):
    def _send_json(self, data: dict, status: int = 200):
        body = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path == "/" or self.path == "/index.html":
            with open(HTML_PATH, "rb") as f:
                body = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif self.path == "/api/state":
            try:
                state = read_excel_state(XLSX_PATH)
                state["savedAt"] = datetime.now().strftime("%H:%M:%S")
                state["fileName"] = os.path.basename(XLSX_PATH)
                self._send_json(state)
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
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
                length = int(self.headers.get("Content-Length", 0))
                raw = self.rfile.read(length)
                payload = json.loads(raw.decode("utf-8"))
                updated = write_excel_state(payload, XLSX_PATH)
                updated["savedAt"] = datetime.now().strftime("%H:%M:%S")
                updated["fileName"] = os.path.basename(XLSX_PATH)
                self._send_json(updated)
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
    server = ThreadingHTTPServer((HOST, PORT), HabitHandler)
    print(f"Habit Tracker live at http://{HOST}:{PORT}")
    print(f"Syncing directly with {XLSX_PATH}")
    server.serve_forever()
