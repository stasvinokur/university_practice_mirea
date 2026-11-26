"""Минимальный HTTP-сервис на стандартной библиотеке.

GET /health  — проверка состояния (для healthcheck контейнера и балансировщика), возвращает имя хоста;
GET /plan    — план ТО в JSON;
GET /metrics — счётчики в текстовом формате Prometheus.
"""

import json
import socket
import threading
import time
from collections import Counter
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from .data import AS_OF
from .service import make_plan, plan_to_dict

_lock = threading.Lock()
_requests: Counter = Counter()
_plan_seconds = [0.0, 0]  # сумма, количество


def make_handler(load_tables):
    class Handler(BaseHTTPRequestHandler):
        def _send(self, code: int, body: str, ctype: str = "application/json; charset=utf-8") -> None:
            data = body.encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def do_GET(self) -> None:  # noqa: N802
            path = self.path.split("?")[0]
            with _lock:
                _requests[path] += 1
            if path == "/health":
                self._send(200, json.dumps({"status": "ok", "host": socket.gethostname()}))
            elif path == "/plan":
                t0 = time.perf_counter()
                body = plan_to_dict(make_plan(load_tables(), AS_OF), AS_OF)
                body["host"] = socket.gethostname()
                with _lock:
                    _plan_seconds[0] += time.perf_counter() - t0
                    _plan_seconds[1] += 1
                self._send(200, json.dumps(body, ensure_ascii=False, indent=1))
            elif path == "/metrics":
                with _lock:
                    lines = ["# TYPE maintplan_requests_total counter"]
                    lines += [f'maintplan_requests_total{{path="{p}"}} {c}' for p, c in sorted(_requests.items())]
                    lines += ["# TYPE maintplan_plan_seconds summary",
                              f"maintplan_plan_seconds_sum {_plan_seconds[0]:.6f}",
                              f"maintplan_plan_seconds_count {_plan_seconds[1]}"]
                self._send(200, "\n".join(lines) + "\n", "text/plain; version=0.0.4")
            else:
                self._send(404, json.dumps({"error": "not found"}))

        def log_message(self, fmt, *args) -> None:  # журнал в stdout контейнера
            print(f"{self.address_string()} {fmt % args}", flush=True)

    return Handler


def serve(load_tables, host: str = "0.0.0.0", port: int = 8000) -> None:
    httpd = ThreadingHTTPServer((host, port), make_handler(load_tables))
    print(f"maintplan слушает {host}:{port}", flush=True)
    httpd.serve_forever()
