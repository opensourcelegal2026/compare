#!/usr/bin/env python3
"""Run the compare site on your own machine — no accounts, no cloud.

    pip3 install lxml
    python3 local_server.py [port]

Then open http://localhost:8000 in your browser. Documents are compared in
memory inside this process and never written to disk.
"""
import importlib.util
import json
import os
import sys
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.dirname(os.path.abspath(__file__))

spec = importlib.util.spec_from_file_location("compare_api", os.path.join(ROOT, "api", "compare.py"))
compare_api = importlib.util.module_from_spec(spec)
spec.loader.exec_module(compare_api)


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=ROOT, **kwargs)

    def do_POST(self):
        if self.path.rstrip("/") != "/api/compare":
            return self.send_error(404)
        length = int(self.headers.get("content-length") or 0)
        if length > 10_000_000:
            code, obj = 413, {"ok": False, "error": "Files too large — keep each draft under about 1.5 MB."}
        else:
            code, obj = compare_api.handle_request(self.rfile.read(length))
        body = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path.rstrip("/") == "/api/compare":
            body = json.dumps({"ok": True, "service": "redline compare (local)"}).encode()
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            return self.wfile.write(body)
        return super().do_GET()

    def log_message(self, fmt, *args):
        # path + status only; never any document content
        sys.stderr.write("  %s\n" % (fmt % args))


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    print(f"compare running at http://localhost:{port}  (ctrl-c to stop)")
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()
