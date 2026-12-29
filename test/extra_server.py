#!/usr/bin/env python3
"""What the tests need besides mock_server.py. Standard library only.

    python3 test/extra_server.py [port]      # default 8766

GET  a redirect, an answer that takes too long, or the raw path it received
POST /uuid and /hmac, for the VBScript build, which cannot call the Windows functions of the SDK
"""
import hashlib
import hmac
import json
import sys
import time
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def answer(self, status, raw, **headers):
        self.send_response(status)
        for name, value in headers.items():
            self.send_header(name.replace("_", "-"), value)
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        if self.path.endswith("/redirect"):
            return self.answer(302, b"", Location="/followed")
        if self.path.endswith("/slow"):
            time.sleep(12)
        self.answer(200, json.dumps({"path": self.path}).encode(), Content_Type="application/json")

    def do_POST(self):
        body = self.rfile.read(int(self.headers.get("Content-Length") or 0)).decode()
        if self.path == "/uuid":
            return self.answer(200, str(uuid.uuid4()).encode())
        secret, _, message = body.partition(".")
        digest = hmac.new(bytes.fromhex(secret), bytes.fromhex(message), hashlib.sha256)
        self.answer(200, digest.hexdigest().encode())


class Server(ThreadingHTTPServer):
    def handle_error(self, request, client_address):
        pass  # the client got tired of waiting, as expected


if __name__ == "__main__":
    Server(("127.0.0.1", int(sys.argv[1]) if len(sys.argv) > 1 else 8766), Handler).serve_forever()
