# -*- coding: utf-8 -*-
"""개발용 정적 서버 + 파일 업로드(POST /upload?name=...) — 웹에서 생성한 엑셀을 디스크로 받아 검사"""
import http.server
import os
import re
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
DEBUG_DIR = os.path.join(BASE, "_debug")
os.makedirs(DEBUG_DIR, exist_ok=True)


class Handler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=BASE, **kw)

    def do_POST(self):
        m = re.search(r"name=([\w.\-]+)", self.path)
        name = m.group(1) if m else "upload.bin"
        length = int(self.headers.get("Content-Length", 0))
        data = self.rfile.read(length)
        with open(os.path.join(DEBUG_DIR, name), "wb") as f:
            f.write(data)
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write(f"saved {name} {len(data)}B".encode())


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8743
    http.server.ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()
