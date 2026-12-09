"""本機靜態檔案伺服器。網頁與匯出都在瀏覽器完成。"""

import os
import sys
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler

HOST = "127.0.0.1"
PORT = 8000
STATIC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")


class Handler(SimpleHTTPRequestHandler):
    def translate_path(self, path):
        static = STATIC
        clean = path.split("?", 1)[0].split("#", 1)[0]
        if clean in ("/", "/index.html"):
            return os.path.join(static, "index.html")

        # Accept /static/... (legacy) and root-relative paths used by Pages.
        if clean.startswith("/static/"):
            clean = clean[len("/static"):]
        rel = os.path.normpath(clean.lstrip("/")).replace("/", os.sep)
        if rel.startswith("..") or os.path.isabs(rel):
            return os.path.join(static, "__missing__")
        return os.path.join(static, rel)

    def log_message(self, fmt, *args):
        if sys.stderr is None:
            return
        super().log_message(fmt, *args)


class Server(ThreadingHTTPServer):
    allow_reuse_address = True


def make_server() -> Server:
    index = os.path.join(STATIC, "index.html")
    if not os.path.isfile(index):
        raise FileNotFoundError(index)
    return Server((HOST, PORT), Handler)


if __name__ == "__main__":
    server = make_server()
    print(f"http://{HOST}:{PORT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
