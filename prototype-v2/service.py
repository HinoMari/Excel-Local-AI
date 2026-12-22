from http.server import BaseHTTPRequestHandler,ThreadingHTTPServer
import json
from engine import process
from time import monotonic

class LocalServer(ThreadingHTTPServer):
    daemon_threads = True

    def serve_until_idle(self):
        self.timeout = 5
        self.last_request = monotonic()
        while monotonic() - self.last_request < 900:
            self.handle_request()

    def process_request(self, request, client_address):
        self.last_request = monotonic()
        super().process_request(request, client_address)


class Handler(BaseHTTPRequestHandler):
    def send_text(self, status, text):
        data = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type","text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        self.send_text(200 if self.path == "/health" else 404, "ExcelLocalAI/2.0-workflows-clear")

    def do_POST(self):
        if self.path != "/v2/query" or self.headers.get("Origin"):
            return self.send_text(403, "Недоступно")
        try:
            length = int(self.headers.get("Content-Length","0"))
            if not 0 < length <= 16*1024*1024:
                return self.send_text(413,"Сузьте диапазон.")
            token, answer = process(json.loads(self.rfile.read(length)))
            self.send_text(200, token+"\n"+answer)
        except Exception as error:
            self.send_text(422, str(error))

if __name__ == "__main__":
    LocalServer(("127.0.0.1",12426),Handler).serve_until_idle()
