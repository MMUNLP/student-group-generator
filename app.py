"""Local web dashboard for generating student groups. Run: python app.py"""
import argparse
import json
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from grouping import make_groups, parse_students, to_pdf, to_xlsx

INDEX = Path(__file__).parent / 'static' / 'index.html'
XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
PDF_TYPE = 'application/pdf'
MAX_UPLOAD = 2 * 1024 * 1024


class Handler(BaseHTTPRequestHandler):
    def _send(self, status, body, content_type):
        self.send_response(status)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def _send_json(self, status, payload):
        self._send(status, json.dumps(payload).encode('utf-8'), 'application/json; charset=utf-8')

    def _is_local(self):
        # Rejects other websites that point their own domain name at this machine.
        host = self.headers.get('Host', '').split(':')[0]
        return host in ('127.0.0.1', 'localhost')

    def do_GET(self):
        if not self._is_local() or urlparse(self.path).path != '/':
            self._send_json(404, {'error': 'Not found'})
            return
        self._send(200, INDEX.read_bytes(), 'text/html; charset=utf-8')

    def do_POST(self):
        url = urlparse(self.path)
        if not self._is_local() or url.path not in (
            '/api/groups', '/api/export', '/api/export/pdf'
        ):
            self._send_json(404, {'error': 'Not found'})
            return
        try:
            length = int(self.headers.get('Content-Length', 0))
            if not 0 < length <= MAX_UPLOAD:
                raise ValueError('The file is empty or larger than 2 MB')
            body = self.rfile.read(length)

            if url.path == '/api/groups':
                size = int(parse_qs(url.query).get('size', ['6'])[0])
                groups = make_groups(parse_students(body), size)
                self._send_json(200, {'groups': groups})
            elif url.path == '/api/export/pdf':
                self._send(200, to_pdf(json.loads(body)['groups']), PDF_TYPE)
            else:
                self._send(200, to_xlsx(json.loads(body)['groups']), XLSX_TYPE)
        except (ValueError, KeyError, TypeError) as error:
            self._send_json(400, {'error': str(error)})

    def log_message(self, format, *args):
        pass


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--port', type=int, default=8765)
    parser.add_argument('--no-browser', action='store_true')
    args = parser.parse_args()

    server = ThreadingHTTPServer(('127.0.0.1', args.port), Handler)
    address = f'http://127.0.0.1:{args.port}'
    print(f'Group generator running at {address} (Ctrl+C to stop)')
    if not args.no_browser:
        webbrowser.open(address)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == '__main__':
    main()
